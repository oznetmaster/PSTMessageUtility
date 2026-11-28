// Copyright (c) 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

#pragma once
#include <array>
#include <bcrypt.h>
#include <cstdint>
#include <fcntl.h>
#include <io.h>
#include <string_view>

namespace scan
{
constexpr ULONG Hidden = PROP_TAG(PT_BOOLEAN, 0x7ffe);

struct Unsupported : std::runtime_error { using runtime_error::runtime_error; };
struct Props
{
    LPSPropValue value = nullptr;
    ~Props() { if (value) MAPIFreeBuffer(value); }
};
struct Rows
{
    LPSRowSet data = nullptr;
    ~Rows() { if (data) FreeProws(data); }
};

static void Check(HRESULT status, const char* operation)
{
    if (FAILED(status)) RequireOk(status, operation);
}

static const wchar_t* Text(const SPropValue& prop, ULONG tag)
{
    return prop.ulPropTag == tag && prop.Value.lpszW ? prop.Value.lpszW : L"";
}

static LONG Number(const SPropValue& prop, ULONG tag, LONG otherwise = 0)
{
    return prop.ulPropTag == tag ? prop.Value.l : otherwise;
}

static uint64_t Date(const SPropValue& prop, ULONG tag)
{
    if (prop.ulPropTag != tag) throw Unsupported("Message modification time unavailable");
    return (uint64_t{prop.Value.ft.dwHighDateTime} << 32) | prop.Value.ft.dwLowDateTime;
}

struct Frame
{
    Bytes data;
    void raw(const void* value, size_t size)
    {
        if (!size) return;
        const auto* bytes = static_cast<const BYTE*>(value);
        data.insert(data.end(), bytes, bytes + size);
    }
    template<class T> void num(T value) { raw(&value, sizeof(value)); }
    void bytes(const Bytes& value)
    {
        num(static_cast<uint32_t>(value.size()));
        raw(value.data(), value.size());
    }
    void text(std::wstring_view value)
    {
        const size_t size = value.size() * sizeof(wchar_t);
        num(static_cast<uint32_t>(size));
        raw(value.data(), size);
    }
    void send(uint32_t status) const
    {
        const auto length = static_cast<uint32_t>(data.size());
        if (fwrite(&status, sizeof(status), 1, stdout) != 1 ||
            fwrite(&length, sizeof(length), 1, stdout) != 1 ||
            fwrite(data.data(), 1, data.size(), stdout) != data.size() || fflush(stdout))
            throw std::runtime_error("Benchmark data pipe closed");
    }
};

template<class Callback>
static void ReadTable(IMAPITable* table, LPSPropTagArray columns, Callback callback)
{
    Check(table->SetColumns(columns, 0), "SetColumns");
    for (;;)
    {
        Rows batch;
        Check(table->QueryRows(512, 0, &batch.data), "QueryRows");
        if (!batch.data || !batch.data->cRows) return;
        for (ULONG i = 0; i < batch.data->cRows; ++i)
        {
            const auto& row = batch.data->aRow[i];
            if (row.cValues != columns->cValues || !row.lpProps)
                throw std::runtime_error("Unexpected MAPI table row layout");
            callback(row.lpProps);
        }
    }
}

template<class Callback>
static bool ReadChunks(IMAPIProp* item, ULONG tag, Callback callback)
{
    ComPtr<IStream> stream;
    HRESULT hr = item->OpenProperty(tag, &IID_IStream, 0, 0, reinterpret_cast<LPUNKNOWN*>(stream.GetAddressOf()));
    if (hr == MAPI_E_NOT_FOUND || hr == MAPI_E_NO_SUPPORT) return false;
    Check(hr, "OpenProperty read-only stream");
    std::array<BYTE, 65536> block;
    for (;;)
    {
        ULONG count = 0;
        Check(stream->Read(block.data(), static_cast<ULONG>(block.size()), &count), "Read stream");
        if (count) callback(block.data(), count);
        if (count < block.size()) return true;
    }
}

struct Sha256
{
    BCRYPT_ALG_HANDLE handle = nullptr;
    Sha256()
    {
        Check(BCryptOpenAlgorithmProvider(&handle, BCRYPT_SHA256_ALGORITHM, nullptr, 0), "Open SHA-256");
    }
    ~Sha256() { if (handle) BCryptCloseAlgorithmProvider(handle, 0); }
    Bytes Digest(IAttach* attachment) const
    {
        struct Hash
        {
            BCRYPT_HASH_HANDLE handle = nullptr;
            ~Hash() { if (handle) BCryptDestroyHash(handle); }
        } hash;
        Check(BCryptCreateHash(handle, &hash.handle, nullptr, 0, nullptr, 0, 0), "Create SHA-256");
        if (!ReadChunks(attachment, PR_ATTACH_DATA_BIN, [&](BYTE* bytes, ULONG size)
            { Check(BCryptHashData(hash.handle, bytes, size, 0), "Hash attachment"); }))
            throw Unsupported("Attachment content unavailable");
        Bytes result(32);
        Check(BCryptFinishHash(hash.handle, result.data(), static_cast<ULONG>(result.size()), 0), "Finish SHA-256");
        return result;
    }
};

static void Recipients(IMessage* msg, Frame& frame)
{
    ComPtr<IMAPITable> table;
    Check(msg->GetRecipientTable(MAPI_UNICODE, table.GetAddressOf()), "GetRecipientTable");
    SizedSPropTagArray(4, columns) = {4, {PR_RECIPIENT_TYPE, PR_EMAIL_ADDRESS_W, PR_DISPLAY_NAME_W, PR_ADDRTYPE_W}};
    Frame result;
    uint32_t count = 0;
    ReadTable(table.Get(), reinterpret_cast<LPSPropTagArray>(&columns), [&](LPSPropValue p)
    {
        if (p[0].ulPropTag != PR_RECIPIENT_TYPE || p[1].ulPropTag != PR_EMAIL_ADDRESS_W ||
            p[2].ulPropTag != PR_DISPLAY_NAME_W || _wcsicmp(Text(p[3], PR_ADDRTYPE_W), L"SMTP") != 0)
            throw Unsupported("Recipient address requires Outlook resolution");
        const LONG role = Number(p[0], PR_RECIPIENT_TYPE);
        if (role != MAPI_TO && role != MAPI_CC && role != MAPI_BCC)
            throw Unsupported("Recipient type requires Outlook resolution");
        ++count;
        result.num(role);
        result.text(Text(p[1], PR_EMAIL_ADDRESS_W));
        result.text(Text(p[2], PR_DISPLAY_NAME_W));
    });
    frame.num(count);
    frame.raw(result.data.data(), result.data.size());
}

static void Attachments(IMessage* msg, const Sha256& sha, Frame& frame)
{
    ComPtr<IMAPITable> table;
    Check(msg->GetAttachmentTable(MAPI_UNICODE, table.GetAddressOf()), "GetAttachmentTable");
    SizedSPropTagArray(2, columns) = {2, {PR_ATTACH_NUM, PR_ATTACH_METHOD}};
    SizedSPropTagArray(6, tags) = {6, {PR_ATTACH_LONG_FILENAME_W, PR_ATTACH_FILENAME_W,
        PROP_TAG(PT_UNICODE, 0x3712), PROP_TAG(PT_UNICODE, 0x370e), Hidden, PR_RENDERING_POSITION}};
    Frame result;
    uint32_t count = 0;
    ReadTable(table.Get(), reinterpret_cast<LPSPropTagArray>(&columns), [&](LPSPropValue p)
    {
        if (p[0].ulPropTag != PR_ATTACH_NUM) throw Unsupported("Attachment number unavailable");
        const LONG method = Number(p[1], PR_ATTACH_METHOD);
        if (method == ATTACH_EMBEDDED_MSG) throw Unsupported("Embedded message");
        if (method != ATTACH_BY_VALUE) throw Unsupported("Other attachment method");
        ComPtr<IAttach> attachment;
        Check(msg->OpenAttach(static_cast<ULONG>(p[0].Value.l), nullptr, 0, attachment.GetAddressOf()), "OpenAttach read-only");
        Props values;
        ULONG length = 0;
        Check(attachment->GetProps(reinterpret_cast<LPSPropTagArray>(&tags), MAPI_UNICODE, &length, &values.value), "Get attachment properties");
        if (length != tags.cValues || !values.value) throw std::runtime_error("Wrong attachment property count");
        const auto* a = values.value;
        std::wstring_view name = Text(a[0], tags.aulPropTag[0]);
        if (name.empty()) name = Text(a[1], tags.aulPropTag[1]);
        if (name.empty()) throw Unsupported("Attachment filename requires Outlook");
        result.text(name);
        result.bytes(sha.Digest(attachment.Get()));
        result.text(Text(a[2], tags.aulPropTag[2]));
        result.text(Text(a[3], tags.aulPropTag[3]));
        result.num(method);
        result.num(static_cast<uint32_t>(a[4].ulPropTag == Hidden && a[4].Value.b != 0));
        result.num(Number(a[5], PR_RENDERING_POSITION, -1));
        ++count;
    });
    frame.num(count);
    frame.raw(result.data.data(), result.data.size());
}

static void ReadParts(IMsgStore* store, const Sha256& sha, const std::wstring& line, Frame& result)
{
    std::wistringstream request(line);
    std::wstring message, folder, tail;
    uint64_t modifiedSeconds = 0;
    unsigned options = 0;
    if (!(request >> message >> folder >> modifiedSeconds >> options) || request >> tail || options < 1 || options > 3)
        throw Unsupported("Invalid message read request");
    Bytes messageId = Decode(message), folderId = Decode(folder);
    ULONG type = 0;
    ComPtr<IUnknown> object;
    RequireOk(store->OpenEntry(static_cast<ULONG>(messageId.size()), EntryId(messageId), &IID_IMessage, 0,
        &type, object.GetAddressOf()), "Open read-only message");
    if (type != MAPI_MESSAGE) throw Unsupported("Unexpected message type");
    ComPtr<IMessage> item;
    RequireOk(object->QueryInterface(IID_IMessage, reinterpret_cast<void**>(item.GetAddressOf())), "QueryInterface(IMessage)");
    SizedSPropTagArray(2, stamp) = {2, {PR_PARENT_ENTRYID, PR_LAST_MODIFICATION_TIME}};
    const auto tags = reinterpret_cast<LPSPropTagArray>(&stamp);
    Props before;
    ULONG count = 0;
    Check(item->GetProps(tags, 0, &count, &before.value), "Read message stamp");
    if (count != stamp.cValues || !before.value || before.value[0].ulPropTag != PR_PARENT_ENTRYID)
        throw Unsupported("Message location unavailable");
    const auto& parent = before.value[0].Value.bin;
    const uint64_t modified = Date(before.value[1], PR_LAST_MODIFICATION_TIME);
    if (parent.cb != folderId.size() || !parent.lpb || memcmp(parent.lpb, folderId.data(), parent.cb) != 0 ||
        modified / 10000000 != modifiedSeconds + 11644473600ULL)
        throw Unsupported("Message location or modification time differs");
    if (options & 1) Recipients(item.Get(), result); else result.num(0u);
    if (options & 2) Attachments(item.Get(), sha, result); else result.num(0u);
    Props after;
    Check(item->GetProps(tags, 0, &count, &after.value), "Recheck message stamp");
    if (count != stamp.cValues || !after.value || after.value[0].ulPropTag != PR_PARENT_ENTRYID)
        throw Unsupported("Message location no longer available");
    const auto& newParent = after.value[0].Value.bin;
    if (Date(after.value[1], PR_LAST_MODIFICATION_TIME) != modified || newParent.cb != folderId.size() ||
        !newParent.lpb || memcmp(newParent.lpb, folderId.data(), newParent.cb) != 0)
        throw Unsupported("Message changed during the read");
}

static int Run(IMsgStore* store)
{
    if (_setmode(_fileno(stdout), _O_BINARY) == -1)
        throw std::runtime_error("Cannot open the binary read-only response pipe.");
    Sha256 sha;
    Frame{}.send(0);
    for (std::wstring line; std::getline(std::wcin, line) && line != L"QUIT";)
    {
        Frame frame;
        try { ReadParts(store, sha, line, frame); }
        catch (const std::exception&) { Frame{}.send(1); continue; }
        frame.send(0);
    }
    return 0;
}
}
