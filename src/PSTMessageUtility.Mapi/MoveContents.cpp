// Copyright (c) 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

#define UNICODE
#define _UNICODE
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#define USES_IID_IMAPIFolder
#define USES_IID_IMAPIProp
#define USES_IID_IMessage
#define USES_IID_IStream
#include <windows.h>
#include <initguid.h>
#include <mapix.h>
#include <mapiutil.h>
#include <wrl/client.h>
#include <cstdio>
#include <cwchar>
#include <iostream>
#include <set>
#include <sstream>
#include <stdexcept>
#include <string>
#include <vector>

using Microsoft::WRL::ComPtr;
using Bytes = std::vector<BYTE>;

static void RequireOk(HRESULT status, const char* operation)
{
    if (status == S_OK) return;
    char message[128];
    sprintf_s(message, "%s returned 0x%08lX.", operation, static_cast<unsigned long>(status));
    throw std::runtime_error(message);
}

struct MapiLifetime
{
    MapiLifetime() { RequireOk(MAPIInitialize(nullptr), "MAPIInitialize"); }
    ~MapiLifetime() { MAPIUninitialize(); }
};

struct PrivateMapiSession
{
    ComPtr<IMAPISession> handle;

    ~PrivateMapiSession()
    {
        if (handle)
            handle->Logoff(0, 0, 0);
    }
};

static Bytes Decode(const std::wstring& value)
{
    if (value.empty() || value.size() % 2 || value.size() > 4096 ||
        value.find_first_not_of(L"0123456789ABCDEFabcdef") != std::wstring::npos)
        throw std::runtime_error("An Outlook entry identifier is invalid.");
    Bytes bytes;
    for (size_t i = 0; i < value.size(); i += 2)
        bytes.push_back(static_cast<BYTE>(wcstoul(value.substr(i, 2).c_str(), nullptr, 16)));
    return bytes;
}

static LPENTRYID EntryId(Bytes& bytes) { return reinterpret_cast<LPENTRYID>(bytes.data()); }

static ComPtr<IMAPIFolder> OpenFolder(IMsgStore* store, Bytes& entry, ULONG access)
{
    ULONG type = 0;
    ComPtr<IUnknown> object;
    RequireOk(store->OpenEntry(static_cast<ULONG>(entry.size()), EntryId(entry), &IID_IMAPIFolder,
        access, &type, object.GetAddressOf()), "OpenEntry");
    if (type != MAPI_FOLDER) throw std::runtime_error("The entry does not identify a folder.");
    ComPtr<IMAPIFolder> folder;
    RequireOk(object->QueryInterface(IID_IMAPIFolder, reinterpret_cast<void**>(folder.GetAddressOf())), "QueryInterface(IMAPIFolder)");
    return folder;
}

static ComPtr<IMAPITable> Contents(IMAPIFolder* folder)
{
    ComPtr<IMAPITable> table;
    RequireOk(folder->GetContentsTable(0, table.GetAddressOf()), "GetContentsTable");
    return table;
}

static ULONG Count(IMAPIFolder* folder)
{
    ULONG count = 0;
    RequireOk(Contents(folder)->GetRowCount(0, &count), "GetRowCount");
    return count;
}

static std::vector<Bytes> ReadTableIds(IMAPITable* table)
{
    SizedSPropTagArray(1, columns) = {1, {PR_ENTRYID}};
    RequireOk(table->SetColumns(reinterpret_cast<LPSPropTagArray>(&columns), 0), "SetColumns");
    std::vector<Bytes> ids;
    for (;;)
    {
        struct Rows { LPSRowSet data = nullptr; ~Rows() { if (data) FreeProws(data); } } rows;
        RequireOk(table->QueryRows(1024, 0, &rows.data), "QueryRows");
        if (!rows.data || !rows.data->cRows) return ids;
        for (ULONG i = 0; i < rows.data->cRows; ++i)
        {
            const auto& row = rows.data->aRow[i];
            if (row.cValues != 1 || row.lpProps[0].ulPropTag != PR_ENTRYID ||
                !row.lpProps[0].Value.bin.cb || !row.lpProps[0].Value.bin.lpb)
                throw std::runtime_error("A source item could not be identified. No move was started.");
            const auto& id = row.lpProps[0].Value.bin;
            ids.emplace_back(id.lpb, id.lpb + id.cb);
        }
    }
}

static std::vector<Bytes> ReadIds(IMAPIFolder* folder) { return ReadTableIds(Contents(folder).Get()); }

static std::string Encode(const Bytes& bytes)
{
    constexpr char digits[] = "0123456789ABCDEF";
    std::string text;
    text.reserve(bytes.size() * 2);
    for (BYTE value : bytes) { text += digits[value >> 4]; text += digits[value & 15]; }
    return text;
}

static void WriteNewManifest(const wchar_t* path, const std::string& data)
{
    struct File
    {
        HANDLE handle;
        ~File() { if (handle != INVALID_HANDLE_VALUE) CloseHandle(handle); }
    } file{CreateFileW(path, GENERIC_WRITE, FILE_SHARE_READ, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr)};
    if (file.handle == INVALID_HANDLE_VALUE) throw std::runtime_error("Could not create the move manifest. No move was started.");
    DWORD written = 0;
    if (data.size() > MAXDWORD || !WriteFile(file.handle, data.data(), static_cast<DWORD>(data.size()), &written, nullptr) ||
        written != data.size() || !FlushFileBuffers(file.handle))
        throw std::runtime_error("Could not save the move manifest. No move was started.");
}

static void WriteManifest(const wchar_t* path, const Bytes& store, const Bytes& source, const Bytes& destination,
    const std::vector<Bytes>& messages)
{
    std::string data = "Store: " + Encode(store) + "\nSource: " + Encode(source) + "\nDestination: " + Encode(destination) + "\n";
    for (const auto& id : messages) data += Encode(id) + "\n";
    WriteNewManifest(path, data);
}

static Bytes DecodeAscii(const std::string& value) { return Decode(std::wstring(value.begin(), value.end())); }

struct VerifiedItem
{
    Bytes id;
    Bytes folder;
    long long modifiedSeconds;
    bool unread;
};

static VerifiedItem ReadVerifiedItem(std::istream& request, const Bytes* source = nullptr)
{
    std::string id, folder;
    long long modified = 0;
    int unread = -1;
    if (!(request >> id) || (!source && !(request >> folder)) || !(request >> modified >> unread) || (unread != 0 && unread != 1))
        throw std::runtime_error("A selected message has an invalid verification record.");
    return {DecodeAscii(id), source ? *source : DecodeAscii(folder), modified, unread != 0};
}

static bool CheckMessage(IMsgStore* store, Bytes& id, Bytes& folder, const VerifiedItem* expected = nullptr)
{
    ULONG type = 0;
    ComPtr<IUnknown> object;
    RequireOk(store->OpenEntry(static_cast<ULONG>(id.size()), EntryId(id), nullptr, 0, &type, object.GetAddressOf()), "Open selected message");
    if (type != MAPI_MESSAGE) return false;
    ComPtr<IMAPIProp> message;
    RequireOk(object->QueryInterface(IID_IMAPIProp, reinterpret_cast<void**>(message.GetAddressOf())), "Open message properties");
    SizedSPropTagArray(3, tags) = {expected ? 3u : 1u, {PR_PARENT_ENTRYID, PR_LAST_MODIFICATION_TIME, PR_MESSAGE_FLAGS}};
    struct Properties { LPSPropValue data = nullptr; ~Properties() { if (data) MAPIFreeBuffer(data); } } properties;
    ULONG count = 0;
    RequireOk(message->GetProps(reinterpret_cast<LPSPropTagArray>(&tags), 0, &count, &properties.data), "Read message properties");
    if (count != tags.cValues || !properties.data || properties.data[0].ulPropTag != PR_PARENT_ENTRYID) return false;
    const auto& parent = properties.data[0].Value.bin;
    ULONG same = 0;
    RequireOk(store->CompareEntryIDs(parent.cb, reinterpret_cast<LPENTRYID>(parent.lpb), static_cast<ULONG>(folder.size()),
        EntryId(folder), 0, &same), "Compare message folder");
    if (!same || !expected) return same != 0;
    if (properties.data[1].ulPropTag != PR_LAST_MODIFICATION_TIME || properties.data[2].ulPropTag != PR_MESSAGE_FLAGS) return false;
    const auto stamp = properties.data[1].Value.ft;
    const auto fileTime = (static_cast<unsigned long long>(stamp.dwHighDateTime) << 32) | stamp.dwLowDateTime;
    constexpr long long secondsToUnixEpoch = 11644473600LL;
    const auto modified = static_cast<long long>(fileTime / 10000000ULL) - secondsToUnixEpoch;
    const bool unread = (properties.data[2].Value.l & MSGFLAG_READ) == 0;
    return modified == expected->modifiedSeconds && unread == expected->unread;
}

static void MoveSelected(IMsgStore* store, const std::string& line, bool locationsOnly)
{
    std::istringstream request(line);
    std::string sourceToken, destinationToken;
    size_t count = 0;
    if (!(request >> sourceToken >> destinationToken >> count) || count == 0 || count > 64)
        throw std::runtime_error("The selected-move batch is invalid.");
    auto sourceId = DecodeAscii(sourceToken);
    auto destinationId = DecodeAscii(destinationToken);
    ULONG same = 0;
    RequireOk(store->CompareEntryIDs(static_cast<ULONG>(sourceId.size()), EntryId(sourceId),
        static_cast<ULONG>(destinationId.size()), EntryId(destinationId), 0, &same), "Compare move folders");
    if (same) throw std::runtime_error("Choose different source and destination folders.");
    std::vector<VerifiedItem> copies, keepers;
    std::set<Bytes> selected;
    for (size_t index = 0; index < count; ++index)
    {
        auto copy = ReadVerifiedItem(request, &sourceId);
        if (!selected.insert(copy.id).second) throw std::runtime_error("A message was selected more than once.");
        copies.push_back(std::move(copy));
        keepers.push_back(ReadVerifiedItem(request));
    }
    std::string extra;
    if (request >> extra) throw std::runtime_error("The selected-move batch has unexpected data.");
    auto source = OpenFolder(store, sourceId, MAPI_MODIFY);
    auto destination = OpenFolder(store, destinationId, MAPI_MODIFY);
    std::vector<SBinary> entries;
    for (size_t index = 0; index < count; ++index)
    {
        auto& copy = copies[index];
        auto& keeper = keepers[index];
        if (selected.count(keeper.id) || !CheckMessage(store, copy.id, copy.folder, locationsOnly ? nullptr : &copy) ||
            !CheckMessage(store, keeper.id, keeper.folder, locationsOnly ? nullptr : &keeper))
            throw std::runtime_error(locationsOnly ? "A selected copy or its keeper left its expected folder. Scan again." :
                "A selected copy or retained message changed just before the batch. Scan again.");
        entries.push_back({static_cast<ULONG>(copy.id.size()), copy.id.data()});
    }
    ENTRYLIST messages{static_cast<ULONG>(entries.size()), entries.data()};
    std::cout << "STARTED" << std::endl;
    const auto result = source->CopyMessages(&messages, nullptr, destination.Get(), 0, nullptr, MESSAGE_MOVE);
    std::ostringstream confirmed;
    for (auto& copy : copies)
    {
        try { if (CheckMessage(store, copy.id, destinationId)) confirmed << ' ' << Encode(copy.id); }
        catch (const std::exception&) { /* A missing readback is uncertain, even when MAPI returned success. */ }
    }
    std::cout << "RESULT " << std::hex << static_cast<unsigned long>(result) << confirmed.str() << std::endl;
}

static int RunSelected(IMsgStore* store, bool locationsOnly)
{
    std::cout << "READY" << std::endl;
    for (std::string line; std::getline(std::cin, line);)
    {
        try { MoveSelected(store, line, locationsOnly); }
        catch (const std::exception& error) { std::cout << "REJECT " << error.what() << std::endl; }
    }
    return 0;
}

#include "EmptyContents.h"
#include "ReadMessageParts.h"

int wmain(int argc, wchar_t** argv)
{
    try
    {
        const bool selectedLocations = argc == 4 && wcscmp(argv[1], L"selected-location") == 0;
        const bool selected = selectedLocations || (argc == 4 && wcscmp(argv[1], L"selected") == 0);
        const bool read = argc == 4 && wcscmp(argv[1], L"read-parts") == 0;
        const bool preview = argc == 6 && wcscmp(argv[1], L"preview") == 0;
        const bool move = argc == 9 && wcscmp(argv[1], L"move") == 0;
        const bool copy = argc == 9 && wcscmp(argv[1], L"copy") == 0;
        const bool emptyPreview = argc == 5 && wcscmp(argv[1], L"empty-preview") == 0;
        const bool emptyToTrash = argc == 8 && wcscmp(argv[1], L"empty-to-trash") == 0;
        const bool emptyPermanent = argc == 6 && wcscmp(argv[1], L"empty-permanent") == 0;
        if (!preview && !move && !copy && !selected && !read && !emptyPreview && !emptyToTrash && !emptyPermanent)
            throw std::runtime_error("Invalid folder operation.");
        if (!*argv[2]) throw std::runtime_error("An Outlook profile is required.");
        auto storeId = Decode(argv[3]);
        MapiLifetime mapi;
        PrivateMapiSession session;
        RequireOk(MAPILogonEx(0, argv[2], nullptr, MAPI_EXTENDED | MAPI_UNICODE | MAPI_NEW_SESSION | MAPI_NO_MAIL,
            session.handle.GetAddressOf()), "MAPILogonEx");
        ComPtr<IMsgStore> store;
        RequireOk(session.handle->OpenMsgStore(0, static_cast<ULONG>(storeId.size()), EntryId(storeId), nullptr,
            MDB_NO_DIALOG | (read ? MDB_NO_MAIL : preview || emptyPreview ? 0 : MDB_WRITE), store.GetAddressOf()), "OpenMsgStore");
        if (read) return scan::Run(store.Get());
        if (selected) return RunSelected(store.Get(), selectedLocations);
        auto sourceId = Decode(argv[4]);
        if (emptyPreview || emptyToTrash || emptyPermanent)
            return RunEmptyContents(store.Get(), storeId, sourceId, argv, emptyPreview, emptyPermanent);
        auto destinationId = Decode(argv[5]);
        if (sourceId == destinationId) throw std::runtime_error("Choose different source and destination folders.");
        const ULONG access = preview ? 0 : MAPI_MODIFY;
        auto source = OpenFolder(store.Get(), sourceId, access);
        auto destination = OpenFolder(store.Get(), destinationId, access);
        const auto sourceCount = Count(source.Get());
        const auto destinationCount = Count(destination.Get());
        if (preview)
        {
            printf("%lu %lu\n", sourceCount, destinationCount);
            return 0;
        }

        if (sourceCount != std::stoul(argv[6]) || destinationCount != std::stoul(argv[7]))
            throw std::runtime_error("Folder counts changed after review. Preview the move again.");
        auto ids = ReadIds(source.Get());
        if (ids.empty() || ids.size() != sourceCount || Count(source.Get()) != sourceCount || Count(destination.Get()) != destinationCount)
            throw std::runtime_error("Folder contents changed after review. Preview the move again.");
        std::vector<SBinary> entries;
        entries.reserve(ids.size());
        for (auto& id : ids) entries.push_back({static_cast<ULONG>(id.size()), id.data()});
        ENTRYLIST messages{static_cast<ULONG>(entries.size()), entries.data()};
        WriteManifest(argv[8], storeId, sourceId, destinationId, ids);
        const auto status = source->CopyMessages(&messages, nullptr, destination.Get(), 0, nullptr, move ? MESSAGE_MOVE : 0);
        printf("%lu %lu\n", Count(source.Get()), Count(destination.Get()));
        RequireOk(status, "Folder contents operation (inspect folder counts before retrying)");
        return 0;
    }
    catch (const std::exception& error)
    {
        fprintf(stderr, "%s\n", error.what());
        return 1;
    }
}
