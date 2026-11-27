// Copyright (c) 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

#pragma once
#include <algorithm>
#include <iterator>

struct EmptyFolderInventory
{
    Bytes id;
    std::vector<Bytes> items;
    std::vector<EmptyFolderInventory> children;
};

static ULONG EmptyFolderType(IMAPIFolder* folder)
{
    SizedSPropTagArray(1, tags) = {1, { PR_FOLDER_TYPE }};
    struct Properties { LPSPropValue data = nullptr; ~Properties() { if (data) MAPIFreeBuffer(data); } } props;
    ULONG count = 0;
    RequireOk(folder->GetProps(reinterpret_cast<LPSPropTagArray>(&tags), 0, &count, &props.data), "Read folder type");
    if (count != 1 || !props.data || props.data[0].ulPropTag != PR_FOLDER_TYPE)
        throw std::runtime_error("Could not identify the folder type.");
    return static_cast<ULONG>(props.data[0].Value.l);
}

static std::vector<Bytes> ReadChildren(IMAPIFolder* folder)
{
    ComPtr<IMAPITable> table;
    RequireOk(folder->GetHierarchyTable(0, table.GetAddressOf()), "Read subfolders");
    auto ids = ReadTableIds(table.Get());
    std::sort(ids.begin(), ids.end());
    return ids;
}

static EmptyFolderInventory Inventory(IMsgStore* store, Bytes id, IMAPIFolder* folder, unsigned int depth = 0)
{
    if (depth > 100) throw std::runtime_error("The folder tree exceeds the supported depth.");
    EmptyFolderInventory result{std::move(id), {}, {}};
    if (EmptyFolderType(folder) == FOLDER_SEARCH) return result;
    result.items = ReadIds(folder);
    std::sort(result.items.begin(), result.items.end());
    for (auto& childId : ReadChildren(folder))
    {
        auto child = OpenFolder(store, childId, 0);
        result.children.push_back(Inventory(store, childId, child.Get(), depth + 1));
    }
    return result;
}

struct EmptyFolderCounts { size_t items = 0; size_t folders = 0; };

static EmptyFolderCounts DescribeInventory(const EmptyFolderInventory& entry, std::string& snapshot)
{
    snapshot += "F " + Encode(entry.id) + "\n";
    for (const auto& item : entry.items) snapshot += "I " + Encode(item) + "\n";
    EmptyFolderCounts count{entry.items.size(), 0};
    for (const auto& child : entry.children)
    {
        auto nested = DescribeInventory(child, snapshot);
        count.items += nested.items;
        count.folders += nested.folders + 1;
    }
    snapshot += "E\n";
    return count;
}

static bool IncludesFolder(const EmptyFolderInventory& entry, const Bytes& id)
{
    return entry.id == id || std::any_of(entry.children.begin(), entry.children.end(),
        [&](const EmptyFolderInventory& child) { return IncludesFolder(child, id); });
}

static int RunEmptyContents(IMsgStore* store, Bytes& storeId, Bytes& sourceId, wchar_t** argv, bool preview, bool permanent)
{
    auto source = OpenFolder(store, sourceId, preview ? 0 : MAPI_MODIFY);
    if (EmptyFolderType(source.Get()) != FOLDER_GENERIC) throw std::runtime_error("Choose an ordinary folder in the PST.");
    auto inventory = Inventory(store, sourceId, source.Get());
    std::string snapshot;
    auto counts = DescribeInventory(inventory, snapshot);
    if (preview)
    {
        std::cout << inventory.items.size() << ' ' << counts.items << ' ' << counts.folders << '\n' << snapshot;
        return 0;
    }

    const std::string approved{std::istreambuf_iterator<char>(std::cin), std::istreambuf_iterator<char>()};
    if (snapshot != approved || (counts.items == 0 && counts.folders == 0))
        throw std::runtime_error("Folder contents changed after review. Preview again.");

    // The PST provider accepts the hard-delete flag for messages.
    constexpr ULONG hardDelete = 0x00000010;
    ComPtr<IMAPIFolder> recovery;
    if (permanent)
    {
        WriteNewManifest(argv[5], "Mode: Permanent\nStore: " + Encode(storeId) + "\n" + snapshot);
    }
    else
    {
        auto trashId = Decode(argv[5]);
        if (IncludesFolder(inventory, trashId)) throw std::runtime_error("Deleted Items is inside the source folder.");
        auto trash = OpenFolder(store, trashId, MAPI_MODIFY);
        std::wstring recoveryName = argv[6];
        if (recoveryName.empty() || recoveryName.find_first_not_of(L"- 0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz") != std::wstring::npos)
            throw std::runtime_error("Invalid recovery folder name.");
        std::string name;
        for (wchar_t character : recoveryName) name.push_back(static_cast<char>(character));
        WriteNewManifest(argv[7], "Mode: Recovery\nStore: " + Encode(storeId) + "\nDeleted Items: " + Encode(trashId) + "\nRecovery folder: " + name + "\n" + snapshot);
        RequireOk(trash->CreateFolder(FOLDER_GENERIC, recoveryName.data(), nullptr, &IID_IMAPIFolder,
            MAPI_UNICODE, recovery.GetAddressOf()), "Create recovery folder");
    }

    if (!inventory.items.empty())
    {
        std::vector<SBinary> entries;
        for (auto& id : inventory.items) entries.push_back({static_cast<ULONG>(id.size()), id.data()});
        ENTRYLIST messages{static_cast<ULONG>(entries.size()), entries.data()};
        if (permanent) RequireOk(source->DeleteMessages(&messages, 0, nullptr, hardDelete), "Permanently delete direct items");
        else RequireOk(source->CopyMessages(&messages, nullptr, recovery.Get(), 0, nullptr, MESSAGE_MOVE), "Move direct items to Deleted Items");
    }
    for (auto& child : inventory.children)
    {
        auto currentFolder = OpenFolder(store, child.id, 0);
        std::string current, prior;
        DescribeInventory(Inventory(store, child.id, currentFolder.Get()), current);
        DescribeInventory(child, prior);
        if (current != prior) throw std::runtime_error("A subfolder changed during the operation. Review the folder and manifest.");
        currentFolder.Reset();
        const ULONG size = static_cast<ULONG>(child.id.size());
        // The PST provider deletes folders directly. Passing the message hard-delete flag returns MAPI_E_UNKNOWN_FLAGS.
        if (permanent) RequireOk(source->DeleteFolder(size, EntryId(child.id), 0, nullptr, DEL_FOLDERS | DEL_MESSAGES),
            "Permanently delete subfolder");
        else RequireOk(source->CopyFolder(size, EntryId(child.id), nullptr, recovery.Get(), nullptr, 0, nullptr, FOLDER_MOVE | COPY_SUBFOLDERS),
            "Move subfolder to Deleted Items");
    }
    if (Count(source.Get()) != 0 || !ReadChildren(source.Get()).empty())
        throw std::runtime_error("Some items or subfolders remain in the source. Review the folder and manifest.");
    if (!permanent)
    {
        std::string recoverySnapshot;
        auto recovered = DescribeInventory(Inventory(store, {}, recovery.Get()), recoverySnapshot);
        if (recovered.items != counts.items || recovered.folders != counts.folders)
            throw std::runtime_error("Recovery counts differ from the preview. Review the recovery folder and manifest.");
    }
    std::cout << "EMPTY\n";
    return 0;
}
