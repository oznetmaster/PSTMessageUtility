// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Diagnostics;
using System.Globalization;
using System.Text;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

public sealed record FolderEmptyPreview(PstStore Store, PstFolder Source, PstFolder? DeletedItems, string RecoveryName,
    bool Permanent, int DirectItems, int TotalItems, int Subfolders, string Snapshot)
{
    public string? RecoveryPath => DeletedItems is null ? null : DeletedItems.Path + "\\" + RecoveryName;
    public bool HasContents => TotalItems > 0 || Subfolders > 0;
}

public sealed partial class OutlookSession
{
    public FolderEmptyPreview PreviewEmptyContents(string architecture, string storeId, string sourceId, bool permanent)
    {
        var store = GetStore(storeId);
        var (source, trash) = ResolveEmptyFolders(store, sourceId, permanent);
        var response = RunEmptyHelper(architecture, store, source, ["empty-preview"]);
        int line = response.IndexOf('\n');
        string[] counts = line < 0 ? [] : response[..line].Split(' ');
        if (counts.Length != 3 || !int.TryParse(counts[0], NumberStyles.None, CultureInfo.InvariantCulture, out int direct) ||
            !int.TryParse(counts[1], NumberStyles.None, CultureInfo.InvariantCulture, out int total) ||
            !int.TryParse(counts[2], NumberStyles.None, CultureInfo.InvariantCulture, out int folders) || direct > total ||
            !response.AsSpan(line + 1).StartsWith("F ", StringComparison.Ordinal))
            throw new InvalidOperationException("The MAPI helper returned an invalid folder inventory.");
        string name = permanent ? "" : $"Emptied {DateTime.UtcNow:yyyy-MM-dd HHmmss} {Guid.NewGuid().ToString("N")[..8]}";
        return new(store, source, trash, name, permanent, direct, total, folders, response[(line + 1)..]);
    }

    public void EmptyContents(string architecture, FolderEmptyPreview approved, string manifest)
    {
        policy.Demand(approved.Store);
        var store = GetStore(approved.Store.StoreId);
        policy.Demand(store);
        if (!approved.HasContents || !PstPaths.Equivalent(approved.Store.FilePath, store.FilePath))
            throw new InvalidOperationException("The PST or folder changed. Preview again.");
        using var transferLock = LockTransfers(store);
        var (source, trash) = ResolveEmptyFolders(store, approved.Source.Id, approved.Permanent);
        if (!approved.Permanent && trash is null)
            throw new InvalidOperationException("A Deleted Items recovery folder is unavailable. Preview again.");
        if (!source.Path.Equals(approved.Source.Path, StringComparison.OrdinalIgnoreCase) || trash?.Id != approved.DeletedItems?.Id ||
            !string.Equals(trash?.Path, approved.DeletedItems?.Path, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("The source or Deleted Items folder changed. Preview again.");
        Directory.CreateDirectory(Path.GetDirectoryName(manifest)!);
        string[] operation = approved.Permanent ? ["empty-permanent", manifest]
            : ["empty-to-trash", trash!.Id, approved.RecoveryName, manifest];
        if (RunEmptyHelper(architecture, store, source, operation, approved.Snapshot) != "EMPTY\n")
            throw new InvalidOperationException("The MAPI helper did not confirm that the folder was emptied.");
    }

    private (PstFolder Source, PstFolder? Trash) ResolveEmptyFolders(PstStore store, string sourceId, bool permanent)
    {
        var source = GetFolder(store.StoreId, sourceId);
        using var scope = new ComScope();
        dynamic outlookStore = scope.Own((object)session.GetStoreFromID(store.StoreId));
        dynamic root = scope.Own((object)outlookStore.GetRootFolder());
        if (!source.CanContainMail || source.Id.Equals((string)root.EntryID, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("Choose a mail folder below the PST root.");
        if (permanent) return (source, null);
        string? deletedId = FindDefaultFolderId(outlookStore, 3, scope);
        if (deletedId is null) return (source, null);
        var trash = GetFolder(store.StoreId, deletedId);
        if (FolderRouting.ContainsFolder(source, trash.Id, trash.Path))
            return (source, null);
        return (source, trash);
    }

    private string RunEmptyHelper(string architecture, PstStore store, PstFolder source, string[] operation, string? snapshot = null)
    {
        string helper = FolderContentsMove.HelperPath(architecture);
        if (!File.Exists(helper)) throw new InvalidOperationException("The native MAPI helper is missing. Reinstall PSTMessageUtility.");
        var start = new ProcessStartInfo(helper)
        {
            UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true,
            RedirectStandardInput = snapshot is not null
        };
        if (snapshot is not null) start.StandardInputEncoding = new UTF8Encoding(false);
        foreach (string arg in new[] { operation[0], (string)session.CurrentProfileName, store.StoreId, source.Id }.Concat(operation.Skip(1)))
            start.ArgumentList.Add(arg);
        using var process = Process.Start(start) ?? throw new InvalidOperationException("Could not start the MAPI helper.");
        var output = process.StandardOutput.ReadToEndAsync();
        var error = process.StandardError.ReadToEndAsync();
        if (snapshot is not null)
        {
            try { process.StandardInput.Write(snapshot); }
            catch (IOException) { /* The helper can reject stale folder access before reading the inventory. */ }
            finally { try { process.StandardInput.Dispose(); } catch (IOException) { } }
        }
        process.WaitForExit();
        if (process.ExitCode != 0)
            throw new InvalidOperationException($"Folder operation failed. {error.GetAwaiter().GetResult().Trim()}");
        return output.GetAwaiter().GetResult().Replace("\r\n", "\n", StringComparison.Ordinal);
    }
}
