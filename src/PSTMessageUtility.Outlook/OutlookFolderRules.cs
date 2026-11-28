// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

internal sealed record OutlookFolderSnapshot (object Reference, PstFolder Folder, string? SortPosition, bool InRssBranch);

internal static class OutlookFolderRules
	{
	internal static PstFolder? FindArchiveInbox (string rootId, IEnumerable<PstFolder> folders)
		{
		PstFolder[] inboxes = [.. folders.Where (folder => folder.ParentId == rootId && folder.CanContainMail &&
			folder.Name.Trim ().Equals ("Inbox", StringComparison.OrdinalIgnoreCase)).Take (2)];
		return inboxes.Length == 1 ? inboxes[0] : null;
		}

	internal static PstFolder? ResolveInbox (string storeId, string rootId, string? designatedId, IEnumerable<PstFolder> folders)
		{
		PstFolder[] eligible = [.. folders.Where (folder => folder.CanContainMail && folder.Id != rootId &&
			folder.StoreId.Equals (storeId, StringComparison.OrdinalIgnoreCase))];
		return eligible.FirstOrDefault (folder => folder.Id.Equals (designatedId, StringComparison.OrdinalIgnoreCase))
			?? FindArchiveInbox (rootId, eligible);
		}

	internal static bool IsRssClass (string? containerClass) =>
		 string.Equals (containerClass, "IPF.Note.OutlookHomepage", StringComparison.OrdinalIgnoreCase) ||
		 containerClass?.StartsWith ("IPF.Note.OutlookHomepage.", StringComparison.OrdinalIgnoreCase) == true;

	internal static bool IsMailFolder (int defaultItemType, string? containerClass, bool hidden, int? folderType, bool inRssBranch) =>
		 defaultItemType == 0 && !hidden && folderType != 2 && !inRssBranch && !IsRssClass (containerClass) &&
		 (string.IsNullOrEmpty (containerClass) || containerClass.Equals ("IPF.Note", StringComparison.OrdinalIgnoreCase) ||
			  containerClass.StartsWith ("IPF.Note.", StringComparison.OrdinalIgnoreCase) ||
			  containerClass.Equals ("IPF.Imap", StringComparison.OrdinalIgnoreCase));

	internal static IEnumerable<OutlookFolderSnapshot> Order (IEnumerable<OutlookFolderSnapshot> siblings,
		 IReadOnlyDictionary<string, int> defaultOrder, bool alphabetical)
		{
		StringComparer names = StringComparer.CurrentCultureIgnoreCase;
		if (alphabetical)
			return siblings.OrderBy (entry => entry.Folder.Name, names);

		// Hex encoding preserves the bytewise order of Outlook's binary sort positions.
		return siblings.OrderBy (entry => entry.SortPosition is null)
			 .ThenBy (entry => entry.SortPosition, StringComparer.Ordinal)
			 .ThenBy (entry => entry.SortPosition is null ? defaultOrder.GetValueOrDefault (entry.Folder.Id, int.MaxValue) : 0)
			 .ThenBy (entry => entry.Folder.Name, names);
		}
	}