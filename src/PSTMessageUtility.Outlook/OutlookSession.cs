// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography;

using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

/// <summary>Reads existing classic-Outlook PST stores and gates writes through the configured policy.</summary>
public sealed partial class OutlookSession : IMessageReader, IMessageMover, IDisposable
	{
	private const string PROP = "http://schemas.microsoft.com/mapi/proptag/";
	private readonly ComScope _connection = new ();
	private readonly dynamic _application;
	private readonly dynamic _session;
	private readonly WritePolicy _policy;
	private readonly string _scratchRoot;
	public OutlookSession (WritePolicy policy, string scratchRoot)
		{
		this._policy = policy;
		this._scratchRoot = scratchRoot;
		try
			{
			_application = _connection.Own (ActiveOutlook.Connect ());
			_session = _connection.Own ((object)_application.Session);
			}
		catch
			{
			_connection.Dispose ();
			throw;
			}
		}
	public void Dispose () => _connection.Dispose ();

	public static void RequestExit ()
		{
		using var scope = new ComScope ();
		dynamic application = scope.Own (ActiveOutlook.Connect ());
		application.Quit ();
		}

	public IReadOnlyList<PstStore> GetPstStores ()
		{
		using var scope = new ComScope ();
		dynamic stores = scope.Own ((object)_session.Stores);
		var results = new List<PstStore> ();
		for (int i = 1; i <= (int)stores.Count; i++)
			{
			using var itemScope = new ComScope ();
			dynamic store = itemScope.Own ((object)stores.Item (i));
			string file = (string)store.FilePath ?? "";
			if (file.EndsWith (".pst", StringComparison.OrdinalIgnoreCase))
				results.Add (new ((string)store.StoreID, (string)store.DisplayName, Path.GetFullPath (file)));
			}

		PstStore[] unique = [.. results.GroupBy (s => PstPaths.Canonical (s.FilePath), StringComparer.OrdinalIgnoreCase).Select (g => g.First ())];
		return unique;
		}

	public PstStore GetStore (string storeId)
		{
		using var scope = new ComScope ();
		dynamic store = scope.Own ((object)_session.GetStoreFromID (storeId));
		string file = (string)store.FilePath ?? "";
		return !file.EndsWith (".pst", StringComparison.OrdinalIgnoreCase)
			? throw new InvalidOperationException ("Only PST stores are supported.")
			: new ((string)store.StoreID, (string)store.DisplayName, Path.GetFullPath (file));
		}

	public IReadOnlyList<PstFolder> GetFolders (string storeId)
		{
		_ = GetStore (storeId);
		using var scope = new ComScope ();
		dynamic store = scope.Own ((object)_session.GetStoreFromID (storeId));
		object root = scope.Own ((object)store.GetRootFolder ());
		string? inboxId = FindDefaultFolderId (store, 6, scope);
		var defaultOrder = new Dictionary<string, int> (StringComparer.OrdinalIgnoreCase);
		foreach (string? id in new string?[] { inboxId, FindDefaultFolderId (store, 5, scope), FindDefaultFolderId (store, 3, scope) })
			{
			if (id is not null)
				_ = defaultOrder.TryAdd (id, defaultOrder.Count);
			}

		var result = new List<PstFolder> ();
		Walk (DescribeFolder (root, null), defaultOrder, UsesAlphabeticalFolderOrder (), result, 0);
		if (OutlookFolderRules.ResolveInbox (storeId, result[0].Id, inboxId, result) is { } inbox)
			{
			result[result.IndexOf (inbox)] = inbox with
				{
				IsInbox = true
				};
			}

		return result;
		}

	public string? GetInboxId (string storeId) => GetFolders (storeId).SingleOrDefault (folder => folder.IsInbox)?.Id;

	private static string? FindDefaultFolderId (dynamic store, int folderType, ComScope scope)
		{
		try
			{
			object? folder = store.GetDefaultFolder (folderType);
			return folder is null ? null : (string)scope.Own (folder).EntryID;
			}
		catch (COMException)
			{
			return null;
			} // An archive can omit default folders.
		}

	private bool UsesAlphabeticalFolderOrder ()
		{
		using var scope = new ComScope ();
		try
			{
			object? explorer = _application.ActiveExplorer ();
			if (explorer is null)
				return false;
			dynamic window = scope.Own (explorer);
			dynamic commands = scope.Own ((object)window.CommandBars);
			return (bool)commands.GetPressedMso ("AlwaysSortFoldersAtoZ");
			}
		catch (COMException)
			{
			return false;
			}
		catch (ArgumentException)
			{
			return false;
			} // Older Outlook versions may lack this command.
		}

	private static void Walk (OutlookFolderSnapshot entry, IReadOnlyDictionary<string, int> defaultOrder,
		 bool alphabetical, List<PstFolder> result, int depth)
		{
		if (depth > 100)
			throw new InvalidOperationException ("Folder hierarchy exceeds 100 levels.");
		result.Add (entry.Folder);
		using var scope = new ComScope ();
		dynamic folder = entry.Reference;
		dynamic children = scope.Own ((object)folder.Folders);
		var siblings = new List<OutlookFolderSnapshot> ();
		for (int i = 1; i <= (int)children.Count; i++)
			{
			object child = scope.Own ((object)children.Item (i));
			siblings.Add (DescribeFolder (child, entry.Folder.Id, entry.InRssBranch));
			}

		foreach (OutlookFolderSnapshot child in OutlookFolderRules.Order (siblings, defaultOrder, alphabetical))
			Walk (child, defaultOrder, alphabetical, result, depth + 1);
		}

	private static OutlookFolderSnapshot DescribeFolder (object reference, string? parent, bool inRssBranch = false, bool readPosition = true)
		{
		dynamic folder = reference;
		using var scope = new ComScope ();
		dynamic accessor = scope.Own ((object)folder.PropertyAccessor);
		string? containerClass = Optional (accessor, "0x3613001F") as string ?? Optional (accessor, "0x3613001E") as string;
		bool rss = inRssBranch || OutlookFolderRules.IsRssClass (containerClass);
		bool mail = OutlookFolderRules.IsMailFolder ((int)folder.DefaultItemType, containerClass,
			 Optional (accessor, "0x10F4000B") is true, Optional (accessor, "0x36010003") as int?, rss);
		string? sortPosition = readPosition && Optional (accessor, "0x30200102") is byte[] { Length: > 0 } bytes
			 ? Convert.ToHexString (bytes) : null;
		string id = (string)folder.EntryID;
		return new (reference, new ((string)folder.StoreID, id, parent, (string)folder.Name, (string)folder.FolderPath, mail), sortPosition, rss);
		}

	public PstFolder GetFolder (string storeId, string folderId)
		{
		using var scope = new ComScope ();
		dynamic folder = scope.Own ((object)_session.GetFolderFromID (folderId, storeId));
		string actualStoreId = (string)folder.StoreID;
		return actualStoreId != storeId
			? throw new InvalidOperationException ("Folder belongs to another store.")
			: DescribeFolder ((object)folder, null, readPosition: false).Folder;
		}

	public (int Items, int Unread) GetCounts (PstFolder folder)
		{
		using var scope = new ComScope ();
		dynamic f = scope.Own ((object)_session.GetFolderFromID (folder.Id, folder.StoreId));
		dynamic items = scope.Own ((object)f.Items);
		return ((int)items.Count, (int)f.UnReadItemCount);
		}

	public FolderContentsPreview PreviewFolderContents (string architecture, string storeId, string sourceId, string destinationId)
		{
		PstStore store = GetStore (storeId);
		PstFolder source = GetFolder (storeId, sourceId);
		PstFolder destination = GetFolder (storeId, destinationId);
		FolderContentsMove.Validate (store, source, destination);
		string profile = (string)_session.CurrentProfileName;
		(int Source, int Destination) = FolderContentsMove.Run (architecture, profile, store, source, destination);
		return new (store, source, destination, Source, Destination);
		}

	public FolderContentsResult TransferFolderContents (string architecture, FolderContentsPreview preview, string manifestPath, bool copy)
		{
		_policy.Demand (preview.Store);
		PstStore store = GetStore (preview.Store.StoreId);
		_policy.Demand (store);
		if (!PstPaths.Equivalent (store.FilePath, preview.Store.FilePath))
			throw new InvalidOperationException ("The PST changed after review. Preview the move again.");
		PstFolder source = GetFolder (store.StoreId, preview.Source.Id);
		PstFolder destination = GetFolder (store.StoreId, preview.Destination.Id);
		FolderContentsMove.Validate (store, source, destination);
		if (!source.Path.Equals (preview.Source.Path, StringComparison.OrdinalIgnoreCase) ||
			 !destination.Path.Equals (preview.Destination.Path, StringComparison.OrdinalIgnoreCase) || preview.SourceCount <= 0)
			{
			throw new InvalidOperationException ("The folders changed or there are no items to move. Preview the move again.");
			}

		using IDisposable moveLock = LockTransfers (store);
		_ = Directory.CreateDirectory (Path.GetDirectoryName (manifestPath)!);
		string profile = (string)_session.CurrentProfileName;
		(int Source, int Destination) = FolderContentsMove.Run (architecture, profile, store, source, destination, preview, manifestPath, copy);
		return new (Source, Destination, manifestPath);
		}

	public IDisposable LockTransfers (PstStore store)
		{
		_policy.Demand (store);
		return new PstTransferLock (store.FilePath);
		}

	private sealed class PstTransferLock : IDisposable
		{
		private readonly Mutex _mutex;

		public PstTransferLock (string path)
			{
			string key = Convert.ToHexString (SHA256.HashData (System.Text.Encoding.UTF8.GetBytes (PstPaths.Canonical (path).ToUpperInvariant ())));
			_mutex = new Mutex (false, @"Local\PSTMessageUtility-FolderMove-" + key);
			try
				{
				if (!_mutex.WaitOne (0))
					throw new InvalidOperationException ("A PSTMessageUtility transfer is already running in this PST.");
				}
			catch (AbandonedMutexException) { /* This thread acquired the lock. Revalidation still precedes all writes. */ }
			catch
				{
				_mutex.Dispose ();
				throw;
				}
			}

		public void Dispose ()
			{
			_mutex.ReleaseMutex ();
			_mutex.Dispose ();
			}
		}

	public PstFolder? FindChildFolder (string storeId, string parentId, string name)
		{
		FolderRouting.Validate ([name]);
		using var scope = new ComScope ();
		dynamic parent = scope.Own ((object)_session.GetFolderFromID (parentId, storeId));
		if ((string)parent.StoreID != storeId)
			throw new InvalidOperationException ("Destination parent belongs to a different PST.");
		dynamic children = scope.Own ((object)parent.Folders);
		for (int i = 1; i <= (int)children.Count; i++)
			{
			using var childScope = new ComScope ();
			dynamic child = childScope.Own ((object)children.Item (i));
			if (string.Equals ((string)child.Name, name, StringComparison.OrdinalIgnoreCase))
				return DescribeFolder ((object)child, parentId, readPosition: false).Folder;
			}

		return null;
		}
	public PstFolder CreateChildFolder (string storeId, string parentId, string name)
		{
		_policy.Demand (GetStore (storeId));
		FolderRouting.Validate ([name]);
		if (FindChildFolder (storeId, parentId, name) is { } existing)
			return existing;
		using var scope = new ComScope ();
		dynamic parent = scope.Own ((object)_session.GetFolderFromID (parentId, storeId));
		if ((string)parent.StoreID != storeId)
			throw new InvalidOperationException ("Destination parent belongs to another PST.");
		dynamic children = scope.Own ((object)parent.Folders);
		dynamic child = scope.Own ((object)children.Add (name, 6));
		return DescribeFolder ((object)child, parentId, readPosition: false).Folder;
		}

	public IReadOnlyList<MessageMetadata> ReadMetadata (PstFolder folder, CancellationToken cancellationToken, Action<int, int>? progress = null)
		{
		using var scope = new ComScope ();
		dynamic f = scope.Own ((object)_session.GetFolderFromID (folder.Id, folder.StoreId));
		if ((string)f.StoreID != folder.StoreId)
			throw new InvalidOperationException ("Source store changed.");
		dynamic table = scope.Own ((object)f.GetTable ());
		dynamic columns = scope.Own ((object)table.Columns);
		columns.RemoveAll ();
		foreach (string name in new[] { "EntryID", "MessageClass", "Subject", PROP + "0x0C1F001F", "SentOn" })
			{
			using var columnScope = new ComScope ();
			columnScope.Own ((object)columns.Add (name));
			}

		var result = new List<MessageMetadata> ();
		// Outlook can fail to count large or changing tables. Continue reading in that case.
		int total = 0;
		if (progress is not null)
			{
			try
				{
				total = (int)table.GetRowCount ();
				}
			catch (COMException)
				{
				}
			}

		while (!(bool)table.EndOfTable)
			{
			cancellationToken.ThrowIfCancellationRequested ();
			Array batch = (Array)table.GetArray (512);
			if (batch.Rank != 2 || batch.GetLength (1) != 5)
				throw new InvalidOperationException ("Unexpected Outlook metadata table shape.");
			for (int i = 0; i < batch.GetLength (0); i++)
				{
				result.Add (new (Text (batch.GetValue (i, 0)), folder.Id, Text (batch.GetValue (i, 1)), Text (batch.GetValue (i, 2)),
					 Text (batch.GetValue (i, 3)), OomDate (batch.GetValue (i, 4))));
				}

			progress?.Invoke (result.Count, total);
			}

		return result;
		}

	public MessageContent ReadMessage (string storeId, string messageId, MatchOptions options, CancellationToken cancellationToken) =>
		ReadMessage (storeId, messageId, options, cancellationToken, null);

	private MessageContent ReadMessage (string storeId, string messageId, MatchOptions options, CancellationToken cancellationToken,
		 NativeMessagePartsReader? partsReader)
		{
		cancellationToken.ThrowIfCancellationRequested ();
		using var scope = new ComScope ();
		dynamic item = scope.Own ((object)_session.GetItemFromID (messageId, storeId));
		if ((int)item.Class != 43)
			throw new NotSupportedException ("Only MailItem messages are supported.");
		if (!(bool)item.Sent)
			throw new NotSupportedException ("Unsent messages and drafts are excluded from duplicate cleanup.");
		dynamic folder = scope.Own ((object)item.Parent);
		if ((string)folder.StoreID != storeId)
			throw new InvalidOperationException ("Message store changed.");
		string currentId = (string)item.EntryID;
		string currentFolder = (string)folder.EntryID;
		DateTimeOffset modifiedBefore = OomDate ((DateTime)item.LastModificationTime)!.Value;
		string text = (string)item.Body ?? "";
		int format = (int)item.BodyFormat;
		string html = options.Formatting && format == 2 ? (string)item.HTMLBody ?? "" : "";
		string rtf = "";
		if (options.Formatting && format == 3)
			{
			if (item.RTFBody is not byte[] data)
				throw new NotSupportedException ("RTF body bytes are unavailable.");
			rtf = Convert.ToHexString (SHA256.HashData (data));
			}

		dynamic accessor = scope.Own ((object)item.PropertyAccessor);
		string? headers = options.InternetHeaders ? Optional (accessor, "0x007D001F") as string : null;
		NativeMessageParts? native = partsReader?.TryRead (currentId, currentFolder, modifiedBefore, options, cancellationToken);
		IReadOnlyList<RecipientContent> recipients = options.Recipients ? ReadRecipients (item, native?.Recipients, cancellationToken) : [];
		IReadOnlyList<AttachmentContent> attachments = options.Attachments ? ReadAttachments (item, native?.Attachments, options, cancellationToken) : [];
		MessageState state = ReadState (item, accessor);
		DateTimeOffset modifiedAfter = OomDate ((DateTime)item.LastModificationTime)!.Value;
		return modifiedBefore != modifiedAfter
			? throw new InvalidOperationException ("Message changed while its contents were being read.")
			: new (currentId, currentFolder, (string)item.Subject ?? "", (string)item.SenderEmailAddress ?? "", (string)item.SenderName ?? "",
			 OomDate ((DateTime)item.SentOn), OomDate ((DateTime)item.ReceivedTime), modifiedAfter, (int)item.Size, format, text, html, rtf,
			 headers, recipients, attachments, state);
		}

	private static IReadOnlyList<RecipientContent> ReadRecipients (object item, IReadOnlyList<RecipientContent>? native, CancellationToken cancellationToken)
		{
		using var scope = new ComScope ();
		dynamic collection = scope.Own ((object)((dynamic)item).Recipients);
		int count = (int)collection.Count;
		if (native?.Count == count)
			return native;
		var recipients = new List<RecipientContent> ();
		for (int i = 1; i <= count; i++)
			{
			cancellationToken.ThrowIfCancellationRequested ();
			using var recipientScope = new ComScope ();
			dynamic recipient = recipientScope.Own ((object)collection.Item (i));
			recipients.Add (new ((int)recipient.Type, (string)recipient.Address ?? "", (string)recipient.Name ?? ""));
			}

		return recipients;
		}

	private IReadOnlyList<AttachmentContent> ReadAttachments (object item, IReadOnlyList<AttachmentContent>? native, MatchOptions options,
		 CancellationToken cancellationToken)
		{
		using var scope = new ComScope ();
		dynamic collection = scope.Own ((object)((dynamic)item).Attachments);
		int count = (int)collection.Count;
		if (native?.Count == count)
			return native;
		var attachments = new List<AttachmentContent> ();
		for (int i = 1; i <= count; i++)
			{
			cancellationToken.ThrowIfCancellationRequested ();
			using var attachmentScope = new ComScope ();
			dynamic attachment = attachmentScope.Own ((object)collection.Item (i));
			dynamic pa = attachmentScope.Own ((object)attachment.PropertyAccessor);
			int method = Convert.ToInt32 (pa.GetProperty (PROP + "0x37050003"), CultureInfo.InvariantCulture);
			string digest;
			if (method == 1)
				{
				if ((int)attachment.Size <= 4 * 1024 * 1024)
					{
					if (pa.GetProperty (PROP + "0x37010102") is not byte[] bytes)
						throw new NotSupportedException ("Attachment bytes are unavailable.");
					digest = Convert.ToHexString (SHA256.HashData (bytes));
					}
				else
					{
					using var scratch = new ScratchSpace (_scratchRoot);
					string file = scratch.NewPath (".bin");
					attachment.SaveAsFile (file);
					using FileStream stream = File.OpenRead (file);
					digest = Convert.ToHexString (SHA256.HashData (stream));
					}
				}
			else if (method == 5)
				{
				using var scratch = new ScratchSpace (_scratchRoot);
				string file = scratch.NewPath (".msg");
				attachment.SaveAsFile (file); // Exports a copy; never saves or changes the Outlook item.
				digest = EmbeddedMessageReader.FingerprintFile (file, options, cancellationToken);
				}
			else
				{
				throw new NotSupportedException ($"Attachment method {method} is unsupported; external references were not accessed.");
				}

			attachments.Add (new ((string)attachment.FileName ?? "", digest,
				 Convert.ToString (Optional (pa, "0x3712001F"), CultureInfo.InvariantCulture) ?? "",
				 Convert.ToString (Optional (pa, "0x370E001F"), CultureInfo.InvariantCulture) ?? "", method,
				 Optional (pa, "0x7FFE000B") is true,
				 Optional (pa, "0x370B0003") is int position ? position : -1));
			}

		return attachments;
		}

	private static MessageState ReadState (dynamic item, dynamic accessor)
		{
		// Missing optional last-action/category properties are normal. Any other status read failure marks this item review-only.
		try
			{
			object? categories = OptionalNamed (accessor, "http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/Keywords");
			string[] categoryValues = categories is Array list ? [.. list.Cast<object> ().Select (Convert.ToString).Where (s => !string.IsNullOrEmpty (s)).Select (s => s!)]
				 : string.IsNullOrEmpty ((string)item.Categories) ? [] : ((string)item.Categories).Split (CultureInfo.CurrentCulture.TextInfo.ListSeparator, StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
			object? verb = Optional (accessor, "0x10810003");
			object? verbTime = Optional (accessor, "0x10820040");
			return new ((bool)item.UnRead, categoryValues, (int)item.FlagStatus, (string)item.FlagRequest ?? "", (bool)item.IsMarkedAsTask,
				 OomDate ((DateTime)item.TaskStartDate), OomDate ((DateTime)item.TaskDueDate), OomDate ((DateTime)item.TaskCompletedDate),
				 (bool)item.ReminderSet, OomDate ((DateTime)item.ReminderTime), verb is int v ? v : null,
				 verbTime is DateTime t ? new DateTimeOffset (DateTime.SpecifyKind (t, DateTimeKind.Utc)) : null,
				 (int)item.Importance, (int)item.Sensitivity);
			}
		catch (COMException)
			{
			return MessageState.Empty with
				{
				Complete = false
				};
			}
		}

	public ReviewedMessage ReadCurrent (string storeId, string messageId, MatchOptions options, CancellationToken cancellationToken)
		 => ContentMatching.Review (ReadMessage (storeId, messageId, options, cancellationToken), options);

	public ISelectedMessageMover? OpenSelectedMessageMover (PstStore approved) => OpenSelectedMessageMover (approved, locationsOnly: false);

	private ISelectedMessageMover? OpenSelectedMessageMover (PstStore approved, bool locationsOnly)
		{
		_policy.Demand (approved);
		PstStore actual = GetStore (approved.StoreId);
		_policy.Demand (actual);
		if (!PstPaths.Equivalent (approved.FilePath, actual.FilePath))
			throw new InvalidOperationException ("PST identity changed before opening the selected-message mover.");
		string? architecture = SelectedMessageMover.GetArchitecture ();
		if (architecture is null)
			return null;
		string helper = FolderContentsMove.HelperPath (architecture);
		return File.Exists (helper) ? new SelectedMessageMover (helper, (string)_session.CurrentProfileName, actual.StoreId, locationsOnly) : null;
		}

	public string Move (string storeId, string messageId, string destinationFolderId)
		{
		// Defense in depth: even callers bypassing the coordinator cannot move a protected PST.
		_policy.Demand (GetStore (storeId));
		PstFolder destinationInfo = GetFolder (storeId, destinationFolderId);
		if (!destinationInfo.CanContainMail)
			throw new InvalidOperationException ("Destination cannot contain mail.");
		using var scope = new ComScope ();
		dynamic item = scope.Own ((object)_session.GetItemFromID (messageId, storeId));
		dynamic parent = scope.Own ((object)item.Parent);
		if ((string)parent.StoreID != storeId || (string)parent.EntryID == destinationFolderId)
			throw new InvalidOperationException ("Move source is invalid.");
		dynamic destination = scope.Own ((object)_session.GetFolderFromID (destinationFolderId, storeId));
		dynamic moved = scope.Own ((object)item.Move (destination));
		return (string)moved.EntryID;
		}

	public bool IsInFolder (string storeId, string messageId, string folderId)
		{
		using var scope = new ComScope ();
		dynamic item = scope.Own ((object)_session.GetItemFromID (messageId, storeId));
		dynamic parent = scope.Own ((object)item.Parent);
		return (string)parent.StoreID == storeId && (string)parent.EntryID == folderId;
		}

	public string? GetSubjectInFolder (string storeId, string messageId, string folderId)
		{
		using var scope = new ComScope ();
		dynamic item = scope.Own ((object)_session.GetItemFromID (messageId, storeId));
		dynamic parent = scope.Own ((object)item.Parent);
		return (string)parent.StoreID == storeId && (string)parent.EntryID == folderId ? (string)item.Subject ?? "" : null;
		}

	private static string Text (object? value) => value as string ?? "";
	private static DateTimeOffset? OomDate (object? value) => value is not DateTime date || date.Year >= 4400 ? null : (DateTimeOffset?)new DateTimeOffset (date.ToUniversalTime ());
	private static object? Optional (dynamic accessor, string tag) => OptionalNamed (accessor, PROP + tag);
	private static object? OptionalNamed (dynamic accessor, string name)
		{
		try
			{
			return accessor.GetProperty (name);
			}
		catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x8004010F))
			{
			return null;
			}
		}
	}
