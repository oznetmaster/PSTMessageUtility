// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

namespace PSTMessageUtility.Core;

public sealed record PstStore (string StoreId, string Name, string FilePath);
public sealed record PstFolder (string StoreId, string Id, string? ParentId, string Name, string Path, bool CanContainMail, bool IsInbox = false);
public sealed record MatchOptions (bool Recipients = true, bool Attachments = true, bool SentTime = true,
	 bool SenderName = false, bool InternetHeaders = false, bool Formatting = true);
public sealed record ScanRequest (PstStore Store, IReadOnlyList<PstFolder> Folders, string? DestinationFolderId, MatchOptions Options,
	 bool AcrossFolders = false);
public sealed record MessageMetadata (string Id, string FolderId, string MessageClass, string Subject, string Sender, DateTimeOffset? SentUtc);
public sealed record RecipientContent (int Type, string Address, string Name);
public sealed record AttachmentContent (string Name, string Digest, string ContentId, string MimeType, int Method,
	 bool Hidden = false, int RenderingPosition = -1);
public sealed record MessageState (bool Unread, string[] Categories, int FlagStatus, string FlagRequest,
	 bool MarkedAsTask, DateTimeOffset? TaskStartUtc, DateTimeOffset? TaskDueUtc, DateTimeOffset? TaskCompletedUtc,
	 bool ReminderSet, DateTimeOffset? ReminderUtc, int? LastVerb, DateTimeOffset? LastVerbUtc,
	 int Importance, int Sensitivity, bool Complete = true)
	{
	public static MessageState Empty { get; } = new (false, [], 0, "", false, null, null, null, false, null, null, null, 1, 0);
	public string FlagDescription => FlagStatus switch { 0 => "None", 1 => "Completed", 2 => "Flagged", _ => $"Other ({FlagStatus})" };
	public string LastAction => LastVerb switch { null => "Not recorded", 0 => "Open", 102 => "Replied", 103 => "Replied to all", 104 => "Forwarded", _ => $"Other ({LastVerb})" };
	public string CategoryDescription => Categories.Length == 0 ? "None" : string.Join (", ", Categories);
	}
public sealed record MessageContent (string Id, string FolderId, string Subject, string Sender, string SenderName,
	 DateTimeOffset? SentUtc, DateTimeOffset? ReceivedUtc, DateTimeOffset ModifiedUtc, long SizeBytes,
	 int BodyFormat, string TextBody, string HtmlBody, string RtfDigest, string? Headers,
	 IReadOnlyList<RecipientContent> Recipients, IReadOnlyList<AttachmentContent> Attachments, MessageState State);
public sealed record ReviewedMessage (string Id, string FolderId, string Subject, string Sender, DateTimeOffset? SentUtc,
	 DateTimeOffset? ReceivedUtc, DateTimeOffset ModifiedUtc, long SizeBytes, string ContentHash, string StateHash,
	 MessageState State);
public sealed record DuplicateGroup (string FolderId, string FolderPath, string ContentHash, IReadOnlyList<ReviewedMessage> Messages,
	 string SuggestedKeeperId)
	{
	public ReviewedMessage Keeper => Messages.Single (m => m.Id == SuggestedKeeperId);
	public bool HasStatusDifferences => Messages.Select (m => m.StateHash).Distinct (StringComparer.Ordinal).Skip (1).Any ();
	}
public sealed record ScanIssue (string FolderPath, string? MessageId, string Reason);
public sealed record ScanProgress (string Phase, string Folder, int MetadataItems, int CandidateItems, int CheckedItems, double Fraction);
public sealed record ScanResult (Guid Id, PstStore Store, MatchOptions Options, string? ExcludedDestinationId,
	 DateTimeOffset StartedUtc, DateTimeOffset FinishedUtc, int MetadataItems, int MailItems, int CandidateItems, int VerifiedItems,
	 int ExcludedFolderCount, bool Cancelled, IReadOnlyList<DuplicateGroup> Groups, IReadOnlyList<ScanIssue> Issues,
	 IReadOnlyDictionary<string, string>? CrossFolderPaths = null, string? InboxFolderId = null)
	{
	public bool IsCrossFolder => CrossFolderPaths is not null;
	public int ExtraCopies => Groups.Sum (g => g.Messages.Count - 1);
	public double Seconds => (FinishedUtc - StartedUtc).TotalSeconds;

	public string MatchScope (DuplicateGroup group)
		{
		if (InboxFolderId is null)
			return "Across folders";
		int inInbox = group.Messages.Count (message => message.FolderId == InboxFolderId);
		return inInbox == 0 ? "Other folders" : inInbox == group.Messages.Count ? "Inbox only" : "Inbox + another folder";
		}
	}

public interface IMessageReader
	{
	IReadOnlyList<MessageMetadata> ReadMetadata (PstFolder folder, CancellationToken cancellationToken, Action<int, int>? progress = null);
	MessageContent ReadMessage (string storeId, string messageId, MatchOptions options, CancellationToken cancellationToken);
	}
public interface IMessageMover
	{
	PstStore GetStore (string storeId);
	string? GetInboxId (string storeId);
	PstFolder GetFolder (string storeId, string folderId);
	PstFolder? FindChildFolder (string storeId, string parentId, string name);
	PstFolder CreateChildFolder (string storeId, string parentId, string name);
	ReviewedMessage ReadCurrent (string storeId, string messageId, MatchOptions options, CancellationToken cancellationToken);
	string Move (string storeId, string messageId, string destinationFolderId);
	bool IsInFolder (string storeId, string messageId, string folderId);
	string? GetSubjectInFolder (string storeId, string messageId, string folderId) => IsInFolder (storeId, messageId, folderId) ? "" : null;
	}
