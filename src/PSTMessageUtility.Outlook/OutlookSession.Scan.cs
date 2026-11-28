// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

public sealed partial class OutlookSession
	{
	public ScanResult ScanDuplicates (ScanRequest request, IProgress<ScanProgress>? progress, CancellationToken cancellationToken)
		{
		using NativeMessagePartsReader? parts = OpenMessagePartsReader (request.Store, request.Options);
		IMessageReader reader = parts is null ? this : new ScanReader (this, parts);
		return new DuplicateScanner (reader).Scan (request, progress, cancellationToken);
		}

	public CleanupResult MoveDuplicates (CleanupPlan plan, IMoveJournal journal, IProgress<CleanupProgress>? progress, CancellationToken cancellationToken)
		 => MoveDuplicates (plan, journal, progress, cancellationToken, freshScan: false);

	public (ScanResult Scan, CleanupResult? Move, int Selected) ScanAndMoveDuplicates (ScanRequest request, PstFolder destination,
		 bool preserveHierarchy, IMoveJournal journal, IProgress<ScanProgress>? scanProgress,
		 IProgress<CleanupProgress>? moveProgress, CancellationToken cancellationToken, bool locationsOnly = false)
		{
		using IDisposable transferLock = LockTransfers (request.Store);
		if (!destination.CanContainMail || destination.StoreId != request.Store.StoreId)
			throw new InvalidOperationException ("Choose a mail folder in the same PST.");
		PstFolder? inbox = request.AcrossFolders ? request.Folders.SingleOrDefault (folder => folder.IsInbox) : null;
		if (request.AcrossFolders && (inbox is null || FolderRouting.ContainsFolder (destination, inbox.Id, inbox.Path)))
			throw new InvalidOperationException ("Choose an eligible Inbox and a destination outside its parent folders.");
		ScanResult scan = ScanDuplicates (request with { DestinationFolderId = destination.Id }, scanProgress, cancellationToken);
		CleanupPlan? plan = CleanupPlanner.CreateSuggestedMoves (scan, destination, inbox, _policy, preserveHierarchy);
		return plan is null ? (scan, null, 0)
			 : (scan, MoveDuplicates (plan, journal, moveProgress, cancellationToken, freshScan: true, locationsOnly), plan.Moves.Count);
		}

	private CleanupResult MoveDuplicates (CleanupPlan plan, IMoveJournal journal, IProgress<CleanupProgress>? progress,
		 CancellationToken cancellationToken, bool freshScan, bool locationsOnly = false)
		{
		_policy.Demand (plan.Store);
		using NativeMessagePartsReader? parts = locationsOnly ? null : OpenMessagePartsReader (plan.Store, plan.Options);
		return new MoveCoordinator (this, _policy, journal, (storeId, messageId, options, token) =>
			 ContentMatching.Review (ReadMessage (storeId, messageId, options, token, parts), options))
			 .Execute (plan, cancellationToken, progress, store => OpenSelectedMessageMover (store, locationsOnly), freshScan, locationsOnly);
		}

	private NativeMessagePartsReader? OpenMessagePartsReader (PstStore store, MatchOptions options)
		{
		if (!options.Recipients && !options.Attachments)
			return null;
		string? architecture = SelectedMessageMover.GetArchitecture ();
		if (architecture is null)
			return null;
		string helper = FolderContentsMove.HelperPath (architecture);
		if (!File.Exists (helper))
			return null;
		PstStore actual = GetStore (store.StoreId);
		return !PstPaths.Equivalent (store.FilePath, actual.FilePath)
			? throw new InvalidOperationException ("PST identity changed before reading messages.")
			: new (helper, (string)_session.CurrentProfileName, actual.StoreId);
		}

	private sealed class ScanReader (OutlookSession outlook, NativeMessagePartsReader parts) : IMessageReader
		{
		public IReadOnlyList<MessageMetadata> ReadMetadata (PstFolder folder, CancellationToken cancellationToken, Action<int, int>? progress = null) =>
			outlook.ReadMetadata (folder, cancellationToken, progress);

		public MessageContent ReadMessage (string storeId, string messageId, MatchOptions options, CancellationToken cancellationToken) =>
			outlook.ReadMessage (storeId, messageId, options, cancellationToken, parts);
		}
	}
