// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Text.Json;

namespace PSTMessageUtility.Core;

public sealed class WritePolicy (bool movesEnabled, IEnumerable<string> protectedPstPaths)
	{
	private readonly HashSet<string> _protectedPaths = protectedPstPaths.Select (Normalize).ToHashSet (StringComparer.OrdinalIgnoreCase);
	public bool MovesEnabled { get; } = movesEnabled;
	public bool IsProtected (string path) => _protectedPaths.Contains (Normalize (path));
	public void Demand (PstStore store)
		{
		if (!MovesEnabled)
			throw new InvalidOperationException ("This session is read-only. Moving has not been enabled.");
		if (IsProtected (store.FilePath))
			throw new InvalidOperationException ("This PST is protected in safety.json. Moving is blocked.");
		if (!store.FilePath.EndsWith (".pst", StringComparison.OrdinalIgnoreCase))
			throw new InvalidOperationException ("Cleanup requires a PST store.");
		}
	private static string Normalize (string path) => PstPaths.Canonical (path);
	}
public sealed record PlannedMove (ReviewedMessage Message, ReviewedMessage Keeper, string[]? DestinationSubfolders = null);
public sealed record CleanupPlan (Guid Id, Guid ScanId, PstStore Store, PstFolder Destination, MatchOptions Options,
	 IReadOnlyList<PlannedMove> Moves, bool PreserveHierarchy = false, string? InboxFolderId = null);
public sealed record MoveEvent (Guid PlanId, Guid OperationId, string Stage, DateTimeOffset Utc, string StoreId,
	 string PstPath, string OriginalId, string OriginalFolderId, string DestinationId, string? MovedId, string ContentHash,
	 string? Error = null, string? FolderName = null);
public interface IMoveJournal
	{
	void Append (MoveEvent entry);
	void AppendBatch (IReadOnlyList<MoveEvent> entries)
		{
		foreach (MoveEvent entry in entries)
			Append (entry);
		}
	}
public interface ISelectedMessageMover : IDisposable
	{
	SelectedMoveReceipt Move (PstFolder source, PstFolder destination, IReadOnlyList<PlannedMove> moves);
	}
public sealed record SelectedMoveReceipt (bool Attempted, IReadOnlySet<string> ConfirmedIds, string? Error = null);
public sealed record MoveOutcome (string OriginalId, string? NewId, string Status, string? Error);
public sealed record CleanupResult (Guid PlanId, IReadOnlyList<MoveOutcome> Outcomes, bool Cancelled)
	{
	public int Moved => Outcomes.Count (o => o.Status == "Moved");
	public string? StopReason
		{
		get; init;
		}
	}

public enum CleanupPhase
	{
	Verifying, Moving
	}
public readonly record struct CleanupProgress (CleanupPhase Phase, int Completed, int Total);

public static class CleanupPlanner
	{
	public static CleanupPlan? CreateSuggestedMoves (ScanResult scan, PstFolder destination, PstFolder? inbox, WritePolicy policy, bool preserveHierarchy)
		{
		policy.Demand (scan.Store);
		if (scan.Cancelled || scan.Issues.Count > 0)
			return null;
		if (scan.IsCrossFolder)
			{
			if (inbox is null || scan.InboxFolderId != inbox.Id)
				throw new InvalidOperationException ("This PST has no eligible Inbox.");
			string[] selected = [.. PreviewInboxMoves (scan, inbox, destination, preserveHierarchy).Values
				 .Where (move => ContentMatching.CanSuggestMove (move.Keeper, move.Message)).Select (move => move.Message.Id)];
			return selected.Length == 0 ? null : CreateInboxMoves (scan, inbox, destination, selected, policy, preserveHierarchy);
			}

		string[] copies = [.. scan.Groups.SelectMany (group => group.Messages.Where (copy => ContentMatching.CanSuggestMove (group, copy)))
			 .Select (copy => copy.Id)];
		return copies.Length == 0 ? null : Create (scan, destination, copies, policy, preserveHierarchy);
		}

	public static CleanupPlan Create (ScanResult scan, PstFolder destination, IReadOnlyCollection<string> selectedIds, WritePolicy policy, bool preserveHierarchy = false)
		{
		if (scan.IsCrossFolder)
			throw new InvalidOperationException ("Cross-folder reports are read-only except through the Inbox cleanup command.");
		ValidateSelection (scan, destination, selectedIds, policy);
		var all = scan.Groups.SelectMany (g => g.Messages.Select (m => (Group: g, Message: m))).ToDictionary (x => x.Message.Id);
		var selected = selectedIds.ToHashSet (StringComparer.OrdinalIgnoreCase);
		if (selected.Any (id => !all.ContainsKey (id)))
			throw new InvalidOperationException ("Selection contains a message outside this scan.");
		var moves = new List<PlannedMove> ();
		foreach (var id in selected)
			{
			(DuplicateGroup Group, ReviewedMessage Message) = all[id];
			if (FolderRouting.ContainsFolder (destination, Group.FolderId, Group.FolderPath))
				throw new InvalidOperationException ("Choose copies outside the destination and its subfolders.");
			ReviewedMessage[] retained = [.. Group.Messages.Where (m => !selected.Contains (m.Id))];
			if (retained.Length == 0)
				throw new InvalidOperationException ("At least one copy must remain in every source folder.");
			if (!Message.State.Complete)
				throw new InvalidOperationException ("Cannot move a message whose status could not be read completely.");
			moves.Add (new (Message, ContentMatching.SuggestKeeper (retained), preserveHierarchy ? FolderRouting.RelativeSegments (Group.FolderPath) : []));
			}

		return new (Guid.NewGuid (), scan.Id, scan.Store, destination, scan.Options, moves, preserveHierarchy);
		}

	public static IReadOnlyDictionary<string, PlannedMove> PreviewInboxMoves (ScanResult scan, PstFolder inbox, PstFolder destination) =>
		 PreviewInboxMoves (scan, inbox, destination, preserveHierarchy: false);

	public static IReadOnlyDictionary<string, PlannedMove> PreviewInboxMoves (ScanResult scan, PstFolder inbox, PstFolder destination,
		 bool preserveHierarchy)
		{
		var moves = new Dictionary<string, PlannedMove> (StringComparer.OrdinalIgnoreCase);
		if (scan.CrossFolderPaths is not { } locations || scan.Cancelled || !inbox.IsInbox || !inbox.CanContainMail ||
			 inbox.StoreId != scan.Store.StoreId || destination.StoreId != scan.Store.StoreId || !destination.CanContainMail ||
			 inbox.Id == destination.Id || FolderRouting.IsAtOrBelow (inbox.Path, destination.Path))
			{
			return moves;
			}

		string[]? route = preserveHierarchy ? FolderRouting.RelativeSegments (inbox.Path) : null;
		foreach (DuplicateGroup group in scan.Groups)
			{
			ReviewedMessage[] inboxCopies = [.. group.Messages.Where (m => m.FolderId == inbox.Id && m.State.Complete && m.ContentHash == group.ContentHash)];
			if (inboxCopies.Length == 0)
				continue;
			ReviewedMessage[] retained = [.. group.Messages.Where (m => m.FolderId != inbox.Id && m.FolderId != destination.Id &&
				 m.State.Complete && m.ContentHash == group.ContentHash && locations.TryGetValue (m.FolderId, out string? path) &&
				 !FolderRouting.IsAtOrBelow (path, destination.Path))];
			if (retained.Length == 0)
				continue;
			ReviewedMessage preferred = ContentMatching.SuggestKeeper (retained);
			foreach (ReviewedMessage? copy in inboxCopies)
				{
				ReviewedMessage[] sameStatus = [.. retained.Where (m => m.StateHash == copy.StateHash)];
				ReviewedMessage keeper = sameStatus.Length > 0 ? ContentMatching.SuggestKeeper (sameStatus) : preferred;
				moves.Add (copy.Id, new (copy, keeper, route));
				}
			}

		return moves;
		}

	public static CleanupPlan CreateInboxMoves (ScanResult scan, PstFolder inbox, PstFolder destination,
		 IReadOnlyCollection<string> selectedIds, WritePolicy policy) =>
		 CreateInboxMoves (scan, inbox, destination, selectedIds, policy, preserveHierarchy: false);

	public static CleanupPlan CreateInboxMoves (ScanResult scan, PstFolder inbox, PstFolder destination,
		 IReadOnlyCollection<string> selectedIds, WritePolicy policy, bool preserveHierarchy)
		{
		ValidateSelection (scan, destination, selectedIds, policy);
		IReadOnlyDictionary<string, PlannedMove> eligible = PreviewInboxMoves (scan, inbox, destination, preserveHierarchy);
		return selectedIds.Any (id => !eligible.ContainsKey (id))
			? throw new InvalidOperationException ("Select only Inbox copies with a verified match outside the Inbox and the destination subtree.")
			: new (Guid.NewGuid (), scan.Id, scan.Store, destination, scan.Options, selectedIds.Select (id => eligible[id]).ToArray (),
			 PreserveHierarchy: preserveHierarchy, InboxFolderId: inbox.Id);
		}

	private static void ValidateSelection (ScanResult scan, PstFolder destination, IReadOnlyCollection<string> selectedIds, WritePolicy policy)
		{
		policy.Demand (scan.Store);
		if (scan.Cancelled)
			throw new InvalidOperationException ("A cancelled scan cannot be used for cleanup.");
		if (destination.StoreId != scan.Store.StoreId || !destination.CanContainMail)
			throw new InvalidOperationException ("Choose a mail folder in the same PST.");
		if (selectedIds.Count == 0)
			throw new InvalidOperationException ("Select at least one duplicate to move.");
		if (selectedIds.Distinct (StringComparer.OrdinalIgnoreCase).Count () != selectedIds.Count)
			throw new InvalidOperationException ("A message can only be selected once.");
		}
	}

public sealed class MoveCoordinator (IMessageMover mover, WritePolicy policy, IMoveJournal journal)
	{
	private readonly Func<string, string, MatchOptions, CancellationToken, ReviewedMessage> _readCurrent = mover.ReadCurrent;

	public MoveCoordinator (IMessageMover mover, WritePolicy policy, IMoveJournal journal,
		 Func<string, string, MatchOptions, CancellationToken, ReviewedMessage> readCurrent) : this (mover, policy, journal)
		{
		_readCurrent = readCurrent;
		}

	public CleanupResult Execute (CleanupPlan plan, CancellationToken cancellationToken) => Execute (plan, cancellationToken, null);

	public CleanupResult Execute (CleanupPlan plan, CancellationToken cancellationToken, IProgress<CleanupProgress>? progress)
		 => Execute (plan, cancellationToken, progress, null);

	public CleanupResult Execute (CleanupPlan plan, CancellationToken cancellationToken, IProgress<CleanupProgress>? progress,
		 Func<PstStore, ISelectedMessageMover?>? openSelectedMover) => Execute (plan, cancellationToken, progress, openSelectedMover, freshScan: false);

	internal CleanupResult Execute (CleanupPlan plan, CancellationToken cancellationToken, IProgress<CleanupProgress>? progress,
		 Func<PstStore, ISelectedMessageMover?>? openSelectedMover, bool freshScan, bool locationsOnly = false)
		{
		if (locationsOnly && !freshScan)
			throw new InvalidOperationException ("Location-only verification requires an immediate scan.");
		// Validate the whole plan before any move. An immediate scan already supplies the initial content checks.
		policy.Demand (plan.Store);
		PstStore actualStore = mover.GetStore (plan.Store.StoreId);
		if (!PstPaths.Equivalent (actualStore.FilePath, plan.Store.FilePath))
			throw new InvalidOperationException ("PST identity changed since the scan.");
		policy.Demand (actualStore);
		PstFolder destination = mover.GetFolder (actualStore.StoreId, plan.Destination.Id);
		if (destination.StoreId != actualStore.StoreId || !destination.CanContainMail)
			throw new InvalidOperationException ("Destination is not a mail folder in the same PST.");
		if (destination.Id != plan.Destination.Id || !destination.Path.Equals (plan.Destination.Path, StringComparison.OrdinalIgnoreCase))
			throw new InvalidOperationException ("The destination folder changed. Reconnect to Outlook and choose the destination again.");
		PstFolder? inbox = null;
		if (plan.InboxFolderId is { } inboxId)
			{
			if (!inboxId.Equals (mover.GetInboxId (actualStore.StoreId), StringComparison.OrdinalIgnoreCase))
				throw new InvalidOperationException ("The selected store's Inbox changed. Scan again before moving.");
			inbox = mover.GetFolder (actualStore.StoreId, inboxId);
			if (inbox.StoreId != actualStore.StoreId || inbox.Id != inboxId || !inbox.CanContainMail ||
				 FolderRouting.IsAtOrBelow (inbox.Path, destination.Path))
				{
				throw new InvalidOperationException ("Choose a destination outside the Inbox's parent folders.");
				}
			}

		if (plan.Moves.Count == 0 || plan.Moves.Select (m => m.Message.Id).Distinct ().Count () != plan.Moves.Count)
			throw new InvalidOperationException ("Move plan is empty or contains repeated message IDs.");
		int total = plan.Moves.Count;
		int verified = 0;
		var selectedIds = plan.Moves.Select (m => m.Message.Id).ToHashSet (StringComparer.OrdinalIgnoreCase);
		var checkedSourceFolders = new HashSet<string> (StringComparer.OrdinalIgnoreCase);
		foreach (PlannedMove move in plan.Moves)
			{
			cancellationToken.ThrowIfCancellationRequested ();
			bool validScope = plan.InboxFolderId is null ? move.Message.FolderId == move.Keeper.FolderId
				 : move.Message.FolderId == plan.InboxFolderId && move.Keeper.FolderId != plan.InboxFolderId;
			if (!validScope || move.Message.Id == move.Keeper.Id || selectedIds.Contains (move.Keeper.Id) ||
				 move.Message.FolderId == destination.Id || move.Message.ContentHash != move.Keeper.ContentHash)
				{
				throw new InvalidOperationException ("Move plan does not retain a matching copy in the required folder.");
				}

			if (inbox is not null)
				{
				VerifyInboxRetention (move, plan, destination);
				if (plan.PreserveHierarchy)
					VerifyInboxRoute (inbox, move);
				}
			else if (checkedSourceFolders.Add (move.Message.FolderId))
				{
				PstFolder source = mover.GetFolder (actualStore.StoreId, move.Message.FolderId);
				if (source.StoreId != actualStore.StoreId || source.Id != move.Message.FolderId ||
					 FolderRouting.ContainsFolder (destination, source.Id, source.Path))
					{
					throw new InvalidOperationException ("Choose copies outside the destination and its subfolders.");
					}
				}

			if (!freshScan)
				{
				Verify (move.Message, plan, cancellationToken);
				Verify (move.Keeper, plan, cancellationToken);
				}
			var parts = move.DestinationSubfolders ?? [];
			FolderRouting.Validate (parts);
			if (!plan.PreserveHierarchy && parts.Length > 0)
				throw new InvalidOperationException ("Move plan contains subfolder routes while hierarchy preservation is disabled.");
			PstFolder? existing = FindExistingDestination (actualStore.StoreId, destination, parts);
			if (existing?.Id == move.Message.FolderId)
				throw new InvalidOperationException ("A routed destination would be the original source folder.");
			verified++;
			if (!freshScan)
				progress?.Report (new (CleanupPhase.Verifying, verified, total));
			}

		progress?.Report (new (CleanupPhase.Moving, 0, total));
		if (cancellationToken.IsCancellationRequested)
			return new (plan.Id, [], Cancelled: true);
		using ISelectedMessageMover? selectedMover = total > 1 ? openSelectedMover?.Invoke (actualStore) : null;
		if (selectedMover is not null)
			return ExecuteSelected (plan, actualStore, destination, selectedMover, cancellationToken, progress, locationsOnly);
		var outcomes = new List<MoveOutcome> ();
		bool cancelled = false;
		foreach (PlannedMove move in plan.Moves)
			{
			if (cancellationToken.IsCancellationRequested)
				{
				cancelled = true;
				break;
				}
			// Recheck each pair immediately before moving, including after earlier moves in this batch.
			try
				{
				if (locationsOnly)
					{
					if (!mover.IsInFolder (actualStore.StoreId, move.Message.Id, move.Message.FolderId) ||
						 !mover.IsInFolder (actualStore.StoreId, move.Keeper.Id, move.Keeper.FolderId))
						throw new InvalidOperationException ("A selected copy or its keeper left its expected folder. Scan again before moving.");
					}
				else
					{
					Verify (move.Message, plan, cancellationToken);
					Verify (move.Keeper, plan, cancellationToken);
					}
				if (plan.InboxFolderId is not null)
					{
					PstFolder currentDestination = mover.GetFolder (actualStore.StoreId, destination.Id);
					if (currentDestination.StoreId != actualStore.StoreId || currentDestination.Id != destination.Id ||
						 !currentDestination.CanContainMail || !currentDestination.Path.Equals (destination.Path, StringComparison.OrdinalIgnoreCase))
						{
						throw new InvalidOperationException ("The destination folder changed. Scan again before moving.");
						}

					VerifyInboxRetention (move, plan, currentDestination);
					if (plan.PreserveHierarchy)
						VerifyInboxRoute (mover.GetFolder (actualStore.StoreId, move.Message.FolderId), move);
					}
				}
			catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
				{
				cancelled = true;
				break;
				}
			catch (Exception ex)
				{
				outcomes.Add (new (move.Message.Id, null, "NotMoved", ex.Message));
				break;
				}

			Guid operation = Guid.NewGuid ();
			PstFolder actualDestination;
			try
				{
				actualDestination = ResolveDestination (plan, actualStore, destination, move.DestinationSubfolders ?? [], cancellationToken);
				}
			catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
				{
				cancelled = true;
				break;
				}
			catch (Exception ex) when (outcomes.Count > 0)
				{
				outcomes.Add (new (move.Message.Id, null, "NotMoved", "Destination preparation failed: " + ex.Message));
				break;
				}

			if (cancellationToken.IsCancellationRequested)
				{
				cancelled = true;
				break;
				}

			var before = new MoveEvent (plan.Id, operation, "BeforeMove", DateTimeOffset.UtcNow, actualStore.StoreId,
				 actualStore.FilePath, move.Message.Id, move.Message.FolderId, actualDestination.Id, null, move.Message.ContentHash);
			try
				{
				journal.Append (before);
				} // A failed durable write prevents this operation.
			catch (Exception ex) when (outcomes.Count > 0)
				{
				outcomes.Add (new (move.Message.Id, null, "NotMoved", "Journal write failed before this move: " + ex.Message));
				break;
				}

			string? movedId = null;
			try
				{
				movedId = mover.Move (actualStore.StoreId, move.Message.Id, actualDestination.Id);
				if (!mover.IsInFolder (actualStore.StoreId, movedId, actualDestination.Id))
					throw new InvalidOperationException ("Move returned, but the destination readback did not match.");
				journal.Append (before with
					{
					Stage = "Moved",
					Utc = DateTimeOffset.UtcNow,
					MovedId = movedId
					});
				outcomes.Add (new (move.Message.Id, movedId, "Moved", null));
				}
			catch (Exception ex)
				{
				// A COM call can fail after moving. Never retry automatically; preserve the uncertainty.
				outcomes.Add (new (move.Message.Id, movedId, "NeedsInspection", ex.Message));
				try
					{
					journal.Append (before with
						{
						Stage = "NeedsInspection",
						Utc = DateTimeOffset.UtcNow,
						MovedId = movedId,
						Error = ex.Message
						});
					}
				catch (Exception) { /* The durable BeforeMove record remains the recovery evidence. */ }

				break;
				}

			progress?.Report (new (CleanupPhase.Moving, outcomes.Count, total));
			}

		return new (plan.Id, outcomes, cancelled);
		}

	private CleanupResult ExecuteSelected (CleanupPlan plan, PstStore store, PstFolder destination,
		 ISelectedMessageMover selectedMover, CancellationToken token, IProgress<CleanupProgress>? progress, bool locationsOnly)
		{
		const int batchSize = 64;
		var outcomes = new List<MoveOutcome> ();
		int confirmed = 0;
		IEnumerable<PlannedMove[]> batches = plan.Moves.GroupBy (move => (move.Message.FolderId, Route: string.Join ('\\', move.DestinationSubfolders ?? [])))
			 .SelectMany (group => group.Chunk (batchSize));
		foreach (PlannedMove[]? batch in batches)
			{
			PstFolder source, target;
			try
				{
				token.ThrowIfCancellationRequested ();
				PstFolder currentDestination = mover.GetFolder (store.StoreId, destination.Id);
				source = mover.GetFolder (store.StoreId, batch[0].Message.FolderId);
				if (currentDestination.StoreId != store.StoreId || currentDestination.Id != destination.Id || !currentDestination.CanContainMail ||
					 !currentDestination.Path.Equals (destination.Path, StringComparison.OrdinalIgnoreCase) ||
					 source.StoreId != store.StoreId || source.Id != batch[0].Message.FolderId || !source.CanContainMail ||
					 FolderRouting.ContainsFolder (currentDestination, source.Id, source.Path))
					{
					throw new InvalidOperationException ("The source or destination folder changed. Scan again before moving.");
					}

				if (plan.InboxFolderId is not null && plan.PreserveHierarchy)
					VerifyInboxRoute (source, batch[0]);
				var checkedKeepers = new HashSet<string> (StringComparer.OrdinalIgnoreCase);
				foreach (PlannedMove? move in batch)
					{
					token.ThrowIfCancellationRequested ();
					// In fast mode the native mover checks both exact message locations immediately before the batch.
					if (!locationsOnly)
						{
						Verify (move.Message, plan, token);
						Verify (move.Keeper, plan, token);
						}
					if (plan.InboxFolderId is not null && checkedKeepers.Add (move.Keeper.FolderId))
						VerifyInboxRetention (move, plan, currentDestination);
					}

				target = ResolveDestination (plan, store, currentDestination, batch[0].DestinationSubfolders ?? [], token);
				}
			catch (OperationCanceledException) when (token.IsCancellationRequested)
				{
				return new (plan.Id, outcomes, Cancelled: true);
				}
			catch (Exception error)
				{
				return new (plan.Id, outcomes, Cancelled: false)
					{
					StopReason = error.Message
					};
				}

			if (token.IsCancellationRequested)
				return new (plan.Id, outcomes, Cancelled: true);
			MoveEvent[] pending = [.. batch.Select (move => new MoveEvent (plan.Id, Guid.NewGuid (), "BeforeMove", DateTimeOffset.UtcNow,
				 store.StoreId, store.FilePath, move.Message.Id, source.Id, target.Id, null, move.Message.ContentHash))];
			try
				{
				journal.AppendBatch (pending);
				}
			catch (Exception error)
				{
				return new (plan.Id, outcomes, Cancelled: false)
					{
					StopReason = "Journal write failed before this batch. " + error.Message
					};
				}

			bool cancelledBeforeMove = token.IsCancellationRequested;
			SelectedMoveReceipt receipt;
			try
				{
				receipt = cancelledBeforeMove ? new (false, new HashSet<string> (), "Cancelled before the batch started.")
					 : selectedMover.Move (source, target, batch);
				}
			catch (Exception error)
				{
				receipt = new (true, new HashSet<string> (), error.Message);
				}

			MoveEvent[] completed = [.. pending.Select (entry =>
			{
				bool moved = receipt.Attempted && receipt.ConfirmedIds.Contains (entry.OriginalId);
				string stage = moved ? "Moved" : receipt.Attempted ? "NeedsInspection" : "NotMoved";
				string? error = moved ? null : receipt.Error ?? "The message did not read back in the destination.";
				return entry with
					{
					Stage = stage,
					Utc = DateTimeOffset.UtcNow,
					MovedId = moved ? entry.OriginalId : null,
					Error = error
					};
			})];
			try
				{
				journal.AppendBatch (completed);
				}
			catch (Exception error)
				{
				outcomes.AddRange (pending.Select (entry => new MoveOutcome (entry.OriginalId, null, "NeedsInspection", error.Message)));
				return new (plan.Id, outcomes, Cancelled: false)
					{
					StopReason = "Could not finish the batch journal. Inspect both folders before retrying."
					};
				}

			outcomes.AddRange (completed.Select (entry => new MoveOutcome (entry.OriginalId, entry.MovedId, entry.Stage, entry.Error)));
			confirmed += completed.Count (entry => entry.Stage == "Moved");
			progress?.Report (new (CleanupPhase.Moving, confirmed, plan.Moves.Count));
			if (cancelledBeforeMove)
				return new (plan.Id, outcomes, Cancelled: true);
			if (receipt.Error is not null || completed.Any (entry => entry.Stage != "Moved"))
				{
				return new (plan.Id, outcomes, Cancelled: false)
					{
					StopReason = receipt.Error ?? "The batch was only partially confirmed."
					};
				}
			}

		return new (plan.Id, outcomes, Cancelled: false);
		}

	private void VerifyInboxRetention (PlannedMove move, CleanupPlan plan, PstFolder destination)
		{
		PstFolder folder = mover.GetFolder (plan.Store.StoreId, move.Keeper.FolderId);
		if (folder.StoreId != plan.Store.StoreId || folder.Id != move.Keeper.FolderId || folder.Id == destination.Id ||
			 FolderRouting.IsAtOrBelow (folder.Path, destination.Path))
			{
			throw new InvalidOperationException ("The retained copy must be outside the selected destination and its subfolders.");
			}
		}

	private static void VerifyInboxRoute (PstFolder inbox, PlannedMove move)
		{
		if (!FolderRouting.RelativeSegments (inbox.Path).SequenceEqual (move.DestinationSubfolders ?? [], StringComparer.OrdinalIgnoreCase))
			{
			throw new InvalidOperationException ("The Inbox folder path changed. Scan again before moving.");
			}
		}

	private void Verify (ReviewedMessage expected, CleanupPlan plan, CancellationToken cancellationToken)
		{
		ReviewedMessage current = _readCurrent (plan.Store.StoreId, expected.Id, plan.Options, cancellationToken);
		if (current.Id != expected.Id || current.FolderId != expected.FolderId || current.ContentHash != expected.ContentHash ||
			 current.StateHash != expected.StateHash || current.ModifiedUtc != expected.ModifiedUtc || !current.State.Complete)
			{
			throw new InvalidOperationException ("A message or its retained copy changed after scanning. Scan again before moving.");
			}
		}
	private PstFolder? FindExistingDestination (string storeId, PstFolder root, IReadOnlyList<string> parts)
		{
		PstFolder current = root;
		foreach (string name in parts)
			{
			PstFolder? child = mover.FindChildFolder (storeId, current.Id, name);
			if (child is null)
				return null;
			ValidateChild (child, current, storeId);
			current = child;
			}

		return current;
		}
	private PstFolder ResolveDestination (CleanupPlan plan, PstStore store, PstFolder root, IReadOnlyList<string> parts, CancellationToken cancellationToken)
		{
		PstFolder current = root;
		foreach (string name in parts)
			{
			cancellationToken.ThrowIfCancellationRequested ();
			PstFolder? child = mover.FindChildFolder (store.StoreId, current.Id, name);
			if (child is null)
				{
				policy.Demand (store);
				var before = new MoveEvent (plan.Id, Guid.NewGuid (), "BeforeCreateFolder", DateTimeOffset.UtcNow, store.StoreId, store.FilePath, "", current.Id, current.Id, null, "", FolderName: name);
				journal.Append (before);
				child = mover.CreateChildFolder (store.StoreId, current.Id, name);
				ValidateChild (child, current, store.StoreId);
				PstFolder? readback = mover.FindChildFolder (store.StoreId, current.Id, name);
				if (readback?.Id != child.Id)
					throw new InvalidOperationException ("Created destination folder failed readback.");
				journal.Append (before with
					{
					Stage = "FolderCreated",
					Utc = DateTimeOffset.UtcNow,
					MovedId = child.Id
					});
				}

			ValidateChild (child, current, store.StoreId);
			current = child;
			}

		return current;
		}
	private static void ValidateChild (PstFolder child, PstFolder parent, string storeId)
		{
		if (child.StoreId != storeId || child.ParentId != parent.Id || !child.CanContainMail)
			throw new InvalidOperationException ("A routed destination is not a mail subfolder of the selected destination in the same PST.");
		}
	}

public sealed class JsonLineMoveJournal (string path) : IMoveJournal
	{
	public void Append (MoveEvent entry) => AppendBatch ([entry]);

	public void AppendBatch (IReadOnlyList<MoveEvent> entries)
		{
		_ = Directory.CreateDirectory (Path.GetDirectoryName (Path.GetFullPath (path))!);
		using var file = new FileStream (path, FileMode.Append, FileAccess.Write, FileShare.Read, 4096, FileOptions.WriteThrough);
		var lines = new System.Text.StringBuilder ();
		foreach (MoveEvent entry in entries)
			_ = lines.AppendLine (JsonSerializer.Serialize (entry));
		byte[] bytes = System.Text.Encoding.UTF8.GetBytes (lines.ToString ());
		file.Write (bytes);
		file.Flush (flushToDisk: true);
		}
	}
