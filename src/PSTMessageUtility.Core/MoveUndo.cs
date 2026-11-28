// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Runtime.InteropServices;
using System.Text.Json;

namespace PSTMessageUtility.Core;

public sealed record UndoMove (MoveEvent Entry, string CurrentFolder, string OriginalFolder, string Subject);
public sealed record MoveUndoPreview (PstStore Store, string JournalPath, IReadOnlyList<UndoMove> Moves, int Unavailable);
public sealed record MoveUndoResult (int Restored, int Skipped, bool Cancelled, string? StopReason = null);

public sealed class MoveUndo (IMessageMover mover, WritePolicy policy)
	{
	public bool HasRestorableMoves (PstStore store, string journalDirectory, CancellationToken token)
		{
		if (!Directory.Exists (journalDirectory))
			return false;
		VerifyStore (store);
		foreach (string path in Directory.EnumerateFiles (journalDirectory, "moves-*.jsonl").OrderDescending (StringComparer.OrdinalIgnoreCase))
			{
			token.ThrowIfCancellationRequested ();
			MoveEvent[] confirmed;
			try
				{
				if ((File.GetAttributes (path) & FileAttributes.ReadOnly) != 0)
					continue;
				confirmed = ReadConfirmed (store, path, token, out _);
				}
			catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidDataException or JsonException or ArgumentException)
				{
				continue;
				}

			foreach (MoveEvent move in confirmed)
				{
				token.ThrowIfCancellationRequested ();
				if (FindMove (store, move, readSubject: false) is not null)
					return true;
				}
			}

		return false;
		}

	public MoveUndoPreview Preview (PstStore store, string journalPath, CancellationToken token)
		{
		VerifyStore (store);
		MoveEvent[] confirmed = ReadConfirmed (store, journalPath, token, out int unavailable);
		var available = new List<UndoMove> ();
		foreach (MoveEvent move in confirmed)
			{
			token.ThrowIfCancellationRequested ();
			if (FindMove (store, move, readSubject: true) is { } item)
				available.Add (item);
			else
				unavailable++;
			}

		return new (store, journalPath, available, unavailable);
		}

	public MoveUndoResult Execute (MoveUndoPreview preview, IProgress<int>? progress, CancellationToken token)
		{
		PstStore store = preview.Store;
		policy.Demand (store);
		VerifyStore (store);
		Dictionary<Guid, MoveEvent> pending = ReadConfirmed (store, preview.JournalPath, token, out _).ToDictionary (entry => entry.OperationId);
		var journal = new JsonLineMoveJournal (preview.JournalPath);
		int restored = 0, skipped = 0;
		foreach (UndoMove move in preview.Moves)
			{
			if (token.IsCancellationRequested)
				return new (restored, skipped, true);
			MoveEvent entry = move.Entry;
			if (!pending.Remove (entry.OperationId, out MoveEvent? current) || current != entry ||
				 FindMove (store, current, readSubject: false) is not { } location ||
				 location.CurrentFolder != move.CurrentFolder || location.OriginalFolder != move.OriginalFolder)
				{
				skipped++;
				progress?.Report (restored + skipped);
				continue;
				}

			try
				{
				journal.Append (entry with { Stage = "BeforeUndo", Utc = DateTimeOffset.UtcNow });
				}
			catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
				{
				return new (restored, skipped, false, "Undo stopped before moving an item because the journal could not be written. " + exception.Message);
				}

			try
				{
				string newId = mover.Move (store.StoreId, entry.MovedId!, entry.OriginalFolderId);
				if (!mover.IsInFolder (store.StoreId, newId, entry.OriginalFolderId))
					throw new InvalidOperationException ("The restored message did not read back in its original folder.");
				journal.Append (entry with { Stage = "Undone", Utc = DateTimeOffset.UtcNow, MovedId = newId });
				restored++;
				progress?.Report (restored + skipped);
				}
			catch (Exception exception)
				{
				// A durable BeforeUndo entry with no completion requires inspection, even if recording the error fails.
				try { journal.Append (entry with { Stage = "UndoNeedsInspection", Utc = DateTimeOffset.UtcNow, Error = exception.Message }); }
				catch (Exception) { }
				return new (restored, skipped, false, "Inspect the two folders before retrying an unconfirmed undo. " + exception.Message);
				}
			}

		return new (restored, skipped, false);
		}

	private void VerifyStore (PstStore store)
		{
		PstStore current = mover.GetStore (store.StoreId);
		if (current.StoreId != store.StoreId || !PstPaths.Equivalent (current.FilePath, store.FilePath))
			throw new InvalidOperationException ("The selected PST changed. Reconnect to Outlook before undoing moves.");
		}

	private UndoMove? FindMove (PstStore store, MoveEvent entry, bool readSubject)
		{
		try
			{
			PstFolder original = mover.GetFolder (store.StoreId, entry.OriginalFolderId);
			PstFolder destination = mover.GetFolder (store.StoreId, entry.DestinationId);
			if (original.StoreId != store.StoreId || destination.StoreId != store.StoreId || !original.CanContainMail ||
				 !destination.CanContainMail || original.Id != entry.OriginalFolderId || destination.Id != entry.DestinationId)
				return null;
			string? subject = readSubject ? mover.GetSubjectInFolder (store.StoreId, entry.MovedId!, destination.Id)
				 : mover.IsInFolder (store.StoreId, entry.MovedId!, destination.Id) ? "" : null;
			return subject is null ? null : new (entry, destination.Path, original.Path, subject);
			}
		catch (Exception exception) when (exception is COMException or InvalidOperationException or KeyNotFoundException)
			{
			return null;
			}
		}

	private static MoveEvent[] ReadConfirmed (PstStore store, string journalPath, CancellationToken token, out int unavailable)
		{
		if ((File.GetAttributes (journalPath) & FileAttributes.ReparsePoint) != 0)
			throw new InvalidDataException ("Choose a move journal file rather than a linked path.");
		var events = new List<MoveEvent> ();
		foreach (string line in File.ReadLines (journalPath))
			{
			token.ThrowIfCancellationRequested ();
			if (string.IsNullOrWhiteSpace (line))
				continue;
			MoveEvent entry = JsonSerializer.Deserialize<MoveEvent> (line) ?? throw new InvalidDataException ("The move journal contains an empty entry.");
			if (entry.StoreId != store.StoreId || string.IsNullOrWhiteSpace (entry.PstPath) ||
				 !PstPaths.Equivalent (entry.PstPath, store.FilePath) || (events.Count > 0 && entry.PlanId != events[0].PlanId))
				throw new InvalidDataException ("Choose a move journal for the currently selected PST.");
			events.Add (entry);
			}

		if (events.Count == 0)
			throw new InvalidDataException ("Choose a move journal for the currently selected PST.");

		unavailable = 0;
		var confirmed = new List<MoveEvent> ();
		foreach (IGrouping<Guid, MoveEvent> operation in events.GroupBy (entry => entry.OperationId))
			{
			MoveEvent[] steps = [.. operation];
			if (steps[0].Stage != "BeforeMove" || steps[^1].Stage is "Undone" or "NotMoved")
				continue;
			MoveEvent from = steps[0], moved = steps[^1];
			if (steps.Length == 2 && moved.Stage == "Moved" && !string.IsNullOrWhiteSpace (moved.MovedId) &&
				 !string.IsNullOrWhiteSpace (from.OriginalFolderId) && !string.IsNullOrWhiteSpace (from.DestinationId) &&
				 from.OriginalId == moved.OriginalId && from.OriginalFolderId == moved.OriginalFolderId &&
				 from.DestinationId == moved.DestinationId && from.OriginalFolderId != from.DestinationId && from.ContentHash == moved.ContentHash)
				confirmed.Add (moved);
			else
				unavailable++;
			}

		if (confirmed.Select (entry => entry.MovedId).Distinct (StringComparer.OrdinalIgnoreCase).Count () != confirmed.Count)
			throw new InvalidDataException ("The move journal repeats a confirmed message.");
		return [.. confirmed.AsEnumerable ().Reverse ()];
		}
	}
