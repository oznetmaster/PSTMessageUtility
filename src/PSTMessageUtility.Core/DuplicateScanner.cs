// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

namespace PSTMessageUtility.Core;

public sealed class DuplicateScanner (IMessageReader reader)
	{
	public ScanResult Scan (ScanRequest request, IProgress<ScanProgress>? progress, CancellationToken cancellationToken)
		{
		if (request.Folders.Any (f => f.StoreId != request.Store.StoreId))
			throw new ArgumentException ("Every source folder must belong to the selected PST.");
		if (request.Folders.Select (f => f.Id).Distinct ().Count () != request.Folders.Count)
			throw new ArgumentException ("Source folders must be unique.");
		DateTimeOffset started = DateTimeOffset.UtcNow;
		var matches = new List<DuplicateGroup> ();
		var issues = new List<ScanIssue> ();
		int metadataCount = 0, mailCount = 0, candidateCount = 0, verifiedCount = 0, checkedCount = 0, excluded = 0;
		bool cancelled = false;
		List<MessageMetadata>? across = request.AcrossFolders ? [] : null;
		string? inboxId = request.AcrossFolders ? request.Folders.SingleOrDefault (folder => folder.IsInbox)?.Id : null;
		var folderPaths = request.Folders.ToDictionary (f => f.Id, f => f.Path, StringComparer.Ordinal);
		var excludedIds = new HashSet<string> (StringComparer.OrdinalIgnoreCase);
		if (request.DestinationFolderId is not null)
			{
			_ = excludedIds.Add (request.DestinationFolderId);
			bool changed;
			do
				{
				changed = false;
				foreach (PstFolder folder in request.Folders)
					{
					if (folder.ParentId is not null && excludedIds.Contains (folder.ParentId))
						changed |= excludedIds.Add (folder.Id);
					}
				} while (changed);
			}

		int folderCount = request.Folders.Count (folder => folder.CanContainMail && !excludedIds.Contains (folder.Id));
		int foldersFinished = 0;
		double folderWeight = request.AcrossFolders ? 0.5 : 1;
		double metadataWeight = request.AcrossFolders ? 1 : 0.5;

		double FolderFraction (double currentFolderFraction) =>
			folderWeight * (foldersFinished + currentFolderFraction) / Math.Max (1, folderCount);

		void Report (string phase, string path, int items, double fraction) =>
			progress?.Report (new (phase, path, items, candidateCount, checkedCount, fraction));

		try
			{
			foreach (PstFolder folder in request.Folders)
				{
				cancellationToken.ThrowIfCancellationRequested ();
				if (excludedIds.Contains (folder.Id))
					{
					excluded++;
					continue;
					}

				if (!folder.CanContainMail)
					continue;
				Report ("Reading metadata", folder.Path, metadataCount, FolderFraction (0));
				IReadOnlyList<MessageMetadata> rows;
				try
					{
					rows = reader.ReadMetadata (folder, cancellationToken, progress is null ? null : (read, total) =>
						Report ("Reading metadata", folder.Path, metadataCount + read,
							FolderFraction (metadataWeight * (total > 0 ? Math.Min (0.99, (double)read / total) : 0))));
					}
				catch (OperationCanceledException)
					{
					throw;
					}
				catch (Exception ex)
					{
					issues.Add (new (folder.Path, null, Describe (ex)));
					foldersFinished++;
					continue;
					}

				metadataCount += rows.Count;
				MessageMetadata[] mail = [.. rows.Where (r => r.MessageClass == "IPM.Note" || r.MessageClass.StartsWith ("IPM.Note.", StringComparison.Ordinal))];
				mailCount += mail.Length;
				Report ("Reading metadata", folder.Path, metadataCount, FolderFraction (metadataWeight));
				if (across is null)
					VerifyCandidates (mail, folder, FolderFraction (metadataWeight), FolderFraction (1));
				else
					across.AddRange (mail);
				foldersFinished++;
				}

			if (across is not null)
				VerifyCandidates (across, null, folderWeight, 1);
			}
		catch (OperationCanceledException)
			{
			cancelled = true;
			}

		return new (Guid.NewGuid (), request.Store, request.Options, request.DestinationFolderId, started, DateTimeOffset.UtcNow,
			 metadataCount, mailCount, candidateCount, verifiedCount, excluded, cancelled, matches, issues,
			 across is null ? null : folderPaths, inboxId);

		void VerifyCandidates (IEnumerable<MessageMetadata> mail, PstFolder? folder, double start, double end)
			{
			cancellationToken.ThrowIfCancellationRequested ();
			IGrouping<string, MessageMetadata>[] candidates = [.. mail.GroupBy (r => ContentMatching.CandidateKey (r, request.Options)).Where (g => g.Skip (1).Any () && (folder is not null || IsInboxOrMultipleFolders (g.Select (r => r.FolderId))))];
			int total = candidates.Sum (g => g.Count ());
			candidateCount += total;
			int checkedBefore = checkedCount;
			Report ("Checking candidates", folder?.Path ?? request.Store.Name, metadataCount, total > 0 ? start : end);
			foreach (IGrouping<string, MessageMetadata>? candidateGroup in candidates)
				{
				var verified = new List<ReviewedMessage> ();
				bool completeGroup = true;
				foreach (MessageMetadata? row in candidateGroup)
					{
					cancellationToken.ThrowIfCancellationRequested ();
					string path = folder?.Path ?? folderPaths.GetValueOrDefault (row.FolderId, row.FolderId);
					try
						{
						MessageContent message = reader.ReadMessage (request.Store.StoreId, row.Id, request.Options, cancellationToken);
						if (message.Id != row.Id || message.FolderId != (folder?.Id ?? row.FolderId) || !folderPaths.ContainsKey (message.FolderId))
							throw new InvalidOperationException ("Message location changed during the scan.");
						verified.Add (ContentMatching.Review (message, request.Options));
						verifiedCount++;
						}
					catch (OperationCanceledException)
						{
						throw;
						}
					catch (Exception ex)
						{
						completeGroup = false;
						issues.Add (new (path, row.Id, Describe (ex)));
						}

					checkedCount++;
					Report ("Checking candidates", path, metadataCount, start + (end - start) * (checkedCount - checkedBefore) / total);
					}

				if (!completeGroup)
					continue;
				foreach (IGrouping<string, ReviewedMessage> match in verified.GroupBy (m => m.ContentHash))
					{
					ReviewedMessage[] members = [.. match];
					if (members.Length < 2 || (folder is null && !IsInboxOrMultipleFolders (members.Select (m => m.FolderId))))
						continue;
					ReviewedMessage keeper = ContentMatching.SuggestKeeper (members);
					matches.Add (new (keeper.FolderId, folderPaths[keeper.FolderId], match.Key, members, keeper.Id));
					}
				}
			}

		bool IsInboxOrMultipleFolders (IEnumerable<string> folderIds)
			{
			using IEnumerator<string> ids = folderIds.GetEnumerator ();
			if (!ids.MoveNext ())
				return false;
			string first = ids.Current;
			if (first == inboxId)
				return true;
			while (ids.MoveNext ())
				{
				if (ids.Current != first)
					return true;
				}

			return false;
			}
		}

	private static string Describe (Exception ex) => ex is NotSupportedException ? ex.Message : $"{ex.GetType ().Name}: {ex.Message}";
	}