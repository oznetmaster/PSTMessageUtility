// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

namespace PSTMessageUtility.Core;

public sealed class DuplicateScanner(IMessageReader reader)
{
    public ScanResult Scan(ScanRequest request, IProgress<ScanProgress>? progress, CancellationToken cancellationToken)
    {
        if (request.Folders.Any(f => f.StoreId != request.Store.StoreId))
            throw new ArgumentException("Every source folder must belong to the selected PST.");
        if (request.Folders.Select(f => f.Id).Distinct().Count() != request.Folders.Count)
            throw new ArgumentException("Source folders must be unique.");
        var started = DateTimeOffset.UtcNow;
        var matches = new List<DuplicateGroup>(); var issues = new List<ScanIssue>();
        int metadataCount = 0, mailCount = 0, candidateCount = 0, verifiedCount = 0, excluded = 0;
        bool cancelled = false;
        List<MessageMetadata>? across = request.AcrossFolders ? [] : null;
        string? inboxId = request.AcrossFolders ? request.Folders.SingleOrDefault(folder => folder.IsInbox)?.Id : null;
        var folderPaths = request.Folders.ToDictionary(f => f.Id, f => f.Path, StringComparer.Ordinal);
        var excludedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (request.DestinationFolderId is not null)
        {
            excludedIds.Add(request.DestinationFolderId);
            bool changed;
            do
            {
                changed = false;
                foreach (var folder in request.Folders)
                    if (folder.ParentId is not null && excludedIds.Contains(folder.ParentId)) changed |= excludedIds.Add(folder.Id);
            } while (changed);
        }
        try
        {
            foreach (var folder in request.Folders)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (excludedIds.Contains(folder.Id)) { excluded++; continue; }
                if (!folder.CanContainMail) continue;
                progress?.Report(new("Reading metadata", folder.Path, metadataCount, candidateCount, verifiedCount));
                IReadOnlyList<MessageMetadata> rows;
                try { rows = reader.ReadMetadata(folder, cancellationToken); }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex) { issues.Add(new(folder.Path, null, Describe(ex))); continue; }
                metadataCount += rows.Count;
                var mail = rows.Where(r => r.MessageClass == "IPM.Note" || r.MessageClass.StartsWith("IPM.Note.", StringComparison.Ordinal)).ToArray();
                mailCount += mail.Length;
                if (across is null) VerifyCandidates(mail, folder);
                else across.AddRange(mail);
            }
            if (across is not null) VerifyCandidates(across, null);
        }
        catch (OperationCanceledException) { cancelled = true; }
        return new(Guid.NewGuid(), request.Store, request.Options, request.DestinationFolderId, started, DateTimeOffset.UtcNow,
            metadataCount, mailCount, candidateCount, verifiedCount, excluded, cancelled, matches, issues,
            across is null ? null : folderPaths, inboxId);

        void VerifyCandidates(IEnumerable<MessageMetadata> mail, PstFolder? folder)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var candidates = mail.GroupBy(r => ContentMatching.CandidateKey(r, request.Options))
                .Where(g => g.Skip(1).Any() && (folder is not null || IsInboxOrMultipleFolders(g.Select(r => r.FolderId)))).ToArray();
            candidateCount += candidates.Sum(g => g.Count());
            foreach (var candidateGroup in candidates)
            {
                var verified = new List<ReviewedMessage>(); bool completeGroup = true;
                foreach (var row in candidateGroup)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    string path = folder?.Path ?? folderPaths.GetValueOrDefault(row.FolderId, row.FolderId);
                    try
                    {
                        var message = reader.ReadMessage(request.Store.StoreId, row.Id, request.Options, cancellationToken);
                        if (message.Id != row.Id || message.FolderId != (folder?.Id ?? row.FolderId) || !folderPaths.ContainsKey(message.FolderId))
                            throw new InvalidOperationException("Message location changed during the scan.");
                        verified.Add(ContentMatching.Review(message, request.Options)); verifiedCount++;
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception ex) { completeGroup = false; issues.Add(new(path, row.Id, Describe(ex))); }
                    progress?.Report(new("Verifying content", path, metadataCount, candidateCount, verifiedCount));
                }
                if (!completeGroup) continue;
                foreach (var match in verified.GroupBy(m => m.ContentHash))
                {
                    var members = match.ToArray();
                    if (members.Length < 2 || (folder is null && !IsInboxOrMultipleFolders(members.Select(m => m.FolderId)))) continue;
                    var keeper = ContentMatching.SuggestKeeper(members);
                    matches.Add(new(keeper.FolderId, folderPaths[keeper.FolderId], match.Key, members, keeper.Id));
                }
            }
        }

        bool IsInboxOrMultipleFolders(IEnumerable<string> folderIds)
        {
            using var ids = folderIds.GetEnumerator();
            if (!ids.MoveNext()) return false;
            string first = ids.Current;
            if (first == inboxId) return true;
            while (ids.MoveNext())
                if (ids.Current != first) return true;
            return false;
        }
    }

    private static string Describe(Exception ex) => ex is NotSupportedException ? ex.Message : $"{ex.GetType().Name}: {ex.Message}";
}
