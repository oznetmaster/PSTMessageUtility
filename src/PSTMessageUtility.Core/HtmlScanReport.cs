// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Globalization;
using System.Net;
using System.Text;

namespace PSTMessageUtility.Core;

public sealed record ReportReview(PstFolder? Destination, bool PreserveHierarchy = true,
    IReadOnlyDictionary<string, string>? KeeperByFolderAndHash = null,
    IReadOnlySet<string>? SelectedMessageIds = null, bool MovingBlocked = false);

/// <summary>A self-contained, inert snapshot. Rendering never opens Outlook or changes messages.</summary>
public static class HtmlScanReport
{
    public static string GroupKey(DuplicateGroup group) => group.FolderId + ":" + group.ContentHash;

    public static string Render(ScanResult scan, ReportReview? review = null)
    {
        var html = new StringBuilder("""
<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">
<title>PSTMessageUtility — duplicate message report</title>
<style>
:root{font-family:Segoe UI,Arial,sans-serif;color:#1e3039;background:#edf2f4;line-height:1.5}
body{max-width:1180px;margin:0 auto;padding:32px 24px 64px}h1{font-size:32px;line-height:1.15;margin:8px 0 16px}h2{font-size:22px;margin:0 0 12px}h3{font-size:18px}
.eyebrow{font-size:12px;letter-spacing:.12em;text-transform:uppercase;color:#39736c;font-weight:700}.muted{color:#50636d}.card{background:white;border:1px solid #d5dfe3;border-radius:10px;padding:24px;margin:20px 0;break-inside:avoid}
.metrics{display:flex;gap:12px;flex-wrap:wrap;margin:24px 0}.metric{background:#173b45;color:white;border-radius:8px;padding:16px 24px;min-width:130px}.metric strong{display:block;font-size:30px;line-height:1.2}.metric span{font-size:13px}
dt{font-weight:600}dd{margin:0 0 12px;overflow-wrap:anywhere}.rules{display:flex;gap:8px;flex-wrap:wrap;padding:0;list-style:none}.rules li,.badge{display:inline-block;background:#e8f1ef;color:#24574f;border-radius:4px;padding:4px 9px;font-size:13px}.warning{background:#fff2d8;color:#694500;padding:12px 16px;border-left:4px solid #bb830b}.folder{font-family:Consolas,monospace;overflow-wrap:anywhere}.table-wrap{overflow-x:auto}table{width:100%;border-collapse:collapse;margin:16px 0;font-size:14px}th,td{text-align:left;vertical-align:top;border-bottom:1px solid #dce4e7;padding:10px 12px;min-width:160px;overflow-wrap:anywhere}th{background:#f1f5f6;font-weight:600}tbody th{min-width:135px;width:180px}.different td{background:#fff4dd}.keep{border-top:4px solid #207568}.copy{border-top:4px solid #92a3ad}small{font-weight:400;display:block}.identity{font-family:Consolas,monospace;font-size:12px;overflow-wrap:anywhere}a{color:#16685e}summary{cursor:pointer;color:#315e58}footer{margin-top:28px;font-size:13px;color:#50636d}
.scan-details,.folder-section,.duplicate-group{padding:0}
.scan-details>summary,.folder-section>summary,.duplicate-group>summary{padding:12px 16px}
summary:focus-visible{outline:2px solid #207568;outline-offset:2px;border-radius:6px}
.folder-section{margin:10px 0;background:#f7faf9}
.duplicate-group{margin:6px 0}
.duplicate-group>summary:hover,.folder-section>summary:hover,.scan-details>summary:hover{background:#e9f2ef;border-radius:9px}
.folder-section>summary strong,.duplicate-group>summary strong{color:#1e3039;overflow-wrap:anywhere}
.group-meta{display:block;margin:2px 0 0 17px;font-size:.86em;overflow-wrap:anywhere}
.review-needed{color:#77500c;font-weight:600}
.details-body{padding:4px 16px 16px}
@media(max-width:650px){body{padding:20px 12px}.card{padding:16px}.scan-details,.folder-section,.duplicate-group{padding:0}h1{font-size:27px}.metric{min-width:105px;padding:12px 16px}}
@media print{html,body{background:white;color:black}body{max-width:none;padding:0;font-size:10pt}.card{border-radius:0;padding:12pt;margin:14pt 0;break-inside:auto}.scan-details,.folder-section,.duplicate-group{padding:0;margin:4pt 0}.scan-details>summary,.folder-section>summary,.duplicate-group>summary{padding:4pt 8pt;break-after:avoid}.folder-section:not([open]),.duplicate-group:not([open]){break-inside:avoid}.metrics{gap:8pt}.metric{background:white;color:black;border:1px solid #aaa;min-width:80pt;padding:8pt}.metric strong{font-size:22pt}h2,h3{break-after:avoid}tr{break-inside:avoid}thead{display:table-header-group}.table-wrap{overflow:visible}table{table-layout:fixed;font-size:9pt}th,td,tbody th{min-width:0;width:auto;padding:6pt}.screen-only{display:none}}
</style></head><body><header><div class="eyebrow">PSTMessageUtility · scan snapshot</div><h1>Duplicate message report</h1>
""");
        html.Append(scan.IsCrossFolder
            ? "<p class=\"muted\">Review the locations of verified matching messages at scan time, including copies found only in the Inbox.</p></header>"
            : "<p class=\"muted\">Review matching messages within each original folder. This report has no cleanup controls and does not change messages.</p></header>");
        if (scan.Cancelled) html.Append("<p class=\"warning\"><strong>Scan cancelled.</strong> These results are incomplete and cannot be used for cleanup.</p>");
        html.Append("<div class=\"metrics\">");
        Metric(scan.IsCrossFolder ? "Matching messages" : "Extra copies",
            (scan.IsCrossFolder ? scan.Groups.Sum(g => g.Messages.Count) : scan.ExtraCopies).ToString("N0", CultureInfo.InvariantCulture));
        Metric("Duplicate groups", scan.Groups.Count.ToString("N0", CultureInfo.InvariantCulture));
        Metric("Items scanned", scan.MetadataItems.ToString("N0", CultureInfo.InvariantCulture));
        Metric("Scan time", scan.Seconds.ToString("N1", CultureInfo.InvariantCulture) + " s");
        html.Append("</div><details class=\"card scan-details\"><summary><strong>Scan details and matching rules</strong></summary><div class=\"details-body\"><dl>");
        Detail("PST", scan.Store.Name + " · " + scan.Store.FilePath);
        Detail("Scan started / finished (UTC)", Date(scan.StartedUtc) + " / " + Date(scan.FinishedUtc));
        Detail("Coverage", $"{scan.MailItems:N0} mail items · {scan.VerifiedItems:N0} of {scan.CandidateItems:N0} candidate messages verified · {scan.ExcludedFolderCount:N0} destination folders excluded · {scan.Issues.Count:N0} issues");
        if (scan.IsCrossFolder) Detail("Scan scope", "Compare across folders · review only");
        else
        {
            Detail("Proposed move destination", review?.Destination is { } target ? target.Path : "No destination selected");
            if (review?.Destination is not null) Detail("Folder layout", review.PreserveHierarchy ? "Preserve the original folder hierarchy beneath the destination" : "All selected copies go into the chosen destination folder");
            if (review?.MovingBlocked == true) Detail("Cleanup protection", "Moving is blocked for this PST in the application.");
            Detail("Review snapshot", review is null ? "Suggested keepers from the scan; no move selections recorded." : $"Current keeper choices and move selections at export time; {review.SelectedMessageIds?.Count ?? 0:N0} copies selected. These are proposals, not completed moves.");
        }
        html.Append("</dl><h3>Matching rules</h3><ul class=\"rules\">");
        foreach (var rule in new[] { "Subject", "Sender email", "Message text" }) Rule(rule, true);
        Rule("Recipients", scan.Options.Recipients); Rule("Attachment content", scan.Options.Attachments);
        Rule("Sent date/time", scan.Options.SentTime); Rule("Exact formatting", scan.Options.Formatting);
        Rule("Sender display name", scan.Options.SenderName); Rule("Internet headers", scan.Options.InternetHeaders);
        html.Append("</ul><p class=\"muted\">Message size and received time are shown for review; they are not matching criteria. Last action is Outlook's most recent recorded action, not a complete reply history. All report dates are UTC.</p></div></details>");
        if (scan.Groups.Count == 0) html.Append("<section class=\"card\"><h2>No duplicate groups found</h2><p>").Append(scan.Cancelled || scan.Issues.Count > 0 ? "Check the scan status and issues before drawing conclusions about the whole folder." : "No extra copies matched the selected rules in the scanned folders.").Append("</p></section>");
        else if (scan.IsCrossFolder)
        {
            html.Append("<section aria-labelledby=\"duplicate-groups\"><h2 id=\"duplicate-groups\">Matches across folders and in the Inbox</h2>");
            for (int i = 0; i < scan.Groups.Count; i++) WriteGroup(scan.Groups[i], i + 1);
            html.Append("</section>");
        }
        else
        {
            html.Append("<section aria-labelledby=\"duplicate-groups\"><h2 id=\"duplicate-groups\">Folders with duplicates</h2><p class=\"muted screen-only\">Expand a folder, then select a group to compare its copies. Amber rows highlight differences.</p>");
            var folders = scan.Groups.Select((group, index) => (Group: group, Number: index + 1))
                .GroupBy(entry => entry.Group.FolderId, StringComparer.Ordinal);
            foreach (var folder in folders)
            {
                int groupCount = folder.Count();
                int extraCopies = folder.Sum(entry => entry.Group.Messages.Count - 1);
                html.Append("<details class=\"card folder-section\"><summary><strong>")
                    .Append(E(folder.First().Group.FolderPath))
                    .Append("</strong><span class=\"group-meta muted\">")
                    .Append(Count(groupCount, "group", "groups")).Append(" · ")
                    .Append(Count(extraCopies, "extra copy", "extra copies"))
                    .Append("</span></summary><div class=\"details-body\">");
                foreach (var entry in folder)
                    WriteGroup(entry.Group, entry.Number);
                html.Append("</div></details>");
            }
            html.Append("</section>");
        }
        html.Append("<section class=\"card\"><h2>Scan issues</h2>");
        if (scan.Issues.Count == 0) html.Append("<p>No unreadable or unsupported candidates were reported.</p>");
        else
        {
            html.Append("<p class=\"warning\">Affected candidate groups were withheld from cleanup. Results do not prove the affected folders are duplicate-free.</p><ul>");
            foreach (var issue in scan.Issues) html.Append("<li><strong>").Append(E(issue.FolderPath)).Append("</strong>: ").Append(E(issue.Reason)).Append("</li>");
            html.Append("</ul>");
        }
        html.Append("</section><footer><span class=\"screen-only\">Expand the folders and groups you want to include before printing or saving as PDF.<br></span>This file contains message subjects, senders and identifiers; share it only with intended recipients.<br>Scan ID: ").Append(E(scan.Id.ToString())).Append("</footer></body></html>");
        return html.ToString();

        void WriteGroup(DuplicateGroup group, int number)
        {
            string keeperId = scan.IsCrossFolder ? group.SuggestedKeeperId
                : review?.KeeperByFolderAndHash?.GetValueOrDefault(GroupKey(group)) ?? group.SuggestedKeeperId;
            var keeper = group.Messages.Single(m => m.Id == keeperId);
            var messages = scan.IsCrossFolder
                ? group.Messages.OrderBy(m => scan.CrossFolderPaths!.GetValueOrDefault(m.FolderId), StringComparer.OrdinalIgnoreCase).ToArray()
                : group.Messages.OrderByDescending(m => m.Id == keeperId).ToArray();
            bool incompleteStatus = messages.Any(m => !m.State.Complete);
            html.Append("<details class=\"card duplicate-group\" id=\"group-").Append(number).Append("\"><summary><strong>")
                .Append(E(string.IsNullOrWhiteSpace(keeper.Subject) ? "(No subject)" : keeper.Subject))
                .Append("</strong><span class=\"group-meta muted\">")
                .Append(scan.IsCrossFolder
                    ? $"{Count(messages.Length, "copy", "copies")} · {Count(messages.Select(m => m.FolderId).Distinct().Count(), "folder", "folders")}"
                    : Count(messages.Length - 1, "extra copy", "extra copies"));
            if (incompleteStatus) html.Append(" · <span class=\"review-needed\">Status incomplete</span>");
            else if (group.HasStatusDifferences) html.Append(" · <span class=\"review-needed\">Status differs</span>");
            if (scan.IsCrossFolder) html.Append(" · ").Append(E(scan.MatchScope(group)));
            html.Append("</span></summary><div class=\"details-body\">");
            if (incompleteStatus) html.Append("<p class=\"warning\">Some status fields could not be read. Do not assume these copies have the same status.</p>");
            html.Append("<div class=\"table-wrap\"><table><thead><tr><th scope=\"col\">Attribute</th>");
            for (int j = 0; j < messages.Length; j++)
            {
                if (scan.IsCrossFolder)
                {
                    html.Append("<th scope=\"col\">Copy ").Append(j + 1).Append("</th>");
                    continue;
                }
                var m = messages[j]; bool isKeeper = m.Id == keeperId;
                string role = isKeeper ? review is null ? "Suggested keep" : "Keep" : review?.SelectedMessageIds?.Contains(m.Id) == true ? "Selected to move" : "Extra copy";
                html.Append("<th scope=\"col\" class=\"").Append(isKeeper ? "keep" : "copy").Append("\">Copy ").Append(j + 1).Append(" · ").Append(role).Append("<small>").Append(isKeeper ? "Remains in the original folder" : review is null ? "No move selection recorded" : review.SelectedMessageIds?.Contains(m.Id) == true ? "Proposed move only" : "Not selected to move").Append("</small></th>");
            }
            html.Append("</tr></thead><tbody>");
            if (scan.CrossFolderPaths is { } locations) Row("Folder", m => locations.GetValueOrDefault(m.FolderId, m.FolderId));
            Row("From", m => m.Sender); Row("Sent (UTC)", m => Date(m.SentUtc)); Row("Received (UTC)", m => Date(m.ReceivedUtc));
            Row("Size", m => m.SizeBytes.ToString("N0", CultureInfo.InvariantCulture) + " bytes");
            Row("Read status", m => m.State.Unread ? "Unread" : "Read"); Row("Flag", m => m.State.FlagDescription);
            Row("Flag request", m => None(m.State.FlagRequest)); Row("Categories", m => m.State.CategoryDescription);
            Row("Last action", m => m.State.LastAction); Row("Action time (UTC)", m => Date(m.State.LastVerbUtc));
            Row("Marked as task", m => YesNo(m.State.MarkedAsTask)); Row("Task start (UTC)", m => Date(m.State.TaskStartUtc));
            Row("Task due (UTC)", m => Date(m.State.TaskDueUtc)); Row("Task completed (UTC)", m => Date(m.State.TaskCompletedUtc));
            Row("Reminder set", m => YesNo(m.State.ReminderSet)); Row("Reminder time (UTC)", m => m.State.ReminderSet ? Date(m.State.ReminderUtc) : "Not active");
            Row("Importance", m => m.State.Importance switch { 0 => "Low", 1 => "Normal", 2 => "High", _ => $"Other ({m.State.Importance})" });
            Row("Sensitivity", m => m.State.Sensitivity switch { 0 => "Normal", 1 => "Personal", 2 => "Private", 3 => "Confidential", _ => $"Other ({m.State.Sensitivity})" });
            Row("Status fully read", m => YesNo(m.State.Complete));
            if (!scan.IsCrossFolder)
            {
                string proposedLocation = "No destination selected";
                if (review?.Destination is { } destination)
                    proposedLocation = FolderRouting.ContainsFolder(destination, group.FolderId, group.FolderPath)
                        ? "In destination subtree" : FolderRouting.Preview(destination, review.PreserveHierarchy ? FolderRouting.RelativeSegments(group.FolderPath) : []);
                Row("Proposed location", m => m.Id == keeperId ? "Original folder (keep)" : proposedLocation);
            }
            html.Append("</tbody></table></div><details><summary>Message identifiers and modification times</summary><dl>");
            for (int j = 0; j < messages.Length; j++) Detail($"Copy {j + 1} · modified {Date(messages[j].ModifiedUtc)}", messages[j].Id);
            html.Append("</dl></details></div></details>");

            void Row(string label, Func<ReviewedMessage, string> value)
            {
                var values = messages.Select(value).ToArray();
                html.Append(values.Distinct(StringComparer.Ordinal).Skip(1).Any() ? "<tr class=\"different\">" : "<tr>");
                html.Append("<th scope=\"row\">").Append(E(label)).Append("</th>");
                foreach (var cell in values) html.Append("<td>").Append(E(cell)).Append("</td>");
                html.Append("</tr>");
            }
        }
        void Metric(string label, string value) => html.Append("<div class=\"metric\"><strong>").Append(E(value)).Append("</strong><span>").Append(E(label)).Append("</span></div>");
        void Detail(string label, string value) => html.Append("<dt>").Append(E(label)).Append("</dt><dd>").Append(E(value)).Append("</dd>");
        void Rule(string label, bool enabled) => html.Append("<li>").Append(E(label)).Append(enabled ? " · on" : " · off").Append("</li>");
    }

    private static string E(string value) => WebUtility.HtmlEncode(value);
    private static string Count(int value, string singular, string plural)
        => value.ToString("N0", CultureInfo.InvariantCulture) + " " + (value == 1 ? singular : plural);
    private static string Date(DateTimeOffset? value) => value?.ToUniversalTime().ToString("dd MMM yyyy HH:mm:ss 'UTC'", CultureInfo.InvariantCulture) ?? "Not recorded";
    private static string YesNo(bool value) => value ? "Yes" : "No";
    private static string None(string value) => string.IsNullOrWhiteSpace(value) ? "None" : value;
}
