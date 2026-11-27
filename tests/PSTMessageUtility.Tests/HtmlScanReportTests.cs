// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Text.RegularExpressions;
using NUnit.Framework;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.Tests;

[TestFixture]
public sealed class HtmlScanReportTests
{
    private static readonly DateTimeOffset Stamp = new(2026, 11, 24, 12, 0, 0, TimeSpan.Zero);
    private static ScanResult Scan()
    {
        var first = new ReviewedMessage("a", "inbox", "Statement <script>alert(1)</script>", "sender@example.test", Stamp, Stamp, Stamp,
            1024, "content", ContentMatching.StateHash(MessageState.Empty), MessageState.Empty);
        var state = MessageState.Empty with { Categories = ["Projects & <img src=x>"], FlagStatus = 2, LastVerb = 102, Unread = true };
        var second = first with { Id = "b", SizeBytes = 2048, State = state, StateHash = ContentMatching.StateHash(state) };
        return new(Guid.NewGuid(), new("store", "Archive", @"C:\Archive.pst"), new(), null,
            Stamp, Stamp.AddSeconds(5), 40000, 40000, 2, 2, 0, false,
            [new("inbox", @"\\Archive\Inbox\Invoices", "content", [first, second], "a")], []);
    }

    [Test]
    public void MessageAndIssueTextIsEncodedAndReportHasNoExecutableOrRemoteContent()
    {
        var scan = Scan() with { Issues = [new("<folder>", null, "<img src=x onerror=alert(1)>")] };
        string html = HtmlScanReport.Render(scan);
        Assert.Multiple(() =>
        {
            Assert.That(html, Does.Contain("&lt;script&gt;alert(1)&lt;/script&gt;"));
            Assert.That(html, Does.Contain("Projects &amp; &lt;img src=x&gt;"));
            Assert.That(html, Does.Contain("&lt;img src=x onerror=alert(1)&gt;"));
            Assert.That(html, Does.Not.Contain("<script").And.Not.Contain("<img").And.Not.Contain("<iframe").And.Not.Contain("<link"));
            Assert.That(html, Does.Contain("default-src 'none'"));
            Assert.That(html, Does.Contain("Affected candidate groups were withheld"));
        });
    }

    [Test]
    public void CurrentReviewOverridesSuggestedKeeperAndIncludesStatusesAndDestinations()
    {
        var scan = Scan(); var group = scan.Groups.Single();
        var destination = new PstFolder("store", "target", "root", "Review", @"\\Archive\Review", true);
        var review = new ReportReview(destination, true, new Dictionary<string, string> { [HtmlScanReport.GroupKey(group)] = "b" }, new HashSet<string> { "a" }, true);
        string html = HtmlScanReport.Render(scan, review);
        Assert.Multiple(() =>
        {
            Assert.That(html, Does.Contain("Copy 1 · Keep").And.Contain("Copy 2 · Selected to move"));
            Assert.That(html, Does.Contain("Replied").And.Contain("Flagged").And.Contain("Unread"));
            Assert.That(html, Does.Contain("<tr class=\"different\"><th scope=\"row\">Categories</th>"));
            Assert.That(html, Does.Contain(@"\\Archive\Review\Inbox\Invoices"));
            Assert.That(html, Does.Contain("Moving is blocked").And.Contain("proposals, not completed moves"));
            Assert.That(HtmlScanReport.Render(scan, review with { PreserveHierarchy = false }), Does.Not.Contain(@"Review\Inbox\Invoices"));
        });
    }

    [Test]
    public void DuplicateGroupsStartCollapsedWithTheComparisonInsideEachDisclosure()
    {
        var scan = Scan();
        var first = scan.Groups.Single();
        var second = first with { FolderId = "sent", FolderPath = @"\\Archive\Sent Items" };
        string html = HtmlScanReport.Render(scan with { Groups = [first, second] });
        var groups = Regex.Matches(html, """<details class="card duplicate-group" id="group-\d+"><summary>(.*?)</summary>(.*?)</div></details>""",
            RegexOptions.Singleline);

        Assert.That(groups, Has.Count.EqualTo(2));
        foreach (Match group in groups)
        {
            Assert.That(group.Groups[1].Value, Does.Contain("1 extra copy").And.Contain("Status differs"));
            Assert.That(group.Groups[1].Value, Does.Not.Contain("Replied").And.Not.Contain("<table"));
            Assert.That(group.Groups[2].Value, Does.Contain("<table>").And.Contain("Replied"));
        }
    }

    [Test]
    public void GroupsFromTheSameFolderShareOneCollapsedSectionAndKeepTheirOriginalNumbers()
    {
        var scan = Scan();
        var inbox = scan.Groups.Single();
        var sent = inbox with { FolderId = "sent", FolderPath = @"\\Archive\Sent & Filed" };
        string html = HtmlScanReport.Render(scan with { Groups = [inbox, sent, inbox with { ContentHash = "other" }] });
        var folderSections = Regex.Matches(html, """<details class="card folder-section"><summary>(.*?)</summary>(.*?)(?=<details class="card folder-section">|</section>)""",
            RegexOptions.Singleline);

        Assert.That(folderSections, Has.Count.EqualTo(2));
        Assert.That(folderSections[0].Groups[1].Value, Does.Contain("2 groups · 2 extra copies"));
        Assert.That(folderSections[0].Groups[2].Value, Does.Contain("id=\"group-1\"").And.Contain("id=\"group-3\"").And.Not.Contain("id=\"group-2\""));
        Assert.That(folderSections[1].Groups[1].Value, Does.Contain("Sent &amp; Filed").And.Contain("1 group · 1 extra copy"));
        Assert.That(folderSections[1].Groups[2].Value, Does.Contain("id=\"group-2\""));
    }

    [Test]
    public void EmptyCancelledScanDoesNotClaimFolderIsDuplicateFree()
    {
        string html = HtmlScanReport.Render(Scan() with { Cancelled = true, Groups = [] });
        Assert.That(html, Does.Contain("Scan cancelled.").And.Contain("cannot be used for cleanup").And.Contain("Check the scan status and issues"));
        Assert.That(html, Does.Not.Contain("No extra copies matched"));
    }
}
