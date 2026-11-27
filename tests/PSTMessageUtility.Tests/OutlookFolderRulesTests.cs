// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using NUnit.Framework;
using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.Tests;

[TestFixture]
public sealed class OutlookFolderRulesTests
{
    [TestCase(0, null, false, 1, false, true)]
    [TestCase(0, "IPF.Note", false, 1, false, true)]
    [TestCase(0, "IPF.Note.Custom", false, 1, false, true)]
    [TestCase(0, "IPF.Imap", false, 1, false, true)]
    [TestCase(0, "IPF.Configuration", false, 1, false, false)]
    [TestCase(0, "IPF.Note.OutlookHomepage", false, 1, false, false)]
    [TestCase(0, "IPF.Note", true, 1, false, false)]
    [TestCase(0, "IPF.Note", false, 1, true, false)]
    [TestCase(0, "IPF.Note", false, 2, false, false)]
    [TestCase(1, "IPF.Appointment", false, 1, false, false)]
    public void MailScopeUsesFolderProperties(int itemType, string? containerClass, bool hidden, int type, bool rss, bool expected)
    {
        Assert.That(OutlookFolderRules.IsMailFolder(itemType, containerClass, hidden, type, rss), Is.EqualTo(expected));
    }

    [Test]
    public void StoredBinaryOrderIsHonouredUnlessOutlookIsInAlphabeticalMode()
    {
        OutlookFolderSnapshot[] siblings = [Entry("Bravo", "F33F"), Entry("Zulu", "F27F"), Entry("Alpha", "F3")];
        var defaultOrder = new Dictionary<string, int>();
        Assert.That(OutlookFolderRules.Order(siblings, defaultOrder, false).Select(f => f.Folder.Name),
            Is.EqualTo(new[] { "Zulu", "Alpha", "Bravo" }));
        Assert.That(OutlookFolderRules.Order(siblings, defaultOrder, true).Select(f => f.Folder.Name),
            Is.EqualTo(new[] { "Alpha", "Bravo", "Zulu" }));
    }

    [Test]
    public void WithoutStoredPositionsDefaultFoldersThenNamesSetTheOrder()
    {
        OutlookFolderSnapshot[] siblings = [Entry("Zulu"), Entry("Deleted Items"), Entry("Inbox"), Entry("Alpha"), Entry("Sent Items")];
        var defaultOrder = new Dictionary<string, int> { ["Inbox"] = 0, ["Sent Items"] = 1, ["Deleted Items"] = 2 };
        Assert.That(OutlookFolderRules.Order(siblings, defaultOrder, false).Select(f => f.Folder.Name),
            Is.EqualTo(new[] { "Inbox", "Sent Items", "Deleted Items", "Alpha", "Zulu" }));
    }

    private static OutlookFolderSnapshot Entry(string name, string? sortPosition = null) =>
        new(new object(), new PstFolder("store", name, "parent", name, name, true), sortPosition, false);
}
