// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using NUnit.Framework;

using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.Tests;

[TestFixture]
public sealed class ArchiveInboxTests
	{
	[TestCase (null)]
	[TestCase ("absent")]
	[TestCase ("hidden")]
	[TestCase ("foreign")]
	public void IneligibleDesignatedFolderFallsBackToTheVisibleTopLevelInbox (string? designated)
		{
		var inbox = new PstFolder ("archive", "inbox", "root", "Inbox", @"\\Archive\Inbox", true);
		PstFolder hidden = inbox with
			{
			Id = "hidden",
			Name = "Hidden",
			CanContainMail = false
			};
		PstFolder foreign = inbox with
			{
			Id = "foreign",
			StoreId = "other"
			};
		Assert.That (OutlookFolderRules.ResolveInbox ("archive", "root", designated, [inbox, hidden, foreign]), Is.EqualTo (inbox));
		}

	[Test]
	public void EligibleDesignatedInboxWinsOverTheNameFallback ()
		{
		var inbox = new PstFolder ("archive", "inbox", "root", "Inbox", @"\\Archive\Inbox", true);
		PstFolder designated = inbox with
			{
			Id = "special-inbox",
			Name = "Primary",
			ParentId = "nested"
			};
		Assert.That (OutlookFolderRules.ResolveInbox ("archive", "root", "SPECIAL-INBOX", [inbox, designated]), Is.EqualTo (designated));
		}

	[Test]
	public void ArchiveInboxSelectsOnlyASingleMailFolderDirectlyUnderTheRoot ()
		{
		var inbox = new PstFolder ("archive", "inbox", "root", "Inbox", @"\\Archive\Inbox", true);
		PstFolder nested = inbox with
			{
			Id = "nested",
			ParentId = "old"
			};
		PstFolder nonMail = inbox with
			{
			Id = "non-mail",
			CanContainMail = false
			};
		Assert.That (OutlookFolderRules.FindArchiveInbox ("root", [nested, nonMail]), Is.Null);
		Assert.That (OutlookFolderRules.FindArchiveInbox ("root", [nested, nonMail, inbox]), Is.EqualTo (inbox));
		Assert.That (OutlookFolderRules.FindArchiveInbox ("root", [inbox, inbox with { Id = "second" }]), Is.Null);
		}
	}