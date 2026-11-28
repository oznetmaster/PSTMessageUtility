// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using NUnit.Framework;

using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.Tests;

[TestFixture]
public sealed class ArchiveInboxTests
	{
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