// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using NUnit.Framework;

using PSTMessageUtility.Core;

namespace PSTMessageUtility.Tests;

[TestFixture]
public sealed class MatchingAndSafetyTests
	{
	private static readonly PstStore _store = new ("store", "Test", @"C:\Fixtures\test.pst");
	private static readonly PstFolder _inbox = new ("store", "inbox", "root", "Inbox", "Test/Inbox", true, IsInbox: true);
	private static readonly PstFolder _target = new ("store", "target", "root", "Quarantine", "Test/Quarantine", true);
	private static readonly DateTimeOffset _stamp = new (2026, 1, 1, 12, 0, 0, TimeSpan.Zero);
	private static MessageContent Message (string id, string folder = "inbox") => new (id, folder, "Subject", "sender@example.test", "Sender",
		 _stamp, _stamp, _stamp, 1000, 2, "Body", "<p>Body</p>", "", "Received: same route", [new (1, "recipient@example.test", "Recipient")],
		 [new ("file.pdf", "same-content-digest", "id", "application/pdf", 1)], MessageState.Empty);
	private static ScanResult Scan (FakeMailbox box, MatchOptions? options = null, IReadOnlyList<PstFolder>? folders = null, string? destination = null)
		 => new DuplicateScanner (box).Scan (new (_store, folders ?? [_inbox], destination, options ?? new ()), null, CancellationToken.None);
	private static WritePolicy Writable () => new (true, [@"C:\Protected\Outlook.pst"]);

	[Test]
	public void SameContentWithDifferentIdsSizesAndDeliveryTimesMatches ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b") with
			{
			SizeBytes = 5000,
			ReceivedUtc = _stamp.AddMinutes (3),
			ModifiedUtc = _stamp.AddDays (1)
			});
		ScanResult scan = Scan (box);
		Assert.That (scan.ExtraCopies, Is.EqualTo (1));
		Assert.That (scan.MetadataItems, Is.EqualTo (2));
		}
	[TestCase (false)]
	[TestCase (true)]
	public void ScanProgressAdvancesThroughMetadataAndCountsFailedChecks (bool acrossFolders)
		{
		var box = new FakeMailbox (Message ("a"), Message ("b")) { ThrowReadId = "b" };
		var progress = new RecordedScanProgress ();
		ScanResult result = new DuplicateScanner (box).Scan (
			new (_store, [_inbox], null, new (), acrossFolders), progress, CancellationToken.None);

		Assert.That (progress.Updates, Has.Some.Matches<ScanProgress> (p => p.MetadataItems == 1 && p.Fraction is > 0 and < 0.5));
		Assert.That (progress.Updates.Select (p => p.Fraction), Is.Ordered);
		Assert.That (progress.Updates[^1], Is.EqualTo (new ScanProgress ("Checking candidates", _inbox.Path, 2, 2, 2, 1)));
		Assert.That (result.VerifiedItems, Is.EqualTo (1));
		Assert.That (result.Issues, Has.Count.EqualTo (1));
		}

	[Test]
	public void MultiFolderProgressCountsAllCandidatesBeforeCheckingAny ()
		{
		var sent = new PstFolder (_store.StoreId, "sent", "root", "Sent Items", "Test/Sent Items", true);
		var box = new FakeMailbox ([Message ("inbox-a"), Message ("inbox-b"),
			 .. Enumerable.Range (0, 8).Select (i => Message ($"sent-{i}", sent.Id)),
			 Message ("excluded-a", _target.Id), Message ("excluded-b", _target.Id)]);
		var progress = new RecordedScanProgress ();
		ScanResult result = new DuplicateScanner (box).Scan (
			 new (_store, [_inbox, sent, _target], _target.Id, new ()), progress, CancellationToken.None);

		ScanProgress[] checking = [.. progress.Updates.SkipWhile (p => p.Phase == "Reading metadata")];
		Assert.That (progress.Updates.Select (p => p.Fraction), Is.Ordered);
		Assert.That (checking.Select (p => p.CheckedItems), Is.EqualTo (Enumerable.Range (0, 11)));
		Assert.That (checking.All (p => p.Phase == "Checking candidates" && p.CandidateItems == 10 && p.MetadataItems == 10), Is.True);
		Assert.That (checking[0].Fraction, Is.EqualTo (0.5));
		Assert.That (checking[2].Folder, Is.EqualTo (_inbox.Path));
		Assert.That (checking[2].Fraction, Is.EqualTo (0.6).Within (0.000001));
		Assert.That (checking[7].Folder, Is.EqualTo (sent.Path));
		Assert.That (checking[7].Fraction, Is.EqualTo (0.85).Within (0.000001));
		Assert.That (checking[^1].Fraction, Is.EqualTo (1));
		Assert.That (result.Groups.Select (g => g.Messages.Count), Is.EqualTo (new[] { 2, 8 }));
		Assert.That (result.ExcludedFolderCount, Is.EqualTo (1));
		}

	private sealed class RecordedScanProgress : IProgress<ScanProgress>
		{
		public List<ScanProgress> Updates { get; } = [];
		public void Report (ScanProgress update) => Updates.Add (update);
		}

	[Test]
	public void DefaultScanNeverMatchesAcrossSourceFolders ()
		{
		PstFolder other = _inbox with
			{
			Id = "other",
			Path = "Test/Other"
			};
		var box = new FakeMailbox (Message ("a"), Message ("b", "other"));
		Assert.That (Scan (box, folders: [_inbox, other]).ExtraCopies, Is.Zero);
		}

	[Test]
	public void CrossFolderReportDistinguishesInboxOnlyAndCrossFolderMatches ()
		{
		PstFolder other = _inbox with
			{
			Id = "other",
			Path = "Test/Other & Archive"
			};
		other = other with
			{
			IsInbox = false
			};
		PstFolder more = other with
			{
			Id = "more",
			Path = "Test/Filed"
			};
		var box = new FakeMailbox (Message ("a"), Message ("b", "other") with
			{
			State = MessageState.Empty with
				{
				FlagStatus = 2
				}
			},
			 Message ("c") with
				 {
				 TextBody = "Within folder only"
				 }, Message ("d") with
					 {
					 TextBody = "Within folder only"
					 },
			 Message ("e", "other") with
				 {
				 TextBody = "Other folders"
				 }, Message ("f", "more") with
					 {
					 TextBody = "Other folders"
					 });
		ScanResult report = new DuplicateScanner (box).Scan (new (_store, [_inbox, other, more], null, new (), AcrossFolders: true), null, CancellationToken.None);

		Assert.That (report.Issues, Is.Empty);
		var byScope = report.Groups.ToDictionary (report.MatchScope);
		Assert.That (byScope["Inbox + another folder"].Messages.Select (m => m.Id), Is.EquivalentTo (["a", "b"]));
		Assert.That (byScope["Inbox + another folder"].HasStatusDifferences, Is.True);
		Assert.That (byScope["Inbox only"].Messages.Select (m => m.Id), Is.EquivalentTo (["c", "d"]));
		Assert.That (byScope["Other folders"].Messages.Select (m => m.Id), Is.EquivalentTo (["e", "f"]));
		Assert.That (Scan (box, folders: [_inbox, other]).Groups.Single ().Messages.Select (m => m.Id), Is.EquivalentTo (["c", "d"]));
		Assert.That (() => CleanupPlanner.Create (report, _target, ["a"], Writable ()), Throws.InvalidOperationException.With.Message.Contains ("read-only"));
		Assert.That (CleanupPlanner.PreviewInboxMoves (report, _inbox, _target).Keys, Is.EqualTo (["a"]));

		string html = HtmlScanReport.Render (report, new (_target));
		Assert.That (html, Does.Contain ("Matches across folders").And.Contain (_inbox.Path).And.Contain ("Test/Other &amp; Archive"));
		Assert.That (html, Does.Contain ("Inbox only").And.Contain ("Inbox + another folder").And.Contain ("Other folders"));
		Assert.That (html, Does.Not.Contain ("Proposed location").And.Not.Contain ("Suggested keep"));
		}

	[Test]
	public void InboxCleanupMovesOnlyInboxCopiesAndRetainsFiledMatches ()
		{
		PstFolder filed = _inbox with
			{
			Id = "filed",
			Name = "Filed",
			Path = "Test/Filed",
			IsInbox = false
			};
		PstFolder insideTarget = _target with
			{
			Id = "quarantined",
			ParentId = _target.Id,
			Path = "Test/Quarantine/Already moved"
			};
		var box = new FakeMailbox (Message ("inbox-a"), Message ("inbox-b"), Message ("filed-copy", filed.Id),
			 Message ("inbox-quarantined") with
				 {
				 TextBody = "Quarantined only"
				 },
			 Message ("old-quarantined", insideTarget.Id) with
				 {
				 TextBody = "Quarantined only"
				 });
		box.SeedFolder (filed);
		box.SeedFolder (insideTarget);
		ScanResult report = new DuplicateScanner (box).Scan (new (_store, [_inbox, filed, _target, insideTarget], null, new (), AcrossFolders: true), null, CancellationToken.None);

		IReadOnlyDictionary<string, PlannedMove> eligible = CleanupPlanner.PreviewInboxMoves (report, _inbox, _target);
		Assert.That (eligible.Keys, Is.EquivalentTo (["inbox-a", "inbox-b"]));
		Assert.That (() => CleanupPlanner.CreateInboxMoves (report, _inbox, _target, ["filed-copy"], Writable ()), Throws.InvalidOperationException);
		Assert.That (() => CleanupPlanner.CreateInboxMoves (report, _inbox, _target, ["inbox-quarantined"], Writable ()), Throws.InvalidOperationException);
		Assert.That (() => CleanupPlanner.CreateInboxMoves (report, _inbox, _target, ["inbox-a"], new (true, [_store.FilePath])), Throws.InvalidOperationException);

		CleanupPlan plan = CleanupPlanner.CreateInboxMoves (report, _inbox, _target, ["inbox-a", "inbox-b"], Writable ());
		var journal = new FakeJournal ();
		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None);
		Assert.That (result.Moved, Is.EqualTo (2));
		Assert.That (box.Messages["filed-copy"].FolderId, Is.EqualTo (filed.Id));
		Assert.That (box.Messages["inbox-quarantined"].FolderId, Is.EqualTo (_inbox.Id));
		Assert.That (box.Messages["inbox-a-moved"].FolderId, Is.EqualTo (_target.Id));
		Assert.That (box.Messages["inbox-b-moved"].FolderId, Is.EqualTo (_target.Id));
		Assert.That (box.FolderCreationCalls, Is.Zero);
		Assert.That (journal.Events.All (e => e.OriginalFolderId == _inbox.Id), Is.True);
		}

	[TestCase (false)]
	[TestCase (true)]
	public void InboxCleanupMirrorsTheSourceFolder (bool batched)
		{
		var projects = new PstFolder (_store.StoreId, "projects", "root", "Projects", "Test/Projects", true);
		var filed = new PstFolder (_store.StoreId, "filed", projects.Id, "2026", "Test/Projects/2026", true);
		var bills = new PstFolder (_store.StoreId, "bills", "root", "Bills", "Test/Bills", true);
		var box = new FakeMailbox (Message ("copy-a"), Message ("keeper-a", filed.Id),
			 Message ("copy-b") with
				 {
				 Subject = "Second"
				 }, Message ("keeper-b", bills.Id) with
					 {
					 Subject = "Second"
					 });
		foreach (PstFolder? folder in new[] { projects, filed, bills })
			box.SeedFolder (folder);
		ScanResult scan = new DuplicateScanner (box).Scan (new (_store, [_inbox, filed, bills, _target], null, new (), AcrossFolders: true), null, CancellationToken.None);
		CleanupPlan plan = CleanupPlanner.CreateInboxMoves (scan, _inbox, _target, ["copy-a", "copy-b"], Writable (), preserveHierarchy: true);
		var journal = new FakeJournal ();
		var selected = new FakeSelectedMover ((_, destination, batch) =>
		{
			foreach (PlannedMove move in batch)
				{
				box.Messages[move.Message.Id] = box.Messages[move.Message.Id] with
					{
					FolderId = destination.Id
					};
				}

			return new (true, batch.Select (move => move.Message.Id).ToHashSet ());
		});

		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None, null, batched ? _ => selected : null);

		Assert.That (result.Moved, Is.EqualTo (2));
		Assert.That (journal.Events.Where (entry => entry.Stage == "Moved").Select (entry => box.GetFolder (_store.StoreId, entry.DestinationId).Path),
			 Is.EquivalentTo (["Test/Quarantine/Inbox", "Test/Quarantine/Inbox"]));
		Assert.That (box.FolderCreationCalls, Is.EqualTo (1));
		Assert.That (box.Messages["keeper-a"].FolderId, Is.EqualTo (filed.Id));
		Assert.That (box.Messages["keeper-b"].FolderId, Is.EqualTo (bills.Id));
		}

	[TestCase ("changed message")]
	[TestCase ("destination subtree")]
	[TestCase ("renamed inbox")]
	public void InboxCleanupRejectsAnInvalidatedPlan (string change)
		{
		PstFolder filed = _inbox with
			{
			Id = "filed",
			Name = "Filed",
			Path = "Test/Filed",
			IsInbox = false
			};
		var box = new FakeMailbox (Message ("inbox-copy"), Message ("filed-copy", filed.Id));
		box.SeedFolder (filed);
		ScanResult report = new DuplicateScanner (box).Scan (new (_store, [_inbox, filed, _target], null, new (), AcrossFolders: true), null, CancellationToken.None);
		CleanupPlan plan = CleanupPlanner.CreateInboxMoves (report, _inbox, _target, ["inbox-copy"], Writable (), preserveHierarchy: true);
		if (change == "destination subtree")
			{
			box.SeedFolder (filed with
				{
				ParentId = _target.Id,
				Path = _target.Path + "/Filed"
				});
			}
		else if (change == "renamed inbox")
			{
			box.SeedFolder (_inbox with
				{
				Name = "Renamed",
				Path = "Test/Renamed"
				});
			}
		else
			{
			box.Messages["filed-copy"] = box.Messages["filed-copy"] with
				{
				State = MessageState.Empty with
					{
					LastVerb = 102
					}
				};
			}

		var journal = new FakeJournal ();
		Assert.That (() => new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None), Throws.InvalidOperationException);
		Assert.That (box.MoveCalls, Is.Zero);
		Assert.That (journal.Events, Is.Empty);
		}
	[TestCase ("text")]
	[TestCase ("subject")]
	[TestCase ("sender")]
	[TestCase ("html")]
	[TestCase ("recipient")]
	[TestCase ("attachment")]
	public void DifferentComparedContentDoesNotMatch (string field)
		{
		MessageContent second = Message ("b");
		second = field switch
			{
				"text" => second with { TextBody = "Different" },
				"subject" => second with { Subject = "Different" },
				"sender" => second with { Sender = "other@example.test" },
				"html" => second with { HtmlBody = "<b>Body</b>" },
				"recipient" => second with { Recipients = [new (2, "different@example.test", "Other")] },
				_ => second with { Attachments = [new ("file.pdf", "different-content", "id", "application/pdf", 1)] }
				};
		Assert.That (Scan (new (Message ("a"), second)).ExtraCopies, Is.Zero);
		}
	[TestCase (false, 1)]
	[TestCase (true, 0)]
	public void InternetHeaderEqualityIsOptional (bool compare, int expected)
		 => Assert.That (Scan (new (Message ("a"), Message ("b") with
			 {
			 Headers = "Received: other route"
			 }), new (InternetHeaders: compare)).ExtraCopies, Is.EqualTo (expected));
	[TestCase (false, 1)]
	[TestCase (true, 0)]
	public void SenderDisplayNameEqualityIsOptional (bool compare, int expected)
		 => Assert.That (Scan (new (Message ("a"), Message ("b") with
			 {
			 SenderName = "New display name"
			 }), new (SenderName: compare)).ExtraCopies, Is.EqualTo (expected));
	[Test]
	public void IgnoringSentTimeWidensCandidateGroupingToo ()
		 => Assert.That (Scan (new (Message ("a"), Message ("b") with
			 {
			 SentUtc = _stamp.AddSeconds (1)
			 }), new (SentTime: false)).ExtraCopies, Is.EqualTo (1));
	[Test]
	public void IgnoringFormattingStillRequiresExactText ()
		{
		Assert.That (Scan (new (Message ("a"), Message ("b") with
			{
			HtmlBody = "<b>Body</b>",
			BodyFormat = 1
			}), new (Formatting: false)).ExtraCopies, Is.EqualTo (1));
		Assert.That (Scan (new (Message ("a"), Message ("b") with
			{
			TextBody = "Different"
			}), new (Formatting: false)).ExtraCopies, Is.Zero);
		}
	[Test]
	public void RecipientAndAttachmentOrderDoNotMatter ()
		{
		MessageContent first = Message ("a") with
			{
			Recipients = [new (1, "a", "A"), new (2, "b", "B")],
			Attachments = [new ("a", "1", "", "", 1), new ("b", "2", "", "", 1)]
			};
		MessageContent second = first with
			{
			Id = "b",
			Recipients = [.. first.Recipients.Reverse ()],
			Attachments = [.. first.Attachments.Reverse ()]
			};
		Assert.That (Scan (new (first, second)).ExtraCopies, Is.EqualTo (1));
		}
	[Test]
	public void DifferentRtfOrEmbeddedContentDoesNotMatch ()
		{
		Assert.That (Scan (new (Message ("a") with
			{
			BodyFormat = 3,
			RtfDigest = "rtf1"
			}, Message ("b") with
				{
				BodyFormat = 3,
				RtfDigest = "rtf2"
				})).ExtraCopies, Is.Zero);
		Assert.That (Scan (new (Message ("a") with
			{
			Attachments = [new ("message.msg", "nested1", "", "", 5)]
			}, Message ("b") with
				{
				Attachments = [new ("message.msg", "nested2", "", "", 5)]
				})).ExtraCopies, Is.Zero);
		}
	[Test]
	public void FlagAndCategoryDifferencesAreVisibleAndRequireManualSelection ()
		{
		MessageContent important = Message ("b") with
			{
			State = MessageState.Empty with
				{
				Categories = ["Important"],
				FlagStatus = 2,
				LastVerb = 102
				}
			};
		ScanResult scan = Scan (new (Message ("a"), important));
		DuplicateGroup group = scan.Groups.Single ();
		Assert.That (group.HasStatusDifferences, Is.True);
		Assert.That (group.SuggestedKeeperId, Is.EqualTo ("b"));
		Assert.That (group.Messages.Any (m => ContentMatching.CanSuggestMove (group, m)), Is.False);
		}

	[TestCase (102, 0)]
	[TestCase (102, null)]
	[TestCase (103, 0)]
	[TestCase (104, 0)]
	[TestCase (104, null)]
	public void SuggestionKeepsTheReplyOrForwardAndSelectsTheOtherCopy (int keeperAction, int? copyAction)
		{
		MessageContent copy = Message ("copy") with
			{
			State = MessageState.Empty with
				{
				LastVerb = copyAction,
				LastVerbUtc = copyAction == 0 ? _stamp : null
				}
			};
		MessageContent replied = Message ("replied") with
			{
			State = MessageState.Empty with
				{
				LastVerb = keeperAction,
				LastVerbUtc = _stamp.AddHours (1)
				}
			};
		DuplicateGroup group = Scan (new (copy, replied)).Groups.Single ();
		Assert.That (group.SuggestedKeeperId, Is.EqualTo (replied.Id));
		Assert.That (group.HasStatusDifferences, Is.True);
		Assert.That (group.Messages.Where (message => ContentMatching.CanSuggestMove (group, message)).Select (message => message.Id), Is.EqualTo ([copy.Id]));
		}
	[Test]
	public void CategoryOrderAndInactiveReminderTimeDoNotCreateFalseStatusDifferences ()
		{
		MessageState a = MessageState.Empty with
			{
			Categories = ["A", "B"],
			ReminderUtc = _stamp
			};
		MessageState b = MessageState.Empty with
			{
			Categories = ["b", "a"],
			ReminderUtc = _stamp.AddDays (1)
			};
		Assert.That (ContentMatching.StateHash (a), Is.EqualTo (ContentMatching.StateHash (b)));
		}
	[Test]
	public void UnreadableCandidateIsReportedAndItsWholeGroupWithheld ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b")) { ThrowReadId = "b" };
		ScanResult result = Scan (box);
		Assert.That (result.Groups, Is.Empty);
		Assert.That (result.Issues, Has.Count.EqualTo (1));
		Assert.That (result.VerifiedItems, Is.EqualTo (1));
		}
	[Test]
	public void ExcludesDestinationAndNestedDestinationFolders ()
		{
		PstFolder nested = _target with
			{
			Id = "nested",
			ParentId = "target",
			Path = "Test/Quarantine/Nested"
			};
		var box = new FakeMailbox (Message ("a"), Message ("b"), Message ("c", "target"), Message ("d", "target"), Message ("e", "nested"), Message ("f", "nested"));
		ScanResult result = Scan (box, folders: [_inbox, _target, nested], destination: _target.Id);
		Assert.That (result.ExtraCopies, Is.EqualTo (1));
		Assert.That (result.MetadataItems, Is.EqualTo (2));
		Assert.That (result.ExcludedFolderCount, Is.EqualTo (2));
		}
	[Test]
	public void CancellationIsReportedWithoutAUsableCleanupPlan ()
		{
		using var cancelled = new CancellationTokenSource ();
		cancelled.Cancel ();
		var box = new FakeMailbox (Message ("a"), Message ("b"));
		ScanResult result = new DuplicateScanner (box).Scan (new (_store, [_inbox], null, new ()), null, cancelled.Token);
		Assert.That (result.Cancelled, Is.True);
		_ = Assert.Throws<InvalidOperationException> (() => CleanupPlanner.Create (result, _target, ["b"], Writable ()));
		}
	[Test]
	public void ReadOnlySessionAndProtectedPathBlockCleanupBeforeAnyMove ()
		{
		ScanResult scan = Scan (new (Message ("a"), Message ("b")));
		_ = Assert.Throws<InvalidOperationException> (() => CleanupPlanner.Create (scan, _target, ["b"], new (false, [])));
		_ = Assert.Throws<InvalidOperationException> (() => CleanupPlanner.Create (scan, _target, ["b"], new (true, [@"c:\fixtures\sub\..\TEST.pst"])));
		}
	[Test]
	public void CrossPstDestinationAndSelectingAllCopiesAreRejected ()
		{
		ScanResult scan = Scan (new (Message ("a"), Message ("b")));
		_ = Assert.Throws<InvalidOperationException> (() => CleanupPlanner.Create (scan, _target with { StoreId = "other-store" }, ["b"], Writable ()));
		_ = Assert.Throws<InvalidOperationException> (() => CleanupPlanner.Create (scan, _target, ["a", "b"], Writable ()));
		_ = Assert.Throws<InvalidOperationException> (() => CleanupPlanner.Create (scan, _target, ["not-in-scan"], Writable ()));
		}
	[Test]
	public void NewDestinationKeepsOtherGroupsEligibleAndRejectsCopiesInsideItsSubtree ()
		{
		var child = new PstFolder (_store.StoreId, "target-child", _target.Id, "Child", "Test/Quarantine/Child", true);
		var box = new FakeMailbox (Message ("a"), Message ("b"), Message ("c", _target.Id), Message ("d", _target.Id),
			 Message ("e", child.Id), Message ("f", child.Id));
		box.SeedFolder (child);
		ScanResult scan = Scan (box, folders: [_inbox, _target, child]);
		Assert.That (scan.Groups.Count, Is.EqualTo (3));
		Assert.That (() => CleanupPlanner.Create (scan, _target, ["d"], Writable ()), Throws.InvalidOperationException);
		Assert.That (() => CleanupPlanner.Create (scan, _target, ["f"], Writable ()), Throws.InvalidOperationException);
		Assert.That (HtmlScanReport.Render (scan, new ReportReview (_target)), Does.Contain ("In destination subtree"));

		CleanupPlan plan = CleanupPlanner.Create (scan, _target, ["b"], Writable ());
		var journal = new FakeJournal ();
		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None);
		Assert.That (result.Moved, Is.EqualTo (1));
		Assert.That (box.Messages["b-moved"].FolderId, Is.EqualTo (_target.Id));
		Assert.That (box.Messages["f"].FolderId, Is.EqualTo (child.Id));
		}

	[Test]
	public void SourceReparentedUnderDestinationStopsCleanupBeforeWriting ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"));
		ScanResult scan = Scan (box);
		CleanupPlan plan = CleanupPlanner.Create (scan, _target, ["b"], Writable ());
		box.SeedFolder (_inbox with
			{
			ParentId = _target.Id,
			Path = "Test/Quarantine/Inbox"
			});
		var journal = new FakeJournal ();
		Assert.That (() => new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None),
			 Throws.InvalidOperationException.With.Message.Contains ("outside the destination"));
		Assert.That (box.MoveCalls, Is.Zero);
		Assert.That (journal.Events, Is.Empty);
		}
	[Test]
	public void ChangedSourceOrRetainedCopyBlocksEveryMoveInPreflight ()
		{
		foreach (string changedId in new[] { "a", "b" })
			{
			var box = new FakeMailbox (Message ("a"), Message ("b"));
			CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, ["b"], Writable ());
			box.Messages[changedId] = box.Messages[changedId] with
				{
				State = MessageState.Empty with
					{
					Categories = ["Changed after scan"]
					}
				};
			_ = Assert.Throws<InvalidOperationException> (() => new MoveCoordinator (box, Writable (), new FakeJournal ()).Execute (plan, CancellationToken.None));
			Assert.That (box.MoveCalls, Is.Zero);
			}
		}
	[Test]
	public void AdapterCannotBeReachedWhenCoordinatorPolicyIsReadOnly ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"));
		CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, ["b"], Writable ());
		_ = Assert.Throws<InvalidOperationException> (() => new MoveCoordinator (box, new (false, []), new FakeJournal ()).Execute (plan, CancellationToken.None));
		Assert.That (box.MoveCalls, Is.Zero);
		}
	[Test]
	public void JournalFailureBeforeMoveLeavesEveryMessageInPlace ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"));
		CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, ["b"], Writable ());
		_ = Assert.Throws<IOException> (() => new MoveCoordinator (box, Writable (), new FakeJournal { FailStage = "BeforeMove" }).Execute (plan, CancellationToken.None));
		Assert.That (box.MoveCalls, Is.Zero);
		Assert.That (box.Messages["b"].FolderId, Is.EqualTo ("inbox"));
		}
	[Test]
	public void MoveRecordsNewIdAndKeepsAnOriginal ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"));
		var journal = new FakeJournal ();
		var progress = new RecordedCleanupProgress ();
		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (CleanupPlanner.Create (Scan (box), _target, ["b"], Writable ()), CancellationToken.None, progress);
		Assert.That (result.Moved, Is.EqualTo (1));
		Assert.That (box.Messages["a"].FolderId, Is.EqualTo ("inbox"));
		Assert.That (journal.Events.Select (e => e.Stage), Is.EqualTo (["BeforeMove", "Moved"]));
		Assert.That (journal.Events[1].MovedId, Is.EqualTo ("b-moved"));
		Assert.That (journal.Events[0].OriginalFolderId, Is.EqualTo ("inbox"));
		Assert.That (progress.Updates, Is.EqualTo (new CleanupProgress[]
		{
				new(CleanupPhase.Verifying, 1, 1), new(CleanupPhase.Moving, 0, 1), new(CleanupPhase.Moving, 1, 1)
		}));
		}
	[Test]
	public void FailureAfterPhysicalMovePreservesUncertaintyAndDoesNotRetry ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"), Message ("c")) { ThrowAfterMove = true };
		var journal = new FakeJournal ();
		CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, ["b", "c"], Writable ());
		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None);
		Assert.That (result.Moved, Is.Zero);
		Assert.That (result.Outcomes.Single ().Status, Is.EqualTo ("NeedsInspection"));
		Assert.That (box.MoveCalls, Is.EqualTo (1));
		Assert.That (box.Messages["c"].FolderId, Is.EqualTo ("inbox"));
		Assert.That (journal.Events.Last ().Stage, Is.EqualTo ("NeedsInspection"));
		}
	[Test]
	public void CompletionJournalFailureDoesNotReportAnUnrecordedMoveAsConfirmed ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"));
		var journal = new FakeJournal { FailStage = "Moved" };
		var progress = new RecordedCleanupProgress ();
		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (CleanupPlanner.Create (Scan (box), _target, ["b"], Writable ()), CancellationToken.None, progress);
		Assert.That (result.Moved, Is.Zero);
		Assert.That (result.Outcomes.Single ().Status, Is.EqualTo ("NeedsInspection"));
		Assert.That (box.MoveCalls, Is.EqualTo (1));
		Assert.That (progress.Updates[^1], Is.EqualTo (new CleanupProgress (CleanupPhase.Moving, 0, 1)));
		}

	private sealed class RecordedCleanupProgress : IProgress<CleanupProgress>
		{
		public List<CleanupProgress> Updates { get; } = [];
		public void Report (CleanupProgress value) => Updates.Add (value);
		}

	[Test]
	public void SelectedMoverCapsBatchesAndJournalsEachConfirmedMessage ()
		{
		var copies = Enumerable.Range (1, 66).Select (i => $"copy-{i}").ToArray ();
		var box = new FakeMailbox ([Message ("keeper"), .. copies.Select (id => Message (id))]);
		var journal = new FakeJournal ();
		CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, copies, Writable ());
		var batches = new List<int> ();
		var selectedMover = new FakeSelectedMover ((source, destination, batch) =>
		{
			batches.Add (batch.Count);
			Assert.That (journal.Events.TakeLast (batch.Count).Select (entry => entry.Stage), Is.All.EqualTo ("BeforeMove"));
			Assert.That (batch.Select (move => move.Message.FolderId), Is.All.EqualTo (source.Id));
			foreach (PlannedMove move in batch)
				{
				box.Messages[move.Message.Id] = box.Messages[move.Message.Id] with
					{
					FolderId = destination.Id
					};
				}

			return new (true, batch.Select (move => move.Message.Id).ToHashSet ());
		});
		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None, null, _ => selectedMover);
		Assert.That (batches, Is.EqualTo ([64, 2]));
		Assert.That (result.Moved, Is.EqualTo (copies.Length));
		Assert.That (result.StopReason, Is.Null);
		Assert.That (journal.Events.Where (entry => entry.Stage == "Moved").Select (entry => entry.MovedId), Is.EquivalentTo (copies));
		Assert.That (box.Messages["keeper"].FolderId, Is.EqualTo (_inbox.Id));
		Assert.That (box.MoveCalls, Is.Zero);
		}

	[Test]
	public void SelectedMoverStopsAfterPartialReadbackWithoutRetrying ()
		{
		var copies = Enumerable.Range (1, 66).Select (i => $"copy-{i}").ToArray ();
		var box = new FakeMailbox ([Message ("keeper"), .. copies.Select (id => Message (id))]);
		var journal = new FakeJournal ();
		CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, copies, Writable ());
		int calls = 0;
		var selectedMover = new FakeSelectedMover ((_, _, batch) =>
		{
			calls++;
			return new (true, new HashSet<string> { batch[0].Message.Id }, "Partial completion.");
		});
		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None, null, _ => selectedMover);
		Assert.That (calls, Is.EqualTo (1));
		Assert.That (box.MoveCalls, Is.Zero);
		Assert.That (result.Moved, Is.EqualTo (1));
		Assert.That (result.Outcomes.Count (item => item.Status == "NeedsInspection"), Is.EqualTo (63));
		Assert.That (result.StopReason, Is.EqualTo ("Partial completion."));
		Assert.That (journal.Events.Count, Is.EqualTo (128));
		}

	[TestCase (false)]
	[TestCase (true)]
	public void SelectedMoverRechecksTheKeeperAfterPreflightBeforeAnyBatchWrite (bool useAlternateReader)
		{
		var box = new FakeMailbox (Message ("keeper"), Message ("copy1"), Message ("copy2"));
		var journal = new FakeJournal ();
		CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, ["copy1", "copy2"], Writable ());
		int calls = 0;
		int alternateKeeperReads = 0;
		var coordinator = useAlternateReader
			 ? new MoveCoordinator (box, Writable (), journal, (storeId, messageId, options, token) =>
			 {
				 if (messageId == "keeper")
					 alternateKeeperReads++;
				 return box.ReadCurrent (storeId, messageId, options, token);
			 })
			 : new MoveCoordinator (box, Writable (), journal);
		CleanupResult result = coordinator.Execute (plan, CancellationToken.None, null, _ =>
		{
			box.Messages["keeper"] = box.Messages["keeper"] with
				{
				State = MessageState.Empty with
					{
					Categories = ["Changed"]
					}
				};
			return new FakeSelectedMover ((_, _, _) =>
			{
				calls++;
				return new (true, new HashSet<string> ());
			});
		});
		Assert.That (calls, Is.Zero);
		Assert.That (result.Moved, Is.Zero);
		Assert.That (result.StopReason, Does.Contain ("changed after scanning"));
		Assert.That (journal.Events, Is.Empty);
		Assert.That (alternateKeeperReads, Is.EqualTo (useAlternateReader ? 3 : 0));
		}

	[Test]
	public void UndoSkipsUnconfirmedMovesAndRechecksLocationAfterPreview ()
		{
		DirectoryInfo work = Directory.CreateTempSubdirectory ("pst-undo-test-");
		try
			{
			var box = new FakeMailbox (Message ("confirmed", _target.Id), Message ("uncertain", _target.Id));
			string path = Path.Combine (work.FullName, "moves-test.jsonl");
			Guid plan = Guid.NewGuid ();
			MoveEvent Entry (string id) => new (plan, Guid.NewGuid (), "BeforeMove", _stamp, _store.StoreId, _store.FilePath,
				 id, _inbox.Id, _target.Id, null, "content");
			MoveEvent confirmed = Entry ("confirmed"), uncertain = Entry ("uncertain");
			MoveEvent foreign = Entry ("confirmed") with { StoreId = "other", PstPath = @"C:\Fixtures\Other.pst" };
			new JsonLineMoveJournal (Path.Combine (work.FullName, "moves-foreign.jsonl"))
				 .AppendBatch ([foreign, foreign with { Stage = "Moved", MovedId = "confirmed" }]);
			File.WriteAllText (Path.Combine (work.FullName, "moves-unreadable.jsonl"), "{");
			var undo = new MoveUndo (box, Writable ());
			Assert.That (undo.HasRestorableMoves (_store, work.FullName, CancellationToken.None), Is.False);

			var journal = new JsonLineMoveJournal (path);
			journal.AppendBatch ([confirmed, confirmed with { Stage = "Moved", MovedId = "confirmed" },
				 uncertain, uncertain with { Stage = "NeedsInspection" }]);
			Assert.That (undo.HasRestorableMoves (_store, work.FullName, CancellationToken.None), Is.True);
			MoveUndoPreview preview = undo.Preview (_store, path, CancellationToken.None);
			Assert.That (preview.Moves.Select (move => move.Entry.MovedId), Is.EqualTo (new[] { "confirmed" }));
			Assert.That (preview.Unavailable, Is.EqualTo (1));
			Assert.That (() => new MoveUndo (box, new (false, [])).Execute (preview, null, CancellationToken.None),
				 Throws.InvalidOperationException.With.Message.Contains ("read-only"));
			box.Messages["confirmed"] = box.Messages["confirmed"] with { FolderId = _inbox.Id };
			Assert.That (undo.HasRestorableMoves (_store, work.FullName, CancellationToken.None), Is.False);
			MoveUndoResult result = undo.Execute (preview, null, CancellationToken.None);
			Assert.That (result.Restored, Is.Zero);
			Assert.That (result.Skipped, Is.EqualTo (1));
			Assert.That (box.MoveCalls, Is.Zero);
			Assert.That (File.ReadAllLines (path), Has.Length.EqualTo (4));
			journal.AppendBatch ([confirmed with { Stage = "BeforeUndo", MovedId = "confirmed" },
				 confirmed with { Stage = "Undone", MovedId = "restored" }]);
			box.Messages["confirmed"] = box.Messages["confirmed"] with { FolderId = _target.Id };
			Assert.That (undo.HasRestorableMoves (_store, work.FullName, CancellationToken.None), Is.False);
			}
		finally
			{
			work.Delete (recursive: true);
			}
		}

	private sealed class FakeSelectedMover (Func<PstFolder, PstFolder, IReadOnlyList<PlannedMove>, SelectedMoveReceipt> move) : ISelectedMessageMover
		{
		public SelectedMoveReceipt Move (PstFolder source, PstFolder destination, IReadOnlyList<PlannedMove> moves) => move (source, destination, moves);
		public void Dispose ()
			{
			}
		}
	[Test]
	public void LaterJournalFailurePreservesPreviouslyConfirmedMoveCount ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"), Message ("c"));
		var journal = new FakeJournal { FailBeforeNumber = 2 };
		CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, ["b", "c"], Writable ());
		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None);
		Assert.That (result.Moved, Is.EqualTo (1));
		Assert.That (result.Outcomes.Last ().Status, Is.EqualTo ("NotMoved"));
		Assert.That (box.MoveCalls, Is.EqualTo (1));
		Assert.That (box.Messages["c"].FolderId, Is.EqualTo ("inbox"));
		}
	[Test]
	public void ForgedPlanWithDifferentContentCannotMoveAnUnrelatedMessage ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"), Message ("unrelated") with
			{
			TextBody = "Unrelated"
			});
		ScanResult scan = Scan (box);
		CleanupPlan plan = CleanupPlanner.Create (scan, _target, ["b"], Writable ());
		ReviewedMessage unrelated = ContentMatching.Review (box.Messages["unrelated"], new ());
		CleanupPlan forged = plan with
			{
			Moves = [new (unrelated, plan.Moves[0].Keeper)]
			};
		_ = Assert.Throws<InvalidOperationException> (() => new MoveCoordinator (box, Writable (), new FakeJournal ()).Execute (forged, CancellationToken.None));
		Assert.That (box.MoveCalls, Is.Zero);
		}
	[Test]
	public void PreservesFullSourceHierarchyUnderChosenDestinationAndJournalsFolderCreation ()
		{
		PstFolder source = _inbox with
			{
			Path = @"\\Test\Inbox\Invoices"
			};
		var box = new FakeMailbox (Message ("a"), Message ("b"));
		CleanupPlan plan = CleanupPlanner.Create (Scan (box, folders: [source]), _target, ["b"], Writable (), true);
		var journal = new FakeJournal ();
		Assert.That (plan.Moves[0].DestinationSubfolders, Is.EqualTo (["Inbox", "Invoices"]));
		CleanupResult result = new MoveCoordinator (box, Writable (), journal).Execute (plan, CancellationToken.None);
		Assert.That (result.Moved, Is.EqualTo (1));
		Assert.That (box.Messages["b-moved"].FolderId, Is.EqualTo ("target/Inbox/Invoices"));
		Assert.That (box.FolderCreationCalls, Is.EqualTo (2));
		Assert.That (journal.Events.Count (e => e.Stage == "FolderCreated"), Is.EqualTo (2));
		}
	[Test]
	public void ReusesMatchingDestinationFolderAndRejectsNonMailFolder ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"));
		box.SeedFolder (new ("store", "already", "target", "Inbox", "Test/Quarantine/Inbox", true));
		CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, ["b"], Writable (), true);
		CleanupResult result = new MoveCoordinator (box, Writable (), new FakeJournal ()).Execute (plan, CancellationToken.None);
		Assert.That (result.Moved, Is.EqualTo (1));
		Assert.That (box.FolderCreationCalls, Is.Zero);
		Assert.That (box.Messages["b-moved"].FolderId, Is.EqualTo ("already"));
		var bad = new FakeMailbox (Message ("a"), Message ("b"));
		bad.SeedFolder (new ("store", "calendar", "target", "Inbox", "Test/Quarantine/Inbox", false));
		CleanupPlan badPlan = CleanupPlanner.Create (Scan (bad), _target, ["b"], Writable (), true);
		_ = Assert.Throws<InvalidOperationException> (() => new MoveCoordinator (bad, Writable (), new FakeJournal ()).Execute (badPlan, CancellationToken.None));
		Assert.That (bad.MoveCalls, Is.Zero);
		Assert.That (bad.FolderCreationCalls, Is.Zero);
		}
	[Test]
	public void ReadOnlyPolicyBlocksHierarchyCreationAndRootMessagesUseDestinationRoot ()
		{
		var box = new FakeMailbox (Message ("a"), Message ("b"));
		CleanupPlan plan = CleanupPlanner.Create (Scan (box), _target, ["b"], Writable (), true);
		_ = Assert.Throws<InvalidOperationException> (() => new MoveCoordinator (box, new (false, []), new FakeJournal ()).Execute (plan, CancellationToken.None));
		Assert.That (box.FolderCreationCalls, Is.Zero);
		Assert.That (box.MoveCalls, Is.Zero);
		Assert.That (FolderRouting.RelativeSegments (@"\\Personal Folders"), Is.Empty);
		_ = Assert.Throws<InvalidOperationException> (() => FolderRouting.Validate (["Inbox", ".."]));
		}

	private sealed class FakeJournal : IMoveJournal
		{
		public string? FailStage
			{
			get; init;
			}
		public int? FailBeforeNumber
			{
			get; init;
			}
		private int _beforeCount;
		public List<MoveEvent> Events { get; } = [];
		public void Append (MoveEvent entry)
			{
			if (entry.Stage == "BeforeMove")
				_beforeCount++;
			if (entry.Stage == FailStage || (entry.Stage == "BeforeMove" && _beforeCount == FailBeforeNumber))
				throw new IOException ("Simulated journal failure");
			Events.Add (entry);
			}
		}
	private sealed class FakeMailbox (params MessageContent[] messages) : IMessageReader, IMessageMover
		{
		public Dictionary<string, MessageContent> Messages { get; } = messages.ToDictionary (m => m.Id);
		public string? ThrowReadId
			{
			get; init;
			}
		public bool ThrowAfterMove
			{
			get; init;
			}
		public int MoveCalls
			{
			get; private set;
			}
		public int FolderCreationCalls
			{
			get; private set;
			}
		private readonly Dictionary<string, PstFolder> _folders = new () { { _inbox.Id, _inbox }, { _target.Id, _target } };
		public void SeedFolder (PstFolder folder) => _folders[folder.Id] = folder;
		public IReadOnlyList<MessageMetadata> ReadMetadata (PstFolder folder, CancellationToken cancellationToken, Action<int, int>? progress = null)
			{
			MessageMetadata[] rows = [.. Messages.Values.Where (m => m.FolderId == folder.Id)
				.Select (m => new MessageMetadata (m.Id, folder.Id, "IPM.Note", m.Subject, m.Sender, m.SentUtc))];
			for (int i = 1; i <= rows.Length; i++)
				progress?.Invoke (i, rows.Length);
			return rows;
			}
		public MessageContent ReadMessage (string storeId, string messageId, MatchOptions options, CancellationToken cancellationToken)
			{
			cancellationToken.ThrowIfCancellationRequested ();
			return messageId == ThrowReadId ? throw new NotSupportedException ("Unreadable attachment") : Messages[messageId];
			}
		public PstStore GetStore (string storeId) => _store;
		public string? GetInboxId (string storeId) => _folders.Values.SingleOrDefault (f => f.StoreId == storeId && f.IsInbox)?.Id;
		public PstFolder GetFolder (string storeId, string folderId) => _folders[folderId];
		public PstFolder? FindChildFolder (string storeId, string parentId, string name) => _folders.Values.SingleOrDefault (f => f.StoreId == storeId && f.ParentId == parentId && f.Name.Equals (name, StringComparison.OrdinalIgnoreCase));
		public PstFolder CreateChildFolder (string storeId, string parentId, string name)
			{
			FolderCreationCalls++;
			var created = new PstFolder (storeId, parentId + "/" + name, parentId, name, _folders[parentId].Path + "/" + name, true);
			_folders[created.Id] = created;
			return created;
			}
		public ReviewedMessage ReadCurrent (string storeId, string messageId, MatchOptions options, CancellationToken cancellationToken) => ContentMatching.Review (ReadMessage (storeId, messageId, options, cancellationToken), options);
		public string Move (string storeId, string messageId, string destinationFolderId)
			{
			MoveCalls++;
			MessageContent message = Messages[messageId];
			_ = Messages.Remove (messageId);
			string newId = messageId + "-moved";
			Messages[newId] = message with
				{
				Id = newId,
				FolderId = destinationFolderId
				};
			return ThrowAfterMove ? throw new IOException ("Simulated failure after physical move") : newId;
			}
		public bool IsInFolder (string storeId, string messageId, string folderId) => Messages[messageId].FolderId == folderId;
		}
	}
