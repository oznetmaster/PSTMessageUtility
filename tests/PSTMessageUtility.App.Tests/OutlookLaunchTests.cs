// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Threading;

using NUnit.Framework;

using PSTMessageUtility.App;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.App.Tests;

[TestFixture, Apartment (ApartmentState.STA), NonParallelizable]
public sealed class OutlookLaunchTests
	{
	private static readonly PstStore _archive = new ("AA10", "Archive", @"C:\Fixtures\Archive.pst");
	private static readonly PstFolder _inbox = new (_archive.StoreId, "BB10", "BB00", "Inbox", @"\\Archive\Inbox", true, IsInbox: true);
	private static readonly PstFolder _root = new (_archive.StoreId, "BB00", null, "Archive", @"\\Archive", false);
	private static readonly PstFolder _parent = new (_archive.StoreId, "BB20", _inbox.Id, "Projects", @"\\Archive\Inbox\Projects", false);
	private static readonly PstFolder _child = new (_archive.StoreId, "BB22", _parent.Id, "2026", @"\\Archive\Inbox\Projects\2026", true);
	private static readonly PstFolder _duplicates = new (_archive.StoreId, "BB30", _root.Id, "Duplicates", @"\\Archive\Duplicates", true);

	[Test]
	public async Task RibbonLaunchSelectsAnExactParentFolderInTheRightPst ()
		{
		var window = new MainWindow (demo: false, launch: null, safety: new ([]));
		try
			{
			var launch = OutlookFolderLaunch.Parse (new OutlookFolderLaunch (_archive.StoreId, _inbox.Id).ToArguments ().Split (' '));
			await Connect (window, launch!);
			Arrange (window);
			Assert.That (((ComboBox)window.FindName ("StoreBox")).SelectedItem, Is.SameAs (_archive));
			Assert.That (((TreeView)window.FindName ("FolderTree")).SelectedItem, Is.TypeOf<FolderNode> ().With.Property ("Folder").SameAs (_inbox));
			Assert.That (((CheckBox)window.FindName ("RecursiveBox")).IsChecked, Is.False);
			Assert.That (((CheckBox)window.FindName ("EnableMovesBox")).IsChecked, Is.False);
			Assert.That (((Button)window.FindName ("AcrossFoldersButton")).IsEnabled, Is.True);
			Assert.That (window.Rows, Is.Empty);
			}
		finally
			{
			Close (window);
			}
		}

	[Test]
	public async Task MailTreeKeepsThePstRootAndMailDescendantsOfHiddenFolders ()
		{
		var window = new MainWindow (demo: false, launch: null, safety: new ([]));
		try
			{
			await Connect (window, new (_archive.StoreId, _child.Id));
			Arrange (window);
			var tree = (TreeView)window.FindName ("FolderTree");
			FolderNode root = tree.Items.Cast<FolderNode> ().Single ();
			Assert.That (root.Folder, Is.SameAs (_root));
			Assert.That (root.Children.Select (node => node.Folder), Is.EqualTo ([_inbox, _duplicates]));
			FolderNode displayedChild = root.Children[0].Children.Single ();
			Assert.That (displayedChild.Folder, Is.SameAs (_child));
			Assert.That (tree.SelectedItem, Is.SameAs (displayedChild));
			Assert.That (((ComboBox)window.FindName ("DestinationBox")).Items.Cast<PstFolder> (), Is.EqualTo ([_inbox, _child, _duplicates]));
			}
		finally
			{
			Close (window);
			}
		}

	[Test]
	public void RibbonLaunchFromNonMailFolderPromptsForAMailFolder ()
		{
		var window = new MainWindow (demo: false, launch: null, safety: new ([]));
		try
			{
			Assert.That (async () => await Connect (window, new (_archive.StoreId, _parent.Id)),
				 Throws.InvalidOperationException.With.Message.Contains ("Open a mail folder"));
			Assert.That (((Button)window.FindName ("ScanButton")).IsEnabled, Is.False);
			}
		finally
			{
			Close (window);
			}
		}

	[Test]
	public void StaleRibbonIdentifiersNeverFallBackToInbox ()
		{
		var window = new MainWindow (demo: false, launch: null, safety: new ([]));
		try
			{
			Assert.That (async () => await Connect (window, new (_archive.StoreId, "FF11")), Throws.InvalidOperationException.With.Message.Contains ("no longer available"));
			Assert.That (((Button)window.FindName ("ScanButton")).IsEnabled, Is.False);
			Assert.That (() => OutlookFolderLaunch.Parse (["--outlook-folder", "AA10", "--demo"]), Throws.ArgumentException);
			}
		finally
			{
			Close (window);
			}
		}

	[Test]
	public async Task FolderResultsAndEligibleSelectionsSurviveAChangedDestination ()
		{
		var window = new MainWindow (demo: false, launch: null, safety: new ([]));
		try
			{
			await Connect (window, new (_archive.StoreId, _inbox.Id));
			Arrange (window);
			var destination = (ComboBox)window.FindName ("DestinationBox");
			destination.SelectedItem = _duplicates;
			DateTimeOffset stamp = DateTimeOffset.UtcNow;
			var a = new ReviewedMessage ("a", _inbox.Id, "Subject", "sender@example.test", stamp, stamp, stamp, 100, "content", "state", MessageState.Empty);
			var groups = new DuplicateGroup[]
			{
					 new(_inbox.Id, _inbox.Path, a.ContentHash, [a, a with { Id = "b" }], "a"),
					 new(_child.Id, _child.Path, a.ContentHash, [a with { Id = "c", FolderId = _child.Id }, a with { Id = "d", FolderId = _child.Id }], "c")
			};
			window.DisplayScan (new (Guid.NewGuid (), _archive, new (), _duplicates.Id, stamp, stamp, 4, 4, 4, 4, 1, false, groups, []));
			ResultRow[] rows = [.. window.Rows];
			var grid = (DataGrid)window.FindName ("ResultsGrid");
			grid.SelectedItem = rows.Single (row => row.Message.Id == "d");
			((Button)window.FindName ("SuggestButton")).RaiseEvent (new RoutedEventArgs (Button.ClickEvent));
			Assert.That (window.Rows.Where (row => row.Selected).Select (row => row.Message.Id), Is.EqualTo (["b", "d"]));

			destination.SelectedItem = _child;
			Assert.That (window.Rows, Is.EqualTo (rows));
			Assert.That (grid.SelectedItem, Is.SameAs (rows.Single (row => row.Message.Id == "d")));
			Assert.That (window.Rows.Single (row => row.Selected).Message.Id, Is.EqualTo ("b"));
			Assert.That (window.Rows.Where (row => row.Group.FolderId == _child.Id).All (row => !row.CanSelect), Is.True);
			Assert.That (((TextBox)window.FindName ("DetailsText")).Text, Does.Contain ("In destination subtree"));
			Assert.That (((TextBlock)window.FindName ("DestinationHint")).Text, Does.Contain (_duplicates.Path));
			Assert.That (((Button)window.FindName ("ExportButton")).IsEnabled, Is.True);

			destination.SelectedItem = _inbox;
			Assert.That (window.Rows, Is.EqualTo (rows));
			Assert.That (window.Rows.All (row => !row.CanSelect && !row.Selected), Is.True);
			destination.SelectedIndex = -1;
			Assert.That (window.Rows, Is.EqualTo (rows));
			Assert.That (window.Rows.Count (row => row.CanSelect), Is.EqualTo (2));
			}
		finally
			{
			Close (window);
			}
		}

	[TestCase (102)]
	[TestCase (104)]
	public async Task SelectingSuggestedCopiesKeepsTheReplyOrForwardAndLeavesOtherStatusDifferencesUnchecked (int lastAction)
		{
		var window = new MainWindow (demo: false, launch: null, safety: new ([]));
		try
			{
			await Connect (window, new (_archive.StoreId, _inbox.Id));
			DateTimeOffset stamp = DateTimeOffset.UtcNow;
			MessageState repliedState = MessageState.Empty with
				{
				LastVerb = lastAction,
				LastVerbUtc = stamp
				};
			MessageState openState = MessageState.Empty with
				{
				LastVerb = 0
				};
			MessageState categoryState = openState with
				{
				Categories = ["Important"]
				};
			var replied = new ReviewedMessage ("replied", _inbox.Id, "Subject", "sender@example.test", stamp, stamp, stamp, 100,
				 "content", ContentMatching.StateHash (repliedState), repliedState);
			ReviewedMessage open = replied with
				{
				Id = "open",
				StateHash = ContentMatching.StateHash (openState),
				State = openState
				};
			ReviewedMessage categorised = open with
				{
				Id = "categorised",
				StateHash = ContentMatching.StateHash (categoryState),
				State = categoryState
				};
			var group = new DuplicateGroup (_inbox.Id, _inbox.Path, replied.ContentHash, [replied, open, categorised], replied.Id);
			window.DisplayScan (new (Guid.NewGuid (), _archive, new (), null, stamp, stamp, 3, 3, 3, 3, 0, false, [group], []));
			Arrange (window);

			var suggest = (Button)window.FindName ("SuggestButton");
			Assert.That (suggest.Content, Is.EqualTo ("Select suggested copies"));
			suggest.RaiseEvent (new RoutedEventArgs (Button.ClickEvent));
			Assert.That (window.Rows.Where (row => row.Selected).Select (row => row.Message.Id), Is.EqualTo (["open"]));

			((DataGrid)window.FindName ("ResultsGrid")).SelectedItem = window.Rows.Single (row => row.Message.Id == "open");
			((Button)window.FindName ("KeepButton")).RaiseEvent (new RoutedEventArgs (Button.ClickEvent));
			suggest.RaiseEvent (new RoutedEventArgs (Button.ClickEvent));
			Assert.That (window.Rows.Single (row => row.IsKeeper).Message.Id, Is.EqualTo ("open"));
			Assert.That (window.Rows.Any (row => row.Selected), Is.False);
			}
		finally
			{
			Close (window);
			}
		}

	[Test]
	public async Task CrossFolderResultsShowLocationsAndDisableMoves ()
		{
		var window = new MainWindow (demo: false, launch: null, safety: new ([]), checkUndoAvailability: (_, _) => Task.FromResult (false));
		try
			{
			await Connect (window, new (_archive.StoreId, _inbox.Id));
			var moves = (CheckBox)window.FindName ("EnableMovesBox");
			Assert.That (moves.IsEnabled, Is.True);
			moves.IsChecked = true;
			DateTimeOffset stamp = DateTimeOffset.UtcNow;
			var a = new ReviewedMessage ("a", _inbox.Id, "Subject", "sender@example.test", stamp, stamp, stamp, 100, "content", "state", MessageState.Empty);
			ReviewedMessage b = a with
				{
				Id = "b",
				FolderId = _child.Id
				};
			var group = new DuplicateGroup (_inbox.Id, _inbox.Path, a.ContentHash, [a, b], a.Id);
			var result = new ScanResult (Guid.NewGuid (), _archive, new (), null, stamp, stamp, 2, 2, 2, 2, 0, false, [group], [],
				 new Dictionary<string, string> { [_inbox.Id] = _inbox.Path, [_child.Id] = _child.Path }, _inbox.Id);
			window.DisplayScan (result);
			Arrange (window);
			Assert.That (window.Rows.Select (row => row.SourceFolderPath), Is.EquivalentTo ([_inbox.Path, _child.Path]));
			Assert.That (window.Rows.All (row => row.MatchScope == "Inbox + another folder"), Is.True);
			ObservableCollection<DataGridColumn> columns = ((DataGrid)window.FindName ("ResultsGrid")).Columns;
			Assert.That (columns.Single (column => Equals (column.Header, "Source folder")).Visibility, Is.EqualTo (Visibility.Visible));
			Assert.That (columns.Single (column => Equals (column.Header, "Move destination")).Visibility, Is.EqualTo (Visibility.Collapsed));
			Assert.That (window.Rows.All (row => !row.CanSelect && !row.IsKeeper), Is.True);
			Assert.That (moves.IsEnabled, Is.True);
			Assert.That (moves.IsChecked, Is.False);
			Assert.That (((Button)window.FindName ("MoveButton")).IsEnabled, Is.False);
			Assert.That (((Button)window.FindName ("ExportButton")).IsEnabled, Is.True);

			ResultRow[] rows = [.. window.Rows];
			var summary = (TextBlock)window.FindName ("SummaryText");
			const string chooseDestination = "2 matching messages · Choose a move destination to see eligible Inbox copies";
			Assert.That (summary.Text, Is.EqualTo (chooseDestination));
			var destination = (ComboBox)window.FindName ("DestinationBox");
			destination.SelectedItem = _duplicates;
			Assert.That (window.Rows, Is.EqualTo (rows));
			Assert.That (summary.Text, Is.EqualTo ("2 matching messages · 1 eligible Inbox copies"));
			var select = (Button)window.FindName ("SuggestButton");
			Assert.That (select.Content, Is.EqualTo ("Select Inbox copies"));
			Assert.That (select.IsEnabled, Is.True);
			select.RaiseEvent (new RoutedEventArgs (Button.ClickEvent));
			Assert.That (window.Rows.Where (row => row.Selected).Select (row => row.Message.Id), Is.EqualTo (["a"]));
			var preserve = (CheckBox)window.FindName ("PreserveFoldersBox");
			Assert.That (preserve.Visibility, Is.EqualTo (Visibility.Visible));
			Assert.That (preserve.IsChecked, Is.True);
			Assert.That (window.Rows.Single (row => row.Selected).DestinationDisplay, Is.EqualTo (_duplicates.Path + @"\Inbox"));
			preserve.IsChecked = false;
			Assert.That (window.Rows.Single (row => row.Selected).DestinationDisplay, Is.EqualTo (_duplicates.Path));
			preserve.IsChecked = true;
			Assert.That (window.Rows.Single (row => row.Selected).DestinationDisplay, Is.EqualTo (_duplicates.Path + @"\Inbox"));
			Assert.That (window.Rows.Single (row => row.Message.Id == "b").CanSelect, Is.False);
			var moveButton = (Button)window.FindName ("MoveButton");
			Assert.That (moveButton.IsEnabled, Is.False);
			moves.IsChecked = true;
			Assert.That (moveButton.IsEnabled, Is.True);

			destination.SelectedItem = _child;
			Assert.That (window.Rows, Is.EqualTo (rows));
			Assert.That (window.Rows.All (row => !row.Selected && !row.CanSelect), Is.True);
			Assert.That (select.IsEnabled, Is.False);
			Assert.That (moveButton.IsEnabled, Is.False);
			Assert.That (((Button)window.FindName ("ExportButton")).IsEnabled, Is.True);
			Assert.That (summary.Text, Is.EqualTo ("2 matching messages · 0 eligible Inbox copies"));
			destination.SelectedIndex = -1;
			Assert.That (summary.Text, Is.EqualTo (chooseDestination));
			Assert.That (window.Rows, Is.EqualTo (rows));
			}
		finally
			{
			Close (window);
			}
		}

	[TestCase (false, false)]
	[TestCase (true, false)]
	[TestCase (true, true)]
	public async Task MoveResultsLeaveRemainingCopiesAvailable (bool acrossFolders, bool automatic)
		{
		var window = new MainWindow (demo: false, launch: null, safety: new ([]), checkUndoAvailability: (_, _) => Task.FromResult (false));
		try
			{
			await Connect (window, new (_archive.StoreId, _inbox.Id));
			((ComboBox)window.FindName ("DestinationBox")).SelectedItem = _duplicates;
			DateTimeOffset stamp = DateTimeOffset.UtcNow;
			var first = new ReviewedMessage ("moved-first", _inbox.Id, "Subject", "sender@example.test", stamp, stamp, stamp, 100, "hash-a", "state", MessageState.Empty);
			ReviewedMessage second = first with { Id = "moved-second" };
			ReviewedMessage later = first with { Id = "later" };
			ReviewedMessage keeper = first with { Id = "retain", FolderId = acrossFolders ? _child.Id : _inbox.Id };
			ReviewedMessage uncertain = first with { Id = "uncertain" };
			ReviewedMessage resolved = first with { Id = "resolved", ContentHash = "hash-b" };
			ReviewedMessage resolvedKeeper = keeper with { Id = "resolved-keeper", ContentHash = "hash-b" };
			ReviewedMessage[] activeGroup = automatic ? [first, second, later, keeper, uncertain] : [first, second, later, keeper];
			ReviewedMessage[] resolvedGroup = acrossFolders
				 ? [resolved, resolvedKeeper, resolvedKeeper with { Id = "resolved-filed-copy" }] : [resolved, resolvedKeeper];
			DuplicateGroup[] groups =
				[
				new (_inbox.Id, _inbox.Path, first.ContentHash, activeGroup, first.Id),
				new (_inbox.Id, _inbox.Path, resolved.ContentHash, resolvedGroup, resolved.Id)
				];
			var scan = new ScanResult (Guid.NewGuid (), _archive, new (), _duplicates.Id, stamp, stamp, 8, 8, 8, 8, 1, false, groups, [],
				 acrossFolders ? new Dictionary<string, string> { [_inbox.Id] = _inbox.Path, [_child.Id] = _child.Path } : null,
				 acrossFolders ? _inbox.Id : null);
			if (!automatic)
				window.DisplayScan (scan);
			if (!acrossFolders)
				{
				Arrange (window);
				((DataGrid)window.FindName ("ResultsGrid")).SelectedItem = window.Rows.Single (row => row.Message.Id == keeper.Id);
				((Button)window.FindName ("KeepButton")).RaiseEvent (new RoutedEventArgs (Button.ClickEvent));
				Assert.That (window.Rows.Single (row => row.IsKeeper && row.Group.ContentHash == first.ContentHash).Message.Id, Is.EqualTo (keeper.Id));
				}
			var moving = (CheckBox)window.FindName ("EnableMovesBox");
			moving.IsChecked = true;
			var outcomes = new List<MoveOutcome>
				{
				new (first.Id, "new-first", "Moved", null),
				new (second.Id, "new-second", "Moved", null),
				new (resolved.Id, "new-resolved", "Moved", null)
				};
			if (automatic)
				outcomes.Add (new (uncertain.Id, null, "NeedsInspection", "Move could not be confirmed."));

			window.RefreshResultsAfterMove (scan, new (Guid.NewGuid (), outcomes, Cancelled: false));

			Assert.That (window.Rows.Select (row => row.Message.Id), Is.EquivalentTo ([later.Id, keeper.Id]));
			Assert.That (window.Rows.All (row => !row.Selected), Is.True);
			Assert.That (moving.IsChecked, Is.True);
			if (!acrossFolders)
				Assert.That (window.Rows.Single (row => row.IsKeeper).Message.Id, Is.EqualTo (keeper.Id));
			var suggest = (Button)window.FindName ("SuggestButton");
			Assert.That (suggest.IsEnabled, Is.True);
			suggest.RaiseEvent (new RoutedEventArgs (Button.ClickEvent));
			ResultRow remaining = window.Rows.Single (row => row.Selected);
			Assert.That (remaining.Message.Id, Is.EqualTo (later.Id));
			Assert.That (remaining.DestinationDisplay, Is.EqualTo (_duplicates.Path + @"\Inbox"));
			Assert.That (((Button)window.FindName ("MoveButton")).IsEnabled, Is.True);
			}
		finally
			{
			Close (window);
			}
		}

	[Test]
	public async Task FastRecheckRequiresAnExplicitScanAndMoveOptIn ()
		{
		var window = new MainWindow (demo: false, launch: null, safety: new ([]), checkUndoAvailability: (_, _) => Task.FromResult (false));
		try
			{
			await Connect (window, new (_archive.StoreId, _inbox.Id));
			var fast = (CheckBox)window.FindName ("FastScanAndMoveBox");
			var combined = (CheckBox)window.FindName ("ScanAndMoveBox");
			var moves = (CheckBox)window.FindName ("EnableMovesBox");
			var destination = (ComboBox)window.FindName ("DestinationBox");
			destination.SelectedItem = _duplicates;
			moves.IsChecked = true;
			Assert.That (fast.IsEnabled, Is.False);
			combined.IsChecked = true;
			Assert.That (fast.IsEnabled, Is.True);
			Assert.That (fast.IsChecked, Is.False);
			fast.IsChecked = true;
			combined.IsChecked = false;
			Assert.That (fast.IsEnabled, Is.False);
			Assert.That (fast.IsChecked, Is.False);
			}
		finally
			{
			Close (window);
			}
		}

	[Test]
	public async Task UndoButtonWaitsForRestorableMovesAndDiscardsAnOldCheck ()
		{
		var pending = new TaskCompletionSource<bool> (TaskCreationOptions.RunContinuationsAsynchronously);
		int checks = 0;
		var window = new MainWindow (demo: false, launch: null, safety: new ([]), checkUndoAvailability: (store, _) =>
		{
			Assert.That (store, Is.SameAs (_archive));
			checks++;
			return pending.Task;
		});
		try
			{
			await Connect (window, new (_archive.StoreId, _inbox.Id));
			var undo = (Button)window.FindName ("UndoMoveButton");
			var moves = (CheckBox)window.FindName ("EnableMovesBox");
			Assert.That (undo.IsEnabled, Is.False);
			Assert.That (checks, Is.Zero);
			moves.IsChecked = true;
			Task refresh = window.RefreshUndoAvailabilityAsync ();
			Assert.That (undo.IsEnabled, Is.False);
			pending.SetResult (true);
			await refresh;
			Assert.That (undo.IsEnabled, Is.True);

			pending = new (TaskCreationOptions.RunContinuationsAsynchronously);
			refresh = window.RefreshUndoAvailabilityAsync ();
			pending.SetResult (false);
			await refresh;
			Assert.That (undo.IsEnabled, Is.False);

			pending = new (TaskCreationOptions.RunContinuationsAsynchronously);
			refresh = window.RefreshUndoAvailabilityAsync ();
			moves.IsChecked = false;
			pending.SetResult (true);
			await refresh;
			Assert.That (undo.IsEnabled, Is.False);
			}
		finally
			{
			Close (window);
			}
		}

	private static Task Connect (MainWindow window, OutlookFolderLaunch launch) => window.ConnectAsync (launch,
		 () => Task.FromResult<IReadOnlyList<PstStore>> ([new ("CC10", _archive.Name, @"C:\Fixtures\Other.pst"), _archive]),
		 storeId =>
		 {
			 Assert.That (storeId, Is.EqualTo (_archive.StoreId));
			 return Task.FromResult<IReadOnlyList<PstFolder>> ([_root, _inbox, _parent, _child, _duplicates]);
		 });

	private static void Arrange (MainWindow window)
		{
		var content = (FrameworkElement)window.Content;
		var size = new Size (window.Width, window.Height);
		content.Measure (size);
		content.Arrange (new Rect (size));
		content.UpdateLayout ();
		window.Dispatcher.Invoke (new Action (() => { }), DispatcherPriority.ApplicationIdle);
		}

	private static void Close (MainWindow window)
		{
		try
			{
			Assert.That (new WindowInteropHelper (window).Handle, Is.EqualTo (IntPtr.Zero));
			}
		finally
			{
			window.Close ();
			}
		}
	}
