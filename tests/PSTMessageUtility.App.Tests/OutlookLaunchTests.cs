// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Threading;
using NUnit.Framework;
using PSTMessageUtility.App;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.App.Tests;

[TestFixture, Apartment(ApartmentState.STA), NonParallelizable]
public sealed class OutlookLaunchTests
{
    private static readonly PstStore Archive = new("AA10", "Archive", @"C:\Fixtures\Archive.pst");
    private static readonly PstFolder Inbox = new(Archive.StoreId, "BB10", "BB00", "Inbox", @"\\Archive\Inbox", true, IsInbox: true);
    private static readonly PstFolder Root = new(Archive.StoreId, "BB00", null, "Archive", @"\\Archive", false);
    private static readonly PstFolder Parent = new(Archive.StoreId, "BB20", Inbox.Id, "Projects", @"\\Archive\Inbox\Projects", false);
    private static readonly PstFolder Child = new(Archive.StoreId, "BB22", Parent.Id, "2026", @"\\Archive\Inbox\Projects\2026", true);
    private static readonly PstFolder Duplicates = new(Archive.StoreId, "BB30", Root.Id, "Duplicates", @"\\Archive\Duplicates", true);

    [Test]
    public async Task RibbonLaunchSelectsAnExactParentFolderInTheRightPst()
    {
        var window = new MainWindow(demo: false);
        try
        {
            var launch = OutlookFolderLaunch.Parse(new OutlookFolderLaunch(Archive.StoreId, Inbox.Id).ToArguments().Split(' '));
            await Connect(window, launch!);
            Arrange(window);
            Assert.That(((ComboBox)window.FindName("StoreBox")).SelectedItem, Is.SameAs(Archive));
            Assert.That(((TreeView)window.FindName("FolderTree")).SelectedItem, Is.TypeOf<FolderNode>().With.Property("Folder").SameAs(Inbox));
            Assert.That(((CheckBox)window.FindName("RecursiveBox")).IsChecked, Is.False);
            Assert.That(((CheckBox)window.FindName("EnableMovesBox")).IsChecked, Is.False);
            Assert.That(((Button)window.FindName("AcrossFoldersButton")).IsEnabled, Is.True);
            Assert.That(window.Rows, Is.Empty);
        }
        finally { Close(window); }
    }

    [Test]
    public async Task MailTreeKeepsThePstRootAndMailDescendantsOfHiddenFolders()
    {
        var window = new MainWindow(demo: false);
        try
        {
            await Connect(window, new(Archive.StoreId, Child.Id));
            Arrange(window);
            var tree = (TreeView)window.FindName("FolderTree");
            var root = tree.Items.Cast<FolderNode>().Single();
            Assert.That(root.Folder, Is.SameAs(Root));
            Assert.That(root.Children.Select(node => node.Folder), Is.EqualTo(new[] { Inbox, Duplicates }));
            var displayedChild = root.Children[0].Children.Single();
            Assert.That(displayedChild.Folder, Is.SameAs(Child));
            Assert.That(tree.SelectedItem, Is.SameAs(displayedChild));
            Assert.That(((ComboBox)window.FindName("DestinationBox")).Items.Cast<PstFolder>(), Is.EqualTo(new[] { Inbox, Child, Duplicates }));
        }
        finally { Close(window); }
    }

    [Test]
    public void RibbonLaunchFromNonMailFolderPromptsForAMailFolder()
    {
        var window = new MainWindow(demo: false);
        try
        {
            Assert.That(async () => await Connect(window, new(Archive.StoreId, Parent.Id)),
                Throws.InvalidOperationException.With.Message.Contains("Open a mail folder"));
            Assert.That(((Button)window.FindName("ScanButton")).IsEnabled, Is.False);
        }
        finally { Close(window); }
    }

    [Test]
    public void StaleRibbonIdentifiersNeverFallBackToInbox()
    {
        var window = new MainWindow(demo: false);
        try
        {
            Assert.That(async () => await Connect(window, new(Archive.StoreId, "FF11")), Throws.InvalidOperationException.With.Message.Contains("no longer available"));
            Assert.That(((Button)window.FindName("ScanButton")).IsEnabled, Is.False);
            Assert.That(() => OutlookFolderLaunch.Parse(["--outlook-folder", "AA10", "--demo"]), Throws.ArgumentException);
        }
        finally { Close(window); }
    }

    [Test]
    public async Task FolderResultsAndEligibleSelectionsSurviveAChangedDestination()
    {
        var window = new MainWindow(demo: false);
        try
        {
            await Connect(window, new(Archive.StoreId, Inbox.Id));
            Arrange(window);
            var destination = (ComboBox)window.FindName("DestinationBox");
            destination.SelectedItem = Duplicates;
            var stamp = DateTimeOffset.UtcNow;
            var a = new ReviewedMessage("a", Inbox.Id, "Subject", "sender@example.test", stamp, stamp, stamp, 100, "content", "state", MessageState.Empty);
            var groups = new DuplicateGroup[]
            {
                new(Inbox.Id, Inbox.Path, a.ContentHash, [a, a with { Id = "b" }], "a"),
                new(Child.Id, Child.Path, a.ContentHash, [a with { Id = "c", FolderId = Child.Id }, a with { Id = "d", FolderId = Child.Id }], "c")
            };
            window.DisplayScan(new(Guid.NewGuid(), Archive, new(), Duplicates.Id, stamp, stamp, 4, 4, 4, 4, 1, false, groups, []));
            var rows = window.Rows.ToArray();
            var grid = (DataGrid)window.FindName("ResultsGrid");
            grid.SelectedItem = rows.Single(row => row.Message.Id == "d");
            ((Button)window.FindName("SuggestButton")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Assert.That(window.Rows.Where(row => row.Selected).Select(row => row.Message.Id), Is.EqualTo(new[] { "b", "d" }));

            destination.SelectedItem = Child;
            Assert.That(window.Rows, Is.EqualTo(rows));
            Assert.That(grid.SelectedItem, Is.SameAs(rows.Single(row => row.Message.Id == "d")));
            Assert.That(window.Rows.Single(row => row.Selected).Message.Id, Is.EqualTo("b"));
            Assert.That(window.Rows.Where(row => row.Group.FolderId == Child.Id).All(row => !row.CanSelect), Is.True);
            Assert.That(((TextBox)window.FindName("DetailsText")).Text, Does.Contain("In destination subtree"));
            Assert.That(((TextBlock)window.FindName("DestinationHint")).Text, Does.Contain(Duplicates.Path));
            Assert.That(((Button)window.FindName("ExportButton")).IsEnabled, Is.True);

            destination.SelectedItem = Inbox;
            Assert.That(window.Rows, Is.EqualTo(rows));
            Assert.That(window.Rows.All(row => !row.CanSelect && !row.Selected), Is.True);
            destination.SelectedIndex = -1;
            Assert.That(window.Rows, Is.EqualTo(rows));
            Assert.That(window.Rows.Count(row => row.CanSelect), Is.EqualTo(2));
        }
        finally { Close(window); }
    }

    [Test]
    public async Task SelectingSuggestedCopiesKeepsTheReplyAndLeavesOtherStatusDifferencesUnchecked()
    {
        var window = new MainWindow(demo: false);
        try
        {
            await Connect(window, new(Archive.StoreId, Inbox.Id));
            var stamp = DateTimeOffset.UtcNow;
            var repliedState = MessageState.Empty with { LastVerb = 102, LastVerbUtc = stamp };
            var openState = MessageState.Empty with { LastVerb = 0 };
            var categoryState = openState with { Categories = ["Important"] };
            var replied = new ReviewedMessage("replied", Inbox.Id, "Subject", "sender@example.test", stamp, stamp, stamp, 100,
                "content", ContentMatching.StateHash(repliedState), repliedState);
            var open = replied with { Id = "open", StateHash = ContentMatching.StateHash(openState), State = openState };
            var categorised = open with { Id = "categorised", StateHash = ContentMatching.StateHash(categoryState), State = categoryState };
            var group = new DuplicateGroup(Inbox.Id, Inbox.Path, replied.ContentHash, [replied, open, categorised], replied.Id);
            window.DisplayScan(new(Guid.NewGuid(), Archive, new(), null, stamp, stamp, 3, 3, 3, 3, 0, false, [group], []));
            Arrange(window);

            var suggest = (Button)window.FindName("SuggestButton");
            Assert.That(suggest.Content, Is.EqualTo("Select suggested copies"));
            suggest.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Assert.That(window.Rows.Where(row => row.Selected).Select(row => row.Message.Id), Is.EqualTo(new[] { "open" }));

            ((DataGrid)window.FindName("ResultsGrid")).SelectedItem = window.Rows.Single(row => row.Message.Id == "open");
            ((Button)window.FindName("KeepButton")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            suggest.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Assert.That(window.Rows.Single(row => row.IsKeeper).Message.Id, Is.EqualTo("open"));
            Assert.That(window.Rows.Any(row => row.Selected), Is.False);
        }
        finally { Close(window); }
    }

    [Test]
    public async Task CrossFolderResultsShowLocationsAndDisableMoves()
    {
        var window = new MainWindow(demo: false);
        try
        {
            await Connect(window, new(Archive.StoreId, Inbox.Id));
            var moves = (CheckBox)window.FindName("EnableMovesBox");
            Assert.That(moves.IsEnabled, Is.True);
            moves.IsChecked = true;
            var stamp = DateTimeOffset.UtcNow;
            var a = new ReviewedMessage("a", Inbox.Id, "Subject", "sender@example.test", stamp, stamp, stamp, 100, "content", "state", MessageState.Empty);
            var b = a with { Id = "b", FolderId = Child.Id };
            var group = new DuplicateGroup(Inbox.Id, Inbox.Path, a.ContentHash, [a, b], a.Id);
            var result = new ScanResult(Guid.NewGuid(), Archive, new(), null, stamp, stamp, 2, 2, 2, 2, 0, false, [group], [],
                new Dictionary<string, string> { [Inbox.Id] = Inbox.Path, [Child.Id] = Child.Path }, Inbox.Id);
            window.DisplayScan(result);
            Arrange(window);
            Assert.That(window.Rows.Select(row => row.SourceFolderPath), Is.EquivalentTo(new[] { Inbox.Path, Child.Path }));
            Assert.That(window.Rows.All(row => row.MatchScope == "Inbox + another folder"), Is.True);
            var columns = ((DataGrid)window.FindName("ResultsGrid")).Columns;
            Assert.That(columns.Single(column => Equals(column.Header, "Source folder")).Visibility, Is.EqualTo(Visibility.Visible));
            Assert.That(columns.Single(column => Equals(column.Header, "Move destination")).Visibility, Is.EqualTo(Visibility.Collapsed));
            Assert.That(window.Rows.All(row => !row.CanSelect && !row.IsKeeper), Is.True);
            Assert.That(moves.IsEnabled, Is.False);
            Assert.That(moves.IsChecked, Is.False);
            Assert.That(((Button)window.FindName("MoveButton")).IsEnabled, Is.False);
            Assert.That(((Button)window.FindName("ExportButton")).IsEnabled, Is.True);

            var rows = window.Rows.ToArray();
            var destination = (ComboBox)window.FindName("DestinationBox");
            destination.SelectedItem = Duplicates;
            Assert.That(window.Rows, Is.EqualTo(rows));
            var select = (Button)window.FindName("SuggestButton");
            Assert.That(select.Content, Is.EqualTo("Select Inbox copies"));
            Assert.That(select.IsEnabled, Is.True);
            select.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Assert.That(window.Rows.Where(row => row.Selected).Select(row => row.Message.Id), Is.EqualTo(new[] { "a" }));
            var preserve = (CheckBox)window.FindName("PreserveFoldersBox");
            Assert.That(preserve.Visibility, Is.EqualTo(Visibility.Visible));
            Assert.That(preserve.IsChecked, Is.True);
            Assert.That(window.Rows.Single(row => row.Selected).DestinationDisplay, Is.EqualTo(Duplicates.Path + @"\Inbox\Projects\2026"));
            preserve.IsChecked = false;
            Assert.That(window.Rows.Single(row => row.Selected).DestinationDisplay, Is.EqualTo(Duplicates.Path));
            preserve.IsChecked = true;
            Assert.That(window.Rows.Single(row => row.Selected).DestinationDisplay, Is.EqualTo(Duplicates.Path + @"\Inbox\Projects\2026"));
            Assert.That(window.Rows.Single(row => row.Message.Id == "b").CanSelect, Is.False);
            var moveButton = (Button)window.FindName("MoveButton");
            Assert.That(moveButton.IsEnabled, Is.False);
            moves.IsChecked = true;
            Assert.That(moveButton.IsEnabled, Is.True);

            destination.SelectedItem = Child;
            Assert.That(window.Rows, Is.EqualTo(rows));
            Assert.That(window.Rows.All(row => !row.Selected && !row.CanSelect), Is.True);
            Assert.That(select.IsEnabled, Is.False);
            Assert.That(moveButton.IsEnabled, Is.False);
            Assert.That(((Button)window.FindName("ExportButton")).IsEnabled, Is.True);
        }
        finally { Close(window); }
    }

    private static Task Connect(MainWindow window, OutlookFolderLaunch launch) => window.ConnectAsync(launch,
        () => Task.FromResult<IReadOnlyList<PstStore>>([new("CC10", Archive.Name, @"C:\Fixtures\Other.pst"), Archive]),
        storeId =>
        {
            Assert.That(storeId, Is.EqualTo(Archive.StoreId));
            return Task.FromResult<IReadOnlyList<PstFolder>>([Root, Inbox, Parent, Child, Duplicates]);
        });

    private static void Arrange(MainWindow window)
    {
        var content = (FrameworkElement)window.Content;
        var size = new Size(window.Width, window.Height);
        content.Measure(size);
        content.Arrange(new Rect(size));
        content.UpdateLayout();
        window.Dispatcher.Invoke(new Action(() => { }), DispatcherPriority.ApplicationIdle);
    }

    private static void Close(MainWindow window)
    {
        try { Assert.That(new WindowInteropHelper(window).Handle, Is.EqualTo(IntPtr.Zero)); }
        finally { window.Close(); }
    }
}
