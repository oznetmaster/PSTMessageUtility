// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using NUnit.Framework;
using PSTMessageUtility.App;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.App.Tests;

/// <summary>Real WPF controls and handlers, with no Show, native window or global input.</summary>
[TestFixture, Apartment(ApartmentState.STA), NonParallelizable]
public sealed class WindowTests
{
    private MainWindow window = null!;
    private T Control<T>(string name) where T : FrameworkElement => (T)window.FindName(name);
    private void Settle() => window.Dispatcher.Invoke(new Action(() => { }), DispatcherPriority.ApplicationIdle,
        CancellationToken.None, TimeSpan.FromSeconds(10));
    [OneTimeSetUp]
    public void LoadApplicationStylesWithoutRunningTheApplication()
    {
        var app = new PSTMessageUtility.App.App { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        app.InitializeComponent(); // Resources only. Never calls Run/OnStartup or shows a window.
    }
    private void Click(string name)
    {
        var button = Control<Button>(name);
        Assert.That(button.IsEnabled, Is.True, name + " should be available");
        button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent)); Settle();
    }

    [SetUp]
    public void LoadOfflineSampleWithoutShowingAWindow()
    {
        window = new MainWindow(demo: true);
        // Loaded initialises the sample using the production event handler; no Outlook connection.
        window.RaiseEvent(new RoutedEventArgs(FrameworkElement.LoadedEvent));
        // Realise the initial tree selection before the app's queued sample scan is displayed.
        var content = (FrameworkElement)window.Content;
        var size = new Size(window.Width, window.Height);
        content.Measure(size); content.Arrange(new Rect(size)); content.UpdateLayout(); Settle();
        Assert.That(window.Rows, Has.Count.EqualTo(6));
        Assert.That(window.Icon, Is.InstanceOf<BitmapSource>());
        Assert.That(window.IsVisible, Is.False);
        Assert.That(new WindowInteropHelper(window).Handle, Is.EqualTo(IntPtr.Zero));
    }

    [TearDown]
    public void CloseOfflineSample()
    {
        try
        {
            Assert.That(window.IsVisible, Is.False);
            Assert.That(new WindowInteropHelper(window).Handle, Is.EqualTo(IntPtr.Zero), "The test must never create a native window.");
            TestContext.Progress.WriteLine("Verified: no visible/native window; no mouse/keyboard injection; offline sample only.");
        }
        finally { window.Close(); }
    }

    [Test]
    public void CancelledScanLabelsPartialResultsAndSeparatesReadCountFromDuplicates()
    {
        var group = window.Rows[0].Group;
        var store = new PstStore("demo", "Archive", @"C:\Sample\Archive.pst");
        var stamp = DateTimeOffset.UtcNow;
        window.DisplayScan(new(Guid.NewGuid(), store, new(), null, stamp, stamp, 485, 485, 20, 10, 0, true, [group], []));
        Assert.That(Control<TextBlock>("SummaryText").Text, Does.StartWith("Partial results").And.Contain("extra copies"));
        Assert.That(Control<TextBlock>("StatusText").Text, Does.Contain("485 items read").And.Contain("cleanup unavailable"));
        Assert.That(Control<Button>("MoveButton").IsEnabled, Is.False);
        Assert.That(Control<Button>("SuggestButton").IsEnabled, Is.False);
    }

    [Test]
    public void MoveProgressSeparatesVerificationFromConfirmedMoves()
    {
        var panel = Control<StackPanel>("MoveProgressPanel");
        var bar = Control<ProgressBar>("MoveProgressBar");
        var text = Control<TextBlock>("MoveProgressText");
        Assert.That(panel.Visibility, Is.EqualTo(Visibility.Collapsed));
        window.DisplayMoveProgress(new(CleanupPhase.Verifying, 100, 485));
        Assert.That(panel.Visibility, Is.EqualTo(Visibility.Visible));
        Assert.That(bar.IsIndeterminate, Is.False);
        Assert.That(bar.Maximum, Is.EqualTo(485));
        Assert.That(bar.Value, Is.EqualTo(100));
        Assert.That(text.Text, Does.Contain("100 of 485 checked"));
        window.DisplayMoveProgress(new(CleanupPhase.Moving, 405, 485));
        Assert.That(bar.Value, Is.EqualTo(405));
        Assert.That(text.Text, Does.Contain("405 of 485 confirmed"));
    }

    [Test]
    public void MatchingStatusSelectionKeeperChangesAndDetailsUseRealControls()
    {
        Assert.That(window.Rows.All(r => !r.Selected), Is.True);
        Click("SuggestButton");
        Assert.That(window.Rows.Count(r => r.Selected), Is.EqualTo(2));
        Assert.That(window.Rows.Where(r => r.Group.HasStatusDifferences).All(r => !r.Selected), Is.True);
        var chosen = window.Rows.First(r => r.GroupNumber == 1 && !r.IsKeeper);
        Control<DataGrid>("ResultsGrid").SelectedItem = chosen; Settle();
        Assert.That(Control<TextBox>("DetailsText").Text, Does.Contain(chosen.Message.Subject).And.Contain("Proposed destination:"));
        Click("KeepButton");
        Assert.That(chosen.IsKeeper, Is.True);
        Assert.That(chosen.Selected, Is.False);
        Assert.That(window.Rows.Count(r => r.Selected), Is.EqualTo(1));
        Assert.That(window.Rows.GroupBy(r => r.GroupNumber).All(g => g.Count(r => r.IsKeeper) == 1), Is.True);
        Assert.That(Control<Button>("MoveButton").IsEnabled, Is.False);
        Assert.That(Control<CheckBox>("EnableMovesBox").IsEnabled, Is.False);
    }

    [Test]
    public void RoutingCheckboxUpdatesPreviewAndRuleChangesInvalidateScan()
    {
        var preserve = Control<CheckBox>("PreserveFoldersBox");
        var columns = Control<DataGrid>("ResultsGrid").Columns;
        var sourceColumn = (DataGridTextColumn)columns.Single(column => Equals(column.Header, "Source folder"));
        Assert.That(sourceColumn.Visibility, Is.EqualTo(Visibility.Visible));
        Assert.That(((System.Windows.Data.Binding)sourceColumn.Binding).Path.Path, Is.EqualTo(nameof(ResultRow.SourceFolderPath)));
        Assert.That(columns.Single(column => Equals(column.Header, "Move destination")).Visibility, Is.EqualTo(Visibility.Visible));
        Assert.That(window.Rows.Select(r => r.SourceFolderPath).Distinct(), Is.EqualTo(new[] { @"\\Sample archive\Inbox" }));
        Assert.That(preserve.IsChecked, Is.True);
        Assert.That(window.Rows.All(r => r.DestinationDisplay.EndsWith(@"\Duplicate review\Inbox", StringComparison.Ordinal)), Is.True);
        preserve.IsChecked = false; Settle();
        Assert.That(window.Rows.All(r => r.DestinationDisplay.EndsWith(@"\Duplicate review", StringComparison.Ordinal)), Is.True);
        Assert.That(window.Rows.Select(r => r.SourceFolderPath).Distinct(), Is.EqualTo(new[] { @"\\Sample archive\Inbox" }));
        preserve.IsChecked = true; Settle();
        Assert.That(window.Rows.All(r => r.DestinationDisplay.EndsWith(@"\Duplicate review\Inbox", StringComparison.Ordinal)), Is.True);
        Control<CheckBox>("HeadersBox").IsChecked = true; Settle();
        Assert.That(window.Rows, Is.Empty);
        Assert.That(Control<Button>("ExportButton").IsEnabled, Is.False);
        Assert.That(Control<Button>("SuggestButton").IsEnabled, Is.False);
        Click("ScanButton"); // Demo branch only; never attaches Outlook.
        Assert.That(window.Rows, Has.Count.EqualTo(6));
        Assert.That(Control<Button>("ExportButton").IsEnabled, Is.True);
        Assert.That(Control<Button>("MoveButton").IsEnabled, Is.False);
    }

    [Test]
    public void SampleRendersToImageWithoutCreatingANativeWindow()
    {
        var content = (FrameworkElement)window.Content;
        var size = new Size(window.Width, window.Height);
        content.Measure(size); content.Arrange(new Rect(size)); content.UpdateLayout(); Settle();
        var bitmap = new RenderTargetBitmap((int)size.Width, (int)size.Height, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(content);
        var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, "pstmessageutility-offscreen-" + Guid.NewGuid().ToString("N") + ".png");
        using (var file = File.Create(path)) encoder.Save(file);
        TestContext.AddTestAttachment(path, "Offline WPF render with no native window or desktop input");
        Assert.That(new FileInfo(path).Length, Is.GreaterThan(10_000));
        Assert.That(Control<DataGrid>("ResultsGrid").Items.Count, Is.EqualTo(6));
        Assert.That(Control<TextBlock>("ModeBadge").Text, Does.Contain("SAMPLE DATA"));
    }
}
