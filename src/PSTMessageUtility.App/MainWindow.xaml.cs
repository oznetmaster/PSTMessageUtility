// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Collections.ObjectModel;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using Microsoft.Win32;
using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.App;

public partial class MainWindow : Window
{
    private readonly OutlookStaWorker worker = new();
    private readonly SafetyConfiguration safety;
    private readonly bool demo;
    private readonly string workspace = Path.Combine(AppContext.BaseDirectory, "work");
    private IReadOnlyList<PstFolder> folders = [];
    private PstFolder? source;
    private ScanResult? scan;
    private CancellationTokenSource? cancellation;
    private bool ready, busy, updatingRows, moving;
    public ObservableCollection<ResultRow> Rows { get; } = [];
    private PstStore? Store => StoreBox.SelectedItem as PstStore;
    private PstFolder? Destination => DestinationBox.SelectedItem as PstFolder;
    private PstFolder? Inbox => folders.FirstOrDefault(f => f.IsInbox);

    private void Help_Click(object sender, RoutedEventArgs e)
    {
        try { HelpGuide.Open(); }
        catch (Exception exception)
        {
            MessageBox.Show(this, exception.Message, "PSTMessageUtility Help", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    public MainWindow(bool demo) : this(demo, null) { }

    internal MainWindow(bool demo, OutlookFolderLaunch? launch)
    {
        this.demo = demo;
        safety = SafetyConfiguration.Load();
        InitializeComponent(); DataContext = this; ready = true;
        Closing += (_, args) =>
        {
            if (!moving) return;
            args.Cancel = true;
            cancellation?.Cancel();
        };
        Closed += (_, _) => { cancellation?.Cancel(); worker.Dispose(); };
        if (demo) Loaded += (_, _) => LoadDemo();
        else if (launch is not null)
        {
            ContentRendered += ConnectFromRibbon;
            async void ConnectFromRibbon(object? sender, EventArgs args)
            {
                ContentRendered -= ConnectFromRibbon;
                await OpenOutlookAsync(launch);
            }
        }
    }

    private async void Connect_Click(object sender, RoutedEventArgs e) => await OpenOutlookAsync(null);

    private async Task OpenOutlookAsync(OutlookFolderLaunch? launch)
    {
        try { await ConnectAsync(launch, ReadStoresAsync, ReadFoldersAsync); }
        catch (Exception ex) { ShowError(ex); }
    }

    internal async Task ConnectAsync(OutlookFolderLaunch? launch, Func<Task<IReadOnlyList<PstStore>>> readStores,
        Func<string, Task<IReadOnlyList<PstFolder>>> readFolders)
    {
        if (busy) return;
        SetBusy(true);
        try
        {
            var stores = await readStores();
            var store = launch is null
                ? stores.FirstOrDefault(s => safety.Policy().IsProtected(s.FilePath)) ?? stores.FirstOrDefault()
                : stores.SingleOrDefault(s => s.StoreId.Equals(launch.StoreId, StringComparison.OrdinalIgnoreCase));
            if (store is null)
                throw new InvalidOperationException(launch is null ? "No PST files are attached to the running Outlook session."
                    : "The PST selected in Outlook is no longer attached. Open that PST folder and click Find Duplicates again.");
            var available = await readFolders(store.StoreId);
            var selected = launch is null ? DefaultSource(available)
                : available.SingleOrDefault(f => f.StoreId == store.StoreId && f.Id.Equals(launch.FolderId, StringComparison.OrdinalIgnoreCase))
                    ?? throw new InvalidOperationException("The selected PST folder is no longer available. Open it in Outlook and click Find Duplicates again.");
            if (!VisibleInSourceTree(selected))
                throw new InvalidOperationException("Open a mail folder in Outlook and click Find Duplicates again.");
            StoreBox.ItemsSource = stores;
            StoreBox.SelectedItem = store;
            DisplayFolders(store, available, selected);
        }
        finally { SetBusy(false); }
    }

    private OutlookSession Open(bool enableMoves = false) => new(safety.Policy(enableMoves), Path.Combine(workspace, "scratch"));
    private Task<IReadOnlyList<PstStore>> ReadStoresAsync() =>
        worker.Run(() => { using var outlook = Open(); return outlook.GetPstStores(); });
    private Task<IReadOnlyList<PstFolder>> ReadFoldersAsync(string storeId) =>
        worker.Run(() => { using var outlook = Open(); return outlook.GetFolders(storeId); });

    private async void Store_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (!ready || busy || Store is not { } store || demo) return;
        SetBusy(true);
        try
        {
            source = null;
            folders = [];
            FolderTree.ItemsSource = null;
            DestinationBox.ItemsSource = null;
            EnableMovesBox.IsChecked = false;
            InvalidateScan();
            var available = await ReadFoldersAsync(store.StoreId);
            DisplayFolders(store, available, DefaultSource(available));
        }
        catch (Exception ex) { ShowError(ex); }
        finally { SetBusy(false); }
    }

    private static PstFolder DefaultSource(IReadOnlyList<PstFolder> available) =>
        available.FirstOrDefault(f => f.CanContainMail && f.IsInbox)
        ?? available.FirstOrDefault(f => f.CanContainMail && f.Name.Equals("Inbox", StringComparison.OrdinalIgnoreCase))
        ?? available.First(VisibleInSourceTree);

    private static bool VisibleInSourceTree(PstFolder folder) => folder.CanContainMail || folder.ParentId is null;

    private void DisplayFolders(PstStore store, IReadOnlyList<PstFolder> available, PstFolder selected)
    {
        folders = available;
        StorePathText.Text = store.FilePath; DestinationBox.SelectedIndex = -1;
        var mailFolders = folders.Where(f => f.CanContainMail).ToArray();
        DestinationBox.ItemsSource = mailFolders;
        var foldersById = folders.ToDictionary(f => f.Id);
        var nodes = folders.Where(VisibleInSourceTree).ToDictionary(f => f.Id, f => new FolderNode(f));
        source = selected;
        nodes[source.Id].IsSelected = true;
        var roots = new List<FolderNode>();
        foreach (var node in nodes.Values)
        {
            var parentId = node.Folder.ParentId;
            while (parentId is not null && !nodes.ContainsKey(parentId))
                parentId = foldersById.GetValueOrDefault(parentId)?.ParentId;
            if (parentId is null) roots.Add(node);
            else nodes[parentId].Children.Add(node);
        }
        FolderTree.ItemsSource = roots;
        EnableMovesBox.IsChecked = false; InvalidateScan(); UpdateSafety();
        StatusText.Text = $"Connected · {mailFolders.Length} mail folders · {source.Path}";
    }

    private void Folder_Changed(object sender, RoutedPropertyChangedEventArgs<object> e)
    {
        if (!ready || busy) return;
        if (e.NewValue is FolderNode node && node.Folder != source) { source = node.Folder; InvalidateScan(); UpdateButtons(); }
    }
    private void Settings_Changed(object sender, RoutedEventArgs e) { if (ready && !busy) InvalidateScan(); }
    private void Destination_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (ready && !busy && scan is { } result) UpdateMoveDestinations(result);
    }
    private void ClearDestination_Click(object sender, RoutedEventArgs e) { if (!busy) DestinationBox.SelectedIndex = -1; }
    private void Routing_Changed(object sender,RoutedEventArgs e)
    {
        if (ready && !busy && scan is { } result) UpdateMoveDestinations(result);
    }
    private void EnableMoves_Changed(object sender, RoutedEventArgs e) { if (ready) { UpdateSafety(); UpdateButtons(); } }
    private MatchOptions Options() => new(RecipientsBox.IsChecked == true, AttachmentsBox.IsChecked == true, SentBox.IsChecked == true,
        SenderNameBox.IsChecked == true, HeadersBox.IsChecked == true, FormattingBox.IsChecked == true);

    private async void Scan_Click(object sender, RoutedEventArgs e) => await ScanAsync(false);
    private async void AcrossFolders_Click(object sender, RoutedEventArgs e) => await ScanAsync(true);

    private async Task ScanAsync(bool acrossFolders)
    {
        if (busy || Store is null || source is null) return;
        var proposedDestination = acrossFolders ? null : Destination;
        if (proposedDestination?.Id == source.Id) { ShowError(new InvalidOperationException("Source and move destination must be different folders.")); return; }
        if (demo) { if (!acrossFolders) DisplayScan(DemoScan()); return; }
        var selectedFolders = acrossFolders ? folders.ToList() : [source];
        if (!acrossFolders && RecursiveBox.IsChecked == true)
        {
            var ids = new HashSet<string> { source.Id }; bool added;
            do { added = false; foreach (var f in folders) if (f.ParentId is not null && ids.Contains(f.ParentId)) added |= ids.Add(f.Id); } while (added);
            selectedFolders = folders.Where(f => ids.Contains(f.Id)).ToList();
        }
        string? excludedDestinationId = null;
        if (proposedDestination is { } destination)
        {
            // The scanner can exclude a subtree inside the request. Catch a source already inside it here.
            if (FolderRouting.ContainsFolder(destination, source.Id, source.Path))
            {
                ShowError(new InvalidOperationException("The source is inside the selected destination; choose another destination."));
                return;
            }
            if (selectedFolders.Any(folder => folder.CanContainMail && FolderRouting.ContainsFolder(destination, folder.Id, folder.Path)))
                excludedDestinationId = destination.Id;
        }
        var request = new ScanRequest(Store, selectedFolders, excludedDestinationId, Options(), acrossFolders);
        InvalidateScan(); SetBusy(true); cancellation = new();
        var token = cancellation.Token;
        bool showProgress = true;
        StatusText.Text = acrossFolders ? "Starting comparison across the PST…" : $"Starting folder scan · {source.Path}";
        var progress = new Progress<ScanProgress>(p =>
        {
            if (showProgress) StatusText.Text = $"{p.Phase} · {p.MetadataItems:N0} items read · {p.VerifiedItems:N0}/{p.CandidateItems:N0} candidates checked · {p.Folder}";
        });
        try
        {
            var result = await worker.Run(() => { using var outlook = Open(); return new DuplicateScanner(outlook).Scan(request, progress, token); });
            showProgress = false;
            DisplayScan(result);
        }
        catch (Exception ex) { showProgress = false; ShowError(ex); }
        finally { cancellation.Dispose(); cancellation = null; SetBusy(false); }
    }

    internal void DisplayScan(ScanResult result)
    {
        scan = result;
        if (result.IsCrossFolder) EnableMovesBox.IsChecked = false;
        RefreshRows(result);
        StatusText.Text = $"{(result.Cancelled ? "Scan cancelled · cleanup unavailable" : "Scan complete")} · {result.MetadataItems:N0} items read · {result.VerifiedItems:N0} content checks · {result.Issues.Count} issues · no messages changed";
        DetailsText.Text = IssueSummary();
    }

    private void RefreshRows(ScanResult result)
    {
        Rows.Clear();
        for (int i = 0; i < result.Groups.Count; i++)
        {
            var group = result.Groups[i];
            string matchScope = result.IsCrossFolder ? result.MatchScope(group) : "";
            foreach (var message in group.Messages.OrderByDescending(m => m.Id == group.SuggestedKeeperId))
            {
                var row = new ResultRow(i + 1, group, message, result.IsCrossFolder)
                {
                    SourceFolderPath = result.CrossFolderPaths?.GetValueOrDefault(message.FolderId, message.FolderId) ?? group.FolderPath,
                    MatchScope = matchScope
                };
                row.PropertyChanged += (_, _) => UpdateButtons(); Rows.Add(row);
            }
        }
        UpdateMoveDestinations(result);
    }

    private void UpdateMoveDestinations(ScanResult result)
    {
        var destination = Destination;
        var inboxMoves = result.IsCrossFolder && Inbox is { } inbox && destination is not null
            ? CleanupPlanner.PreviewInboxMoves(result, inbox, destination, PreserveFoldersBox.IsChecked == true) : null;
        updatingRows = true;
        try
        {
            foreach (var row in Rows)
            {
                if (result.IsCrossFolder)
                {
                    var move = inboxMoves?.GetValueOrDefault(row.Message.Id);
                    row.UpdateDestination(move is null ? "" : FolderRouting.Preview(destination!, move.DestinationSubfolders ?? []), inboxMove: move);
                }
                else if (destination is null) row.UpdateDestination("Choose a destination");
                else if (FolderRouting.ContainsFolder(destination, row.Group.FolderId, row.SourceFolderPath))
                    row.UpdateDestination("In destination subtree", insideDestination: true);
                else row.UpdateDestination(FolderRouting.Preview(destination, PreserveFoldersBox.IsChecked == true
                    ? FolderRouting.RelativeSegments(row.SourceFolderPath) : []));
            }
        }
        finally { updatingRows = false; }
        string summary = result.IsCrossFolder
            ? $"{result.Groups.Sum(g => g.Messages.Count):N0} matching messages · {inboxMoves?.Count ?? 0:N0} eligible Inbox copies"
            : $"{result.ExtraCopies:N0} extra copies · {result.Groups.Count:N0} groups · {result.Seconds:F1}s";
        SummaryText.Text = result.Cancelled ? $"Partial results · {summary}" : summary;
        UpdateResultColumns(); UpdateSafety(); UpdateButtons();
        DisplaySelectedMessageDetails();
    }
    private void UpdateResultColumns()
    {
        bool across = scan?.IsCrossFolder == true;
        MatchScopeColumn.Visibility = across ? Visibility.Visible : Visibility.Collapsed;
        RoleColumn.Visibility = across ? Visibility.Collapsed : Visibility.Visible;
        PreserveFoldersBox.Content = across ? "Mirror filed matches’ folders below this destination"
            : "Preserve original folder hierarchy below this destination";
        MoveColumn.Visibility = DestinationColumn.Visibility = !across || Rows.Any(r => r.InboxMove is not null) ? Visibility.Visible : Visibility.Collapsed;
        SuggestButton.Content = across ? "Select Inbox copies" : "Select suggested copies";
        SuggestButton.ToolTip = across ? null : "Selects copies with matching status and copies whose only difference is a reply preserved on the keeper.";
        KeepButton.Visibility = across ? Visibility.Collapsed : Visibility.Visible;
        var previous = scan?.ExcludedDestinationId is { } excluded && excluded != Destination?.Id
            ? folders.FirstOrDefault(folder => folder.Id == excluded) : null;
        DestinationHint.Text = across ? "Choose where selected Inbox copies should go."
            : previous is not null ? $"This scan excludes {previous.Path} and its subfolders. Scan again to refresh the scope."
            : "Optional destination. A new scan excludes it and its subfolders.";
    }
    private string IssueSummary() => scan is null ? "" : scan.Issues.Count == 0 ? "No unreadable or unsupported candidates were encountered." : string.Join(Environment.NewLine, scan.Issues.Select(i => $"{i.FolderPath}: {i.Reason}"));
    private void InvalidateScan()
    {
        scan = null; Rows.Clear();
        if (!ready) return;
        UpdateResultColumns(); UpdateSafety();
        SummaryText.Text = "Choose your options, then scan. Nothing is selected for moving."; DetailsText.Text = ""; UpdateButtons();
    }
    private void Suggest_Click(object sender, RoutedEventArgs e)
    {
        if (busy || scan is null || scan.Cancelled) return;
        updatingRows = true;
        try
        {
            if (scan.IsCrossFolder)
            {
                foreach (var row in Rows) row.Selected = row.InboxMove is not null;
            }
            else
            {
                foreach (var group in Rows.GroupBy(r => r.GroupNumber))
                {
                    var keeper = group.Single(r => r.IsKeeper);
                    foreach (var row in group) row.Selected = row.CanSelect && ContentMatching.CanSuggestMove(keeper.Message, row.Message);
                }
            }
        }
        finally { updatingRows = false; UpdateButtons(); }
    }
    private void Keep_Click(object sender, RoutedEventArgs e)
    {
        if (ResultsGrid.SelectedItem is not ResultRow selected || busy || scan?.IsCrossFolder == true) return;
        foreach (var row in Rows.Where(r => r.GroupNumber == selected.GroupNumber)) { row.Selected = false; row.IsKeeper = row == selected; }
        UpdateButtons();
    }
    private void Result_Changed(object sender, SelectionChangedEventArgs e) => DisplaySelectedMessageDetails();

    private void DisplaySelectedMessageDetails()
    {
        if (ResultsGrid.SelectedItem is not ResultRow row) return;
        var m = row.Message; var s = m.State;
        string location = row.SourceFolderPath;
        if (scan?.IsCrossFolder == true && row.InboxMove is { } move)
        {
            var retainedPath = scan.CrossFolderPaths!.GetValueOrDefault(move.Keeper.FolderId, move.Keeper.FolderId);
            location += $"\nMatching copy stays in: {retainedPath}\nProposed destination: {row.DestinationDisplay}";
        }
        else if (scan?.IsCrossFolder == false) location += $"\nProposed destination: {row.DestinationDisplay}";
        DetailsText.Text = $"{m.Subject}\nFrom: {m.Sender}\nFolder: {location}\nReceived: {m.ReceivedUtc?.ToLocalTime():O} · Size: {m.SizeBytes:N0} bytes\nRead: {!s.Unread} · Flag: {s.FlagDescription} · Categories: {s.CategoryDescription}\nLast action: {s.LastAction} · Recorded time: {s.LastVerbUtc?.ToLocalTime():O}\nTask start: {s.TaskStartUtc:O} · Due: {s.TaskDueUtc:O} · Completed: {s.TaskCompletedUtc:O}\nReminder: {s.ReminderSet} · Importance: {s.Importance} · Sensitivity: {s.Sensitivity}\nLast-action data is not a complete reply history.\n\n{IssueSummary()}";
    }

    private async void Move_Click(object sender, RoutedEventArgs e)
    {
        if (busy || scan is null || Destination is not { } destination || demo) return;
        string? pendingJournalPath=null;
        bool showProgress = false;
        try
        {
            var policy = safety.Policy(EnableMovesBox.IsChecked == true);
            var selectedIds = Rows.Where(r => r.Selected).Select(r => r.Message.Id).ToArray();
            var plan = scan.IsCrossFolder
                ? CleanupPlanner.CreateInboxMoves(scan, Inbox ?? throw new InvalidOperationException("No default Inbox was found in this PST."), destination,
                    selectedIds, policy, mirrorFiledFolders: PreserveFoldersBox.IsChecked == true)
                : CleanupPlanner.Create(scan, destination, selectedIds, policy, PreserveFoldersBox.IsChecked == true);
            int review = scan.IsCrossFolder ? plan.Moves.Count(move => move.Message.StateHash != move.Keeper.StateHash)
                : Rows.Count(r => r.Selected && r.Group.HasStatusDifferences);
            var targetPaths=plan.Moves.Select(m=>FolderRouting.Preview(destination,m.DestinationSubfolders ?? [])).Distinct().ToArray();
            string targets=string.Join("\n",targetPaths.Take(12))+(targetPaths.Length>12 ? $"\n... and {targetPaths.Length-12} more target folders" : "");
            string retention = plan.InboxFolderId is not null ? "Each moved message has a matching copy that stays in another folder."
                : "At least one copy will remain in every original folder.";
            string copies = plan.InboxFolderId is not null ? "Inbox copies" : "messages";
            string routing = plan.InboxFolderId is null ? "Original folder hierarchy is preserved." : "Destination folders mirror the filed matches.";
            string question = $"Move {plan.Moves.Count:N0} selected {copies} to:\n{targets}\n\n{(plan.PreserveHierarchy ? $"{routing} Missing target folders will be created.\n\n" : "")}{(review > 0 ? $"{review} selected messages have status differences to review, including flags, categories or last actions.\n\n" : "")}{retention} A recovery journal will record the moves. Continue?";
            if (MessageBox.Show(this, question, "Confirm selected moves", MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes) return;
            SetBusy(true, showScanProgress: false);
            moving = true;
            cancellation = new();
            var token = cancellation.Token;
            string journalPath = Path.Combine(workspace, "journals", $"moves-{DateTime.UtcNow:yyyyMMdd-HHmmss}-{plan.Id:N}.jsonl");
            pendingJournalPath=journalPath;
            showProgress = true;
            DisplayMoveProgress(new(CleanupPhase.Verifying, 0, plan.Moves.Count));
            var progress = new Progress<CleanupProgress>(update => { if (showProgress) DisplayMoveProgress(update); });
            var result = await worker.Run(() =>
            {
                using var outlook = Open(true);
                using var transferLock = outlook.LockTransfers(plan.Store);
                return new MoveCoordinator(outlook, policy, new JsonLineMoveJournal(journalPath))
                    .Execute(plan, token, progress, outlook.OpenSelectedMessageMover);
            });
            showProgress = false;
            MoveProgressPanel.Visibility = Visibility.Collapsed;
            InvalidateScan();
            string outcome = result.Cancelled ? "cancelled" : result.Moved == plan.Moves.Count && result.StopReason is null ? "finished" : "stopped";
            StatusText.Text = $"{result.Moved:N0} of {plan.Moves.Count:N0} moved · {outcome} · scan again before further cleanup";
            var errors = result.Outcomes.Where(o => o.Status != "Moved").Select(o => o.Error).Prepend(result.StopReason)
                .Where(error => !string.IsNullOrWhiteSpace(error)).Distinct();
            MessageBox.Show(this, $"Confirmed moves: {result.Moved:N0} of {plan.Moves.Count:N0}\nJournal: {journalPath}\n{string.Join("\n", errors)}", "Move results", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            showProgress = false;
            MoveProgressPanel.Visibility = Visibility.Collapsed;
            InvalidateScan();
            ShowError(pendingJournalPath is null ? ex : new InvalidOperationException(ex.Message+"\nInspect the move journal before retrying if it was created:\n"+pendingJournalPath));
        }
        finally { moving = false; cancellation?.Dispose(); cancellation = null; SetBusy(false); }
    }

    internal void DisplayMoveProgress(CleanupProgress progress)
    {
        MoveProgressBar.Maximum = progress.Total;
        MoveProgressBar.Value = progress.Completed;
        MoveProgressText.Text = progress.Phase == CleanupPhase.Verifying
            ? $"Verifying copies · {progress.Completed:N0} of {progress.Total:N0} checked"
            : $"Moving copies · {progress.Completed:N0} of {progress.Total:N0} confirmed";
        MoveProgressPanel.Visibility = Visibility.Visible;
    }
    private void Export_Click(object sender, RoutedEventArgs e)
    {
        if (scan is null) return;
        var dialog = new SaveFileDialog { Filter = "Readable HTML report|*.html|Technical JSON report|*.json", DefaultExt = ".html", AddExtension = true, FileName = $"pst-duplicate-report-{DateTime.Now:yyyyMMdd-HHmmss}" };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            var review = scan.IsCrossFolder ? null : new ReportReview(Destination, PreserveFoldersBox.IsChecked == true,
                Rows.Where(r => r.IsKeeper).ToDictionary(r => HtmlScanReport.GroupKey(r.Group), r => r.Message.Id),
                Rows.Where(r => r.Selected).Select(r => r.Message.Id).ToHashSet(StringComparer.Ordinal),
                demo || safety.Policy().IsProtected(scan.Store.FilePath));
            string report = dialog.FilterIndex == 2 ? JsonSerializer.Serialize(scan, new JsonSerializerOptions { WriteIndented = true }) : HtmlScanReport.Render(scan, review);
            File.WriteAllText(dialog.FileName, report); StatusText.Text = $"Report saved: {dialog.FileName}";
        }
        catch (Exception ex) { ShowError(ex); }
    }
    private void Cancel_Click(object sender, RoutedEventArgs e) => cancellation?.Cancel();
    private void SetBusy(bool value, bool showScanProgress = true)
    {
        busy = value;
        foreach (Control control in new Control[] { ConnectButton, StoreBox, FolderTree, DestinationBox, PreserveFoldersBox, RecursiveBox, RecipientsBox, AttachmentsBox, SentBox, FormattingBox, SenderNameBox, HeadersBox }) control.IsEnabled = !busy;
        CancelButton.IsEnabled = busy;
        ScanProgress.Visibility = busy && showScanProgress ? Visibility.Visible : Visibility.Collapsed;
        ScanProgress.IsIndeterminate = busy && showScanProgress;
        UpdateSafety(); UpdateButtons();
    }
    private void UpdateSafety()
    {
        bool protect = demo || Store is not null && safety.Policy().IsProtected(Store.FilePath);
        bool across = scan?.IsCrossFolder == true;
        bool scopedMoves = !across || Rows.Any(r => r.InboxMove is not null);
        EnableMovesBox.IsEnabled = !busy && Store is not null && !protect && scopedMoves;
        bool enabled = !protect && scopedMoves && EnableMovesBox.IsChecked == true;
        ModeBadge.Text = demo ? "PREVIEW · SAMPLE DATA" : enabled ? "MOVING ENABLED" : "READ-ONLY SESSION";
        SafetyText.Text = protect ? demo ? "Preview uses sample data. Outlook is not connected." : "This PST is protected in safety.json. Moving is blocked."
            : across ? Inbox is null ? "This PST has no default Inbox. You can export the cross-folder report."
                : "Only Inbox copies with a verified match in another folder can move."
            : "Moves require enabling this session, selecting copies and a same-PST folder, then confirming.";
    }
    private void UpdateButtons()
    {
        if (!ready || updatingRows) return;
        ScanButton.IsEnabled = !busy && Store is not null && source is not null;
        AcrossFoldersButton.IsEnabled = !demo && !busy && Store is not null && folders.Count > 1;
        bool reviewable = !busy && scan is { Cancelled: false } && Rows.Count > 0;
        KeepButton.IsEnabled = reviewable && scan?.IsCrossFolder == false;
        SuggestButton.IsEnabled = reviewable && (scan?.IsCrossFolder == false || Rows.Any(r => r.InboxMove is not null));
        ExportButton.IsEnabled = !busy && scan is not null;
        bool canMove = !demo && Store is not null && !safety.Policy().IsProtected(Store.FilePath) && EnableMovesBox.IsChecked == true;
        int selectedCount = Rows.Count(r => r.Selected);
        MoveButton.IsEnabled = reviewable && canMove && Destination is not null && selectedCount > 0;
        MoveButton.Content = selectedCount > 0 ? $"Move {selectedCount} selected copies" : "Move selected copies";
    }
    private void ShowError(Exception ex)
    {
        StatusText.Text = ex.Message; MessageBox.Show(this, ex.Message, "PSTMessageUtility", MessageBoxButton.OK, MessageBoxImage.Warning);
    }
    private void LoadDemo()
    {
        var store = new PstStore("demo", "Sample archive — preview", @"C:\Sample\Archive.pst");
        var root = new PstFolder("demo", "root", null, "Sample archive", @"\\Sample archive", true);
        var inbox = new PstFolder("demo", "inbox", "root", "Inbox", @"\\Sample archive\Inbox", true);
        var target = new PstFolder("demo", "target", "root", "Duplicate review", @"\\Sample archive\Duplicate review", true);
        folders = [root, inbox, target]; source = inbox;
        StoreBox.ItemsSource = new[] { store }; StoreBox.SelectedIndex = 0;
        var rootNode = new FolderNode(root); rootNode.Children.Add(new(inbox) { IsSelected = true }); rootNode.Children.Add(new(target));
        FolderTree.ItemsSource = new[] { rootNode }; DestinationBox.ItemsSource = folders; DestinationBox.SelectedItem = target;
        StorePathText.Text = store.FilePath;
        ConnectButton.Content="Offline preview";ConnectButton.IsEnabled=false;
        Dispatcher.BeginInvoke(() => { DisplayScan(DemoScan()); UpdateSafety(); UpdateButtons(); }, DispatcherPriority.ContextIdle);
    }
    public object CheckOfflinePreview()
    {
        if (!demo) throw new InvalidOperationException("Preview diagnostics are offline only.");
        int rowCount=Rows.Count;
        Suggest_Click(this,new RoutedEventArgs()); int suggested=Rows.Count(r=>r.Selected);
        bool moveBlocked=!MoveButton.IsEnabled && !EnableMovesBox.IsEnabled;
        bool hierarchy=PreserveFoldersBox.IsChecked==true && Rows.All(r=>r.DestinationDisplay.EndsWith("\\Inbox",StringComparison.Ordinal));
        foreach(var row in Rows)row.Selected=false;
        return new {Status=rowCount==6 && suggested==2 && moveBlocked && hierarchy ? "Passed" : "Failed",Rows=rowCount,MatchingStatusSuggestions=suggested,MovingBlocked=moveBlocked,PreservesSourceHierarchy=hierarchy,OutlookConnected=false};
    }
    private ScanResult DemoScan()
    {
        var groups = new List<DuplicateGroup>();
        string[] subjects = ["Your monthly statement is ready", "Project update and meeting notes", "Travel booking confirmation"];
        for (int i = 0; i < subjects.Length; i++)
        {
            var state = MessageState.Empty;
            var first = new ReviewedMessage($"demo-{i}-a", "inbox", subjects[i], "sender@example.com", DateTimeOffset.Now.AddDays(-i - 1), DateTimeOffset.Now.AddDays(-i - 1), DateTimeOffset.Now, 12_000 + i * 50_000, $"content-{i}", ContentMatching.StateHash(state), state);
            var secondState = i == 1 ? state with { Categories = ["Projects"], FlagStatus = 2, LastVerb = 102 } : state;
            var second = first with { Id = $"demo-{i}-b", State = secondState, StateHash = ContentMatching.StateHash(secondState) };
            groups.Add(new("inbox", @"\\Sample archive\Inbox", first.ContentHash, new[] { first, second }, i == 1 ? second.Id : first.Id));
        }
        return new(Guid.NewGuid(), Store!, Options(), Destination?.Id, DateTimeOffset.Now.AddSeconds(-6), DateTimeOffset.Now, 40_000, 40_000, 6, 6, 1, false, groups, []);
    }
}
