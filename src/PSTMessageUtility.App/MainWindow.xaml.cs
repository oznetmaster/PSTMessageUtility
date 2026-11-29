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
	private readonly OutlookStaWorker _worker = new ();
	private readonly SafetyConfiguration _safety;
	private readonly Func<PstStore, CancellationToken, Task<bool>> _checkUndoAvailability;
	private readonly bool _demo;
	private readonly string _workspace = UtilityData.DirectoryPath;
	private IReadOnlyList<PstFolder> _folders = [];
	private PstFolder? _source;
	private ScanResult? _scan;
	private CancellationTokenSource? _cancellation;
	private CancellationTokenSource? _undoCheck;
	private readonly bool _ready;
	private bool _busy;
	private bool _updatingRows;
	private bool _moving;
	private bool _undoAvailable;

	public ObservableCollection<ResultRow> Rows { get; } = [];
	private PstStore? Store => StoreBox.SelectedItem as PstStore;
	private PstFolder? Destination => DestinationBox.SelectedItem as PstFolder;
	private PstFolder? Inbox => _folders.FirstOrDefault (f => f.IsInbox);

	private void Help_Click (object sender, RoutedEventArgs e)
		{
		try
			{
			HelpGuide.Open ();
			}
		catch (Exception exception)
			{
			_ = MessageBox.Show (this, exception.Message, "PSTMessageUtility Help", MessageBoxButton.OK, MessageBoxImage.Warning);
			}
		}

	public MainWindow (bool demo) : this (demo, null) { }

	internal MainWindow (bool demo, OutlookFolderLaunch? launch, SafetyConfiguration? safety = null,
		 Func<PstStore, CancellationToken, Task<bool>>? checkUndoAvailability = null)
		{
		this._demo = demo;
		_safety = safety ?? (demo ? new ([]) : SafetyConfiguration.Load ());
		_checkUndoAvailability = checkUndoAvailability ?? CheckUndoAvailabilityAsync;
		InitializeComponent ();
		if (typeof (MainWindow).Assembly.GetName ().Version is { } version)
			Title = $"{Title} {version.ToString (3)}";

		DataContext = this;
		_ready = true;
		Activated += (_, _) => _ = RefreshUndoAvailabilityAsync ();
		Closing += (_, args) =>
		{
			if (!_moving)
				return;
			args.Cancel = true;
			_cancellation?.Cancel ();
		};
		Closed += (_, _) =>
		{
			_cancellation?.Cancel ();
			ResetUndoAvailability ();
			_worker.Dispose ();
		};
		if (demo)
			{
			Loaded += (_, _) => LoadDemo ();
			}
		else if (launch is not null)
			{
			ContentRendered += ConnectFromRibbon;
			async void ConnectFromRibbon (object? sender, EventArgs args)
				{
				ContentRendered -= ConnectFromRibbon;
				await OpenOutlookAsync (launch);
				}
			}
		}

	private async void Connect_Click (object sender, RoutedEventArgs e) => await OpenOutlookAsync (null);

	private async Task OpenOutlookAsync (OutlookFolderLaunch? launch)
		{
		try
			{
			await ConnectAsync (launch, ReadStoresAsync, ReadFoldersAsync);
			}
		catch (Exception ex)
			{
			ShowError (ex);
			}
		}

	internal async Task ConnectAsync (OutlookFolderLaunch? launch, Func<Task<IReadOnlyList<PstStore>>> readStores,
		 Func<string, Task<IReadOnlyList<PstFolder>>> readFolders)
		{
		if (_busy)
			return;
		SetBusy (true);
		try
			{
			IReadOnlyList<PstStore> stores = await readStores ();
			PstStore? store = (launch is null
				 ? stores.FirstOrDefault (s => _safety.Policy ().IsProtected (s.FilePath)) ?? stores.FirstOrDefault ()
				 : stores.SingleOrDefault (s => s.StoreId.Equals (launch.StoreId, StringComparison.OrdinalIgnoreCase))) ?? throw new InvalidOperationException (launch is null ? "No PST files are attached to the running Outlook session."
					 : "The PST selected in Outlook is no longer attached. Open that PST folder and click Find Duplicates again.");

			IReadOnlyList<PstFolder> available = await readFolders (store.StoreId);
			PstFolder selected = launch is null ? DefaultSource (available)
				 : available.SingleOrDefault (f => f.StoreId == store.StoreId && f.Id.Equals (launch.FolderId, StringComparison.OrdinalIgnoreCase))
					  ?? throw new InvalidOperationException ("The selected PST folder is no longer available. Open it in Outlook and click Find Duplicates again.");
			if (!VisibleInSourceTree (selected))
				throw new InvalidOperationException ("Open a mail folder in Outlook and click Find Duplicates again.");
			StoreBox.ItemsSource = stores;
			StoreBox.SelectedItem = store;
			DisplayFolders (store, available, selected);
			}
		finally
			{
			SetBusy (false);
			}
		}

	private OutlookSession Open (bool enableMoves = false) => new (_safety.Policy (enableMoves), Path.Combine (_workspace, "scratch"));
	private Task<IReadOnlyList<PstStore>> ReadStoresAsync () =>
		 _worker.Run (() =>
		 {
			 using OutlookSession outlook = Open ();
			 return outlook.GetPstStores ();
		 });
	private Task<IReadOnlyList<PstFolder>> ReadFoldersAsync (string storeId) =>
		 _worker.Run (() =>
		 {
			 using OutlookSession outlook = Open ();
			 return outlook.GetFolders (storeId);
		 });

	private async void Store_Changed (object sender, SelectionChangedEventArgs e)
		{
		if (!_ready || _busy || Store is not { } store || _demo)
			return;
		SetBusy (true);
		try
			{
			_source = null;
			_folders = [];
			FolderTree.ItemsSource = null;
			DestinationBox.ItemsSource = null;
			EnableMovesBox.IsChecked = false;
			InvalidateScan ();
			IReadOnlyList<PstFolder> available = await ReadFoldersAsync (store.StoreId);
			DisplayFolders (store, available, DefaultSource (available));
			}
		catch (Exception ex)
			{
			ShowError (ex);
			}
		finally
			{
			SetBusy (false);
			}
		}

	private static PstFolder DefaultSource (IReadOnlyList<PstFolder> available) =>
		 available.FirstOrDefault (f => f.CanContainMail && f.IsInbox)
		 ?? available.FirstOrDefault (f => f.CanContainMail && f.Name.Equals ("Inbox", StringComparison.OrdinalIgnoreCase))
		 ?? available.First (VisibleInSourceTree);

	private static bool VisibleInSourceTree (PstFolder folder) => folder.CanContainMail || folder.ParentId is null;

	private void DisplayFolders (PstStore store, IReadOnlyList<PstFolder> available, PstFolder selected)
		{
		_folders = available;
		StorePathText.Text = store.FilePath;
		DestinationBox.SelectedIndex = -1;
		PstFolder[] mailFolders = [.. _folders.Where (f => f.CanContainMail)];
		DestinationBox.ItemsSource = mailFolders;
		var foldersById = _folders.ToDictionary (f => f.Id);
		var nodes = _folders.Where (VisibleInSourceTree).ToDictionary (f => f.Id, f => new FolderNode (f));
		_source = selected;
		nodes[_source.Id].IsSelected = true;
		var roots = new List<FolderNode> ();
		foreach (FolderNode? node in nodes.Values)
			{
			var parentId = node.Folder.ParentId;
			while (parentId is not null && !nodes.ContainsKey (parentId))
				parentId = foldersById.GetValueOrDefault (parentId)?.ParentId;
			if (parentId is null)
				roots.Add (node);
			else
				nodes[parentId].Children.Add (node);
			}

		FolderTree.ItemsSource = roots;
		EnableMovesBox.IsChecked = false;
		InvalidateScan ();
		UpdateSafety ();
		StatusText.Text = $"Connected · {mailFolders.Length} mail folders · {_source.Path}";
		}

	private void Folder_Changed (object sender, RoutedPropertyChangedEventArgs<object> e)
		{
		if (!_ready || _busy)
			return;
		if (e.NewValue is FolderNode node && node.Folder != _source)
			{
			_source = node.Folder;
			InvalidateScan ();
			UpdateButtons ();
			}
		}
	private void Settings_Changed (object sender, RoutedEventArgs e)
		{
		if (_ready && !_busy)
			InvalidateScan ();
		}
	private void Destination_Changed (object sender, SelectionChangedEventArgs e)
		{
		if (!_ready || _busy)
			return;
		if (_scan is { } result)
			UpdateMoveDestinations (result);
		else
			UpdateButtons ();
		}
	private void ScanAndMove_Changed (object sender, RoutedEventArgs e) => UpdateButtons ();
	private void ClearDestination_Click (object sender, RoutedEventArgs e)
		{
		if (!_busy)
			DestinationBox.SelectedIndex = -1;
		}
	private void Routing_Changed (object sender, RoutedEventArgs e)
		{
		if (_ready && !_busy && _scan is { } result)
			UpdateMoveDestinations (result);
		}
	private void EnableMoves_Changed (object sender, RoutedEventArgs e)
		{
		if (_ready)
			{
			UpdateSafety ();
			UpdateButtons ();
			_ = RefreshUndoAvailabilityAsync ();
			}
		}
	private MatchOptions Options () => new (RecipientsBox.IsChecked == true, AttachmentsBox.IsChecked == true, SentBox.IsChecked == true,
		 SenderNameBox.IsChecked == true, HeadersBox.IsChecked == true, FormattingBox.IsChecked == true);

	private async void Scan_Click (object sender, RoutedEventArgs e) => await ScanAsync (false);
	private async void AcrossFolders_Click (object sender, RoutedEventArgs e) => await ScanAsync (true);

	private async Task ScanAsync (bool acrossFolders)
		{
		if (_busy || Store is not { } store || _source is null)
			return;
		bool moveAfterScan = ScanAndMoveBox.IsEnabled && ScanAndMoveBox.IsChecked == true;
		bool fastRecheck = moveAfterScan && FastScanAndMoveBox.IsChecked == true;
		PstFolder? proposedDestination = acrossFolders && !moveAfterScan ? null : Destination;
		if (acrossFolders && moveAfterScan && Inbox is null)
			{
			ShowError (new InvalidOperationException ("This PST has no eligible Inbox for an automatic move."));
			return;
			}
		if (!acrossFolders && proposedDestination?.Id == _source.Id)
			{
			ShowError (new InvalidOperationException ("Source and move destination must be different folders."));
			return;
			}

		if (_demo)
			{
			if (!acrossFolders)
				DisplayScan (DemoScan ());
			return;
			}

		List<PstFolder> selectedFolders = acrossFolders ? [.. _folders] : [_source];
		if (!acrossFolders && RecursiveBox.IsChecked == true)
			{
			var ids = new HashSet<string> { _source.Id };
			bool added;
			do
				{
				added = false;
				foreach (PstFolder f in _folders)
					{
					if (f.ParentId is not null && ids.Contains (f.ParentId))
						added |= ids.Add (f.Id);
					}
				} while (added);
			selectedFolders = [.. _folders.Where (f => ids.Contains (f.Id))];
			}

		string? excludedDestinationId = null;
		if (proposedDestination is { } destination)
			{
			// The scanner can exclude a subtree inside the request. Catch a source already inside it here.
			if (!acrossFolders && FolderRouting.ContainsFolder (destination, _source.Id, _source.Path))
				{
				ShowError (new InvalidOperationException ("The source is inside the selected destination; choose another destination."));
				return;
				}

			if (selectedFolders.Any (folder => folder.CanContainMail && FolderRouting.ContainsFolder (destination, folder.Id, folder.Path)))
				excludedDestinationId = destination.Id;
			}

		var request = new ScanRequest (store, selectedFolders, excludedDestinationId, Options (), acrossFolders);
		bool preserve = PreserveFoldersBox.IsChecked == true;
		string? journalPath = null;
		if (moveAfterScan && proposedDestination is { } target)
			{
			string scope = acrossFolders ? $"all mail folders in {store.Name}" : _source.Path +
				 (RecursiveBox.IsChecked == true ? " and its subfolders" : "");
			string selection = acrossFolders ? "Inbox copies with a matching filed message" : "suggested duplicate copies within each folder";
			string recheck = fastRecheck
				 ? "Fast recheck uses the scan's content and status. Before moving, it checks only that both messages are still in their expected folders. Edits made in place after the scan can go undetected."
				 : "Full recheck reads both messages again before moving.";
			string targetPath = acrossFolders && preserve && Inbox is { } inbox
				 ? FolderRouting.Preview (target, FolderRouting.RelativeSegments (inbox.Path)) : target.Path;
			string confirmation = $"Scan {scope} and move {selection} to:\n{targetPath}\n\n" +
				 $"The scan selects copies with matching status or a reply or forward preserved on the keeper.\n\n{recheck}\n\nAn undo journal will be saved. Continue?";
			if (MessageBox.Show (this, confirmation, "Confirm scan and move", MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes)
				return;
			journalPath = NewMoveJournalPath (Guid.NewGuid ());
			ScanAndMoveBox.IsChecked = false;
			}
		InvalidateScan ();
		SetBusy (true);
		_moving = moveAfterScan;
		_cancellation = new ();
		CancellationToken token = _cancellation.Token;
		bool showProgress = true;
		StatusText.Text = acrossFolders ? "Starting comparison across the PST…" : $"Starting folder scan · {_source.Path}";
		var progress = new Progress<ScanProgress> (p =>
		{
			if (showProgress)
				DisplayScanProgress (p);
		});
		try
			{
			var moveProgress = new Progress<CleanupProgress> (p =>
			{
				if (!showProgress)
					return;
				ScanProgress.Visibility = Visibility.Collapsed;
				DisplayMoveProgress (p);
			});
			(ScanResult scan, CleanupResult? move, int selected) = await _worker.Run (() =>
			{
				using OutlookSession outlook = Open (moveAfterScan);
				return journalPath is not null && proposedDestination is not null
					 ? outlook.ScanAndMoveDuplicates (request, proposedDestination, preserve, new JsonLineMoveJournal (journalPath), progress, moveProgress, token, locationsOnly: fastRecheck)
					 : (outlook.ScanDuplicates (request, progress, token), null, 0);
			});
			showProgress = false;
			if (move is not null)
				DisplayMoveResult (scan, move, selected, journalPath!);
			else
				{
				DisplayScan (scan);
				if (moveAfterScan && !scan.Cancelled)
					StatusText.Text += scan.Issues.Count == 0 ? " · No suggested copies eligible for automatic moving" : " · Automatic move skipped because the scan reported issues";
				}
			}
		catch (OperationCanceledException) when (token.IsCancellationRequested)
			{
			StatusText.Text = "Scan and move cancelled.";
			}
		catch (Exception ex)
			{
			showProgress = false;
			ShowError (journalPath is null ? ex : new InvalidOperationException (ex.Message + "\nReview the move journal if it was created:\n" + journalPath));
			}
		finally
			{
			showProgress = false;
			_moving = false;
			MoveProgressPanel.Visibility = Visibility.Collapsed;
			_cancellation.Dispose ();
			_cancellation = null;
			SetBusy (false);
			}
		}

	internal void DisplayScanProgress (ScanProgress progress)
		{
		ScanProgress.IsIndeterminate = false;
		ScanProgress.Value = Math.Max (ScanProgress.Value, 100 * progress.Fraction);
		StatusText.Text = $"{progress.Phase} · {progress.MetadataItems:N0} items read · {progress.CheckedItems:N0}/{progress.CandidateItems:N0} candidates checked · {progress.Folder}";
		}

	internal void DisplayScan (ScanResult result)
		{
		_scan = result;
		if (result.IsCrossFolder)
			EnableMovesBox.IsChecked = false;
		RefreshRows (result);
		StatusText.Text = $"{(result.Cancelled ? "Scan cancelled · cleanup unavailable" : "Scan complete")} · {result.MetadataItems:N0} items read · {result.VerifiedItems:N0} content checks · {result.Issues.Count} issues · no messages changed";
		DetailsText.Text = IssueSummary ();
		}

	private void RefreshRows (ScanResult result)
		{
		Rows.Clear ();
		for (int i = 0; i < result.Groups.Count; i++)
			{
			DuplicateGroup group = result.Groups[i];
			string matchScope = result.IsCrossFolder ? result.MatchScope (group) : "";
			foreach (ReviewedMessage? message in group.Messages.OrderByDescending (m => m.Id == group.SuggestedKeeperId))
				{
				var row = new ResultRow (i + 1, group, message, result.IsCrossFolder)
					{
					SourceFolderPath = result.CrossFolderPaths?.GetValueOrDefault (message.FolderId, message.FolderId) ?? group.FolderPath,
					MatchScope = matchScope
					};
				row.PropertyChanged += (_, _) => UpdateButtons ();
				Rows.Add (row);
				}
			}

		UpdateMoveDestinations (result);
		}

	private void UpdateMoveDestinations (ScanResult result)
		{
		PstFolder? destination = Destination;
		IReadOnlyDictionary<string, PlannedMove>? inboxMoves = result.IsCrossFolder && Inbox is { } inbox && destination is not null
			 ? CleanupPlanner.PreviewInboxMoves (result, inbox, destination, PreserveFoldersBox.IsChecked == true) : null;
		_updatingRows = true;
		try
			{
			foreach (ResultRow row in Rows)
				{
				if (result.IsCrossFolder)
					{
					PlannedMove? move = inboxMoves?.GetValueOrDefault (row.Message.Id);
					row.UpdateDestination (move is null ? "" : FolderRouting.Preview (destination!, move.DestinationSubfolders ?? []), inboxMove: move);
					}
				else if (destination is null)
					{
					row.UpdateDestination ("Choose a destination");
					}
				else if (FolderRouting.ContainsFolder (destination, row.Group.FolderId, row.SourceFolderPath))
					{
					row.UpdateDestination ("In destination subtree", insideDestination: true);
					}
				else
					{
					row.UpdateDestination (FolderRouting.Preview (destination, PreserveFoldersBox.IsChecked == true
					 ? FolderRouting.RelativeSegments (row.SourceFolderPath) : []));
					}
				}
			}
		finally
			{
			_updatingRows = false;
			}

		string summary = result.IsCrossFolder
			 ? $"{result.Groups.Sum (g => g.Messages.Count):N0} matching messages"
			 : $"{result.ExtraCopies:N0} extra copies · {result.Groups.Count:N0} groups · {result.Seconds:F1}s";
		if (result.IsCrossFolder && !result.Cancelled)
			{
			if (inboxMoves is not null)
				summary += $" · {inboxMoves.Count:N0} eligible Inbox copies";
			else if (destination is null && Inbox is not null)
				summary += " · Choose a move destination to see eligible Inbox copies";
			}

		SummaryText.Text = result.Cancelled ? $"Partial results · {summary}" : summary;
		UpdateResultColumns ();
		UpdateSafety ();
		UpdateButtons ();
		DisplaySelectedMessageDetails ();
		}
	private void UpdateResultColumns ()
		{
		bool across = _scan?.IsCrossFolder == true;
		MatchScopeColumn.Visibility = across ? Visibility.Visible : Visibility.Collapsed;
		RoleColumn.Visibility = across ? Visibility.Collapsed : Visibility.Visible;
		MoveColumn.Visibility = DestinationColumn.Visibility = !across || Rows.Any (r => r.InboxMove is not null) ? Visibility.Visible : Visibility.Collapsed;
		SuggestButton.Content = across ? "Select Inbox copies" : "Select suggested copies";
		SuggestButton.ToolTip = across ? null : "Selects copies with matching status and copies whose only difference is a reply or forward preserved on the keeper.";
		KeepButton.Visibility = across ? Visibility.Collapsed : Visibility.Visible;
		PstFolder? previous = _scan?.ExcludedDestinationId is { } excluded && excluded != Destination?.Id
			 ? _folders.FirstOrDefault (folder => folder.Id == excluded) : null;
		DestinationHint.Text = across ? "Choose where selected Inbox copies should go."
			 : previous is not null ? $"This scan excludes {previous.Path} and its subfolders. Scan again to refresh the scope."
			 : "Optional destination. A new scan excludes it and its subfolders.";
		}
	private string IssueSummary () => _scan is null ? "" : _scan.Issues.Count == 0 ? "No unreadable or unsupported candidates were encountered." : string.Join (Environment.NewLine, _scan.Issues.Select (i => $"{i.FolderPath}: {i.Reason}"));
	private void InvalidateScan ()
		{
		_scan = null;
		Rows.Clear ();
		if (!_ready)
			return;
		UpdateResultColumns ();
		UpdateSafety ();
		SummaryText.Text = "Choose your options, then scan. Nothing is selected for moving.";
		DetailsText.Text = "";
		UpdateButtons ();
		}
	private void Suggest_Click (object sender, RoutedEventArgs e)
		{
		if (_busy || _scan is null || _scan.Cancelled)
			return;
		_updatingRows = true;
		try
			{
			if (_scan.IsCrossFolder)
				{
				foreach (ResultRow row in Rows)
					row.Selected = row.InboxMove is not null;
				}
			else
				{
				foreach (IGrouping<int, ResultRow> group in Rows.GroupBy (r => r.GroupNumber))
					{
					ResultRow keeper = group.Single (r => r.IsKeeper);
					foreach (ResultRow? row in group)
						row.Selected = row.CanSelect && ContentMatching.CanSuggestMove (keeper.Message, row.Message);
					}
				}
			}
		finally
			{
			_updatingRows = false;
			UpdateButtons ();
			}
		}
	private void Keep_Click (object sender, RoutedEventArgs e)
		{
		if (ResultsGrid.SelectedItem is not ResultRow selected || _busy || _scan?.IsCrossFolder == true)
			return;
		foreach (ResultRow? row in Rows.Where (r => r.GroupNumber == selected.GroupNumber))
			{
			row.Selected = false;
			row.IsKeeper = row == selected;
			}

		UpdateButtons ();
		}
	private void Result_Changed (object sender, SelectionChangedEventArgs e) => DisplaySelectedMessageDetails ();

	private void DisplaySelectedMessageDetails ()
		{
		if (ResultsGrid.SelectedItem is not ResultRow row)
			return;
		ReviewedMessage m = row.Message;
		MessageState s = m.State;
		string location = row.SourceFolderPath;
		if (_scan?.IsCrossFolder == true && row.InboxMove is { } move)
			{
			var retainedPath = _scan.CrossFolderPaths!.GetValueOrDefault (move.Keeper.FolderId, move.Keeper.FolderId);
			location += $"\nMatching copy stays in: {retainedPath}\nProposed destination: {row.DestinationDisplay}";
			}
		else if (_scan?.IsCrossFolder == false)
			{
			location += $"\nProposed destination: {row.DestinationDisplay}";
			}

		DetailsText.Text = $"{m.Subject}\nFrom: {m.Sender}\nFolder: {location}\nReceived: {m.ReceivedUtc?.ToLocalTime ():O} · Size: {m.SizeBytes:N0} bytes\nRead: {!s.Unread} · Flag: {s.FlagDescription} · Categories: {s.CategoryDescription}\nLast action: {s.LastAction} · Recorded time: {s.LastVerbUtc?.ToLocalTime ():O}\nTask start: {s.TaskStartUtc:O} · Due: {s.TaskDueUtc:O} · Completed: {s.TaskCompletedUtc:O}\nReminder: {s.ReminderSet} · Importance: {s.Importance} · Sensitivity: {s.Sensitivity}\nLast-action data is not a complete reply history.\n\n{IssueSummary ()}";
		}

	private async void Move_Click (object sender, RoutedEventArgs e)
		{
		if (_busy || _scan is not { } scan || Destination is not { } destination || _demo)
			return;
		string? pendingJournalPath = null;
		bool showProgress = false;
		try
			{
			WritePolicy policy = _safety.Policy (EnableMovesBox.IsChecked == true);
			var selectedIds = Rows.Where (r => r.Selected).Select (r => r.Message.Id).ToArray ();
			CleanupPlan plan = scan.IsCrossFolder
				 ? CleanupPlanner.CreateInboxMoves (scan, Inbox ?? throw new InvalidOperationException ("No eligible Inbox was found in this PST."), destination,
					  selectedIds, policy, preserveHierarchy: PreserveFoldersBox.IsChecked == true)
				 : CleanupPlanner.Create (scan, destination, selectedIds, policy, PreserveFoldersBox.IsChecked == true);
			int review = scan.IsCrossFolder ? plan.Moves.Count (move => move.Message.StateHash != move.Keeper.StateHash)
				 : Rows.Count (r => r.Selected && r.Group.HasStatusDifferences);
			var targetPaths = plan.Moves.Select (m => FolderRouting.Preview (destination, m.DestinationSubfolders ?? [])).Distinct ().ToArray ();
			string targets = string.Join ("\n", targetPaths.Take (12)) + (targetPaths.Length > 12 ? $"\n... and {targetPaths.Length - 12} more target folders" : "");
			string retention = plan.InboxFolderId is not null ? "Each moved message has a matching copy that stays in another folder."
				 : "At least one copy will remain in every original folder.";
			string copies = plan.InboxFolderId is not null ? "Inbox copies" : "messages";
			string routing = plan.PreserveHierarchy ? "Source folder hierarchy is preserved. Missing target folders will be created.\n\n" : "";
			string question = $"Move {plan.Moves.Count:N0} selected {copies} to:\n{targets}\n\n{routing}{(review > 0 ? $"{review} selected messages have status differences to review, including flags, categories or last actions.\n\n" : "")}{retention} A recovery journal will record the moves. Continue?";
			if (MessageBox.Show (this, question, "Confirm selected moves", MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes)
				return;
			SetBusy (true, showScanProgress: false);
			_moving = true;
			_cancellation = new ();
			CancellationToken token = _cancellation.Token;
			string journalPath = NewMoveJournalPath (plan.Id);
			pendingJournalPath = journalPath;
			showProgress = true;
			DisplayMoveProgress (new (CleanupPhase.Verifying, 0, plan.Moves.Count));
			var progress = new Progress<CleanupProgress> (update =>
			{
				if (showProgress)
					DisplayMoveProgress (update);
			});
			CleanupResult result = await _worker.Run (() =>
			{
				using OutlookSession outlook = Open (true);
				using IDisposable transferLock = outlook.LockTransfers (plan.Store);
				return outlook.MoveDuplicates (plan, new JsonLineMoveJournal (journalPath), progress, token);
			});
			showProgress = false;
			DisplayMoveResult (scan, result, plan.Moves.Count, journalPath);
			}
		catch (Exception ex)
			{
			showProgress = false;
			MoveProgressPanel.Visibility = Visibility.Collapsed;
			if (pendingJournalPath is not null)
				InvalidateScan ();
			ShowError (pendingJournalPath is null ? ex : new InvalidOperationException (ex.Message + "\nInspect the move journal before retrying if it was created:\n" + pendingJournalPath));
			}
		finally
			{
			_moving = false;
			_cancellation?.Dispose ();
			_cancellation = null;
			SetBusy (false);
			}
		}

	private string NewMoveJournalPath (Guid operationId) =>
		 Path.Combine (_workspace, "journals", $"moves-{DateTime.UtcNow:yyyyMMdd-HHmmss}-{operationId:N}.jsonl");

	internal void RefreshResultsAfterMove (ScanResult scan, CleanupResult result)
		{
		var unavailable = result.Outcomes.Where (o => o.Status is "Moved" or "NeedsInspection")
			 .Select (o => o.OriginalId).ToHashSet (StringComparer.OrdinalIgnoreCase);
		var reviewedKeepers = Rows.Where (row => row.IsKeeper).Select (row => row.Message.Id).ToHashSet (StringComparer.Ordinal);
		var groups = new List<DuplicateGroup> (scan.Groups.Count);
		foreach (DuplicateGroup group in scan.Groups)
			{
			ReviewedMessage[] remaining = [.. group.Messages.Where (m => !unavailable.Contains (m.Id))];
			if (remaining.Length < 2 || (scan.IsCrossFolder &&
				 !remaining.Any (m => m.FolderId == scan.InboxFolderId || m.FolderId != remaining[0].FolderId)))
				continue;

			ReviewedMessage keeper = remaining.FirstOrDefault (m => reviewedKeepers.Contains (m.Id))
				 ?? remaining.FirstOrDefault (m => m.Id == group.SuggestedKeeperId) ?? ContentMatching.SuggestKeeper (remaining);
			groups.Add (group with
				{
				Messages = remaining,
				SuggestedKeeperId = keeper.Id,
				FolderId = keeper.FolderId,
				FolderPath = scan.CrossFolderPaths?.GetValueOrDefault (keeper.FolderId, group.FolderPath) ?? group.FolderPath
				});
			}

		_scan = scan with { Groups = groups };
		RefreshRows (_scan);
		}

	private void DisplayMoveResult (ScanResult scan, CleanupResult result, int selected, string journalPath)
		{
		MoveProgressPanel.Visibility = Visibility.Collapsed;
		RefreshResultsAfterMove (scan, result);
		string outcome = result.Cancelled ? "cancelled" : result.Moved == selected && result.StopReason is null ? "finished" : "stopped";
		string remaining = Rows.Count > 0 ? "remaining results shown" : "no duplicate groups remain in these results";
		if (result.Outcomes.Any (o => o.Status == "NeedsInspection"))
			remaining += " · inspect the journal for unconfirmed moves";
		StatusText.Text = $"{result.Moved:N0} of {selected:N0} moved · {outcome} · {remaining}";
		IEnumerable<string?> errors = result.Outcomes.Where (o => o.Status != "Moved").Select (o => o.Error).Prepend (result.StopReason)
			 .Where (error => !string.IsNullOrWhiteSpace (error)).Distinct ();
		_ = MessageBox.Show (this, $"Confirmed moves: {result.Moved:N0} of {selected:N0}\nJournal: {journalPath}\n{string.Join ("\n", errors)}", "Move results", MessageBoxButton.OK, MessageBoxImage.Information);
		}

	private async void UndoMove_Click (object sender, RoutedEventArgs e)
		{
		if (!UndoMoveButton.IsEnabled || Store is not { } store)
			return;
		WritePolicy policy = _safety.Policy (true);
		if (policy.IsProtected (store.FilePath))
			return;
		string journals = Path.Combine (_workspace, "journals");
		if (!Directory.Exists (journals))
			{
			StatusText.Text = "There are no move journals to undo.";
			return;
			}
		var dialog = new OpenFileDialog { Title = "Choose a duplicate move journal", InitialDirectory = journals,
			 Filter = "Duplicate move journals|moves-*.jsonl", CheckFileExists = true };
		if (dialog.ShowDialog (this) != true)
			return;
		string journal = dialog.FileName;
		if (!PstPaths.Equivalent (Path.GetDirectoryName (journal)!, journals) ||
			 !Path.GetFileName (journal).StartsWith ("moves-", StringComparison.OrdinalIgnoreCase) ||
			 !Path.GetExtension (journal).Equals (".jsonl", StringComparison.OrdinalIgnoreCase))
			{
			ShowError (new InvalidOperationException ("Choose a duplicate move journal from the utility's journals folder."));
			return;
			}

		SetBusy (true, showScanProgress: false);
		_moving = true;
		_cancellation = new ();
		CancellationToken token = _cancellation.Token;
		bool showProgress = true;
		try
			{
			StatusText.Text = "Checking which journaled moves can be undone…";
			MoveUndoPreview preview = await _worker.Run (() =>
			{
				using OutlookSession outlook = Open ();
				return new MoveUndo (outlook, policy).Preview (store, journal, token);
			});
			token.ThrowIfCancellationRequested ();
			if (preview.Moves.Count == 0)
				{
				StatusText.Text = $"No confirmed moves can be restored from this journal · {preview.Unavailable:N0} unavailable";
				return;
				}

			var selection = new UndoMovesWindow (preview) { Owner = this };
			if (selection.ShowDialog () != true)
				{
				StatusText.Text = "Undo cancelled.";
				return;
				}

			token.ThrowIfCancellationRequested ();
			preview = preview with { Moves = selection.SelectedMoves };
			MoveProgressPanel.Visibility = Visibility.Visible;
			MoveProgressBar.Maximum = preview.Moves.Count;
			MoveProgressBar.Value = 0;
			MoveProgressText.Text = $"Restoring messages · 0 of {preview.Moves.Count:N0} processed";
			var progress = new Progress<int> (count =>
			{
				if (!showProgress)
					return;
				MoveProgressBar.Value = count;
				MoveProgressText.Text = $"Restoring messages · {count:N0} of {preview.Moves.Count:N0} processed";
			});
			MoveUndoResult result = await _worker.Run (() =>
			{
				using OutlookSession outlook = Open (true);
				using IDisposable transferLock = outlook.LockTransfers (store);
				return new MoveUndo (outlook, policy).Execute (preview, progress, token);
			});
			showProgress = false;
			InvalidateScan ();
			string outcome = result.Cancelled ? "cancelled" : result.StopReason is null ? "finished" : "stopped";
			StatusText.Text = $"{result.Restored:N0} restored · {result.Skipped + preview.Unavailable:N0} skipped · undo {outcome}";
			if (result.StopReason is { } reason)
				ShowError (new InvalidOperationException (StatusText.Text + "\n" + reason + "\nJournal: " + journal));
			}
		catch (OperationCanceledException) when (token.IsCancellationRequested)
			{
			StatusText.Text = "Undo cancelled.";
			}
		catch (Exception exception)
			{
			ShowError (exception);
			}
		finally
			{
			showProgress = false;
			_moving = false;
			_cancellation.Dispose ();
			_cancellation = null;
			MoveProgressPanel.Visibility = Visibility.Collapsed;
			SetBusy (false);
			}
		}

	private Task<bool> CheckUndoAvailabilityAsync (PstStore store, CancellationToken token)
		{
		string journals = Path.Combine (_workspace, "journals");
		if (!Directory.Exists (journals))
			return Task.FromResult (false);
		return _worker.Run (() =>
		{
			token.ThrowIfCancellationRequested ();
			using OutlookSession outlook = Open ();
			return new MoveUndo (outlook, _safety.Policy ()).HasRestorableMoves (store, journals, token);
		});
		}

	internal async Task RefreshUndoAvailabilityAsync ()
		{
		ResetUndoAvailability ();
		if (_busy || _demo || Store is not { } store || EnableMovesBox.IsChecked != true || _safety.Policy ().IsProtected (store.FilePath))
			return;
		using var check = new CancellationTokenSource ();
		_undoCheck = check;
		try
			{
			bool available = await _checkUndoAvailability (store, check.Token);
			if (_undoCheck == check && Store == store)
				UndoMoveButton.IsEnabled = _undoAvailable = available;
			}
		catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidOperationException or
			 System.Runtime.InteropServices.COMException or OperationCanceledException)
			{
			// An unavailable PST or journal leaves the action disabled until the next refresh.
			}
		finally
			{
			if (_undoCheck == check)
				_undoCheck = null;
			}
		}

	private void ResetUndoAvailability ()
		{
		CancellationTokenSource? previous = _undoCheck;
		_undoCheck = null;
		previous?.Cancel ();
		UndoMoveButton.IsEnabled = _undoAvailable = false;
		}

	internal void DisplayMoveProgress (CleanupProgress progress)
		{
		MoveProgressBar.Maximum = progress.Total;
		MoveProgressBar.Value = progress.Completed;
		MoveProgressText.Text = progress.Phase == CleanupPhase.Verifying
			 ? $"Verifying copies · {progress.Completed:N0} of {progress.Total:N0} checked"
			 : $"Moving copies · {progress.Completed:N0} of {progress.Total:N0} confirmed";
		MoveProgressPanel.Visibility = Visibility.Visible;
		}
	private void Export_Click (object sender, RoutedEventArgs e)
		{
		if (_scan is null)
			return;
		var dialog = new SaveFileDialog { Filter = "Readable HTML report|*.html|Technical JSON report|*.json", DefaultExt = ".html", AddExtension = true, FileName = $"pst-duplicate-report-{DateTime.Now:yyyyMMdd-HHmmss}" };
		if (dialog.ShowDialog (this) != true)
			return;
		try
			{
			ReportReview? review = _scan.IsCrossFolder ? null : new ReportReview (Destination, PreserveFoldersBox.IsChecked == true,
				 Rows.Where (r => r.IsKeeper).ToDictionary (r => HtmlScanReport.GroupKey (r.Group), r => r.Message.Id),
				 Rows.Where (r => r.Selected).Select (r => r.Message.Id).ToHashSet (StringComparer.Ordinal),
				 _demo || _safety.Policy ().IsProtected (_scan.Store.FilePath));
			string report = dialog.FilterIndex == 2 ? JsonSerializer.Serialize (_scan, new JsonSerializerOptions { WriteIndented = true }) : HtmlScanReport.Render (_scan, review);
			File.WriteAllText (dialog.FileName, report);
			StatusText.Text = $"Report saved: {dialog.FileName}";
			}
		catch (Exception ex)
			{
			ShowError (ex);
			}
		}
	private void Cancel_Click (object sender, RoutedEventArgs e) => _cancellation?.Cancel ();
	private void SetBusy (bool value, bool showScanProgress = true)
		{
		_busy = value;
		foreach (Control control in new Control[] { ConnectButton, StoreBox, FolderTree, DestinationBox, PreserveFoldersBox, RecursiveBox, RecipientsBox, AttachmentsBox, SentBox, FormattingBox, SenderNameBox, HeadersBox })
			control.IsEnabled = !_busy;
		CancelButton.IsEnabled = _busy;
		ScanProgress.Visibility = _busy && showScanProgress ? Visibility.Visible : Visibility.Collapsed;
		ScanProgress.Value = 0;
		UpdateSafety ();
		UpdateButtons ();
		_ = RefreshUndoAvailabilityAsync ();
		}
	private void UpdateSafety ()
		{
		bool protect = _demo || (Store is not null && _safety.Policy ().IsProtected (Store.FilePath));
		bool across = _scan?.IsCrossFolder == true;
		EnableMovesBox.IsEnabled = !_busy && Store is not null && !protect;
		bool enabled = !protect && EnableMovesBox.IsChecked == true;
		ModeBadge.Text = _demo ? "PREVIEW · SAMPLE DATA" : enabled ? "MOVING ENABLED" : "READ-ONLY SESSION";
		SafetyText.Text = protect ? _demo ? "Preview uses sample data. Outlook is not connected." : "This PST is protected in safety.json. Moving is blocked."
			 : across ? Inbox is null ? "This PST has no eligible Inbox. You can review and export matches. Inbox-only moves are unavailable."
				  : "Only Inbox copies with a verified match in another folder can move."
			 : "Moves require enabling this session, selecting copies and a same-PST folder, then confirming.";
		}
	private void UpdateButtons ()
		{
		if (!_ready || _updatingRows)
			return;
		ScanButton.IsEnabled = !_busy && Store is not null && _source is not null;
		AcrossFoldersButton.IsEnabled = !_demo && !_busy && Store is not null && _folders.Count > 1;
		bool reviewable = !_busy && _scan is { Cancelled: false } && Rows.Count > 0;
		KeepButton.IsEnabled = reviewable && _scan?.IsCrossFolder == false;
		SuggestButton.IsEnabled = reviewable && (_scan?.IsCrossFolder == false || Rows.Any (r => r.InboxMove is not null));
		ExportButton.IsEnabled = !_busy && _scan is not null;
		bool canMove = !_demo && Store is not null && !_safety.Policy ().IsProtected (Store.FilePath) && EnableMovesBox.IsChecked == true;
		bool canAutoMove = canMove && Destination is not null;
		ScanAndMoveBox.IsEnabled = !_busy && canAutoMove;
		if (!_busy && !canAutoMove)
			ScanAndMoveBox.IsChecked = false;
		bool auto = canAutoMove && ScanAndMoveBox.IsChecked == true;
		FastScanAndMoveBox.IsEnabled = !_busy && auto;
		if (!_busy && !auto)
			FastScanAndMoveBox.IsChecked = false;
		ScanButton.Content = auto ? "Scan and move" : "Scan folder";
		AcrossFoldersButton.Content = auto ? "Compare and move" : "Compare across PST";
		UndoMoveButton.IsEnabled = !_busy && canMove && _undoAvailable;
		int selectedCount = Rows.Count (r => r.Selected);
		MoveButton.IsEnabled = reviewable && canMove && Destination is not null && selectedCount > 0;
		MoveButton.Content = selectedCount > 0 ? $"Move {selectedCount} selected copies" : "Move selected copies";
		}
	private void ShowError (Exception ex)
		{
		StatusText.Text = ex.Message;
		_ = MessageBox.Show (this, ex.Message, "PSTMessageUtility", MessageBoxButton.OK, MessageBoxImage.Warning);
		}
	private void LoadDemo ()
		{
		var store = new PstStore ("demo", "Sample archive — preview", @"C:\Sample\Archive.pst");
		var root = new PstFolder ("demo", "root", null, "Sample archive", @"\\Sample archive", true);
		var inbox = new PstFolder ("demo", "inbox", "root", "Inbox", @"\\Sample archive\Inbox", true);
		var target = new PstFolder ("demo", "target", "root", "Duplicate review", @"\\Sample archive\Duplicate review", true);
		_folders = [root, inbox, target];
		_source = inbox;
		StoreBox.ItemsSource = new[] { store };
		StoreBox.SelectedIndex = 0;
		var rootNode = new FolderNode (root);
		rootNode.Children.Add (new (inbox)
			{
			IsSelected = true
			});
		rootNode.Children.Add (new (target));
		FolderTree.ItemsSource = new[] { rootNode };
		DestinationBox.ItemsSource = _folders;
		DestinationBox.SelectedItem = target;
		StorePathText.Text = store.FilePath;
		ConnectButton.Content = "Offline preview";
		ConnectButton.IsEnabled = false;
		_ = Dispatcher.BeginInvoke (() =>
		{
			DisplayScan (DemoScan ());
			UpdateSafety ();
			UpdateButtons ();
		}, DispatcherPriority.ContextIdle);
		}
	public object CheckOfflinePreview ()
		{
		if (!_demo)
			throw new InvalidOperationException ("Preview diagnostics are offline only.");
		int rowCount = Rows.Count;
		Suggest_Click (this, new RoutedEventArgs ());
		int suggested = Rows.Count (r => r.Selected);
		bool moveBlocked = !MoveButton.IsEnabled && !EnableMovesBox.IsEnabled;
		bool hierarchy = PreserveFoldersBox.IsChecked == true && Rows.All (r => r.DestinationDisplay.EndsWith ("\\Inbox", StringComparison.Ordinal));
		foreach (ResultRow row in Rows)
			row.Selected = false;
		return new
			{
			Status = rowCount == 6 && suggested == 2 && moveBlocked && hierarchy ? "Passed" : "Failed",
			Rows = rowCount,
			MatchingStatusSuggestions = suggested,
			MovingBlocked = moveBlocked,
			PreservesSourceHierarchy = hierarchy,
			OutlookConnected = false
			};
		}
	private ScanResult DemoScan ()
		{
		var groups = new List<DuplicateGroup> ();
		string[] subjects = ["Your monthly statement is ready", "Project update and meeting notes", "Travel booking confirmation"];
		for (int i = 0; i < subjects.Length; i++)
			{
			MessageState state = MessageState.Empty;
			var first = new ReviewedMessage ($"demo-{i}-a", "inbox", subjects[i], "sender@example.com", DateTimeOffset.Now.AddDays (-i - 1), DateTimeOffset.Now.AddDays (-i - 1), DateTimeOffset.Now, 12_000 + i * 50_000, $"content-{i}", ContentMatching.StateHash (state), state);
			MessageState secondState = i == 1 ? state with
				{
				Categories = ["Projects"],
				FlagStatus = 2,
				LastVerb = 102
				} : state;
			ReviewedMessage second = first with
				{
				Id = $"demo-{i}-b",
				State = secondState,
				StateHash = ContentMatching.StateHash (secondState)
				};
			groups.Add (new ("inbox", @"\\Sample archive\Inbox", first.ContentHash, [first, second], i == 1 ? second.Id : first.Id));
			}

		return new (Guid.NewGuid (), Store!, Options (), Destination?.Id, DateTimeOffset.Now.AddSeconds (-6), DateTimeOffset.Now, 40_000, 40_000, 6, 6, 1, false, groups, []);
		}
	}
