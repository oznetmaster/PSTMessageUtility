// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;

using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.App;

public partial class FolderContentsWindow : Window
	{
	private readonly OutlookStaWorker _worker = new ();
	private readonly OutlookFolderLaunch _launch;
	private readonly SafetyConfiguration _safety;
	private readonly string _workspace = Path.Combine (AppContext.BaseDirectory, "work");
	private PstStore? _store;
	private FolderContentsPreview? _preview;
	private bool _busy;
	private bool _loadFailed;
	private string Action => _launch.CopyContents ? "Copy" : "Move";

	internal FolderContentsWindow (OutlookFolderLaunch launch, SafetyConfiguration? safety = null)
		{
		this._launch = launch;
		this._safety = safety ?? SafetyConfiguration.Load ();
		InitializeComponent ();
		HeadingText.Text = Title = $"{Action} Folder Contents";
		DescriptionText.Text = $"{Action} the messages directly into another mail folder in this PST. Both folders and their subfolders stay in place.";
		TransferButton.Content = $"{Action} contents…";
		CloseButton.Click += (_, _) => Close ();
		Closing += (_, args) => args.Cancel = _busy;
		Closed += (_, _) => _worker.Dispose ();
		}

	private OutlookSession Open (bool movesEnabled = false) => new (_safety.Policy (movesEnabled), Path.Combine (_workspace, "scratch"));

	private async void Retry_Click (object sender, RoutedEventArgs e) => await LoadOutlookAsync ();

	internal Task LoadOutlookAsync () => LoadFoldersAsync (() => _worker.Run (() =>
	{
		using OutlookSession outlook = Open ();
		PstStore current = outlook.GetStore (_launch.StoreId);
		return (current, outlook.GetFolders (current.StoreId));
	}));

	internal async Task LoadFoldersAsync (Func<Task<(PstStore Store, IReadOnlyList<PstFolder> Folders)>> readFolders)
		{
		if (_busy)
			return;
		SetBusy (true);
		RetryButton.Visibility = Visibility.Collapsed;
		_loadFailed = false;
		StatusText.Text = "Reading Outlook folders…";
		try
			{
			(PstStore Store, IReadOnlyList<PstFolder> Folders) = await ReadFoldersWithRetry (readFolders).ConfigureAwait (false);
			await Dispatcher.InvokeAsync (() => DisplayFolders (Store, Folders));
			}
		catch (Exception error)
			{
			await Dispatcher.InvokeAsync (() =>
			{
				_loadFailed = true;
				StatusText.Text = $"Could not load Outlook folders. {error.Message}";
				RetryButton.Visibility = Visibility.Visible;
			});
			}
		finally
			{
			await Dispatcher.InvokeAsync (() => SetBusy (false));
			}
		}

	private static async Task<(PstStore Store, IReadOnlyList<PstFolder> Folders)> ReadFoldersWithRetry (
		 Func<Task<(PstStore Store, IReadOnlyList<PstFolder> Folders)>> readFolders)
		{
		for (int retry = 0; ; retry++)
			{
			try
				{
				return await readFolders ().ConfigureAwait (false);
				}
			catch (Exception error) when (retry < 2 && IsTemporaryOutlookError (error))
				{
				await Task.Delay (250 * (retry + 1)).ConfigureAwait (false);
				}
			}
		}

	private static bool IsTemporaryOutlookError (Exception error)
		{
		if (error is InvalidOperationException { InnerException: COMException inner })
			error = inner;
		return error is COMException && (uint)error.HResult is 0x80010001 or 0x8001010A or 0x800401E3;
		}

	internal void DisplayFolders (PstStore current, IReadOnlyList<PstFolder> folders)
		{
		PstFolder source = folders.SingleOrDefault (folder => SameId (folder.Id, _launch.FolderId) && SameId (folder.StoreId, current.StoreId) &&
			 folder.CanContainMail && folder.ParentId is not null)
			 ?? throw new InvalidOperationException ($"Open a mail folder in Outlook and click {Action} Folder Contents again.");
		PstFolder[] destinations = [.. folders.Where (folder => SameId (folder.StoreId, current.StoreId) && !SameId (folder.Id, source.Id) &&
			 folder.CanContainMail && folder.ParentId is not null)];
		_store = current;
		SourceText.Text = source.Path;
		PstText.Text = current.FilePath;
		DestinationBox.ItemsSource = destinations;
		DestinationBox.SelectedIndex = -1;
		StatusText.Text = destinations.Length == 0 ? "This PST has no other available mail folders."
			 : IsProtected ? "This PST is protected. You can preview folder counts."
			 : "Choose a destination and preview the folder counts.";
		UpdateControls ();
		}

	private static bool SameId (string first, string second) => string.Equals (first, second, StringComparison.OrdinalIgnoreCase);

	private bool IsProtected => _store is not null && _safety.Policy ().IsProtected (_store.FilePath);

	private void Destination_Changed (object sender, SelectionChangedEventArgs e)
		{
		_preview = null;
		if (_store is null)
			return;
		StatusText.Text = IsProtected ? "This PST is protected. You can preview folder counts."
			 : "Preview to review the folder counts.";
		UpdateControls ();
		}

	private async void Preview_Click (object sender, RoutedEventArgs e)
		{
		if (_busy || _store is null || DestinationBox.SelectedItem is not PstFolder destination)
			return;
		_preview = null;
		SetBusy (true);
		StatusText.Text = "Counting items in both folders…";
		try
			{
			string storeId = _store.StoreId;
			FolderContentsPreview result = await _worker.Run (() =>
			{
				using OutlookSession outlook = Open ();
				return outlook.PreviewFolderContents (_launch.MoveArchitecture!, storeId, _launch.FolderId, destination.Id);
			});
			DisplayPreview (result);
			}
		catch (Exception error)
			{
			StatusText.Text = error.Message;
			}
		finally
			{
			SetBusy (false);
			}
		}

	internal void DisplayPreview (FolderContentsPreview result)
		{
		_preview = result;
		StatusText.Text = $"Source has {result.SourceCount:N0} items. Destination has {result.DestinationCount:N0} items."
			 + (IsProtected ? " This PST is protected in safety.json." : "");
		UpdateControls ();
		}

	private async void Transfer_Click (object sender, RoutedEventArgs e)
		{
		if (_busy || IsProtected || _preview is not { SourceCount: > 0 } approved)
			return;
		string aftermath = _launch.CopyContents ? "The source messages will stay in place." : "The source folder will be emptied.";
		string question = $"{Action} all {approved.SourceCount:N0} items from\n{approved.Source.Path}\n\nto\n{approved.Destination.Path}?\n\n{aftermath}\n\nPST\n{approved.Store.FilePath}";
		if (MessageBox.Show (this, question, $"Confirm folder contents {Action.ToLowerInvariant ()}", MessageBoxButton.YesNo, MessageBoxImage.Question,
				  MessageBoxResult.No) != MessageBoxResult.Yes)
			{
			return;
			}

		_preview = null;
		SetBusy (true);
		string manifest = Path.Combine (_workspace, "journals", $"folder-{Action.ToLowerInvariant ()}-{DateTime.UtcNow:yyyyMMdd-HHmmss}-{Guid.NewGuid ():N}.txt");
		StatusText.Text = $"{(_launch.CopyContents ? "Copying" : "Moving")} {approved.SourceCount:N0} items…";
		try
			{
			FolderContentsResult result = await _worker.Run (() =>
			{
				using OutlookSession outlook = Open (true);
				return outlook.TransferFolderContents (_launch.MoveArchitecture!, approved, manifest, _launch.CopyContents);
			});
			StatusText.Text = result.Matches (approved, _launch.CopyContents)
				 ? $"{(_launch.CopyContents ? "Copied" : "Moved")} {approved.SourceCount:N0} items. Source has {result.SourceCount:N0} items. Destination has {result.DestinationCount:N0} items."
				 : $"Counts differ from the preview. The source has {result.SourceCount:N0} items and the destination has {result.DestinationCount:N0}. Inspect both folders before retrying.\n{result.ManifestPath}";
			}
		catch (Exception error)
			{
			StatusText.Text = error.Message + (File.Exists (manifest) ? $"\nInspect both folders before retrying. Transfer manifest\n{manifest}" : "");
			}
		finally
			{
			SetBusy (false);
			}
		}

	private void SetBusy (bool value)
		{
		_busy = value;
		UpdateControls ();
		}

	private void UpdateControls ()
		{
		DestinationBox.IsEnabled = !_busy && !_loadFailed && DestinationBox.HasItems;
		PreviewButton.IsEnabled = DestinationBox.IsEnabled && DestinationBox.SelectedItem is PstFolder;
		TransferButton.IsEnabled = PreviewButton.IsEnabled && !IsProtected && _preview is { SourceCount: > 0 };
		CloseButton.IsEnabled = !_busy;
		}
	}