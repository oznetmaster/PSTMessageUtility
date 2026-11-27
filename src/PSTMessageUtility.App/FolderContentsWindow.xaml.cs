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
    private readonly OutlookStaWorker worker = new();
    private readonly OutlookFolderLaunch launch;
    private readonly SafetyConfiguration safety;
    private readonly string workspace = Path.Combine(AppContext.BaseDirectory, "work");
    private PstStore? store;
    private FolderContentsPreview? preview;
    private bool busy;
    private bool loadFailed;
    private string Action => launch.CopyContents ? "Copy" : "Move";

    internal FolderContentsWindow(OutlookFolderLaunch launch, SafetyConfiguration? safety = null)
    {
        this.launch = launch;
        this.safety = safety ?? SafetyConfiguration.Load();
        InitializeComponent();
        HeadingText.Text = Title = $"{Action} Folder Contents";
        DescriptionText.Text = $"{Action} the messages directly into another mail folder in this PST. Both folders and their subfolders stay in place.";
        TransferButton.Content = $"{Action} contents…";
        CloseButton.Click += (_, _) => Close();
        Closing += (_, args) => args.Cancel = busy;
        Closed += (_, _) => worker.Dispose();
    }

    private OutlookSession Open(bool movesEnabled = false) => new(safety.Policy(movesEnabled), Path.Combine(workspace, "scratch"));

    private async void Retry_Click(object sender, RoutedEventArgs e) => await LoadOutlookAsync();

    internal Task LoadOutlookAsync() => LoadFoldersAsync(() => worker.Run(() =>
    {
        using var outlook = Open();
        var current = outlook.GetStore(launch.StoreId);
        return (current, outlook.GetFolders(current.StoreId));
    }));

    internal async Task LoadFoldersAsync(Func<Task<(PstStore Store, IReadOnlyList<PstFolder> Folders)>> readFolders)
    {
        if (busy) return;
        SetBusy(true);
        RetryButton.Visibility = Visibility.Collapsed;
        loadFailed = false;
        StatusText.Text = "Reading Outlook folders…";
        try
        {
            var result = await ReadFoldersWithRetry(readFolders).ConfigureAwait(false);
            await Dispatcher.InvokeAsync(() => DisplayFolders(result.Store, result.Folders));
        }
        catch (Exception error)
        {
            await Dispatcher.InvokeAsync(() =>
            {
                loadFailed = true;
                StatusText.Text = $"Could not load Outlook folders. {error.Message}";
                RetryButton.Visibility = Visibility.Visible;
            });
        }
        finally { await Dispatcher.InvokeAsync(() => SetBusy(false)); }
    }

    private static async Task<(PstStore Store, IReadOnlyList<PstFolder> Folders)> ReadFoldersWithRetry(
        Func<Task<(PstStore Store, IReadOnlyList<PstFolder> Folders)>> readFolders)
    {
        for (int retry = 0; ; retry++)
        {
            try { return await readFolders().ConfigureAwait(false); }
            catch (Exception error) when (retry < 2 && IsTemporaryOutlookError(error))
            {
                await Task.Delay(250 * (retry + 1)).ConfigureAwait(false);
            }
        }
    }

    private static bool IsTemporaryOutlookError(Exception error)
    {
        if (error is InvalidOperationException { InnerException: COMException inner }) error = inner;
        return error is COMException && (uint)error.HResult is 0x80010001 or 0x8001010A or 0x800401E3;
    }

    internal void DisplayFolders(PstStore current, IReadOnlyList<PstFolder> folders)
    {
        var source = folders.SingleOrDefault(folder => SameId(folder.Id, launch.FolderId) && SameId(folder.StoreId, current.StoreId) &&
            folder.CanContainMail && folder.ParentId is not null)
            ?? throw new InvalidOperationException($"Open a mail folder in Outlook and click {Action} Folder Contents again.");
        var destinations = folders.Where(folder => SameId(folder.StoreId, current.StoreId) && !SameId(folder.Id, source.Id) &&
            folder.CanContainMail && folder.ParentId is not null).ToArray();
        store = current;
        SourceText.Text = source.Path;
        PstText.Text = current.FilePath;
        DestinationBox.ItemsSource = destinations;
        DestinationBox.SelectedIndex = -1;
        StatusText.Text = destinations.Length == 0 ? "This PST has no other available mail folders."
            : IsProtected ? "This PST is protected. You can preview folder counts."
            : "Choose a destination and preview the folder counts.";
        UpdateControls();
    }

    private static bool SameId(string first, string second) => string.Equals(first, second, StringComparison.OrdinalIgnoreCase);

    private bool IsProtected => store is not null && safety.Policy().IsProtected(store.FilePath);

    private void Destination_Changed(object sender, SelectionChangedEventArgs e)
    {
        preview = null;
        if (store is null) return;
        StatusText.Text = IsProtected ? "This PST is protected. You can preview folder counts."
            : "Preview to review the folder counts.";
        UpdateControls();
    }

    private async void Preview_Click(object sender, RoutedEventArgs e)
    {
        if (busy || store is null || DestinationBox.SelectedItem is not PstFolder destination) return;
        preview = null;
        SetBusy(true);
        StatusText.Text = "Counting items in both folders…";
        try
        {
            string storeId = store.StoreId;
            var result = await worker.Run(() =>
            {
                using var outlook = Open();
                return outlook.PreviewFolderContents(launch.MoveArchitecture!, storeId, launch.FolderId, destination.Id);
            });
            DisplayPreview(result);
        }
        catch (Exception error) { StatusText.Text = error.Message; }
        finally { SetBusy(false); }
    }

    internal void DisplayPreview(FolderContentsPreview result)
    {
        preview = result;
        StatusText.Text = $"Source has {result.SourceCount:N0} items. Destination has {result.DestinationCount:N0} items."
            + (IsProtected ? " This PST is protected in safety.json." : "");
        UpdateControls();
    }

    private async void Transfer_Click(object sender, RoutedEventArgs e)
    {
        if (busy || IsProtected || preview is not { SourceCount: > 0 } approved) return;
        string aftermath = launch.CopyContents ? "The source messages will stay in place." : "The source folder will be emptied.";
        string question = $"{Action} all {approved.SourceCount:N0} items from\n{approved.Source.Path}\n\nto\n{approved.Destination.Path}?\n\n{aftermath}\n\nPST\n{approved.Store.FilePath}";
        if (MessageBox.Show(this, question, $"Confirm folder contents {Action.ToLowerInvariant()}", MessageBoxButton.YesNo, MessageBoxImage.Question,
                MessageBoxResult.No) != MessageBoxResult.Yes) return;

        preview = null;
        SetBusy(true);
        string manifest = Path.Combine(workspace, "journals", $"folder-{Action.ToLowerInvariant()}-{DateTime.UtcNow:yyyyMMdd-HHmmss}-{Guid.NewGuid():N}.txt");
        StatusText.Text = $"{(launch.CopyContents ? "Copying" : "Moving")} {approved.SourceCount:N0} items…";
        try
        {
            var result = await worker.Run(() =>
            {
                using var outlook = Open(true);
                return outlook.TransferFolderContents(launch.MoveArchitecture!, approved, manifest, launch.CopyContents);
            });
            StatusText.Text = result.Matches(approved, launch.CopyContents)
                ? $"{(launch.CopyContents ? "Copied" : "Moved")} {approved.SourceCount:N0} items. Source has {result.SourceCount:N0} items. Destination has {result.DestinationCount:N0} items."
                : $"Counts differ from the preview. The source has {result.SourceCount:N0} items and the destination has {result.DestinationCount:N0}. Inspect both folders before retrying.\n{result.ManifestPath}";
        }
        catch (Exception error)
        {
            StatusText.Text = error.Message + (File.Exists(manifest) ? $"\nInspect both folders before retrying. Transfer manifest\n{manifest}" : "");
        }
        finally { SetBusy(false); }
    }

    private void SetBusy(bool value) { busy = value; UpdateControls(); }

    private void UpdateControls()
    {
        DestinationBox.IsEnabled = !busy && !loadFailed && DestinationBox.HasItems;
        PreviewButton.IsEnabled = DestinationBox.IsEnabled && DestinationBox.SelectedItem is PstFolder;
        TransferButton.IsEnabled = PreviewButton.IsEnabled && !IsProtected && preview is { SourceCount: > 0 };
        CloseButton.IsEnabled = !busy;
    }
}
