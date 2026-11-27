// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.App;

public partial class EmptyFolderWindow : Window
{
    private readonly OutlookFolderLaunch launch;
    private readonly SafetyConfiguration safety;
    private readonly OutlookStaWorker worker = new();
    private readonly string workspace = Path.Combine(AppContext.BaseDirectory, "work");
    private FolderEmptyPreview? preview;
    private bool busy;

    internal EmptyFolderWindow(OutlookFolderLaunch launch, SafetyConfiguration? safety = null)
    {
        this.launch = launch;
        this.safety = safety ?? SafetyConfiguration.Load();
        InitializeComponent();
        Title = Heading.Text = launch.Permanent ? "Permanently Empty Folder Contents" : "Empty Folder Contents";
        PreviewKeyDown += (_, args) => UpdateShiftKey(args);
        PreviewKeyUp += (_, args) => UpdateShiftKey(args);
        Activated += (_, _) => UpdateButtons(Keyboard.Modifiers);
        Deactivated += (_, _) => UpdateButtons(ModifierKeys.None);
        CloseButton.Click += (_, _) => Close();
        Closing += (_, args) => args.Cancel = busy;
        Closed += (_, _) => worker.Dispose();
        UpdateButtons(ModifierKeys.None);
    }

    private OutlookSession Open(bool movesEnabled = false) => new(safety.Policy(movesEnabled), Path.Combine(workspace, "scratch"));

    private async void Preview_Click(object sender, RoutedEventArgs e) => await LoadPreviewAsync();

    internal async Task LoadPreviewAsync()
    {
        if (busy) return;
        preview = null;
        SetBusy(true);
        Status.Text = "Reading the folder and its subfolders…";
        try
        {
            var result = await worker.Run(() =>
            {
                using var outlook = Open();
                return outlook.PreviewEmptyContents(launch.MoveArchitecture!, launch.StoreId, launch.FolderId, launch.Permanent);
            });
            DisplayPreview(result);
        }
        catch (Exception error) { Status.Text = error.Message; }
        finally { SetBusy(false); }
    }

    internal void DisplayPreview(FolderEmptyPreview result)
    {
        preview = result;
        SourceText.Text = result.Source.Path;
        PstText.Text = result.Store.FilePath;
        Status.Text = $"{result.DirectItems:N0} items directly in this folder. {result.TotalItems:N0} items and {result.Subfolders:N0} subfolders in total."
            + (result.RecoveryPath is null ? "" : $"\nRecovery folder\n{result.RecoveryPath}")
            + (IsProtected(result) ? "\nThis PST is protected in safety.json." : "");
        UpdateButtons(IsActive ? Keyboard.Modifiers : ModifierKeys.None);
    }

    internal static string Confirmation(FolderEmptyPreview approved) =>
        $"{(approved.Permanent ? "Permanently delete" : "Move to Deleted Items")} {approved.TotalItems:N0} items and {approved.Subfolders:N0} subfolders from\n{approved.Source.Path}\n\nPST\n{approved.Store.FilePath}\n\n" +
        (approved.Permanent ? "This action cannot be undone." : $"Recovery folder\n{approved.RecoveryPath}");

    private async void Empty_Click(object sender, RoutedEventArgs e)
    {
        if (GetRequest(Keyboard.Modifiers) is not { } approved) return;
        if (MessageBox.Show(this, Confirmation(approved), approved.Permanent ? "Confirm permanent deletion" : Title, MessageBoxButton.YesNo,
                approved.Permanent ? MessageBoxImage.Warning : MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes) return;

        preview = null;
        SetBusy(true);
        var manifest = Path.Combine(workspace, "journals", $"folder-empty-{DateTime.UtcNow:yyyyMMdd-HHmmss}-{Guid.NewGuid():N}.txt");
        Status.Text = "Emptying the folder…";
        try
        {
            await worker.Run(() =>
            {
                using var outlook = Open(true);
                outlook.EmptyContents(launch.MoveArchitecture!, approved, manifest);
                return true;
            });
            Status.Text = approved.Permanent ? "The contents were permanently deleted. The folder is empty."
                : $"The folder is empty. Its contents are in\n{approved.RecoveryPath}";
        }
        catch (Exception error)
        {
            Status.Text = error.Message + (File.Exists(manifest) ? $"\nReview the source and any recovery folder before retrying.\n{manifest}" : "");
        }
        finally { SetBusy(false); }
    }

    private bool IsProtected(FolderEmptyPreview result) => safety.Policy().IsProtected(result.Store.FilePath);

    private bool IsPermanent(ModifierKeys modifiers) => launch.Permanent || (modifiers & ModifierKeys.Shift) != 0;

    internal FolderEmptyPreview? GetRequest(ModifierKeys modifiers)
    {
        if (busy || preview is not { HasContents: true } result || IsProtected(result)) return null;
        if (IsPermanent(modifiers)) return result with { Permanent = true, DeletedItems = null };
        return result.DeletedItems is null ? null : result;
    }

    private void UpdateShiftKey(KeyEventArgs args)
    {
        if (args.Key is Key.LeftShift or Key.RightShift)
            UpdateButtons(Keyboard.Modifiers);
    }

    private void SetBusy(bool value) { busy = value; UpdateButtons(IsActive ? Keyboard.Modifiers : ModifierKeys.None); }

    internal void UpdateButtons(ModifierKeys modifiers)
    {
        bool permanent = IsPermanent(modifiers);
        ModeText.Text = permanent ? "Permanently deletes the items and subfolders. The selected folder stays in place."
            : "Moves the contents to a recovery folder in Deleted Items. Hold Shift while clicking the action button to choose permanent deletion.";
        if (preview is { DeletedItems: null } && !permanent)
            ModeText.Text = "A Deleted Items recovery folder is unavailable. Hold Shift while clicking the action button to choose permanent deletion.";
        ModeText.Foreground = permanent ? Brushes.DarkRed : Foreground;
        EmptyButton.Content = permanent ? "Permanently delete…"
            : preview is { DeletedItems: null } ? "Shift-click to delete…" : "Move to Deleted Items…";
        PreviewButton.IsEnabled = CloseButton.IsEnabled = !busy;
        // Keep the button available to receive a Shift-click even when the recovery location is unavailable.
        EmptyButton.IsEnabled = !busy && preview is { HasContents: true } result && !IsProtected(result);
    }
}
