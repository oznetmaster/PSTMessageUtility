// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.ComponentModel;
using System.IO;
using System.Windows;

namespace PSTMessageUtility.App;

public partial class HelpWindow : Window
	{
	private readonly bool _checkForUpdate;
	private readonly Version _runningVersion = new (typeof (HelpWindow).Assembly.GetName ().Version!.ToString (3));
	private readonly CancellationTokenSource _closing = new ();
	private UpdateRelease? _update;
	private bool _installing;

	internal HelpWindow (bool checkForUpdate)
		{
		InitializeComponent ();
		_checkForUpdate = checkForUpdate;
		Title = checkForUpdate ? "Check for update" : "About PSTMessageUtility";
		Heading.Text = checkForUpdate ? "Check for update" : "PSTMessageUtility";
		VersionText.Text = $"Version {_runningVersion}";
		Status.Text = checkForUpdate
			? "Checking GitHub for the latest release…"
			: "PST tools for classic Outlook for Windows.\n\nCopyright © 2026 Neil Colvin. Licensed under the MIT License.";
		}

	private async void Window_Loaded (object sender, RoutedEventArgs e)
		{
		if (!_checkForUpdate)
			return;

		BusyBar.Visibility = Visibility.Visible;
		try
			{
			UpdateRelease latest = await ReleaseUpdate.CheckAsync (_closing.Token);
			if (latest.Version <= _runningVersion)
				{
				Status.Text = "You’re running the latest available version.";
				return;
				}

			_update = latest;
			Status.Text = $"Version {latest.Version} is available. Save any open drafts before installing. Setup will close and reopen Outlook.";
			InstallButton.Visibility = Visibility.Visible;
			RemovePrevious.Visibility = File.Exists (Path.Combine (AppContext.BaseDirectory, ReleaseUpdate.INVENTORY_NAME))
				? Visibility.Visible : Visibility.Collapsed;
			}
		catch (OperationCanceledException) when (_closing.IsCancellationRequested)
			{
			}
		catch (Exception exception)
			{
			Status.Text = $"Couldn’t check for an update. {exception.Message}";
			}
		finally
			{
			BusyBar.Visibility = Visibility.Collapsed;
			}
		}

	private async void Install_Click (object sender, RoutedEventArgs e)
		{
		if (_installing || _update is not { } release)
			return;

		_installing = true;
		InstallButton.IsEnabled = false;
		CloseButton.IsEnabled = false;
		RemovePrevious.IsEnabled = false;
		BusyBar.Visibility = Visibility.Visible;
		var progress = new Progress<string> (status => Status.Text = status);
		try
			{
			bool removePrevious = RemovePrevious.Visibility == Visibility.Visible && RemovePrevious.IsChecked == true;
			UpdateInstallResult result = await ReleaseUpdate.InstallAsync (release, removePrevious, progress);
			Status.Text = result.Message;
			if (result.Completed)
				{
				InstallButton.Visibility = Visibility.Collapsed;
				RemovePrevious.Visibility = Visibility.Collapsed;
				Topmost = true;
				_ = Activate ();
				}
			}
		catch (Exception exception)
			{
			Status.Text = $"Couldn’t install the update. {exception.Message}";
			}
		finally
			{
			BusyBar.Visibility = Visibility.Collapsed;
			RemovePrevious.IsEnabled = true;
			InstallButton.IsEnabled = true;
			CloseButton.IsEnabled = true;
			_installing = false;
			}
		}

	private void Window_Closing (object? sender, CancelEventArgs e) => e.Cancel = _installing;
	private void Window_Closed (object? sender, EventArgs e) => _closing.Cancel ();
	private void Close_Click (object sender, RoutedEventArgs e) => Close ();
	}