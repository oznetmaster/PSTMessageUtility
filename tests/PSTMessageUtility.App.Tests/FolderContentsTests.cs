// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

using NUnit.Framework;

using PSTMessageUtility.App;
using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.App.Tests;

[TestFixture, Apartment (ApartmentState.STA), NonParallelizable]
public sealed class FolderContentsTests
	{
	private static readonly PstStore _archive = new ("AA10", "Archive", @"C:\Fixtures\Archive.pst");
	private static readonly PstFolder _source = new (_archive.StoreId, "BB10", "BB00", "Inbox1", @"\\Archive\Inbox1", true);
	private static readonly PstFolder _destination = new (_archive.StoreId, "BB20", "BB00", "Inbox", @"\\Archive\Inbox", true);
	private static readonly PstFolder _other = _destination with { Id = "BB30", Path = @"\\Archive\Other" };

	[Test]
	public void InitialLoadRetriesWhileOutlookIsBusyAndWaitsForADestinationChoice ()
		{
		var window = new FolderContentsWindow (new (_archive.StoreId.ToLowerInvariant (), _source.Id.ToLowerInvariant (), "x64"),
			 new SafetyConfiguration ([]));
		int attempts = 0;
		PstFolder inbox = _destination with
			{
			IsInbox = true
			};
		try
			{
			Complete (window.LoadFoldersAsync (() => ++attempts == 1
				 ? Task.FromException<(PstStore, IReadOnlyList<PstFolder>)> (new COMException ("Busy", unchecked((int)0x8001010A)))
				 : Task.FromResult<(PstStore, IReadOnlyList<PstFolder>)> ((_archive, [_source, inbox, _other]))));
			Assert.That (attempts, Is.EqualTo (2));
			Assert.That (((TextBlock)window.FindName ("SourceText")).Text, Is.EqualTo (_source.Path));
			var chooser = (ComboBox)window.FindName ("DestinationBox");
			var preview = (Button)window.FindName ("PreviewButton");
			Assert.That (chooser.Items.Cast<PstFolder> (), Is.EqualTo ([inbox, _other]));
			Assert.That (chooser.SelectedItem, Is.Null);
			Assert.That (preview.IsEnabled, Is.False);
			chooser.SelectedItem = inbox;
			Assert.That (preview.IsEnabled, Is.True);
			Assert.That (((Button)window.FindName ("TransferButton")).IsEnabled, Is.False);
			Assert.That (new WindowInteropHelper (window).Handle, Is.EqualTo (IntPtr.Zero));
			}
		finally
			{
			window.Close ();
			}
		}

	[Test]
	public void FailedLoadEnablesReloadAndLeavesTheTransferDisabled ()
		{
		var window = new FolderContentsWindow (new (_archive.StoreId, _source.Id, "x64"), new SafetyConfiguration ([]));
		try
			{
			Complete (window.LoadFoldersAsync (() => Task.FromException<(PstStore, IReadOnlyList<PstFolder>)> (
				 new InvalidOperationException ("Archive unavailable."))));
			Assert.That (((TextBlock)window.FindName ("StatusText")).Text, Does.Contain ("Archive unavailable."));
			Assert.That (((Button)window.FindName ("RetryButton")).Visibility, Is.EqualTo (Visibility.Visible));
			Assert.That (((Button)window.FindName ("TransferButton")).IsEnabled, Is.False);
			Complete (window.LoadFoldersAsync (() => Task.FromResult<(PstStore, IReadOnlyList<PstFolder>)> ((_archive, [_source, _destination]))));
			Assert.That (((Button)window.FindName ("RetryButton")).Visibility, Is.EqualTo (Visibility.Collapsed));
			Assert.That (((ComboBox)window.FindName ("DestinationBox")).Items.Count, Is.EqualTo (1));
			}
		finally
			{
			window.Close ();
			}
		}

	private static void Complete (Task load)
		{
		var frame = new DispatcherFrame ();
		var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds (20) };
		DateTime end = DateTime.UtcNow.AddSeconds (5);
		timer.Tick += (_, _) =>
		{
			if (load.IsCompleted || DateTime.UtcNow >= end)
				frame.Continue = false;
		};
		timer.Start ();
		Dispatcher.PushFrame (frame);
		timer.Stop ();
		Assert.That (load.IsCompleted, Is.True, "Folder load did not complete on the dispatcher.");
		load.GetAwaiter ().GetResult ();
		}

	[TestCase (false, false)]
	[TestCase (true, false)]
	[TestCase (false, true)]
	[TestCase (true, true)]
	public void RibbonModeAndPreviewAreScopedToTheCurrentPst (bool copy, bool protect)
		{
		OutlookFolderLaunch parsed = OutlookFolderLaunch.Parse (new OutlookFolderLaunch (_archive.StoreId, _source.Id, "x64", copy).ToArguments ().Split (' '))!;
		Assert.That (parsed.CopyContents, Is.EqualTo (copy));
		Assert.That (parsed.MoveArchitecture, Is.EqualTo ("x64"));
		var safety = new SafetyConfiguration (protect ? [_archive.FilePath] : []);
		var window = new FolderContentsWindow (parsed, safety);
		try
			{
			PstFolder inbox = _destination with
				{
				IsInbox = true
				};
			window.DisplayFolders (_archive, [_source, inbox, _other, _other with { Id = "BB40", StoreId = "CC10" },
					 _other with { Id = "BB50", CanContainMail = false }, _other with { Id = "BB00", ParentId = null }]);
			var chooser = (ComboBox)window.FindName ("DestinationBox");
			var transfer = (Button)window.FindName ("TransferButton");
			Assert.That (chooser.Items.Cast<PstFolder> (), Is.EqualTo ([inbox, _other]));
			Assert.That (chooser.SelectedItem, Is.Null);
			Assert.That (((Button)window.FindName ("PreviewButton")).IsEnabled, Is.False);
			chooser.SelectedItem = inbox;
			Assert.That (transfer.IsEnabled, Is.False);
			var preview = new FolderContentsPreview (_archive, _source, _destination, 77000, 100);
			window.DisplayPreview (preview);
			Assert.That (transfer.Content, Is.EqualTo (copy ? "Copy contents…" : "Move contents…"));
			Assert.That (window.Icon, Is.InstanceOf<BitmapSource> ());
			Assert.That (transfer.IsEnabled, Is.EqualTo (!protect));
			Assert.That (new FolderContentsResult (copy ? 77000 : 0, 77100, "fixture").Matches (preview, copy), Is.True);
			Assert.That (new FolderContentsResult (copy ? 0 : 77000, 77100, "fixture").Matches (preview, copy), Is.False);
			chooser.SelectedItem = _other;
			Assert.That (transfer.IsEnabled, Is.False);
			Assert.That (new WindowInteropHelper (window).Handle, Is.EqualTo (IntPtr.Zero));
			}
		finally
			{
			window.Close ();
			}
		}
	}