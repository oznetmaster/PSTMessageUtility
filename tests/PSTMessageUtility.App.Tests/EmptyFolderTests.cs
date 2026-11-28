// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;

using NUnit.Framework;

using PSTMessageUtility.App;
using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.App.Tests;

[TestFixture, Apartment (ApartmentState.STA), NonParallelizable]
public sealed class EmptyFolderTests
	{
	private static readonly PstStore _store = new ("AA00", "Archive", @"C:\Fixtures\archive.pst");
	private static readonly PstFolder _source = new (_store.StoreId, "AA01", "AA00", "Cleanup", @"\\Archive\Cleanup", true);
	private static readonly PstFolder _trash = new (_store.StoreId, "AA02", "AA00", "Deleted Items", @"\\Archive\Deleted Items", true);

	[TestCase (false, false)]
	[TestCase (true, false)]
	[TestCase (false, true)]
	[TestCase (true, true)]
	public void EmptyFolderDistinguishesRecoveryAndPermanentModesAndHonorsReadOnly (bool permanent, bool protect)
		{
		var launch = new OutlookFolderLaunch (_store.StoreId, _source.Id, "x64", emptyContents: true, permanent: permanent);
		var parsed = OutlookFolderLaunch.Parse (launch.ToArguments ().Split (' '));
		Assert.That (parsed!.EmptyContents, Is.True);
		Assert.That (parsed.Permanent, Is.EqualTo (permanent));
		Assert.That (parsed.FolderId, Is.EqualTo (_source.Id));
		var window = new EmptyFolderWindow (parsed, new SafetyConfiguration (protect ? [_store.FilePath] : []));
		try
			{
			var preview = new FolderEmptyPreview (_store, _source, permanent ? null : _trash, "Test recovery", permanent, 3, 8, 2, "fixture");
			window.DisplayPreview (preview);
			var status = (TextBlock)window.FindName ("Status");
			var button = (Button)window.FindName ("EmptyButton");
			Assert.That (status.Text, Does.Contain ("3 items directly").And.Contain ("8 items and 2 subfolders"));
			Assert.That (button.IsEnabled, Is.EqualTo (!protect));
			Assert.That (window.GetRequest (ModifierKeys.Shift)?.Permanent, Is.EqualTo (protect ? (bool?)null : true));
			Assert.That (window.GetRequest (ModifierKeys.None)?.Permanent, Is.EqualTo (protect ? (bool?)null : permanent));
			string confirmation = EmptyFolderWindow.Confirmation (preview);
			Assert.That (confirmation, Does.Contain (_source.Path).And.Contain (_store.FilePath));
			Assert.That (confirmation, permanent ? Does.Contain ("cannot be undone") : Does.Contain (_trash.Path + @"\Test recovery"));
			window.DisplayPreview (preview with
				{
				DirectItems = 0,
				TotalItems = 0,
				Subfolders = 1
				});
			Assert.That (button.IsEnabled, Is.EqualTo (!protect));
			window.DisplayPreview (preview with
				{
				DirectItems = 0,
				TotalItems = 0,
				Subfolders = 0
				});
			Assert.That (button.IsEnabled, Is.False);
			Assert.That (new WindowInteropHelper (window).Handle, Is.EqualTo (IntPtr.Zero));
			}
		finally
			{
			window.Close ();
			}
		}

	[Test]
	public void ShiftInAnOpenPreviewChangesTheActionAndPreservesTheReviewedInventory ()
		{
		var launch = new OutlookFolderLaunch (_store.StoreId, _source.Id, "x64", emptyContents: true);
		var window = new EmptyFolderWindow (launch, new SafetyConfiguration ([]));
		try
			{
			var preview = new FolderEmptyPreview (_store, _source, _trash, "Test recovery", false, 3, 8, 2, "fixture");
			window.DisplayPreview (preview);
			var button = (Button)window.FindName ("EmptyButton");
			Assert.That (button.Content, Is.EqualTo ("Move to Deleted Items…"));

			window.UpdateButtons (ModifierKeys.Shift);
			Assert.That (button.Content, Is.EqualTo ("Permanently delete…"));
			FolderEmptyPreview? permanent = window.GetRequest (ModifierKeys.Shift);
			Assert.That (permanent, Is.EqualTo (preview with
				{
				Permanent = true,
				DeletedItems = null
				}));
			Assert.That (EmptyFolderWindow.Confirmation (permanent!), Does.Contain ("cannot be undone"));

			window.UpdateButtons (ModifierKeys.None);
			Assert.That (button.Content, Is.EqualTo ("Move to Deleted Items…"));
			Assert.That (window.GetRequest (ModifierKeys.None), Is.SameAs (preview));

			window.DisplayPreview (preview with
				{
				DeletedItems = null
				});
			Assert.That (window.GetRequest (ModifierKeys.None), Is.Null);
			Assert.That (window.GetRequest (ModifierKeys.Shift)?.Permanent, Is.True);
			Assert.That (new WindowInteropHelper (window).Handle, Is.EqualTo (IntPtr.Zero));
			}
		finally
			{
			window.Close ();
			}
		}
	}