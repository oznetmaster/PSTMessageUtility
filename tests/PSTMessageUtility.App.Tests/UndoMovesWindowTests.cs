// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;

using NUnit.Framework;

using PSTMessageUtility.App;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.App.Tests;

[TestFixture, Apartment (ApartmentState.STA), NonParallelizable]
public sealed class UndoMovesWindowTests
	{
	[Test]
	public void SelectingOnlyShownRestoresTheFilteredFolderWithoutPreviouslyTickedRows ()
		{
		var store = new PstStore ("pst", "Archive", @"C:\Fixtures\Archive.pst");
		Guid plan = Guid.NewGuid ();
		UndoMove Item (string id, string folder) => new (new (plan, Guid.NewGuid (), "Moved", DateTimeOffset.UtcNow,
			 store.StoreId, store.FilePath, id, folder, "quarantine", id, "content"), @"\\Archive\Quarantine", $@"\\Archive\{folder}", id);
		UndoMove first = Item ("a", "Inbox"), second = Item ("b", "Sent Items"), third = Item ("c", "Sent Items");
		var window = new UndoMovesWindow (new (store, "test.jsonl", [first, second, third], 0));
		try
			{
			var grid = (DataGrid)window.FindName ("UndoGrid");
			var restore = (Button)window.FindName ("RestoreButton");
			Assert.That (restore.IsEnabled, Is.False);
			object row = grid.Items[0];
			TypeDescriptor.GetProperties (row)["Selected"]!.SetValue (row, true);
			Assert.That (window.SelectedMoves, Is.EqualTo (new[] { first }));
			Assert.That (restore.IsEnabled, Is.True);

			var folder = (ComboBox)window.FindName ("FolderBox");
			folder.SelectedItem = second.OriginalFolder;
			Assert.That (grid.Items.Count, Is.EqualTo (2));
			((Button)window.FindName ("SelectShownButton")).RaiseEvent (new RoutedEventArgs (Button.ClickEvent));
			Assert.That (window.SelectedMoves, Is.EqualTo (new[] { second, third }));
			((Button)window.FindName ("ClearSelectionButton")).RaiseEvent (new RoutedEventArgs (Button.ClickEvent));
			Assert.That (restore.IsEnabled, Is.False);
			}
		finally
			{
			window.Close ();
			}
		}
	}
