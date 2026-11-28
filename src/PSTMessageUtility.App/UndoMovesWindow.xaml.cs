// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;

using PSTMessageUtility.Core;

namespace PSTMessageUtility.App;

public partial class UndoMovesWindow : Window
	{
	private readonly UndoRow[] _rows;
	private readonly ICollectionView _view;

	internal UndoMovesWindow (MoveUndoPreview preview)
		{
		InitializeComponent ();
		_rows = [.. preview.Moves.Select (move => new UndoRow (move))];
		foreach (UndoRow row in _rows)
			row.PropertyChanged += SelectionChanged;
		_view = CollectionViewSource.GetDefaultView (_rows);
		UndoGrid.ItemsSource = _view;
		FolderBox.ItemsSource = new[] { "All folders" }.Concat (preview.Moves.SelectMany (move => new[] { move.CurrentFolder, move.OriginalFolder })
			 .Distinct (StringComparer.OrdinalIgnoreCase).Order (StringComparer.CurrentCultureIgnoreCase));
		FolderBox.SelectedIndex = 0;
		Availability.Text = preview.Unavailable == 0 ? "Choose individual messages or filter by folder." :
			 $"Choose messages to restore. {preview.Unavailable:N0} journal entries are unavailable.";
		UpdateSelection ();
		}

	internal IReadOnlyList<UndoMove> SelectedMoves => [.. _rows.Where (row => row.Selected).Select (row => row.Move)];

	private void Folder_Changed (object sender, SelectionChangedEventArgs e)
		{
		if (_view is null)
			return;
		string? folder = FolderBox.SelectedIndex > 0 ? FolderBox.SelectedItem as string : null;
		_view.Filter = folder is null ? null : item => item is UndoRow row &&
			 (row.Move.CurrentFolder.Equals (folder, StringComparison.OrdinalIgnoreCase) || row.Move.OriginalFolder.Equals (folder, StringComparison.OrdinalIgnoreCase));
		}

	private void SelectShown_Click (object sender, RoutedEventArgs e)
		{
		var shown = _view.Cast<UndoRow> ().ToHashSet ();
		SetSelection (shown.Contains);
		}

	private void ClearSelection_Click (object sender, RoutedEventArgs e)
		{
		SetSelection (_ => false);
		}

	private void SetSelection (Func<UndoRow, bool> selected)
		{
		foreach (UndoRow row in _rows)
			{
			row.PropertyChanged -= SelectionChanged;
			row.Selected = selected (row);
			row.PropertyChanged += SelectionChanged;
			}

		UpdateSelection ();
		}

	private void SelectionChanged (object? sender, PropertyChangedEventArgs e) => UpdateSelection ();

	private void UpdateSelection ()
		{
		int count = _rows.Count (row => row.Selected);
		SelectionText.Text = $"{count:N0} of {_rows.Length:N0} selected";
		RestoreButton.IsEnabled = count > 0;
		}

	private void Restore_Click (object sender, RoutedEventArgs e) => DialogResult = true;

	private sealed class UndoRow (UndoMove move) : INotifyPropertyChanged
		{
		private bool _selected;
		public UndoMove Move { get; } = move;
		public string Subject => string.IsNullOrWhiteSpace (Move.Subject) ? "(No subject)" : Move.Subject;
		public bool Selected
			{
			get => _selected;
			set
				{
				if (_selected == value)
					return;
				_selected = value;
				PropertyChanged?.Invoke (this, new (nameof (Selected)));
				}
			}
		public event PropertyChangedEventHandler? PropertyChanged;
		}
	}
