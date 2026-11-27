// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.App;

public sealed class FolderNode(PstFolder folder)
{
    public PstFolder Folder { get; } = folder;
    public string Name => Folder.Name;
    public bool IsSelected { get; set; }
    public ObservableCollection<FolderNode> Children { get; } = [];
}

public sealed class ResultRow(int groupNumber, DuplicateGroup group, ReviewedMessage message, bool reviewOnly = false) : INotifyPropertyChanged
{
    private bool selected;
    private bool isKeeper = !reviewOnly && message.Id == group.SuggestedKeeperId;
    private bool inDestination;
    private string destinationDisplay="";
    public int GroupNumber { get; } = groupNumber;
    public DuplicateGroup Group { get; } = group;
    public ReviewedMessage Message { get; } = message;
    public string SourceFolderPath { get; init; } = group.FolderPath;
    public string MatchScope { get; init; } = "";
    public PlannedMove? InboxMove { get; private set; }
    public bool Selected { get => selected; set { if (value && !CanSelect) return; selected = value; Changed(); } }
    public bool IsKeeper { get => isKeeper; set { isKeeper = value; if(value) Selected = false; Changed(); Changed(nameof(Role)); Changed(nameof(CanSelect)); } }
    public bool CanSelect => reviewOnly ? InboxMove is not null : !inDestination && !IsKeeper && Message.State.Complete;
    public string Role => IsKeeper ? "KEEP" : "Copy";
    public string SentDisplay => Message.SentUtc?.ToLocalTime().ToString("dd MMM yy HH:mm") ?? "Not set";
    public string Review => !Message.State.Complete ? "Status unreadable" : Group.HasStatusDifferences ? "Status differs" : "Same status";
    public string DestinationDisplay => destinationDisplay;

    public void UpdateDestination(string display, bool insideDestination = false, PlannedMove? inboxMove = null)
    {
        destinationDisplay = display;
        inDestination = insideDestination;
        InboxMove = inboxMove;
        if (selected && !CanSelect) Selected = false;
        Changed(nameof(DestinationDisplay));
        Changed(nameof(CanSelect));
    }
    public event PropertyChangedEventHandler? PropertyChanged;
    private void Changed([CallerMemberName] string? name = null) => PropertyChanged?.Invoke(this, new(name));
}
