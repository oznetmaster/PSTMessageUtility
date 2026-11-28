// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System;
using System.Linq;

namespace PSTMessageUtility.App;

// Also compiled into the .NET Framework Outlook launcher so both sides use the same protocol.
internal sealed class OutlookFolderLaunch
	{
	private const string SWITCH = "--outlook-folder";
	private const string MOVE_SWITCH = "--move-folder-contents";
	private const string COPY_SWITCH = "--copy-folder-contents";
	private const string EMPTY_SWITCH = "--empty-folder-contents";
	private const string PERMANENT_SWITCH = "--permanently-empty-folder-contents";
	public string StoreId
		{
		get;
		}
	public string FolderId
		{
		get;
		}
	public string? MoveArchitecture
		{
		get;
		}
	public bool CopyContents
		{
		get;
		}
	public bool EmptyContents
		{
		get;
		}
	public bool Permanent
		{
		get;
		}

	public OutlookFolderLaunch (string storeId, string folderId, string? moveArchitecture = null, bool copyContents = false,
		 bool emptyContents = false, bool permanent = false)
		{
		if (!IsEntryId (storeId) || !IsEntryId (folderId))
			throw new ArgumentException ("Outlook did not provide valid PST and folder identifiers.");
		if (moveArchitecture is not null and not ("x86" or "x64"))
			throw new ArgumentException ("Outlook did not provide a supported MAPI architecture.");
		if (((copyContents || emptyContents) && moveArchitecture is null) || (copyContents && emptyContents) || (permanent && !emptyContents))
			throw new ArgumentException ("Invalid folder operation.");
		StoreId = storeId;
		FolderId = folderId;
		MoveArchitecture = moveArchitecture;
		CopyContents = copyContents;
		EmptyContents = emptyContents;
		Permanent = permanent;
		}

	public string ToArguments ()
		{
		if (MoveArchitecture is null)
			return $"{SWITCH} {StoreId} {FolderId}";
		string command = CopyContents ? COPY_SWITCH : EmptyContents ? (Permanent ? PERMANENT_SWITCH : EMPTY_SWITCH) : MOVE_SWITCH;
		return $"{command} {StoreId} {FolderId} {MoveArchitecture}";
		}

	public static OutlookFolderLaunch? Parse (string[] arguments) => (arguments.Length, arguments.FirstOrDefault ()) switch
		{
			(3, SWITCH) => new (arguments[1], arguments[2]),
			(4, MOVE_SWITCH or COPY_SWITCH) => new (arguments[1], arguments[2], arguments[3], arguments[0] == COPY_SWITCH),
			(4, EMPTY_SWITCH or PERMANENT_SWITCH) =>
				new (arguments[1], arguments[2], arguments[3], emptyContents: true, permanent: arguments[0] == PERMANENT_SWITCH),
			_ when arguments.Any (arg => arg is SWITCH or MOVE_SWITCH or COPY_SWITCH or EMPTY_SWITCH or PERMANENT_SWITCH) =>
				throw new ArgumentException ("Open the source folder in Outlook and launch the utility again from PST Utilities."),
			_ => null
			};

	private static bool IsEntryId (string? value) => value is { Length: > 0 and <= 4096 } &&
		 value.Length % 2 == 0 && value.All (c => c is (>= '0' and <= '9') or (>= 'A' and <= 'F') or (>= 'a' and <= 'f'));
	}