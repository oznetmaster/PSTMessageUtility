// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Runtime.InteropServices;

namespace PSTMessageUtility.OutlookLauncher;

// Office dual interfaces declared with the same GUIDs and ABI as the Office PIAs.
[ComImport, Guid ("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType (ComInterfaceType.InterfaceIsDual)]
public interface IDTExtensibility2
	{
	[DispId (1)]
	void OnConnection ([In, MarshalAs (UnmanagedType.IDispatch)] object application, [In] int connectMode,
		 [In, MarshalAs (UnmanagedType.IDispatch)] object addInInst,
		 [In, MarshalAs (UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

	[DispId (2)]
	void OnDisconnection ([In] int removeMode,
		 [In, MarshalAs (UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

	[DispId (3)]
	void OnAddInsUpdate ([In, MarshalAs (UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

	[DispId (4)]
	void OnStartupComplete ([In, MarshalAs (UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

	[DispId (5)]
	void OnBeginShutdown ([In, MarshalAs (UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
	}

[ComImport, Guid ("000C0396-0000-0000-C000-000000000046"), InterfaceType (ComInterfaceType.InterfaceIsDual)]
public interface IRibbonExtensibility
	{
	[DispId (1)]
	[return: MarshalAs (UnmanagedType.BStr)]
	string GetCustomUI ([In, MarshalAs (UnmanagedType.BStr)] string ribbonId);
	}

[ComVisible (true), Guid ("8CD80C22-9E31-4775-8664-485FF049564C"), InterfaceType (ComInterfaceType.InterfaceIsIDispatch)]
public interface IRibbonCallbacks
	{
	[DispId (1)]
	void FindDuplicates ([In, MarshalAs (UnmanagedType.IDispatch)] object control);

	[DispId (2)]
	[return: MarshalAs (UnmanagedType.IDispatch)]
	object? LoadRibbonImage ([In, MarshalAs (UnmanagedType.BStr)] string imageName);

	[DispId (3)]
	void MoveFolderContents ([In, MarshalAs (UnmanagedType.IDispatch)] object control);

	[DispId (4)]
	void CopyFolderContents ([In, MarshalAs (UnmanagedType.IDispatch)] object control);

	[DispId (5)]
	void EmptyFolderContents ([In, MarshalAs (UnmanagedType.IDispatch)] object control);
	[DispId (6)]
	void OpenHelp ([In, MarshalAs (UnmanagedType.IDispatch)] object control);

	[DispId (7)]
	void CheckForUpdate ([In, MarshalAs (UnmanagedType.IDispatch)] object control);

	[DispId (8)]
	void ShowAbout ([In, MarshalAs (UnmanagedType.IDispatch)] object control);
	}