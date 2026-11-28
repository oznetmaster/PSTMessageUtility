// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

using PSTMessageUtility.App;

namespace PSTMessageUtility.OutlookLauncher;

[ComVisible (true), Guid ("1B22FDA0-BD15-46FA-A438-C68D7A2AC632"), ProgId ("PSTMessageUtility.OutlookLauncher")]
[ClassInterface (ClassInterfaceType.None), ComDefaultInterface (typeof (IRibbonCallbacks))]
public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, IRibbonCallbacks
	{
	private const string EXPLORER_RIBBON = "Microsoft.Outlook.Explorer";
	private const string RIBBON_XML = """
        <customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" loadImage="LoadRibbonImage">
          <ribbon>
            <tabs>
              <tab id="PSTMessageUtilityTab" label="PST Utilities">
                <group id="PSTMessageUtility" label="PST Message Utility">
                  <button id="PSTMessageUtilityFindDuplicates" label="Find Duplicates" size="large"
                          image="DuplicateMagnifiers" onAction="FindDuplicates"
                          screentip="Find duplicate messages" supertip="Open the current PST folder in PSTMessageUtility." />
                  <button id="PSTMessageUtilityMoveFolderContents" label="Move Folder Contents" size="large"
                          image="FolderMove" onAction="MoveFolderContents"
                          screentip="Move all messages to another folder in this PST" />
                  <button id="PSTMessageUtilityCopyFolderContents" label="Copy Folder Contents" size="large"
                          image="FolderCopy" onAction="CopyFolderContents"
                          screentip="Copy all messages to another folder in this PST" />
                  <button id="PSTMessageUtilityEmptyFolderContents" label="Empty Folder Contents" size="large"
                          imageMso="Delete" onAction="EmptyFolderContents" screentip="Empty the selected PST folder"
                          supertip="Preview the selected folder. Shift-click here or on the preview’s action button for permanent deletion." />
                  <menu id="PSTMessageUtilityHelp" label="Help" size="large" imageMso="Help">
                    <button id="PSTMessageUtilityHelpGuide" label="Help" imageMso="Help" keytip="H" onAction="OpenHelp" />
                    <button id="PSTMessageUtilityCheckForUpdate" label="Check for update" image="Update" keytip="U" onAction="CheckForUpdate" />
                    <button id="PSTMessageUtilityAbout" label="About" image="About" keytip="A" onAction="ShowAbout" />
                  </menu>
                </group>
              </tab>
            </tabs>
          </ribbon>
        </customUI>
        """;

	public string GetCustomUI (string ribbonId) => ribbonId == EXPLORER_RIBBON ? RIBBON_XML : string.Empty;

	private Bitmap? _duplicatesImage;
	private Bitmap? _folderMoveImage;
	private Bitmap? _folderCopyImage;
	private Bitmap? _updateImage;
	private Bitmap? _aboutImage;
	public object? LoadRibbonImage (string imageName) => imageName switch
		{
			"DuplicateMagnifiers" => _duplicatesImage ??= RibbonImage.CreateDuplicatesIcon (),
			"FolderMove" => _folderMoveImage ??= RibbonImage.CreateFolderMoveIcon (),
			"FolderCopy" => _folderCopyImage ??= RibbonImage.CreateFolderCopyIcon (),
			"Update" => _updateImage ??= RibbonImage.CreateUpdateIcon (),
			"About" => _aboutImage ??= RibbonImage.CreateAboutIcon (),
			_ => null
			};

	public void FindDuplicates (object control) => Launch (control, null);

	public void MoveFolderContents (object control) => Launch (control, Environment.Is64BitProcess ? "x64" : "x86");
	public void CopyFolderContents (object control) => Launch (control, Environment.Is64BitProcess ? "x64" : "x86", copyContents: true);
	public void EmptyFolderContents (object control) => Launch (control, Environment.Is64BitProcess ? "x64" : "x86", emptyContents: true,
		 permanent: (Control.ModifierKeys & Keys.Shift) == Keys.Shift);

	public void OpenHelp (object control)
		{
		try
			{
			HelpGuide.Open (Path.GetDirectoryName (typeof (Connect).Assembly.Location)!);
			}
		catch (Exception exception)
			{
			_ = MessageBox.Show (exception.Message, "PSTMessageUtility Help", MessageBoxButtons.OK, MessageBoxIcon.Warning);
			}
		}

	public void CheckForUpdate (object control) => LaunchHelpCommand (HelpGuide.UPDATE_ARGUMENT);
	public void ShowAbout (object control) => LaunchHelpCommand (HelpGuide.ABOUT_ARGUMENT);

	private static void LaunchHelpCommand (string argument)
		{
		try
			{
			using var process = Process.Start (CreateUtilityStart (argument));
			if (process is not null)
				_ = AllowSetForegroundWindow ((uint)process.Id);
			}
		catch (Exception exception)
			{
			_ = MessageBox.Show (exception.Message, "PSTMessageUtility", MessageBoxButtons.OK, MessageBoxIcon.Warning);
			}
		}

	private static void Launch (object control, string? moveArchitecture, bool copyContents = false, bool emptyContents = false, bool permanent = false)
		{
		try
			{
			using var process = Process.Start (CreateLaunch (control, moveArchitecture, copyContents, emptyContents, permanent));
			if (emptyContents && process is not null)
				_ = AllowSetForegroundWindow ((uint)process.Id);
			}
		catch (Exception exception)
			{
			_ = MessageBox.Show (exception.Message, "PSTMessageUtility", MessageBoxButtons.OK, MessageBoxIcon.Warning);
			}
		}

	private static ProcessStartInfo CreateLaunch (object control, string? moveArchitecture, bool copyContents, bool emptyContents, bool permanent)
		{
		// Use the Explorer that owns the ribbon, even with several Outlook windows open.
		dynamic explorer = ((dynamic)control).Context;
		dynamic folder = explorer.CurrentFolder;
		dynamic store = folder.Store;
		string? path = store.FilePath;
		if (!string.Equals (Path.GetExtension (path), ".pst", StringComparison.OrdinalIgnoreCase))
			throw new InvalidOperationException ("Open a mail folder in a PST, then choose a command on PST Utilities.");

		var launch = new OutlookFolderLaunch ((string)folder.StoreID, (string)folder.EntryID, moveArchitecture, copyContents, emptyContents, permanent);
		ProcessStartInfo start = CreateUtilityStart (launch.ToArguments ());
		if (emptyContents)
			{
			IntPtr owner = GetForegroundWindow ();
			if (owner != IntPtr.Zero && GetWindowThreadProcessId (owner, out uint id) != 0)
				{
				using var outlook = Process.GetCurrentProcess ();
				if (id == (uint)outlook.Id)
					start.EnvironmentVariables["PSTMESSAGEUTILITY_OUTLOOK_OWNER"] = owner.ToInt64 ().ToString (CultureInfo.InvariantCulture);
				}
			}

		return start;
		}

	private static ProcessStartInfo CreateUtilityStart (string arguments)
		{
		string directory = Path.GetDirectoryName (typeof (Connect).Assembly.Location)!;
		string executable = Path.Combine (directory, "PSTMessageUtility.exe");
		return !File.Exists (executable)
			? throw new FileNotFoundException ("PSTMessageUtility.exe is missing from the add-in folder. Reinstall the Outlook launcher.")
			: new (executable, arguments)
				{
				UseShellExecute = false,
				WorkingDirectory = directory
				};
		}

	[DllImport ("user32.dll")]
	private static extern IntPtr GetForegroundWindow ();

	[DllImport ("user32.dll")]
	private static extern uint GetWindowThreadProcessId (IntPtr window, out uint processId);

	[DllImport ("user32.dll")]
	[return: MarshalAs (UnmanagedType.Bool)]
	private static extern bool AllowSetForegroundWindow (uint processId);

	public void OnConnection (object application, int connectMode, object addInInst, ref Array custom)
		{
		}
	public void OnDisconnection (int removeMode, ref Array custom)
		{
		}
	public void OnAddInsUpdate (ref Array custom)
		{
		}
	public void OnStartupComplete (ref Array custom)
		{
		}
	public void OnBeginShutdown (ref Array custom)
		{
		}
	}