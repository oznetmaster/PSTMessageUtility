# PSTMessageUtility

**Classic Outlook for Windows only.** New Outlook lacks COM add-in support.

PSTMessageUtility finds duplicate mail, helps you choose which copies to keep, and moves selected copies to another folder in the same Outlook data file. Run the duplicate finder directly or open it from the optional **PST Utilities** tab in classic Outlook. The tab also provides commands to move, copy or empty a folder's contents.

## Install the Outlook add-in

1. Use **classic Outlook** on an x64 Windows PC. The ZIP includes the helpers for both 32-bit and 64-bit Outlook.
2. Download the Windows ZIP from [GitHub Releases](https://github.com/oznetmaster/PSTMessageUtility/releases/latest) and extract it to a permanent folder under your user account.
3. Close Outlook and double-click **Install.cmd**. Setup checks for the **x64 .NET 10 Desktop Runtime** and **.NET Framework 4.8 or later**. It downloads any missing prerequisite from Microsoft and may ask for administrator approval. If prompted to restart Windows, restart and run **Install.cmd** again. Reopen Outlook after setup registers the add-in.
4. Select a mail folder in an attached PST, then select **PST Utilities → Find Duplicates**. Open **PST Utilities → Help → Help**, or select **Help** in the utility.

If the ribbon is missing, check **File → Options → Add-ins → COM Add-ins → Go**. See the [online user guide](https://oznetmaster.github.io/PSTMessageUtility/) for using the utility and troubleshooting. [Microsoft's Outlook add-in documentation](https://support.microsoft.com/en-gb/outlook/outlook-add-in-warnings)

For manual or offline setup, obtain the required runtimes from Microsoft first. [x64 .NET 10 Desktop Runtime](https://dotnet.microsoft.com/en-us/download/dotnet/10.0) · [.NET Framework 4.8](https://dotnet.microsoft.com/en-us/download/dotnet-framework/net48)

If PowerShell blocks an installer from a trusted GitHub release because Windows marked the ZIP as downloaded, use **Properties → Unblock** on the ZIP, then extract it again. Managed computers may restrict scripts or add-ins. If the extracted folder moved, run **Install.cmd** from its new location.

## Upgrade or uninstall

- To upgrade, close Outlook and PSTMessageUtility, then extract the new ZIP into a new permanent folder. Run the new **Install.cmd** and open Outlook again. Setup copies existing safety settings and journals from the previously registered installation into `%LOCALAPPDATA%\PSTMessageUtility`. Subsequent versions use that shared folder. The main utility window shows the running version in its title bar.
- From the ribbon, use **Help → Check for update** to check GitHub and install an available release. Save any drafts first so Outlook can close and reopen during the update. When the previous release has a package inventory, cleanup is selected by default and removes its unchanged program files after the updater closes. Clear the checkbox to keep those files.
- To uninstall, close Outlook and PSTMessageUtility and run **Uninstall.cmd** from the registered folder. The script removes the current user's add-in registration. You can then archive or remove the extracted program folder. User data is stored in the shared folder.

## Run the duplicate finder standalone

1. Extract the release ZIP. If you need the runtime, install Microsoft’s [x64 .NET 10 Desktop Runtime](https://dotnet.microsoft.com/en-us/download/dotnet/10.0).
2. Open classic Outlook for Windows with your PST attached.
3. Run `PSTMessageUtility.exe` from the extracted folder, select **Connect to Outlook**, and choose the PST and folder to scan. Add-in registration is optional for this workflow.

For a preview with sample data, run `.\PSTMessageUtility.exe --demo` from the extracted folder. Demo mode works with Outlook closed.

## Find duplicates and review moves

- **Scan folder** finds duplicates within the selected folder. With **Include subfolders**, it compares each folder independently.
- **Compare across PST** also finds matches in different folders. Choose **Select Inbox copies** to select Inbox copies with a verified match in another eligible folder.
- Review each group's keeper, source folder, flags, categories and last recorded action. Export an expandable **HTML report** for review or **JSON** for diagnostics.
- To clean up, choose a destination in the same PST, review the proposed paths, select copies and enable moving for this session. The utility rechecks selected copies and their keepers. With folder mirroring enabled, each moved copy follows its source path beneath the destination. For example, an Inbox copy moved to Detected Items goes into `Detected Items\Inbox`.

- The progress bar counts candidates across included folders, then advances as each candidate is checked.
- After moving duplicates, select another batch from the remaining results.
- For one-step cleanup, choose a destination, enable moving for the session, and select **Move suggested copies after scanning**. The default **Full recheck** rereads each pair before moving. Optional **Fast recheck** checks both messages' folder locations and can miss edits made in place after the scan.
- **Undo from journal** is available when moving is enabled and a confirmed move for the selected PST can still be restored, including from an earlier session. Use it to preview confirmed moves and restore selected messages to their original folders. Filter by original or destination folder to restore a set of messages.

Ordinary scans are read-only. The utility uses Extended MAPI to speed up recipient and ordinary attachment checks when available. Outlook supplies message bodies and status and handles messages that require the original reader. To block changes to a particular PST, add its full path to `ProtectedPstPaths` in the shared `%LOCALAPPDATA%\PSTMessageUtility\safety.json`. Setup migrates and removes copies beside older program files. A new settings file starts with an empty list. The [user guide](https://oznetmaster.github.io/PSTMessageUtility/#duplicates) explains matching options and the two scan scopes.

## Folder commands

- **Move Folder Contents** and **Copy Folder Contents** preview and transfer direct items to another folder in the same PST. Both folders and their subfolders stay in place.
- **Empty Folder Contents** previews the selected folder's items and subfolders and moves them to a recovery folder in Deleted Items. Hold **Shift** when invoking the command or clicking its preview action to request permanent deletion. Review the permanent-delete confirmation before proceeding. The selected parent folder stays in place.

Reports and operation journals are local and may contain private message metadata. See [reports and journals](https://oznetmaster.github.io/PSTMessageUtility/#reports) before sharing a report or retrying an interrupted transfer.

## Build from source

Use x64 Windows, the .NET SDK selected by `global.json`, the .NET Framework 4.8 Developer Pack or targeting pack, Visual Studio C++ x86/x64 build tools, and a Windows SDK. Visual Studio and the .NET SDK are available from Microsoft. [Download the .NET SDK](https://dotnet.microsoft.com/en-us/download/dotnet/10.0)

Run in x64 PowerShell from the repository root.

    .\build.ps1
    .\scripts\Build-Release.ps1

The build restores locked dependencies, builds the solution, runs the offline and offscreen tests, and builds both native helpers. It downloads pinned Microsoft MAPI headers unless you supply `-MapiHeadersPath` with a local copy. The release script creates the Windows ZIP and its SHA-256 checksum under `artifacts/release`.

See [validation instructions](VALIDATION.md), the [changelog](CHANGELOG.md), and [release notes](RELEASE-NOTES.md).

## License

Copyright (c) 2026 Neil Colvin. [MIT licensed](LICENSE). See [third-party notices](THIRD-PARTY-NOTICES.txt) for dependencies and their separate licenses.
