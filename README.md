# PSTMessageUtility

**Classic Outlook for Windows only.** New Outlook lacks COM add-in support.

PSTMessageUtility finds duplicate mail, helps you choose which copies to keep, and moves selected copies to another folder in the same Outlook data file. Run the duplicate finder directly or open it from the optional **PST Utilities** tab in classic Outlook. The tab also provides commands to move, copy or empty a folder's contents.

## Install the Outlook add-in

1. Use **classic Outlook** on an x64 Windows PC. The ZIP includes the helpers for both 32-bit and 64-bit Outlook. Install the **x64 .NET 10 Desktop Runtime** and **.NET Framework 4.8 or later**. [Download the Desktop Runtime](https://dotnet.microsoft.com/en-us/download/dotnet/10.0) · [Download .NET Framework](https://dotnet.microsoft.com/en-us/download/dotnet-framework/net48)
2. Download [PSTMessageUtility-1.0.0-win-x64.zip](https://github.com/oznetmaster/PSTMessageUtility/releases/download/v1.0.0/PSTMessageUtility-1.0.0-win-x64.zip) and extract the entire ZIP to a permanent folder under your user account.
3. Close Outlook, double-click **Install.cmd** in the extracted folder, and reopen classic Outlook. The script registers the add-in for your Windows user. Administrator privileges are unnecessary.
4. Select a mail folder in an attached PST, then select **PST Utilities → Find Duplicates**. Select **Help** on the ribbon or in the utility for the full guide.

If the ribbon is missing, check **File → Options → Add-ins → COM Add-ins → Go**. See the [online user guide](https://oznetmaster.github.io/PSTMessageUtility/) for upgrade, uninstall and troubleshooting steps. [Microsoft's Outlook add-in documentation](https://support.microsoft.com/en-gb/outlook/outlook-add-in-warnings)

## Run the duplicate finder standalone

1. Extract the release ZIP and install the **x64 .NET 10 Desktop Runtime**.
2. Open classic Outlook for Windows with your PST attached.
3. Run `PSTMessageUtility.exe` from the extracted folder, select **Connect to Outlook**, and choose the PST and folder to scan. Add-in registration is optional for this workflow.

For a preview with sample data, run `.\PSTMessageUtility.exe --demo` from the extracted folder. Demo mode works with Outlook closed.

## Find duplicates and review moves

- **Scan folder** finds duplicates within the selected folder. With **Include subfolders**, it compares each folder independently.
- **Compare across PST** also finds matches in different folders. Choose **Select Inbox copies** to select Inbox copies with a verified match in another eligible folder.
- Review each group's keeper, source folder, flags, categories and last recorded action. Export an expandable **HTML report** for review or **JSON** for diagnostics.
- To clean up, choose a destination in the same PST, review the proposed paths, select copies and enable moving for this session. The utility rechecks selected copies and their keepers. With folder mirroring enabled, moves are organized into corresponding folders under the destination.

Scans are read-only. To block changes to a particular PST, add its full path to `ProtectedPstPaths` in the installed `safety.json`. The list starts empty. The [user guide](https://oznetmaster.github.io/PSTMessageUtility/#duplicates) explains matching options and the two scan scopes.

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
