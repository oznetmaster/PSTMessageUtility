# Changelog

## 1.0.11

- Close the Extended MAPI helper's private session cleanly after move verification to avoid Outlook's data-file shutdown warning.
- Register the Outlook launcher correctly when the installation path contains spaces.
- Preserve the source folder path when moving Inbox duplicates after a PST-wide comparison. An Inbox copy moved to Detected Items goes into `Detected Items\Inbox` when hierarchy preservation is enabled.
- Keep remaining eligible duplicates available after manual moves and **Scan and Move**, including batches. You can select the next batch from the same results.

## 1.0.10

- Include an otherwise matching copy in **Select suggested copies** and **Scan and Move** when the keeper preserves a recorded forward.
- Enable **Undo from journal** only when moving is enabled and the selected PST has a confirmed move that can still be restored. The check includes journals from earlier sessions.

## 1.0.9

- Count duplicate candidates across all included folders before checking them. The checking phase advances by candidates checked.
- Add opt-in **Scan and Move** for suggested copies. The scan serves as the initial content verification, and each batch is rechecked before moving.
- Use the hybrid Extended MAPI reader for full move verification when available. An optional **Fast recheck** verifies only the expected folder locations of the selected copy and its keeper. Full verification is the default.
- Restore confirmed duplicate moves through **Undo from journal**, with selection by message or folder.

## 1.0.8

- After comparing across a PST, prompt for a move destination before displaying the eligible Inbox copy count. The count updates when you select a destination without rerunning the scan.

## 1.0.7

- Recognize the visible top-level Inbox when Outlook returns a default Inbox ID that is absent or ineligible in the selected PST. Use the same Inbox for scanning and move verification.
- Keep safety settings in the shared user-data folder and retire version-folder copies after migrating their protections.

## 1.0.6

- Speed up duplicate scans with a single Extended MAPI reader for recipients and ordinary attachments. Outlook supplies the message bodies, status, and candidate metadata. The existing reader handles unsupported items or an unavailable helper.
- Preserve the matching rules, keeper suggestions, and verification before moving copies.

## 1.0.5

- Support selecting Inbox copies in archives with a single top-level Inbox mail folder when Outlook supplies no default Inbox.
- Add **Help**, **Check for update**, and **About** to the Outlook ribbon Help menu.
- Verify and install GitHub release packages, close and reopen Outlook, and offer to remove the previous release’s unchanged program files.
- Store safety settings and journals in a shared per-user folder and migrate data from the previously registered installation.

## 1.0.3

- Show the running version in the main window's title bar.
- Keep installation, upgrade, and removal instructions in the README. The Help button opens the usage and troubleshooting guide.

## 1.0.2

- Use software rendering for the utility windows to prevent blank windows on affected Windows graphics configurations, including the RemotePC setup where the problem was reproduced.
- Show scan progress as metadata batches are read and duplicate candidates are checked.
- Adopt the shared C# .editorconfig and format the solution to match it.

## 1.0.1

- Install.cmd checks for the required Microsoft runtimes and installs missing prerequisites before registering the Outlook add-in.

## 1.0.0

- Added a current-user Outlook installation and removal flow, packaged offline help, and a guide ready to serve via GitHub Pages.
- Added bulk move and copy for direct contents of folders in the same PST, with counts, previews and operation records.
- Added recoverable and Shift-triggered permanent emptying of a folder's items and subfolders, while retaining the selected folder.
- Added Extended MAPI batching for verified duplicate moves and progress reporting.
- Improved mail folder filtering, source-folder visibility, destination previews and folder hierarchy handling for Inbox cleanup.
- Fixed permanent subfolder deletion on the Outlook PST provider.
- Made per-PST write protection opt-in by full path. Duplicate scans start read-only.

## 0.1.x (local builds)

- Added duplicate matching and review, read-only scanning, same-PST moves and keeper selection.
- Added expandable HTML reports, recursive folder scans and comparisons across a PST.
- Added the **PST Utilities** ribbon and a workflow for moving Inbox copies with verified matches in other folders.
