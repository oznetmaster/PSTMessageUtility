# PSTMessageUtility 1.0.7

**Classic Outlook for Windows only.**

- Recognize a single top-level Inbox mail folder when Outlook reports an unavailable or ineligible default Inbox for a PST. The scan and Inbox-only move verification use the same folder.
- Keep the active `safety.json` in `%LOCALAPPDATA%\PSTMessageUtility`. Setup migrates protections and journals and removes legacy safety copies beside the previous and new program files.

The hybrid Extended MAPI reader and duplicate matching rules carry forward from v1.0.6. A read-only archive scan verified the Inbox fallback and previewed eligible copies for cleanup.

Update from **PST Utilities → Help → Check for update**, or extract the ZIP and follow the manual setup guide. [Installation instructions](https://github.com/oznetmaster/PSTMessageUtility#install-the-outlook-add-in)

The bundled help and online user guide explain duplicate scans and cleanup. [User guide](https://oznetmaster.github.io/PSTMessageUtility/)
