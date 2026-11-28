# PSTMessageUtility 1.0.5

**Classic Outlook for Windows only.**

- **PST Utilities → Help** now offers **Help**, **Check for update**, and **About**. About shows the installed version.
- The updater verifies the release ZIP against its published SHA-256 checksum, closes Outlook to install the update, and reopens Outlook afterward. It can remove the previous release’s unchanged program files when a package inventory is available. Clear the cleanup checkbox to keep those files.
- Safety settings and operation journals now live in `%LOCALAPPDATA%\PSTMessageUtility`. Setup imports data from the previously registered version and preserves settings already in the shared folder.
- **Select Inbox copies** can use a single top-level mail folder named **Inbox** in archives where Outlook supplies no designated Inbox.

Open the online usage and troubleshooting guide from the ribbon. [User guide](https://oznetmaster.github.io/PSTMessageUtility/)

To install or upgrade manually, extract the ZIP and follow the README. [Installation instructions](https://github.com/oznetmaster/PSTMessageUtility#install-the-outlook-add-in)
