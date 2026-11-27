# Validation

Run `./build.ps1` on x64 Windows with the prerequisites in the [README](README.md). The build runs core and WPF tests. WPF tests use sample data off screen and do not require Outlook. Native helpers are compiled for both Outlook bitnesses.

Validate prerequisite setup for a release ZIP in a disposable x64 Windows test environment:

1. With the x64 .NET 10 Desktop Runtime missing, run **Install.cmd** and verify that it installs the runtime before registering the add-in for the original Windows user.
2. Run **Install.cmd** again with both prerequisites present. Verify that setup goes directly to registration without downloading runtime installers or asking for administrator approval.
3. Exercise the missing .NET Framework, declined elevation, and restart-required cases with a simulated installer when needed. Check that a cancelled or incomplete runtime install defers registration and that rerunning setup after the requested restart completes it.

Validate Outlook integration on a test Windows account with classic Outlook and a disposable PST. For each Outlook bitness being verified:

1. Extract the ZIP, close Outlook, run **Install.cmd**, and reopen Outlook. Verify **Find Duplicates** opens from **PST Utilities** and **Help** opens the bundled guide.
2. Scan a test Inbox and run **Compare across PST**. Review the keeper, folder columns, report and proposed destinations. Move a verified test copy and reconcile both folders.
3. Preview and compare counts before and after moving or copying test folder contents.
4. Empty a test parent in recoverable mode, then test permanent mode on a separate disposable folder with direct items and nested subfolders. Check that each parent survives, that recoverable contents reach Deleted Items and that permanent deletion leaves Deleted Items unchanged.
5. Close Outlook and run **Uninstall.cmd**. Reopen Outlook and check that the tab is gone.

Keep local PSTs, message fixtures made from real mail, reports and operation journals out of the repository and release assets.
