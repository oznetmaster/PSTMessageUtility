# PSTMessageUtility 1.0.2

**Classic Outlook for Windows only.** New Outlook lacks COM add-in support.

PSTMessageUtility now uses software rendering for its windows. This fixes the blank window reproduced when opening **Find Duplicates** from classic Outlook over RemotePC. The rendering setting applies to the utility itself.

The scan progress bar now advances as the utility reads message metadata and checks duplicate candidates.

Extract the Windows ZIP to a permanent folder, close Outlook, and run **Install.cmd**. Setup installs missing Microsoft runtimes when needed. For upgrades, copy your existing `safety.json` into the new folder before running setup if you configured protected PST paths. The [online user guide](https://oznetmaster.github.io/PSTMessageUtility/) covers installation, upgrading and troubleshooting.
