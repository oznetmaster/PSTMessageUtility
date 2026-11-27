# PSTMessageUtility 1.0.1

**Classic Outlook for Windows only.** New Outlook lacks COM add-in support.

**Install.cmd** now checks for the x64 .NET 10 Desktop Runtime and .NET Framework 4.8 or later. If either is missing, setup downloads and verifies the Microsoft installer, installs the prerequisite, and proceeds with per-user add-in registration. Runtime installation may prompt for administrator approval. If setup asks for a Windows restart, restart and run **Install.cmd** again.

Extract the Windows ZIP to a permanent folder, close Outlook, and run **Install.cmd**. For upgrades, keep your existing safety.json if you configured protected PST paths. The [online user guide](https://oznetmaster.github.io/PSTMessageUtility/) covers installation, upgrading and troubleshooting.
