// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Net.Http;
using System.Reflection;
using System.Security.Cryptography;
using System.Text.Json;

using Microsoft.Win32;

using PSTMessageUtility.Core;

namespace PSTMessageUtility.App;

internal sealed record UpdateRelease (Version Version)
	{
	internal string ArchiveName => $"PSTMessageUtility-{Version}-win-x64.zip";
	internal string DownloadUrl (string suffix = "") =>
		$"https://github.com/oznetmaster/PSTMessageUtility/releases/download/v{Version}/{ArchiveName}{suffix}";
	}

internal sealed record UpdateInstallResult (bool Completed, string Message);

internal static class ReleaseUpdate
	{
	internal const string INVENTORY_NAME = "PackageFiles.sha256";
	private const string CLEANUP_SCRIPT = "Remove-PreviousVersion.ps1";
	private const string LATEST_RELEASE_URL = "https://api.github.com/repos/oznetmaster/PSTMessageUtility/releases/latest";
	private static readonly HttpClient _http = new () { Timeout = TimeSpan.FromSeconds (30) };

	static ReleaseUpdate () => _http.DefaultRequestHeaders.UserAgent.ParseAdd ("PSTMessageUtility");

	internal static async Task<UpdateRelease> CheckAsync (CancellationToken token) =>
		ParseRelease (await _http.GetStringAsync (LATEST_RELEASE_URL, token).ConfigureAwait (false));

	internal static UpdateRelease ParseRelease (string json)
		{
		using JsonDocument response = JsonDocument.Parse (json);
		return !response.RootElement.TryGetProperty ("tag_name", out JsonElement value) ||
			value.ValueKind != JsonValueKind.String || value.GetString () is not { Length: > 1 } tag ||
			tag[0] != 'v' || !Version.TryParse (tag[1..], out Version? version) ||
			version.Build < 0 || version.Revision != -1 || tag != $"v{version}"
			? throw new InvalidDataException ("GitHub did not return a supported release version.")
			: (UpdateRelease)new (version);
		}

	internal static async Task<UpdateInstallResult> InstallAsync (UpdateRelease release, bool removePrevious, IProgress<string> progress)
		{
		string previous = AppContext.BaseDirectory;
		string root = Path.Combine (Environment.GetFolderPath (Environment.SpecialFolder.LocalApplicationData), "Programs", "PSTMessageUtility");
		_ = Directory.CreateDirectory (root);
		using var installLock = new FileStream (Path.Combine (root, "update.lock"), FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
		string work = Path.Combine (root, ".update-" + Guid.NewGuid ().ToString ("N"));
		_ = Directory.CreateDirectory (work);
		try
			{
			progress.Report ("Downloading and verifying the update…");
			string archive = Path.Combine (work, release.ArchiveName);
			string checksum = await _http.GetStringAsync (release.DownloadUrl (".sha256")).ConfigureAwait (false);
			using (var deadline = new CancellationTokenSource (TimeSpan.FromMinutes (2)))
			using (Stream response = await _http.GetStreamAsync (release.DownloadUrl (), deadline.Token).ConfigureAwait (false))
			using (FileStream output = File.Create (archive))
				await response.CopyToAsync (output, deadline.Token).ConfigureAwait (false);

			using (FileStream input = File.OpenRead (archive))
				VerifyChecksum (input, checksum, release.ArchiveName);

			string staging = Path.Combine (work, "package");
			string destination = Path.Combine (root, release.Version.ToString ());
			ZipFile.ExtractToDirectory (archive, staging);
			VerifyPackage (staging, release);
			File.Delete (Path.Combine (staging, "safety.json"));
			PrepareDestination (staging, destination);

			bool restorePrevious = IsRegistered (previous);
			progress.Report ("Closing Outlook. Respond to any save prompts in Outlook.");
			string? outlook = await OutlookRestart.CloseAsync ().ConfigureAwait (false);
			try
				{
				progress.Report ($"Installing version {release.Version}…");
				using Process installer = StartSetup (destination, "Install.ps1");
				Task<string> errors = installer.StandardError.ReadToEndAsync ();
				await installer.WaitForExitAsync ().ConfigureAwait (false);
				string error = (await errors.ConfigureAwait (false)).Trim ();
				if (installer.ExitCode == 3010)
					return new (false, "A Microsoft runtime needs a Windows restart. Restart Windows, then run the update again.");
				if (installer.ExitCode != 0)
					throw new InvalidOperationException (error.Length > 0 ? error : $"Setup exited with code {installer.ExitCode}.");
				if (!IsRegistered (destination))
					throw new InvalidOperationException ("Setup finished, but Outlook’s add-in registration does not point to the new version.");
				}
			catch (Exception failure)
				{
				string? recoveryError = restorePrevious ? await TryRestoreRegistrationAsync (previous).ConfigureAwait (false) : null;
				string? openError = outlook is null ? null : OutlookRestart.TryStart (outlook);
				if (openError is not null)
					recoveryError += $" Reopen Outlook manually. {openError}";
				if (recoveryError is not null)
					throw new InvalidOperationException (failure.Message + recoveryError, failure);
				throw;
				}

			string? restartError = outlook is null ? null : OutlookRestart.TryStart (outlook);
			string message = $"Version {release.Version} is installed.";
			if (restartError is not null)
				message += $" Reopen Outlook manually. {restartError}";
			else if (outlook is null)
				message += " Open Outlook to use the new version.";
			if (removePrevious)
				message += QueueCleanup (previous, destination);
			return new (true, message);
			}
		finally
			{
			try
				{
				Directory.Delete (work, recursive: true);
				}
			catch (IOException) { }
			catch (UnauthorizedAccessException) { }
			}
		}

	internal static void VerifyChecksum (Stream archive, string checksum, string archiveName)
		{
		string[] parts = checksum.Split ((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
		if (parts.Length != 2 || parts[0].Length != 64 || parts[1] != archiveName ||
			!Convert.ToHexString (SHA256.HashData (archive)).Equals (parts[0], StringComparison.OrdinalIgnoreCase))
			{
			throw new InvalidDataException ("The update ZIP did not match its published SHA-256 checksum.");
			}
		}

	private static void VerifyPackage (string staging, UpdateRelease release)
		{
		string[] required = ["Install.ps1", "Install.cmd", "Set-OutlookLauncher.ps1", "PSTMessageUtility.exe",
			"PSTMessageUtility.dll", "PSTMessageUtility.OutlookLauncher.dll", "PSTMessageUtility.runtimeconfig.json",
			"PSTMessageUtility.Mapi.x64.exe", "PSTMessageUtility.Mapi.x86.exe", "Help.html"];
		if (required.Any (file => !File.Exists (Path.Combine (staging, file))))
			throw new InvalidDataException ("The update ZIP is missing required application files.");
		foreach (string file in new[] { "PSTMessageUtility.dll", "PSTMessageUtility.OutlookLauncher.dll" })
			{
			if (AssemblyName.GetAssemblyName (Path.Combine (staging, file)).Version?.ToString (3) != release.Version.ToString ())
				throw new InvalidDataException ("The application files do not match the release version.");
			}
		}

	internal static void PrepareDestination (string staging, string destination)
		{
		const string safetyFile = "safety.json";
		if (!Directory.Exists (destination))
			{

			Directory.Move (staging, destination);
			return;
			}

		// Reuse a verified copy after an interrupted setup without overwriting its settings.
		foreach (string file in Directory.EnumerateFiles (staging, "*", SearchOption.AllDirectories))
			{
			string relative = Path.GetRelativePath (staging, file);
			string installed = Path.Combine (destination, relative);
			if (relative.Equals (safetyFile, StringComparison.OrdinalIgnoreCase))
				continue;
			if (!File.Exists (installed) || !FilesMatch (file, installed))
				throw new IOException ($"The update folder already contains different files. Review {destination} before retrying.");
			}
		}

	private static bool FilesMatch (string first, string second)
		{
		using FileStream left = File.OpenRead (first);
		using FileStream right = File.OpenRead (second);
		return left.Length == right.Length && SHA256.HashData (left).SequenceEqual (SHA256.HashData (right));
		}

	private static bool IsRegistered (string directory)
		{
		const string registration = @"Software\Classes\CLSID\{1B22FDA0-BD15-46FA-A438-C68D7A2AC632}\InprocServer32";
		string expected = Path.Combine (directory, "PSTMessageUtility.OutlookLauncher.dll");
		foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
			{
			using RegistryKey current = RegistryKey.OpenBaseKey (RegistryHive.CurrentUser, view);
			using RegistryKey? key = current.OpenSubKey (registration);
			if (key?.GetValue ("CodeBase") is not string address || !Uri.TryCreate (address, UriKind.Absolute, out Uri? uri) ||
				!uri.IsFile || !PstPaths.Equivalent (uri.LocalPath, expected))
				{
				return false;
				}
			}

		return true;
		}

	private static async Task<string?> TryRestoreRegistrationAsync (string previous)
		{
		try
			{
			if (IsRegistered (previous))
				return null;
			using Process restore = StartSetup (previous, "Set-OutlookLauncher.ps1");
			await restore.WaitForExitAsync ().ConfigureAwait (false);
			return restore.ExitCode == 0 && IsRegistered (previous)
				? null : " Run Install.cmd from the previous version to restore its Outlook registration.";
			}
		catch (Exception exception)
			{
			return $" Outlook registration could not be restored. {exception.Message}";
			}
		}

	private static Process StartSetup (string directory, string script, params string[] arguments)
		{
		string powerShell = Path.Combine (Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe");
		var start = new ProcessStartInfo (powerShell)
			{
			WorkingDirectory = directory,
			CreateNoWindow = true,
			UseShellExecute = false,
			RedirectStandardError = script == "Install.ps1"
			};
		foreach (string argument in new[] { "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned", "-File", Path.Combine (directory, script) })
			start.ArgumentList.Add (argument);
		foreach (string argument in arguments)
			start.ArgumentList.Add (argument);
		return Process.Start (start) ?? throw new InvalidOperationException ("Windows PowerShell did not start.");
		}

	private static string QueueCleanup (string previous, string destination)
		{
		try
			{
			if (!File.Exists (Path.Combine (destination, CLEANUP_SCRIPT)))
				return " The release has no previous-version cleanup helper.";
			// The new copy of the helper remains available while the old app exits.
			using Process cleanup = StartSetup (destination, CLEANUP_SCRIPT, "-PreviousDirectory", Path.TrimEndingDirectorySeparator (previous),
				"-UpdaterProcessId", Environment.ProcessId.ToString (System.Globalization.CultureInfo.InvariantCulture));
			return " Previous-version cleanup will run after you close this window.";
			}
		catch (Exception exception)
			{
			return $" Previous program files could not be queued for removal. {exception.Message}";
			}
		}
	}