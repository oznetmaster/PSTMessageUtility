// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;

using Microsoft.Win32;

using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

public static class UtilityData
	{
	public static string DirectoryPath { get; } = Path.Combine (Environment.GetFolderPath (Environment.SpecialFolder.LocalApplicationData), "PSTMessageUtility");

	internal static string EnsureSafetyFile ()
		{
		string settings = Path.Combine (DirectoryPath, "safety.json");
		if (!File.Exists (settings))
			{
			using RegistryKey current = RegistryKey.OpenBaseKey (RegistryHive.CurrentUser, RegistryView.Registry64);
			using RegistryKey? key = current.OpenSubKey (@"Software\Classes\CLSID\{1B22FDA0-BD15-46FA-A438-C68D7A2AC632}\InprocServer32");
			string directory = key?.GetValue ("CodeBase") is string address &&
				Uri.TryCreate (address, UriKind.Absolute, out Uri? uri) && uri.IsFile && File.Exists (uri.LocalPath)
				? Path.GetDirectoryName (uri.LocalPath)! : DirectoryPath;
			MigrateFrom (directory);
			}

		return settings;
		}

	internal static string EnsureSafetyFile (string legacyDirectory, string dataDirectory)
		{
		string settings = Path.Combine (dataDirectory, "safety.json");
		if (File.Exists (settings))
			return settings;

		string legacy = Path.Combine (legacyDirectory, "safety.json");
		_ = SafetyConfiguration.Load (legacy);
		_ = Directory.CreateDirectory (dataDirectory);
		string pending = Path.Combine (dataDirectory, "safety-" + Guid.NewGuid ().ToString ("N") + ".tmp");
		try
			{
			if (File.Exists (legacy))
				File.Copy (legacy, pending);
			else
				File.WriteAllText (pending, """{ "ProtectedPstPaths": [] }""");
			_ = TryMoveNewFile (pending, settings);
			}
		finally
			{
			File.Delete (pending);
			}

		return settings;
		}

	public static void MigrateFrom (string legacyDirectory) => MigrateFrom (legacyDirectory, DirectoryPath);

	public static void PrepareInstall (string previous, string current) => PrepareInstall (previous, current, DirectoryPath);

	internal static void PrepareInstall (string previous, string current, string dataDirectory)
		{
		MigrateFrom (previous, dataDirectory);
		string shared = Path.Combine (dataDirectory, "safety.json");
		var configuration = SafetyConfiguration.Load (shared);
		List<string> protectedPaths = [.. configuration.ProtectedPstPaths];
		var known = new HashSet<string> (protectedPaths.Select (PstPaths.Canonical), StringComparer.OrdinalIgnoreCase);
		foreach (string directory in new[] { previous, current })
			{
			if (LegacySafetyFile (directory, dataDirectory) is not { } legacy)
				continue;
			foreach (string path in SafetyConfiguration.Load (legacy).ProtectedPstPaths)
				{
				if (known.Add (PstPaths.Canonical (path)))
					protectedPaths.Add (path);
				}
			}

		if (protectedPaths.Count == configuration.ProtectedPstPaths.Length)
			return;

		JsonObject document = JsonNode.Parse (File.ReadAllText (shared))!.AsObject ();
		document[nameof (SafetyConfiguration.ProtectedPstPaths)] = JsonSerializer.SerializeToNode (protectedPaths);
		string pending = Path.Combine (dataDirectory, "safety-" + Guid.NewGuid ().ToString ("N") + ".tmp");
		try
			{
			File.WriteAllText (pending, document.ToJsonString (new ()
				{
				WriteIndented = true
				}));
			File.Move (pending, shared, overwrite: true);
			}
		finally
			{
			File.Delete (pending);
			}
		}

	public static void RetireInstallSafetyFiles (string previous, string current) => RetireInstallSafetyFiles (previous, current, DirectoryPath);

	internal static void RetireInstallSafetyFiles (string previous, string current, string dataDirectory)
		{
		string shared = Path.Combine (dataDirectory, "safety.json");
		if (!File.Exists (shared))
			throw new InvalidOperationException ("Shared safety settings are missing.");
		var protectedPaths = new HashSet<string> (SafetyConfiguration.Load (shared).ProtectedPstPaths.Select (PstPaths.Canonical),
			StringComparer.OrdinalIgnoreCase);
		foreach (string directory in new[] { previous, current })
			{
			if (LegacySafetyFile (directory, dataDirectory) is not { } legacy)
				continue;
			if (!SafetyConfiguration.Load (legacy).ProtectedPstPaths.Select (PstPaths.Canonical).All (protectedPaths.Contains))
				throw new InvalidOperationException ("An installation safety file changed after migration.");
			File.Delete (legacy);
			}
		}

	private static string? LegacySafetyFile (string directory, string dataDirectory)
		{
		string file = Path.Combine (directory, "safety.json");
		return !File.Exists (file) || PstPaths.Equivalent (directory, dataDirectory)
			? null
			: (File.GetAttributes (file) & FileAttributes.ReparsePoint) != 0
			? throw new IOException ("An installation safety file is a link.")
			: file;
		}

	internal static void MigrateFrom (string legacyDirectory, string dataDirectory)
		{
		_ = SafetyConfiguration.Load (EnsureSafetyFile (legacyDirectory, dataDirectory));
		string legacy = Path.Combine (legacyDirectory, "work", "journals");
		if (!Directory.Exists (legacy))
			return;

		string journals = Path.Combine (dataDirectory, "journals");
		_ = Directory.CreateDirectory (journals);
		foreach (string file in Directory.EnumerateFiles (legacy))
			{
			string destination = Path.Combine (journals, Path.GetFileName (file));
			string pending = Path.Combine (journals, ".import-" + Guid.NewGuid ().ToString ("N"));
			try
				{
				File.Copy (file, pending);
				if (TryMoveNewFile (pending, destination))
					continue;
				string hash = HashFile (pending);
				if (hash == HashFile (destination))
					continue;
				destination = Path.Combine (journals, $"{Path.GetFileNameWithoutExtension (file)}-imported-{hash}{Path.GetExtension (file)}");
				if (!TryMoveNewFile (pending, destination) && hash != HashFile (destination))
					throw new IOException ($"The imported journal conflicts with {destination}.");
				}
			finally
				{
				File.Delete (pending);
				}
			}
		}

	private static bool TryMoveNewFile (string source, string destination)
		{
		try
			{
			File.Move (source, destination);
			return true;
			}
		catch (IOException) when (File.Exists (destination))
			{
			return false;
			}
		}

	private static string HashFile (string path)
		{
		using FileStream file = File.OpenRead (path);
		return Convert.ToHexString (SHA256.HashData (file));
		}
	}