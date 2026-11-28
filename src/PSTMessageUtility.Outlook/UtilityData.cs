// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Security.Cryptography;

using Microsoft.Win32;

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
				? Path.GetDirectoryName (uri.LocalPath)! : AppContext.BaseDirectory;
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