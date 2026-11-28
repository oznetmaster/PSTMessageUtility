// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Diagnostics;
using System.IO;

namespace PSTMessageUtility.App;

internal static class HelpGuide
	{
	internal const string UPDATE_ARGUMENT = "--check-for-update";
	internal const string ABOUT_ARGUMENT = "--about";

	internal static void Open (string? directory = null)
		{
		string path = Path.Combine (directory ?? AppContext.BaseDirectory, "Help.html");
		if (!File.Exists (path))
			throw new FileNotFoundException ("Help.html is missing. Extract the complete PSTMessageUtility package.");

		using var process = Process.Start (new ProcessStartInfo (path) { UseShellExecute = true });
		}
	}