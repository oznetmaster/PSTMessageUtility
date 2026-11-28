// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Diagnostics;

using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.App;

internal static class OutlookRestart
	{
	internal static async Task<string?> CloseAsync ()
		{
		int[] ids = CurrentOutlookIds ();
		if (ids.Length == 0)
			return null;

		using Process first = Process.GetProcessById (ids[0]);
		string executable = first.MainModule?.FileName
			?? throw new InvalidOperationException ("The current Outlook executable could not be located.");
		using var deadline = new CancellationTokenSource (TimeSpan.FromSeconds (90));
		using var worker = new OutlookStaWorker ();
		try
			{
			_ = await worker.Run (() =>
			{
				OutlookSession.RequestExit ();
				return true;
			}).WaitAsync (deadline.Token).ConfigureAwait (false);

			while (CurrentOutlookIds ().Length > 0)
				await Task.Delay (250, deadline.Token).ConfigureAwait (false);
			}
		catch (OperationCanceledException)
			{
			throw new InvalidOperationException ("Outlook is still open. Save any drafts, close Outlook, and retry the update.");
			}
		catch when (CurrentOutlookIds ().Length == 0)
			{
			// Outlook can disconnect the COM proxy while it is completing a normal quit.
			}

		return executable;
		}

	private static int[] CurrentOutlookIds ()
		{
		using Process current = Process.GetCurrentProcess ();
		Process[] processes = Process.GetProcessesByName ("OUTLOOK");
		try
			{
			return [.. processes.Where (process => !process.HasExited && process.SessionId == current.SessionId).Select (process => process.Id)];
			}
		finally
			{
			foreach (Process process in processes)
				process.Dispose ();
			}
		}

	internal static string? TryStart (string executable)
		{
		try
			{
			using Process? outlook = Process.Start (new ProcessStartInfo (executable) { UseShellExecute = true });
			return outlook is null ? "Windows did not start Outlook." : null;
			}
		catch (Exception exception)
			{
			return exception.Message;
			}
		}
	}