// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

internal sealed class SelectedMessageMover : ISelectedMessageMover
{
    private readonly Process process;
    private readonly Task<string> errors;

    public SelectedMessageMover(string helperPath, string profile, string storeId)
    {
        var start = new ProcessStartInfo(helperPath)
        {
            UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true,
            RedirectStandardOutput = true, RedirectStandardError = true,
            StandardInputEncoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false)
        };
        foreach (string arg in new[] { "selected", profile, storeId }) start.ArgumentList.Add(arg);
        process = Process.Start(start) ?? throw new InvalidOperationException("Could not start the selected-message MAPI helper.");
        errors = process.StandardError.ReadToEndAsync();
        try
        {
            if (process.StandardOutput.ReadLine() != "READY")
                throw new InvalidOperationException(process.HasExited ? errors.GetAwaiter().GetResult().Trim() : "The MAPI helper did not open the selected PST.");
        }
        catch { Dispose(); throw; }
    }

    public SelectedMoveReceipt Move(PstFolder source, PstFolder destination, IReadOnlyList<PlannedMove> moves)
    {
        var fields = new List<string> { source.Id, destination.Id, moves.Count.ToString(CultureInfo.InvariantCulture) };
        foreach (var move in moves)
        {
            AddItem(move.Message, includeFolder: false);
            AddItem(move.Keeper, includeFolder: true);
        }
        process.StandardInput.WriteLine(string.Join(' ', fields));
        process.StandardInput.Flush();

        string? phase = process.StandardOutput.ReadLine();
        if (phase?.StartsWith("REJECT ", StringComparison.Ordinal) == true)
            return new(false, new HashSet<string>(), phase[7..]);
        if (phase != "STARTED") throw new IOException("The MAPI helper did not confirm the start of the batch.");
        string[]? result = process.StandardOutput.ReadLine()?.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (result is not { Length: >= 2 } || result[0] != "RESULT" ||
            !uint.TryParse(result[1], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out uint status))
            throw new IOException("The MAPI helper did not return a verified batch result.");
        var confirmed = result.Skip(2).ToHashSet(StringComparer.OrdinalIgnoreCase);
        if (confirmed.Count != result.Length - 2 || confirmed.Any(id => !moves.Any(move => move.Message.Id.Equals(id, StringComparison.OrdinalIgnoreCase))))
            throw new IOException("The MAPI helper returned unexpected message identifiers.");
        return new(true, confirmed, status != 0 ? $"Extended MAPI returned 0x{status:X8}. Inspect both folders before retrying."
            : confirmed.Count != moves.Count ? "Some messages could not be verified in the destination. Inspect both folders before retrying." : null);

        void AddItem(ReviewedMessage item, bool includeFolder)
        {
            fields.Add(item.Id);
            if (includeFolder) fields.Add(item.FolderId);
            fields.Add(item.ModifiedUtc.ToUnixTimeSeconds().ToString(CultureInfo.InvariantCulture));
            fields.Add(item.State.Unread ? "1" : "0");
        }
    }

    public void Dispose()
    {
        try { process.StandardInput.Dispose(); }
        catch (IOException) { }
        finally
        {
            process.WaitForExit();
            process.Dispose();
        }
    }

    internal static string? GetArchitecture()
    {
        using var current = Process.GetCurrentProcess();
        var outlookProcesses = Process.GetProcessesByName("OUTLOOK");
        try
        {
            string? architecture = null;
            foreach (var outlook in outlookProcesses)
            {
                if (outlook.SessionId != current.SessionId) continue;
                if (!IsWow64Process2(outlook.SafeHandle, out ushort processMachine, out ushort nativeMachine)) return null;
                string? detected = (processMachine == 0 ? nativeMachine : processMachine) switch
                {
                    0x8664 => "x64",
                    0x014C => "x86",
                    _ => null
                };
                if (detected is null || (architecture is not null && architecture != detected)) return null;
                architecture = detected;
            }
            return architecture;
        }
        catch (EntryPointNotFoundException) { return null; }
        catch (InvalidOperationException) { return null; }
        catch (System.ComponentModel.Win32Exception) { return null; }
        finally { foreach (var outlook in outlookProcesses) outlook.Dispose(); }
    }

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWow64Process2(Microsoft.Win32.SafeHandles.SafeProcessHandle process, out ushort machine, out ushort nativeMachine);
}
