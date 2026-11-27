// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Diagnostics;
using System.Globalization;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

public sealed record FolderContentsPreview(PstStore Store, PstFolder Source, PstFolder Destination,
    int SourceCount, int DestinationCount);

public sealed record FolderContentsResult(int SourceCount, int DestinationCount, string ManifestPath)
{
    public bool Matches(FolderContentsPreview preview, bool copy) => SourceCount == (copy ? preview.SourceCount : 0) &&
        (long)DestinationCount == (long)preview.DestinationCount + preview.SourceCount;
}

internal static class FolderContentsMove
{
    internal static string HelperPath(string architecture)
    {
        if (architecture is not ("x64" or "x86")) throw new ArgumentException("Unsupported Outlook architecture.");
        return Path.Combine(AppContext.BaseDirectory, $"PSTMessageUtility.Mapi.{architecture}.exe");
    }

    internal static void Validate(PstStore store, PstFolder source, PstFolder destination)
    {
        if (source.StoreId != store.StoreId || destination.StoreId != store.StoreId ||
            !source.CanContainMail || !destination.CanContainMail)
            throw new InvalidOperationException("Choose two mail folders in the same PST.");
        if (source.Id.Equals(destination.Id, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("Choose a different destination folder.");
    }

    internal static (int Source, int Destination) Run(string architecture, string profile, PstStore store,
        PstFolder source, PstFolder destination, FolderContentsPreview? preview = null, string? manifest = null, bool copy = false)
    {
        string file = HelperPath(architecture);
        if (!File.Exists(file)) throw new InvalidOperationException("The native MAPI helper is missing. Reinstall PSTMessageUtility.");
        var start = new ProcessStartInfo(file) { UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardOutput = true, RedirectStandardError = true };
        string operation = preview is null ? "preview" : copy ? "copy" : "move";
        foreach (string argument in new[] { operation, profile, store.StoreId, source.Id, destination.Id })
            start.ArgumentList.Add(argument);
        if (preview is not null)
        {
            start.ArgumentList.Add(preview.SourceCount.ToString(CultureInfo.InvariantCulture));
            start.ArgumentList.Add(preview.DestinationCount.ToString(CultureInfo.InvariantCulture));
            start.ArgumentList.Add(manifest ?? throw new ArgumentNullException(nameof(manifest)));
        }
        using var process = Process.Start(start) ?? throw new InvalidOperationException("Could not start the MAPI helper.");
        var output = process.StandardOutput.ReadToEndAsync();
        var errors = process.StandardError.ReadToEndAsync();
        process.WaitForExit();
        string counts = output.GetAwaiter().GetResult().Trim();
        string error = errors.GetAwaiter().GetResult().Trim();
        if (process.ExitCode != 0)
            throw new InvalidOperationException(string.IsNullOrWhiteSpace(error) ? $"MAPI helper failed ({process.ExitCode})." : error);
        var fields = counts.Split(' ');
        if (fields.Length != 2 || !int.TryParse(fields[0], NumberStyles.None, CultureInfo.InvariantCulture, out int from) ||
            !int.TryParse(fields[1], NumberStyles.None, CultureInfo.InvariantCulture, out int to))
            throw new InvalidOperationException("The MAPI helper returned invalid folder counts.");
        return (from, to);
    }
}
