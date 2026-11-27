// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Text.Json;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

public sealed record SafetyConfiguration(string[] ProtectedPstPaths)
{
    public static SafetyConfiguration Load(string? file = null)
    {
        file ??= Path.Combine(AppContext.BaseDirectory, "safety.json");
        if (!File.Exists(file)) return new([]);
        var result = JsonSerializer.Deserialize<SafetyConfiguration>(File.ReadAllText(file))
            ?? throw new InvalidOperationException("Safety configuration is invalid; no changes are permitted.");
        if (result.ProtectedPstPaths is null) throw new InvalidOperationException("ProtectedPstPaths must be specified.");
        foreach (string path in result.ProtectedPstPaths) _ = Path.GetFullPath(path);
        return result;
    }
    public WritePolicy Policy(bool enableMoves = false) => new(enableMoves, ProtectedPstPaths);
}
