// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

namespace PSTMessageUtility.Core;

public static class FolderRouting
{
    public static bool ContainsFolder(PstFolder root, string folderId, string folderPath) =>
        root.Id.Equals(folderId, StringComparison.OrdinalIgnoreCase) || IsAtOrBelow(folderPath, root.Path);

    public static bool IsAtOrBelow(string path, string ancestor)
    {
        char separator = ancestor.Contains('\\') ? '\\' : '/';
        return path.Equals(ancestor, StringComparison.OrdinalIgnoreCase) ||
            path.StartsWith(ancestor + separator, StringComparison.OrdinalIgnoreCase);
    }

    public static string[] RelativeSegments(string outlookFolderPath)
    {
        char separator=outlookFolderPath.Contains('\\') ? '\\' : '/';
        var parts=outlookFolderPath.Split(separator,StringSplitOptions.RemoveEmptyEntries);
        if(parts.Length==0)throw new ArgumentException("Source folder path is empty.");
        var relative=parts.Skip(1).ToArray(); // The first component is the PST root's display name.
        Validate(relative);return relative;
    }
    public static void Validate(IEnumerable<string> segments)
    {
        if(segments.Any(s=>string.IsNullOrWhiteSpace(s) || s is "." or ".." || s.Contains('\\')))
            throw new InvalidOperationException("A destination path contains an invalid folder component.");
    }
    public static string Preview(PstFolder destination,IReadOnlyList<string> segments)
        => destination.Path+(segments.Count==0 ? "" : "\\"+string.Join("\\",segments));
}
