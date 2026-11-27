// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Text.Json;
using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.Cli;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            if (args.Length == 0 || args[0] is "--help" or "help")
            {
                Console.WriteLine("PSTMessageUtility — read-only command-line diagnostics\n\nstores\nscan --pst <exact-path> --folder <Inbox-or-folder-path> [--recursive] [--destination <folder-path>] [--headers] [--sender-name] [--ignore-formatting] [--report <file.json>]\nreport --input <saved-scan.json> --output <report.html>\nintegration-test --root <new-test-data-directory> --fixture-dir <hashed-synthetic-MSG-directory> --report <file.json>\n\nThe report command works offline without Outlook. No command moves messages in an existing user PST. integration-test uses a newly created PST and a manifest of the 19 known synthetic MSG fixtures. It never uses Save, Copy, CreateItem or Items.Add.");
                return 0;
            }
            string? Value(string key) { int i = Array.IndexOf(args, key); if (i < 0) return null; if (i + 1 >= args.Length || args[i + 1].StartsWith("--")) throw new ArgumentException($"Missing value for {key}."); return args[i + 1]; }
            bool Has(string key) => args.Contains(key, StringComparer.Ordinal);
            if (args[0] == "report")
            {
                string input = Value("--input") ?? throw new ArgumentException("--input is required.");
                string output = Path.GetFullPath(Value("--output") ?? throw new ArgumentException("--output is required."));
                if (PstPaths.Equivalent(input, output)) throw new ArgumentException("Choose a different output path to preserve the saved scan.");
                using var document = JsonDocument.Parse(File.ReadAllText(input));
                var root = document.RootElement;
                var savedScan = (root.TryGetProperty("Scan", out var nested) ? nested : root).Deserialize<ScanResult>()
                    ?? throw new ArgumentException("The input does not contain a scan result.");
                Directory.CreateDirectory(Path.GetDirectoryName(output)!);
                File.WriteAllText(output, HtmlScanReport.Render(savedScan));
                Console.WriteLine("HTML report saved: " + output); return 0;
            }
            string scratch = Path.Combine(AppContext.BaseDirectory, "work", "scratch");
            if (args[0] == "integration-test")
            {
                string root = Value("--root") ?? throw new ArgumentException("--root is required.");
                string seed = Value("--fixture-dir") ?? throw new ArgumentException("--fixture-dir must identify the hashed synthetic MSG exports and manifest. No Save, Copy or message-creation calls are used.");
                var evidence = DisposablePstExercise.Run(root,seed);
                WriteReport(Value("--report"), evidence);
                Console.WriteLine("Disposable-PST integration exercise passed. Evidence: " + (Value("--report") ?? "not requested")); return 0;
            }
            using var outlook = new OutlookSession(SafetyConfiguration.Load().Policy(), scratch);
            if (args[0] == "stores") { Console.WriteLine(JsonSerializer.Serialize(outlook.GetPstStores(), JsonOptions)); return 0; }
            if (args[0] != "scan") throw new ArgumentException("Unknown command. Use --help.");
            string path = Path.GetFullPath(Value("--pst") ?? throw new ArgumentException("--pst is required."));
            var store = outlook.GetPstStores().SingleOrDefault(s => PstPaths.Equivalent(s.FilePath, path))
                ?? throw new InvalidOperationException("The exact PST must already be attached in classic Outlook.");
            var folders = outlook.GetFolders(store.StoreId);
            var source = FindFolder(folders, Value("--folder") ?? "Inbox");
            var destination = Value("--destination") is { } destName ? FindFolder(folders, destName) : null;
            var sourceIds = new HashSet<string> { source.Id };
            if (Has("--recursive")) AddDescendants(folders, sourceIds);
            if (destination is not null)
            {
                var excluded = new HashSet<string> { destination.Id }; AddDescendants(folders, excluded); sourceIds.ExceptWith(excluded);
            }
            if (sourceIds.Count == 0) throw new InvalidOperationException("The chosen source is inside the destination; nothing can be scanned.");
            var selected = folders.Where(f => sourceIds.Contains(f.Id)).ToArray();
            var before = selected.Select(f => new { f.Id, f.Path, Counts = outlook.GetCounts(f) }).Select(c => new { c.Id, c.Path, c.Counts.Items, c.Counts.Unread }).ToArray();
            var options = new MatchOptions(!Has("--ignore-recipients"), !Has("--ignore-attachments"), !Has("--ignore-sent-time"), Has("--sender-name"), Has("--headers"), !Has("--ignore-formatting"));
            using var cancel = new CancellationTokenSource();
            Console.CancelKeyPress += (_, e) => { e.Cancel = true; cancel.Cancel(); };
            var progress = new ConsoleProgress();
            var result = new DuplicateScanner(outlook).Scan(new(store, selected, destination?.Id, options), progress, cancel.Token);
            var after = selected.Select(f => new { f.Id, f.Path, Counts = outlook.GetCounts(f) }).Select(c => new { c.Id, c.Path, c.Counts.Items, c.Counts.Unread }).ToArray();
            var report = new { ReadOnly = true, Scan = result, Before = before, After = after };
            WriteReport(Value("--report"), report);
            Console.WriteLine($"{result.MetadataItems:N0} items; {result.CandidateItems} candidates; {result.VerifiedItems} verified; {result.Groups.Count} matching groups; {result.ExtraCopies} extra copies; {result.Issues.Count} issues; {result.Seconds:F3}s; read-only.");
            foreach (var issue in result.Issues) Console.WriteLine($"Issue: {issue.Reason}");
            return result.Cancelled ? 2 : 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(args.FirstOrDefault() == "integration-test" ? ex.ToString() : $"{ex.GetType().Name}: {ex.Message}"); return 1; }
    }
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };
    private static void WriteReport(string? path, object report)
    {
        if (path is null) return;
        path = Path.GetFullPath(path); Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, JsonSerializer.Serialize(report, JsonOptions));
    }
    private static PstFolder FindFolder(IReadOnlyList<PstFolder> folders, string requested)
    {
        var root = folders.Single(f => f.ParentId is null);
        var matches = folders.Where(f => f.Path.Equals(requested, StringComparison.OrdinalIgnoreCase) ||
            f.Path.Equals(root.Path + "\\" + requested.Trim('\\'), StringComparison.OrdinalIgnoreCase)).ToArray();
        return matches.Length == 1 ? matches[0] : throw new ArgumentException($"Folder '{requested}' did not match one exact folder path.");
    }
    private static void AddDescendants(IReadOnlyList<PstFolder> folders, HashSet<string> ids)
    {
        bool changed;
        do { changed = false; foreach (var f in folders) if (f.ParentId is not null && ids.Contains(f.ParentId)) changed |= ids.Add(f.Id); } while (changed);
    }
    private sealed class ConsoleProgress : IProgress<ScanProgress>
    {
        private DateTime next = DateTime.MinValue;
        public void Report(ScanProgress value)
        {
            if (DateTime.UtcNow < next) return;
            Console.WriteLine($"{value.Phase}: {value.MetadataItems:N0} metadata items, {value.VerifiedItems}/{value.CandidateItems} verified candidates"); next = DateTime.UtcNow.AddSeconds(2);
        }
    }
}
