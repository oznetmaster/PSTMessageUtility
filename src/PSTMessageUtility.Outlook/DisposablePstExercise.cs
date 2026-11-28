// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Security.Cryptography;
using System.Text.Json;

using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

/// <summary>Opt-in move test using only hashed MSG exports of the recovered synthetic test messages.</summary>
public static class DisposablePstExercise
	{
	private static readonly HashSet<string> _fixtureSubjects = new (StringComparer.Ordinal)
	 {"HTML and attachment comparison","Retain flags and categories","Nested email content","Embedded email comparison","RTF comparison","Large attachment streaming"};
	private sealed record Fixture (string File, string Subject, string SourceFixtureId, string Sha256, bool Sent);
	public static object Run (string testRoot, string fixtureDirectory)
		{
		string seedRoot = PstPaths.Canonical (fixtureDirectory);
		Fixture[] fixtures = JsonSerializer.Deserialize<Fixture[]> (File.ReadAllText (Path.Combine (fixtureDirectory, "manifest.json")))
			 ?? throw new InvalidOperationException ("Synthetic fixture manifest is missing.");
		if (fixtures.Length != 19 || fixtures.Any (f => !_fixtureSubjects.Contains (f.Subject) || !f.Sent))
			throw new InvalidOperationException ("Expected exactly 19 known sent synthetic fixtures.");
		foreach (Fixture f in fixtures)
			{
			if (!PstPaths.Canonical (f.File).StartsWith (seedRoot + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
				throw new InvalidOperationException ("Fixture path escapes its directory.");
			using FileStream file = File.OpenRead (f.File);
			if (Convert.ToHexString (SHA256.HashData (file)) != f.Sha256)
				throw new IOException ("Fixture hash mismatch.");
			}

		string run = Path.Combine (Path.GetFullPath (testRoot), "run-" + Guid.NewGuid ().ToString ("N"));
		_ = Directory.CreateDirectory (run);
		string pstPath = Path.Combine (run, "PSTMessageUtility-Disposable.pst");
		using var scope = new ComScope ();
		dynamic app = scope.Own (ActiveOutlook.Connect ());
		dynamic ns = scope.Own ((object)app.Session);
		dynamic defaultStore = scope.Own ((object)ns.DefaultStore);
		dynamic drafts = scope.Own ((object)defaultStore.GetDefaultFolder (16));
		string[] draftsBefore = DraftIds ((object)drafts);
		object? createdRoot = null;
		bool attached = false;
		var checks = new List<string> ();
		try
			{
			ns.AddStoreEx (pstPath, 2);
			attached = true;
			PstStore storeInfo = FindStore ((object)ns, pstPath);
			dynamic store = scope.Own ((object)ns.GetStoreFromID (storeInfo.StoreId));
			createdRoot = store.GetRootFolder ();
			dynamic root = scope.Own (createdRoot);
			dynamic children = scope.Own ((object)root.Folders);
			dynamic sourceObject = scope.Own ((object)children.Add ("Synthetic test messages", 6));
			dynamic target = scope.Own ((object)children.Add ("Duplicate quarantine", 6));
			dynamic sourceChildren = scope.Own ((object)sourceObject.Folders);
			dynamic nestedSourceObject = scope.Own ((object)sourceChildren.Add ("Nested", 6));
			string sourceId = (string)sourceObject.EntryID;
			string nestedSourceId = (string)nestedSourceObject.EntryID;
			foreach (Fixture f in fixtures)
				{
				File.WriteAllText (Path.Combine (run, "last-import-fixture.txt"), f.File);
				using var itemScope = new ComScope ();
				dynamic fileItem = itemScope.Own ((object)ns.OpenSharedItem (f.File));
				if ((string)fileItem.Subject != f.Subject || (string)fileItem.SenderEmailAddress != "fixture@example.test")
					throw new InvalidOperationException ("Opened item is not the expected synthetic fixture.");
				// Directly move the already-saved file item. Never call Save, Copy, CreateItem or Items.Add.
				bool nested = f.Subject == "Large attachment streaming";
				dynamic imported = itemScope.Own ((object)fileItem.Move (nested ? nestedSourceObject : sourceObject));
				dynamic parent = itemScope.Own ((object)imported.Parent);
				if ((string)parent.StoreID != storeInfo.StoreId || (string)parent.EntryID != (nested ? nestedSourceId : sourceId))
					throw new InvalidOperationException ("Import destination readback failed.");
				if (!draftsBefore.SequenceEqual (DraftIds ((object)drafts), StringComparer.Ordinal))
					throw new InvalidOperationException ("Default Drafts changed; further test operations stopped.");
				}

			string standardOutlookPst = Path.Combine (Environment.GetFolderPath (Environment.SpecialFolder.LocalApplicationData),
				 "Microsoft", "Outlook", "Outlook.pst");
			var policy = new WritePolicy (true, [standardOutlookPst]);
			using var outlook = new OutlookSession (policy, Path.Combine (run, "scratch"));
			PstFolder source = outlook.GetFolder (storeInfo.StoreId, sourceId);
			PstFolder nestedSource = outlook.GetFolder (storeInfo.StoreId, nestedSourceId);
			PstFolder destination = outlook.GetFolder (storeInfo.StoreId, (string)target.EntryID);
			void Check (bool condition, string text)
				{
				if (!condition)
					throw new InvalidOperationException ("Integration check failed: " + text);
				checks.Add (text);
				}

			(int Items, int Unread) = outlook.GetCounts (source);
			(int Items, int Unread) beforeNested = outlook.GetCounts (nestedSource);
			(int Items, int Unread) before = (Items: Items + beforeNested.Items, Unread: Unread + beforeNested.Unread);
			Check (before.Items == 19, "Exactly 19 hashed synthetic messages imported only into two folders of the new test PST");
			var request = new ScanRequest (storeInfo, [source, nestedSource, destination], destination.Id, new ());
			ScanResult scan = new DuplicateScanner (outlook).Scan (request, null, CancellationToken.None);
			Check (scan.Issues.Count == 0, "All synthetic candidates including embedded and RTF verified: " + string.Join (";", scan.Issues.Select (i => i.Reason)));
			Check (scan.ExtraCopies > 0, "Duplicate content detected in synthetic test data");
			Check (scan.Groups.Any (g => g.HasStatusDifferences), "Flag/category/reply differences surfaced");
			var selected = scan.Groups.SelectMany (g => g.Messages.Where (m => ContentMatching.CanSuggestMove (g, m))).Select (m => m.Id).ToArray ();
			Check (selected.Length > 0 && selected.Length <= scan.ExtraCopies, "Only matching-status duplicate copies suggested");
			string journal = Path.Combine (run, "moves.jsonl");
			CleanupPlan plan = CleanupPlanner.Create (scan, destination, selected, policy, preserveHierarchy: true);
			CleanupResult cleanup = new MoveCoordinator (outlook, policy, new JsonLineMoveJournal (journal)).Execute (plan, CancellationToken.None);
			Check (cleanup.Moved == selected.Length && cleanup.Outcomes.All (o => o.Status == "Moved"), $"All {selected.Length} same-PST moves read back in destination");
			(int Items, int Unread) afterRoot = outlook.GetCounts (source);
			(int Items, int Unread) afterNested = outlook.GetCounts (nestedSource);
			(int Items, int Unread) after = (Items: afterRoot.Items + afterNested.Items, Unread: afterRoot.Unread + afterNested.Unread);
			PstFolder routed = outlook.FindChildFolder (storeInfo.StoreId, destination.Id, source.Name) ?? throw new InvalidOperationException ("Mirrored source destination missing.");
			PstFolder routedNested = outlook.FindChildFolder (storeInfo.StoreId, routed.Id, "Nested") ?? throw new InvalidOperationException ("Mirrored nested destination missing.");
			(int Items, int Unread) targetRootCounts = outlook.GetCounts (destination);
			(int Items, int Unread) targetRoutedCounts = outlook.GetCounts (routed);
			(int Items, int Unread) targetNestedCounts = outlook.GetCounts (routedNested);
			(int Items, int Unread) targetAfter = (Items: targetRootCounts.Items + targetRoutedCounts.Items + targetNestedCounts.Items, Unread: targetRootCounts.Unread + targetRoutedCounts.Unread + targetNestedCounts.Unread);
			Check (after.Items == before.Items - selected.Length && targetAfter.Items == selected.Length, "Source and destination counts reconcile");
			Check (targetRootCounts.Items == 0 && targetRoutedCounts.Items > 0 && targetNestedCounts.Items == 1, "Messages routed into matching source and nested folders beneath destination");
			ScanResult rescan = new DuplicateScanner (outlook).Scan (request with
				{
				Folders = outlook.GetFolders (storeInfo.StoreId)
				}, null, CancellationToken.None);
			Check (rescan.ExtraCopies == scan.ExtraCopies - selected.Length && rescan.ExcludedFolderCount == 3, "PST-wide rescan excludes the complete destination hierarchy");
			MoveEvent[] records = [.. File.ReadAllLines (journal).Select (line => JsonSerializer.Deserialize<MoveEvent> (line)!)];
			Check (records.Count (e => e.Stage == "BeforeMove") == selected.Length && records.Count (e => e.Stage == "Moved") == selected.Length && records.Count (e => e.Stage == "FolderCreated") == 2, "Each move and both destination-folder creations have durable journal entries");
			Check (draftsBefore.SequenceEqual (DraftIds ((object)drafts), StringComparer.Ordinal), "Default Drafts IDs unchanged throughout the exercise");
			return new
				{
				Status = "Passed",
				Pst = pstPath,
				FixtureDirectory = fixtureDirectory,
				Checks = checks,
				Before = new
					{
					before.Items,
					before.Unread
					},
				After = new
					{
					after.Items,
					after.Unread
					},
				DestinationItems = targetAfter.Items,
				Scan = scan,
				Cleanup = cleanup,
				Journal = journal,
				PreserveHierarchy = true,
				RoutedDestination = routed.Path,
				RoutedNestedDestination = routedNested.Path,
				DefaultDraftIdsUnchanged = true,
				TestPstDetachedOnExit = true,
				UnsafeMessageCreationCalls = 0
				};
			}
		catch (Exception ex)
			{
			File.WriteAllText (Path.Combine (run, "failure.txt"), ex.ToString ());
			throw;
			}
		finally
			{
			if (attached)
				{
				if (createdRoot is null)
					{
					PstStore found = FindStore ((object)ns, pstPath);
					dynamic s = scope.Own ((object)ns.GetStoreFromID (found.StoreId));
					createdRoot = scope.Own ((object)s.GetRootFolder ());
					}

				ns.RemoveStore (createdRoot);
				}
			}
		}
	private static PstStore FindStore (dynamic ns, string path)
		{
		using var scope = new ComScope ();
		dynamic stores = scope.Own ((object)ns.Stores);
		for (int i = 1; i <= (int)stores.Count; i++)
			{
			using var itemScope = new ComScope ();
			dynamic store = itemScope.Own ((object)stores.Item (i));
			string file = (string)store.FilePath ?? "";
			if (file.Length > 0 && PstPaths.Equivalent (file, path))
				return new ((string)store.StoreID, (string)store.DisplayName, file);
			}

		throw new InvalidOperationException ("Test PST not found by physical path.");
		}
	private static string[] DraftIds (dynamic folder)
		{
		using var scope = new ComScope ();
		dynamic table = scope.Own ((object)folder.GetTable ());
		dynamic columns = scope.Own ((object)table.Columns);
		columns.RemoveAll ();
		scope.Own ((object)columns.Add ("EntryID"));
		var ids = new List<string> ();
		while (!(bool)table.EndOfTable)
			{
			Array values = (Array)table.GetArray (512);
			for (int i = 0; i < values.GetLength (0); i++)
				ids.Add ((string)values.GetValue (i, 0)!);
			}

		return [.. ids.Order (StringComparer.Ordinal)];
		}
	}