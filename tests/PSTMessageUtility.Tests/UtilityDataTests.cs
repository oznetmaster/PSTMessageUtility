// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using NUnit.Framework;

using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.Tests;

[TestFixture]
public sealed class UtilityDataTests
	{
	[Test]
	public void SetupCombinesLegacyProtectionsAndRetiresBothInstallationFiles ()
		{
		string root = Directory.CreateTempSubdirectory ("PSTMessageUtility-safety-test-").FullName;
		try
			{
			string previous = Directory.CreateDirectory (Path.Combine (root, "previous")).FullName;
			string current = Directory.CreateDirectory (Path.Combine (root, "current")).FullName;
			string shared = Directory.CreateDirectory (Path.Combine (root, "shared")).FullName;
			string oldFile = Path.Combine (previous, "safety.json");
			string newFile = Path.Combine (current, "safety.json");
			string active = Path.Combine (shared, "safety.json");
			File.WriteAllText (oldFile, """{"ProtectedPstPaths":["C:\\Test\\legacy.pst"]}""");
			File.WriteAllText (newFile, """{"ProtectedPstPaths":[]}""");
			File.WriteAllText (active, """{"ProtectedPstPaths":["C:\\Test\\shared.pst"]}""");
			UtilityData.PrepareInstall (previous, current, shared);
			Assert.That (File.Exists (oldFile), Is.True);
			Assert.That (File.Exists (newFile), Is.True);
			UtilityData.RetireInstallSafetyFiles (previous, current, shared);
			UtilityData.PrepareInstall (previous, current, shared);
			UtilityData.RetireInstallSafetyFiles (previous, current, shared);
			Assert.That (File.Exists (oldFile), Is.False);
			Assert.That (File.Exists (newFile), Is.False);
			Assert.That (SafetyConfiguration.Load (active).ProtectedPstPaths, Is.EquivalentTo (
				[@"C:\Test\legacy.pst", @"C:\Test\shared.pst"]));
			}
		finally
			{
			Directory.Delete (root, recursive: true);
			}
		}

	[Test]
	public void MigrationCarriesProtectionAndJournalsForwardAndCanBeRetried ()
		{
		string root = Directory.CreateTempSubdirectory ("PSTMessageUtility-migrate-test-").FullName;
		try
			{
			string legacy = Path.Combine (root, "old");
			string shared = Path.Combine (root, "shared");
			string legacyJournals = Directory.CreateDirectory (Path.Combine (legacy, "work", "journals")).FullName;
			string legacySettings = Path.Combine (legacy, "safety.json");
			const string protectedFile = """{"ProtectedPstPaths":["C:\\Test\\Protected.pst"]}""";
			File.WriteAllText (legacySettings, protectedFile);
			string oldJournal = Path.Combine (legacyJournals, "moves.jsonl");
			File.WriteAllText (oldJournal, "previous move");

			UtilityData.MigrateFrom (legacy, shared);
			string sharedSettings = Path.Combine (shared, "safety.json");
			string sharedJournals = Path.Combine (shared, "journals");
			Assert.That (SafetyConfiguration.Load (sharedSettings).Policy (true).IsProtected (@"C:\Test\Protected.pst"), Is.True);
			Assert.That (File.ReadAllText (Path.Combine (sharedJournals, "moves.jsonl")), Is.EqualTo ("previous move"));

			File.WriteAllText (legacySettings, """{"ProtectedPstPaths":[]}""");
			File.WriteAllText (Path.Combine (sharedJournals, "moves.jsonl"), "new version move");
			UtilityData.MigrateFrom (legacy, shared);
			UtilityData.MigrateFrom (legacy, shared);

			Assert.That (File.ReadAllText (sharedSettings), Is.EqualTo (protectedFile));
			Assert.That (Directory.EnumerateFiles (sharedJournals).Select (File.ReadAllText),
				Is.EquivalentTo (["previous move", "new version move"]));
			Assert.That (File.Exists (oldJournal), Is.True);
			}
		finally
			{
			Directory.Delete (root, recursive: true);
			}
		}
	}