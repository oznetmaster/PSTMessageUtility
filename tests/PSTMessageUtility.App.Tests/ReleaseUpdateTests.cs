// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.IO;
using System.Security.Cryptography;
using System.Windows.Controls;
using System.Windows.Interop;

using NUnit.Framework;

using PSTMessageUtility.App;

namespace PSTMessageUtility.App.Tests;

[TestFixture]
public sealed class ReleaseUpdateTests
	{
	[Test]
	[Apartment (ApartmentState.STA)]
	public void AboutShowsItsAssemblyVersionWithoutOpeningAnOutlookSession ()
		{
		var window = new HelpWindow (checkForUpdate: false);
		try
			{
			Assert.That (((TextBlock)window.FindName ("VersionText")).Text,
				Is.EqualTo ($"Version {typeof (HelpWindow).Assembly.GetName ().Version!.ToString (3)}"));
			Assert.That (((CheckBox)window.FindName ("RemovePrevious")).Visibility, Is.EqualTo (System.Windows.Visibility.Collapsed));
			Assert.That (new WindowInteropHelper (window).Handle, Is.EqualTo (IntPtr.Zero));
			}
		finally
			{
			window.Close ();
			}
		}

	[Test]
	public void StableReleaseSelectsOnlyTheExpectedProjectAssets ()
		{
		UpdateRelease release = ReleaseUpdate.ParseRelease ("""{"tag_name":"v1.10.2"}""");
		Assert.That (release.Version, Is.GreaterThan (new Version (1, 9, 99)));
		Assert.That (release.DownloadUrl (".sha256"), Is.EqualTo (
			"https://github.com/oznetmaster/PSTMessageUtility/releases/download/v1.10.2/PSTMessageUtility-1.10.2-win-x64.zip.sha256"));
		}

	[Test]
	[Apartment (ApartmentState.STA)]
	public void TheUpdateWindowDefaultsToRemovingPreviousProgramFiles ()
		{
		var window = new HelpWindow (checkForUpdate: true);
		try
			{
			Assert.That (((CheckBox)window.FindName ("RemovePrevious")).IsChecked, Is.True);
			Assert.That (new WindowInteropHelper (window).Handle, Is.EqualTo (IntPtr.Zero));
			}
		finally
			{
			window.Close ();
			}
		}

	[TestCase ("v1.2.3-rc.1")]
	[TestCase ("v1.2.3.4")]
	[TestCase ("v1.2")]
	[TestCase ("v01.2.3")]
	[TestCase ("../../other")]
	public void UnexpectedTagCannotSelectAnUpdatePackage (string tag) => Assert.That (() => ReleaseUpdate.ParseRelease ($$"""{"tag_name":"{{tag}}"}"""), Throws.TypeOf<InvalidDataException> ());

	[Test]
	public void ChecksumMustMatchBothPackageBytesAndPackageName ()
		{
		byte[] bytes = [1, 2, 3];
		string sha = Convert.ToHexString (SHA256.HashData (bytes));
		using var input = new MemoryStream (bytes);
		const string archiveName = "PSTMessageUtility-2.0.0-win-x64.zip";
		Assert.That (() => ReleaseUpdate.VerifyChecksum (input, $"{sha}  {archiveName}\r\n", archiveName), Throws.Nothing);
		input.Position = 0;
		Assert.That (() => ReleaseUpdate.VerifyChecksum (input, $"{sha}  other.zip", archiveName), Throws.TypeOf<InvalidDataException> ());
		input.Position = 0;
		Assert.That (() => ReleaseUpdate.VerifyChecksum (input, $"{new string ('0', 64)}  {archiveName}", archiveName), Throws.TypeOf<InvalidDataException> ());
		}

	[Test]
	public void InterruptedSetupCanReuseVerifiedFilesButNeverOverwritesDifferentFiles ()
		{
		string root = Directory.CreateTempSubdirectory ("PSTMessageUtility-update-test-").FullName;
		try
			{
			string staging = Directory.CreateDirectory (Path.Combine (root, "staging")).FullName;
			string destination = Path.Combine (root, "installed");
			File.WriteAllText (Path.Combine (staging, "Install.ps1"), "release");
			ReleaseUpdate.PrepareDestination (staging, destination);

			_ = Directory.CreateDirectory (staging);
			File.WriteAllText (Path.Combine (staging, "Install.ps1"), "release");
			File.WriteAllText (Path.Combine (staging, "safety.json"), """{"ProtectedPstPaths":[]}""");
			Assert.That (() => ReleaseUpdate.PrepareDestination (staging, destination), Throws.Nothing);

			File.WriteAllText (Path.Combine (destination, "Install.ps1"), "changed");
			Assert.That (() => ReleaseUpdate.PrepareDestination (staging, destination), Throws.TypeOf<IOException> ());
			Assert.That (File.ReadAllText (Path.Combine (destination, "Install.ps1")), Is.EqualTo ("changed"));
			}
		finally
			{
			Directory.Delete (root, recursive: true);
			}
		}
	}