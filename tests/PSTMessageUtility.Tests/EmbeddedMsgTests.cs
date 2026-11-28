// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using NUnit.Framework;

using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.Tests;

[TestFixture]
public sealed class EmbeddedMsgTests
	{
	private static string Write (FixtureMsgWriter.Spec spec)
		{
		string folder = Path.Combine (TestContext.CurrentContext.TestDirectory, "fixture-data", Guid.NewGuid ().ToString ("N"));
		_ = Directory.CreateDirectory (folder);
		string file = Path.Combine (folder, "fixture.msg");
		FixtureMsgWriter.Write (file, spec);
		return file;
		}
	private static string Fingerprint (FixtureMsgWriter.Spec spec, MatchOptions? options = null)
		 => EmbeddedMessageReader.FingerprintFile (Write (spec), options ?? new (), CancellationToken.None);
	[TestCase (1)]
	[TestCase (2)]
	[TestCase (3)]
	public void RealMsgFilesWithPlainHtmlOrRtfBodiesAreReadableAndStable (int format)
		{
		var spec = new FixtureMsgWriter.Spec ("Fixture subject", "Fixture content", format);
		Assert.That (Fingerprint (spec), Is.EqualTo (Fingerprint (spec)));
		Assert.That (Fingerprint (spec with
			{
			Text = "Different content"
			}), Is.Not.EqualTo (Fingerprint (spec)));
		}
	[Test]
	public void NestedEmailContentAndItsAttachmentBytesAreCompared ()
		{
		var nested = new FixtureMsgWriter.Spec ("Nested", "Content", FileBytes: [1, 2, 3]);
		var outer = new FixtureMsgWriter.Spec ("Outer", "See attachment", Embedded: nested);
		Assert.That (Fingerprint (outer), Is.EqualTo (Fingerprint (outer)));
		Assert.That (Fingerprint (outer with
			{
			Embedded = nested with
				{
				FileBytes = [1, 2, 4]
				}
			}), Is.Not.EqualTo (Fingerprint (outer)));
		}
	[Test]
	public void OptionalHeaderRuleAppliesToNestedMessagesToo ()
		{
		var first = new FixtureMsgWriter.Spec ("Outer", "Body", Embedded: new ("Nested", "Content", Headers: "Received: A\r\n"));
		FixtureMsgWriter.Spec second = first with
			{
			Embedded = first.Embedded! with
				{
				Headers = "Received: B\r\n"
				}
			};
		Assert.That (Fingerprint (first), Is.EqualTo (Fingerprint (second)));
		Assert.That (Fingerprint (first, new (InternetHeaders: true)), Is.Not.EqualTo (Fingerprint (second, new (InternetHeaders: true))));
		}
	[Test]
	public void FlaggedFixtureStillHasSameContentFingerprint ()
		{
		var spec = new FixtureMsgWriter.Spec ("Subject", "Content");
		Assert.That (Fingerprint (spec), Is.EqualTo (Fingerprint (spec with
			{
			Flagged = true
			})));
		}
	}