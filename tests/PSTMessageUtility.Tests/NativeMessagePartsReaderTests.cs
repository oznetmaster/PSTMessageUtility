// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Text;

using NUnit.Framework;

using PSTMessageUtility.Core;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.Tests;

[TestFixture]
public sealed class NativeMessagePartsReaderTests
	{
	[Test]
	public void ParsesUnicodeRecipientsAndAttachmentDigest ()
		{
		using var bytes = new MemoryStream ();
		using var writer = new BinaryWriter (bytes);
		writer.Write (1);
		writer.Write (2);
		WriteText ("recipient@example.test");
		WriteText ("Renée");
		writer.Write (1);
		WriteText ("café.txt");
		writer.Write (32);
		writer.Write (new byte[32]);
		WriteText ("part-1");
		WriteText ("text/plain");
		writer.Write (1);
		writer.Write (1);
		writer.Write (-1);

		NativeMessageParts result = NativeMessagePartsReader.Parse (bytes.ToArray ());
		Assert.Multiple (() =>
		{
			Assert.That (result.Recipients.Single (), Is.EqualTo (new RecipientContent (2, "recipient@example.test", "Renée")));
			Assert.That (result.Attachments.Single (), Is.EqualTo (new AttachmentContent ("café.txt", new string ('0', 64),
				"part-1", "text/plain", 1, true)));
		});

		void WriteText (string value)
			{
			byte[] encoded = Encoding.Unicode.GetBytes (value);
			writer.Write (encoded.Length);
			writer.Write (encoded);
			}
		}

	[Test]
	public void RejectsTruncatedOrUnexpectedData () => Assert.Multiple (() =>
																			{
																				_ = Assert.Throws<EndOfStreamException> (() => NativeMessagePartsReader.Parse ([0, 0, 0, 0]));
																				_ = Assert.Throws<InvalidDataException> (() => NativeMessagePartsReader.Parse ([0, 0, 0, 0, 0, 0, 0, 0, 1]));
																			});
	}