// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Buffers.Binary;
using System.ComponentModel;
using System.Diagnostics;
using System.Text;

using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

internal sealed record NativeMessageParts (IReadOnlyList<RecipientContent> Recipients, IReadOnlyList<AttachmentContent> Attachments);

internal sealed class NativeMessagePartsReader (string helper, string profile, string storeId) : IDisposable
	{
	private Process? _process;
	private bool _unavailable;

	public NativeMessageParts? TryRead (string messageId, string folderId, DateTimeOffset modified, MatchOptions options, CancellationToken token)
		{
		if (_unavailable || (!options.Recipients && !options.Attachments))
			return null;

		using var deadline = CancellationTokenSource.CreateLinkedTokenSource (token);
		deadline.CancelAfter (TimeSpan.FromSeconds (20));
		try
			{
			Process process = Connect (deadline.Token);
			int fields = (options.Recipients ? 1 : 0) | (options.Attachments ? 2 : 0);
			string request = FormattableString.Invariant ($"{messageId} {folderId} {modified.ToUnixTimeSeconds ()} {fields}");
			process.StandardInput.WriteLineAsync (request.AsMemory (), deadline.Token).WaitAsync (deadline.Token).GetAwaiter ().GetResult ();
			(uint status, byte[] payload) = ReadFrame (process, deadline.Token);
			return (status, payload.Length) switch
				{
					(0, _) => Parse (payload),
					(1, 0) => null,
					_ => throw new InvalidDataException ("Unexpected response status from the read-only MAPI helper.")
					};
			}
		catch (OperationCanceledException) when (token.IsCancellationRequested)
			{
			Dispose ();
			throw;
			}
		catch (Exception exception) when (exception is IOException or InvalidDataException or Win32Exception or InvalidOperationException
			 or UnauthorizedAccessException or OperationCanceledException)
			{
			Dispose ();
			return null;
			}
		}

	private Process Connect (CancellationToken token)
		{
		if (_process is not null)
			return _process;
		var start = new ProcessStartInfo (helper)
			{
			UseShellExecute = false,
			CreateNoWindow = true,
			RedirectStandardInput = true,
			RedirectStandardOutput = true,
			RedirectStandardError = true,
			StandardInputEncoding = new UTF8Encoding (false)
			};
		foreach (string argument in new[] { "read-parts", profile, storeId })
			start.ArgumentList.Add (argument);
		_process = Process.Start (start) ?? throw new IOException ("Could not start the read-only MAPI helper.");
		_process.BeginErrorReadLine ();
		_process.StandardInput.AutoFlush = true;
		(uint status, byte[] payload) = ReadFrame (_process, token);
		return status != 0 || payload.Length != 0
			? throw new InvalidDataException ("The read-only MAPI helper did not acknowledge startup.")
			: _process;
		}

	private static (uint Status, byte[] Payload) ReadFrame (Process process, CancellationToken token)
		{
		Stream stream = process.StandardOutput.BaseStream;
		var header = new byte[8];
		ReadExactly (stream, header, token);
		uint status = BinaryPrimitives.ReadUInt32LittleEndian (header);
		int length = BinaryPrimitives.ReadInt32LittleEndian (header.AsSpan (4));
		if (length is < 0 or > 16 * 1024 * 1024)
			throw new InvalidDataException ("Invalid response length from the read-only MAPI helper.");
		var payload = new byte[length];
		ReadExactly (stream, payload, token);
		return (status, payload);
		}

	private static void ReadExactly (Stream stream, byte[] buffer, CancellationToken token) =>
		stream.ReadExactlyAsync (buffer, token).AsTask ().WaitAsync (token).GetAwaiter ().GetResult ();

	internal static NativeMessageParts Parse (byte[] payload)
		{
		using var data = new BinaryReader (new MemoryStream (payload, writable: false));
		var recipients = new RecipientContent[ReadCount (data, 100_000)];
		for (int i = 0; i < recipients.Length; i++)
			recipients[i] = new (data.ReadInt32 (), ReadText (data), ReadText (data));

		var attachments = new AttachmentContent[ReadCount (data, 100_000)];
		for (int i = 0; i < attachments.Length; i++)
			{
			string name = ReadText (data);
			if (data.ReadInt32 () != 32)
				throw new InvalidDataException ("Invalid attachment digest length from the read-only MAPI helper.");
			string digest = Convert.ToHexString (ReadBytes (data, 32));
			string contentId = ReadText (data);
			string mimeType = ReadText (data);
			int method = data.ReadInt32 ();
			uint hidden = data.ReadUInt32 ();
			int position = data.ReadInt32 ();
			if (method != 1 || hidden > 1)
				throw new InvalidDataException ("Invalid attachment fields from the read-only MAPI helper.");
			attachments[i] = new (name, digest, contentId, mimeType, method, hidden == 1, position);
			}

		return data.BaseStream.Position != data.BaseStream.Length
			? throw new InvalidDataException ("Unexpected trailing data from the read-only MAPI helper.")
			: new (recipients, attachments);
		}

	private static int ReadCount (BinaryReader data, int limit)
		{
		int count = data.ReadInt32 ();
		return count >= 0 && count <= limit ? count : throw new InvalidDataException ("Invalid field size from the read-only MAPI helper.");
		}

	private static string ReadText (BinaryReader data)
		{
		int size = ReadCount (data, 1024 * 1024);
		return size % 2 != 0
			? throw new InvalidDataException ("Invalid Unicode field length from the read-only MAPI helper.")
			: Encoding.Unicode.GetString (ReadBytes (data, size));
		}

	private static byte[] ReadBytes (BinaryReader data, int size)
		{
		byte[] bytes = data.ReadBytes (size);
		return bytes.Length == size ? bytes : throw new EndOfStreamException ("The MAPI helper response was incomplete.");
		}

	public void Dispose ()
		{
		_unavailable = true;
		Process? process = _process;
		_process = null;
		if (process is null)
			return;

		using (process)
			Shutdown (process);
		}

	internal static void Shutdown (Process process, int millisecondsTimeout = 10_000)
		{
		try
			{
			// EOF lets the helper release the PST, log off and uninitialize MAPI.
			if (!process.HasExited)
				process.StandardInput.Close ();
			}
		catch (IOException) { }

		if (!process.WaitForExit (millisecondsTimeout))
			throw new TimeoutException ("The MAPI reader is still closing the PST. Wait for it to finish before starting another operation.");
		}
	}
