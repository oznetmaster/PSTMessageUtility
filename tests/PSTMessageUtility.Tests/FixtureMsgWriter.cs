// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Buffers.Binary;
using System.Text;
using OpenMcdf;

namespace PSTMessageUtility.Outlook;

/// <summary>Creates synthetic MSG fixtures entirely offline; never connects to Outlook.</summary>
public static class FixtureMsgWriter
{
    public sealed record Spec(string Subject, string Text, int Format = 1, bool Flagged = false, string? Headers = null,
        byte[]? FileBytes = null, Spec? Embedded = null);
    public static void Write(string path, Spec spec)
    {
        if (File.Exists(path)) throw new IOException("Refusing to overwrite a fixture MSG.");
        using (var root = RootStorage.Create(path, OpenMcdf.Version.V3))
        {
            var mapping = root.CreateStorage("__nameid_version1.0");
            foreach (string name in new[] { "__substg1.0_00020102", "__substg1.0_00030102", "__substg1.0_00040102" })
            { using var empty = mapping.CreateStream(name); }
            WriteMessage(root, spec, false);
        }
        // Outlook requires the MSG storage class on the root directory entry. OpenMcdf exposes no setter for that entry.
        using var file = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        byte[] header = new byte[512]; file.ReadExactly(header);
        if (BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(26)) != 3) throw new IOException("Expected V3 compound file.");
        uint directorySector = BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(48));
        file.Position = ((long)directorySector + 1) * 512 + 80;
        file.Write(new Guid("00020D0B-0000-0000-C000-000000000046").ToByteArray());
    }
    private static void WriteMessage(Storage storage, Spec spec, bool embedded)
    {
        var properties = new PropertyWriter(storage, embedded ? 24 : 32);
        properties.String(0x001A001F, "IPM.Note"); properties.String(0x0037001F, spec.Subject);
        properties.String(0x0C1F001F, "fixture@example.test"); properties.String(0x0C1A001F, "PSTMessageUtility fixture");
        properties.String(0x0C1E001F, "SMTP"); properties.Int(0x0E070003, 1);
        properties.Int(0x0FFE0003,5); properties.Int(0x0FF40003,7); properties.Int(0x0FF70003,1);
        properties.String(0x0E1D001F,spec.Subject); properties.String(0x003D001F,""); properties.String(0x0070001F,spec.Subject);
        var stamp = new DateTime(2026, 1, 1, 12, 0, 0, DateTimeKind.Utc);
        foreach (uint tag in new uint[] { 0x00390040, 0x0E060040, 0x30070040, 0x30080040 }) properties.Time(tag, stamp);
        properties.Int(0x00170003, 1); properties.Int(0x00360003, 0);
        properties.Int(0x340D0003, 0x00040000); // STORE_UNICODE_OK identifies Unicode MSG property streams to Outlook.
        properties.Int(0x3FDE0003, 65001); properties.Int(0x3FFD0003, 65001);
        properties.String(0x1000001F, spec.Text);
        properties.Int(0x10160003, spec.Format == 2 ? 3 : spec.Format == 3 ? 2 : 1);
        if (spec.Format == 2) properties.Bytes(0x10130102, Encoding.UTF8.GetBytes("<html><body><p>" + System.Net.WebUtility.HtmlEncode(spec.Text) + "</p></body></html>"));
        if (spec.Format == 3)
        {
            byte[] rtf = Encoding.ASCII.GetBytes(@"{\rtf1\ansi\deff0 {\fonttbl {\f0 Arial;}}\f0\fs20 " + spec.Text + "}");
            byte[] compressed = new byte[rtf.Length + 16];
            BinaryPrimitives.WriteInt32LittleEndian(compressed, rtf.Length + 12);
            BinaryPrimitives.WriteInt32LittleEndian(compressed.AsSpan(4), rtf.Length);
            BinaryPrimitives.WriteUInt32LittleEndian(compressed.AsSpan(8), 0x414C454D);
            rtf.CopyTo(compressed, 16); properties.Bytes(0x10090102, compressed); properties.Bool(0x0E1F000B, true);
        }
        if (spec.Headers is not null) properties.String(0x007D001F, spec.Headers);
        if (spec.Flagged) { properties.Int(0x10900003, 2); properties.Int(0x10810003, 102); properties.Time(0x10820040, stamp.AddHours(1)); }
        int attachmentCount = (spec.FileBytes is null ? 0 : 1) + (spec.Embedded is null ? 0 : 1);
        properties.Bool(0x0E1B000B, attachmentCount > 0); properties.SetCounts(1, attachmentCount);
        var recipient = new PropertyWriter(storage.CreateStorage("__recip_version1.0_#00000000"), 8);
        recipient.Int(0x0FFE0003,6); recipient.Int(0x30000003,0); recipient.Int(0x39000003,0);
        recipient.Int(0x0C150003, 1); recipient.String(0x3001001F, "Test recipient");
        recipient.String(0x3002001F, "SMTP"); recipient.String(0x3003001F, "recipient@example.test"); recipient.String(0x39FE001F, "recipient@example.test"); recipient.Finish();
        int index = 0;
        if (spec.FileBytes is not null)
        {
            Storage att = storage.CreateStorage($"__attach_version1.0_#{index++:X8}");
            var p = AttachmentProperties(att, 1, "fixture.bin"); p.Bytes(0x37010102, spec.FileBytes); p.String(0x370E001F, "application/octet-stream"); p.Finish();
        }
        if (spec.Embedded is not null)
        {
            Storage att = storage.CreateStorage($"__attach_version1.0_#{index:X8}");
            var p = AttachmentProperties(att, 5, "embedded.msg"); p.Object(0x3701000D); p.Finish();
            WriteMessage(att.CreateStorage("__substg1.0_3701000D"), spec.Embedded, true);
        }
        properties.Finish();
    }
    private static PropertyWriter AttachmentProperties(Storage storage, int method, string filename)
    {
        var p = new PropertyWriter(storage, 8); p.Int(0x37050003, method);
        p.Int(0x0FFE0003,7);
        p.String(0x3707001F, filename); p.String(0x3704001F, filename); p.String(0x3001001F, filename);
        p.Int(0x370B0003, -1); p.Bool(0x7FFE000B, false); return p;
    }
    private sealed class PropertyWriter(Storage storage, int headerBytes)
    {
        private readonly byte[] header = new byte[headerBytes];
        private readonly List<byte[]> entries = [];
        private void Fixed(uint tag, byte[] value)
        {
            var entry = new byte[16]; BinaryPrimitives.WriteUInt32LittleEndian(entry, tag);
            BinaryPrimitives.WriteUInt32LittleEndian(entry.AsSpan(4), 6); value.CopyTo(entry, 8); entries.Add(entry);
        }
        public void Int(uint tag, int value) => Fixed(tag, BitConverter.GetBytes(value));
        public void Bool(uint tag, bool value) => Fixed(tag, BitConverter.GetBytes((short)(value ? 1 : 0)));
        public void Time(uint tag, DateTime value) => Fixed(tag, BitConverter.GetBytes(value.ToFileTimeUtc()));
        public void String(uint tag, string value) => Bytes(tag, Encoding.Unicode.GetBytes(value + "\0"));
        public void Bytes(uint tag, byte[] value)
        {
            Fixed(tag, BitConverter.GetBytes(value.Length));
            using var stream = storage.CreateStream($"__substg1.0_{tag:X8}"); stream.Write(value);
        }
        public void Object(uint tag) => Fixed(tag, BitConverter.GetBytes(-1));
        public void SetCounts(int recipients, int attachments)
        {
            BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(8), recipients); BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(12), attachments);
            BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(16), recipients); BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(20), attachments);
        }
        public void Finish()
        {
            using var stream = storage.CreateStream("__properties_version1.0"); stream.Write(header);
            foreach (byte[] entry in entries.OrderBy(e=>BinaryPrimitives.ReadUInt32LittleEndian(e))) stream.Write(entry);
        }
    }
}
