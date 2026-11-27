// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Security.Cryptography;
using System.Text;
using MsgReader.Outlook;
using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

public static class EmbeddedMessageReader
{
    public static string FingerprintFile(string path, MatchOptions options, CancellationToken cancellationToken)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var message = new Storage.Message(path, FileAccess.Read);
        return Fingerprint(message, options, 0, cancellationToken);
    }

    private static string Fingerprint(Storage.Message message, MatchOptions options, int depth, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (depth >= 10) throw new NotSupportedException("Embedded message nesting exceeds 10 levels.");
        if (message.Type != MessageType.Email)
            throw new NotSupportedException($"Embedded item type {message.Type} is not a supported email.");
        var recipients = options.Recipients ? message.Recipients.Select(r => ContentMatching.Hash(r.Type is { } type ? ((int)type).ToString() : "unknown", r.Email ?? "", r.DisplayName ?? "")).Order(StringComparer.Ordinal).ToArray() : [];
        var attachments = new List<string>();
        if (options.Attachments)
        {
            foreach (object attachment in message.Attachments)
            {
                token.ThrowIfCancellationRequested();
                switch (attachment)
                {
                    case Storage.Message nested:
                        attachments.Add(ContentMatching.Hash("embedded", nested.Subject ?? "", Fingerprint(nested, options, depth + 1, token)));
                        break;
                    case Storage.Attachment file:
                        if (file.IsExternalReference) throw new NotSupportedException("Embedded email contains an external-reference attachment; it was not accessed.");
                        byte[] data = file.Data ?? throw new NotSupportedException("Embedded attachment bytes are missing.");
                        attachments.Add(ContentMatching.Hash("file", file.FileName ?? "", Convert.ToHexString(SHA256.HashData(data)),
                            file.ContentId ?? "", file.MimeType ?? "", file.RenderingPosition.ToString(), file.IsInline.ToString()));
                        break;
                    default:
                        throw new NotSupportedException("Unsupported attachment type in embedded message.");
                }
            }
        }
        return ContentMatching.Hash(message.Subject ?? "", message.Sender?.Email ?? "",
            options.SenderName ? message.Sender?.DisplayName ?? "" : "sender-name-ignored",
            options.SentTime ? message.SentOn?.UtcTicks.ToString() : "sent-time-ignored", message.BodyText ?? "",
            options.Formatting ? message.BodyHtml ?? "" : "", options.Formatting ? message.BodyRtf ?? "" : "",
            options.InternetHeaders ? message.TransportMessageHeaders : "headers-ignored",
            ContentMatching.Hash(recipients), ContentMatching.Hash(attachments.Order(StringComparer.Ordinal).ToArray()));
    }
}
