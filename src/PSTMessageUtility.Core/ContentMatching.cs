// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Security.Cryptography;
using System.Text;

namespace PSTMessageUtility.Core;

public static class ContentMatching
{
    public static string Hash(params string?[] values)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true))
            foreach (string? value in values) { writer.Write(value is not null); if (value is not null) writer.Write(value); }
        return Convert.ToHexString(SHA256.HashData(buffer.GetBuffer().AsSpan(0, checked((int)buffer.Length))));
    }

    public static string CandidateKey(MessageMetadata message, MatchOptions options) => Hash(message.Subject, message.Sender,
        options.SentTime ? Stamp(message.SentUtc) : "sent-time-ignored");

    public static string Fingerprint(MessageContent message, MatchOptions options)
    {
        string[] recipients = options.Recipients ? message.Recipients.Select(r => Hash(r.Type.ToString(), r.Address, r.Name)).Order(StringComparer.Ordinal).ToArray() : [];
        string[] attachments = options.Attachments ? message.Attachments.Select(a => Hash(a.Name, a.Digest, a.ContentId, a.MimeType,
            a.Method.ToString(), a.Hidden.ToString(), a.RenderingPosition.ToString())).Order(StringComparer.Ordinal).ToArray() : [];
        return Hash(message.Subject, message.Sender, options.SenderName ? message.SenderName : "sender-name-ignored",
            options.SentTime ? Stamp(message.SentUtc) : "sent-time-ignored", message.TextBody,
            options.Formatting ? message.BodyFormat.ToString() : "format-ignored",
            options.Formatting ? message.HtmlBody : "", options.Formatting ? message.RtfDigest : "",
            options.InternetHeaders ? message.Headers : "headers-ignored", Hash(recipients), Hash(attachments));
    }

    public static string StateHash(MessageState state) => Hash(state.Unread.ToString(),
        Hash(state.Categories.Order(StringComparer.OrdinalIgnoreCase).Select(c => c.ToUpperInvariant()).ToArray()),
        state.FlagStatus.ToString(), state.FlagRequest, state.MarkedAsTask.ToString(), Stamp(state.TaskStartUtc),
        Stamp(state.TaskDueUtc), Stamp(state.TaskCompletedUtc), state.ReminderSet.ToString(),
        state.ReminderSet ? Stamp(state.ReminderUtc) : null, state.LastVerb?.ToString(), Stamp(state.LastVerbUtc),
        state.Importance.ToString(), state.Sensitivity.ToString(), state.Complete.ToString());

    public static ReviewedMessage Review(MessageContent message, MatchOptions options) => new(message.Id, message.FolderId,
        message.Subject, message.Sender, message.SentUtc, message.ReceivedUtc, message.ModifiedUtc, message.SizeBytes,
        Fingerprint(message, options), StateHash(message.State), message.State);

    public static ReviewedMessage SuggestKeeper(IEnumerable<ReviewedMessage> messages) => messages
        .OrderByDescending(m => m.State.LastVerb is 102 or 103 or 104)
        .ThenByDescending(m => m.State.FlagStatus != 0 || m.State.MarkedAsTask)
        .ThenByDescending(m => m.State.Categories.Length)
        .ThenByDescending(m => m.State.ReminderSet)
        .ThenBy(m => m.ReceivedUtc ?? DateTimeOffset.MaxValue)
        .ThenBy(m => m.Id, StringComparer.Ordinal).First();

    public static bool CanSuggestMove(DuplicateGroup group, ReviewedMessage message) => CanSuggestMove(group.Keeper, message);

    public static bool CanSuggestMove(ReviewedMessage keeper, ReviewedMessage copy)
    {
        if (copy.Id == keeper.Id || copy.ContentHash != keeper.ContentHash || !copy.State.Complete || !keeper.State.Complete)
            return false;

        if (copy.StateHash == keeper.StateHash) return true;

        bool copyHasNoRecordedReply = copy.State.LastVerb == 0 || (copy.State.LastVerb is null && copy.State.LastVerbUtc is null);
        if (keeper.State.LastVerb is not (102 or 103) || !copyHasNoRecordedReply) return false;

        var copyStateWithReply = copy.State with { LastVerb = keeper.State.LastVerb, LastVerbUtc = keeper.State.LastVerbUtc };
        return StateHash(copyStateWithReply) == keeper.StateHash;
    }

    private static string? Stamp(DateTimeOffset? value) => value?.UtcTicks.ToString(System.Globalization.CultureInfo.InvariantCulture);
}
