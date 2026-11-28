// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using PSTMessageUtility.Core;

namespace PSTMessageUtility.Outlook;

public sealed partial class OutlookSession
	{
	public ScanResult ScanDuplicates (ScanRequest request, IProgress<ScanProgress>? progress, CancellationToken cancellationToken)
		{
		using NativeMessagePartsReader? parts = OpenScanPartsReader (request);
		IMessageReader reader = parts is null ? this : new ScanReader (this, parts);
		return new DuplicateScanner (reader).Scan (request, progress, cancellationToken);
		}

	private NativeMessagePartsReader? OpenScanPartsReader (ScanRequest request)
		{
		if (!request.Options.Recipients && !request.Options.Attachments)
			return null;
		string? architecture = SelectedMessageMover.GetArchitecture ();
		if (architecture is null)
			return null;
		string helper = FolderContentsMove.HelperPath (architecture);
		if (!File.Exists (helper))
			return null;
		PstStore actual = GetStore (request.Store.StoreId);
		return !PstPaths.Equivalent (request.Store.FilePath, actual.FilePath)
			? throw new InvalidOperationException ("PST identity changed before scanning.")
			: new (helper, (string)_session.CurrentProfileName, actual.StoreId);
		}

	private sealed class ScanReader (OutlookSession outlook, NativeMessagePartsReader parts) : IMessageReader
		{
		public IReadOnlyList<MessageMetadata> ReadMetadata (PstFolder folder, CancellationToken cancellationToken, Action<int, int>? progress = null) =>
			outlook.ReadMetadata (folder, cancellationToken, progress);

		public MessageContent ReadMessage (string storeId, string messageId, MatchOptions options, CancellationToken cancellationToken) =>
			outlook.ReadMessage (storeId, messageId, options, cancellationToken, parts);
		}
	}