// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

namespace PSTMessageUtility.Outlook;

/// <summary>Temporary attachment exports only; filenames never come from email content.</summary>
internal sealed class ScratchSpace : IDisposable
	{
	private readonly string _directory;
	public ScratchSpace (string root)
		{
		_directory = Path.Combine (Path.GetFullPath (root), Guid.NewGuid ().ToString ("N"));
		_ = Directory.CreateDirectory (_directory);
		}
	public string NewPath (string suffix) => Path.Combine (_directory, Guid.NewGuid ().ToString ("N") + suffix);
	public void Dispose ()
		{
		// This is the exact GUID directory created above, never a message-supplied or configured parent path.
		try
			{
			Directory.Delete (_directory, recursive: true);
			}
		catch (IOException) { }
		catch (UnauthorizedAccessException) { }
		}
	}