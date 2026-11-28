// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace PSTMessageUtility.OutlookLauncher;

internal static class RibbonImage
	{
	public static Bitmap CreateFolderMoveIcon ()
		{
		var bitmap = new Bitmap (32, 32, PixelFormat.Format32bppArgb);
		using var graphics = Graphics.FromImage (bitmap);
		graphics.SmoothingMode = SmoothingMode.AntiAlias;
		using var folder = new Pen (Color.FromArgb (76, 142, 177), 2.5f) { LineJoin = LineJoin.Round };
		using var arrow = new Pen (Color.FromArgb (27, 117, 128), 2.8f) { StartCap = LineCap.Round, EndCap = LineCap.Round };
		graphics.DrawLines (folder, [new (28, 11), new (28, 25), new (4, 25), new (4, 7), new (13, 7), new (17, 11), new (28, 11)]);
		graphics.DrawLine (arrow, 9, 18, 22, 18);
		graphics.DrawLine (arrow, 18, 14, 22, 18);
		graphics.DrawLine (arrow, 22, 18, 18, 22);
		return bitmap;
		}

	public static Bitmap CreateFolderCopyIcon ()
		{
		var bitmap = new Bitmap (32, 32, PixelFormat.Format32bppArgb);
		using var graphics = Graphics.FromImage (bitmap);
		graphics.SmoothingMode = SmoothingMode.AntiAlias;
		using var back = new Pen (Color.FromArgb (76, 142, 177), 2.5f) { LineJoin = LineJoin.Round };
		using var front = new Pen (Color.FromArgb (27, 117, 128), 2.8f) { LineJoin = LineJoin.Round };
		graphics.DrawLines (back, [new (5, 22), new (5, 5), new (14, 5), new (17, 8), new (24, 8)]);
		graphics.DrawLines (front, [new (28, 16), new (28, 27), new (10, 27), new (10, 12), new (17, 12), new (21, 16), new (28, 16)]);
		return bitmap;
		}

	public static Bitmap CreateUpdateIcon ()
		{
		var bitmap = new Bitmap (32, 32, PixelFormat.Format32bppArgb);
		using var graphics = Graphics.FromImage (bitmap);
		graphics.SmoothingMode = SmoothingMode.AntiAlias;
		using var pen = new Pen (Color.FromArgb (57, 133, 173), 3f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
		graphics.DrawArc (pen, 5, 5, 22, 22, -40, 285);
		graphics.DrawLines (pen, [new (22, 5), new (14, 6), new (17, 13)]);
		return bitmap;
		}

	public static Bitmap CreateAboutIcon ()
		{
		var bitmap = new Bitmap (32, 32, PixelFormat.Format32bppArgb);
		using var graphics = Graphics.FromImage (bitmap);
		graphics.SmoothingMode = SmoothingMode.AntiAlias;
		Color blue = Color.FromArgb (57, 133, 173);
		using var pen = new Pen (blue, 3f) { StartCap = LineCap.Round, EndCap = LineCap.Round };
		using var dot = new SolidBrush (blue);
		graphics.DrawEllipse (pen, 4, 4, 24, 24);
		graphics.FillEllipse (dot, 14, 9, 4, 4);
		graphics.DrawLine (pen, 16, 16, 16, 23);
		return bitmap;
		}

	public static Bitmap CreateDuplicatesIcon ()
		{
		var bitmap = new Bitmap (32, 32, PixelFormat.Format32bppArgb);
		using var graphics = Graphics.FromImage (bitmap);
		graphics.SmoothingMode = SmoothingMode.AntiAlias;
		graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
		using var back = new Pen (Color.FromArgb (76, 142, 177), 2.5f) { StartCap = LineCap.Round, EndCap = LineCap.Round };
		using var front = new Pen (Color.FromArgb (27, 117, 128), 3f) { StartCap = LineCap.Round, EndCap = LineCap.Round };

		GraphicsState state = graphics.Save ();
		using var frontClearance = new GraphicsPath ();
		frontClearance.AddEllipse (10, 8, 17, 17);
		graphics.SetClip (frontClearance, CombineMode.Exclude);
		graphics.DrawEllipse (back, 3, 3, 13, 13);
		graphics.DrawLine (back, 14, 14, 21, 21);
		graphics.Restore (state);

		graphics.DrawEllipse (front, 12, 10, 13, 13);
		graphics.DrawLine (front, 23.5f, 21.5f, 28.5f, 27);
		return bitmap;
		}
	}