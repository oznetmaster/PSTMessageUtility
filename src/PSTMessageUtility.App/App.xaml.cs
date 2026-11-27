// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Windows;
using System.Windows.Interop;
using System.IO;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Text.Json;

namespace PSTMessageUtility.App;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        OutlookFolderLaunch? launch;
        try { launch = OutlookFolderLaunch.Parse(e.Args); }
        catch (ArgumentException exception)
        {
            MessageBox.Show(exception.Message, "PSTMessageUtility", MessageBoxButton.OK, MessageBoxImage.Warning);
            Shutdown(2);
            return;
        }
        if (launch?.EmptyContents == true)
        {
            var emptyWindow = new EmptyFolderWindow(launch);
            MainWindow = emptyWindow;
            var owner = GetOutlookOwner();
            if (owner != IntPtr.Zero)
            {
                new WindowInteropHelper(emptyWindow).Owner = owner;
                emptyWindow.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            }
            emptyWindow.Show();
            if (owner != IntPtr.Zero && GetForegroundWindow() == owner) emptyWindow.Activate();
            _ = emptyWindow.LoadPreviewAsync();
            return;
        }
        if (launch?.MoveArchitecture is not null)
        {
            var contentsWindow = new FolderContentsWindow(launch);
            MainWindow = contentsWindow;
            contentsWindow.Show();
            _ = contentsWindow.LoadOutlookAsync();
            return;
        }
        int renderIndex = Array.IndexOf(e.Args, "--render-preview");
        bool render = renderIndex >= 0;
        var window = new MainWindow(render || e.Args.Contains("--demo", StringComparer.OrdinalIgnoreCase), launch);
        if (render)
        {
            if (renderIndex + 1 >= e.Args.Length) throw new ArgumentException("--render-preview requires an output PNG path.");
            string output = Path.GetFullPath(e.Args[renderIndex + 1]);
            window.ContentRendered += (_, _) => window.Dispatcher.BeginInvoke(() =>
            {
                window.UpdateLayout();
                var content = (FrameworkElement)window.Content;
                var image = new RenderTargetBitmap((int)content.ActualWidth, (int)content.ActualHeight, 96, 96, PixelFormats.Pbgra32);
                image.Render(content); Directory.CreateDirectory(Path.GetDirectoryName(output)!);
                var png = new PngBitmapEncoder(); png.Frames.Add(BitmapFrame.Create(image));
                using (var file = File.Create(output)) png.Save(file);
                File.WriteAllText(Path.ChangeExtension(output,".json"),JsonSerializer.Serialize(window.CheckOfflinePreview(),new JsonSerializerOptions {WriteIndented=true}));
                window.Close();
            }, DispatcherPriority.ApplicationIdle);
        }
        MainWindow = window; window.Show();
    }

    private static IntPtr GetOutlookOwner()
    {
        string? window = Environment.GetEnvironmentVariable("PSTMESSAGEUTILITY_OUTLOOK_OWNER");
        IntPtr owner = long.TryParse(window, NumberStyles.None, CultureInfo.InvariantCulture, out long handle) && handle > 0 &&
            (IntPtr.Size == 8 || handle <= int.MaxValue) ? new IntPtr(handle) : GetForegroundWindow();
        if (owner == IntPtr.Zero || GetWindowThreadProcessId(owner, out uint id) == 0) return IntPtr.Zero;
        try
        {
            using var outlook = Process.GetProcessById((int)id);
            using var current = Process.GetCurrentProcess();
            return outlook.SessionId == current.SessionId && outlook.ProcessName.Equals("OUTLOOK", StringComparison.OrdinalIgnoreCase)
                ? owner : IntPtr.Zero;
        }
        catch (ArgumentException) { return IntPtr.Zero; }
        catch (InvalidOperationException) { return IntPtr.Zero; }
    }

    [DllImport("user32.dll")]
    private static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
}
