// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using System.Collections.Concurrent;
using System.Runtime.InteropServices;

namespace PSTMessageUtility.Outlook;

internal sealed class ComScope : IDisposable
{
    private readonly List<object> objects = [];
    public dynamic Own(object value) { objects.Add(value); return value; }
    public void Dispose()
    {
        for (int i = objects.Count - 1; i >= 0; i--)
            if (Marshal.IsComObject(objects[i])) Marshal.ReleaseComObject(objects[i]);
        objects.Clear();
    }
}

internal static partial class ActiveOutlook
{
    [DllImport("ole32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void CLSIDFromProgID(string progId, out Guid clsid);
    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void GetActiveObject(ref Guid clsid, nint reserved, [MarshalAs(UnmanagedType.IUnknown)] out object instance);
    public static object Connect()
    {
        if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
            throw new InvalidOperationException("Outlook access requires the dedicated STA thread.");
        try
        {
            CLSIDFromProgID("Outlook.Application", out Guid id);
            GetActiveObject(ref id, 0, out object instance);
            return instance;
        }
        catch (COMException ex)
        {
            throw new InvalidOperationException("Open classic Outlook with your PST attached, then connect again. Run both apps as the same Windows user and privilege level.", ex);
        }
    }
}

/// <summary>All Outlook COM objects are created, used and released on this one STA thread.</summary>
public sealed class OutlookStaWorker : IDisposable
{
    private readonly BlockingCollection<Action> work = new();
    private readonly Thread thread;
    public OutlookStaWorker()
    {
        thread = new Thread(() => { foreach (var action in work.GetConsumingEnumerable()) action(); })
        { IsBackground = true, Name = "PSTMessageUtility Outlook STA" };
        thread.SetApartmentState(ApartmentState.STA); thread.Start();
    }
    public Task<T> Run<T>(Func<T> operation)
    {
        var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        work.Add(() => { try { completion.SetResult(operation()); } catch (Exception ex) { completion.SetException(ex); } });
        return completion.Task;
    }
    public void Dispose() { work.CompleteAdding(); }
}
