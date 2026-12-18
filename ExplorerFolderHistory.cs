using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Threading;
using Microsoft.CSharp.RuntimeBinder;

internal sealed class ExplorerFolderHistory : IDisposable
{
    private const int DwellMilliseconds = 2500;
    private const int PollMilliseconds = 350;
    private const int MaximumPollGapMilliseconds = 1000;
    private const int MenuCapacity = 5;
    private static readonly Type ShellWindows = Type.GetTypeFromCLSID(new Guid("9BA05972-F6A8-11CF-A442-00A0C90A8F39"));
    private static readonly Guid TopLevelBrowser = new Guid("4C96BE40-915C-11CF-99D3-00AA004AE837");
    private static readonly Guid ShellBrowser = typeof(IShellBrowser).GUID;
    private static readonly string HistoryPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "QuickFolders", "RecentFolders.json");

    private readonly List<RecentFolder> visits;
    private readonly StringBuilder className = new StringBuilder(32);
    private volatile string[] snapshot = Array.Empty<string>();
    private volatile bool stopping;
    private int refreshRequested;
    private string pendingPath;
    private long pendingSince;
    private long lastObservation;
    private bool pendingRecorded;

    public ExplorerFolderHistory()
    {
        visits = LoadVisits();
        RefreshSnapshot();
        var thread = new Thread(PollFolders) { IsBackground = true, Name = "QuickFolders history" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
    }

    public IReadOnlyList<string> GetRecentFolders()
    {
        Interlocked.Exchange(ref refreshRequested, 1);
        return snapshot;
    }

    private void PollFolders()
    {
        using FileSystemWatcher watcher = WatchWindowsRecent();
        while (!stopping)
        {
            bool newVisit = Observe();
            bool shouldRefresh = Interlocked.Exchange(ref refreshRequested, 0) != 0;
            if (newVisit || shouldRefresh)
            {
                RefreshSnapshot();
            }

            Thread.Sleep(PollMilliseconds);
        }
    }

    private FileSystemWatcher WatchWindowsRecent()
    {
        string recent = Environment.GetFolderPath(Environment.SpecialFolder.Recent);
        if (!Directory.Exists(recent))
        {
            return null;
        }

        FileSystemWatcher watcher = null;
        try
        {
            watcher = new FileSystemWatcher(recent, "*.lnk") { NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite };
            watcher.Changed += (_, _) => Interlocked.Exchange(ref refreshRequested, 1);
            watcher.Created += (_, _) => Interlocked.Exchange(ref refreshRequested, 1);
            watcher.Deleted += (_, _) => Interlocked.Exchange(ref refreshRequested, 1);
            watcher.Renamed += (_, _) => Interlocked.Exchange(ref refreshRequested, 1);
            watcher.Error += (_, _) => Interlocked.Exchange(ref refreshRequested, 1);
            watcher.EnableRaisingEvents = true;
            return watcher;
        }
        catch (Exception ex) when (ex is IOException or ArgumentException or UnauthorizedAccessException)
        {
            watcher?.Dispose();
            return null;
        }
    }

    private void RefreshSnapshot()
    {
        string[] recent = visits.Where(visit => Directory.Exists(visit.Path))
            .Concat(RecentFolderProvider.GetRecentFolders(MenuCapacity))
            .OrderByDescending(folder => folder.SeenAtUtc)
            .Select(folder => folder.Path)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Take(MenuCapacity)
            .ToArray();

        snapshot = recent.Length > 0 ? recent : RecentFolderProvider.GetQuickAccessFolders(MenuCapacity);
    }

    private static List<RecentFolder> LoadVisits()
    {
        try
        {
            return (JsonSerializer.Deserialize<RecentFolder[]>(File.ReadAllText(HistoryPath)) ?? Array.Empty<RecentFolder>())
                .Where(visit => visit.Path != null && Path.IsPathFullyQualified(visit.Path))
                .OrderByDescending(visit => visit.SeenAtUtc)
                .DistinctBy(visit => visit.Path, StringComparer.OrdinalIgnoreCase)
                .Take(MenuCapacity)
                .ToList();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            return new List<RecentFolder>(MenuCapacity);
        }
    }

    private void SaveVisits()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(HistoryPath));
            string stagingPath = HistoryPath + ".tmp";
            File.WriteAllText(stagingPath, JsonSerializer.Serialize(visits));
            File.Move(stagingPath, HistoryPath, overwrite: true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // The current session can still use the in-memory history.
        }
    }

    private bool Observe()
    {
        string path = ReadForegroundFolder();
        long now = Environment.TickCount64;
        if (now - lastObservation > MaximumPollGapMilliseconds ||
            !string.Equals(path, pendingPath, StringComparison.OrdinalIgnoreCase))
        {
            pendingPath = path;
            pendingSince = now;
            pendingRecorded = false;
        }
        lastObservation = now;

        if (path == null || pendingRecorded || now - pendingSince < DwellMilliseconds)
        {
            return false;
        }

        pendingRecorded = true;
        visits.RemoveAll(visit => string.Equals(visit.Path, path, StringComparison.OrdinalIgnoreCase));
        visits.Insert(0, new RecentFolder(path, DateTime.UtcNow));
        if (visits.Count > MenuCapacity)
        {
            visits.RemoveAt(MenuCapacity);
        }

        SaveVisits();
        return true;
    }

    private string ReadForegroundFolder()
    {
        IntPtr foreground = GetForegroundWindow();
        if (GetClassName(foreground, className, className.Capacity) == 0 || !className.ToString().Equals("CabinetWClass", StringComparison.Ordinal))
        {
            return null;
        }

        object collection = null;
        try
        {
            collection = Activator.CreateInstance(ShellWindows);
            dynamic windows = collection;
            int count = windows.Count;
            for (int i = 0; i < count; i++)
            {
                object window = null;
                try
                {
                    window = windows.Item(i);
                    if (window == null || (IntPtr)(long)((dynamic)window).HWND != foreground || !IsVisibleTab(window))
                    {
                        continue;
                    }

                    string location = ((dynamic)window).LocationURL;
                    return GetForegroundWindow() == foreground &&
                           Uri.TryCreate(location, UriKind.Absolute, out Uri uri) && uri.IsFile
                        ? Path.TrimEndingDirectorySeparator(uri.LocalPath)
                        : null;
                }
                catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
                {
                    // This window may have closed while its automation object was being queried.
                }
                finally
                {
                    if (window != null)
                    {
                        Marshal.ReleaseComObject(window);
                    }
                }
            }
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException)
        {
            // Explorer may be restarting.
        }
        finally
        {
            if (collection != null)
            {
                Marshal.ReleaseComObject(collection);
            }
        }

        return null;
    }

    private static bool IsVisibleTab(object window)
    {
        if (window is not IServiceProvider services ||
            services.QueryService(TopLevelBrowser, ShellBrowser, out object browser) < 0 ||
            browser == null)
        {
            return false;
        }

        try
        {
            // Explorer tabs share an automation HWND. The individual shell browser has its own window.
            return ((IShellBrowser)browser).GetWindow(out IntPtr tab) == 0 && IsWindowVisible(tab);
        }
        finally
        {
            Marshal.ReleaseComObject(browser);
        }
    }

    public void Dispose()
    {
        stopping = true;
    }

    [ComImport, Guid("6D5140C1-7436-11CE-8034-00AA006009FA"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IServiceProvider
    {
        [PreserveSig]
        int QueryService(in Guid service, in Guid iid, [MarshalAs(UnmanagedType.Interface)] out object provider);
    }

    [ComImport, Guid("000214E2-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellBrowser
    {
        [PreserveSig]
        int GetWindow(out IntPtr window);
    }

    [DllImport("user32.dll")]
    private static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr window, StringBuilder name, int maximumLength);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindowVisible(IntPtr window);
}
