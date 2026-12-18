using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using Microsoft.CSharp.RuntimeBinder;

internal readonly record struct RecentFolder(string Path, DateTime SeenAtUtc);

static class RecentFolderProvider
{
    private const string QuickAccessNamespace = "shell:::{679F85CB-0220-4080-B29B-5540CC05AAB6}";
    private static readonly Type ShellApplication = Type.GetTypeFromProgID("Shell.Application");

    public static string[] GetQuickAccessFolders(int maxCount)
    {
        if (ShellApplication == null)
        {
            return Array.Empty<string>();
        }

        var result = new List<string>(maxCount);
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        object shell = null;
        object folder = null;
        object items = null;

        try
        {
            shell = Activator.CreateInstance(ShellApplication);
            folder = ((dynamic)shell).NameSpace(QuickAccessNamespace);
            if (folder == null)
            {
                return Array.Empty<string>();
            }

            items = ((dynamic)folder).Items();
            int count = ((dynamic)items).Count;
            for (int i = 0; i < count && result.Count < maxCount; i++)
            {
                object item = null;
                try
                {
                    item = ((dynamic)items).Item(i);
                    if (item != null && (bool)((dynamic)item).IsFolder &&
                        ((dynamic)item).Path is string path && Path.IsPathFullyQualified(path))
                    {
                        path = Path.TrimEndingDirectorySeparator(path);
                        if (seen.Add(path) && Directory.Exists(path))
                        {
                            result.Add(path);
                        }
                    }
                }
                catch (Exception ex) when (ex is COMException or RuntimeBinderException)
                {
                    // This Quick access entry may have changed during enumeration.
                }
                finally
                {
                    if (item != null) Marshal.ReleaseComObject(item);
                }
            }
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException)
        {
            // Quick access may not be ready yet when Windows signs in.
        }
        finally
        {
            if (items != null) Marshal.ReleaseComObject(items);
            if (folder != null) Marshal.ReleaseComObject(folder);
            if (shell != null) Marshal.ReleaseComObject(shell);
        }

        return result.ToArray();
    }

    public static List<RecentFolder> GetRecentFolders(int maxCount)
    {
        var result = new List<RecentFolder>(maxCount);
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        FileInfo[] files;

        try
        {
            files = new DirectoryInfo(Environment.GetFolderPath(Environment.SpecialFolder.Recent)).GetFiles("*.lnk");
        }
        catch
        {
            return result;
        }

        Array.Sort(files, (a, b) => b.LastWriteTimeUtc.CompareTo(a.LastWriteTimeUtc));

        for (int i = 0; i < files.Length && result.Count < maxCount; i++)
        {
            IShellLink link = null;

            try
            {
                link = (IShellLink)new ShellLink();
                ((IPersistFile)link).Load(files[i].FullName, 0);

                StringBuilder target = new StringBuilder(260);
                link.GetPath(target, target.Capacity, IntPtr.Zero, 0);
                string path = Path.TrimEndingDirectorySeparator(target.ToString());

                if (Path.IsPathFullyQualified(path) && seen.Add(path) && Directory.Exists(path))
                {
                    result.Add(new RecentFolder(path, files[i].LastWriteTimeUtc));
                }
            }
            catch
            {
            }
            finally
            {
                if (link != null)
                {
                    Marshal.ReleaseComObject(link);
                }
            }
        }

        return result;
    }

    [ComImport]
    [Guid("00021401-0000-0000-C000-000000000046")]
    private class ShellLink
    {
    }

    [ComImport]
    [Guid("000214F9-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellLink
    {
        void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszFile, int cchMaxPath, IntPtr pfd, uint fFlags);
        void GetIDList(out IntPtr ppidl);
        void SetIDList(IntPtr pidl);
        void GetDescription([Out] StringBuilder pszName, int cchMaxName);
        void SetDescription(string pszName);
        void GetWorkingDirectory([Out] StringBuilder pszDir, int cchMaxPath);
        void SetWorkingDirectory(string pszDir);
        void GetArguments([Out] StringBuilder pszArgs, int cchMaxPath);
        void SetArguments(string pszArgs);
        void GetHotkey(out short pwHotkey);
        void SetHotkey(short wHotkey);
        void GetShowCmd(out int piShowCmd);
        void SetShowCmd(int iShowCmd);
        void GetIconLocation([Out] StringBuilder pszIconPath, int cchIconPath, out int piIcon);
        void SetIconLocation(string pszIconPath, int iIcon);
        void SetRelativePath(string pszPathRel, uint dwReserved);
        void Resolve(IntPtr hwnd, uint fFlags);
        void SetPath(string pszFile);
    }

}
