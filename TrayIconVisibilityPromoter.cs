using System;
using System.ComponentModel;
using System.IO;
using System.Security;
using System.Windows.Forms;
using Microsoft.Win32;

internal static class TrayIconVisibilityPromoter
{
    private const string ExplorerSettings = @"Control Panel\NotifyIconSettings";
    private const string QuickFoldersSettings = @"Software\QuickFolders\TrayPromotion";
    private const int RetryLimit = 20;

    public static void PromoteWhenReady(IContainer components, NotifyIcon icon)
    {
        string path = Environment.ProcessPath;
        if (path == null)
        {
            return;
        }

        var timer = new Timer(components) { Interval = 250 };
        int attempts = 0;
        timer.Tick += (_, _) =>
        {
            if (TryPromote(path, out bool changed) || ++attempts >= RetryLimit)
            {
                timer.Stop();
                if (changed)
                {
                    icon.Visible = false;
                    icon.Visible = true;
                }
            }
        };
        timer.Start();
    }

    private static bool TryPromote(string path, out bool changed)
    {
        changed = false;
        try
        {
            using var settings = Registry.CurrentUser.CreateSubKey(QuickFoldersSettings);
            if (Equals(settings.GetValue(path), 1))
            {
                return true;
            }

            using var explorer = Registry.CurrentUser.OpenSubKey(ExplorerSettings, writable: true);
            if (explorer == null || !TryPromoteEntries(explorer, path, out changed))
            {
                return false;
            }

            // Remember successful promotion so a later Windows taskbar choice takes precedence.
            settings.SetValue(path, 1, RegistryValueKind.DWord);
        }
        catch (Exception ex) when (ex is UnauthorizedAccessException or IOException or SecurityException)
        {
            // The tray icon and global hotkey still work if Explorer's settings are unavailable.
        }

        return true;
    }

    internal static bool TryPromoteEntries(RegistryKey root, string executablePath, out bool changed)
    {
        bool matched = false;
        changed = false;
        string fullPath = Path.GetFullPath(executablePath);

        foreach (string name in root.GetSubKeyNames())
        {
            using var entry = root.OpenSubKey(name, writable: true);
            if (entry?.GetValue("ExecutablePath") is not string path ||
                !Path.IsPathFullyQualified(path) ||
                !string.Equals(fullPath, Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            matched = true;
            if (!Equals(entry.GetValue("IsPromoted"), 1))
            {
                entry.SetValue("IsPromoted", 1, RegistryValueKind.DWord);
                changed = true;
            }
        }

        return matched;
    }
}
