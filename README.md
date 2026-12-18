# QuickFolders

Open your five most recent folders from the Windows 11 system tray. Hover over the QuickFolders icon or press **Ctrl+Shift+Space**, then click a folder or press **1–5**.

[Download installer](https://github.com/voltura/QuickFolders/releases/latest/download/QuickFolders-Setup.exe) · [Download portable EXE](https://github.com/voltura/QuickFolders/releases/latest/download/QuickFolders.exe) · [Release notes and checksums](https://github.com/voltura/QuickFolders/releases/latest)

## What's new in v1.1.0.1

- **Recent folders survive restarts.** Pause in a folder for about three seconds to add it. QuickFolders saves those visits locally and combines them with Windows’ Recent shortcuts, newest first. If both histories are empty, the menu shows folders from Explorer’s Quick access.
- **Clearer tray menus.** Unused slots say **No recent folder yet**. Larger icons and more space around checkmarks make the menu easier to read at higher Windows scaling.
- **Setup follows Windows.** The installer opens in your Windows app theme and gives **Start with Windows** a full-size, keyboard-accessible checkbox.
- **Easier to find in the tray.** QuickFolders attempts to show its icon in the main tray when it first runs from each location.

## Install on Windows 11

Run **QuickFolders-Setup.exe**. Choose whether QuickFolders should start when you sign in, then finish setup. Close any running copy using **Menu → Exit** before upgrading or uninstalling. Upgrades keep your QuickFolders settings and preselect your existing startup choice.

![QuickFolders dark installer with the Start with Windows checkbox](docs/images/setup-dark.png)

[View the light installer](docs/images/setup-light.png)

Both downloads include the .NET runtime. The EXEs use a self-signed Voltura AB certificate, so Windows may show a SmartScreen warning. The release includes a SHA-512 checksum file for checking the downloads.

## Use QuickFolders

- If the tray icon is behind the arrow, enable **QuickFolders** under **Settings → Personalization → Taskbar → Other system tray icons**.
- Open **Menu** to change the theme, text size, startup choice, or the command used to open folders. Windows can also disable automatic launch under **Settings → Apps → Startup**.
- If the menu is empty, open a folder such as Downloads in File Explorer and stay there briefly. You can leave Windows’ recent-items setting as it is.

## Build from source

Use the .NET 11 SDK, PowerShell 7.4 or newer, and Inno Setup 7.1.1. Run the following on Windows, with the path to your copy of the Inno Setup compiler.

~~~powershell
pwsh -File .\build.ps1 -InnoSetup 'C:\Path\To\ISCC.exe'
~~~

Completed builds are written to a new folder for the version under **artifacts/release**. To sign a build, pass **-SignTool** with the Windows SDK SignTool path and **-CertificateThumbprint** for a code-signing certificate in the current user's certificate store.

## Support

[Report an issue](https://github.com/voltura/QuickFolders/issues) · [Support via Ko-fi](https://ko-fi.com/G2G74W5F8) · [Support via PayPal](https://www.paypal.com/donate?hosted_button_id=7PN65YXN64DBG) · [View the source](https://github.com/voltura/QuickFolders)
