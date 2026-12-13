# Clean-Windows-GUI

**Author:** Chapman Digital LLC

**Website:** [Chapman Digital](https://chapmandigital.com)

**GitHub:** https://github.com/chapmandigital-llc

---

A safe, portable CCleaner / BleachBit-style junk cleaner for Windows 10/11.
Cleans browser and app caches, temp files, crash dumps, logs, shader caches,
Recycle Bin, and more - always with a dry-run preview and confirmation
before anything is deleted.

No installation required. Uses built-in Windows PowerShell 5.1 (also
compatible with PowerShell 7).


## Quick Start

1. Double-click: `ChapmanDigital-Clean-Windows-GUI` (the shortcut)

   * First time after moving or copying this folder to a new PC?
     Double-click `ChapmanDigital_LLC-Clean-Windows-GUI.cmd` once instead.
     Launching the app automatically repairs the shortcut for its new
     folder location - or creates it, if this copy came without one.

2. Approve the Windows administrator (UAC) prompt so machine-wide items
   (`C:\Windows\Temp`, Windows Error Reporting, Delivery Optimization, etc.)
   can be cleaned. If you click No, the app still runs and simply marks
   those items "Skipped: needs admin".

3. Close your web browsers and chat apps first for the most thorough clean.

4. Pick a Preset (or tick categories manually) -> click "Preview" to
   inspect what was found -> click "Clean..." to review and confirm.


## What Each Category Cleans

### Cache

*On by default - safe; apps rebuild these automatically*

* Browsers: Chrome, Edge, Brave, Vivaldi, Opera, Opera GX,
  Firefox (web, code, GPU, shader, and service-worker caches)
* Desktop apps: Microsoft Teams (classic & new), Discord, Slack,
  VS Code (cache & cached VSIXs), Thunderbird, Spotify, Steam
  (HTTP cache, logs, dumps), Adobe Acrobat, Java, Windows Store
  apps, and WinINet / IE cache

### System

*On by default - safe system housekeeping*

* User & Windows Temp folders (only files older than 24 hours)
* User & system Windows Error Reporting (WER) queues/archives
* App crash dumps, system memory dumps, and live kernel reports
* CBS persisted logs and Chkdsk file fragments (`FOUND.*\*.chk`)
* Explorer thumbnail cache and DirectX / NVIDIA / AMD / Intel
  GPU shader caches
* Windows Delivery Optimization cache, Recycle Bin, & DNS flush

### Privacy

*Off by default - **WARNING: SIGNS YOU OUT OF WEBSITES***

* Browser history, cookies, open tabs/sessions, & form history
* Windows Explorer Recent files, Jump Lists, Run / typed-path /
  Open-Save dialog histories (MRUs), and current Clipboard

### Advanced

*Off by default - requires Administrator*

* Windows Update download cache (safely stops and restarts
  Windows Update / BITS; skipped if updates are installing)
* Windows Prefetch files older than 7 days


## Safety Guarantees & What Is Never Touched

* **Dry-run by default:** Neither the GUI nor the CLI deletes anything until
  you explicitly confirm ("Clean..." -> Yes, or `-Execute`).
* **Deliberately NEVER touched:**
  * Saved passwords, payment cards, or autofill data
  * Browser bookmarks (Firefox `places.sqlite` is left intact because
    Firefox stores bookmarks and history in the same file)
  * OneDrive or Microsoft Office offline/sync file caches
  * Windows Registry ("registry cleaning") or free-space wiping
* **Open-app protection:** Running apps are skipped automatically unless you
  tick "Also clean apps that are open". Active/locked files are always
  skipped safely.
* **Link-safe:** Directory junctions and symlinks inside caches or Temp
  folders are never followed, preventing accidental deletion outside
  target folders.
* **Recent-temp protection:** Files modified within the last 24 hours in
  `%TEMP%` and `C:\Windows\Temp` are left alone so active installers and
  live tools (plus `%TEMP%\claude`) are not disrupted.


## Window Features & Tips

* **Sort results:** Click the "Size" or "Files" column header to sort
  numerically and spot the largest space hogs first.
* **Cancel scan:** Click "Cancel scan" to abort a preview scan at any time.
* **Export CSV:** Click "Export CSV..." after a Preview or Clean to save a
  timestamped report of categories, file counts, bytes, and statuses.


## Protecting Custom Files or Folders (Exclude.txt)

Open `Exclude.txt` in the main folder and add one file or folder path per
line. Excluding a folder protects everything inside it.

* Lines starting with `#` and blank lines are ignored.
* Environment variables work across PCs, for example:

  ```text
  %TEMP%\MyProjectBuild
  %LOCALAPPDATA%\Google\Chrome\User Data\Profile 2\Cache
  ```

* On launch, the bottom status bar confirms how many paths are protected.


## Copying to Another PC / Unblocking Zip Downloads

Copy the entire `CD-Clean-Windows-GUI` folder (keeping all of its files
together) to any folder or USB drive.

If downloaded as a `.zip` file from the internet or intranet:

1. Right-click the `.zip` file BEFORE extracting -> click "Properties".
2. Tick "Unblock" at the bottom (if shown) -> click OK.
3. Extract the folder and run `ChapmanDigital_LLC-Clean-Windows-GUI.cmd`
   once to initialize the shortcut.


## Command-Line & Automation (IT / Power Users)

`Source-CD-Clean-Windows-GUI.ps1` opens the window when run with no
options. Give it any cleaning option (or `-Cli`) and it runs from the
command line instead - for scripts, RMM tools, or Scheduled Tasks:

```powershell
# Preview default categories (Cache + System) - deletes nothing:
.\Source-CD-Clean-Windows-GUI.ps1 -Cli

# Clean Cache + System silently from an elevated shell:
.\Source-CD-Clean-Windows-GUI.ps1 -Execute

# Include Privacy and Advanced, even for open apps:
.\Source-CD-Clean-Windows-GUI.ps1 -Include Cache,System,Privacy,Advanced -IgnoreRunning -Execute

# Export a dry-run audit report to CSV without console formatting:
.\Source-CD-Clean-Windows-GUI.ps1 -Include Cache,System,Advanced -PassThru |
    Export-Csv .\clean-audit.csv -NoTypeInformation

# Interactive console mode (auto-elevates via UAC, previews, prompts Y/N):
.\Source-CD-Clean-Windows-GUI.ps1 -Interactive -Execute

# Pass custom exclusions on the command line:
.\Source-CD-Clean-Windows-GUI.ps1 -ExcludePath "C:\Temp\Keep","$env:TEMP\Builds" -Execute
```

For full parameter documentation:

```powershell
Get-Help .\Source-CD-Clean-Windows-GUI.ps1 -Full
```


## Troubleshooting / FAQ

**Q: Why was "Freed" slightly less than "Would free"?**\
A: Windows or a background process had a few cache/temp files locked open
("in use, skipped"). This is normal and safe.

**Q: Why does a browser or game take a moment longer on first launch after?**\
A: The app is rebuilding its web or GPU shader cache. Speed returns to
normal immediately afterward.

**Q: Why was "Windows Update downloads" skipped even as Administrator?**\
A: Windows TrustedInstaller was actively installing updates in the
background. Wait for Windows Update to finish and try again.

**Q: I use a Standard User account and the UAC prompt asks for a separate
administrator's password. What gets cleaned?**\
A: Windows runs the approved app as that administrator account. Approving
UAC cleans the machine-wide items plus the administrator's own profile
(browser/app caches, temp files). Declining UAC cleans your own Standard
User browser/app caches and temp files, and skips the machine-wide items.
To clean both, run it once each way. The note next to the buttons shows
which profile is being cleaned.


## Folder Contents

| File | Purpose |
| --- | --- |
| `ChapmanDigital_LLC-Clean-Windows-GUI.cmd` | Portable launcher (any path/PC) |
| `ChapmanDigital-Clean-Windows-GUI.lnk` | Shortcut (auto-repaired) |
| `Exclude.txt` | Optional paths to never touch |
| `README.md` | This guide |
| `Source-CD-Clean-Windows-GUI.ps1` | The app: window + command-line engine |
| `cd-icon.ico` | Application icon |
| `.gitignore` | Keeps shortcuts and exported CSV reports out of Git |
