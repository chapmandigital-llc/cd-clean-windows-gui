<#
.SYNOPSIS
    CD-Clean-Windows-GUI - CCleaner / BleachBit-style junk cleaner for Windows,
    with a window (default) or from the command line.

.DESCRIPTION
    One file, two ways to use it:

    WINDOW (default - run with no cleaning options)
      Pick what to clean (or a preset), Preview to see what would be removed,
      then Clean (asks for confirmation first). Asks for admin (UAC) on start
      so machine-wide items are included; if you decline, it still runs and
      those items show as "needs admin".

    COMMAND LINE (any of -Cli, -Include, -Execute, -PassThru, -IgnoreRunning,
    -ExcludePath, -Interactive)
      PREVIEW (dry run) by default; nothing is deleted unless -Execute is given.

    Categories (-Include):
      Cache    Browser + app caches (Chrome/Edge/Brave/Vivaldi/Opera/Opera GX/
               Firefox, Discord, Slack, Teams, VS Code, Spotify, Steam, Java,
               Thunderbird, Store apps). Apps rebuild these.            [default]
      System   User + Windows temp (older than 24h), crash dumps, Windows Error
               Reporting, CBS logs, chkdsk fragments, thumbnail/shader
               caches, Delivery Optimization, Recycle Bin, DNS cache.   [default]
      Privacy  Browser history/cookies/sessions/form history, Recent items, jump
               lists, Run/Explorer MRUs, clipboard. LOGS YOU OUT OF WEBSITES.
      Advanced Windows Update download cache, old Prefetch files.

    Items owned by a running app are skipped (close the app or use
    -IgnoreRunning). Items under C:\Windows / ProgramData need admin rights
    and are reported as "needs admin" otherwise. Locked files are skipped.
    Junctions/symlinks inside a target are never followed. Windows Update /
    BITS are stopped while their download cache is cleaned and restarted
    afterwards.

    Deliberately NOT touched: saved passwords, autofill/card data (Chromium
    "Web Data"), Firefox places.sqlite (history + bookmarks share one file),
    OneDrive/Office file caches, free-space wiping, registry "cleaning".

    Folder layout (copy the whole folder; it works from any location):
      CD-Clean-Windows-GUI\
        ChapmanDigital_LLC-Clean-Windows-GUI.cmd     works from anywhere
        ChapmanDigital-Clean-Windows-GUI.lnk         repaired on every launch
        Exclude.txt                                  paths to never touch
        README.md                                    user guide
        Source-CD-Clean-Windows-GUI.ps1              this file
        cd-icon.ico                                  app icon

    Shortcuts store full paths and break when the folder is copied or moved,
    so every window launch rewrites ChapmanDigital-Clean-Windows-GUI.lnk for
    the current location. On a new PC, start it once with the .cmd launcher.

.PARAMETER Cli
    Run from the command line instead of opening the window (only needed when
    no other cleaning option is given, e.g. for a plain default preview).
.PARAMETER Execute
    Command line: actually delete (without it, only a preview is shown).
.PARAMETER Include
    Command line: categories - Cache, System, Privacy, Advanced. Default: Cache, System.
.PARAMETER IgnoreRunning
    Command line: also clean items of apps that are open.
.PARAMETER ExcludePath
    Command line: extra files/folders never to touch. Quotes and %VARIABLES% are fine.
.PARAMETER PassThru
    Command line: emit result objects (pipe to Export-Csv etc.) instead of a table.
.PARAMETER Interactive
    Command line: relaunch as admin (UAC) if needed, show a preview and ask Y/N
    before deleting (with -Execute), wait for Enter before closing. Can't be
    combined with -PassThru.
.PARAMETER SmokeTest
    Window test: opens the window (off-screen), cancels one scan, runs a
    Preview, prints results and layout checks, and closes. Deletes nothing.
.PARAMETER SmokeShot
    With -SmokeTest: also save a PNG screenshot of the window to this path.

.EXAMPLE
    .\Source-CD-Clean-Windows-GUI.ps1                     # open the window
.EXAMPLE
    .\Source-CD-Clean-Windows-GUI.ps1 -Cli                # preview Cache + System
.EXAMPLE
    .\Source-CD-Clean-Windows-GUI.ps1 -Execute            # clean Cache + System
.EXAMPLE
    .\Source-CD-Clean-Windows-GUI.ps1 -Include Cache,System,Privacy -Execute
.EXAMPLE
    .\Source-CD-Clean-Windows-GUI.ps1 -Include Cache -PassThru | Export-Csv clean.csv -NoTypeInformation

.NOTES
    Author: Chapman Digital LLC
#>
#Requires -Version 5.1
[CmdletBinding()]
param(
    # ---- Command-line mode (any of these runs the cleaner without the window)
    [switch]$Cli,
    [switch]$Execute,
    [ArgumentCompleter({
        param($cmd, $param, $wordToComplete)
        'Cache', 'System', 'Privacy', 'Advanced' | Where-Object { $_ -like "$wordToComplete*" }
    })]
    [string[]]$Include,
    [switch]$IgnoreRunning,
    [string[]]$ExcludePath,
    [switch]$PassThru,
    [switch]$Interactive,
    # ---- Window testing
    [switch]$SmokeTest,
    [string]$SmokeShot
)

# =============================================================================
# CLEANING ENGINE
# Runs as-is for the command line, and as the window's background job (the
# window passes this block's text to a separate runspace).
# =============================================================================
$Engine = {
    [CmdletBinding()]
    param(
        [switch]$Execute,
        [ArgumentCompleter({
            param($cmd, $param, $wordToComplete)
            'Cache', 'System', 'Privacy', 'Advanced' | Where-Object { $_ -like "$wordToComplete*" }
        })]
        [string[]]$Include = @('Cache', 'System'),
        [switch]$IgnoreRunning,
        # Extra folders/files never to touch (a folder excludes everything under it).
        [string[]]$ExcludePath = @(),
        # Emit result objects (for Export-Csv / logging) instead of a formatted table.
        [switch]$PassThru,
        # For shortcuts: relaunch as admin if needed, preview + ask Y/N before
        # deleting (with -Execute), and wait for Enter before the window closes.
        [switch]$Interactive,
        # Internal, used by the window: add each row's watched app processes
        # (Process column), so a Preview can tell when an app opened or closed.
        [switch]$WithProcess
    )

    $ErrorActionPreference = 'Stop'
    # Accept "Cache,System" as one string too (pwsh -File passes it that way).
    $Include = @($Include -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $bad = $Include | Where-Object { $_ -notin 'Cache', 'System', 'Privacy', 'Advanced' }
    if ($bad) { throw "Unknown category: $($bad -join ', '). Use Cache, System, Privacy, Advanced." }
    $IsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator)

    # -Interactive: relaunch elevated (UAC prompt) with the same options, using
    # this script's absolute path so it works wherever the folder lives.
    if ($Interactive -and $PassThru) { throw '-Interactive and -PassThru cannot be combined (one is for people, the other for pipelines).' }
    if ($Interactive -and -not $IsAdmin) {
        # Rebuild the call as a PowerShell command with every value as a
        # single-quoted literal, then pass it Base64-encoded: no Windows
        # command-line quoting, so commas, spaces, quotes and trailing
        # backslashes in paths all survive intact.
        function ConvertTo-PSLiteral([string]$s) { "'" + $s.Replace("'", "''") + "'" }
        $cmd = '& ' + (ConvertTo-PSLiteral $PSCommandPath)
        foreach ($k in $PSBoundParameters.Keys) {
            $v = $PSBoundParameters[$k]
            if ($v -is [switch]) { if ($v) { $cmd += " -$k" } }
            else { $cmd += " -$k " + ((@($v) | ForEach-Object { ConvertTo-PSLiteral "$_" }) -join ',') }
        }
        $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($cmd))
        $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $encoded)
        try {
            Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $argList -Verb RunAs -ErrorAction Stop
            return
        } catch {
            Write-Warning 'Not elevated (UAC declined) - continuing without admin; machine-wide items will be skipped.'
        }
    }

    $L  = $env:LOCALAPPDATA
    $R  = $env:APPDATA
    $W  = $env:SystemRoot
    $PD = $env:ProgramData
    $X86 = ${env:ProgramFiles(x86)}

    # Never touch these (Claude Code keeps live session data under %TEMP%\claude).
    # Each exclusion is stored in both its given form and its resolved long form:
    # %TEMP% is often an 8.3 short path (C:\Users\JOHNDO~1\...) while Get-Item
    # returns long paths, and a mismatch would silently disable the exclusion.
    # Entries may come quoted (Explorer's "Copy as path") and may use %VARIABLES%.
    $Exclude = @(foreach ($raw in @("$env:TEMP\claude") + $ExcludePath) {
        if (-not $raw) { continue }
        $e = [Environment]::ExpandEnvironmentVariables($raw.Trim().Trim('"').Trim())
        if (-not $e) { continue }
        $e.TrimEnd('\')
        $resolved = Get-Item -LiteralPath $e -Force -ErrorAction SilentlyContinue
        if ($resolved) { $resolved.FullName.TrimEnd('\') }
    }) | Select-Object -Unique

    $Targets = [System.Collections.Generic.List[object]]::new()
    function Add-Target {
        param(
            [string]$Cat, [string]$App, [string]$Item,
            [string[]]$Paths, [string[]]$Process,
            [int]$MinAgeHours = 0, [switch]$Admin,
            [scriptblock]$Action, [scriptblock]$Measure,
            [string[]]$StopServices,   # stopped before deleting, restarted afterwards
            [string]$SkipReason        # target unavailable on this machine
        )
        $Targets.Add([pscustomobject]@{
            Cat = $Cat; App = $App; Item = $Item; Paths = $Paths; Process = $Process
            MinAgeHours = $MinAgeHours; Admin = [bool]$Admin; Action = $Action; Measure = $Measure
            StopServices = $StopServices; SkipReason = $SkipReason
        })
    }

    # --------------------------------------------------------------------------
    # Browsers (Chromium family)
    # --------------------------------------------------------------------------
    $ChromiumCache = 'Cache', 'Code Cache', 'GPUCache', 'DawnCache', 'DawnGraphiteCache', 'DawnWebGPUCache',
                     'Service Worker\CacheStorage', 'Service Worker\ScriptCache'
    $CrProfiles = 'Default', 'Profile *', 'Guest Profile', 'System Profile'
    $Chromium = @(
        @{ App = 'Google Chrome';  Cache = "$L\Google\Chrome\User Data";               Data = "$L\Google\Chrome\User Data";               Profiles = $CrProfiles;       Proc = 'chrome' }
        @{ App = 'Microsoft Edge'; Cache = "$L\Microsoft\Edge\User Data";              Data = "$L\Microsoft\Edge\User Data";              Profiles = $CrProfiles;       Proc = 'msedge' }
        @{ App = 'Brave';          Cache = "$L\BraveSoftware\Brave-Browser\User Data"; Data = "$L\BraveSoftware\Brave-Browser\User Data"; Profiles = $CrProfiles;       Proc = 'brave' }
        @{ App = 'Vivaldi';        Cache = "$L\Vivaldi\User Data";                     Data = "$L\Vivaldi\User Data";                     Profiles = $CrProfiles;       Proc = 'vivaldi' }
        @{ App = 'Opera';          Cache = "$L\Opera Software\Opera Stable";           Data = "$R\Opera Software\Opera Stable";           Profiles = '.', 'Default';    Proc = 'opera' }
        @{ App = 'Opera GX';       Cache = "$L\Opera Software\Opera GX Stable";        Data = "$R\Opera Software\Opera GX Stable";        Profiles = '.', 'Default';    Proc = 'opera' }
    )
    foreach ($b in $Chromium) {
        $cache = foreach ($p in $b.Profiles) { foreach ($c in $ChromiumCache) { "$($b.Cache)\$p\$c" } }
        $cache += 'ShaderCache', 'GrShaderCache', 'GraphiteDawnCache' | ForEach-Object { "$($b.Cache)\$_" }
        $data = { param($names) foreach ($p in $b.Profiles) { foreach ($n in $names) { "$($b.Data)\$p\$n" } } }

        Add-Target -Cat Cache   -App $b.App -Item 'Internet cache' -Paths $cache -Process $b.Proc
        Add-Target -Cat Privacy -App $b.App -Item 'History'  -Process $b.Proc -Paths (& $data @('History', 'History-journal', 'Visited Links', 'Top Sites', 'Top Sites-journal', 'Shortcuts', 'Shortcuts-journal'))
        Add-Target -Cat Privacy -App $b.App -Item 'Cookies'  -Process $b.Proc -Paths (& $data @('Network\Cookies', 'Network\Cookies-journal', 'Cookies', 'Cookies-journal'))
        Add-Target -Cat Privacy -App $b.App -Item 'Sessions' -Process $b.Proc -Paths (& $data @('Sessions', 'Current Session', 'Current Tabs', 'Last Session', 'Last Tabs'))
    }

    # --------------------------------------------------------------------------
    # Firefox / Thunderbird
    # --------------------------------------------------------------------------
    $ffL = "$L\Mozilla\Firefox\Profiles\*"
    $ffR = "$R\Mozilla\Firefox\Profiles\*"
    Add-Target -Cat Cache   -App 'Firefox' -Item 'Internet cache' -Process firefox -Paths "$ffL\cache2", "$ffL\startupCache", "$ffL\thumbnails", "$ffL\jumpListCache"
    Add-Target -Cat Privacy -App 'Firefox' -Item 'Cookies'        -Process firefox -Paths "$ffR\cookies.sqlite", "$ffR\cookies.sqlite-wal", "$ffR\cookies.sqlite-shm"
    Add-Target -Cat Privacy -App 'Firefox' -Item 'Form history'   -Process firefox -Paths "$ffR\formhistory.sqlite"
    Add-Target -Cat Privacy -App 'Firefox' -Item 'Sessions'       -Process firefox -Paths "$ffR\sessionstore.jsonlz4", "$ffR\sessionstore-backups"
    Add-Target -Cat Cache   -App 'Thunderbird' -Item 'Cache'      -Process thunderbird -Paths "$L\Thunderbird\Profiles\*\cache2", "$L\Thunderbird\Profiles\*\startupCache"

    # --------------------------------------------------------------------------
    # Electron / desktop apps
    # --------------------------------------------------------------------------
    $ElectronCache = 'Cache', 'Code Cache', 'GPUCache', 'DawnCache', 'DawnGraphiteCache', 'DawnWebGPUCache', 'Service Worker\CacheStorage', 'Service Worker\ScriptCache'
    $Electron = @(
        @{ App = 'Discord';                    Root = "$R\discord";          Proc = 'Discord' }
        @{ App = 'Slack';                      Root = "$R\Slack";            Proc = 'slack' }
        @{ App = 'Microsoft Teams (classic)';  Root = "$R\Microsoft\Teams";  Proc = 'Teams' }
        @{ App = 'Microsoft Teams';            Root = "$L\Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams\EBWebView\*"; Proc = 'ms-teams' }
        @{ App = 'Visual Studio Code';         Root = "$R\Code";             Proc = 'Code' }
    )
    foreach ($e in $Electron) {
        Add-Target -Cat Cache -App $e.App -Item 'Cache' -Process $e.Proc -Paths ($ElectronCache | ForEach-Object { "$($e.Root)\$_" })
    }
    Add-Target -Cat Cache -App 'Visual Studio Code' -Item 'Cached data / VSIX' -Process Code -Paths "$R\Code\CachedData", "$R\Code\CachedExtensionVSIXs"
    Add-Target -Cat Cache -App 'Spotify'     -Item 'Cache'               -Process Spotify  -Paths "$L\Spotify\Data", "$L\Spotify\Browser\Cache"
    Add-Target -Cat Cache -App 'Steam'       -Item 'Web cache, logs, dumps' -Process steam -Paths "$X86\Steam\appcache\httpcache", "$X86\Steam\logs", "$X86\Steam\dumps"
    Add-Target -Cat Cache -App 'Java'        -Item 'Deployment cache'    -Paths "$env:USERPROFILE\AppData\LocalLow\Sun\Java\Deployment\cache"
    Add-Target -Cat Cache -App 'Adobe Acrobat' -Item 'Web cache'         -Process Acrobat, AcroRd32 -Paths "$L\Adobe\AcroCef\DC\Acrobat\Cache"
    Add-Target -Cat Cache -App 'Windows Store apps' -Item 'App web cache / temp' -Paths "$L\Packages\*\AC\INetCache", "$L\Packages\*\AC\Temp"
    Add-Target -Cat Cache -App 'Internet Explorer / WinINet' -Item 'Temporary Internet Files' -Paths "$L\Microsoft\Windows\INetCache"

    # --------------------------------------------------------------------------
    # Windows - per user
    # --------------------------------------------------------------------------
    Add-Target -Cat System -App 'Windows' -Item 'User temp (>24h old)'   -Paths $env:TEMP -MinAgeHours 24
    Add-Target -Cat System -App 'Windows' -Item 'Error reports (user)'   -Paths "$L\Microsoft\Windows\WER\ReportArchive", "$L\Microsoft\Windows\WER\ReportQueue", "$L\Microsoft\Windows\WER\Temp"
    Add-Target -Cat System -App 'Windows' -Item 'App crash dumps'        -Paths "$L\CrashDumps"
    Add-Target -Cat System -App 'Windows' -Item 'Thumbnail cache'        -Paths "$L\Microsoft\Windows\Explorer\thumbcache_*.db"
    Add-Target -Cat System -App 'Windows' -Item 'DirectX / GPU shader cache' -Paths "$L\D3DSCache", "$L\NVIDIA\DXCache", "$L\NVIDIA\GLCache", "$L\AMD\DxCache", "$L\AMD\GLCache", "$L\Intel\ShaderCache"

    Add-Target -Cat System -App 'Windows' -Item 'Recycle Bin' `
        -Measure {
            $s = [int64]0
            foreach ($i in (New-Object -ComObject Shell.Application).NameSpace(10).Items()) {
                $n = [int64]$i.Size                                   # numeric FolderItem.Size
                if (-not $n) { try { $n = [int64]$i.ExtendedProperty('Size') } catch { $n = 0 } }
                $s += $n
            }
            $s
        } `
        -Action  {
            # Empties the bins of all drives directly through the shell. (Clear-RecycleBin
            # in PowerShell 5.1 can throw on an empty second drive, with an error text
            # that depends on the Windows language.)
            if (-not ('Native.RecycleBin' -as [type])) {
                Add-Type -Namespace Native -Name RecycleBin -MemberDefinition '[DllImport("shell32.dll", EntryPoint = "SHEmptyRecycleBinW", CharSet = CharSet.Unicode)] public static extern int SHEmptyRecycleBin(IntPtr hwnd, string pszRootPath, uint dwFlags);'
            }
            # 0x7 = no confirmation, no progress window, no sound; $null = all drives.
            $hr = [Native.RecycleBin]::SHEmptyRecycleBin([IntPtr]::Zero, $null, 0x7)
            # 0 = emptied; 0x8000FFFF (E_UNEXPECTED) = it was already empty.
            if ($hr -ne 0 -and $hr -ne -2147418113) { Clear-RecycleBin -Force -ErrorAction SilentlyContinue }
        }
    Add-Target -Cat System -App 'Windows' -Item 'DNS cache' -Action { ipconfig /flushdns | Out-Null }

    # --------------------------------------------------------------------------
    # Windows - machine wide (admin)
    # --------------------------------------------------------------------------
    Add-Target -Cat System -Admin -App 'Windows' -Item 'Windows temp (>24h old)' -Paths "$W\Temp" -MinAgeHours 24
    Add-Target -Cat System -Admin -App 'Windows' -Item 'Error reports (system)'  -Paths "$PD\Microsoft\Windows\WER\ReportArchive", "$PD\Microsoft\Windows\WER\ReportQueue", "$PD\Microsoft\Windows\WER\Temp"
    Add-Target -Cat System -Admin -App 'Windows' -Item 'Memory dumps'            -Paths "$W\MEMORY.DMP", "$W\Minidump", "$W\LiveKernelReports\*.dmp"
    Add-Target -Cat System -Admin -App 'Windows' -Item 'CBS persisted logs'      -Paths "$W\Logs\CBS\CbsPersist_*"
    Add-Target -Cat System -Admin -App 'Windows' -Item 'Chkdsk file fragments'   -Paths "$env:SystemDrive\FOUND.*\*.chk"
    Add-Target -Cat System -Admin -App 'Windows' -Item 'Delivery Optimization cache' `
        -Measure {
            # Ask Delivery Optimization itself: its CacheSizeBytes is exactly what
            # Delete-DeliveryOptimizationCache removes, wherever it keeps the cache.
            $snap = Get-DeliveryOptimizationPerfSnap -WarningAction SilentlyContinue -ErrorAction SilentlyContinue
            if ($snap -and $null -ne $snap.CacheSizeBytes) { [int64]$snap.CacheSizeBytes }
            else { (Get-ChildItem "$W\ServiceProfiles\NetworkService\AppData\Local\Microsoft\Windows\DeliveryOptimization\Cache" -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum }
        } `
        -Action  { Delete-DeliveryOptimizationCache -Force } `
        -SkipReason $(if (-not (Get-Command Delete-DeliveryOptimizationCache -ErrorAction SilentlyContinue)) { 'cmdlet not available on this edition' })

    Add-Target -Cat Advanced -Admin -App 'Windows' -Item 'Windows Update downloads' -Paths "$W\SoftwareDistribution\Download" -StopServices wuauserv, bits
    Add-Target -Cat Advanced -Admin -App 'Windows' -Item 'Prefetch (>7 days old)'   -Paths "$W\Prefetch\*.pf" -MinAgeHours 168

    # --------------------------------------------------------------------------
    # Privacy - Windows
    # --------------------------------------------------------------------------
    Add-Target -Cat Privacy -App 'Windows Explorer' -Item 'Recent items + jump lists' -Paths "$R\Microsoft\Windows\Recent\*.lnk", "$R\Microsoft\Windows\Recent\AutomaticDestinations", "$R\Microsoft\Windows\Recent\CustomDestinations"
    Add-Target -Cat Privacy -App 'Windows Explorer' -Item 'Run / typed paths / dialog MRUs' -Action {
        $base = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer'
        foreach ($k in "$base\RunMRU", "$base\TypedPaths") {
            if (Test-Path $k) {
                $names = (Get-Item $k).Property
                if ($names) { Remove-ItemProperty -Path $k -Name $names -ErrorAction SilentlyContinue }
            }
        }
        foreach ($k in "$base\RecentDocs", "$base\ComDlg32\OpenSavePidlMRU", "$base\ComDlg32\LastVisitedPidlMRU") {
            if (Test-Path $k) { Remove-Item $k -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }
    Add-Target -Cat Privacy -App 'Windows' -Item 'Clipboard' -Action {
        try { Set-Clipboard -Value $null -ErrorAction Stop } catch { cmd /c 'echo off | clip' }
    }

    # --------------------------------------------------------------------------
    # Engine
    # --------------------------------------------------------------------------
    # Windows PowerShell 5.1 (.NET Framework) needs the \\?\ prefix for paths
    # over 260 chars; pwsh 7 (.NET Core) handles long paths natively.
    $UseLongPrefix = $PSVersionTable.PSVersion.Major -lt 6
    function ConvertTo-LongPath([string]$Path) {
        if (-not $UseLongPrefix -or $Path.StartsWith('\\?\')) { return $Path }
        if ($Path.StartsWith('\\')) { return '\\?\UNC\' + $Path.Substring(2) }
        return '\\?\' + $Path
    }
    function ConvertFrom-LongPath([string]$Path) {
        if ($Path.StartsWith('\\?\UNC\')) { return '\\' + $Path.Substring(8) }
        if ($Path.StartsWith('\\?\')) { return $Path.Substring(4) }
        return $Path
    }

    # Exact path or anything below it - "...\claude" must not match "...\claude2".
    function Test-Excluded([string]$Path) {
        $Path = (ConvertFrom-LongPath $Path).TrimEnd('\')
        foreach ($e in $Exclude) {
            if ($Path.Equals($e, [StringComparison]::OrdinalIgnoreCase) -or
                $Path.StartsWith("$e\", [StringComparison]::OrdinalIgnoreCase)) { return $true }
        }
        return $false
    }

    $ReparsePoint = [IO.FileAttributes]::ReparsePoint

    # Walks a folder with .NET (much faster than Get-ChildItem on big caches).
    # Never descends into junctions/symlinks, so a link inside a cache or %TEMP%
    # can't lead the cleaner into a real folder elsewhere on disk.
    function Get-TreeItems([IO.DirectoryInfo]$Root, [datetime]$Cutoff, [bool]$UseAge,
                           [System.Collections.Generic.List[IO.FileInfo]]$Files,
                           [System.Collections.Generic.List[IO.DirectoryInfo]]$Dirs) {
        $stack = [System.Collections.Generic.Stack[IO.DirectoryInfo]]::new()
        $stack.Push($Root)
        while ($stack.Count -gt 0) {
            $d = $stack.Pop()
            # Streamed (no per-folder array); an error such as access denied just
            # ends this folder's listing.
            try {
                foreach ($e in $d.EnumerateFileSystemInfos()) {
                    if (Test-Excluded $e.FullName) { continue }
                    if ($e -is [IO.DirectoryInfo]) {
                        if ($e.Attributes -band $ReparsePoint) { continue }   # don't follow links
                        $Dirs.Add($e); $stack.Push($e)
                    } elseif (-not $UseAge -or $e.LastWriteTime -lt $Cutoff) {
                        $Files.Add($e)
                    }
                }
            } catch { }
        }
    }

    function Get-TargetItems($t) {
        $cut    = (Get-Date).AddHours(-$t.MinAgeHours)
        $useAge = $t.MinAgeHours -gt 0
        $files  = [System.Collections.Generic.List[IO.FileInfo]]::new()
        $dirs   = [System.Collections.Generic.List[IO.DirectoryInfo]]::new()
        foreach ($p in $t.Paths) {
            # Get-Item expands the wildcards; a target root that is itself a link is
            # honoured (e.g. a cache deliberately relocated to another drive).
            foreach ($i in @(Get-Item -Path $p -Force -ErrorAction SilentlyContinue)) {
                if (Test-Excluded $i.FullName) { continue }
                $full = ConvertTo-LongPath $i.FullName
                if ($i.PSIsContainer) {
                    Get-TreeItems ([IO.DirectoryInfo]::new($full)) $cut $useAge $files $dirs
                } elseif (-not $useAge -or $i.LastWriteTime -lt $cut) {
                    $files.Add([IO.FileInfo]::new($full))
                }
            }
        }
        $bytes = [int64]0
        foreach ($f in $files) { try { $bytes += $f.Length } catch { } }   # file may vanish meanwhile
        [pscustomobject]@{ Files = $files; Dirs = $dirs; Bytes = $bytes; Cutoff = $cut }
    }

    # Deepest first; DirectoryInfo.Delete() (non-recursive) only succeeds on an
    # empty folder, so it doubles as the emptiness check. The age check uses the
    # timestamp captured at scan time: deleting the files inside a folder bumps
    # its LastWriteTime to "now", so re-reading it would make every folder we just
    # emptied look new.
    function Remove-EmptyDirs($Dirs, [datetime]$Cutoff, [int]$MinAgeHours) {
        foreach ($d in ($Dirs | Sort-Object { $_.FullName.Length } -Descending)) {
            if ($MinAgeHours -gt 0 -and $d.LastWriteTime -ge $Cutoff) { continue }
            try {
                if ($d.Attributes -band [IO.FileAttributes]::ReadOnly) { $d.Attributes = [IO.FileAttributes]::Directory }
                $d.Delete()
            } catch { }
        }
    }

    function Remove-Files($Files) {
        $freed = [int64]0; $locked = 0
        foreach ($f in $Files) {
            try {
                $len = $f.Length
                if ($f.Attributes -band [IO.FileAttributes]::ReadOnly) { $f.Attributes = [IO.FileAttributes]::Normal }
                $f.Delete()
                $freed += $len
            } catch { $locked++ }
        }
        [pscustomobject]@{ Freed = $freed; Locked = $locked }
    }

    function Format-Size($bytes) {
        if ($null -eq $bytes) { return '' }
        if ($bytes -ge 1GB) { '{0:N2} GB' -f ($bytes / 1GB) }
        elseif ($bytes -ge 1MB) { '{0:N1} MB' -f ($bytes / 1MB) }
        else { '{0:N0} KB' -f ($bytes / 1KB) }
    }

    function Write-Info([string]$Text, [string]$Color = 'Cyan') {
        if (-not $PassThru) { Write-Host $Text -ForegroundColor $Color }
    }

    function Invoke-CleanPass([bool]$DoIt) {
        # Snapshot running processes once instead of calling Get-Process per target.
        $RunningProcs = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($p in (Get-Process -ErrorAction SilentlyContinue)) { [void]$RunningProcs.Add($p.ProcessName) }

        $Execute = $DoIt
        $selected = @($Targets | Where-Object { $Include -contains $_.Cat })
        $n = 0
        foreach ($t in $selected) {
            $n++
            Write-Progress -Activity 'Clean-System' -Status "$($t.App): $($t.Item)" -PercentComplete ($n * 100 / $selected.Count)
            $row = [ordered]@{ Category = $t.Cat; App = $t.App; Item = $t.Item; Files = $null; Bytes = $null; Size = ''; Status = '' }
            if ($WithProcess) { $row.Process = @($t.Process | Where-Object { $_ }) -join ',' }

            if ($t.SkipReason) {
                $row.Status = "Skipped: $($t.SkipReason)"
                [pscustomobject]$row; continue
            }
            if ($t.Admin -and -not $IsAdmin) {
                $row.Status = 'Skipped: needs admin'
                [pscustomobject]$row; continue
            }

            if ($t.Action) {
                $bytes = if ($t.Measure) { try { [int64](& $t.Measure) } catch { $null } } else { $null }
                if ($t.Measure -and -not $bytes) { continue }   # nothing to do
                $row.Bytes = $bytes; $row.Size = Format-Size $bytes
                if ($Execute) {
                    try { & $t.Action; $row.Status = 'Done' }
                    catch { $row.Status = "Failed: $($_.Exception.Message)" }
                } else { $row.Status = 'Would run' }
                [pscustomobject]$row; continue
            }

            $found = Get-TargetItems $t
            if ($found.Files.Count -eq 0) { continue }   # not installed / already clean
            $row.Files = $found.Files.Count
            $row.Bytes = $found.Bytes
            $row.Size  = Format-Size $found.Bytes

            $busy = @($t.Process | Where-Object { $_ -and $RunningProcs.Contains($_) })
            if ($busy.Count -and -not $IgnoreRunning) {
                $row.Status = "Skipped: $($busy -join '/') is running"
                [pscustomobject]$row; continue
            }

            if (-not $Execute) {
                $row.Status = if ($t.StopServices) { "Would clean (stops $($t.StopServices -join ', '))" } else { 'Would clean' }
                [pscustomobject]$row; continue
            }

            # Stop owning services (e.g. Windows Update) first; always restart them.
            $stopped = [System.Collections.Generic.List[string]]::new()
            try {
                if ($t.StopServices -and (Get-Service TrustedInstaller -ErrorAction SilentlyContinue).Status -eq 'Running') {
                    throw 'Windows is installing updates (TrustedInstaller running) - try later'
                }
                foreach ($s in $t.StopServices) {
                    $svc = Get-Service -Name $s -ErrorAction SilentlyContinue
                    if ($svc -and $svc.Status -eq 'Running') {
                        Stop-Service -Name $s -Force -ErrorAction Stop
                        $stopped.Add($s)
                    }
                }
                $res = Remove-Files $found.Files
                Remove-EmptyDirs $found.Dirs $found.Cutoff $t.MinAgeHours
                $row.Bytes = $res.Freed
                $row.Size = Format-Size $res.Freed
                $row.Status = if ($res.Locked) { "Cleaned ($($res.Locked) in use, skipped)" } else { 'Cleaned' }
            } catch {
                $row.Status = "Skipped: $($_.Exception.Message)"
            } finally {
                $stopped.Reverse()
                foreach ($s in $stopped) {
                    try { Start-Service -Name $s -ErrorAction Stop }
                    catch { Write-Warning "Could not restart service '$s': $($_.Exception.Message)" }
                }
            }
            [pscustomobject]$row
        }
        Write-Progress -Activity 'Clean-System' -Completed
    }

    function Show-Result($Rows, [bool]$DoIt) {
        if ($PassThru) { $Rows; return }
        $Rows | Format-Table Category, App, Item, Files, Size, Status -AutoSize -Wrap | Out-Host
        $sum = [int64]0
        foreach ($r in $Rows) { if ($r.Bytes -and $r.Status -match '^(Would|Cleaned|Done)') { $sum += $r.Bytes } }
        $verb = if ($DoIt) { 'Freed' } else { 'Would free' }
        Write-Info ("{0}: {1}" -f $verb, (Format-Size $sum)) Green
        if (-not $IsAdmin -and ($Rows | Where-Object Status -like '*admin*')) {
            Write-Info 'Run from an elevated PowerShell to include the machine-wide items.' Yellow
        }
    }

    function Wait-Close { if ($Interactive) { [void](Read-Host "`nPress Enter to close") } }

    Write-Info "`nCD-Clean-Windows-GUI  |  Categories: $($Include -join ', ')  |  User: $env:USERNAME  |  Admin: $IsAdmin"

    if ($Execute -and $Interactive) {
        # Show exactly what would go, then ask before deleting anything.
        Write-Info 'Scanning (preview)...'
        $preview = @(Invoke-CleanPass $false)
        Show-Result $preview $false
        if (-not ($preview | Where-Object Status -like 'Would*')) { Write-Info 'Nothing to clean.' Green; Wait-Close; return }
        $answer = Read-Host "`nDelete the items marked 'Would clean' / 'Would run'? Type Y to continue"
        if ($answer -notmatch '^(y|yes)$') { Write-Info 'Cancelled - nothing was deleted.' Yellow; Wait-Close; return }
        Write-Info "`nCleaning..."
        Show-Result @(Invoke-CleanPass $true) $true
    } else {
        if (-not $Execute) { Write-Info 'Mode: PREVIEW (dry run - nothing deleted; add -Execute to clean)' }
        else { Write-Info 'Mode: EXECUTE' }
        Show-Result @(Invoke-CleanPass ([bool]$Execute)) ([bool]$Execute)
    }
    Wait-Close
}

# =============================================================================
# EXCLUDE.TXT - used by both the window and the command line
# Optional Exclude.txt (in the app folder, next to this script): one
# file/folder per line that the cleaner must never touch; blank lines and
# # comments are ignored; quotes (Explorer's "Copy as path") are stripped and
# %VARIABLES% are expanded, so e.g. %USERPROFILE%\Downloads\keep works on any PC.
# =============================================================================
$AppRoot = $PSScriptRoot   # the app folder: this script, the .cmd, the shortcut, Exclude.txt
$ExcludeFile = Join-Path $AppRoot 'Exclude.txt'
$ExcludeList = @(if (Test-Path -LiteralPath $ExcludeFile) {
    foreach ($line in (Get-Content -LiteralPath $ExcludeFile)) {
        $t = $line.Trim().Trim('"').Trim()
        if ($t -and -not $t.StartsWith('#')) { [Environment]::ExpandEnvironmentVariables($t).TrimEnd('\') }
    }
}) | Select-Object -Unique

# =============================================================================
# COMMAND-LINE MODE: any cleaning option (or -Cli) runs the engine directly.
# Exclude.txt entries are added to any -ExcludePath given on the command line.
# =============================================================================
$EngineParams = 'Execute', 'Include', 'IgnoreRunning', 'ExcludePath', 'PassThru', 'Interactive'
$CliArgs = @{}
foreach ($k in $PSBoundParameters.Keys) { if ($k -in $EngineParams) { $CliArgs[$k] = $PSBoundParameters[$k] } }
if ($Cli -or $CliArgs.Count) {
    $mergedExclude = @(@($ExcludeList) + @($ExcludePath) | Where-Object { $_ })
    if ($mergedExclude.Count) { $CliArgs['ExcludePath'] = [string[]]$mergedExclude }
    & $Engine @CliArgs
    return
}

# =============================================================================
# WINDOW (GUI)
# =============================================================================
$ErrorActionPreference = 'Stop'

# ---- Elevate (UAC) so machine-wide items are included ----------------------
$IsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $IsAdmin -and -not $SmokeTest) {
    try {
        Start-Process -FilePath (Get-Process -Id $PID).Path -Verb RunAs -ErrorAction Stop -ArgumentList @(
            '-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', "`"$PSCommandPath`"")
        return
    } catch { }   # UAC declined: carry on without admin
}

Add-Type -AssemblyName System.Windows.Forms, System.Drawing
if (-not ('Native.Dpi' -as [type])) {
    Add-Type -Namespace Native -Name Dpi -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetProcessDPIAware();'
}
[void][Native.Dpi]::SetProcessDPIAware()
[System.Windows.Forms.Application]::EnableVisualStyles()


function Format-Size([int64]$Bytes) {
    if ($Bytes -ge 1GB) { '{0:N2} GB' -f ($Bytes / 1GB) }
    elseif ($Bytes -ge 1MB) { '{0:N1} MB' -f ($Bytes / 1MB) }
    else { '{0:N0} KB' -f ($Bytes / 1KB) }
}

# ---- Window ----------------------------------------------------------------
$font = New-Object System.Drawing.Font('Segoe UI', 9)
$form = New-Object System.Windows.Forms.Form
$form.SuspendLayout()   # resumed just before ShowDialog: one layout pass
# Properties in a fixed order. Fonts already scale with DPI (the process is
# DPI-aware); fixed pixel sizes are scaled explicitly with Scale-Px, so
# WinForms' own auto-scaling is off to avoid scaling twice.
$form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
$form.Font          = $font
$form.Text          = 'CD-Clean-Windows-GUI'
$form.StartPosition = 'CenterScreen'

# DPI factor: 1.0 at 100 %, 1.25 at 125 %, 1.5 at 150 % ...
# (measured from the desktop, so the form's window isn't created before ShowDialog)
$g = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero); $dpiScale = $g.DpiX / 96.0; $g.Dispose()
function Scale-Px([int]$Px) { [int][Math]::Round($Px * $dpiScale) }
function New-Pad([int[]]$v) {   # Padding/Margin in logical (96-DPI) pixels: one value or l,t,r,b
    if ($v.Count -eq 1) { $v = @($v[0], $v[0], $v[0], $v[0]) }
    New-Object System.Windows.Forms.Padding((Scale-Px $v[0]), (Scale-Px $v[1]), (Scale-Px $v[2]), (Scale-Px $v[3]))
}

# Size: logical 980x740 (min 820x620), clamped to the screen's working area.
# CenterScreen opens on the monitor under the mouse, so size for that monitor.
$work = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
$edge = Scale-Px 40
$w  = [Math]::Min((Scale-Px 980), $work.Width - $edge);  $h  = [Math]::Min((Scale-Px 740), $work.Height - $edge)
$mw = [Math]::Min((Scale-Px 820), $w);                     $mh = [Math]::Min((Scale-Px 620), $h)
$form.MinimumSize = New-Object System.Drawing.Size($mw, $mh)
$form.Size        = New-Object System.Drawing.Size($w, $h)

if ($SmokeTest) {   # full-size layout, but off-screen and out of the taskbar
    $form.StartPosition = 'Manual'
    $form.Location      = New-Object System.Drawing.Point(-30000, -30000)
    $form.ShowInTaskbar = $false
}
# App icon: cd-icon.ico next to this script; Disk Cleanup's icon as a fallback.
$AppIcon = Join-Path $PSScriptRoot 'cd-icon.ico'
try {
    if (Test-Path -LiteralPath $AppIcon) { $form.Icon = New-Object System.Drawing.Icon($AppIcon) }
    else { $form.Icon = [System.Drawing.Icon]::ExtractAssociatedIcon("$env:SystemRoot\System32\cleanmgr.exe") }
} catch { }

# Repair the app folder's shortcut(s) for wherever this folder lives now.
# Shortcuts store full paths, so a copied/moved folder leaves them pointing at
# the old place. Names don't matter: any .lnk in the app folder that launches
# this app is repaired. Only done in the expected layout, i.e. when a .cmd
# launcher for this app sits in the same folder as this script.
$AppName = Split-Path $PSCommandPath -Leaf   # Source-CD-Clean-Windows-GUI.ps1
$wsh = $null
try {
    $launcher = Get-ChildItem -LiteralPath $AppRoot -Filter *.cmd -File -ErrorAction Stop |
        Where-Object { (Get-Content -LiteralPath $_.FullName -Raw) -like "*$AppName*" } | Select-Object -First 1
    if ($launcher) {
        $wsh      = New-Object -ComObject WScript.Shell
        $psExe    = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $wantArgs = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$PSCommandPath`""
        $wantIcon = if (Test-Path -LiteralPath $AppIcon) { "$AppIcon,0" } else { "$env:SystemRoot\System32\cleanmgr.exe,0" }
        $links = @(Get-ChildItem -LiteralPath $AppRoot -Filter *.lnk -File |
            Where-Object { $wsh.CreateShortcut($_.FullName).Arguments -like "*$AppName*" } | ForEach-Object FullName)
        if (-not $links) { $links = @(Join-Path $AppRoot 'ChapmanDigital-Clean-Windows-GUI.lnk') }   # recreate if deleted
        foreach ($lnkPath in $links) {
            $lnk = $wsh.CreateShortcut($lnkPath)
            if (-not (Test-Path -LiteralPath $lnkPath) -or $lnk.TargetPath -ne $psExe -or
                $lnk.Arguments -ne $wantArgs -or $lnk.IconLocation -ne $wantIcon -or $lnk.WorkingDirectory -ne $PSScriptRoot) {
                $lnk.TargetPath       = $psExe
                $lnk.Arguments        = $wantArgs
                $lnk.WorkingDirectory = $PSScriptRoot
                $lnk.IconLocation     = $wantIcon
                $lnk.WindowStyle      = 7   # minimized: no console flash
                $lnk.Description      = 'CD-Clean-Windows-GUI by Chapman Digital LLC'
                $lnk.Save()
            }
        }
    }
} catch {     # never block the app over a shortcut
} finally {
    if ($wsh) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wsh) }
}

$layout = New-Object System.Windows.Forms.TableLayoutPanel -Property @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 7; Padding = (New-Pad 10) }
# Without an explicit Percent column, column 0 is AutoSize and wide content
# pushes the group boxes and footer past the window's right edge.
[void]$layout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
foreach ($s in 'AutoSize', 'AutoSize', 'AutoSize', 'Percent', 'AutoSize', 'AutoSize', 'AutoSize') {
    if ($s -eq 'Percent') { [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100))) }
    else { [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize'))) }
}
$form.Controls.Add($layout)

# Header row: instructions (left, fills) + logo (top-right)
$header = New-Object System.Windows.Forms.TableLayoutPanel -Property @{
    Dock = 'Fill'; AutoSize = $true; ColumnCount = 2; RowCount = 1
    Margin = ((New-Pad 0)); Padding = ((New-Pad 0))
}
[void]$header.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$header.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$header.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

$logoBox = New-Object System.Windows.Forms.PictureBox -Property @{
    Size = New-Object System.Drawing.Size((Scale-Px 76), (Scale-Px 76)); SizeMode = 'Zoom'
    Anchor = 'Top, Right'; Margin = (New-Pad 12, 6, 2, 0)
}
# Largest image in an .ico file as a Bitmap. Icon.ToBitmap() can't handle the
# PNG-compressed frames modern .ico files use, so PNG frames are read directly.
function Get-IcoLargestBitmap([string]$Path) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    $count = [BitConverter]::ToUInt16($bytes, 4)
    $best = $null; $bestPx = 0
    for ($i = 0; $i -lt $count; $i++) {
        $o = 6 + 16 * $i
        $px = [int]$bytes[$o]; if ($px -eq 0) { $px = 256 }
        if ($px -gt $bestPx) { $bestPx = $px; $best = @{ Len = [BitConverter]::ToInt32($bytes, $o + 8); Off = [BitConverter]::ToInt32($bytes, $o + 12) } }
    }
    if ($best -and $bytes[$best.Off] -eq 0x89 -and $bytes[$best.Off + 1] -eq 0x50) {   # PNG signature
        $ms = New-Object IO.MemoryStream($bytes, $best.Off, $best.Len)
        $img = [System.Drawing.Image]::FromStream($ms)
        $bmp = New-Object System.Drawing.Bitmap($img)   # detach from the stream
        $img.Dispose(); $ms.Dispose()
        return $bmp
    }
    $ico = New-Object System.Drawing.Icon($Path, 256, 256)   # classic BMP frames
    try { $ico.ToBitmap() } finally { $ico.Dispose() }
}
try {
    if (Test-Path -LiteralPath $AppIcon) { $logoBox.Image = Get-IcoLargestBitmap $AppIcon }
    elseif ($form.Icon) { $logoBox.Image = $form.Icon.ToBitmap() }
} catch { }

# Instructions
$howBox = New-Object System.Windows.Forms.GroupBox -Property @{ Text = 'How to use'; Dock = 'Fill'; AutoSize = $true; Padding = (New-Pad 8) }
$how = New-Object System.Windows.Forms.Label -Property @{ AutoSize = $true; Dock = 'Fill'; Text = @"
1.  Choose what to clean below, or pick a preset.
2.  Click Preview to see exactly what would be removed and how much space it frees. Nothing is deleted.
3.  Click Clean. It previews first (or uses your Preview if it is under 2 minutes old and nothing changed) and asks you to confirm before anything is deleted.

Tips:  Close your browsers first - items belonging to open apps are skipped unless you tick "Also clean apps that are open" (files in use are always skipped).  "Privacy" signs you out of websites.  Saved passwords, bookmarks and autofill are never touched.
"@ }
$howBox.Controls.Add($how)
$header.Controls.Add($howBox, 0, 0)
$header.Controls.Add($logoBox, 1, 0)
$layout.Controls.Add($header)

# Options
$optBox = New-Object System.Windows.Forms.GroupBox -Property @{ Text = 'What to clean'; Dock = 'Fill'; AutoSize = $true; Padding = (New-Pad 8) }
$opt = New-Object System.Windows.Forms.FlowLayoutPanel -Property @{ Dock = 'Fill'; AutoSize = $true; FlowDirection = 'TopDown'; WrapContents = $false }
$optBox.Controls.Add($opt)

$presetRow = New-Object System.Windows.Forms.FlowLayoutPanel -Property @{ AutoSize = $true; FlowDirection = 'LeftToRight'; WrapContents = $false; Margin = (New-Pad 0, 0, 0, 6) }
$presetRow.Controls.Add((New-Object System.Windows.Forms.Label -Property @{ Text = 'Preset:'; AutoSize = $true; Margin = (New-Pad 0, 6, 6, 0) }))
$preset = New-Object System.Windows.Forms.ComboBox -Property @{ DropDownStyle = 'DropDownList'; Width = (Scale-Px 340) }
$Presets = [ordered]@{
    'Recommended: Cache + System'              = 'Cache', 'System'
    'Cache + System + Privacy (signs you out)' = 'Cache', 'System', 'Privacy'
    'Everything'                               = 'Cache', 'System', 'Privacy', 'Advanced'
    'Custom'                                   = $null
}
foreach ($k in $Presets.Keys) { [void]$preset.Items.Add($k) }
$presetRow.Controls.Add($preset)
$opt.Controls.Add($presetRow)

function New-Option([string]$Text, [bool]$Warn = $false) {
    $cb = New-Object System.Windows.Forms.CheckBox -Property @{ Text = $Text; AutoSize = $true; Margin = (New-Pad 3, 2, 3, 2) }
    if ($Warn) { $cb.ForeColor = [System.Drawing.Color]::DarkRed }
    $opt.Controls.Add($cb); $cb
}
$Cat = [ordered]@{
    Cache    = New-Option 'Cache  -  browser and app caches (Chrome, Edge, Firefox, Teams, VS Code ...). Safe: apps rebuild them.'
    System   = New-Option 'System  -  temp files, crash/memory dumps, error reports, logs, thumbnail cache, Recycle Bin, DNS cache.'
    Privacy  = New-Option 'Privacy  -  browser history, cookies, open tabs, recent files, clipboard.  SIGNS YOU OUT OF WEBSITES.' $true
    Advanced = New-Option 'Advanced  -  Windows Update download cache and old Prefetch files.'
}
$ignore = New-Option 'Also clean apps that are open (otherwise their items are skipped)'
$ignore.Margin = (New-Pad 3, 8, 3, 2)
$layout.Controls.Add($optBox)

# Presets <-> checkboxes
$script:syncing = $false
$preset.Add_SelectedIndexChanged({
    $sel = $Presets[$preset.SelectedItem]
    if ($null -eq $sel) { return }
    $script:syncing = $true
    foreach ($k in $Cat.Keys) { $Cat[$k].Checked = $sel -contains $k }
    $script:syncing = $false
})
foreach ($cb in $Cat.Values) {
    $cb.Add_CheckedChanged({
        if ($script:syncing) { return }
        $on = @($Cat.Keys | Where-Object { $Cat[$_].Checked })
        $match = 'Custom'
        if ($on.Count) {
            foreach ($k in $Presets.Keys) { if ($Presets[$k] -and (-not (Compare-Object @($Presets[$k]) $on))) { $match = $k } }
        }
        $script:syncing = $true; $preset.SelectedItem = $match; $script:syncing = $false
    })
}
$preset.SelectedIndex = 0

# Buttons
$btnRow = New-Object System.Windows.Forms.FlowLayoutPanel -Property @{ AutoSize = $true; Dock = 'Fill'; FlowDirection = 'LeftToRight'; Margin = (New-Pad 0, 6, 0, 6) }
function New-Button([string]$Text) {
    $b = New-Object System.Windows.Forms.Button -Property @{ Text = $Text; AutoSize = $true; Padding = (New-Pad 10, 3, 10, 3) }
    $btnRow.Controls.Add($b); $b
}
$btnPreview = New-Button 'Preview'
$btnClean   = New-Button 'Clean...'
$btnCancel  = New-Button 'Cancel scan'
$btnExport  = New-Button 'Export CSV...'
$btnClose   = New-Button 'Close'
$btnCancel.Enabled = $false
$btnExport.Enabled = $false
$adminNote  = New-Object System.Windows.Forms.Label -Property @{ AutoSize = $true; Margin = (New-Pad 12, 8, 0, 0) }
# The profile matters on Standard User accounts: approving UAC with another
# account's admin password runs the app (and cleans the profile) of THAT account.
if ($IsAdmin) { $adminNote.Text = "Running as administrator (profile: $env:USERNAME) - all items available."; $adminNote.ForeColor = [System.Drawing.Color]::DarkGreen }
else { $adminNote.Text = "Not running as administrator (profile: $env:USERNAME) - machine-wide items will be skipped."; $adminNote.ForeColor = [System.Drawing.Color]::DarkOrange }
$btnRow.Controls.Add($adminNote)
$layout.Controls.Add($btnRow)
if (-not $SmokeTest) {   # test runs must not react to stray keystrokes
    $form.AcceptButton = $btnPreview
    $form.CancelButton = $btnClose   # Esc closes (blocked while a clean is running)
}

# Results grid
$grid = New-Object System.Windows.Forms.DataGridView -Property @{
    Dock = 'Fill'; ReadOnly = $true; AllowUserToAddRows = $false; AllowUserToDeleteRows = $false
    RowHeadersVisible = $false; SelectionMode = 'FullRowSelect'; AutoSizeColumnsMode = 'Fill'
    BackgroundColor = [System.Drawing.SystemColors]::Window; BorderStyle = 'FixedSingle'
}
$grid.MinimumSize = New-Object System.Drawing.Size(0, (Scale-Px 150))   # results row never collapses
$grid.ColumnHeadersHeightSizeMode = 'AutoSize'                          # header height follows the (DPI-scaled) font
$grid.RowTemplate.Height = Scale-Px 22
foreach ($c in @(@('Category', 10), @('App', 20), @('Item', 26), @('Files', 9), @('Size', 10), @('Status', 30))) {
    $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn -Property @{ Name = $c[0]; HeaderText = $c[0]; FillWeight = $c[1] }
    if ($c[0] -in 'Files', 'Size') { $col.DefaultCellStyle.Alignment = 'MiddleRight' }
    [void]$grid.Columns.Add($col)
}
$layout.Controls.Add($grid)

# Sort Size (and Files) by their numeric value, not as text ("2.5 MB" vs "900 KB").
$grid.Add_SortCompare({
    param($s, $e)
    if ($e.Column.Name -eq 'Size') {
        $a = [int64]$grid.Rows[$e.RowIndex1].Tag; $b = [int64]$grid.Rows[$e.RowIndex2].Tag
    } elseif ($e.Column.Name -eq 'Files') {
        $a = [int64]$e.CellValue1; $b = [int64]$e.CellValue2
    } else { return }
    $e.SortResult = $a.CompareTo($b)
    $e.Handled = $true
})

# Progress bar (visible while a scan/clean runs)
$progress = New-Object System.Windows.Forms.ProgressBar -Property @{ Dock = 'Fill'; Minimum = 0; Maximum = 100; Height = (Scale-Px 14); Visible = $false; Margin = (New-Pad 0, 6, 0, 0) }
$layout.Controls.Add($progress)

# Status bar
$status = New-Object System.Windows.Forms.Label -Property @{ AutoSize = $true; Dock = 'Fill'; Text = 'Ready. Choose options and click Preview.'; Margin = (New-Pad 0, 6, 0, 0) }
$statusFont = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$status.Font = $statusFont
$layout.Controls.Add($status)

# Footer: author credit
$author = New-Object System.Windows.Forms.Label -Property @{
    Text = 'CD-Clean-Windows-GUI  |  Author: Chapman Digital LLC'; AutoSize = $true; Anchor = 'Right'
    ForeColor = [System.Drawing.Color]::Gray; Margin = (New-Pad 0, 8, 0, 0)
}
$layout.Controls.Add($author)

# ---- Running the cleaning engine ($Engine, above) in the background --------
$script:job = $null
$timer = New-Object System.Windows.Forms.Timer -Property @{ Interval = 250 }

$script:lastRows = $null

# Clean... reuses a Preview that is under 2 minutes old and was made with the
# same options and the same apps open, instead of scanning everything again
# before asking to confirm. Changing any option, opening or closing any app
# (e.g. closing Chrome after its cache showed "Skipped: chrome is running"),
# or running a clean, makes the preview stale and Clean... scans again.
$script:previewSignature = $null
$script:previewTime      = [datetime]::MinValue
$script:previewProcs     = $null   # which watched apps were open when the Preview's scan started
$script:scanProcs        = @()     # all process names at the start of the latest scan
$script:watchedProcs     = @()     # the app processes the Preview's items depend on (chrome, ms-teams ...)
function Get-OptionSignature { "$((Get-Selected) -join ',')|$($ignore.Checked)" }
# Only the apps the previewed items depend on are compared: Windows starts and
# stops background processes all the time, and those must not void a Preview.
function Get-RunningAppSignature([string[]]$Running) {
    if (-not $script:watchedProcs) { return '' }
    if ($null -eq $Running) { $Running = @((Get-Process -Name $script:watchedProcs -ErrorAction SilentlyContinue).ProcessName) }
    ($script:watchedProcs | Where-Object { $Running -contains $_ }) -join ','
}
function Test-FreshPreview {
    [bool]$script:lastRows -and $script:previewSignature -eq (Get-OptionSignature) -and
        ((Get-Date) - $script:previewTime).TotalSeconds -lt 120 -and
        $script:previewProcs -eq (Get-RunningAppSignature)
}
function Get-RowTotals($Rows) {   # what a clean would remove: rows marked Would*/Cleaned/Done
    $sum = [int64]0; $n = 0
    foreach ($r in $Rows) { if ($r.Status -match '^(Would|Cleaned|Done)') { $n++; if ($r.Bytes) { $sum += [int64]$r.Bytes } } }
    [pscustomobject]@{ Count = $n; Bytes = $sum }
}

# $CanCancel: scans (previews) can be cancelled; an actual clean cannot.
function Set-Busy([bool]$Busy, [bool]$CanCancel = $false) {
    foreach ($c in @($btnPreview, $btnClean, $preset, $ignore) + @($Cat.Values)) { $c.Enabled = -not $Busy }
    $btnCancel.Enabled = $Busy -and $CanCancel
    $btnExport.Enabled = (-not $Busy) -and [bool]$script:lastRows
    $progress.Value = 0
    $progress.Visible = $Busy
    $form.UseWaitCursor = $Busy
}

function Get-Selected { @($Cat.Keys | Where-Object { $Cat[$_].Checked }) }

function Start-CleanRun([bool]$Execute, [scriptblock]$OnDone) {
    $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $iss.ExecutionPolicy = [Microsoft.PowerShell.ExecutionPolicy]::Bypass
    $rs = [runspacefactory]::CreateRunspace($iss)
    $rs.ApartmentState = 'STA'   # Shell.Application (Recycle Bin) is an STA COM object
    $rs.Open()
    $ps = [PowerShell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($Engine.ToString()).AddParameter('Include', [string[]](Get-Selected)).AddParameter('PassThru', $true).AddParameter('WithProcess', $true)
    if ($Execute)        { [void]$ps.AddParameter('Execute', $true) }
    if ($ignore.Checked) { [void]$ps.AddParameter('IgnoreRunning', $true) }
    if ($ExcludeList)    { [void]$ps.AddParameter('ExcludePath', [string[]]$ExcludeList) }
    # Same moment the engine snapshots running apps for its "is running" checks.
    if (-not $Execute) { $script:scanProcs = @((Get-Process -ErrorAction SilentlyContinue).ProcessName) }
    $script:job = @{ PS = $ps; Handle = $ps.BeginInvoke(); OnDone = $OnDone; Execute = $Execute; Cancelled = $false }
    Set-Busy $true (-not $Execute)
    $status.ForeColor = [System.Drawing.SystemColors]::ControlText
    $status.Text = if ($Execute) { 'Cleaning...' } else { 'Scanning...' }
    $timer.Start()
}

function Stop-CleanJob {
    $j = $script:job
    $script:job = $null
    if (-not $j) { return }
    try { $j.PS.Stop() } catch { }
    try { $j.PS.Runspace.Dispose(); $j.PS.Dispose() } catch { }
}

$timer.Add_Tick({
    $j = $script:job
    if (-not $j) { $timer.Stop(); return }
    try {
        $p = $j.PS.Streams.Progress
        if ($p.Count) {
            $last = $p[$p.Count - 1]
            if (-not $j.Cancelled) { $status.Text = ('{0}  {1}' -f $(if ($j.Execute) { 'Cleaning' } else { 'Scanning' }), $last.StatusDescription) }
            if ($last.PercentComplete -ge 0) { $progress.Value = [Math]::Min(100, [int]$last.PercentComplete) }
            if ($SmokeTest -and $script:smokeCancel -and -not $j.Execute -and -not $j.Handle.IsCompleted) {
                $script:smokeCancel = $false; $btnCancel.PerformClick()
            }
        }
    } catch { }
    if (-not $j.Handle.IsCompleted) { return }
    $timer.Stop()
    $rows = @(); $err = $null; $warn = @()
    try {
        $rows = @($j.PS.EndInvoke($j.Handle))
        if ($j.PS.Streams.Error.Count) { $err = $j.PS.Streams.Error[0].ToString() }
    } catch { $err = $_.Exception.InnerException.Message; if (-not $err) { $err = $_.Exception.Message } }
    try { $warn = @($j.PS.Streams.Warning | ForEach-Object { $_.Message }) } catch { }
    $script:job = $null
    try { $j.PS.Runspace.Dispose(); $j.PS.Dispose() } catch { }
    Set-Busy $false
    if ($SmokeTest -and $script:smokeCancel -and -not $j.Execute) {   # scan beat the first tick
        $script:smokeCancel = $false
        $script:smokeCancelStatus = '(not tested: scan finished before it could be cancelled)'
    }

    if ($j.Cancelled) {
        $status.ForeColor = [System.Drawing.SystemColors]::ControlText
        $status.Text = 'Scan cancelled - nothing was deleted.'
        if ($SmokeTest) { $script:smokeCancelStatus = $status.Text; $btnPreview.PerformClick() }
        return
    }
    # e.g. "Could not restart service 'wuauserv'" from the engine
    if ($warn.Count -and -not $SmokeTest) {
        [void][System.Windows.Forms.MessageBox]::Show($form, "Finished with warnings:`n`n" + ($warn -join "`n"), 'CD-Clean-Windows-GUI', 'OK', 'Warning')
    }
    if ($err -and -not $rows.Count) {
        $status.ForeColor = [System.Drawing.Color]::DarkRed; $status.Text = "Error: $err"
        if (-not $SmokeTest) { [void][System.Windows.Forms.MessageBox]::Show($err, 'CD-Clean-Windows-GUI', 'OK', 'Error') }
        return
    }
    & $j.OnDone $rows
})

function Show-Rows($Rows, [bool]$Executed) {
    $grid.Rows.Clear()
    foreach ($r in $Rows) {
        $i = $grid.Rows.Add($r.Category, $r.App, $r.Item, $r.Files, $r.Size, $r.Status)
        $grid.Rows[$i].Tag = [int64]$r.Bytes   # numeric size, for sorting
        $style = $grid.Rows[$i].DefaultCellStyle
        switch -Wildcard ($r.Status) {
            'Skipped*' { $style.ForeColor = [System.Drawing.Color]::Gray }
            'Failed*'  { $style.ForeColor = [System.Drawing.Color]::DarkRed }
            'Cleaned*' { $style.ForeColor = [System.Drawing.Color]::DarkGreen }
            'Done'     { $style.ForeColor = [System.Drawing.Color]::DarkGreen }
        }
    }
    $script:lastRows = @($Rows)
    $t = Get-RowTotals $Rows
    if ($Executed) { $script:previewSignature = $null }   # after a clean, the old preview is stale
    else {
        $script:previewSignature = Get-OptionSignature; $script:previewTime = Get-Date
        $script:watchedProcs = @($Rows | ForEach-Object { "$($_.Process)" -split ',' } | Where-Object { $_ } |
            ForEach-Object { $_.ToLowerInvariant() } | Sort-Object -Unique)
        $script:previewProcs = Get-RunningAppSignature @($script:scanProcs | ForEach-Object { $_.ToLowerInvariant() })
    }
    $btnExport.Enabled = [bool]$script:lastRows
    $status.ForeColor = if ($Executed) { [System.Drawing.Color]::DarkGreen } else { [System.Drawing.SystemColors]::ControlText }
    $status.Text = if ($Executed) { "Done. Freed $(Format-Size $t.Bytes)." }
                   elseif ($t.Count) { "Preview: $($t.Count) item(s), would free $(Format-Size $t.Bytes). Nothing was deleted." }
                   else { 'Nothing to clean for the selected options.' }
    $t
}

$btnPreview.Add_Click({
    if (-not (Get-Selected)) { [void][System.Windows.Forms.MessageBox]::Show('Tick at least one category.', 'CD-Clean-Windows-GUI'); return }
    Start-CleanRun $false {
        param($rows)
        [void](Show-Rows $rows $false)
        if ($SmokeTest) {
            # Exercise numeric sort and CSV export, then close.
            $script:smokeRows = $rows
            $grid.Sort($grid.Columns['Size'], [System.ComponentModel.ListSortDirection]::Descending)
            if ($grid.Rows.Count -gt 0) {   # 0..-1 would yield @(0, -1) on a clean machine
                $script:smokeSorted = @(0..([Math]::Min(3, $grid.Rows.Count) - 1) | ForEach-Object { $grid.Rows[$_].Cells['Size'].Value })
            }
            $script:smokeCsv = Join-Path ([IO.Path]::GetTempPath()) 'cd-clean-smoke.csv'
            Export-Rows $script:smokeCsv
            # Clean... reuse decision: fresh right after Preview, stale once an option changes
            $fresh = Test-FreshPreview
            if (-not $fresh) {   # say why, for diagnosis
                $nowP = Get-RunningAppSignature
                $why = if (-not $script:previewProcs) { 'no app snapshot was recorded' }
                       elseif ($script:previewProcs -ne $nowP) { 'apps changed: ' + ((Compare-Object ($script:previewProcs -split ',') ($nowP -split ',') | ForEach-Object { "$($_.SideIndicator)$($_.InputObject)" }) -join ' ') }
                       elseif ($script:previewSignature -ne (Get-OptionSignature)) { "options differ: '$script:previewSignature' vs '$(Get-OptionSignature)'" }
                       else { 'age or rows' }
                $fresh = "False [$why]"
            }
            $ignore.Checked = -not $ignore.Checked; $afterChange = Test-FreshPreview; $ignore.Checked = -not $ignore.Checked
            $saved = $script:previewProcs; $script:previewProcs += ',app-closed-since-preview'   # simulate an app list change
            $afterApps = Test-FreshPreview; $script:previewProcs = $saved
            $script:smokeReuse = "after Preview: $fresh (should be True); after an option change: $afterChange; after an app opens/closes: $afterApps (both should be False)"
            # Layout checks, captured while the window is still open
            $optRight =($opt.Controls | ForEach-Object { $_.Right } | Measure-Object -Maximum).Maximum
            $script:smokeLayout = [ordered]@{
                'DPI scale'          = '{0:N2} ({1:N0} %)' -f $dpiScale, ($dpiScale * 100)
                'Screen work area'   = "$($work.Width) x $($work.Height)"
                'Handle precreated'  = "$script:preHandle  (should be False)"
                'Window size'        = "$($form.Width) x $($form.Height)  (min $($form.MinimumSize.Width) x $($form.MinimumSize.Height))"
                'Client size'        = "$($form.ClientSize.Width) x $($form.ClientSize.Height)"
                'Grid height'        = "$($grid.Height) px (> 0: $($grid.Height -gt 0))"
                'Logo loaded'        = "$([bool]$logoBox.Image)$(if ($logoBox.Image) { "  ($($logoBox.Image.Width) px source, shown at $($logoBox.Width) px)" })"
                'Header fits'        = "$($header.Right -le $form.ClientSize.Width)  (howBox right $($header.Left + $howBox.Right), client $($form.ClientSize.Width))"
                'Options fit'        = "$($optRight -le $opt.ClientSize.Width)  (widest option $optRight, panel $($opt.ClientSize.Width))"
                'Footer fits'        = "$($author.Right -le $form.ClientSize.Width)  (footer right $($author.Right))"
            }
            if ($SmokeShot) {
                $bmp = New-Object System.Drawing.Bitmap($form.Width, $form.Height)
                $form.DrawToBitmap($bmp, (New-Object System.Drawing.Rectangle(0, 0, $form.Width, $form.Height)))
                $bmp.Save($SmokeShot, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
            }
            $script:smokeDone = $true
            $form.Close()
        }
    }
})

function Export-Rows([string]$Path) {
    $script:lastRows | Select-Object Category, App, Item, Files, Bytes, Size, Status |
        Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
}

$btnCancel.Add_Click({
    $j = $script:job
    if (-not $j -or $j.Execute) { return }   # an actual clean can't be cancelled midway
    $j.Cancelled = $true
    $btnCancel.Enabled = $false
    $status.Text = 'Cancelling...'
    try { [void]$j.PS.BeginStop($null, $null) } catch { }
})

$btnExport.Add_Click({
    if (-not $script:lastRows) { return }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog -Property @{
        Filter = 'CSV files (*.csv)|*.csv'; DefaultExt = 'csv'
        FileName = "CD-Clean-Windows-$(Get-Date -Format 'yyyy-MM-dd_HHmm').csv"
    }
    try {
        if ($dlg.ShowDialog($form) -ne 'OK') { return }
        try { Export-Rows $dlg.FileName; $status.Text = "Saved $($dlg.FileName)" }
        catch { [void][System.Windows.Forms.MessageBox]::Show($form, $_.Exception.Message, 'CD-Clean-Windows-GUI', 'OK', 'Error') }
    } finally { $dlg.Dispose() }
})

# Ask to confirm the previewed items; on Yes, clean.
function Confirm-Clean($Totals) {
    if (-not $Totals.Count) { $status.Text = 'Nothing to clean for the selected options.'; return }
    $msg = "Delete $($Totals.Count) item(s), freeing about $(Format-Size $Totals.Bytes)?`n`nThe list behind this box shows exactly what will be removed."
    if ($Cat.Privacy.Checked) { $msg += "`n`nPrivacy is selected: you will be signed out of websites." }
    $answer = [System.Windows.Forms.MessageBox]::Show($form, $msg, 'Confirm clean', 'YesNo', 'Warning', 'Button2')
    if ($answer -eq 'Yes') { Start-CleanRun $true { param($rows) [void](Show-Rows $rows $true) } }
    else { $status.Text = 'Cancelled - nothing was deleted.' }
}

$btnClean.Add_Click({
    if (-not (Get-Selected)) { [void][System.Windows.Forms.MessageBox]::Show('Tick at least one category.', 'CD-Clean-Windows-GUI'); return }
    # A recent Preview with the same options is already on screen: confirm straight away.
    if (Test-FreshPreview) { Confirm-Clean (Get-RowTotals $script:lastRows); return }
    # Otherwise preview first, then confirm, then clean.
    Start-CleanRun $false { param($rows) Confirm-Clean (Show-Rows $rows $false) }
})

$btnClose.Add_Click({ $form.Close() })
$form.Add_FormClosing({
    param($s, $e)
    $script:closeReason = "$($e.CloseReason) (timer running: $($timer.Enabled))"
    # A test window closes only when the test itself is finished (it can get
    # keyboard focus while off-screen, so a stray Esc/Alt+F4 must not end it).
    if ($SmokeTest -and -not $script:smokeDone) { $e.Cancel = $true; $script:smokeBlockedClose = $true; return }
    if ($timer.Enabled -and $script:job -and $script:job.Execute) {
        $e.Cancel = $true
        $status.Text = 'Please wait - cleaning in progress.'
        return
    }
    # Closing during a preview: stop the background scan and free its runspace.
    $timer.Stop()
    Stop-CleanJob
})
# Wrap long text inside its group box instead of clipping at the right edge.
function Sync-WrapWidths {
    $w = $howBox.ClientSize.Width - $howBox.Padding.Horizontal - (Scale-Px 4)
    if ($w -gt 50) { $how.MaximumSize = New-Object System.Drawing.Size($w, 0) }
    $w = $optBox.ClientSize.Width - $optBox.Padding.Horizontal - (Scale-Px 12)
    if ($w -gt 50) { foreach ($cb in @($Cat.Values) + $ignore) { $cb.MaximumSize = New-Object System.Drawing.Size($w, 0) } }
}
$form.Add_Resize({ Sync-WrapWidths })
$form.Add_FormClosed({ if ($logoBox.Image) { $logoBox.Image.Dispose() } })
$form.Add_Shown({
    Sync-WrapWidths
    if ($SmokeTest) { $script:smokeCancel = $true; $btnPreview.PerformClick() }   # cancel once, then full preview
})

if ($ExcludeList) { $status.Text += "  ($(@($ExcludeList).Count) path(s) protected by Exclude.txt)" }
$form.ResumeLayout($true)
$script:preHandle = $form.IsHandleCreated   # checked by -SmokeTest: nothing should create it early
[void]$form.ShowDialog()

if ($SmokeTest) {
    "Cancel test:  $script:smokeCancelStatus"
    "Final status: $($status.Text)"
    "Footer:       $($author.Text)"
    if ($script:smokeLayout) { foreach ($k in $script:smokeLayout.Keys) { "{0,-13} {1}" -f "$k`:", $script:smokeLayout[$k] } }
    "Preview reuse: $script:smokeReuse"
    "Watched apps: $($script:watchedProcs -join ', ')  (open at Preview: $(if ($script:previewProcs) { $script:previewProcs } else { 'none' }))"
    "Profile note: $($adminNote.Text)"
    "Exclusions:   $(@($ExcludeList).Count) from Exclude.txt"
    "Window icon:  $(if (Test-Path -LiteralPath $AppIcon) { 'cd-icon.ico' } else { 'fallback' })"
    "Closed by:    $script:closeReason$(if ($script:smokeBlockedClose) { '  [an outside close request was ignored]' })"
    "Rows:         $(@($script:smokeRows).Count)"
    "Top sizes after Size-descending sort: $($script:smokeSorted -join ' > ')"
    if ($script:smokeCsv -and (Test-Path $script:smokeCsv)) {
        "CSV export:   $(@(Import-Csv $script:smokeCsv).Count) rows"
        Remove-Item -LiteralPath $script:smokeCsv -Force
    }
}

# Release window resources (matters when launched from an open PowerShell session).
try {
    $timer.Dispose()
    $form.Dispose()          # also disposes all child controls
    $statusFont.Dispose()
    $font.Dispose()
} catch { }
