#Requires -Version 5.1
<#
.SYNOPSIS
    Build GPUSwitch as a minimal onedir application (PyInstaller + safe UPX).

.DESCRIPTION
    Pipeline:
      1. PyInstaller with GPUSwitch.spec (onedir, optimize=2, filtered binaries).
      2. Force-compress only the Qt DLLs that PyInstaller skips because of CFG
         protection but that are safe to pack.
      3. Verify that every "never compress" DLL is still uncompressed.
      4. Launch the result and wait for the real main window (class 'GPUSwitch').

    Never-compressed files (packing them breaks the app):
        Qt6Gui.dll, qwindows.dll, qmodernwindowsstyle.dll, qico.dll,
        VCRUNTIME140*.dll, MSVCP140*.dll

.PARAMETER Python
    Interpreter used for the build. Defaults to .venv\Scripts\python.exe.

.PARAMETER UpxDir
    Directory containing upx.exe. Defaults to D:\PythonProjects\UPX, then PATH.

.PARAMETER NoVerify
    Skip the post-build launch test.

.PARAMETER KeepOpen
    Leave the verification instance running for manual inspection.

.EXAMPLE
    pwsh -NoProfile -ExecutionPolicy Bypass -File .\build.ps1

.EXAMPLE
    pwsh -File .\build.ps1 -NoVerify
#>
[CmdletBinding()]
param(
    [string]$Python = '',
    [string]$UpxDir = '',
    [switch]$NoVerify,
    [switch]$KeepOpen
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$Root     = $PSScriptRoot
$Spec     = Join-Path $Root 'GPUSwitch.spec'
$DistDir  = Join-Path $Root 'dist\GPUSwitch'
$BuildDir = Join-Path $Root 'build\GPUSwitch'
$Internal = Join-Path $DistDir '_internal'
$Exe      = Join-Path $DistDir 'GPUSwitch.exe'

# DLLs that MUST stay uncompressed.
$NeverUpx = @(
    'Qt6Gui.dll'
    'qwindows.dll'
    'qmodernwindowsstyle.dll'
    'qico.dll'
    'VCRUNTIME140.dll'
    'VCRUNTIME140_1.dll'
    'MSVCP140.dll'
    'MSVCP140_1.dll'
    'MSVCP140_2.dll'
)

# DLLs that are safe to force-compress after the build.
# PyInstaller skips these due to CFG protection; --force is safe for them.
$ForceUpx = @(
    'PySide6\Qt6Core.dll'
    'PySide6\Qt6Widgets.dll'
    'PySide6\Qt6Network.dll'
)

function Write-Step([string]$Text) {
    Write-Host ''
    Write-Host "==> $Text" -ForegroundColor Cyan
}

function Test-UpxPacked([string]$Path) {
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    return [System.Text.Encoding]::ASCII.GetString($bytes).Contains('UPX!')
}

function Get-TreeSize([string]$Path) {
    if (-not (Test-Path $Path)) { return [long]0 }
    return [long](Get-ChildItem $Path -Recurse -File | Measure-Object -Property Length -Sum).Sum
}

function Remove-Tree([string]$Path) {
    if (-not (Test-Path $Path)) { return }
    $last = $null
    for ($i = 0; $i -lt 5; $i++) {
        try {
            Get-ChildItem $Path -Recurse -Force -File -ErrorAction SilentlyContinue |
                ForEach-Object { try { $_.Attributes = [System.IO.FileAttributes]::Normal } catch { } }
            Remove-Item $Path -Recurse -Force -ErrorAction Stop
            return
        } catch {
            $last = $_
            Start-Sleep -Milliseconds 500
        }
    }
    throw "Could not remove ${Path}: $($last.Exception.Message)"
}

# ---------------------------------------------------------------- resolve tools
if (-not $Python) {
    $venvPy = Join-Path $Root '.venv\Scripts\python.exe'
    $Python = if (Test-Path $venvPy) { $venvPy } else { 'python' }
}
if (Test-Path $Python) {
    $PythonExe = (Resolve-Path $Python).Path
} else {
    $cmd = Get-Command $Python -ErrorAction SilentlyContinue
    if (-not $cmd) { throw "Python interpreter not found: $Python" }
    $PythonExe = $cmd.Source
}

if (-not $UpxDir) {
    $probe = @('D:\PythonProjects\UPX')
    $upxCmd = Get-Command upx -ErrorAction SilentlyContinue
    if ($upxCmd) { $probe += (Split-Path $upxCmd.Source -Parent) }
    foreach ($dir in $probe) {
        if ($dir -and (Test-Path (Join-Path $dir 'upx.exe'))) { $UpxDir = $dir; break }
    }
}
$UpxExe = if ($UpxDir -and (Test-Path (Join-Path $UpxDir 'upx.exe'))) { Join-Path $UpxDir 'upx.exe' } else { $null }
if (-not $UpxExe) {
    Write-Warning 'upx.exe not found - skipping UPX (result will be about 39 MB).'
}

if (-not (Test-Path $Spec)) { throw "Spec file not found: $Spec" }

Write-Host "Python : $PythonExe"
Write-Host "Spec   : $Spec"
Write-Host "UPX    : $(if ($UpxExe) { $UpxExe } else { '(not found)' })"

# --------------------------------------------------------------------- build
Write-Step 'Cleaning previous output'
$running = @(Get-Process -Name GPUSwitch -ErrorAction SilentlyContinue)
if ($running.Count -gt 0) {
    Write-Host ("  stopping {0} running instance(s)" -f $running.Count)
    $running | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 800
}
foreach ($dir in @($DistDir, $BuildDir)) { Remove-Tree $dir }

Write-Step 'Running PyInstaller'
$pyArgs = @('-m', 'PyInstaller', '--noconfirm', '--clean')
if ($UpxExe) { $pyArgs += @('--upx-dir', (Split-Path $UpxExe -Parent)) }
$pyArgs += $Spec

& $PythonExe @pyArgs
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed with exit code $LASTEXITCODE" }
if (-not (Test-Path $Exe)) { throw "Build finished but $Exe is missing." }

# ------------------------------------------------------------- safe force UPX
if ($UpxExe) {
    Write-Step 'Force-compressing safe Qt DLLs'
    foreach ($rel in $ForceUpx) {
        $path = Join-Path $Internal $rel
        if (-not (Test-Path $path)) { Write-Warning "skip (missing): $rel"; continue }
        if (Test-UpxPacked $path) {
            Write-Host ("  already packed : {0}" -f $rel)
            continue
        }
        $before = (Get-Item $path).Length
        & $UpxExe --force --lzma -q $path | Out-Null
        $code  = $LASTEXITCODE
        $after = (Get-Item $path).Length
        $ratio = if ($before -gt 0) { 100.0 * $after / $before } else { 0 }
        Write-Host ("  {0,-34} {1,10:N0} -> {2,10:N0} ({3,5:N1}%)  exit={4}" -f $rel, $before, $after, $ratio, $code)
        if ($code -ne 0) { Write-Warning "UPX failed on $rel" }
    }
}

# ------------------------------------------------------- verify protected DLLs
Write-Step 'Verifying protected DLLs are uncompressed'
$packed = @()
foreach ($name in $NeverUpx) {
    $files = @(Get-ChildItem $Internal -Recurse -File -Filter $name -ErrorAction SilentlyContinue)
    if ($files.Count -eq 0) { Write-Warning "missing: $name"; continue }
    foreach ($f in $files) {
        if (Test-UpxPacked $f.FullName) { $packed += $f.FullName }
    }
}
if ($packed.Count -gt 0) {
    $packed | ForEach-Object { Write-Host "  PACKED (bad): $_" -ForegroundColor Red }
    throw 'Protected DLLs are UPX-packed; the app would fail to start or lose the Win11 style.'
}
Write-Host '  all protected DLLs are uncompressed' -ForegroundColor Green

# ------------------------------------------------------------------ launch test
if (-not $NoVerify) {
    Write-Step 'Launch test'

    if (-not ('GpuSwitchWindowProbe' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class GpuSwitchWindowProbe
{
    private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hWnd, StringBuilder buffer, int maxCount);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(IntPtr hWnd, StringBuilder buffer, int maxCount);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(IntPtr hWnd);

    // Returns "class|title" for every visible top-level window of the process.
    // The Qt main window uses a Win32 class like "Qt6111QWindowIcon"; an error
    // dialog uses "#32770". Both may share the title "GPUSwitch".
    public static string[] WindowsForProcess(int processId)
    {
        var windows = new List<string>();
        EnumWindows(delegate (IntPtr hWnd, IntPtr lParam)
        {
            uint pid;
            GetWindowThreadProcessId(hWnd, out pid);
            if (pid == (uint)processId && IsWindowVisible(hWnd))
            {
                var cls = new StringBuilder(256);
                GetClassName(hWnd, cls, cls.Capacity);
                var title = new StringBuilder(256);
                GetWindowText(hWnd, title, title.Capacity);
                windows.Add(cls.ToString() + "|" + title.ToString());
            }
            return true;
        }, IntPtr.Zero);
        return windows.ToArray();
    }
}
'@
    }

    Get-Process -Name GPUSwitch -ErrorAction SilentlyContinue | Stop-Process -Force
    Start-Sleep -Milliseconds 300

    $proc = Start-Process -FilePath $Exe -PassThru
    $deadline = (Get-Date).AddSeconds(25)
    $mainFound = $false
    $errorDialog = $false

    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Milliseconds 500
        $proc.Refresh()
        if ($proc.HasExited) { break }
        foreach ($w in [GpuSwitchWindowProbe]::WindowsForProcess($proc.Id)) {
            $parts = $w -split '\|', 2
            $cls = $parts[0]
            $title = if ($parts.Count -gt 1) { $parts[1] } else { '' }
            if ($cls -eq '#32770') { $errorDialog = $true }
            elseif ($cls -like 'Qt*QWindowIcon' -and $title -eq 'GPUSwitch') { $mainFound = $true }
        }
        if ($mainFound -or $errorDialog) { break }
    }

    if ($mainFound) {
        $mem = [math]::Round((Get-Process -Id $proc.Id).WorkingSet64 / 1MB, 1)
        Write-Host "  OK: main window is up (Qt window, title 'GPUSwitch'), $mem MB" -ForegroundColor Green

        # The Win11 look requires qmodernwindowsstyle.dll to be loaded.
        $styleLoaded = $false
        try {
            $styleLoaded = @((Get-Process -Id $proc.Id).Modules |
                Where-Object { $_.ModuleName -like '*modernwindows*' }).Count -gt 0
        } catch { }
        if ($styleLoaded) {
            Write-Host '  Win11 style plugin loaded' -ForegroundColor Green
        } else {
            Write-Warning 'qmodernwindowsstyle.dll was not loaded - the UI will use an older style.'
        }

        if (-not $KeepOpen) { Stop-Process -Id $proc.Id -Force }
    } else {
        $exited = $proc.HasExited
        $exitCode = if ($exited) { $proc.ExitCode } else { $null }
        if (-not $KeepOpen) { Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue }
        if ($errorDialog) { throw 'The app showed an error dialog (class #32770) instead of the main window.' }
        if ($exited) { throw "The app exited early (code $exitCode)." }
        throw 'Timed out waiting for the main window.'
    }
}

# --------------------------------------------------------------------- summary
$total = Get-TreeSize $DistDir
$count = @(Get-ChildItem $DistDir -Recurse -File).Count
Write-Step 'Result'
Write-Host ("  output : {0}" -f $DistDir)
Write-Host ("  size   : {0:N2} MB in {1} files" -f ($total / 1MB), $count)
Write-Host ''
Write-Host '  Distribute the whole dist\GPUSwitch folder, not just GPUSwitch.exe.' -ForegroundColor Yellow
