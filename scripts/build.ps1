<#
.SYNOPSIS
  Builds the LedgerFerry Windows program (PyInstaller, one folder), proves it
  with smoke tests, and writes dist\LedgerFerry-<version>-win64.zip and its
  .sha256 file. Safe to run again: it rebuilds everything from a fresh venv.

.DESCRIPTION
  1. checks the Python (3.12.x, 64-bit, at least 3.12.10; prints its version
     and OpenSSL), creates .venv-build and installs packaging\requirements-build.txt
     (exact versions, hash-checked, wheels only) and this package into it
  2. runs PyInstaller with packaging\ledgerferry.spec -> dist\LedgerFerry\
     (LedgerFerry.exe: the window; ledgerferry-cli.exe: the command line)
  3. puts LICENSE and THIRD_PARTY_NOTICES.txt at the top of that folder and
     runs the smoke tests against it
  4. zips the folder, writes the SHA-256 file, then runs the smoke tests again
     against an unzipped copy outside the repository

  Every smoke test runs from a temporary folder with PATH reduced to
  C:\Windows\System32 and no PYTHON* variables, so nothing but the bundle is
  available to the program. Needs Python 3.12.10 or newer (64-bit) to build;
  the result needs no Python.
#>
[CmdletBinding()]
param(
    # Python 3.12.10 or newer (64-bit) to create the build venv with (default:
    # py -3.12, else python on PATH).
    [string]$Python = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$RepoRoot = Split-Path -Parent $PSScriptRoot
$Venv = Join-Path $RepoRoot ".venv-build"
$Dist = Join-Path $RepoRoot "dist"
$Work = Join-Path $RepoRoot "build"
$Folder = Join-Path $Dist "LedgerFerry"
$Spec = Join-Path $RepoRoot "packaging\ledgerferry.spec"
$Requirements = Join-Path $RepoRoot "packaging\requirements-build.txt"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Step($text) { Write-Host ""; Write-Host "== $text" -ForegroundColor Cyan }

function Invoke-Checked {
    param([string]$Exe, [string[]]$Arguments)
    & $Exe @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "$Exe $($Arguments -join ' ') failed with exit code $LASTEXITCODE"
    }
}

# The oldest Python the release is built with. Python 3.12.10 is the last 3.12
# release with Windows installers (and the one actions/setup-python serves);
# it carries OpenSSL 3.0.16 and the security fixes of the 3.12 line up to it.
$MinPython = [version]"3.12.10"

# One line per fact: version, bits, executable, sys.version, OpenSSL, tkinter.
$ProbeCode = "import sys, struct; print('%d.%d.%d' % sys.version_info[:3]); print(struct.calcsize('P') * 8); print(sys.executable); print(sys.version.replace(chr(10), ' ')); import ssl; print(ssl.OPENSSL_VERSION); import tkinter; print('tkinter ' + str(tkinter.TkVersion))"

function Test-Python([string]$Exe, [string[]]$Rest) {
    try {
        $lines = @(& $Exe @Rest -c $ProbeCode 2>$null)
    } catch { return $null }
    if ($LASTEXITCODE -ne 0 -or $lines.Count -ne 6) { return $null }
    return [pscustomobject]@{
        Version = [version]$lines[0]; Bits = [int]$lines[1]; Exe = $lines[2]
        Full = $lines[3]; OpenSsl = $lines[4]; Tk = $lines[5]
    }
}

function Find-Python {
    $candidates = @()
    if ($Python) { $candidates += , @($Python) }
    else { $candidates += , @("py", "-3.12"); $candidates += , @("python") }
    $seen = @()
    foreach ($candidate in $candidates) {
        $rest = @()
        if ($candidate.Count -gt 1) { $rest = $candidate[1..($candidate.Count - 1)] }
        $info = Test-Python $candidate[0] $rest
        if (-not $info) { continue }
        $seen += ("{0} ({1})" -f $info.Exe, $info.Version)
        if ($info.Bits -eq 64 -and $info.Version.Major -eq 3 -and $info.Version.Minor -eq 12 -and $info.Version -ge $MinPython) {
            Write-Host ("Python  : {0}" -f $info.Full)
            Write-Host ("OpenSSL : {0} (bundled as libcrypto-3.dll / libssl-3.dll)" -f $info.OpenSsl)
            Write-Host ("Tcl/Tk  : {0}" -f $info.Tk)
            return $info.Exe
        }
    }
    $found = if ($seen) { "found: " + ($seen -join "; ") } else { "none found" }
    throw ("Python 3.12.x (64-bit, with tkinter) of at least $MinPython is required ($found). Install it or pass -Python <path to python.exe>.")
}

function Get-Commit {
    try {
        $sha = (& git -C $RepoRoot rev-parse --short HEAD 2>$null)
        if ($LASTEXITCODE -ne 0 -or -not $sha) { return "nogit" }
        $dirty = (& git -C $RepoRoot status --porcelain 2>$null)
        if ($dirty) { return "$sha+dirty" }
        return $sha
    } catch { return "nogit" }
}

# ---------------------------------------------------------------------------
# Smoke-test helpers
# ---------------------------------------------------------------------------

function Quote-Argument([string]$text) {
    if ($text -ne "" -and $text -notmatch '[\s"]') { return $text }
    return '"' + ($text -replace '"', '\"') + '"'
}

function New-StartInfo([string]$Exe, [string[]]$Arguments, [string]$Cwd) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $Exe
    $psi.Arguments = (($Arguments | ForEach-Object { Quote-Argument $_ }) -join " ")
    $psi.WorkingDirectory = $Cwd
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    # Nothing but the bundle: PATH is System32 only, no PYTHON* variables.
    $vars = $psi.EnvironmentVariables
    $vars["PATH"] = Join-Path $vars["SystemRoot"] "System32"
    foreach ($name in @($vars.Keys)) {
        if ($name -like "PYTHON*" -or $name -like "VIRTUAL_ENV*") { $vars.Remove($name) }
    }
    return $psi
}

# Runs one program to its end; returns exit code and the captured text.
function Invoke-Program([string]$Exe, [string[]]$Arguments, [string]$Cwd, [int]$TimeoutSeconds = 120) {
    $psi = New-StartInfo $Exe $Arguments $Cwd
    $process = [System.Diagnostics.Process]::Start($psi)
    $out = $process.StandardOutput.ReadToEndAsync()
    $err = $process.StandardError.ReadToEndAsync()
    if (-not $process.WaitForExit($TimeoutSeconds * 1000)) {
        $process.Kill()
        throw "$Exe did not end within $TimeoutSeconds s"
    }
    $process.WaitForExit()
    return [pscustomobject]@{
        ExitCode = $process.ExitCode
        Stdout   = $out.Result
        Stderr   = $err.Result
    }
}

$script:Results = New-Object System.Collections.Generic.List[object]

function Record([string]$Name, [bool]$Pass, [string]$Detail) {
    $script:Results.Add([pscustomobject]@{ Name = $Name; Pass = $Pass; Detail = $Detail })
    $mark = if ($Pass) { "PASS" } else { "FAIL" }
    $color = if ($Pass) { "Green" } else { "Red" }
    Write-Host ("  [{0}] {1} -- {2}" -f $mark, $Name, $Detail) -ForegroundColor $color
}

function Invoke-SmokeTests([string]$AppDir, [string]$Version, [string]$Label) {
    Step "Smoke tests ($Label): $AppDir"
    $cli = Join-Path $AppDir "ledgerferry-cli.exe"
    $gui = Join-Path $AppDir "LedgerFerry.exe"
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ("lf-smoke-" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $scratch | Out-Null
    $before = $script:Results.Count
    try {
        foreach ($exe in @($cli, $gui)) {
            if (-not (Test-Path -LiteralPath $exe)) { throw "missing $exe" }
        }

        # 1. --version
        $r = Invoke-Program $cli @("--version") $scratch
        $expected = "ledgerferry $Version"
        Record "cli --version" (($r.ExitCode -eq 0) -and ($r.Stdout.Trim() -eq $expected)) `
            ("exit {0}, printed '{1}'" -f $r.ExitCode, $r.Stdout.Trim())

        # 2. check: exit 0 (ready) or 4 (not ready: e.g. no QuickBooks SDK on
        #    this PC). Either way the program must run and the bundled COM
        #    bridge must import (the "pywin32" line is OK).
        $r = Invoke-Program $cli @("check") $scratch
        $lines = @($r.Stdout -split "\r?\n" | Where-Object { $_ })
        $bridge = @($lines | Where-Object { $_ -match "^OK\s+pywin32" }).Count -eq 1
        $fails = @($lines | Where-Object { $_ -match "^FAIL" }).Count
        $why = if ($r.ExitCode -eq 0) { "ready" } else { "$fails FAIL line(s): the QuickBooks side of this PC is not ready" }
        Record "cli check" ((($r.ExitCode -eq 0) -or ($r.ExitCode -eq 4)) -and $bridge -and ($lines.Count -ge 5)) `
            ("exit {0} ({1}), {2} lines, pywin32 bundled: {3}" -f $r.ExitCode, $why, $lines.Count, $bridge)
        foreach ($line in $lines) { Write-Host "         $line" -ForegroundColor DarkGray }

        # 3. count --dry-run: no connection
        $r = Invoke-Program $cli @("count", "--dry-run") $scratch
        Record "cli count --dry-run" (($r.ExitCode -eq 0) -and ($r.Stdout.Length -gt 0)) `
            ("exit {0}, {1} bytes of requests printed" -f $r.ExitCode, $r.Stdout.Length)

        # 4. csv on a one-customer synthetic root
        $synth = Join-Path $scratch "synthetic-root"
        New-Item -ItemType Directory -Path (Join-Path $synth "json") | Out-Null
        $record = '{"ret":"CustomerRet","data":{"ListID":"80000001-1","Name":"Test Customer","IsActive":"true"}}'
        [System.IO.File]::WriteAllText((Join-Path $synth "json\Customer.ndjson"), $record + "`n",
            (New-Object System.Text.UTF8Encoding($false)))
        $r = Invoke-Program $cli @("csv", $synth) $scratch
        $csv = Join-Path $synth "csv\Customer.csv"
        $csvOk = (Test-Path -LiteralPath $csv) -and ((Get-Content -LiteralPath $csv -Raw) -match "Test Customer")
        Record "cli csv <synthetic root>" (($r.ExitCode -eq 0) -and $csvOk) `
            ("exit {0}, Customer.csv written with the row: {1}" -f $r.ExitCode, $csvOk)

        # 5. extract --dry-run --spike <fixture>: reports.py reads the bundled data
        $fixture = Join-Path $RepoRoot "tests\fixtures\spike-sample.json"
        $spike = Join-Path $scratch "spike-sample.json"
        Copy-Item -LiteralPath $fixture -Destination $spike
        $r = Invoke-Program $cli @("extract", "--dry-run", "--spike", $spike) $scratch
        Record "cli extract --dry-run --spike" (($r.ExitCode -eq 0) -and ($r.Stdout.Length -gt 0)) `
            ("exit {0}, {1} bytes of requests printed (bundled data files loaded)" -f $r.ExitCode, $r.Stdout.Length)

        # 6. the window builds, pumps its events and closes by itself
        $r = Invoke-Program $gui @("--smoke-test") $scratch 60
        Record "gui --smoke-test" ($r.ExitCode -eq 0) ("exit {0}" -f $r.ExitCode)

        # 7. liveness: the window, started normally, is still running after
        #    3 s and shows a window titled exactly "LedgerFerry" (gui.APP_TITLE),
        #    which also rules out an error box. The process is
        #    always killed afterwards, whatever happens.
        $psi = New-StartInfo $gui @() $scratch
        $psi.RedirectStandardOutput = $false
        $psi.RedirectStandardError = $false
        $process = [System.Diagnostics.Process]::Start($psi)
        $alive = $false
        $title = ""
        try {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            # at least 3 s alive; wait up to 15 s for the window's own title
            while ($watch.Elapsed.TotalSeconds -lt 15) {
                Start-Sleep -Milliseconds 250
                $process.Refresh()
                if ($process.HasExited) { break }
                $title = $process.MainWindowTitle
                if ($watch.Elapsed.TotalSeconds -ge 3 -and $title -eq "LedgerFerry") { break }
            }
            $process.Refresh()
            $alive = (-not $process.HasExited) -and ($watch.Elapsed.TotalSeconds -ge 3)
        } finally {
            if (-not $process.HasExited) { $process.Kill() }
            $process.WaitForExit()
        }
        Record "gui liveness (alive 3 s, window title)" ($alive -and $title -eq "LedgerFerry") `
            ("alive {0}, window title '{1}'" -f $alive, $title)

        # 8. the licence files are at the top of the folder and are the ones in the repo
        foreach ($name in @("LICENSE", "THIRD_PARTY_NOTICES.txt")) {
            $inApp = Join-Path $AppDir $name
            $source = if ($name -eq "LICENSE") { Join-Path $RepoRoot "LICENSE" } else { Join-Path $RepoRoot "packaging\THIRD_PARTY_NOTICES.txt" }
            $same = (Test-Path -LiteralPath $inApp) -and ((Get-FileHash -LiteralPath $inApp -Algorithm SHA256).Hash -eq (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash) -and ((Get-Item -LiteralPath $inApp).Length -gt 0)
            Record "licence file $name" $same ("present at the top of the folder and identical to the repo file: {0}" -f $same)
        }
    } finally {
        Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    $failed = @($script:Results | Select-Object -Skip $before | Where-Object { -not $_.Pass })
    if ($failed.Count -gt 0) {
        throw ("{0} smoke test(s) failed ({1}): {2}" -f $failed.Count, $Label, (($failed | ForEach-Object { $_.Name }) -join ", "))
    }
}

# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------

Step "Build venv"
$basePython = Find-Python
Write-Host "using $basePython"
if (Test-Path -LiteralPath $Venv) { Remove-Item -LiteralPath $Venv -Recurse -Force }
Invoke-Checked $basePython @("-m", "venv", $Venv)
$py = Join-Path $Venv "Scripts\python.exe"
# Every build tool comes from a wheel whose hash is in requirements-build.txt.
Invoke-Checked $py @("-m", "pip", "install", "--disable-pip-version-check",
    "--require-hashes", "--only-binary=:all:", "-r", $Requirements)
# The pinned setuptools builds the package: no unpinned build dependency is fetched.
Invoke-Checked $py @("-m", "pip", "install", "--disable-pip-version-check",
    "--no-deps", "--no-build-isolation", $RepoRoot)

$version = (& $py -c "import ledgerferry; print(ledgerferry.__version__)").Trim()
if ($LASTEXITCODE -ne 0 -or -not $version) { throw "cannot read ledgerferry.__version__" }
$commit = Get-Commit
Write-Host "LedgerFerry $version @ $commit"

Step "PyInstaller"
foreach ($path in @($Work, $Folder)) {
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Recurse -Force }
}
New-Item -ItemType Directory -Force -Path $Dist | Out-Null
Invoke-Checked $py @("-m", "PyInstaller", "--noconfirm", "--clean",
    "--distpath", $Dist, "--workpath", $Work, $Spec)

# Licence and notices at the top of the folder, next to the two programs.
Copy-Item -LiteralPath (Join-Path $RepoRoot "LICENSE") -Destination $Folder
Copy-Item -LiteralPath (Join-Path $RepoRoot "packaging\THIRD_PARTY_NOTICES.txt") -Destination $Folder

$crypto = (Get-Item -LiteralPath (Join-Path $Folder "_internal\libcrypto-3.dll")).VersionInfo
Write-Host ("bundled OpenSSL: libcrypto-3.dll {0} (this Python's ssl module reports: {1})" -f $crypto.ProductVersion, (& $py -c "import ssl; print(ssl.OPENSSL_VERSION)"))

Invoke-SmokeTests $Folder $version "dist folder"

# ---------------------------------------------------------------------------
# Zip and hash
# ---------------------------------------------------------------------------

Step "Zip and SHA-256"
$zipName = "LedgerFerry-$version-win64.zip"
$zipPath = Join-Path $Dist $zipName
$shaPath = "$zipPath.sha256"
foreach ($path in @($zipPath, $shaPath)) {
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
}
$archive = [System.IO.Compression.ZipFile]::Open($zipPath, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    $prefix = (Resolve-Path -LiteralPath $Folder).Path.TrimEnd("\") + "\"
    $files = Get-ChildItem -LiteralPath $Folder -Recurse -File | Sort-Object FullName
    foreach ($file in $files) {
        $name = "LedgerFerry/" + ($file.FullName.Substring($prefix.Length) -replace "\\", "/")
        [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
            $archive, $file.FullName, $name, [System.IO.Compression.CompressionLevel]::Optimal)
    }
} finally {
    $archive.Dispose()
}
# The zip must carry the licence files at the top of LedgerFerry/.
$zipRead = [System.IO.Compression.ZipFile]::OpenRead($zipPath)
try {
    $entryNames = @($zipRead.Entries | ForEach-Object { $_.FullName })
} finally {
    $zipRead.Dispose()
}
$missing = @(@("LedgerFerry/LICENSE", "LedgerFerry/THIRD_PARTY_NOTICES.txt") | Where-Object { $entryNames -notcontains $_ })
Record "zip holds LICENSE and THIRD_PARTY_NOTICES.txt" ($missing.Count -eq 0) ("{0} entries, missing: {1}" -f $entryNames.Count, $(if ($missing) { $missing -join ", " } else { "none" }))
if ($missing.Count -gt 0) {
    Remove-Item -LiteralPath $zipPath -Force
    throw "the zip is missing: $($missing -join ', ')"
}
$hash = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
[System.IO.File]::WriteAllText($shaPath, "$hash  $zipName`n", (New-Object System.Text.UTF8Encoding($false)))

# The zip is what users get: unpack it outside the repository and test that.
$unpack = Join-Path ([System.IO.Path]::GetTempPath()) ("lf-unzip-" + [guid]::NewGuid().ToString("N"))
try {
    [System.IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $unpack)
    Invoke-SmokeTests (Join-Path $unpack "LedgerFerry") $version "unzipped copy outside the repo"
} catch {
    Remove-Item -LiteralPath $zipPath, $shaPath -Force -ErrorAction SilentlyContinue
    throw
} finally {
    Remove-Item -LiteralPath $unpack -Recurse -Force -ErrorAction SilentlyContinue
}

Step "Result"
$sizeMb = "{0:N1}" -f ((Get-Item -LiteralPath $zipPath).Length / 1MB)
$folderBytes = (Get-ChildItem -LiteralPath $Folder -Recurse -File | Measure-Object -Property Length -Sum).Sum
Write-Host ("smoke tests: {0} passed, 0 failed" -f $script:Results.Count)
Write-Host ("folder : {0} ({1:N1} MB)" -f $Folder, ($folderBytes / 1MB))
Write-Host ("zip    : {0} ({1} MB)" -f $zipPath, $sizeMb)
Write-Host ("sha256 : {0}" -f (Get-Content -LiteralPath $shaPath -Raw).Trim())
