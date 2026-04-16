#Requires -Version 7.0
<#
.SYNOPSIS
    Unified build, test, and publish script for outlook-cli.

.DESCRIPTION
    Builds and tests both the Node.js and .NET implementations.
    Optionally publishes NativeAOT binaries for specified platforms.

.PARAMETER Target
    What to build: 'node', 'dotnet', or 'all'. Default: 'all'.

.PARAMETER Publish
    After build+test, publish NativeAOT binaries.

.PARAMETER Runtime
    Comma-separated RIDs for publish, or 'all' for all 4 targets.
    Default: current platform. Options: win-x64, win-arm64, osx-arm64, linux-x64.

.PARAMETER TestOnly
    Skip build, run tests only.

.PARAMETER NoBuild
    Skip build step (useful with -Publish to skip rebuild).

.PARAMETER Configuration
    Build configuration. Default: Release.

.EXAMPLE
    .\build.ps1 node              # Build + test Node.js
    .\build.ps1 dotnet            # Build + test .NET
    .\build.ps1 all               # Build, test, publish for current platform
    .\build.ps1 all -NoPublish    # Build + test only (skip publish)
    .\build.ps1 dotnet -Publish   # Build, test, publish for current platform
    .\build.ps1 dotnet -Publish -Runtime all            # All 4 targets
    .\build.ps1 dotnet -Publish -Runtime win-x64,osx-arm64
    .\build.ps1 node -TestOnly    # Run Node.js tests only
#>

param(
    [Parameter(Position = 0)]
    [ValidateSet('node', 'dotnet', 'all')]
    [string]$Target = 'all',

    [switch]$Publish,
    [switch]$NoPublish,
    [string]$Runtime,
    [switch]$TestOnly,
    [switch]$NoBuild,
    [ValidateSet('Debug', 'Release')]
    [string]$Configuration = 'Release'
)

$ErrorActionPreference = 'Stop'
$script:ProjectRoot = $PSScriptRoot
$script:DotnetProject = Join-Path $ProjectRoot 'src' 'dotnet' 'OutlookCli.csproj'
$script:PublishDir = Join-Path $ProjectRoot 'publish'

# Ensure UTF-8 output so test runner symbols (✓, ○) display correctly
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$AllRuntimes = @('win-x64', 'win-arm64', 'osx-arm64', 'linux-x64')

# Determine current platform RID
function Get-CurrentRid {
    if ($IsWindows -or $env:OS -eq 'Windows_NT') {
        $arch = [System.Runtime.InteropServices.RuntimeInformation]::OSArchitecture
        return ($arch -eq 'Arm64') ? 'win-arm64' : 'win-x64'
    }
    elseif ($IsMacOS) { return 'osx-arm64' }
    elseif ($IsLinux) { return 'linux-x64' }
    else { return 'win-x64' }
}

# Track results for summary table
$script:Results = [System.Collections.Generic.List[PSCustomObject]]::new()

function Add-Result([string]$Step, [bool]$Success, [string]$Detail = '') {
    $script:Results.Add([PSCustomObject]@{
        Step    = $Step
        Status  = if ($Success) { 'PASS' } else { 'FAIL' }
        Detail  = $Detail
    })
}

function Write-StepHeader([string]$Message) {
    Write-Host ""
    Write-Host "═══════════════════════════════════════════════════" -ForegroundColor Cyan
    Write-Host "  $Message" -ForegroundColor Cyan
    Write-Host "═══════════════════════════════════════════════════" -ForegroundColor Cyan
}

# ── Node.js ──────────────────────────────────────────────

function Show-TestSkipSummary {
    $skips = @()

    if ($env:OUTLOOK_CLI_E2E -ne '1') {
        $integrationDir = Join-Path $ProjectRoot 'test' 'integration'
        $integrationFiles = Get-ChildItem -Path $integrationDir -Filter '*.test.js' -Recurse -ErrorAction SilentlyContinue
        if ($integrationFiles) {
            $skips += "Integration tests ($($integrationFiles.Count) files): requires real Microsoft account — run: `$env:OUTLOOK_CLI_E2E='1'"
        }
    }

    $rid = Get-CurrentRid
    $ext = ($rid -like 'win-*') ? '.exe' : ''
    $nativeBinary = Join-Path $script:PublishDir $rid "outlook-cli$ext"
    if (-not (Test-Path $nativeBinary)) {
        $skips += "NativeAOT binary tests (1 file): run .\build.ps1 all to build the native binary"
    }

    if ($skips.Count -gt 0) {
        Write-Host ""
        Write-Host "  Skipped test summary:" -ForegroundColor Yellow
        foreach ($s in $skips) {
            Write-Host "    - $s" -ForegroundColor Yellow
        }
        Write-Host ""
    }
}

function Invoke-NodeBuild {
    Write-StepHeader "Node.js: Install dependencies"
    try {
        Push-Location $ProjectRoot
        npm install --prefer-offline --no-audit 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "npm install failed" }
        Add-Result "Node.js install" $true
    }
    catch {
        Add-Result "Node.js install" $false $_.Exception.Message
        throw
    }
    finally { Pop-Location }
}

function Invoke-NodeTest {
    Write-StepHeader "Node.js: Run tests"
    try {
        Push-Location $ProjectRoot
        npx vitest run 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "Node.js tests failed" }
        Add-Result "Node.js tests" $true

        # Report why tests were skipped so users/CI aren't left guessing
        Show-TestSkipSummary
    }
    catch {
        Add-Result "Node.js tests" $false $_.Exception.Message
        throw
    }
    finally { Pop-Location }
}

# ── .NET ─────────────────────────────────────────────────

function Invoke-DotnetBuild {
    Write-StepHeader ".NET: Build ($Configuration)"
    try {
        dotnet build $script:DotnetProject -c $Configuration --nologo 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "dotnet build failed" }
        Add-Result ".NET build" $true
    }
    catch {
        Add-Result ".NET build" $false $_.Exception.Message
        throw
    }
}

function Invoke-DotnetTest {
    $testProject = Join-Path $ProjectRoot 'test' 'dotnet' 'OutlookCli.Tests' 'OutlookCli.Tests.csproj'
    if (Test-Path $testProject) {
        Write-StepHeader ".NET: Run tests"
        try {
            dotnet test $testProject -c $Configuration --nologo 2>&1 | Out-Host
            if ($LASTEXITCODE -ne 0) { throw "dotnet tests failed" }
            Add-Result ".NET tests" $true
        }
        catch {
            Add-Result ".NET tests" $false $_.Exception.Message
            throw
        }
    }
    else {
        Write-Host "  (No .NET test project found — skipping)" -ForegroundColor Yellow
        Add-Result ".NET tests" $true "(no test project)"
    }
}

function Invoke-DotnetPublish([string[]]$Rids) {
    foreach ($rid in $Rids) {
        Write-StepHeader ".NET: Publish NativeAOT — $rid"
        $outDir = Join-Path $script:PublishDir $rid
        try {
            dotnet publish $script:DotnetProject `
                -c $Configuration `
                -r $rid `
                --self-contained true `
                /p:PublishAot=true `
                -o $outDir `
                --nologo 2>&1 | Out-Host
            if ($LASTEXITCODE -ne 0) { throw "publish failed for $rid" }

            # Report binary size
            $ext = if ($rid -like 'win-*') { '.exe' } else { '' }
            $binary = Join-Path $outDir "outlook-cli$ext"
            if (Test-Path $binary) {
                $sizeMB = [math]::Round((Get-Item $binary).Length / 1MB, 1)
                Add-Result "Publish $rid" $true "${sizeMB} MB"
            }
            else {
                Add-Result "Publish $rid" $true "(binary location unknown)"
            }
        }
        catch {
            Add-Result "Publish $rid" $false $_.Exception.Message
            throw
        }
    }
}

# ── Orchestration ────────────────────────────────────────

function Show-Summary {
    Write-Host ""
    Write-Host "═══════════════════════════════════════════════════" -ForegroundColor White
    Write-Host "  Build Summary" -ForegroundColor White
    Write-Host "═══════════════════════════════════════════════════" -ForegroundColor White

    $anyFail = $false
    foreach ($r in $script:Results) {
        $color = switch ($r.Status) {
            'PASS' { 'Green' }
            'SKIP' { 'Yellow' }
            default { 'Red'; $anyFail = $true }
        }
        $detail = if ($r.Detail) { " — $($r.Detail)" } else { '' }
        Write-Host ("  [{0}] {1}{2}" -f $r.Status, $r.Step, $detail) -ForegroundColor $color
    }

    Write-Host ""
    if ($anyFail) {
        Write-Host "  ❌ One or more steps FAILED" -ForegroundColor Red
        exit 1
    }
    else {
        Write-Host "  ✅ All steps passed" -ForegroundColor Green
        exit 0
    }
}

# ── Main ─────────────────────────────────────────────────

$doNode = ($Target -eq 'node') -or ($Target -eq 'all')
$doDotnet = ($Target -eq 'dotnet') -or ($Target -eq 'all')

try {
    if ($TestOnly) {
        if ($doNode)   { Invoke-NodeTest }
        if ($doDotnet) { Invoke-DotnetTest }
    }
    else {
        if ($doNode -and -not $NoBuild) { Invoke-NodeBuild }
        if ($doNode)                     { Invoke-NodeTest }
        if ($doDotnet -and -not $NoBuild) { Invoke-DotnetBuild }
        if ($doDotnet)                    { Invoke-DotnetTest }
    }

    # 'all' implies publish unless -NoPublish; -Publish can also be explicit
    $shouldPublish = ($Publish -or ($Target -eq 'all')) -and (-not $NoPublish)
    if ($shouldPublish -and $doDotnet) {
        $rids = if ($Runtime -eq 'all') {
            $AllRuntimes
        }
        elseif ($Runtime) {
            $Runtime -split ','
        }
        else {
            @(Get-CurrentRid)
        }

        # Auto-publish from 'all' is best-effort (NativeAOT needs C++ toolchain).
        # Explicit -Publish should fail hard.
        if ($Publish) {
            Invoke-DotnetPublish $rids
        }
        else {
            try {
                Invoke-DotnetPublish $rids
            }
            catch {
                # Replace the FAIL result with a WARN-style entry
                $last = $script:Results[$script:Results.Count - 1]
                $script:Results[$script:Results.Count - 1] = [PSCustomObject]@{
                    Step   = $last.Step
                    Status = 'SKIP'
                    Detail = 'NativeAOT requires C++ Desktop Development workload — install via Visual Studio Installer'
                }
            }
        }
    }
}
catch {
    # Error already logged via Add-Result
}
finally {
    Show-Summary
}
