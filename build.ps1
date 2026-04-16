#Requires -Version 7.0
<#
.SYNOPSIS
    Unified build, test, and publish script for outlook-cli.

.DESCRIPTION
    Builds and tests both the Node.js and .NET implementations.
    All building and publishing happens first, then tests run against
    both runtimes with a side-by-side timing comparison.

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

# Get the NativeAOT binary path for the current platform (or $null if not built)
function Get-NativeBinaryPath {
    $rid = Get-CurrentRid
    $ext = ($rid -like 'win-*') ? '.exe' : ''
    $binary = Join-Path $script:PublishDir $rid "outlook-cli$ext"
    if (Test-Path $binary) { return $binary }
    return $null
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

    $nativeBinary = Get-NativeBinaryPath
    if (-not $nativeBinary) {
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

function Invoke-VitestRun([string]$Label, [string]$ReportFile, [string]$BinOverride) {
    Write-StepHeader "Tests: $Label"
    try {
        Push-Location $ProjectRoot

        $savedBin = $env:OUTLOOK_CLI_BIN
        if ($BinOverride) {
            $env:OUTLOOK_CLI_BIN = $BinOverride
            Write-Host "  OUTLOOK_CLI_BIN=$BinOverride" -ForegroundColor DarkGray
        }
        else {
            Remove-Item Env:\OUTLOOK_CLI_BIN -ErrorAction SilentlyContinue
        }

        npx vitest run --outputFile.json="$ReportFile" 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "$Label tests failed" }
        Add-Result "$Label tests" $true
    }
    catch {
        Add-Result "$Label tests" $false $_.Exception.Message
    }
    finally {
        # Restore env var
        if ($savedBin) { $env:OUTLOOK_CLI_BIN = $savedBin }
        else { Remove-Item Env:\OUTLOOK_CLI_BIN -ErrorAction SilentlyContinue }
        Pop-Location
    }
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
        Write-StepHeader ".NET: Run unit tests"
        try {
            dotnet test $testProject -c $Configuration --nologo 2>&1 | Out-Host
            if ($LASTEXITCODE -ne 0) { throw "dotnet tests failed" }
            Add-Result ".NET unit tests" $true
        }
        catch {
            Add-Result ".NET unit tests" $false $_.Exception.Message
        }
    }
    else {
        Write-Host "  (No .NET test project found — skipping)" -ForegroundColor Yellow
        Add-Result ".NET unit tests" $true "(no test project)"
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

# ── Test comparison report ───────────────────────────────

function Invoke-TestComparison {
    $nodeReport = Join-Path $ProjectRoot 'test-results' 'vitest-report-node.json'
    $dotnetReport = Join-Path $ProjectRoot 'test-results' 'vitest-report-dotnet.json'
    $compareScript = Join-Path $ProjectRoot 'scripts' 'compare-results.js'

    if ((Test-Path $nodeReport) -and (Test-Path $dotnetReport) -and (Test-Path $compareScript)) {
        Write-StepHeader "Test Comparison: Node.js vs .NET"
        node $compareScript --node "$nodeReport" --dotnet "$dotnetReport" 2>&1 | Out-Host
    }
    elseif ((Test-Path $nodeReport) -and -not (Test-Path $dotnetReport)) {
        Show-TestSkipSummary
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

# Clean stale test reports so the comparison never reads outdated data
$testResultsDir = Join-Path $ProjectRoot 'test-results'
if (-not (Test-Path $testResultsDir)) {
    New-Item -ItemType Directory -Path $testResultsDir -Force | Out-Null
}
Remove-Item (Join-Path $testResultsDir 'vitest-report-node.json') -ErrorAction SilentlyContinue
Remove-Item (Join-Path $testResultsDir 'vitest-report-dotnet.json') -ErrorAction SilentlyContinue

try {
    # ── Phase 1: Build everything ────────────────────────
    if (-not $TestOnly) {
        if ($doNode -and -not $NoBuild) { Invoke-NodeBuild }
        if ($doDotnet -and -not $NoBuild) { Invoke-DotnetBuild }

        # Publish NativeAOT binaries (needed before dotnet test run)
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

            if ($Publish) {
                Invoke-DotnetPublish $rids
            }
            else {
                try {
                    Invoke-DotnetPublish $rids
                }
                catch {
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

    # ── Phase 2: Run tests ───────────────────────────────
    $nodeReport = Join-Path $testResultsDir 'vitest-report-node.json'
    $dotnetReport = Join-Path $testResultsDir 'vitest-report-dotnet.json'

    if ($doNode) {
        Invoke-VitestRun "Node.js" $nodeReport
    }

    if ($doDotnet) {
        # Run .NET xunit tests (separate test project)
        Invoke-DotnetTest

        # Run vitest suite against the NativeAOT binary
        $nativeBinary = Get-NativeBinaryPath
        if ($nativeBinary) {
            Invoke-VitestRun "Dotnet" $dotnetReport $nativeBinary
        }
        else {
            Write-Host ""
            Write-Host "  Skipping dotnet vitest run — no NativeAOT binary found." -ForegroundColor Yellow
            Write-Host "  Run .\build.ps1 all to build it, or .\build.ps1 dotnet -Publish" -ForegroundColor Yellow
            Add-Result "Dotnet tests" $false "NativeAOT binary not found"
        }
    }

    # ── Phase 3: Comparison report ───────────────────────
    Invoke-TestComparison
}
catch {
    # Error already logged via Add-Result
}
finally {
    Show-Summary
}
