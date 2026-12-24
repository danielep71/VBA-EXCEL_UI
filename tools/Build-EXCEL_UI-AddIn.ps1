<#
.SYNOPSIS
Build the Excel add-in from the checked-out commit with one command, check it,
and write its SHA-256.

.DESCRIPTION
For the commit checked out in this repository, without any prompt:

1. preflight: reads the commit SHA and refuses a working tree with changes;
   names the add-in EXCEL_UI_vX.Y.Z.xlam when a vX.Y.Z tag, or a pre-release
   tag such as vX.Y.Z-rc.1, points at the commit, otherwise EXCEL_UI_<SHA12>.xlam, which is not a release build;
   creates a new output folder next to the checkout; and stops when "Trust
   access to the VBA project object model" is off;
2. sync: creates a workbook with tools\Sync-EXCEL_UI-VBA.ps1 -Mode AddIn
   -NewWorkbook, in the stage folder of the output folder;
3. compile: opens it in an Excel instance of its own, set to
   msoAutomationSecurityLow so its macros run without the Enable Content
   message, waits for the macros and runs Debug > Compile VBAProject;
4. save: saves it as the add-in (.xlam), quits that Excel instance and
   deletes the stage folder;
5. ribbon: runs tools\addin_ribbon.py add, which checks every callback of
   addin\customUI14.xml against addin\M_EXCEL_UI_ADDIN.bas and writes the
   Ribbon into the add-in;
6. export: exports the VBA with tools\Export-EXCEL_UI-VBA.ps1 and runs
   tools\compare_vba_export.py --mode addin on it. The modules must match the
   source of the commit and the document modules may hold only Option
   Explicit;
7. load: opens the add-in in a new Excel instance with a blank workbook,
   reads the gridlines of that workbook and runs the REFRESH action through
   the add-in, closes it without saving and checks that its bytes did not
   change;
8. sha256: writes <add-in>.sha256 and build.json, which records the commit,
   the tag, the SHA-256, the Excel host and every step.

Only the Excel instances this script starts are set to
msoAutomationSecurityLow; the Trust Center, the registry and the Trusted
Locations are left as they are. The first step that fails stops the build;
build.json and build.log then say which step and why, and the add-in must not
be published.

Exit codes: 0 the add-in was built and passed every check; 1 a step failed.

See RELEASING.md for how the add-in and its SHA-256 are published, and
INSTALLATION.md for how to load it.

.PARAMETER OutDir
The output folder. It must be outside the checkout and new or empty. By
default, EXCEL_UI-addin-build-<SHA12>-<yyyyMMdd-HHmmss> next to the checkout.

.PARAMETER Python
The Python 3.11+ executable that runs tools\addin_ribbon.py and
tools\compare_vba_export.py. By default the script looks for py -3, python
and python3.

.PARAMETER RepoRoot
The repository. By default, the parent of this script's folder.

.EXAMPLE
.\tools\Build-EXCEL_UI-AddIn.cmd

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Build-EXCEL_UI-AddIn.ps1 -OutDir C:\Temp\addin-build
#>
[CmdletBinding()]
param(
    [string]$OutDir,
    [string]$Python,
    [string]$RepoRoot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$Invariant = [System.Globalization.CultureInfo]::InvariantCulture
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
# The build never waits for a person (see Set-ExcelAutomationSecurity).
$Unattended = $true

# xlOpenXMLAddIn, the file format of an .xlam.
$XlOpenXmlAddIn = 55
# Public functions of addin/M_EXCEL_UI_ADDIN.bas and the ids they take.
$ReadElementMacro = 'AddIn_ReadElement'
$RunActionMacro = 'AddIn_RunAction'
$GridlinesControl = 'tglGridlines'
$RefreshControl = 'btnRefresh'
$ReleaseTagPattern = '^v\d+\.\d+\.\d+(-[0-9A-Za-z.\-]+)?(\+[0-9A-Za-z.\-]+)?$'

# What this script takes from tools\Certify-EXCEL_UI.ps1 and
# tools\Check-EXCEL_UI.ps1, so that they all open, run and close Excel the
# same way.
$CertifyFunctions = @(
    'Get-UtcStamp', 'Get-LocalStamp', 'Write-Log', 'Stop-Cancelled', 'Get-InnerMessage', 'Get-ComHResult',
    'Invoke-Excel', 'Invoke-Native', 'Invoke-Git', 'Write-JsonFile', 'Get-RegistryValue', 'Get-OfficeVersion',
    'Get-SecurityValue', 'Get-VbaProjectAccess', 'Initialize-Native', 'Get-ExcelProcessId', 'Get-ExcelBitness',
    'Stop-QuitProcess', 'Release-Com', 'Get-AutomationSecurityLabel', 'Set-ExcelAutomationSecurity',
    'Read-OperatorAnswer', 'Wait-ExcelMacros', 'Wait-CompileCommand', 'Resolve-CompileFallback', 'Find-Python'
)
$CertifyValues = @('MsoAutomationSecurityByUI', 'MsoAutomationSecurityLow', 'CompileControlId', 'ReadinessMacro',
                   'MacrosWaitSeconds', 'MacrosPollSeconds', 'CompileWaitSeconds')
$CheckFunctions = @(
    'New-ExcelState', 'Open-ExcelWorkbook', 'Wait-WorkbookMacros', 'Invoke-ProjectCompile', 'Get-ExcelHost',
    'Close-ExcelInstance', 'Invoke-WorkbookBuild', 'Add-LogLine'
)

$script:SessionLog = $null
$script:Steps = New-Object System.Collections.ArrayList

# ---------------------------------------------------------------------------
# Shared definitions
# ---------------------------------------------------------------------------
# Import-CertifyDefinitions of the check script reads function definitions
# and constants from a script's syntax tree without running its body.
try {
    $checkScript = Join-Path $PSScriptRoot 'Check-EXCEL_UI.ps1'
    $checkAst = [System.Management.Automation.Language.Parser]::ParseFile($checkScript, [ref]$null, [ref]$null)
    $loader = $checkAst.Find({
            param($Node)
            $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
            $Node.Name -eq 'Import-CertifyDefinitions'
        }, $false)
    if ($null -eq $loader) {
        throw "$checkScript no longer defines Import-CertifyDefinitions."
    }
    . ([scriptblock]::Create($loader.Extent.Text))
    $certify = Import-CertifyDefinitions -Path (Join-Path $PSScriptRoot 'Certify-EXCEL_UI.ps1') `
        -Functions $CertifyFunctions -Variables $CertifyValues
    $check = Import-CertifyDefinitions -Path $checkScript -Functions $CheckFunctions
}
catch {
    Write-Host ('ERROR: ' + $_.Exception.Message)
    exit 1
}
. $certify.Definitions
. $check.Definitions
foreach ($name in $CertifyValues) {
    Set-Variable -Name $name -Value $certify.Values[$name]
}

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
function Add-BuildStep([string]$Name, [string]$Status, [string]$Detail) {
    [void]$script:Steps.Add([ordered]@{ name = $Name; status = $Status; detail = $Detail; at_utc = (Get-UtcStamp) })
    Write-Log ('[{0}] {1}: {2}' -f $Status, $Name, $Detail)
}

function Get-FileSha256([string]$Path) {
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
}

function Get-ReleaseTag([string]$Commit) {
    # The vX.Y.Z tag that points at the commit, or $null when none does.
    $tags = @($Utf8NoBom.GetString((Invoke-Git @('tag', '--points-at', $Commit))) -split "`n" |
        ForEach-Object { $_.Trim() } | Where-Object { $_ -match $ReleaseTagPattern })
    if ($tags.Count -gt 1) {
        throw ('More than one release tag points at {0}: {1}.' -f $Commit, ($tags -join ', '))
    }
    if ($tags.Count -eq 0) {
        return $null
    }
    return [string]$tags[0]
}

function Invoke-LoggedTool {
    # Runs a PowerShell or Python tool, writes what it prints to the build
    # log and returns its exit code.
    param(
        [Parameter(Mandatory = $true)][string]$Label,
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string[]]$Arguments
    )
    $previousPreference = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        & $FilePath @Arguments 2>&1 | ForEach-Object { Write-Log ('  {0}: {1}' -f $Label, [string]$_) }
        return $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previousPreference
    }
}

# ---------------------------------------------------------------------------
# Repository, commit and output folder
# ---------------------------------------------------------------------------
if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent $PSScriptRoot
}
$script:RepoRoot = (Resolve-Path -LiteralPath $RepoRoot).Path.TrimEnd('\')
try {
    $sha = $Utf8NoBom.GetString((Invoke-Git @('rev-parse', '--verify', 'HEAD^{commit}'))).Trim()
    $statusText = $Utf8NoBom.GetString((Invoke-Git @('status', '--porcelain', '--untracked-files=no')))
    $tag = Get-ReleaseTag $sha
}
catch {
    Write-Host ('ERROR: ' + (Get-InnerMessage $_))
    exit 1
}
$dirtyPaths = @($statusText -split "`n" | ForEach-Object { $_.TrimEnd("`r") } | Where-Object { $_ -ne '' })
if ($dirtyPaths.Count -gt 0) {
    Write-Host 'ERROR: the working tree has changes. Build from a clean checkout (git status shows none):'
    $dirtyPaths | ForEach-Object { Write-Host "  $_" }
    exit 1
}

$started = Get-Date
$label = $(if ($tag) { $tag } else { $sha.Substring(0, 12) })
if ([string]::IsNullOrWhiteSpace($OutDir)) {
    $OutDir = Join-Path (Split-Path -Parent $script:RepoRoot) `
        ('EXCEL_UI-addin-build-{0}-{1}' -f $label, $started.ToString('yyyyMMdd-HHmmss', $Invariant))
}
$script:BundleDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir).TrimEnd('\')
if (($script:BundleDir + '\').StartsWith($script:RepoRoot + '\', [System.StringComparison]::OrdinalIgnoreCase) -or
    ($script:BundleDir + '/').StartsWith($script:RepoRoot + '/', [System.StringComparison]::Ordinal)) {
    Write-Host "ERROR: the output folder must be outside the checkout: $script:BundleDir"
    exit 1
}
if (Test-Path -LiteralPath $script:BundleDir) {
    if (@(Get-ChildItem -LiteralPath $script:BundleDir -Force).Count -gt 0) {
        Write-Host "ERROR: the output folder is not empty: $script:BundleDir"
        exit 1
    }
}
else {
    [void](New-Item -ItemType Directory -Path $script:BundleDir)
}
$script:SessionLog = Join-Path $script:BundleDir 'build.log'
$addinName = 'EXCEL_UI_{0}.xlam' -f $label
$addinPath = Join-Path $script:BundleDir $addinName
$stageDir = Join-Path $script:BundleDir 'stage'
$stagePath = Join-Path $stageDir 'EXCEL_UI-addin.xlsm'
$exportPath = Join-Path $script:BundleDir 'export'

$script:Record = [ordered]@{
    schema        = 1
    tool          = 'tools/Build-EXCEL_UI-AddIn.ps1'
    commit        = $sha
    tag           = $tag
    release_build = ($null -ne $tag)
    addin         = $addinName
    sha256        = $null
    excel         = $null
    started_utc   = Get-UtcStamp $started
    finished_utc  = $null
    steps         = $script:Steps
    result        = 'FAIL'
}

Write-Log "VBA Excel UI add-in build of commit $sha"
Write-Log "Output: $script:BundleDir"
if (-not $tag) {
    Write-Log 'No vX.Y.Z tag points at this commit: this is not a release build.'
}

# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------
$buildState = New-ExcelState 'build'
$loadState = New-ExcelState 'load'
$step = 'preflight'
try {
    $officeVersion = Get-OfficeVersion
    if ((Get-VbaProjectAccess $officeVersion) -ne 'On') {
        throw ("'Trust access to the VBA project object model' is off. Building the add-in needs it: " +
               'turn it on in File > Options > Trust Center > Trust Center Settings > Macro Settings, ' +
               'if your policy allows. This script never changes it.')
    }
    $pythonCommand = Find-Python
    if ($null -eq $pythonCommand) {
        throw 'Python 3.11 or later was not found; pass -Python with its path.'
    }
    Add-BuildStep $step 'PASS' ('Commit {0}; add-in {1}' -f $sha, $addinName)

    $step = 'sync'
    [void](New-Item -ItemType Directory -Path $stageDir)
    Invoke-WorkbookBuild -SyncScript (Join-Path $script:RepoRoot 'tools\Sync-EXCEL_UI-VBA.ps1') -Mode 'AddIn' `
        -WorkbookPath $stagePath -LogPath (Join-Path $script:BundleDir 'sync.log')
    Add-BuildStep $step 'PASS' 'stage\EXCEL_UI-addin.xlsm created by tools\Sync-EXCEL_UI-VBA.ps1 -Mode AddIn -NewWorkbook'

    $step = 'compile'
    Open-ExcelWorkbook $buildState $stagePath
    $script:Record.excel = Get-ExcelHost $buildState
    Wait-WorkbookMacros $buildState
    Add-BuildStep $step 'PASS' (Invoke-ProjectCompile $buildState)

    $step = 'save'
    Invoke-Excel { $buildState.Excel.DisplayAlerts = $false }
    Invoke-Excel { $buildState.Workbook.SaveAs($addinPath, $XlOpenXmlAddIn) }
    $closed = Close-ExcelInstance $buildState
    if ($closed.Status -ne 'PASS') {
        throw $closed.Detail
    }
    Remove-Item -LiteralPath $stageDir -Recurse -Force
    Add-BuildStep $step 'PASS' "Saved as $addinName; the stage folder is deleted"

    $step = 'ribbon'
    $ribbonCode = Invoke-LoggedTool -Label 'ribbon' -FilePath $pythonCommand.Exe -Arguments (
        @($pythonCommand.Arguments) + @((Join-Path $script:RepoRoot 'tools\addin_ribbon.py'), 'add', $addinPath))
    if ($ribbonCode -ne 0) {
        throw "tools\addin_ribbon.py exited with code $ribbonCode; see build.log."
    }
    Add-BuildStep $step 'PASS' 'Every callback of addin\customUI14.xml checked; the Ribbon is in the add-in'

    $step = 'export'
    $exportCode = Invoke-LoggedTool -Label 'export' -FilePath 'powershell.exe' -Arguments @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $script:RepoRoot 'tools\Export-EXCEL_UI-VBA.ps1'),
        '-WorkbookPath', $addinPath, '-OutDir', $exportPath)
    if ($exportCode -ne 0) {
        throw "tools\Export-EXCEL_UI-VBA.ps1 exited with code $exportCode."
    }
    $compareCode = Invoke-LoggedTool -Label 'compare' -FilePath $pythonCommand.Exe -Arguments (
        @($pythonCommand.Arguments) + @((Join-Path $script:RepoRoot 'tools\compare_vba_export.py'),
            '--root', $script:RepoRoot, '--export', $exportPath, '--mode', 'addin', '--commit', $sha,
            '--workbook', $addinPath))
    if ($compareCode -ne 0) {
        throw "tools\compare_vba_export.py exited with code $compareCode; see build.log."
    }
    Add-BuildStep $step 'PASS' 'Source and document modules match the commit'

    $step = 'load'
    $before = Get-FileSha256 $addinPath
    Open-ExcelWorkbook $loadState $addinPath
    Wait-WorkbookMacros $loadState
    $blank = Invoke-Excel { $loadState.Excel.Workbooks.Add() }
    Release-Com $blank
    $gridlines = [string](Invoke-Excel { $loadState.Excel.Run($loadState.Qualified + $ReadElementMacro, $GridlinesControl) })
    $refresh = [string](Invoke-Excel { $loadState.Excel.Run($loadState.Qualified + $RunActionMacro, $RefreshControl) })
    $closed = Close-ExcelInstance $loadState
    if ($closed.Status -ne 'PASS') {
        throw $closed.Detail
    }
    if ($gridlines -ne 'VISIBLE') {
        throw "$ReadElementMacro $GridlinesControl returned '$gridlines' for a blank workbook, not VISIBLE."
    }
    if ($refresh -ne '') {
        throw "$RunActionMacro $RefreshControl returned '$refresh', not an empty text."
    }
    $after = Get-FileSha256 $addinPath
    if ($after -ne $before) {
        throw "Loading the add-in changed it: SHA-256 $before before, $after after."
    }
    Add-BuildStep $step 'PASS' 'The add-in loads, reads a blank workbook and runs REFRESH; the file is unchanged'

    $step = 'sha256'
    $script:Record.sha256 = $after
    [System.IO.File]::WriteAllText((Join-Path $script:BundleDir ($addinName + '.sha256')),
        ('{0}  {1}' -f $after, $addinName) + "`n", $Utf8NoBom)
    Add-BuildStep $step 'PASS' "$after  $addinName"
    $script:Record.result = 'PASS'
}
catch {
    Add-BuildStep $step 'FAIL' (Get-InnerMessage $_)
}
finally {
    foreach ($state in @($buildState, $loadState)) {
        $closed = Close-ExcelInstance $state
        if ($null -ne $closed -and $closed.Status -ne 'PASS') {
            Write-Log ('Closing the {0} instance: {1}' -f $state.Label, $closed.Detail)
        }
    }
    $script:Record.finished_utc = Get-UtcStamp
    Write-JsonFile 'build.json' $script:Record
}

Write-Host ''
Write-Host "Output: $script:BundleDir"
if ($script:Record.result -ne 'PASS') {
    Write-Host 'RESULT: FAIL - see build.log. Do not publish this add-in.'
    exit 1
}
Write-Host "Add-in:   $addinName"
Write-Host "SHA-256:  $($script:Record.sha256)"
if ($tag) {
    Write-Host 'Declare it when you check the release (RELEASING.md):'
    Write-Host ('  --asset-file "{0}"' -f $addinPath)
}
else {
    Write-Host 'No vX.Y.Z tag points at this commit, so this add-in is not a release asset.'
}
Write-Host 'RESULT: PASS'
exit 0
