<#
.SYNOPSIS
Build the demo workbook from the checked-out commit with one command, check
it, and write its SHA-256.

.DESCRIPTION
For the commit checked out in this repository, without any prompt:

1. preflight: reads the commit SHA and refuses a working tree with changes;
   names the workbook EXCEL_UI_DEMO_vX.Y.Z.xlsm when a vX.Y.Z tag, or a
   pre-release tag such as vX.Y.Z-rc.1, points at the commit, otherwise EXCEL_UI_DEMO_<SHA12>.xlsm, which is not a release
   build; creates a new output folder next to the checkout; and stops when
   "Trust access to the VBA project object model" is off;
2. sync: creates the workbook with tools\Sync-EXCEL_UI-VBA.ps1 -Mode Demo
   -NewWorkbook;
3. open and compile: opens it in an Excel instance of its own, set to
   msoAutomationSecurityLow so its macros run without the Enable Content
   message, waits for the macros and runs Debug > Compile VBAProject;
4. create-sheet: runs Demo_CreateDemoSheet through Demo_Test_RunLogged;
5. save: activates the demo sheet, records its check boxes and the text of
   its LAST RESULT cell, saves the workbook and quits that Excel instance;
6. export: exports the VBA with tools\Export-EXCEL_UI-VBA.ps1 and runs
   tools\compare_vba_export.py --mode demo --macros on it. The modules must
   match the source of the commit, the document modules may hold only
   Option Explicit, every OnAction binding of the workbook must name a
   Public parameterless Sub of the demo configuration, and no module may
   hold an Auto_Open procedure;
7. reopen: opens the saved workbook in a new Excel instance with macros
   enabled, runs no macro, and checks that the demo sheet is active and that
   its check boxes and LAST RESULT text are the ones recorded before the
   save; it closes the workbook without saving and checks that its bytes did
   not change;
8. sha256: writes <workbook>.sha256 and build.json, which records the
   commit, the tag, the SHA-256, the Excel host and every step.

Only the Excel instances this script starts are set to
msoAutomationSecurityLow; the Trust Center, the registry and the Trusted
Locations are left as they are. The first step that fails stops the build;
build.json and build.log then say which step and why, and the workbook must
not be published.

Exit codes: 0 the workbook was built and passed every check; 1 a step failed.

See RELEASING.md for how the workbook and its SHA-256 are published.

.PARAMETER OutDir
The output folder. It must be outside the checkout and new or empty. By
default, EXCEL_UI-demo-build-<SHA12>-<yyyyMMdd-HHmmss> next to the checkout.

.PARAMETER Python
The Python 3.11+ executable that runs tools\compare_vba_export.py. By
default the script looks for py -3, python and python3.

.PARAMETER RepoRoot
The repository. By default, the parent of this script's folder.

.EXAMPLE
.\tools\Build-EXCEL_UI-Demo.cmd

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Build-EXCEL_UI-Demo.ps1 -OutDir C:\Temp\demo-build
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

# DEMO_SHEET_NAME and RESULT_CELL of demo/M_EXCEL_UI_DEMO.bas.
$DemoSheetName = 'DEMO_UI'
$ResultCell = 'B25'
$DemoLoggedMacro = 'Demo_Test_RunLogged'
$DemoBuildMacro = 'Demo_CreateDemoSheet'
$MsoFormControl = 8
$XlCheckBox = 1
$ReleaseTagPattern = '^v\d+\.\d+\.\d+(-[0-9A-Za-z.\-]+)?(\+[0-9A-Za-z.\-]+)?$'

# What this script takes from tools\Certify-EXCEL_UI.ps1 and
# tools\Check-EXCEL_UI.ps1, so that all three open, run and close Excel the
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
    'Invoke-LoggedMacro', 'Get-MacroOutcome', 'ConvertFrom-Verdict', 'Get-LastLogLine', 'Close-ExcelInstance',
    'Invoke-WorkbookBuild', 'Add-LogLine'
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

function Read-DemoState($Workbook) {
    # What the demo sheet shows, read through the object model without
    # running a macro: the active sheet, each Forms check box and the text
    # of the LAST RESULT cell.
    # Shapes is read through the sheet on every call: returned from a script
    # block, the COM collection would be unrolled into a zero-based array.
    $sheet = Invoke-Excel { $Workbook.Worksheets.Item($DemoSheetName) }
    $boxes = [ordered]@{}
    $count = [int](Invoke-Excel { $sheet.Shapes.Count })
    for ($index = 1; $index -le $count; $index++) {
        $shape = Invoke-Excel { $sheet.Shapes.Item($index) }
        if ([int](Invoke-Excel { $shape.Type }) -eq $MsoFormControl -and
            [int](Invoke-Excel { $shape.FormControlType }) -eq $XlCheckBox) {
            $boxes[[string](Invoke-Excel { $shape.Name })] = [int](Invoke-Excel { $shape.ControlFormat.Value })
        }
        Release-Com $shape
    }
    $activeSheet = Invoke-Excel { $Workbook.ActiveSheet }
    $state = [ordered]@{
        active_sheet = [string](Invoke-Excel { $activeSheet.Name })
        check_boxes  = $boxes
        last_result  = [string](Invoke-Excel { $sheet.Range($ResultCell).Text })
    }
    Release-Com $activeSheet
    Release-Com $sheet
    if ($boxes.Count -eq 0) {
        throw "The sheet $DemoSheetName holds no check box."
    }
    return $state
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
        ('EXCEL_UI-demo-build-{0}-{1}' -f $label, $started.ToString('yyyyMMdd-HHmmss', $Invariant))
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
$workbookName = 'EXCEL_UI_DEMO_{0}.xlsm' -f $label
$workbookPath = Join-Path $script:BundleDir $workbookName
$exportPath = Join-Path $script:BundleDir 'export'

$script:Record = [ordered]@{
    schema           = 1
    tool             = 'tools/Build-EXCEL_UI-Demo.ps1'
    commit           = $sha
    tag              = $tag
    release_build    = ($null -ne $tag)
    workbook         = $workbookName
    sha256           = $null
    excel            = $null
    demo_state       = $null
    started_utc      = Get-UtcStamp $started
    finished_utc     = $null
    steps            = $script:Steps
    result           = 'FAIL'
}

Write-Log "VBA Excel UI demo build of commit $sha"
Write-Log "Output: $script:BundleDir"
if (-not $tag) {
    Write-Log 'No vX.Y.Z tag points at this commit: this is not a release build.'
}

# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------
$buildState = New-ExcelState 'build'
$reopenState = New-ExcelState 'reopen'
$step = 'preflight'
try {
    $officeVersion = Get-OfficeVersion
    if ((Get-VbaProjectAccess $officeVersion) -ne 'On') {
        throw ("'Trust access to the VBA project object model' is off. Building the workbook needs it: " +
               'turn it on in File > Options > Trust Center > Trust Center Settings > Macro Settings, ' +
               'if your policy allows. This script never changes it.')
    }
    $pythonCommand = Find-Python
    if ($null -eq $pythonCommand) {
        throw 'Python 3.11 or later was not found; pass -Python with its path.'
    }
    Add-BuildStep $step 'PASS' ('Commit {0}; workbook {1}' -f $sha, $workbookName)

    $step = 'sync'
    Invoke-WorkbookBuild -SyncScript (Join-Path $script:RepoRoot 'tools\Sync-EXCEL_UI-VBA.ps1') -Mode 'Demo' `
        -WorkbookPath $workbookPath -LogPath (Join-Path $script:BundleDir 'sync.log')
    Add-BuildStep $step 'PASS' "$workbookName created by tools\Sync-EXCEL_UI-VBA.ps1 -Mode Demo -NewWorkbook"

    $step = 'compile'
    Open-ExcelWorkbook $buildState $workbookPath
    $script:Record.excel = Get-ExcelHost $buildState
    Wait-WorkbookMacros $buildState
    Add-BuildStep $step 'PASS' (Invoke-ProjectCompile $buildState)

    $step = 'create-sheet'
    $outcome = Invoke-LoggedMacro -State $buildState -EntryPoint $DemoLoggedMacro -Macro $DemoBuildMacro `
        -LogPath (Join-Path $script:BundleDir 'create-sheet.log')
    if (-not $outcome.Passed) {
        throw ('{0}: {1}' -f $DemoBuildMacro, $outcome.Detail)
    }
    Add-BuildStep $step 'PASS' $outcome.Detail

    $step = 'save'
    $demoSheet = Invoke-Excel { $buildState.Workbook.Worksheets.Item($DemoSheetName) }
    Invoke-Excel { $demoSheet.Activate() }
    Release-Com $demoSheet
    $script:Record.demo_state = Read-DemoState $buildState.Workbook
    Invoke-Excel { $buildState.Excel.DisplayAlerts = $false }
    Invoke-Excel { $buildState.Workbook.Save() }
    $closed = Close-ExcelInstance $buildState
    if ($closed.Status -ne 'PASS') {
        throw $closed.Detail
    }
    Add-BuildStep $step 'PASS' ('Saved with {0} check box(es); LAST RESULT "{1}"' -f
                                $script:Record.demo_state.check_boxes.Count, $script:Record.demo_state.last_result)

    $step = 'export'
    $exportCode = Invoke-LoggedTool -Label 'export' -FilePath 'powershell.exe' -Arguments @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $script:RepoRoot 'tools\Export-EXCEL_UI-VBA.ps1'),
        '-WorkbookPath', $workbookPath, '-OutDir', $exportPath)
    if ($exportCode -ne 0) {
        throw "tools\Export-EXCEL_UI-VBA.ps1 exited with code $exportCode."
    }
    $compareCode = Invoke-LoggedTool -Label 'compare' -FilePath $pythonCommand.Exe -Arguments (
        @($pythonCommand.Arguments) + @((Join-Path $script:RepoRoot 'tools\compare_vba_export.py'),
            '--root', $script:RepoRoot, '--export', $exportPath, '--mode', 'demo', '--commit', $sha,
            '--workbook', $workbookPath, '--macros'))
    if ($compareCode -ne 0) {
        throw "tools\compare_vba_export.py exited with code $compareCode; see build.log."
    }
    Add-BuildStep $step 'PASS' 'Source, document modules and OnAction bindings match the commit'

    $step = 'reopen'
    $before = Get-FileSha256 $workbookPath
    Open-ExcelWorkbook $reopenState $workbookPath
    $reopened = Read-DemoState $reopenState.Workbook
    $closed = Close-ExcelInstance $reopenState
    if ($closed.Status -ne 'PASS') {
        throw $closed.Detail
    }
    $expected = ConvertTo-Json -InputObject $script:Record.demo_state -Depth 4 -Compress
    $actual = ConvertTo-Json -InputObject $reopened -Depth 4 -Compress
    if ($reopened.active_sheet -ne $DemoSheetName) {
        throw "The workbook opens on the sheet $($reopened.active_sheet), not on $DemoSheetName."
    }
    if ($actual -ne $expected) {
        throw "The reopened demo sheet differs from the one saved: saved $expected, reopened $actual."
    }
    $after = Get-FileSha256 $workbookPath
    if ($after -ne $before) {
        throw "Opening the workbook changed it: SHA-256 $before before, $after after."
    }
    Add-BuildStep $step 'PASS' "Opens on $DemoSheetName as saved, without running a macro; the file is unchanged"

    $step = 'sha256'
    $script:Record.sha256 = $after
    [System.IO.File]::WriteAllText((Join-Path $script:BundleDir ($workbookName + '.sha256')),
        ('{0}  {1}' -f $after, $workbookName) + "`n", $Utf8NoBom)
    Add-BuildStep $step 'PASS' "$after  $workbookName"
    $script:Record.result = 'PASS'
}
catch {
    Add-BuildStep $step 'FAIL' (Get-InnerMessage $_)
}
finally {
    foreach ($state in @($buildState, $reopenState)) {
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
    Write-Host 'RESULT: FAIL - see build.log. Do not publish this workbook.'
    exit 1
}
Write-Host "Workbook: $workbookName"
Write-Host "SHA-256:  $($script:Record.sha256)"
if ($tag) {
    Write-Host 'Declare it when you check the release (RELEASING.md):'
    Write-Host ('  --asset-file "{0}"' -f $workbookPath)
}
else {
    Write-Host 'No vX.Y.Z tag points at this commit, so this workbook is not a release asset.'
}
Write-Host 'RESULT: PASS'
exit 0
