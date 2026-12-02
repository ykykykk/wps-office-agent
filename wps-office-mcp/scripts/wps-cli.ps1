# Input: Action/Batch 参数与可选过滤条件
# Output: 标准 JSON 执行结果或 Action 列表
# Pos: WPS Office PowerShell 7 CLI 入口（包装 wps-com.ps1，支持单步、批处理、只读拦截与 DryRun）。
<#
.SYNOPSIS
    WPS Office PowerShell 7 CLI wrapper around wps-com.ps1.
.DESCRIPTION
    Supports single action calls (-Action / -Params / -ParamsFile), sequential
    JSON batch execution (-BatchFile / -BatchJson), read-only enforcement
    (-ReadOnly), dry-run validation (-DryRun), and action discovery (-ListActions).
#>

[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$Action,

    [Parameter(Position = 1)]
    [string]$Params = "{}",

    [string]$ParamsFile,
    [string]$BatchFile,
    [string]$BatchJson,

    [switch]$ListActions,
    [string]$Filter,
    [switch]$ReadOnly,
    [switch]$DryRun,
    [switch]$ContinueOnError,
    [switch]$Text,
    [int]$TimeoutSeconds = 30
)

if ($PSVersionTable.PSVersion.Major -lt 7) {
    [Console]::Error.WriteLine("wps-cli.ps1 requires PowerShell 7 or newer.")
    exit 1
}

$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::InputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

$ComScript = Join-Path $PSScriptRoot "wps-com.ps1"
if (-not (Test-Path -LiteralPath $ComScript)) {
    @{ success = $false; error = "wps-com.ps1 not found at $ComScript" } | ConvertTo-Json -Compress
    exit 1
}

$ReadOnlyActions = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($name in @(
    'ping', 'wireCheck', 'getAppInfo', 'getSelectedText',
    'getActiveWorkbook', 'getCellValue', 'getRangeData', 'diagnoseFormula',
    'getConditionalFormats', 'getDataValidations', 'getFormula', 'getCellInfo',
    'getExcelContext', 'getContext', 'getSheetList', 'getSelection',
    'findInSheet', 'getNamedRanges', 'getCellComments', 'getOpenWorkbooks',
    'getActiveDocument', 'getDocumentText', 'getOpenDocuments', 'getBookmarks',
    'getDocumentParagraphs', 'findInDocument', 'getComments', 'getDocumentStats',
    'getTrackChangesStatus',
    'getActivePresentation', 'getOpenPresentations', 'getSlideCount', 'getSlideInfo',
    'getSlideNotes', 'getTextBoxes', 'getSlideTitle', 'getShapes',
    'getPptTableCell', 'getSlideMaster', 'getAnimations', 'findPptText'
)) {
    $null = $ReadOnlyActions.Add($name)
}

function Get-ComActions {
    param([string]$ScriptPath)
    $lines = Get-Content -LiteralPath $ScriptPath -Encoding UTF8
    $inSwitch = $false
    $depth = 0
    $domain = 'common'
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    $ordered = [System.Collections.Generic.List[hashtable]]::new()
    foreach ($line in $lines) {
        if ($line -match '#\s*=+\s*Excel') { $domain = 'excel' }
        elseif ($line -match '#\s*=+\s*Word\s*=+') { $domain = 'word' }
        elseif ($line -match '#\s*=+\s*PPT\s*=+') { $domain = 'ppt' }
        if (-not $inSwitch) {
            if ($line -match '^\s*switch\s*\(\$Action\)') {
                $inSwitch = $true
                $depth = ([regex]::Matches($line, '\{').Count) - ([regex]::Matches($line, '\}').Count)
            }
            continue
        }
        if ($depth -eq 1 -and $line -match '^\s*"([^"]+)"\s*\{') {
            $act = $Matches[1]
            if ($seen.Add($act)) {
                $ordered.Add(@{ action = $act; domain = $domain })
            }
        }
        $depth += ([regex]::Matches($line, '\{').Count) - ([regex]::Matches($line, '\}').Count)
    }
    return $ordered
}

function Write-JsonOut {
    param([object]$Payload, [int]$ExitCode = 0)
    $json = $Payload | ConvertTo-Json -Depth 20 -Compress
    [Console]::Out.WriteLine($json)
    exit $ExitCode
}

function Invoke-ComChild {
    param(
        [string]$ActionName,
        [string]$ParamsJson,
        [int]$TimeoutSec
    )
    $pwshExe = (Get-Process -Id $PID).Path
    if (-not $pwshExe) { $pwshExe = "pwsh" }

    $psi = [System.Diagnostics.ProcessStartInfo]::new()
    $psi.FileName = $pwshExe
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = [System.Text.UTF8Encoding]::new($false)
    $psi.StandardErrorEncoding = [System.Text.UTF8Encoding]::new($false)
    foreach ($arg in @(
        '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
        '-File', $ComScript, '-Action', $ActionName, '-Params', $ParamsJson
    )) {
        $psi.ArgumentList.Add($arg)
    }

    $proc = [System.Diagnostics.Process]::Start($psi)
    $stdoutTask = $proc.StandardOutput.ReadToEndAsync()
    $stderrTask = $proc.StandardError.ReadToEndAsync()

    if (-not $proc.WaitForExit($TimeoutSec * 1000)) {
        try { $proc.Kill($true) } catch {}
        return @{ success = $false; action = $ActionName; error = "wps-com.ps1 timed out after ${TimeoutSec}s" }
    }

    $stdout = $stdoutTask.GetAwaiter().GetResult().Trim()
    $stderr = $stderrTask.GetAwaiter().GetResult().Trim()

    if ($proc.ExitCode -ne 0 -and -not $stdout) {
        return @{
            success  = $false
            action   = $ActionName
            exitCode = $proc.ExitCode
            error    = if ($stderr) { $stderr } else { "wps-com.ps1 exited with code $($proc.ExitCode)" }
        }
    }

    if (-not $stdout) {
        return @{
            success  = $false
            action   = $ActionName
            exitCode = $proc.ExitCode
            error    = if ($stderr) { $stderr } else { "Empty output from wps-com.ps1" }
        }
    }

    try {
        return ($stdout | ConvertFrom-Json -AsHashtable)
    } catch {
        return @{
            success = $false
            action  = $ActionName
            error   = "Non-JSON output from wps-com.ps1: $($stdout.Substring(0, [Math]::Min(200, $stdout.Length)))"
        }
    }
}

$AvailableEntries = Get-ComActions -ScriptPath $ComScript
$AvailableSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
foreach ($entry in $AvailableEntries) { $null = $AvailableSet.Add($entry.action) }

# 1. List actions mode
if ($ListActions) {
    $effectiveFilter = if ($Filter) { $Filter } elseif ($Action) { $Action } else { "" }
    $matchedEntries = @($AvailableEntries)
    if ($effectiveFilter) {
        $fLower = $effectiveFilter.Trim().ToLowerInvariant()
        $matchedEntries = @(
            $matchedEntries | Where-Object {
                $_.domain -eq $fLower -or $_.action -like "*$effectiveFilter*"
            }
        )
    }
    if ($ReadOnly) {
        $matchedEntries = @($matchedEntries | Where-Object { $ReadOnlyActions.Contains($_.action) })
    }
    $matched = @($matchedEntries | ForEach-Object { $_.action })
    if ($Text) {
        $matched | ForEach-Object { [Console]::Out.WriteLine($_) }
        exit 0
    }
    Write-JsonOut @{
        success  = $true
        count    = $matched.Count
        filter   = $effectiveFilter
        readOnly = [bool]$ReadOnly
        actions  = $matched
    } 0
}

# 2. Batch mode (-BatchFile or -BatchJson)
if ($BatchFile -or $BatchJson) {
    try {
        $rawBatch = if ($BatchFile) {
            if (-not (Test-Path -LiteralPath $BatchFile)) {
                Write-JsonOut @{ success = $false; error = "BatchFile not found: $BatchFile" } 1
            }
            Get-Content -LiteralPath $BatchFile -Raw -Encoding UTF8
        } else {
            $BatchJson
        }
        $parsed = $rawBatch | ConvertFrom-Json -AsHashtable
        $steps = if ($parsed -is [System.Collections.IDictionary] -and $parsed.ContainsKey('steps')) {
            @($parsed.steps)
        } elseif ($parsed -is [System.Collections.IList]) {
            @($parsed)
        } else {
            Write-JsonOut @{ success = $false; error = "Batch payload must be a JSON array or object with 'steps' array" } 1
        }
    } catch {
        Write-JsonOut @{ success = $false; error = "Invalid batch JSON: $($_.Exception.Message)" } 1
    }

    # Pre-validate all steps before touching COM
    $normalizedSteps = [System.Collections.Generic.List[hashtable]]::new()
    for ($i = 0; $i -lt $steps.Count; $i++) {
        $step = $steps[$i]
        $stepAction = [string]$step.action
        if (-not $stepAction) {
            Write-JsonOut @{ success = $false; error = "Batch step[$i] missing 'action'" } 1
        }
        if (-not $AvailableSet.Contains($stepAction)) {
            Write-JsonOut @{ success = $false; error = "Unknown action in step[$i]: $stepAction" } 1
        }
        if ($ReadOnly -and -not $ReadOnlyActions.Contains($stepAction)) {
            Write-JsonOut @{ success = $false; error = "Action '$stepAction' (step[$i]) is blocked in -ReadOnly mode" } 2
        }
        $stepParamsObj = if ($step.ContainsKey('params') -and $null -ne $step.params) { $step.params } else { @{} }
        $stepParamsJson = if ($stepParamsObj -is [string]) { $stepParamsObj } else { $stepParamsObj | ConvertTo-Json -Depth 20 -Compress }
        $normalizedSteps.Add(@{ index = $i; action = $stepAction; paramsJson = $stepParamsJson })
    }

    if ($DryRun) {
        Write-JsonOut @{
            success = $true
            dryRun  = $true
            total   = $normalizedSteps.Count
            actions = @($normalizedSteps | ForEach-Object { $_.action })
        } 0
    }

    $results = [System.Collections.Generic.List[hashtable]]::new()
    $completed = 0
    $failed = 0
    foreach ($st in $normalizedSteps) {
        $res = Invoke-ComChild -ActionName $st.action -ParamsJson $st.paramsJson -TimeoutSec $TimeoutSeconds
        $ok = ($res -is [System.Collections.IDictionary] -and $res.ContainsKey('success') -and $res.success -eq $true)
        $results.Add(@{ index = $st.index; action = $st.action; result = $res })
        if ($ok) {
            $completed++
        } else {
            $failed++
            if (-not $ContinueOnError) {
                break
            }
        }
    }

    Write-JsonOut @{
        success   = ($failed -eq 0)
        completed = $completed
        failed    = $failed
        total     = $normalizedSteps.Count
        results   = $results
    } $(if ($failed -eq 0) { 0 } else { 1 })
}

# 3. Single-action mode
if (-not $Action) {
    Write-JsonOut @{
        success = $false
        error   = "Usage: wps-cli.ps1 -Action <name> [-Params <json> | -ParamsFile <path>] | -BatchFile <path> | -ListActions [filter] [-ReadOnly] [-DryRun]"
    } 1
}

if (-not $AvailableSet.Contains($Action)) {
    Write-JsonOut @{ success = $false; error = "Unknown action: $Action (use -ListActions to inspect valid names)" } 1
}

if ($ReadOnly -and -not $ReadOnlyActions.Contains($Action)) {
    Write-JsonOut @{ success = $false; error = "Action '$Action' is blocked in -ReadOnly mode" } 2
}

$paramsJson = if ($ParamsFile) {
    if (-not (Test-Path -LiteralPath $ParamsFile)) {
        Write-JsonOut @{ success = $false; error = "ParamsFile not found: $ParamsFile" } 1
    }
    (Get-Content -LiteralPath $ParamsFile -Raw -Encoding UTF8).Trim()
} else {
    $Params
}

try {
    $null = $paramsJson | ConvertFrom-Json -AsHashtable
} catch {
    Write-JsonOut @{ success = $false; error = "Invalid JSON in -Params: $($_.Exception.Message)" } 1
}

if ($DryRun) {
    Write-JsonOut @{
        success  = $true
        dryRun   = $true
        action   = $Action
        readOnly = [bool]$ReadOnly
    } 0
}

$result = Invoke-ComChild -ActionName $Action -ParamsJson $paramsJson -TimeoutSec $TimeoutSeconds
$ok = ($result -is [System.Collections.IDictionary] -and $result.ContainsKey('success') -and $result.success -eq $true)
Write-JsonOut $result $(if ($ok) { 0 } else { 1 })
