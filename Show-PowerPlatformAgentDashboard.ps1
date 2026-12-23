param(
    [string]$ReportJsonPath = ".\powerplatform-agent-report.json",
    [string]$DebugJsonPath = ".\powerplatform-agent-report.debug.json",
    [string]$OutputHtmlPath = ".\powerplatform-agent-dashboard.html",
    [switch]$AutoOpen = $true
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (-not (Test-Path -LiteralPath $ReportJsonPath)) {
    throw "Report JSON not found: $ReportJsonPath. Run Get-PowerPlatformAgentReport.ps1 first."
}

function Get-Prop {
    param([object]$Obj, [string[]]$Names)
    if ($null -eq $Obj -or $Obj -isnot [psobject]) { return $null }
    foreach ($n in $Names) {
        if ($Obj.PSObject.Properties.Name -contains $n) { return $Obj.$n }
    }
    return $null
}

function Get-Int {
    param([object]$Value)
    if ($null -eq $Value) { return 0 }
    $n = 0
    if ([int]::TryParse([string]$Value, [ref]$n)) { return $n }
    try { return [int]$Value } catch { return 0 }
}

function Get-Double {
    param([object]$Value)
    if ($null -eq $Value) { return 0.0 }
    $n = 0.0
    if ([double]::TryParse([string]$Value, [ref]$n)) { return $n }
    try { return [double]$Value } catch { return 0.0 }
}

function Get-Status {
    param([object]$Row, [int]$TotalRuns, [int]$DecidedRuns, [bool]$IsLowPerforming, [double]$LowPerfScore)
    $ui = [string](Get-Prop -Obj $Row -Names @('UiStatus', 'status'))
    if (-not [string]::IsNullOrWhiteSpace($ui)) { return $ui }
    if ($TotalRuns -le 0) { return 'NoTelemetry' }
    if ($DecidedRuns -le 0) { return 'NotScored' }
    if ($DecidedRuns -lt 3) { return 'LowVolume' }
    if ($IsLowPerforming) { return 'LowPerforming' }
    if ($LowPerfScore -gt 0) { return 'Monitor' }
    return 'Healthy'
}

function Html {
    param([object]$Value)
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function To-FileHref {
    param([string]$PathValue)
    if ([string]::IsNullOrWhiteSpace($PathValue)) { return '' }
    if ([System.Uri]::IsWellFormedUriString($PathValue, [System.UriKind]::Absolute)) { return $PathValue }
    if (-not (Test-Path -LiteralPath $PathValue)) { return '' }
    return ('file:///' + ([System.IO.Path]::GetFullPath($PathValue)).Replace('\', '/')).Replace(' ', '%20')
}

function Resolve-EnvironmentTypeMap {
    $map = @{}
    try {
        $azCmd = Get-Command az -ErrorAction SilentlyContinue
        if (-not $azCmd) { return $map }
        $url = 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments?api-version=2024-05-01'
        $lines = @(& az rest --method get --url $url --resource https://service.powerapps.com --query "value[].{name:properties.displayName,envType:properties.environmentSku}" -o tsv --only-show-errors 2>$null)
        foreach ($line in $lines) {
            $parts = [string]$line -split "`t", 2
            if ($parts.Count -lt 2) { continue }
            $name = ([string]$parts[0]).Trim()
            $envType = ([string]$parts[1]).Trim()
            if (-not [string]::IsNullOrWhiteSpace($name) -and -not [string]::IsNullOrWhiteSpace($envType)) {
                $map[$name] = $envType
            }
        }
    }
    catch {
    }
    return $map
}

$raw = Get-Content -LiteralPath $ReportJsonPath -Raw
$rows = @()
if ($raw.Trim()) {
    $parsed = $raw | ConvertFrom-Json
    if ($parsed -is [System.Array]) {
        $rows = @($parsed)
    }
    elseif ($parsed -is [psobject]) {
        $propNames = @($parsed.PSObject.Properties.Name)
        $hasDirectRowShape = ($propNames -contains 'AgentName') -or ($propNames -contains 'name') -or ($propNames -contains 'AgentId') -or ($propNames -contains 'id')
        $hasValueArray = ($propNames -contains 'value') -and ($parsed.value -is [System.Collections.IEnumerable]) -and -not ($parsed.value -is [string])

        if ($hasValueArray) {
            $rows = @($parsed.value)
        }
        elseif ($hasDirectRowShape) {
            $rows = @($parsed)
        }
        else {
            $isColumnar = $false
            $len = 0
            foreach ($p in $propNames) {
                $v = $parsed.$p
                if ($v -is [System.Collections.IEnumerable] -and -not ($v -is [string])) {
                    $arr = @($v)
                    if ($arr.Count -gt 1) { $isColumnar = $true }
                    if ($arr.Count -gt $len) { $len = $arr.Count }
                }
            }

            if ($isColumnar -and $len -gt 0) {
                $expanded = New-Object System.Collections.Generic.List[object]
                for ($i = 0; $i -lt $len; $i++) {
                    $o = [ordered]@{}
                    foreach ($p in $propNames) {
                        $v = $parsed.$p
                        if ($v -is [System.Collections.IEnumerable] -and -not ($v -is [string])) {
                            $arr = @($v)
                            $o[$p] = if ($i -lt $arr.Count) { $arr[$i] } else { $null }
                        }
                        else {
                            $o[$p] = $v
                        }
                    }
                    $expanded.Add([pscustomobject]$o) | Out-Null
                }
                $rows = $expanded.ToArray()
            }
            else {
                $rows = @($parsed)
            }
        }
    }
}

$environmentTypeMap = Resolve-EnvironmentTypeMap
$data = New-Object System.Collections.Generic.List[object]
foreach ($r in @($rows)) {
    if ($null -eq $r) { continue }
    $name = [string](Get-Prop -Obj $r -Names @('AgentName', 'name'))
    $id = [string](Get-Prop -Obj $r -Names @('AgentId', 'id'))
    $env = ([string](Get-Prop -Obj $r -Names @('EnvironmentName', 'env')).Trim())
    $envType = [string](Get-Prop -Obj $r -Names @('EnvironmentType', 'environmentType', 'EnvironmentSku', 'environmentSku'))
    if ([string]::IsNullOrWhiteSpace($envType) -and -not [string]::IsNullOrWhiteSpace($env) -and $environmentTypeMap.ContainsKey($env)) {
        $envType = [string]$environmentTypeMap[$env]
    }
    if ([string]::IsNullOrWhiteSpace($envType)) { $envType = '-' }
    $agentType = [string](Get-Prop -Obj $r -Names @('AgentType', 'type'))
    $type = if ($agentType -eq 'CLIAgent') { 'GHCP' } else { 'Standard' }
    $sourceRaw = [string](Get-Prop -Obj $r -Names @('DataSource', 'source'))
    $source = if ($sourceRaw -eq 'Dataverse') { 'Dataverse transcripts' } elseif ($sourceRaw) { $sourceRaw } else { 'Copilot Studio history' }

    $total = Get-Int (Get-Prop -Obj $r -Names @('TotalRuns', 'total'))
    $activityTotal = Get-Int (Get-Prop -Obj $r -Names @('ActivityTotalRuns', 'activityTotal'))
    $completed = Get-Int (Get-Prop -Obj $r -Names @('CompletedRuns', 'completed'))
    $terminalFailed = Get-Int (Get-Prop -Obj $r -Names @('TerminalFailedRuns'))
    $partial = Get-Int (Get-Prop -Obj $r -Names @('PartialFailedRuns', 'partial'))
    $inferredFailed = Get-Int (Get-Prop -Obj $r -Names @('InferredFailedRuns'))
    $failed = $terminalFailed + $partial + $inferredFailed
    if ($failed -le 0) { $failed = Get-Int (Get-Prop -Obj $r -Names @('FailedRuns', 'failed')) }
    $unresolved = (Get-Int (Get-Prop -Obj $r -Names @('NoOutcomeRuns'))) + (Get-Int (Get-Prop -Obj $r -Names @('WorkingNoOutcomeRuns')))
    if ($unresolved -le 0) { $unresolved = Get-Int (Get-Prop -Obj $r -Names @('unresolved')) }
    $decided = Get-Int (Get-Prop -Obj $r -Names @('DecidedRuns', 'runs'))
    if ($decided -le 0) { $decided = $completed + $failed }
    $noturn = Get-Int (Get-Prop -Obj $r -Names @('noturn'))
    if ($noturn -le 0) { $noturn = $total - ($decided + $unresolved) }
    if ($noturn -lt 0) { $noturn = 0 }

    $succ = if ($decided -gt 0) { [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('SuccessRatePercent', 'succ'))), 2) } else { $null }
    $failPct = if ($decided -gt 0) { [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('FailureRatePercent', 'fail'))), 2) } else { $null }
    $unres = if ($total -gt 0) { [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('UnresolvedRatePercent', 'unres'))), 2) } else { $null }
    $lowPerfScore = [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('LowPerfScore', 'lowPerfScore'))), 2)
    $isLow = [bool](Get-Prop -Obj $r -Names @('IsLowPerforming'))
    $status = Get-Status -Row $r -TotalRuns $total -DecidedRuns $decided -IsLowPerforming:$isLow -LowPerfScore $lowPerfScore

    $topError = [string](Get-Prop -Obj $r -Names @('TopErrorCode', 'topError'))
    $topErrorCodes = [string](Get-Prop -Obj $r -Names @('TopErrorCodes'))
    $topErrorDisplay = $topError
    if (-not [string]::IsNullOrWhiteSpace($topErrorCodes)) {
        $topParts = @($topErrorCodes.Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -First 5)
        if ($topParts.Count -gt 0) {
            $topErrorDisplay = ($topParts -join '; ')
        }
    }
    $inventoryTotal = Get-Int (Get-Prop -Obj $r -Names @('InventoryTotalAgents', 'inventoryTotal'))
    $inventoryStandard = Get-Int (Get-Prop -Obj $r -Names @('InventoryStandardAgents', 'inventoryStandard'))
    $inventoryGhcp = Get-Int (Get-Prop -Obj $r -Names @('InventoryGhcpAgents', 'inventoryGhcp'))
    $topicsUsed = [string](Get-Prop -Obj $r -Names @('TopicsUsed', 'topicsUsed'))
    $toolsUsed = [string](Get-Prop -Obj $r -Names @('ToolsUsed', 'toolsUsed'))
    $connectorsUsed = [string](Get-Prop -Obj $r -Names @('ConnectorsUsed', 'connectorsUsed'))
    $knowledgeSourcesUsed = [string](Get-Prop -Obj $r -Names @('KnowledgeSourcesUsed', 'knowledgeSourcesUsed'))
    $failedToolName = [string](Get-Prop -Obj $r -Names @('TopFailedToolName', 'topFailedToolName'))
    $failedStepName = [string](Get-Prop -Obj $r -Names @('TopFailedStepName', 'topFailedStepName'))
    $transcriptCsv = [string](Get-Prop -Obj $r -Names @('TranscriptEvidenceCsvPath', 'transcriptCsv'))
    $transcriptJson = [string](Get-Prop -Obj $r -Names @('TranscriptEvidenceJsonPath', 'transcriptJson'))
    $errorReport = [string](Get-Prop -Obj $r -Names @('ErrorReportPath', 'errorReport'))
    $artifactRoot = [string](Get-Prop -Obj $r -Names @('ArtifactRootPath', 'artifactRoot'))
    $errors = @{}
    $rawErrorCounts = Get-Prop -Obj $r -Names @('ErrorCodeCounts')
    if ($rawErrorCounts) {
        if ($rawErrorCounts -is [System.Collections.IDictionary]) {
            foreach ($kObj in $rawErrorCounts.Keys) {
                $k = [string]$kObj
                $v = Get-Int $rawErrorCounts[$kObj]
                if (-not [string]::IsNullOrWhiteSpace($k) -and $v -gt 0) {
                    $errors[$k] = $v
                }
            }
        }
        else {
            $rawProps = $rawErrorCounts.PSObject.Properties
            if ($rawProps) {
                foreach ($p in $rawProps) {
                    $k = [string]$p.Name
                    $v = Get-Int $p.Value
                    if (-not [string]::IsNullOrWhiteSpace($k) -and $v -gt 0) {
                        $errors[$k] = $v
                    }
                }
            }
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($topErrorCodes)) {
        $parts = @($topErrorCodes.Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        foreach ($part in $parts) {
            $mErr = [regex]::Match($part, '^(?<name>.+?)\((?<count>\d+)\)$')
            if ($mErr.Success) {
                $k = [string]$mErr.Groups['name'].Value.Trim()
                $v = Get-Int $mErr.Groups['count'].Value
                if (-not [string]::IsNullOrWhiteSpace($k) -and $v -gt 0) {
                    if ($errors.ContainsKey($k)) {
                        if ($v -gt [int]$errors[$k]) { $errors[$k] = $v }
                    }
                    else {
                        $errors[$k] = $v
                    }
                }
            }
        }
    }
    if ($errors.Count -eq 0 -and -not [string]::IsNullOrWhiteSpace($topError)) {
        $errors[$topError] = [Math]::Max(1, (Get-Int (Get-Prop -Obj $r -Names @('TopErrorCodeCount', 'ErrorTaggedRuns'))))
    }

    $lastStepDisplay = [string](Get-Prop -Obj $r -Names @('LastObservedStep', 'lastStep'))
    if (-not [string]::IsNullOrWhiteSpace($failedToolName)) {
        $lastStepDisplay = $failedToolName
    }
    elseif (-not [string]::IsNullOrWhiteSpace($failedStepName)) {
        $lastStepDisplay = $failedStepName
    }

    $sessionTotal = Get-Int (Get-Prop -Obj $r -Names @('SessionTotalRuns', 'TotalRuns'))
    if ($sessionTotal -le 0) { $sessionTotal = $total }
    $activityRuns = Get-Int (Get-Prop -Obj $r -Names @('ActivityTotalRuns'))
    if ($activityRuns -le 0) { $activityRuns = Get-Int (Get-Prop -Obj $r -Names @('ActivityDecidedRuns')) }
    if ($activityRuns -le 0) { $activityRuns = $activityTotal }

    $data.Add([pscustomobject]@{
            name        = $name
            id          = $id
            env         = $env
            envType     = $envType
            type        = $type
            source      = $source
            status      = $status
            total       = $total
            runs        = $sessionTotal
            sessionTotal = $sessionTotal
            sessionRuns  = Get-Int (Get-Prop -Obj $r -Names @('SessionDecidedRuns', 'DecidedRuns'))
            sessionCompleted = Get-Int (Get-Prop -Obj $r -Names @('CompletedRuns'))
            sessionFailed = $failed
            sessionPartial = $partial
            sessionUnresolved = $unresolved
            sessionNoTurn = $noturn
            completed   = $completed
            failed      = $failed
            partial     = $partial
            unresolved  = $unresolved
            noturn      = $noturn
            activityTotal = if ($activityTotal -gt 0) { $activityTotal } else { $total }
            activityRuns  = $activityRuns
            activityCompleted = Get-Int (Get-Prop -Obj $r -Names @('ActivityCompletedRuns'))
            activityFailed = Get-Int (Get-Prop -Obj $r -Names @('ActivityFailedRuns'))
            activityPartial = Get-Int (Get-Prop -Obj $r -Names @('ActivityPartialFailedRuns'))
            activityUnresolved = Get-Int (Get-Prop -Obj $r -Names @('ActivityUnresolvedRuns'))
            activityNoTurn = Get-Int (Get-Prop -Obj $r -Names @('ActivityNoUserTurnRuns'))
            topError    = $topErrorDisplay
            inventoryTotal = $inventoryTotal
            inventoryStandard = $inventoryStandard
            inventoryGhcp = $inventoryGhcp
            errors      = $errors
            succ        = $succ
            fail        = $failPct
            unres       = $unres
            activitySucc = [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('ActivitySuccessRatePercent'))), 2)
            activityFail = [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('ActivityFailureRatePercent'))), 2)
            activityUnres = [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('ActivityUnresolvedRatePercent'))), 2)
            avgCycle    = [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('AvgCycleSeconds', 'avgCycle'))), 2)
            maxCycle    = [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('MaxCycleSeconds', 'maxCycle'))), 2)
            userSec     = [math]::Round((Get-Double (Get-Prop -Obj $r -Names @('EstimatedTotalCycleSeconds', 'userSec'))), 2)
            first       = Get-Prop -Obj $r -Names @('LastConversationStartUtc', 'first')
            last        = Get-Prop -Obj $r -Names @('LastConversationEndUtc', 'last')
            lowPerfScore = $lowPerfScore
            reason      = [string](Get-Prop -Obj $r -Names @('LowPerformanceReason', 'reason'))
            lastStep    = $lastStepDisplay
            failedTool  = $failedToolName
            failedStep  = $failedStepName
            topicsUsed  = $topicsUsed
            toolsUsed   = $toolsUsed
            connectorsUsed = $connectorsUsed
            knowledgeSourcesUsed = $knowledgeSourcesUsed
            transcriptCsv = $transcriptCsv
            transcriptJson = $transcriptJson
            errorReport = $errorReport
            artifactRoot = $artifactRoot
        }) | Out-Null
}

$debugRows = @()
if (Test-Path -LiteralPath $DebugJsonPath) {
    try {
        $debugRaw = Get-Content -LiteralPath $DebugJsonPath -Raw
        if ($debugRaw.Trim()) {
            $debugParsed = $debugRaw | ConvertFrom-Json
            if ($debugParsed -is [System.Array]) {
                $debugRows = @($debugParsed)
            }
            elseif ($debugParsed -is [psobject]) {
                $debugRows = @($debugParsed)
            }
        }
    }
    catch {
        $debugRows = @()
    }
}

$windowFrom = ''
$windowTo = ''
if ($rows.Count -gt 0 -and $rows[0] -is [psobject]) {
    $windowFrom = [string](Get-Prop -Obj $rows[0] -Names @('WindowFrom'))
    $windowTo = [string](Get-Prop -Obj $rows[0] -Names @('WindowTo'))
}
$generated = (Get-Date).ToString('dd MMM yyyy HH:mm')

$reportFull = [System.IO.Path]::GetFullPath($ReportJsonPath)
$csvPath = [System.IO.Path]::ChangeExtension($reportFull, '.csv')
$sessionCsvPath = Join-Path ([System.IO.Path]::GetDirectoryName($reportFull)) ([System.IO.Path]::GetFileNameWithoutExtension($reportFull) + '.session-report.csv')
$sessionJsonPath = Join-Path ([System.IO.Path]::GetDirectoryName($reportFull)) ([System.IO.Path]::GetFileNameWithoutExtension($reportFull) + '.session-report.json')
$activityCsvPath = Join-Path ([System.IO.Path]::GetDirectoryName($reportFull)) ([System.IO.Path]::GetFileNameWithoutExtension($reportFull) + '.activity-report.csv')
$activityJsonPath = Join-Path ([System.IO.Path]::GetDirectoryName($reportFull)) ([System.IO.Path]::GetFileNameWithoutExtension($reportFull) + '.activity-report.json')
$debugFull = if ([System.IO.Path]::IsPathRooted($DebugJsonPath)) { $DebugJsonPath } else { [System.IO.Path]::GetFullPath($DebugJsonPath) }
$evidenceCsv = [System.IO.Path]::ChangeExtension($OutputHtmlPath, '.low-perf-evidence.csv')
$artifactsPath = Join-Path ([System.IO.Path]::GetDirectoryName($reportFull)) ([System.IO.Path]::GetFileNameWithoutExtension($reportFull) + '.artifacts')

$lowEvidence = @($data.ToArray() | Where-Object { $_.status -eq 'LowPerforming' } | ForEach-Object {
        [pscustomobject]@{
            AgentName = $_.name
            AgentId = $_.id
            Environment = $_.env
            Status = $_.status
            LowPerfScore = $_.lowPerfScore
            Reason = $_.reason
            TotalRuns = $_.total
            DecidedRuns = $_.runs
            Completed = $_.completed
            Failed = $_.failed
            PartialFail = $_.partial
            Unresolved = $_.unresolved
            SuccessPercent = $_.succ
            FailurePercent = $_.fail
            UnresolvedPercent = $_.unres
            TopError = $_.topError
            LastRunStart = $_.first
            LastRunEnd = $_.last
        }
    })
$lowEvidence | Export-Csv -NoTypeInformation -Encoding UTF8 -Path $evidenceCsv

$dataArray = @($data.ToArray())
if ($dataArray.Count -eq 1) {
    # Windows PowerShell may serialize a single-item array as an object; force array JSON for the dashboard JS.
    $dataJson = '[' + ($dataArray[0] | ConvertTo-Json -Depth 20 -Compress) + ']'
}
else {
    $dataJson = ($dataArray | ConvertTo-Json -Depth 20 -Compress)
}

$inventoryTotalOverride = 0
$inventoryStandardOverride = 0
$inventoryGhcpOverride = 0
foreach ($r in $dataArray) {
    $inventoryTotalOverride = [Math]::Max($inventoryTotalOverride, (Get-Int $r.inventoryTotal))
    $inventoryStandardOverride = [Math]::Max($inventoryStandardOverride, (Get-Int $r.inventoryStandard))
    $inventoryGhcpOverride = [Math]::Max($inventoryGhcpOverride, (Get-Int $r.inventoryGhcp))
}

$agentsCount = if ($inventoryTotalOverride -gt 0) { $inventoryTotalOverride } else { $dataArray.Count }
$withRunsCount = 0
$scoredRuns = 0
$lowCount = 0
$monitorCount = 0
$healthyCount = 0
$lowVolCount = 0
$notScoredCount = 0
$noTelCount = 0
$ghcpCount = 0
$standardCount = 0
$completedSum = 0
$failedSum = 0
$partialSum = 0
$unresolvedSum = 0

foreach ($r in $dataArray) {
    if ((Get-Int $r.total) -gt 0) { $withRunsCount++ }
    $scoredRuns += Get-Int $r.runs
    $completedSum += Get-Int $r.completed
    $failedSum += Get-Int $r.failed
    $partialSum += Get-Int $r.partial
    $unresolvedSum += Get-Int $r.unresolved
    if ([string]$r.type -eq 'GHCP') { $ghcpCount++ } else { $standardCount++ }
    switch ([string]$r.status) {
        'LowPerforming' { $lowCount++ }
        'Monitor' { $monitorCount++ }
        'Healthy' { $healthyCount++ }
        'LowVolume' { $lowVolCount++ }
        'NotScored' { $notScoredCount++ }
        'NoTelemetry' { $noTelCount++ }
    }
    if ($inventoryStandardOverride -gt 0 -or $inventoryGhcpOverride -gt 0) {
        $standardCount = $inventoryStandardOverride
        $ghcpCount = $inventoryGhcpOverride
    }
}

$kpisHtml = @(
    '<div class="kpi"><div class="kl">Total agents</div><div class="kv">' + $agentsCount + '</div></div>',
    '<div class="kpi"><div class="kl">Agents with runs</div><div class="kv">' + $withRunsCount + '</div></div>',
    '<div class="kpi"><div class="kl">No telemetry</div><div class="kv">' + $noTelCount + '</div></div>',
    '<div class="kpi"><div class="kl">Low performing</div><div class="kv k-red">' + $lowCount + '</div></div>',
    '<div class="kpi"><div class="kl">Monitor</div><div class="kv k-amber">' + $monitorCount + '</div></div>',
    '<div class="kpi"><div class="kl">Healthy</div><div class="kv k-green">' + $healthyCount + '</div></div>',
    '<div class="kpi"><div class="kl">GHCP agents</div><div class="kv">' + $ghcpCount + '</div></div>',
    '<div class="kpi"><div class="kl">Standard agents</div><div class="kv">' + $standardCount + '</div></div>'
) -join ''

$eventsTotal = $completedSum + $failedSum + $partialSum + $unresolvedSum
function Get-BarPct([int]$value, [int]$total) {
    if ($total -le 0) { return '0%' }
    return [math]::Round(($value * 100.0 / $total), 2).ToString('0.##') + '%'
}
$summaryText = 'Scored runs: ' + $eventsTotal + ' | Completed: ' + $completedSum + ' | Failed: ' + $failedSum + ' | PartialFail: ' + $partialSum + ' | Unresolved: ' + $unresolvedSum
$barHtml = '<span style="width:' + (Get-BarPct $completedSum $eventsTotal) + ';background:#1e8e5a"></span>' +
    '<span style="width:' + (Get-BarPct $failedSum $eventsTotal) + ';background:#c0392b"></span>' +
    '<span style="width:' + (Get-BarPct $partialSum $eventsTotal) + ';background:#c98a00"></span>' +
    '<span style="width:' + (Get-BarPct $unresolvedSum $eventsTotal) + ';background:#6b7b8f"></span>'
$legendHtml = '<span class="lg"><i style="background:#1e8e5a"></i>Completed</span>' +
    '<span class="lg"><i style="background:#c0392b"></i>Failed</span>' +
    '<span class="lg"><i style="background:#c98a00"></i>PartialFail</span>' +
    '<span class="lg"><i style="background:#6b7b8f"></i>Unresolved</span>'

$gapText = 'LowPerforming: ' + $lowCount + ' | Monitor: ' + $monitorCount + ' | Healthy: ' + $healthyCount + ' | LowVolume: ' + $lowVolCount + ' | NotScored: ' + $notScoredCount + ' | NoTelemetry: ' + $noTelCount

$errorTotals = @{}
foreach ($r in $dataArray) {
    if ($r.errors -is [hashtable]) {
        foreach ($k in $r.errors.Keys) {
            $errorTotals[$k] = (Get-Int $errorTotals[$k]) + (Get-Int $r.errors[$k])
        }
    }
}
$errorRows = @()
foreach ($k in $errorTotals.Keys) {
    $errorRows += [pscustomobject]@{ k = $k; v = Get-Int $errorTotals[$k] }
}
$errorRows = @($errorRows | Sort-Object -Property v -Descending | Select-Object -First 10)
$errorMax = 0
if ($errorRows.Count -gt 0) {
    $errorMax = Get-Int $errorRows[0].v
}
$errorsHtml = ''
if ($errorRows.Count -eq 0) {
    $errorsHtml = "<div class='note'>No errors in filtered data.</div>"
}
else {
    foreach ($er in $errorRows) {
        $width = if ($errorMax -gt 0) { [math]::Round(($er.v * 100.0 / $errorMax), 2).ToString('0.##') } else { '0' }
        $errorsHtml += '<div class="er"><div class="en">' + (Html $er.k) + '</div><div class="eb"><b style="width:' + $width + '%"></b></div><div class="ec">' + $er.v + '</div></div>'
    }
}

$allEnvNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($r in $dataArray) {
    $envName = ([string]$r.env).Trim()
    if (-not [string]::IsNullOrWhiteSpace($envName)) { [void]$allEnvNames.Add($envName) }
}
foreach ($dr in $debugRows) {
    $envName = ([string](Get-Prop -Obj $dr -Names @('EnvironmentName')).Trim())
    if (-not [string]::IsNullOrWhiteSpace($envName)) { [void]$allEnvNames.Add($envName) }
}

if ($environmentTypeMap.Count -eq 0) {
    try {
        $url = 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments?api-version=2024-05-01'
        $lines = @(& az rest --method get --url $url --resource https://service.powerapps.com --query "value[].{name:properties.displayName,envType:properties.environmentSku}" -o tsv --only-show-errors 2>$null)
        foreach ($line in $lines) {
            $parts = [string]$line -split "`t", 2
            if ($parts.Count -lt 2) { continue }
            $nm = ([string]$parts[0]).Trim()
            $tp = ([string]$parts[1]).Trim()
            if (-not [string]::IsNullOrWhiteSpace($nm) -and -not [string]::IsNullOrWhiteSpace($tp)) { $environmentTypeMap[$nm] = $tp }
        }
    }
    catch {
    }
}

$envMap = @{}
foreach ($envName in $allEnvNames) {
    $envType = if (-not [string]::IsNullOrWhiteSpace($envName) -and $environmentTypeMap.ContainsKey($envName)) { [string]$environmentTypeMap[$envName] } else { '-' }
    $envMap[$envName] = [ordered]@{
        agents = 0
        withRuns = 0
        scoredRuns = 0
        low = 0
        envType = $envType
        types = @{}
        hasData = $false
    }
}
foreach ($r in $dataArray) {
    $envName = ([string]$r.env).Trim()
    if (-not $envMap.ContainsKey($envName)) {
        $envType = if (-not [string]::IsNullOrWhiteSpace($envName) -and $environmentTypeMap.ContainsKey($envName)) { [string]$environmentTypeMap[$envName] } else { '-' }
        $envMap[$envName] = [ordered]@{
            agents = 0
            withRuns = 0
            scoredRuns = 0
            low = 0
            envType = $envType
            types = @{}
            hasData = $false
        }
    }
    $o = $envMap[$envName]
    $o.agents++
    if ((Get-Int $r.total) -gt 0) { $o.withRuns++ }
    $o.scoredRuns += Get-Int $r.runs
    if ([string]$r.status -eq 'LowPerforming') { $o.low++ }
    if ([string]::IsNullOrWhiteSpace([string]$o.envType) -or [string]$o.envType -eq '-') {
        if (-not [string]::IsNullOrWhiteSpace([string]$r.envType)) { $o.envType = [string]$r.envType }
    }
    $o.types[[string]$r.type] = $true
    if (-not [string]::IsNullOrWhiteSpace([string]$r.source) -and [string]$r.source -ne '-') { $o.hasData = $true }
}

$envKeys = @($envMap.Keys | Sort-Object)
$envOptionsHtml = '<option value="">All</option>'
$envRowsHtml = ''
foreach ($ek in $envKeys) {
    $o = $envMap[$ek]
    $envOptionsHtml += '<option value="' + (Html $ek) + '">' + (Html $ek) + '</option>'
    $envRowsHtml += '<tr><td>' + (Html $ek) + '</td><td>' + (Html $o.envType) + '</td><td class="n">' + $o.agents + '</td><td class="n">' + $o.withRuns + '</td><td class="n">' + $o.scoredRuns + '</td><td class="n">' + $o.low + '</td><td>' + ($(if ($o.hasData) { 'OK' } else { 'NoTelemetry' })) + '</td></tr>'
}

$agentRowsHtml = ''
$orderedAgents = @($dataArray | Sort-Object -Property @{Expression = { [string]$_.status } }, @{Expression = { Get-Double $_.lowPerfScore }; Descending = $true }, @{Expression = { Get-Int $_.total }; Descending = $true }, @{Expression = { [string]$_.name } })
foreach ($r in $orderedAgents) {
    $transcriptCsvHref = To-FileHref -PathValue ([string]$r.transcriptCsv)
    $transcriptJsonHref = To-FileHref -PathValue ([string]$r.transcriptJson)
    $evidenceLinks = @()
    if ($transcriptCsvHref) { $evidenceLinks += '<a href="' + (Html $transcriptCsvHref) + '">Activity log CSV</a>' }
    if ($transcriptJsonHref) { $evidenceLinks += '<a href="' + (Html $transcriptJsonHref) + '">Activity log JSON</a>' }
    $evidenceCell = if ($evidenceLinks.Count -gt 0) { ($evidenceLinks -join ' | ') } else { '' }

    $agentRowsHtml += '<tr><td><div class="nm">' + (Html $r.name) + '</div><div class="id">' + (Html $r.id) + '</div></td>' +
        '<td>' + (Html $r.env) + '</td><td>' + (Html $r.type) + '</td><td>' + (Html $r.source) + '</td>' +
        '<td><span class="pill ' + (Html $r.status) + '">' + (Html $r.status) + '</span></td>' +
        '<td class="n">' + (Get-Int $r.total) + ' / ' + (Get-Int $r.activityTotal) + '</td><td class="n">' + (Get-Int $r.runs) + '</td><td class="n">' + (Get-Int $r.completed) + '</td><td class="n">' + (Get-Int $r.failed) + '</td><td class="n">' + (Get-Int $r.partial) + '</td><td class="n">' + (Get-Int $r.unresolved) + '</td><td class="n">' + (Get-Int $r.noturn) + '</td>' +
        '<td class="n">' + ($(if ($null -eq $r.succ) { '' } else { [math]::Round((Get-Double $r.succ), 2).ToString('0.##') })) + '</td>' +
        '<td class="n">' + ($(if ($null -eq $r.fail) { '' } else { [math]::Round((Get-Double $r.fail), 2).ToString('0.##') })) + '</td>' +
        '<td class="n">' + ($(if ($null -eq $r.unres) { '' } else { [math]::Round((Get-Double $r.unres), 2).ToString('0.##') })) + '</td>' +
        '<td class="n">' + ([math]::Round((Get-Double $r.avgCycle), 2).ToString('0.##')) + '</td><td class="n">' + ([math]::Round((Get-Double $r.maxCycle), 2).ToString('0.##')) + '</td><td class="n">' + ([math]::Round((Get-Double $r.userSec), 2).ToString('0.##')) + '</td><td class="n">' + ([math]::Round((Get-Double $r.lowPerfScore), 2).ToString('0.##')) + '</td>' +
        '<td>' + ($(if ([string]::IsNullOrWhiteSpace([string]$r.topError)) { '' } else { '<span class="toperr-cell">' + (Html $r.topError) + '</span>' })) + '</td><td>' + (Html $r.reason) + '</td><td>' + ($(if ((Get-Int $r.failed) -gt 0 -and -not [string]::IsNullOrWhiteSpace([string]$r.lastStep)) { '<span class="failed-step">' + (Html $r.lastStep) + '</span>' } else { (Html $r.lastStep) })) + '</td><td>' + (Html $r.topicsUsed) + '</td><td>' + (Html $r.toolsUsed) + '</td><td>' + (Html $r.connectorsUsed) + '</td><td>' + (Html $r.knowledgeSourcesUsed) + '</td><td>' + $evidenceCell + '</td></tr>'
}

$csvHref = ('file:///' + $csvPath.Replace('\', '/')).Replace(' ', '%20')
$jsonHref = ('file:///' + $reportFull.Replace('\', '/')).Replace(' ', '%20')
$sessionCsvHref = To-FileHref -PathValue $sessionCsvPath
$sessionJsonHref = To-FileHref -PathValue $sessionJsonPath
$activityCsvHref = To-FileHref -PathValue $activityCsvPath
$activityJsonHref = To-FileHref -PathValue $activityJsonPath
$debugHref = ('file:///' + $debugFull.Replace('\', '/')).Replace(' ', '%20')
$evidenceHref = ('file:///' + ([System.IO.Path]::GetFullPath($evidenceCsv)).Replace('\', '/')).Replace(' ', '%20')
$artifactsHref = To-FileHref -PathValue $artifactsPath

$html = @'
<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Copilot Studio Agent Performance Dashboard</title>
<style>
body{margin:0;background:#121212;color:#e8e8e8;font:13px/1.4 "Segoe UI",Arial,sans-serif;padding:12px}
h1{margin:0;font-size:32px;color:#ffffff;line-height:1.08}.sub{color:#b4b4b8;margin:4px 0 10px;font-size:13px}
.hero{display:flex;justify-content:space-between;align-items:flex-start;gap:10px;flex-wrap:wrap;margin-bottom:8px}
.envWrap{min-width:220px}
.envWrap label{display:block;color:#b8b8b8;font-size:12px;margin-bottom:6px}
.envWrap select{min-width:220px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px;margin-bottom:8px}
.kpi{background:#1f1f1f;border:1px solid #343438;border-radius:10px;padding:10px 12px;min-width:0}
.card{background:#1f1f1f;border:1px solid #343438;border-radius:10px;padding:12px;margin-bottom:8px}
.split{display:flex;gap:8px;align-items:stretch;flex-wrap:wrap}
.split .left{flex:1;min-width:480px}
.split .right{width:34%;min-width:300px}
.kl{color:#b2b2b2;font-size:12px}.kv{font-size:30px;font-weight:700;color:#ffffff}
.k-red{color:#f0a2a2}.k-amber{color:#f7e08a}.k-green{color:#8ce5bf}
.card h2{font-size:24px;margin:0 0 8px;color:#ffffff}
.bar{display:flex;height:18px;border-radius:8px;overflow:hidden;background:#2e2e33;margin:8px 0}
.lg{display:inline-flex;align-items:center;gap:6px;margin-right:12px;color:#d0d0d4;font-size:13px}.lg i{width:10px;height:10px;border-radius:50%;display:inline-block}
.er{display:flex;align-items:center;gap:8px;margin:5px 0}.en{font-size:12px;min-width:180px;max-width:260px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.eb{background:#2e2e33;border-radius:8px;height:10px;flex:1}.eb b{display:block;height:100%;background:#d64a4a;border-radius:8px}.ec{text-align:right;width:26px;font-size:12px}
.errtag{display:inline-block;background:#4b4d52;color:#e3e3e6;border:1px solid #6b6d72;border-radius:2px;padding:1px 6px}
.toperr-cell{background:#3a2022;color:#f6b3b0;border:1px solid #7c2d31;border-radius:6px;padding:1px 6px;display:inline-block}
.failed-step{display:inline-block;background:#3a2022;color:#f6b3b0;border:1px solid #7c2d31;border-radius:6px;padding:1px 6px}
.filters{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:8px;align-items:center}
.filters select{min-width:140px}
.filters input{min-width:200px}
input,select{background:#1f1f1f;color:#f0f0f0;border:1px solid #56585d;border-radius:8px;padding:6px 10px;font:inherit}
.tw{overflow:auto;max-height:560px}table{width:100%;border-collapse:collapse;font-size:12px}
th,td{padding:7px 6px;border-bottom:1px solid #313236;text-align:left;white-space:nowrap}th{color:#c8c8ce;font-weight:600;cursor:pointer;position:sticky;top:0;background:#1a1a1d}
td.n{text-align:center}.id{color:#8f8f95;font-size:11px}.nm{font-weight:600;color:#f0f0f0}
.envcov{table-layout:fixed}
.envcov th,.envcov td{padding:6px 6px}
.envcov th:nth-child(1),.envcov td:nth-child(1){width:26%}
.envcov th:nth-child(2),.envcov td:nth-child(2){width:10%}
.envcov th:nth-child(3),.envcov td:nth-child(3),
.envcov th:nth-child(4),.envcov td:nth-child(4),
.envcov th:nth-child(5),.envcov td:nth-child(5),
.envcov th:nth-child(6),.envcov td:nth-child(6){width:10%;text-align:center}
.envcov th:nth-child(7),.envcov td:nth-child(7){width:14%}
.pill{padding:3px 10px;border-radius:999px;font-size:12px;font-weight:600;border:1px solid transparent}
.LowPerforming{background:#3a2022;color:#f6b3b0;border-color:#7c2d31}.Healthy{background:#1f3328;color:#9be0bc;border-color:#296847}.Monitor{background:#3d3420;color:#f0d892;border-color:#7f6a2f}.LowVolume{background:#2f2f34;color:#bdbdc7;border-color:#4c4d56}.NotScored,.NoTelemetry{background:#2b2b2f;color:#a2a2aa;border-color:#42434a}
.note{color:#b0b0b8;font-size:11px;margin-top:6px}
.links a{margin-right:14px;color:#8fb7ff}
a{color:#8fb7ff}
</style></head><body>
<div class="hero"><div><h1>Copilot Studio Agent Performance Dashboard</h1>
<div class="sub">Dataverse transcripts + Copilot Studio conversation history | window <span id="win"></span> | generated __GENERATED__ IST</div></div>
<div class="envWrap"><label for="env">Environment</label><select id="env">__ENV_OPTIONS_HTML__</select></div></div>
<div class="kpis" id="kpis">__KPI_HTML__</div>
<div class="split"><div class="card left"><h2>Events summary</h2><div id="sum">__SUMMARY_TEXT__</div><div class="bar" id="bar">__BAR_HTML__</div><div id="leg">__LEGEND_HTML__</div><div style="border-top:1px solid #33353b;margin-top:12px;padding-top:10px"><b>Gap summary:</b> <span id="gap">__GAP_TEXT__</span></div></div>
<div class="card right"><h2>Top errors</h2><div id="err">__ERRORS_HTML__</div></div></div>
<div class="card"><h2>Environment Coverage</h2><div class="tw" style="max-height:none"><table class="envcov"><thead><tr><th>Environment</th><th>Type</th><th>Agents</th><th>Agents with runs</th><th>Scored runs</th><th>Low performing</th><th>Data access</th></tr></thead><tbody id="envt"></tbody></table></div></div>
<div class="card"><h2>Agents</h2>
<div class="filters"><input id="q" placeholder="Search agent name/id"><select id="vm"><option value="session" selected>Session view</option><option value="activity">Activity view</option></select><select id="fs"><option value="">All status</option><option>LowPerforming</option><option>Monitor</option><option>Healthy</option><option>LowVolume</option><option>NotScored</option><option>NoTelemetry</option></select><select id="ft"><option value="">All types</option><option value="Standard" selected>Standard</option><option value="GHCP">GHCP</option></select><select id="fm"><option value="">All agents</option><option value="1">Agents with runs</option></select></div>
<div class="tw"><table><thead><tr id="hd"><th data-k="name">Agent</th><th data-k="env">Environment</th><th data-k="type">Type</th><th data-k="source">Source</th><th data-k="status">Status</th><th data-k="total">Sessions / Activities</th><th data-k="runs">Runs</th><th data-k="completed">Completed</th><th data-k="failed">Failed</th><th data-k="partial">Partial</th><th data-k="unresolved">Unresolved</th><th data-k="noturn">NoUserTurn</th><th data-k="succ">Success %</th><th data-k="fail">Failure %</th><th data-k="unres">Unresolved %</th><th data-k="avgCycle">AvgCycle(s)</th><th data-k="maxCycle">MaxCycle(s)</th><th data-k="userSec">UserSec</th><th data-k="lowPerfScore">LowPerfScore</th><th data-k="topError">TopError</th><th data-k="reason">Reason</th><th data-k="lastStep">LastStepRun</th><th data-k="topicsUsed">Topics</th><th data-k="toolsUsed">Tools</th><th data-k="connectorsUsed">Connectors</th><th data-k="knowledgeSourcesUsed">Knowledge sources</th><th data-k="evidence">Evidence</th></tr></thead><tbody id="tb">__AGENT_ROWS_HTML__</tbody></table></div>
<div class="note"><b>Why low performing:</b> use Reason and LowPerfScore columns; use per-row Activity log links for evidence.</div></div>
<script>
var D=__DATA__;
var WF="__WINDOW_FROM__", WT="__WINDOW_TO__";
document.getElementById("win").innerHTML=(WF||"-")+" to "+(WT||"-");
var sortKey="total", sortDir=-1;

function n(v){ var x=Number(v); return isNaN(x)?0:x; }
function pct(v){ return (v===null||typeof v==="undefined"||v==="") ? "" : Number(v).toFixed(2); }
function statusRank(s){ var m={LowPerforming:0,Monitor:1,Healthy:2,LowVolume:3,NotScored:4,NoTelemetry:5}; return (typeof m[s]!=="undefined")?m[s]:99; }
function mode(){ var vm=document.getElementById("vm"); return vm ? String(vm.value||"session") : "session"; }
function mRuns(r, vm){ return vm==="activity" ? n(r.activityRuns) : n(r.runs); }
function mTotal(r, vm){ return vm==="activity" ? n(r.activityTotal) : n(r.total); }
function mCompleted(r, vm){ return vm==="activity" ? n(r.activityCompleted) : n(r.completed); }
function mFailed(r, vm){ return vm==="activity" ? n(r.activityFailed) : n(r.failed); }
function mPartial(r, vm){ return vm==="activity" ? n(r.activityPartial) : n(r.partial); }
function mUnresolved(r, vm){ return vm==="activity" ? n(r.activityUnresolved) : n(r.unresolved); }
function mNoTurn(r, vm){ return vm==="activity" ? n(r.activityNoTurn) : n(r.noturn); }
function mSucc(r, vm){ return vm==="activity" ? n(r.activitySucc) : n(r.succ); }
function mFailPct(r, vm){ return vm==="activity" ? n(r.activityFail) : n(r.fail); }
function mUnresPct(r, vm){ return vm==="activity" ? n(r.activityUnres) : n(r.unres); }
function hasAnyRunSignal(r){
  return n(r.runs)>0 || n(r.activityRuns)>0 || n(r.total)>0 || n(r.activityTotal)>0;
}

function filtered(){
  var q=(document.getElementById("q").value||"").toLowerCase();
  var fs=document.getElementById("fs").value;
  var ft=document.getElementById("ft").value;
  var fm=document.getElementById("fm").value;
  var env=document.getElementById("env").value;
  var vm=mode();
  var out=[], i, r;
  for(i=0;i<D.length;i++){
    r=D[i];
    if(q){
      var nm=String(r.name||"").toLowerCase(), id=String(r.id||"").toLowerCase();
      if(nm.indexOf(q)<0 && id.indexOf(q)<0){ continue; }
    }
    if(fs && String(r.status)!==fs){ continue; }
    if(ft && String(r.type)!==ft){ continue; }
    if(fm==="1" && !hasAnyRunSignal(r)){ continue; }
    if(env && String(r.env)!==env){ continue; }
    out.push(r);
  }
  return out;
}

function kpiRows(){
  var env=document.getElementById("env").value;
  var out=[], i, r;
  if(!env){ return D.slice(0); }
  for(i=0;i<D.length;i++){
    r=D[i];
    if(String(r.env)===env){ out.push(r); }
  }
  return out;
}

function renderKpis(rows){
  var vm=mode();
  var env=document.getElementById("env").value;
  var agents=rows.length, withRuns=0, runs=0, low=0, monitor=0, healthy=0, lowVol=0, notScored=0, noTel=0, ghcp=0, standard=0, i, s;
  var invTotal=0, invStd=0, invGhcp=0;
  for(i=0;i<rows.length;i++){
    if(hasAnyRunSignal(rows[i])){ withRuns++; }
    runs += mRuns(rows[i], vm); s=String(rows[i].status||"");
    if(String(rows[i].type||"")==="GHCP"){ ghcp++; } else { standard++; }
    invTotal = Math.max(invTotal, n(rows[i].inventoryTotal));
    invStd = Math.max(invStd, n(rows[i].inventoryStandard));
    invGhcp = Math.max(invGhcp, n(rows[i].inventoryGhcp));
    if(s==="LowPerforming"){low++;} else if(s==="Monitor"){monitor++;} else if(s==="Healthy"){healthy++;} else if(s==="LowVolume"){lowVol++;} else if(s==="NotScored"){notScored++;} else if(s==="NoTelemetry"){noTel++;}
  }
  if(!env){
    if(invTotal>0){ agents=invTotal; }
    if(invStd>0 || invGhcp>0){ standard=invStd; ghcp=invGhcp; }
  }
  document.getElementById("kpis").innerHTML =
    '<div class="kpi"><div class="kl">Total agents</div><div class="kv">'+agents+'</div></div>'+
    '<div class="kpi"><div class="kl">Agents with runs</div><div class="kv">'+withRuns+'</div></div>'+
    '<div class="kpi"><div class="kl">No telemetry</div><div class="kv">'+noTel+'</div></div>'+
    '<div class="kpi"><div class="kl">Low performing</div><div class="kv k-red">'+low+'</div></div>'+
    '<div class="kpi"><div class="kl">Monitor</div><div class="kv k-amber">'+monitor+'</div></div>'+
    '<div class="kpi"><div class="kl">Healthy</div><div class="kv k-green">'+healthy+'</div></div>'+
    '<div class="kpi"><div class="kl">GHCP agents</div><div class="kv">'+ghcp+'</div></div>'+
    '<div class="kpi"><div class="kl">Standard agents</div><div class="kv">'+standard+'</div></div>';
}

function renderSummary(rows){
  var vm=mode();
  var completed=0, failed=0, partial=0, unresolved=0, total, i, r;
  for(i=0;i<rows.length;i++){ r=rows[i]; completed+=mCompleted(r, vm); failed+=mFailed(r, vm); partial+=mPartial(r, vm); unresolved+=mUnresolved(r, vm); }
  total=completed+failed+partial+unresolved;
  document.getElementById("sum").innerHTML = (vm==="activity" ? 'Scored activities: ' : 'Scored runs: ') + total+' | Completed: '+completed+' | Failed: '+failed+' | PartialFail: '+partial+' | Unresolved: '+unresolved;
  function w(v){ return total>0 ? ((v*100/total).toFixed(2)+'%') : '0%'; }
  document.getElementById("bar").innerHTML='<span style="width:'+w(completed)+';background:#1e8e5a"></span><span style="width:'+w(failed)+';background:#c0392b"></span><span style="width:'+w(partial)+';background:#c98a00"></span><span style="width:'+w(unresolved)+';background:#6b7b8f"></span>';
  document.getElementById("leg").innerHTML='<span class="lg"><i style="background:#1e8e5a"></i>Completed</span><span class="lg"><i style="background:#c0392b"></i>Failed</span><span class="lg"><i style="background:#c98a00"></i>PartialFail</span><span class="lg"><i style="background:#6b7b8f"></i>Unresolved</span>';
}

function renderGap(rows){
  var c={LowPerforming:0,Monitor:0,Healthy:0,LowVolume:0,NotScored:0,NoTelemetry:0}, i, s;
  for(i=0;i<rows.length;i++){ s=String(rows[i].status||""); if(typeof c[s]!=="undefined"){ c[s]++; } }
  document.getElementById("gap").innerHTML='LowPerforming: '+c.LowPerforming+' | Monitor: '+c.Monitor+' | Healthy: '+c.Healthy+' | LowVolume: '+c.LowVolume+' | NotScored: '+c.NotScored+' | NoTelemetry: '+c.NoTelemetry;
}

function renderErrors(rows){
  var m={}, i, r, k, arr=[], mx=0, html='';
  for(i=0;i<rows.length;i++){ r=rows[i]; if(r.errors){ for(k in r.errors){ if(r.errors.hasOwnProperty(k)){ m[k]=(m[k]||0)+n(r.errors[k]); } } } }
  for(k in m){ if(m.hasOwnProperty(k)){ arr.push({k:k,v:m[k]}); if(m[k]>mx){mx=m[k];} } }
  arr.sort(function(a,b){ return b.v-a.v; });
  if(arr.length>10){ arr=arr.slice(0,10); }
  if(!arr.length){ document.getElementById("err").innerHTML="<div class='note'>No errors in filtered data.</div>"; return; }
  for(i=0;i<arr.length;i++){
    html += '<div class="er"><div class="en"><span class="errtag">'+arr[i].k+'</span></div><div class="eb"><b style="width:'+(mx>0?(arr[i].v*100/mx):0)+'%"></b></div><div class="ec">'+arr[i].v+'</div></div>';
  }
  document.getElementById("err").innerHTML = html;
}

function renderEnv(rows){
  var vm=mode();
  var map={}, i, r, e, keys=[], k, o, html='';
  var envSel=document.getElementById("env");
  if(envSel && envSel.options){
    for(i=0;i<envSel.options.length;i++){
      e=String(envSel.options[i].value||'');
      if(!e){ continue; }
      if(!map[e]){ map[e]={agents:0,withRuns:0,scoredRuns:0,low:0,envType:'-',hasData:false}; }
    }
  }
  for(i=0;i<rows.length;i++){
    r=rows[i]; e=String(r.env||'');
    if(!map[e]){ map[e]={agents:0,withRuns:0,scoredRuns:0,low:0,envType:'-',hasData:false}; }
    o=map[e];     o.agents++; if(hasAnyRunSignal(r)){ o.withRuns++; } o.scoredRuns += mRuns(r, vm); if(r.status==="LowPerforming"){ o.low++; }
    if((!o.envType || o.envType==='-') && String(r.envType||'')){ o.envType=String(r.envType); }
    if(String(r.source||"")!=="-"){ o.hasData=true; }
  }
  for(k in map){ if(map.hasOwnProperty(k)){ keys.push(k);} }
  keys.sort();
  for(i=0;i<keys.length;i++){
    k=keys[i]; o=map[k];
    html += '<tr><td>'+k+'</td><td>'+(o.envType||'-')+'</td><td class="n">'+o.agents+'</td><td class="n">'+o.withRuns+'</td><td class="n">'+o.scoredRuns+'</td><td class="n">'+o.low+'</td><td>'+(o.hasData?'OK':'NoTelemetry')+'</td></tr>';
  }
  document.getElementById("envt").innerHTML=html;
}

function renderTable(rows){
  var vm=mode();
  var i, hd=document.getElementById("hd"), out, html='';
  function fileHref(p){
    if(!p){ return ""; }
    if(String(p).indexOf("file:///")===0 || String(p).indexOf("http://")===0 || String(p).indexOf("https://")===0){ return String(p); }
    return "file:///" + String(p).replace(/\\/g,"/").replace(/ /g,"%20");
  }
  function link(href,label){
    if(!href){ return ""; }
    return '<a href="'+href+'">'+label+'</a>';
  }
  var hs=hd.getElementsByTagName('th');
  for(i=0;i<hs.length;i++){ hs[i].onclick=function(){ var k=this.getAttribute("data-k"); if(sortKey===k){ sortDir*=-1; } else { sortKey=k; sortDir=-1; } draw(); }; }
  out=rows.slice(0);
  out.sort(function(a,b){
    var ak=a[sortKey], bk=b[sortKey];
    if(sortKey==="status"){ return (statusRank(ak)-statusRank(bk))*sortDir; }
    if(typeof ak==="number" || typeof bk==="number"){ return (n(ak)-n(bk))*sortDir; }
    return String(ak||"").localeCompare(String(bk||""))*sortDir;
  });
  for(i=0;i<out.length;i++){
    var r=out[i];
    var l1=link(fileHref(r.transcriptCsv),"Activity log CSV");
    var l2=link(fileHref(r.transcriptJson),"Activity log JSON");
    var evParts=[], j=0, ev="";
    var evAll=[l1,l2];
    for(j=0;j<evAll.length;j++){ if(evAll[j]){ evParts.push(evAll[j]); } }
    ev = evParts.join(" | ");
    html += '<tr><td><div class="nm">'+(r.name||'')+'</div><div class="id">'+(r.id||'')+'</div></td>'+
      '<td>'+(r.env||'')+'</td><td>'+(r.type||'')+'</td><td>'+(r.source||'')+'</td>'+
      '<td><span class="pill '+(r.status||'')+'">'+(r.status||'')+'</span></td>'+
      '<td class="n">'+n(r.total)+' / '+n(r.activityTotal)+'</td><td class="n">'+mRuns(r, vm)+'</td><td class="n">'+mCompleted(r, vm)+'</td><td class="n">'+mFailed(r, vm)+'</td><td class="n">'+mPartial(r, vm)+'</td><td class="n">'+mUnresolved(r, vm)+'</td><td class="n">'+mNoTurn(r, vm)+'</td>'+
      '<td class="n">'+pct(mSucc(r, vm))+'</td><td class="n">'+pct(mFailPct(r, vm))+'</td><td class="n">'+pct(mUnresPct(r, vm))+'</td><td class="n">'+pct(r.avgCycle)+'</td><td class="n">'+pct(r.maxCycle)+'</td><td class="n">'+pct(r.userSec)+'</td><td class="n">'+pct(r.lowPerfScore)+'</td>'+
      '<td>'+((r.topError&&String(r.topError).trim())?('<span class="toperr-cell">'+r.topError+'</span>'):'')+'</td><td>'+(r.reason||'')+'</td><td>'+((n(r.failed)>0&&r.lastStep&&String(r.lastStep).trim())?('<span class="failed-step">'+r.lastStep+'</span>'):(r.lastStep||''))+'</td><td>'+(r.topicsUsed||'')+'</td><td>'+(r.toolsUsed||'')+'</td><td>'+(r.connectorsUsed||'')+'</td><td>'+(r.knowledgeSourcesUsed||'')+'</td><td>'+(ev||'')+'</td></tr>';
  }
  document.getElementById("tb").innerHTML=html;
}

function populateEnv(){
  var map={}, i, envs=[], e, sel=document.getElementById("env"), html='<option value="">All</option>';
  if(sel && sel.options){
    for(i=0;i<sel.options.length;i++){
      e=String(sel.options[i].value||"");
      if(e){ map[e]=1; }
    }
  }
  for(i=0;i<D.length;i++){ e=String(D[i].env||""); if(e){ map[e]=1; } }
  for(e in map){ if(map.hasOwnProperty(e)){ envs.push(e); } }
  envs.sort();
  for(i=0;i<envs.length;i++){ html += '<option value="'+envs[i]+'">'+envs[i]+'</option>'; }
  sel.innerHTML=html;
}

function draw(){
  var rows=filtered();
  renderKpis(kpiRows()); renderSummary(rows); renderGap(rows); renderErrors(rows); renderEnv(rows); renderTable(rows);
}

function wire(){ var ids=["q","vm","fs","ft","fm","env"], i, el; for(i=0;i<ids.length;i++){ el=document.getElementById(ids[i]); if(el){ el.onchange=draw; el.onkeyup=draw; } } }

populateEnv(); wire(); draw();
</script></body></html>
'@

$html = $html.Replace('__DATA__', $dataJson).
    Replace('__WINDOW_FROM__', [string]$windowFrom).
    Replace('__WINDOW_TO__', [string]$windowTo).
    Replace('__GENERATED__', $generated).
    Replace('__CSV_HREF__', $csvHref).
    Replace('__JSON_HREF__', $jsonHref).
    Replace('__SESSION_CSV_HREF__', $sessionCsvHref).
    Replace('__SESSION_JSON_HREF__', $sessionJsonHref).
    Replace('__ACTIVITY_CSV_HREF__', $activityCsvHref).
    Replace('__ACTIVITY_JSON_HREF__', $activityJsonHref).
    Replace('__DEBUG_HREF__', $debugHref).
    Replace('__EVIDENCE_HREF__', $evidenceHref).
    Replace('__ARTIFACTS_HREF__', $artifactsHref).
    Replace('__ENV_OPTIONS_HTML__', $envOptionsHtml).
    Replace('__KPI_HTML__', $kpisHtml).
    Replace('__SUMMARY_TEXT__', $summaryText).
    Replace('__BAR_HTML__', $barHtml).
    Replace('__LEGEND_HTML__', $legendHtml).
    Replace('__GAP_TEXT__', $gapText).
    Replace('__ERRORS_HTML__', $errorsHtml).
    Replace('__AGENT_ROWS_HTML__', $agentRowsHtml).
    Replace('<tbody id="envt"></tbody>', '<tbody id="envt">' + $envRowsHtml + '</tbody>')

$html | Set-Content -LiteralPath $OutputHtmlPath -Encoding UTF8
Write-Host "Dashboard written: $OutputHtmlPath"
Write-Host "Low-perf evidence CSV: $evidenceCsv"

if ($AutoOpen) {
    Start-Process $OutputHtmlPath | Out-Null
}
