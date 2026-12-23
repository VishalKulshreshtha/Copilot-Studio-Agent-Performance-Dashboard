param(
    [ValidateSet('7d', '30d', '90d', 'custom')]
    [string]$Range = '30d',
    [Nullable[datetime]]$StartDate,
    [Nullable[datetime]]$EndDate,
    [string]$OutputPrefix = 'powerplatform-agent-report',
    [switch]$IncludeAllAgents = $false,
    [switch]$IncludeMonitorAnalytics = $false,
    [switch]$IncludeComponents = $false,
    [string[]]$EnvironmentIds,
    [switch]$UseAzCli = $true,
    [switch]$AutoInstallPrerequisites = $true,
    [switch]$SkipAzLoginConfirmation = $true,
    [switch]$AutoOpen = $true
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$reportScript = Join-Path $root 'Get-PowerPlatformAgentReport.ps1'
$dashboardScript = Join-Path $root 'Show-PowerPlatformAgentDashboard.ps1'

if (-not (Test-Path -LiteralPath $reportScript)) { throw "Missing script: $reportScript" }
if (-not (Test-Path -LiteralPath $dashboardScript)) { throw "Missing script: $dashboardScript" }

$prefix = [string]$OutputPrefix
if ([string]::IsNullOrWhiteSpace($prefix)) { $prefix = 'powerplatform-agent-report' }
$prefix = [regex]::Replace($prefix, '[^\w\.-]', '-')

$jsonPath = Join-Path $root ($prefix + '.json')
$csvPath = Join-Path $root ($prefix + '.csv')
$debugPath = Join-Path $root ($prefix + '.debug.json')
$htmlPath = Join-Path $root ($prefix + '-dashboard.html')

$reportArgs = @{
    Range                   = $Range
    CsvPath                 = $csvPath
    JsonPath                = $jsonPath
    UseAzCli                = [bool]$UseAzCli
    AutoInstallPrerequisites = [bool]$AutoInstallPrerequisites
    SkipAzLoginConfirmation = [bool]$SkipAzLoginConfirmation
    IncludeComponents       = [bool]$IncludeComponents
}

if ($null -ne $StartDate) { $reportArgs['StartDate'] = $StartDate }
if ($null -ne $EndDate) { $reportArgs['EndDate'] = $EndDate }
# Always collect all agents for full environment coverage and accurate inventory cards.
# The dashboard table still defaults to Standard type via its filter.
if ($IncludeAllAgents) { $reportArgs['ExcludeGhcpAgents'] = $false }
if ($IncludeMonitorAnalytics) { $reportArgs['IncludeMonitorAnalytics'] = $true }
if ($EnvironmentIds -and $EnvironmentIds.Count -gt 0) { $reportArgs['EnvironmentIds'] = $EnvironmentIds }

Write-Host "Running report collection..." -ForegroundColor Cyan
& $reportScript @reportArgs

Write-Host "Building HTML dashboard..." -ForegroundColor Cyan
& $dashboardScript -ReportJsonPath $jsonPath -DebugJsonPath $debugPath -OutputHtmlPath $htmlPath -AutoOpen:$AutoOpen

Write-Host ""
Write-Host "Done." -ForegroundColor Green
Write-Host "CSV : $csvPath"
Write-Host "JSON: $jsonPath"
Write-Host "HTML: $htmlPath"
