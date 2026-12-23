param(
    [ValidateSet('7d', '30d', '90d', 'custom')]
    [string]$Range = '30d',

    [Nullable[datetime]]$StartDate,
    [Nullable[datetime]]$EndDate,

    [string]$AccessToken,
    [switch]$UseAzCli,
    [string]$ExpectedAzUser,
    [string]$ExpectedAzTenantId,
    [string]$AzSubscriptionId,
    [string]$AzSubscriptionName,
    [switch]$AutoInstallPrerequisites = $true,
    [switch]$SkipAzLoginConfirmation,
    [string]$TenantId,
    [string]$ClientId,
    [string]$ClientSecret,

    [string]$ApiBaseUrl = 'https://api.bap.microsoft.com',
    [string]$EnvironmentsApiVersion = '2020-10-01',

    [string[]]$EnvironmentNames,
    [string[]]$EnvironmentIds,
    [switch]$ExcludeGhcpAgents = $false,

    [switch]$IncludeComponents = $false,
    [double]$SuccessRateThreshold = 0.80,
    [int]$FailureCountThreshold = 25,
    [int]$MinRunsForLowPerformance = 3,

    [ValidateRange(1, [int]::MaxValue)]
    [int]$Top = 1000,
    [string]$CsvPath = ".\powerplatform-agent-report.csv",
    [string]$JsonPath = ".\powerplatform-agent-report.json",

    [string[]]$AgentListPathCandidates = @(
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/agents?api-version=2024-10-01-preview',
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/copilots?api-version=2023-06-01-preview',
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/bots?api-version=2022-03-01-preview'
    ),

    [string[]]$AgentMetricsPathCandidates = @(
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/agents/{agentId}/analytics?from={from}&to={to}&granularity=day&api-version=2024-10-01-preview',
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/copilots/{agentId}/analytics?from={from}&to={to}&granularity=day&api-version=2023-06-01-preview',
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/bots/{agentId}/analytics?from={from}&to={to}&granularity=day&api-version=2022-03-01-preview'
    ),

    [string[]]$TopicsPathCandidates = @(
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/agents/{agentId}/topics?api-version=2024-10-01-preview',
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/copilots/{agentId}/topics?api-version=2023-06-01-preview'
    ),

    [string[]]$ToolsPathCandidates = @(
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/agents/{agentId}/tools?api-version=2024-10-01-preview',
        '/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{envId}/copilots/{agentId}/tools?api-version=2023-06-01-preview'
    ),

    [switch]$IncludePvaSessionTelemetry = $false,
    [switch]$IncludeMonitorAnalytics = $false,
    [string]$PvaAudience = '96ff4394-9197-43aa-b393-6a41652e21f8',
    [string[]]$PvaRoutingHeaderNames = @(
        'x-ms-environment-id',
        'x-ms-client-environment-id',
        'x-ms-pva-environment-id',
        'x-ms-routing-environmentid'
    ),
    [string[]]$PvaRoutingHeaderValues = @(),

    [double]$SuccessRateLowThresholdPercent = 50.0,
    [double]$FailureRateHighThresholdPercent = 30.0,
    [double]$SuccessRateHealthyThresholdPercent = 70.0,
    [double]$FailureRateHealthyThresholdPercent = 15.0,
    [double]$AbandonRateHighThresholdPercent = 20.0,
    [double]$ResolutionRateLowThresholdPercent = 70.0,
    [double]$P95SessionSecondsHighThreshold = 120.0,
    [double]$LowPerfWeightSuccessGap = 45.0,
    [double]$LowPerfWeightAbandonRate = 25.0,
    [double]$LowPerfWeightP95Latency = 20.0,
    [double]$LowPerfWeightResolutionGap = 10.0
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Resolve-DateWindow {
    param(
        [string]$Range,
        [Nullable[datetime]]$StartDate,
        [Nullable[datetime]]$EndDate
    )

    $to = Get-Date
    $from = switch ($Range) {
        '7d' { $to.AddDays(-7) }
        '30d' { $to.AddDays(-30) }
        '90d' { $to.AddDays(-90) }
        'custom' {
            if (-not $StartDate.HasValue -or -not $EndDate.HasValue) {
                throw "For -Range custom, pass both -StartDate and -EndDate."
            }
            if ($StartDate.Value -gt $EndDate.Value) {
                throw "-StartDate must be <= -EndDate."
            }
            $StartDate.Value
        }
        default { throw "Unsupported Range value: $Range" }
    }

    if ($Range -eq 'custom') {
        $to = $EndDate.Value
    }

    [pscustomobject]@{
        From = $from.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
        To = $to.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    }
}

function Get-AccessTokenInternal {
    param(
        [string]$AccessToken,
        [switch]$UseAzCli,
        [string]$TenantId,
        [string]$ClientId,
        [string]$ClientSecret
    )

    if ($AccessToken) {
        return $AccessToken
    }

    if ($UseAzCli) {
        $az = Get-Command az -ErrorAction SilentlyContinue
        if (-not $az) {
            throw "Azure CLI not found. Install Azure CLI or pass -AccessToken."
        }
        $token = az account get-access-token --resource $ApiBaseUrl --query accessToken -o tsv
        if (-not $token) {
            throw "Could not acquire token from Azure CLI. Run 'az login' and retry."
        }
        return $token.Trim()
    }

    if ($TenantId -and $ClientId -and $ClientSecret) {
        $body = @{
            grant_type    = "client_credentials"
            client_id     = $ClientId
            client_secret = $ClientSecret
            scope         = "$ApiBaseUrl/.default"
        }
        $tokenResponse = Invoke-RestMethod -Method Post `
            -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
            -ContentType "application/x-www-form-urlencoded" `
            -Body $body
        if (-not $tokenResponse.access_token) {
            throw "Could not acquire token with client credentials."
        }
        return $tokenResponse.access_token
    }

    throw "Provide one auth mode: -AccessToken OR -UseAzCli OR (-TenantId -ClientId -ClientSecret)."
}

function Ensure-AzCli {
    param([switch]$AutoInstallPrerequisites)

    $az = Get-Command az -ErrorAction SilentlyContinue
    if ($az) { return }

    if (-not $AutoInstallPrerequisites) {
        throw "Azure CLI not found. Install Azure CLI or re-run with -AutoInstallPrerequisites."
    }

    $winget = Get-Command winget -ErrorAction SilentlyContinue
    if (-not $winget) {
        throw "Azure CLI not found and winget is unavailable. Install Azure CLI manually: https://aka.ms/installazurecliwindows"
    }

    Write-Host "Azure CLI not found. Installing Microsoft.AzureCLI via winget..." -ForegroundColor Yellow
    & winget install --id Microsoft.AzureCLI --silent --accept-package-agreements --accept-source-agreements | Out-Host

    $machinePath = [System.Environment]::GetEnvironmentVariable('Path', 'Machine')
    $userPath = [System.Environment]::GetEnvironmentVariable('Path', 'User')
    if ($machinePath -or $userPath) {
        $env:Path = ($machinePath, $userPath -join ';')
    }

    $az = Get-Command az -ErrorAction SilentlyContinue
    if (-not $az) {
        throw "Azure CLI installation was attempted, but 'az' is still not available in PATH. Restart terminal and retry."
    }
}

function Confirm-AzContext {
    param(
        [string]$ExpectedAzUser,
        [string]$ExpectedAzTenantId,
        [string]$AzSubscriptionId,
        [string]$AzSubscriptionName,
        [switch]$AutoInstallPrerequisites,
        [switch]$SkipAzLoginConfirmation
    )

    Ensure-AzCli -AutoInstallPrerequisites:$AutoInstallPrerequisites

    if ($AzSubscriptionId -and $AzSubscriptionName) {
        throw "Pass only one of -AzSubscriptionId or -AzSubscriptionName."
    }

    if ($AzSubscriptionId) {
        az account set --subscription $AzSubscriptionId | Out-Null
    }
    elseif ($AzSubscriptionName) {
        az account set --subscription $AzSubscriptionName | Out-Null
    }

    $acctJson = az account show --output json 2>$null
    if (-not $acctJson) {
        $subsJson = az account list --all --output json 2>$null
        $subs = @()
        if ($subsJson) {
            $subs = @($subsJson | ConvertFrom-Json)
        }

        if ($subs.Count -eq 1) {
            $single = $subs[0]
            Write-Warning "No active subscription selected. Auto-selecting: $($single.name) ($($single.id))"
            az account set --subscription $single.id | Out-Null
            $acctJson = az account show --output json 2>$null
        }
        elseif ($subs.Count -gt 1) {
            $choices = ($subs | ForEach-Object { "$($_.name) [$($_.id)]" }) -join "; "
            throw "No active subscription selected. Multiple subscriptions found. Run 'az account set --subscription <id-or-name>' or pass -AzSubscriptionId/-AzSubscriptionName. Available: $choices"
        }
        else {
            throw "Azure CLI has no accessible subscriptions for this login. Run 'az login --allow-no-subscriptions' (or sign in with an account that has subscriptions)."
        }
    }

    if (-not $acctJson) {
        throw "Azure CLI is not logged in or has no active subscription context. Run: az login, then az account set --subscription <id-or-name>"
    }
    $acct = $acctJson | ConvertFrom-Json

    $activeUser = [string]$acct.user.name
    $activeTenant = [string]$acct.tenantId
    $activeSub = [string]$acct.name

    Write-Host "Auth user    : $activeUser"
    Write-Host "Auth tenant  : $activeTenant"
    Write-Host "Subscription : $activeSub"

    if ($ExpectedAzUser -and ($activeUser -ine $ExpectedAzUser)) {
        throw "Azure CLI is logged in as '$activeUser', but expected '$ExpectedAzUser'. Run: az login --username $ExpectedAzUser"
    }

    if ($ExpectedAzTenantId -and ($activeTenant -ine $ExpectedAzTenantId)) {
        throw "Azure CLI tenant is '$activeTenant', but expected '$ExpectedAzTenantId'. Run: az login --tenant $ExpectedAzTenantId"
    }

    if ((-not $ExpectedAzUser) -and (-not $ExpectedAzTenantId) -and (-not $SkipAzLoginConfirmation)) {
        $reply = Read-Host "Continue with this AZ login context? (y/N)"
        if ($reply -notmatch '^(?i:y|yes)$') {
            throw "Cancelled by user. Re-run with -ExpectedAzUser <UPN> to enforce the correct account."
        }
    }

    return $acct
}

function New-AuthHeader {
    param([string]$Token)
    @{
        Authorization = "Bearer $Token"
        Accept        = "application/json"
    }
}

function Invoke-PpApiGet {
    param(
        [string]$Uri,
        [hashtable]$Headers
    )

    $all = @()
    $next = $Uri
    while ($next) {
        $resp = Invoke-RestMethod -Method Get -Uri $next -Headers $Headers
        $hasValue = $resp.PSObject.Properties.Name -contains 'value'
        if ($hasValue -and $null -ne $resp.value) {
            $all += @($resp.value)

            $next = $null
            if ($resp.PSObject.Properties.Name -contains 'nextLink') {
                $next = $resp.nextLink
            }
            if (-not $next -and ($resp.PSObject.Properties.Name -contains '@odata.nextLink')) {
                $next = $resp.'@odata.nextLink'
            }
        }
        else {
            return $resp
        }
    }
    return $all
}

function Get-FirstProp {
    param(
        [object]$Obj,
        [string[]]$Names
    )

    if (-not $Obj) { return $null }
    $props = $Obj.PSObject.Properties
    if ($null -eq $props) { return $null }
    foreach ($n in $Names) {
        $m = @($props.Match($n))
        if ($m.Count -gt 0) {
            $v = $m[0].Value
            if ($null -ne $v -and $v -ne '') { return $v }
        }
    }
    return $null
}

function Expand-AgentItem {
    param(
        [object]$Item,
        [string]$EnvironmentId,
        [string]$EnvironmentName
    )

    $id = Get-FirstProp -Obj $Item -Names @('id', 'agentId', 'copilotId', 'botId', 'name')
    $displayName = Get-FirstProp -Obj $Item -Names @('displayName', 'name', 'title', 'botName')
    $type = Get-FirstProp -Obj $Item -Names @('agentType', 'type', 'kind')
    $status = Get-FirstProp -Obj $Item -Names @('state', 'status', 'lifecycleState')

    if (-not $id -and $Item.PSObject.Properties.Name -contains 'properties') {
        $id = Get-FirstProp -Obj $Item.properties -Names @('id', 'agentId', 'copilotId', 'botId')
    }
    if (-not $displayName -and $Item.PSObject.Properties.Name -contains 'properties') {
        $displayName = Get-FirstProp -Obj $Item.properties -Names @('displayName', 'name', 'title')
    }
    if (-not $type -and $Item.PSObject.Properties.Name -contains 'properties') {
        $type = Get-FirstProp -Obj $Item.properties -Names @('agentType', 'type', 'kind')
    }
    if (-not $status -and $Item.PSObject.Properties.Name -contains 'properties') {
        $status = Get-FirstProp -Obj $Item.properties -Names @('state', 'status', 'lifecycleState')
    }

    if ($id -is [string] -and $id.Contains('/')) {
        $id = $id.Split('/')[-1]
    }

    $resolvedName = [string]$displayName
    if ([string]::IsNullOrWhiteSpace($resolvedName)) { $resolvedName = [string]$id }
    if ([string]::IsNullOrWhiteSpace($resolvedName)) { $resolvedName = 'Unnamed agent' }

    [pscustomobject]@{
        EnvironmentId   = $EnvironmentId
        EnvironmentName = $EnvironmentName
        AgentId         = [string]$id
        AgentName       = $resolvedName
        AgentType       = [string]$type
        AgentState      = [string]$status
        Raw             = $Item
    }
}

function Normalize-MetricsRows {
    param([object]$MetricsResponse)

    if ($null -eq $MetricsResponse) { return @() }
    if ($MetricsResponse -is [System.Array]) { return $MetricsResponse }
    if ($MetricsResponse.PSObject.Properties.Name -contains 'value') { return @($MetricsResponse.value) }
    if ($MetricsResponse.PSObject.Properties.Name -contains 'items') { return @($MetricsResponse.items) }
    return @($MetricsResponse)
}

function Get-MetricSum {
    param(
        [object[]]$Rows,
        [string[]]$FieldCandidates
    )
    $sum = 0.0
    foreach ($r in $Rows) {
        $v = Get-FirstProp -Obj $r -Names $FieldCandidates
        if ($null -ne $v -and "$v" -match '^-?\d+(\.\d+)?$') {
            $sum += [double]$v
        }
    }
    return $sum
}

function Get-DeepFirstProp {
    param(
        [object]$Obj,
        [string[]]$Names
    )

    if ($null -eq $Obj) { return $null }

    if ($Obj -is [string] -or $Obj.GetType().IsPrimitive) {
        return $null
    }

    if ($Obj -is [System.Collections.IEnumerable] -and -not ($Obj -is [string])) {
        foreach ($item in $Obj) {
            $v = Get-DeepFirstProp -Obj $item -Names $Names
            if ($null -ne $v -and "$v" -ne '') { return $v }
        }
        return $null
    }

    if ($Obj -is [psobject]) {
        $direct = Get-FirstProp -Obj $Obj -Names $Names
        if ($null -ne $direct -and "$direct" -ne '') { return $direct }

        foreach ($p in $Obj.PSObject.Properties) {
            $v = $p.Value
            if ($null -eq $v) { continue }
            if ($v -is [string] -or $v.GetType().IsPrimitive) { continue }
            $nested = Get-DeepFirstProp -Obj $v -Names $Names
            if ($null -ne $nested -and "$nested" -ne '') { return $nested }
        }
    }

    return $null
}

function Try-ParseTranscriptContent {
    param([string]$Content)

    if ([string]::IsNullOrWhiteSpace($Content)) { return $null }
    $trim = $Content.TrimStart()
    if (-not ($trim.StartsWith('{') -or $trim.StartsWith('['))) { return $null }

    try {
        return ($Content | ConvertFrom-Json -Depth 50)
    }
    catch {
        Write-Verbose ("Transcript content JSON parse failed: {0}" -f $_.Exception.Message)
        return $null
    }
}

function Is-TrueLike {
    param([object]$Value)
    if ($null -eq $Value) { return $false }
    if ($Value -is [bool]) { return [bool]$Value }
    $t = ([string]$Value).Trim().ToLowerInvariant()
    return ($t -eq 'true' -or $t -eq '1' -or $t -eq 'yes')
}

function Get-SessionOutcomeKind {
    param(
        [string]$OutcomeText,
        [string]$ReasonText
    )
    if ($OutcomeText -match 'resolved|success|succeeded|completed|ok') { return 'Completed' }
    if ($OutcomeText -match 'abandon|escalat|fail|error|timeout|cancel|exception') { return 'Failed' }
    if ($OutcomeText -eq 'none') {
        if ($ReasonText -and $ReasonText -ne 'noerror') { return 'PartialFailed' }
        return 'NoOutcome'
    }
    if ($ReasonText -and $ReasonText -ne 'noerror') { return 'PartialFailed' }
    if ($OutcomeText -and $OutcomeText -ne 'unknown') { return 'WorkingNoOutcome' }
    return 'Unknown'
}

function Get-SessionOutcomeRank {
    param([string]$Kind)
    switch ($Kind) {
        'Completed' { return 5 }
        'Failed' { return 4 }
        'PartialFailed' { return 3 }
        'NoOutcome' { return 2 }
        'WorkingNoOutcome' { return 1 }
        default { return 0 }
    }
}

function Get-LowPerformanceReasons {
    param(
        [double]$FailureRatePercent,
        [double]$UnresolvedRatePercent,
        [double]$Runs,
        [double]$AvgCycleSeconds,
        [double]$MaxCycleSeconds,
        [double]$FailureRateThresholdPercent,
        [double]$UnresolvedRateThresholdPercent,
        [double]$AvgCycleSecondsThreshold,
        [double]$MaxCycleSecondsThreshold,
        [int]$MinRunsForLowPerformance,
        [double]$SuccessRatePercent,
        [double]$SuccessRateThresholdPercent
    )

    $reasons = @()
    if ($Runs -lt $MinRunsForLowPerformance) {
        $reasons += "insufficient-volume"
        return $reasons -join ';'
    }

    if ($SuccessRatePercent -lt $SuccessRateThresholdPercent) {
        $reasons += "low-success-rate"
    }
    if ($FailureRatePercent -ge $FailureRateThresholdPercent) {
        $reasons += "high-failure-rate"
    }
    if ($UnresolvedRatePercent -ge $UnresolvedRateThresholdPercent) {
        $reasons += "high-unresolved-rate"
    }
    if ($AvgCycleSeconds -gt 0 -and $AvgCycleSeconds -ge $AvgCycleSecondsThreshold) {
        $reasons += "high-avg-cycle-time"
    }
    if ($MaxCycleSeconds -gt 0 -and $MaxCycleSeconds -ge $MaxCycleSecondsThreshold) {
        $reasons += "high-max-cycle-time"
    }
    if ($reasons.Count -eq 0) {
        $reasons += "healthy"
    }
    return $reasons -join ';'
}

function Get-NormalizedBreach {
    param(
        [double]$Actual,
        [double]$Threshold,
        [ValidateSet('low', 'high')]
        [string]$Direction
    )
    if ($Threshold -le 0) { return 0.0 }
    if ($Direction -eq 'low') {
        return [math]::Min(1.0, [math]::Max(0.0, (($Threshold - $Actual) / $Threshold)))
    }
    return [math]::Min(1.0, [math]::Max(0.0, (($Actual - $Threshold) / $Threshold)))
}

function Get-SafeFileName {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return 'unknown' }
    return ([regex]::Replace($Text, '[^\w\.-]+', '_')).Trim('_')
}

function Is-GhcpAgent {
    param([object]$Agent)
    if ($null -eq $Agent) { return $false }
    $type = [string](Get-FirstProp -Obj $Agent -Names @('AgentType', 'type'))
    return ($type -eq 'CLIAgent')
}

function Get-ConfigHints {
    param([string]$ConfigurationText)
    $result = [ordered]@{
        Tools      = @()
        Connectors = @()
        Knowledge  = @()
    }
    if ([string]::IsNullOrWhiteSpace($ConfigurationText)) { return [pscustomobject]$result }

    $toolMatches = [regex]::Matches($ConfigurationText, '"(?:toolName|actionName|pluginName|skillName|tool|plugin)"\s*:\s*"(?<v>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    $connectorMatches = [regex]::Matches($ConfigurationText, '"(?:connectorName|connector|apiName|connectionName)"\s*:\s*"(?<v>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    $knowledgeMatches = [regex]::Matches($ConfigurationText, '"(?:knowledgeSourceName|knowledgeSource|knowledge|dataSource|indexName|sharepoint|onedrive|website|documentLibrary)"\s*:\s*"(?<v>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)

    $tools = New-Object System.Collections.Generic.HashSet[string]([StringComparer]::OrdinalIgnoreCase)
    $connectors = New-Object System.Collections.Generic.HashSet[string]([StringComparer]::OrdinalIgnoreCase)
    $knowledge = New-Object System.Collections.Generic.HashSet[string]([StringComparer]::OrdinalIgnoreCase)

    foreach ($m in $toolMatches) { $v = [string]$m.Groups['v'].Value; if ($v) { [void]$tools.Add($v) } }
    foreach ($m in $connectorMatches) { $v = [string]$m.Groups['v'].Value; if ($v) { [void]$connectors.Add($v) } }
    foreach ($m in $knowledgeMatches) { $v = [string]$m.Groups['v'].Value; if ($v) { [void]$knowledge.Add($v) } }

    $result.Tools = @($tools | Select-Object -First 12)
    $result.Connectors = @($connectors | Select-Object -First 12)
    $result.Knowledge = @($knowledge | Select-Object -First 12)
    return [pscustomobject]$result
}

function Try-ApiCandidates {
    param(
        [string]$BaseUrl,
        [string[]]$PathCandidates,
        [hashtable]$Headers,
        [hashtable]$Tokens
    )

    $attempts = New-Object System.Collections.Generic.List[object]
    foreach ($path in $PathCandidates) {
        $resolvedPath = $path
        foreach ($k in $Tokens.Keys) {
            $resolvedPath = $resolvedPath.Replace("{$k}", [string]$Tokens[$k])
        }
        $uri = "$BaseUrl$resolvedPath"
        try {
            $resp = Invoke-PpApiGet -Uri $uri -Headers $Headers
            $attempts.Add([pscustomobject]@{
                    Uri    = $uri
                    Status = "OK"
                    Error  = $null
                })
            return [pscustomobject]@{
                Success   = $true
                Uri       = $uri
                Data      = $resp
                ErrorText = $null
                Attempts  = $attempts.ToArray()
            }
        }
        catch {
            $err = $_.Exception.Message
            $statusCode = $null
            if ($_.Exception.Response -and $_.Exception.Response.StatusCode) {
                $statusCode = [int]$_.Exception.Response.StatusCode
            }
            $statusText = "ERR"
            if ($null -ne $statusCode) {
                $statusText = [string]$statusCode
            }
            $attempts.Add([pscustomobject]@{
                    Uri    = $uri
                    Status = $statusText
                    Error  = $err
                })
            Write-Verbose "Endpoint failed: $uri :: $err"
        }
    }

    return [pscustomobject]@{
        Success   = $false
        Uri       = $null
        Data      = $null
        ErrorText = ("No candidate endpoint succeeded. Attempts: " + (($attempts | ForEach-Object { "[{0}] {1}" -f $_.Status, $_.Uri }) -join " | "))
        Attempts  = $attempts.ToArray()
    }
}

function Get-ErrorText {
    param([object]$ErrorRecord)
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        return [string]$ErrorRecord.ErrorDetails.Message
    }
    return [string]$ErrorRecord.Exception.Message
}

function Invoke-DataverseProbe {
    param(
        [string]$EnvironmentId,
        [string]$ApiBaseUrl,
        [hashtable]$BapHeaders,
        [switch]$UseAzCli
    )

    $result = [ordered]@{
        EnvironmentId        = $EnvironmentId
        InstanceUrl          = $null
        WhoAmI               = $null
        BotsReadable         = $false
        InteractionsReadable = $false
        TranscriptsReadable  = $false
        MissingPrivileges    = @()
        Notes                = @()
    }

    try {
        $envUri = ('{0}/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{1}?api-version=2024-05-01' -f $ApiBaseUrl, $EnvironmentId)
        $envResp = Invoke-RestMethod -Method Get -Uri $envUri -Headers $BapHeaders
        $instanceUrl = [string](Get-DeepFirstProp -Obj $envResp -Names @('instanceUrl'))
        $result.InstanceUrl = $instanceUrl
        if (-not $instanceUrl) {
            $dbType = [string](Get-DeepFirstProp -Obj $envResp -Names @('databaseType'))
            if ([string]::IsNullOrWhiteSpace($dbType)) {
                $result.Notes += "No Dataverse instanceUrl found for environment."
            }
            else {
                $result.Notes += "No Dataverse instanceUrl found for environment (databaseType=$dbType)."
            }
            return [pscustomobject]$result
        }
    }
    catch {
        $result.Notes += ("Failed to fetch environment detail: " + (Get-ErrorText -ErrorRecord $_))
        return [pscustomobject]$result
    }

    if (-not $UseAzCli) {
        $result.Notes += "Dataverse probe requires -UseAzCli for token acquisition."
        return [pscustomobject]$result
    }

    $resource = ([string]$result.InstanceUrl).TrimEnd('/')
    $dvToken = az account get-access-token --resource $resource --query accessToken -o tsv
    if (-not $dvToken) {
        $result.Notes += "Could not acquire Dataverse token from Azure CLI."
        return [pscustomobject]$result
    }

    $dvHeaders = @{
        Authorization   = "Bearer $dvToken"
        Accept          = "application/json"
        'OData-Version' = '4.0'
        'OData-MaxVersion' = '4.0'
    }

    try {
        $who = Invoke-RestMethod -Method Get -Uri ($resource + "/api/data/v9.2/WhoAmI") -Headers $dvHeaders
        $result.WhoAmI = $who
    }
    catch {
        $result.Notes += ("WhoAmI failed: " + (Get-ErrorText -ErrorRecord $_))
    }

    foreach ($probe in @(
            @{ Name = "bots"; Target = "BotsReadable" },
            @{ Name = "msdyn_copilotinteractionses"; Target = "InteractionsReadable" },
            @{ Name = "conversationtranscripts"; Target = "TranscriptsReadable" }
        )) {
        $probeName = [string]$probe['Name']
        $probeTarget = [string]$probe['Target']
        $u = "{0}/api/data/v9.2/{1}?`$top=1" -f $resource, $probeName
        try {
            [void](Invoke-RestMethod -Method Get -Uri $u -Headers $dvHeaders)
            $result[$probeTarget] = $true
        }
        catch {
            $msg = Get-ErrorText -ErrorRecord $_
            $result.Notes += ("{0} read failed: {1}" -f $probeName, $msg)
            $m = [regex]::Match($msg, "missing (?<priv>[A-Za-z0-9_]+) privilege")
            if ($m.Success) {
                $result.MissingPrivileges += $m.Groups['priv'].Value
            }
        }
    }

    $result.MissingPrivileges = @($result.MissingPrivileges | Select-Object -Unique)
    return [pscustomobject]$result
}

function Get-DataverseEnvInstanceUrl {
    param(
        [string]$EnvironmentId,
        [string]$ApiBaseUrl,
        [hashtable]$BapHeaders
    )
    $envUri = ('{0}/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{1}?api-version=2024-05-01' -f $ApiBaseUrl, $EnvironmentId)
    $envResp = Invoke-RestMethod -Method Get -Uri $envUri -Headers $BapHeaders
    return [string](Get-DeepFirstProp -Obj $envResp -Names @('instanceUrl'))
}

function Get-DataverseAuthHeaders {
    param(
        [string]$InstanceUrl,
        [switch]$UseAzCli
    )
    if (-not $UseAzCli) {
        throw "Dataverse fallback currently requires -UseAzCli."
    }
    $resource = ([string]$InstanceUrl).TrimEnd('/')
    $dvToken = az account get-access-token --resource $resource --query accessToken -o tsv
    if (-not $dvToken) {
        throw "Could not acquire Dataverse token from Azure CLI for $resource"
    }
    return @{
        Authorization      = "Bearer $dvToken"
        Accept             = "application/json"
        'OData-Version'    = '4.0'
        'OData-MaxVersion' = '4.0'
    }
}

function Get-DataverseAgents {
    param(
        [string]$EnvironmentId,
        [string]$EnvironmentName,
        [string]$ApiBaseUrl,
        [hashtable]$BapHeaders,
        [switch]$UseAzCli
    )

    $instanceUrl = Get-DataverseEnvInstanceUrl -EnvironmentId $EnvironmentId -ApiBaseUrl $ApiBaseUrl -BapHeaders $BapHeaders
    if (-not $instanceUrl) {
        return [pscustomobject]@{
            Success     = $false
            InstanceUrl = $null
            Agents      = @()
            ErrorText   = "No Dataverse instanceUrl found."
        }
    }

    $headers = Get-DataverseAuthHeaders -InstanceUrl $instanceUrl -UseAzCli:$UseAzCli
    $org = $instanceUrl.TrimEnd('/')
    $u = "$org/api/data/v9.2/bots?`$select=botid,name,statecode,statuscode,createdon,modifiedon,schemaname,synchronizationstatus,configuration&`$top=1100"
    $rows = @()
    $next = $u
    while ($next) {
        $resp = Invoke-RestMethod -Method Get -Uri $next -Headers $headers
        $rows += @($resp.value)
        $next = $null
        if ($resp.PSObject.Properties.Name -contains '@odata.nextLink') { $next = $resp.'@odata.nextLink' }
        elseif ($resp.PSObject.Properties.Name -contains 'nextLink') { $next = $resp.nextLink }
    }

    $agents = foreach ($r in $rows) {
        $cfg = [string]$r.configuration
        $agentType = if ($cfg -match 'CLICopilotRecognizer') { 'CLIAgent' } else { 'StandardHarness' }
        [pscustomobject]@{
            EnvironmentId   = $EnvironmentId
            EnvironmentName = $EnvironmentName
            AgentId         = [string]$r.botid
            AgentName       = [string]$r.name
            AgentType       = $agentType
            AgentState      = "statecode=$($r.statecode);statuscode=$($r.statuscode)"
            Raw             = $r
        }
    }

    return [pscustomobject]@{
        Success     = $true
        InstanceUrl = $instanceUrl
        Agents      = @($agents)
        ErrorText   = $null
    }
}

function Get-DataverseInteractionMetrics {
    param(
        [string]$InstanceUrl,
        [string]$FromUtc,
        [string]$ToUtc,
        [switch]$UseAzCli
    )

    $headers = Get-DataverseAuthHeaders -InstanceUrl $InstanceUrl -UseAzCli:$UseAzCli
    $org = $InstanceUrl.TrimEnd('/')
    $selectCandidates = @(
        "conversationtranscriptid,_bot_conversationtranscriptid_value,conversationstarttime,conversationendtime,modifiedon,errorcode,content",
        "_bot_conversationtranscriptid_value,conversationstarttime,conversationendtime,modifiedon,errorcode,content",
        "_bot_conversationtranscriptid_value,conversationstarttime,modifiedon,errorcode,content",
        "_bot_conversationtranscriptid_value,conversationstarttime,errorcode,content",
        "conversationtranscriptid,_bot_conversationtranscriptid_value,conversationstarttime,conversationendtime,modifiedon,content",
        "_bot_conversationtranscriptid_value,conversationstarttime,conversationendtime,modifiedon,content",
        "_bot_conversationtranscriptid_value,conversationstarttime,modifiedon,content",
        "_bot_conversationtranscriptid_value,conversationstarttime,content"
    )
    $fromDt = [datetime]::Parse($FromUtc).ToUniversalTime()
    $toDt = [datetime]::Parse($ToUtc).ToUniversalTime()

    $all = @()
    $loaded = $false
    $fromIso = $fromDt.ToString("yyyy-MM-ddTHH:mm:ssZ")
    $toIso = $toDt.ToString("yyyy-MM-ddTHH:mm:ssZ")
    $windowFilter = [uri]::EscapeDataString("conversationstarttime ge $fromIso and conversationstarttime le $toIso")

    foreach ($select in $selectCandidates) {
        try {
            $u = "{0}/api/data/v9.2/conversationtranscripts?`$select={1}&`$filter={2}&`$top=1100" -f $org, $select, $windowFilter
            $next = $u
            $all = @()
            while ($next) {
                $resp = Invoke-RestMethod -Method Get -Uri $next -Headers $headers
                $all += @($resp.value)
                $next = $null
                if ($resp.PSObject.Properties.Name -contains '@odata.nextLink') {
                    $next = $resp.'@odata.nextLink'
                }
            }
            $loaded = $true
            break
        }
        catch {
            Write-Verbose ("Transcript query failed for select '{0}': {1}" -f $select, $_.Exception.Message)
        }
    }
    if (-not $loaded) {
        throw "Could not read conversationtranscripts with known select candidates."
    }

    $map = @{}
    foreach ($row in $all) {
        $content = [string]$row.content
        $parsed = Try-ParseTranscriptContent -Content $content

        $startText = [string](Get-DeepFirstProp -Obj $parsed -Names @('startTimeUtc', 'sessionStartTimeUtc', 'conversationStartTime'))
        if (-not $startText) {
            $mStart = [regex]::Match($content, '"startTimeUtc"\s*:\s*"(?<s>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($mStart.Success) { $startText = $mStart.Groups['s'].Value }
        }
        if (-not $startText -and $row.PSObject.Properties.Name -contains 'conversationstarttime' -and $row.conversationstarttime) {
            $startText = [string]$row.conversationstarttime
        }
        if (-not $startText) { continue }

        $start = $null
        try {
            $start = [datetime]::Parse([string]$startText).ToUniversalTime()
        }
        catch {
            continue
        }
        if ($start -lt $fromDt -or $start -gt $toDt) { continue }

        $isDesignMode = Is-TrueLike (Get-DeepFirstProp -Obj $parsed -Names @('isDesignMode'))
        if (-not $isDesignMode) {
            $dm = [regex]::Match($content, '"isDesignMode"\s*:\s*(?<d>true|false)', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($dm.Success) {
                $isDesignMode = ($dm.Groups['d'].Value.ToLowerInvariant() -eq 'true')
            }
        }

        $botId = [string]$row._bot_conversationtranscriptid_value
        if ([string]::IsNullOrWhiteSpace($botId)) { continue }
        $key = $botId.Trim().ToLowerInvariant()
        if (-not $map.ContainsKey($key)) {
            $map[$key] = [ordered]@{
                TotalRuns             = 0
                RawActivityTotalRuns  = 0
                ActivityTotalRuns     = 0
                CompletedRuns         = 0
                FailedRuns            = 0
                PartialFailedRuns     = 0
                WorkingNoOutcomeRuns  = 0
                NoOutcomeRuns         = 0
                ErrorTaggedRuns       = 0
                OtherRuns             = 0
                InferredSuccessRuns   = 0
                InferredFailedRuns    = 0
                UnknownOutcomeRuns    = 0
                MissingSessionInfoRuns = 0
                MissingSessionOutcomeRuns = 0
                ActivityCompletedRuns = 0
                RawActivityCompletedRuns = 0
                ActivityFailedRuns    = 0
                RawActivityFailedRuns = 0
                ActivityPartialFailedRuns = 0
                RawActivityPartialFailedRuns = 0
                ActivityUnresolvedRuns = 0
                RawActivityUnresolvedRuns = 0
                TopErrorCode          = $null
                TopErrorCodeCount     = 0
                TopErrorCodes         = ''
                ErrorCodeCounts       = @{}
                AvgCycleSeconds       = 0.0
                P95CycleSeconds       = 0.0
                MaxCycleSeconds       = 0.0
                LastConversationStartUtc = $null
                LastConversationEndUtc   = $null
                LastObservedStep      = $null
                LastObservedOutcome   = $null
                LastObservedReason    = $null
                TopFailedToolName     = ''
                TopFailedStepName     = ''
                ToolHints             = ''
                TopicHints            = ''
                ConnectorHints        = ''
                FailedEvidenceSamples = @()
                _CycleTotalSeconds    = 0.0
                _CycleSamples         = 0
                _ErrorCodeCounts      = @{}
                _RawErrorCodeCounts   = @{}
                _RawConnectorCounts   = @{}
                _CycleSecondsSamples  = New-Object System.Collections.Generic.List[double]
                _ToolCounts           = @{}
                _TopicCounts          = @{}
                _ConnectorCounts      = @{}
                _FailedEvidence       = New-Object System.Collections.Generic.List[object]
                _ActivityEvidence     = New-Object System.Collections.Generic.List[object]
                _Sessions             = @{}
            }
        }

        $entry = $map[$key]

        $conversationInfo = $null
        if ($parsed -and ($parsed.PSObject.Properties.Name -contains 'activities')) {
            foreach ($act in @($parsed.activities)) {
                if ($null -eq $act) { continue }
                $vt = [string](Get-FirstProp -Obj $act -Names @('valueType', 'valuetype'))
                if ($vt -and $vt.ToLowerInvariant() -eq 'conversationinfo') {
                    $v = Get-FirstProp -Obj $act -Names @('value')
                    if ($v -and -not $conversationInfo) { $conversationInfo = $v }
                }
            }
        }

        $rawOutcome = [string](Get-FirstProp -Obj $conversationInfo -Names @('lastSessionOutcome', 'sessionOutcome', 'outcome'))
        if (-not $rawOutcome) {
            $m = [regex]::Match($content, '"lastSessionOutcome"\s*:\s*"(?<o>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($m.Success) { $rawOutcome = $m.Groups['o'].Value }
        }
        $outcome = if ($rawOutcome) { $rawOutcome } else { "Unknown" }

        $rawReason = [string](Get-FirstProp -Obj $conversationInfo -Names @('lastSessionOutcomeReason', 'sessionOutcomeReason', 'outcomeReason'))
        if (-not $rawReason) {
            $mr = [regex]::Match($content, '"lastSessionOutcomeReason"\s*:\s*"(?<r>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($mr.Success) { $rawReason = $mr.Groups['r'].Value }
        }
        $reason = if ($rawReason) { $rawReason } else { "" }
        $outcomeText = $outcome.ToLowerInvariant()
        $reasonText = $reason.ToLowerInvariant()

        $endText = [string](Get-FirstProp -Obj $conversationInfo -Names @('endTimeUtc', 'sessionEndTimeUtc', 'conversationEndTime'))
        if (-not $endText) {
            $mEnd = [regex]::Match($content, '"endTimeUtc"\s*:\s*"(?<e>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($mEnd.Success) { $endText = $mEnd.Groups['e'].Value }
        }

        $hasSessionSignal = (-not [string]::IsNullOrWhiteSpace($startText)) -or (-not [string]::IsNullOrWhiteSpace($endText)) -or (-not [string]::IsNullOrWhiteSpace($rawOutcome)) -or (-not [string]::IsNullOrWhiteSpace($rawReason))
        $missingSessionInfo = -not $hasSessionSignal
        $missingSessionOutcome = [string]::IsNullOrWhiteSpace($rawOutcome)

        $errorCode = [string](Get-DeepFirstProp -Obj $parsed -Names @('errorCode', 'lastErrorCode', 'toolErrorCode'))
        if (-not $errorCode) {
            $errorCode = [string](Get-FirstProp -Obj $row -Names @('errorcode', 'ErrorCode'))
        }
        if (-not $errorCode) {
            $errorCode = $null
            $mCode = [regex]::Match($content, 'Error\s*Code:\s*(?<c>[A-Za-z0-9_]+)')
            if ($mCode.Success) { $errorCode = $mCode.Groups['c'].Value }
        }

        $stepName = [string](Get-DeepFirstProp -Obj $parsed -Names @('lastStepName', 'currentStepName', 'lastNodeName', 'activeTopicName', 'topicName', 'lastActionName'))
        if (-not $stepName) {
            $stepMatch = [regex]::Match($content, '"(?:lastStepName|currentStepName|lastNodeName|activeTopicName|topicName|lastActionName)"\s*:\s*"(?<s>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($stepMatch.Success) { $stepName = $stepMatch.Groups['s'].Value }
        }

        $toolName = [string](Get-DeepFirstProp -Obj $parsed -Names @('toolName', 'actionName', 'pluginName', 'skillName'))
        if (-not $toolName) {
            $toolMatch = [regex]::Match($content, '"(?:toolName|actionName|pluginName|skillName)"\s*:\s*"(?<t>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($toolMatch.Success) { $toolName = $toolMatch.Groups['t'].Value }
        }
        if (-not $toolName) {
            $toolPromptMatch = [regex]::Match($content, "prompt\s*'(?<t>[^']+)'", [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($toolPromptMatch.Success) { $toolName = [string]$toolPromptMatch.Groups['t'].Value }
        }
        if (-not $toolName) {
            $taskDialogMatch = [regex]::Match($content, '"taskDialogId"\s*:\s*"(?<t>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($taskDialogMatch.Success) {
                $taskDialog = [string]$taskDialogMatch.Groups['t'].Value
                $taskLeafMatch = [regex]::Match($taskDialog, '(?i)\.action\.(?<leaf>[^\."]+)$')
                if ($taskLeafMatch.Success) {
                    $toolName = [string]$taskLeafMatch.Groups['leaf'].Value
                }
                elseif ($taskDialog.Contains('.')) {
                    $toolName = [string]($taskDialog.Split('.')[-1])
                }
                else {
                    $toolName = $taskDialog
                }
            }
        }
        if (-not $toolName) {
            $toolExecMatch = [regex]::Match($content, '(?i)executed the\s+(?<t>[A-Za-z0-9_\-\.]+)\s+tool')
            if ($toolExecMatch.Success) { $toolName = [string]$toolExecMatch.Groups['t'].Value }
        }
        if (-not $toolName) {
            $toolSummaryMatch = [regex]::Match($content, '(?i)execution\s+summary[^A-Za-z0-9_]*(?<t>[A-Za-z0-9_\-\.]+)\.\s*the tool action completed with status\s*(failed|partialfailed|error)')
            if ($toolSummaryMatch.Success) { $toolName = [string]$toolSummaryMatch.Groups['t'].Value }
        }
        if (-not $stepName -and $toolName) { $stepName = $toolName }
        $connectorName = [string](Get-DeepFirstProp -Obj $parsed -Names @('connectorName', 'connector', 'apiName', 'connectionName'))
        if (-not $connectorName) {
            $connectorMatch = [regex]::Match($content, '"(?:connectorName|connector|apiName|connectionName)"\s*:\s*"(?<c>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($connectorMatch.Success) { $connectorName = $connectorMatch.Groups['c'].Value }
        }

        $endDt = $null
        if ($endText) {
            try { $endDt = [datetime]::Parse([string]$endText).ToUniversalTime() } catch {}
        }
        if ($null -eq $endDt -and $row.PSObject.Properties.Name -contains 'conversationendtime' -and $row.conversationendtime) {
            try { $endDt = [datetime]::Parse([string]$row.conversationendtime).ToUniversalTime() } catch {}
        }
        if ($null -eq $endDt -and $row.PSObject.Properties.Name -contains 'modifiedon' -and $row.modifiedon) {
            try {
                $candidateEnd = [datetime]::Parse([string]$row.modifiedon).ToUniversalTime()
                if ($candidateEnd -ge $start) { $endDt = $candidateEnd }
            }
            catch {}
        }
        $cycleSeconds = $null
        if ($null -ne $endDt) {
            $candidateCycle = ($endDt - $start).TotalSeconds
            if ($candidateCycle -ge 0 -and $candidateCycle -le 604800) { $cycleSeconds = [double]$candidateCycle }
        }

        $conversationKey = [string](Get-DeepFirstProp -Obj $parsed -Names @('conversationId', 'conversationid', 'sessionId', 'sessionid'))
        if (-not $conversationKey) {
            $idMatch = [regex]::Match($content, '"(?:conversationId|conversationid|sessionId|sessionid)"\s*:\s*"(?<id>[^"]+)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($idMatch.Success) { $conversationKey = $idMatch.Groups['id'].Value }
        }
        if (-not $conversationKey -and $row.PSObject.Properties.Name -contains 'conversationtranscriptid') {
            $conversationKey = [string]$row.conversationtranscriptid
        }
        if (-not $conversationKey) {
            $conversationKey = ("{0:o}" -f $start)
        }

        $transcriptId = if ($row.PSObject.Properties.Name -contains 'conversationtranscriptid') { [string]$row.conversationtranscriptid } else { '' }
        $kind = Get-SessionOutcomeKind -OutcomeText $outcomeText -ReasonText $reasonText
        if ($connectorName) {
            if (-not $entry._RawConnectorCounts.ContainsKey($connectorName)) { $entry._RawConnectorCounts[$connectorName] = 0 }
            $entry._RawConnectorCounts[$connectorName]++
        }
        if ($errorCode) {
            if (-not $entry._RawErrorCodeCounts.ContainsKey($errorCode)) { $entry._RawErrorCodeCounts[$errorCode] = 0 }
            $entry._RawErrorCodeCounts[$errorCode]++
        }
        if ($entry._ActivityEvidence.Count -lt 5000) {
            $entry._ActivityEvidence.Add([pscustomobject]@{
                    TranscriptId = $transcriptId
                    StartUtc     = if ($null -ne $start) { $start.ToString("yyyy-MM-ddTHH:mm:ssZ") } else { $null }
                    EndUtc       = if ($null -ne $endDt) { $endDt.ToString("yyyy-MM-ddTHH:mm:ssZ") } else { $null }
                    OutcomeKind  = $kind
                    Outcome      = $outcome
                    Reason       = $reason
                    ErrorCode    = $errorCode
                    StepName     = $stepName
                    ToolName     = $toolName
                    ConnectorName = $connectorName
                    IsDesignMode = $isDesignMode
                    IsFailed     = ($kind -eq 'Failed' -or $kind -eq 'PartialFailed')
                }) | Out-Null
        }
        $entry.RawActivityTotalRuns++
        switch ($kind) {
            'Completed' { $entry.RawActivityCompletedRuns++ }
            'Failed' { $entry.RawActivityFailedRuns++ }
            'PartialFailed' { $entry.RawActivityPartialFailedRuns++ }
            default { $entry.RawActivityUnresolvedRuns++ }
        }
        if ($isDesignMode) { continue }
        $entry.ActivityTotalRuns++
        switch ($kind) {
            'Completed' { $entry.ActivityCompletedRuns++ }
            'Failed' { $entry.ActivityFailedRuns++ }
            'PartialFailed' { $entry.ActivityPartialFailedRuns++ }
            default { $entry.ActivityUnresolvedRuns++ }
        }
        $rank = Get-SessionOutcomeRank -Kind $kind
        $sortStamp = if ($null -ne $endDt) { $endDt } else { $start }
        $transcriptId = if ($row.PSObject.Properties.Name -contains 'conversationtranscriptid') { [string]$row.conversationtranscriptid } else { '' }
        $candidate = [pscustomobject]@{
            ConversationKey       = $conversationKey
            SortStamp             = $sortStamp
            OutcomeRank           = $rank
            Kind                  = $kind
            Start                 = $start
            End                   = $endDt
            Outcome               = $outcome
            Reason                = $reason
            ErrorCode             = $errorCode
            StepName              = $stepName
            ToolName              = $toolName
            ConnectorName         = $connectorName
            CycleSeconds          = $cycleSeconds
            MissingSessionInfo    = $missingSessionInfo
            MissingSessionOutcome = $missingSessionOutcome
            TranscriptId          = $transcriptId
        }

        $existing = $entry._Sessions[$conversationKey]
        if ($null -eq $existing) {
            $entry._Sessions[$conversationKey] = $candidate
        }
        else {
            $replace = $false
            if ($candidate.SortStamp -gt $existing.SortStamp) { $replace = $true }
            elseif ($candidate.SortStamp -eq $existing.SortStamp -and $candidate.OutcomeRank -gt $existing.OutcomeRank) { $replace = $true }
            if ($replace) { $entry._Sessions[$conversationKey] = $candidate }
        }
    }

    foreach ($k in $map.Keys) {
        $entry = $map[$k]
        $sessions = @($entry._Sessions.Values)
        $entry.TotalRuns = $sessions.Count

        foreach ($s in $sessions) {
            if ($s.MissingSessionInfo) { $entry.MissingSessionInfoRuns++ }
            if ($s.MissingSessionOutcome) { $entry.MissingSessionOutcomeRuns++ }

            if ($s.StepName) {
                $entry.LastObservedStep = $s.StepName
                if (-not $entry._TopicCounts.ContainsKey($s.StepName)) { $entry._TopicCounts[$s.StepName] = 0 }
                $entry._TopicCounts[$s.StepName]++
            }
            if ($s.ToolName) {
                if (-not $entry._ToolCounts.ContainsKey($s.ToolName)) { $entry._ToolCounts[$s.ToolName] = 0 }
                $entry._ToolCounts[$s.ToolName]++
            }
            if ($s.ConnectorName) {
                if (-not $entry._ConnectorCounts.ContainsKey($s.ConnectorName)) { $entry._ConnectorCounts[$s.ConnectorName] = 0 }
                $entry._ConnectorCounts[$s.ConnectorName]++
            }

            if ($null -ne $s.CycleSeconds) {
                $entry._CycleTotalSeconds += [double]$s.CycleSeconds
                $entry._CycleSamples++
                $entry._CycleSecondsSamples.Add([double]$s.CycleSeconds) | Out-Null
                if ($s.CycleSeconds -gt $entry.MaxCycleSeconds) {
                    $entry.MaxCycleSeconds = [double][math]::Round($s.CycleSeconds, 2)
                }
            }
            if ($null -ne $s.End) { $entry.LastConversationEndUtc = $s.End.ToString("yyyy-MM-ddTHH:mm:ssZ") }
            if ($null -ne $s.Start) { $entry.LastConversationStartUtc = $s.Start.ToString("yyyy-MM-ddTHH:mm:ssZ") }
            $entry.LastObservedOutcome = $s.Outcome
            if ($s.Reason) { $entry.LastObservedReason = $s.Reason }

            switch ($s.Kind) {
                'Completed' { $entry.CompletedRuns++ }
                'Failed' { $entry.FailedRuns++; $entry.ErrorTaggedRuns++ }
                'PartialFailed' { $entry.PartialFailedRuns++; $entry.ErrorTaggedRuns++ }
                'NoOutcome' { $entry.NoOutcomeRuns++ }
                'WorkingNoOutcome' { $entry.WorkingNoOutcomeRuns++ }
                default { $entry.UnknownOutcomeRuns++ }
            }

            if ($s.ErrorCode) {
                if (-not $entry._ErrorCodeCounts.ContainsKey($s.ErrorCode)) { $entry._ErrorCodeCounts[$s.ErrorCode] = 0 }
                $entry._ErrorCodeCounts[$s.ErrorCode]++
            }

            if (($s.Kind -eq 'Failed' -or $s.Kind -eq 'PartialFailed') -and $entry._FailedEvidence.Count -lt 200) {
                $entry._FailedEvidence.Add([pscustomobject]@{
                        TranscriptId = $s.TranscriptId
                        StartUtc     = if ($null -ne $s.Start) { $s.Start.ToString("yyyy-MM-ddTHH:mm:ssZ") } else { $null }
                        EndUtc       = if ($null -ne $s.End) { $s.End.ToString("yyyy-MM-ddTHH:mm:ssZ") } else { $null }
                        Outcome      = $s.Outcome
                        Reason       = $s.Reason
                        ErrorCode    = $s.ErrorCode
                        StepName     = $s.StepName
                        ToolName     = $s.ToolName
                    }) | Out-Null
            }
        }
        $entry.OtherRuns = [int]$entry.WorkingNoOutcomeRuns + [int]$entry.NoOutcomeRuns + [int]$entry.UnknownOutcomeRuns
    }

    foreach ($k in $map.Keys) {
        $entry = $map[$k]
        $failedToolCounts = @{}
        $failedStepCounts = @{}
        foreach ($ae in @($entry._ActivityEvidence.ToArray())) {
            if (-not [bool]$ae.IsFailed) { continue }
            $ft = [string]$ae.ToolName
            if (-not [string]::IsNullOrWhiteSpace($ft)) {
                if (-not $failedToolCounts.ContainsKey($ft)) { $failedToolCounts[$ft] = 0 }
                $failedToolCounts[$ft]++
            }
            $fs = [string]$ae.StepName
            if (-not [string]::IsNullOrWhiteSpace($fs)) {
                if (-not $failedStepCounts.ContainsKey($fs)) { $failedStepCounts[$fs] = 0 }
                $failedStepCounts[$fs]++
            }
        }
        foreach ($fe in @($entry._FailedEvidence.ToArray())) {
            $ft = [string]$fe.ToolName
            if (-not [string]::IsNullOrWhiteSpace($ft)) {
                if (-not $failedToolCounts.ContainsKey($ft)) { $failedToolCounts[$ft] = 0 }
                $failedToolCounts[$ft]++
            }
            $fs = [string]$fe.StepName
            if (-not [string]::IsNullOrWhiteSpace($fs)) {
                if (-not $failedStepCounts.ContainsKey($fs)) { $failedStepCounts[$fs] = 0 }
                $failedStepCounts[$fs]++
            }
        }
        if ($failedToolCounts.Count -gt 0) {
            $topFailedTool = $failedToolCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1
            if ($topFailedTool) { $entry.TopFailedToolName = [string]$topFailedTool.Key }
        }
        if ($failedStepCounts.Count -gt 0) {
            $topFailedStep = $failedStepCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1
            if ($topFailedStep) { $entry.TopFailedStepName = [string]$topFailedStep.Key }
        }
        if ($entry._ErrorCodeCounts.Count -gt 0) {
            $top = $entry._ErrorCodeCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1
            if ($top) {
                $entry.TopErrorCode = [string]$top.Key
                $entry.TopErrorCodeCount = [int]$top.Value
            }
        }
        elseif ($entry._RawErrorCodeCounts.Count -gt 0) {
            $topRaw = $entry._RawErrorCodeCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1
            if ($topRaw) {
                $entry.TopErrorCode = [string]$topRaw.Key
                $entry.TopErrorCodeCount = [int]$topRaw.Value
            }
        }
        if ($entry._ToolCounts.Count -gt 0) {
            $topTools = @($entry._ToolCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 8 | ForEach-Object { [string]$_.Key })
            $entry.ToolHints = ($topTools -join '; ')
        }
        if ($entry._ConnectorCounts.Count -gt 0) {
            $topConnectors = @($entry._ConnectorCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 8 | ForEach-Object { [string]$_.Key })
            $entry.ConnectorHints = ($topConnectors -join '; ')
        }
        if ($entry._TopicCounts.Count -gt 0) {
            $topTopics = @($entry._TopicCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 8 | ForEach-Object { [string]$_.Key })
            $entry.TopicHints = ($topTopics -join '; ')
        }
        $allErrorCounts = @()
        if ($entry._RawErrorCodeCounts.Count -gt 0) {
            $allErrorCounts = @($entry._RawErrorCodeCounts.GetEnumerator() | Sort-Object Value -Descending)
        }
        elseif ($entry._ErrorCodeCounts.Count -gt 0) {
            $allErrorCounts = @($entry._ErrorCodeCounts.GetEnumerator() | Sort-Object Value -Descending)
        }
        if ($allErrorCounts.Count -gt 0) {
            $topErrorPairs = @($allErrorCounts | Select-Object -First 20 | ForEach-Object { "{0}({1})" -f [string]$_.Key, [int]$_.Value })
            $entry.TopErrorCodes = ($topErrorPairs -join '; ')
            $errorMapOut = [ordered]@{}
            foreach ($pair in $allErrorCounts) {
                $k = [string]$pair.Key
                if (-not [string]::IsNullOrWhiteSpace($k)) {
                    $errorMapOut[$k] = [int]$pair.Value
                }
            }
            $entry.ErrorCodeCounts = $errorMapOut
        }
        $topRawConnectorSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        if ($entry._RawConnectorCounts.Count -gt 0) {
            $topRawConnectors = @($entry._RawConnectorCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 3 | ForEach-Object { [string]$_.Key })
            foreach ($c in $topRawConnectors) {
                if (-not [string]::IsNullOrWhiteSpace($c)) { [void]$topRawConnectorSet.Add($c) }
            }
        }
        $activityEvidence = @()
        foreach ($ae in @($entry._ActivityEvidence.ToArray())) {
            $aeConnector = [string]$ae.ConnectorName
            $aeError = [string]$ae.ErrorCode
            $activityEvidence += [pscustomobject]@{
                TranscriptId    = $ae.TranscriptId
                StartUtc        = $ae.StartUtc
                EndUtc          = $ae.EndUtc
                OutcomeKind     = $ae.OutcomeKind
                Outcome         = $ae.Outcome
                Reason          = $ae.Reason
                ErrorCode       = $ae.ErrorCode
                StepName        = $ae.StepName
                ToolName        = $ae.ToolName
                ConnectorName   = $ae.ConnectorName
                IsDesignMode    = [bool]$ae.IsDesignMode
                IsFailed        = [bool]$ae.IsFailed
                IsTopError      = (-not [string]::IsNullOrWhiteSpace($entry.TopErrorCode) -and -not [string]::IsNullOrWhiteSpace($aeError) -and $aeError -ieq [string]$entry.TopErrorCode)
                IsTopConnector  = (-not [string]::IsNullOrWhiteSpace($aeConnector) -and $topRawConnectorSet.Contains($aeConnector))
                TopErrorCode    = [string]$entry.TopErrorCode
            }
        }
        $entry.ActivityEvidenceSamples = @($activityEvidence)
        $entry.FailedEvidenceSamples = @($entry._FailedEvidence.ToArray())
        if ($entry._CycleSamples -gt 0) {
            $entry.AvgCycleSeconds = [math]::Round(($entry._CycleTotalSeconds / $entry._CycleSamples), 2)
            $orderedSamples = @($entry._CycleSecondsSamples | Sort-Object)
            if ($orderedSamples.Count -gt 0) {
                $p95Index = [int]([math]::Ceiling($orderedSamples.Count * 0.95) - 1)
                if ($p95Index -lt 0) { $p95Index = 0 }
                if ($p95Index -ge $orderedSamples.Count) { $p95Index = $orderedSamples.Count - 1 }
                $entry.P95CycleSeconds = [math]::Round([double]$orderedSamples[$p95Index], 2)
            }
        }
        else {
            $entry.AvgCycleSeconds = 0.0
            $entry.P95CycleSeconds = 0.0
        }
        $null = $entry.Remove('_ErrorCodeCounts')
        $null = $entry.Remove('_RawErrorCodeCounts')
        $null = $entry.Remove('_CycleTotalSeconds')
        $null = $entry.Remove('_CycleSamples')
        $null = $entry.Remove('_CycleSecondsSamples')
        $null = $entry.Remove('_ToolCounts')
        $null = $entry.Remove('_TopicCounts')
        $null = $entry.Remove('_ConnectorCounts')
        $null = $entry.Remove('_RawConnectorCounts')
        $null = $entry.Remove('_FailedEvidence')
        $null = $entry.Remove('_ActivityEvidence')
        $null = $entry.Remove('_Sessions')
    }

    return [pscustomobject]@{
        TotalInteractionRows = @($all).Count
        MetricsByName        = $map
    }
}

function Get-PvaGatewayUrl {
    param(
        [string]$EnvironmentId,
        [string]$ApiBaseUrl,
        [hashtable]$BapHeaders
    )

    $uri = ('{0}/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/{1}?api-version=2020-06-01&`$expand=properties.runtimeEndpoints' -f $ApiBaseUrl, $EnvironmentId)
    $resp = Invoke-RestMethod -Method Get -Uri $uri -Headers $BapHeaders
    $props = Get-FirstProp -Obj $resp -Names @('properties')
    if (-not $props) { return $null }
    $runtime = Get-FirstProp -Obj $props -Names @('runtimeEndpoints')
    if (-not $runtime) { return $null }
    return [string](Get-FirstProp -Obj $runtime -Names @('microsoft.PowerVirtualAgents', 'microsoft_PowerVirtualAgents', 'PowerVirtualAgents'))
}

function Get-PvaSessionWindowMetrics {
    param(
        [string]$GatewayUrl,
        [string]$InstanceUrl,
        [string]$EnvironmentId,
        [string[]]$BotIds,
        [string]$FromUtc,
        [string]$ToUtc,
        [switch]$UseAzCli,
        [string]$PvaAudience,
        [string[]]$PvaRoutingHeaderNames,
        [string[]]$PvaRoutingHeaderValues
    )

    $result = [ordered]@{
        Success         = $false
        Status          = 'Unavailable'
        Detail          = ''
        TotalRows       = 0
        MetricsByBotId  = @{}
    }

    function Get-PvaMonitorAnalyticsMetrics {
        param(
            [string]$GatewayUrl,
            [string]$InstanceUrl,
            [string]$EnvironmentId,
            [string]$BotId,
            [string]$BotCreateDateUtc,
            [string]$FromUtc,
            [string]$ToUtc,
            [switch]$UseAzCli,
            [string]$PvaAudience
        )

        $result = [ordered]@{
            Success             = $false
            Status              = 'Unavailable'
            Detail              = ''
            TotalSessions       = 0
            Resolved            = 0
            Abandoned           = 0
            Escalated           = 0
            ExplorationSessions = 0
            Attempts            = @()
        }

        if (-not $UseAzCli) {
            $result.Detail = "Monitor analytics requires -UseAzCli."
            return [pscustomobject]$result
        }
        if ([string]::IsNullOrWhiteSpace($GatewayUrl)) {
            $result.Detail = "No PVA gateway URL discovered."
            return [pscustomobject]$result
        }
        if ([string]::IsNullOrWhiteSpace($BotId)) {
            $result.Detail = "No bot id available for monitor analytics."
            return [pscustomobject]$result
        }

        $gateway = $GatewayUrl.TrimEnd('/')
        $tenantId = (az account show --query tenantId -o tsv)
        if (-not $tenantId) {
            $result.Detail = "Could not resolve tenant id from Azure CLI."
            return [pscustomobject]$result
        }

        $orgId = $null
        try {
            $dvHeaders = Get-DataverseAuthHeaders -InstanceUrl $InstanceUrl -UseAzCli:$UseAzCli
            $who = Invoke-RestMethod -Method Get -Uri ($InstanceUrl.TrimEnd('/') + "/api/data/v9.2/WhoAmI") -Headers $dvHeaders
            $orgId = [string]$who.OrganizationId
        }
        catch {
            $result.Detail = "Could not resolve Dataverse organization id for monitor analytics: $($_.Exception.Message)"
            return [pscustomobject]$result
        }

        $envCompact = ($EnvironmentId -replace '-', '').ToLowerInvariant()
        $envPrefix = $envCompact
        $envShard = '0f'
        if ($envCompact.Length -gt 2) {
            $envPrefix = $envCompact.Substring(0, $envCompact.Length - 2)
            $envShard = $envCompact.Substring($envCompact.Length - 2)
        }
        $envApiBase = "https://$envPrefix.$envShard.environment.api.powerplatform.com"
        $start = [System.Uri]::EscapeDataString(([datetime]::Parse($FromUtc).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.000Z")))
        $end = [System.Uri]::EscapeDataString(([datetime]::Parse($ToUtc).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.000Z")))
        $createDate = $BotCreateDateUtc
        if ([string]::IsNullOrWhiteSpace($createDate)) {
            $createDate = [datetime]::Parse($FromUtc).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.000Z")
        }
        else {
            try { $createDate = [datetime]::Parse($createDate).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.000Z") } catch {}
        }
        $createDateEsc = [System.Uri]::EscapeDataString($createDate)

        $summaryUri = "$gateway/api/botmanagement/v1/analytics/bots/$BotId/summary?utcStartTime=$start&utcEndTime=$end&botCreateDate=$createDateEsc&getKnowledgePerRequests=true&botAuthenticationMode=Integrated"
        $overviewUri = "$gateway/api/botmanagement/v1/analytics/bots/$BotId/overview?utcStartTime=$start&utcEndTime=$end&botCreateDate=$createDateEsc"
        $sessionsUri = "$envApiBase/powervirtualagents/bots/$BotId/analyticsapi/exploration/sessions?api-version=1&utcStartTime=$start&utcEndTime=$end&botCreateDate=$createDateEsc&enableTieredDataRead=true"

        $tokenCandidates = @($PvaAudience, 'https://api.powerplatform.com')
        $attempts = New-Object System.Collections.Generic.List[object]
        $summaryResp = $null
        $overviewResp = $null
        $sessionsResp = $null

        foreach ($resource in $tokenCandidates) {
            $token = $null
            try {
                $token = az account get-access-token --resource $resource --query accessToken -o tsv
                if (-not $token) {
                    $attempts.Add([pscustomobject]@{ Resource = $resource; Endpoint = 'token'; Status = 'NoToken'; Error = 'No token returned.' })
                    continue
                }
            }
            catch {
                $attempts.Add([pscustomobject]@{ Resource = $resource; Endpoint = 'token'; Status = 'TokenError'; Error = $_.Exception.Message })
                continue
            }

            $headers = @{
                Authorization             = "Bearer $token"
                Accept                    = "application/json"
                'x-cci-applicationsource' = 'Web'
                'x-ms-user-agent'         = 'PVA-Portal/1.0.0 (Web; ReactNative: false)'
                'x-cci-tenantid'          = $tenantId
                'x-cci-bapenvironmentid'  = $EnvironmentId
                'x-cci-organizationid'    = $orgId
                'x-cci-cdsbotid'          = [string]$BotId
                'x-ms-client-session-id'  = [guid]::NewGuid().ToString()
            }

            $okCount = 0
            try {
                $summaryResp = Invoke-RestMethod -Method Get -Uri $summaryUri -Headers $headers
                $attempts.Add([pscustomobject]@{ Resource = $resource; Endpoint = 'summary'; Status = 'OK'; Error = '' })
                $okCount++
            }
            catch {
                $msg = if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { $_.Exception.Message }
                $attempts.Add([pscustomobject]@{ Resource = $resource; Endpoint = 'summary'; Status = 'ERR'; Error = $msg })
            }

            try {
                $overviewResp = Invoke-RestMethod -Method Get -Uri $overviewUri -Headers $headers
                $attempts.Add([pscustomobject]@{ Resource = $resource; Endpoint = 'overview'; Status = 'OK'; Error = '' })
                $okCount++
            }
            catch {
                $msg = if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { $_.Exception.Message }
                $attempts.Add([pscustomobject]@{ Resource = $resource; Endpoint = 'overview'; Status = 'ERR'; Error = $msg })
            }

            try {
                $sessionsResp = Invoke-RestMethod -Method Get -Uri $sessionsUri -Headers $headers
                $attempts.Add([pscustomobject]@{ Resource = $resource; Endpoint = 'sessions'; Status = 'OK'; Error = '' })
                $okCount++
            }
            catch {
                $msg = if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { $_.Exception.Message }
                $attempts.Add([pscustomobject]@{ Resource = $resource; Endpoint = 'sessions'; Status = 'ERR'; Error = $msg })
            }

            if ($okCount -gt 0) { break }
        }

        $result.Attempts = @($attempts.ToArray())

        if (-not $summaryResp -and -not $overviewResp -and -not $sessionsResp) {
            $result.Status = 'Unavailable'
            $result.Detail = (($result.Attempts | ForEach-Object { "[{0}] resource={1}; endpoint={2}; {3}" -f $_.Status, $_.Resource, $_.Endpoint, $_.Error }) -join ' | ')
            return [pscustomobject]$result
        }

        function Get-MonitorMetricNumber {
            param(
                [object]$Root,
                [string]$MetricName
            )
            if ($null -eq $Root) { return 0.0 }
            $node = Get-DeepFirstProp -Obj $Root -Names @($MetricName)
            if ($null -eq $node) { return 0.0 }
            if ($node -is [string]) {
                $n = 0.0
                if ([double]::TryParse($node, [ref]$n)) { return $n }
                return 0.0
            }
            if ($node.GetType().IsPrimitive) {
                return [double]$node
            }
            if ($node -is [psobject] -and $node.PSObject.Properties.Name -contains 'value') {
                $v = $node.value
                $n = 0.0
                if ([double]::TryParse([string]$v, [ref]$n)) { return $n }
            }
            return 0.0
        }

        $totalSessions = Get-MonitorMetricNumber -Root $summaryResp -MetricName 'totalSessions'
        if ($totalSessions -le 0 -and $overviewResp) {
            $totalSessions = Get-MonitorMetricNumber -Root $overviewResp -MetricName 'totalSessions'
        }
        $resolved = Get-MonitorMetricNumber -Root $summaryResp -MetricName 'resolved'
        $abandoned = Get-MonitorMetricNumber -Root $summaryResp -MetricName 'abandoned'
        $escalated = Get-MonitorMetricNumber -Root $summaryResp -MetricName 'escalated'
        $explorationSessions = 0
        if ($sessionsResp) {
            $explorationSessions = [double](Get-DeepFirstProp -Obj $sessionsResp -Names @('totalItems', 'count'))
            if ($explorationSessions -le 0 -and ($sessionsResp.PSObject.Properties.Name -contains 'sessions')) {
                $explorationSessions = @($sessionsResp.sessions).Count
            }
        }

        $result.Success = $true
        $result.Status = 'Used'
        $result.TotalSessions = [int]$totalSessions
        $result.Resolved = [int]$resolved
        $result.Abandoned = [int]$abandoned
        $result.Escalated = [int]$escalated
        $result.ExplorationSessions = [int]$explorationSessions
        $result.Detail = "Monitor analytics captured (summary/overview/sessions)."
        return [pscustomobject]$result
    }

    if (-not $UseAzCli) {
        $result.Detail = "PVA session telemetry requires -UseAzCli."
        return [pscustomobject]$result
    }
    if ([string]::IsNullOrWhiteSpace($GatewayUrl)) {
        $result.Detail = "No PVA gateway URL discovered."
        return [pscustomobject]$result
    }
    if (@($BotIds).Count -eq 0) {
        $result.Detail = "No bot ids available for PVA session telemetry."
        return [pscustomobject]$result
    }

    $gateway = $GatewayUrl.TrimEnd('/')
    $fromDt = [datetime]::Parse($FromUtc).ToUniversalTime()
    $toDt = [datetime]::Parse($ToUtc).ToUniversalTime()
    # Service-side validation is strict around boundary time; keep a 1-day safety buffer.
    $pvaMinStart = (Get-Date).ToUniversalTime().AddDays(-28)
    $fromClipped = $false
    if ($fromDt -lt $pvaMinStart) {
        $fromDt = $pvaMinStart
        $fromClipped = $true
    }

    $tenantId = (az account show --query tenantId -o tsv)
    if (-not $tenantId) {
        $result.Detail = "Could not resolve tenant id from Azure CLI."
        return [pscustomobject]$result
    }

    $orgId = $null
    try {
        $dvHeaders = Get-DataverseAuthHeaders -InstanceUrl $InstanceUrl -UseAzCli:$UseAzCli
        $who = Invoke-RestMethod -Method Get -Uri ($InstanceUrl.TrimEnd('/') + "/api/data/v9.2/WhoAmI") -Headers $dvHeaders
        $orgId = [string]$who.OrganizationId
    }
    catch {
        $result.Detail = "Could not resolve Dataverse organization id for PVA routing: $($_.Exception.Message)"
        return [pscustomobject]$result
    }

    $chunks = New-Object System.Collections.Generic.List[object]
    $cursor = $fromDt
    while ($cursor -le $toDt) {
        $chunkEnd = $cursor.AddDays(29)
        if ($chunkEnd -gt $toDt) { $chunkEnd = $toDt }
        $chunks.Add([pscustomobject]@{ Start = $cursor; End = $chunkEnd })
        if ($chunkEnd -ge $toDt) { break }
        $cursor = $chunkEnd.AddSeconds(1)
    }

    $tokenCandidates = @($PvaAudience, 'https://api.powerplatform.com')
    $attempts = New-Object System.Collections.Generic.List[object]
    $payloadRows = @()

    foreach ($resource in $tokenCandidates) {
        $token = $null
        try {
            $token = az account get-access-token --resource $resource --query accessToken -o tsv
            if (-not $token) {
                $attempts.Add([pscustomobject]@{ Resource = $resource; Header = ''; HeaderValue = ''; Status = 'NoToken'; Error = 'No token returned.' })
                continue
            }
        }
        catch {
            $attempts.Add([pscustomobject]@{ Resource = $resource; Header = ''; HeaderValue = ''; Status = 'TokenError'; Error = $_.Exception.Message })
            continue
        }

        $allOk = $true
        foreach ($botId in @($BotIds | Where-Object { $_ } | Select-Object -Unique)) {
            foreach ($chunk in @($chunks.ToArray())) {
                $start = [System.Uri]::EscapeDataString($chunk.Start.ToString("yyyy-MM-ddTHH:mm:ss.000Z"))
                $end = [System.Uri]::EscapeDataString($chunk.End.ToString("yyyy-MM-ddTHH:mm:ss.000Z"))
                $cdsBot = [System.Uri]::EscapeDataString([string]$botId)
                $uri = "$gateway/api/botmanagement/v1/transcript/sessionwindows?startTime=$start&endTime=$end&isV2=true&cdsBotId=$cdsBot"

                $headers = @{
                    Authorization             = "Bearer $token"
                    Accept                    = "application/json"
                    'x-cci-applicationsource' = 'Web'
                    'x-ms-user-agent'         = 'PVA-Portal/1.0.0 (Web; ReactNative: false)'
                    'x-cci-tenantid'          = $tenantId
                    'x-cci-bapenvironmentid'  = $EnvironmentId
                    'x-cci-organizationid'    = $orgId
                    'x-cci-cdsbotid'          = [string]$botId
                    'x-ms-client-session-id'  = [guid]::NewGuid().ToString()
                }

                if (@($PvaRoutingHeaderNames).Count -gt 0) {
                    for ($i = 0; $i -lt @($PvaRoutingHeaderNames).Count; $i++) {
                        $hn = [string]$PvaRoutingHeaderNames[$i]
                        if ([string]::IsNullOrWhiteSpace($hn)) { continue }
                        $hv = $EnvironmentId
                        if (@($PvaRoutingHeaderValues).Count -gt $i -and -not [string]::IsNullOrWhiteSpace([string]$PvaRoutingHeaderValues[$i])) {
                            $hv = [string]$PvaRoutingHeaderValues[$i]
                        }
                        elseif (@($PvaRoutingHeaderValues).Count -gt 0 -and -not [string]::IsNullOrWhiteSpace([string]$PvaRoutingHeaderValues[0])) {
                            $hv = [string]$PvaRoutingHeaderValues[0]
                        }
                        $headers[$hn] = $hv
                    }
                }

                try {
                    $resp = Invoke-RestMethod -Method Get -Uri $uri -Headers $headers
                    $rows = @()
                    if ($resp -is [System.Array]) {
                        $rows = @($resp)
                    }
                    elseif ($resp.PSObject.Properties.Name -contains 'value') {
                        $rows = @($resp.value)
                    }
                    else {
                        $rows = @($resp)
                    }
                    if ($rows.Count -gt 0) {
                        $payloadRows += $rows
                    }
                }
                catch {
                    $allOk = $false
                    $msg = $_.Exception.Message
                    if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
                        $msg = $_.ErrorDetails.Message
                    }
                    $attempts.Add([pscustomobject]@{ Resource = $resource; Header = 'x-cci-cdsbotid'; HeaderValue = [string]$botId; Status = 'ERR'; Error = $msg })
                }
            }
        }

        if (@($payloadRows).Count -gt 0 -or $allOk) {
            $attempts.Add([pscustomobject]@{ Resource = $resource; Header = 'x-cci-cdsbotid'; HeaderValue = '*'; Status = 'OK'; Error = '' })
            break
        }
    }

    if (@($payloadRows).Count -eq 0) {
        $result.Status = 'Unavailable'
        $result.Detail = (($attempts | ForEach-Object { "[{0}] resource={1}; header={2}; value={3}; {4}" -f $_.Status, $_.Resource, $_.Header, $_.HeaderValue, $_.Error }) -join ' | ')
        return [pscustomobject]$result
    }

    $map = @{}
    foreach ($row in @($payloadRows)) {
        $botId = [string](Get-DeepFirstProp -Obj $row -Names @('botId', 'botid', 'agentId', 'agentid'))
        if ([string]::IsNullOrWhiteSpace($botId)) { continue }
        $key = $botId.Trim().ToLowerInvariant()
        if (-not $map.ContainsKey($key)) {
            $map[$key] = [ordered]@{
                SessionRows         = 0
                CompletedSessions   = 0
                FailedSessions      = 0
                UnknownSessions     = 0
                AvgSessionSeconds   = 0.0
                MaxSessionSeconds   = 0.0
                _DurationTotalSec   = 0.0
                _DurationSamples    = 0
            }
        }
        $m = $map[$key]
        $m.SessionRows++

        $outcome = [string](Get-DeepFirstProp -Obj $row -Names @('lastSessionOutcome', 'sessionOutcome', 'outcome', 'status'))
        $o = $outcome.ToLowerInvariant()
        if ($o -match 'resolved|success|succeeded|completed|ok') {
            $m.CompletedSessions++
        }
        elseif ($o -match 'abandoned|fail|error|timeout|cancel|exception') {
            $m.FailedSessions++
        }
        else {
            $m.UnknownSessions++
        }

        $startV = [string](Get-DeepFirstProp -Obj $row -Names @('startTime', 'starttime', 'start', 'conversationStartTime'))
        $endV = [string](Get-DeepFirstProp -Obj $row -Names @('endTime', 'endtime', 'end', 'conversationEndTime'))
        if ($startV -and $endV) {
            try {
                $startDt = [datetime]::Parse($startV).ToUniversalTime()
                $endDt = [datetime]::Parse($endV).ToUniversalTime()
                $sec = ($endDt - $startDt).TotalSeconds
                if ($sec -ge 0 -and $sec -le 604800) {
                    $m._DurationTotalSec += [double]$sec
                    $m._DurationSamples++
                    if ($sec -gt $m.MaxSessionSeconds) {
                        $m.MaxSessionSeconds = [double][math]::Round($sec, 2)
                    }
                }
            }
            catch {}
        }
    }

    foreach ($k in $map.Keys) {
        $m = $map[$k]
        if ($m._DurationSamples -gt 0) {
            $m.AvgSessionSeconds = [double][math]::Round(($m._DurationTotalSec / $m._DurationSamples), 2)
        }
        $null = $m.Remove('_DurationTotalSec')
        $null = $m.Remove('_DurationSamples')
    }

    $result.Success = $true
    $result.Status = 'Used'
    $clipNote = if ($fromClipped) { "; clippedStartToLast29Days=true" } else { "" }
    $result.Detail = "PVA sessionwindows rows: $(@($payloadRows).Count)$clipNote"
    $result.TotalRows = @($payloadRows).Count
    $result.MetricsByBotId = $map
    return [pscustomobject]$result
}

function Get-MonitorAnalyticsMetrics {
    param(
        [string]$GatewayUrl,
        [string]$InstanceUrl,
        [string]$EnvironmentId,
        [string]$BotId,
        [string]$BotCreateDateUtc,
        [string]$FromUtc,
        [string]$ToUtc,
        [switch]$UseAzCli,
        [string]$PvaAudience
    )

    $result = [ordered]@{
        Success             = $false
        Status              = 'Unavailable'
        Detail              = ''
        TotalSessions       = 0
        Resolved            = 0
        Abandoned           = 0
        Escalated           = 0
        ExplorationSessions = 0
    }

    if (-not $UseAzCli) { $result.Detail = 'Monitor analytics requires -UseAzCli.'; return [pscustomobject]$result }
    if ([string]::IsNullOrWhiteSpace($GatewayUrl) -or [string]::IsNullOrWhiteSpace($BotId)) { $result.Detail = 'Missing gateway URL or bot id.'; return [pscustomobject]$result }

    $tenantId = (az account show --query tenantId -o tsv)
    if (-not $tenantId) { $result.Detail = 'Could not resolve tenant id.'; return [pscustomobject]$result }

    $orgId = $null
    try {
        $dvHeaders = Get-DataverseAuthHeaders -InstanceUrl $InstanceUrl -UseAzCli:$UseAzCli
        $who = Invoke-RestMethod -Method Get -Uri ($InstanceUrl.TrimEnd('/') + '/api/data/v9.2/WhoAmI') -Headers $dvHeaders
        $orgId = [string]$who.OrganizationId
    }
    catch {
        $result.Detail = "Could not resolve organization id: $($_.Exception.Message)"
        return [pscustomobject]$result
    }

    $gateway = $GatewayUrl.TrimEnd('/')
    $envCompact = ($EnvironmentId -replace '-', '').ToLowerInvariant()
    $envPrefix = $envCompact
    $envShard = '0f'
    if ($envCompact.Length -gt 2) {
        $envPrefix = $envCompact.Substring(0, $envCompact.Length - 2)
        $envShard = $envCompact.Substring($envCompact.Length - 2)
    }
    $envApiBase = "https://$envPrefix.$envShard.environment.api.powerplatform.com"
    $start = [System.Uri]::EscapeDataString(([datetime]::Parse($FromUtc).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.000Z')))
    $end = [System.Uri]::EscapeDataString(([datetime]::Parse($ToUtc).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.000Z')))
    $createDate = $BotCreateDateUtc
    if ([string]::IsNullOrWhiteSpace($createDate)) { $createDate = $FromUtc }
    try { $createDate = [datetime]::Parse($createDate).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.000Z') } catch {}
    $createDateEsc = [System.Uri]::EscapeDataString($createDate)

    $summaryUri = "$gateway/api/botmanagement/v1/analytics/bots/$BotId/summary?utcStartTime=$start&utcEndTime=$end&botCreateDate=$createDateEsc&getKnowledgePerRequests=true&botAuthenticationMode=Integrated"
    $overviewUri = "$gateway/api/botmanagement/v1/analytics/bots/$BotId/overview?utcStartTime=$start&utcEndTime=$end&botCreateDate=$createDateEsc"
    $sessionsUri = "$envApiBase/powervirtualagents/bots/$BotId/analyticsapi/exploration/sessions?api-version=1&utcStartTime=$start&utcEndTime=$end&botCreateDate=$createDateEsc&enableTieredDataRead=true"

    $summaryResp = $null
    $overviewResp = $null
    $sessionsResp = $null
    $attemptErrors = New-Object System.Collections.Generic.List[string]
    foreach ($resource in @($PvaAudience, 'https://api.powerplatform.com')) {
        try {
            $token = az account get-access-token --resource $resource --query accessToken -o tsv
            if (-not $token) { continue }
            $headers = @{
                Authorization             = "Bearer $token"
                Accept                    = 'application/json'
                'x-cci-applicationsource' = 'Web'
                'x-ms-user-agent'         = 'PVA-Portal/1.0.0 (Web; ReactNative: false)'
                'x-cci-tenantid'          = $tenantId
                'x-cci-bapenvironmentid'  = $EnvironmentId
                'x-cci-organizationid'    = $orgId
                'x-cci-cdsbotid'          = [string]$BotId
                'x-ms-client-session-id'  = [guid]::NewGuid().ToString()
            }
            try { $summaryResp = Invoke-RestMethod -Method Get -Uri $summaryUri -Headers $headers } catch { $attemptErrors.Add("summary($resource): " + (Get-ErrorText -ErrorRecord $_)) | Out-Null }
            try { $overviewResp = Invoke-RestMethod -Method Get -Uri $overviewUri -Headers $headers } catch { $attemptErrors.Add("overview($resource): " + (Get-ErrorText -ErrorRecord $_)) | Out-Null }
            try { $sessionsResp = Invoke-RestMethod -Method Get -Uri $sessionsUri -Headers $headers } catch { $attemptErrors.Add("sessions($resource): " + (Get-ErrorText -ErrorRecord $_)) | Out-Null }
            if ($summaryResp -or $overviewResp -or $sessionsResp) { break }
        }
        catch {
            $attemptErrors.Add("token($resource): " + $_.Exception.Message) | Out-Null
        }
    }

    if (-not $summaryResp -and -not $overviewResp -and -not $sessionsResp) {
        $result.Status = 'Unavailable'
        $result.Detail = ($attemptErrors.ToArray() -join ' | ')
        return [pscustomobject]$result
    }

    function Convert-MonitorMetricToInt {
        param([object]$Value)
        if ($null -eq $Value) { return 0 }
        if ($Value -is [string]) {
            $n = 0
            if ([int]::TryParse($Value, [ref]$n)) { return $n }
            return 0
        }
        if ($Value.GetType().IsPrimitive) { return [int]$Value }
        if ($Value -is [psobject] -and $Value.PSObject.Properties.Name -contains 'value') {
            $n = 0
            if ([int]::TryParse([string]$Value.value, [ref]$n)) { return $n }
        }
        return 0
    }

    $totalSessions = Convert-MonitorMetricToInt -Value (Get-DeepFirstProp -Obj $summaryResp -Names @('totalSessions'))
    if ($totalSessions -le 0 -and $overviewResp) {
        $totalSessions = Convert-MonitorMetricToInt -Value (Get-DeepFirstProp -Obj $overviewResp -Names @('totalSessions'))
    }
    $resolved = Convert-MonitorMetricToInt -Value (Get-DeepFirstProp -Obj $summaryResp -Names @('resolved'))
    $abandoned = Convert-MonitorMetricToInt -Value (Get-DeepFirstProp -Obj $summaryResp -Names @('abandoned'))
    $escalated = Convert-MonitorMetricToInt -Value (Get-DeepFirstProp -Obj $summaryResp -Names @('escalated'))
    $explorationSessions = 0
    if ($sessionsResp) {
        $explorationSessions = [int](Get-DeepFirstProp -Obj $sessionsResp -Names @('totalItems', 'count'))
        if ($explorationSessions -le 0 -and ($sessionsResp.PSObject.Properties.Name -contains 'sessions')) {
            $explorationSessions = @($sessionsResp.sessions).Count
        }
    }

    $result.Success = $true
    $result.Status = 'Used'
    $result.TotalSessions = $totalSessions
    $result.Resolved = $resolved
    $result.Abandoned = $abandoned
    $result.Escalated = $escalated
    $result.ExplorationSessions = $explorationSessions
    $result.Detail = 'Monitor analytics captured.'
    return [pscustomobject]$result
}

$window = Resolve-DateWindow -Range $Range -StartDate $StartDate -EndDate $EndDate

if ($UseAzCli) {
    Ensure-AzCli -AutoInstallPrerequisites:$AutoInstallPrerequisites
    [void](Confirm-AzContext `
            -ExpectedAzUser $ExpectedAzUser `
            -ExpectedAzTenantId $ExpectedAzTenantId `
            -AzSubscriptionId $AzSubscriptionId `
            -AzSubscriptionName $AzSubscriptionName `
            -AutoInstallPrerequisites:$AutoInstallPrerequisites `
            -SkipAzLoginConfirmation:$SkipAzLoginConfirmation)
}

$token = Get-AccessTokenInternal -AccessToken $AccessToken -UseAzCli:$UseAzCli -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret
$headers = New-AuthHeader -Token $token

if ($Top -gt 1100) {
    Write-Warning "Top value $Top is above API limit 1100. Using 1100."
    $Top = 1100
}

$envUri = "$ApiBaseUrl/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments?api-version=$EnvironmentsApiVersion&`$top=$Top"
$environmentsResponse = Invoke-PpApiGet -Uri $envUri -Headers $headers
$environments = @($environmentsResponse)

if ($EnvironmentIds -and $EnvironmentIds.Count -gt 0) {
    $set = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $EnvironmentIds | ForEach-Object { [void]$set.Add($_) }
    $environments = $environments | Where-Object {
        $eid = Get-FirstProp -Obj $_ -Names @('name', 'id', 'environmentId')
        $set.Contains([string]$eid)
    }
}

if ($EnvironmentNames -and $EnvironmentNames.Count -gt 0) {
    $set = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $EnvironmentNames | ForEach-Object { [void]$set.Add($_) }
    $environments = $environments | Where-Object {
        $n = Get-FirstProp -Obj $_ -Names @('displayName', 'name')
        $set.Contains([string]$n)
    }
}

$rows = New-Object System.Collections.Generic.List[object]
$debugRows = New-Object System.Collections.Generic.List[object]
$inventoryTotalAgents = 0
$inventoryStandardAgents = 0
$inventoryGhcpAgents = 0

foreach ($env in $environments) {
    $envId = [string](Get-FirstProp -Obj $env -Names @('name', 'id', 'environmentId'))
    $envName = [string](Get-DeepFirstProp -Obj $env -Names @('displayName'))
    if ([string]::IsNullOrWhiteSpace($envName)) {
        $envName = [string](Get-FirstProp -Obj $env -Names @('displayName', 'name'))
    }
    if (-not $envId) { continue }

    $agentSource = "Dataverse"
    $agents = @()
    $dvInstanceUrl = $null
    $dvInteractionMetrics = $null
    $pvaSessionMetrics = $null
    $pvaGatewayUrl = $null
    $debugRows.Add([pscustomobject]@{
            EnvironmentId   = $envId
            EnvironmentName = $envName
            Stage           = 'AgentList'
            Status          = 'Skipped'
            Detail          = 'BAP AgentList API path disabled; using Dataverse bot list only.'
        })

    try {
        $dvAgents = Get-DataverseAgents -EnvironmentId $envId -EnvironmentName $envName -ApiBaseUrl $ApiBaseUrl -BapHeaders $headers -UseAzCli:$UseAzCli
        if ($dvAgents.Success) {
            $dvInstanceUrl = $dvAgents.InstanceUrl
            $dvAgentCount = @($dvAgents.Agents).Count
            $debugRows.Add([pscustomobject]@{
                    EnvironmentId   = $envId
                    EnvironmentName = $envName
                    Stage           = 'AgentListFallback'
                    Status          = 'Used'
                    Detail          = "Dataverse bots returned $dvAgentCount agents."
                })

            if ($dvAgentCount -gt 0) {
                $agents = @($dvAgents.Agents)
            }

            if ($dvInstanceUrl) {
                $dvInteractionMetrics = Get-DataverseInteractionMetrics -InstanceUrl $dvInstanceUrl -FromUtc $window.From -ToUtc $window.To -UseAzCli:$UseAzCli
                if ($IncludePvaSessionTelemetry -or $IncludeMonitorAnalytics) {
                    try {
                        $pvaGatewayUrl = Get-PvaGatewayUrl -EnvironmentId $envId -ApiBaseUrl $ApiBaseUrl -BapHeaders $headers
                    }
                    catch {}
                }
                $debugRows.Add([pscustomobject]@{
                        EnvironmentId   = $envId
                        EnvironmentName = $envName
                        Stage           = 'DataverseInteraction'
                        Status          = 'Used'
                        Detail          = "Interaction rows in window: $($dvInteractionMetrics.TotalInteractionRows)"
                    })
            }
        }
        else {
            $debugRows.Add([pscustomobject]@{
                    EnvironmentId   = $envId
                    EnvironmentName = $envName
                    Stage           = 'AgentListFallback'
                    Status          = 'Unavailable'
                    Detail          = $dvAgents.ErrorText
                })
        }
    }
    catch {
        $debugRows.Add([pscustomobject]@{
                EnvironmentId   = $envId
                EnvironmentName = $envName
                Stage           = 'AgentListFallback'
                Status          = 'Error'
                Detail          = (Get-ErrorText -ErrorRecord $_)
            })
    }

    if ($IncludePvaSessionTelemetry -and $agents.Count -gt 0 -and $dvInstanceUrl -and $pvaGatewayUrl) {
        try {
            $pvaSessionMetrics = Get-PvaSessionWindowMetrics `
                -GatewayUrl $pvaGatewayUrl `
                -InstanceUrl $dvInstanceUrl `
                -EnvironmentId $envId `
                -BotIds @($agents | ForEach-Object { $_.AgentId }) `
                -FromUtc $window.From `
                -ToUtc $window.To `
                -UseAzCli:$UseAzCli `
                -PvaAudience $PvaAudience `
                -PvaRoutingHeaderNames $PvaRoutingHeaderNames `
                -PvaRoutingHeaderValues $PvaRoutingHeaderValues

            $debugRows.Add([pscustomobject]@{
                    EnvironmentId   = $envId
                    EnvironmentName = $envName
                    Stage           = 'PvaSessionTelemetry'
                    Status          = $pvaSessionMetrics.Status
                    Detail          = $pvaSessionMetrics.Detail
                })
        }
        catch {
            $debugRows.Add([pscustomobject]@{
                    EnvironmentId   = $envId
                    EnvironmentName = $envName
                    Stage           = 'PvaSessionTelemetry'
                    Status          = 'Error'
                    Detail          = (Get-ErrorText -ErrorRecord $_)
                })
        }
    }

    foreach ($a in $agents) {
        if (-not $a.AgentId) { continue }
        $inventoryTotalAgents++
        if (Is-GhcpAgent -Agent $a) { $inventoryGhcpAgents++ } else { $inventoryStandardAgents++ }
    }

    foreach ($agent in $agents) {
        if (-not $agent.AgentId -or -not $agent.AgentName) { continue }
        if ($ExcludeGhcpAgents -and (Is-GhcpAgent -Agent $agent)) { continue }

        $metricRows = @()
        $metricsAvailable = $false
        if ($agentSource -eq "BAP") {
            $metricsTry = Try-ApiCandidates -BaseUrl $ApiBaseUrl -PathCandidates $AgentMetricsPathCandidates -Headers $headers -Tokens @{
                envId   = $envId
                agentId = $agent.AgentId
                from    = $window.From
                to      = $window.To
            }
            if ($metricsTry.Success) {
                $metricRows = Normalize-MetricsRows -MetricsResponse $metricsTry.Data
                $metricsAvailable = $true
            }
            else {
                $debugRows.Add([pscustomobject]@{
                        EnvironmentId   = $envId
                        EnvironmentName = $envName
                        AgentId         = $agent.AgentId
                        AgentName       = $agent.AgentName
                        Stage           = 'Metrics'
                        Status          = 'Missing'
                        Detail          = $metricsTry.ErrorText
                        Attempts        = $metricsTry.Attempts
                    })
            }
        }

        $successes = 0.0
        $failures = 0.0
        $runs = 0.0
        $otherRuns = 0.0
        $completedRuns = 0.0
        $terminalFailedRuns = 0.0
        $partialFailedRuns = 0.0
        $workingNoOutcomeRuns = 0.0
        $noOutcomeRuns = 0.0
        $errorTaggedRuns = 0.0
        $inferredSuccessRuns = 0.0
        $inferredFailedRuns = 0.0
        $unknownOutcomeRuns = 0.0
        $missingSessionInfoRuns = 0.0
        $missingSessionOutcomeRuns = 0.0
        $topErrorCode = $null
        $topErrorCodeCount = 0.0
        $avgCycleSeconds = 0.0
        $maxCycleSeconds = 0.0
        $p95SessionSeconds = 0.0
        $lastConversationStartUtc = $null
        $lastConversationEndUtc = $null
        $lastObservedStep = $null
        $lastObservedOutcome = $null
        $lastObservedReason = $null
        $pvaSessionRuns = 0.0
        $pvaCompletedSessions = 0.0
        $pvaFailedSessions = 0.0
        $pvaUnknownSessions = 0.0
        $pvaAvgSessionSeconds = 0.0
        $pvaMaxSessionSeconds = 0.0
        $activityTotalRuns = 0.0
        $activityCompletedRuns = 0.0
        $activityFailedRuns = 0.0
        $activityPartialFailedRuns = 0.0
        $activityUnresolvedRuns = 0.0
        $monitorApiStatus = 'Unavailable'
        $monitorApiDetail = ''
        $monitorApiTotalSessions = 0.0
        $monitorApiResolved = 0.0
        $monitorApiAbandoned = 0.0
        $monitorApiEscalated = 0.0
        $monitorApiExplorationSessions = 0.0
        $abandonRatePercent = 0.0
        $resolutionRatePercent = 0.0
        $lowPerfScore = 0.0
        $isLowPerforming = $false
        $decidedRuns = 0.0
        $uiStatus = 'NoTelemetry'
        if ($metricsAvailable) {
            $successes = Get-MetricSum -Rows $metricRows -FieldCandidates @('successfulSessions', 'successCount', 'successfulConversations', 'successes')
            $failures = Get-MetricSum -Rows $metricRows -FieldCandidates @('failedSessions', 'failureCount', 'failedConversations', 'failures')
            $runs = Get-MetricSum -Rows $metricRows -FieldCandidates @('totalSessions', 'conversationCount', 'totalRuns', 'runs', 'requests')
            if ($runs -le 0) {
                $runs = $successes + $failures
            }
            $completedRuns = $successes
            $terminalFailedRuns = $failures
        }
        elseif ($dvInteractionMetrics) {
            $key = $agent.AgentId.Trim().ToLowerInvariant()
            if ($dvInteractionMetrics.MetricsByName.ContainsKey($key)) {
                $m = $dvInteractionMetrics.MetricsByName[$key]
                $runs = [double]$m.TotalRuns
                $hasRawActivityMetrics = $false
                if ($m -is [System.Collections.IDictionary]) {
                    $hasRawActivityMetrics = $m.Contains('RawActivityTotalRuns')
                }
                elseif ($m.PSObject.Properties.Name -contains 'RawActivityTotalRuns') {
                    $hasRawActivityMetrics = $true
                }
                if ($hasRawActivityMetrics) {
                    $activityTotalRuns = [double]$m.RawActivityTotalRuns
                }
                else {
                    $activityTotalRuns = [double]$m.ActivityTotalRuns
                }
                $completedRuns = [double]$m.CompletedRuns
                $terminalFailedRuns = [double]$m.FailedRuns
                $partialFailedRuns = [double]$m.PartialFailedRuns
                $workingNoOutcomeRuns = [double]$m.WorkingNoOutcomeRuns
                $noOutcomeRuns = [double]$m.NoOutcomeRuns
                $errorTaggedRuns = [double]$m.ErrorTaggedRuns
                $inferredSuccessRuns = [double]$m.InferredSuccessRuns
                $inferredFailedRuns = [double]$m.InferredFailedRuns
                $unknownOutcomeRuns = [double]$m.UnknownOutcomeRuns
                $missingSessionInfoRuns = [double]$m.MissingSessionInfoRuns
                $missingSessionOutcomeRuns = [double]$m.MissingSessionOutcomeRuns
                if ($hasRawActivityMetrics) {
                    $activityCompletedRuns = [double]$m.RawActivityCompletedRuns
                    $activityFailedRuns = [double]$m.RawActivityFailedRuns
                    $activityPartialFailedRuns = [double]$m.RawActivityPartialFailedRuns
                    $activityUnresolvedRuns = [double]$m.RawActivityUnresolvedRuns
                }
                else {
                    $activityCompletedRuns = [double]$m.ActivityCompletedRuns
                    $activityFailedRuns = [double]$m.ActivityFailedRuns
                    $activityPartialFailedRuns = [double]$m.ActivityPartialFailedRuns
                    $activityUnresolvedRuns = [double]$m.ActivityUnresolvedRuns
                }
                $topErrorCode = $m.TopErrorCode
                $topErrorCodeCount = [double]$m.TopErrorCodeCount
                $avgCycleSeconds = [double]$m.AvgCycleSeconds
                $p95SessionSeconds = [double]$m.P95CycleSeconds
                $maxCycleSeconds = [double]$m.MaxCycleSeconds
                $lastConversationStartUtc = $m.LastConversationStartUtc
                $lastConversationEndUtc = $m.LastConversationEndUtc
                $lastObservedStep = $m.LastObservedStep
                $lastObservedOutcome = $m.LastObservedOutcome
                $lastObservedReason = $m.LastObservedReason
                $successes = $completedRuns
                $failures = $terminalFailedRuns + $partialFailedRuns
                $otherRuns = [double]$m.OtherRuns
                $metricsAvailable = $runs -gt 0
            }
        }

        if ($pvaSessionMetrics -and $pvaSessionMetrics.Success) {
            $pvaKey = $agent.AgentId.Trim().ToLowerInvariant()
            if ($pvaSessionMetrics.MetricsByBotId.ContainsKey($pvaKey)) {
                $pm = $pvaSessionMetrics.MetricsByBotId[$pvaKey]
                $pvaSessionRuns = [double]$pm.SessionRows
                $pvaCompletedSessions = [double]$pm.CompletedSessions
                $pvaFailedSessions = [double]$pm.FailedSessions
                $pvaUnknownSessions = [double]$pm.UnknownSessions
                $pvaAvgSessionSeconds = [double]$pm.AvgSessionSeconds
                $pvaMaxSessionSeconds = [double]$pm.MaxSessionSeconds
                if ($avgCycleSeconds -le 0 -and $pvaAvgSessionSeconds -gt 0) {
                    $avgCycleSeconds = $pvaAvgSessionSeconds
                }
                if ($maxCycleSeconds -le 0 -and $pvaMaxSessionSeconds -gt 0) {
                    $maxCycleSeconds = $pvaMaxSessionSeconds
                }
            }
        }

        if ($IncludeMonitorAnalytics -and $dvInstanceUrl -and $pvaGatewayUrl) {
            try {
                $botCreatedOn = $null
                if ($agent.Raw -and $agent.Raw.PSObject.Properties.Name -contains 'createdon') {
                    $botCreatedOn = [string]$agent.Raw.createdon
                }
                $monitor = Get-MonitorAnalyticsMetrics `
                    -GatewayUrl $pvaGatewayUrl `
                    -InstanceUrl $dvInstanceUrl `
                    -EnvironmentId $envId `
                    -BotId $agent.AgentId `
                    -BotCreateDateUtc $botCreatedOn `
                    -FromUtc $window.From `
                    -ToUtc $window.To `
                    -UseAzCli:$UseAzCli `
                    -PvaAudience $PvaAudience

                $monitorApiStatus = $monitor.Status
                $monitorApiDetail = [string]$monitor.Detail
                if ($monitor.Success) {
                    $monitorApiTotalSessions = [double]$monitor.TotalSessions
                    $monitorApiResolved = [double]$monitor.Resolved
                    $monitorApiAbandoned = [double]$monitor.Abandoned
                    $monitorApiEscalated = [double]$monitor.Escalated
                    $monitorApiExplorationSessions = [double]$monitor.ExplorationSessions
                    if ($runs -le 0 -and $monitorApiTotalSessions -gt 0) {
                        $runs = $monitorApiTotalSessions
                        $completedRuns = $monitorApiResolved
                        $terminalFailedRuns = $monitorApiAbandoned + $monitorApiEscalated
                        $successes = $completedRuns
                        $failures = $terminalFailedRuns
                        $metricsAvailable = $true
                    }
                }
                else {
                    $debugRows.Add([pscustomobject]@{
                            EnvironmentId   = $envId
                            EnvironmentName = $envName
                            AgentId         = $agent.AgentId
                            AgentName       = $agent.AgentName
                            Stage           = 'MonitorAnalytics'
                            Status          = $monitorApiStatus
                            Detail          = $monitorApiDetail
                        })
                }
            }
            catch {
                $monitorApiStatus = 'Error'
                $monitorApiDetail = (Get-ErrorText -ErrorRecord $_)
                $debugRows.Add([pscustomobject]@{
                        EnvironmentId   = $envId
                        EnvironmentName = $envName
                        AgentId         = $agent.AgentId
                        AgentName       = $agent.AgentName
                        Stage           = 'MonitorAnalytics'
                        Status          = 'Error'
                        Detail          = $monitorApiDetail
                    })
            }
        }

        $avgLatencyMs = Get-MetricSum -Rows $metricRows -FieldCandidates @('averageResponseTimeMs', 'avgLatencyMs', 'latencyMs')
        if ($metricRows.Count -gt 0 -and $avgLatencyMs -gt 0) {
            $avgLatencyMs = [math]::Round($avgLatencyMs / $metricRows.Count, 2)
        }

        $uniqueUsers = Get-MetricSum -Rows $metricRows -FieldCandidates @('activeUsers', 'uniqueUsers', 'users')

        $topicsCount = $null
        $toolsCount = $null
        $connectorsCount = $null
        $knowledgeSourcesCount = $null
        $topicsUsed = ''
        $toolsUsed = ''
        $connectorsUsed = ''
        $knowledgeSourcesUsed = ''
        $failedEvidenceSamples = @()
        $activityEvidenceSamples = @()
        $topErrorCodes = ''
        $errorCodeCounts = $null
        $topFailedToolName = ''
        $topFailedStepName = ''

        if ($dvInteractionMetrics) {
            $key = $agent.AgentId.Trim().ToLowerInvariant()
            if ($dvInteractionMetrics.MetricsByName.ContainsKey($key)) {
                $m2 = $dvInteractionMetrics.MetricsByName[$key]
                $topicsUsed = [string]$m2.TopicHints
                $toolsUsed = [string]$m2.ToolHints
                $connectorsUsed = [string]$m2.ConnectorHints
                $failedEvidenceSamples = @($m2.FailedEvidenceSamples)
                $activityEvidenceSamples = @($m2.ActivityEvidenceSamples)
                $topErrorCodes = [string]$m2.TopErrorCodes
                $topFailedToolName = [string]$m2.TopFailedToolName
                $topFailedStepName = [string]$m2.TopFailedStepName
                if ($m2.PSObject.Properties.Name -contains 'ErrorCodeCounts' -and $m2.ErrorCodeCounts) {
                    $errorCodePairs = [ordered]@{}
                    if ($m2.ErrorCodeCounts -is [System.Collections.IDictionary]) {
                        foreach ($kObj in $m2.ErrorCodeCounts.Keys) {
                            $k = [string]$kObj
                            if (-not [string]::IsNullOrWhiteSpace($k)) {
                                $errorCodePairs[$k] = [int]$m2.ErrorCodeCounts[$kObj]
                            }
                        }
                    }
                    elseif ($m2.ErrorCodeCounts.PSObject -and $m2.ErrorCodeCounts.PSObject.Properties) {
                        foreach ($p in $m2.ErrorCodeCounts.PSObject.Properties) {
                            $k = [string]$p.Name
                            if (-not [string]::IsNullOrWhiteSpace($k)) {
                                $errorCodePairs[$k] = [int]$p.Value
                            }
                        }
                    }
                    if ($errorCodePairs.Count -gt 0) {
                        $errorCodeCounts = [pscustomobject]$errorCodePairs
                    }
                }
                if (-not [string]::IsNullOrWhiteSpace($topicsUsed)) {
                    $topicsCount = @($topicsUsed.Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ }).Count
                }
                if (-not [string]::IsNullOrWhiteSpace($toolsUsed)) {
                    $toolsCount = @($toolsUsed.Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ }).Count
                }
                if (-not [string]::IsNullOrWhiteSpace($connectorsUsed)) {
                    $connectorsCount = @($connectorsUsed.Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ }).Count
                }
            }
        }

        if ($IncludeComponents) {
            $topicsTry = Try-ApiCandidates -BaseUrl $ApiBaseUrl -PathCandidates $TopicsPathCandidates -Headers $headers -Tokens @{
                envId   = $envId
                agentId = $agent.AgentId
            }
            if ($topicsTry.Success) {
                $topicsCount = @($topicsTry.Data).Count
                $topicNames = @($topicsTry.Data | ForEach-Object {
                        [string](Get-FirstProp -Obj $_ -Names @('displayName', 'name', 'topicName', 'id'))
                    } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -First 12)
                if ($topicNames.Count -gt 0) { $topicsUsed = $topicNames -join '; ' }
            }

            $toolsTry = Try-ApiCandidates -BaseUrl $ApiBaseUrl -PathCandidates $ToolsPathCandidates -Headers $headers -Tokens @{
                envId   = $envId
                agentId = $agent.AgentId
            }
            if ($toolsTry.Success) {
                $toolsCount = @($toolsTry.Data).Count
                $connectorNames = New-Object System.Collections.Generic.List[string]
                $toolNames = @($toolsTry.Data | ForEach-Object {
                        $toolObj = $_
                        $connectorName = [string](Get-DeepFirstProp -Obj $toolObj -Names @('connectorName', 'connector', 'apiName', 'connectionName'))
                        if (-not [string]::IsNullOrWhiteSpace($connectorName)) { $connectorNames.Add($connectorName) | Out-Null }
                        [string](Get-FirstProp -Obj $toolObj -Names @('displayName', 'name', 'title', 'id'))
                    } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -First 12)
                if ($toolNames.Count -gt 0) { $toolsUsed = $toolNames -join '; ' }
                $connectorDistinct = @($connectorNames | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
                $connectorsCount = $connectorDistinct.Count
                if ($connectorDistinct.Count -gt 0) { $connectorsUsed = @($connectorDistinct | Select-Object -First 12) -join '; ' }
            }
        }

        if ($agent.Raw -and $agent.Raw.PSObject.Properties.Name -contains 'configuration') {
            $cfgHints = Get-ConfigHints -ConfigurationText ([string]$agent.Raw.configuration)
            if ([string]::IsNullOrWhiteSpace($toolsUsed) -and $cfgHints.Tools.Count -gt 0) {
                $toolsUsed = ($cfgHints.Tools -join '; ')
                $toolsCount = $cfgHints.Tools.Count
            }
            if ([string]::IsNullOrWhiteSpace($connectorsUsed) -and $cfgHints.Connectors.Count -gt 0) {
                $connectorsUsed = ($cfgHints.Connectors -join '; ')
                $connectorsCount = $cfgHints.Connectors.Count
            }
            if ([string]::IsNullOrWhiteSpace($knowledgeSourcesUsed) -and $cfgHints.Knowledge.Count -gt 0) {
                $knowledgeSourcesUsed = ($cfgHints.Knowledge -join '; ')
                $knowledgeSourcesCount = $cfgHints.Knowledge.Count
            }
        }

        $successRate = 0.0
        $failureRate = 0.0
        $unresolvedRate = 0.0
        $activityDecidedRuns = 0.0
        $activityNoUserTurnRuns = 0.0
        $activitySuccessRate = 0.0
        $activityFailureRate = 0.0
        $activityUnresolvedRate = 0.0
        $activityDisplayTotalRuns = 0.0
        $activityDisplayDecidedRuns = 0.0
        $activityDisplayCompletedRuns = 0.0
        $activityDisplayFailedRuns = 0.0
        $activityDisplayPartialFailedRuns = 0.0
        $activityDisplayUnresolvedRuns = 0.0
        $activityDisplayNoUserTurnRuns = 0.0
        $activityDisplaySuccessRate = 0.0
        $activityDisplayFailureRate = 0.0
        $activityDisplayUnresolvedRate = 0.0
        $noOutcomeRate = 0.0
        $lowPerfReason = "no-metrics"
        $candidateScore = 0
        $isGoodCandidate = $false
        $performanceStatus = "NoMetrics"
        $effectiveFailures = 0.0
        $decidedRuns = 0.0
        $unresolvedRunsTotal = 0.0
        $rateDenominator = 0.0
        $estimatedTotalCycleSeconds = 0.0
        if ($runs -gt 0) {
            $effectiveFailures = $terminalFailedRuns + $partialFailedRuns + $inferredFailedRuns
            $rateDenominator = $completedRuns + $effectiveFailures + $noOutcomeRuns + $workingNoOutcomeRuns
            $decidedRuns = $completedRuns + $effectiveFailures
            if ($decidedRuns -gt 0) {
                $successRate = [math]::Round(($completedRuns / $decidedRuns) * 100.0, 2)
                $failureRate = [math]::Round(($effectiveFailures / $decidedRuns) * 100.0, 2)
            }
            $unresolvedRunsTotal = $noOutcomeRuns + $workingNoOutcomeRuns
            if ($runs -gt 0) {
                $unresolvedRate = [math]::Round(($unresolvedRunsTotal / $runs) * 100.0, 2)
            }
            $noOutcomeRate = [math]::Round((($noOutcomeRuns + $workingNoOutcomeRuns) / $runs) * 100.0, 2)
            $estimatedTotalCycleSeconds = [math]::Round(($avgCycleSeconds * $runs), 2)
        }
        $activityDecidedRuns = $activityCompletedRuns + $activityFailedRuns + $activityPartialFailedRuns
        if ($activityTotalRuns -gt 0) {
            $activityNoUserTurnRuns = [math]::Max(0, $activityTotalRuns - $activityDecidedRuns - $activityUnresolvedRuns)
            if ($activityDecidedRuns -gt 0) {
                $activitySuccessRate = [math]::Round(($activityCompletedRuns / $activityDecidedRuns) * 100.0, 2)
                $activityFailureRate = [math]::Round((($activityFailedRuns + $activityPartialFailedRuns) / $activityDecidedRuns) * 100.0, 2)
            }
            $activityUnresolvedRate = [math]::Round(($activityUnresolvedRuns / $activityTotalRuns) * 100.0, 2)
        }

        # Activity view should represent raw/non-sessionized behavior.
        # Prefer monitor analytics totals when available; otherwise use transcript-derived activity counts.
        $activityDisplayTotalRuns = $activityTotalRuns
        $activityDisplayCompletedRuns = $activityCompletedRuns
        $activityDisplayFailedRuns = $activityFailedRuns
        $activityDisplayPartialFailedRuns = $activityPartialFailedRuns
        $activityDisplayUnresolvedRuns = $activityUnresolvedRuns
        $activityDisplayDecidedRuns = $activityDecidedRuns
        $activityDisplayNoUserTurnRuns = $activityNoUserTurnRuns
        $activityDisplaySuccessRate = $activitySuccessRate
        $activityDisplayFailureRate = $activityFailureRate
        $activityDisplayUnresolvedRate = $activityUnresolvedRate

        if ($activityDisplayTotalRuns -le 0 -and $monitorApiStatus -eq 'Used' -and $monitorApiTotalSessions -gt 0) {
            $activityDisplayTotalRuns = $monitorApiTotalSessions
            $activityDisplayCompletedRuns = $monitorApiResolved
            $activityDisplayFailedRuns = $monitorApiAbandoned + $monitorApiEscalated
            $activityDisplayPartialFailedRuns = 0
            $activityDisplayDecidedRuns = $activityDisplayCompletedRuns + $activityDisplayFailedRuns
            $activityDisplayUnresolvedRuns = [math]::Max(0, $activityDisplayTotalRuns - $activityDisplayDecidedRuns)
            $activityDisplayNoUserTurnRuns = 0
            if ($activityDisplayDecidedRuns -gt 0) {
                $activityDisplaySuccessRate = [math]::Round(($activityDisplayCompletedRuns / $activityDisplayDecidedRuns) * 100.0, 2)
                $activityDisplayFailureRate = [math]::Round(($activityDisplayFailedRuns / $activityDisplayDecidedRuns) * 100.0, 2)
            }
            else {
                $activityDisplaySuccessRate = 0.0
                $activityDisplayFailureRate = 0.0
            }
            $activityDisplayUnresolvedRate = [math]::Round(($activityDisplayUnresolvedRuns / $activityDisplayTotalRuns) * 100.0, 2)
        }
        if ($metricsAvailable) {
            if ($decidedRuns -le 0) {
                $performanceStatus = 'InsufficientData'
                $isGoodCandidate = $false
                $candidateScore = 0
                $lowPerfReason = 'not-scored'
                $lowPerfScore = 0.0
                $isLowPerforming = $false
            }
            elseif ($decidedRuns -lt $MinRunsForLowPerformance) {
                $performanceStatus = 'InsufficientData'
                $isGoodCandidate = $false
                $candidateScore = 0
                $lowPerfReason = 'low-volume'
                $lowPerfScore = 0.0
                $isLowPerforming = $false
            }
            else {
                if ($decidedRuns -gt 0) {
                    $abandonRatePercent = [math]::Round(($terminalFailedRuns / $decidedRuns) * 100.0, 2)
                    $resolutionRatePercent = [math]::Round(($completedRuns / $decidedRuns) * 100.0, 2)
                }
                if ($monitorApiStatus -eq 'Used' -and $monitorApiTotalSessions -gt 0) {
                    $abandonRatePercent = [math]::Round(($monitorApiAbandoned / $monitorApiTotalSessions) * 100.0, 2)
                    $resolutionRatePercent = [math]::Round(($monitorApiResolved / $monitorApiTotalSessions) * 100.0, 2)
                }
                if ($p95SessionSeconds -le 0 -and $maxCycleSeconds -gt 0) {
                    $p95SessionSeconds = $maxCycleSeconds
                }

                $successBreach = ($successRate -lt $SuccessRateLowThresholdPercent)
                $failureBreach = ($failureRate -ge $FailureRateHighThresholdPercent)
                $sessionUnresolvedBreach = ($unresolvedRate -ge 30.0)
                $healthySuccess = ($successRate -ge $SuccessRateHealthyThresholdPercent)
                $healthyFailure = ($failureRate -lt $FailureRateHealthyThresholdPercent)
                $activityNoTurnRate = if ($activityDisplayTotalRuns -gt 0) { [math]::Round(($activityDisplayNoUserTurnRuns / $activityDisplayTotalRuns) * 100.0, 2) } else { 0.0 }
                $activityFailureBreach = ($activityDisplayDecidedRuns -ge $MinRunsForLowPerformance -and $activityDisplayFailureRate -ge 35.0)
                $activityUnresolvedBreach = ($activityDisplayTotalRuns -ge $MinRunsForLowPerformance -and $activityDisplayUnresolvedRate -ge 30.0)
                $activityNoTurnBreach = ($activityDisplayTotalRuns -ge $MinRunsForLowPerformance -and $activityNoTurnRate -ge 25.0)
                $avgCycleBreach = ($avgCycleSeconds -gt 0 -and $avgCycleSeconds -ge 120.0)
                $maxCycleBreach = ($maxCycleSeconds -gt 0 -and $maxCycleSeconds -ge 300.0)
                $userSecBreach = ($estimatedTotalCycleSeconds -ge 1800.0 -and $runs -ge $MinRunsForLowPerformance)
                $activityRisk = ($activityFailureBreach -or $activityUnresolvedBreach -or $activityNoTurnBreach)
                $sessionRisk = ($successBreach -or $failureBreach -or $sessionUnresolvedBreach)
                $latencyRisk = ($avgCycleBreach -or $maxCycleBreach -or $userSecBreach)
                $errorBase = [math]::Max(1.0, ($activityDisplayFailedRuns + $activityDisplayPartialFailedRuns))
                $topErrorSharePercent = if ($topErrorCodeCount -gt 0) { [math]::Round(($topErrorCodeCount / $errorBase) * 100.0, 2) } else { 0.0 }
                $topErrorDominant = (-not [string]::IsNullOrWhiteSpace($topErrorCode) -and $topErrorCodeCount -ge 5 -and $topErrorSharePercent -ge 20.0)
                # Low-performing must be driven by quality failure signals, not by latency alone.
                $isLowPerforming = ($topErrorDominant -or ($sessionRisk -and $activityRisk))

                $reasonDetails = New-Object System.Collections.Generic.List[string]
                if ($topErrorDominant) { $reasonDetails.Add("top-error=$topErrorCode($topErrorCodeCount x, $topErrorSharePercent%)") | Out-Null }
                if ($successBreach) { $reasonDetails.Add("session-success<${SuccessRateLowThresholdPercent}%($successRate%)") | Out-Null }
                if ($failureBreach) { $reasonDetails.Add("session-failure>=${FailureRateHighThresholdPercent}%($failureRate%)") | Out-Null }
                if ($sessionUnresolvedBreach) { $reasonDetails.Add("session-unresolved>=30%($unresolvedRate%)") | Out-Null }
                if ($activityFailureBreach) { $reasonDetails.Add("activity-failure>=35%($activityDisplayFailureRate%)") | Out-Null }
                if ($activityUnresolvedBreach) { $reasonDetails.Add("activity-unresolved>=30%($activityDisplayUnresolvedRate%)") | Out-Null }
                if ($activityNoTurnBreach) { $reasonDetails.Add("activity-no-user-turn>=25%($activityNoTurnRate%)") | Out-Null }
                if ($avgCycleBreach) { $reasonDetails.Add("avg-cycle>=120s($avgCycleSeconds s)") | Out-Null }
                if ($maxCycleBreach) { $reasonDetails.Add("max-cycle>=300s($maxCycleSeconds s)") | Out-Null }
                if ($userSecBreach) { $reasonDetails.Add("high-user-sec($estimatedTotalCycleSeconds s)") | Out-Null }
                if (-not [string]::IsNullOrWhiteSpace($lastObservedStep)) { $reasonDetails.Add("last-step=$lastObservedStep") | Out-Null }
                if (-not [string]::IsNullOrWhiteSpace($connectorsUsed)) {
                    $firstConnector = @($connectorsUsed.Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -First 1)
                    if ($firstConnector.Count -gt 0) { $reasonDetails.Add("connector=$($firstConnector[0])") | Out-Null }
                }
                $lowPerfReason = if ($reasonDetails.Count -gt 0) { ($reasonDetails.ToArray() -join '; ') } else { 'healthy' }

                $successGapNorm = Get-NormalizedBreach -Actual $successRate -Threshold $SuccessRateLowThresholdPercent -Direction 'low'
                $failureExcessNorm = Get-NormalizedBreach -Actual $failureRate -Threshold $FailureRateHighThresholdPercent -Direction 'high'
                $sessionUnresolvedNorm = Get-NormalizedBreach -Actual $unresolvedRate -Threshold 30.0 -Direction 'high'
                $activityFailureNorm = Get-NormalizedBreach -Actual $activityDisplayFailureRate -Threshold 35.0 -Direction 'high'
                $activityUnresolvedNorm = Get-NormalizedBreach -Actual $activityDisplayUnresolvedRate -Threshold 30.0 -Direction 'high'
                $activityNoTurnNorm = Get-NormalizedBreach -Actual $activityNoTurnRate -Threshold 25.0 -Direction 'high'
                $avgCycleNorm = Get-NormalizedBreach -Actual $avgCycleSeconds -Threshold 120.0 -Direction 'high'
                $maxCycleNorm = Get-NormalizedBreach -Actual $maxCycleSeconds -Threshold 300.0 -Direction 'high'
                $userSecNorm = Get-NormalizedBreach -Actual $estimatedTotalCycleSeconds -Threshold 1800.0 -Direction 'high'

                $lowPerfScore = [math]::Round(
                    ($successGapNorm * 25.0) +
                    ($failureExcessNorm * 20.0) +
                    ($sessionUnresolvedNorm * 12.0) +
                    ($activityFailureNorm * 12.0) +
                    ($activityUnresolvedNorm * 8.0) +
                    ($activityNoTurnNorm * 5.0) +
                    ($avgCycleNorm * 7.0) +
                    ($maxCycleNorm * 6.0) +
                    ($userSecNorm * 5.0), 2)
                if ($topErrorDominant) {
                    $lowPerfScore = [math]::Min(100.0, $lowPerfScore + 10.0)
                }

                if ($runs -ge $MinRunsForLowPerformance) { $candidateScore += 30 }
                if ($successRate -ge 90) { $candidateScore += 30 }
                elseif ($successRate -ge 80) { $candidateScore += 20 }
                if ($failureRate -le 10) { $candidateScore += 20 }
                if ($unresolvedRate -le 20) { $candidateScore += 10 }
                if ($avgCycleSeconds -gt 0 -and $avgCycleSeconds -le 120) { $candidateScore += 20 }

                $isGoodCandidate = $candidateScore -ge 70 -and $lowPerfReason -eq 'healthy'
                if ($isLowPerforming) {
                    $performanceStatus = 'NeedsAttention'
                }
                elseif ($sessionRisk -or $activityRisk -or $latencyRisk) {
                    $performanceStatus = 'Monitor'
                }
                else {
                    if ($healthySuccess -and $healthyFailure) {
                        $performanceStatus = 'Healthy'
                    }
                    else {
                        $performanceStatus = 'Monitor'
                    }
                }
            }
        }

        if ($runs -le 0) {
            $uiStatus = 'NoTelemetry'
        }
        elseif ($decidedRuns -le 0) {
            $uiStatus = 'NotScored'
        }
        elseif ($decidedRuns -lt 3) {
            $uiStatus = 'LowVolume'
        }
        elseif ($isLowPerforming) {
            $uiStatus = 'LowPerforming'
        }
        elseif ($performanceStatus -eq 'Monitor') {
            $uiStatus = 'Monitor'
        }
        else {
            $uiStatus = 'Healthy'
        }

        $rows.Add([pscustomobject]@{
                WindowFrom             = $window.From
                WindowTo               = $window.To
                EnvironmentName        = $agent.EnvironmentName
                EnvironmentId          = $agent.EnvironmentId
                AgentName              = $agent.AgentName
                AgentId                = $agent.AgentId
                AgentType              = $agent.AgentType
                DataSource             = $agentSource
                AgentState             = $agent.AgentState
                TotalRuns              = [int]$runs
                SuccessfulRuns         = [int]$successes
                FailedRuns             = [int]$failures
                DecidedRuns            = [int]$decidedRuns
                SessionTotalRuns       = [int]$runs
                SessionDecidedRuns     = [int]$decidedRuns
                ActivityTotalRuns      = [int]$activityDisplayTotalRuns
                ActivityDecidedRuns    = [int]$activityDisplayDecidedRuns
                ActivityCompletedRuns  = [int]$activityDisplayCompletedRuns
                ActivityFailedRuns     = [int]$activityDisplayFailedRuns
                ActivityPartialFailedRuns = [int]$activityDisplayPartialFailedRuns
                ActivityUnresolvedRuns = [int]$activityDisplayUnresolvedRuns
                ActivityNoUserTurnRuns = [int]$activityDisplayNoUserTurnRuns
                OtherRuns              = [int]$otherRuns
                CompletedRuns          = [int]$completedRuns
                TerminalFailedRuns     = [int]$terminalFailedRuns
                PartialFailedRuns      = [int]$partialFailedRuns
                WorkingNoOutcomeRuns   = [int]$workingNoOutcomeRuns
                NoOutcomeRuns          = [int]$noOutcomeRuns
                ErrorTaggedRuns        = [int]$errorTaggedRuns
                InferredSuccessRuns    = [int]$inferredSuccessRuns
                InferredFailedRuns     = [int]$inferredFailedRuns
                UnknownOutcomeRuns     = [int]$unknownOutcomeRuns
                MissingSessionInfoRuns = [int]$missingSessionInfoRuns
                MissingSessionOutcomeRuns = [int]$missingSessionOutcomeRuns
                TopErrorCode           = $topErrorCode
                TopErrorCodeCount      = [int]$topErrorCodeCount
                TopErrorCodes          = $topErrorCodes
                ErrorCodeCounts        = $errorCodeCounts
                NoOutcomeRatePercent   = $noOutcomeRate
                SuccessRatePercent     = $successRate
                AbandonRatePercent     = $abandonRatePercent
                ResolutionRatePercent  = $resolutionRatePercent
                FailureRatePercent     = $failureRate
                UnresolvedRatePercent  = $unresolvedRate
                AvgLatencyMs           = $avgLatencyMs
                AvgCycleSeconds        = $avgCycleSeconds
                P95SessionSeconds      = $p95SessionSeconds
                MaxCycleSeconds        = $maxCycleSeconds
                EstimatedTotalCycleSeconds = $estimatedTotalCycleSeconds
                LastConversationStartUtc = $lastConversationStartUtc
                LastConversationEndUtc   = $lastConversationEndUtc
                LastObservedStep       = $lastObservedStep
                LastObservedOutcome    = $lastObservedOutcome
                LastObservedReason     = $lastObservedReason
                TopFailedToolName      = $topFailedToolName
                TopFailedStepName      = $topFailedStepName
                PvaSessionRuns         = [int]$pvaSessionRuns
                PvaCompletedSessions   = [int]$pvaCompletedSessions
                PvaFailedSessions      = [int]$pvaFailedSessions
                PvaUnknownSessions     = [int]$pvaUnknownSessions
                PvaAvgSessionSeconds   = $pvaAvgSessionSeconds
                PvaMaxSessionSeconds   = $pvaMaxSessionSeconds
                MonitorApiStatus       = $monitorApiStatus
                MonitorApiDetail       = $monitorApiDetail
                MonitorApiTotalSessions = [int]$monitorApiTotalSessions
                MonitorApiResolved     = [int]$monitorApiResolved
                MonitorApiAbandoned    = [int]$monitorApiAbandoned
                MonitorApiEscalated    = [int]$monitorApiEscalated
                MonitorApiExplorationSessions = [int]$monitorApiExplorationSessions
                UniqueUsers            = [int]$uniqueUsers
                TopicsCount            = $topicsCount
                ToolsCount             = $toolsCount
                ConnectorsCount        = $connectorsCount
                KnowledgeSourcesCount  = $knowledgeSourcesCount
                TopicsUsed             = $topicsUsed
                ToolsUsed              = $toolsUsed
                ConnectorsUsed         = $connectorsUsed
                KnowledgeSourcesUsed   = $knowledgeSourcesUsed
                ActivitySuccessRatePercent = $activityDisplaySuccessRate
                ActivityFailureRatePercent = $activityDisplayFailureRate
                ActivityUnresolvedRatePercent = $activityDisplayUnresolvedRate
                FailedEvidenceSamples  = $failedEvidenceSamples
                ActivityEvidenceSamples = $activityEvidenceSamples
                PerformanceStatus      = $performanceStatus
                UiStatus               = $uiStatus
                IsLowPerforming        = $isLowPerforming
                LowPerfScore           = $lowPerfScore
                LowPerformanceReason   = $lowPerfReason
                StandardHarnessScore   = $candidateScore
                GoodStandardCandidate  = $isGoodCandidate
            })
    }
}

$statusOrder = @{
    'LowPerforming' = 0
    'Monitor' = 1
    'Healthy' = 2
    'LowVolume' = 3
    'NotScored' = 4
    'NoTelemetry' = 5
}

$sorted = @($rows | Sort-Object `
    @{ Expression = { if ($statusOrder.ContainsKey([string]$_.UiStatus)) { $statusOrder[[string]$_.UiStatus] } else { 99 } }; Descending = $false }, `
    @{ Expression = { $_.LowPerfScore }; Descending = $true }, `
    @{ Expression = { $_.TotalRuns }; Descending = $true })

foreach ($row in $sorted) {
    $row | Add-Member -NotePropertyName InventoryTotalAgents -NotePropertyValue $inventoryTotalAgents -Force
    $row | Add-Member -NotePropertyName InventoryStandardAgents -NotePropertyValue $inventoryStandardAgents -Force
    $row | Add-Member -NotePropertyName InventoryGhcpAgents -NotePropertyValue $inventoryGhcpAgents -Force
}

$jsonFull = [System.IO.Path]::GetFullPath($JsonPath)
$artifactRoot = Join-Path ([System.IO.Path]::GetDirectoryName($jsonFull)) ([System.IO.Path]::GetFileNameWithoutExtension($jsonFull) + '.artifacts')
$null = New-Item -ItemType Directory -Path $artifactRoot -Force

foreach ($row in $sorted) {
    $safeName = Get-SafeFileName -Text ([string]$row.AgentName)
    $safeId = Get-SafeFileName -Text ([string]$row.AgentId)
    $agentKey = if ($safeId) { "$safeName-$safeId" } else { $safeName }
    if (-not $agentKey) { $agentKey = 'agent' }

    $samples = @()
    if ($row.PSObject.Properties.Name -contains 'ActivityEvidenceSamples') {
        $samples = @($row.ActivityEvidenceSamples)
    }

    $failedCsvPath = $null
    $failedJsonPath = $null
    if ($samples.Count -gt 0) {
        $failedCsvPath = Join-Path $artifactRoot ($agentKey + '.activity-log.csv')
        $failedJsonPath = Join-Path $artifactRoot ($agentKey + '.activity-log.json')
        $samples | Export-Csv -NoTypeInformation -Encoding UTF8 -Path $failedCsvPath
        $samples | ConvertTo-Json -Depth 8 | Set-Content -Path $failedJsonPath -Encoding UTF8
    }

    $row | Add-Member -NotePropertyName ArtifactRootPath -NotePropertyValue $artifactRoot -Force
    $row | Add-Member -NotePropertyName TranscriptEvidenceCsvPath -NotePropertyValue $failedCsvPath -Force
    $row | Add-Member -NotePropertyName TranscriptEvidenceJsonPath -NotePropertyValue $failedJsonPath -Force
    $row | Add-Member -NotePropertyName ErrorReportPath -NotePropertyValue ([System.IO.Path]::ChangeExtension($jsonFull, '.debug.json')) -Force

    if ($row.PSObject.Properties.Name -contains 'FailedEvidenceSamples') {
        $null = $row.PSObject.Properties.Remove('FailedEvidenceSamples')
    }
    if ($row.PSObject.Properties.Name -contains 'ActivityEvidenceSamples') {
        $null = $row.PSObject.Properties.Remove('ActivityEvidenceSamples')
    }
}

$sorted | Export-Csv -NoTypeInformation -Encoding UTF8 -Path $CsvPath
$sorted | ConvertTo-Json -Depth 8 | Set-Content -Path $JsonPath -Encoding UTF8

$jsonDir = [System.IO.Path]::GetDirectoryName($jsonFull)
$jsonBase = [System.IO.Path]::GetFileNameWithoutExtension($jsonFull)
$sessionCsvPath = Join-Path $jsonDir ($jsonBase + '.session-report.csv')
$sessionJsonPath = Join-Path $jsonDir ($jsonBase + '.session-report.json')
$activityCsvPath = Join-Path $jsonDir ($jsonBase + '.activity-report.csv')
$activityJsonPath = Join-Path $jsonDir ($jsonBase + '.activity-report.json')

$sessionRows = @($sorted | Select-Object `
    WindowFrom, WindowTo, EnvironmentName, EnvironmentId, AgentName, AgentId, AgentType, DataSource, UiStatus, LowPerfScore, LowPerformanceReason, `
    SessionTotalRuns, SessionDecidedRuns, CompletedRuns, TerminalFailedRuns, PartialFailedRuns, NoOutcomeRuns, WorkingNoOutcomeRuns, UnknownOutcomeRuns, `
    SuccessRatePercent, FailureRatePercent, UnresolvedRatePercent, TopErrorCode, TopicsUsed, ToolsUsed, ConnectorsUsed, KnowledgeSourcesUsed)
$activityRows = @($sorted | Select-Object `
    WindowFrom, WindowTo, EnvironmentName, EnvironmentId, AgentName, AgentId, AgentType, DataSource, UiStatus, LowPerfScore, LowPerformanceReason, `
    ActivityTotalRuns, ActivityDecidedRuns, ActivityCompletedRuns, ActivityFailedRuns, ActivityPartialFailedRuns, ActivityUnresolvedRuns, ActivityNoUserTurnRuns, `
    ActivitySuccessRatePercent, ActivityFailureRatePercent, ActivityUnresolvedRatePercent, TopErrorCode, TopicsUsed, ToolsUsed, ConnectorsUsed, KnowledgeSourcesUsed)

$sessionRows | Export-Csv -NoTypeInformation -Encoding UTF8 -Path $sessionCsvPath
$sessionRows | ConvertTo-Json -Depth 8 | Set-Content -Path $sessionJsonPath -Encoding UTF8
$activityRows | Export-Csv -NoTypeInformation -Encoding UTF8 -Path $activityCsvPath
$activityRows | ConvertTo-Json -Depth 8 | Set-Content -Path $activityJsonPath -Encoding UTF8

$low = @($sorted | Where-Object { $_.UiStatus -eq 'LowPerforming' })
$good = @($sorted | Where-Object { $_.GoodStandardCandidate -eq $true })

Write-Host ""
Write-Host "=== Power Platform Agent Report ==="
Write-Host "Window       : $($window.From) -> $($window.To)"
Write-Host "Agents       : $($sorted.Count)"
Write-Host "Low perf     : $($low.Count)"
Write-Host "Good candidate: $($good.Count)"
Write-Host "CSV          : $CsvPath"
Write-Host "JSON         : $JsonPath"
Write-Host "Artifacts    : $artifactRoot"

if ($sorted.Count -eq 0 -and $environments.Count -gt 0) {
    $probeEnvId = [string](Get-FirstProp -Obj $environments[0] -Names @('name', 'id', 'environmentId'))
    if ($probeEnvId) {
        $dvProbe = Invoke-DataverseProbe -EnvironmentId $probeEnvId -ApiBaseUrl $ApiBaseUrl -BapHeaders $headers -UseAzCli:$UseAzCli
        $debugRows.Add([pscustomobject]@{
                EnvironmentId = $probeEnvId
                Stage         = 'DataverseProbe'
                Status        = 'Info'
                Detail        = $dvProbe
            })

        if ($dvProbe.MissingPrivileges.Count -gt 0) {
            Write-Host ""
            Write-Warning ("No agents returned. Dataverse read is blocked by missing privileges: " + ($dvProbe.MissingPrivileges -join ", "))
            Write-Host "Ask a Power Platform admin to grant bot/copilot read access (for example: prvReadbot, prvReadmsdyn_CopilotInteractions)."
        }
    }
}

if ($low.Count -gt 0) {
    Write-Host ""
    Write-Host "Top low-performing agents:"
    $low | Sort-Object LowPerfScore -Descending | Select-Object -First 10 `
        EnvironmentName, AgentName, AgentId, TotalRuns, SuccessRatePercent, AbandonRatePercent, ResolutionRatePercent, P95SessionSeconds, LowPerfScore, IsLowPerforming, LowPerformanceReason | Format-Table -AutoSize
}

if ($good.Count -gt 0) {
    Write-Host ""
    Write-Host "Top standard-harness candidates:"
    $good | Sort-Object StandardHarnessScore -Descending | Select-Object -First 10 `
        EnvironmentName, AgentName, AgentId, SuccessRatePercent, FailedRuns, AvgLatencyMs, StandardHarnessScore | Format-Table -AutoSize
}

if ($debugRows.Count -gt 0) {
    $debugPath = [System.IO.Path]::ChangeExtension($JsonPath, ".debug.json")
    $debugRows | ConvertTo-Json -Depth 8 | Set-Content -Path $debugPath -Encoding UTF8
    Write-Host ""
    Write-Host "Debug output : $debugPath"
    Write-Host "Note         : Some endpoints may be tenant/version-specific. Adjust *PathCandidates parameters if needed."
}
