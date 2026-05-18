<#
.SYNOPSIS
    SharePoint -> Blob -> AI Search Sync Pipeline Deployment (PowerShell port)

.DESCRIPTION
    PowerShell port of 3-deploy-sharepoint-sync.sh.
    Uses the Az PowerShell module instead of Azure CLI (az). No az/curl/python3/dig/awk required.

    Prerequisites:
      - PowerShell 7+ (pwsh)
      - Az module: Install-Module Az -Scope CurrentUser
      - Connect-AzAccount  (run once before this script)
      - sharepoint-sync.env file in the script directory
      - .NET 10 SDK on PATH (for Function App publish)

    Steps (mirrors the bash script):
      0.  Auto-Discovery (UDR / PE subnet / Private DNS zones / FW policy)
      1.  Function subnet (with Microsoft.App/environments delegation)
      2.  Blob container for SharePoint sync
      3.  Function App storage (private from start + file share)
      4.  Private Endpoints + DNS for FA storage
      5.  Deploy Function App (Flex Consumption, .NET 10 isolated, identity storage)
      6.  Deploy Key Vault (private, RBAC, secrets)
      7.  Configure Function App settings (KV refs + Search + OpenAI)
      8.  RBAC: Function App -> Foundry storage
      9.  Shared Private Links: AI Search -> Storage + AI Services
      10. RBAC: AI Search -> AI Services
      11. AI Search vector index / data source / skillset / indexer
      11b.Patch all indexers to Private execution
      12. Firewall rules (Graph + SharePoint + Entra ID + App Insights)
      13. Publish .NET 10 isolated Function App
      14. Foundry agent with azure_ai_search tool
      14b.Agentic Retrieval (opt-in)

.NOTES
    Original: Sidali Kadouche (@sidkadouc) - sharepoint-foundryIQ-secure-sync
#>

#Requires -Version 7.0
#Requires -Modules Az.Accounts, Az.Resources, Az.Network, Az.Storage, Az.Websites, Az.KeyVault, Az.Search, Az.CognitiveServices, Az.PrivateDns

[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

###############################################################################
# Helpers
###############################################################################

function Write-Section { param([string]$Title) Write-Host "---- $Title ----" }
function Write-Ok      { param([string]$Msg)   Write-Host "  [OK] $Msg" }
function Write-Info    { param([string]$Msg)   Write-Host "  [i]  $Msg" }
function Write-Warn2   { param([string]$Msg)   Write-Host "  [!]  $Msg" -ForegroundColor Yellow }
function Write-Fail    { param([string]$Msg)   Write-Host "  [X]  $Msg" -ForegroundColor Red }

function Import-EnvFile {
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path $Path)) {
        throw "Missing env file: $Path"
    }
    Get-Content -LiteralPath $Path | ForEach-Object {
        $line = $_.Trim()
        if (-not $line -or $line.StartsWith('#')) { return }
        if ($line -match '^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)$') {
            $name  = $Matches[1]
            $value = $Matches[2]
            # strip optional surrounding quotes
            if ($value -match '^"(.*)"$' -or $value -match "^'(.*)'$") {
                $value = $Matches[1]
            }
            Set-Item -Path "Env:$name" -Value $value
        }
    }
}

function Get-EnvOrDefault {
    param([string]$Name, [string]$Default = '')
    $v = [Environment]::GetEnvironmentVariable($Name)
    if ([string]::IsNullOrWhiteSpace($v)) { return $Default }
    return $v
}

function Test-EnumValue {
    param([string]$Name, [string]$Value, [string[]]$Allowed)
    if ($Allowed -notcontains $Value) {
        throw "Invalid $Name='$Value' - expected one of: $($Allowed -join ', ')"
    }
}

function Get-StableSuffix {
    param([string]$Seed)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes("$($env:SPOKE_RG)-$Seed")
        $hash  = $sha.ComputeHash($bytes)
        return (-join ($hash | ForEach-Object { $_.ToString('x2') })).Substring(0,6)
    } finally { $sha.Dispose() }
}

function Find-ExistingResource {
    param([string]$ResourceType, [string]$NamePrefix, [string]$ResourceGroup)
    try {
        $r = Get-AzResource -ResourceGroupName $ResourceGroup -ResourceType $ResourceType -ErrorAction SilentlyContinue |
             Where-Object { $_.Name.StartsWith($NamePrefix) } | Select-Object -First 1
        return $r.Name
    } catch { return $null }
}

###############################################################################
# Load + validate env file
###############################################################################

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$EnvFile   = Join-Path $ScriptDir 'sharepoint-sync.env'

if (-not (Test-Path $EnvFile)) {
    Write-Fail "Missing sharepoint-sync.env - copy sharepoint-sync.env.example and fill in values"
    exit 1
}

Write-Host "Loading config from sharepoint-sync.env ..."
Import-EnvFile -Path $EnvFile

$RequiredVars = @(
    'AZURE_CLIENT_ID','AZURE_CLIENT_SECRET','AZURE_TENANT_ID',
    'SHAREPOINT_SITE_URL','SHAREPOINT_DRIVE_NAME',
    'AZURE_STORAGE_ACCOUNT_NAME','AZURE_BLOB_CONTAINER_NAME',
    'SEARCH_SERVICE_NAME',
    'OPENAI_RESOURCE_URI','EMBEDDING_DEPLOYMENT_ID','EMBEDDING_MODEL_NAME','EMBEDDING_DIMENSIONS',
    'SUBSCRIPTION_ID','LOCATION','SPOKE_RG','SPOKE_VNET_NAME','FW_PRIVATE_IP'
)
if ((Get-EnvOrDefault 'FW_MODE' 'azure') -eq 'azure') { $RequiredVars += 'HUB_RG' }

$Missing = @()
foreach ($v in $RequiredVars) {
    $val = [Environment]::GetEnvironmentVariable($v)
    if ([string]::IsNullOrWhiteSpace($val) -or $val.StartsWith('<')) { $Missing += $v }
}
if ($Missing.Count -gt 0) {
    Write-Fail "Missing or placeholder values in sharepoint-sync.env:"
    $Missing | ForEach-Object { Write-Host "   $_" }
    exit 1
}

###############################################################################
# RAG tuning defaults
###############################################################################

$env:CHUNK_SPLIT_MODE          = Get-EnvOrDefault 'CHUNK_SPLIT_MODE'          'pages'
$env:CHUNK_UNIT                = Get-EnvOrDefault 'CHUNK_UNIT'                'characters'
$env:CHUNK_SIZE                = Get-EnvOrDefault 'CHUNK_SIZE'                '2000'
$env:CHUNK_OVERLAP             = Get-EnvOrDefault 'CHUNK_OVERLAP'             '200'
$env:VECTOR_METRIC             = Get-EnvOrDefault 'VECTOR_METRIC'             'cosine'
$env:HNSW_M                    = Get-EnvOrDefault 'HNSW_M'                    '4'
$env:HNSW_EF_CONSTRUCTION      = Get-EnvOrDefault 'HNSW_EF_CONSTRUCTION'      '400'
$env:HNSW_EF_SEARCH            = Get-EnvOrDefault 'HNSW_EF_SEARCH'            '500'
$env:SEMANTIC_CONFIG_ENABLED   = Get-EnvOrDefault 'SEMANTIC_CONFIG_ENABLED'   'true'
$env:INDEXER_MAX_FAILED_ITEMS  = Get-EnvOrDefault 'INDEXER_MAX_FAILED_ITEMS'  '-1'
$env:INDEXER_MAX_FAILED_PER_BATCH = Get-EnvOrDefault 'INDEXER_MAX_FAILED_PER_BATCH' '-1'
$env:INDEXER_SCHEDULE_INTERVAL = Get-EnvOrDefault 'INDEXER_SCHEDULE_INTERVAL' 'PT1H'
$env:AGENT_QUERY_TYPE          = Get-EnvOrDefault 'AGENT_QUERY_TYPE'          'semantic'
$env:USE_AGENTIC_RETRIEVAL     = Get-EnvOrDefault 'USE_AGENTIC_RETRIEVAL'     'false'
$env:AGENTIC_KS_NAME           = Get-EnvOrDefault 'AGENTIC_KS_NAME'           'sharepoint-ks'
$env:AGENTIC_KB_NAME           = Get-EnvOrDefault 'AGENTIC_KB_NAME'           'sharepoint-kb'
$env:AGENTIC_AGENT_NAME        = Get-EnvOrDefault 'AGENTIC_AGENT_NAME'        'sharepoint-agentic'
$env:AGENTIC_PROJECT_CONN_NAME = Get-EnvOrDefault 'AGENTIC_PROJECT_CONN_NAME' 'sharepoint-kb-mcp'
$env:AGENTIC_PLANNER_MODEL     = Get-EnvOrDefault 'AGENTIC_PLANNER_MODEL'     (Get-EnvOrDefault 'FOUNDRY_AGENT_MODEL' 'gpt-4.1')
$env:AGENTIC_REASONING_EFFORT  = Get-EnvOrDefault 'AGENTIC_REASONING_EFFORT'  'low'
$env:AGENTIC_OUTPUT_MODE       = Get-EnvOrDefault 'AGENTIC_OUTPUT_MODE'       'extractiveData'

Test-EnumValue 'CHUNK_SPLIT_MODE'         $env:CHUNK_SPLIT_MODE         @('pages','sentences')
Test-EnumValue 'CHUNK_UNIT'               $env:CHUNK_UNIT               @('characters','azureOpenAITokens')
Test-EnumValue 'VECTOR_METRIC'            $env:VECTOR_METRIC            @('cosine','euclidean','dotProduct')
Test-EnumValue 'SEMANTIC_CONFIG_ENABLED'  $env:SEMANTIC_CONFIG_ENABLED  @('true','false')
Test-EnumValue 'AGENT_QUERY_TYPE'         $env:AGENT_QUERY_TYPE         @('simple','semantic','vector','vectorSemanticHybrid')
Test-EnumValue 'USE_AGENTIC_RETRIEVAL'    $env:USE_AGENTIC_RETRIEVAL    @('true','false')
Test-EnumValue 'AGENTIC_REASONING_EFFORT' $env:AGENTIC_REASONING_EFFORT @('minimal','low','medium')
Test-EnumValue 'AGENTIC_OUTPUT_MODE'      $env:AGENTIC_OUTPUT_MODE      @('extractiveData','answerSynthesis')

if ($env:INDEXER_SCHEDULE_INTERVAL -notmatch '^(PT[0-9]+M|PT[0-9]+H|P[0-9]+D|P[0-9]+DT[0-9]+H)$') {
    throw "Invalid INDEXER_SCHEDULE_INTERVAL='$($env:INDEXER_SCHEDULE_INTERVAL)' (expected ISO-8601 e.g. PT15M, PT1H, P1D)"
}

###############################################################################
# Map variables
###############################################################################

$Subscription      = $env:SUBSCRIPTION_ID
$DnsSubscription   = Get-EnvOrDefault 'DNS_SUBSCRIPTION' $env:SUBSCRIPTION_ID
$DnsZoneRg         = Get-EnvOrDefault 'DNS_ZONE_RG'      $env:SPOKE_RG
$FwMode            = Get-EnvOrDefault 'FW_MODE'          'azure'
$FwPolicyName      = Get-EnvOrDefault 'FW_POLICY_NAME'   'hub-fw-policy'
$FwPolicyRg        = Get-EnvOrDefault 'FW_POLICY_RG'     (Get-EnvOrDefault 'HUB_RG' '')
$FwRcgName         = Get-EnvOrDefault 'FW_RCG_NAME'      'DefaultAppRuleGroup'
$FwRcgPriority     = Get-EnvOrDefault 'FW_RCG_PRIORITY'  '300'
$SpokePeSubnetName = Get-EnvOrDefault 'SPOKE_PE_SUBNET_NAME' 'pe-subnet'
$UdrName           = Get-EnvOrDefault 'UDR_NAME'         ''
$AiSearchName      = $env:SEARCH_SERVICE_NAME
$StorageName       = $env:AZURE_STORAGE_ACCOUNT_NAME
$SpTenantId        = $env:AZURE_TENANT_ID
$SpClientId        = $env:AZURE_CLIENT_ID
$SpClientSecret    = $env:AZURE_CLIENT_SECRET
$SpSiteUrl         = $env:SHAREPOINT_SITE_URL
$SpokeRg           = $env:SPOKE_RG
$SpokeVnetName     = $env:SPOKE_VNET_NAME
$Location          = $env:LOCATION
$FwPrivateIp       = $env:FW_PRIVATE_IP

$FuncSubnetName    = 'func-subnet'
$FuncSubnetPrefix  = Get-EnvOrDefault 'FUNC_SUBNET_PREFIX' '10.230.4.0/24'

# Stable resource names
$FuncAppName = Get-EnvOrDefault 'FUNC_APP_NAME' ''
if (-not $FuncAppName) {
    $FuncAppName = Find-ExistingResource -ResourceType 'Microsoft.Web/sites' -NamePrefix 'sp-sync-func-' -ResourceGroup $SpokeRg
    if (-not $FuncAppName) { $FuncAppName = "sp-sync-func-$(Get-StableSuffix 'func')" }
}
$FuncPlanName = Get-EnvOrDefault 'FUNC_PLAN_NAME' "$FuncAppName-plan"

$FuncStorageName = Get-EnvOrDefault 'FUNC_STORAGE_NAME' ''
if (-not $FuncStorageName) {
    $FuncStorageName = Find-ExistingResource -ResourceType 'Microsoft.Storage/storageAccounts' -NamePrefix 'fnstor' -ResourceGroup $SpokeRg
    if (-not $FuncStorageName) {
        $FuncStorageName = "fnstor$(Get-StableSuffix 'fnstor')$((Get-StableSuffix 'fnstor2').Substring(0,2))"
    }
}

$KvName = Get-EnvOrDefault 'KV_NAME' ''
if (-not $KvName) {
    $KvName = Find-ExistingResource -ResourceType 'Microsoft.KeyVault/vaults' -NamePrefix 'kv-spsync-' -ResourceGroup $SpokeRg
    if (-not $KvName) { $KvName = "kv-spsync-$(Get-StableSuffix 'kv')" }
}

$BlobContainerName = $env:AZURE_BLOB_CONTAINER_NAME
$SyncSrcDir        = Join-Path $ScriptDir 'sharepoint-sync-func'

Write-Host "============================================"
Write-Host " SharePoint Sync Pipeline Deployment"
Write-Host "============================================"
Write-Host " Spoke RG:       $SpokeRg"
Write-Host " VNet:           $SpokeVnetName"
Write-Host " Func Subnet:    $FuncSubnetPrefix"
Write-Host " AI Search:      $AiSearchName"
Write-Host " Storage:        $StorageName"
Write-Host " Function App:   $FuncAppName"
Write-Host " Key Vault:      $KvName"
Write-Host "============================================`n"

Set-AzContext -SubscriptionId $Subscription | Out-Null

###############################################################################
# 0. Auto-Discovery
###############################################################################
Write-Section "Step 0: Auto-Discovery"

# --- UDR discovery ---
if (-not $UdrName) {
    foreach ($candidate in @('vm-subnet', $SpokePeSubnetName, 'agent-subnet')) {
        try {
            $vnet   = Get-AzVirtualNetwork -ResourceGroupName $SpokeRg -Name $SpokeVnetName -ErrorAction Stop
            $subnet = $vnet.Subnets | Where-Object Name -eq $candidate
            if ($subnet -and $subnet.RouteTable -and $subnet.RouteTable.Id) {
                $UdrName = ($subnet.RouteTable.Id -split '/')[-1]
                Write-Ok "UDR discovered: $UdrName (inherited from $candidate)"
                break
            }
        } catch { }
    }
    if (-not $UdrName) {
        $rts = Get-AzRouteTable -ResourceGroupName $SpokeRg -ErrorAction SilentlyContinue
        foreach ($rt in $rts) {
            $match = $rt.Routes | Where-Object {
                $_.AddressPrefix -eq '0.0.0.0/0' -and $_.NextHopIpAddress -eq $FwPrivateIp
            }
            if ($match) { $UdrName = $rt.Name; break }
        }
        if ($UdrName) { Write-Ok "UDR discovered: $UdrName (matched default-route-to-firewall)" }
        else {
            Write-Warn2 "No UDR found. Set UDR_NAME in sharepoint-sync.env or create a route table first."
            exit 1
        }
    }
} else {
    Write-Info "UDR_NAME override: $UdrName"
}

# --- PE subnet check ---
$SpokeVnet = Get-AzVirtualNetwork -ResourceGroupName $SpokeRg -Name $SpokeVnetName
if (-not ($SpokeVnet.Subnets | Where-Object Name -eq $SpokePeSubnetName)) {
    Write-Warn2 "PE subnet '$SpokePeSubnetName' not found in $SpokeVnetName."
    Write-Host "     Set SPOKE_PE_SUBNET_NAME in sharepoint-sync.env."
    exit 1
}
Write-Ok "PE subnet: $SpokePeSubnetName"

# --- Private DNS zone discovery / auto-create ---
$DnsZoneRgCache = @{}
function Get-DnsZoneRg {
    param([string]$Zone)
    if ($DnsZoneRgCache.ContainsKey($Zone)) { return $DnsZoneRgCache[$Zone] }
    Set-AzContext -SubscriptionId $DnsSubscription | Out-Null
    $z = Get-AzPrivateDnsZone -ErrorAction SilentlyContinue | Where-Object Name -eq $Zone | Select-Object -First 1
    Set-AzContext -SubscriptionId $Subscription | Out-Null
    $rg = if ($z) { $z.ResourceGroupName } else { $null }
    $DnsZoneRgCache[$Zone] = $rg
    return $rg
}
function Get-DnsZoneId {
    param([string]$Zone)
    $rg = Get-DnsZoneRg -Zone $Zone
    if (-not $rg) { return $null }
    return "/subscriptions/$DnsSubscription/resourceGroups/$rg/providers/Microsoft.Network/privateDnsZones/$Zone"
}

$RequiredZones = @(
    'privatelink.blob.core.windows.net','privatelink.file.core.windows.net',
    'privatelink.queue.core.windows.net','privatelink.table.core.windows.net',
    'privatelink.vaultcore.azure.net','privatelink.search.windows.net',
    'privatelink.cognitiveservices.azure.com','privatelink.openai.azure.com'
)
$AutoCreateZones = @('privatelink.queue.core.windows.net','privatelink.table.core.windows.net')
$MissingZones = @()
foreach ($zone in $RequiredZones) {
    $rg = Get-DnsZoneRg -Zone $zone
    if ($rg) {
        Write-Ok "DNS zone $zone -> sub: $DnsSubscription / RG: $rg"
        continue
    }
    if ($AutoCreateZones -contains $zone) {
        Write-Info "DNS zone $zone not found - auto-creating in sub:$DnsSubscription / rg:$DnsZoneRg ..."
        Set-AzContext -SubscriptionId $DnsSubscription | Out-Null
        New-AzPrivateDnsZone -ResourceGroupName $DnsZoneRg -Name $zone -ErrorAction SilentlyContinue | Out-Null
        Set-AzContext -SubscriptionId $Subscription | Out-Null
        $DnsZoneRgCache[$zone] = $DnsZoneRg
        Write-Ok "DNS zone $zone created in $DnsZoneRg"
    } else {
        $MissingZones += $zone
        Write-Warn2 "DNS zone $zone NOT FOUND in subscription $DnsSubscription"
    }
}
if ($MissingZones.Count -gt 0) {
    Write-Host ""
    Write-Fail "Missing required private DNS zones in subscription $DnsSubscription:"
    $MissingZones | ForEach-Object { Write-Host "     $_" }
    Write-Host "  Create them, link existing ones, or set DNS_SUBSCRIPTION in sharepoint-sync.env."
    exit 1
}

# --- Firewall policy check ---
if ($FwMode -eq 'azure') {
    try {
        Get-AzFirewallPolicy -Name $FwPolicyName -ResourceGroupName $FwPolicyRg -ErrorAction Stop | Out-Null
        Write-Ok "Firewall policy: $FwPolicyName (RG: $FwPolicyRg)"
    } catch {
        Write-Warn2 "Firewall policy '$FwPolicyName' not found in RG '$FwPolicyRg'."
        Write-Host "     Set FW_POLICY_NAME and FW_POLICY_RG in sharepoint-sync.env,"
        Write-Host "     or set FW_MODE=external if you use a 3rd-party firewall."
        exit 1
    }
} else {
    Write-Info "FW_MODE=external - Azure Firewall rule steps will be SKIPPED."
}

Write-Host "`n  Discovery summary:"
Write-Host "    UDR:            $UdrName"
Write-Host "    PE subnet:      $SpokePeSubnetName"
Write-Host "    DNS zones sub:  $DnsSubscription"
if ($FwMode -eq 'azure') {
    Write-Host "    FW mode:        azure"
    Write-Host "    FW policy:      $FwPolicyName @ $FwPolicyRg"
    Write-Host "    FW RCG:         $FwRcgName"
} else {
    Write-Host "    FW mode:        external (3rd-party - skipping FW rule creation)"
}
Write-Host ""

###############################################################################
# 1. Function Subnet
###############################################################################
Write-Section "Step 1: Creating Function Subnet"

$vnet = Get-AzVirtualNetwork -ResourceGroupName $SpokeRg -Name $SpokeVnetName
$existingFuncSubnet = $vnet.Subnets | Where-Object Name -eq $FuncSubnetName
$routeTable = Get-AzRouteTable -ResourceGroupName $SpokeRg -Name $UdrName

if ($existingFuncSubnet) {
    Write-Info "Subnet $FuncSubnetName exists - preserving delegation, updating UDR only"
    $existingFuncSubnet.RouteTable = $routeTable
    Set-AzVirtualNetwork -VirtualNetwork $vnet | Out-Null
} else {
    $delegation = New-AzDelegation -Name 'flex-delegation' -ServiceName 'Microsoft.App/environments'
    Add-AzVirtualNetworkSubnetConfig -Name $FuncSubnetName -VirtualNetwork $vnet `
        -AddressPrefix $FuncSubnetPrefix -Delegation $delegation -RouteTable $routeTable | Out-Null
    Set-AzVirtualNetwork -VirtualNetwork $vnet | Out-Null
}
Write-Ok "Subnet: $FuncSubnetName ($FuncSubnetPrefix) with UDR -> $FwPrivateIp`n"

###############################################################################
# 2. Blob Container
###############################################################################
Write-Section "Step 2: Creating Blob Container"

$Storage   = Get-AzStorageAccount -ResourceGroupName $SpokeRg -Name $StorageName
$StorageId = $Storage.Id

$containerUrl = "https://management.azure.com$StorageId/blobServices/default/containers/$BlobContainerName" + "?api-version=2023-05-01"
try {
    Invoke-AzRestMethod -Method PUT -Uri $containerUrl -Payload '{"properties":{}}' | Out-Null
} catch {
    Write-Info "(container may already exist)"
}
Write-Ok "Container: $BlobContainerName in $StorageName`n"

###############################################################################
# 3. Function App Storage (private from start)
###############################################################################
Write-Section "Step 3: Creating Function App Storage (private from start)"

$FuncStorage = Get-AzStorageAccount -ResourceGroupName $SpokeRg -Name $FuncStorageName -ErrorAction SilentlyContinue
if ($FuncStorage) {
    Write-Info "Storage $FuncStorageName already exists - reusing"
} else {
    $FuncStorage = New-AzStorageAccount -ResourceGroupName $SpokeRg -Name $FuncStorageName `
        -Location $Location -SkuName Standard_LRS -Kind StorageV2 `
        -AllowBlobPublicAccess $false -MinimumTlsVersion TLS1_2 `
        -PublicNetworkAccess Disabled -NetworkRuleSet (@{ defaultAction='Deny'; bypass='AzureServices' })
}

Set-AzStorageAccount -ResourceGroupName $SpokeRg -Name $FuncStorageName `
    -PublicNetworkAccess Disabled -NetworkRuleSet (@{ defaultAction='Deny'; bypass='AzureServices' }) | Out-Null

$FuncStorage   = Get-AzStorageAccount -ResourceGroupName $SpokeRg -Name $FuncStorageName
$FuncStorageId = $FuncStorage.Id

# File share for the FA (via ARM control plane)
$shareUrl = "https://management.azure.com$FuncStorageId/fileServices/default/shares/$FuncAppName" + "?api-version=2023-05-01"
Invoke-AzRestMethod -Method PUT -Uri $shareUrl -Payload '{"properties":{"shareQuota":1}}' | Out-Null

Write-Ok "Function Storage: $FuncStorageName (private, file share '$FuncAppName' ready)`n"

###############################################################################
# 4. Private Endpoints + DNS for Function Storage
###############################################################################
Write-Section "Step 4: Creating Private Endpoints + DNS for Function Storage"

$peSubnetObj = (Get-AzVirtualNetwork -ResourceGroupName $SpokeRg -Name $SpokeVnetName).Subnets |
                Where-Object Name -eq $SpokePeSubnetName

function New-FuncStoragePE {
    param([string]$GroupId)
    $zone   = "privatelink.$GroupId.core.windows.net"
    $peName = "pe-$FuncStorageName-$GroupId"

    $existing = Get-AzPrivateEndpoint -ResourceGroupName $SpokeRg -Name $peName -ErrorAction SilentlyContinue
    if ($existing) {
        Write-Info "PE $peName exists - reusing"
    } else {
        $conn = New-AzPrivateLinkServiceConnection -Name "$peName-conn" `
            -PrivateLinkServiceId $FuncStorageId -GroupId $GroupId
        New-AzPrivateEndpoint -ResourceGroupName $SpokeRg -Name $peName `
            -Location $Location -Subnet $peSubnetObj `
            -PrivateLinkServiceConnection $conn | Out-Null
    }

    $zoneId = Get-DnsZoneId -Zone $zone
    if ($zoneId) {
        $cfg = New-AzPrivateDnsZoneConfig -Name ("privatelink-$GroupId-core-windows-net") -PrivateDnsZoneId $zoneId
        try {
            New-AzPrivateDnsZoneGroup -ResourceGroupName $SpokeRg -PrivateEndpointName $peName `
                -Name 'default' -PrivateDnsZoneConfig $cfg -ErrorAction SilentlyContinue | Out-Null
        } catch { }
    }
}

New-FuncStoragePE -GroupId 'blob'
New-FuncStoragePE -GroupId 'file'
New-FuncStoragePE -GroupId 'queue'
New-FuncStoragePE -GroupId 'table'
Write-Ok "Private Endpoints created (blob + file + queue + table)"

# Link private DNS zones to the spoke VNet
$SpokeVnetId   = "/subscriptions/$Subscription/resourceGroups/$SpokeRg/providers/Microsoft.Network/virtualNetworks/$SpokeVnetName"
$DnsLinkName   = 'spoke-sync-link'
$LinkZones = @(
    'privatelink.blob.core.windows.net','privatelink.file.core.windows.net',
    'privatelink.queue.core.windows.net','privatelink.table.core.windows.net',
    'privatelink.vaultcore.azure.net','privatelink.search.windows.net',
    'privatelink.cognitiveservices.azure.com','privatelink.openai.azure.com'
)
foreach ($zone in $LinkZones) {
    $zoneRg = Get-DnsZoneRg -Zone $zone
    if (-not $zoneRg) { continue }
    Set-AzContext -SubscriptionId $DnsSubscription | Out-Null
    try {
        New-AzPrivateDnsVirtualNetworkLink -ResourceGroupName $zoneRg -ZoneName $zone `
            -Name $DnsLinkName -VirtualNetworkId $SpokeVnetId -ErrorAction SilentlyContinue | Out-Null
    } catch { }
    Set-AzContext -SubscriptionId $Subscription | Out-Null
}
Write-Ok "Private DNS zones linked to $SpokeVnetName"

Write-Host "  Waiting 30s for PE DNS records to propagate..."
Start-Sleep -Seconds 30

$fileFqdn = "$FuncStorageName.file.core.windows.net"
for ($try=1; $try -le 6; $try++) {
    try {
        $resolved = (Resolve-DnsName -Name $fileFqdn -Type A -ErrorAction Stop |
                     Where-Object { $_.IPAddress } | Select-Object -Last 1).IPAddress
    } catch { $resolved = '' }
    if ($resolved -match '^(10\.|172\.(1[6-9]|2[0-9]|3[01])\.|192\.168\.)') {
        Write-Ok "$fileFqdn -> $resolved (private) - DNS ready"
        break
    } else {
        Write-Host "  ... Attempt $try/6: $fileFqdn not yet resolving to private IP ($resolved), waiting 15s..."
        Start-Sleep -Seconds 15
    }
}
Write-Host ""

###############################################################################
# 5. Deploy Function App (Flex Consumption + identity-based storage)
###############################################################################
Write-Section "Step 5: Deploying Function App (Flex Consumption)"

$vnet           = Get-AzVirtualNetwork -ResourceGroupName $SpokeRg -Name $SpokeVnetName
$funcSubnetObj  = $vnet.Subnets | Where-Object Name -eq $FuncSubnetName
$FuncSubnetId   = $funcSubnetObj.Id

# Deployment storage container
$FuncDeployContainer = "app-package-" + $FuncAppName.Substring(0, [Math]::Min(30, $FuncAppName.Length))
try {
    $ctx = (Get-AzStorageAccount -ResourceGroupName $SpokeRg -Name $FuncStorageName).Context
    New-AzStorageContainer -Name $FuncDeployContainer -Context $ctx -ErrorAction SilentlyContinue | Out-Null
} catch { }

$FuncStorageBlobUrl = "https://$FuncStorageName.blob.core.windows.net/$FuncDeployContainer"

$existingFa = Get-AzFunctionApp -ResourceGroupName $SpokeRg -Name $FuncAppName -ErrorAction SilentlyContinue
if ($existingFa) {
    Write-Info "Function App $FuncAppName exists - reusing"
} else {
    $attempt = 0
    $maxAttempts = 5
    while ($true) {
        $attempt++
        try {
            New-AzFunctionApp -ResourceGroupName $SpokeRg -Name $FuncAppName `
                -Location $Location `
                -StorageAccountName $FuncStorageName `
                -Runtime 'DotNet-Isolated' -RuntimeVersion '10.0' `
                -FunctionsVersion 4 `
                -IdentityType SystemAssigned `
                -SubnetId $FuncSubnetId `
                -AsJob:$false | Out-Null
            Write-Ok "Function App created (attempt $attempt)"
            break
        } catch {
            $errMsg = $_.Exception.Message
            if ($attempt -ge $maxAttempts) {
                Write-Fail "Function App create failed after $maxAttempts attempts:"
                Write-Host $errMsg
                exit 1
            }
            Write-Warn2 "Attempt $attempt/$maxAttempts failed, retrying in 30s..."
            Write-Host "      $errMsg"
            Start-Sleep -Seconds 30
        }
    }
}

# Plan name (Flex creates it implicitly)
$faResource    = Get-AzResource -ResourceType 'Microsoft.Web/sites' -ResourceGroupName $SpokeRg -Name $FuncAppName -ExpandProperties
$FuncPlanName  = ($faResource.Properties.serverFarmId -split '/')[-1]
$PlanId        = $faResource.Properties.serverFarmId
Write-Info "Flex plan: $FuncPlanName"

# VNet integration (idempotent)
try {
    $payload = @{ properties = @{ subnetResourceId = $FuncSubnetId } } | ConvertTo-Json -Depth 5
    $vnetUrl = "https://management.azure.com/subscriptions/$Subscription/resourceGroups/$SpokeRg/providers/Microsoft.Web/sites/$FuncAppName/networkConfig/virtualNetwork?api-version=2023-12-01"
    Invoke-AzRestMethod -Method PUT -Uri $vnetUrl -Payload $payload | Out-Null
} catch { }

# Identity-based AzureWebJobsStorage + remove conflicting settings
$appSettings = @{
    'AzureWebJobsStorage__accountName' = $FuncStorageName
    'AzureWebJobsStorage__credential'  = 'managedidentity'
    'WEBSITE_DNS_SERVER'               = $FwPrivateIp
    'WEBSITE_VNET_ROUTE_ALL'           = '1'
}
Update-AzFunctionAppSetting -ResourceGroupName $SpokeRg -Name $FuncAppName -AppSetting $appSettings | Out-Null

$removeKeys = @('AzureWebJobsStorage','WEBSITE_CONTENTAZUREFILECONNECTIONSTRING',
                'WEBSITE_CONTENTSHARE','WEBSITE_CONTENTOVERVNET',
                'SCM_DO_BUILD_DURING_DEPLOYMENT','ENABLE_ORYX_BUILD')
try {
    Remove-AzFunctionAppSetting -ResourceGroupName $SpokeRg -Name $FuncAppName -AppSettingName $removeKeys -ErrorAction SilentlyContinue | Out-Null
} catch { }

$Fa = Get-AzFunctionApp -ResourceGroupName $SpokeRg -Name $FuncAppName
$FuncPrincipalId = $Fa.IdentityPrincipalId

# Grant Function App RBAC on its own storage
foreach ($role in 'Storage Blob Data Owner','Storage Account Contributor',
                  'Storage File Data Privileged Contributor','Storage Queue Data Contributor') {
    try {
        New-AzRoleAssignment -ObjectId $FuncPrincipalId -RoleDefinitionName $role `
            -Scope $FuncStorageId -ErrorAction SilentlyContinue | Out-Null
    } catch { }
}
Write-Ok "Function App: $FuncAppName (identity: $FuncPrincipalId)`n"

###############################################################################
# 6. Key Vault (private, RBAC, secrets)
###############################################################################
Write-Section "Step 6: Deploying Key Vault"

$Kv = Get-AzKeyVault -VaultName $KvName -ResourceGroupName $SpokeRg -ErrorAction SilentlyContinue
if ($Kv) {
    Write-Info "Key Vault $KvName already exists - reusing"
} else {
    $Kv = New-AzKeyVault -Name $KvName -ResourceGroupName $SpokeRg -Location $Location `
        -Sku Standard -EnableRbacAuthorization
}
$KvId = $Kv.ResourceId

# RBAC: Function App -> KV Secrets User
try {
    New-AzRoleAssignment -ObjectId $FuncPrincipalId -RoleDefinitionName 'Key Vault Secrets User' `
        -Scope $KvId -ErrorAction SilentlyContinue | Out-Null
} catch { }

# RBAC: Current user -> KV Secrets Officer
$ctx = Get-AzContext
$currentUser = Get-AzADUser -SignedIn -ErrorAction SilentlyContinue
if (-not $currentUser) {
    $currentUser = Get-AzADUser -UserPrincipalName $ctx.Account.Id -ErrorAction SilentlyContinue
}
$CurrentUserId = $currentUser.Id
try {
    New-AzRoleAssignment -ObjectId $CurrentUserId -RoleDefinitionName 'Key Vault Secrets Officer' `
        -Scope $KvId -ErrorAction SilentlyContinue | Out-Null
} catch { }

Write-Host "  Waiting 30s for RBAC propagation..."
Start-Sleep -Seconds 30

# Store secrets
Set-AzKeyVaultSecret -VaultName $KvName -Name 'sp-tenant-id'     -SecretValue (ConvertTo-SecureString $SpTenantId     -AsPlainText -Force) | Out-Null
Set-AzKeyVaultSecret -VaultName $KvName -Name 'sp-client-id'     -SecretValue (ConvertTo-SecureString $SpClientId     -AsPlainText -Force) | Out-Null
Set-AzKeyVaultSecret -VaultName $KvName -Name 'sp-client-secret' -SecretValue (ConvertTo-SecureString $SpClientSecret -AsPlainText -Force) | Out-Null

# Search admin key (for local-only artifact creation, NOT stored in KV)
$SearchKey = (Get-AzSearchAdminKeyPair -ResourceGroupName $SpokeRg -ServiceName $AiSearchName).Primary

# Get secret URIs
$SpTenantIdUri     = (Get-AzKeyVaultSecret -VaultName $KvName -Name 'sp-tenant-id').Id
$SpClientIdUri     = (Get-AzKeyVaultSecret -VaultName $KvName -Name 'sp-client-id').Id
$SpClientSecretUri = (Get-AzKeyVaultSecret -VaultName $KvName -Name 'sp-client-secret').Id

Write-Ok "Secrets stored: sp-tenant-id, sp-client-id, sp-client-secret"

# Lock down KV: PE + disable public access
$kvPeName = "pe-$KvName"
if (-not (Get-AzPrivateEndpoint -ResourceGroupName $SpokeRg -Name $kvPeName -ErrorAction SilentlyContinue)) {
    $kvConn = New-AzPrivateLinkServiceConnection -Name "$kvPeName-conn" -PrivateLinkServiceId $KvId -GroupId 'vault'
    New-AzPrivateEndpoint -ResourceGroupName $SpokeRg -Name $kvPeName -Location $Location `
        -Subnet $peSubnetObj -PrivateLinkServiceConnection $kvConn | Out-Null
}
$kvZoneId = Get-DnsZoneId -Zone 'privatelink.vaultcore.azure.net'
if ($kvZoneId) {
    $kvCfg = New-AzPrivateDnsZoneConfig -Name 'privatelink-vaultcore-azure-net' -PrivateDnsZoneId $kvZoneId
    try {
        New-AzPrivateDnsZoneGroup -ResourceGroupName $SpokeRg -PrivateEndpointName $kvPeName `
            -Name 'default' -PrivateDnsZoneConfig $kvCfg -ErrorAction SilentlyContinue | Out-Null
    } catch { }
}
Update-AzKeyVault -VaultName $KvName -ResourceGroupName $SpokeRg -PublicNetworkAccess Disabled | Out-Null

Write-Ok "Key Vault: $KvName (private, RBAC-enabled)`n"

###############################################################################
# 7. Configure Function App settings
###############################################################################
Write-Section "Step 7: Configuring Function App"

$funcSettings = @{
    'SHAREPOINT_SITE_URL'             = $SpSiteUrl
    'SHAREPOINT_DRIVE_NAME'           = $env:SHAREPOINT_DRIVE_NAME
    'SHAREPOINT_FOLDER_PATH'          = (Get-EnvOrDefault 'SHAREPOINT_FOLDER_PATH' '/')
    'SHAREPOINT_INCLUDE_EXTENSIONS'   = (Get-EnvOrDefault 'SHAREPOINT_INCLUDE_EXTENSIONS' '')
    'SHAREPOINT_EXCLUDE_EXTENSIONS'   = (Get-EnvOrDefault 'SHAREPOINT_EXCLUDE_EXTENSIONS' '')
    'AZURE_TENANT_ID'                 = "@Microsoft.KeyVault(SecretUri=$SpTenantIdUri)"
    'AZURE_CLIENT_ID'                 = "@Microsoft.KeyVault(SecretUri=$SpClientIdUri)"
    'AZURE_CLIENT_SECRET'             = "@Microsoft.KeyVault(SecretUri=$SpClientSecretUri)"
    'AZURE_STORAGE_ACCOUNT_NAME'      = $StorageName
    'AZURE_BLOB_CONTAINER_NAME'       = $BlobContainerName
    'AZURE_BLOB_PREFIX'               = (Get-EnvOrDefault 'AZURE_BLOB_PREFIX' '')
    'SYNC_PERMISSIONS'                = (Get-EnvOrDefault 'SYNC_PERMISSIONS' 'true')
    'PERMISSIONS_DELTA_MODE'          = (Get-EnvOrDefault 'PERMISSIONS_DELTA_MODE' 'hash')
    'DELETE_ORPHANED_BLOBS'           = (Get-EnvOrDefault 'DELETE_ORPHANED_BLOBS' 'true')
    'SOFT_DELETE_ORPHANED_BLOBS'      = (Get-EnvOrDefault 'SOFT_DELETE_ORPHANED_BLOBS' 'true')
    'DRY_RUN'                         = (Get-EnvOrDefault 'DRY_RUN' 'false')
    'SYNC_PURVIEW_PROTECTION'         = (Get-EnvOrDefault 'SYNC_PURVIEW_PROTECTION' 'false')
    'SEARCH_SERVICE_NAME'             = $AiSearchName
    'SEARCH_RESOURCE_GROUP'           = $SpokeRg
    'API_VERSION'                     = (Get-EnvOrDefault 'API_VERSION' '2025-11-01')
    'INDEX_NAME'                      = (Get-EnvOrDefault 'INDEX_NAME' 'sharepoint-index')
    'INDEXER_NAME'                    = (Get-EnvOrDefault 'INDEXER_NAME' 'sharepoint-blob-indexer')
    'SKILLSET_NAME'                   = (Get-EnvOrDefault 'SKILLSET_NAME' 'sharepoint-sync-skillset')
    'DATASOURCE_NAME'                 = (Get-EnvOrDefault 'DATASOURCE_NAME' 'sharepoint-blob-ds')
    'OPENAI_RESOURCE_URI'             = $env:OPENAI_RESOURCE_URI
    'EMBEDDING_DEPLOYMENT_ID'         = $env:EMBEDDING_DEPLOYMENT_ID
    'EMBEDDING_MODEL_NAME'            = $env:EMBEDDING_MODEL_NAME
    'EMBEDDING_DIMENSIONS'            = $env:EMBEDDING_DIMENSIONS
    'SUBSCRIPTION_ID'                 = $Subscription
    'TIMER_SCHEDULE'                  = (Get-EnvOrDefault 'TIMER_SCHEDULE' '0 0 * * * *')
    'TIMER_SCHEDULE_FULL'             = (Get-EnvOrDefault 'TIMER_SCHEDULE_FULL' '0 0 3 * * *')
}
Update-AzFunctionAppSetting -ResourceGroupName $SpokeRg -Name $FuncAppName -AppSetting $funcSettings | Out-Null
Write-Ok "Function App settings configured`n"

###############################################################################
# 8. RBAC: Function App -> Foundry Storage
###############################################################################
Write-Section "Step 8: RBAC - Function App -> Storage"

$StorageId = (Get-AzStorageAccount -ResourceGroupName $SpokeRg -Name $StorageName).Id
try {
    New-AzRoleAssignment -ObjectId $FuncPrincipalId -RoleDefinitionName 'Storage Blob Data Contributor' `
        -Scope $StorageId -ErrorAction SilentlyContinue | Out-Null
} catch { }
Write-Ok "Function App -> Storage Blob Data Contributor`n"

###############################################################################
# 9. Shared Private Links (AI Search -> Storage + AI Services)
###############################################################################
Write-Section "Step 9: Shared Private Links"

$SearchMgmtApi = '2025-05-01'

if ($env:OPENAI_RESOURCE_URI -match '^https://([^.]+)\.') {
    $AiServicesName = $Matches[1]
} else {
    throw "Cannot parse AI Services name from OPENAI_RESOURCE_URI: $($env:OPENAI_RESOURCE_URI)"
}
$AiServicesAcct = Get-AzCognitiveServicesAccount -ResourceGroupName $SpokeRg -Name $AiServicesName
$AiServicesId   = $AiServicesAcct.Id

$splListUrl = "https://management.azure.com/subscriptions/$Subscription/resourceGroups/$SpokeRg/providers/Microsoft.Search/searchServices/$AiSearchName/sharedPrivateLinkResources?api-version=$SearchMgmtApi"
$splResp    = Invoke-AzRestMethod -Method GET -Uri $splListUrl
$existingSpls = if ($splResp.StatusCode -ge 200 -and $splResp.StatusCode -lt 300) {
    ($splResp.Content | ConvertFrom-Json).value
} else { @() }

function Get-ExistingSpl {
    param([string]$TargetId, [string]$GroupId)
    foreach ($v in $existingSpls) {
        $p = $v.properties
        if ($p.privateLinkResourceId -ieq $TargetId -and $p.groupId -eq $GroupId) {
            return $v.name
        }
    }
    return $null
}

function New-Spl {
    param([string]$Name, [string]$TargetId, [string]$GroupId, [string]$Message)
    $url  = "https://management.azure.com/subscriptions/$Subscription/resourceGroups/$SpokeRg/providers/Microsoft.Search/searchServices/$AiSearchName/sharedPrivateLinkResources/$Name`?api-version=$SearchMgmtApi"
    $body = @{
        properties = @{
            privateLinkResourceId = $TargetId
            groupId               = $GroupId
            requestMessage        = $Message
        }
    } | ConvertTo-Json -Depth 5
    Invoke-AzRestMethod -Method PUT -Uri $url -Payload $body | Out-Null
}

# SPL: AI Search -> Storage (blob)
$existingBlobSpl = Get-ExistingSpl -TargetId $StorageId -GroupId 'blob'
if ($existingBlobSpl) {
    Write-Ok "SPL for Storage/blob already exists: $existingBlobSpl (skipping)"
} else {
    New-Spl -Name 'spl-storage-blob' -TargetId $StorageId -GroupId 'blob' `
            -Message 'AI Search indexer needs access to SharePoint sync blobs'
    Write-Host "  ... SPL spl-storage-blob created. Waiting 30s for provisioning..."
    Start-Sleep -Seconds 30

    $pec = Get-AzPrivateEndpointConnection -PrivateLinkResourceId $StorageId -ErrorAction SilentlyContinue |
           Where-Object {
                $_.PrivateEndpoint.Id -match 'searchServices' -and
                $_.PrivateLinkServiceConnectionState.Status -eq 'Pending'
           } | Select-Object -First 1
    if ($pec) {
        try {
            Approve-AzPrivateEndpointConnection -ResourceId $pec.Id -Description 'Approved for AI Search indexer' -ErrorAction SilentlyContinue | Out-Null
            Write-Ok "SPL spl-storage-blob approved"
        } catch { Write-Host "  (auto-approve failed)" }
    } else {
        Write-Warn2 "PE connection not found or already approved"
    }
}

# SPL: AI Search -> AI Services (OpenAI)
$existingOpenAiSpl = Get-ExistingSpl -TargetId $AiServicesId -GroupId 'openai_account'
if ($existingOpenAiSpl) {
    Write-Ok "SPL for AI Services/openai_account already exists: $existingOpenAiSpl (skipping)"
} else {
    New-Spl -Name 'spl-openai' -TargetId $AiServicesId -GroupId 'openai_account' `
            -Message 'AI Search skillset needs access to OpenAI embeddings'
    Write-Ok "SPL spl-openai created"
}

# SPL: AI Search -> AI Services (Cognitive Services)
$existingCogSpl = Get-ExistingSpl -TargetId $AiServicesId -GroupId 'cognitiveservices_account'
if ($existingCogSpl) {
    Write-Ok "SPL for AI Services/cognitiveservices_account already exists: $existingCogSpl (skipping)"
} else {
    New-Spl -Name 'spl-cognitive' -TargetId $AiServicesId -GroupId 'cognitiveservices_account' `
            -Message 'AI Search skillset needs access to Cognitive Services (OCR)'
    Write-Ok "SPL spl-cognitive created"
}

$newSplCreated = (-not $existingOpenAiSpl) -or (-not $existingCogSpl)
if ($newSplCreated) {
    Write-Host "  ... Waiting 60s for AI Services SPL provisioning..."
    Start-Sleep -Seconds 60
    $pendingPecs = Get-AzPrivateEndpointConnection -PrivateLinkResourceId $AiServicesId -ErrorAction SilentlyContinue |
                   Where-Object { $_.PrivateLinkServiceConnectionState.Status -eq 'Pending' }
    foreach ($pec in $pendingPecs) {
        try {
            Approve-AzPrivateEndpointConnection -ResourceId $pec.Id -Description 'Approved for AI Search skillset' -ErrorAction SilentlyContinue | Out-Null
        } catch { }
    }
}
Write-Ok "All Shared Private Links in place`n"

###############################################################################
# 10. RBAC: AI Search -> AI Services
###############################################################################
Write-Section "Step 10: RBAC - AI Search -> AI Services"

$SearchService  = Get-AzSearchService -ResourceGroupName $SpokeRg -Name $AiSearchName
$SearchIdentity = $SearchService.Identity.PrincipalId

foreach ($role in 'Cognitive Services OpenAI User','Cognitive Services User') {
    try {
        New-AzRoleAssignment -ObjectId $SearchIdentity -RoleDefinitionName $role `
            -Scope $AiServicesId -ErrorAction SilentlyContinue | Out-Null
        Write-Ok "AI Search -> $role"
    } catch { Write-Ok "AI Search -> $role (already present)" }
}

# Enable trusted service bypass on AI Services
Write-Host "  Enabling trusted service bypass on AI Services..."
$bypassUrl  = "https://management.azure.com$AiServicesId" + "?api-version=2024-10-01"
$bypassBody = '{"properties": {"networkAcls": {"bypass": "AzureServices"}}}'
Invoke-AzRestMethod -Method PATCH -Uri $bypassUrl -Payload $bypassBody | Out-Null
Write-Ok "AI Services: trusted service bypass enabled`n"

###############################################################################
# 11. AI Search artifacts: Index, Data Source, Skillset, Indexer
###############################################################################
Write-Section "Step 11: Creating AI Search Artifacts (full pipeline)"

$SearchEndpoint = "https://$AiSearchName.search.windows.net"
$Idx       = Get-EnvOrDefault 'INDEX_NAME'      'sharepoint-index'
$Ds        = Get-EnvOrDefault 'DATASOURCE_NAME' 'sharepoint-blob-ds'
$Ss        = Get-EnvOrDefault 'SKILLSET_NAME'   'sharepoint-sync-skillset'
$Idxr      = Get-EnvOrDefault 'INDEXER_NAME'    'sharepoint-blob-indexer'
$OpenAiUri = $env:OPENAI_RESOURCE_URI
$EmbDeploy = $env:EMBEDDING_DEPLOYMENT_ID
$EmbModel  = $env:EMBEDDING_MODEL_NAME
$EmbDim    = $env:EMBEDDING_DIMENSIONS
$ApiVer    = '2024-11-01-preview'
$SearchAccessMode = Get-EnvOrDefault 'SEARCH_ACCESS_MODE' 'toggle-public'

if ($SearchAccessMode -eq 'private') {
    Write-Host "  SEARCH_ACCESS_MODE=private - using private endpoint (public access NOT toggled)."
    try {
        $null = Invoke-RestMethod -Uri "$SearchEndpoint/servicestats?api-version=$ApiVer" `
            -Headers @{ 'api-key' = $SearchKey } -TimeoutSec 10 -ErrorAction Stop
        Write-Ok "Private endpoint reachable - proceeding."
    } catch {
        Write-Fail "Cannot reach $SearchEndpoint from this machine."
        Write-Host "     You are in SEARCH_ACCESS_MODE=private but the Search private endpoint is not reachable."
        Write-Host "     Connect to the VNet (VPN / bastion / jumpbox) or switch to SEARCH_ACCESS_MODE=toggle-public."
        exit 1
    }
} else {
    Write-Host "  Temporarily enabling AI Search public access (SEARCH_ACCESS_MODE=toggle-public)..."
    try {
        Set-AzSearchService -ResourceGroupName $SpokeRg -Name $AiSearchName -PublicNetworkAccess Enabled -ErrorAction Stop | Out-Null
    } catch {
        Write-Fail "Failed to enable public access on AI Search."
        Write-Host $_.Exception.Message
        Write-Host "     This usually means an Azure Policy is denying publicNetworkAccess changes."
        Write-Host "     Set SEARCH_ACCESS_MODE=private in sharepoint-sync.env and run this script from inside the spoke VNet."
        exit 1
    }
    Start-Sleep -Seconds 15
}

# Clean up old artifacts
Write-Host "  Cleaning up old artifacts..."
$searchHeaders = @{ 'api-key' = $SearchKey; 'Content-Type' = 'application/json' }
foreach ($suffix in "indexers/$Idxr","skillsets/$Ss","indexes/$Idx","datasources/$Ds") {
    try {
        Invoke-RestMethod -Method DELETE -Uri "$SearchEndpoint/$suffix`?api-version=$ApiVer" -Headers $searchHeaders -ErrorAction SilentlyContinue | Out-Null
    } catch { }
}
Start-Sleep -Seconds 5

function Invoke-SearchPut {
    param([string]$Suffix, [string]$Label, $Body)
    $json = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 30 }
    try {
        $resp = Invoke-WebRequest -Method PUT -Uri "$SearchEndpoint/$Suffix`?api-version=$ApiVer" `
            -Headers $searchHeaders -Body $json -ErrorAction Stop -SkipHttpErrorCheck
        if ($resp.StatusCode -notin 200,201,204) {
            Write-Fail "$Label create failed (HTTP $($resp.StatusCode)):"
            Write-Host $resp.Content
            exit 1
        }
    } catch {
        Write-Fail "$Label create failed: $($_.Exception.Message)"
        exit 1
    }
}

# --- Index ---
$semanticBlock = $null
if ($env:SEMANTIC_CONFIG_ENABLED -eq 'true') {
    $semanticBlock = @{
        defaultConfiguration = "$Idx-semantic-configuration"
        configurations = @(@{
            name = "$Idx-semantic-configuration"
            prioritizedFields = @{
                titleField                 = @{ fieldName = 'title' }
                prioritizedContentFields   = @(@{ fieldName = 'chunk' })
                prioritizedKeywordsFields  = @()
            }
        })
    }
}

$indexBody = [ordered]@{
    name   = $Idx
    fields = @(
        @{ name='chunk_id';                type='Edm.String';                key=$true;  searchable=$true;  filterable=$false; retrievable=$true; stored=$true; sortable=$true; analyzer='keyword' }
        @{ name='acl_user_ids';            type='Edm.String';                searchable=$true;  filterable=$true;  retrievable=$true; stored=$true; sortable=$false }
        @{ name='acl_group_ids';           type='Edm.String';                searchable=$true;  filterable=$true;  retrievable=$true; stored=$true; sortable=$false }
        @{ name='purview_label_name';      type='Edm.String';                searchable=$false; filterable=$true;  retrievable=$true; stored=$true; facetable=$true }
        @{ name='purview_is_encrypted';    type='Edm.String';                searchable=$false; filterable=$true;  retrievable=$true; stored=$true; facetable=$true }
        @{ name='purview_protection_status';type='Edm.String';               searchable=$false; filterable=$true;  retrievable=$true; stored=$true; facetable=$true }
        @{ name='text_parent_id';          type='Edm.String';                searchable=$false; filterable=$true;  retrievable=$true; stored=$true }
        @{ name='chunk';                   type='Edm.String';                searchable=$true;  filterable=$false; retrievable=$true; stored=$true }
        @{ name='title';                   type='Edm.String';                searchable=$true;  filterable=$false; retrievable=$true; stored=$true }
        @{ name='text_vector';             type='Collection(Edm.Single)';    searchable=$true;  filterable=$false; retrievable=$true; stored=$true; dimensions=[int]$EmbDim; vectorSearchProfile="$Idx-azureOpenAi-text-profile" }
        @{ name='case_id';                 type='Edm.String';                searchable=$false; filterable=$true;  retrievable=$true; stored=$true }
        @{ name='original_file_name';      type='Edm.String';                searchable=$true;  filterable=$false; retrievable=$true; stored=$true }
        @{ name='url';                     type='Edm.String';                searchable=$false; filterable=$false; retrievable=$true; stored=$true }
    )
    similarity   = @{ '@odata.type' = '#Microsoft.Azure.Search.BM25Similarity' }
    vectorSearch = @{
        algorithms = @(@{
            name = "$Idx-algorithm"
            kind = 'hnsw'
            hnswParameters = @{
                metric          = $env:VECTOR_METRIC
                m               = [int]$env:HNSW_M
                efConstruction  = [int]$env:HNSW_EF_CONSTRUCTION
                efSearch        = [int]$env:HNSW_EF_SEARCH
            }
        })
        profiles = @(@{
            name       = "$Idx-azureOpenAi-text-profile"
            algorithm  = "$Idx-algorithm"
            vectorizer = "$Idx-azureOpenAi-text-vectorizer"
        })
        vectorizers = @(@{
            name = "$Idx-azureOpenAi-text-vectorizer"
            kind = 'azureOpenAI'
            azureOpenAIParameters = @{
                resourceUri  = $OpenAiUri
                deploymentId = $EmbDeploy
                modelName    = $EmbModel
            }
        })
        compressions = @()
    }
}
if ($semanticBlock) { $indexBody.semantic = $semanticBlock }

Invoke-SearchPut -Suffix "indexes/$Idx" -Label "Index $Idx" -Body $indexBody
Write-Ok "Index: $Idx (HNSW m=$($env:HNSW_M) efC=$($env:HNSW_EF_CONSTRUCTION) efS=$($env:HNSW_EF_SEARCH) metric=$($env:VECTOR_METRIC), semantic=$($env:SEMANTIC_CONFIG_ENABLED))"

# --- Data Source ---
$StorageResourceId = "/subscriptions/$Subscription/resourceGroups/$SpokeRg/providers/Microsoft.Storage/storageAccounts/$StorageName"
$dsBody = @{
    name        = $Ds
    type        = 'azureblob'
    credentials = @{ connectionString = "ResourceId=$StorageResourceId;" }
    container   = @{ name = $BlobContainerName }
    dataDeletionDetectionPolicy = @{
        '@odata.type'         = '#Microsoft.Azure.Search.SoftDeleteColumnDeletionDetectionPolicy'
        softDeleteColumnName  = 'IsDeleted'
        softDeleteMarkerValue = 'true'
    }
}
Invoke-SearchPut -Suffix "datasources/$Ds" -Label "Data Source $Ds" -Body $dsBody
Write-Ok "Data Source: $Ds (managed identity, soft-delete detection)"

# --- Skillset ---
$AiServicesKey = (Get-AzCognitiveServicesAccountKey -ResourceGroupName $SpokeRg -Name $AiServicesName).Key1
$AiServicesSubdomain = "https://$AiServicesName.cognitiveservices.azure.com"

$skillsetBody = @{
    name        = $Ss
    description = 'Skillset with OCR, text chunking, and Azure OpenAI embeddings via Foundry'
    cognitiveServices = @{
        '@odata.type' = '#Microsoft.Azure.Search.AIServicesByKey'
        description   = 'AI Services via trusted service bypass'
        key           = $AiServicesKey
        subdomainUrl  = $AiServicesSubdomain
    }
    skills = @(
        @{
            '@odata.type'        = '#Microsoft.Skills.Vision.OcrSkill'
            name                 = 'ocr-skill'
            description          = 'OCR skill to extract text from images'
            context              = '/document/normalized_images/*'
            lineEnding           = 'Space'
            defaultLanguageCode  = 'en'
            detectOrientation    = $true
            inputs  = @(@{ name='image'; source='/document/normalized_images/*' })
            outputs = @(@{ name='text';  targetName='text' })
        },
        @{
            '@odata.type'  = '#Microsoft.Skills.Text.MergeSkill'
            name           = 'merge-skill'
            description    = 'Merge OCR text from images with document content'
            context        = '/document'
            insertPreTag   = ' '
            insertPostTag  = ' '
            inputs = @(
                @{ name='text';          source='/document/content' },
                @{ name='itemsToInsert'; source='/document/normalized_images/*/text' },
                @{ name='offsets';       source='/document/normalized_images/*/contentOffset' }
            )
            outputs = @(@{ name='mergedText'; targetName='mergedText' })
        },
        @{
            '@odata.type'        = '#Microsoft.Skills.Text.SplitSkill'
            name                 = 'split-skill'
            description          = 'Split skill to chunk documents'
            context              = '/document'
            defaultLanguageCode  = 'en'
            textSplitMode        = $env:CHUNK_SPLIT_MODE
            unit                 = $env:CHUNK_UNIT
            maximumPageLength    = [int]$env:CHUNK_SIZE
            pageOverlapLength    = [int]$env:CHUNK_OVERLAP
            inputs  = @(@{ name='text';      source='/document/mergedText' })
            outputs = @(@{ name='textItems'; targetName='pages' })
        },
        @{
            '@odata.type' = '#Microsoft.Skills.Text.AzureOpenAIEmbeddingSkill'
            name          = 'text-embedding-skill'
            description   = 'Azure OpenAI Embedding skill for text chunks via Foundry'
            context       = '/document/pages/*'
            resourceUri   = $OpenAiUri
            deploymentId  = $EmbDeploy
            dimensions    = [int]$EmbDim
            modelName     = $EmbModel
            inputs  = @(@{ name='text';      source='/document/pages/*' })
            outputs = @(@{ name='embedding'; targetName='text_vector' })
        }
    )
    indexProjections = @{
        selectors = @(@{
            targetIndexName    = $Idx
            parentKeyFieldName = 'text_parent_id'
            sourceContext      = '/document/pages/*'
            mappings = @(
                @{ name='text_vector';               source='/document/pages/*/text_vector' },
                @{ name='chunk';                     source='/document/pages/*' },
                @{ name='title';                     source='/document/metadata_storage_name' },
                @{ name='original_file_name';        source='/document/sharepoint_web_url' },
                @{ name='acl_user_ids';              source='/document/user_ids' },
                @{ name='acl_group_ids';             source='/document/group_ids' },
                @{ name='purview_label_name';        source='/document/purview_label_name' },
                @{ name='purview_is_encrypted';      source='/document/purview_is_encrypted' },
                @{ name='purview_protection_status'; source='/document/purview_protection_status' },
                @{ name='url';                       source='/document/sharepoint_web_url' }
            )
        })
        parameters = @{ projectionMode = 'skipIndexingParentDocuments' }
    }
}
Invoke-SearchPut -Suffix "skillsets/$Ss" -Label "Skillset $Ss" -Body $skillsetBody
Write-Ok "Skillset: $Ss (OCR -> merge -> chunk -> embed)"

# --- Indexer ---
$indexerBody = @{
    name            = $Idxr
    dataSourceName  = $Ds
    skillsetName    = $Ss
    targetIndexName = $Idx
    parameters = @{
        maxFailedItems         = [int]$env:INDEXER_MAX_FAILED_ITEMS
        maxFailedItemsPerBatch = [int]$env:INDEXER_MAX_FAILED_PER_BATCH
        configuration = @{
            executionEnvironment                          = 'private'
            dataToExtract                                 = 'contentAndMetadata'
            imageAction                                   = 'generateNormalizedImages'
            parsingMode                                   = 'default'
            indexedFileNameExtensions                     = '.pdf,.docx,.doc,.pptx,.ppt,.xlsx,.xls,.txt,.md,.html,.csv,.json,.rtf,.eml,.msg'
            failOnUnsupportedContentType                  = $false
            failOnUnprocessableDocument                   = $false
            indexStorageMetadataOnlyForOversizedDocuments = $true
        }
    }
    schedule = @{ interval = $env:INDEXER_SCHEDULE_INTERVAL }
    fieldMappings = @(
        @{ sourceFieldName='metadata_storage_name'; targetFieldName='title' },
        @{ sourceFieldName='caseId';                targetFieldName='case_id' },
        @{ sourceFieldName='sharepoint_web_url';    targetFieldName='original_file_name' },
        @{ sourceFieldName='sharepoint_web_url';    targetFieldName='url' }
    )
    outputFieldMappings = @()
}
Invoke-SearchPut -Suffix "indexers/$Idxr" -Label "Indexer $Idxr" -Body $indexerBody
Write-Ok "Indexer: $Idxr (skillset=$Ss, schedule=$($env:INDEXER_SCHEDULE_INTERVAL), private execution)"

if ($SearchAccessMode -eq 'private') {
    Write-Info "SEARCH_ACCESS_MODE=private - public access was never touched."
} else {
    Set-AzSearchService -ResourceGroupName $SpokeRg -Name $AiSearchName -PublicNetworkAccess Disabled | Out-Null
    Write-Ok "AI Search locked down"
}
Write-Host ""

###############################################################################
# 11b. Patch all indexers to Private execution
###############################################################################
Write-Section "Step 11b: Ensuring all indexers use Private execution"

$SearchKey = (Get-AzSearchAdminKeyPair -ResourceGroupName $SpokeRg -ServiceName $AiSearchName).Primary
$idxListResp = Invoke-RestMethod -Method GET `
    -Uri "$SearchEndpoint/indexers?api-version=2024-07-01&`$select=name" `
    -Headers @{ 'api-key' = $SearchKey }
$idxList = @($idxListResp.value | ForEach-Object { $_.name })

foreach ($idxrName in $idxList) {
    if (-not $idxrName) { continue }
    $cur = Invoke-RestMethod -Method GET `
        -Uri "$SearchEndpoint/indexers/$idxrName`?api-version=2024-07-01" `
        -Headers @{ 'api-key' = $SearchKey }
    if (-not $cur.parameters) { $cur | Add-Member -NotePropertyName parameters -NotePropertyValue (@{}) -Force }
    if (-not $cur.parameters.configuration) { $cur.parameters | Add-Member -NotePropertyName configuration -NotePropertyValue (@{}) -Force }
    $envCur = $cur.parameters.configuration.executionEnvironment
    if ($null -eq $envCur -or $envCur.ToLower() -ne 'private') {
        $cur.parameters.configuration.executionEnvironment = 'Private'
        $newJson = $cur | ConvertTo-Json -Depth 30
        $resp = Invoke-WebRequest -Method PUT `
            -Uri "$SearchEndpoint/indexers/$idxrName`?api-version=2024-07-01" `
            -Headers @{ 'api-key' = $SearchKey; 'Content-Type' = 'application/json' } `
            -Body $newJson -SkipHttpErrorCheck
        Write-Ok "$idxrName: patched to Private (HTTP $($resp.StatusCode))"
    } else {
        Write-Info "$idxrName: already Private"
    }
}
Write-Host ""

###############################################################################
# 12. Firewall Rules
###############################################################################
$SpSyncFqdns = @(
    'graph.microsoft.com'
    'login.microsoftonline.com'
    '*.sharepoint.com'
    '*.applicationinsights.azure.com'
    '*.in.applicationinsights.azure.com'
    '*.livediagnostics.monitor.azure.com'
    'dc.services.visualstudio.com'
    '*.services.visualstudio.com'
)

if ($FwMode -ne 'azure') {
    Write-Section "Step 12: Firewall Rules (SKIPPED - FW_MODE=$FwMode)"
    Write-Warn2 "Azure Firewall rule creation skipped."
    Write-Host "  You must allow the following egress FQDNs on your 3rd-party firewall"
    Write-Host "  (source: spoke address space $(Get-EnvOrDefault 'SPOKE_ADDRESS_SPACE' '<your-spoke-cidr>'), dest: HTTPS/443):"
    foreach ($f in $SpSyncFqdns) { Write-Host "     - $f" }
    Write-Host ""
} else {
    Write-Section "Step 12: Adding Firewall Rules"

    $fwPolicy = Get-AzFirewallPolicy -Name $FwPolicyName -ResourceGroupName $FwPolicyRg
    $rcg = Get-AzFirewallPolicyRuleCollectionGroup -AzureFirewallPolicy $fwPolicy -Name 'FoundryAppRules' -ErrorAction SilentlyContinue
    if (-not $rcg) {
        $rule = New-AzFirewallPolicyApplicationRule -Name 'SharePointGraph' `
            -SourceAddress (Get-EnvOrDefault 'SPOKE_ADDRESS_SPACE' '10.100.0.0/16') `
            -Protocol 'Https=443' `
            -TargetFqdn $SpSyncFqdns
        $collection = New-AzFirewallPolicyFilterRuleCollection -Name 'AllowSharePointSync' `
            -Priority 400 -ActionType Allow -Rule $rule
        New-AzFirewallPolicyRuleCollectionGroup -Name 'FoundryAppRules' -Priority 300 `
            -RuleCollection $collection -FirewallPolicyObject $fwPolicy | Out-Null
    } else {
        $existing = $rcg.Properties.RuleCollection | Where-Object Name -eq 'AllowSharePointSync'
        if (-not $existing) {
            $rule = New-AzFirewallPolicyApplicationRule -Name 'SharePointGraph' `
                -SourceAddress (Get-EnvOrDefault 'SPOKE_ADDRESS_SPACE' '10.100.0.0/16') `
                -Protocol 'Https=443' `
                -TargetFqdn $SpSyncFqdns
            $collection = New-AzFirewallPolicyFilterRuleCollection -Name 'AllowSharePointSync' `
                -Priority 400 -ActionType Allow -Rule $rule
            $rcg.Properties.RuleCollection += $collection
            Set-AzFirewallPolicyRuleCollectionGroup -Name 'FoundryAppRules' -Priority 300 `
                -RuleCollection $rcg.Properties.RuleCollection -FirewallPolicyObject $fwPolicy | Out-Null
        } else {
            Write-Host "  (rule may already exist)"
        }
    }
    Write-Ok ("Firewall rules: " + ($SpSyncFqdns -join ' '))
    Write-Host ""
}

###############################################################################
# 13. Publish Sync Code (Flex Consumption - identity auth, no Oryx)
###############################################################################
Write-Section "Step 13: Publishing Sync Code"

if (-not (Test-Path (Join-Path $SyncSrcDir 'host.json'))) {
    Write-Fail "Vendored sync source not found at $SyncSrcDir"
    Write-Host "     Expected deployment/sharepoint-sync-func/host.json"
    exit 1
}
$FuncSrcDir = $SyncSrcDir
Write-Host "  Source: $FuncSrcDir (vendored)"

try {
    Remove-AzFunctionAppSetting -ResourceGroupName $SpokeRg -Name $FuncAppName `
        -AppSettingName @('SCM_DO_BUILD_DURING_DEPLOYMENT','ENABLE_ORYX_BUILD') -ErrorAction SilentlyContinue | Out-Null
} catch { }

$PkgDir = Join-Path ([System.IO.Path]::GetTempPath()) ("sp-sync-pkg-" + [Guid]::NewGuid().ToString('N').Substring(0,8))
New-Item -ItemType Directory -Path $PkgDir | Out-Null

if (-not (Get-Command dotnet -ErrorAction SilentlyContinue)) {
    Write-Fail "dotnet SDK is required to publish the Function App."
    Write-Host "     Install the .NET 10 SDK: https://dotnet.microsoft.com/download"
    exit 1
}

Write-Host "  Publishing .NET 10 Function App project..."
& dotnet publish (Join-Path $FuncSrcDir 'SharePointSyncFunc.csproj') -c Release -o $PkgDir /p:UseAppHost=false
if ($LASTEXITCODE -ne 0) { throw "dotnet publish failed (exit $LASTEXITCODE)" }
Write-Ok "Published to $PkgDir"

$DeployZip = Join-Path ([System.IO.Path]::GetTempPath()) ("sp-sync-deploy-" + [Guid]::NewGuid().ToString('N').Substring(0,8) + ".zip")
Compress-Archive -Path (Join-Path $PkgDir '*') -DestinationPath $DeployZip -Force
$zipSize = "{0:N1} MB" -f ((Get-Item $DeployZip).Length / 1MB)
Write-Host "  Zip size: $zipSize"

$ScmHost = "$FuncAppName.scm.azurewebsites.net"
$ArmToken = (Get-AzAccessToken -ResourceUrl 'https://management.azure.com/').Token

$publishOk = $false
for ($attempt = 1; $attempt -le 5; $attempt++) {
    Write-Host "  Publish attempt $attempt/5 (SCM /api/publish)..."
    try {
        $resp = Invoke-WebRequest -Method POST `
            -Uri "https://$ScmHost/api/publish?RemoteBuild=false&Deployer=az_cli" `
            -Headers @{ 'Authorization' = "Bearer $ArmToken"; 'Content-Type' = 'application/zip' } `
            -InFile $DeployZip -TimeoutSec 900 -SkipHttpErrorCheck
        if ($resp.StatusCode -in 200,202) {
            $preview = $resp.Content
            if ($preview -is [byte[]]) { $preview = [Text.Encoding]::UTF8.GetString($preview) }
            if ($preview.Length -gt 200) { $preview = $preview.Substring(0,200) }
            Write-Ok "Accepted (HTTP $($resp.StatusCode)): $preview"
            $publishOk = $true
            break
        } else {
            $preview = $resp.Content
            if ($preview -is [byte[]]) { $preview = [Text.Encoding]::UTF8.GetString($preview) }
            if ($preview.Length -gt 300) { $preview = $preview.Substring(0,300) }
            Write-Warn2 "HTTP $($resp.StatusCode) - $preview"
        }
    } catch {
        Write-Warn2 "Error: $($_.Exception.Message)"
    }
    if ($attempt -lt 5) { Start-Sleep -Seconds 30 }
}

Remove-Item -Recurse -Force $PkgDir -ErrorAction SilentlyContinue
Remove-Item -Force $DeployZip -ErrorAction SilentlyContinue

if (-not $publishOk) {
    Write-Fail "Function App publish failed after 5 attempts."
    Write-Host "     Check your machine can reach https://$ScmHost (VPN/private DNS)."
    exit 1
}

Write-Host "  Restarting Function App..."
Restart-AzFunctionApp -ResourceGroupName $SpokeRg -Name $FuncAppName -Force | Out-Null
Write-Ok "Sync code deployed (Flex Consumption, .NET 10 isolated)`n"

###############################################################################
# 14. Foundry Agent with azure_ai_search tool
###############################################################################
Write-Section "Step 14: Configuring Foundry Agent"

$AiServices = if ($AiServicesName) { $AiServicesName } else {
    if ($env:OPENAI_RESOURCE_URI -match '^https://([^.]+)\.') { $Matches[1] } else { '' }
}
$Project    = Get-EnvOrDefault 'FOUNDRY_PROJECT_NAME' ''
$AgentName  = Get-EnvOrDefault 'FOUNDRY_AGENT_NAME'   'sharepoint-search-agent'
$AgentModel = Get-EnvOrDefault 'FOUNDRY_AGENT_MODEL'  'gpt-4.1'

$DefaultAgentInstructions = @"
You are a grounded assistant over the SharePoint knowledge source (Azure AI Search index ``sharepoint-index``).

- For EVERY user question, call the ``azure_ai_search`` tool first.
- Answer ONLY from the tool results. Never answer from general knowledge or the internet.
- If the tool returns no relevant results, reply exactly: "I don't know - the answer is not in the knowledge source."

How to extract the SharePoint URL for citations:
Each search result has a ``content`` field. The LAST two non-empty lines of ``content`` always are:
  <document filename>
  <SharePoint URL starting with https://...sharepoint.com/...>
Use that trailing URL as the citation target.

Citation output format - CRITICAL:
- DO NOT use markdown link syntax [text](url).
- DO NOT use markdown bold or italic.
- DO NOT wrap the URL in backticks.
- DO print the URL as a bare, plain URL on its own line.

At the end of your answer, on a new paragraph, write the exact heading line:
מקורות:

Then, for each distinct document you cited, print TWO consecutive lines:
  Line 1: the plain document title.
  Line 2: the bare SharePoint URL.
Leave a blank line between sources.

Rules:
- The SharePoint URL must be the last line of the result's ``content``, must start with https://, and must contain ``sharepoint.com``.
- De-duplicate sources by URL.
- Reply in the same language as the user's question.
"@
$AgentInstructions = Get-EnvOrDefault 'FOUNDRY_AGENT_INSTRUCTIONS' $DefaultAgentInstructions

$AgentToken    = $null
$SearchConnectionId = $null
$FoundryEndpoint = $null
$AgentApiVer   = '2025-05-15-preview'

if (-not $Project) {
    Write-Warn2 "FOUNDRY_PROJECT_NAME not set - skipping agent configuration."
    Write-Host "     Set it in sharepoint-sync.env and re-run, or configure the agent manually."
} else {
    $FoundryEndpoint = "https://$AiServices.services.ai.azure.com/api/projects/$Project"
    try {
        $AgentToken = (Get-AzAccessToken -ResourceUrl 'https://ai.azure.com').Token
    } catch { $AgentToken = $null }

    if (-not $AgentToken) {
        Write-Warn2 "Could not get Foundry API token - skipping agent configuration."
        Write-Host "     Ensure you are logged in with: Connect-AzAccount"
    } else {
        $SearchConnectionName = $AiSearchName
        try {
            $connResp = Invoke-RestMethod -Method GET `
                -Uri "$FoundryEndpoint/connections/$SearchConnectionName`?api-version=$AgentApiVer" `
                -Headers @{ 'Authorization' = "Bearer $AgentToken" } -ErrorAction Stop
            $SearchConnectionId = $connResp.id
        } catch { $SearchConnectionId = $null }

        if (-not $SearchConnectionId) {
            Write-Warn2 "Could not find project connection '$SearchConnectionName'."
            Write-Host "     Create it in the Foundry portal: Project -> Operate -> Admin -> Add connection -> Azure AI Search"
            Write-Host "     Then re-run this script."
        } else {
            Write-Host "  Using connection: $SearchConnectionId"

            $qt = $env:AGENT_QUERY_TYPE
            $usesVector   = $qt -in 'vector','vectorSemanticHybrid'
            $usesSemantic = $qt -in 'semantic','vectorSemanticHybrid'
            if ($usesSemantic -and $env:SEMANTIC_CONFIG_ENABLED -ne 'true') {
                throw "AGENT_QUERY_TYPE=$qt requires SEMANTIC_CONFIG_ENABLED=true"
            }
            $idxCfg = @{
                project_connection_id = $SearchConnectionId
                index_name            = $Idx
                query_type            = $qt
                fieldsMapping = @{
                    urlField        = 'url'
                    titleField      = 'title'
                    contentFields   = @('chunk')
                    filepathField   = 'title'
                    vectorFields    = if ($usesVector) { @('text_vector') } else { @() }
                }
            }
            if ($usesSemantic) { $idxCfg.semantic_configuration = "$Idx-semantic-configuration" }

            $agentBody = @{
                definition = @{
                    kind         = 'prompt'
                    model        = $AgentModel
                    instructions = $AgentInstructions
                    tools = @(@{
                        type             = 'azure_ai_search'
                        azure_ai_search  = @{ indexes = @($idxCfg) }
                    })
                }
            } | ConvertTo-Json -Depth 20

            try {
                $agentResp = Invoke-RestMethod -Method POST `
                    -Uri "$FoundryEndpoint/agents/$AgentName/versions?api-version=$AgentApiVer" `
                    -Headers @{ 'Authorization' = "Bearer $AgentToken"; 'Content-Type' = 'application/json' } `
                    -Body $agentBody -ErrorAction Stop
                $agentVersion = $agentResp.version
                if ($agentVersion) {
                    Write-Ok "Agent '$AgentName' version $agentVersion created"
                    Write-Host "     Tool: azure_ai_search -> $Idx (query_type=$qt)"
                    Write-Host "     Model: $AgentModel"
                    Write-Host "     Citations: url_citation (links to SharePoint document URLs)"
                } else {
                    Write-Warn2 "Agent creation may have failed."
                    Write-Host ($agentResp | ConvertTo-Json -Depth 5 | Out-String)
                }
            } catch {
                Write-Warn2 "Agent creation failed: $($_.Exception.Message)"
                Write-Host "     You can configure the agent manually in the Foundry portal."
            }
        }
    }
}
Write-Host ""

###############################################################################
# 14b. Agentic Retrieval (opt-in)
###############################################################################
if ($env:USE_AGENTIC_RETRIEVAL -ne 'true') {
    Write-Section "Step 14b: Agentic Retrieval (SKIPPED - USE_AGENTIC_RETRIEVAL=false)"
    Write-Host ""
} else {
    Write-Section "Step 14b: Agentic Retrieval (Knowledge Source + KB + MCP agent)"

    if (-not $Project -or -not $AgentToken) {
        Write-Warn2 "FOUNDRY_PROJECT_NAME not set or auth token missing - skipping."
    } else {
        $KsName  = $env:AGENTIC_KS_NAME
        $KbName  = $env:AGENTIC_KB_NAME
        $KbAgentName     = $env:AGENTIC_AGENT_NAME
        $ProjectConnName = $env:AGENTIC_PROJECT_CONN_NAME
        $KbApiVer = '2025-11-01-preview'
        $AoaiEndpoint = "https://$AiServices.cognitiveservices.azure.com"

        $SearchMi  = (Get-AzSearchService -ResourceGroupName $SpokeRg -Name $AiSearchName).Identity.PrincipalId
        $ProjectMi = (Get-AzCognitiveServicesAccount -ResourceGroupName $SpokeRg -Name $AiServices).Identity.PrincipalId
        $SearchId  = (Get-AzSearchService -ResourceGroupName $SpokeRg -Name $AiSearchName).Id

        try {
            New-AzRoleAssignment -ObjectId $SearchMi -RoleDefinitionName 'Cognitive Services User' -Scope $AiServicesId -ErrorAction SilentlyContinue | Out-Null
            Write-Ok "Search MI -> Cognitive Services User on AI Services"
        } catch { Write-Info "Search MI role already present" }
        try {
            New-AzRoleAssignment -ObjectId $ProjectMi -RoleDefinitionName 'Search Index Data Reader' -Scope $SearchId -ErrorAction SilentlyContinue | Out-Null
            Write-Ok "Project MI -> Search Index Data Reader on Search"
        } catch { Write-Info "Project MI Search Index Data Reader already present" }
        try {
            New-AzRoleAssignment -ObjectId $ProjectMi -RoleDefinitionName 'Search Service Contributor' -Scope $SearchId -ErrorAction SilentlyContinue | Out-Null
            Write-Ok "Project MI -> Search Service Contributor on Search"
        } catch { Write-Info "Project MI Search Service Contributor already present" }

        # Knowledge Source
        $ksBody = @{
            name = $KsName
            kind = 'searchIndex'
            description = 'SharePoint index wrapper for agentic retrieval'
            searchIndexParameters = @{
                searchIndexName  = $Idx
                sourceDataFields = @(@{name='title'},@{name='chunk'},@{name='url'})
            }
        } | ConvertTo-Json -Depth 10
        try {
            Invoke-RestMethod -Method PUT -Uri "$SearchEndpoint/knowledgesources/$KsName`?api-version=$KbApiVer" `
                -Headers @{ 'api-key' = $SearchKey; 'Content-Type' = 'application/json' } -Body $ksBody | Out-Null
            Write-Ok "Knowledge Source: $KsName"
        } catch {
            Write-Fail "KS failed: $($_.Exception.Message)"
            exit 1
        }

        # Knowledge Base
        $kbBody = @{
            name = $KbName
            description = 'Agentic retrieval KB over SharePoint'
            knowledgeSources = @(@{ name = $KsName })
            models = @(@{
                kind = 'azureOpenAI'
                azureOpenAIParameters = @{
                    resourceUri  = $AoaiEndpoint
                    deploymentId = $env:AGENTIC_PLANNER_MODEL
                    modelName    = $env:AGENTIC_PLANNER_MODEL
                }
            })
            retrievalReasoningEffort = @{ kind = $env:AGENTIC_REASONING_EFFORT }
            outputMode = $env:AGENTIC_OUTPUT_MODE
        } | ConvertTo-Json -Depth 10
        try {
            Invoke-RestMethod -Method PUT -Uri "$SearchEndpoint/knowledgebases/$KbName`?api-version=$KbApiVer" `
                -Headers @{ 'api-key' = $SearchKey; 'Content-Type' = 'application/json' } -Body $kbBody | Out-Null
            Write-Ok "Knowledge Base: $KbName (planner=$($env:AGENTIC_PLANNER_MODEL), effort=$($env:AGENTIC_REASONING_EFFORT), mode=$($env:AGENTIC_OUTPUT_MODE))"
        } catch {
            Write-Fail "KB failed: $($_.Exception.Message)"
            exit 1
        }

        # Project connection -> KB MCP endpoint
        $McpEndpoint = "$SearchEndpoint/knowledgebases/$KbName/mcp?api-version=$KbApiVer"
        $connBody = @{
            name = $ProjectConnName
            type = 'Microsoft.MachineLearningServices/workspaces/connections'
            properties = @{
                authType      = 'ProjectManagedIdentity'
                category      = 'RemoteTool'
                target        = $McpEndpoint
                isSharedToAll = $true
                audience      = 'https://search.azure.com/'
                metadata      = @{ ApiType = 'Azure' }
            }
        } | ConvertTo-Json -Depth 10
        $connUrl = "https://management.azure.com$AiServicesId/projects/$Project/connections/$ProjectConnName`?api-version=2025-10-01-preview"
        $connResp = Invoke-AzRestMethod -Method PUT -Uri $connUrl -Payload $connBody
        if ($connResp.StatusCode -ge 200 -and $connResp.StatusCode -lt 300) {
            $ConnId = ($connResp.Content | ConvertFrom-Json).id
            Write-Ok "Project connection: $ProjectConnName"
        } else {
            Write-Fail "Project connection failed (HTTP $($connResp.StatusCode)): $($connResp.Content)"
            exit 1
        }

        # Second Foundry agent using MCP tool
        $agenticInstrDefault = @"
You are a grounded assistant over the SharePoint knowledge source (AI Search Knowledge Base ``sharepoint-kb``).

- For EVERY user question, call the ``knowledge_base_retrieve`` tool first.
- Answer ONLY from the tool results.
- If the tool returns nothing relevant, reply exactly: "I don't know - the answer is not in the knowledge source."

The tool response contains a ``references`` array. Each entry has:
  - sourceData.title - the document title
  - sourceData.url   - the SharePoint web URL

Citation output format - CRITICAL:
- DO NOT use markdown link syntax [text](url).
- DO NOT use markdown bold or italic.
- DO NOT wrap the URL in backticks.
- DO print the URL as a bare, plain URL on its own line.

At the end of your answer, write the exact heading line:
מקורות:

Then, for each distinct document, print TWO consecutive lines:
  Line 1: sourceData.title.
  Line 2: bare sourceData.url.

Rules:
- URL must start with https:// and contain sharepoint.com.
- De-duplicate sources by URL.
- Reply in the same language as the user's question.
"@
        $agenticInstr = Get-EnvOrDefault 'AGENTIC_AGENT_INSTRUCTIONS' $agenticInstrDefault

        $agenticBody = @{
            definition = @{
                kind         = 'prompt'
                model        = $env:AGENTIC_PLANNER_MODEL
                instructions = $agenticInstr
                tools = @(@{
                    type                  = 'mcp'
                    server_label          = 'knowledge_base'
                    server_url            = $McpEndpoint
                    require_approval      = 'never'
                    allowed_tools         = @('knowledge_base_retrieve')
                    project_connection_id = $ConnId
                })
            }
        } | ConvertTo-Json -Depth 20
        try {
            $resp = Invoke-RestMethod -Method POST `
                -Uri "$FoundryEndpoint/agents/$KbAgentName/versions?api-version=$AgentApiVer" `
                -Headers @{ 'Authorization' = "Bearer $AgentToken"; 'Content-Type' = 'application/json' } `
                -Body $agenticBody -ErrorAction Stop
            $ver = $resp.version
            Write-Ok "Agent '$KbAgentName' version $ver created (coexists with '$AgentName')"
            Write-Host "     Tool: mcp -> knowledgebases/$KbName (agentic retrieval)"
            Write-Host "     Model: $($env:AGENTIC_PLANNER_MODEL)"
        } catch {
            Write-Warn2 "Agent '$KbAgentName' creation failed: $($_.Exception.Message)"
        }
    }
    Write-Host ""
}

###############################################################################
# Summary
###############################################################################
Write-Host ""

$faShowUrl = "https://management.azure.com/subscriptions/$Subscription/resourceGroups/$SpokeRg/providers/Microsoft.Web/sites/$FuncAppName" + "?api-version=2023-12-01"
$faShowResp = Invoke-AzRestMethod -Method GET -Uri $faShowUrl
$FaHostname = $null
if ($faShowResp.StatusCode -ge 200 -and $faShowResp.StatusCode -lt 300) {
    $FaHostname = ($faShowResp.Content | ConvertFrom-Json).properties.defaultHostName
}

$FuncMasterKey = $null
try {
    $keys = Invoke-AzRestMethod -Method POST `
        -Uri "https://management.azure.com/subscriptions/$Subscription/resourceGroups/$SpokeRg/providers/Microsoft.Web/sites/$FuncAppName/host/default/listKeys?api-version=2023-12-01"
    if ($keys.StatusCode -ge 200 -and $keys.StatusCode -lt 300) {
        $FuncMasterKey = ($keys.Content | ConvertFrom-Json).masterKey
    }
} catch { }

$SyncConsoleUrl = ''
if ($FaHostname -and $FuncMasterKey) {
    $SyncConsoleUrl = "https://$FaHostname/api/sync?code=$FuncMasterKey"
}

# Persist SYNC_CONSOLE_URL back to env file
if ($SyncConsoleUrl -and (Test-Path $EnvFile)) {
    $autoBegin = '# >>> auto-populated by 3-deploy-sharepoint-sync.ps1 (do not edit) >>>'
    $autoEnd   = '# <<< auto-populated by 3-deploy-sharepoint-sync.ps1 <<<'

    $lines = Get-Content -LiteralPath $EnvFile
    $kept = New-Object System.Collections.Generic.List[string]
    $skip = $false
    foreach ($line in $lines) {
        if ($line -eq $autoBegin) { $skip = $true; continue }
        if ($line -eq $autoEnd)   { $skip = $false; continue }
        if ($skip) { continue }
        if ($line -match '^SYNC_CONSOLE_URL=' -or $line -match '^FUNC_APP_HOSTNAME=') { continue }
        $kept.Add($line)
    }
    while ($kept.Count -gt 0 -and [string]::IsNullOrWhiteSpace($kept[$kept.Count - 1])) {
        $kept.RemoveAt($kept.Count - 1)
    }

    $appended = @(
        '',
        $autoBegin,
        '# Refreshed every deploy. Open SYNC_CONSOLE_URL in a browser to manually',
        '# trigger the SharePoint -> Blob sync (delta + full reconcile menu).',
        "FUNC_APP_HOSTNAME=$FaHostname",
        "SYNC_CONSOLE_URL=$SyncConsoleUrl",
        $autoEnd
    )
    ($kept + $appended) | Set-Content -LiteralPath $EnvFile -Encoding UTF8
    Write-Ok "SYNC_CONSOLE_URL written to $(Split-Path -Leaf $EnvFile)"
}

Write-Host "============================================"
Write-Host " SharePoint Sync Pipeline Deployed!"
Write-Host "============================================`n"
Write-Host " Pipeline: SharePoint -> Function App -> Blob -> AI Search`n"
Write-Host " New resources:"
Write-Host "   Subnet:         $FuncSubnetName ($FuncSubnetPrefix)"
Write-Host "   Key Vault:      $KvName"
Write-Host "   Function App:   $FuncAppName"
Write-Host "   Func Storage:   $FuncStorageName"
Write-Host "   Blob Container: $BlobContainerName (in $StorageName)"
Write-Host "   Search Index:   $(Get-EnvOrDefault 'INDEX_NAME' 'sharepoint-index')"
Write-Host "   Search Indexer: $(Get-EnvOrDefault 'INDEXER_NAME' 'sharepoint-blob-indexer') (hourly)"
Write-Host "   Shared PL:      AI Search -> Storage (blob)"
Write-Host "   FW Rule:        AllowSharePointSync"
Write-Host "   Foundry Agent:  $(Get-EnvOrDefault 'FOUNDRY_AGENT_NAME' 'sharepoint-search-agent') (azure_ai_search tool)`n"
Write-Host " Sync Console URL (also written to sharepoint-sync.env as SYNC_CONSOLE_URL):"
Write-Host "    $SyncConsoleUrl`n"
Write-Host " Schedules (adjust in sharepoint-sync.env and re-run deploy):"
Write-Host "    TIMER_SCHEDULE       = $(Get-EnvOrDefault 'TIMER_SCHEDULE' '0 0 * * * *')   (delta sync)"
Write-Host "    TIMER_SCHEDULE_FULL  = $(Get-EnvOrDefault 'TIMER_SCHEDULE_FULL' '0 0 3 * * *')   (full reconcile)`n"
Write-Host " View logs:"
Write-Host "    Portal -> $FuncAppName -> Log stream`n"
Write-Host " If auto-approve failed for the SPL:"
Write-Host "    Portal -> $StorageName -> Networking -> Private endpoint connections -> Approve`n"
Write-Host " Data flow:"
Write-Host "    SharePoint -> (Graph API via FW) -> Function App (VNet) -> Blob (PE)"
Write-Host "    Blob -> (Shared Private Link) -> AI Search Indexer (private exec)"
Write-Host "    Foundry Agent -> Azure AI Search tool -> grounded answers with SharePoint URL citations"
Write-Host "============================================"
