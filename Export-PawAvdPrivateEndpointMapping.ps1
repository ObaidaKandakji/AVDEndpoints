<#
.SYNOPSIS
Exports a mapping between AVD private DNS A records and PAW private endpoints.

.DESCRIPTION
Reads every A record in an Azure Private DNS zone, discovers private endpoints in
one or more PAW virtual networks, obtains the private IP addresses from their NIC
IP configurations through Azure Resource Graph, and correlates the two data sets
by IPv4 address.

For an interactive or manually maintained deployment, edit only the clearly
marked ENVIRONMENT CONFIGURATION block immediately below the param block, then
run the script without parameters. For automation, supply command-line
parameters; explicitly supplied parameters override the configuration block.

The script reads Azure resources only. Its only write operation is creating or
replacing the CSV specified by OutputPath.

.PARAMETER DnsSubscriptionId
Subscription ID containing the Azure Private DNS zone. If omitted, the value in
the ENVIRONMENT CONFIGURATION block is used.

.PARAMETER DnsZoneResourceGroupName
Resource group containing the Azure Private DNS zone. If omitted, the value in
the ENVIRONMENT CONFIGURATION block is used.

.PARAMETER PrivateDnsZoneName
Name of the Azure Private DNS zone. If omitted, the value in the ENVIRONMENT
CONFIGURATION block is used.

.PARAMETER PrivateEndpointSubscriptionId
One or more subscription IDs to search for private endpoints and their NICs. If
omitted, the array in the ENVIRONMENT CONFIGURATION block is used.

.PARAMETER PawVNetResourceId
One or more full resource IDs for the PAW virtual networks. A private endpoint is
in scope only when its subnet is a child of one of these virtual networks. If
omitted, the array in the ENVIRONMENT CONFIGURATION block is used.

.PARAMETER TenantId
Optional Microsoft Entra tenant ID to pass to Connect-AzAccount when a new login
is required. If omitted, the value in the ENVIRONMENT CONFIGURATION block is
used. Leave it blank when the current/default tenant is sufficient.

.PARAMETER OutputPath
CSV destination. The parent directory is created when necessary and an existing
file is replaced. If omitted, the value in the ENVIRONMENT CONFIGURATION block
is used.

.EXAMPLE
./Export-PawAvdPrivateEndpointMapping.ps1

Uses the values in the ENVIRONMENT CONFIGURATION block. This is the simplest way
to move the script between manually managed environments.

.EXAMPLE
./Export-PawAvdPrivateEndpointMapping.ps1 `
    -DnsSubscriptionId '11111111-1111-1111-1111-111111111111' `
    -DnsZoneResourceGroupName 'rg-connectivity-dns' `
    -PrivateEndpointSubscriptionId '22222222-2222-2222-2222-222222222222' `
    -PawVNetResourceId '/subscriptions/22222222-2222-2222-2222-222222222222/resourceGroups/rg-paw-network/providers/Microsoft.Network/virtualNetworks/vnet-paw'

Exports mappings for the default AVD private DNS zone and one PAW VNet.

.EXAMPLE
$endpointSubscriptions = @(
    '22222222-2222-2222-2222-222222222222',
    '33333333-3333-3333-3333-333333333333'
)

$pawVnets = @(
    '/subscriptions/22222222-2222-2222-2222-222222222222/resourceGroups/rg-paw-east/providers/Microsoft.Network/virtualNetworks/vnet-paw-east',
    '/subscriptions/33333333-3333-3333-3333-333333333333/resourceGroups/rg-paw-west/providers/Microsoft.Network/virtualNetworks/vnet-paw-west'
)

./Export-PawAvdPrivateEndpointMapping.ps1 `
    -DnsSubscriptionId '11111111-1111-1111-1111-111111111111' `
    -DnsZoneResourceGroupName 'rg-connectivity-dns' `
    -PrivateEndpointSubscriptionId $endpointSubscriptions `
    -PawVNetResourceId $pawVnets `
    -TenantId '44444444-4444-4444-4444-444444444444' `
    -OutputPath './reports/PAW-DNS-PrivateEndpoint-Mapping.csv'

Searches multiple subscriptions and PAW VNets and writes the report to a custom
directory.

.NOTES
Requires Az.Accounts, Az.PrivateDns, and Az.ResourceGraph. If they are missing,
install them with:

Install-Module -Name Az.Accounts,Az.PrivateDns,Az.ResourceGraph -Scope CurrentUser -Repository PSGallery

The signed-in identity needs permission to read the private DNS zone and query
private endpoints and network interfaces through Azure Resource Graph.
#>

[CmdletBinding()]
param(
    [Parameter()]
    [string]$DnsSubscriptionId,

    [Parameter()]
    [string]$DnsZoneResourceGroupName,

    [Parameter()]
    [string]$PrivateDnsZoneName,

    [Parameter()]
    [string[]]$PrivateEndpointSubscriptionId,

    [Parameter()]
    [string[]]$PawVNetResourceId,

    [Parameter()]
    [string]$TenantId,

    [Parameter()]
    [string]$OutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ============================================================================
# ENVIRONMENT CONFIGURATION - EDIT ONLY THIS BLOCK FOR A NEW ENVIRONMENT
# ============================================================================
# Command-line parameters override these values. Therefore, you can either:
#   1. Edit this block once and run: .\Export-PawAvdPrivateEndpointMapping.ps1
#   2. Leave it unchanged and supply the same values as script parameters.
#
# The AVD workspace/host-pool subscription is NOT required here unless it also
# contains one of the consumer-side private endpoints being mapped.
$EnvironmentConfig = [ordered]@{
    # Subscription that contains the Private DNS zone below.
    DnsSubscriptionId = ''

    # Resource group that contains the Private DNS zone.
    DnsZoneResourceGroupName = ''

    # Run once per zone. For standard AVD feed/connection endpoints use:
    #   privatelink.wvd.microsoft.com
    # For the AVD global discovery endpoint use:
    #   privatelink-global.wvd.microsoft.com
    PrivateDnsZoneName = 'privatelink.wvd.microsoft.com'

    # Every subscription that might contain a PAW private endpoint.
    # Add or remove quoted subscription GUIDs as needed.
    PrivateEndpointSubscriptionId = @(
        # '11111111-1111-1111-1111-111111111111'
        # '22222222-2222-2222-2222-222222222222'
    )

    # Full resource ID for every PAW VNet that is in scope. Do not use only the
    # VNet name. Private endpoints in other VNets are intentionally excluded.
    PawVNetResourceId = @(
        # '/subscriptions/11111111-1111-1111-1111-111111111111/resourceGroups/rg-paw-network/providers/Microsoft.Network/virtualNetworks/vnet-paw'
    )

    # Optional Microsoft Entra tenant GUID. Leave blank to use the current or
    # default tenant. All subscriptions in one run must belong to this tenant.
    TenantId = ''

    # CSV path. A relative path is resolved from the directory where you run the
    # script. The parent directory is created automatically.
    OutputPath = '.\PAW-DNS-PrivateEndpoint-Mapping.csv'
}
# ========================== END CONFIGURATION ================================

# Apply embedded configuration only where the caller did not supply a parameter.
if (-not $PSBoundParameters.ContainsKey('DnsSubscriptionId')) {
    $DnsSubscriptionId = [string]$EnvironmentConfig.DnsSubscriptionId
}
if (-not $PSBoundParameters.ContainsKey('DnsZoneResourceGroupName')) {
    $DnsZoneResourceGroupName = [string]$EnvironmentConfig.DnsZoneResourceGroupName
}
if (-not $PSBoundParameters.ContainsKey('PrivateDnsZoneName')) {
    $PrivateDnsZoneName = [string]$EnvironmentConfig.PrivateDnsZoneName
}
if (-not $PSBoundParameters.ContainsKey('PrivateEndpointSubscriptionId')) {
    $PrivateEndpointSubscriptionId = @($EnvironmentConfig.PrivateEndpointSubscriptionId)
}
if (-not $PSBoundParameters.ContainsKey('PawVNetResourceId')) {
    $PawVNetResourceId = @($EnvironmentConfig.PawVNetResourceId)
}
if (-not $PSBoundParameters.ContainsKey('TenantId')) {
    $TenantId = [string]$EnvironmentConfig.TenantId
}
if (-not $PSBoundParameters.ContainsKey('OutputPath')) {
    $OutputPath = [string]$EnvironmentConfig.OutputPath
}

function Write-Stage {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter(Mandatory = $true)]
        [ValidateRange(0, 100)]
        [int]$PercentComplete
    )

    Write-Host ("[INFO] {0}" -f $Message) -ForegroundColor Cyan
    Write-Progress -Activity 'Export PAW AVD private endpoint mapping' -Status $Message -PercentComplete $PercentComplete
}

function Get-ObjectPropertyValue {
    param(
        [AllowNull()]
        [object]$InputObject,

        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if ($null -eq $InputObject) {
        return $null
    }

    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($Name)) {
            return $InputObject[$Name]
        }

        return $null
    }

    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -ne $property) {
        return $property.Value
    }

    return $null
}

function ConvertTo-NormalizedGuid {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value,

        [Parameter(Mandatory = $true)]
        [string]$ParameterName
    )

    $parsedGuid = [guid]::Empty
    if (-not [guid]::TryParse($Value, [ref]$parsedGuid)) {
        throw "Parameter -$ParameterName contains an invalid GUID: '$Value'."
    }

    return $parsedGuid.ToString()
}

function ConvertTo-NormalizedResourceId {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ResourceId
    )

    return $ResourceId.Trim().TrimEnd('/').ToLowerInvariant()
}

function ConvertTo-NormalizedIpv4Address {
    param(
        [AllowNull()]
        [object]$Address
    )

    if ($null -eq $Address) {
        return $null
    }

    $parsedAddress = $null
    if (-not [System.Net.IPAddress]::TryParse($Address.ToString(), [ref]$parsedAddress)) {
        return $null
    }

    if ($parsedAddress.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork) {
        return $null
    }

    return $parsedAddress.ToString()
}

function Get-SubscriptionInventory {
    $subscriptionMap = @{}
    $subscriptions = @(Get-AzSubscription -ErrorAction Stop)

    foreach ($subscription in $subscriptions) {
        $subscriptionId = Get-ObjectPropertyValue -InputObject $subscription -Name 'Id'
        if ([string]::IsNullOrWhiteSpace([string]$subscriptionId)) {
            $subscriptionId = Get-ObjectPropertyValue -InputObject $subscription -Name 'SubscriptionId'
        }

        if (-not [string]::IsNullOrWhiteSpace([string]$subscriptionId)) {
            $subscriptionMap[$subscriptionId.ToString().ToLowerInvariant()] = $subscription
        }
    }

    return $subscriptionMap
}

function Get-MissingSubscriptionIds {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$SubscriptionMap,

        [Parameter(Mandatory = $true)]
        [string[]]$RequiredSubscriptionIds
    )

    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($subscriptionId in $RequiredSubscriptionIds) {
        if (-not $SubscriptionMap.ContainsKey($subscriptionId.ToLowerInvariant())) {
            $missing.Add($subscriptionId)
        }
    }

    return $missing.ToArray()
}

function Invoke-PagedAzGraphQuery {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Query,

        [Parameter(Mandatory = $true)]
        [string[]]$SubscriptionId
    )

    $allResults = New-Object System.Collections.Generic.List[object]
    $skipToken = $null
    $seenTokens = @{}

    do {
        $queryParameters = @{
            Query        = $Query
            Subscription = $SubscriptionId
            First        = 1000
            ErrorAction  = 'Stop'
        }

        if (-not [string]::IsNullOrWhiteSpace([string]$skipToken)) {
            $queryParameters['SkipToken'] = $skipToken
        }

        $page = Search-AzGraph @queryParameters
        $pageItems = @()
        if ($null -ne $page) {
            $dataProperty = $page.PSObject.Properties['Data']
            if ($null -ne $dataProperty) {
                $pageItems = @($dataProperty.Value)
            }
            else {
                $pageItems = @($page)
            }
        }

        foreach ($item in $pageItems) {
            if ($null -ne $item) {
                $allResults.Add($item)
            }
        }

        $nextToken = $null
        if ($null -ne $page) {
            $tokenValues = @($page | ForEach-Object {
                    Get-ObjectPropertyValue -InputObject $_ -Name 'SkipToken'
                } | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })

            if ($tokenValues.Count -gt 0) {
                $nextToken = $tokenValues[0].ToString()
            }

            if ([string]::IsNullOrWhiteSpace([string]$nextToken)) {
                $pageToken = Get-ObjectPropertyValue -InputObject $page -Name 'SkipToken'
                if (-not [string]::IsNullOrWhiteSpace([string]$pageToken)) {
                    $nextToken = $pageToken.ToString()
                }
            }
        }

        if (-not [string]::IsNullOrWhiteSpace([string]$nextToken)) {
            if ($seenTokens.ContainsKey($nextToken)) {
                throw 'Azure Resource Graph returned the same pagination token more than once.'
            }

            $seenTokens[$nextToken] = $true
        }

        $skipToken = $nextToken
    } while (-not [string]::IsNullOrWhiteSpace([string]$skipToken))

    return $allResults.ToArray()
}

function New-MappingRow {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Fqdn,

        [Parameter(Mandatory = $true)]
        [string]$IpAddress,

        [AllowNull()]
        [object]$PrivateEndpoint,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Matched', 'Unmatched', 'Ambiguous')]
        [string]$MatchStatus
    )

    $privateEndpointName = ''
    $resourceGroup = ''
    $subscriptionId = ''
    $vnetResourceId = ''

    if ($null -ne $PrivateEndpoint) {
        $privateEndpointName = [string](Get-ObjectPropertyValue -InputObject $PrivateEndpoint -Name 'Name')
        $resourceGroup = [string](Get-ObjectPropertyValue -InputObject $PrivateEndpoint -Name 'ResourceGroup')
        $subscriptionId = [string](Get-ObjectPropertyValue -InputObject $PrivateEndpoint -Name 'SubscriptionId')
        $vnetResourceId = [string](Get-ObjectPropertyValue -InputObject $PrivateEndpoint -Name 'PawVNetResourceId')
    }

    return [pscustomobject][ordered]@{
        FQDN                = $Fqdn
        IP                  = $IpAddress
        PrivateEndpointName = $privateEndpointName
        ResourceGroup       = $resourceGroup
        SubscriptionId      = $subscriptionId
        PawVNetResourceId   = $vnetResourceId
        MatchStatus         = $MatchStatus
    }
}

$stage = 'Validating prerequisites'
$failureMessage = $null
$restoreFailureMessage = $null
$restoreContext = $null
$mappingRows = New-Object System.Collections.Generic.List[object]
$summary = $null
$resolvedOutputPath = $null

try {
    Write-Stage -Message $stage -PercentComplete 0

    $missingSettings = @()
    if ([string]::IsNullOrWhiteSpace($DnsSubscriptionId)) {
        $missingSettings += 'DnsSubscriptionId'
    }
    if ([string]::IsNullOrWhiteSpace($DnsZoneResourceGroupName)) {
        $missingSettings += 'DnsZoneResourceGroupName'
    }
    if ([string]::IsNullOrWhiteSpace($PrivateDnsZoneName)) {
        $missingSettings += 'PrivateDnsZoneName'
    }
    if (@($PrivateEndpointSubscriptionId | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count -eq 0) {
        $missingSettings += 'PrivateEndpointSubscriptionId'
    }
    if (@($PawVNetResourceId | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count -eq 0) {
        $missingSettings += 'PawVNetResourceId'
    }
    if ([string]::IsNullOrWhiteSpace($OutputPath)) {
        $missingSettings += 'OutputPath'
    }

    if ($missingSettings.Count -gt 0) {
        throw ("Missing required environment setting(s): {0}. Edit the ENVIRONMENT CONFIGURATION block near the top of the script or supply the matching command-line parameters." -f ($missingSettings -join ', '))
    }

    if (@($PrivateEndpointSubscriptionId | Where-Object { [string]::IsNullOrWhiteSpace([string]$_) }).Count -gt 0) {
        throw 'PrivateEndpointSubscriptionId contains a blank entry. Remove it from the configuration array.'
    }
    if (@($PawVNetResourceId | Where-Object { [string]::IsNullOrWhiteSpace([string]$_) }).Count -gt 0) {
        throw 'PawVNetResourceId contains a blank entry. Remove it from the configuration array.'
    }

    $requiredModules = @('Az.Accounts', 'Az.PrivateDns', 'Az.ResourceGraph')
    $missingModules = @($requiredModules | Where-Object {
            $null -eq (Get-Module -ListAvailable -Name $_ | Select-Object -First 1)
        })

    if ($missingModules.Count -gt 0) {
        $installCommand = 'Install-Module -Name Az.Accounts,Az.PrivateDns,Az.ResourceGraph -Scope CurrentUser -Repository PSGallery'
        throw ("Missing required PowerShell module(s): {0}. Install them with:`n{1}" -f ($missingModules -join ', '), $installCommand)
    }

    foreach ($moduleName in $requiredModules) {
        Import-Module -Name $moduleName -ErrorAction Stop
    }

    $dnsSubscription = ConvertTo-NormalizedGuid -Value $DnsSubscriptionId -ParameterName 'DnsSubscriptionId'
    $endpointSubscriptions = @($PrivateEndpointSubscriptionId | ForEach-Object {
            ConvertTo-NormalizedGuid -Value $_ -ParameterName 'PrivateEndpointSubscriptionId'
        } | Sort-Object -Unique)

    if ($endpointSubscriptions.Count -eq 0) {
        throw 'Parameter -PrivateEndpointSubscriptionId must contain at least one subscription ID.'
    }

    $normalizedTenantId = $null
    if (-not [string]::IsNullOrWhiteSpace($TenantId)) {
        $normalizedTenantId = ConvertTo-NormalizedGuid -Value $TenantId -ParameterName 'TenantId'
    }

    $vnetIdPattern = '^/subscriptions/[0-9a-fA-F-]{36}/resourceGroups/[^/]+/providers/Microsoft\.Network/virtualNetworks/[^/]+/?$'
    $vnetByNormalizedId = @{}
    foreach ($vnetResourceId in $PawVNetResourceId) {
        if ([string]::IsNullOrWhiteSpace($vnetResourceId) -or $vnetResourceId -notmatch $vnetIdPattern) {
            throw "Parameter -PawVNetResourceId contains an invalid VNet resource ID: '$vnetResourceId'."
        }

        $vnetSubscriptionText = ($vnetResourceId -split '/')[2]
        $null = ConvertTo-NormalizedGuid -Value $vnetSubscriptionText -ParameterName 'PawVNetResourceId'

        $trimmedVnetId = $vnetResourceId.Trim().TrimEnd('/')
        $normalizedVnetId = ConvertTo-NormalizedResourceId -ResourceId $trimmedVnetId
        $vnetByNormalizedId[$normalizedVnetId] = $trimmedVnetId
    }

    if ($vnetByNormalizedId.Count -eq 0) {
        throw 'Parameter -PawVNetResourceId must contain at least one VNet resource ID.'
    }

    $zoneName = $PrivateDnsZoneName.Trim().TrimEnd('.')
    if ([string]::IsNullOrWhiteSpace($zoneName)) {
        throw 'Parameter -PrivateDnsZoneName must contain a valid DNS zone name.'
    }

    if ([System.IO.Path]::GetExtension($OutputPath) -ine '.csv') {
        throw "Parameter -OutputPath must identify a .csv file: '$OutputPath'."
    }

    $resolvedOutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)

    Write-Host ''
    Write-Host '[CONFIG] Resolved environment scope' -ForegroundColor Yellow
    Write-Host ("[CONFIG] Tenant: {0}" -f $(if ($null -eq $normalizedTenantId) { '<current/default tenant>' } else { $normalizedTenantId }))
    Write-Host ("[CONFIG] DNS zone: {0}" -f $zoneName)
    Write-Host ("[CONFIG] DNS subscription: {0}" -f $dnsSubscription)
    Write-Host ("[CONFIG] DNS resource group: {0}" -f $DnsZoneResourceGroupName)
    Write-Host ("[CONFIG] Private endpoint subscription(s): {0}" -f ($endpointSubscriptions -join ', '))
    Write-Host '[CONFIG] PAW VNet resource ID(s):'
    foreach ($configuredVnetId in @($vnetByNormalizedId.Values | Sort-Object)) {
        Write-Host ("[CONFIG]   - {0}" -f $configuredVnetId)
    }
    Write-Host ("[CONFIG] Output CSV: {0}" -f $resolvedOutputPath)
    Write-Host ''

    $stage = 'Authenticating and validating subscription access'
    Write-Stage -Message $stage -PercentComplete 10

    $originalContext = Get-AzContext -ErrorAction SilentlyContinue
    if ($null -ne $originalContext) {
        $restoreContext = $originalContext
    }

    $requiredSubscriptionIds = @($dnsSubscription) + @($endpointSubscriptions)
    $requiredSubscriptionIds = @($requiredSubscriptionIds | Sort-Object -Unique)
    $subscriptionInventory = @{}
    $missingSubscriptionIds = @($requiredSubscriptionIds)
    $currentContext = Get-AzContext -ErrorAction SilentlyContinue

    if ($null -ne $currentContext) {
        try {
            $subscriptionInventory = Get-SubscriptionInventory
            $missingSubscriptionIds = @(Get-MissingSubscriptionIds -SubscriptionMap $subscriptionInventory -RequiredSubscriptionIds $requiredSubscriptionIds)
        }
        catch {
            $missingSubscriptionIds = @($requiredSubscriptionIds)
        }
    }

    if ($null -eq $currentContext -or $missingSubscriptionIds.Count -gt 0) {
        Write-Host '[INFO] An Azure login is required. Starting Connect-AzAccount.' -ForegroundColor Cyan
        $connectParameters = @{ ErrorAction = 'Stop' }
        if ($null -ne $normalizedTenantId) {
            $connectParameters['Tenant'] = $normalizedTenantId
        }

        Connect-AzAccount @connectParameters | Out-Null

        if ($null -eq $restoreContext) {
            $restoreContext = Get-AzContext -ErrorAction Stop
        }

        $subscriptionInventory = Get-SubscriptionInventory
        $missingSubscriptionIds = @(Get-MissingSubscriptionIds -SubscriptionMap $subscriptionInventory -RequiredSubscriptionIds $requiredSubscriptionIds)
    }

    if ($missingSubscriptionIds.Count -gt 0) {
        throw ("The signed-in account cannot access the following required subscription ID(s): {0}." -f ($missingSubscriptionIds -join ', '))
    }

    $requiredTenantIds = New-Object System.Collections.Generic.List[string]
    foreach ($subscriptionId in $requiredSubscriptionIds) {
        $subscription = $subscriptionInventory[$subscriptionId.ToLowerInvariant()]
        $subscriptionTenantId = Get-ObjectPropertyValue -InputObject $subscription -Name 'TenantId'
        if (-not [string]::IsNullOrWhiteSpace([string]$subscriptionTenantId)) {
            $requiredTenantIds.Add($subscriptionTenantId.ToString().ToLowerInvariant())
        }
    }

    $distinctTenantIds = @($requiredTenantIds | Sort-Object -Unique)
    if ($distinctTenantIds.Count -gt 1) {
        throw ("The requested subscriptions span multiple Microsoft Entra tenants: {0}. This script supports a single tenant per run." -f ($distinctTenantIds -join ', '))
    }

    if ($null -ne $normalizedTenantId -and $distinctTenantIds.Count -eq 1 -and $distinctTenantIds[0] -ine $normalizedTenantId) {
        throw ("The requested subscriptions belong to tenant '{0}', not the supplied TenantId '{1}'." -f $distinctTenantIds[0], $normalizedTenantId)
    }

    $stage = 'Reading private DNS A records'
    Write-Stage -Message $stage -PercentComplete 25
    Set-AzContext -SubscriptionId $dnsSubscription -Scope Process -ErrorAction Stop | Out-Null

    $recordSets = @(Get-AzPrivateDnsRecordSet `
            -ResourceGroupName $DnsZoneResourceGroupName `
            -ZoneName $zoneName `
            -RecordType A `
            -ErrorAction Stop)

    $dnsRecords = New-Object System.Collections.Generic.List[object]
    $dnsRecordKeys = @{}

    foreach ($recordSet in $recordSets) {
        $recordSetName = [string](Get-ObjectPropertyValue -InputObject $recordSet -Name 'Name')
        if ([string]::IsNullOrWhiteSpace($recordSetName) -or $recordSetName -eq '@') {
            $fqdn = $zoneName
        }
        else {
            $fqdn = '{0}.{1}' -f $recordSetName.TrimEnd('.'), $zoneName
        }

        $records = @(Get-ObjectPropertyValue -InputObject $recordSet -Name 'Records')
        foreach ($record in $records) {
            $ipv4Value = Get-ObjectPropertyValue -InputObject $record -Name 'Ipv4Address'
            $ipAddress = ConvertTo-NormalizedIpv4Address -Address $ipv4Value
            if ($null -eq $ipAddress) {
                Write-Warning ("Ignoring an A-record value that is not a valid IPv4 address in record set '{0}'." -f $recordSetName)
                continue
            }

            $dnsRecordKey = '{0}|{1}' -f $fqdn.ToLowerInvariant(), $ipAddress
            if (-not $dnsRecordKeys.ContainsKey($dnsRecordKey)) {
                $dnsRecordKeys[$dnsRecordKey] = $true
                $dnsRecords.Add([pscustomobject]@{
                        FQDN = $fqdn
                        IP   = $ipAddress
                    })
            }
        }
    }

    $stage = 'Discovering PAW private endpoints'
    Write-Stage -Message $stage -PercentComplete 40

    $privateEndpointQuery = @'
resources
| where type =~ 'microsoft.network/privateendpoints'
| project id, name, resourceGroup, subscriptionId, subnetId = tostring(properties.subnet.id)
| order by id asc
'@

    $privateEndpointResources = @(Invoke-PagedAzGraphQuery -Query $privateEndpointQuery -SubscriptionId $endpointSubscriptions)
    $privateEndpointsById = @{}

    foreach ($privateEndpointResource in $privateEndpointResources) {
        $privateEndpointId = [string](Get-ObjectPropertyValue -InputObject $privateEndpointResource -Name 'id')
        $subnetId = [string](Get-ObjectPropertyValue -InputObject $privateEndpointResource -Name 'subnetId')
        if ([string]::IsNullOrWhiteSpace($privateEndpointId) -or [string]::IsNullOrWhiteSpace($subnetId)) {
            continue
        }

        $normalizedSubnetId = ConvertTo-NormalizedResourceId -ResourceId $subnetId
        $matchedVnetId = $null
        foreach ($normalizedVnetId in $vnetByNormalizedId.Keys) {
            if ($normalizedSubnetId.StartsWith($normalizedVnetId + '/subnets/', [System.StringComparison]::OrdinalIgnoreCase)) {
                $matchedVnetId = $vnetByNormalizedId[$normalizedVnetId]
                break
            }
        }

        if ($null -eq $matchedVnetId) {
            continue
        }

        $normalizedPrivateEndpointId = ConvertTo-NormalizedResourceId -ResourceId $privateEndpointId
        $privateEndpointsById[$normalizedPrivateEndpointId] = [pscustomobject]@{
            Id                   = $privateEndpointId
            Name                 = [string](Get-ObjectPropertyValue -InputObject $privateEndpointResource -Name 'name')
            ResourceGroup        = [string](Get-ObjectPropertyValue -InputObject $privateEndpointResource -Name 'resourceGroup')
            SubscriptionId       = [string](Get-ObjectPropertyValue -InputObject $privateEndpointResource -Name 'subscriptionId')
            PawVNetResourceId    = $matchedVnetId
            NormalizedResourceId = $normalizedPrivateEndpointId
        }
    }

    if ($privateEndpointsById.Count -eq 0) {
        Write-Warning 'No private endpoints were found in the supplied PAW VNet resource IDs. DNS records will be exported as Unmatched.'
    }

    $stage = 'Reading private endpoint NIC IP configurations'
    Write-Stage -Message $stage -PercentComplete 60

    $networkInterfaceQuery = @'
resources
| where type =~ 'microsoft.network/networkinterfaces'
| where isnotempty(properties.privateEndpoint.id)
| project id, privateEndpointId = tostring(properties.privateEndpoint.id), ipConfigurations = properties.ipConfigurations
| order by id asc
'@

    $networkInterfaceResources = @(Invoke-PagedAzGraphQuery -Query $networkInterfaceQuery -SubscriptionId $endpointSubscriptions)
    $endpointIpPairs = New-Object System.Collections.Generic.List[object]
    $endpointIpPairKeys = @{}

    foreach ($networkInterfaceResource in $networkInterfaceResources) {
        $privateEndpointId = [string](Get-ObjectPropertyValue -InputObject $networkInterfaceResource -Name 'privateEndpointId')
        if ([string]::IsNullOrWhiteSpace($privateEndpointId)) {
            continue
        }

        $normalizedPrivateEndpointId = ConvertTo-NormalizedResourceId -ResourceId $privateEndpointId
        if (-not $privateEndpointsById.ContainsKey($normalizedPrivateEndpointId)) {
            continue
        }

        $privateEndpoint = $privateEndpointsById[$normalizedPrivateEndpointId]
        $ipConfigurations = @(Get-ObjectPropertyValue -InputObject $networkInterfaceResource -Name 'ipConfigurations')

        foreach ($ipConfiguration in $ipConfigurations) {
            $ipConfigurationProperties = Get-ObjectPropertyValue -InputObject $ipConfiguration -Name 'properties'
            $privateIpValue = Get-ObjectPropertyValue -InputObject $ipConfigurationProperties -Name 'privateIPAddress'
            $privateIpAddress = ConvertTo-NormalizedIpv4Address -Address $privateIpValue
            if ($null -eq $privateIpAddress) {
                continue
            }

            $endpointIpPairKey = '{0}|{1}' -f $normalizedPrivateEndpointId, $privateIpAddress
            if (-not $endpointIpPairKeys.ContainsKey($endpointIpPairKey)) {
                $endpointIpPairKeys[$endpointIpPairKey] = $true
                $endpointIpPairs.Add([pscustomobject]@{
                        IP              = $privateIpAddress
                        PrivateEndpoint = $privateEndpoint
                    })
            }
        }
    }

    $stage = 'Correlating DNS records to private endpoints'
    Write-Stage -Message $stage -PercentComplete 78

    $privateEndpointsByIp = @{}
    foreach ($endpointIpPair in $endpointIpPairs) {
        $ipAddress = [string](Get-ObjectPropertyValue -InputObject $endpointIpPair -Name 'IP')
        $privateEndpoint = Get-ObjectPropertyValue -InputObject $endpointIpPair -Name 'PrivateEndpoint'

        if (-not $privateEndpointsByIp.ContainsKey($ipAddress)) {
            $privateEndpointsByIp[$ipAddress] = New-Object System.Collections.Generic.List[object]
        }

        $privateEndpointsByIp[$ipAddress].Add($privateEndpoint)
    }

    $matchedCount = 0
    $unmatchedCount = 0
    $ambiguousCount = 0

    foreach ($dnsRecord in $dnsRecords) {
        $fqdn = [string](Get-ObjectPropertyValue -InputObject $dnsRecord -Name 'FQDN')
        $ipAddress = [string](Get-ObjectPropertyValue -InputObject $dnsRecord -Name 'IP')

        if (-not $privateEndpointsByIp.ContainsKey($ipAddress)) {
            $unmatchedCount++
            $mappingRows.Add((New-MappingRow -Fqdn $fqdn -IpAddress $ipAddress -PrivateEndpoint $null -MatchStatus 'Unmatched'))
            continue
        }

        $candidates = @($privateEndpointsByIp[$ipAddress] | Sort-Object -Property SubscriptionId, ResourceGroup, Name)
        if ($candidates.Count -eq 1) {
            $matchedCount++
            $mappingRows.Add((New-MappingRow -Fqdn $fqdn -IpAddress $ipAddress -PrivateEndpoint $candidates[0] -MatchStatus 'Matched'))
            continue
        }

        $ambiguousCount++
        foreach ($candidate in $candidates) {
            $mappingRows.Add((New-MappingRow -Fqdn $fqdn -IpAddress $ipAddress -PrivateEndpoint $candidate -MatchStatus 'Ambiguous'))
        }
    }

    $stage = 'Exporting CSV report'
    Write-Stage -Message $stage -PercentComplete 92

    $outputDirectory = Split-Path -Path $resolvedOutputPath -Parent
    if (-not [string]::IsNullOrWhiteSpace($outputDirectory) -and -not (Test-Path -LiteralPath $outputDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force -ErrorAction Stop | Out-Null
    }

    $sortedRows = @($mappingRows | Sort-Object -Property FQDN, IP, SubscriptionId, ResourceGroup, PrivateEndpointName)
    if ($sortedRows.Count -gt 0) {
        $sortedRows |
            Select-Object -Property FQDN, IP, PrivateEndpointName, ResourceGroup, SubscriptionId, PawVNetResourceId, MatchStatus |
            Export-Csv -LiteralPath $resolvedOutputPath -NoTypeInformation -Encoding UTF8 -Force -ErrorAction Stop
    }
    else {
        $schemaObject = [pscustomobject][ordered]@{
            FQDN                = ''
            IP                  = ''
            PrivateEndpointName = ''
            ResourceGroup       = ''
            SubscriptionId      = ''
            PawVNetResourceId   = ''
            MatchStatus         = ''
        }
        $headerLine = @($schemaObject | ConvertTo-Csv -NoTypeInformation)[0]
        Set-Content -LiteralPath $resolvedOutputPath -Value $headerLine -Encoding UTF8 -Force -ErrorAction Stop
    }

    $summary = [pscustomobject]@{
        DnsIpCount             = $dnsRecords.Count
        PrivateEndpointCount   = $privateEndpointsById.Count
        EndpointIpCount        = $endpointIpPairs.Count
        MatchedDnsCount        = $matchedCount
        UnmatchedDnsCount      = $unmatchedCount
        AmbiguousDnsCount      = $ambiguousCount
        CsvRowCount            = $sortedRows.Count
    }
}
catch {
    $failureMessage = '[{0}] {1}' -f $stage, $_.Exception.Message
}
finally {
    Write-Progress -Activity 'Export PAW AVD private endpoint mapping' -Completed

    if ($null -ne $restoreContext) {
        try {
            Set-AzContext -Context $restoreContext -Scope Process -ErrorAction Stop | Out-Null
        }
        catch {
            $restoreFailureMessage = $_.Exception.Message
        }
    }
}

if ($null -ne $failureMessage) {
    if ($null -ne $restoreFailureMessage) {
        Write-Warning ("The original Azure context could not be restored: {0}" -f $restoreFailureMessage)
    }

    throw $failureMessage
}

if ($null -ne $restoreFailureMessage) {
    throw ("[Restoring the original Azure context] {0}" -f $restoreFailureMessage)
}

Write-Host '[INFO] Mapping export completed successfully.' -ForegroundColor Green
Write-Host ("[INFO] DNS FQDN/IP pairs: {0}" -f $summary.DnsIpCount)
Write-Host ("[INFO] PAW private endpoints: {0}" -f $summary.PrivateEndpointCount)
Write-Host ("[INFO] Distinct endpoint/IP pairs: {0}" -f $summary.EndpointIpCount)
Write-Host ("[INFO] Matched DNS pairs: {0}" -f $summary.MatchedDnsCount)
Write-Host ("[INFO] Unmatched DNS pairs: {0}" -f $summary.UnmatchedDnsCount)
Write-Host ("[INFO] Ambiguous DNS pairs: {0}" -f $summary.AmbiguousDnsCount)
Write-Host ("[INFO] CSV rows: {0}" -f $summary.CsvRowCount)
Write-Host ("[INFO] Output: {0}" -f $resolvedOutputPath)
