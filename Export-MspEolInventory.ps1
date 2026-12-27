<#
.SYNOPSIS
  Export-MspEolInventory.ps1 - offline Windows Server 2016 EOL (2027-01-12) inventory from an RMM export.

.DESCRIPTION
  Reads a CSV exported from NinjaOne, Datto RMM or ConnectWise Automate (or any RMM with
  comparable device columns), auto-detects the column names, flags every Windows Server 2016
  device against the Microsoft end-of-support date 2027-01-12, and writes a clean CSV plus a
  JSON summary for your CFO / QBR deck.

  DESIGN GUARANTEES
    * READ-ONLY : never writes to, moves or modifies the input file or any system setting.
    * OFFLINE   : contains zero network calls (no Invoke-WebRequest, Invoke-RestMethod,
                  WebClient, sockets, DNS lookups) and zero telemetry / phone-home.
    * NO ELEVATION: runs as a normal user, no admin rights required.
    * MIT LICENSE: see README.md / LICENSE.

.PARAMETER InputPath
  Path to the RMM CSV export (required). UTF-8 or Windows-1252, comma or semicolon delimited.

.PARAMETER OutputDir
  Directory for the generated CSV + JSON summary. Default: .\eol-inventory-output

.PARAMETER EolDate
  Windows Server 2016 end-of-support date. Default 2027-01-12 (Microsoft published date).

.PARAMETER AsOf
  Reference date for "days until EOL" (yyyy-MM-dd). Default: today.

.PARAMETER Server2016Only
  Only output rows detected as Windows Server 2016 (default outputs all devices with an IsServer2016 column).

.EXAMPLE
  .\Export-MspEolInventory.ps1 -InputPath .\ninjaone_devices.csv
  .\Export-MspEolInventory.ps1 -InputPath .\datto_audit.csv -OutputDir .\out -Server2016Only

.NOTES
  MIT License. Zero network. Zero telemetry. Read-only by construction.
  Windows Server 2016 support ends 2027-01-12 (last monthly update).
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$InputPath,

    [string]$OutputDir = (Join-Path (Get-Location).Path 'eol-inventory-output'),

    [ValidatePattern('^\d{4}-\d{2}-\d{2}$')]
    [string]$EolDate = '2027-01-12',

    [ValidatePattern('^\d{4}-\d{2}-\d{2}$')]
    [string]$AsOf = '',

    [switch]$Server2016Only
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# --------------------------------------------------------------------------- helpers
function Get-NormalizedName {
    param([string]$Name)
    if ($null -eq $Name) { return '' }
    return ($Name -replace '[^A-Za-z0-9]', '').ToLowerInvariant()
}

function Get-Cell {
    param($Row, [string[]]$Candidates)
    foreach ($cand in $Candidates) {
        $want = Get-NormalizedName $cand
        foreach ($prop in $Row.PSObject.Properties) {
            if ((Get-NormalizedName $prop.Name) -eq $want) {
                $val = $prop.Value
                if ($null -ne $val) { return ([string]$val).Trim() }
            }
        }
    }
    return ''
}

function Convert-ToGb {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $m = [regex]::Match($Text, '([0-9]+(?:[\.,][0-9]+)?)\s*(TB|GB|MB|G|M|T)?', 'IgnoreCase')
    if (-not $m.Success) { return $null }
    $num = [double]::Parse(($m.Groups[1].Value -replace ',', '.'), [System.Globalization.CultureInfo]::InvariantCulture)
    $unit = $m.Groups[2].Value.ToUpperInvariant()
    switch ($unit) {
        'TB' { return [math]::Round($num * 1024, 1) }
        'T'  { return [math]::Round($num * 1024, 1) }
        'MB' { return [math]::Round($num / 1024, 1) }
        'M'  { return [math]::Round($num / 1024, 1) }
        'GB' { return [math]::Round($num, 1) }
        'G'  { return [math]::Round($num, 1) }
        default {
            # Bare number: treat >= 512 as MB (e.g. 16384), otherwise GB
            if ($num -ge 512) { return [math]::Round($num / 1024, 1) }
            return [math]::Round($num, 1)
        }
    }
}

function Test-Server2016 {
    param([string]$OsName, [string]$OsVersion, [string]$OsBuild)
    $hay = ("$OsName $OsVersion $OsBuild").ToLowerInvariant()
    if ($hay -match 'server\s*2016') { return $true }
    if ($hay -match 'windows\s*server' -and $hay -match '\b1607\b') { return $true }
    if ($hay -match 'windows\s*server' -and $hay -match '\b14393\b') { return $true }
    if ($hay -match '^1607$' -or $hay -match '10\.0\.14393') { return $true }
    return $false
}

function Get-EolBucket {
    param([int]$Days)
    if ($Days -lt 0)   { return 'EXPIRED' }
    if ($Days -le 90)  { return '<=90d' }
    if ($Days -le 180) { return '<=180d' }
    if ($Days -le 365) { return '<=365d' }
    return '>365d'
}

function Get-Delimiter {
    param([string]$FirstLine)
    $commas = ([regex]::Matches($FirstLine, ',')).Count
    $semis = ([regex]::Matches($FirstLine, ';')).Count
    if ($semis -gt $commas) { return ';' }
    return ','
}

# --------------------------------------------------------------------------- schema fingerprints
$COL = @{
    Hostname     = @('hostname', 'device name', 'deviceName', 'system name', 'systemName', 'computer', 'computer name', 'computerName', 'name', 'node', 'nodeName', 'workstation', 'display name')
    OsName       = @('os', 'os name', 'osName', 'operating system', 'operatingSystem', 'os type', 'osType', 'os family', 'osFamily', 'platform', 'system')
    OsVersion    = @('os version', 'osVersion', 'version', 'os build', 'osBuild', 'build', 'build number', 'windows version', 'osVersionRaw')
    Cpu          = @('cpu', 'cpu model', 'cpuModel', 'processor', 'processor name', 'cpu name', 'cpuName')
    Memory       = @('memory', 'ram', 'total memory', 'totalMemory', 'memory (gb)', 'ram (gb)', 'memoryGb', 'physical memory', 'memory total')
    Disk         = @('disk', 'disk size', 'diskSize', 'storage', 'total disk', 'disk (gb)', 'hdd', 'hard drive', 'primary disk', 'diskGb', 'disk total')
    Manufacturer = @('manufacturer', 'make', 'vendor', 'system manufacturer', 'systemManufacturer', 'brand')
    Model        = @('model', 'system model', 'systemModel', 'product', 'product name', 'device model')
    Serial       = @('serial', 'serial number', 'serialNumber', 'service tag', 'serviceTag', 'bios serial', 'asset tag')
    Ip           = @('ip', 'ip address', 'ipAddress', 'ipv4', 'primary ip', 'internal ip', 'last ip')
    Domain       = @('domain', 'domain name', 'domainName', 'workgroup', 'ad domain')
    LastSeen     = @('last seen', 'lastSeen', 'last contact', 'lastContact', 'last check-in', 'lastCheckin', 'last online', 'lastOnline', 'last audit')
    OsFamily     = @('os family', 'osFamily', 'device type', 'deviceType', 'type', 'node class', 'nodeClass', 'category')
}

# --------------------------------------------------------------------------- read input (read-only)
$resolved = (Resolve-Path -LiteralPath $InputPath).Path
$firstLine = Get-Content -LiteralPath $resolved -TotalCount 1 -Encoding UTF8
$delimiter = Get-Delimiter $firstLine
$rows = @(Import-Csv -LiteralPath $resolved -Delimiter $delimiter)
if ($rows.Count -eq 0) {
    throw "No data rows found in $resolved"
}

$columns = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
$schema = @{}
foreach ($key in $COL.Keys) {
    $found = ''
    foreach ($cand in $COL[$key]) {
        $want = Get-NormalizedName $cand
        $match = $columns | Where-Object { (Get-NormalizedName $_) -eq $want } | Select-Object -First 1
        if ($match) { $found = $match; break }
    }
    $schema[$key] = $found
}
if (-not $schema['Hostname']) {
    throw "Could not detect a hostname column. Columns found: $($columns -join ', ')"
}

# RMM fingerprint (for the Source column)
$allCols = ($columns -join ',').ToLowerInvariant()
$rmmSource = 'Generic CSV'
if ($allCols -match 'ninja|node\s*class|offline') { $rmmSource = 'NinjaOne' }
elseif ($allCols -match 'datto|siteuid|sitename|last\s*audit|hard\s*drive\s*size|service\s*tag') { $rmmSource = 'Datto RMM' }
elseif ($allCols -match 'connectwise|computerid|last\s*contact|^computer,') { $rmmSource = 'ConnectWise Automate' }

# --------------------------------------------------------------------------- analyse
if ([string]::IsNullOrWhiteSpace($AsOf)) { $asOfDate = (Get-Date).Date } else { $asOfDate = [datetime]::ParseExact($AsOf, 'yyyy-MM-dd', $null) }
$eol = [datetime]::ParseExact($EolDate, 'yyyy-MM-dd', $null)
$daysUntilEol = [int]($eol - $asOfDate).TotalDays

$out = New-Object System.Collections.Generic.List[object]
foreach ($row in $rows) {
    $osName = Get-Cell $row @($schema['OsName'], 'os', 'operating system', 'os name')
    $osVer  = Get-Cell $row @($schema['OsVersion'], 'os version', 'version', 'build')
    $build  = Get-Cell $row @('build', 'os build', 'osBuild', 'build number')
    $is2016 = Test-Server2016 -OsName $osName -OsVersion $osVer -OsBuild $build

    $memRaw = Get-Cell $row @($schema['Memory'])
    $diskRaw = Get-Cell $row @($schema['Disk'])
    $memGb = Convert-ToGb $memRaw
    $diskGb = Convert-ToGb $diskRaw

    $rec = [pscustomobject]@{
        Hostname     = Get-Cell $row @($schema['Hostname'])
        RmmSource    = $rmmSource
        OsName       = $osName
        OsVersion    = $osVer
        OsBuild      = $build
        IsServer2016 = $is2016
        EolDate      = if ($is2016) { $EolDate } else { '' }
        DaysUntilEol = if ($is2016) { $daysUntilEol } else { $null }
        EolBucket    = if ($is2016) { Get-EolBucket $daysUntilEol } else { 'n/a' }
        CpuModel     = Get-Cell $row @($schema['Cpu'])
        MemoryGb     = $memGb
        DiskGb       = $diskGb
        Manufacturer = Get-Cell $row @($schema['Manufacturer'])
        Model        = Get-Cell $row @($schema['Model'])
        SerialNumber = Get-Cell $row @($schema['Serial'])
        IpAddress    = Get-Cell $row @($schema['Ip'])
        Domain       = Get-Cell $row @($schema['Domain'])
        LastSeen     = Get-Cell $row @($schema['LastSeen'])
        SourceFile   = (Split-Path -Leaf $resolved)
    }
    if ($Server2016Only -and -not $is2016) { continue }
    $out.Add($rec)
}

# --------------------------------------------------------------------------- write output
if (-not (Test-Path -LiteralPath $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}
$stamp = (Get-Date).ToString('yyyyMMdd-HHmmss')
$csvPath = Join-Path $OutputDir ("msp-eol-inventory_{0}.csv" -f $stamp)
$jsonPath = Join-Path $OutputDir ("msp-eol-summary_{0}.json" -f $stamp)

$out | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8

$s2016 = @($out | Where-Object { $_.IsServer2016 })
$byBucket = @{}
foreach ($b in @('EXPIRED', '<=90d', '<=180d', '<=365d', '>365d')) {
    $byBucket[$b] = @($s2016 | Where-Object { $_.EolBucket -eq $b }).Count
}
$summary = [ordered]@{
    generated_at      = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    tool              = 'Export-MspEolInventory.ps1'
    tool_version      = '1.0.0'
    license           = 'MIT'
    network_calls     = 0
    telemetry         = 'none'
    input_file        = (Split-Path -Leaf $resolved)
    rmm_detected      = $rmmSource
    columns_mapped    = $schema
    as_of             = $asOfDate.ToString('yyyy-MM-dd')
    server_2016_eol   = $EolDate
    days_until_eol    = $daysUntilEol
    devices_total     = $out.Count
    server_2016_count = $s2016.Count
    server_2016_by_bucket = $byBucket
    hardware_columns_present = [ordered]@{
        cpu = [bool]$schema['Cpu']; memory = [bool]$schema['Memory']; disk = [bool]$schema['Disk']
        manufacturer = [bool]$schema['Manufacturer']; model = [bool]$schema['Model']; serial = [bool]$schema['Serial']
    }
    output_csv        = $csvPath
}
$summary | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $jsonPath -Encoding UTF8

Write-Host ''
Write-Host ("Export-MspEolInventory (offline, read-only) - input: {0} [{1}]" -f (Split-Path -Leaf $resolved), $rmmSource)
Write-Host ("Devices scanned: {0}  |  Windows Server 2016: {1}  |  EOL {2} (in {3} days)" -f $out.Count, $s2016.Count, $EolDate, $daysUntilEol)
Write-Host ("Buckets: EXPIRED={0}  <=90d={1}  <=180d={2}  <=365d={3}  >365d={4}" -f $byBucket['EXPIRED'], $byBucket['<=90d'], $byBucket['<=180d'], $byBucket['<=365d'], $byBucket['>365d'])
Write-Host ("CSV : {0}" -f $csvPath)
Write-Host ("JSON: {0}" -f $jsonPath)
Write-Host ''
Write-Host "Done. Zero network calls, zero telemetry, input file untouched."
