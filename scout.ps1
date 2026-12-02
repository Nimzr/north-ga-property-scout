<#
.SYNOPSIS
    North Georgia 5+ Acre Property Scout (Realty in US + Zillow via RapidAPI)
.DESCRIPTION
    Searches for active homes north of Cumming, GA matching budget, acreage, and bedroom criteria,
    enriches new listings with full descriptions, detects Fiber Internet and Barn/Workshop bonuses,
    tracks price drops across runs, and generates Markdown + interactive HTML reports.
#>
[CmdletBinding()]
param(
    [switch]$Demo,
    [switch]$ReprocessOnly,
    [ValidateSet("all", "realty", "zillow")]
    [string]$Source = "all",
    [switch]$ForceZillow,
    [switch]$SkipDetails,
    [int]$MaxDetailFetches = 0,
    [string]$ConfigPath = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $ScriptDir "config.json"
}

# Ensure TLS 1.2 for HTTPS requests in Windows PowerShell 5.1
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
} catch {}

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
function Get-Prop {
    param($Obj, [string]$Name, $Default = $null)
    if ($null -eq $Obj) { return $Default }
    if ($Obj -is [System.Collections.IDictionary]) {
        if ($Obj.Contains($Name)) { return $Obj[$Name] }
        return $Default
    }
    $prop = $Obj.PSObject.Properties[$Name]
    if ($null -ne $prop) { return $prop.Value }
    return $Default
}

function Load-DotEnv {
    param([string]$EnvFile)
    if (-not (Test-Path $EnvFile)) { return }
    foreach ($line in Get-Content -Path $EnvFile -Encoding UTF8) {
        $trimmed = $line.Trim()
        if ([string]::IsNullOrWhiteSpace($trimmed) -or $trimmed.StartsWith("#")) { continue }
        $idx = $trimmed.IndexOf("=")
        if ($idx -gt 0) {
            $k = $trimmed.Substring(0, $idx).Trim()
            $v = $trimmed.Substring($idx + 1).Trim().Trim('"').Trim("'")
            if (-not [string]::IsNullOrWhiteSpace($k) -and [string]::IsNullOrWhiteSpace([Environment]::GetEnvironmentVariable($k))) {
                [Environment]::SetEnvironmentVariable($k, $v, "Process")
            }
        }
    }
}

function Normalize-AddressKey {
    param([string]$Street, [string]$City, [string]$Zip)
    $s = ""
    if ($Street) { $s = $Street.ToLowerInvariant() }
    $s = [regex]::Replace($s, "[^a-z0-9\s]", " ")
    $replacements = @(
        @("\broad\b", "rd"),
        @("\bdrive\b", "dr"),
        @("\blane\b", "ln"),
        @("\bstreet\b", "st"),
        @("\bavenue\b", "ave"),
        @("\btrail\b", "trl"),
        @("\bcourt\b", "ct"),
        @("\bcircle\b", "cir"),
        @("\bhighway\b", "hwy"),
        @("\bparkway\b", "pkwy"),
        @("\bmountain\b", "mtn"),
        @("\bnorth\b", "n"),
        @("\bsouth\b", "s"),
        @("\beast\b", "e"),
        @("\bwest\b", "w")
    )
    foreach ($pair in $replacements) {
        $s = [regex]::Replace($s, $pair[0], $pair[1])
    }
    $s = [regex]::Replace($s, "\s+", " ").Trim()
    $c = ""
    if ($City) { $c = ([regex]::Replace($City.ToLowerInvariant(), "[^a-z0-9]", "")) }
    $z = ""
    if ($Zip) { $z = ($Zip.Trim() -replace "[^0-9]", ""); if ($z.Length -gt 5) { $z = $z.Substring(0, 5) } }
    return "$s|$c|$z"
}

function Extract-Snippet {
    param([string]$Text, [string]$Pattern)
    if ([string]::IsNullOrWhiteSpace($Text) -or [string]::IsNullOrWhiteSpace($Pattern)) { return $null }
    $m = [regex]::Match($Text, $Pattern)
    if (-not $m.Success) { return $null }
    $start = [Math]::Max(0, $m.Index - 55)
    $len = [Math]::Min($Text.Length - $start, $m.Length + 110)
    $raw = $Text.Substring($start, $len) -replace "\s+", " "
    $prefix = ""
    if ($start -gt 0) { $prefix = "..." }
    $suffix = ""
    if (($start + $len) -lt $Text.Length) { $suffix = "..." }
    return "$prefix$($raw.Trim())$suffix"
}

function Get-HighResPhotoUrl {
    param([string]$Url)
    if ([string]::IsNullOrWhiteSpace($Url)) { return "" }
    # Realtor.com CDN returns tiny ~4KB thumbnails ending in 's.jpg'; 'od-w1024_h768.webp' is crisp 1024x768
    if ($Url -match '^https?://[^/]*rdcpix\.com/.*s\.jpg(\?.*)?$') {
        return ($Url -replace 's\.jpg(\?.*)?$', 'od-w1024_h768.webp')
    }
    return $Url
}

function ConvertTo-Acres {
    param($Value, [string]$Unit)
    if ($null -eq $Value) { return 0.0 }
    try {
        $num = [double]$Value
    } catch {
        return 0.0
    }
    if ($num -le 0) { return 0.0 }
    $u = ""
    if ($Unit) { $u = $Unit.ToLowerInvariant().Trim() }
    if ($u -match "acre") {
        return [Math]::Round($num, 2)
    }
    if ($u -match "sqft|sq\s*ft|square") {
        return [Math]::Round($num / 43560.0, 2)
    }
    # Heuristic if unit missing: > 500 is almost certainly sqft
    if ($num -gt 500) {
        return [Math]::Round($num / 43560.0, 2)
    }
    return [Math]::Round($num, 2)
}

function Format-Currency {
    param($Amount)
    if ($null -eq $Amount) { return "N/A" }
    return ('${0:N0}' -f [double]$Amount)
}

function Get-UsageTracker {
    param([string]$UsageFile)
    $monthKey = (Get-Date).ToString("yyyy-MM")
    $tracker = @{
        month = $monthKey
        counts = @{
            realty_in_us = 0
            zillow_openwebninja = 0
        }
        last_run = $null
    }
    if (Test-Path $UsageFile) {
        try {
            $loaded = Get-Content -Path $UsageFile -Raw -Encoding UTF8 | ConvertFrom-Json
            if ((Get-Prop $loaded "month") -eq $monthKey) {
                $c = Get-Prop $loaded "counts"
                $tracker.counts.realty_in_us = [int](Get-Prop $c "realty_in_us" 0)
                $tracker.counts.zillow_openwebninja = [int](Get-Prop $c "zillow_openwebninja" 0)
                $tracker.last_run = Get-Prop $loaded "last_run"
            }
        } catch {}
    }
    return $tracker
}

function Save-UsageTracker {
    param($Tracker, [string]$UsageFile)
    $Tracker.last_run = (Get-Date).ToString("o")
    $Tracker | ConvertTo-Json -Depth 5 | Set-Content -Path $UsageFile -Encoding UTF8
}

function Can-UseQuota {
    param($Tracker, [string]$Provider, [int]$Limit)
    $used = [int]$Tracker.counts[$Provider]
    return ($used -lt $Limit)
}

function Add-QuotaUse {
    param($Tracker, [string]$Provider, [int]$Count = 1)
    $Tracker.counts[$Provider] = [int]$Tracker.counts[$Provider] + $Count
}

# ---------------------------------------------------------------------------
# Provider 1: Realty in US (Realtor.com / MLS via RapidAPI)
# ---------------------------------------------------------------------------
function Invoke-RealtyInUsSearch {
    param($Config, [string]$ApiKey, $UsageTracker)
    $apiCfg = $Config.apis.realty_in_us
    $results = New-Object System.Collections.ArrayList
    $status = @{ ok = $false; message = ""; calls = 0 }

    if (-not $apiCfg.enabled) {
        $status.message = "Disabled in config.json"
        return @{ listings = $results; status = $status }
    }
    if (-not (Can-UseQuota -Tracker $UsageTracker -Provider "realty_in_us" -Limit $apiCfg.monthly_limit)) {
        $status.message = "Monthly quota safety limit reached ($($UsageTracker.counts.realty_in_us)/$($apiCfg.monthly_limit))"
        return @{ listings = $results; status = $status }
    }

    $minLotSqft = [int][Math]::Floor($Config.criteria.min_acres * 43560)
    $bodyObj = @{
        limit = [int]$apiCfg.page_limit
        offset = 0
        status = @("for_sale")
        boundary = @{
            coordinates = @(
                ,($Config.region.polygon_lon_lat)
            )
        }
        beds = @{ min = [int]$Config.criteria.min_beds }
        price = @{
            min = [int]$Config.criteria.price_min
            max = [int]$Config.criteria.price_max
        }
        lot_sqft = @{ min = $minLotSqft }
        type = @("single_family", "farm")
        sort = @{
            direction = "desc"
            field = "list_date"
        }
    }
    $headers = @{
        "content-type"    = "application/json"
        "X-RapidAPI-Key"  = $ApiKey
        "X-RapidAPI-Host" = $apiCfg.host
    }

    try {
        $jsonBody = $bodyObj | ConvertTo-Json -Depth 8 -Compress
        $resp = Invoke-RestMethod -Method Post -Uri $apiCfg.list_endpoint -Headers $headers -Body $jsonBody -TimeoutSec 45
        Add-QuotaUse -Tracker $UsageTracker -Provider "realty_in_us" -Count 1
        $status.calls += 1

        $rawItems = $null
        $dataNode = Get-Prop $resp "data"
        if ($null -ne $dataNode) {
            $hs = Get-Prop $dataNode "home_search"
            if ($null -eq $hs) {
                $resNode = Get-Prop $dataNode "results"
                if ($null -ne $resNode) { $hs = Get-Prop $resNode "home_search" }
            }
            if ($null -ne $hs) {
                $rawItems = Get-Prop $hs "results"
            }
        }
        if ($null -eq $rawItems) { $rawItems = @() }

        foreach ($item in $rawItems) {
            $propId = [string](Get-Prop $item "property_id" "")
            $desc = Get-Prop $item "description"
            $loc = Get-Prop $item "location"
            $addr = Get-Prop $loc "address"
            $coord = Get-Prop $addr "coordinate"
            $countyObj = Get-Prop $loc "county"
            $photoObj = Get-Prop $item "primary_photo"

            $street = [string](Get-Prop $addr "line" "")
            $city = [string](Get-Prop $addr "city" "")
            $state = [string](Get-Prop $addr "state_code" "")
            $zip = [string](Get-Prop $addr "postal_code" "")
            $county = [string](Get-Prop $countyObj "name" "")
            $lat = Get-Prop $coord "lat"
            $lon = Get-Prop $coord "lon"

            $price = Get-Prop $item "list_price"
            $beds = Get-Prop $desc "beds"
            $baths = Get-Prop $desc "baths"
            if ($null -eq $baths) { $baths = Get-Prop $desc "baths_consolidated" }
            $sqft = Get-Prop $desc "sqft"
            $lotSqft = Get-Prop $desc "lot_sqft"
            $acres = ConvertTo-Acres -Value $lotSqft -Unit "sqft"
            $ptype = [string](Get-Prop $desc "type" "single_family")
            $yearBuilt = Get-Prop $desc "year_built"
            $permalink = [string](Get-Prop $item "permalink" "")
            $url = ""
            if ($permalink) {
                if ($permalink.StartsWith("http")) { $url = $permalink }
                else { $url = "https://www.realtor.com/realestateandhomes-detail/$permalink" }
            } elseif (Get-Prop $item "href") {
                $url = [string](Get-Prop $item "href")
            }

            $tags = @()
            $rawTags = Get-Prop $item "tags"
            if ($null -ne $rawTags) {
                foreach ($t in $rawTags) { $tags += [string]$t }
            }

            $listing = [ordered]@{
                source         = "realty_in_us"
                source_id      = $propId
                street         = $street
                city           = $city
                state          = $state
                zip            = $zip
                county         = $county
                lat            = $lat
                lon            = $lon
                price          = $price
                beds           = $beds
                baths          = $baths
                sqft           = $sqft
                acres          = $acres
                property_type  = $ptype
                year_built     = $yearBuilt
                list_date      = [string](Get-Prop $item "list_date" "")
                url            = $url
                photo_url      = (Get-HighResPhotoUrl ([string](Get-Prop $photoObj "href" "")))
                tags           = $tags
                description    = ""
                features_text  = ($tags -join ", ")
            }
            [void]$results.Add($listing)
        }
        $status.ok = $true
        $status.message = "Fetched $($results.Count) candidate listings"
    } catch {
        $status.ok = $false
        $status.message = "Error: $($_.Exception.Message)"
    }
    return @{ listings = $results; status = $status }
}

function Get-RealtyInUsDetail {
    param($Config, [string]$ApiKey, [string]$PropertyId, $UsageTracker)
    $apiCfg = $Config.apis.realty_in_us
    if ([string]::IsNullOrWhiteSpace($PropertyId)) { return $null }
    if (-not (Can-UseQuota -Tracker $UsageTracker -Provider "realty_in_us" -Limit $apiCfg.monthly_limit)) {
        return $null
    }
    $headers = @{
        "X-RapidAPI-Key"  = $ApiKey
        "X-RapidAPI-Host" = $apiCfg.host
    }
    $uri = "$($apiCfg.detail_endpoint)?property_id=$([Uri]::EscapeDataString($PropertyId))"
    try {
        $resp = Invoke-RestMethod -Method Get -Uri $uri -Headers $headers -TimeoutSec 30
        Add-QuotaUse -Tracker $UsageTracker -Provider "realty_in_us" -Count 1
        $data = Get-Prop $resp "data"
        $homeObj = Get-Prop $data "home"
        if ($null -eq $homeObj) { $homeObj = Get-Prop $data "property" }
        if ($null -eq $homeObj) { $homeObj = $data }
        if ($null -eq $homeObj) { return $null }

        $descObj = Get-Prop $homeObj "description"
        $descText = ""
        if ($descObj -is [string]) {
            $descText = $descObj
        } elseif ($null -ne $descObj) {
            $descText = [string](Get-Prop $descObj "text" "")
        }

        $featureParts = New-Object System.Collections.ArrayList
        $detailsArr = Get-Prop $homeObj "details"
        if ($null -ne $detailsArr) {
            foreach ($cat in $detailsArr) {
                $catName = [string](Get-Prop $cat "category" "")
                $txtArr = Get-Prop $cat "text"
                if ($null -ne $txtArr) {
                    [void]$featureParts.Add("$catName`: $($txtArr -join '; ')")
                }
            }
        }
        $lotSqft = Get-Prop $descObj "lot_sqft"
        $yearBuilt = Get-Prop $descObj "year_built"
        $county = ""
        $loc = Get-Prop $homeObj "location"
        if ($null -ne $loc) {
            $cObj = Get-Prop $loc "county"
            if ($null -ne $cObj) { $county = [string](Get-Prop $cObj "name" "") }
        }
        return @{
            description   = $descText
            features_text = ($featureParts -join " | ")
            acres         = $(if ($lotSqft) { ConvertTo-Acres -Value $lotSqft -Unit "sqft" } else { $null })
            year_built    = $yearBuilt
            county        = $county
        }
    } catch {
        Write-Warning "Realty in US detail fetch failed for $PropertyId`: $($_.Exception.Message)"
        return $null
    }
}

# ---------------------------------------------------------------------------
# Provider 2: Real-Time Real Estate Data (Zillow via RapidAPI)
# ---------------------------------------------------------------------------
function Invoke-ZillowSearch {
    param($Config, [string]$ApiKey, $UsageTracker, [switch]$Force)
    $apiCfg = $Config.apis.zillow_openwebninja
    $results = New-Object System.Collections.ArrayList
    $status = @{ ok = $false; skipped = $false; message = ""; calls = 0 }

    if (-not $apiCfg.enabled) {
        $status.skipped = $true
        $status.message = "Disabled in config.json"
        return @{ listings = $results; status = $status }
    }
    if (-not $Force -and $apiCfg.run_mode -eq "morning_only") {
        $hour = (Get-Date).Hour
        if ($hour -ge [int]$apiCfg.morning_cutoff_hour) {
            $status.skipped = $true
            $status.ok = $true
            $status.message = "Skipped on evening run (morning_only saves Zillow free-tier quota; pass -ForceZillow to run now)"
            return @{ listings = $results; status = $status }
        }
    }
    if (-not (Can-UseQuota -Tracker $UsageTracker -Provider "zillow_openwebninja" -Limit $apiCfg.monthly_limit)) {
        $status.message = "Monthly quota safety limit reached ($($UsageTracker.counts.zillow_openwebninja)/$($apiCfg.monthly_limit))"
        return @{ listings = $results; status = $status }
    }

    $minLotSqft = [int][Math]::Floor($Config.criteria.min_acres * 43560)
    $locQuery = [string](Get-Prop $apiCfg "location_query" "GA")
    $maxPages = [int](Get-Prop $apiCfg "pages" 1)
    if ($maxPages -lt 1) { $maxPages = 1 }

    $headers = @{
        "X-RapidAPI-Key"  = $ApiKey
        "X-RapidAPI-Host" = $apiCfg.host
    }

    try {
        for ($page = 1; $page -le $maxPages; $page++) {
            if (-not (Can-UseQuota -Tracker $UsageTracker -Provider "zillow_openwebninja" -Limit $apiCfg.monthly_limit)) {
                break
            }
            $qs = @(
                "location=$([Uri]::EscapeDataString($locQuery))",
                "home_status=FOR_SALE",
                "home_type=HOUSES",
                "min_price=$($Config.criteria.price_min)",
                "max_price=$($Config.criteria.price_max)",
                "min_lot_size=$minLotSqft",
                "sort=NEWEST",
                "page=$page"
            ) -join "&"

            $uri = "$($apiCfg.search_endpoint)?$qs"
            $resp = Invoke-RestMethod -Method Get -Uri $uri -Headers $headers -TimeoutSec 45
            Add-QuotaUse -Tracker $UsageTracker -Provider "zillow_openwebninja" -Count 1
            $status.calls += 1

            $dataNode = Get-Prop $resp "data"
            $rawItems = $null
            if ($dataNode -is [System.Collections.IEnumerable] -and -not ($dataNode -is [string])) {
                $rawItems = $dataNode
            } elseif ($null -ne $dataNode) {
                $rawItems = Get-Prop $dataNode "home_search"
                if ($null -eq $rawItems) { $rawItems = Get-Prop $dataNode "results" }
                if ($null -eq $rawItems) { $rawItems = Get-Prop $dataNode "properties" }
            }
            if ($null -eq $rawItems -or @($rawItems).Count -eq 0) { break }

            foreach ($item in $rawItems) {
                $zpid = [string](Get-Prop $item "zpid" "")
                if ([string]::IsNullOrWhiteSpace($zpid)) { $zpid = [string](Get-Prop $item "id" "") }

                $street = [string](Get-Prop $item "streetAddress" "")
                if (-not $street) { $street = [string](Get-Prop $item "addressStreet" "") }
                if (-not $street) { $street = [string](Get-Prop $item "address" "") }
                $city = [string](Get-Prop $item "city" "")
                if (-not $city) { $city = [string](Get-Prop $item "addressCity" "") }
                $state = [string](Get-Prop $item "state" "")
                if (-not $state) { $state = [string](Get-Prop $item "addressState" "") }
                $zip = [string](Get-Prop $item "zipcode" "")
                if (-not $zip) { $zip = [string](Get-Prop $item "addressZipcode" "") }
                $county = [string](Get-Prop $item "county" "")
                $lat = Get-Prop $item "latitude"
                $lon = Get-Prop $item "longitude"

                $price = Get-Prop $item "price"
                if ($null -eq $price) { $price = Get-Prop $item "unformattedPrice" }
                $beds = Get-Prop $item "bedrooms"
                if ($null -eq $beds) { $beds = Get-Prop $item "beds" }
                $baths = Get-Prop $item "bathrooms"
                if ($null -eq $baths) { $baths = Get-Prop $item "baths" }
                $sqft = Get-Prop $item "livingArea"
                if ($null -eq $sqft -or $sqft -eq 0) { $sqft = Get-Prop $item "area" }
                if ($sqft -eq 0) { $sqft = $null }

                $lotVal = Get-Prop $item "lotAreaValue"
                $lotUnit = [string](Get-Prop $item "lotAreaUnit" "")
                if (-not $lotUnit) { $lotUnit = [string](Get-Prop $item "lotAreaUnits" "") }
                if ($null -eq $lotVal) {
                    $lotVal = Get-Prop $item "lotSize"
                    $lotUnit = "sqft"
                }
                $acres = ConvertTo-Acres -Value $lotVal -Unit $lotUnit

                $ptype = [string](Get-Prop $item "homeType" "single_family").ToLowerInvariant()
                $detailUrl = [string](Get-Prop $item "detailUrl" "")
                if ($detailUrl -and -not $detailUrl.StartsWith("http")) {
                    $detailUrl = "https://www.zillow.com$detailUrl"
                } elseif (-not $detailUrl -and $zpid) {
                    $detailUrl = "https://www.zillow.com/homedetails/$($zpid)_zpid/"
                }

                $flex = [string](Get-Prop $item "flexFieldText" "")

                $listing = [ordered]@{
                    source         = "zillow"
                    source_id      = $zpid
                    street         = $street
                    city           = $city
                    state          = $state
                    zip            = $zip
                    county         = $county
                    lat            = $lat
                    lon            = $lon
                    price          = $price
                    beds           = $beds
                    baths          = $baths
                    sqft           = $sqft
                    acres          = $acres
                    property_type  = $ptype
                    year_built     = Get-Prop $item "yearBuilt"
                    list_date      = ""
                    url            = $detailUrl
                    photo_url      = [string](Get-Prop $item "imgSrc" "")
                    tags           = @()
                    description    = [string](Get-Prop $item "description" "")
                    features_text  = $flex
                }
                [void]$results.Add($listing)
            }
            if ($page -lt $maxPages) { Start-Sleep -Milliseconds 700 }
        }
        $status.ok = $true
        $status.message = "Fetched $($results.Count) statewide GA candidate listings across $($status.calls) page(s)"
    } catch {
        $status.ok = $false
        $status.message = "Error: $($_.Exception.Message)"
    }
    return @{ listings = $results; status = $status }
}

function Get-ZillowDetail {
    param($Config, [string]$ApiKey, [string]$Zpid, $UsageTracker)
    $apiCfg = $Config.apis.zillow_openwebninja
    if ([string]::IsNullOrWhiteSpace($Zpid)) { return $null }
    if (-not (Can-UseQuota -Tracker $UsageTracker -Provider "zillow_openwebninja" -Limit $apiCfg.monthly_limit)) {
        return $null
    }
    $headers = @{
        "X-RapidAPI-Key"  = $ApiKey
        "X-RapidAPI-Host" = $apiCfg.host
    }
    $uri = "$($apiCfg.detail_endpoint)?zpid=$([Uri]::EscapeDataString($Zpid))"
    try {
        $resp = Invoke-RestMethod -Method Get -Uri $uri -Headers $headers -TimeoutSec 30
        Add-QuotaUse -Tracker $UsageTracker -Provider "zillow_openwebninja" -Count 1
        $data = Get-Prop $resp "data"
        if ($null -eq $data) { $data = $resp }
        $descText = [string](Get-Prop $data "description" "")
        $featureParts = New-Object System.Collections.ArrayList
        $reso = Get-Prop $data "resoFacts"
        if ($null -ne $reso) {
            foreach ($field in @("otherStructures", "utilities", "lotFeatures", "exteriorFeatures", "parkingFeatures", "communityFeatures")) {
                $val = Get-Prop $reso $field
                if ($null -ne $val) {
                    if ($val -is [System.Collections.IEnumerable] -and -not ($val -is [string])) {
                        [void]$featureParts.Add("$field`: $($val -join ', ')")
                    } else {
                        [void]$featureParts.Add("$field`: $val")
                    }
                }
            }
        }
        $lotVal = Get-Prop $data "lotAreaValue"
        $lotUnit = [string](Get-Prop $data "lotAreaUnit" "")
        if (-not $lotUnit) { $lotUnit = [string](Get-Prop $data "lotAreaUnits" "") }
        return @{
            description   = $descText
            features_text = ($featureParts -join " | ")
            acres         = $(if ($lotVal) { ConvertTo-Acres -Value $lotVal -Unit $lotUnit } else { $null })
            year_built    = Get-Prop $data "yearBuilt"
            county        = [string](Get-Prop $data "county" "")
        }
    } catch {
        Write-Warning "Zillow detail fetch failed for $Zpid`: $($_.Exception.Message)"
        return $null
    }
}

# ---------------------------------------------------------------------------
# Demo Dataset (North Georgia realistic examples for verification)
# ---------------------------------------------------------------------------
function Get-DemoListings {
    return @(
        [ordered]@{
            source = "realty_in_us"; source_id = "DEMO-R1"
            street = "1482 Timber Ridge Rd"; city = "Dahlonega"; state = "GA"; zip = "30533"; county = "Lumpkin"
            lat = 34.5681; lon = -83.9912; price = 649000; beds = 3; baths = 2.5; sqft = 2340; acres = 12.4
            property_type = "single_family"; year_built = 2016; list_date = (Get-Date).AddDays(-2).ToString("yyyy-MM-dd")
            url = "https://www.realtor.com/realestateandhomes-search/Dahlonega_GA"
            photo_url = ""
            tags = @("barn", "high_speed_internet", "mountain_view")
            description = "Private 12.4-acre mountain retreat just outside Dahlonega! Features a 30x40 insulated pole barn with 200-amp power ready for a workshop, gentle pasture, creek frontage, and Windstream Kinetic fiber internet already connected for remote work."
            features_text = "Utilities: High-Speed Fiber Optic Available | Outbuildings: 30x40 Pole Barn / Workshop"
        },
        [ordered]@{
            source = "zillow"; source_id = "DEMO-Z1"
            street = "1482 Timber Ridge Road"; city = "Dahlonega"; state = "GA"; zip = "30533"; county = "Lumpkin"
            lat = 34.5682; lon = -83.9911; price = 649000; beds = 3; baths = 2.5; sqft = 2340; acres = 12.4
            property_type = "single_family"; year_built = 2016; list_date = (Get-Date).AddDays(-2).ToString("yyyy-MM-dd")
            url = "https://www.zillow.com/dahlonega-ga/"
            photo_url = ""
            tags = @()
            description = ""
            features_text = ""
        },
        [ordered]@{
            source = "realty_in_us"; source_id = "DEMO-R2"
            street = "715 Apple Orchard Ln"; city = "Ellijay"; state = "GA"; zip = "30540"; county = "Gilmer"
            lat = 34.7124; lon = -84.4620; price = 579000; beds = 3; baths = 2; sqft = 1980; acres = 11.2
            property_type = "single_family"; year_built = 2008; list_date = (Get-Date).AddDays(-5).ToString("yyyy-MM-dd")
            url = "https://www.realtor.com/realestateandhomes-search/Ellijay_GA"
            photo_url = ""
            tags = @("mountain_view")
            description = "Secluded 11.2 acres of wooded rolling hills in Gilmer County. High-speed ETC fiber optic internet at the house. Long gravel driveway, seasonal mountain views, wraparound porch, and a fenced garden area."
            features_text = "Internet: Ellijay Telephone (ETC) Fiber"
        },
        [ordered]@{
            source = "zillow"; source_id = "DEMO-Z3"
            street = "409 Old Mill Creek Dr"; city = "Clarkesville"; state = "GA"; zip = "30523"; county = "Habersham"
            lat = 34.6210; lon = -83.5320; price = 515000; beds = 2; baths = 2; sqft = 1720; acres = 7.8
            property_type = "single_family"; year_built = 2004; list_date = (Get-Date).AddDays(-1).ToString("yyyy-MM-dd")
            url = "https://www.zillow.com/clarkesville-ga/"
            photo_url = ""
            tags = @()
            description = "Charming 2BR/2BA craftsman cabin on 7.8 unrestricted acres in Habersham County. Includes a huge 2-story red barn and detached woodshop with concrete floor, plus Trailwave fiber internet from Habersham EMC!"
            features_text = "Structures: Red Barn, Detached Woodshop | Utilities: Trailwave Fiber"
        },
        [ordered]@{
            source = "realty_in_us"; source_id = "DEMO-R4"
            street = "2290 Blue Ridge Gap Rd"; city = "Blairsville"; state = "GA"; zip = "30512"; county = "Union"
            lat = 34.8650; lon = -83.9510; price = 685000; beds = 4; baths = 3; sqft = 2650; acres = 6.3
            property_type = "single_family"; year_built = 2019; list_date = (Get-Date).AddDays(-9).ToString("yyyy-MM-dd")
            url = "https://www.realtor.com/realestateandhomes-search/Blairsville_GA"
            photo_url = ""
            tags = @("workshop")
            description = "Modern farmhouse on 6.3 usable acres near Lake Nottely. Heated metal building / workshop with roll-up doors and loft storage. BRMEMC fiber internet available at road."
            features_text = "Outbuildings: Metal Building / Workshop"
        },
        [ordered]@{
            source = "realty_in_us"; source_id = "DEMO-R5"
            street = "880 Sharp Mountain Trl"; city = "Jasper"; state = "GA"; zip = "30143"; county = "Pickens"
            lat = 34.4712; lon = -84.4210; price = 459000; beds = 3; baths = 2; sqft = 1840; acres = 5.6
            property_type = "single_family"; year_built = 1999; list_date = (Get-Date).AddDays(-14).ToString("yyyy-MM-dd")
            url = "https://www.realtor.com/realestateandhomes-search/Jasper_GA"
            photo_url = ""
            tags = @()
            description = "Peaceful 5.6-acre wooded lot just north of Jasper with a well-maintained 3-bedroom ranch home, fiberglass tub surround, covered back deck, and room to build an outbuilding."
            features_text = ""
        },
        # Intentionally outside criteria (south of Cumming) to prove strict lat filter drops it!
        [ordered]@{
            source = "realty_in_us"; source_id = "DEMO-EXCLUDED-SOUTH"
            street = "100 Peachtree Pkwy"; city = "Cumming"; state = "GA"; zip = "30041"; county = "Forsyth"
            lat = 34.1400; lon = -84.1500; price = 550000; beds = 3; baths = 2; sqft = 2100; acres = 8.0
            property_type = "single_family"; year_built = 2010; list_date = (Get-Date).ToString("yyyy-MM-dd")
            url = "https://www.realtor.com/"
            photo_url = ""; tags = @(); description = "Should be excluded because south of Cumming."; features_text = ""
        }
    )
}

# ---------------------------------------------------------------------------
# Filtering & Scoring
# ---------------------------------------------------------------------------
function Test-MatchesCriteria {
    param($Listing, $Config)
    $state = [string]$Listing.state
    if ($state -and $state.ToUpperInvariant() -ne $Config.region.state.ToUpperInvariant()) {
        return $false
    }
    if ($null -ne $Listing.lat) {
        try {
            $latVal = [double]$Listing.lat
            if ($latVal -lt [double]$Config.region.lat_min -or $latVal -gt [double]$Config.region.lat_max) {
                return $false
            }
        } catch {}
    }
    if ($null -ne $Listing.lon) {
        try {
            $lonVal = [double]$Listing.lon
            if ($lonVal -lt [double]$Config.region.lon_min -or $lonVal -gt [double]$Config.region.lon_max) {
                return $false
            }
        } catch {}
    }
    if ($null -eq $Listing.price) { return $false }
    $p = [double]$Listing.price
    if ($p -lt [double]$Config.criteria.price_min -or $p -gt [double]$Config.criteria.price_max) {
        return $false
    }
    if ($null -eq $Listing.beds -or [double]$Listing.beds -lt [double]$Config.criteria.min_beds) {
        return $false
    }
    if ($null -eq $Listing.acres -or [double]$Listing.acres -lt [double]$Config.criteria.min_acres) {
        return $false
    }
    $ptype = ([string]$Listing.property_type).ToLowerInvariant()
    foreach ($ex in $Config.criteria.exclude_property_types) {
        if ($ptype -eq $ex.ToLowerInvariant()) { return $false }
    }
    return $true
}

function Evaluate-Bonuses {
    param($Record, $Config)
    $score = 0
    $bonuses = New-Object System.Collections.ArrayList
    $snippets = [ordered]@{}

    $acres = 0.0
    if ($null -ne $Record.acres) { $acres = [double]$Record.acres }
    if ($acres -ge [double]$Config.criteria.ideal_acres) {
        $score += [int]$Config.bonuses.ideal_acres_points
        [void]$bonuses.Add("10+ Acres")
    }

    $combined = "$($Record.description) $($Record.features_text) $($Record.tags -join ' ')"
    $fiberSnippet = Extract-Snippet -Text $combined -Pattern $Config.bonuses.fiber_regex
    if ($null -ne $fiberSnippet) {
        $score += [int]$Config.bonuses.fiber_points
        [void]$bonuses.Add("Fiber Internet")
        $snippets["fiber"] = $fiberSnippet
    }

    $internetPattern = [string](Get-Prop $Config.bonuses "internet_regex" "")
    $internetSnippet = if ($internetPattern) { Extract-Snippet -Text $combined -Pattern $internetPattern } else { $null }
    $hasInternet = ($null -ne $fiberSnippet) -or ($null -ne $internetSnippet)
    if ($null -ne $internetSnippet -and $null -eq $fiberSnippet) {
        $score += [int](Get-Prop $Config.bonuses "internet_points" 15)
        [void]$bonuses.Add("Internet")
        $snippets["internet"] = $internetSnippet
    }

    $barnSnippet = Extract-Snippet -Text $combined -Pattern $Config.bonuses.barn_workshop_regex
    if ($null -ne $barnSnippet) {
        $score += [int]$Config.bonuses.barn_workshop_points
        [void]$bonuses.Add("Barn / Workshop")
        $snippets["barn"] = $barnSnippet
    }

    $Record.score = $score
    $Record.bonuses = @($bonuses)
    $Record.has_ideal_acres = ($acres -ge [double]$Config.criteria.ideal_acres)
    $Record.has_fiber = ($null -ne $fiberSnippet)
    $Record.has_internet = $hasInternet
    $Record.has_barn = ($null -ne $barnSnippet)
    $Record.bonus_snippets = $snippets
}

# ---------------------------------------------------------------------------
# Main Execution
# ---------------------------------------------------------------------------
if (-not (Test-Path $ConfigPath)) {
    throw "Config file not found at $ConfigPath"
}
$config = Get-Content -Path $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json

$dataDir = Join-Path $PSScriptRoot "data"
$reportsDir = Join-Path $PSScriptRoot "reports"
$historyDir = Join-Path $reportsDir "history"
foreach ($d in @($dataDir, $reportsDir, $historyDir)) {
    if (-not (Test-Path $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
}

$dbFile = if ($Demo) { Join-Path $dataDir "demo_listings_db.json" } else { Join-Path $dataDir "listings_db.json" }
$usageFile = Join-Path $dataDir "api_usage.json"
$usageTracker = Get-UsageTracker -UsageFile $usageFile

Load-DotEnv -EnvFile (Join-Path $PSScriptRoot ".env")
$apiKey = [Environment]::GetEnvironmentVariable("RAPIDAPI_KEY")

if (-not $Demo -and -not $ReprocessOnly) {
    if ([string]::IsNullOrWhiteSpace($apiKey) -or $apiKey -eq "your_rapidapi_key_here") {
        Write-Host ""
        Write-Host "[SETUP NEEDED] RAPIDAPI_KEY is not configured yet." -ForegroundColor Yellow
        Write-Host "1. Copy '.env.example' to '.env' in: $PSScriptRoot"
        Write-Host "2. Paste your RapidAPI key into RAPIDAPI_KEY=..."
        Write-Host "3. Subscribe to the FREE Basic plans on RapidAPI for:"
        Write-Host "   - Realty in US (realty-in-us.p.rapidapi.com)"
        Write-Host "   - Real-Time Real Estate Data (real-time-real-estate-data.p.rapidapi.com)"
        Write-Host "4. Or run with -Demo to preview the dashboard with sample North Georgia listings."
        exit 2
    }
}

# Load existing database
$dbMap = @{}
if (Test-Path $dbFile) {
    try {
        $existingArr = Get-Content -Path $dbFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($null -ne $existingArr) {
            foreach ($rec in @($existingArr)) {
                $k = [string](Get-Prop $rec "key" "")
                if ($k) { $dbMap[$k] = $rec }
            }
        }
    } catch {
        Write-Warning "Could not parse existing DB ($dbFile); starting fresh."
    }
}

$nowIso = (Get-Date).ToString("o")
$todayStr = (Get-Date).ToString("yyyy-MM-dd")
$runTimestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm")
$runSlug = (Get-Date).ToString("yyyy-MM-dd_HHmm")

$incoming = New-Object System.Collections.ArrayList
$providerStatus = [ordered]@{}
$succeededSources = New-Object System.Collections.ArrayList

if ($Demo) {
    $demoRaw = Get-DemoListings
    foreach ($d in $demoRaw) { [void]$incoming.Add($d) }
    $providerStatus["realty_in_us"] = @{ ok = $true; skipped = $false; message = "Demo mode (sample North GA data)"; calls = 0 }
    $providerStatus["zillow"] = @{ ok = $true; skipped = $false; message = "Demo mode (sample North GA data)"; calls = 0 }
    [void]$succeededSources.Add("realty_in_us")
    [void]$succeededSources.Add("zillow")
} elseif ($ReprocessOnly) {
    $providerStatus["realty_in_us"] = @{ ok = $true; skipped = $true; message = "Reprocessed locally from cache (0 API calls)"; calls = 0 }
    $providerStatus["zillow"] = @{ ok = $true; skipped = $true; message = "Reprocessed locally from cache (0 API calls)"; calls = 0 }
} else {
    if ($Source -eq "all" -or $Source -eq "realty") {
        $rOut = Invoke-RealtyInUsSearch -Config $config -ApiKey $apiKey -UsageTracker $usageTracker
        $providerStatus["realty_in_us"] = $rOut.status
        if ($rOut.status.ok) {
            [void]$succeededSources.Add("realty_in_us")
            foreach ($item in $rOut.listings) { [void]$incoming.Add($item) }
        }
    }
    if ($Source -eq "all" -or $Source -eq "zillow") {
        $zOut = Invoke-ZillowSearch -Config $config -ApiKey $apiKey -UsageTracker $usageTracker -Force:$ForceZillow
        $providerStatus["zillow"] = $zOut.status
        if ($zOut.status.ok -and -not $zOut.status.skipped) {
            [void]$succeededSources.Add("zillow")
            foreach ($item in $zOut.listings) { [void]$incoming.Add($item) }
        }
    }
}

# Filter & deduplicate incoming listings
$seenThisRun = @{}
$newKeys = New-Object System.Collections.ArrayList
$priceDropKeys = New-Object System.Collections.ArrayList

foreach ($cand in $incoming) {
    if (-not (Test-MatchesCriteria -Listing $cand -Config $config)) { continue }

    $key = Normalize-AddressKey -Street $cand.street -City $cand.city -Zip $cand.zip
    if ([string]::IsNullOrWhiteSpace($key) -or $key -eq "||") {
        $key = "$($cand.source)|$($cand.source_id)"
    }

    # Proximity fallback merge if same area within ~110m & same beds
    if (-not $dbMap.ContainsKey($key) -and $null -ne $cand.lat -and $null -ne $cand.lon) {
        foreach ($existingKey in $dbMap.Keys) {
            $ex = $dbMap[$existingKey]
            $exLat = Get-Prop $ex "lat"
            $exLon = Get-Prop $ex "lon"
            if ($null -ne $exLat -and $null -ne $exLon) {
                $dLat = [Math]::Abs([double]$exLat - [double]$cand.lat)
                $dLon = [Math]::Abs([double]$exLon - [double]$cand.lon)
                if ($dLat -lt 0.0012 -and $dLon -lt 0.0012 -and ([int](Get-Prop $ex "beds" 0) -eq [int]$cand.beds)) {
                    $key = $existingKey
                    break
                }
            }
        }
    }

    $seenThisRun[$key] = $true

    if (-not $dbMap.ContainsKey($key)) {
        $rec = [ordered]@{
            key             = $key
            street          = $cand.street
            city            = $cand.city
            state           = $cand.state
            zip             = $cand.zip
            county          = $cand.county
            lat             = $cand.lat
            lon             = $cand.lon
            price           = [double]$cand.price
            prev_price      = $null
            price_drop      = 0
            price_history   = @( [ordered]@{ date = $todayStr; price = [double]$cand.price } )
            beds            = $cand.beds
            baths           = $cand.baths
            sqft            = $cand.sqft
            acres           = [double]$cand.acres
            property_type   = $cand.property_type
            year_built      = $cand.year_built
            list_date       = $cand.list_date
            photo_url       = $cand.photo_url
            sources         = @( $cand.source )
            source_ids      = [ordered]@{ "$($cand.source)" = $cand.source_id }
            urls            = [ordered]@{ "$($cand.source)" = $cand.url }
            tags            = @($cand.tags)
            description     = $cand.description
            features_text   = $cand.features_text
            details_fetched = (-not [string]::IsNullOrWhiteSpace($cand.description))
            first_seen      = $nowIso
            last_seen       = $nowIso
            missed_runs     = 0
            status          = "active"
            is_new          = $true
            score           = 0
            bonuses         = @()
            has_ideal_acres = $false
            has_fiber       = $false
            has_internet    = $false
            has_barn        = $false
            bonus_snippets  = [ordered]@{}
        }
        $dbMap[$key] = $rec
        [void]$newKeys.Add($key)
    } else {
        $existing = $dbMap[$key]
        # Convert PSObject to ordered hashtable for safe mutation in PS 5.1
        $rec = [ordered]@{}
        if ($existing -is [System.Collections.IDictionary]) {
            foreach ($ek in $existing.Keys) { $rec[$ek] = $existing[$ek] }
        } else {
            foreach ($p in $existing.PSObject.Properties) { $rec[$p.Name] = $p.Value }
        }

        # Normalize nested maps
        $sIds = [ordered]@{}
        $oldSIds = Get-Prop $rec "source_ids"
        if ($null -ne $oldSIds) {
            if ($oldSIds -is [System.Collections.IDictionary]) { foreach ($k2 in $oldSIds.Keys) { $sIds[$k2] = $oldSIds[$k2] } }
            else { foreach ($p2 in $oldSIds.PSObject.Properties) { $sIds[$p2.Name] = $p2.Value } }
        }
        $sIds[$cand.source] = $cand.source_id
        $rec["source_ids"] = $sIds

        $uMap = [ordered]@{}
        $oldUrls = Get-Prop $rec "urls"
        if ($null -ne $oldUrls) {
            if ($oldUrls -is [System.Collections.IDictionary]) { foreach ($k2 in $oldUrls.Keys) { $uMap[$k2] = $oldUrls[$k2] } }
            else { foreach ($p2 in $oldUrls.PSObject.Properties) { $uMap[$p2.Name] = $p2.Value } }
        }
        if ($cand.url) { $uMap[$cand.source] = $cand.url }
        $rec["urls"] = $uMap

        $srcs = New-Object System.Collections.ArrayList
        foreach ($s0 in @($rec["sources"])) { if ($s0 -and -not $srcs.Contains($s0)) { [void]$srcs.Add($s0) } }
        if (-not $srcs.Contains($cand.source)) { [void]$srcs.Add($cand.source) }
        $rec["sources"] = @($srcs)

        # Price change check
        $oldPrice = [double]$rec["price"]
        $newPrice = [double]$cand.price
        $rec["is_new"] = ($newKeys.Contains($key))
        if ($newPrice -ne $oldPrice -and $newPrice -gt 0) {
            $rec["prev_price"] = $oldPrice
            $rec["price"] = $newPrice
            $hist = New-Object System.Collections.ArrayList
            foreach ($h in @($rec["price_history"])) { [void]$hist.Add($h) }
            [void]$hist.Add([ordered]@{ date = $todayStr; price = $newPrice })
            $rec["price_history"] = @($hist)
            if ($newPrice -lt $oldPrice) {
                $rec["price_drop"] = ($oldPrice - $newPrice)
                if (-not $priceDropKeys.Contains($key)) { [void]$priceDropKeys.Add($key) }
            } else {
                $rec["price_drop"] = 0
            }
        } else {
            $rec["price_drop"] = 0
        }

        # Fill missing metadata
        if (-not $rec["county"] -and $cand.county) { $rec["county"] = $cand.county }
        if (-not $rec["photo_url"] -and $cand.photo_url) { $rec["photo_url"] = $cand.photo_url }
        if (-not $rec["sqft"] -and $cand.sqft) { $rec["sqft"] = $cand.sqft }
        if (-not $rec["year_built"] -and $cand.year_built) { $rec["year_built"] = $cand.year_built }
        if ([double]$cand.acres -gt [double]$rec["acres"]) { $rec["acres"] = [double]$cand.acres }
        if (-not $rec["description"] -and $cand.description) {
            $rec["description"] = $cand.description
            $rec["details_fetched"] = $true
        }
        if ($cand.tags -and @($cand.tags).Count -gt 0) {
            $tList = New-Object System.Collections.ArrayList
            foreach ($t0 in @($rec["tags"])) { if ($t0 -and -not $tList.Contains($t0)) { [void]$tList.Add($t0) } }
            foreach ($t1 in @($cand.tags)) { if ($t1 -and -not $tList.Contains($t1)) { [void]$tList.Add($t1) } }
            $rec["tags"] = @($tList)
        }
        $rec["last_seen"] = $nowIso
        $rec["missed_runs"] = 0
        $rec["status"] = "active"
        $dbMap[$key] = $rec
    }
}

# Fetch full listing descriptions for unenriched active listings (respecting per-run quota caps)
$realtyDetailCap = if ($MaxDetailFetches -gt 0) { $MaxDetailFetches } else { [int]$config.apis.realty_in_us.max_detail_fetches_per_run }
$zillowDetailCap = if ($MaxDetailFetches -gt 0) { $MaxDetailFetches } else { [int]$config.apis.zillow_openwebninja.max_detail_fetches_per_run }
$realtyDetailsDone = 0
$zillowDetailsDone = 0

if (-not $Demo -and -not $ReprocessOnly -and -not $SkipDetails) {
    # Prioritize 10+ acre listings and newest listings first for detail enrichment
    $toEnrich = $dbMap.Values | Where-Object {
        $_.status -eq "active" -and -not $_.details_fetched
    } | Sort-Object -Property @{ Expression = { [double]$_.acres }; Descending = $true }, @{ Expression = { $_.first_seen }; Descending = $true }

    foreach ($rec in $toEnrich) {
        $sIds = $rec.source_ids
        $rId = Get-Prop $sIds "realty_in_us"
        $zId = Get-Prop $sIds "zillow"
        $detail = $null

        if ($rId -and $realtyDetailsDone -lt $realtyDetailCap) {
            $detail = Get-RealtyInUsDetail -Config $config -ApiKey $apiKey -PropertyId ([string]$rId) -UsageTracker $usageTracker
            if ($null -ne $detail) { $realtyDetailsDone++ }
        } elseif ($zId -and $zillowDetailsDone -lt $zillowDetailCap) {
            $detail = Get-ZillowDetail -Config $config -ApiKey $apiKey -Zpid ([string]$zId) -UsageTracker $usageTracker
            if ($null -ne $detail) { $zillowDetailsDone++ }
        }

        if ($null -ne $detail) {
            if ($detail.description) { $rec.description = $detail.description }
            if ($detail.features_text) { $rec.features_text = "$($rec.features_text) $($detail.features_text)".Trim() }
            if ($detail.acres -and [double]$detail.acres -gt [double]$rec.acres) { $rec.acres = [double]$detail.acres }
            if (-not $rec.county -and $detail.county) { $rec.county = $detail.county }
            if (-not $rec.year_built -and $detail.year_built) { $rec.year_built = $detail.year_built }
            $rec.details_fetched = $true
        }
    }
}

# Mark listings not seen in this run (only if their source actually succeeded) & score all listings
$allRecords = New-Object System.Collections.ArrayList
foreach ($k in @($dbMap.Keys)) {
    $r = $dbMap[$k]
    if (-not ($r -is [System.Collections.IDictionary])) {
        $converted = [ordered]@{}
        foreach ($p in $r.PSObject.Properties) { $converted[$p.Name] = $p.Value }
        $r = $converted
        $dbMap[$k] = $r
    }
    if (-not $seenThisRun.ContainsKey($k)) {
        $r["is_new"] = $false
        $r["price_drop"] = 0
        $shouldCheckMiss = $false
        foreach ($s in @($r["sources"])) {
            if ($succeededSources.Contains($s)) { $shouldCheckMiss = $true }
        }
        if ($shouldCheckMiss -and $r["status"] -eq "active") {
            $m = [int](Get-Prop $r "missed_runs" 0) + 1
            $r["missed_runs"] = $m
            if ($m -ge 2) { $r["status"] = "off_market" }
        }
    }
    Evaluate-Bonuses -Record $r -Config $config
    [void]$allRecords.Add($r)
}

# Save database & API usage
$sortedAll = @($allRecords | Sort-Object -Property @{ Expression = { $_.status -ne "active" } }, @{ Expression = { [int]$_.score }; Descending = $true }, @{ Expression = { [double]$_.acres }; Descending = $true }, @{ Expression = { [double]$_.price }; Ascending = $true })
ConvertTo-Json -InputObject $sortedAll -Depth 10 | Set-Content -Path $dbFile -Encoding UTF8
if (-not $Demo) {
    Save-UsageTracker -Tracker $usageTracker -UsageFile $usageFile
}

# Active subsets
$active = @($sortedAll | Where-Object { $_.status -eq "active" })
$newListings = @($active | Where-Object { $_.is_new })
$priceDrops = @($active | Where-Object { [double]$_.price_drop -gt 0 })
$topMatches = @($active | Where-Object { [int]$_.score -gt 0 } | Select-Object -First 15)

# ---------------------------------------------------------------------------
# Generate Markdown Report
# ---------------------------------------------------------------------------
$modeTag = if ($Demo) { " [DEMO DATA]" } else { "" }
$md = New-Object System.Text.StringBuilder
[void]$md.AppendLine("# North Georgia Property Scout Report$modeTag")
[void]$md.AppendLine("")
[void]$md.AppendLine("**Run:** $runTimestamp | **Region:** North of Cumming, GA (lat >= $($config.region.lat_min))")
[void]$md.AppendLine("**Criteria:** $(Format-Currency $config.criteria.price_min) - $(Format-Currency $config.criteria.price_max) | $($config.criteria.min_acres)+ acres (ideal $($config.criteria.ideal_acres)+) | $($config.criteria.min_beds)+ beds | Bonuses: Fiber Internet, Internet, Barn/Workshop")
[void]$md.AppendLine("")
[void]$md.AppendLine("## Summary")
[void]$md.AppendLine("- **Active matches:** $($active.Count)")
[void]$md.AppendLine("- **Brand-new this run:** $($newListings.Count)")
[void]$md.AppendLine("- **Price drops:** $($priceDrops.Count)")
[void]$md.AppendLine("- **With 10+ acres:** $((@($active | Where-Object { $_.has_ideal_acres })).Count)")
[void]$md.AppendLine("- **Mentioning Fiber Internet:** $((@($active | Where-Object { $_.has_fiber })).Count)")
[void]$md.AppendLine("- **Mentioning Internet (incl. Fiber):** $((@($active | Where-Object { $_.has_internet })).Count)")
[void]$md.AppendLine("- **Mentioning Barn / Workshop:** $((@($active | Where-Object { $_.has_barn })).Count)")
[void]$md.AppendLine("")

function Append-ListingBlock {
    param([System.Text.StringBuilder]$Builder, $Item)
    $badges = if (@($Item.bonuses).Count -gt 0) { " [" + ($Item.bonuses -join " | ") + "]" } else { "" }
    $countyTxt = if ($Item.county) { " ($($Item.county) County)" } else { "" }
    [void]$Builder.AppendLine("### $($Item.street), $($Item.city), $($Item.state) $($Item.zip)$countyTxt$badges")
    $dropTxt = if ([double]$Item.price_drop -gt 0) { " *(DOWN $(Format-Currency $Item.price_drop))*"} else { "" }
    $sqftTxt = if ($Item.sqft) { " | $($Item.sqft) sqft" } else { "" }
    [void]$Builder.AppendLine("- **Price:** $(Format-Currency $Item.price)$dropTxt | **Land:** $($Item.acres) acres | **Beds/Baths:** $($Item.beds) bd / $($Item.baths) ba$sqftTxt | **Score:** $($Item.score)/100")

    $links = New-Object System.Collections.ArrayList
    $uMap = $Item.urls
    $rUrl = Get-Prop $uMap "realty_in_us"
    $zUrl = Get-Prop $uMap "zillow"
    if ($rUrl) { [void]$links.Add("[Realtor.com]($rUrl)") }
    if ($zUrl) { [void]$links.Add("[Zillow]($zUrl)") }
    if ($Item.lat -and $Item.lon) {
        [void]$links.Add("[Google Maps](https://www.google.com/maps/search/?api=1&query=$($Item.lat),$($Item.lon))")
    }
    if ($links.Count -gt 0) {
        [void]$Builder.AppendLine("- **Links:** $($links -join ' | ')")
    }
    $fiberSnip = Get-Prop $Item.bonus_snippets "fiber"
    $internetSnip = Get-Prop $Item.bonus_snippets "internet"
    $barnSnip = Get-Prop $Item.bonus_snippets "barn"
    if ($fiberSnip) { [void]$Builder.AppendLine("- **Fiber match:** `"$fiberSnip`"") }
    if ($internetSnip) { [void]$Builder.AppendLine("- **Internet match:** `"$internetSnip`"") }
    if ($barnSnip) { [void]$Builder.AppendLine("- **Barn/Workshop match:** `"$barnSnip`"") }
    [void]$Builder.AppendLine("")
}

if ($newListings.Count -gt 0) {
    [void]$md.AppendLine("## New Listings This Run ($($newListings.Count))")
    [void]$md.AppendLine("")
    foreach ($item in $newListings) { Append-ListingBlock -Builder $md -Item $item }
}

if ($priceDrops.Count -gt 0) {
    [void]$md.AppendLine("## Price Drops ($($priceDrops.Count))")
    [void]$md.AppendLine("")
    foreach ($item in $priceDrops) { Append-ListingBlock -Builder $md -Item $item }
}

[void]$md.AppendLine("## Top Scored Active Matches")
[void]$md.AppendLine("")
if ($topMatches.Count -eq 0) {
    [void]$md.AppendLine("_No active matches with bonus highlights yet. Check the interactive dashboard for all $($active.Count) active listings._")
    [void]$md.AppendLine("")
} else {
    foreach ($item in $topMatches) { Append-ListingBlock -Builder $md -Item $item }
}

[void]$md.AppendLine("## Provider & Monthly Quota Status ($($usageTracker.month))")
foreach ($pName in $providerStatus.Keys) {
    $st = $providerStatus[$pName]
    [void]$md.AppendLine("- **$pName**: $($st.message)")
}
[void]$md.AppendLine("- **Monthly API Calls Used:** Realty in US: $($usageTracker.counts.realty_in_us)/$($config.apis.realty_in_us.monthly_limit) | Zillow: $($usageTracker.counts.zillow_openwebninja)/$($config.apis.zillow_openwebninja.monthly_limit)")

$latestMdPath = if ($Demo) { Join-Path $reportsDir "demo_report.md" } else { Join-Path $reportsDir "latest_report.md" }
$mdText = $md.ToString()
$mdText | Set-Content -Path $latestMdPath -Encoding UTF8
if (-not $Demo) {
    $mdText | Set-Content -Path (Join-Path $historyDir "$runSlug.md") -Encoding UTF8
}

# ---------------------------------------------------------------------------
# Generate Interactive HTML Dashboard
# ---------------------------------------------------------------------------
$dashboardScript = Join-Path $ScriptDir "build_dashboard.ps1"
$dashboardOut = if ($Demo) { Join-Path $reportsDir "demo_dashboard.html" } else { Join-Path $reportsDir "dashboard.html" }
if (Test-Path $dashboardScript) {
    & $dashboardScript -Listings $active -Config $config -UsageTracker $usageTracker -ProviderStatus $providerStatus -OutputPath $dashboardOut -IsDemo:$Demo
}

# ---------------------------------------------------------------------------
# Optional Phone Push Alert via ntfy.sh (when NTFY_TOPIC env var is set)
# ---------------------------------------------------------------------------
$ntfyTopic = [Environment]::GetEnvironmentVariable("NTFY_TOPIC")
$dashboardUrl = [Environment]::GetEnvironmentVariable("DASHBOARD_URL")
if (-not $Demo -and -not $ReprocessOnly -and -not [string]::IsNullOrWhiteSpace($ntfyTopic)) {
    if ($newListings.Count -gt 0 -or $priceDrops.Count -gt 0) {
        $titleParts = New-Object System.Collections.ArrayList
        if ($newListings.Count -gt 0) { [void]$titleParts.Add("$($newListings.Count) New") }
        if ($priceDrops.Count -gt 0) { [void]$titleParts.Add("$($priceDrops.Count) Price Drop(s)") }
        $ntfyTitle = "NGA Property Scout: $($titleParts -join ', ')"

        $lines = New-Object System.Collections.ArrayList
        foreach ($item in ($newListings | Select-Object -First 4)) {
            $b = if (@($item.bonuses).Count -gt 0) { " [$($item.bonuses -join ', ')]" } else { "" }
            [void]$lines.Add("NEW: $($item.street), $($item.city) - $(Format-Currency $item.price) | $($item.acres) ac$b")
        }
        foreach ($item in ($priceDrops | Select-Object -First 3)) {
            [void]$lines.Add("DROP (-$(Format-Currency $item.price_drop)): $($item.street), $($item.city) - $(Format-Currency $item.price) | $($item.acres) ac")
        }
        $ntfyHeaders = @{
            "Title"    = $ntfyTitle
            "Priority" = $(if ($newListings | Where-Object { $_.score -ge 65 }) { "high" } else { "default" })
            "Tags"     = "house,evergreen_tree"
        }
        if (-not [string]::IsNullOrWhiteSpace($dashboardUrl)) {
            $ntfyHeaders["Click"] = $dashboardUrl
        }
        try {
            $ntfyBody = ($lines -join "`n")
            Invoke-RestMethod -Method Post -Uri "https://ntfy.sh/$([Uri]::EscapeDataString($ntfyTopic.Trim()))" -Headers $ntfyHeaders -Body $ntfyBody -TimeoutSec 15 | Out-Null
            Write-Host "Sent phone push alert via ntfy.sh" -ForegroundColor Cyan
        } catch {
            Write-Warning "Failed to send ntfy push notification: $($_.Exception.Message)"
        }
    }
}

Write-Output $mdText
Write-Host ""
Write-Host "Saved Markdown report: $latestMdPath" -ForegroundColor Green
Write-Host "Saved Interactive Dashboard: $dashboardOut" -ForegroundColor Green
