<#
.SYNOPSIS
    Automated Melbourne VCE High School Data Collector & Analyser.
.DESCRIPTION
    Collects, normalizes, merges, and analyses official & public data for Melbourne VCE high schools:
      - VCAA Official Senior Secondary Completion & Achievement Information (SSCAI 2022-2025+)
      - DataVic School Locations 2026 (addresses, suburbs, LGA, lat/lon, sector)
      - DataVic Victorian Government School Zones 2027 (GeoJSON catchment boundaries)
      - ComparePrivateSchools 2026 Melbourne Tuition Fees (Year 7, Year 12, Boarding, Denomination)
      - Schools360 Melbourne Rankings & 2026 Early VCE/ATAR Releases (+ optional 5-pillar deep profiles)
      - GoodSchoolsGuide Sitemap & optional deep profile facts (Gender, Religion, IB, LOTE, Fees, Extension)
    Outputs:
      - data/schools.json
      - data/schools.csv (UTF-8 BOM Excel-ready)
      - data/zones_melbourne.geojson
      - data/schools_bundle.js (for zero-server file:// dashboard)
#>
[CmdletBinding()]
param(
    [switch]$IncludeRegional,
    [int]$DeepEnrichTop = 80,
    [switch]$SkipZones,
    [switch]$ForceRefresh,
    [double]$HomeLat = -37.8136,
    [double]$HomeLon = 144.9631,
    [string]$HomeName = "Melbourne CBD"
)

$ErrorActionPreference = "Continue"
$ProgressPreference = "SilentlyContinue"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Web

$RootDir  = Split-Path -Parent $MyInvocation.MyCommand.Path
$DataDir  = Join-Path $RootDir "data"
$CacheDir = Join-Path $DataDir "cache"
$PageCacheDir = Join-Path $CacheDir "pages"
New-Item -ItemType Directory -Force -Path $DataDir, $CacheDir, $PageCacheDir | Out-Null

$Headers = @{
    "User-Agent" = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    "Accept-Language" = "en-AU,en;q=0.9"
}

function Write-Step([string]$msg) {
    Write-Host ("[$(Get-Date -Format 'HH:mm:ss')] " + $msg) -ForegroundColor Cyan
}
function Write-Warn([string]$msg) {
    Write-Host ("[WARN] " + $msg) -ForegroundColor Yellow
}

function Get-CachedFile {
    param([string]$Url, [string]$OutPath, [int]$MaxAgeHours = 24)
    if (-not $ForceRefresh -and (Test-Path $OutPath)) {
        $age = (Get-Date) - (Get-Item $OutPath).LastWriteTime
        if ($age.TotalHours -lt $MaxAgeHours -and (Get-Item $OutPath).Length -gt 200) {
            return $true
        }
    }
    try {
        Invoke-WebRequest -Uri $Url -Headers $Headers -OutFile $OutPath -TimeoutSec 45 -UseBasicParsing
        return (Test-Path $OutPath) -and ((Get-Item $OutPath).Length -gt 100)
    } catch {
        Write-Warn "Failed to download $Url : $($_.Exception.Message)"
        return $false
    }
}

function Get-CachedText {
    param([string]$Url, [string]$CacheKey, [int]$MaxAgeHours = 24)
    $path = Join-Path $PageCacheDir ($CacheKey + ".html")
    if (Get-CachedFile -Url $Url -OutPath $path -MaxAgeHours $MaxAgeHours) {
        return [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
    }
    return $null
}

function Decode-Html([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return "" }
    $d = [System.Net.WebUtility]::HtmlDecode($s)
    return ($d -replace '\s+', ' ').Trim()
}

function Resolve-HttpUrl([string]$baseUrl, [string]$href) {
    if ([string]::IsNullOrWhiteSpace($href)) { return $null }
    $decodedHref = (Decode-Html $href).Trim()
    if ($decodedHref.StartsWith("//")) { $decodedHref = "https:$decodedHref" }
    try {
        $resolved = [Uri]::new([Uri]$baseUrl, $decodedHref)
        if ($resolved.Scheme -in @("http", "https")) { return $resolved.AbsoluteUri }
    } catch {
        return $null
    }
    return $null
}

function Find-SchoolWebsiteUrl([string]$html, [string]$pageUrl) {
    if ([string]::IsNullOrWhiteSpace($html)) { return $null }
    foreach ($anchor in [regex]::Matches($html, '(?is)<a\b(?<attrs>[^>]*)>(?<body>.*?)</a>')) {
        $label = Decode-Html ($anchor.Groups["body"].Value -replace '<[^>]+>', ' ')
        if ($label -notmatch '(?i)visit\s+(?:the\s+)?school''?s?\s+website|official\s+school\s+website') { continue }
        $hrefMatch = [regex]::Match($anchor.Groups["attrs"].Value, '(?is)\bhref\s*=\s*["'']([^"'']+)["'']')
        if (-not $hrefMatch.Success) { continue }
        $url = Resolve-HttpUrl $pageUrl $hrefMatch.Groups[1].Value
        if ($url) { return $url }
    }
    return $null
}

function Normalize-Name([string]$name) {
    if ([string]::IsNullOrWhiteSpace($name)) { return "" }
    $n = Decode-Html $name
    $n = $n.ToLowerInvariant()
    $n = $n -replace '&', ' and '
    $n = $n -replace 'mac\s*\.?\s*robertson', 'macrobertson'
    $n = $n -replace '\bf\.?c\.?j\.?\b', 'fcj'
    $n = $n -replace '\bs\.?c\.?j\.?\b', 'scj'
    $n = $n -replace "['\u2018\u2019`.,()/\-]", ' '
    $n = $n -replace '\bschl\b', 'school'
    $n = $n -replace '\bcoll\b', 'college'
    $n = $n -replace '\bsec\b', 'secondary'
    $n = $n -replace '\bsc\b', 'secondary college'
    $n = $n -replace '\bhs\b', 'high school'
    $n = $n -replace '\bgs\b', 'grammar school'
    $n = $n -replace '\bsaint\b', 'st'
    $n = $n -replace '\bmt\b', 'mount'
    $n = $n -replace '\b(ltd|inc|pty)\b', ''
    $n = $n -replace '^the\s+', ''
    $n = $n -replace '\s+', ' '
    return $n.Trim()
}

function Get-CoreName([string]$name) {
    $n = Normalize-Name $name
    $n = $n -replace '\b(anglican|baptist|uniting)\s+(girls|boys|grammar)\b', '$2'
    $n = $n -replace '\s+(school|college|campus)$', ''
    $n = $n -replace '\s+', ' '
    return $n.Trim()
}

function Get-HaversineKm([double]$lat1, [double]$lon1, [double]$lat2, [double]$lon2) {
    $R = 6371.0
    $dLat = ($lat2 - $lat1) * [Math]::PI / 180.0
    $dLon = ($lon2 - $lon1) * [Math]::PI / 180.0
    $a = [Math]::Sin($dLat / 2) * [Math]::Sin($dLat / 2) +
         [Math]::Cos($lat1 * [Math]::PI / 180.0) * [Math]::Cos($lat2 * [Math]::PI / 180.0) *
         [Math]::Sin($dLon / 2) * [Math]::Sin($dLon / 2)
    $c = 2 * [Math]::Atan2([Math]::Sqrt($a), [Math]::Sqrt(1 - $a))
    return [Math]::Round($R * $c, 2)
}

function Parse-Num($val) {
    if ($null -eq $val) { return $null }
    $s = ($val.ToString() -replace '[,$%\s]', '').Trim()
    if ($s -in @('', '-', '*', 'I/D', 'N/A', 'na', 'NA')) { return $null }
    $out = 0.0
    if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$out)) {
        return $out
    }
    return $null
}

function Normalize-SuburbPriceKey([string]$name) {
    if ([string]::IsNullOrWhiteSpace($name)) { return "" }
    $locality = [regex]::Replace($name, '\s*\([^)]*\)\s*$', '')
    return Normalize-Name $locality
}

function Test-ExcelWorkbookFile([string]$Path) {
    if (-not (Test-Path $Path) -or (Get-Item $Path).Length -lt 8) { return $false }
    $stream = [System.IO.File]::OpenRead($Path)
    try {
        $signature = New-Object byte[] 8
        if ($stream.Read($signature, 0, $signature.Length) -ne $signature.Length) { return $false }
        return (($signature -join ',') -eq '208,207,17,224,161,177,26,225')
    } finally {
        $stream.Dispose()
    }
}

function Restore-PreviousSuburbHousePriceData($Report) {
    $previousPath = Join-Path $DataDir "schools.json"
    if (-not (Test-Path $previousPath)) { return $false }
    try {
        $previous = Get-Content -Path $previousPath -Raw | ConvertFrom-Json
    } catch {
        Write-Warn "Could not read the previous housing-price snapshot: $($_.Exception.Message)"
        return $false
    }

    $previousMeta = $previous.meta.housePriceData
    if ($null -eq $previousMeta -or $null -eq $previousMeta.benchmarkMedian) { return $false }
    foreach ($school in $previous.schools) {
        $key = Normalize-SuburbPriceKey $school.suburb
        if ($key -and $null -ne $school.suburbHousePriceMedian) {
            $Report.Prices[$key] = @{
                Median = [double]$school.suburbHousePriceMedian
                Sales = $school.suburbHousePriceSales
                ProxySuburb = $school.suburbHousePriceProxySuburb
                ProxyDistanceKm = $school.suburbHousePriceProxyDistanceKm
            }
        }
    }
    if ($Report.Prices.Count -eq 0) { return $false }

    $Report.Period = $previousMeta.period
    $Report.PeriodEnd = $previousMeta.periodEnd
    $Report.ReportName = $previousMeta.period
    $Report.SourceUrl = $previousMeta.sourceUrl
    $Report.BenchmarkMedian = [double]$previousMeta.benchmarkMedian
    $Report.BenchmarkSuburbCount = [int]$previousMeta.benchmarkSuburbCount
    Write-Warn "Using the previous generated house-price snapshot ($($Report.Period)); the latest report could not be collected."
    return $true
}

function Get-SuburbHousePriceData {
    param([object[]]$Schools)

    $report = @{
        Prices = @{}
        Period = $null
        PeriodEnd = $null
        SourceUrl = $null
        ReportName = $null
        BenchmarkMedian = $null
        BenchmarkSuburbCount = 0
    }

    $readerAssembly = Join-Path $RootDir "tools\ExcelDataReader.dll"
    if (-not (Test-Path $readerAssembly)) {
        Write-Warn "Missing tools\ExcelDataReader.dll; zoned Government value indexes will be unavailable."
        return $report
    }
    try {
        Add-Type -Path $readerAssembly -ErrorAction Stop
    } catch {
        Write-Warn "Could not load the bundled Excel reader: $($_.Exception.Message)"
        return $report
    }

    $resource = $null
    try {
        $catalog = Invoke-RestMethod -Uri "https://discover.data.vic.gov.au/api/3/action/package_show?id=victorian-property-sales-report-median-house-by-suburb" -Headers $Headers -TimeoutSec 30
        if ($catalog.success) {
            $resource = @($catalog.result.resources |
                Where-Object { $_.period_end -and $_.url -match '\.xls(?:$|\?)' } |
                Sort-Object { [datetime]$_.period_end } -Descending |
                Select-Object -First 1)[0]
        }
    } catch {
        Write-Warn "Could not get the latest Victorian suburb house-price report metadata: $($_.Exception.Message)"
    }
    if (-not $resource) {
        if (Restore-PreviousSuburbHousePriceData -Report $report) { return $report }
        Write-Warn "No quarterly Victorian suburb house-price report was available; zoned Government value indexes will be unavailable."
        return $report
    }

    $report.Period = $resource.name
    $report.PeriodEnd = [string]$resource.period_end
    $report.ReportName = $resource.name
    $report.SourceUrl = $resource.url
    $periodKey = ([string]$resource.period_end -replace '[^0-9]', '')
    $reportPath = Join-Path $CacheDir "median_house_prices_$periodKey.xls"
    $downloaded = $false
    if (-not $ForceRefresh -and (Test-ExcelWorkbookFile $reportPath)) {
        $cacheAge = (Get-Date) - (Get-Item $reportPath).LastWriteTime
        $downloaded = $cacheAge.TotalHours -lt 720
    }
    if (-not $downloaded) {
        $downloadStagePath = "$reportPath.download"
        if (Test-Path $downloadStagePath) { Remove-Item -LiteralPath $downloadStagePath -Force }
        $downloaded = Get-CachedFile -Url $resource.url -OutPath $downloadStagePath -MaxAgeHours 720
        try {
            if (-not $downloaded) {
                if (Test-Path $downloadStagePath) { Remove-Item -LiteralPath $downloadStagePath -Force }
                $encodedUrl = [System.Uri]::EscapeDataString($resource.url)
                    $cdxUrl = "https://web.archive.org/cdx/search/cdx?url=$encodedUrl&output=json&filter=statuscode%3A200&filter=mimetype%3Aapplication%2Fvnd.ms-excel&collapse=digest"
                $cdxResponse = Invoke-WebRequest -Uri $cdxUrl -Headers $Headers -TimeoutSec 30 -UseBasicParsing
                    Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
                    $cdxSerializer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
                    $cdxRows = $cdxSerializer.DeserializeObject($cdxResponse.Content)
                $capture = @($cdxRows |
                        Where-Object { $_ -is [System.Array] -and $_.Count -ge 3 -and [string]$_[1] -match '^\d{14}$' } |
                        Sort-Object { [string]$_[1] } -Descending |
                    Select-Object -First 1)[0]
                if ($capture) {
                    $archiveUrl = "https://web.archive.org/web/$($capture[1])id_/$($capture[2])"
                    $downloaded = Get-CachedFile -Url $archiveUrl -OutPath $downloadStagePath -MaxAgeHours 720
                }
            }
        } catch {
            Write-Warn "Could not retrieve an archived copy of the suburb house-price report: $($_.Exception.Message)"
        }
        if ($downloaded) {
            if (Test-ExcelWorkbookFile $downloadStagePath) {
                Move-Item -LiteralPath $downloadStagePath -Destination $reportPath -Force
            } else {
                Write-Warn "The downloaded suburb house-price report was not a valid Excel workbook."
                if (Test-Path $downloadStagePath) { Remove-Item -LiteralPath $downloadStagePath -Force }
                $downloaded = $false
            }
        } elseif (Test-Path $downloadStagePath) {
            Remove-Item -LiteralPath $downloadStagePath -Force
        }
    }
    if (-not $downloaded) {
        if (Restore-PreviousSuburbHousePriceData -Report $report) { return $report }
        Write-Warn "Could not download the Victorian suburb house-price report; zoned Government value indexes will be unavailable."
        return $report
    }

    $stream = $null
    $reader = $null
    try {
        $stream = [System.IO.File]::OpenRead($reportPath)
        $reader = [ExcelDataReader.ExcelReaderFactory]::CreateReader($stream)
        if ($reader.FieldCount -lt 12) {
            throw "Expected suburb, quarterly median, and sales columns; found $($reader.FieldCount) columns."
        }

        $periodEnd = [datetime]$resource.period_end
        $quarterLabels = @("Jan-Mar", "Apr-Jun", "Jul-Sep", "Oct-Dec")
        $quarterLabel = $quarterLabels[[int][Math]::Floor(($periodEnd.Month - 1) / 3)]
        $headerRows = New-Object 'System.Collections.Generic.List[object]'
        $medianColumn = $null
        $salesColumn = $null
        $rowNumber = 0
        while ($reader.Read()) {
            if ($rowNumber -lt 6) {
                $header = New-Object object[] $reader.FieldCount
                for ($column = 0; $column -lt $reader.FieldCount; $column++) {
                    $header[$column] = [string]$reader.GetValue($column)
                }
                $headerRows.Add($header)
                if ($rowNumber -eq 5) {
                    for ($column = 1; $column -lt $reader.FieldCount; $column++) {
                        if ($headerRows[0][$column].Trim() -eq $quarterLabel -and
                            $headerRows[1][$column].Trim() -eq $periodEnd.Year.ToString()) {
                            $medianColumn = $column
                            break
                        }
                    }
                    if ($null -eq $medianColumn) {
                        throw "Could not locate the $quarterLabel $($periodEnd.Year) median column."
                    }
                    $salesColumn = $medianColumn + 2
                    if ($salesColumn -ge $reader.FieldCount) {
                        throw "Could not locate the sales-count column for $quarterLabel $($periodEnd.Year)."
                    }
                }
            } elseif ($rowNumber -ge 7) {
                $locality = [string]$reader.GetValue(0)
                $key = Normalize-SuburbPriceKey $locality
                if (-not $key) { $rowNumber++; continue }
                $median = Parse-Num ($reader.GetValue($medianColumn))
                if ($null -ne $median -and $median -gt 0) {
                    $sales = Parse-Num ($reader.GetValue($salesColumn))
                    $report.Prices[$key] = @{
                        Median = [Math]::Round($median, 0)
                        Sales = $sales
                    }
                }
            }
            $rowNumber++
        }
    } catch {
        Write-Warn "Could not parse the Victorian suburb house-price report: $($_.Exception.Message)"
        $report.Prices = @{}
    } finally {
        if ($reader) { $reader.Dispose() }
        if ($stream) { $stream.Dispose() }
    }

    $schoolSuburbPrices = @{}
    foreach ($school in $Schools) {
        if ($school.region -match '(?i)\bregional\b') { continue }
        $key = Normalize-SuburbPriceKey $school.suburb
        if ($key -and $report.Prices.ContainsKey($key) -and -not $schoolSuburbPrices.ContainsKey($key)) {
            $schoolSuburbPrices[$key] = $report.Prices[$key].Median
        }
    }
    $benchmarkPrices = @($schoolSuburbPrices.Values | Sort-Object)
    if ($benchmarkPrices.Count -gt 0) {
        $middle = [int][Math]::Floor($benchmarkPrices.Count / 2)
        if ($benchmarkPrices.Count % 2) {
            $report.BenchmarkMedian = $benchmarkPrices[$middle]
        } else {
            $report.BenchmarkMedian = ($benchmarkPrices[$middle - 1] + $benchmarkPrices[$middle]) / 2
        }
        $report.BenchmarkSuburbCount = $benchmarkPrices.Count
    } else {
        if (Restore-PreviousSuburbHousePriceData -Report $report) { return $report }
        Write-Warn "No Melbourne school suburbs matched the house-price report; zoned Government value indexes will be unavailable."
        $report.Prices = @{}
    }
    return $report
}

function Find-NearestSuburbHousePriceProxy {
    param(
        [object]$School,
        [object[]]$Schools,
        [hashtable]$Prices,
        [double]$MaxDistanceKm = 5
    )

    $schoolKey = Normalize-SuburbPriceKey ([string]$School.suburb)
    $schoolCoreName = Get-CoreName ([string]$School.name)
    if (-not $schoolKey -or $null -eq $School.lat -or $null -eq $School.lon) { return $null }

    $schoolIsRegional = ([string]$School.region) -match '(?i)\bregional\b'
    $nearest = $null
    foreach ($candidate in $Schools) {
        $candidateKey = Normalize-SuburbPriceKey ([string]$candidate.suburb)
        if (-not $candidateKey -or $candidateKey -eq $schoolKey -or
            -not $Prices.ContainsKey($candidateKey) -or
            $null -eq $candidate.lat -or $null -eq $candidate.lon) {
            continue
        }
        if ((Get-CoreName ([string]$candidate.name)) -eq $schoolCoreName) { continue }
        $candidateIsRegional = ([string]$candidate.region) -match '(?i)\bregional\b'
        if ($candidateIsRegional -ne $schoolIsRegional) { continue }

        $distanceKm = Get-HaversineKm ([double]$School.lat) ([double]$School.lon) ([double]$candidate.lat) ([double]$candidate.lon)
        if ($distanceKm -lt 0.25 -or $distanceKm -gt $MaxDistanceKm) { continue }
        if ($null -eq $nearest -or $distanceKm -lt $nearest.DistanceKm -or
            ($distanceKm -eq $nearest.DistanceKm -and [string]$candidate.suburb -lt $nearest.Suburb)) {
            $nearest = [pscustomobject]@{
                Suburb = [string]$candidate.suburb
                DistanceKm = $distanceKm
                Record = $Prices[$candidateKey]
            }
        }
    }
    return $nearest
}

function Parse-XlsxRows {
    param([string]$XlsxPath, [int]$SheetIndex = 1)
    $zip = [System.IO.Compression.ZipFile]::OpenRead($XlsxPath)
    $strings = @()
    $ssEntry = $zip.GetEntry("xl/sharedStrings.xml")
    if ($ssEntry) {
        $sr = New-Object System.IO.StreamReader($ssEntry.Open())
        [xml]$ssXml = $sr.ReadToEnd()
        $sr.Close()
        foreach ($si in $ssXml.sst.si) {
            $strings += $si.InnerText
        }
    }
    $shEntry = $zip.GetEntry("xl/worksheets/sheet$SheetIndex.xml")
    if (-not $shEntry) {
        $zip.Dispose()
        return @()
    }
    $sr2 = New-Object System.IO.StreamReader($shEntry.Open())
    [xml]$shXml = $sr2.ReadToEnd()
    $sr2.Close()
    $zip.Dispose()

    $rowsOut = New-Object System.Collections.Generic.List[hashtable]
    foreach ($r in $shXml.worksheet.sheetData.row) {
        $rowMap = @{ "_RowNum" = [int]$r.r }
        foreach ($c in $r.c) {
            $colRef = ($c.r -replace '[0-9]+$', '')
            $val = $null
            if ($c.t -eq "s" -and $null -ne $c.v) {
                $idx = [int]$c.v
                if ($idx -ge 0 -and $idx -lt $strings.Count) { $val = $strings[$idx] }
            } elseif ($c.t -eq "inlineStr") {
                $val = $c.is.InnerText
            } elseif ($null -ne $c.v) {
                $val = $c.v
            }
            if ($null -ne $val) { $rowMap[$colRef] = $val.ToString().Trim() }
        }
        if ($rowMap.Count -gt 1) { $rowsOut.Add($rowMap) }
    }
    return $rowsOut
}

function Parse-VcaaWorkbook {
    param([string]$XlsxPath, [int]$Year)
    $rows = Parse-XlsxRows -XlsxPath $XlsxPath -SheetIndex 1
    $headerRow = $null
    foreach ($r in $rows) {
        if ($r["A"] -eq "School" -and ($r.Values -contains "Locality")) {
            $headerRow = $r
            break
        }
    }
    if (-not $headerRow) {
        Write-Warn "Could not find header row in VCAA $Year ($XlsxPath)"
        return @()
    }
    # Map column letters dynamically from header text
    $colMap = @{}
    foreach ($k in $headerRow.Keys) {
        if ($k -eq "_RowNum") { continue }
        $h = $headerRow[$k]
        if ($h -eq "School") { $colMap["School"] = $k }
        elseif ($h -eq "Small School") { $colMap["SmallSchool"] = $k }
        elseif ($h -eq "Locality") { $colMap["Locality"] = $k }
        elseif ($h -match "^Number of students enrolled in at least one VCE") { $colMap["CohortSize"] = $k }
        elseif ($h -match "^Number of students enrolled in a (?:Vocational Education|VET) certificate") { $colMap["VetStudents"] = $k }
        elseif ($h -match "School-based Apprenticeship") { $colMap["SbatStudents"] = $k }
        elseif ($h -match "^Number of VCE.*studies") { $colMap["StudiesCount"] = $k }
        elseif ($h -match "^Number of (?:Vocational Education|VET).*certificates") { $colMap["VetCertCount"] = $k }
        elseif ($h -match "^Number of Higher Education studies") { $colMap["HesCount"] = $k }
        elseif ($h -match "^Enrolment\(s\) in VCE Vocational Major") { $colMap["OffersVM"] = $k }
        elseif ($h -match "^Enrolment\(s\) in the Victorian Pathways Certificate") { $colMap["OffersVPC"] = $k }
        elseif ($h -match "Availability of International Baccalaureate|^Enrolment\(s\) in the\s+International\s+Baccalaureate") { $colMap["OffersIB"] = $k }
        elseif ($h -match "applying for tertiary places") { $colMap["VtacPct"] = $k }
        elseif ($h -match "satisfactory VCE completions") { $colMap["CompletionPct"] = $k }
        elseif ($h -match "awarded the VCE \(Baccalaureate\)") { $colMap["VceBaccCount"] = $k }
        elseif ($h -match "Median VCE study score") { $colMap["MedianScore"] = $k }
        elseif ($h -match "Percentage of study scores of 40") { $colMap["Pct40Plus"] = $k }
    }

    $headerNum = $headerRow["_RowNum"]
    $records = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rows) {
        if ($r["_RowNum"] -le $headerNum) { continue }
        $sch = $r[$colMap["School"]]
        if ([string]::IsNullOrWhiteSpace($sch)) { continue }
        if ($sch -match '^(Source|Note|\*)') { continue }
        $loc = if ($colMap["Locality"]) { $r[$colMap["Locality"]] } else { "" }
        $med = if ($colMap["MedianScore"]) { Parse-Num $r[$colMap["MedianScore"]] } else { $null }
        $p40 = if ($colMap["Pct40Plus"]) { Parse-Num $r[$colMap["Pct40Plus"]] } else { $null }
        $coh = if ($colMap["CohortSize"]) { Parse-Num $r[$colMap["CohortSize"]] } else { $null }
        if ($null -eq $med -and $null -eq $coh) { continue }

        $records.Add([pscustomobject]@{
            Year          = $Year
            School        = Decode-Html $sch
            Locality      = (Decode-Html $loc).ToUpperInvariant()
            SmallSchool   = if ($colMap["SmallSchool"]) { $r[$colMap["SmallSchool"]] -eq "*" } else { $false }
            StudiesCount  = if ($colMap["StudiesCount"]) { Parse-Num $r[$colMap["StudiesCount"]] } else { $null }
            VetCertCount  = if ($colMap["VetCertCount"]) { Parse-Num $r[$colMap["VetCertCount"]] } else { $null }
            HesCount      = if ($colMap["HesCount"]) { Parse-Num $r[$colMap["HesCount"]] } else { $null }
            OffersVM      = if ($colMap["OffersVM"]) { $r[$colMap["OffersVM"]] -eq "Y" } else { $false }
            OffersVPC     = if ($colMap["OffersVPC"]) { $r[$colMap["OffersVPC"]] -eq "Y" } else { $false }
            OffersIB      = if ($colMap["OffersIB"]) { $r[$colMap["OffersIB"]] -eq "Y" } else { $false }
            CohortSize    = $coh
            VetStudents   = if ($colMap["VetStudents"]) { Parse-Num $r[$colMap["VetStudents"]] } else { $null }
            VtacPct       = if ($colMap["VtacPct"]) { Parse-Num $r[$colMap["VtacPct"]] } else { $null }
            CompletionPct = if ($colMap["CompletionPct"]) { Parse-Num $r[$colMap["CompletionPct"]] } else { $null }
            VceBaccCount  = if ($colMap["VceBaccCount"]) { Parse-Num $r[$colMap["VceBaccCount"]] } else { $null }
            MedianScore   = $med
            Pct40Plus     = if ($null -ne $p40) { [Math]::Round($p40, 1) } else { $null }
        })
    }
    return $records
}

# ==============================================================================
# 1. DATAVIC OFFICIAL SCHOOL LOCATIONS 2026
# ==============================================================================
Write-Step "1/6 Fetching DataVic School Locations (2026)..."
$dvCsvUrl = $null
try {
    $pkg = Invoke-RestMethod -Uri "https://discover.data.vic.gov.au/api/3/action/package_show?id=school-locations-2026" -TimeoutSec 20
    $csvRes = $pkg.result.resources | Where-Object { $_.format -match "CSV" } | Select-Object -First 1
    if ($csvRes) { $dvCsvUrl = $csvRes.url }
} catch {
    Write-Warn "DataVic CKAN query failed, using fallback URL."
}
if (-not $dvCsvUrl) { $dvCsvUrl = "https://content.vic.gov.au/DE-School-Locations%20-2026" }

$dvPath = Join-Path $CacheDir "datavic_locations_2026.csv"
[void](Get-CachedFile -Url $dvCsvUrl -OutPath $dvPath -MaxAgeHours 72)
$dvRows = Import-Csv -Path $dvPath
Write-Step "   Loaded $($dvRows.Count) Victorian school campuses from DataVic."

# Index DataVic secondary / combined schools
$dvIndexByNorm = @{}
$dvIndexByCore = @{}
$dvIndexByTown = @{}
$dvMetroSecondary = New-Object System.Collections.Generic.List[object]

foreach ($row in $dvRows) {
    if ($row.School_Status -ne "O") { continue }
    $isSec = $row.School_Type -in @("Secondary", "Pri/Sec", "Language", "Special")
    if (-not $isSec) { continue }
    $norm = Normalize-Name $row.School_Name
    $core = Get-CoreName $row.School_Name
    $town = if ($row.Address_Town) { $row.Address_Town.ToUpperInvariant().Trim() } else { "" }
    if (-not $dvIndexByNorm.ContainsKey($norm)) { $dvIndexByNorm[$norm] = @() }
    $dvIndexByNorm[$norm] += $row
    if ($core -and -not $dvIndexByCore.ContainsKey($core)) { $dvIndexByCore[$core] = @() }
    if ($core) { $dvIndexByCore[$core] += $row }
    if ($town) {
        if (-not $dvIndexByTown.ContainsKey($town)) { $dvIndexByTown[$town] = @() }
        $dvIndexByTown[$town] += $row
    }
    if ($row.LGA_TYPE -eq "Metro" -and $row.School_Type -in @("Secondary", "Pri/Sec")) {
        $dvMetroSecondary.Add($row)
    }
}

# ==============================================================================
# 2. VCAA OFFICIAL SSCAI MULTI-YEAR DATASETS (2022 - 2025 + auto-discover)
# ==============================================================================
Write-Step "2/6 Discovering & downloading VCAA SSCAI spreadsheets..."
$vcaaPageUrl = "https://www.vcaa.vic.edu.au/administration/school-administration/performance-senior-secondary/senior-secondary-completion-and-achievement-information"
$vcaaHtml = Get-CachedText -Url $vcaaPageUrl -CacheKey "vcaa_sscai_index" -MaxAgeHours 12

$vcaaUrls = @{}
if ($vcaaHtml) {
    $matches = [regex]::Matches($vcaaHtml, '(?:https?://[^"''\s<>]+)?/sites/[^"''\s<>]+\.xlsx')
    foreach ($m in $matches) {
        $u = $m.Value
        if ($u.StartsWith("/")) { $u = "https://www.vcaa.vic.edu.au" + $u }
        if ($u -match '(20[2-3][0-9])') {
            $yr = [int]$Matches[1]
            if ($yr -ge 2022 -and -not $vcaaUrls.ContainsKey($yr)) {
                $vcaaUrls[$yr] = $u
            }
        }
    }
}
# Fallback known URLs if scraping missed any
$knownVcaa = @{
    2025 = "https://vcaatestenvprod.prod.acquia-sites.com/sites/default/files/2025-12/2025-SeniorSecondaryCompletionandAchievementInformation.xlsx"
    2024 = "https://www.vcaa.vic.edu.au/sites/default/files/Documents/statistics/2024/2024SeniorSecondaryCompletionAndAchievementInformation.xlsx"
    2023 = "https://www.vcaa.vic.edu.au/sites/default/files/Documents/statistics/2023/2023SeniorSecondaryCompletionAndAchievementInformation.xlsx"
    2022 = "https://www.vcaa.vic.edu.au/sites/default/files/Documents/statistics/2022/2022SeniorSecondaryCompletionAndAchievementInformation.xlsx"
}
foreach ($yr in $knownVcaa.Keys) {
    if (-not $vcaaUrls.ContainsKey($yr)) { $vcaaUrls[$yr] = $knownVcaa[$yr] }
}

$vcaaBySchoolKey = @{}
$vcaaYearsAvailable = @()
foreach ($yr in ($vcaaUrls.Keys | Sort-Object -Descending)) {
    $u = $vcaaUrls[$yr]
    $xPath = Join-Path $CacheDir "vcaa_sscai_$yr.xlsx"
    if (Get-CachedFile -Url $u -OutPath $xPath -MaxAgeHours 72) {
        $recs = Parse-VcaaWorkbook -XlsxPath $xPath -Year $yr
        if ($recs.Count -gt 0) {
            $vcaaYearsAvailable += $yr
            Write-Step "   VCAA $yr : parsed $($recs.Count) school rows."
            foreach ($rec in $recs) {
                $key = (Normalize-Name $rec.School) + "|" + $rec.Locality
                if (-not $vcaaBySchoolKey.ContainsKey($key)) {
                    $vcaaBySchoolKey[$key] = @{
                        School = $rec.School
                        Locality = $rec.Locality
                        Years = @{}
                    }
                }
                $vcaaBySchoolKey[$key].Years["$yr"] = $rec
            }
        }
    }
}
$latestVcaaYear = ($vcaaYearsAvailable | Measure-Object -Maximum).Maximum

# ==============================================================================
# 3. DATAVIC 2027 GOVERNMENT SECONDARY SCHOOL ZONES
# ==============================================================================
$zonedSchoolNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$zonesGeoJsonPath = Join-Path $DataDir "zones_melbourne.geojson"
if (-not $SkipZones) {
    Write-Step "3/6 Downloading DataVic 2027 Government Secondary School Zones..."
    $zonesZipUrl = $null
    try {
        $zpkg = Invoke-RestMethod -Uri "https://discover.data.vic.gov.au/api/3/action/package_show?id=victorian-government-school-zones-2027" -TimeoutSec 20
        $zres = $zpkg.result.resources | Select-Object -First 1
        if ($zres) { $zonesZipUrl = $zres.url }
    } catch {}
    if (-not $zonesZipUrl) {
        $zonesZipUrl = "https://content.vic.gov.au/sites/default/files/2026-10/dv419_DataVic_School_Zones_2027_MAR26_0.zip"
    }
    $zZipPath = Join-Path $CacheDir "zones_2027.zip"
    if (Get-CachedFile -Url $zonesZipUrl -OutPath $zZipPath -MaxAgeHours 168) {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($zZipPath)
        $geoEntry = $zip.GetEntry("Secondary_Integrated_Year7_2027.geojson")
        if ($geoEntry) {
            $sr = New-Object System.IO.StreamReader($geoEntry.Open())
            $rawGeo = $sr.ReadToEnd()
            $sr.Close()
            $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
            $ser.MaxJsonLength = 67108864
            $geoObj = $ser.DeserializeObject($rawGeo)
            # Build lookup of Metro school numbers / names from DataVic
            $metroNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($m in $dvMetroSecondary) {
                [void]$metroNames.Add((Normalize-Name $m.School_Name))
            }
            $metroFeatures = New-Object System.Collections.Generic.List[object]
            foreach ($f in $geoObj["features"]) {
                $sn = $f["properties"]["School_Name"]
                if ($sn) { [void]$zonedSchoolNames.Add((Normalize-Name $sn)) }
                $keep = $false
                if ($sn -and $metroNames.Contains((Normalize-Name $sn))) {
                    $keep = $true
                } else {
                    try {
                        $coords = $f["geometry"]["coordinates"]
                        $pt = $coords[0][0]
                        if ($f["geometry"]["type"] -eq "MultiPolygon") { $pt = $coords[0][0][0] }
                        if ([double]$pt[0] -ge 144.3 -and [double]$pt[0] -le 145.9 -and [double]$pt[1] -ge -38.55 -and [double]$pt[1] -le -37.4) { $keep = $true }
                    } catch {}
                }
                if ($keep) { $metroFeatures.Add($f) }
            }
            $outGeo = @{
                type = "FeatureCollection"
                name = "Melbourne_Secondary_Zones_2027"
                features = $metroFeatures.ToArray()
            }
            $geoJsonStr = $ser.Serialize($outGeo)
            [System.IO.File]::WriteAllText($zonesGeoJsonPath, $geoJsonStr, [System.Text.Encoding]::UTF8)
            Write-Step "   Extracted $($metroFeatures.Count) Melbourne 2027 secondary catchment zones."
        }
        $zip.Dispose()
    }
} else {
    Write-Step "3/6 Skipping zones download (-SkipZones)."
}

# ==============================================================================
# 4. COMPAREPRIVATESCHOOLS 2026 MELBOURNE TUITION FEES
# ==============================================================================
Write-Step "4/6 Collecting 2026 Melbourne Private School Tuition Fees..."
$feeByNorm = @{}
$feeHtml = Get-CachedText -Url "https://www.compareprivateschools.com.au/private-school-fees/melbourne/" -CacheKey "cps_melb_fees" -MaxAgeHours 24
if ($feeHtml) {
    $trs = [regex]::Matches($feeHtml, '<tr[^>]*>.*?</tr>', 'Singleline')
    foreach ($tr in $trs) {
        $tds = [regex]::Matches($tr.Value, '<td[^>]*>(.*?)</td>', 'Singleline')
        if ($tds.Count -ge 3) {
            $cell0 = Decode-Html ($tds[0].Groups[1].Value -replace '<[^>]+>', ' | ')
            $parts = $cell0 -split '\|' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }
            if ($parts.Count -eq 0) { continue }
            $sName = $parts[0]
            $meta = if ($parts.Count -gt 1) { ($parts[1..($parts.Count-1)] -join " ") } else { "" }
            $y12 = Parse-Num ($tds[1].Groups[1].Value -replace '<[^>]+>', '')
            $y7  = Parse-Num ($tds[2].Groups[1].Value -replace '<[^>]+>', '')
            $boarding = $null
            if ($meta -match 'boarding\s*\$([\d,]+)') { $boarding = Parse-Num $Matches[1] }
            $denom = $null
            $suburb = $null
            $feeDate = $null
            if ($meta -match '^([^·]+)·\s*([^·]+)') {
                $suburb = $Matches[1].Trim()
                $denom = $Matches[2].Trim()
            }
            if ($meta -match 'fee checked\s*(\d{2}/\d{2}/\d{4})') { $feeDate = $Matches[1] }
            $linkMatch = [regex]::Match($tds[0].Value, 'href="([^"]+)"')
            $feeUrl = if ($linkMatch.Success) {
                $u = $linkMatch.Groups[1].Value
                if ($u.StartsWith("/")) { "https://www.compareprivateschools.com.au" + $u } else { $u }
            } else { $null }

            $nk = Normalize-Name $sName
            $feeByNorm[$nk] = [pscustomobject]@{
                Name = $sName
                Suburb = $suburb
                Denomination = $denom
                Year12Fee2026 = $y12
                Year7Fee2026 = $y7
                BoardingFee = $boarding
                DayOnly = ($meta -match 'day only')
                FeeCheckedDate = $feeDate
                SourceUrl = $feeUrl
            }
        }
    }
    Write-Step "   Parsed $($feeByNorm.Count) Melbourne private school 2026 fee schedules."
}

# ==============================================================================
# 5. SCHOOLS360 MELBOURNE RATINGS & 2026 EARLY VCE/ATAR RELEASES
# ==============================================================================
Write-Step "5/6 Collecting Schools360 holistic ratings & 2026 VCE/ATAR releases..."
$s360ByNorm = @{}
$s360RankHtml = Get-CachedText -Url "https://www.schools-360.com.au/best-schools-melbourne-victoria-2025-ranking" -CacheKey "s360_melb_rank" -MaxAgeHours 24
if ($s360RankHtml) {
    $trs = [regex]::Matches($s360RankHtml, '<tr[^>]*>.*?</tr>', 'Singleline')
    foreach ($tr in $trs) {
        $tds = [regex]::Matches($tr.Value, '<td[^>]*>(.*?)</td>', 'Singleline')
        if ($tds.Count -ge 6) {
            $rank = Parse-Num ($tds[0].Groups[1].Value -replace '<[^>]+>', '')
            $sName = Decode-Html ($tds[1].Groups[1].Value -replace '<[^>]+>', '')
            if (-not $sName -or $sName -eq "School") { continue }
            $hrefM = [regex]::Match($tds[1].Value, 'href="([^"]+)"')
            $profUrl = if ($hrefM.Success) { "https://www.schools-360.com.au" + $hrefM.Groups[1].Value } else { $null }
            $suburb = Decode-Html ($tds[2].Groups[1].Value -replace '<[^>]+>', '')
            $gender = Decode-Html ($tds[3].Groups[1].Value -replace '<[^>]+>', '')
            $affil  = Decode-Html ($tds[4].Groups[1].Value -replace '<[^>]+>', '')
            $score  = Parse-Num ($tds[5].Groups[1].Value -replace '<[^>]+>', '')
            $nk = Normalize-Name $sName
            $s360ByNorm[$nk] = @{
                Rank = $rank
                Name = $sName
                Suburb = $suburb
                Gender = $gender
                Affiliation = $affil
                S360Score = $score
                ProfileUrl = $profUrl
                Vce2026 = $null
            }
        }
    }
    Write-Step "   Parsed $($s360ByNorm.Count) Melbourne S360 ratings."
}

$s360Vce2026Html = Get-CachedText -Url "https://www.schools-360.com.au/vce-results-2026" -CacheKey "s360_vce_2026" -MaxAgeHours 6
$vce2026Count = 0
if ($s360Vce2026Html) {
    $trs = [regex]::Matches($s360Vce2026Html, '<tr[^>]*>.*?</tr>', 'Singleline')
    foreach ($tr in $trs) {
        $tds = [regex]::Matches($tr.Value, '<t[hd][^>]*>(.*?)</t[hd]>', 'Singleline')
        if ($tds.Count -ge 8) {
            $sName = Decode-Html ($tds[0].Groups[1].Value -replace '<[^>]+>', '')
            if (-not $sName -or $sName -eq "School") { continue }
            $medAtar = Parse-Num ($tds[1].Groups[1].Value -replace '<[^>]+>', '')
            $medSS   = Parse-Num ($tds[2].Groups[1].Value -replace '<[^>]+>', '')
            $atar90  = Parse-Num ($tds[3].Groups[1].Value -replace '<[^>]+>', '')
            $atar95  = Parse-Num ($tds[4].Groups[1].Value -replace '<[^>]+>', '')
            $atar99  = Parse-Num ($tds[5].Groups[1].Value -replace '<[^>]+>', '')
            $pct40   = Parse-Num ($tds[6].Groups[1].Value -replace '<[^>]+>', '')
            $src     = Decode-Html ($tds[7].Groups[1].Value -replace '<[^>]+>', '')
            $hrefM = [regex]::Match($tds[0].Value, 'href="([^"]+)"')
            $profUrl = if ($hrefM.Success) { "https://www.schools-360.com.au" + $hrefM.Groups[1].Value } else { $null }
            $nk = Normalize-Name $sName
            if (-not $s360ByNorm.ContainsKey($nk)) {
                $s360ByNorm[$nk] = @{
                    Rank = $null; Name = $sName; Suburb = $null; Gender = $null
                    Affiliation = $null; S360Score = $null; ProfileUrl = $profUrl
                    Vce2026 = $null
                }
            } elseif (-not $s360ByNorm[$nk].ProfileUrl -and $profUrl) {
                $s360ByNorm[$nk].ProfileUrl = $profUrl
            }
            $s360ByNorm[$nk].Vce2026 = @{
                MedianAtar = $medAtar
                MedianScore = $medSS
                Atar90Plus = $atar90
                Atar95Plus = $atar95
                Atar99Plus = $atar99
                Pct40Plus = $pct40
                Source = $src
            }
            $vce2026Count++
        }
    }
    Write-Step "   Parsed $vce2026Count live 2026 VCE/ATAR school releases."
}

# ==============================================================================
# 6. GOODSCHOOLSGUIDE SITEMAP URL INDEX (VICTORIA POSTCODES 3000-3999)
# ==============================================================================
Write-Step "6/6 Indexing GoodSchoolsGuide profile URLs for Melbourne schools..."
$gsUrlByNorm = @{}
$gsSitemapXml = Get-CachedText -Url "https://www.goodschools.com.au/sitemap.xml" -CacheKey "gs_sitemap_idx" -MaxAgeHours 168
if ($gsSitemapXml) {
    $orgSitemaps = [regex]::Matches($gsSitemapXml, 'https://www\.goodschools\.com\.au/sitemaps/organisations-\d+\.xml') | ForEach-Object { $_.Value } | Select-Object -Unique
    $idx = 0
    foreach ($smUrl in $orgSitemaps) {
        $idx++
        $smXml = Get-CachedText -Url $smUrl -CacheKey "gs_org_$idx" -MaxAgeHours 168
        if (-not $smXml) { continue }
        # Match base school profile URLs in VIC postcodes (3000-3999)
        $matches = [regex]::Matches($smXml, '<loc>(https://www\.goodschools\.com\.au/compare-schools/in-([a-z0-9-]+)-(3[0-9]{3})/([a-z0-9-]+))</loc>')
        foreach ($m in $matches) {
            $fullUrl = $m.Groups[1].Value
            $subSlug = ($m.Groups[2].Value -replace '-', ' ').ToUpperInvariant()
            $pcode   = $m.Groups[3].Value
            $schSlug = ($m.Groups[4].Value -replace '-', ' ')
            $nk = Normalize-Name $schSlug
            if (-not $gsUrlByNorm.ContainsKey($nk)) {
                $gsUrlByNorm[$nk] = @{ Url = $fullUrl; Suburb = $subSlug; Postcode = $pcode }
            }
            $keyWithSub = "$nk|$subSlug"
            if (-not $gsUrlByNorm.ContainsKey($keyWithSub)) {
                $gsUrlByNorm[$keyWithSub] = @{ Url = $fullUrl; Suburb = $subSlug; Postcode = $pcode }
            }
        }
    }
    Write-Step "   Indexed $($gsUrlByNorm.Count) GoodSchoolsGuide VIC school profile links."
}

# ==============================================================================
# MERGE & RESOLVE MASTER MELBOURNE VCE SCHOOL LIST
# ==============================================================================
Write-Step "Merging datasets & computing analytics..."

function Build-CoreIndex($dict) {
    $coreIdx = @{}
    foreach ($k in $dict.Keys) {
        if ($k -match '\|') { continue }
        $c = Get-CoreName $k
        if ($c -and $c.Length -ge 5) {
            if (-not $coreIdx.ContainsKey($c)) { $coreIdx[$c] = @() }
            $coreIdx[$c] += $dict[$k]
        }
    }
    return $coreIdx
}

$feeCoreIdx  = Build-CoreIndex $feeByNorm
$s360CoreIdx = Build-CoreIndex $s360ByNorm
$gsCoreIdx   = Build-CoreIndex $gsUrlByNorm

function Find-DataVicMatch($schoolName, $locality) {
    $norm = Normalize-Name $schoolName
    $locU = if ($locality) { $locality.ToUpperInvariant().Trim() } else { "" }
    $candidates = @()
    if ($dvIndexByNorm.ContainsKey($norm)) { $candidates = $dvIndexByNorm[$norm] }
    else {
        $core = Get-CoreName $schoolName
        if ($core -and $dvIndexByCore.ContainsKey($core)) { $candidates = $dvIndexByCore[$core] }
    }
    if ($candidates.Count -eq 0 -and $locU -and $dvIndexByTown.ContainsKey($locU)) {
        # O(1) suburb bucket lookup + token overlap
        $tokens = @($norm -split '\s+' | Where-Object { $_.Length -gt 2 -and $_ -notin @('school','college','secondary','high','grammar') })
        if ($tokens.Count -gt 0) {
            foreach ($r in $dvIndexByTown[$locU]) {
                $rn = Normalize-Name $r.School_Name
                $hits = 0
                foreach ($t in $tokens) { if ($rn -match "\b$([regex]::Escape($t))\b") { $hits++ } }
                if ($hits -eq $tokens.Count -or ($tokens.Count -ge 2 -and $hits -ge ($tokens.Count - 1))) {
                    $candidates += $r
                }
            }
        }
    }
    if ($candidates.Count -eq 0) { return $null }
    if ($locU) {
        $exactLoc = $candidates | Where-Object { $_.Address_Town.ToUpperInvariant() -eq $locU } | Select-Object -First 1
        if ($exactLoc) { return $exactLoc }
    }
    $metroCand = $candidates | Where-Object { $_.LGA_TYPE -eq "Metro" } | Select-Object -First 1
    if ($metroCand) { return $metroCand }
    return ($candidates | Select-Object -First 1)
}

function Find-DictMatch($dict, $coreIdx, $schoolName, $locality) {
    $norm = Normalize-Name $schoolName
    if ($locality) {
        $k2 = "$norm|$($locality.ToUpperInvariant())"
        if ($dict.ContainsKey($k2)) { return $dict[$k2] }
    }
    if ($dict.ContainsKey($norm)) { return $dict[$norm] }
    $core = Get-CoreName $schoolName
    if ($core -and $core.Length -ge 5 -and $coreIdx.ContainsKey($core)) {
        $cands = $coreIdx[$core]
        if ($locality) {
            $locU = $locality.ToUpperInvariant()
            $locHit = $cands | Where-Object { $_.Suburb -and $_.Suburb.ToUpperInvariant() -eq $locU } | Select-Object -First 1
            if ($locHit) { return $locHit }
        }
        return ($cands | Select-Object -First 1)
    }
    return $null
}

$selectiveNames = @(
    "melbourne high school",
    "macrobertson girls high school",
    "nossal high school",
    "suzanne cory high school"
)
$specialistGovNames = @(
    "john monash science school",
    "victorian college of the arts secondary school",
    "elizabeth blackburn sciences",
    "maribyrnong college"
)

# Known VCAA <-> DataVic / Directory aliases
$nameAliases = @{
    "haileybury college" = "haileybury"
    "camberwell anglican girls grammar school" = "camberwell girls grammar school"
    "genazzano fcj college" = "genazzano fcj college"
    "wesley college" = "wesley college"
    "st kevins college" = "st kevins college"
    "st leonards college" = "st leonards college"
    "caulfield grammar school" = "caulfield grammar school"
    "ivanhoe girls grammar school" = "ivanhoe girls grammar school"
    "yarra valley grammar" = "yarra valley grammar"
    "eltham college" = "eltham college"
}

$mergedSchools = New-Object System.Collections.Generic.List[object]

foreach ($entry in $vcaaBySchoolKey.Values) {
    $sName = $entry.School
    $loc = $entry.Locality
    $dv = Find-DataVicMatch -schoolName $sName -locality $loc

    # Filter to Greater Melbourne unless -IncludeRegional
    $isMetro = $false
    if ($dv) {
        if ($dv.LGA_TYPE -eq "Metro") { $isMetro = $true }
        elseif ($dv.Region -match "METROPOLITAN" -or $dv.Area -match "Melbourne") { $isMetro = $true }
    }
    if (-not $IncludeRegional -and -not $isMetro) { continue }

    # Get latest VCAA metrics
    $yrsSorted = @($entry.Years.Keys | Sort-Object { [int]$_ } -Descending)
    $latestYr = $yrsSorted[0]
    $latestRec = $entry.Years[$latestYr]

    # Pick most recent year with valid MedianScore if latestYr is blank/small
    $effRec = $latestRec
    $effYr = [int]$latestYr
    foreach ($y in $yrsSorted) {
        if ($null -ne $entry.Years[$y].MedianScore) {
            $effRec = $entry.Years[$y]; $effYr = [int]$y; break
        }
    }

    $norm = Normalize-Name $sName
    $dvNorm = if ($dv) { Normalize-Name $dv.School_Name } else { $norm }
    $sector = if ($dv) { $dv.Education_Sector } else { "Unknown" }

    # Private fees & Schools360 only apply to Independent / Catholic schools (avoid cross-matching Government schools!)
    $feeMatch = $null
    $s360Match = $null
    if ($sector -ne "Government") {
        $feeMatch = Find-DictMatch -dict $feeByNorm -coreIdx $feeCoreIdx -schoolName $sName -locality $loc
        if (-not $feeMatch -and $dv) { $feeMatch = Find-DictMatch -dict $feeByNorm -coreIdx $feeCoreIdx -schoolName $dv.School_Name -locality $loc }

        $s360Match = Find-DictMatch -dict $s360ByNorm -coreIdx $s360CoreIdx -schoolName $sName -locality $loc
        if (-not $s360Match -and $dv) { $s360Match = Find-DictMatch -dict $s360ByNorm -coreIdx $s360CoreIdx -schoolName $dv.School_Name -locality $loc }
    }

    $gsMatch = Find-DictMatch -dict $gsUrlByNorm -coreIdx $gsCoreIdx -schoolName $sName -locality $loc
    if (-not $gsMatch -and $dv) { $gsMatch = Find-DictMatch -dict $gsUrlByNorm -coreIdx $gsCoreIdx -schoolName $dv.School_Name -locality $loc }

    # Sector & Entry / Zone determination
    $entryType = "Open / Application"
    if ($sector -eq "Government") {
        if ($selectiveNames -contains $norm -or $selectiveNames -contains $dvNorm) {
            $entryType = "Selective Entry"
        } elseif ($specialistGovNames -contains $norm -or $specialistGovNames -contains $dvNorm) {
            $entryType = "Specialist / Selective"
        } elseif ($zonedSchoolNames.Contains($norm) -or $zonedSchoolNames.Contains($dvNorm)) {
            $entryType = "Zoned Government"
        } else {
            $entryType = "Government (Check Zone)"
        }
    }

    # Location & Distance
    $lat = if ($dv -and $dv.Y) { [double]$dv.Y } else { $null }
    $lon = if ($dv -and $dv.X) { [double]$dv.X } else { $null }
    $distKm = if ($null -ne $lat -and $null -ne $lon) { Get-HaversineKm $HomeLat $HomeLon $lat $lon } else { $null }

    # History & Trend
    $hist = [ordered]@{}
    foreach ($y in ($vcaaYearsAvailable | Sort-Object)) {
        $ys = "$y"
        if ($entry.Years.ContainsKey($ys)) {
            $r = $entry.Years[$ys]
            $hist[$ys] = @{
                median = $r.MedianScore
                pct40  = $r.Pct40Plus
                cohort = $r.CohortSize
                vtac   = $r.VtacPct
                comp   = $r.CompletionPct
            }
        }
    }
    $medTrend = $null
    $medVals = @($hist.Values | Where-Object { $null -ne $_.median } | ForEach-Object { $_.median })
    if ($medVals.Count -ge 2) {
        $medTrend = [Math]::Round($medVals[$medVals.Count - 1] - $medVals[0], 1)
    }

    # Effective Median & Pct40 (prefer official VCAA latest; also carry 2026 early release)
    $vce2026 = if ($s360Match) { $s360Match.Vce2026 } else { $null }
    $medScore = $effRec.MedianScore
    $pct40 = $effRec.Pct40Plus
    if ($null -eq $medScore -and $vce2026) { $medScore = $vce2026.MedianScore }
    if ($null -eq $pct40 -and $vce2026) { $pct40 = $vce2026.Pct40Plus }

    # Gender guess from name if not yet enriched
    $gender = if ($s360Match -and $s360Match.Gender) { $s360Match.Gender }
              elseif ($sName -match "\bGirls'\b|\bGirls\b|\bLadies'\b|\bFintona\b|\bRuyton\b|\bLauriston\b|\bKorowa\b|\bGenazzano\b|\bLoreto\b|\bSiena\b|\bSacré Coeur\b|\bMazenod\b" -and $sName -notmatch "Mazenod") { "Girls" }
              elseif ($sName -match "\bBoys'\b|\bBoys\b|\bMelbourne High School\b|\bScotch College\b|\bXavier College\b|\bSt Kevin's\b|\bBrighton Grammar\b|\bCamberwell Grammar\b|\bTrinity Grammar\b|\bParade College\b|\bSt Bede's\b|\bMazenod\b|\bDe La Salle\b|\bMarcellin\b|\bSalesian\b|\bWhitefriars\b") { "Boys" }
              else { "Co-Ed" }
    if ($sName -match "Ladies'|Girls'|Girls\b|Ruyton|Fintona|Lauriston|Korowa|Genazzano|Loreto|Siena|Star of the Sea|Sacr|Mentone Girls|Mac\.Robertson|Presentation|Our Lady|Sacred Heart Girls|Kilbreda|Avila|Clonard|Mathew Flinders|St Aloysius|St Columba") { $gender = "Girls" }

    # Fees
    $y12Fee = if ($feeMatch) { $feeMatch.Year12Fee2026 } else { $null }
    $y7Fee  = if ($feeMatch) { $feeMatch.Year7Fee2026 } else { $null }
    $boardingFee = if ($feeMatch) { $feeMatch.BoardingFee } else { $null }
    $feeSource = if ($feeMatch -and $feeMatch.Year12Fee2026) { "ComparePrivateSchools (2026)" }
                 elseif ($sector -eq "Government") { "Government (No compulsory tuition)" }
                 else { $null }

    $cohortRel = "Established"
    if ($effRec.SmallSchool -or ($null -ne $effRec.CohortSize -and $effRec.CohortSize -le 25)) {
        $cohortRel = "Small Cohort"
    } elseif ($null -eq $effRec.VtacPct -or ($null -ne $effRec.StudiesCount -and $effRec.StudiesCount -lt 10)) {
        $cohortRel = "Emerging / Accelerated Only"
    }

    $mergedSchools.Add([pscustomobject]@{
        id = ($norm -replace '\s+', '-') + "-" + (($loc.ToLowerInvariant()) -replace '\s+', '-')
        schoolNo = if ($dv) { $dv.School_No } else { $null }
        name = if ($dv -and ($norm -eq $dvNorm -or (Get-CoreName $sName) -eq (Get-CoreName $dv.School_Name))) { $dv.School_Name } else { $sName }
        vcaaName = $sName
        sector = $sector
        entryType = $entryType
        cohortReliability = $cohortRel
        gender = $gender
        affiliation = if ($feeMatch -and $feeMatch.Denomination) { $feeMatch.Denomination } elseif ($s360Match -and $s360Match.Affiliation) { $s360Match.Affiliation } elseif ($sector -eq "Catholic") { "Catholic" } elseif ($sector -eq "Government") { "Secular" } else { "Independent" }
        suburb = if ($loc) { (Get-Culture).TextInfo.ToTitleCase($loc.ToLowerInvariant()) } elseif ($dv) { $dv.Address_Town } else { "" }
        postcode = if ($dv) { $dv.Address_Postcode } else { $null }
        address = if ($dv) { $dv.Address_Line_1 } else { $null }
        lga = if ($dv) { $dv.LGA_Name } else { $null }
        region = if ($dv) { $dv.Area } else { $null }
        phone = if ($dv) { $dv.Full_Phone_No } else { $null }
        lat = $lat
        lon = $lon
        distanceKm = $distKm
        # VCE Results
        vcaaYear = $effYr
        medianScore = $medScore
        pct40Plus = $pct40
        cohortSize = $effRec.CohortSize
        smallSchool = $effRec.SmallSchool
        studiesCount = $effRec.StudiesCount
        vetCertCount = $effRec.VetCertCount
        hesCount = $effRec.HesCount
        vtacPct = $effRec.VtacPct
        completionPct = $effRec.CompletionPct
        vceBaccCount = $effRec.VceBaccCount
        offersIB = $effRec.OffersIB
        offersVM = $effRec.OffersVM
        offersVPC = $effRec.OffersVPC
        medianTrend4Yr = $medTrend
        history = $hist
        vce2026 = $vce2026
        # Ratings & Reviews
        s360Score = if ($s360Match) { $s360Match.S360Score } else { $null }
        s360RankMelb = if ($s360Match) { $s360Match.Rank } else { $null }
        s360Url = if ($s360Match) { $s360Match.ProfileUrl } else { $null }
        s360Pillars = $null
        s360Summary = $null
        goodSchoolsUrl = if ($gsMatch) { $gsMatch.Url } else { $null }
        websiteUrl = $null
        # Fees
        year12Fee = $y12Fee
        year7Fee = $y7Fee
        boardingFee = $boardingFee
        feeCheckedDate = if ($feeMatch) { $feeMatch.FeeCheckedDate } else { $null }
        feeSource = $feeSource
        suburbHousePriceMedian = $null
        suburbHousePriceSales = $null
        suburbHousePricePeriod = $null
        suburbHousePriceProxySuburb = $null
        suburbHousePriceProxyDistanceKm = $null
        # Deep enrichment fields
        loteLanguages = @()
        extensionPrograms = @()
        acceptsInternational = $null
        cricosCode = $null
        boardingAvailable = if ($boardingFee) { $true } else { $null }
        uniformCompulsory = $null
        # Computed analytics (populated after optional deep enrich)
        compositeScore = $null
        valueIndex = $null
        valueIndexBase = $null
        housingAdjustmentApplied = $false
        considerations = @()
        links = $null
    })
}

# ==============================================================================
# COLLECT OFFICIAL SCHOOL WEBSITE URLS FROM PROVIDER PROFILES
# ==============================================================================
Write-Step "Collecting official school website URLs from GoodSchoolsGuide and Schools360 profiles..."
$websiteCount = 0
foreach ($sc in $mergedSchools) {
    if ($sc.goodSchoolsUrl) {
        $gsKey = "gs_" + ($sc.id -replace '[^a-z0-9-]', '')
        $gsHtml = Get-CachedText -Url $sc.goodSchoolsUrl -CacheKey $gsKey -MaxAgeHours 168
        if ($gsHtml) { $sc.websiteUrl = Find-SchoolWebsiteUrl $gsHtml $sc.goodSchoolsUrl }
    }
    if (-not $sc.websiteUrl -and $sc.s360Url) {
        $s360Key = "s360_" + ($sc.id -replace '[^a-z0-9-]', '')
        $s360Html = Get-CachedText -Url $sc.s360Url -CacheKey $s360Key -MaxAgeHours 168
        if ($s360Html) { $sc.websiteUrl = Find-SchoolWebsiteUrl $s360Html $sc.s360Url }
    }
    if ($sc.websiteUrl) { $websiteCount++ }
}
Write-Step "   Found official website links for $websiteCount of $($mergedSchools.Count) schools."

# ==============================================================================
# OPTIONAL DEEP ENRICHMENT (Top N schools by VCE / S360 score, cached)
# ==============================================================================
if ($DeepEnrichTop -gt 0) {
    $targets = $mergedSchools | Sort-Object {
        $m = if ($null -ne $_.medianScore) { $_.medianScore } else { 0 }
        $p = if ($null -ne $_.pct40Plus) { $_.pct40Plus } else { 0 }
        $m * 2 + $p
    } -Descending | Select-Object -First $DeepEnrichTop

    Write-Step "Deep-enriching top $($targets.Count) schools (Schools360 5-pillars & GoodSchoolsGuide facts/fees)..."
    $enrichedCount = 0
    foreach ($sc in $targets) {
        $didEnrich = $false
        if ($sc.s360Url) {
            $ck = "s360_" + ($sc.id -replace '[^a-z0-9-]', '')
            $html = Get-CachedText -Url $sc.s360Url -CacheKey $ck -MaxAgeHours 168
            if ($html) {
                if ($null -eq $sc.s360Score) {
                    $scM = [regex]::Match($html, 'S360 score:(?:\s|<[^>]+>)*(\d+(?:\.\d+)?)(?:\s|<[^>]+>)*%')
                    if ($scM.Success) { $sc.s360Score = [double]$scM.Groups[1].Value; $didEnrich = $true }
                }
                $pillars = @{}
                $pm = [regex]::Matches($html, '(Academic Excellence|Student Wellbeing|Learning Opportunities|Learning Environment|Institutional Excellence)\s*</span>.*?(\d+(?:\.\d+)?)\s*%', 'Singleline')
                foreach ($m in $pm) {
                    $pillars[$m.Groups[1].Value] = [double]$m.Groups[2].Value
                }
                if ($pillars.Count -gt 0) { $sc.s360Pillars = $pillars; $didEnrich = $true }
                $sumM = [regex]::Match($html, 'S360 score:\s*\d+(?:\.\d+)?\s*%.*?<p[^>]*>(.*?)</p>', 'Singleline')
                if ($sumM.Success) {
                    $sc.s360Summary = Decode-Html ($sumM.Groups[1].Value -replace '<[^>]+>', ' ')
                }
            }
        }
        if ($sc.goodSchoolsUrl) {
            $ck2 = "gs_" + ($sc.id -replace '[^a-z0-9-]', '')
            $ghtml = Get-CachedText -Url $sc.goodSchoolsUrl -CacheKey $ck2 -MaxAgeHours 168
            if ($ghtml) {
                # JSON-LD FAQ fee extraction
                $feeM = [regex]::Match($ghtml, 'secondary school fees start at \$([\d,]+)')
                if ($feeM.Success -and $null -eq $sc.year7Fee) {
                    $sc.year7Fee = Parse-Num $feeM.Groups[1].Value
                    if ($null -eq $sc.year12Fee) { $sc.year12Fee = $sc.year7Fee }
                    if (-not $sc.feeSource) { $sc.feeSource = "GoodSchoolsGuide (Starting Sec Fee)" }
                    $didEnrich = $true
                }
                $cricosM = [regex]::Match($ghtml, 'CRICOS code of the school is:\s*([A-Z0-9]+)')
                if ($cricosM.Success) { $sc.acceptsInternational = $true; $sc.cricosCode = $cricosM.Groups[1].Value }
                if ($ghtml -match 'Boarding school') { $sc.boardingAvailable = $true }
                if ($ghtml -match 'uniform is compulsory') { $sc.uniformCompulsory = $true }
                $loteM = [regex]::Match($ghtml, 'LOTE taught:(?:\s|<[^>]+>)*([^<]+)')
                if ($loteM.Success) {
                    $sc.loteLanguages = @($loteM.Groups[1].Value -split ',' | ForEach-Object { Decode-Html $_ } | Where-Object { $_ -ne '' })
                }
                $extList = New-Object System.Collections.Generic.List[string]
                foreach ($kw in @('Accelerated learning', 'Academic Extension Programs', 'Mathematics Olympiads', 'University Extension', 'Debating', 'Music', 'SEAL')) {
                    if ($ghtml -match [regex]::Escape($kw)) { $extList.Add($kw) }
                }
                if ($extList.Count -gt 0) { $sc.extensionPrograms = @($extList) }
            }
        }
        if ($didEnrich) { $enrichedCount++ }
    }
    Write-Step "   Deep-enriched $enrichedCount schools with multi-pillar ratings & curriculum details."
}

# ==============================================================================
# COMPUTE COMPOSITE RATINGS, VALUE INDEX, CONSIDERATION FLAGS & RESEARCH LINKS
# ==============================================================================
$housingPriceData = Get-SuburbHousePriceData -Schools $mergedSchools
Write-Step "Calculating school value indexes with housing-affordability adjustments..."
foreach ($sc in $mergedSchools) {
    # Composite Score (0-100):
    # Academic component (0-100): normalized median (20..40 -> 0..100) * 0.45 + pct40Plus (0..45 -> 0..100) * 0.35 + vtacPct * 0.1 + completionPct * 0.1
    $acad = $null
    if ($null -ne $sc.medianScore) {
        $medNorm = [Math]::Max(0, [Math]::Min(100, (($sc.medianScore - 20.0) / 18.0) * 100.0))
        $p40Norm = if ($null -ne $sc.pct40Plus) { [Math]::Max(0, [Math]::Min(100, ($sc.pct40Plus / 40.0) * 100.0)) } else { $medNorm }
        $vtacNorm = if ($null -ne $sc.vtacPct) { $sc.vtacPct } else { 75.0 }
        $compNorm = if ($null -ne $sc.completionPct) { $sc.completionPct } else { 95.0 }
        $acad = 0.45 * $medNorm + 0.35 * $p40Norm + 0.10 * $vtacNorm + 0.10 * $compNorm
    }
    if ($null -ne $acad -and $null -ne $sc.s360Score) {
        $rawComp = 0.65 * $acad + 0.35 * $sc.s360Score
    } elseif ($null -ne $acad) {
        $rawComp = $acad
    } elseif ($null -ne $sc.s360Score) {
        $rawComp = $sc.s360Score
    } else {
        $rawComp = $null
    }
    if ($null -ne $rawComp) {
        if ($sc.cohortReliability -ne "Established") {
            $rawComp = [Math]::Max(0, $rawComp - 18.0)
        }
        $sc.compositeScore = [Math]::Round($rawComp, 1)
    }

    $housePriceKey = Normalize-SuburbPriceKey $sc.suburb
    $housePriceRecord = $null
    $proxySuburb = $null
    $proxyDistanceKm = $null
    if ($housePriceKey -and $housingPriceData.Prices.ContainsKey($housePriceKey)) {
        $housePriceRecord = $housingPriceData.Prices[$housePriceKey]
        $proxySuburb = $housePriceRecord.ProxySuburb
        $proxyDistanceKm = $housePriceRecord.ProxyDistanceKm
    } elseif ($sc.sector -eq "Government" -and $sc.entryType -eq "Zoned Government") {
        $proxy = Find-NearestSuburbHousePriceProxy -School $sc -Schools $mergedSchools -Prices $housingPriceData.Prices
        if ($proxy) {
            $housePriceRecord = $proxy.Record
            $proxySuburb = $proxy.Suburb
            $proxyDistanceKm = $proxy.DistanceKm
            Write-Step "   Using $proxySuburb house-price data as a $proxyDistanceKm km proxy for $($sc.name) in $($sc.suburb)."
        }
    }
    if ($housePriceRecord) {
        $sc.suburbHousePriceMedian = $housePriceRecord.Median
        $sc.suburbHousePriceSales = $housePriceRecord.Sales
        $sc.suburbHousePricePeriod = $housingPriceData.Period
        $sc.suburbHousePriceProxySuburb = $proxySuburb
        $sc.suburbHousePriceProxyDistanceKm = $proxyDistanceKm
    }

    # Base value index: Composite Score per ($10k/yr + $3k baseline).
    $effFee = if ($null -ne $sc.year12Fee) { $sc.year12Fee }
              elseif ($null -ne $sc.year7Fee) { $sc.year7Fee }
              elseif ($sc.sector -eq "Government") { 1000.0 }
              else { $null }
    if ($null -ne $sc.compositeScore -and $null -ne $effFee) {
        $sc.valueIndexBase = [Math]::Round($sc.compositeScore / (($effFee + 3000.0) / 10000.0), 1)
        $sc.valueIndex = $sc.valueIndexBase
        if ($sc.sector -eq "Government" -and $sc.entryType -eq "Zoned Government") {
            if ($null -ne $sc.suburbHousePriceMedian -and
                $null -ne $housingPriceData.BenchmarkMedian -and
                $housingPriceData.BenchmarkMedian -gt 0) {
                $affordabilityFactor = $housingPriceData.BenchmarkMedian / $sc.suburbHousePriceMedian
                $sc.valueIndex = [Math]::Round($sc.valueIndexBase * $affordabilityFactor, 1)
                $sc.housingAdjustmentApplied = $true
            } else {
                $sc.valueIndex = $null
            }
        }
    }

    # Consideration flags
    $flags = New-Object System.Collections.Generic.List[string]
    if ($sc.entryType -eq "Selective Entry") { $flags.Add("Selective Entry Exam (Yr 9)") }
    elseif ($sc.entryType -eq "Zoned Government") { $flags.Add("Zoned Local Gov School") }
    if ($sc.sector -eq "Government") { $flags.Add("No Compulsory Tuition") }
    if ($sc.cohortReliability -eq "Small Cohort") { $flags.Add("Small Cohort (<=25) - High Score Variance") }
    elseif ($sc.cohortReliability -eq "Emerging / Accelerated Only") { $flags.Add("Emerging/Accelerated Cohort (No Year 12 VTAC)") }
    if ($sc.offersIB) { $flags.Add("Offers IB Diploma") }
    if ($sc.offersVM) { $flags.Add("Offers VCE Vocational Major") }
    if ($null -ne $sc.hesCount -and $sc.hesCount -gt 0) { $flags.Add("University Extension (HES)") }
    if ($null -ne $sc.vtacPct -and $sc.vtacPct -ge 90) { $flags.Add("Strong Uni Pipeline (90%+ VTAC)") }
    if ($null -ne $sc.medianTrend4Yr -and $sc.medianTrend4Yr -ge 2) { $flags.Add("Rising 4-Yr VCE Trend (+$($sc.medianTrend4Yr))") }
    elseif ($null -ne $sc.medianTrend4Yr -and $sc.medianTrend4Yr -le -2) { $flags.Add("Declining 4-Yr VCE Trend ($($sc.medianTrend4Yr))") }
    if ($null -ne $sc.year12Fee -and $sc.year12Fee -ge 35000) { $flags.Add("Premium Fee Tier ($35k+/yr)") }
    if ($sc.boardingAvailable) { $flags.Add("Boarding Available") }
    $sc.considerations = @($flags)

    # Pre-built Research & Review URLs
    $qEnc = [System.Uri]::EscapeDataString("$($sc.name) $($sc.suburb) VIC")
    $rEnc = [System.Uri]::EscapeDataString("$($sc.name) Melbourne school")
    $subSlug = ($sc.suburb.ToLowerInvariant() -replace '\s+', '-') + "-vic-" + $sc.postcode
    $sc.links = @{
        googleReviews = "https://www.google.com/maps/search/?api=1&query=$qEnc"
        redditMelb    = "https://www.reddit.com/r/melbourne/search/?q=$rEnc&restrict_sr=1"
        homelySuburb  = "https://www.homely.com.au/suburbs/$subSlug"
        mySchool      = "https://www.myschool.edu.au/school-search?SchoolName=$([System.Uri]::EscapeDataString($sc.name))"
        findMySchool  = "https://www.findmyschool.vic.gov.au/"
        goodSchools   = $sc.goodSchoolsUrl
        schools360    = $sc.s360Url
    }
}

$sortedSchools = @($mergedSchools | Sort-Object {
    if ($null -ne $_.compositeScore) { $_.compositeScore } else { -1 }
} -Descending)

# ==============================================================================
# EXPORT JSON, CSV, AND ZERO-SERVER JS BUNDLE
# ==============================================================================
$sources = @(
    "VCAA Senior Secondary Completion & Achievement Information (2022-$latestVcaaYear)",
    "DataVic School Locations 2026 & Government School Zones 2027",
    "ComparePrivateSchools Melbourne 2026 Tuition Fees",
    "Schools360 Melbourne Rankings & 2026 VCE/ATAR Releases",
    "GoodSchoolsGuide Directory",
    "Official School Website Links (GoodSchoolsGuide and Schools360 profiles)"
)
if ($housingPriceData.Period) {
    $sources += "Valuer General Victoria Victorian Property Sales Report (Median House by Suburb Quarterly; $($housingPriceData.Period); CC BY 4.0)"
}

$meta = @{
    generatedAt = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ssK")
    homeDefault = @{ name = $HomeName; lat = $HomeLat; lon = $HomeLon }
    vcaaYears = @($vcaaYearsAvailable | Sort-Object)
    latestVcaaYear = $latestVcaaYear
    totalSchools = $sortedSchools.Count
    housePriceData = @{
        source = "Victorian Property Sales Report - Median House by Suburb Quarterly"
        license = "Creative Commons Attribution 4.0 International"
        period = $housingPriceData.Period
        periodEnd = $housingPriceData.PeriodEnd
        sourceUrl = $housingPriceData.SourceUrl
        benchmarkMethod = "Median of unique Melbourne school-suburb house medians"
        benchmarkMedian = $housingPriceData.BenchmarkMedian
        benchmarkSuburbCount = $housingPriceData.BenchmarkSuburbCount
        fallbackMethod = "For missing zoned Government suburb medians, use the nearest different priced school suburb within 5 km by school coordinates; proxy suburb and distance are recorded."
    }
    sources = $sources
}

$outObj = @{
    meta = $meta
    schools = $sortedSchools
}

$jsonPath = Join-Path $DataDir "schools.json"
$jsonText = $outObj | ConvertTo-Json -Depth 10
[System.IO.File]::WriteAllText($jsonPath, $jsonText, [System.Text.Encoding]::UTF8)

# Excel-friendly flat CSV
$csvPath = Join-Path $DataDir "schools.csv"
$csvRows = foreach ($s in $sortedSchools) {
    $y26Atar = if ($s.vce2026) { $s.vce2026.MedianAtar } else { $null }
    $y26Med  = if ($s.vce2026) { $s.vce2026.MedianScore } else { $null }
    $y26P40  = if ($s.vce2026) { $s.vce2026.Pct40Plus } else { $null }
    [pscustomobject]@{
        Name = $s.name
        Sector = $s.sector
        EntryType = $s.entryType
        CohortReliability = $s.cohortReliability
        Gender = $s.gender
        Affiliation = $s.affiliation
        Suburb = $s.suburb
        Postcode = $s.postcode
        LGA = $s.lga
        Address = $s.address
        Phone = $s.phone
        DistanceKm_CBD = $s.distanceKm
        CompositeScore = $s.compositeScore
        ValueIndex = $s.valueIndex
        ValueIndexBase = $s.valueIndexBase
        HousingAdjustmentApplied = $s.housingAdjustmentApplied
        SuburbHousePriceMedian = $s.suburbHousePriceMedian
        SuburbHousePriceSales = $s.suburbHousePriceSales
        SuburbHousePricePeriod = $s.suburbHousePricePeriod
        SuburbHousePriceProxySuburb = $s.suburbHousePriceProxySuburb
        SuburbHousePriceProxyDistanceKm = $s.suburbHousePriceProxyDistanceKm
        S360RatingPct = $s.s360Score
        VCAA_Year = $s.vcaaYear
        MedianStudyScore = $s.medianScore
        Pct40Plus = $s.pct40Plus
        MedianTrend4Yr = $s.medianTrend4Yr
        CohortSize = $s.cohortSize
        CompletionPct = $s.completionPct
        VtacUniPct = $s.vtacPct
        StudiesCount = $s.studiesCount
        OffersIB = $s.offersIB
        OffersVM = $s.offersVM
        Year12Fee2026 = $s.year12Fee
        Year7Fee2026 = $s.year7Fee
        BoardingFee = $s.boardingFee
        FeeSource = $s.feeSource
        Early2026_MedianATAR = $y26Atar
        Early2026_MedianScore = $y26Med
        Early2026_Pct40Plus = $y26P40
        Considerations = ($s.considerations -join "; ")
        Schools360_URL = $s.s360Url
        GoodSchools_URL = $s.goodSchoolsUrl
        School_Website_URL = $s.websiteUrl
    }
}
$csvText = ($csvRows | ConvertTo-Csv -NoTypeInformation) -join "`r`n"
[System.IO.File]::WriteAllText($csvPath, $csvText, (New-Object System.Text.UTF8Encoding $true))

# Bundle JS for file:// dashboard (avoids browser CORS issues on local filesystem)
$bundlePath = Join-Path $DataDir "schools_bundle.js"
$geoText = if (Test-Path $zonesGeoJsonPath) { [System.IO.File]::ReadAllText($zonesGeoJsonPath, [System.Text.Encoding]::UTF8) } else { "null" }
$bundleContent = "window.__SCHOOLS_DATA__ = $jsonText;`nwindow.__ZONES_GEOJSON__ = $geoText;`n"
[System.IO.File]::WriteAllText($bundlePath, $bundleContent, [System.Text.Encoding]::UTF8)

Write-Step "DONE! Collected $($sortedSchools.Count) Melbourne VCE schools."
Write-Step "   JSON:   $jsonPath"
Write-Step "   CSV:    $csvPath"
Write-Step "   Bundle: $bundlePath"
