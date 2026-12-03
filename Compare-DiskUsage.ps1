#Requires -Version 5.1
<#
.SYNOPSIS
  Compare two or more disk-usage snapshots.

.DESCRIPTION
  Adapted from https://github.com/nwlterry/disk_space_analysis-windows/blob/main/powershell/Compare-DiskAnalysis.ps1
  Reads the folders-*.csv files written by Get-DiskUsageAndDuplicates.ps1 and reports
  which folders grew, shrank, appeared, or disappeared. Pass as many snapshots as you have.
  They are ordered by the timestamp in the file name (oldest first). Each adjacent pair is
  one step. With three or more snapshots, the first-to-last change is written as well.
  Parent folder totals include their children.
  largest-files-*.csv can be compared the same way (file-level). Pass a report folder
  and both sets are compared when each has at least two files.

.PARAMETER Snapshot
  Two or more snapshot files, or a single folder that contains them.

.PARAMETER OutDir
  Where to write the HTML, JSON, and CSV results.

.PARAMETER Top
  How many rows to keep in each grew / shrank / added / removed list.

.PARAMETER MinDeltaBytes
  Ignore a path whose size changed by less than this. Default 1 MB.

.EXAMPLE
  .\Compare-DiskUsage.ps1 -Snapshot .\DiskUsageReport

.EXAMPLE
  .\Compare-DiskUsage.ps1 -Snapshot .\DiskUsageReport\folders-20261101-090000.csv, .\DiskUsageReport\folders-20261201-090000.csv
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string[]]$Snapshot,
    [string]$OutDir = '.\DiskUsageCompare',
    [int]$Top = 100,
    [long]$MinDeltaBytes = 1MB
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
if ($Top -lt 1) { $Top = 1 }
if ($MinDeltaBytes -lt 0) { $MinDeltaBytes = 0 }

function Format-LogText([string]$Message) {
    $text = $Message -replace '[\r\n]+', ' '
    if ($null -eq $text) { return '' }
    return $text
}

$script:LogWriter = $null
function Write-Note([string]$Message) {
    $line = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + (Format-LogText $Message)
    Write-Host $line
    if ($null -ne $script:LogWriter) { $script:LogWriter.WriteLine($line) }
}

function Get-Prop($Row, [string[]]$Names) {
    if ($null -eq $Row) { return '' }
    $have = @($Row.PSObject.Properties.Name)
    foreach ($name in $Names) {
        foreach ($haveName in $have) {
            if ($haveName -eq $name) {
                $value = $Row.$haveName
                if ($null -eq $value) { return '' }
                return [string]$value
            }
        }
    }
    return ''
}

function Convert-ToInt64([string]$Text) {
    if ([string]::IsNullOrWhiteSpace($Text)) { return [int64]0 }
    $number = 0.0
    $style = [System.Globalization.NumberStyles]::Float
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    if (-not [double]::TryParse($Text, $style, $culture, [ref]$number)) {
        if (-not [double]::TryParse($Text, [ref]$number)) { return [int64]0 }
    }
    return [int64][Math]::Round($number)
}

function Get-PathKey([string]$Path) {
    if ([string]::IsNullOrWhiteSpace($Path)) { return '' }
    return $Path.Replace('\', '/').TrimEnd('/').ToLowerInvariant()
}

function Show-WinPath([string]$Path) {
    if ([string]::IsNullOrEmpty($Path)) { return '' }
    return $Path.Replace('/', '\')
}

function Get-StampKey([string]$FilePath) {
    $name = [System.IO.Path]::GetFileName($FilePath)
    if ($name -match '(\d{8})-(\d{6})') { return $Matches[1] + $Matches[2] }
    if ($name -match '(\d{8})') { return $Matches[1] + '000000' }
    return (Get-Item -LiteralPath $FilePath).LastWriteTimeUtc.ToString('yyyyMMddHHmmss')
}

function Format-Stamp([string]$Key) {
    if ($Key -match '^(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})$') {
        return $Matches[1] + '-' + $Matches[2] + '-' + $Matches[3] + ' ' + $Matches[4] + ':' + $Matches[5]
    }
    return $Key
}

function Format-Byte([int64]$Number) {
    $sign = ''
    $value = [double]$Number
    if ($Number -lt 0) { $sign = '-'; $value = [double](-$Number) }
    $units = @('B', 'KB', 'MB', 'GB', 'TB', 'PB')
    $index = 0
    while ($value -ge 1024 -and $index -lt ($units.Length - 1)) { $value = $value / 1024; $index++ }
    $digits = 0
    if ($index -gt 0) {
        if ($value -ge 100) { $digits = 0 } elseif ($value -ge 10) { $digits = 1 } else { $digits = 2 }
    }
    return $sign + $value.ToString(('F' + $digits), [System.Globalization.CultureInfo]::InvariantCulture) + ' ' + $units[$index]
}

function Format-Signed([int64]$Number) {
    if ($Number -gt 0) { return '+' + (Format-Byte $Number) }
    return Format-Byte $Number
}

function Escape-Html([string]$Text) {
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $amp = ([char]38) + 'amp;'
    $lt = ([char]38) + 'lt;'
    $gt = ([char]38) + 'gt;'
    $quot = ([char]38) + 'quot;'
    return $Text.Replace(([char]38).ToString(), $amp).Replace('<', $lt).Replace('>', $gt).Replace('"', $quot)
}

function New-Change([string]$Path, [string]$Name, [int64]$BeforeBytes, [int64]$AfterBytes) {
    return [PSCustomObject]@{
        path        = (Show-WinPath $Path)
        name        = $Name
        beforeBytes = $BeforeBytes
        afterBytes  = $AfterBytes
        deltaBytes  = ($AfterBytes - $BeforeBytes)
    }
}

function Get-RootBytes($Map) {
    # A folder is a root when its parent path is not also in the snapshot.
    # One lookup per folder. Do not compare every path with every other path.
    $sum = [int64]0
    foreach ($key in $Map.Keys) {
        $slash = $key.LastIndexOf('/')
        if ($slash -gt 0 -and $Map.ContainsKey($key.Substring(0, $slash))) { continue }
        $sum += [int64]$Map[$key].logicalBytes
    }
    return $sum
}

function Find-Column([string[]]$Headers, [string[]]$Names) {
    for ($i = 0; $i -lt $Headers.Count; $i++) {
        foreach ($name in $Names) {
            if ($Headers[$i].Equals($name, [System.StringComparison]::OrdinalIgnoreCase)) { return $i }
        }
    }
    return -1
}

function Read-CsvSnapshot([string]$FilePath, [string]$DisplayName, [switch]$Quiet) {
    if ([string]::IsNullOrEmpty($DisplayName)) { $DisplayName = [System.IO.Path]::GetFileName($FilePath) }
    if (-not $Quiet) { Write-Note ("Reading {0}" -f $DisplayName) }
    $map = [System.Collections.Hashtable]::new([System.StringComparer]::Ordinal)
    $kind = 'folder'
    $partial = $false
    $fileName = [System.IO.Path]::GetFileName($DisplayName)
    if ($fileName -match 'top-folders' -or $fileName -match 'largest-files') { $partial = $true }
    if ($fileName -match 'largest-files') { $kind = 'file' }
    $count = 0
    $depthTotal = [int64]0
    $fileTotal = [int64]0
    $sawDepth = $false
    $parser = $null
    try {
        Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction Stop
        $parser = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser($FilePath)
        $parser.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited
        $parser.SetDelimiters(',')
        $parser.HasFieldsEnclosedInQuotes = $true
        $parser.TrimWhiteSpace = $false
        $headers = $parser.ReadFields()
        if ($null -eq $headers) { throw "Empty snapshot: $DisplayName" }
        if ($headers.Count -gt 0 -and -not [string]::IsNullOrEmpty($headers[0])) {
            $headers[0] = $headers[0].TrimStart([char]0xFEFF)
        }
        $pathIndex = Find-Column $headers @('path', 'Path')
        $nameIndex = Find-Column $headers @('name', 'Name')
        $byteIndex = Find-Column $headers @('logicalBytes', 'LogicalBytes', 'Size', 'size')
        $mbIndex = Find-Column $headers @('SizeMB', 'sizeMB')
        $depthIndex = Find-Column $headers @('depth', 'Depth')
        if ($pathIndex -lt 0) { throw "No path column in $DisplayName" }
        if ($byteIndex -lt 0 -and $mbIndex -ge 0) { $kind = 'file' }
        while (-not $parser.EndOfData) {
            $fields = $parser.ReadFields()
            if ($null -eq $fields) { continue }
            $count++
            if ((-not $Quiet) -and ($count % 20000 -eq 0)) { Write-Note ("  {0} rows" -f $count) }
            if ($pathIndex -ge $fields.Count) { continue }
            $path = $fields[$pathIndex]
            if ([string]::IsNullOrWhiteSpace($path)) { continue }
            $key = Get-PathKey $path
            if ([string]::IsNullOrEmpty($key)) { continue }
            $name = ''
            if ($nameIndex -ge 0 -and $nameIndex -lt $fields.Count) { $name = $fields[$nameIndex] }
            if ([string]::IsNullOrWhiteSpace($name)) { $name = [System.IO.Path]::GetFileName($path.Replace('/', '\')) }
            $bytes = [int64]0
            if ($byteIndex -ge 0 -and $byteIndex -lt $fields.Count -and -not [string]::IsNullOrWhiteSpace($fields[$byteIndex])) {
                $bytes = Convert-ToInt64 $fields[$byteIndex]
            } elseif ($mbIndex -ge 0 -and $mbIndex -lt $fields.Count) {
                $mb = 0.0
                [void][double]::TryParse($fields[$mbIndex], [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$mb)
                $bytes = [int64][Math]::Round($mb * 1MB)
            }
            if ($kind -eq 'file') { $fileTotal += $bytes }
            elseif ($depthIndex -ge 0 -and $depthIndex -lt $fields.Count) {
                $sawDepth = $true
                if ($fields[$depthIndex] -eq '0') { $depthTotal += $bytes }
            }
            $map[$key] = [PSCustomObject]@{
                path         = $path
                name         = $name
                logicalBytes = $bytes
            }
        }
    } finally {
        if ($null -ne $parser) { $parser.Close() }
    }
    $total = [int64]0
    if ($kind -eq 'file') { $total = $fileTotal }
    elseif ($sawDepth) { $total = $depthTotal }
    else { $total = Get-RootBytes $map }
    if (-not $Quiet) { Write-Note ("Loaded {0} rows from {1}. Total {2}." -f $map.Count, $fileName, (Format-Byte $total)) }
    $stamp = Get-StampKey $FilePath
    if ($DisplayName -ne [System.IO.Path]::GetFileName($FilePath)) { $stamp = Get-StampKey $DisplayName }
    return [PSCustomObject]@{
        File       = $FilePath
        Label      = [System.IO.Path]::GetFileName($DisplayName)
        When       = (Format-Stamp $stamp)
        Stamp      = $stamp
        Kind       = $kind
        Partial    = $partial
        TotalBytes = $total
        Map        = $map
    }
}

function Read-JsonSnapshot([string]$FilePath) {
    Write-Note ("Reading {0}" -f $FilePath)
    $raw = [System.IO.File]::ReadAllText($FilePath)
    $doc = $raw | ConvertFrom-Json
    $rows = @()
    $props = @($doc.PSObject.Properties.Name)
    if ($props -contains 'topFolders' -and $null -ne $doc.topFolders) { $rows = @($doc.topFolders) }
    elseif ($props -contains 'folders' -and $null -ne $doc.folders) { $rows = @($doc.folders) }
    elseif ($props -contains 'largestFiles' -and $null -ne $doc.largestFiles) { $rows = @($doc.largestFiles) }
    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ('disk-usage-compare-' + [guid]::NewGuid().ToString('n') + '.csv')
    try {
        $rows | Export-Csv -LiteralPath $temp -NoTypeInformation -Encoding UTF8
        $snap = Read-CsvSnapshot $temp $FilePath -Quiet
    } finally {
        if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force }
    }
    $snap.File = (Resolve-Path -LiteralPath $FilePath).Path
    $snap.Label = [System.IO.Path]::GetFileName($FilePath)
    $snap.Partial = $true
    $stamp = Get-StampKey $FilePath
    $snap.Stamp = $stamp
    $snap.When = Format-Stamp $stamp
    if (@($doc.PSObject.Properties.Name) -contains 'largestFiles' -and -not (@($doc.PSObject.Properties.Name) -contains 'topFolders')) {
        $snap.Kind = 'file'
    }
    return $snap
}

function Read-Snapshot([string]$FilePath) {
    if (-not (Test-Path -LiteralPath $FilePath)) { throw "File not found: $FilePath" }
    $ext = [System.IO.Path]::GetExtension($FilePath)
    if ($ext -eq '.json') { return Read-JsonSnapshot $FilePath }
    return Read-CsvSnapshot $FilePath
}

function Take-Top($Rows, [int]$Limit) {
    $sorted = @($Rows | Sort-Object { [Math]::Abs([int64]$_.deltaBytes) } -Descending)
    $list = New-Object System.Collections.Generic.List[object]
    $n = $sorted.Length
    if ($n -gt $Limit) { $n = $Limit }
    for ($i = 0; $i -lt $n; $i++) { [void]$list.Add($sorted[$i]) }
    return $list
}

function Get-ChangeSet($BeforeSnap, $AfterSnap) {
    $grew = New-Object System.Collections.Generic.List[object]
    $shrunk = New-Object System.Collections.Generic.List[object]
    $added = New-Object System.Collections.Generic.List[object]
    $removed = New-Object System.Collections.Generic.List[object]
    foreach ($key in @($AfterSnap.Map.Keys)) {
        $afterRow = $AfterSnap.Map[$key]
        if ($BeforeSnap.Map.ContainsKey($key)) {
            $beforeRow = $BeforeSnap.Map[$key]
            $delta = [int64]$afterRow.logicalBytes - [int64]$beforeRow.logicalBytes
            if ([Math]::Abs($delta) -lt $MinDeltaBytes) { continue }
            $change = New-Change $afterRow.path $afterRow.name ([int64]$beforeRow.logicalBytes) ([int64]$afterRow.logicalBytes)
            if ($delta -gt 0) { [void]$grew.Add($change) } else { [void]$shrunk.Add($change) }
        } else {
            if ([int64]$afterRow.logicalBytes -lt $MinDeltaBytes) { continue }
            [void]$added.Add((New-Change $afterRow.path $afterRow.name 0 ([int64]$afterRow.logicalBytes)))
        }
    }
    foreach ($key in @($BeforeSnap.Map.Keys)) {
        if ($AfterSnap.Map.ContainsKey($key)) { continue }
        $beforeRow = $BeforeSnap.Map[$key]
        if ([int64]$beforeRow.logicalBytes -lt $MinDeltaBytes) { continue }
        [void]$removed.Add((New-Change $beforeRow.path $beforeRow.name ([int64]$beforeRow.logicalBytes) 0))
    }
    return [PSCustomObject]@{
        from    = $BeforeSnap.When
        to      = $AfterSnap.When
        before  = $BeforeSnap
        after   = $AfterSnap
        grew    = (Take-Top $grew $Top)
        shrunk  = (Take-Top $shrunk $Top)
        added   = (Take-Top $added $Top)
        removed = (Take-Top $removed $Top)
    }
}

function Add-ChangeSection([System.Text.StringBuilder]$Sb, [string]$Title, $Rows, [bool]$Grew) {
    [void]$Sb.Append('<section class="chg"><h2>' + (Escape-Html $Title) + '</h2>')
    $count = 0
    if ($null -ne $Rows) { $count = @($Rows).Count }
    if ($count -eq 0) {
        [void]$Sb.Append('<p class="hint">None.</p></section>')
        return
    }
    $max = [int64]1
    foreach ($row in $Rows) {
        $size = [int64][Math]::Abs([int64]$row.deltaBytes)
        if ($size -gt $max) { $max = $size }
    }
    $tone = 'down'
    if ($Grew) { $tone = 'up' }
    foreach ($row in $Rows) {
        $delta = [int64]$row.deltaBytes
        $width = [int64]([Math]::Abs($delta) * 100 / $max)
        if ($width -lt 2) { $width = 2 }
        [void]$Sb.Append('<div style="margin-bottom:14px"><div class="row"><span class="path" title="' + (Escape-Html ([string]$row.path)) + '">' + (Escape-Html ([string]$row.path)) + '</span><span class="mono ' + $tone + '">' + (Escape-Html (Format-Signed $delta)) + '</span></div>')
        [void]$Sb.Append('<div class="bar"><i class="' + $tone + '" style="width:' + $width + '%"></i></div><div class="hint mono">' + (Escape-Html (Format-Byte ([int64]$row.beforeBytes))) + ' &#8594; ' + (Escape-Html (Format-Byte ([int64]$row.afterBytes))) + '</div></div>')
    }
    [void]$Sb.Append('</section>')
}

function Write-CompareHtml([string]$Target, [string]$Heading, $Snaps, $Steps, $Overall) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>')
    [void]$sb.Append((Escape-Html $Heading))
    [void]$sb.Append('</title><style>')
    [void]$sb.Append(':root{--bg:#10120e;--surface:#1a1d17;--surface2:#23281f;--line:#34392e;--fg:#ebe7dc;--muted:#a39e91;--faint:#746f64;--danger:#d4654a}')
    [void]$sb.Append('*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.4 Segoe UI,sans-serif}.wrap{max-width:80rem;margin:0 auto;padding:16px}')
    [void]$sb.Append('.kicker{font-family:Consolas,monospace;font-size:12px;letter-spacing:.04em;color:#e0a23a;margin:0}h1{font-size:22px;font-weight:500;margin:2px 0 16px}')
    [void]$sb.Append('table{width:100%;border-collapse:collapse;font-size:14px}th,td{text-align:left;padding:8px;border-bottom:1px solid var(--line)}th{color:var(--muted);font-weight:500}')
    [void]$sb.Append('.step{margin-top:28px;padding-top:8px;border-top:1px solid var(--line)}.chg{margin-top:22px}.chg h2{font-size:16px;font-weight:500;margin:0 0 10px}')
    [void]$sb.Append('.row{display:flex;justify-content:space-between;gap:12px}.path{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}')
    [void]$sb.Append('.mono{font-family:Consolas,monospace}.up{color:var(--danger)}.down{color:#8aa56e}.bar{height:8px;background:var(--surface2);border-radius:99px;overflow:hidden;margin-top:4px}.bar i{display:block;height:100%}.bar i.up{background:var(--danger)}.bar i.down{background:#8aa56e}')
    [void]$sb.Append('.hint{color:var(--muted);font-size:12px}.warn{color:#e0a23a}')
    [void]$sb.Append('</style></head><body><div class="wrap"><p class="kicker">DISK USAGE COMPARE</p><h1>')
    [void]$sb.Append((Escape-Html $Heading))
    [void]$sb.Append('</h1>')
    $anyPartial = $false
    foreach ($snap in $Snaps) { if ($snap.Partial) { $anyPartial = $true } }
    if ($anyPartial) {
        [void]$sb.Append('<p class="warn">One or more snapshots are only the top folders or top files. Added and removed rows from those files can be incomplete. Prefer folders-*.csv.</p>')
    }
    [void]$sb.Append('<table><thead><tr><th>#</th><th>When</th><th>File</th><th>Size</th><th>Change</th></tr></thead><tbody>')
    $previous = [int64]0
    $index = 0
    foreach ($snap in $Snaps) {
        $index++
        $deltaText = ''
        if ($index -gt 1) { $deltaText = Format-Signed ([int64]$snap.TotalBytes - $previous) }
        $previous = [int64]$snap.TotalBytes
        [void]$sb.Append('<tr><td>' + $index + '</td><td class="mono">' + (Escape-Html $snap.When) + '</td><td>' + (Escape-Html $snap.Label) + '</td><td class="mono">' + (Escape-Html (Format-Byte ([int64]$snap.TotalBytes))) + '</td><td class="mono">' + (Escape-Html $deltaText) + '</td></tr>')
    }
    [void]$sb.Append('</tbody></table>')
    $shown = New-Object System.Collections.Generic.List[object]
    foreach ($step in $Steps) { [void]$shown.Add($step) }
    if ($null -ne $Overall -and $Snaps.Count -gt 2) { [void]$shown.Add($Overall) }
    $stepNo = 0
    foreach ($step in $shown) {
        $stepNo++
        $title = $step.from + '  ->  ' + $step.to
        if ($stepNo -gt $Steps.Count) { $title = 'Overall: ' + $title }
        elseif ($Steps.Count -gt 1) { $title = 'Step ' + $stepNo + ': ' + $title }
        [void]$sb.Append('<div class="step"><h2>' + (Escape-Html $title) + '</h2>')
        [void]$sb.Append('<p class="hint">' + (Escape-Html (Format-Byte ([int64]$step.before.TotalBytes))) + ' &#8594; ' + (Escape-Html (Format-Byte ([int64]$step.after.TotalBytes))) + ' (' + (Escape-Html (Format-Signed ([int64]$step.after.TotalBytes - [int64]$step.before.TotalBytes))) + ')</p>')
        Add-ChangeSection $sb 'Grew' $step.grew $true
        Add-ChangeSection $sb 'Shrank' $step.shrunk $false
        Add-ChangeSection $sb 'Added' $step.added $true
        Add-ChangeSection $sb 'Removed' $step.removed $false
        [void]$sb.Append('</div>')
    }
    [void]$sb.Append('</div></body></html>')
    $utf8Bom = New-Object System.Text.UTF8Encoding $true
    [System.IO.File]::WriteAllText($Target, $sb.ToString(), $utf8Bom)
}

function Write-ChangeCsv([string]$Target, $Rows) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($row in @($Rows)) {
        if ($null -eq $row) { continue }
        [void]$list.Add([PSCustomObject]@{
            path        = $row.path
            name        = $row.name
            beforeBytes = $row.beforeBytes
            afterBytes  = $row.afterBytes
            deltaBytes  = $row.deltaBytes
        })
    }
    if ($list.Count -eq 0) {
        [System.IO.File]::WriteAllText($Target, "path,name,beforeBytes,afterBytes,deltaBytes`r`n", (New-Object System.Text.UTF8Encoding $true))
        return
    }
    $list | Export-Csv -LiteralPath $Target -NoTypeInformation -Encoding UTF8
}

function Convert-Step($Step) {
    return [PSCustomObject]@{
        from        = $Step.from
        to          = $Step.to
        beforeBytes = [int64]$Step.before.TotalBytes
        afterBytes  = [int64]$Step.after.TotalBytes
        grew        = @($Step.grew)
        shrunk      = @($Step.shrunk)
        added       = @($Step.added)
        removed     = @($Step.removed)
    }
}

function Write-CompareSet($Snaps, [string]$Prefix, [string]$Heading) {
    $ordered = @($Snaps | Sort-Object Stamp)
    if ($ordered.Count -lt 2) { throw "Need at least two $Prefix snapshots." }
    Write-Note ("Comparing {0} snapshots" -f $ordered.Count)
    $kinds = @($ordered | Select-Object -ExpandProperty Kind -Unique)
    if ($kinds.Count -ne 1) { throw 'Do not mix folder snapshots and file snapshots in one compare.' }
    $steps = New-Object System.Collections.Generic.List[object]
    for ($i = 1; $i -lt $ordered.Count; $i++) {
        [void]$steps.Add((Get-ChangeSet $ordered[$i - 1] $ordered[$i]))
    }
    $overall = $steps[$steps.Count - 1]
    if ($ordered.Count -gt 2) { $overall = Get-ChangeSet $ordered[0] $ordered[$ordered.Count - 1] }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $htmlPath = Join-Path $OutDir ($Prefix + '.html')
    $jsonPath = Join-Path $OutDir ($Prefix + '.json')
    Write-CompareHtml $htmlPath $Heading $ordered $steps $overall
    [System.IO.File]::Copy($htmlPath, (Join-Path $OutDir ($Prefix + '-' + $stamp + '.html')), $true)
    $payload = [ordered]@{
        kind        = 'compare'
        tool        = 'disk-usage-and-duplicates.compare'
        generatedAt = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')
        snapshots   = @($ordered | ForEach-Object {
            [PSCustomObject]@{ when = $_.When; file = $_.Label; logicalBytes = $_.TotalBytes; partial = $_.Partial }
        })
        steps       = @(foreach ($step in $steps) { Convert-Step $step })
        overall     = (Convert-Step $overall)
    }
    $json = $payload | ConvertTo-Json -Depth 6
    $utf8 = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($jsonPath, $json, $utf8)
    [System.IO.File]::WriteAllText((Join-Path $OutDir ($Prefix + '-' + $stamp + '.json')), $json, $utf8)
    $bundle = New-Object System.Collections.Generic.List[object]
    foreach ($step in $steps) { [void]$bundle.Add($step) }
    if ($ordered.Count -gt 2) { [void]$bundle.Add($overall) }
    $n = 0
    foreach ($step in $bundle) {
        $n++
        $tag = 'step-' + $n.ToString('00')
        if ($n -gt $steps.Count) { $tag = 'overall' }
        Write-ChangeCsv (Join-Path $OutDir ($Prefix + '-' + $tag + '-grew.csv')) $step.grew
        Write-ChangeCsv (Join-Path $OutDir ($Prefix + '-' + $tag + '-shrunk.csv')) $step.shrunk
        Write-ChangeCsv (Join-Path $OutDir ($Prefix + '-' + $tag + '-added.csv')) $step.added
        Write-ChangeCsv (Join-Path $OutDir ($Prefix + '-' + $tag + '-removed.csv')) $step.removed
        Write-Note ("{0} {1} -> {2}: grew {3}, shrank {4}, added {5}, removed {6}." -f $Prefix, $step.from, $step.to, @($step.grew).Count, @($step.shrunk).Count, @($step.added).Count, @($step.removed).Count)
    }
    Write-Note ("Wrote {0}" -f $htmlPath)
}

function Resolve-SnapshotFiles([string[]]$Inputs, [string]$Filter) {
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($item in $Inputs) {
        if ([string]::IsNullOrWhiteSpace($item)) { continue }
        if (-not (Test-Path -LiteralPath $item)) { throw "Path not found: $item" }
        if (Test-Path -LiteralPath $item -PathType Container) {
            foreach ($hit in @(Get-ChildItem -LiteralPath $item -Filter $Filter -File)) {
                [void]$found.Add($hit.FullName)
            }
        } else {
            [void]$found.Add((Resolve-Path -LiteralPath $item).Path)
        }
    }
    return @($found)
}

[void][System.IO.Directory]::CreateDirectory($OutDir)
$utf8Log = New-Object System.Text.UTF8Encoding $false
$script:LogWriter = New-Object System.IO.StreamWriter ((Join-Path $OutDir 'compare-disk-usage.log'), $true, $utf8Log)
$script:LogWriter.AutoFlush = $true

try {
    Write-Note 'Compare started.'
    $flat = New-Object System.Collections.Generic.List[string]
    foreach ($item in @($Snapshot)) {
        if ([string]::IsNullOrWhiteSpace($item)) { continue }
        foreach ($part in ($item -split ',')) {
            $part = $part.Trim().Trim('"').Trim("'")
            if (-not [string]::IsNullOrWhiteSpace($part)) { [void]$flat.Add($part) }
        }
    }
    if ($flat.Count -eq 0) { throw 'Pass at least two snapshot files, or a folder that contains them.' }
    $Snapshot = $flat.ToArray()
    $explicit = $false
    foreach ($item in $Snapshot) {
        if (-not (Test-Path -LiteralPath $item)) { throw "Path not found: $item" }
        if (-not (Test-Path -LiteralPath $item -PathType Container)) { $explicit = $true }
    }
    if ($explicit) {
        foreach ($item in $Snapshot) {
            if (Test-Path -LiteralPath $item -PathType Container) {
                throw 'Pass snapshot files or a report folder, not both.'
            }
        }
        $paths = Resolve-SnapshotFiles $Snapshot '*'
        $snaps = New-Object System.Collections.Generic.List[object]
        foreach ($path in $paths) { [void]$snaps.Add((Read-Snapshot $path)) }
        if ($snaps.Count -lt 2) { throw 'Pass at least two snapshot files, or a folder that contains them.' }
        $kind = $snaps[0].Kind
        foreach ($snap in $snaps) {
            if ($snap.Kind -ne $kind) { throw 'Do not mix folder snapshots and file snapshots in one compare.' }
        }
        $prefix = 'compare-folders'
        $heading = 'Folder compare'
        if ($kind -eq 'file') { $prefix = 'compare-files'; $heading = 'File compare' }
        Write-CompareSet $snaps $prefix $heading
    } else {
        $folderFiles = Resolve-SnapshotFiles $Snapshot 'folders-*.csv'
        if ($folderFiles.Count -lt 2) { $folderFiles = Resolve-SnapshotFiles $Snapshot 'top-folders-*.csv' }
        $fileFiles = Resolve-SnapshotFiles $Snapshot 'largest-files-*.csv'
        if ($folderFiles.Count -lt 2 -and $fileFiles.Count -lt 2) {
            throw 'The folder needs at least two folders-*.csv or two largest-files-*.csv snapshots.'
        }
        if ($folderFiles.Count -ge 2) {
            $snaps = New-Object System.Collections.Generic.List[object]
            foreach ($path in $folderFiles) { [void]$snaps.Add((Read-Snapshot $path)) }
            Write-CompareSet $snaps 'compare-folders' 'Folder compare'
        }
        if ($fileFiles.Count -ge 2) {
            $snaps = New-Object System.Collections.Generic.List[object]
            foreach ($path in $fileFiles) { [void]$snaps.Add((Read-Snapshot $path)) }
            Write-CompareSet $snaps 'compare-files' 'File compare'
        }
    }
} catch {
    Write-Note $_.Exception.Message
    exit 1
} finally {
    if ($null -ne $script:LogWriter) {
        $script:LogWriter.Dispose()
        $script:LogWriter = $null
    }
}
exit 0
