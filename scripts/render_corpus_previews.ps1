param(
    [string]$Corpus = "references/animation-library/corpus",
    [string]$OutDir = "out/animation-corpus-previews",
    [string[]]$FileIds,
    [int]$Width = 960,
    [int]$Height = 540,
    [switch]$Force
)

$ErrorActionPreference = "Stop"
$skillRoot = Split-Path -Parent $PSScriptRoot
$corpusPath = Join-Path $skillRoot $Corpus
$outRoot = Join-Path $skillRoot $OutDir
$outRootFull = [System.IO.Path]::GetFullPath($outRoot)
$filesPath = Join-Path $corpusPath "files.jsonl"
New-Item -ItemType Directory -Force -Path $outRoot | Out-Null

$files = Get-Content -LiteralPath $filesPath -Encoding UTF8 | ForEach-Object {
    $_ | ConvertFrom-Json
}
$selected = $files | Where-Object {
    $_.parse_status -eq "parsed" -and
    $_.kind -eq "animation-sample" -and
    -not $_.duplicate_of -and
    ($FileIds.Count -eq 0 -or $FileIds -contains $_.file_id)
}

$ppt = $null
$results = @()
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.DisplayAlerts = 1
    foreach ($file in $selected) {
        $source = Join-Path $skillRoot $file.path
        $target = Join-Path $outRoot $file.file_id
        $targetFull = [System.IO.Path]::GetFullPath($target)
        $prefix = $outRootFull.TrimEnd([System.IO.Path]::DirectorySeparatorChar) + [System.IO.Path]::DirectorySeparatorChar
        if (-not $targetFull.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "Refusing to render outside the preview root: $targetFull"
        }
        $existing = @()
        if (Test-Path -LiteralPath $target) {
            $existing = @(Get-ChildItem -LiteralPath $target -Filter "*.PNG" -File)
        }
        if (-not $Force -and $existing.Count -eq [int]$file.slide_count) {
            $results += [pscustomobject]@{
                file_id = $file.file_id
                path = $file.path
                slides = [int]$file.slide_count
                png_count = $existing.Count
                status = "cached"
                error = $null
            }
            continue
        }
        if (Test-Path -LiteralPath $target) {
            Remove-Item -LiteralPath $target -Recurse -Force
        }
        New-Item -ItemType Directory -Force -Path $target | Out-Null
        $presentation = $null
        try {
            $presentation = $ppt.Presentations.Open($source, -1, 0, 0)
            $presentation.Export($target, "PNG", $Width, $Height)
            $count = @(Get-ChildItem -LiteralPath $target -Filter "*.PNG" -File).Count
            $results += [pscustomobject]@{
                file_id = $file.file_id
                path = $file.path
                slides = [int]$file.slide_count
                png_count = $count
                status = if ($count -eq [int]$file.slide_count) { "rendered" } else { "count-mismatch" }
                error = $null
            }
        }
        catch {
            $results += [pscustomobject]@{
                file_id = $file.file_id
                path = $file.path
                slides = [int]$file.slide_count
                png_count = @(Get-ChildItem -LiteralPath $target -Filter "*.PNG" -File -ErrorAction SilentlyContinue).Count
                status = "failed"
                error = $_.Exception.Message
            }
        }
        finally {
            if ($null -ne $presentation) {
                try { $presentation.Close() } catch {}
                [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($presentation) | Out-Null
            }
        }
    }
}
finally {
    if ($null -ne $ppt) {
        try {
            if ($ppt.Presentations.Count -eq 0) {
                $ppt.Quit()
            }
        }
        catch {}
        [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ppt) | Out-Null
    }
}

$manifestPath = Join-Path $outRoot "manifest.json"
$results | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $manifestPath -Encoding UTF8
$results | Select-Object file_id, slides, png_count, status, error | Format-Table -AutoSize
Write-Output $manifestPath
