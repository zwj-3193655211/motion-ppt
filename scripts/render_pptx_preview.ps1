param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [Parameter(Mandatory = $true)][string]$Pdf,
    [int]$Width = 1920,
    [int]$Height = 1080
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

$ppt = $null
$pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.DisplayAlerts = 1
    $pres = $ppt.Presentations.Open($Pptx, -1, 0, 0)
    $pres.SaveCopyAs($Pdf, 32)
    $pres.Export($OutDir, "PNG", $Width, $Height)
    [pscustomobject]@{
        Slides = $pres.Slides.Count
        Pdf = (Resolve-Path -LiteralPath $Pdf).Path
        PngCount = (Get-ChildItem -LiteralPath $OutDir -Filter "*.PNG" -File).Count
    } | ConvertTo-Json
}
finally {
    if ($pres) {
        try { $pres.Close() } catch {}
    }
    if ($ppt) {
        try {
            if ($ppt.Presentations.Count -eq 0) {
                $ppt.Quit()
            }
        } catch {}
    }
}
