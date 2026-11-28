param(
    [Parameter(Mandatory = $true)]
    [string]$PptxPath,
    [string]$PdfPath = "",
    [string]$QaPngDir = ""
)

$ErrorActionPreference = "Stop"

# Constantes oficiales de PowerPoint / Office MsoAnimEffect & Trigger
$ppEffectFadeSmoothly = 3849
$msoAnimateLevelNone = 0
$msoAnimTriggerOnPageClick = 1
$msoAnimTriggerWithPrevious = 2
$msoAnimDirectionRight = 2

$effectMap = @{
    "fade"   = 10   # msoAnimEffectFade
    "wipe"   = 22   # msoAnimEffectWipe
    "ascend" = 39   # msoAnimEffectAscend
    "zoom"   = 53   # msoAnimEffectZoom
}

$groupOrder = @{
    "auto" = 0
    "c1"   = 1
    "c2"   = 2
}

$ppt = $null
$pres = $null
$existingCount = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count

try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $pres = $ppt.Presentations.Open($PptxPath, $false, $false, $false)

    foreach ($slide in $pres.Slides) {
        # Transición suave entre diapositivas
        $slide.SlideShowTransition.EntryEffect = $ppEffectFadeSmoothly
        $slide.SlideShowTransition.Duration = 0.55
        $slide.SlideShowTransition.AdvanceOnClick = -1

        # Limpiar secuencia previa si existiera
        $mainSeq = $slide.TimeLine.MainSequence
        while ($mainSeq.Count -gt 0) {
            $mainSeq.Item(1).Delete()
        }

        # Recolectar y ordenar formas etiquetadas como anim|<grupo>|<paso>|<efecto>|<delay_ms>|<seq>
        $items = @()
        foreach ($shp in $slide.Shapes) {
            if ($shp.Name -like "anim|*") {
                $parts = $shp.Name -split "\|"
                if ($parts.Length -ge 6) {
                    $grp = $parts[1]
                    $items += [PSCustomObject]@{
                        Shape      = $shp
                        Group      = $grp
                        GroupRank  = [int]$groupOrder[$grp]
                        Step       = [int]$parts[2]
                        EffectName = $parts[3]
                        DelaySec   = ([double]$parts[4]) / 1000.0
                        Seq        = [int]$parts[5]
                    }
                }
            }
        }

        $sorted = $items | Sort-Object GroupRank, Step, Seq
        $startedClickGroups = @{}

        foreach ($it in $sorted) {
            $effectId = $effectMap[$it.EffectName]
            if ($it.Group -eq "auto") {
                $trigger = $msoAnimTriggerWithPrevious
                $delay = $it.DelaySec
            } elseif (-not $startedClickGroups.ContainsKey($it.Group)) {
                $startedClickGroups[$it.Group] = $true
                $trigger = $msoAnimTriggerOnPageClick
                $delay = 0.0
            } else {
                $trigger = $msoAnimTriggerWithPrevious
                $delay = $it.DelaySec
            }

            $eff = $mainSeq.AddEffect($it.Shape, $effectId, $msoAnimateLevelNone, $trigger)
            $eff.Timing.Duration = 0.45
            $eff.Timing.TriggerDelayTime = $delay

            if ($it.EffectName -eq "wipe") {
                try {
                    $eff.EffectParameters.Direction = $msoAnimDirectionRight
                } catch {
                    # Ignorar si la forma específica no admite dirección personalizada
                }
            }
        }

        Write-Host ("Slide {0}: animations={1}, transition=FadeSmoothly(0.55s)" -f $slide.SlideIndex, $mainSeq.Count)
    }

    $pres.Save()

    if ($PdfPath -ne "") {
        $pres.SaveAs($PdfPath, 32)
        Write-Host "PDF exported: $PdfPath"
    }
    if ($QaPngDir -ne "") {
        if (Test-Path $QaPngDir) {
            Remove-Item -Recurse -Force $QaPngDir
        }
        New-Item -ItemType Directory -Force -Path $QaPngDir | Out-Null
        $pres.SaveAs($QaPngDir, 18)
        Write-Host "QA PNGs exported: $QaPngDir"
    }
}
finally {
    if ($pres -ne $null) {
        $pres.Close()
    }
    if ($ppt -ne $null) {
        if ($existingCount -eq 0 -and $ppt.Presentations.Count -eq 0) {
            $ppt.Quit()
        }
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
    }
}
