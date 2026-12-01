<#
.SYNOPSIS
Checks slide transitions and animation timing in desktop PowerPoint on Windows.

.PARAMETER ExpectedCounts
One MainSequence.Count value per slide, in slide order. Defaults to the bundled
templates' 34 entrance effects across 10 slides.

.PARAMETER ExpectedEntryEffects
One numeric PowerPoint PpEntryEffect value per slide, in slide order.

.PARAMETER Preset
Expected animation preset. If omitted, it is inferred from the saved effect node type.

.EXAMPLE
.\tools\ppt_open_check.ps1 -Path .\presenter.pptx -Preset presenter -ExpectedCounts 0,9,0,2,0,8,6,0,9,0 -ExpectedEntryEffects 3849,3849,3855,3849,3855,3849,3849,3855,3849,3849

.EXAMPLE
.\tools\ppt_open_check.ps1 -Path .\standard.pptx -Preset standard -ExpectedCounts 0,9,0,2,0,8,6,0,9,0 -ExpectedEntryEffects 3849,3849,3849,3849,3849,3849,3849,3849,3849,3849
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string]$Path,

    [ValidateRange(0, [int]::MaxValue)]
    [int[]]$ExpectedCounts = @(0, 9, 0, 2, 0, 8, 6, 0, 9, 0),

    [Parameter(Mandatory = $true)]
    [int[]]$ExpectedEntryEffects,

    [ValidateSet('standard', 'presenter')]
    [string]$Preset
)

$ErrorActionPreference = 'Stop'
$application = $null
$presentation = $null
$roundTripPath = $null
$exitCode = 0

function Assert-SavedTiming {
    param([string]$SavedPath, [string]$ExpectedPreset, [int]$ExpectedTotal)

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($SavedPath)
    $effectTotal = 0
    try {
        foreach ($entry in $archive.Entries) {
            if ($entry.FullName -notmatch '^ppt/slides/slide\d+\.xml$') {
                continue
            }
            $stream = $entry.Open()
            try {
                $xml = New-Object System.Xml.XmlDocument
                $xml.Load($stream)
            }
            finally {
                $stream.Dispose()
            }
            $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
            $ns.AddNamespace('p', $xml.DocumentElement.NamespaceURI)
            $effects = $xml.SelectNodes('/p:sld/p:timing//p:cTn[@presetID]', $ns)
            if ($effects.Count -eq 0) {
                continue
            }
            $effectTotal += $effects.Count
            $automatic = $ExpectedPreset -eq 'standard' -or
                (-not $ExpectedPreset -and $effects[0].GetAttribute('nodeType') -eq 'afterEffect')
            $firstNodeType = if ($automatic) { 'afterEffect' } else { 'clickEffect' }
            $groups = $xml.SelectNodes("//p:cTn[@nodeType='mainSeq']/p:childTnLst/p:par/p:cTn/p:childTnLst/p:par/p:cTn", $ns)
            $groupedEffects = 0
            for ($k = 0; $k -lt $groups.Count; $k++) {
                $wrapper = $groups[$k]
                $delay = if ($automatic) { 500 * $k } else { 0 }
                $condition = $wrapper.SelectSingleNode('p:stCondLst/p:cond', $ns)
                if ($null -eq $condition -or $condition.GetAttribute('delay') -ne [string]$delay) {
                    throw "$($entry.FullName), group $k after SaveAs. Expected wrapper delay $delay ms."
                }
                $members = $wrapper.SelectNodes('p:childTnLst/p:par/p:cTn[@presetID]', $ns)
                if ($members.Count -eq 0 -or $members[0].GetAttribute('nodeType') -ne $firstNodeType) {
                    throw "$($entry.FullName), group $k after SaveAs. Expected first effect node type $firstNodeType."
                }
                for ($j = 1; $j -lt $members.Count; $j++) {
                    if ($members[$j].GetAttribute('nodeType') -ne 'withEffect') {
                        throw "$($entry.FullName), group $k after SaveAs. Expected subsequent effect node type withEffect."
                    }
                }
                $groupedEffects += $members.Count
            }
            if ($groupedEffects -ne $effects.Count) {
                throw "$($entry.FullName) has effects outside the expected group wrappers after SaveAs."
            }
            foreach ($effect in $effects) {
                $condition = $effect.SelectSingleNode('p:stCondLst/p:cond', $ns)
                if ($null -eq $condition -or $condition.GetAttribute('delay') -ne '0') {
                    throw "$($entry.FullName), effect $($effect.GetAttribute('id')) after SaveAs. Expected zero delay."
                }
            }
        }
    }
    finally {
        $archive.Dispose()
    }
    if ($effectTotal -ne $ExpectedTotal) {
        throw "SaveAs XML contains $effectTotal effects. Expected $ExpectedTotal."
    }
}

try {
    $file = Get-Item -LiteralPath $Path
    if ($file -isnot [System.IO.FileInfo]) {
        throw "Expected a presentation file at '$Path'."
    }

    $powerPointWasRunning = $null -ne (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue)
    $application = New-Object -ComObject PowerPoint.Application
    $presentations = $application.Presentations
    for ($i = 1; $i -le $presentations.Count; $i++) {
        if ($presentations.Item($i).FullName -eq $file.FullName) {
            throw "Close '$($file.FullName)' in PowerPoint before checking it."
        }
    }

    # ReadOnly=msoTrue, Untitled=msoFalse, WithWindow=msoFalse.
    $presentation = $presentations.Open($file.FullName, -1, 0, 0)
    $slides = $presentation.Slides
    $slideCount = [int]$slides.Count
    if ($ExpectedCounts.Count -ne $slideCount -or $ExpectedEntryEffects.Count -ne $slideCount) {
        throw "Expected one count and one EntryEffect per slide ($slideCount slides)."
    }

    $total = 0
    $rows = for ($i = 1; $i -le $slideCount; $i++) {
        $slide = $slides.Item($i)
        $sequence = $slide.TimeLine.MainSequence
        $count = [int]$sequence.Count
        $effect = [int]$slide.SlideShowTransition.EntryEffect
        $total += $count

        $zeroDelays = $true
        for ($j = 1; $j -le $count; $j++) {
            if ($sequence.Item($j).Timing.TriggerDelayTime -ne 0) {
                $zeroDelays = $false
            }
        }
        $wantCount = $ExpectedCounts[$i - 1]
        $wantEffect = $ExpectedEntryEffects[$i - 1]
        $match = $count -eq $wantCount -and $effect -eq $wantEffect -and $zeroDelays
        if (-not $match) {
            $exitCode = 1
        }
        [pscustomobject]@{
            Slide               = $i
            MainSequenceCount   = $count
            ExpectedCount       = $wantCount
            EntryEffect         = $effect
            ExpectedEntryEffect = $wantEffect
            ZeroTriggerDelays   = $zeroDelays
            Match               = $match
        }
    }
    $rows | Format-Table -AutoSize | Out-Host
    Write-Host "Total MainSequence.Count = $total"

    $roundTripPath = Join-Path ([IO.Path]::GetTempPath()) ("slidegen-" + [guid]::NewGuid() + ".pptx")
    # ppSaveAsOpenXMLPresentation = 24.
    $presentation.SaveAs($roundTripPath, 24)
    Assert-SavedTiming $roundTripPath $Preset (($ExpectedCounts | Measure-Object -Sum).Sum)
    Write-Host "SaveAs XML timing verified"
}
catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    $exitCode = 1
}
finally {
    try {
        if ($null -ne $presentation) {
            $presentation.Close()
        }
        if ($null -ne $application -and -not $powerPointWasRunning -and
            $application.Presentations.Count -eq 0) {
            $application.Quit()
        }
    }
    catch {
        [Console]::Error.WriteLine($_.Exception.Message)
        $exitCode = 1
    }
    if ($null -ne $roundTripPath -and (Test-Path -LiteralPath $roundTripPath)) {
        Remove-Item -LiteralPath $roundTripPath
    }
}

exit $exitCode
