# Read-only. Supply one live Visio Page and top-level shape IDs in reading order.
[CmdletBinding()]
param(
    [Parameter(Mandatory)] $Page,
    [Parameter(Mandatory)] [int[]] $ShapeId,
    [ValidateSet('Row','Column')] [string] $Layout = 'Row'
)
$ErrorActionPreference = 'Stop'
if ($ShapeId.Count -lt 2 -or @($ShapeId | Sort-Object -Unique).Count -ne $ShapeId.Count) {
    throw 'Supply at least two different IDs.'
}

# ResultIU is in drawing inches. Report physical millimetres on the Visio page.
$paper = [double]$Page.PageSheet.CellsU('PageScale').ResultIU
$drawing = [double]$Page.PageSheet.CellsU('DrawingScale').ResultIU
if ($drawing -le 0 -or $paper -le 0) { throw 'Invalid page scale.' }
$mm = 25.4 * $paper / $drawing
$byId = @{}
foreach ($item in $Page.Shapes) {
    $byId[[int]$item.ID] = $item
}
$boxes = foreach ($id in $ShapeId) {
    $s = $byId[$id]
    if ($null -eq $s) { throw "Missing top-level shape $id on this page." }
    if ($s.OneD -or [math]::Abs([double]$s.CellsU('Angle').ResultIU) -gt 1e-8 -or
        $s.CellsU('FlipX').ResultIU -or $s.CellsU('FlipY').ResultIU) {
        throw "Shape $id must be 2-D, unrotated and unflipped."
    }
    $w = $mm * $s.CellsU('Width').ResultIU
    $h = $mm * $s.CellsU('Height').ResultIU
    $x = $mm * ($s.CellsU('PinX').ResultIU - $s.CellsU('LocPinX').ResultIU) + $w / 2
    $y = $mm * ($s.CellsU('PinY').ResultIU - $s.CellsU('LocPinY').ResultIU) + $h / 2
    [pscustomobject]@{ Id=$id; Name=$s.NameU; X=$x; Y=$y; W=$w; H=$h }
}

$prev = $null
foreach ($box in $boxes) {
    $gap = $null
    if ($Layout -eq 'Row') {
        $offset = $box.Y - $boxes[0].Y
        if ($prev) { $gap = $box.X - $prev.X - ($prev.W + $box.W) / 2 }
    } else {
        $offset = $box.X - $boxes[0].X
        if ($prev) { $gap = $prev.Y - $box.Y - ($prev.H + $box.H) / 2 }
    }
    [pscustomobject]@{
        Id=$box.Id; Name=$box.Name; Layout=$Layout
        CenterXmm=[math]::Round($box.X, 3); CenterYmm=[math]::Round($box.Y, 3)
        WidthMm=[math]::Round($box.W, 3); HeightMm=[math]::Round($box.H, 3)
        OffsetMm=[math]::Round($offset, 3)
        GapMm=if ($null -ne $gap) { [math]::Round($gap, 3) } else { $null }
    }
    $prev = $box
}
