# Windows + desktop Visio. Only this hidden test document is discarded.
$ErrorActionPreference = 'Stop'
$audit = Join-Path $PSScriptRoot '../skills/visio-automation/scripts/audit-figure-alignment.ps1'
$app = New-Object -ComObject Visio.InvisibleApp
if ($app.Documents.Count -ne 0) { throw 'Expected a fresh instance.' }
$doc = $null
try {
    $doc = $app.Documents.Add('')
    $page = $doc.Pages.Item(1)
    $ids = foreach ($i in 0,1,2) {
        $x = 20 + 20 * $i
        $y = @(2.977,3.222,3.182)[$i]
        $s = $page.DrawRectangle(($x-5)/25.4,($y-2)/25.4,($x+5)/25.4,($y+2)/25.4)
        [int]$s.ID
    }
    $top = $page.DrawRectangle(16/25.4,12/25.4,26/25.4,16/25.4)
    $top.CellsU('LocPinX').FormulaU = '0 mm'
    $top.CellsU('PinX').FormulaU = '16 mm'
    $doc.Saved = $true
    $row = @(& $audit -Page $page -ShapeId $ids)
    if ($row.Count -ne 3 -or $row[1].OffsetMm -ne 0.245 -or $row[2].OffsetMm -ne 0.205 -or
        $row[1].GapMm -ne 10 -or $null -ne $row[0].GapMm) { throw 'Row measurement failed.' }
    $pair = @($top.ID, $ids[0])
    $col = @(& $audit -Page $page -ShapeId $pair -Layout Column)
    if ($col[1].OffsetMm -ne -1 -or $col[1].GapMm -ne 7.023) { throw 'Column measurement failed.' }
    if (!$doc.Saved) { throw 'Inspection modified the drawing.' }

    $top.CellsU('Angle').FormulaU = '12 deg'
    try {
        & $audit -Page $page -ShapeId $pair
        throw 'Accepted rotated shape.'
    } catch {
        if ($_.Exception.Message -notlike '*unrotated*') { throw }
    }
    'Visio alignment checks passed.'
} finally {
    if ($doc) { $doc.Saved = $true; $doc.Close() }
    if ($app.Documents.Count -eq 0) { $app.Quit() }
}
