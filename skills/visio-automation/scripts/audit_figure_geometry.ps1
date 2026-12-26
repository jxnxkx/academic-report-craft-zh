# Read a Get-VisioNativeSnapshot object, including one restored with ConvertFrom-Json.
# One call selects one page and one cohort. No COM, file access or repairs.
[CmdletBinding()]
param(
  [Parameter(Mandatory)] [ValidateNotNull()] $Snapshot,
  [Parameter(Mandatory)] [ValidateNotNullOrEmpty()] [string] $PageName,
  [Parameter(Mandatory)] [ValidateNotNullOrEmpty()] [ValidateRange(1,2147483647)] [int[]] $ShapeIds,
  [switch] $CompareStyle
)

$ErrorActionPreference = 'Stop'
# Permit absent ShapeSheet cells even when the caller uses strict property checks.
Set-StrictMode -Version 1.0

function Get-SnapshotLength {
  param($Cell, [double] $Scale = 1)
  $n = $Cell.resultIU
  if ($n -is [double] -or $n -is [int] -or $n -is [long] -or $n -is [decimal] -or $n -is [single]) {
    $value = [double]$n * $Scale
    if (-not ([double]::IsNaN($value) -or [double]::IsInfinity($value))) { return $value }
  }
  return $null
}

$pages = @($Snapshot.pages | Where-Object { $_.nameU -eq $PageName -or $_.name -eq $PageName })
if ($pages.Count -ne 1) { throw "Expected one page named '$PageName', found $($pages.Count)." }
$page = $pages[0]
$seen = @{}
$selected = foreach ($id in $ShapeIds) {
  if ($seen.ContainsKey($id)) { throw "Duplicate requested shape ID $id." }
  $seen[$id] = $true
  $items = @($page.shapes | Where-Object { $_.id -eq $id })
  if ($items.Count -ne 1) { throw "Expected one shape with ID $id on '$PageName', found $($items.Count)." }
  if ($items[0].oneD -isnot [bool]) { throw "Shape $id has no valid oneD flag." }
  $items[0]
}

$reference = @($selected)[0]
foreach ($shape in $selected) {
  $cells = $shape.cells
  $grouped = if ($shape.path -and $shape.nameU) { $shape.path -cne $shape.nameU }
  $row = [ordered]@{
    PageNameU = $page.nameU
    Id = $shape.id
    NameU = $shape.nameU
    Path = $shape.path
    Grouped = $grouped
    OneD = $shape.oneD
    Text = $shape.text
    FontFormula = $cells.'Char.Font'.formulaU
    SizeFormula = $cells.'Char.Size'.formulaU
    SizePt = Get-SnapshotLength $cells.'Char.Size' 72
    TextColorFormula = $cells.'Char.Color'.formulaU
    LineColorFormula = $cells.LineColor.formulaU
    LineWeightFormula = $cells.LineWeight.formulaU
    LineWeightPt = Get-SnapshotLength $cells.LineWeight 72
    BeginXIn = $null
    BeginYIn = $null
    EndXIn = $null
    EndYIn = $null
    HorizontalErrorIn = $null
    VerticalErrorIn = $null
    BeginGlue = $null
    EndGlue = $null
    EndpointsGlued = $null
  }

  if ($shape.oneD) {
    $row.BeginXIn = Get-SnapshotLength $cells.BeginX
    $row.BeginYIn = Get-SnapshotLength $cells.BeginY
    $row.EndXIn = Get-SnapshotLength $cells.EndX
    $row.EndYIn = Get-SnapshotLength $cells.EndY
    # Endpoints share the parent's coordinate system. Interior bends are not captured.
    if ($null -ne $row.BeginYIn -and $null -ne $row.EndYIn) {
      $row.HorizontalErrorIn = [math]::Abs($row.EndYIn - $row.BeginYIn)
    }
    if ($null -ne $row.BeginXIn -and $null -ne $row.EndXIn) {
      $row.VerticalErrorIn = [math]::Abs($row.EndXIn - $row.BeginXIn)
    }
    # An empty collection is evidence of no glue. Missing records mean unknown.
    if ($shape.connections -is [array] -and
        @($shape.connections | Where-Object { -not $_.fromCell -or $null -eq $_.toShapeId }).Count -eq 0) {
      $row.BeginGlue = @($shape.connections | Where-Object { $_.fromCell -match '^Begin[XY]$' })
      $row.EndGlue = @($shape.connections | Where-Object { $_.fromCell -match '^End[XY]$' })
      $row.EndpointsGlued = $row.BeginGlue.Count -gt 0 -and $row.EndGlue.Count -gt 0
    }
  }

  if ($CompareStyle) {
    $row.ReferenceId = $reference.id
    $row.FormulaDifferences = @()
    $row.UncomparedFormulas = @()
    foreach ($name in 'Char.Font','Char.Size','Char.Color','LineColor','LineWeight') {
      $a = $reference.cells.$name.formulaU
      $b = $cells.$name.formulaU
      if ([string]::IsNullOrWhiteSpace($a) -or [string]::IsNullOrWhiteSpace($b)) {
        $row.UncomparedFormulas += $name
      } elseif ($a -cne $b) {
        $row.FormulaDifferences += $name
      }
    }
  }
  [pscustomobject]$row
}
