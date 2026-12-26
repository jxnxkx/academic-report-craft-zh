# Run with Windows PowerShell 5.1 or pwsh. No Visio, fixture files or Pester required.
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$audit = Join-Path $PSScriptRoot '..\skills\visio-automation\scripts\audit_figure_geometry.ps1'

function Assert-AuditResult([bool] $Condition, [string] $Message) {
  if (-not $Condition) { throw $Message }
}

function Assert-AuditError([scriptblock] $Action, [string] $Pattern) {
  try { $null = & $Action }
  catch {
    if ($_.Exception.Message -match $Pattern) { return }
    throw
  }
  throw "Expected an error matching '$Pattern'."
}

# Match the mixed PSCustomObject/OrderedDictionary structure of Get-VisioNativeSnapshot.
$boxes = foreach ($id in 21,22) {
  [ordered]@{
    id = $id
    nameU = "Box.$id"
    path = "Box.$id"
    oneD = $false
    cells = [ordered]@{
      'Char.Font' = @{ formulaU = '4' }
      'Char.Size' = @{ formulaU = '9 pt'; resultIU = 0.125 }
      'Char.Color' = @{ formulaU = '0' }
      LineColor = @{ formulaU = 'RGB(1,2,3)' }
      LineWeight = @{ formulaU = '1 pt'; resultIU = (1.0 / 72) }
    }
    connections = @()
  }
}
$boxes[1].cells.'Char.Font'.formulaU = '5'
$boxes[1].cells.LineColor.formulaU = 'THEMEGUARD(0)'
$boxes[1].cells.Remove('Char.Color')
$edge = [ordered]@{
  id = 31
  nameU = 'Link'
  path = 'Group/Link'
  oneD = $true
  cells = @{
    BeginX = @{ resultIU = 0 }
    BeginY = @{ resultIU = 2.25 }
    EndX = @{ resultIU = 3 }
    EndY = @{ resultIU = 2 }
  }
  connections = @(
    @{ fromCell = 'BeginX'; toShapeId = 21 }
    @{ fromCell = 'BeginY'; toShapeId = 21 }
    @{ fromCell = 'EndX'; toShapeId = 22 }
  )
}
$page = [ordered]@{ nameU = 'overview'; name = 'Layout'; shapes = $boxes + $edge }
$other = [ordered]@{ nameU = 'detail'; name = 'Other'; shapes = @(@{ id = 21; oneD = $true }) }
$snapshot = [pscustomobject]@{ pages = @($other,$page) }
$json = $snapshot | ConvertTo-Json -Depth 20
$restored = $json.Replace('"resultIU"', '"ResultIU"') | ConvertFrom-Json

foreach ($inputSnapshot in $snapshot,$restored) {
  $rows = @(& $audit -Snapshot $inputSnapshot -PageName Layout -ShapeIds 22,21 -CompareStyle)
  Assert-AuditResult ($rows.Count -eq 2 -and $rows[1].Id -eq 21 -and $rows[1].ReferenceId -eq 22) 'Wrong order or reference'
  Assert-AuditResult ($rows[1].PageNameU -eq 'overview' -and $rows[1].Grouped -eq $false) 'Incorrect page or group'
  Assert-AuditResult ($rows[1].SizePt -eq 9 -and $rows[1].LineWeightPt -eq 1) 'Wrong inch to pt conversion'
  Assert-AuditResult ($rows[1].TextColorFormula -ceq '0' -and $null -eq $rows[0].TextColorFormula) 'Missing vs zero formula'
  Assert-AuditResult (($rows[1].FormulaDifferences -join ',') -ceq 'Char.Font,LineColor') 'Wrong style differences'
  Assert-AuditResult (($rows[1].UncomparedFormulas -join ',') -ceq 'Char.Color') 'Missing formula compared'
  Assert-AuditResult ($null -eq $rows[1].EndpointsGlued -and $null -eq $rows[1].HorizontalErrorIn) '2-D glue or geometry inferred'

  $line = & $audit -Snapshot $inputSnapshot -PageName overview -ShapeIds 31
  Assert-AuditResult ($line.Grouped -and $line.Path -eq 'Group/Link') 'Missing group context'
  Assert-AuditResult ($line.HorizontalErrorIn -eq 0.25 -and $line.VerticalErrorIn -eq 3) 'Incorrect endpoint errors'
  Assert-AuditResult ($line.EndpointsGlued -and $line.BeginGlue.Count -eq 2 -and $line.EndGlue[0].toShapeId -eq 22) 'Lost glue records'
  Assert-AuditResult ($null -eq $line.PSObject.Properties['ReferenceId']) 'Unexpected style comparison'
}
Assert-AuditResult (($snapshot | ConvertTo-Json -Depth 20) -ceq $json) 'Snapshot was changed'

$edge.connections = @($edge.connections[0],$edge.connections[1])
$edge.cells.EndX.resultIU = 0
$edge.cells.Remove('EndY')
$line = & $audit -Snapshot $snapshot -PageName overview -ShapeIds 31
Assert-AuditResult ($line.EndpointsGlued -eq $false -and $line.EndGlue.Count -eq 0) 'Two records on one end do not glue both ends'
Assert-AuditResult ($null -eq $line.HorizontalErrorIn -and $line.VerticalErrorIn -eq 0) 'Unknown and zero offsets conflated'
$edge.connections = @()
$edge.cells.BeginX.resultIU = $null
$line = & $audit -Snapshot $snapshot -PageName overview -ShapeIds 31
Assert-AuditResult ($line.EndpointsGlued -eq $false -and $null -eq $line.VerticalErrorIn) 'Empty glue or null result misread'
$edge.Remove('connections')
$edge.cells.BeginX.resultIU = [double]::NaN
$line = & $audit -Snapshot $snapshot -PageName overview -ShapeIds 31
Assert-AuditResult ($null -eq $line.EndpointsGlued -and $null -eq $line.BeginXIn) 'Missing glue or non-finite coordinate misread'
$edge.connections = @(@{ fromCell = 'BeginX' })
$line = & $audit -Snapshot $snapshot -PageName overview -ShapeIds 31
Assert-AuditResult ($null -eq $line.EndpointsGlued) 'Incomplete connection record misread'

Assert-AuditError { & $audit -Snapshot $snapshot -PageName absent -ShapeIds 21 } 'one page.*found 0'
Assert-AuditError { & $audit -Snapshot $snapshot -PageName overview -ShapeIds 21,99 } 'ID 99.*found 0'
Assert-AuditError { & $audit -Snapshot $snapshot -PageName overview -ShapeIds 21,21 } 'Duplicate requested'
$other.shapes[0].oneD = 'false'
Assert-AuditError { & $audit -Snapshot $snapshot -PageName detail -ShapeIds 21 } 'oneD flag'
$page.shapes += $edge
Assert-AuditError { & $audit -Snapshot $snapshot -PageName overview -ShapeIds 31 } 'ID 31.*found 2'
$other.name = 'overview'
Assert-AuditError { & $audit -Snapshot $snapshot -PageName overview -ShapeIds 21 } 'one page.*found 2'

Write-Output "Figure geometry checks passed on PowerShell $($PSVersionTable.PSVersion)."
