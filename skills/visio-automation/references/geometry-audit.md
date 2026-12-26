# 从 Visio 快照核对文字、线条和端点

在调整图之前，先查同类模块的字体、字号、颜色和线宽，再查本应水平或竖直的连线偏了多少。`scripts/audit_figure_geometry.ps1` 只读快照，按传入的图形 ID 顺序返回对象。脚本不访问 Visio，不保存文件，也不移动或修正图形。

## 选择页面和图形

在 `visio-automation` 目录运行。若已按[增量维护说明](incremental-maintenance.md)取得当前文档对象 `$doc`，可直接采集指定页。

```powershell
. .\scripts\visio_maintenance.ps1
$snapshot = Get-VisioNativeSnapshot -Document $doc -PageNames 'overview'
```

已有快照时可离线读取 JSON。两种取数方式选一种。离线结果只代表采集当时的状态。

```powershell
$snapshot = Get-Content -LiteralPath '.\snapshot.json' -Raw -Encoding UTF8 | ConvertFrom-Json
```

将示例页名和 ID 换成快照中的实际值。`-PageName` 按 `NameU` 或显示名匹配，图形 ID 仅在该页内查找。找不到页面或图形、匹配多项或传入重复 ID 时，脚本会报错。

```powershell
$audit = '.\scripts\audit_figure_geometry.ps1'
$boxes = @(& $audit -Snapshot $snapshot -PageName 'overview' -ShapeIds 21,22 -CompareStyle)
$boxes | Format-Table Id,FontFormula,SizePt,LineWeightPt,FormulaDifferences,UncomparedFormulas
$boxes | Format-List Id,SizeFormula,LineWeightFormula,TextColorFormula,LineColorFormula

$lines = @(& $audit -Snapshot $snapshot -PageName 'overview' -ShapeIds 31,32)
$lines | Format-Table Id,Path,Grouped,HorizontalErrorIn,VerticalErrorIn,EndpointsGlued
$lines | Select-Object Id,BeginGlue,EndGlue | ConvertTo-Json -Depth 8
```

## 怎样解读结果

- 加 `-CompareStyle` 时，把需要统一的同类对象放在一次调用里。首个 ID 是比较基准 `ReferenceId`，上例为 21。模块、标题和线旁注释可分开查。`FormulaDifferences` 列出与基准的 `FormulaU` 字符串不同的单元格，`UncomparedFormulas` 列出任一侧缺少公式的单元格。
- 比较涉及 `Char.Font`、`Char.Size`、`Char.Color`、`LineColor` 和 `LineWeight`。`SizePt` 和 `LineWeightPt` 按 `ResultIU × 72` 换算为磅。字体公式可能只含文档内的字体编号，颜色可能引用主题。公式不同的对象可能显示相同，公式相同的对象也可能因引用不同而显示不同。多段富文本和中英文字体需回到 Visio 逐段核对。
- 只有一维图形才报告端点坐标 `BeginXIn`、`BeginYIn`、`EndXIn` 和 `EndYIn`，单位为英寸。检查水平线看 `HorizontalErrorIn`，即两端 Y 坐标之差的绝对值。检查竖线看 `VerticalErrorIn`，即两端 X 坐标之差的绝对值。缺少任一所需坐标时，对应偏差留空。偏差为零只说明端点在该方向对齐，折线和曲线仍要看预览中的实际走线。
- `Grouped` 为真时，`Path` 标明所在组合。坐标取自父级坐标系，脚本未换算组合的旋转、翻转或缩放。只比较同一坐标系下的读数。判断组内线条在页面上的方向前，先把两端变换到页面坐标系。
- `BeginGlue` 和 `EndGlue` 分别保留起点和终点的粘连记录。`EndpointsGlued` 为真仅表示两端都有记录。空连接数组表示没有粘连记录，缺失连接数据则留空。要确认连对了对象，逐端核对 `toShapeId`，或按[验证说明](verification.md)对照预期连接关系。
