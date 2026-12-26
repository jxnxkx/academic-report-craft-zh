# 检查并列图形的对齐和间距

比较前先说明哪些形状属于同一组，以及比较哪一条边或哪一个中心。用户只问间距时保留原图。需要测量一排图例、一列模块或相邻净空时，可在 Skill 目录下对已打开的 Visio 页面执行只读脚本。下例假设已有页面对象 `$page`。

```powershell
$page.Shapes | Select-Object ID, NameU, Text
# Replace the example IDs with IDs from this page.
& ./scripts/audit-figure-alignment.ps1 -Page $page -Layout Row -ShapeId 11,16,23
& ./scripts/audit-figure-alignment.ps1 -Page $page -Layout Column -ShapeId 42,48,56
```

- Row 依次传入从左到右的 ID。OffsetMm 相对第一个形状，正值表示偏高。GapMm 为相对前一个形状的水平净空。
- Column 从上到下传入。正偏移表示偏右。GapMm 为垂直净空。首项没有净空值，负值表示投影重叠或顺序颠倒。
- PowerShell 表格可能默认只显示两位小数。要看三位小数，可在命令末尾加 ` | ConvertTo-Json` 查看原始数值。
- 输出为 Visio 页面毫米，使用页面比例和局部定位点换算。精度显示到 0.001 mm，不作为自动纠偏阈值。Word 缩放和打印缩放另计。
- 仅测量页面顶层、未旋转和未翻转的二维外框。组对象只取组外框。脚本会拒绝连接线、旋转框、翻转框和不在顶层的 ID。不要拿组外框代替内部文字基线。
- 核对导出结果。外框不含线宽、箭头和文字外溢。确认图标与文字的可见中心、上下标的净空、箭头是否被遮挡。仅有图片时报告像素距离，不从缩放截图推断原图毫米。
