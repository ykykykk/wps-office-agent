# WPS CLI Actions Cheatsheet

CLI 入口：`F:\Resources\Projects\CodexPlugins\wps-office\wps-office-mcp\scripts\wps-cli.ps1`（需 PowerShell 7 `pwsh`）。

## 常用调用方式

```powershell
# 查看某领域或关键词支持的 action
pwsh -NoProfile -File "F:\Resources\Projects\CodexPlugins\wps-office\wps-office-mcp\scripts\wps-cli.ps1" -ListActions word
pwsh -NoProfile -File "F:\Resources\Projects\CodexPlugins\wps-office\wps-office-mcp\scripts\wps-cli.ps1" -ListActions excel -ReadOnly

# 单次执行（可选 -DryRun / -ReadOnly）
pwsh -NoProfile -File "F:\Resources\Projects\CodexPlugins\wps-office\wps-office-mcp\scripts\wps-cli.ps1" -Action ping
pwsh -NoProfile -File "F:\Resources\Projects\CodexPlugins\wps-office\wps-office-mcp\scripts\wps-cli.ps1" -Action getCellValue -Params '{"cell":"A1"}'

# JSON 批处理（-BatchFile 接收数组或 {"steps":[...]}）
pwsh -NoProfile -File "F:\Resources\Projects\CodexPlugins\wps-office\wps-office-mcp\scripts\wps-cli.ps1" -BatchFile ".\steps.json"
```

批处理文件示例（`steps.json`）：

```json
[
  { "action": "getActiveWorkbook", "params": {} },
  { "action": "setCellValue", "params": { "cell": "A1", "value": "合计" } },
  { "action": "setFormula", "params": { "cell": "B1", "formula": "=SUM(B2:B10)" } }
]
```

## Action 全量清单（共 244 个，提取自 `wps-com.ps1`）

### 通用（Common，12 个）
- 只读：`ping`, `wireCheck`, `getAppInfo`, `getSelectedText`
- 读写/转换：`setSelectedText`, `save`, `saveAs`, `openFile`, `createDocument`, `createPresentation`, `convertToPDF`, `convertFormat`

### Word（31 个）
- 只读：`getActiveDocument`, `getDocumentText`, `getOpenDocuments`, `getBookmarks`, `getDocumentParagraphs`, `findInDocument`, `getComments`, `getDocumentStats`, `getTrackChangesStatus`
- 文档切换/开关：`switchDocument`, `openDocument`, `closeDocument`
- 内容与排版：`insertText`, `setFont`, `findReplace`, `insertTable`, `setParagraph`, `setPageSetup`, `insertPageBreak`, `insertHeader`, `insertFooter`, `insertHyperlink`, `insertBookmark`, `smartFillField`, `replaceBookmarkContent`, `addComment`, `insertImage`, `applyStyle`, `generateTOC`, `enableTrackChanges`, `replaceRange`

### Excel（92 个）
- 只读：`getActiveWorkbook`, `getOpenWorkbooks`, `getSheetList`, `getSelection`, `getCellValue`, `getRangeData`, `getFormula`, `getCellInfo`, `diagnoseFormula`, `getExcelContext`, `getContext`, `findInSheet`, `getConditionalFormats`, `getDataValidations`, `getNamedRanges`, `getCellComments`
- 工作簿与工作表：`openWorkbook`, `switchWorkbook`, `closeWorkbook`, `createWorkbook`, `createSheet`, `deleteSheet`, `renameSheet`, `copySheet`, `switchSheet`, `moveSheet`, `freezePanes`, `unfreezePanes`
- 数据与公式：`setCellValue`, `setRangeData`, `setFormula`, `setArrayFormula`, `cleanData`, `removeDuplicates`, `sortRange`, `autoFilter`, `copyRange`, `pasteRange`, `clearRange`, `fillSeries`, `transpose`, `textToColumns`, `subtotal`, `consolidate`, `calculateSheet`, `refreshLinks`, `replaceInSheet`
- 样式、行列与保护：`setCellFormat`, `setCellStyle`, `setBorder`, `copyFormat`, `clearFormats`, `mergeCells`, `unmergeCells`, `setColumnWidth`, `setRowHeight`, `autoFitColumn`, `autoFitRow`, `autoFitAll`, `setNumberFormat`, `wrapText`, `setPrintArea`, `insertRows`, `insertColumns`, `deleteRows`, `deleteColumns`, `hideRows`, `hideColumns`, `showRows`, `showColumns`, `groupRows`, `groupColumns`, `addConditionalFormat`, `removeConditionalFormat`, `addDataValidation`, `removeDataValidation`, `createNamedRange`, `deleteNamedRange`, `addCellComment`, `deleteCellComment`, `protectSheet`, `unprotectSheet`, `protectWorkbook`, `lockCells`, `insertExcelImage`, `setHyperlink`
- 图表与透视表：`createPivotTable`, `updatePivotTable`, `createChart`, `updateChart`, `exportChartAsImage`, `exportRangeAsImage`

### PPT（109 个）
- 只读：`getActivePresentation`, `getOpenPresentations`, `getSlideCount`, `getSlideInfo`, `getSlideNotes`, `getTextBoxes`, `getSlideTitle`, `getShapes`, `getPptTableCell`, `getSlideMaster`, `getAnimations`, `findPptText`
- 文稿与幻灯片：`openPresentation`, `closePresentation`, `switchPresentation`, `addSlide`, `slide.add`, `deleteSlide`, `duplicateSlide`, `insertSlidesFromFile`, `moveSlide`, `switchSlide`, `setSlideLayout`, `setSlideNotes`, `setSlideTitle`, `setSlideSubtitle`, `setSlideContent`, `exportSlideAsImage`, `startSlideShow`, `endSlideShow`
- 文本、形状与图片：`addTextBox`, `deleteTextBox`, `setTextBoxText`, `setTextBoxStyle`, `addShape`, `deleteShape`, `setShapeStyle`, `setShapeText`, `setShapePosition`, `setShapeShadow`, `setShapeGradient`, `setShapeBorder`, `setShapeTransparency`, `setShapeRoundness`, `setShapeFullStyle`, `alignShapes`, `distributeShapes`, `groupShapes`, `duplicateShape`, `setShapeZOrder`, `addConnector`, `addArrow`, `insertPptImage`, `deletePptImage`, `replacePptImage`, `setImageStyle`, `addPptHyperlink`, `removePptHyperlink`, `replacePptText`
- 表格与图表可视化：`insertPptTable`, `setPptTableCell`, `setPptTableStyle`, `setPptTableCellStyle`, `setPptTableRowStyle`, `insertPptChart`, `setPptChartData`, `setPptChartStyle`, `createKpiCards`, `createStyledTable`, `createProgressBar`, `createGauge`, `createMiniCharts`, `createDonutChart`, `createFlowChart`, `createOrgChart`, `createTimeline`
- 美化、母版与动画：`applyColorScheme`, `autoBeautifySlide`, `beautifyAllSlides`, `beautifySlide`, `slide.beautify`, `unifyFont`, `slide.unifyFont`, `addTitleDecoration`, `addPageIndicator`, `autoLayout`, `smartDistribute`, `createGrid`, `setSlideBackground`, `setBackgroundColor`, `setBackgroundGradient`, `setBackgroundImage`, `setMasterBackground`, `addMasterElement`, `set3DRotation`, `set3DDepth`, `set3DMaterial`, `create3DText`, `addAnimation`, `removeAnimation`, `setAnimationOrder`, `addAnimationPreset`, `addEmphasisAnimation`, `setSlideTransition`, `removeSlideTransition`, `applyTransitionToAll`, `setSlideNumber`, `setPptFooter`, `setPptDateTime`
