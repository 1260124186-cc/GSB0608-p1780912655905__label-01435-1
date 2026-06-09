# Excel 办公用品统计分析系统 - 风险监测报告

> 审查时间：2026-06-09  
> 审查范围：Web 前端（`frontend-admin/src`）、VBA 模块（`frontend-admin/vba`）、部署配置（Docker / Nginx）  
> 审查目的：识别实现层面的潜在风险与逻辑/业务漏洞，按优先级给出修复建议

---

## 一、风险等级说明

| 等级 | 含义 |
|------|------|
| 🔴 高 | 可能导致功能性失败、数据错误或安全问题，建议优先修复 |
| 🟠 中 | 影响系统稳定性、可维护性或用户体验，建议尽快修复 |
| 🟡 低 | 不影响主要功能，但有潜在隐患或最佳实践偏离 |

---

## 二、Web 前端实现层面风险

### 2.1 数据解析与列识别（Excel 工具/统计模块）

#### 🔴 R-W-01 列识别存在歧义：「单位」字段可能被误判为「部门」
- 位置：[statistics.js#L71-L111](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/modules/statistics.js#L71-L111)、[Module_Main.bas#L186-L210](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Main.bas#L186-L210)
- 问题：
  - VBA 端：`If InStr(...,"部门") > 0 Or InStr(...,"单位") > 0 And g_ColDepartment = 0 Then`，由于 `Or/And` 优先级（VBA 中 `And` 优先级高于 `Or`），表达式实际等价于 `部门 OR (单位 AND g_ColDepartment=0)`，"单位" 列会被错误识别为部门列；后续虽通过 `If InStr(headerValue,"计量")=0` 二次判断，但当表头仅写"单位"（如计量单位简写）时仍会导致错位。
  - Web 端：虽通过精确匹配 `h === '部门'` 优先识别，但后续 `else if (h === '单位' || h === '计量单位')` 又把"单位"映射到 `unit`，若数据中部门列名非标准（如"使用单位"），会全部归入 `unit`，导致 `mapping.department = -1`，所有部门统计返回空。
- 业务影响：核心统计结果（部门金额/数量）直接为空或错误。
- 建议：使用更严格的白名单 + 排除关键字（"计量"、"包装"），且为"使用单位"等中文常见同义词增加映射；VBA 中应加括号修正布尔优先级。

#### 🔴 R-W-02 `getColumnIndex` 模糊匹配可导致错列命中
- 位置：[excel.js#L140-L146](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/utils/excel.js#L140-L146)
- 问题：`getColumnIndex` 同时使用 `h.includes(colName) || colName.includes(h)`，反向包含会把短表头（如"单价"）匹配到长表头（如"含税单价/金额"）所在列。
- 业务影响：列错位 → 金额、数量统计计算错误。
- 建议：去掉反向包含逻辑，仅做正向精确/模糊匹配，必要时做长度阈值。

#### 🟠 R-W-03 表头探测仅判断"≥2 个非空单元格"，不够稳健
- 位置：[excel.js#L82-L99](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/utils/excel.js#L82-L99)
- 问题：示例 CSV 第 1 行"年度办公用品采购汇总单"为单列标题，第 2 行"统计日期：2024年12月18日"恰好可能含两个非空单元格（看 CSV 解析行为），可能被错认为表头。
- 建议：表头判断应叠加"包含 '部门/数量/金额' 等关键字至少 2 个"作为更强约束（VBA 端已在做，Web 端缺失）。

#### 🟠 R-W-04 「列N」回退表头会被精确匹配机制忽略
- 位置：[excel.js#L97-L99](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/utils/excel.js#L97-L99)
- 问题：当某列表头单元格为空时回退为"列N"，`identifyColumns` 不会匹配上任何字段，导致这一列数据完全被忽略。若空表头恰好是"金额"列，统计将整体失败。
- 建议：表头空值时尝试用首条非空数据格式（数值/字符串）启发式推断。

### 2.2 数值解析与计算

#### 🔴 R-W-05 千分位/货币解析未覆盖中文符号、负数、Excel 数值缓存
- 位置：[excel.js#L215-L224](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/utils/excel.js#L215-L224)
- 问题：
  - `value.replace(/[,，￥$]/g, '')` 未去除空格、`元`、全角句点等；
  - `parseFloat` 对 "1,234.56元" 仍只能解析到首段；
  - 当单元格为字符串 "1.5万"、"约500" 时返回 0，被汇总后悄然漏算。
- 建议：先做正则提取首个合法数字片段，并对 "万/亿" 单位做换算；遇到无法解析时记录日志或在汇总时统计"忽略行数"。

#### 🟠 R-W-06 浮点累加存在精度风险
- 位置：[statistics.js#L152, L184, L262](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/modules/statistics.js)
- 问题：金额累加使用 JS Number（IEEE 754）。`Math.round(total*100)/100` 在 totalAmount 较大或重复加和时仍会出现 0.01 误差，导致占比合计 ≠ 100%。
- 建议：金额计算使用整数分（`Math.round(value*100)`）累加后除回 100；或引入 decimal.js（可选）。

#### 🟠 R-W-07 `parseMonth` 不能处理 ISO 字符串与「月」字模式
- 位置：[statistics.js#L344-L361](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/modules/statistics.js#L344-L361)
- 问题：正则 `(\d{4})[-\/年](\d{1,2})` 不能识别 `2024.01.15`、`Jan 2024`、`2024年1月`（缺月份分隔），并对 Excel 序号日期时区换算固定按本地，跨时区可能错位 1 天。
- 建议：扩充正则；用 `XLSX.SSF.format('yyyy-mm', value)` 处理 Excel 序号，避免手算 25569。

#### 🟠 R-W-08 物品分类强制截断 Top15
- 位置：[statistics.js#L270](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/modules/statistics.js#L270)
- 问题：`slice(0,15)` 后再算 `total`，导致占比是"Top15 内占比"而非全量占比，但导出表/UI 上显示为"占比"，用户易误解为整体占比。
- 建议：`total` 用全量计算后再截断显示，或在 UI/表头标注"Top15 内占比"。

### 2.3 上传与文件处理

#### 🔴 R-W-09 上传未校验文件大小，存在浏览器崩溃/内存爆炸风险
- 位置：[upload.js#L161-L200](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/components/upload.js#L161-L200)
- 问题：未对 `file.size` 做上限检查；`SheetJS` 在浏览器中处理 50MB+ Excel 容易导致 Tab 卡死/崩溃。
- 建议：添加 `maxSize`（如 20MB）与友好提示；大文件提示用户拆分或使用 VBA 版本。

#### 🟠 R-W-10 文件类型校验仅靠扩展名
- 位置：[upload.js#L205-L222](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/components/upload.js#L205-L222)
- 问题：用户重命名 `.exe` 为 `.xlsx` 也能通过校验。SheetJS 解析时虽会异常，但错误提示不友好。
- 建议：解析失败时给出明确的"文件可能损坏或非真实 Excel"提示。

#### 🟡 R-W-11 `addFile` 在 limit=1 时仅清空数组未释放旧引用
- 位置：[upload.js#L242-L246](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/components/upload.js#L242-L246)
- 问题：替换文件时没有显式重置 `excelHandler/statisticsModule/charts`，若用户上传 → 分析 → 直接换文件 → 再次分析，残留数据可能影响图表（虽然 `analyzeData` 重置部分状态，但不彻底）。
- 建议：上传新文件时主动调用 `app.resetAnalysis()` 一致路径。

### 2.4 图表与渲染

#### 🟠 R-W-12 ChartManager 重复绑定 resize 监听器，无法解绑
- 位置：[chart.js#L54-L65](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/utils/chart.js#L54-L65)
- 问题：每次 `getChart` 都会向 `window` 添加 `resize` 监听，且未使用具名函数，`disposeAll` 后监听器仍残留。频繁操作会导致 N 倍 resize 调用，性能下降。
- 建议：`_resizeBindings` 改为存储真正的 handler 引用，并在 `dispose` 时 `removeEventListener`。

#### 🟠 R-W-13 `getChart` 每次先 dispose 再创建，破坏增量更新语义
- 位置：[chart.js#L21-L52](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/utils/chart.js#L21-L52)
- 问题：方法名为 `getChart` 但实际是"重建"，与 ECharts 推荐的 `setOption(option, true)` 模式相悖；切 tab 重渲染时会闪烁、丢失动画状态。
- 建议：仅当容器尚无实例时新建，否则复用并 `setOption(opts, true)`。

#### 🟡 R-W-14 容器尺寸为 0 时强制设定最小宽高，可能与 CSS 布局冲突
- 位置：[chart.js#L37-L46](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/utils/chart.js#L37-L46)
- 问题：通过 `style.minWidth/minHeight` 强行注入内联样式，后续无法被外部 CSS 覆盖。
- 建议：通过类名切换，并依赖布局保证可见时 resize。

### 2.5 导出模块

#### 🔴 R-W-15 `exportAllCharts` 串行 `link.click()` 仅延时 500ms，浏览器仍可能阻断
- 位置：[export.js#L69-L88](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/modules/export.js#L69-L88)
- 问题：现代浏览器会限制连续多次自动下载（默认仅允许第一次后弹窗确认）。代码统计 `successCount` 时是基于循环计数而非真正成功，提示信息不准确。
- 建议：打包成 ZIP（jszip）一次下载；或在每次下载前征得用户同意。

#### 🟠 R-W-16 `generateShareLink` 使用 `btoa(encodeURIComponent(...))` 生成超长 URL
- 位置：[export.js#L222-L235](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/modules/export.js#L222-L235)
- 问题：URL 长度可能超过浏览器/服务器限制（>2000 字符）；未做反向解析，链接打开后并没有逻辑接管 `?data=` 参数 → 实际是死功能。
- 建议：要么实现解析，要么删除该方法（YAGNI），避免误导用户。

#### 🟡 R-W-17 `exportToExcel` 静默失败提示不友好
- 位置：[export.js#L17-L41](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/modules/export.js#L17-L41)
- 问题：成功导出后未给出 toast 反馈（与 PDF/JSON 不一致）。
- 建议：补一条 success 提示，体验一致。

### 2.6 应用主流程

#### 🟠 R-W-18 `showDataPreview` 渲染全部数据，可能阻塞主线程
- 位置：[app.js#L107, L124-L139](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/app.js#L107)
- 问题：传入 `excelHandler.getPreview(result.rowCount)` 实际就是全量；当数据上千条时一次性 `innerHTML` 全部 `<tr>` 会卡死；表格组件未做虚拟滚动。
- 建议：预览只取前 100 行并提示"仅展示前 100 行预览"。

#### 🟠 R-W-19 `analyzeData` 与 `handleFileSelect` 异常时未关闭 loading 后又抛出可能的二次错误
- 位置：[app.js#L91-L96, L171-L176](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/app.js)
- 问题：catch 块依赖 `error.error`，但 `excelHandler.readFile` reject 的是 `{success:false,error:...}` 对象（非 Error），在某些路径会拿到 `undefined` → 用户看到含糊提示。
- 建议：统一抛 `Error` 实例，并在 catch 中 `error?.error || error?.message || '未知错误'`。

#### 🟡 R-W-20 `openStatisticsModal` 无 UI 入口，遗留死代码
- 位置：[app.js#L779-L840](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/app.js#L779-L840)
- 问题：方法存在但未被任何按钮调用；`showSystemInfo` 是直接定义在 HTML 内联 script 中。导致 modal 内的"开始分析/导出"按钮无事件绑定，是潜在的死代码 + 未来误启用风险。
- 建议：删除或补完事件绑定。

### 2.7 安全/XSS 与 CSP

#### 🔴 R-W-21 模态框 `content` 直接 `innerHTML`，存在 XSS 注入面
- 位置：[modal.js#L52-L68](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/components/modal.js#L52-L68)，[app.js#L608-L678](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/js/app.js#L608-L678)
- 问题：当前 content 来源于代码而非用户输入，暂时安全；但 `Modal` 是通用组件，将来若把"上传文件名 / 自定义文本"等用户可控数据拼到 content 中，极易引入 XSS。
- 建议：组件层提供 `safe`/`html` 模式，默认使用 `textContent`；或对 content 强制走 `escapeHtml`。

#### 🟠 R-W-22 `app-header` 中 `onclick="showSystemInfo()"` 与 CSP 冲突
- 位置：[index.html#L27](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/index.html#L27)
- 问题：内联事件处理依赖 `unsafe-inline` 的 CSP，无法收紧策略。
- 建议：改为 `addEventListener`。

#### 🟡 R-W-23 CDN 资源无 SRI，存在供应链篡改隐患
- 位置：[index.html#L14-L16](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/src/index.html#L14-L16)
- 问题：xlsx、echarts 通过 jsDelivr 加载，未指定 `integrity`，CDN 被劫持时无防护；同时离线/内网部署会失败。
- 建议：本地化打包或加 SRI；离线部署可避免单点依赖。

---

## 三、VBA 实现层面风险

### 3.1 数据范围探测

#### 🔴 R-V-01 `FindDataRange` 从首列向上找最后一行，遇到合并单元格/汇总行会偏小
- 位置：[Module_Main.bas#L111-L120](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Main.bas#L111-L120)
- 问题：扩展搜索仅扫前 10 列，且 `lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column` 只看第 1 行。若第 1 行是合并标题（如"年度办公用品采购汇总单"），`lastCol` 会被判为 1，整张表只读取 A 列。
- 建议：以 `UsedRange` 为基准取 lastRow/lastCol，或从识别到的表头行取 `End(xlToRight)`。

#### 🟠 R-V-02 `headerRow` 默认回退为 1，即使无任何表头
- 位置：[Module_Main.bas#L145](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Main.bas#L145)
- 问题：探测失败也强行用第 1 行作为表头，后续列识别全部失败，但 `DetectColumnMapping` 仍可能返回 True（只要识别到任意列），导致输出乱数据。
- 建议：探测失败应返回 False，提示用户检查模板。

### 3.2 列识别（同 R-W-01 已述）
🔴 **R-V-03**：[Module_Main.bas#L188-L210](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Main.bas#L188-L210) 中 `Or/And` 优先级问题，会把"单位/计量单位"误识别为部门列；强烈建议加括号：
`If (InStr(headerValue,"部门")>0 Or InStr(headerValue,"采购部门")>0) And g_ColDepartment=0 Then`。

### 3.3 排序与统计

#### 🟠 R-V-04 `SortDictionaryByValue` 冒泡排序复杂度 O(n²)
- 位置：[Module_DataProcess.bas#L260-L275](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_DataProcess.bas#L260-L275)
- 问题：当物品分类>1000 时性能急剧下降；同时对 `keys` 直接索引赋值 `keys(i) = keys(j)` 在 VBA 中可能因 Variant 数组类型变化而失败。
- 建议：拷贝到一维数组后再排序；分类列表通常较大，更换为快速排序或借助 Excel 排序。

#### 🟠 R-V-05 `CreateDepartmentStats` 排除"合计/总计"行不彻底
- 位置：[Module_DataProcess.bas#L40-L50](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_DataProcess.bas#L40-L50)
- 问题：仅按部门列内容判定，若汇总行的"部门"留空但金额非空，计入空键 `""` 后又被 `Len(deptName)>0` 过滤——但 `IsNumeric` 校验后再加进字典，部分合并单元格场景可能仍被算入。
- 建议：基于「整行特征」（如背景颜色/合计列同时为空）联合判断。

#### 🟡 R-V-06 `GetDepartmentStats` 返回无效结果时使用未定义的 `result`
- 位置：[Module_Main.bas](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_DataProcess.bas#L368-L372)
- 问题：在 Module_DataProcess.bas 末尾分支
  ```
  ReDim result(1 To 2, 1 To 1)
  ```
  这里 `result` 未在函数顶部声明，依赖隐式 Variant；与函数顶部已有 `Option Explicit` 矛盾，编译会报错。
- 建议：补 `Dim result As Variant`。

### 3.4 文件操作

#### 🟠 R-V-07 路径分隔符硬编码 `\`，跨平台失败
- 位置：[Module_FileOps.bas](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_FileOps.bas#L129-L207)
- 问题：`InStrRev(filePath,"\")`、`folderPath & "\"` 在 Mac 版 Excel 上文件分隔符为 `:`/`/`，会出现路径错误。
- 建议：使用 `Application.PathSeparator`。

#### 🟠 R-V-08 `Shell "explorer.exe"` 仅 Windows 可用
- 位置：[Module_FileOps.bas#L298-L305](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_FileOps.bas#L298-L305)
- 问题：在 Mac Excel 中调用会抛错；当前 README 已声明仅 Windows，但 VBA 代码内未保护。
- 建议：用 `If Application.OperatingSystem Like "*Mac*" Then ... Else ...`。

#### 🟡 R-V-09 `SaveAs xlOpenXMLWorkbook` 把 `.xlsx` 强制存为 xlsx，丢失图表 macOS 兼容性已知问题
- 位置：[Module_Main.bas#L498](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Main.bas#L498)
- 建议：给用户选择是否保存为 `.xlsm` 以保留宏。

### 3.5 资源管理与异常恢复

#### 🔴 R-V-10 `RunAnalysis` 出错时未恢复 `Calculation/ScreenUpdating`
- 位置：[Module_Main.bas#L247-L282](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Main.bas#L247-L282)
- 问题：实际 ErrorHandler 已恢复，但 **如果是非陷入异常的中途 Exit**（例如 `CreateOverviewSheet` 内部 `Exit Sub`），不会触发 ErrorHandler，Excel 一直处于手动计算+无屏幕刷新状态。
- 建议：使用集中"清理"的 `Sub` 在 `Exit Function` 前显式恢复，或用 `On Error GoTo Cleanup` 模式。

#### 🟠 R-V-11 `Cleanup` 关闭源工作簿但 `g_ResultWorkbook` 不清理
- 位置：[Module_Main.bas#L510-L520](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Main.bas#L510-L520)
- 问题：分析后多次重复操作会累积多本结果工作簿在内存中。
- 建议：在 `RunAnalysis` 重新创建前关闭旧的。

### 3.6 图表生成

#### 🟠 R-V-12 图表数据范围按"合计行"前一行截取，但合计行不一定存在
- 位置：[Module_Charts.bas#L80-L91](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Charts.bas#L80-L91)
- 问题：`Range(Cells(4,2), Cells(lastRow-1, 3))` 假设 `lastRow` 是合计行，若 `dict.Count=0`（无数据），`lastRow=3`，`lastRow-1=2`，会构造非法范围 → 异常或空图。
- 建议：单独维护数据末行变量，避免减 1 误差。

#### 🟡 R-V-13 `Module_Charts` 缺少"物品分类"图表
- 位置：[Module_Charts.bas#L32-L58](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Charts.bas#L32-L58)
- 问题：Web 版有"物品分类金额/数量"图表，VBA 端只生成"部门金额/数量"四个，README 中宣称"与 Web 版相同"不符。
- 建议：补齐功能或在文档中明示差异。

### 3.7 业务一致性

#### 🟠 R-V-14 Web 端在没有金额列时用「数量×单价」回退；VBA 端无回退
- 位置：[Module_Main.bas#L340-L356](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/vba/Module_Main.bas#L340-L356)
- 问题：`CalculateTotalAmount` 只读 `g_ColAmount`，对仅有数量+单价的表完全得 0，与 Web 版行为不一致。
- 建议：补充回退逻辑或文档中明示。

---

## 四、部署/运维风险

### 🟠 R-D-01 Dockerfile 多阶段构建实际无意义
- 位置：[Dockerfile](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/Dockerfile)
- 问题：builder 阶段只是 `COPY src/ /app/`，没有构建步骤，产物等同直接 COPY；空消耗时间且增大镜像层。
- 建议：直接单阶段。

### 🟠 R-D-02 nginx `/exports/` 目录未持久挂载且 autoindex 暴露文件
- 位置：[nginx.conf#L70-L74](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/nginx.conf#L70-L74)、[docker-compose.yml#L19-L20](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/docker-compose.yml#L19-L20)
- 问题：`autoindex on` 会列出目录中所有文件；同时镜像中并未创建该目录，volume 启动时会以宿主机空目录覆盖；前端代码亦未真正向 `/exports/` 写入文件（导出全在浏览器侧），该 location 是死配置且潜在信息泄露面。
- 建议：删除 `/exports/` 配置，或加访问控制。

### 🟠 R-D-03 `/vba/` 自动 attachment 触发下载，但浏览器中并不需要
- 位置：[nginx.conf#L62-L67](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/nginx.conf#L62-L67)
- 问题：`add_header Content-Disposition "attachment"` 全部强制下载，连 `README.md` 也直接下载体验差。
- 建议：仅对 `.bas/.bat/.ps1/.vbs/.frm` 设置；或单独提供下载入口。

### 🟡 R-D-04 缺少 CSP/Referrer-Policy 等更高级安全头
- 位置：[nginx.conf#L40-L42](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/nginx.conf#L40-L42)
- 问题：仅有 X-Frame-Options/X-Content-Type-Options/X-XSS-Protection（后者已弃用）；考虑加 CSP（白名单 jsdelivr）和 Referrer-Policy。

### 🟡 R-D-05 docker-compose `version: '3.8'` 已废弃
- 位置：[docker-compose.yml#L1](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/docker-compose.yml#L1)
- 问题：Compose v2 已忽略 version；声明 `volumes.exports` 但下面 `services.volumes` 用的是相对路径 bind mount，两者不联动。
- 建议：删除 version 与未使用的命名 volume。

### 🟡 R-D-06 健康检查路径
- 位置：[Dockerfile#L42-L43](file:///Users/zhangchengcheng/work/ai-project/Trea/GSB0608/label-01435-代码理解-1/Summer/frontend-admin/Dockerfile#L42-L43)
- 问题：nginx.conf 已暴露 `/health` 端点，但 healthcheck 仍打 `/`，每次会走 SPA 回退到 `index.html`，内容更大。
- 建议：改为 `wget --spider http://localhost:8082/health`。

---

## 五、业务/逻辑层面漏洞

| 编号 | 漏洞 | 影响 | 建议 |
|------|------|------|------|
| 🔴 R-B-01 | "部门数量"统计直接累加各行数量。当不同物品的"单位"不同（箱/支/盒），加和无业务意义 | 报表数据误导决策 | 按"单位"分组或在文档中说明"采购数量为不同单位之和" |
| 🟠 R-B-02 | 月度趋势图无法处理跨年数据 | 跨年数据被混合 | UI 增加"年度"筛选，或 label 用 `YYYY-MM` 分组（已是，但前端轴文本可能误读） |
| 🟠 R-B-03 | 物品分类用「物品名称」回退，"打印纸 A4"和"打印纸 A3"被视为不同品类 | 颗粒度过细 | 增加按"物品名"前缀/正则归一；或要求模板包含"类别"列 |
| 🟠 R-B-04 | `analyzeDepartmentAmount` 当无金额无单价时静默返回空 | 使用者不知道为何报表为空 | 缺关键字段时给出明确弹窗提示 |
| 🟠 R-B-05 | 无任何对"重复行/异常值"的检测（如某行金额 999999） | 可能将录入错误纳入统计 | 数据探查阶段输出异常告警 |
| 🟡 R-B-06 | 未对"金额 ≠ 数量×单价"的不一致行做提示 | 录入错误被掩盖 | 数据校验时计算偏差 |
| 🟡 R-B-07 | 没有对"年度"做校验（README 称为"年度采购"），数据可能跨年 | 报告标题与实际不符 | 可在汇总区显示"数据时间跨度" |

---

## 六、修复优先级建议

### P0（建议立即修复）
- R-W-01 / R-V-03：列识别歧义（核心准确性）
- R-W-02：反向包含模糊匹配
- R-W-05：数值解析鲁棒性
- R-W-09：上传文件大小校验
- R-W-21：Modal innerHTML 加固
- R-V-01 / R-V-10：VBA 数据范围 + 状态恢复
- R-B-01：部门数量加和的业务说明

### P1（近期改进）
- R-W-12 / R-W-13 / R-W-15 / R-W-18：性能与体验
- R-V-04 / R-V-05 / R-V-12 / R-V-14：VBA 性能与一致性
- R-D-01 / R-D-02：部署清理

### P2（持续优化）
- R-W-14 / R-W-23 / R-D-04：架构与安全细节
- R-B-02～R-B-07：业务规则增强

---

## 七、附：自检清单（建议合入 CI）

- [ ] 用空白表头/极少列数 Excel 测试列识别
- [ ] 用 50MB Excel 测试浏览器是否崩溃
- [ ] 用 5000 行数据测试 statistic 计算耗时
- [ ] 上传 → 切 tab → 重新上传 → 再切 tab，验证图表无残留
- [ ] 上传无金额仅含数量+单价的表，验证统计自动回退
- [ ] VBA 端使用 macOS Excel 验证路径分隔符与 Shell 调用
- [ ] Docker 启动后访问 `/exports/`，确认未列出敏感文件
- [ ] 关闭 CDN 网络后 reload 页面，验证降级体验
