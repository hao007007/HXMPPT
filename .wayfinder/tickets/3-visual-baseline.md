# 建立视觉对比基线

label: wayfinder:prototype
mode: hitl
status: closed（2026-08-27 用户确认清单 + 拍板追加 PowerPoint 实机导出真值图，归入工单 4 终验环节）
assignee: hao007007（2026-08-27 会话认领）
blocks: 4-fidelity-iteration.md
blocked-by:

## Question

要把"渲染结果 vs 原参考页"的目检对比跑起来，先得让**两边都有可看的图**：

1. **我方渲染图**：`~/Desktop/dense-demo-v3/RTM数字化-一页全景.pptd` 走 `export_images.py` 出图（常规路径，无障碍）。
2. **原参考的视觉基准**：原始 PPTX 在 `/Users/xiaominghao/Desktop/核对数据/RTM数字化-一页全景.pptx`。本机无 LibreOffice/soffice，需要找出可行的栅格化途径——候选：macOS `qlmanage -t` 快速预览缩略图、Keynote/PowerPoint AppleScript 导出、或请用户在 PowerPoint 里截图提供（HITL 兜底）。

产出：
- 原参考 ≥1 页的可比对位图（存入 dense-demo-v3 目录旁，命名 `reference-view.*`）；
- 我方 v3 渲染图同比例对位；
- 首份**差异清单**（逐区域：哪些元素走样了——字号/配色/间距/形状/图片），按"明显破坏观感 → 细节偏差"排序。

完成标准：用户确认差异清单抓到了他最在意的问题（或至少不反对清单排序）。清单是下一张工单的修复输入。

## Resolution（草稿，待用户确认）

### 对比材料就位

- 原参考位图：`~/Desktop/dense-demo-v3/reference-view.png`（2000×1129，`qlmanage -t -s 2000` 一次成功，无需 PowerPoint/截图兜底；参考页恰为单页 179 顶层形状）
- 我方渲染图：`~/Desktop/dense-demo-v3/.qa-images/pages/1.jpeg`（1439×810，工作区未提交修复代码下重跑）
- 交叉验证手段：python-pptx 逐形状读 **converted.pptx ↔ 原参考 PPTX ↔ PPTD 源** 三方属性（fill/line/run 颜色/字号/对齐），区分"数据走样"与"QA 渲染器伪影"。

### 核心结论：数据层高保真，走样集中在 QA 渲染器

逐属性核对未发现实质数据丢失：卡头双色 run（「01」金 12pt + 标题白 11pt）、胶囊 1pt D9C08C 边框、底部结语居中金棕 8C6D3F、三个箭头同为金棕、痛点项原版即不加粗、底部细线原版就是 1pt E3E9E6 灰绿（曾疑似"渐变金线丢失"实为痛点面板底边的误读）——全部与原版一致。**修复工单的主战场是 export_images.py 的渲染伪影，不是转换数据。**

### 差异清单（明显破坏观感 → 细节偏差）

1. **文本框幽灵描边**：痛点 7 项、AI 卡全部要点、卡头/胶囊文字周围出现数据里不存在的浅色圆角细框（PPTD 无 border、converted 无 line）——最普遍、最破坏干净感。
2. **段落居中不生效**：底部结语与胶囊文字数据为 CENTER，渲染成左对齐贴边。
3. **箭头颜色渲染不一致**：三个 `›` 数据同为金棕 8C6D3F，渲染出一金两黑。
4. **圆角矩形描边残缺**：胶囊金边只画出局部/底边。
5. **痛点编号圆圈发灰**：数据白底金边（D9C08C 0.75pt），渲染出灰边淡字。
6. **字重观感差**：参考缩略图（QuickLook）微软雅黑 fallback 偏粗，QA 渲染偏细；数据 bold 与原版一致，属观感差非走样。
7. **卡头交界细节**：头部 roundRect 四角全圆+下方补块，交界处渲染可见细缝/直线；实机 PowerPoint 未必可见。
8. **图标 glyph 细节**：下排圆形图标 glyph 与参考略有出入（PPTX 用真实图片资源，实机待验）。

### 边界说明

QA 渲染图是近似预览，伪影不代表 PPTX 在 PowerPoint 实机的样子。伪影修复后，建议追加一次 PowerPoint 实机导出（AppleScript）作为终验真值——留给下一张工单决定。
