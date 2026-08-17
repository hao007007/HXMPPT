# Mengniu Green Gold Training（蒙牛风）· Work STYLE DESIGN SYSTEM

> 本设计系统由用户指定的"蒙牛企业培训风"规范内置而来（源自用户跨项目默认
> PPT 方案），是 HXMPPT 的**默认风格**：用户未指定任何风格时一律沿用本系统。

## PART A — Category Baseline（企业培训/内部汇报基线，通用最低标准）

面向企业内训与经营汇报的演示基准：大字号、强结构、可投影。每一页在投影
环境下 3 米可读，每一页只讲一件事；学员看完能复述页标题，管理层看完能
复述结论与行动。

Content and layout:
1. 培训叙事结构：开场目标（为什么学）→ 知识模块（学什么）→ 案例（怎么用）→ 练习/检查点（会不会）→ 总结行动（做什么）。
2. 每页一个明确的教学/汇报目标；页面标题即该页结论，禁止"第三章第二节"式的空标题。
3. 中等密度、强网格纪律：模块对齐、留白充足；培训页优先可读性，数据页优先可审计性。

Visual style:
1. Aesthetic: 沉稳、克制、有品牌感的商务培训风；哑光质感，无高饱和炫光。
2. Typography: 全片唯一字体微软雅黑（本 skill 锁定字体，见 reference/fonts.md）；层级只用字号/字重/颜色/字距表达。
3. Color: 品牌深绿 + 哑光金双色体系（详见 PART B）；状态色只表状态，不作装饰。
4. Graphics: 图表简洁（柱/线/瀑布/表），白卡承载；无 3D、无图表渐变滥用。

Structure and discipline:
1. 首页即目标页：一句话说明本片要解决的问题 + 3-5 条议程；禁止空洞封面辞令。
2. 培训页每个知识模块配一个图标或一个视觉锚点；连续纯文字页不超过 2 页。
3. 数据页每个数字带单位、期间、口径；目标值与实际值成对出现。
4. 每隔 3-5 个内容页安排一个检查点/互动页（培训场景）或小结页（汇报场景）。
5. 结尾必须是行动/决策页：每条行动有负责人、时间、可量化预期；禁止以"谢谢"页收尾。
6. 标题连读测试：只读各页标题应能讲通完整故事。

### Global Prohibitions (AI Default Patterns · Mandatory)

1. **Do not default to cards**: unless explicitly requested by the user, do not use rounded rectangles or rectangular cards to create hierarchy or alignment—containers with a genuine information function (status lights, assumption boxes, quote frames) do not count as cards. Lines, whitespace, and differences in type size and weight are better tools. **蒙牛风例外：白色圆角主内容卡是本风格的显式签名（PART B 优先于 PART A），但每页只允许一层卡，卡内不得再套卡。**
2. **Do not default to equal-split compositions**: unless no other layout is viable, do not use default three-way, four-way, or two-by-two grids—equal division must be justified by the content structure (three scenarios naturally warrant three columns; frameworks explicitly named in the brief are exempt).
3. **Do not use ungrounded AI color schemes**: institution-specific palettes defined in the body are exempt—蒙牛双色体系即机构定义色板；禁止蓝紫渐变、青紫霓虹、彩虹发光、玻璃卡、流光描边等无来由的默认配色。
4. **Do not use elements inconsistent with the overall style**: 圆润风格内不得出现锐利切角元素；深绿页上不得使用白底金。
5. **Keep chart backgrounds transparent**: use transparency or the page background, except for reversed charts on dark backgrounds.
6. **Do not leave planned regions empty**: no large blank area may remain in the main content zone; every planned region must be filled with real content, and failure to fill it is the most serious form of roughness.

## PART B — Signature System（本节与 PART A 冲突时以本节为准）

一句话风格签名：奶油白底上的深绿（#00594B）与哑光金双色体系——品牌深绿
压住全场（约 60% 视觉权重），金色只做高亮点睛（约 15%），白色圆角卡 +
淡阴影承载内容，底部绿色图标栏引导节奏；沉稳、克制、企业培训感。

【Color Palette】

| 用途 | 色值 | 说明 |
|---|---|---|
| 主色·品牌深绿 | `#00594B` | 标题、品牌栏、主图表系列、主强调色 |
| 金色·深绿底上 | `#D9C08C` 香槟金 | 深绿页面/色块上的高亮、徽章、金线 |
| 金色·白底上 | `#8C6D3F` 古铜金 | 白/奶油底上的高亮文字、徽章描边 |
| 衬底面板 | `#F7F3EA` 极浅香槟 | 案例/引言/提示面板衬底 |
| 正文 | `#2E3432` 炭黑 | 正文文字 |
| 发丝线 | `#E3E9E6` | 分隔线、表格内线 |
| 背景 | `#FAFAF8` 奶油 / `#FFFFFF` | 页面背景 / 卡片底 |
| 徽章衬底 | `#E8F5E9` 浅绿 / `#FFF8E7` 浅金 | 徽章、标签底色 |
| 辅助系列色 | `#7FA89F` 灰绿 | 图表第三系列 |

金色分场景铁律：**深绿底上只用香槟金 #D9C08C，白/奶油底上只用古铜金
#8C6D3F，绝不混用**。**禁用亮黄金 `#D4A017`**（用户明确反馈"不够优雅"，
已弃用）。标准内容页彩色不超过 3 种（深绿 + 一金 + 灰绿/炭黑）。

**PPTD theme tokens（建 deck 时直接复制）：**

```yaml
theme:
  colors:
    primary: "#00594B"      # 品牌深绿：标题/主系列/品牌栏
    accent: "#8C6D3F"       # 古铜金：白底高亮
    secondary: "#D9C08C"    # 香槟金：深绿底高亮
    panel: "#F7F3EA"        # 衬底面板
    text: "#2E3432"         # 正文炭黑
    muted: "#6B7A74"        # 次要文字
    hairline: "#E3E9E6"     # 发丝线
    background: "#FAFAF8"   # 页面奶油底
    badgeGreen: "#E8F5E9"   # 浅绿徽章底
    badgeGold: "#FFF8E7"    # 浅金徽章底
    seriesAlt: "#7FA89F"    # 图表第三系列
  textStyles:
    title: {fontSize: 34, bold: true, color: "$primary"}
    subtitle: {fontSize: 15, color: "$muted"}
    cardTitle: {fontSize: 17, bold: true, color: "$text"}
    body: {fontSize: 15, color: "$text", lineHeight: 1.5}
    caption: {fontSize: 11, color: "$muted"}
```

【Layout Skeleton】（960×540 画布，px；坐标即 PPTD bounds）

每页固定骨架（自上而下）：

```text
0  +--------------------------------------------------------------+
   | ① 品牌栏 [0, 0, 960, 28]  #00594B                            |
   |    品牌名/项目名 11px 白 @x=48；右侧课程标签 10px #D9C08C     |
44 | ② 主标题 [48, 44, 540, 48]  32-38px bold #00594B             |
96 |    副标题 [48, 96, 540, 22]  14-15px $muted（可省）           |
   | ③ 核心要点徽章 [620, 46, 292, 36]  r=14 圆角                  |
   |    底 #E8F5E9（或 #FFF8E7），1px 描边 $accent，               |
   |    文字 12-13px bold #8C6D3F，≤18 字，本页一句话结论          |
132| ④ 白色主内容卡 [48, 132, 864, 340]  r=12-16，淡阴影           |
   |    fill #FFFFFF，shadow {blur: 16, color: "#00594B26",       |
   |    offset: [0, 4]}；卡内边距 28；卡内网格同 reference/        |
   |    layout.md（2/3/4 列）；次级面板用 #F7F3EA                  |
484| ⑤ 底部图标引导栏 [48, 484, 864, 40]                            |
   |    3-5 组 [icon 22px #00594B + label 11px #2E3432]，         |
   |    组间发丝线 #E3E9E6 1×24；页码右下 10px $accent             |
   +--------------------------------------------------------------+ 540
```

阅读路径：品牌栏 → 标题（结论）→ 徽章（要点）→ 卡内内容 → 底部导航。
封面/章节页不继承此骨架（见 Slide Types）。

【Typography】（微软雅黑，全片唯一字体；层级只用字号/字重/颜色）

| 角色 | 字号 | 字重/颜色 |
|---|---|---|
| 封面主标题 | 44-52 | bold，白或 #D9C08C（深绿底） |
| 章节页编号 | 96-120 | bold，#D9C08C（深绿底） |
| 章节页标题 | 32-40 | bold，白 |
| 内容页主标题 | 32-38 | bold，#00594B |
| 卡片标题 | 16-18 | bold，#2E3432 |
| 正文 | 14-16 | regular，#2E3432，行距 1.45-1.6 |
| 徽章/标签 | 11-13 | bold，场景金色 |
| 脚注/页码/轴标签 | 10-11.5 | regular，$muted |

培训场景字不小原则：正文最小 12px；投影场合优先取区间上限。

【Chart Language】

图表序列色顺序：`$primary`（#00594B）→ `$secondary`（#D9C08C，深色底图）
或 `$accent`（#8C6D3F，白底图）→ `$seriesAlt`（#7FA89F）→ `#2E3432`（负值/
对比）。单系列图一律 `$primary`。白卡内图表背景保持透明/白。
- 对比用分组柱状（bar），趋势用折线（line），构成用环形（donut，innerRadius
  0.55），贡献拆解用瀑布（waterfall），占比 ≤6 类用饼。
- 数值直接标注在柱/点旁；图例只留必要的 2-3 项。
- 表格：表头深绿底白字 bold；行间发丝线 #E3E9E6；交替行 #FAFAF8/#FFFFFF；
  当期/重点列整列 #E8F5E9 高亮；数字列右对齐。
- 深绿底的章节页上放反白图表时，序列用 #D9C08C + #FFFFFF + #7FA89F。

【Signature Components】

1. **顶部品牌栏**：每页 [0,0,960,28] 深绿条，品牌名白色 11px；全片统一位置，是翻页时的视觉锚。
2. **右上金色核心要点徽章**：每内容页一枚，一句话本页结论（≤18 字），浅金/浅绿底 + 古铜金描边与文字；这是"每页一个 takeaway"纪律的载体。
3. **白色圆角主内容卡**：r=12-16 + 淡阴影（shadow blur 16、色 #00594B26、offset [0,4]），承载全部正文内容；每页一层卡，卡内分区靠网格与发丝线，不套卡。
4. **底部绿色图标引导栏**：3-5 组深绿矢量图标（`reference/icons.md`，如 `flag`→`target`→`book-open`→`check-circle`）+ 11px 标签，标示课程/汇报进度节奏；图标统一 #00594B，22px。
5. **深绿章节页**：全幅 #00594B + 香槟金章节编号（96-120px）+ 2px 金线（#D9C08C，宽 56）+ 白色章节名；封面同构，编号换品牌标识。
6. **香槟衬底面板**：卡内 #F7F3EA 圆角面板（r=8），专用于案例框、引言框（配 `format-quote-open` 图标）、提示/注意事项。

【Prohibited】

1. 禁用亮黄金 `#D4A017` 及一切高饱和黄。
2. 金色不分场景混用：深绿底必须香槟金 #D9C08C，白/奶油底必须古铜金 #8C6D3F。
3. 内容页禁用全页深绿底（仅封面/章节页可用）；内容页背景永远是 #FAFAF8 或 #FFFFFF。
4. 卡外套卡、卡片描边发光、玻璃拟态。
5. 底部图标栏使用彩色图标（统一深绿）；图标混用 emoji/3D/线面两种风格。
6. 3D 图表、图表渐变填充、阴影堆叠（一个元素最多一层阴影）。
7. 徽章超过一枚（每内容页恰好一枚核心要点徽章）。

【Slide Types and Layouts】

| 页型 | 用途 | 骨架 | 密度 |
|---|---|---|---|
| 封面页 | 开场 | 全幅 #00594B；品牌标识 @y120；金线 2×56 @y260；主标题 44-52 白 @y290；副题 16 #D9C08C；日期/汇报人 12 #D9C08C @y470 | 1 主题 |
| 章节过渡页 | 分章 | 全幅 #00594B；香槟金编号 96-120 @x48 y200；白色章节名 32-40 @y330；金线 | 1 主题 |
| 议程/目录页 | 导览 | 标准骨架；卡内 3-5 行议程：编号圆（28px 深绿圆+白字）+ 条目 16px + 发丝线 | 3-5 条 |
| 标准内容页 | 知识/汇报模块 | 固定骨架①-⑤；卡内按 layout.md 网格分 2/3/4 列模块，每模块配 32-40px 深绿图标 | 1 主题 + 3-5 模块 |
| 数据页 | 指标/趋势 | 固定骨架；卡内半宽图 [76,164,420,280] + 右侧解读，或全宽图 [76,164,808,280]；结论写进徽章 | 1-2 图 + 2-4 解读块 |
| KPI 页 | 关键指标 | 固定骨架；卡内 3-4 个 KPI 块：图标 40 + 大数字 40-48 bold 深绿 + 单位 11 + 说明 11.5 | 3-4 块 |
| 案例/引言页 | 佐证 | 固定骨架；卡内 #F7F3EA 面板 + 引号图标 32 #8C6D3F + 引文 15-16 斜体 + 出处 11 | 1-2 段 |
| 练习/检查点页 | 培训互动 | 固定骨架；卡内题目 16-18 bold + 选项/留白区 + `help-circle` 图标；徽章写考察点 | 1 题 + 3-4 选项 |
| 总结/行动页 | 收尾 | 固定骨架；卡内行动列表：`check-circle` 图标 + 行动 15 + 负责人/时间 11.5；禁止"谢谢"页 | 3-5 条 |

【Density Baseline】

内容页 1 主题 + 3-5 顶级模块；单个文字块 ≤90 字；卡片内留白 ≥25%；徽章
一句话 ≤18 字。数据页 1-2 图 + 2-4 解读块（每块 20-50 字）。KPI 页 3-4 块。
培训正文 14-16px 起步（投影场景取上限）。连续纯文字页不超过 2 页——下一个
页面必须出现图标、图表、面板或检查点之一。
