# 高密度 PPT 页 · 视觉迭代探索（wayfinder 地图）

label: wayfinder:map
tracker: local-markdown（本目录）
updated: 2026-08-27（✅ 到达目的地：工单 4 用户验收通过；蒙牛风=基于内容套用本页视觉语言，定义已固化）

## Destination

**「RTM数字化-一页全景」（179 元素蒙牛 RTM 参考页）的转换渲染版，经视觉对比逐项修复后获得用户验收——看上去达到/接近原版观感。** 到此地图完成。合并 main、流程固化（SKILL.md/reference 文档）都是验收之后的下一阶段努力。

关键新前提：模型现具备视觉能力——原型工单必须走 **导出 → Read 渲染图亲眼对照原参考 → 修** 的闭环，禁止凭坐标盲改。

## Notes

- 域：HXMPPT skill（PPTD YAML → 本地 python-pptx 渲染）。QA 预览 `scripts/export_images.py` → `.qa-images/pages/N.jpeg`，直接 Read。
- 工作分支：`feature/dense-mechanisms`（机制基建所在；**当前检出的就是它**，另有工作区未提交的 noFill 蓝块修复 + 171 测试全绿）。skill 软链 `~/.zcode/skills/HXMPPT` 指向本仓库目录——检出分支即装机内容。
- 对比材料：
  - 原参考 PPTX：`/Users/xiaominghao/Desktop/核对数据/RTM数字化-一页全景.pptx`
  - 1:1 转换工程：`~/Desktop/dense-demo-v3/`（291 元素、10 图、字号 7.5-25pt 原样、坐标 ×0.75 等价换算）
- 用户红线与习惯见项目持久记忆：元素动画永不做、Git 只在明确要求时提交、单页实测反馈制。
- 关键换算：1280px 坐标 ×0.75 = pptd 960 坐标；**字号直接照抄**（物理同宽 13.33in）。

### Decisions so far

- [打捞机制基建到 dense-infra 分支](tickets/1-salvage-infra.md)：已完成——机制在 `feature/dense-mechanisms`（169 测试）+ noFill 修复待提交（171 测试）；`salvage` 分支留原始备份
- [提供真实密页素材](tickets/2-real-material.md)：已完成——用户提供两页蒙牛 RTM 参考；自排版被否，明确要求**完全照搬**；1:1 转换为 demo v3
- [建立视觉对比基线](tickets/3-visual-baseline.md)：已完成——qlmanage 栅格化参考页成功；三方属性核对证明**转换数据高保真**，走样集中在 export_images.py 渲染伪影（幽灵描边/居中失效/箭头异色/圆角残缺），修复主战场是渲染器；用户拍板伪影修完后加 PowerPoint 实机真值图终验
- [视觉迭代至用户验收](tickets/4-fidelity-iteration.md)：✅ 已完成关闭——第 1 轮修复（Pillow 白边根因+居中+inset 数据恢复，175 测试全绿）后三图对照，用户验收"可以"；**蒙牛风定义确立：基于内容套用本页视觉语言**（token/版式/文本规范已入持久记忆 hxmppt-mengniu-style）

## 地图完成

**2026-08-27 到达 Destination**：RTM 全景页转换渲染版获用户验收。下一阶段努力（不在本图范围）：dense-mechanisms 合并 main、流程固化（SKILL.md/风格参考文档）、第二张参考页是否重开。

## Not yet specified

雾区（范围内、还没锐化）：

- **工作区未提交改动的去向**：noFill 蓝块修复（前会话）+ QA 渲染器白边/居中修复与回归测试（本轮，工单 4）。用户红线：Git 只在明确要求时提交。大概率随验收节点一起处理。
- **dense-mechanisms 合并回 main 的时机与形态**：等验收节点用户拍板；可能连带 uncommitted 修复一起处理。
- **视觉自检清单固化**：本轮已自然成形大半——目检维度 = 元素数量级 / 配色取样（#00594B/#F7F3EA/#E9F2EF/#8C6D3F/D9C08C）/ 字号阶梯 / 区域结构 / 三图对照（参考 vs QA vs PowerPoint 真值）。固化为 SKILL.md 流程是验收后的下一阶段。
- **第二张参考页（四在线闭环架构体系，110 元素环嵌套图）要不要也做**：等全景页验证路线后再议。

## Out of scope

- **元素动画**：用户明令永久不做。
- **重新自排版路线**：已被否（v2 密度/配色差距大）；本轮以完全照搬为基线。若用户日后主动重开，是新努力。
- **多页模板组 / 整册重构 / 表格类新密页设计**：cellPadding 机制已备但无展示需求，等真实需求出现。

## 工单索引

| 工单 | 类型 | 阻塞于 |
|---|---|---|
| [打捞机制基建到 dense-infra 分支](tickets/1-salvage-infra.md) | task (AFK) | ✅ 已完成关闭 |
| [提供真实密页素材](tickets/2-real-material.md) | task (HITL) | ✅ 已完成关闭 |
| [建立视觉对比基线](tickets/3-visual-baseline.md) | prototype (HITL) | ✅ 已完成关闭 |
| [视觉迭代至用户验收](tickets/4-fidelity-iteration.md) | prototype (HITL) | ✅ 已完成关闭（验收通过） |
