# 提供真实密页素材

label: wayfinder:task
mode: hitl
status: closed
assignee: 用户（2026-08-19 提供）
blocks:
blocked-by:

## Question

用户提供一份想塞进一页 PPT 的真实材料作为密页内容底料。

## Resolution

**已完成**：用户提供了蒙牛 RTM 数字化主题的两页参考——「四在线闭环架构体系」（110 元素环嵌套架构图）与「RTM数字化-一页全景」（179 元素全景页：痛点7条 + 4 基石卡 + 4 AI 卡 + 页脚逻辑链；字号阶梯 25→12→10.5→9.5→8→7.5pt，画布 1280×720px）。

分析结论（换算规则沿用）：1280px 坐标 ×0.75 = pptd 960 坐标；字号直接照抄（物理同宽 13.33in，pptd 1px=1pt）。

关键产物：
- 原始参考 PPTX：`/Users/xiaominghao/Desktop/核对数据/RTM数字化-一页全景.pptx`（另有同目录 `RTM-数字化.pptx`、`RTM-数字化-高盛风美化.pptx`）
- 1:1 转换工程：`~/Desktop/dense-demo-v3/`（import_pptx.py 转换，291 元素、10 图、字号 7.5-25pt 原样）

用户在看完自排版版本后明确要求**完全照搬参考 PPT**（自排版被否：密度/配色差距大）。
