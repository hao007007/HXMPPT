# Decoration pattern library（装饰图案库）

参数化的装饰图案片段，全部由原生形状/渐变/图标构成（无图片依赖）。供
agent 在自由设计与蒙牛风等设计系统下直接取用：复制片段 → 按注释替换
主题 token（`$primary`/`$accent`/`$secondary`）与坐标 → 贴进 `.page`。

**克制三原则**（违反任意一条即过度装饰）：
1. 每页最多 **一种** 图案家族 + 1-2 个单体（封面/章节页可放宽到两种）。
2. 图案一律置于内容层**之下**（elements 数组中排在正文元素之前），不得
   遮挡文字；透明度通常 ≤ 0.5（`#RRGGBBAA` 或元素 `opacity`）。
3. 图案颜色只用当前 deck 的主题 token；禁止引入色板外的新色。

---

## 1. 点阵网格（dot grid）

背景点缀，适合内容页右上/左下角落。横向 6 点 × 纵向 4 点，间距 16。

```yaml
# 生成：bash 循环或手写均可；示例 4x4，起点 (720, 60)，间距 18，点径 4
- elementId: dot-1-1
  elementType: shape
  bounds: [720, 60, 4, 4]
  shapeName: ellipse
  fill: {type: solid, color: "$primary"}
  opacity: 0.35
# ... 以 18 为步长平移 x/y 复制（720/738/756/774 × 60/78/96/114）
```

变体：错位网格（奇数行 x+9）；大点稀疏阵（点径 8、间距 40、opacity 0.2）。

## 2. 角弧（corner arc）

页面角落的四分之一圆弧，封面/章节页最常用。圆心在页面角点。

```yaml
- elementId: corner-arc-tl
  elementType: shape
  bounds: [-160, -160, 320, 320]      # 圆心=(0,0)，半径 160
  shapeName: ellipse
  fill: {type: solid, color: "$primary"}
  opacity: 0.08                        # 大色块必须极淡
# 右下角版本：bounds: [800, 380, 320, 320]（圆心=(960,540)）
# 描边版：fill 不设，border: {style: solid, width: 2, color: "$accent"} + opacity: 0.6
```

## 3. 对角色带（diagonal band）

斜穿页面的宽色带，封面活力版式。旋转矩形实现。

```yaml
- elementId: band-1
  elementType: shape
  bounds: [-120, 180, 1200, 110]      # 超出页边是安全的（会被裁掉）
  shapeName: rect
  rotation: -12
  fill: {type: solid, color: "$primary"}
  opacity: 0.9
# 第二条平行带：y+140，颜色 $secondary，opacity 0.35，宽度 60
```

## 4. 同心环（concentric rings）

章节页/封面焦点装饰，3-4 环递减透明度。

```yaml
- elementId: ring-1
  elementType: shape
  bounds: [660, 120, 220, 220]        # 外环
  shapeName: ellipse
  fill: {type: solid, color: "$primary"}
  opacity: 0.10
# 中环 bounds: [685, 145, 170, 170] opacity 0.16
# 内环 bounds: [710, 170, 120, 120] opacity 0.24
# 空心版：用 strokeOnly（fill 不设）+ border 2px，各环 opacity 0.5
```

## 5. 柔光斑（soft glow blob）——径向渐变

hero 数字/标题背后的氛围光。**必须用径向渐变**（中心实、边缘透明）。

```yaml
- elementId: glow-blob
  elementType: shape
  bounds: [560, 100, 360, 360]
  shapeName: ellipse
  fill:
    type: gradient
    gradientType: radial
    stops:
      - {position: 0, color: "$primary66"}   # 中心 40% 透明度
      - {position: 1, color: "$primary00"}   # 边缘全透明
# 深色封面上可用 $secondary（香槟金）制造暖光
```

## 6. 照片压暗层（photo scrim）

全幅照片上保证文字可读的渐变遮罩，压暗从下方或右侧起。

```yaml
# 先放照片元素，再压此层，最后放文字
- elementId: scrim
  elementType: shape
  bounds: [0, 0, 960, 540]
  shapeName: rect
  fill:
    type: gradient
    gradientType: linear
    angle: 90                          # 自上而下
    stops:
      - {position: 0, color: "#00000000"}
      - {position: 0.55, color: "#00000000"}
      - {position: 1, color: "#000000B3"}  # 底部 70% 黑
# 底部文字改用白色 + （可选）text glow/outline 增强可读性
```

## 7. 标题强调条（title accent bar）

主标题左侧或下方的短色条，最廉价的高级感。

```yaml
- elementId: title-bar
  elementType: shape
  bounds: [48, 48, 6, 40]              # 标题左侧竖条（标题 x 移到 68）
  shapeName: rect
  fill: {type: solid, color: "$accent"}
# 下沿横条版本：bounds: [48, 92, 56, 4]，蒙牛风用香槟金 $secondary
```

## 8. 发丝分隔 + 章节小字（hairline divider）

内容分区的安静分隔。

```yaml
- elementId: divider-1
  elementType: shape
  bounds: [48, 300, 864, 1]
  shapeName: rect
  fill: {type: solid, color: "$hairline"}
- elementId: divider-label
  elementType: text
  bounds: [48, 306, 300, 18]
  content: {text: "第二部分 · 货架执行", fontSize: 11, color: "$muted", letterSpacing: 2}
```

## 9. KPI 数字衬底（number plateau）

大数字背后的极淡色块，让 KPI 从背景中"浮"出来。

```yaml
- elementId: kpi-plateau
  elementType: shape
  bounds: [64, 150, 220, 90]
  shapeName: roundRect
  fill: {type: solid, color: "$panel"}     # 或 #F7F3EA 类极浅色
  # 不加描边不加阴影——它是"地台"不是卡片
```

## 10. 底部进度点（progress dots）

多页章节的进度指示，2-5 个圆点。

```yaml
- elementId: pdot-1
  elementType: shape
  bounds: [440, 524, 8, 8]
  shapeName: ellipse
  fill: {type: solid, color: "$primary"}   # 当前章：实心
# 其余章：fill 不设 + border 1px $muted；间距 18；当前章可换成 20x6 圆角条
```

---

## 组合配方（直接可用的页面底版）

**深色封面**：全幅 `$primary` 背景 → 图案5 柔光斑（$secondary，右上）→
图案1 点阵（左下，白色 12% 透明）→ 金线 → 白色大标题。

**浅色内容页（蒙牛风）**：`#FAFAF8` 背景 → 图案7 标题强调条 → 白色主卡 →
图案8 发丝线分区 → 底部图标栏。图案 1 或 4 二选一放在卡片外角落。

**数据强调页**：白底 → 图案9 KPI 数字衬底 ×3 → 图案6 scrim 用在右侧
配图上 → 图表。除 scrim 外不再加任何图案。

> 图案坐标均按 960×540 画布、`reference/layout.md` 边距体系给出；
> 换画布或设计系统自带几何时先对齐再取用。
