# Typst Chinese Academic & Math PDF Recipes

Use these verified, zero-dependency starter templates with:

```powershell
uv run --no-project --with typst --with pymupdf python "<skill_dir>/scripts/document_ops.py" typst build "<doc.typ>" --output "<doc.pdf>"
```

`typst-build` automatically registers system font directories (`C:\Windows\Fonts`, macOS `/System/Library/Fonts`, Linux `/usr/share/fonts`), so Chinese fonts (`SimSun`, `SimHei`, `Microsoft YaHei`, `KaiTi`, `FangSong`) work out of the box.

---

## 1. Verified Chinese STEM Handout / Mechanics Report Template

Tested on `typst 0.15.2`:
- Uses explicit `table.hline` rules (`1.2pt` top, `0.6pt` header divider, `1.2pt` bottom) so all **3 horizontal rules** render deterministically in PDF vector drawings.
- Prevents orphan headings via `#show heading: set block(sticky: true)`.
- Demonstrates complete **STEM symbol first-appearance definitions** (中文名称 + 单位 + 物理意义), **applicability conditions** (适用条件), and **sign conventions** (正方向与符号规定).

```typst
#set page(
  paper: "a4",
  margin: (top: 25mm, bottom: 25mm, left: 26mm, right: 26mm),
  numbering: "第 1 页 / 共 1 页",
  number-align: center,
  header: align(right)[#text(size: 9pt, fill: luma(110))[工程力学与数学专题资料]],
)

#set text(
  font: ("Times New Roman", "SimSun"),
  size: 11pt,
  lang: "zh",
  region: "cn",
)

#set par(
  justify: true,
  leading: 0.9em,
  first-line-indent: (amount: 2em, all: false),
)

// Keep headings glued to at least the first lines of the following paragraph (no orphan headings)
#show heading: set block(sticky: true)
#show heading: set text(font: ("Times New Roman", "SimHei"), weight: "bold")
#show heading.where(level: 1): it => {
  v(0.8em)
  set text(size: 15pt)
  it
  v(0.3em)
}
#show heading.where(level: 2): it => {
  v(0.6em)
  set text(size: 13pt)
  it
  v(0.2em)
}

// Single-page academic three-line table (verified 1.2pt / 0.6pt / 1.2pt rules in Typst 0.15+)
#let three_line_table(columns: auto, ..cells) = {
  align(center)[
    #table(
      columns: columns,
      stroke: none,
      inset: (x: 10pt, y: 6pt),
      align: center + horizon,
      table.hline(y: 0, stroke: 1.2pt),
      table.hline(y: 1, stroke: 0.6pt),
      ..cells,
      table.hline(stroke: 1.2pt),
    )
  ]
}

// Multi-page academic three-line table with repeating header across page breaks
#let three_line_long_table(columns: auto, header: (), ..cells) = {
  align(center)[
    #table(
      columns: columns,
      stroke: none,
      inset: (x: 10pt, y: 6pt),
      align: center + horizon,
      table.hline(y: 0, stroke: 1.2pt),
      table.header(repeat: true, ..header),
      table.hline(y: 1, stroke: 0.6pt),
      ..cells,
      table.hline(stroke: 1.2pt),
    )
  ]
}

// Title block
#align(center)[
  #text(font: ("Times New Roman", "SimHei"), size: 18pt, weight: "bold")[简支梁弯曲应力分析示例报告]
  #v(0.3em)
  #text(size: 10.5pt, fill: luma(80))[作者：同学甲 #h(1.5em) 日期：2026 年 12 月]
]
#v(0.6em)

= 1. 基本公式与力学模型

考虑跨度为 $L$（单位：m）、跨中承受竖直向下集中载荷 $P$（单位：N）的等截面简支梁（设梁高为 $h$，单位：m），其跨中截面最大弯矩 $M_"max"$ 与最大弯曲正应力 $sigma_"max"$ 分别为：

$ M_"max" = (P L) / 4, quad sigma_"max" = (M_"max" y_"max") / I_z $

式中各物理量定义如下：
- $M_"max"$ 为跨中截面的最大弯矩（单位：$"N" dot "m"$），表征梁横截面上的弯曲内力矩；
- $sigma_"max"$ 为横截面最外缘纤维处的最大弯曲正应力（单位：Pa 或 MPa）；
- $y_"max"$ 为中性轴 $z$ 至横截面最外缘纤维的垂直距离（单位：m 或 mm）；
- $I_z$ 为横截面对中性轴 $z$ 的截面二次矩 / 惯性矩（单位：$"m"^4$ 或 $"mm"^4$），反映截面抗弯几何刚度。

*适用条件与正方向规定：* 上述公式适用于线弹性、各向同性材料在平面弯曲、小变形条件下的欧拉—伯努利细长梁（跨高比 $L / h >= 5$，满足平截面假设且忽略横截面剪切变形）。符号规定以使梁微段下侧受拉（上侧受压）的弯矩为正；正应力以受拉为正、受压为负。

*例题单位换算校核：* 若矩形截面梁 $L = 500 "mm" = 0.50 "m"$，$P = 100 "N"$，$y_"max" = 10 "mm" = 1.0 times 10^(-2) "m"$，$I_z = 6.67 times 10^4 "mm"^4 = 6.67 times 10^(-8) "m"^4$，统一换算为国际单位制（SI）后得 $M_"max" = 12.50 "N" dot "m"$，$sigma_"max" = (12.50 times 1.0 times 10^(-2)) / (6.67 times 10^(-8)) approx 1.87 times 10^6 "Pa" = 1.87 "MPa"$。

= 2. 实验数据汇总

#three_line_table(
  columns: (auto, auto, auto, auto),
  [*试件编号*], [*跨度 $L$ (mm)*], [*集中载荷 $P$ (N)*], [*最大弯矩 $M_"max"$ (N·m)*],
  [S-01], [500], [100], [12.50],
  [S-02], [600], [120], [18.00],
)
```

---

## 2. STEM Teaching Material & Layout QA Checklist

Before delivering any physics, math, or engineering handout/exam compiled via Typst:

1. **Run `check-stem` on the `.typ` file**:
   ```powershell
   uv run --no-project --with pymupdf python "<skill_dir>/scripts/document_ops.py" typst check-stem "<doc.typ>"
   ```
   - Every newly introduced symbol (e.g. $k_B$, $y_{\max}$, $I_z$, $\varepsilon_r$) MUST state its **Chinese name**, **SI/engineering unit**, and **physical meaning** on first appearance.
   - Every constitutive or mechanics formula MUST state **applicability conditions** (如理想气体、准静态、线弹性、小变形) and **positive direction / sign conventions** (正方向规定).
   - Worked examples MUST convert mixed engineering units (`mm`, `MPa`, `kN`, `g`, `℃`) consistently into SI (`m`, `Pa`, `N`, `kg`, `K`) before numerical division/multiplication.
2. **Run `check-layout` (or closed-loop `auto-repair`) on the compiled PDF**:
   ```powershell
   uv run --no-project --with pymupdf python "<skill_dir>/scripts/document_ops.py" pdf check-layout "<doc.pdf>"
   ```
   - Confirms zero text overlaps, zero wide-equation right-edge clipping, zero orphan headings at page bottoms, and all 3 horizontal rules present on three-line tables.
3. **Render preview PNGs and inspect visually**:
   - Run `document_ops.py pdf render "<doc.pdf>" "<png_dir>"` (automatically previews `min(5, total_pages)` pages) and inspect the PNG images with your available image viewer tool.

---

## 3. Common Typst Gotchas (Avoid These)

1. **Multi-letter subscripts in math**: Always quote multi-letter text subscripts (`M_"max"`, `sigma_"allow"`, `F_"cr"`) instead of `M_max` (`auto-fix` also detects and repairs this automatically).
2. **Never use cell `stroke: (x, y) => ...` + `table.hline()` together for three-line tables**: In Typst 0.15+, `table.hline` overrides adjacent cell border strokes and can suppress the `0.6pt` header divider. Always use `stroke: none` with explicit `table.hline(y: 0, ...)`, `table.hline(y: 1, ...)`, and `table.hline(...)`.
3. **Bold Chinese in SimSun**: `SimSun` has no native bold weight on Windows; use `SimHei` (`黑体`) or `Microsoft YaHei` for headings/bold emphasis: `#show strong: set text(font: ("Times New Roman", "SimHei"))`.
