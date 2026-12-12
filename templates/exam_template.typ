// 高中物理靶向变式题库 Typst 标准排版模板
// 三种版式模式：
//   - student  : A4，上下 1.5 cm、左右 2.0 cm，单栏，16 pt 单行居中标题，五号宋体（行/选项/小问距 0.90 em，题距 1.60 em）
//   - teacher  : A4，上下 1.4 cm、左右 1.27 cm，双栏（栏距 0.9 cm），无卷首标题，五号宋体（行内分式防压行，行距 0.48 em < 列表 0.50 em < 段距 0.55 em）
//   - standard : 旧版历史母库兼容模式（A4，上下 2.0 cm、左右 2.2 cm，单栏，支持分节标题、副标题与表格）

#let q-mark(num, pos) = context {
  let loc = here()
  let p = loc.position()
  [#metadata((
    num: num,
    pos: pos,
    page: loc.page(),
    x_cm: calc.round(p.x / 1cm, digits: 2),
    y_cm: calc.round(p.y / 1cm, digits: 2),
  )) <q-marker>]
}

// 内部辅助：按限宽与限高计算图片等比显示宽度，不拉伸不失真
#let fit-image(path, max-w: 5.0cm, max-h: 6.0cm) = context {
  let dims = measure(image(path))
  let w = dims.width
  let h = dims.height
  if w > 0pt and h > 0pt {
    let scale-w = max-w / w
    let scale-h = max-h / h
    let s = calc.min(scale-w, calc.min(scale-h, 1.0))
    image(path, width: w * s)
  } else {
    image(path, width: max-w)
  }
}

// 填空横线辅助函数（基线对齐）
#let blank(w: 2.2cm) = box(
  width: w,
  stroke: (bottom: 0.6pt + black),
  outset: (bottom: 1.5pt),
)

// 分节标题（主要用于 standard 全卷母库版式）
#let section-heading(body) = {
  block(width: 100%, breakable: false, above: 0.9em, below: 0.55em, sticky: true)[
    #text(font: "Noto Sans CJK SC", size: 11.5pt, weight: "bold")[#body]
  ]
}

// 主文档模板
#let exam-doc(
  mode: "student",
  title: none,
  subtitle: none,
  show-page-num: true,
  body,
) = {
  let is-teacher = (mode == "teacher")
  let is-standard = (mode == "standard")

  let margin-cfg = if is-teacher {
    (top: 1.4cm, bottom: 1.4cm, left: 1.27cm, right: 1.27cm)
  } else if is-standard {
    (top: 2.0cm, bottom: 2.0cm, left: 2.2cm, right: 2.2cm)
  } else {
    (top: 1.5cm, bottom: 1.5cm, left: 2.0cm, right: 2.0cm)
  }

  let leading-val = if is-teacher {
    0.48em
  } else if is-standard {
    0.75em
  } else {
    0.90em
  }

  let par-spacing = if is-teacher {
    0.55em
  } else if is-standard {
    0.52em
  } else {
    0.45em
  }

  let list-spacing = if is-teacher { 0.50em } else { 0.32em }

  let cols-count = if is-teacher { 2 } else { 1 }
  let col-gutter = if is-teacher { 0.9cm } else { 0cm }

  set page(
    paper: "a4",
    margin: margin-cfg,
    footer-descent: 38%,
    footer: if show-page-num {
      context {
        set align(center)
        set text(font: "Noto Serif CJK SC", size: 8.5pt, fill: luma(100))
        let current = counter(page).get().first()
        let total = counter(page).final().first()
        [第 #current 页 / 共 #total 页]
      }
    } else {
      none
    },
  )

  set text(
    font: ("Noto Serif CJK SC", "Libertinus Serif"),
    size: 10.5pt,
    lang: "zh",
    region: "cn",
    fill: black,
    top-edge: if is-teacher { "ascender" } else { "cap-height" },
    bottom-edge: if is-teacher { "descender" } else { "baseline" },
  )

  show: rest => if is-teacher {
    show math.equation.where(block: false): set text(top-edge: "bounds", bottom-edge: "bounds")
    rest
  } else {
    rest
  }

  set par(
    leading: leading-val,
    spacing: par-spacing,
    justify: true,
  )

  // 浅缩进列表，避免双栏解析左侧留白过大
  set list(indent: 0.35em, body-indent: 0.45em, spacing: list-spacing)
  set enum(indent: 0.35em, body-indent: 0.45em, spacing: list-spacing)

  // 全框线表格默认样式（用于 standard 教师版总览/诊断表或题内数据表）
  set table(
    stroke: 0.5pt + black,
    inset: (x: 5pt, y: 4pt),
    align: left + horizon,
  )
  show table.cell.where(y: 0): set text(font: "Noto Sans CJK SC", weight: "bold", size: 9.5pt)

  // 数学公式字体与间距微调；双栏教师版中超宽行间公式自动等比微缩至栏宽内，防止越栏压字
  show math.equation.where(block: true): it => {
    if is-teacher {
      block(width: 100%, above: 0.50em, below: 0.50em, breakable: false)[
        #layout(avail => context {
          let sz = measure(it)
          if sz.width > avail.width and sz.width > 0pt {
            let ratio = calc.max(avail.width / sz.width * 98%, 72%)
            align(center)[#scale(x: ratio, y: ratio, reflow: true)[#it]]
          } else {
            align(center)[#it]
          }
        })
      ]
    } else {
      block(width: 100%, above: 0.45em, below: 0.45em, breakable: false)[#it]
    }
  }

  // 卷首标题（教师版模板默认无标题；学生版为 16 pt 加粗单行居中）
  if title != none {
    let title-size = if is-standard { 15pt } else { 16pt }
    align(center)[
      #text(font: "Noto Serif CJK SC", size: title-size, weight: "bold")[#title]
      #if subtitle != none {
        v(3pt)
        text(font: "Noto Serif CJK SC", size: 10pt)[#subtitle]
      }
    ]
    v(if is-teacher { 8pt } else if is-standard { 6pt } else { 4pt })
  }

  if cols-count > 1 {
    columns(cols-count, gutter: col-gutter)[#body]
  } else {
    body
  }
}

// 渲染带悬挂缩进的单个选项
#let _render-opt(opt) = {
  block(width: 100%, inset: (left: 1.0em), above: 0em, below: 0.90em)[
    #par(hanging-indent: 1.35em, spacing: 0.35em)[#opt]
  ]
}

// 选择题排版函数：
// - 题干独占整栏（题号悬挂 1 字符）
// - 普通题图置于选项右侧空白，选项在左自然换行
// - 横向过宽或选项过长时，standalone-fig: true 切至题干与选项间居中
// - 整题锁定不跨页 (breakable: false)
#let mc-question(
  num,
  stem,
  options,
  fig: none,
  extra-figs: (),
  fig-width: 5.0cm,
  fig-max-height: 6.0cm,
  standalone-fig: false,
  standalone-max-w: 12.5cm,
) = {
  block(width: 100%, breakable: false, below: 1.60em)[
    #q-mark(num, "start")
    #par(hanging-indent: 1.25em, spacing: 0.90em)[#strong[#num.] #stem]
    #if fig == none {
      // 无配图的选择题：选项必须置于独立块中，否则首选项会被排进题干段落、
      // 与题干最后一行重叠（Typst 对段落后续块级元素的处理）。
      block(above: 0.90em, below: 0em)[
        #for opt in options {
          _render-opt(opt)
        }
      ]
    } else if standalone-fig or extra-figs.len() > 0 {
      v(0.2em)
      align(center)[#fit-image(fig, max-w: standalone-max-w, max-h: fig-max-height)]
      for ef in extra-figs {
        v(0.15em)
        align(center)[#fit-image(ef, max-w: standalone-max-w, max-h: fig-max-height)]
      }
      v(0.60em)
      for opt in options {
        _render-opt(opt)
      }
    } else {
      v(0.15em)
      grid(
        columns: (1fr, auto),
        column-gutter: 0.45cm,
        align: (left + top, right + top),
        [
          #for opt in options {
            _render-opt(opt)
          }
        ],
        [
          #fit-image(fig, max-w: fig-width, max-h: fig-max-height)
        ],
      )
    }
    #q-mark(num, "end")
  ]
}

// 内部辅助：拆分小问开头的 （N）/(N) 编号与正文（兼容纯 text 与 sequence）
#let _split-part-label(content) = {
  let pat = regex("^([（(]\\d+[）)])\\s*")
  if content.func() == text {
    let m = content.text.match(pat)
    if m != none {
      return (m.captures.at(0), [#content.text.slice(m.end)])
    }
  } else if content.has("children") and content.children.len() > 0 {
    let first = content.children.at(0)
    if first.func() == text {
      let m = first.text.match(pat)
      if m != none {
        let rest = first.text.slice(m.end)
        let tail = content.children.slice(1)
        let body = if rest != "" { [#rest] + tail.join() } else { tail.join() }
        return (m.captures.at(0), body)
      }
    }
  }
  return (none, content)
}

// 内部辅助：渲染单个小问（与 _render-opt 保持统一 1.0em 左缩进；定宽行内 box 锁死编号宽，
// 避免 justify 对全角括号不等量挤压，并与首行含分式的正文严格保持同一基线）
#let _render-part(part) = {
  if part.func() == block {
    block(width: 100%, inset: (left: 1.0em))[#part]
  } else {
    let (lbl, body) = _split-part-label(part)
    if lbl != none {
      let col-w = if lbl.clusters().len() > 3 { 2.45em } else { 1.95em }
      block(width: 100%, inset: (left: 1.0em))[
        #par(hanging-indent: col-w, spacing: 0.35em)[#box(width: col-w)[#lbl]#body]
      ]
    } else {
      block(width: 100%, inset: (left: 1.0em))[
        #par(hanging-indent: 2.0em, spacing: 0.35em)[#part]
      ]
    }
  }
}

// 实验/计算题排版函数：
// - 题干与配图紧随并锁定不分离 (breakable: false)
// - 各小问独立不劈裂，小问之间允许自然跨页以减少页底大片留白
// - 小问左缩进 1.0em（与选择题选项一致），编号采用定宽行内 box + 对应悬挂缩进严格对齐
#let calc-question(
  num,
  stem,
  parts,
  fig: none,
  extra-figs: (),
  fig-width: 8.5cm,
  fig-max-height: 6.0cm,
  work-space: 0pt,
) = {
  let has-ws = work-space > 0pt
  let stem-below = if parts.len() == 0 {
    if has-ws { 0pt } else { 1.60em }
  } else {
    0.90em
  }
  q-mark(num, "start")
  block(width: 100%, breakable: false, below: stem-below)[
    #par(hanging-indent: 1.25em, spacing: 0.90em)[#strong[#num.] #stem]
    #if fig != none {
      v(0.2em)
      align(center)[#fit-image(fig, max-w: fig-width, max-h: fig-max-height)]
      for ef in extra-figs {
        v(0.15em)
        align(center)[#fit-image(ef, max-w: fig-width, max-h: fig-max-height)]
      }
    }
    #if parts.len() == 0 {
      q-mark(num, "end")
    }
  ]
  for (i, part) in parts.enumerate() {
    let is-last = (i == parts.len() - 1)
    let part-below = if is-last {
      if has-ws { 0pt } else { 1.60em }
    } else {
      0.90em
    }
    block(width: 100%, breakable: false, below: part-below)[
      // 小问片段可能被 Pandoc 解析为 (1)(2)… 编号列表（Typst 中不可嵌入段落内，
      // 否则会被静默忽略导致小问整体丢失），故在块级直接展开。
      #_render-part(part)
      #if is-last { q-mark(num, "end") }
    ]
  }
  // 解答题/实验题下方预留答题空间：仅在 > 0pt 时生成固定高度块（跨页不被丢弃），
  // 并在末块统一保持 1.60em 题间距，与 mc-question 严格一致。
  if has-ws {
    block(height: work-space, width: 100%, above: 0pt, below: 1.60em)
  }
}

// 教师版逐题解析块：
// - 题块间默认留白 10 pt（参考答案 below 0.45 em，分步解析 below 0.55 em）
// - 解析图居中，默认限宽 <= 5.2 cm、限高 <= 4.8 cm
#let teacher-question(
  num,
  answer,
  analysis,
  tip: none,
  fig: none,
  extra-figs: (),
  fig-width: 5.2cm,
  fig-max-height: 4.8cm,
  multi-line-answer: false,
) = {
  q-mark(num, "start")
  block(width: 100%, breakable: false, below: 0.45em, sticky: true)[
    #if multi-line-answer {
      [#strong[#num. 【参考答案】]]
      v(0.25em)
      answer
    } else {
      [#strong[#num. 【参考答案】 #answer]]
    }
    #if fig != none {
      v(0.2em)
      align(center)[#fit-image(fig, max-w: fig-width, max-h: fig-max-height)]
      for ef in extra-figs {
        v(0.15em)
        align(center)[#fit-image(ef, max-w: fig-width, max-h: fig-max-height)]
      }
    }
  ]
  block(width: 100%, breakable: true, below: 0.55em)[
    #strong[【分步解析】]
    #analysis
  ]
  if tip != none {
    block(width: 100%, breakable: true, below: 10pt)[
      #strong[【防错点拨】] #tip
      #q-mark(num, "end")
    ]
  } else {
    block(width: 100%, breakable: false, below: 10pt)[
      #q-mark(num, "end")
    ]
  }
}
