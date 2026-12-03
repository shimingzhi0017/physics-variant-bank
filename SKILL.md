---
name: physics-variant-bank
description: Use when creating targeted variant practice sets, personalized post-exam error worksheets, or revised solutions and printable PDF/Word handouts from high school physics exams, score sheets, lecture examples, or error sets（适用于高中物理试卷、例题、考后成绩明细与错题集的学情诊断、靶向变式出题、解析修订与 Typst PDF / 可选 DOCX 讲义制作）.
---

# 高中物理靶向变式题库

将试卷、例题或考后错题转化为以**物理建模、过程演化、临界判断与规律选择**为主线的深度靶向练习，以 **Markdown + LaTeX 母库**为单一事实源，默认通过 **Typst** 输出排版稳定、分页精确可查的印刷级 PDF（学生版 + 教师版），按需提供简洁可编辑基线 DOCX。

## 四层解耦资产分工（按阶段按需读取）

| 层级 | 路径 | 职责与读取时机 |
| :--- | :--- | :--- |
| **1. 输入与诊断** | [scripts/extract_source_docx.py](scripts/extract_source_docx.py) | 阶段一直接运行（纯标准库）：支持 DOCX/DOC/PDF，还原 OMML 公式、导出题图并在含 PDF/MathType WMF 时自动渲染整页高清图 |
| | [references/diagnosis-protocol.md](references/diagnosis-protocol.md) | 考后个体错题选编必读：Excel 得分明细 + 答题卡影像核验、推断边界声明、错题筛选规则与 `学情诊断_{姓名}.md` 规范 |
| **2. 命题与母库** | [references/physics-design.md](references/physics-design.md) | 建库阶段必读：默认同级等难锚定、建库结构二选一（原卷结构 vs 难题阶梯提问）、反同型测试、反数学化与书写底线 |
| | [scripts/select_subset.py](scripts/select_subset.py) | 按人选编专项练习直接运行（纯标准库）：从题库按题号抽题重排、识别多选、同步拷图，默认输出 `--layout template` |
| **3. 制图** | [references/drawing-and-qa.md](references/drawing-and-qa.md) | 阶段二必读：二维/三维与多子图路由、5 档预设、六大视觉公理与 Typst/DOCX 验收规范 |
| | [scripts/physics_draw.py](scripts/physics_draw.py) | 阶段二直接导入：300 DPI 纯黑白防压缩制图库（覆盖力学、函数图像、匀强场与 GB/T 4728 电路原语） |
| **4. 排版与交付** | [scripts/ensure_env.py](scripts/ensure_env.py) | 阶段二前置运行（纯标准库）：自检并自愈专用 Python venv、Linux 宋体/黑体 fontconfig 映射、`typst`/`pandoc`/`pdftoppm`（可选 `--require-docx` 检 `libreoffice`） |
| | [templates/exam_template.typ](templates/exam_template.typ) | Typst 默认排版模板（严格对齐 12-02 学生版/教师版参考 PDF 样板，兼容 `standard` 全卷版式），内置 `<q-marker>` 坐标标记 |
| | [scripts/build_typst.py](scripts/build_typst.py) | **默认全流程主力工具**：`precheck`（纯标准库语法与双卷契约联检）、`compile`（转 `.typ` 编译 PDF、输出分页清单与拼接预览图）、`pack`（纯标准库 `zipfile` 打包） |
| | [scripts/build_docx.py](scripts/build_docx.py) | 共享底层预检模块；**可选副线** `compile` 仅在明确要求 `.docx` 时输出简洁稳定基线 Word 文档 |

## 运行环境约定

- **纯标准库脚本**（`extract_source_docx.py`、`select_subset.py`、`ensure_env.py`、`build_typst.py precheck`、`build_typst.py pack`）：直接用 `python3` 运行，零第三方依赖。
- **零配置自愈（换机必跑）：** 进入阶段二制图或编译前，先运行 `python3 scripts/ensure_env.py`（若本次需编译 DOCX 副线则加 `--require-docx`）。脚本自动补齐 `~/.local/share/physics-variant-bank-venv` 与 Linux 非破坏性 `宋体/黑体` 字体映射，并核查 `typst`/`pandoc`/`pdftoppm`，输出 `VENV_PY`、`TYPST_BIN` 与 `[ENV PASS]` 后继续。
- **制图与编译脚本**（`physics_draw.py`、`build_typst.py compile`、`build_docx.py compile`）：统一使用 `ensure_env.py` 输出的 `VENV_PY`（默认 `~/.local/share/physics-variant-bank-venv/bin/python`）运行，确保 Pillow 拼接预览图与 Matplotlib 制图依赖完整。

## 工作模式与启动规则（先建库定结构，后按需导出）

- **全中文交互：** 汇报、澄清与交付文档均用简体中文；符号、公式、路径与命令保留规范写法。
- **建库阶段结构确认门（生成题库时统一决定，下游导出不再改题）：**
  - 默认按**与原题同级等难**生成变式题库（支持显式指定 `降难巩固` / `等难变式` / `拔高进阶`）；范围未明确时简要给出选项：1) 全卷逐题建库；2) 挑典型高频题建库；3) 仅输出原卷考点诊断与答案核查表。
  - 当原卷含**高难度压轴题或跨步较大的综合题**且用户未预先声明偏好时，**在生成题库前简要提问一次**二选一（若已声明则直接执行）：
    - **A. 严格按原卷结构**：逐题保持原卷题型、题号格局与小问数量不变；
    - **B. 难题阶梯式提问引导**：保留原题核心物理模型与终极问题，直接在题库中把高难度题目调整为 **2～4 步递进式阶梯小问**与过程引导（必要时经确认可将跨步过大的高难综合选择题拆为阶梯引导题），帮助学生逐步破题（搭桥不泄题）。
- **题库定稿后的两种导出方式（面向多名考生，无状态、不编序列号）：** 按 `YYYYMMDD_{卷名}/`（或指定目录）输出，**不再创建 `S00X` 序列号、不再维护 `series.json` 或 `题库入口.md`**。
  1. **全卷直出：** 将该套题库（`student_bank.md`、`teacher_bank.md` 与 `figs/`、`figs_sol/`）直接编译导出为一整套完整变式试卷（学生版 + 教师版 PDF）；
  2. **按人选编专项练习：** 针对多名考生的各自错题（考后先按 [references/diagnosis-protocol.md](references/diagnosis-protocol.md) 输出各生 `学情诊断_{姓名}.md`）或指定部分题号，运行 `select_subset.py --pick ... --layout template` 直接从该题库抽题重排、同步拷图并编译专属专项练习（不对个别学生单独改题；若该卷尚未建库，先完成建库再按人抽题导出，多份成品可用 `build_typst.py pack` 一键打包）。

## 固定交付契约（默认对齐 12-02 参考 PDF 样板）

- **产物清单：** `student_bank.md`、`teacher_bank.md`、`figs/fig_qXX.png`、`figs_sol/sol_qXX.png`、`{卷名}_学生版.typ/.pdf`、`{卷名}_教师版.typ/.pdf`、`*_preview.png`（验收后按需保留或清理）；个体错题卷另含 `学情诊断_{姓名}.md`；**仅在用户要求可编辑 Word 时额外生成 `.docx`**。
- **学生版排题契约（严禁含原题号提示或答案）：**
  - 默认 `template` 版式：卷头仅 `# 标题` 一行（无副标题、无页眉）；全程连续编号 `**1.**`～`**N.**`，不设大题分节标题；选择题不标分值，非选择题题号后写 `（N 分）`；多选题题干首部标注 `（多选）`；选项 `A.`～`D.` 各占一段；
  - 完整全卷 `standard` 版式：允许保留副标题（满分/建议用时）与大题分节标题 `## 一、...`。
- **教师版（答案）固定骨架（与学生版 1:1 对应，直接输出题目对应答案，不附前置分析）：**
  - **严禁在答案前附带“原题考点诊断、答案核查与变式映射总览表”或任何前置题目分析**；无论全卷直出还是按人选编，一律从第 1 题直接输出题目对应的参考答案与解析；
  - 默认 `template` 版式：无卷首标题、无大题分节、无总览表与诊断表，直接为双栏逐题块；每题以 `**题号.** **【参考答案】 答案**` 起块（多小问答案另起一段，不加粗），块内固定顺序：**【参考答案】** $\to$ 教师解析图（按需） $\to$ **【分步解析】** $\to$ **【防错点拨】**；
  - 考后学情诊断仅单独输出为 `学情诊断_{姓名}.md`，绝不混入答案卷；`standard` 版式仅作旧版历史母库（如 `S003`）兼容读取保留，新出试卷与答案禁止再使用前置三段式分析结构。

## 默认排版参数一览（Typst 主线，严格对齐 12-02 样板）

| 模式 (`--mode`) | 适用场景 | A4 页边距 | 正文与行距 | 分栏 | 题图与分页策略 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `student`（默认） | 学生版练习/错题卷 | 上下 `1.5 cm`，左右 `2.0 cm` | 五号宋体 `10.5 pt`，1.5 倍行距；16 pt 单行标题 | 单栏 | 题干独占整栏（题号悬挂 1 字）；选择题普通图置选项右侧（宽 `4.5–5.2 cm`、高 ≤ `6.0 cm`），宽图/超长选项自动居中于题干与选项间，**单题锁定不跨页**；计算/实验题图紧随题干不分离，小问悬挂 3 字且问间可跨页 |
| `teacher`（默认） | 教师版答案与详析 | 上下 `1.4 cm`，左右 `1.27 cm` | 五号宋体 `10.5 pt`，单倍行距；无卷首标题；题块间距 `8.6 pt` | **双栏**，栏距 `0.9 cm` | 解析图居中（宽 ≤ `5.2 cm`、高 ≤ `4.8 cm`）；列表浅缩进；超宽行间公式自动等比微缩防越栏；分页清单区分左右栏统计留白 |
| `standard` | 旧版历史母库兼容（仅读取 `S003` 等既有母库） | 上下 `2.0 cm`，左右 `2.2 cm` | 五号宋体 `10.5 pt`，1.25 倍行距；15 pt 标题 + 副标题 | 单栏 | 全框线表格跨页自动重复表头（新卷禁止再生成前置诊断表） |

## 两阶段执行流程

### 阶段一：无损提取、学情诊断、实质变式定稿与双途径验算（先定题，后制图）
1. **全格式无损读取原题：**
   - 输入为 `.docx` / `.doc` / `.pdf` 时，先运行 `python3 scripts/extract_source_docx.py <源文件> --out-dir <临时目录>`；凡生成 `pages/page-*.png`，**必须逐页目视读取**，严禁仅凭丢失公式的纯文本判题；输入为照片/截图时直接目视精读原图。
   - 若为考后个体定制，先按 [references/diagnosis-protocol.md](references/diagnosis-protocol.md) 完成得分明细与答题卡诊断并输出 `学情诊断_{姓名}.md`。
2. **生成变式题库或从已有题库选编：**
   - **新生成题库：** 若含高难度综合/压轴题且用户未声明偏好，先确认 **A. 严格按原卷结构** 或 **B. 难题阶梯式提问引导**；读取 [references/physics-design.md](references/physics-design.md) 完成变式设计、三项反同型测试与反数学化审查，并编写独立 Python 脚本用第二途径交叉验算全部选项与数值，生成定稿 `student_bank.md` 与 `teacher_bank.md`；
   - **已有题库按人选编：** 直接运行 `python3 scripts/select_subset.py --student ... --teacher ... --pick ... --title "..." --out-dir ... --layout template` 抽题重排与拷图，无需二次改题。
3. **阶段一语法与双卷 1:1 契约联检（纯标准库，必跑）：**
   ```bash
   python3 scripts/build_typst.py precheck student_bank.md teacher_bank.md
   ```
   自动识别 `template`（12-02 样板）或 `standard`（含分节与双表），须同时输出 `[PRECHECK PASS]` 与 `[CONTRACT PASS]`。

### 阶段二：环境自检、纯黑白配图、Typst 一键编译与分页目视验收
1. **环境自检：** 运行 `python3 scripts/ensure_env.py`（须输出 `[ENV PASS]`；如本次额外要求 DOCX 再加 `--require-docx`）。
2. **制图（仅建库阶段执行）：** 新建题库时读取 [references/drawing-and-qa.md](references/drawing-and-qa.md)，调用 `VENV_PY` 与 `scripts/physics_draw.py` 逐图生成 300 DPI 纯黑白配图并目视核验；从已有题库按人抽题选编时图片已由 `select_subset.py` 自动同步，直接进入步骤 3。
3. **默认主线编译（Typst → PDF + 精确分页清单 + 逐页拼图）：**
   ```bash
   VENV_PY=~/.local/share/physics-variant-bank-venv/bin/python
   $VENV_PY scripts/build_typst.py compile student_bank.md "{卷名}_学生版.pdf" --mode student
   $VENV_PY scripts/build_typst.py compile teacher_bank.md "{卷名}_教师版.pdf" --mode teacher
   # 仅旧版历史母库兼容时改用 --mode standard；新卷全卷直出与专项练习统一用 --mode student / --mode teacher
   ```
   须输出 `[PRECHECK PASS]` 与 `[TYPST PASS]`。
4. **目视终检与停止条件：**
   - 打开生成的 `*_preview.png` 逐页拼图肉眼检查字形、公式、题图清晰度、双栏对齐与分页留白；
   - **停止条件（防返工空转）：** 优先交付第一版 PDF、预览拼图路径与完整分页清单给用户确认；仅对明显缺陷（如公式报错、3 行稀疏尾页）做最多 **2 轮**自动微调，严禁为追求单题毫米级微调无限循环。
5. **可选 DOCX 副线（仅用户明确需要 Word 时执行）：**
   ```bash
   $VENV_PY scripts/build_docx.py compile student_bank.md "{卷名}_学生版.docx" --layout template_student --expected-imgs N
   $VENV_PY scripts/build_docx.py compile teacher_bank.md "{卷名}_教师版.docx" --layout template_teacher --expected-imgs M
   ```
   DOCX 为简洁可编辑基线（图居中限宽、不绕排），交付时提醒用户在本地 Word/WPS 手动拖图收尾即可。
6. **多文件打包交付：** 当一次交付多份 PDF/DOCX 时，可用纯标准库打包命令生成单一 zip，并给出工作区可点击路径：
   ```bash
   python3 scripts/build_typst.py pack 交付_YYYYMMDD.zip 文件1.pdf 文件2.pdf
   ```
