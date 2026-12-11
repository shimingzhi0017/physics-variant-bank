---
name: physics-variant-bank
description: Use when creating targeted variant practice sets, personalized post-exam error worksheets, or revised solutions and printable PDF/Word handouts from high school physics exams, score sheets, lecture examples, or error sets（适用于高中物理试卷、例题、考后成绩明细与错题集的学情诊断、靶向变式出题、解析修订与 Typst PDF / 可选 DOCX 讲义制作）.
---

# 高中物理靶向变式题库

将试卷、例题或考后错题转化为以**物理建模、过程演化、临界判断与规律选择**为主线的深度靶向练习，以 **Markdown + LaTeX 母库**为单一事实源，默认通过 **Typst** 输出排版稳定、分页精确可查的印刷级 PDF（支持双卷学生版/教师版、课后单卷附简答与整班双面防混页打印包），按需提供简洁可编辑基线 DOCX。

## 四层解耦资产分工（按阶段按需读取）

| 层级 | 路径 | 职责与读取时机 |
| :--- | :--- | :--- |
| **1. 输入与诊断** | [scripts/extract_source_docx.py](scripts/extract_source_docx.py) | 阶段一直接运行（纯标准库）：支持 DOCX/DOC/PDF，还原 OMML 公式、导出题图并在含 PDF/MathType WMF 时自动渲染整页高清图 |
| | [references/diagnosis-protocol.md](references/diagnosis-protocol.md) | 考后个体/整班错题选编必读：Excel 得分明细 + 答题卡影像核验、推断边界声明、错题筛选规则、`学情诊断_{姓名}.md` 与整班批量双面打包规范 |
| **2. 命题与母库** | [references/physics-design.md](references/physics-design.md) | 建库阶段必读：默认同级等难锚定、建库结构二选一（原卷结构 vs 难题阶梯提问）、反同型测试、反数学化与书写底线 |
| | [scripts/select_subset.py](scripts/select_subset.py) | 按人选编专项练习直接运行（纯标准库）：从题库按题号抽题重排、识别多选、同步拷图，默认 `--layout template`，支持 `--strip-scores` 去除全卷（含小问）分值 |
| **3. 制图** | [references/drawing-and-qa.md](references/drawing-and-qa.md) | 阶段二必读：二维/三维与多子图路由、5 档预设、六大视觉公理与 Typst/DOCX 验收规范（含行距/题距/内联答案/批处理抽检铁律） |
| | [scripts/physics_draw.py](scripts/physics_draw.py) | 阶段二直接导入：300 DPI 纯黑白防压缩制图库（覆盖力学、函数图像、匀强场与 GB/T 4728 电路原语） |
| **4. 排版与交付** | [scripts/ensure_env.py](scripts/ensure_env.py) | 阶段二前置运行（纯标准库）：自检并自愈专用 Python venv、Linux 宋体/黑体 fontconfig 映射、`typst`/`pandoc`/`pdftoppm`/`pdfinfo`/`pdfunite`（可选 `--require-docx` 检 `libreoffice`） |
| | [templates/exam_template.typ](templates/exam_template.typ) | Typst 默认排版模板（单栏学生版统一 0.90 em 行/选项/小问距与 1.60 em 题距，双栏无标题教师版；支持 `work-space` 答题留白与 `<q-marker>` 坐标标记） |
| | [scripts/build_typst.py](scripts/build_typst.py) | **默认全流程主力工具**：`precheck`（纯标准库联检）、`compile`（编译 PDF + 分页清单 + 预览图，支持 `--work-space` / `--append-answers` / `--no-preview`）、`pack`（zip 打包）、`duplex-pack`（整班双面打印奇数页补白 + 合订本 + 分份双面 zip） |
| | [scripts/build_docx.py](scripts/build_docx.py) | 共享底层预检模块；**可选副线** `compile` 仅在明确要求 `.docx` 时输出简洁稳定基线 Word 文档 |

## 运行环境约定

- **纯标准库 Python 入口**（`extract_source_docx.py`、`select_subset.py`、`ensure_env.py`、`build_typst.py precheck`、`build_typst.py pack`、`build_typst.py duplex-pack`）：直接用 `python3` 运行，零第三方 Python 依赖（其中 `duplex-pack` 依赖系统 `typst` 与 `poppler-utils` 中的 `pdfinfo`/`pdfunite`）。
- **零配置自愈（换机必跑）：** 进入阶段二制图或编译前，先运行 `python3 scripts/ensure_env.py`（若本次需编译 DOCX 副线则加 `--require-docx`）。脚本自动补齐 `~/.local/share/physics-variant-bank-venv` 与 Linux 非破坏性 `宋体/黑体` 字体映射，并核查 `typst`/`pandoc`/`pdftoppm`/`pdfinfo`/`pdfunite`，输出 `VENV_PY`、`TYPST_BIN` 与 `[ENV PASS]` 后继续。
- **制图与编译脚本**（`physics_draw.py`、`build_typst.py compile`、`build_docx.py compile`）：统一使用 `ensure_env.py` 输出的 `VENV_PY`（默认 `~/.local/share/physics-variant-bank-venv/bin/python`）运行，确保 Pillow 拼接预览图与 Matplotlib 制图依赖完整。

## 工作模式与启动规则（先建库定结构，后按需导出）

- **全中文交互：** 汇报、澄清与交付文档均用简体中文；符号、公式、路径与命令保留规范写法。
- **建库阶段结构确认门（生成题库时统一决定，下游导出不再改题）：**
  - 无论输入为考试试卷还是课件/讲义例题，均走同一建库流程，**不另设题库类型**；**默认严格沿用原稿顺序 1:1 对应生成**（不擅自按题型或难度重排），且默认按**与原题同级等难**出题（支持显式指定 `降难巩固` / `等难变式` / `拔高进阶`）。范围未明确时简要给出选项：1) 全套逐题建库；2) 挑典型高频题建库；3) 仅输出原题考点诊断与答案核查表。
  - 当输入含**高难度压轴题、超纲数学运算或跨步较大的综合题**且用户未预先声明偏好时，**在生成题库前简要提问一次**二选一（若已声明则直接执行）：
    - **A. 严格按原题标准结构**：逐题保持原稿题型、题号顺序与小问格局不变；
    - **B. 按难度重构题目**：保留原题核心物理模型与考点，根据学段边界与目标难度灵活重构题型，或将高难/跨步过大的题目改写为 **2～4 步递进式阶梯小问**与过程引导（必要时经确认可将高难综合题拆为阶梯题型或替换同考点等难载体），帮助学生逐步破题（搭桥不泄题）。
- **题库定稿后的三种导出方式（面向单人或整班，无状态、不编序列号）：** 按 `YYYYMMDD_{卷名}/`（或指定目录）输出，**不再创建 `S00X` 序列号、不再维护 `series.json` 或 `题库入口.md`**。
  1. **全卷直出：** 将该套题库（`student_bank.md`、`teacher_bank.md` 与 `figs/`、`figs_sol/`）直接编译导出为一整套完整变式试卷（学生版 + 教师版详析 PDF）；
  2. **按人选编（双卷版）：** 针对个体错题先按 [references/diagnosis-protocol.md](references/diagnosis-protocol.md) 输出 `学情诊断_{姓名}.md`，运行 `select_subset.py --pick ... --layout template` 抽题拷图后分别编译学生版与教师版 PDF；
  3. **考后课后专项练习 / 整班批量选编（单卷附简答 + 双面打印包）：** 面向全班或多人发卷时，默认执行以下约定（用户未明示偏好时可简要一次性确认）：
     - **卷面去内部信息：** 标题用 `{姓名}周考考后专项练习`（去“靶向”等术语、去班级/总分/限时抬头），`select_subset.py` 加 `--strip-scores` 去除单题分值；分数与诊断仅留在教师侧 `学情诊断_{姓名}.md`；
     - **单卷附简答与答题留白：** 不单出教师版，编译学生版时传 `--append-answers teacher_bank.md`（选择题合并单行，非选择题每题一段、题号齐左，自适应间距尽量与末题同页）及 `--work-space`（实验题约 `2.0 cm`、计算题约 `3.0 cm`）；
     - **双面打印防混页打包：** 整班出卷后用 `build_typst.py duplex-pack` 自动为奇数页 PDF 末尾补 1 页空白 A4，生成 `{前缀}_合订本_双面.pdf` 与 `{前缀}_双面打印_{N}份.zip`（含 `打印说明.txt`），保证每人均从新纸正面起印、不会两人合占一张纸。

## 固定交付契约

- **产物清单：**
  - **建库 / 双卷导出：** `student_bank.md`、`teacher_bank.md`、`figs/fig_qXX.png`、`figs_sol/sol_qXX.png`、`{卷名}_学生版.typ/.pdf`、`{卷名}_教师版.typ/.pdf`、`*_preview.png`（验收后按需保留或清理）；
  - **考后单卷专项 / 整班批量：** 每生目录下为 `student_bank.md`、`teacher_bank.md`、`figs/`、`{姓名}周考考后专项练习.pdf` 与教师侧 `学情诊断_{姓名}.md`；整班另附总览 `说明.md` 与 `duplex-pack` 打印包（`*_合订本_双面.pdf`、`*_双面打印_{N}份.zip`）；
  - **可选 DOCX：** 仅在用户明确要求可编辑 Word 时额外生成 `.docx`。
- **学生版排题契约（严禁含原题号提示或答案）：**
  - 新出全卷与选编练习统一采用 `template` 版式：卷头仅 `# 标题` 一行（无副标题、无页眉）；全程连续编号 `**1.**`～`**N.**`，不设大题分节标题；多选题题干首部标注 `（多选）`；选项 `A.`～`D.` 顶格独立成段且空行分隔；
  - **分值口径（随原稿自然继承）：** 若原稿本身带分值（如整套考试试卷），常规双卷练习中选择题不标分值、非选择题题号后写 `（N 分）`；若原稿本身无分值（如课件/讲义例题）或属于**课后专项练习**（`select_subset.py --strip-scores`），则全卷不标分值、不凭空补造分数。
- **教师版（答案）固定骨架（与学生版 1:1 对应，直接输出题目对应答案，不附前置分析）：**
  - **严禁在答案前附带“原题考点诊断、答案核查与变式映射总览表”或任何前置题目分析**；无论全卷直出还是按人选编，一律从第 1 题直接输出题目对应的参考答案与解析；
  - 统一 `template` 版式：无卷首标题、无大题分节、无总览表与诊断表，直接为双栏逐题块；每题以 `**题号.** **【参考答案】 答案**` 起块（多小问答案另起一段，不加粗），块内固定顺序：**【参考答案】** $\to$ 教师解析图（按需） $\to$ **【分步解析】** $\to$ **【防错点拨】**；
  - 考后学情诊断仅单独输出为 `学情诊断_{姓名}.md`，绝不混入答案卷；`standard` 版式仅保留用于兼容读取旧版历史母库，新出试卷与答案禁止再使用。

## 默认排版参数一览（Typst 主线）

| 模式 (`--mode`) | 适用场景 | A4 页边距 | 正文与间距 | 分栏 | 题图与分页策略 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `student`（默认） | 学生版练习 / 错题卷 / 课后单卷 | 上下 `1.5 cm`，左右 `2.0 cm` | 五号宋体 `10.5 pt`；行/选项/小问距统一 `0.90 em`，题距统一 `1.60 em`；16 pt 单行标题 | 单栏 | 题干独占整栏（题号悬挂 1 字）；选择题普通图置选项右侧（宽 `4.5–5.2 cm`、高 ≤ `6.0 cm`），宽图/超长选项自动居中于题干与选项间，**单题锁定不跨页**；实验/计算题图紧随题干不分离，小问间可跨页；可选 `--work-space` 预留答题空位、`--append-answers` 附卷末简答 |
| `teacher`（默认） | 教师版答案与详析 | 上下 `1.4 cm`，左右 `1.27 cm` | 五号宋体 `10.5 pt`，单倍行距；无卷首标题；题块间距 `8.6 pt` | **双栏**，栏距 `0.9 cm` | 解析图居中（宽 ≤ `5.2 cm`、高 ≤ `4.8 cm`）；列表浅缩进；超宽行间公式自动等比微缩防越栏；分页清单区分左右栏统计留白 |
| `standard` | 旧版历史母库只读兼容（新卷禁用） | 上下 `2.0 cm`，左右 `2.2 cm` | 五号宋体 `10.5 pt`，1.25 倍行距；15 pt 标题 + 副标题 | 单栏 | 支持旧母库分节标题与全框线表格跨页重复表头 |

## 两阶段执行流程

### 阶段一：无损提取、学情诊断、实质变式定稿与双途径验算（先定题，后制图）
1. **全格式无损读取原题：**
   - 输入为 `.docx` / `.doc` / `.pdf` 时，先运行 `python3 scripts/extract_source_docx.py <源文件> --out-dir <临时目录>`；凡生成 `pages/page-*.png`，**必须逐页目视读取**，严禁仅凭丢失公式的纯文本判题；输入为照片/截图时直接目视精读原图。
   - 若为考后个体/整班定制，先按 [references/diagnosis-protocol.md](references/diagnosis-protocol.md) 完成得分明细与答题卡诊断并输出 `学情诊断_{姓名}.md`。
2. **生成变式题库或从已有题库选编：**
   - **新生成题库：** 若含高难度综合/超纲/压轴题且用户未声明偏好，先确认 **A. 严格按原题标准结构** 或 **B. 按难度重构题目**；读取 [references/physics-design.md](references/physics-design.md) 完成变式设计、三项反同型测试与反数学化审查，并编写独立 Python 脚本用第二途径交叉验算全部选项与数值，生成定稿 `student_bank.md` 与 `teacher_bank.md`；
   - **已有题库按人选编：** 直接运行 `python3 scripts/select_subset.py --student ... --teacher ... --pick ... --title "..." --out-dir ... --layout template`（课后专项练习加 `--strip-scores` 去分值），抽题重排与拷图，无需二次改题。
3. **阶段一语法与双卷 1:1 契约联检（纯标准库，必跑）：**
   ```bash
   python3 scripts/build_typst.py precheck student_bank.md teacher_bank.md
   ```
   自动识别 `template`（默认）或 `standard`（历史兼容），须同时输出 `[PRECHECK PASS]` 与 `[CONTRACT PASS]`。

### 阶段二：环境自检、纯黑白配图、Typst 一键编译与分页目视验收
1. **环境自检：** 运行 `python3 scripts/ensure_env.py`（须输出 `[ENV PASS]`；如本次额外要求 DOCX 再加 `--require-docx`）。
2. **制图（仅建库阶段执行）：** 新建题库时读取 [references/drawing-and-qa.md](references/drawing-and-qa.md)，调用 `VENV_PY` 与 `scripts/physics_draw.py` 逐图生成 300 DPI 纯黑白配图并目视核验；从已有题库按人抽题选编时图片已由 `select_subset.py` 自动同步，直接进入步骤 3。
3. **默认主线编译（Typst → PDF + 精确分页清单 + 逐页拼图）：**
   ```bash
   VENV_PY=~/.local/share/physics-variant-bank-venv/bin/python
   # 全卷或双卷选编
   $VENV_PY scripts/build_typst.py compile student_bank.md "{卷名}_学生版.pdf" --mode student
   $VENV_PY scripts/build_typst.py compile teacher_bank.md "{卷名}_教师版.pdf" --mode teacher

   # 课后专项练习（单卷附简略参考答案 + 非选择题预留答题空位；整班批量可加 --no-preview 提速）
   # 注意：--work-space 中的题号为抽题重排后的专项题号，也支持统一值（如 2.5）或通配（如 "*:3.0,3:2.0"）
   $VENV_PY scripts/build_typst.py compile student_bank.md "{姓名}周考考后专项练习.pdf" \
       --mode student --work-space "3:2.0,4:3.0" --append-answers teacher_bank.md
   ```
   须输出 `[PRECHECK PASS]` 与 `[TYPST PASS]`。
4. **目视终检与停止条件：**
   - 单卷/少量导出时打开 `*_preview.png` 逐页拼图肉眼检查；整班批量导出（>10 份）时结合 `--no-preview` 统计全班页数分布，并抽样 2–3 名代表学生用 `pdftoppm` 渲染后逐页核查行距、题距、小问完整度与答案齐左；
   - **停止条件（防返工空转）：** 优先交付第一版 PDF、预览拼图路径与完整分页清单给用户确认；仅对明显缺陷（如公式报错、3 行稀疏尾页）做最多 **2 轮**自动微调，严禁为追求单题毫米级微调无限循环。
5. **可选 DOCX 副线（仅用户明确需要 Word 时执行）：**
   ```bash
   $VENV_PY scripts/build_docx.py compile student_bank.md "{卷名}_学生版.docx" --layout template_student --expected-imgs N
   $VENV_PY scripts/build_docx.py compile teacher_bank.md "{卷名}_教师版.docx" --layout template_teacher --expected-imgs M
   ```
   DOCX 为简洁可编辑基线（图居中限宽、不绕排），交付时提醒用户在本地 Word/WPS 手动拖图收尾即可。
6. **多文件与双面打印打包交付：**
   ```bash
   # 普通多文件 zip（纯标准库）
   python3 scripts/build_typst.py pack 交付_YYYYMMDD.zip 文件1.pdf 文件2.pdf

   # 整班双面打印防混页打包（奇数页自动补空白 A4 → 合订本 + 双面分份 zip + 打印说明）
   python3 scripts/build_typst.py duplex-pack --out-dir ./交付 --prefix "行政班11.29周考考后专项练习" --also-single-zip 学生1.pdf 学生2.pdf ...
   ```
