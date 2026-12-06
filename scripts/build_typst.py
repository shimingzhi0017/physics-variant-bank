#!/usr/bin/env python3
"""
高中物理靶向变式题库 Typst 默认排版与验收编译脚本。

核心能力：
  1. 提供阶段一/二共享的纯标准库 `precheck` 子命令（自动识别 template / standard 双卷 1:1 契约）；
  2. 以 Markdown + LaTeX 母库（student_bank.md / teacher_bank.md）为单一事实源，
     批量转换为 Typst 源码（.typ），套用 templates/exam_template.typ；
  3. 调用 typst compile 输出印刷级 PDF（支持单题多图、非选择题 `--work-space` 答题留白、
     `--append-answers` 卷末附紧凑参考答案与 `--no-preview` 批量提速），利用 <q-marker> 查询每页
     （含双栏左右栏）精确起止题号、Y 坐标范围与页底留白，生成逐页拼接预览图 *_preview.png；
  4. 提供 `pack`（纯标准库 zip 打包）与 `duplex-pack`（整班双面打印奇数页补白 + 合订本 + 分份双面 zip）。

用法：
  # 1. 阶段一语法与双卷 1:1 契约联检（纯标准库，自动识别 template / standard）
  python3 scripts/build_typst.py precheck student_bank.md teacher_bank.md

  # 2. 编译学生版与教师版（--mode 默认 auto 自动识别学生/教师版，亦可显式传 student / teacher / standard）
  ~/.local/share/physics-variant-bank-venv/bin/python scripts/build_typst.py compile student_bank.md 输出_学生版.pdf --mode student
  ~/.local/share/physics-variant-bank-venv/bin/python scripts/build_typst.py compile teacher_bank.md 输出_教师版.pdf --mode teacher

  # 2b. 课后专项练习（单卷附卷末简答 + 非选择题预留答题空位；批量编译可加 --no-preview）
  ~/.local/share/physics-variant-bank-venv/bin/python scripts/build_typst.py compile student_bank.md 姓名周考考后专项练习.pdf \
      --mode student --work-space "3:2.0,4:3.0" --append-answers teacher_bank.md

  # 3. 打包交付 zip 或整班双面防混页打印包
  python3 scripts/build_typst.py pack 交付包.zip 文件1.pdf 文件2.pdf
  python3 scripts/build_typst.py duplex-pack --out-dir ./交付 --prefix "周考考后专项练习" --also-single-zip 学生1.pdf 学生2.pdf
"""
import argparse
import json
import math
import os
import re
import shutil
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
TEMPLATE_PATH = SKILL_ROOT / 'templates' / 'exam_template.typ'

# 复用 build_docx.py 的单一事实源 Markdown 预检与双卷契约联检
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))
from build_docx import (  # noqa: E402
    _is_teacher_markdown,
    _split_pipe_row_math_safe,
    precheck_markdown,
    run_pair_audit,
)

A4_HEIGHT_CM = 29.7
A4_MID_X_CM = 10.5
MODE_BOTTOM_MARGIN_CM = {
    'student': 1.5,
    'teacher': 1.4,
    'standard': 2.0,
}

FRAG_SENTINEL = 'PVBFRAGSEP9X'
IMG_LINE_RE = re.compile(r'^!\[([^\]]*)\]\(([^)]+)\)(?:\{([^}]*)\})?\s*$')
WIDTH_CM_RE = re.compile(r'width\s*=\s*([0-9.]+)\s*cm')


def find_typst_bin() -> str:
    """查找 typst 可执行文件（优先 PATH，其次 ~/.local/bin/typst）。"""
    found = shutil.which('typst')
    if found:
        return found
    local_bin = Path.home() / '.local' / 'bin' / 'typst'
    if local_bin.is_file():
        return str(local_bin)
    raise RuntimeError(
        '未检测到 typst 命令，请先运行 `python3 scripts/ensure_env.py` 安装或检查 ~/.local/bin/typst。'
    )


def run_cmd(cmd: list[str], input_text: str | None = None) -> str:
    res = subprocess.run(cmd, input=input_text, capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError(f"命令执行失败：{' '.join(cmd)}\n{res.stderr.strip()}")
    return res.stdout


def png_dimensions(path: Path) -> tuple[int, int] | None:
    """纯标准库读取 PNG 像素宽高，用于判断图幅宽高比。"""
    try:
        with open(path, 'rb') as f:
            header = f.read(24)
        if len(header) >= 24 and header[:8] == b'\x89PNG\r\n\x1a\n':
            w, h = struct.unpack('>II', header[16:24])
            return int(w), int(h)
    except OSError:
        pass
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.size
    except Exception:
        return None


def _est_cjk_chars(md_text: str) -> float:
    """估算单行选项的等效中文全角字符数，用于判定左栏是否会折成 3 行以上。"""
    s = re.sub(r'\\(?:mathrm|dfrac|frac|sqrt|sin|cos|tan|left|right)\b', '', md_text)
    s = re.sub(r'[$\\{}^_]', '', s)
    total = 0.0
    for ch in s:
        if ord(ch) > 127:
            total += 1.0
        else:
            total += 0.52
    return total


def _preprocess_md_for_pandoc(text: str) -> tuple[str, dict[str, str]]:
    """
    在送入 Pandoc 前将连续 4 个及以上下划线填空线替换为占位符，
    避免被 Pandoc 解析为强调标记，后处理阶段还原为 #blank(w: ...)。
    """
    replacements: dict[str, str] = {}

    def _blank_repl(m: re.Match) -> str:
        n = len(m.group(0))
        w = '1.6cm' if n <= 6 else ('2.2cm' if n <= 10 else '2.8cm')
        key = f'PVBBLANKTOK{len(replacements)}Z'
        replacements[key] = f'#blank(w: {w})'
        return key

    out = re.sub(r'_{4,}', _blank_repl, text)
    return out, replacements


def _fix_upright_call(inner: str) -> str:
    """
    修复 Pandoc 3.1.3 输出的 `upright(k g)` / `upright(m slash s^2)` 等正体空格问题，
    使物理单位、下标、点名紧密排版。
    """
    s = inner.strip()
    if not s:
        return ''
    # 含中文直接保留 upright(...)
    if any('\u4e00' <= ch <= '\u9fff' for ch in s):
        s = re.sub(r'(?<=[A-Za-z0-9])\s+(?=[A-Za-z0-9])', '', s)
        return f'upright({s})'
    raw_tokens = s.split()
    tokens = ['/' if t == 'slash' else t for t in raw_tokens]

    joined_no_space = ''.join(tokens)
    m_paren_pow = re.fullmatch(r'\(([A-Za-z][A-Za-z0-9/]*)\)\^([0-9\-]+|\([^)]+\))', joined_no_space)
    if m_paren_pow and all(re.fullmatch(r'[A-Za-z0-9/\(\)\^\-]+', t) for t in tokens):
        return f'("{m_paren_pow.group(1)}")^{m_paren_pow.group(2)}'

    out_parts: list[str] = []
    buf: list[str] = []

    def flush_buf():
        if not buf:
            return
        chunk = ''.join(buf)
        buf.clear()
        m_pow = re.fullmatch(r'([A-Za-z][A-Za-z0-9/\.\-]*)\^([0-9\-]+|\([^)]+\))', chunk)
        if m_pow:
            out_parts.append(f'"{m_pow.group(1)}"^{m_pow.group(2)}')
        else:
            out_parts.append(f'"{chunk}"')

    for tok in tokens:
        if re.fullmatch(r'[A-Za-z0-9/]', tok):
            buf.append(tok)
        elif re.fullmatch(r'[A-Za-z]\^([0-9\-]+|\([^)]+\))', tok):
            buf.append(tok)
            flush_buf()
        else:
            flush_buf()
            if tok in ('mu', 'Omega', 'Delta', 'alpha', 'beta', 'gamma', 'theta', 'lambda', 'pi'):
                out_parts.append(f'upright({tok})')
            else:
                out_parts.append(tok)
    flush_buf()
    return ' '.join(out_parts)


def _postprocess_typst_math(math_body: str) -> str:
    """对 Pandoc 生成的 Typst 数学表达式做物理排版精修。"""
    s = math_body
    # 角度符号 `^compose` -> `degree`
    s = re.sub(r'\^compose\b', ' degree', s)
    # 核物理前置上下标 `zws_92^235 upright(U)` -> `attach("U", tl: 235, bl: 92)`
    s = re.sub(
        r'zws_([0-9A-Za-z]+|\([^)]+\))\^([0-9A-Za-z]+|\([^)]+\))\s+(upright\([^)]+\)|"[^"]+"|[A-Za-z]+)',
        lambda m: f'attach({m.group(3)}, tl: {m.group(2)}, bl: {m.group(1)})',
        s,
    )
    # 修复 `upright(...)` 内部字符间隙
    def _upright_repl(m: re.Match) -> str:
        return _fix_upright_call(m.group(1))

    s = re.sub(r'upright\(([^()]+)\)', _upright_repl, s)
    # 修复 Pandoc 3.1.3 对 `\begin{cases}...\end{cases}` 漏写 cases(...) 的缺陷
    # Pandoc 输出形如 `{A \ B`（单左花括号配换行符 `\`）
    stripped = s.strip()
    if stripped.startswith('{') and not stripped.endswith('}') and '\\' in stripped:
        inner = stripped[1:].strip()
        parts = [p.strip() for p in re.split(r'\\\s*\n?', inner) if p.strip()]
        if len(parts) >= 2:
            s = ' cases(' + ', '.join(parts) + ') '
    return s


def _postprocess_typst_fragment(typ_text: str, blank_map: dict[str, str]) -> str:
    """修复数学表达式、还原填空横线占位符并清理多余 Pandoc 包装。"""
    # 逐个数学段 $...$ 后处理（区分行间 `$ ... $` 与行内 `$...$`）
    def _math_repl(m: re.Match) -> str:
        full = m.group(0)
        inner = full[1:-1]
        is_block = inner.startswith(' ') and inner.endswith(' ')
        fixed = _postprocess_typst_math(inner)
        if is_block:
            return f'$ {fixed.strip()} $'
        return f'${fixed.strip()}$'

    out = re.sub(r'(?<!\\)\$[^$]+?(?<!\\)\$', _math_repl, typ_text)

    for key, val in blank_map.items():
        out = out.replace(key, val)
    # 清理 Pandoc 有时在行首添加的无害空白
    return out.strip()


def batch_md_to_typst(fragments: list[str]) -> list[str]:
    """
    通过单次 Pandoc 调用批量将 Markdown+LaTeX 片段转为 Typst 内容块，
    大幅提升整卷转换速度并保持公式解析一致性。
    """
    if not fragments:
        return []
    if not shutil.which('pandoc'):
        raise RuntimeError('未检测到 pandoc 命令，请先安装 pandoc（用于 LaTeX 公式转 Typst）。')

    prepped = []
    blank_maps = []
    for frag in fragments:
        p_txt, bmap = _preprocess_md_for_pandoc(frag.strip())
        prepped.append(p_txt if p_txt else 'PVBEMPTYFRAG')
        blank_maps.append(bmap)

    joined = f'\n\n{FRAG_SENTINEL}\n\n'.join(prepped)
    raw = run_cmd(
        ['pandoc', '-f', 'markdown-implicit_figures', '-t', 'typst', '--wrap=none'],
        input_text=joined,
    )

    parts = re.split(rf'\s*{FRAG_SENTINEL}\s*', raw.strip())
    if len(parts) != len(fragments):
        # 兜底：若分隔数量意外不匹配，退回逐条转换保证不丢内容
        out = []
        for p_txt, bmap in zip(prepped, blank_maps):
            if p_txt == 'PVBEMPTYFRAG':
                out.append('')
                continue
            r = run_cmd(
                ['pandoc', '-f', 'markdown-implicit_figures', '-t', 'typst', '--wrap=none'],
                input_text=p_txt,
            )
            out.append(_postprocess_typst_fragment(r, bmap))
        return out

    results = []
    for part, bmap, p_txt in zip(parts, blank_maps, prepped):
        if p_txt == 'PVBEMPTYFRAG':
            results.append('')
        else:
            results.append(_postprocess_typst_fragment(part, bmap))
    return results


def _typst_str(s: str) -> str:
    return json.dumps(s, ensure_ascii=False)


def _extract_img_line(line: str) -> tuple[str, float | None] | None:
    m = IMG_LINE_RE.match(line.strip())
    if not m:
        return None
    img_path = m.group(2).strip()
    attr = m.group(3) or ''
    mw = WIDTH_CM_RE.search(attr)
    w_cm = float(mw.group(1)) if mw else None
    return img_path, w_cm


def _decide_mc_fig_layout(
    img_abs: Path,
    md_width_cm: float | None,
    options_md: list[str],
) -> tuple[bool, float, str]:
    """
    判定选择题配图放选项右侧（side）还是独立居中（standalone）。
    返回 (standalone_fig, target_width_cm, reason)。
    """
    dims = png_dimensions(img_abs)
    ar = (dims[0] / dims[1]) if (dims and dims[1] > 0) else 1.2
    max_opt_chars = max((_est_cjk_chars(o) for o in options_md), default=0.0)

    # 1. 多子图矩阵/宽双图（grid/dual，通常标宽 >= 13.5cm）或极扁宽图（ar >= 2.0）
    if (md_width_cm is not None and md_width_cm >= 13.5) or ar >= 2.0:
        w = min(md_width_cm or 13.5, 14.8)
        return True, w, f'宽图/多子图独立居中 (md_w={md_width_cm}, ar={ar:.2f})'

    # 2. wide 宽幅单图（>= 12.5cm 且偏扁 ar >= 1.65）缩到 5cm 易失真
    if md_width_cm is not None and md_width_cm >= 12.5 and ar >= 1.65:
        return True, min(md_width_cm, 12.5), f'扁宽图独立居中 (md_w={md_width_cm}, ar={ar:.2f})'

    # 3. 选项极长：在 11.5cm 左栏（每行约 28 全角字）下会超过 2.3 行（即折成 3 行以上）
    if max_opt_chars > 58.0:
        w = min(md_width_cm or 10.2, 12.0)
        return True, w, f'选项过长会超两行，独立居中 (est_chars={max_opt_chars:.0f})'

    # 4. 默认选项右侧并排：根据长宽比温和收宽（4.6~5.2 cm），避免图抢版面
    if ar >= 1.35:
        side_w = 5.2
    elif ar <= 0.9:
        side_w = 4.5
    else:
        side_w = 4.9
    return False, side_w, f'选项右侧并排 (width={side_w}cm, ar={ar:.2f}, max_opt={max_opt_chars:.0f}字)'


def parse_student_markdown(md_text: str) -> dict:
    """解析学生版 Markdown，返回标题、副标题与按顺序排列的分节/题目项。"""
    lines = md_text.splitlines()
    title = None
    subtitle_parts = []
    items = []  # {'kind': 'section', 'text': ...} | {'kind': 'question', ...}

    cur_q = None
    buf: list[str] = []

    def flush_q():
        nonlocal cur_q, buf
        if cur_q is None:
            return
        num, first_rest = cur_q
        q_lines = [first_rest.strip()] + buf
        stem_lines: list[str] = []
        options: list[str] = []
        parts: list[str] = []
        figs: list[tuple[str, float | None]] = []
        # 含 (1)(2)… 小问的题（如实验题内嵌 A–D 选项）不得被误判为整题选择题，
        # 否则专题渲染会丢弃全部小问；此时 A–D 行并入当前小问正文。
        has_parts = any(re.match(r'^[（(]\d+[）)]', s.strip())
                        for s in q_lines if s.strip())

        state = 'stem'
        for raw_ln in q_lines:
            st = raw_ln.strip()
            if not st or st == '---':
                if state == 'stem' and stem_lines and stem_lines[-1] != '':
                    stem_lines.append('')
                continue
            img = _extract_img_line(st)
            if img:
                figs.append(img)
                continue
            if re.match(r'^[A-D]\.\s+', st):
                if has_parts and state == 'parts':
                    # 用反斜杠硬换行保持每个选项独立成行（否则 Pandoc 会把
                    # A–D 合并进同一段），同时避免被解析为整题选项而丢弃小问。
                    parts[-1] += '\\\n' + st
                    continue
                state = 'options'
                options.append(st)
                continue
            if re.match(r'^[（(]\d+[）)]', st):
                state = 'parts'
                parts.append(st)
                continue
            if state == 'options' and options:
                options[-1] += ' ' + st
            elif state == 'parts' and parts:
                parts[-1] += '\n' + st
            else:
                stem_lines.append(st)

        items.append({
            'kind': 'question',
            'num': num,
            'stem': '\n\n'.join(p for p in '\n'.join(stem_lines).split('\n\n') if p.strip()),
            'options': options,
            'parts': parts,
            'figs': figs,
        })
        cur_q = None
        buf = []

    seen_first_item = False
    for line in lines:
        st = line.strip()
        if not seen_first_item and st.startswith('# ') and title is None:
            title = st[2:].strip()
            continue
        if st.startswith('## '):
            flush_q()
            seen_first_item = True
            items.append({'kind': 'section', 'text': st[3:].strip()})
            continue
        m_q = re.match(r'^\*\*(\d+)\.\*\*(.*)$', st)
        if m_q:
            flush_q()
            seen_first_item = True
            cur_q = (int(m_q.group(1)), m_q.group(2))
            buf = []
            continue
        if cur_q is not None:
            buf.append(line)
        elif not seen_first_item and st and st != '---':
            subtitle_parts.append(st)

    flush_q()
    return {
        'title': title,
        'subtitle': '　'.join(subtitle_parts) if subtitle_parts else None,
        'items': items,
    }


def parse_teacher_flat_markdown(md_text: str) -> list[dict]:
    """解析模板版式（无分节、无总览表）教师版逐题块。"""
    blocks = []
    cur_num = None
    buf: list[str] = []

    def flush():
        nonlocal cur_num, buf
        if cur_num is None:
            return
        blocks.append(_parse_single_teacher_block(cur_num, buf))
        cur_num = None
        buf = []

    for line in md_text.splitlines():
        st = line.strip()
        m_q = re.match(r'^\*\*(\d+)\.\*\*\s*(?:\*\*)?【参考答案】(.*)$', st)
        if m_q:
            flush()
            cur_num = int(m_q.group(1))
            rest = re.sub(r'^\*\*\s*', '', m_q.group(2).strip())
            if rest.endswith('**') and not rest.startswith('**'):
                rest = rest[:-2].strip()
            buf = [f'__ANS_FIRST__ {rest}']
            continue
        if cur_num is not None:
            buf.append(line)
    flush()
    return blocks


def _parse_single_teacher_block(num: int, lines: list[str]) -> dict:
    ans_first = ''
    ans_extra: list[str] = []
    figs: list[tuple[str, float | None]] = []
    analysis_lines: list[str] = []
    tip_lines: list[str] = []

    section = 'answer'
    for raw_ln in lines:
        st = raw_ln.strip()
        if st.startswith('__ANS_FIRST__'):
            ans_first = st[len('__ANS_FIRST__'):].strip()
            continue
        if st == '---':
            continue
        if re.match(r'^(?:\*\*)?【参考答案】(?:\*\*)?', st):
            section = 'answer'
            tail = re.sub(r'^(?:\*\*)?【参考答案】\**\s*', '', st).strip()
            if tail.endswith('**') and not tail.startswith('**'):
                tail = tail[:-2].strip()
            if tail:
                ans_first = tail
            continue
        if re.match(r'^(?:\*\*)?【分步解析】(?:\*\*)?', st):
            section = 'analysis'
            tail = re.sub(r'^(?:\*\*)?【分步解析】\**\s*', '', st).strip()
            if tail:
                analysis_lines.append(tail)
            continue
        if re.match(r'^(?:\*\*)?【防错点拨】(?:\*\*)?', st):
            section = 'tip'
            tail = re.sub(r'^(?:\*\*)?【防错点拨】\**\s*', '', st).strip()
            if tail:
                tip_lines.append(tail)
            continue

        img = _extract_img_line(st)
        if img:
            figs.append(img)
            continue

        if section == 'answer':
            if st:
                ans_extra.append(st)
        elif section == 'analysis':
            analysis_lines.append(raw_ln)
        elif section == 'tip':
            tip_lines.append(raw_ln)

    if ans_first and not ans_extra:
        answer_md = ans_first
        multi_line_ans = False
    else:
        parts = ([ans_first] if ans_first else []) + ans_extra
        answer_md = '\n\n'.join(parts)
        multi_line_ans = True

    return {
        'num': num,
        'answer': answer_md,
        'multi_line_answer': multi_line_ans,
        'figs': figs,
        'analysis': '\n'.join(analysis_lines).strip(),
        'tip': '\n'.join(tip_lines).strip() or None,
    }


def parse_teacher_standard_markdown(md_text: str) -> dict:
    """解析旧版三段结构（总览表 + 诊断映射表 + 逐题详析）教师版 Markdown。"""
    lines = md_text.splitlines()
    title = None
    pre_sec3_blocks: list[dict] = []  # section / table / para
    questions: list[dict] = []

    in_sec3 = False
    cur_num = None
    q_buf: list[str] = []
    tbl_buf: list[str] = []
    para_buf: list[str] = []

    def flush_para():
        nonlocal para_buf
        txt = '\n'.join(para_buf).strip()
        if txt:
            pre_sec3_blocks.append({'kind': 'markdown', 'text': txt})
        para_buf = []

    def flush_tbl():
        nonlocal tbl_buf
        if tbl_buf:
            pre_sec3_blocks.append({'kind': 'table', 'lines': list(tbl_buf)})
        tbl_buf = []

    def flush_q():
        nonlocal cur_num, q_buf
        if cur_num is not None:
            questions.append(_parse_single_teacher_block(cur_num, q_buf))
        cur_num = None
        q_buf = []

    for line in lines:
        st = line.strip()
        if not in_sec3 and title is None and st.startswith('# '):
            title = st[2:].strip()
            continue
        if st.startswith('## 三、') or ('逐题' in st and st.startswith('## ')):
            flush_para()
            flush_tbl()
            pre_sec3_blocks.append({'kind': 'section', 'text': st[3:].strip()})
            in_sec3 = True
            continue
        if not in_sec3:
            if st.startswith('## '):
                flush_para()
                flush_tbl()
                pre_sec3_blocks.append({'kind': 'section', 'text': st[3:].strip()})
                continue
            if st == '---':
                flush_para()
                flush_tbl()
                continue
            if st.startswith('|'):
                flush_para()
                tbl_buf.append(st)
                continue
            if tbl_buf:
                flush_tbl()
            para_buf.append(line)
        else:
            m_q = re.match(r'^###\s*(?:\*\*(\d+)\.?\*\*|(\d+)\.)', st)
            if m_q:
                flush_q()
                cur_num = int(m_q.group(1) or m_q.group(2))
                q_buf = []
                continue
            if cur_num is not None:
                q_buf.append(line)

    flush_para()
    flush_tbl()
    flush_q()
    return {'title': title, 'pre_blocks': pre_sec3_blocks, 'questions': questions}


def _build_typst_table(tbl_lines: list[str], convert_fn) -> str:
    """将 Markdown 管道表格转为带 table.header 跨页重复表头的 Typst #table(...)。"""
    rows = []
    aligns = []
    for ln in tbl_lines:
        cells = _split_pipe_row_math_safe(ln)
        if not cells:
            continue
        if all(re.fullmatch(r':?-{2,}:?', c.replace(' ', '')) for c in cells):
            for c in cells:
                cs = c.strip()
                if cs.startswith(':') and cs.endswith(':'):
                    aligns.append('center')
                elif cs.endswith(':'):
                    aligns.append('right')
                else:
                    aligns.append('left')
            continue
        rows.append(cells)

    if not rows:
        return ''
    ncols = max(len(r) for r in rows)
    # 归一化列数
    norm_rows = [r + [''] * (ncols - len(r)) for r in rows]
    flat_cells = [c for r in norm_rows for c in r]
    conv = convert_fn(flat_cells)

    # 列宽分配：若为 4 列诊断表，第 1 列窄，后 3 列等宽；若为多列选择题答案表，等分
    if ncols == 4 and any('核心考点' in c or '原题' in c for c in norm_rows[0]):
        col_spec = '(auto, 1fr, 0.9fr, 1.1fr)'
    elif ncols >= 6:
        col_spec = '(' + ', '.join(['auto'] + ['1fr'] * (ncols - 1)) + ')'
    else:
        col_spec = '(' + ', '.join(['auto'] * ncols) + ')'

    if len(aligns) == ncols:
        align_spec = '(' + ', '.join(aligns) + ')'
    else:
        align_spec = 'left'

    out = [
        '#block(width: 100%, above: 0.4em, below: 0.6em)[',
        '  #set text(size: 9pt)',
        f'  #table(columns: {col_spec}, align: {align_spec},',
        '    table.header(' + ', '.join(f'[{conv[j]}]' for j in range(ncols)) + '),',
    ]
    for r_idx in range(1, len(norm_rows)):
        base = r_idx * ncols
        row_typ = ', '.join(f'[{conv[base + j]}]' for j in range(ncols))
        out.append(f'    {row_typ},')
    out.append('  )')
    out.append(']')
    return '\n'.join(out)


def _rel_typst_path(target: Path, typ_dir: Path, root_dir: Path) -> str:
    """
    计算相对 `--root` 的根路径（以 `/` 开头）。
    Typst 中被导入模板 `exam_template.typ` 内调用 `image(path)` 时，相对路径会按模板目录解析；
    统一使用以 `/` 开头的根路径可确保同目录与跨目录编译都准确命中目标图片与模板。
    """
    rel_root = target.resolve().relative_to(root_dir.resolve())
    return '/' + rel_root.as_posix()


def _parse_work_space_spec(spec: str | None) -> tuple[float, dict[int, float]]:
    """解析解答/实验题预留答题空间配置：支持单一数值（如 '2.5'）或 '题号:厘米' 列表（如 '3:2.0,4:3.0' 或 '*:2.5,3:2.0'）。"""
    if not spec or not spec.strip():
        return 0.0, {}
    s = spec.strip()
    if ':' not in s:
        return max(0.0, float(s)), {}
    default_cm = 0.0
    per_q: dict[int, float] = {}
    for part in s.split(','):
        part = part.strip()
        if not part:
            continue
        k, v = part.split(':', 1)
        val = max(0.0, float(v.strip()))
        k = k.strip()
        if k == '*':
            default_cm = val
        else:
            per_q[int(k)] = val
    return default_cm, per_q


def extract_brief_answers(teacher_md: Path) -> list[tuple[int, str, bool]]:
    """从教师版 Markdown 提取每题简略参考答案，返回 [(题号, 单行答案文本, 是否纯选择题)]。"""
    md_text = teacher_md.read_text(encoding='utf-8')
    questions = parse_teacher_flat_markdown(md_text)
    if not questions:
        questions = parse_teacher_standard_markdown(md_text)['questions']
    cleaned: list[tuple[int, str, bool]] = []
    for q in questions:
        text = q['answer'].replace('**', '')
        text = re.sub(r'^\s*【参考答案】\s*', '', text)
        text = re.sub(r'^\((\d+)\)', r'（\1）', text, flags=re.M)
        ans_lines = [ln.strip().rstrip('；') for ln in text.splitlines() if ln.strip()]
        body = '；'.join(ans_lines).strip()
        is_choice = bool(re.fullmatch(r'[A-E]+', body))
        cleaned.append((q['num'], body, is_choice))
    return cleaned


def render_compact_answers_typst(
    answers: list[tuple[int, str, bool]],
    gap_max_cm: float = 9.5,
    margin_x_cm: float = 4.0,
) -> str:
    """生成附于学生卷末尾的紧凑型参考答案 Typst 片段（选择题合并单行，其余每题一段、题号齐左，自适应间距避免无谓单开末页）。"""
    choices = [(n, t) for n, t, c in answers if c]
    others = [(n, t) for n, t, c in answers if not c]
    conv = batch_md_to_typst([t for _, t in others]) if others else []
    body: list[str] = []
    if choices:
        seg = '　'.join(f'#strong[{n}.] {t}' for n, t in choices)
        body.append(f'#block(below: 1.0em)[#par[{seg}]]')
    for (num, _), frag in zip(others, conv):
        body.append(
            '#block(below: 1.0em)['
            '#par(hanging-indent: 1.7em)['
            f'#strong[{num}.] {frag.strip()}]]'
        )
    inner = (
        '#align(center)[#text(font: "Noto Serif CJK SC", size: 14pt, weight: "bold")[参考答案]]\n'
        '#v(0.9em)\n'
        '#set par(leading: 0.85em, spacing: 0.55em)\n'
        + '\n'.join(body)
        + '\n'
    )
    max_pt = max(17.0, gap_max_cm * 28.35)
    return (
        '#let ans-body = block(width: 100%)[\n' + inner + ']\n'
        '#context {\n'
        '  let remain = (page.height - here().position().y - page.margin.bottom) / 1pt\n'
        f'  let w = page.width - {margin_x_cm:.1f}cm\n'
        '  let h = measure(ans-body, width: w).height / 1pt\n'
        f'  v(calc.clamp(remain - h - 14, 17, {max_pt:.0f}) * 1pt)\n'
        '}\n'
        '#ans-body\n'
    )


def generate_student_typst(
    md_path: Path,
    out_typ: Path,
    mode: str,
    root_dir: Path,
    show_page_num: bool = True,
    work_space_default: float = 0.0,
    work_space_map: dict[int, float] | None = None,
    append_answers: Path | None = None,
    answer_gap_max_cm: float | None = None,
) -> list[str]:
    """将学生版 Markdown 转为 .typ 文件，返回每题配图排版决策日志。"""
    md_text = md_path.read_text(encoding='utf-8')
    parsed = parse_student_markdown(md_text)
    md_dir = md_path.parent.resolve()
    typ_dir = out_typ.parent.resolve()

    # 收集全部需转换的 Markdown+LaTeX 片段，一次批量调 Pandoc
    frags: list[str] = []
    frag_idx: dict[tuple, int] = {}

    def reg(key, text):
        frag_idx[key] = len(frags)
        frags.append(text)

    if parsed['subtitle'] and mode == 'standard':
        reg(('subtitle',), parsed['subtitle'])
    for i, item in enumerate(parsed['items']):
        if item['kind'] == 'section':
            reg(('sec', i), item['text'])
        else:
            reg(('stem', i), item['stem'])
            for j, opt in enumerate(item['options']):
                reg(('opt', i, j), opt)
            for j, pt in enumerate(item['parts']):
                reg(('part', i, j), pt)

    conv = batch_md_to_typst(frags)

    tpl_import = _rel_typst_path(TEMPLATE_PATH, typ_dir, root_dir)
    lines = [
        f'#import {_typst_str(tpl_import)}: exam-doc, mc-question, calc-question, section-heading, blank',
        '',
        '#show: exam-doc.with(',
        f'  mode: {_typst_str(mode)},',
        f'  title: {_typst_str(parsed["title"]) if parsed["title"] else "none"},',
    ]
    if mode == 'standard' and ('subtitle',) in frag_idx:
        lines.append(f'  subtitle: [{conv[frag_idx[("subtitle",)]]}],')
    lines.append(f'  show-page-num: {"true" if show_page_num else "false"},')
    lines.append(')')
    lines.append('')

    fig_logs: list[str] = []

    for i, item in enumerate(parsed['items']):
        if item['kind'] == 'section':
            if mode == 'standard':
                lines.append(f'#section-heading[{conv[frag_idx[("sec", i)]]}]')
                lines.append('')
            continue

        num = item['num']
        stem_t = conv[frag_idx[('stem', i)]]
        figs = item['figs']
        fig_arg = 'none'
        extra_fig_args: list[str] = []
        fig_abs = None
        fig_md_w = None
        if figs:
            raw_p, fig_md_w = figs[0]
            fig_abs = (md_dir / raw_p).resolve()
            fig_arg = _typst_str(_rel_typst_path(fig_abs, typ_dir, root_dir))
            for extra_p, _ in figs[1:]:
                ef_abs = (md_dir / extra_p).resolve()
                extra_fig_args.append(_typst_str(_rel_typst_path(ef_abs, typ_dir, root_dir)))

        if item['options']:
            opts_t = [conv[frag_idx[('opt', i, j)]] for j in range(len(item['options']))]
            if figs and fig_abs:
                standalone, target_w, reason = _decide_mc_fig_layout(fig_abs, fig_md_w, item['options'])
                if extra_fig_args:
                    standalone = True
                    target_w = max(target_w, min(fig_md_w or 10.2, 12.5))
                    reason += f' + 附加图 {len(extra_fig_args)} 张独立居中'
                fig_logs.append(f'第 {num} 题 (选择): {reason}')
                lines.append('#mc-question(')
                lines.append(f'  {num},')
                lines.append(f'  [{stem_t}],')
                lines.append('  (')
                for ot in opts_t:
                    lines.append(f'    [{ot}],')
                lines.append('  ),')
                lines.append(f'  fig: {fig_arg},')
                if extra_fig_args:
                    lines.append('  extra-figs: (' + ', '.join(extra_fig_args) + ',),')
                if standalone:
                    lines.append('  standalone-fig: true,')
                    lines.append(f'  standalone-max-w: {target_w:.1f}cm,')
                else:
                    lines.append(f'  fig-width: {target_w:.1f}cm,')
                lines.append(')')
            else:
                lines.append('#mc-question(')
                lines.append(f'  {num},')
                lines.append(f'  [{stem_t}],')
                lines.append('  (')
                for ot in opts_t:
                    lines.append(f'    [{ot}],')
                lines.append('  ),')
                lines.append(')')
            lines.append('')
        else:
            parts_t = [conv[frag_idx[('part', i, j)]] for j in range(len(item['parts']))]
            calc_w = min((fig_md_w or 9.0) * 0.78, 9.6) if figs else 8.0
            if figs:
                extra_note = f' + 附加图 {len(extra_fig_args)} 张' if extra_fig_args else ''
                fig_logs.append(f'第 {num} 题 (非选择): 紧随题干居中 (max_w={calc_w:.1f}cm, max_h=5.2cm){extra_note}')
            ws_cm = (work_space_map or {}).get(num, work_space_default)
            lines.append('#calc-question(')
            lines.append(f'  {num},')
            lines.append(f'  [{stem_t}],')
            lines.append('  (')
            for pt in parts_t:
                lines.append(f'    [{pt}],')
            lines.append('  ),')
            if figs:
                lines.append(f'  fig: {fig_arg},')
                if extra_fig_args:
                    lines.append('  extra-figs: (' + ', '.join(extra_fig_args) + ',),')
                lines.append(f'  fig-width: {calc_w:.1f}cm,')
                lines.append('  fig-max-height: 5.2cm,')
            if ws_cm > 0:
                lines.append(f'  work-space: {ws_cm:.1f}cm,')
            lines.append(')')
            lines.append('')

    if append_answers is not None:
        answers = extract_brief_answers(append_answers)
        if answers:
            has_ws = work_space_default > 0 or any(v > 0 for v in (work_space_map or {}).values())
            gap_cm = answer_gap_max_cm if answer_gap_max_cm is not None else (2.0 if has_ws else 9.5)
            margin_x_cm = 4.4 if mode == 'standard' else 4.0
            lines.append(render_compact_answers_typst(answers, gap_max_cm=gap_cm, margin_x_cm=margin_x_cm))

    out_typ.parent.mkdir(parents=True, exist_ok=True)
    out_typ.write_text('\n'.join(lines), encoding='utf-8')
    return fig_logs


def generate_teacher_typst(
    md_path: Path,
    out_typ: Path,
    mode: str,
    root_dir: Path,
    show_page_num: bool = True,
) -> list[str]:
    """将教师版 Markdown（支持 template 双栏无标题与 standard 三段结构）转为 .typ 文件。"""
    md_text = md_path.read_text(encoding='utf-8')
    md_dir = md_path.parent.resolve()
    typ_dir = out_typ.parent.resolve()
    tpl_import = _rel_typst_path(TEMPLATE_PATH, typ_dir, root_dir)
    fig_logs: list[str] = []

    if mode == 'teacher':
        questions = parse_teacher_flat_markdown(md_text)
        if not questions:
            # 容错：若传入三段结构母库，仍可提取逐题详析直接排为双栏教师版
            std_parsed = parse_teacher_standard_markdown(md_text)
            questions = std_parsed['questions']
        if not questions:
            raise ValueError(f'教师版未解析出任何题目块：{md_path}')

        frags: list[str] = []
        fmap: dict[tuple, int] = {}

        def reg(k, v):
            fmap[k] = len(frags)
            frags.append(v)

        for i, q in enumerate(questions):
            reg(('ans', i), q['answer'])
            reg(('ana', i), q['analysis'])
            if q['tip']:
                reg(('tip', i), q['tip'])

        conv = batch_md_to_typst(frags)

        lines = [
            f'#import {_typst_str(tpl_import)}: exam-doc, teacher-question, blank',
            '',
            '#show: exam-doc.with(',
            '  mode: "teacher",',
            '  title: none,',
            f'  show-page-num: {"true" if show_page_num else "false"},',
            ')',
            '',
        ]

        for i, q in enumerate(questions):
            num = q['num']
            ans_t = conv[fmap[('ans', i)]]
            ana_t = conv[fmap[('ana', i)]]
            tip_t = conv[fmap[('tip', i)]] if q['tip'] else None
            fig_arg = 'none'
            extra_fig_args: list[str] = []
            if q['figs']:
                fig_abs = (md_dir / q['figs'][0][0]).resolve()
                fig_arg = _typst_str(_rel_typst_path(fig_abs, typ_dir, root_dir))
                for extra_p, _ in q['figs'][1:]:
                    ef_abs = (md_dir / extra_p).resolve()
                    extra_fig_args.append(_typst_str(_rel_typst_path(ef_abs, typ_dir, root_dir)))
                extra_note = f' + 附加图 {len(extra_fig_args)} 张' if extra_fig_args else ''
                fig_logs.append(f'教师第 {num} 题: 解析图居中限宽 <= 5.2cm × 4.8cm{extra_note}')

            lines.append('#teacher-question(')
            lines.append(f'  {num},')
            lines.append(f'  [{ans_t}],')
            lines.append(f'  [{ana_t}],')
            if tip_t is not None:
                lines.append(f'  tip: [{tip_t}],')
            if fig_arg != 'none':
                lines.append(f'  fig: {fig_arg},')
                if extra_fig_args:
                    lines.append('  extra-figs: (' + ', '.join(extra_fig_args) + ',),')
            if q['multi_line_answer']:
                lines.append('  multi-line-answer: true,')
            lines.append(')')
            lines.append('')

        out_typ.parent.mkdir(parents=True, exist_ok=True)
        out_typ.write_text('\n'.join(lines), encoding='utf-8')
        return fig_logs

    # mode == 'standard'
    parsed = parse_teacher_standard_markdown(md_text)
    frags = []
    fmap = {}

    def reg(k, v):
        fmap[k] = len(frags)
        frags.append(v)

    for i, blk in enumerate(parsed['pre_blocks']):
        if blk['kind'] in ('section', 'markdown'):
            reg(('pre', i), blk['text'])
    for i, q in enumerate(parsed['questions']):
        reg(('ans', i), q['answer'])
        reg(('ana', i), q['analysis'])
        if q['tip']:
            reg(('tip', i), q['tip'])

    conv = batch_md_to_typst(frags)

    lines = [
        f'#import {_typst_str(tpl_import)}: exam-doc, teacher-question, section-heading, blank',
        '',
        '#show: exam-doc.with(',
        '  mode: "standard",',
        f'  title: {_typst_str(parsed["title"]) if parsed["title"] else "none"},',
        f'  show-page-num: {"true" if show_page_num else "false"},',
        ')',
        '',
    ]

    for i, blk in enumerate(parsed['pre_blocks']):
        if blk['kind'] == 'section':
            lines.append(f'#section-heading[{conv[fmap[("pre", i)]]}]')
            lines.append('')
        elif blk['kind'] == 'markdown':
            lines.append(conv[fmap[('pre', i)]])
            lines.append('')
        elif blk['kind'] == 'table':
            lines.append(_build_typst_table(blk['lines'], batch_md_to_typst))
            lines.append('')

    for i, q in enumerate(parsed['questions']):
        num = q['num']
        ans_t = conv[fmap[('ans', i)]]
        ana_t = conv[fmap[('ana', i)]]
        tip_t = conv[fmap[('tip', i)]] if q['tip'] else None
        fig_arg = 'none'
        extra_fig_args = []
        fig_w = 9.5
        if q['figs']:
            fig_abs = (md_dir / q['figs'][0][0]).resolve()
            fig_arg = _typst_str(_rel_typst_path(fig_abs, typ_dir, root_dir))
            for extra_p, _ in q['figs'][1:]:
                ef_abs = (md_dir / extra_p).resolve()
                extra_fig_args.append(_typst_str(_rel_typst_path(ef_abs, typ_dir, root_dir)))
            fig_w = min(q['figs'][0][1] or 9.5, 13.5)
            extra_note = f' + 附加图 {len(extra_fig_args)} 张' if extra_fig_args else ''
            fig_logs.append(f'教师第 {num} 题 (standard): 解析图居中 max_w={fig_w:.1f}cm{extra_note}')

        lines.append('#teacher-question(')
        lines.append(f'  {num},')
        lines.append(f'  [{ans_t}],')
        lines.append(f'  [{ana_t}],')
        if tip_t is not None:
            lines.append(f'  tip: [{tip_t}],')
        if fig_arg != 'none':
            lines.append(f'  fig: {fig_arg},')
            if extra_fig_args:
                lines.append('  extra-figs: (' + ', '.join(extra_fig_args) + ',),')
            lines.append(f'  fig-width: {fig_w:.1f}cm,')
            lines.append('  fig-max-height: 6.5cm,')
        if q['multi_line_answer']:
            lines.append('  multi-line-answer: true,')
        lines.append(')')
        lines.append('')

    out_typ.parent.mkdir(parents=True, exist_ok=True)
    out_typ.write_text('\n'.join(lines), encoding='utf-8')
    return fig_logs


def summarize_pagination(markers: list[dict], mode: str, total_pdf_pages: int | None = None) -> list[str]:
    """根据 <q-marker> 生成逐页精确分页清单（双栏教师版区分左/右栏）。"""
    if not markers:
        return ['未检测到题目分页标记 (<q-marker>)。']

    bottom_margin = MODE_BOTTOM_MARGIN_CM.get(mode, 1.5)
    content_bottom_y = A4_HEIGHT_CM - bottom_margin
    is_two_col = (mode == 'teacher')

    questions: dict[int, dict] = {}
    for m in markers:
        num = m['num']
        q = questions.setdefault(num, {})
        q[m['pos']] = {
            'page': int(m['page']),
            'x_cm': float(m.get('x_cm', 0.0)),
            'y_cm': float(m['y_cm']),
        }

    total_pages = max(max(m['page'] for m in markers), total_pdf_pages or 0)
    lines = [f'共 {total_pages} 页，{len(questions)} 道题（模式：{mode}）：']

    for pg in range(1, total_pages + 1):
        if not is_two_col:
            pg_items = []
            max_end_y = 0.0
            for num in sorted(questions):
                q = questions[num]
                s, e = q.get('start'), q.get('end')
                if not s or not e:
                    continue
                if s['page'] <= pg <= e['page']:
                    if s['page'] == pg and e['page'] == pg:
                        pg_items.append(f'第 {num} 题 (完整, {s["y_cm"]}–{e["y_cm"]} cm)')
                        max_end_y = max(max_end_y, e['y_cm'])
                    elif s['page'] == pg:
                        pg_items.append(f'第 {num} 题 (上半跨页, 起始 {s["y_cm"]} cm)')
                        max_end_y = content_bottom_y
                    elif e['page'] == pg:
                        pg_items.append(f'第 {num} 题 (下半接续, 结束 {e["y_cm"]} cm)')
                        max_end_y = max(max_end_y, e['y_cm'])
                    else:
                        pg_items.append(f'第 {num} 题 (整页跨越)')
                        max_end_y = content_bottom_y

            if not pg_items:
                if pg == 1:
                    lines.append(f'- 第 {pg} 页：前置总览/诊断表格页')
                else:
                    lines.append(f'- 第 {pg} 页：无题号页（如末尾参考答案页）')
                continue
            blank_cm = max(0.0, round(content_bottom_y - max_end_y, 2))
            warn = ''
            if pg < total_pages and blank_cm > 5.0:
                warn += ' [提示: 页底留白较大]'
            if pg == total_pages and max_end_y < 9.5:
                warn += ' [提示: 尾页内容较少]'
            lines.append(f'- 第 {pg} 页：{"；".join(pg_items)} | 页底留白约 {blank_cm} cm{warn}')
        else:
            # 双栏教师版：按 x_cm 区分左栏 (< 10.5cm) 与右栏 (>= 10.5cm)
            col_items = {0: [], 1: []}
            col_max_y = {0: 0.0, 1: 0.0}
            for num in sorted(questions):
                q = questions[num]
                s, e = q.get('start'), q.get('end')
                if not s or not e:
                    continue
                s_col = 0 if s['x_cm'] < A4_MID_X_CM else 1
                e_col = 0 if e['x_cm'] < A4_MID_X_CM else 1
                s_slot = (s['page'], s_col)
                e_slot = (e['page'], e_col)
                for c in (0, 1):
                    slot = (pg, c)
                    if s_slot <= slot <= e_slot:
                        if s_slot == slot and e_slot == slot:
                            col_items[c].append(f'第 {num} 题 ({s["y_cm"]}–{e["y_cm"]} cm)')
                            col_max_y[c] = max(col_max_y[c], e['y_cm'])
                        elif s_slot == slot:
                            col_items[c].append(f'第 {num} 题 (起 {s["y_cm"]} cm → 跨栏)')
                            col_max_y[c] = content_bottom_y
                        elif e_slot == slot:
                            col_items[c].append(f'第 {num} 题 (续至 {e["y_cm"]} cm)')
                            col_max_y[c] = max(col_max_y[c], e['y_cm'])
                        else:
                            col_items[c].append(f'第 {num} 题 (整栏跨越)')
                            col_max_y[c] = content_bottom_y

            l_txt = '、'.join(col_items[0]) or '空'
            r_txt = '、'.join(col_items[1]) or '空'
            if col_items[1]:
                r_blank = max(0.0, round(content_bottom_y - col_max_y[1], 2))
                tail_note = f'右栏底留白约 {r_blank} cm'
            else:
                l_blank = max(0.0, round(content_bottom_y - col_max_y[0], 2))
                tail_note = f'右栏空白（左栏底留白约 {l_blank} cm）'
            warn = ''
            if pg == total_pages and not col_items[1] and col_max_y[0] < 10.0:
                warn = ' [提示: 尾页内容较少]'
            lines.append(f'- 第 {pg} 页：左栏[{l_txt}] ｜ 右栏[{r_txt}] | {tail_note}{warn}')

    return lines


def render_stitched_preview(pdf_path: Path, out_png: Path, dpi: int = 140) -> int:
    """调用 pdftoppm 导出逐页 PNG，并按两列网格拼接为总览预览图。"""
    if not shutil.which('pdftoppm'):
        raise RuntimeError('未检测到 pdftoppm，请安装 poppler-utils。')

    prefix = pdf_path.with_name(f'.{pdf_path.stem}_page')
    for old in pdf_path.parent.glob(f'.{pdf_path.stem}_page-*.png'):
        old.unlink()

    run_cmd(['pdftoppm', '-png', '-r', str(dpi), str(pdf_path), str(prefix)])
    page_files = sorted(pdf_path.parent.glob(f'.{pdf_path.stem}_page-*.png'))
    if not page_files:
        raise RuntimeError('pdftoppm 未生成任何页面图片。')

    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        # 无 PIL 时保留首尾单页并提示
        out_png.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(page_files[0], out_png)
        for p in page_files:
            p.unlink()
        print('[WARN] 当前 Python 缺少 Pillow，预览图仅保存了第 1 页；请使用 VENV_PY 以生成全页拼图。')
        return len(page_files)

    imgs = [Image.open(p).convert('RGB') for p in page_files]
    cols = min(2, len(imgs))
    rows = math.ceil(len(imgs) / cols)
    w, h = imgs[0].size
    pad = 24
    header_h = 36

    canvas = Image.new(
        'RGB',
        (cols * w + (cols + 1) * pad, rows * (h + header_h) + (rows + 1) * pad),
        (242, 244, 247),
    )
    draw = ImageDraw.Draw(canvas)
    font = ImageFont.load_default()

    for idx, im in enumerate(imgs):
        r = idx // cols
        c = idx % cols
        x0 = pad + c * (w + pad)
        y0 = pad + r * (h + header_h + pad)
        draw.text((x0, y0 + 8), f'Page {idx + 1} / {len(imgs)}', fill=(30, 30, 30), font=font)
        canvas.paste(im, (x0, y0 + header_h))
        draw.rectangle([x0 - 1, y0 + header_h - 1, x0 + w, y0 + header_h + h], outline=(180, 185, 195), width=2)

    out_png.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_png)
    for p in page_files:
        p.unlink()
    return len(imgs)


def _compute_common_root(paths: list[Path]) -> Path:
    resolved = [str(p.resolve()) for p in paths]
    common = Path(os.path.commonpath(resolved))
    return common if common.is_dir() else common.parent


def _pdf_page_count(pdf_path: Path) -> int:
    """调用 pdfinfo 获取 PDF 页数。"""
    out = run_cmd(['pdfinfo', str(pdf_path)])
    for ln in out.splitlines():
        if ln.startswith('Pages:'):
            return int(ln.split(':', 1)[1].strip())
    raise RuntimeError(f'pdfinfo 未返回页数：{pdf_path}')


def compile_typst_bank(
    md_path: Path,
    out_pdf: Path,
    mode: str = 'auto',
    out_typ: Path | None = None,
    preview_png: Path | None = None,
    dpi: int = 140,
    allow_fig_placeholders: bool = False,
    show_page_num: bool = True,
    root_dir: Path | None = None,
    work_space: str | None = None,
    append_answers: Path | None = None,
    answer_gap_max_cm: float | None = None,
    no_preview: bool = False,
) -> dict:
    """端到端管线：precheck -> Markdown 转 Typst -> typst compile -> 分页坐标查询 -> 拼图预览。"""
    md_path = md_path.resolve()
    out_pdf = out_pdf.resolve()
    if out_typ is None:
        out_typ = out_pdf.with_suffix('.typ')
    else:
        out_typ = out_typ.resolve()
    if preview_png is None:
        preview_png = out_pdf.with_name(f'{out_pdf.stem}_preview.png')
    else:
        preview_png = preview_png.resolve()

    precheck_markdown(str(md_path), require_resolved_figs=not allow_fig_placeholders)

    typst_bin = find_typst_bin()
    if root_dir is None:
        root_dir = _compute_common_root([md_path.parent, out_typ.parent, SKILL_ROOT])
    else:
        root_dir = root_dir.resolve()

    md_text_full = md_path.read_text(encoding='utf-8')
    is_teacher_file = _is_teacher_markdown(md_text_full, str(md_path)) or ('【参考答案】' in md_text_full)

    if mode == 'auto':
        mode = 'teacher' if is_teacher_file else 'student'
    elif mode == 'student' and is_teacher_file:
        raise ValueError(f'检测到教师版内容 ({md_path.name})，请改用 `--mode teacher` 或省略 `--mode` 自动识别。')
    elif mode == 'teacher' and not is_teacher_file:
        raise ValueError(f'检测到学生版内容 ({md_path.name})，请改用 `--mode student` 或省略 `--mode` 自动识别。')

    is_teacher_doc = (mode == 'teacher') or (mode == 'standard' and is_teacher_file)

    if is_teacher_doc:
        fig_logs = generate_teacher_typst(md_path, out_typ, mode, root_dir, show_page_num=show_page_num)
    else:
        ws_default, ws_map = _parse_work_space_spec(work_space)
        ans_path = append_answers.resolve() if append_answers is not None else None
        fig_logs = generate_student_typst(
            md_path,
            out_typ,
            mode,
            root_dir,
            show_page_num=show_page_num,
            work_space_default=ws_default,
            work_space_map=ws_map,
            append_answers=ans_path,
            answer_gap_max_cm=answer_gap_max_cm,
        )

    # 核查生成的 .typ 无未转义的 LaTeX 宏残留
    typ_src = out_typ.read_text(encoding='utf-8')
    bad_macros = re.findall(r'\\(?:dfrac|frac|mathrm|sqrt|implies|cdot|times)\b', typ_src)
    if bad_macros:
        raise AssertionError(f'[TYPST FAIL] 生成的 .typ 中残留未转换 LaTeX 宏：{sorted(set(bad_macros))}')

    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    run_cmd([typst_bin, 'compile', '--root', str(root_dir), str(out_typ), str(out_pdf)])

    eval_out = run_cmd([
        typst_bin,
        'eval',
        '--root',
        str(root_dir),
        'query(<q-marker>).map(it => it.value)',
        '--in',
        str(out_typ),
    ])
    markers = json.loads(eval_out)
    if no_preview:
        pages = _pdf_page_count(out_pdf) if shutil.which('pdfinfo') else max((m['page'] for m in markers), default=1)
    else:
        pages = render_stitched_preview(out_pdf, preview_png, dpi=dpi)
    summary = summarize_pagination(markers, mode=mode, total_pdf_pages=pages)

    print(f'[TYPST PASS] {out_pdf}（{pages} 页）')
    print(f'  源码：{out_typ}')
    if not no_preview:
        print(f'  预览：{preview_png}')
    if fig_logs:
        print('  配图布局：')
        for fl in fig_logs:
            print(f'    - {fl}')
    print('  分页清单：')
    for line in summary:
        print(f'    {line}')

    return {
        'typ': str(out_typ),
        'pdf': str(out_pdf),
        'preview': None if no_preview else str(preview_png),
        'pages': pages,
        'pagination': summary,
        'fig_logs': fig_logs,
    }


def pack_zip(out_zip: Path, files: list[Path]) -> None:
    """使用 Python 标准库 zipfile 打包交付文件，不依赖系统 zip 命令。"""
    out_zip = out_zip.resolve()
    out_zip.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_zip, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        for f in files:
            fp = f.resolve()
            if not fp.is_file():
                raise FileNotFoundError(f'打包文件不存在：{fp}')
            zf.write(fp, arcname=fp.name)
    print(f'[PACK PASS] 已打包 {len(files)} 个文件至 {out_zip}')


def duplex_pack(
    out_dir: Path,
    prefix: str,
    pdf_files: list[Path],
    also_single_zip: bool = False,
) -> dict:
    """面向整班双面打印的防混页打包：奇数页 PDF 末尾自动补 1 页 A4 空白，输出双面合订本与分份双面 zip。"""
    import tempfile

    for tool in ('pdfinfo', 'pdfunite'):
        if not shutil.which(tool):
            raise RuntimeError(f'未检测到 {tool}，请安装 poppler-utils。')
    typst_bin = find_typst_bin()
    out_dir = out_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    resolved_pdfs = [p.resolve() for p in pdf_files]
    for fp in resolved_pdfs:
        if not fp.is_file():
            raise FileNotFoundError(f'待打包 PDF 不存在：{fp}')

    n = len(resolved_pdfs)
    single_total = 0
    duplex_total = 0
    page_dist: dict[int, int] = {}
    padded_list: list[Path] = []
    manifest_rows: list[str] = []

    with tempfile.TemporaryDirectory(prefix='pvb_duplex_') as td:
        tmp = Path(td)
        blank_typ = tmp / 'blank.typ'
        blank_pdf = tmp / 'blank.pdf'
        blank_typ.write_text('#set page(paper: "a4")\n', encoding='utf-8')
        run_cmd([typst_bin, 'compile', str(blank_typ), str(blank_pdf)])

        padded_dir = tmp / 'padded'
        padded_dir.mkdir()
        for fp in resolved_pdfs:
            pg = _pdf_page_count(fp)
            single_total += pg
            page_dist[pg] = page_dist.get(pg, 0) + 1
            dst = padded_dir / fp.name
            if pg % 2 == 1:
                run_cmd(['pdfunite', str(fp), str(blank_pdf), str(dst)])
                eff = pg + 1
                note = f'{pg} 页（已补 1 空白页 → {eff} 页）'
            else:
                shutil.copy2(fp, dst)
                eff = pg
                note = f'{pg} 页'
            duplex_total += eff
            padded_list.append(dst)
            manifest_rows.append(f'- {fp.name}：{note}')

        merged_pdf = out_dir / f'{prefix}_合订本_双面.pdf'
        run_cmd(['pdfunite', *[str(p) for p in padded_list], str(merged_pdf)])

        sheets = duplex_total // 2
        dist_txt = '、'.join(f'{k} 页 {v} 份' for k, v in sorted(page_dist.items()))
        readme_text = (
            f'{prefix} — 打印说明\n'
            f'共 {n} 份；原页数分布：{dist_txt}。\n'
            f'单面合计 {single_total} 页；双面补白后合计 {duplex_total} 页（用纸 {sheets} 张）。\n\n'
            '打印建议：\n'
            f'1. 整班一键双面打印：直接打开 {merged_pdf.name}，选“双面打印（长边翻转）”。\n'
            '   每份奇数页末尾已补 1 页空白 A4，保证每位学生均从新纸正面起印，不会两人共占同一张纸。\n'
            '2. 单独补打：从本压缩包中取出对应学生 PDF 直接双面打印即可。\n\n'
            '明细：\n' + '\n'.join(manifest_rows) + '\n'
        )
        readme_path = tmp / '打印说明.txt'
        readme_path.write_text(readme_text, encoding='utf-8')

        duplex_zip = out_dir / f'{prefix}_双面打印_{n}份.zip'
        with zipfile.ZipFile(duplex_zip, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
            for p in padded_list:
                zf.write(p, arcname=p.name)
            zf.write(readme_path, arcname='打印说明.txt')

        single_zip = None
        if also_single_zip:
            single_zip = out_dir / f'{prefix}_单面_{n}份.zip'
            with zipfile.ZipFile(single_zip, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
                for p in resolved_pdfs:
                    zf.write(p, arcname=p.name)
                zf.write(readme_path, arcname='打印说明.txt')

    print(f'[DUPLEX-PACK PASS] 共 {n} 份（{dist_txt}）| 单面 {single_total} 页 | 双面 {duplex_total} 页 / {sheets} 张纸')
    print(f'  合订本：{merged_pdf}')
    print(f'  双面压缩包：{duplex_zip}')
    if single_zip:
        print(f'  单面压缩包：{single_zip}')
    return {
        'count': n,
        'page_dist': page_dist,
        'single_pages': single_total,
        'duplex_pages': duplex_total,
        'sheets': sheets,
        'merged_pdf': str(merged_pdf),
        'duplex_zip': str(duplex_zip),
        'single_zip': str(single_zip) if single_zip else None,
    }


def run_precheck_cli(md_paths: list[Path], require_figs: bool = False, layout: str = 'auto') -> None:
    """纯标准库执行 Markdown 语法预检；若传入学生版+教师版两个文件则同步执行 1:1 契约联检。"""
    for mp in md_paths:
        precheck_markdown(str(mp), require_resolved_figs=require_figs)
    if len(md_paths) == 2:
        t0 = md_paths[0].read_text(encoding='utf-8')
        t1 = md_paths[1].read_text(encoding='utf-8')
        is_t0 = _is_teacher_markdown(t0, str(md_paths[0])) or ('【参考答案】' in t0)
        is_t1 = _is_teacher_markdown(t1, str(md_paths[1])) or ('【参考答案】' in t1)
        if is_t0 != is_t1:
            s_p, t_p = (md_paths[1], md_paths[0]) if is_t0 else (md_paths[0], md_paths[1])
            run_pair_audit(str(s_p), str(t_p), layout=layout)


def main() -> None:
    parser = argparse.ArgumentParser(description='高中物理靶向变式题库 Typst 预检、编译、分页检查与打包工具')
    sub = parser.add_subparsers(dest='cmd', required=True)

    p_pre = sub.add_parser('precheck', help='执行 Markdown 预检与双卷 1:1 契约联检（纯标准库）')
    p_pre.add_argument('md_paths', nargs='+', type=Path, help='待预检的 Markdown 文件（传入学生+教师双文件自动执行契约联检）')
    p_pre.add_argument('--require-figs', action='store_true', help='要求所有待配图占位已替换且图片文件已存在')
    p_pre.add_argument(
        '--layout',
        default='auto',
        choices=['auto', 'template', 'standard'],
        help='契约版式：auto（默认自动识别）/ template（12-02 样板）/ standard（含分节与总览表）',
    )

    p_cmp = sub.add_parser('compile', help='将 Markdown+LaTeX 母库转为 Typst 并编译 PDF 与预览图')
    p_cmp.add_argument('md_file', type=Path, help='输入 student_bank.md 或 teacher_bank.md')
    p_cmp.add_argument('out_pdf', type=Path, help='输出 PDF 路径')
    p_cmp.add_argument(
        '--mode',
        choices=['auto', 'student', 'teacher', 'standard'],
        default='auto',
        help='排版模式：auto（默认自动识别学生/教师 12-02 样板）/ student / teacher / standard（含分节与总览表）',
    )
    p_cmp.add_argument('--out-typ', type=Path, default=None, help='可选：指定中间 .typ 输出路径')
    p_cmp.add_argument('--preview', type=Path, default=None, help='可选：指定拼接预览图路径')
    p_cmp.add_argument('--dpi', type=int, default=140, help='预览图 DPI（默认 140）')
    p_cmp.add_argument('--root', type=Path, default=None, help='可选：显式指定 typst --root 目录')
    p_cmp.add_argument('--no-page-num', action='store_true', help='隐藏页脚页码')
    p_cmp.add_argument('--allow-fig-placeholders', action='store_true', help='允许存在未补绘占位符')
    p_cmp.add_argument(
        '--work-space',
        default=None,
        help='可选（学生版）：非选择题下方预留答题空间（厘米），支持单一值如 2.5 或题号映射如 3:2.0,4:3.0',
    )
    p_cmp.add_argument(
        '--append-answers',
        type=Path,
        default=None,
        help='可选（学生版）：传入对应 teacher_bank.md，在学生卷末尾直接附简略参考答案（不强制另起页）',
    )
    p_cmp.add_argument(
        '--answer-gap-max',
        type=float,
        default=None,
        help='可选（配合 --append-answers）：答案区与末题间的最大自适应间距（厘米，默认有答题区 2.0 / 无答题区 9.5）',
    )
    p_cmp.add_argument('--no-preview', action='store_true', help='跳过逐页拼图生成（整班批量编译时提速）')

    p_pack = sub.add_parser('pack', help='用 Python 标准库将交付文件打包为 zip')
    p_pack.add_argument('out_zip', type=Path, help='输出 zip 路径')
    p_pack.add_argument('files', nargs='+', type=Path, help='待打包文件列表')

    p_dup = sub.add_parser('duplex-pack', help='整班双面打印防混页打包（奇数页补白 + 双面合订本 + 分份双面 zip）')
    p_dup.add_argument('--out-dir', required=True, type=Path, help='输出目录')
    p_dup.add_argument('--prefix', required=True, help='输出文件名前缀（如 行政班11.29周考考后专项练习）')
    p_dup.add_argument('--also-single-zip', action='store_true', help='同时输出未补白的单面分份 zip')
    p_dup.add_argument('files', nargs='+', type=Path, help='待打包学生 PDF 列表（按打印顺序）')

    args = parser.parse_args()
    if args.cmd == 'precheck':
        run_precheck_cli(args.md_paths, require_figs=args.require_figs, layout=args.layout)
    elif args.cmd == 'compile':
        compile_typst_bank(
            md_path=args.md_file,
            out_pdf=args.out_pdf,
            mode=args.mode,
            out_typ=args.out_typ,
            preview_png=args.preview,
            dpi=args.dpi,
            allow_fig_placeholders=args.allow_fig_placeholders,
            show_page_num=not args.no_page_num,
            root_dir=args.root,
            work_space=args.work_space,
            append_answers=args.append_answers,
            answer_gap_max_cm=args.answer_gap_max,
            no_preview=args.no_preview,
        )
    elif args.cmd == 'pack':
        pack_zip(args.out_zip, args.files)
    elif args.cmd == 'duplex-pack':
        duplex_pack(
            out_dir=args.out_dir,
            prefix=args.prefix,
            pdf_files=args.files,
            also_single_zip=args.also_single_zip,
        )


if __name__ == '__main__':
    main()
