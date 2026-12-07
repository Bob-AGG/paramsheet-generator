#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf2md.py — 参数单 PDF → Markdown

核心思路：不按「每行自己切单元格」排版，而是**先建立列栅格**再用栅格对齐，
这样才能还原多级表头（电压组 → 温升 → 功率）和跨列标题。

链路：
  1) 逐页判断：原生文本层 / 扫描图
  2) 原生文本页：
     a. 检测竖直版缝切栏（避免左右栏共享 y 坐标被拼成一行）
     b. 栏内按 y 聚行 → 按行距切块（一张表 = 一块）
     c. 块内取「出现最多的列数」建列栅格锚点
     d. 数据行按栅格对齐；表头行按 x 覆盖范围跨列展开 → 合成复合表头
  3) 扫描页：300dpi 渲染 + tesseract → 代码块，标低置信度
  4) 输出 .md：每页带页码/模式/置信度，折叠块保留原始文本兜底

用法：
  python3 pdf2md.py <pdf|目录> [-o outdir] [--jobs 4] [--dpi 300]
"""
import sys, os, re, time, hashlib, argparse, subprocess, tempfile, shutil
from collections import Counter
from concurrent.futures import ThreadPoolExecutor

try:
    import fitz
except ImportError:
    sys.exit("缺少 PyMuPDF，请先安装：\n"
             "  python -m pip install pymupdf -i https://pypi.tuna.tsinghua.edu.cn/simple")

OCR_LANGS = "eng+chi_sim"
OCR_TIMEOUT = 90          # 单页 OCR 超时（秒），卡住就当失败，别整批拖死
_OCR_STATE = {'lang': None, 'warned': False}
_OCR_WARN = []          # 语言包降级等提示，由 main 统一写进进度日志
VAL_RE = re.compile(r'(\d|[Vv]$|[Hh]z$|[Kk][Ww]$|[Kk][Vv][Aa]$|[Rr][Pp][Mm]$'
                    r'|[Kk][Pp][Aa]$|°[Cc]$|[Mm][Mm]$|[Ll]$)')


# ============ 版面：版缝检测 ============

def find_gutters(words, page_w):
    """竖直版缝：所有词 x 覆盖画直方图，找 ≥12pt 空隙且在页面中间区域"""
    if not words:
        return []
    bins = [0] * (int(page_w) + 2)
    for x0, y0, x1, y1, *_ in words:
        h = max(1, int(y1 - y0))
        for x in range(int(x0), min(int(x1) + 1, len(bins))):
            bins[x] += h
    gaps, start = [], None
    for x, v in enumerate(bins):
        if v == 0:
            if start is None:
                start = x
        else:
            if start is not None:
                gaps.append((start, x))
                start = None
    if start is not None:
        gaps.append((start, len(bins)))
    out = [(a, b) for a, b in gaps
           if (b - a) >= 12 and a >= page_w * 0.06 and b <= page_w * 0.94]
    merged = []
    for a, b in out:
        if merged and a - merged[-1][1] < 8:
            merged[-1] = (merged[-1][0], b)
        else:
            merged.append((a, b))
    return merged


def split_into_columns(words, gutters):
    if not gutters:
        return [words]
    cuts = [(a + b) / 2 for a, b in gutters]
    cols = [[] for _ in range(len(cuts) + 1)]
    for w in words:
        xc = (w[0] + w[2]) / 2
        idx = 0
        for c in cuts:
            if xc > c:
                idx += 1
            else:
                break
        cols[idx].append(w)
    return [c for c in cols if c]


# ============ 行 / 单元格 ============

def cluster_rows(words, tol=3.5):
    rows = []
    for w in sorted(words, key=lambda x: ((x[1] + x[3]) / 2, x[0])):
        x0, y0, x1, y1, txt = w[:5]
        yc = (y0 + y1) / 2
        for r in rows:
            if abs(r['yc'] - yc) <= tol:
                r['words'].append((x0, x1, txt))
                break
        else:
            rows.append({'yc': yc, 'words': [(x0, x1, txt)]})
    for r in rows:
        r['words'].sort(key=lambda x: x[0])
    rows.sort(key=lambda r: r['yc'])
    return rows


def split_cells_xy(words, gap_min=9.0):
    """按 x 间隙切单元格，返回 [(text, x0, x1, wordlist)]"""
    groups, cur, prev_x1 = [], [], None
    for x0, x1, txt in words:
        if prev_x1 is not None and (x0 - prev_x1) > gap_min:
            if cur:
                groups.append(cur)
            cur = []
        cur.append((x0, x1, txt))
        prev_x1 = x1
    if cur:
        groups.append(cur)
    out = []
    for g in groups:
        t = ' '.join(x[2] for x in g).strip()
        if t:
            out.append([t, g[0][0], g[-1][1], g])

    # 纯分隔符（如 "/" "·" "、" "," "-"）并入前一格，避免 "50Hz / 3P / PF0.8" 被拆碎
    # 注意：不包含 "-" —— 参数单里 "-" 常作为「无/不适用」的真实占位值，
    # 若并入前一格会导致列错位（如 lsa 的 C6/4 与 - 被粘成一格）
    SEP = set('/·、,，;；|()（）')
    merged = []
    for cell in out:
        t = cell[0]
        if merged and (t in SEP or all(ch in SEP for ch in t)):
            prev = merged[-1]
            prev[0] = prev[0] + ' ' + t
            prev[2] = cell[2]
            prev[3] = prev[3] + cell[3]
        else:
            merged.append(cell)
    # 同样处理「以分隔符开头」的单元格（上一步已覆盖大部分）
    return [tuple(c) for c in merged]


def is_value(s):
    s = s.strip()
    return bool(s) and len(s) <= 60 and bool(VAL_RE.search(s))


# ============ 列栅格 ============

def build_anchors(rowcells, ncol):
    """用恰好 ncol 列的行，按列取 x 中心的中位数作为栅格锚点"""
    ref = [r for r in rowcells if len(r) == ncol]
    if not ref:
        return []
    anchors = []
    for j in range(ncol):
        cs = sorted((r[j][1] + r[j][2]) / 2 for r in ref)
        anchors.append(cs[len(cs) // 2])
    return anchors


def coverage_ratio(cells, anchors):
    """这一行在 x 上覆盖了多少比例的数据栅格跨度"""
    if not anchors:
        return 0.0
    lo, hi = anchors[0], anchors[-1]
    span = hi - lo
    if span <= 0:
        return 1.0
    x0 = min(c[1] for c in cells)
    x1 = max(c[2] for c in cells)
    covered = max(0.0, min(hi, x1) - max(lo, x0))
    return covered / span


def map_span(cells, anchors):
    """按 x 覆盖范围映射到栅格。
    超宽单元格（覆盖超过 40% 列数）改按词逐一吸附最近锚点，
    避免整串文本铺满全表（如 lsa 里「出线 H:125K F:105K ...」被粘成一格）。
    """
    n = len(anchors)
    out = [''] * n
    wide_limit = max(3, int(n * 0.4))
    for cell in cells:
        text, x0, x1 = cell[0], cell[1], cell[2]
        covered = [j for j in range(n) if x0 - 2 <= anchors[j] <= x1 + 2]
        if not covered:
            xc = (x0 + x1) / 2
            covered = [min(range(n), key=lambda k: abs(anchors[k] - xc))]
        wlist = cell[3] if len(cell) > 3 else []
        if len(covered) > wide_limit and len(wlist) > 1:
            for wx0, wx1, wtxt in wlist:
                wc = (wx0 + wx1) / 2
                j = min(range(n), key=lambda k: abs(anchors[k] - wc))
                out[j] = (out[j] + ' ' + wtxt).strip() if out[j] else wtxt
            continue
        # 跨列合并单元格：只填首列，其余留空（等同 Markdown 惯例的 colspan）
        # 避免同一数值被重复计数，也避免表头被撑成天文长度
        first_j = covered[0]
        if not out[first_j]:
            out[first_j] = text
    return out


def map_nearest(cells, anchors):
    """按 x 中心就近映射，允许一格多词拼接"""
    n = len(anchors)
    out = [''] * n
    for cell in cells:
        text, x0, x1 = cell[0], cell[1], cell[2]
        xc = (x0 + x1) / 2
        j = min(range(n), key=lambda k: abs(anchors[k] - xc))
        out[j] = (out[j] + ' ' + text).strip() if out[j] else text
    return out


def compose_header(header_rows, anchors):
    """多级表头 → 多行输出（每行一个层级），保留原始层级结构。
    不合并成单行，因为合并后不可读（20 列 × 3 层会撑成天文长度）。
    """
    out_rows = []
    for row in header_rows:
        mapped = map_span(row, anchors)
        # 丢掉全空行（栅格对不上时会产生，避免输出 |  |  |  |）
        if any((c or '').strip() for c in mapped):
            out_rows.append(mapped)
    return out_rows


def dedupe_header(rows):
    """去掉与上一行完全相同的层级行"""
    seen, out = set(), []
    for r in rows:
        key = tuple(r)
        if key in seen:
            continue
        seen.add(key)
        out.append(r)
    return out


# ============ 块渲染 ============

def emit_table(header_rows, body, out):
    """header_rows 可以是多行（多级表头）；body 是数据行"""
    if not header_rows:
        header_rows = [[''] * (len(body[0]) if body else 0)]
    n = len(header_rows[0])
    esc = lambda c: (c or '').replace('|', '\\|')
    # 第一行表头 + 分隔线（Markdown 表格必需）
    first = header_rows[0]
    out.append('| ' + ' | '.join(esc(c) or ' ' for c in first) + ' |')
    out.append('|' + '|'.join(['---'] * n) + '|')
    # 其余表头层级行
    for r in header_rows[1:]:
        out.append('| ' + ' | '.join(esc(c) or ' ' for c in r) + ' |')
    for r in body:
        out.append('| ' + ' | '.join(esc(c) for c in r) + ' |')
    out.append('')


def emit_kv(body, out):
    """两列（标签|值）→ 字段/值表"""
    out.append('| 字段 | 值 |')
    out.append('|---|---|')
    for r in body:
        out.append('| %s | %s |' % (r[0].replace('|', '\\|'), r[1].replace('|', '\\|')))
    out.append('')


def emit_text_line(t, out):
    """单列文本行 → 标题 / 段落 / 列表项（避免 "- - xxx" 重复符号）"""
    t = t.strip()
    if not t:
        return
    # 原文自带项目符号的直接输出
    if t[0] in '-•·–—*' and len(t) > 1:
        out.append(('- ' + t[1:].strip()) if t[0] in '-–—*' else ('- ' + t))
        out.append('')
        return
    if len(t) > 70:
        out.append(t)
        out.append('')
    elif not is_value(t) and len(t) <= 40:
        out.append('**%s**' % t)
        out.append('')
    else:
        out.append('- ' + t)
        out.append('')


def render_run(run, out):
    """渲染一段「列数一致」的连续行；返回数据行数。
    run 里第一行如果是表头（无数字、多列），自动当表头。
    """
    # 防御：段内若混了不同列数，只取列数最多的那批（其余交给上层分段）
    counts = [len(r) for r in run]
    n = Counter(counts).most_common(1)[0][0]
    run = [r for r in run if len(r) == n] or run

    if n == 1:
        for r in run:
            emit_text_line(r[0][0], out)
        return 0

    if n == 2:
        cells = [[c[0] for c in r] for r in run]
        # 首行无数字 → 当表头（输出到表头位置）
        body = cells
        if len(cells) >= 2 and all(not re.search(r'\d', c) for c in cells[0]):
            out.append('| %s | %s |' % (cells[0][0].replace('|', '\\|'),
                                         cells[0][1].replace('|', '\\|')))
            out.append('|---|---|')
            body = cells[1:]
        else:
            out.append('| 字段 | 值 |')
            out.append('|---|---|')
        for c in body:
            out.append('| %s | %s |' % (c[0].replace('|', '\\|'),
                                         c[1].replace('|', '\\|')))
        out.append('')
        return len(body)

    # n >= 3：段内只有一行 → 横向标签，不当表格
    if len(run) <= 1:
        cells = [c[0] for c in run[0]]
        out.append('- ' + ' ／ '.join(cells))
        out.append('')
        return 0

    anchors = build_anchors(run, n)
    if not anchors or any(anchors[i] >= anchors[i + 1] for i in range(n - 1)):
        for r in run:
            out.append('- ' + ' ／ '.join(x[0] for x in r))
        out.append('')
        return 0

    # 首行当表头判定：全部单元格都不含数字
    header_rows, body_rows = [], run
    if all(not re.search(r'\d', cell[0]) for cell in run[0]):
        header_rows = [run[0]]
        body_rows = run[1:]

    hdr = dedupe_header(compose_header(header_rows, anchors)) if header_rows else []
    # 表头全空时给个占位，Markdown 表格必须有表头行
    if not hdr:
        hdr = [['' for _ in range(n)]]
    body = [map_nearest(r, anchors) for r in body_rows]
    emit_table(hdr, body, out)
    return len(body_rows)


def _runs_of(counts):
    """返回 [(count, start, end)] 连续同列数区段"""
    runs, start = [], 0
    for i in range(1, len(counts) + 1):
        if i == len(counts) or counts[i] != counts[start]:
            runs.append((counts[start], start, i - 1))
            start = i
    return runs


def render_block(rowcells, out):
    """渲染一个块；返回识别出的「数据行」数。

    难点：参数单的表格块里，表头是多级嵌套（列数各异），数据行也可能
    因合并单元格差 1 列（如 lsa 16/17、qyk50 20/21）。
    做法：
      1) 找「列数 >= 3 且最长」的连续区段作为表体核心
      2) 核心向两侧扩展，吸收列数差 <= 2 的相邻行
      3) 表体之前的行 → 多级表头（按 x 跨度映射到栅格）
      4) 表体之后的行 → 若还有 >=3 列行则并入表体，否则递归渲染
    """
    rowcells = [r for r in rowcells if r]
    if not rowcells:
        return 0

    counts = [len(r) for r in rowcells]
    three_plus = [i for i, c in enumerate(counts) if c >= 3]

    if not three_plus:
        total = 0
        cur = [rowcells[0]]
        for r in rowcells[1:]:
            if len(r) == len(cur[-1]):
                cur.append(r)
            else:
                total += render_run(cur, out)
                cur = [r]
        total += render_run(cur, out)
        return total

    # 1) 表体核心：列数 >= 3 的最长连续区段
    runs = [r for r in _runs_of(counts) if r[0] >= 3]
    core_cnt, core_s, core_e = max(runs, key=lambda r: (r[2] - r[1], r[0]))
    # 2) 向两侧吸收列数差 <= 2 的行
    body_s, body_e = core_s, core_e
    while body_s > 0 and counts[body_s - 1] >= 3 and abs(counts[body_s - 1] - core_cnt) <= 2:
        body_s -= 1
    while (body_e + 1 < len(counts) and counts[body_e + 1] >= 3
           and abs(counts[body_e + 1] - core_cnt) <= 2):
        body_e += 1
    # 3) 表体之后若还有 >=3 列行，一并纳入（避免同一张表被拆开）
    body_e = max(body_e, three_plus[-1])

    header_rows = rowcells[:body_s]
    body_rows = rowcells[body_s:body_e + 1]
    tail_rows = rowcells[body_e + 1:]

    # 表体列数取众数
    body_n = Counter(len(r) for r in body_rows if len(r) >= 3).most_common(1)[0][0]
    anchors = build_anchors([r for r in body_rows if len(r) == body_n], body_n)

    total = 0
    if not anchors or any(anchors[i] >= anchors[i + 1] for i in range(body_n - 1)):
        for r in rowcells:
            out.append('- ' + ' ／ '.join(x[0] for x in r))
        out.append('')
        return 0

    # 多级表头：单格的当标题，多格的按 x 跨度铺到栅格
    multi_header = []
    for r in header_rows:
        if len(r) == 1:
            # ⚠ 单格行一律输出，不能按 is_value 过滤 ——
            # 章节标题常带编号（"5.1 - 满足国际认可标准"），会被误判成数值而丢失
            emit_text_line(r[0][0], out)
        elif len(r) >= 2 and coverage_ratio(r, anchors) >= 0.35:
            multi_header.append(r)
        else:
            # 非表格的表头区内容（地址块、联系人、电话等）→ 降级为文本，绝不丢弃
            out.append('- ' + ' '.join(c[0] for c in r))
            out.append('')

    # 表体首行全为文字且当前无表头 → 升为表头（如 ITEMS/OPEN/SILENT）
    if not multi_header and body_rows and len(body_rows) > 1:
        first = body_rows[0]
        texts = [c[0] for c in first]
        if all(not re.search(r'\d', t) for t in texts) and all(texts):
            multi_header = [first]
            body_rows = body_rows[1:]

    # 表体只有一行且多列 → 横向标签行，不当表格
    # （像 Water-cooled / Three Phase / 50Hz / Diesel 这种，含数字但仍是标签）
    if len(body_rows) == 1 and len(body_rows[0]) >= 3:
        cells = [c[0] for c in body_rows[0]]
        nonnum = sum(1 for c in cells if not re.search(r'\d', c))
        if nonnum >= 2:
            out.append('- ' + ' ／ '.join(cells))
            out.append('')
            return 0

    hdr = dedupe_header(compose_header(multi_header, anchors)) if multi_header else []

    # 表体：列数不足的行按就近吸附（合并单元格/跨列标题自然落到首列）
    body = []
    for r in body_rows:
        if len(r) == body_n:
            body.append(map_nearest(r, anchors))
        else:
            body.append(map_nearest(r, anchors))
    if not hdr:
        hdr = [['' for _ in range(body_n)]]
    emit_table(hdr, body, out)
    total += len(body)

    # 表体之后：递归渲染（通常是脚注、说明、或另一张小表）
    if tail_rows:
        total += render_block(tail_rows, out)
    return total


def column_to_md(words, out):
    rows = cluster_rows(words)
    pairs, prev = 0, None
    blocks, cur = [], []
    for r in rows:
        if prev is not None and (r['yc'] - prev) > 26:
            blocks.append(cur); cur = []
        cur.append(r)
        prev = r['yc']
    if cur:
        blocks.append(cur)

    for blk in blocks:
        rc = [split_cells_xy(r['words']) for r in blk]
        pairs += render_block(rc, out)
    return pairs


def page_to_md(page):
    words = page.get_text("words")
    if not words:
        return [], 0
    gutters = find_gutters(words, page.rect.width)
    cols = split_into_columns(words, gutters)
    out, pairs = [], 0
    if len(cols) > 1:
        out.append('<!-- 检测到 %d 栏布局 -->' % len(cols))
        out.append('')
        for i, c in enumerate(cols):
            out.append('#### 第 %d 栏' % (i + 1))
            out.append('')
            pairs += column_to_md(c, out)
    else:
        pairs += column_to_md(cols[0], out)
    return out, pairs


# ============ OCR ============

def find_tesseract():
    exe = shutil.which('tesseract')
    if exe:
        return exe
    for c in [r'C:\Program Files\Tesseract-OCR\tesseract.exe',
              r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe',
              os.path.expanduser('~/AppData/Local/Tesseract-OCR/tesseract.exe'),
              '/opt/homebrew/bin/tesseract', '/usr/local/bin/tesseract']:
        if os.path.isfile(c):
            return c
    return None


def ocr_page(page, dpi):
    """返回 (text, err)。
    text 非空 = 真识别成功；text 为空且 err 非空 = 失败（要算「未 OCR」，不能算成功）。

    旧版只看 stdout，不看 returncode —— 调用失败（rc!=0、stdout 空）会被当成
    「OCR 成功但无输出」，导致「其中未 OCR」永远显示 0，问题被掩盖。
    """
    exe = find_tesseract()
    if not exe:
        return '', 'no-tesseract'

    # 语言包可能没装全：先探测一次可用语言，缺就降级，别每页都失败
    if _OCR_STATE['lang'] is None:
        try:
            lr = subprocess.run([exe, '--list-langs'], capture_output=True, timeout=30)
            have = set(lr.stdout.decode('utf-8', 'replace').split())
            want = [x for x in OCR_LANGS.split('+') if x in have]
            if not want:
                want = ['eng'] if 'eng' in have else []
            _OCR_STATE['lang'] = '+'.join(want) if want else 'eng'
            if want != OCR_LANGS.split('+') and not _OCR_STATE['warned']:
                _OCR_STATE['warned'] = True
                _OCR_WARN.append('  ⚠ tesseract 语言包不全：想用 %s，实际可用 %s，已降级'
                                 % (OCR_LANGS, _OCR_STATE['lang'] or '无'))
                _OCR_WARN.append('    补装中文包：装 tesseract 时勾 Chinese(Simplified)，'
                                 '或把 chi_sim.traineddata 放进 tessdata 目录')
        except Exception as e:
            _OCR_STATE['lang'] = 'eng'
            return '', 'lang-probe-failed:%r' % e

    lang = _OCR_STATE['lang'] or 'eng'
    tmp = None
    try:
        pix = page.get_pixmap(dpi=dpi)
        fd, tmp = tempfile.mkstemp(suffix='.png')
        os.close(fd)
        pix.save(tmp)
        r = subprocess.run([exe, tmp, '-', '-l', lang, '--psm', '6'],
                           capture_output=True, timeout=OCR_TIMEOUT)
        out = r.stdout.decode('utf-8', 'replace').strip()
        err = r.stderr.decode('utf-8', 'replace').strip()
        # 关键：rc 非 0 就是失败，哪怕 stderr 没内容
        if r.returncode != 0:
            return '', 'rc=%d %s' % (r.returncode, err[:120])
        return out, ('' if out else 'empty-output')
    except subprocess.TimeoutExpired:
        return '', 'timeout>%ds' % OCR_TIMEOUT
    except Exception as e:
        return '', repr(e)
    finally:
        if tmp:
            try:
                os.remove(tmp)
            except OSError:
                pass


# ============ 主流程 ============

def convert(path, dpi=300):
    doc = fitz.open(path)
    base = os.path.splitext(os.path.basename(path))[0]
    sha = hashlib.sha256(open(path, 'rb').read()).hexdigest()[:16]
    md = ['# %s' % base, '',
          '> 源文件：`%s`  ' % os.path.basename(path),
          '> 页数：%d ／ SHA256：`%s`' % (doc.page_count, sha), '']
    st = {'text': 0, 'ocr': 0, 'pairs': 0, 'noocr': 0, 'tables': 0}

    for i, page in enumerate(doc):
        raw = page.get_text().strip()
        if len(raw) < 30:
            st['ocr'] += 1
            txt, oerr = ocr_page(page, dpi)
            if not txt:
                st['noocr'] += 1
                st.setdefault('ocr_err', Counter())[oerr.split()[0]] += 1
                if oerr == 'no-tesseract':
                    why = ('> 本页无文本层，且未检测到 tesseract，已跳过识别。\n'
                           '> 安装 tesseract 后重跑即可自动补齐（见 README_Windows.md）。')
                else:
                    why = ('> 本页无文本层，OCR 调用失败（%s），内容缺失。\n'
                           '> 常见原因：tesseract 缺中文语言包 chi_sim / '
                           '语言包路径没配 / 这一页图片太糊。' % oerr)
                md += ['## 第 %d 页　`扫描件 · OCR 失败 · 需人工核对`' % (i + 1), '',
                       why, '']
            else:
                md += ['## 第 %d 页　`扫描件 · OCR 低置信度 · 需人工核对`' % (i + 1), '',
                       '```ocr', txt or '（OCR 无输出）', '```', '']
        else:
            st['text'] += 1
            frags, pairs = page_to_md(page)
            st['pairs'] += pairs
            st['tables'] += sum(1 for f in frags if f.startswith('|'))
            md.append('## 第 %d 页　`原生文本 · 高置信度 · 数据行 %d`' % (i + 1, pairs))
            md.append('')
            md.extend(frags if frags else ['```text', raw[:4000], '```', ''])
            md += ['<details><summary>原始文本顺序（兜底核对用）</summary>', '',
                   '```text', raw[:5000], '```', '', '</details>', '']

    md += ['---', '## 提取统计', '', '| 项 | 值 |', '|---|---|',
           '| 总页数 | %d |' % doc.page_count,
           '| 原生文本页 | %d |' % st['text'],
           '| 扫描件页 | %d |' % st['ocr'],
           '| 其中 OCR 成功 | %d |' % (st['ocr'] - st['noocr']),
           '| 其中 OCR 失败 | %d |' % st['noocr']]
    if st.get('ocr_err'):
        md.append('| OCR 失败原因 | %s |' % '、'.join(
            '%s×%d' % (k, v) for k, v in st['ocr_err'].most_common()))
    md += ['| 识别数据行 | %d |' % st['pairs'], '']
    doc.close()
    return base, '\n'.join(md), st


def _fmt_dur(sec):
    """把秒数格式化成 1h23m / 5m12s / 43s"""
    sec = int(max(0, sec))
    if sec >= 3600:
        return '%dh%02dm' % (sec // 3600, (sec % 3600) // 60)
    if sec >= 60:
        return '%dm%02ds' % (sec // 60, sec % 60)
    return '%ds' % sec


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('-o', '--outdir')
    ap.add_argument('--jobs', type=int, default=4)
    ap.add_argument('--dpi', type=int, default=300)
    ap.add_argument('--quiet', action='store_true', help='只输出进度行，不逐份列明细')
    ap.add_argument('--skip-done', action='store_true',
                    help='跳过已存在同名 .md 的文件（断点续跑用）')
    a = ap.parse_args()

    src = os.path.expanduser(a.src)
    if os.path.isdir(src):
        files = sorted(os.path.join(r, n) for r, _, ns in os.walk(src)
                       for n in ns if n.lower().endswith('.pdf'))
        outdir = a.outdir or os.path.join(src, 'md_out')
    else:
        files = [src]
        outdir = a.outdir or os.path.join(os.path.dirname(src) or '.', 'md_out')
    os.makedirs(outdir, exist_ok=True)
    if not files:
        sys.exit('未找到 PDF')

    # 同名 PDF（不同子目录里文件名相同）会共用一个输出 md，
    # 谁最后写完算谁 → 其余几份永久丢失且到 _verify 里报假错。
    # 检测到重名就给路径加短哈希后缀。
    # ⚠️ 必须按 casefold 计数：Windows 文件系统不区分大小写，
    #    B010082310.pdf 和 b010082310.pdf 会写到同一个 .md，互相覆盖。
    _base_count = Counter(
        os.path.splitext(os.path.basename(p))[0].casefold() for p in files)

    def _outname(p):
        base = os.path.splitext(os.path.basename(p))[0]
        if _base_count[base.casefold()] > 1:
            rel = os.path.relpath(p, os.path.dirname(src) if os.path.isfile(src) else src)
            tag = hashlib.sha1(rel.encode('utf-8')).hexdigest()[:6]
            base = '%s__%s' % (base, tag)
        return os.path.join(outdir, re.sub(r'[\\/:*?"<>|]', '_', base) + '.md')

    n_skipped = 0
    if a.skip_done:
        keep = []
        for p in files:
            j = _outname(p)
            # 只认「有内容」的产出，空文件视为没做完
            if os.path.exists(j) and os.path.getsize(j) > 200:
                n_skipped += 1
            else:
                keep.append(p)
        files = keep
        if not files:
            print('全部 %d 个都已转换过，无需重跑。' % n_skipped)
            print('输出目录：%s' % outdir)
            return

    total = len(files)
    t0 = time.time()
    # 进度日志：窗口刷过去了也能回查
    plog_path = os.path.join(outdir, '_progress.log')
    try:
        plog = open(plog_path, 'w', encoding='utf-8')
    except Exception:
        plog = None

    def log(line):
        print(line, flush=True)
        if plog:
            plog.write(line + '\n')
            plog.flush()

    log('=' * 62)
    log('  共 %d 个 PDF ／ 并发 %d ／ %s%s' % (
        total, a.jobs, '%.0f dpi OCR' % a.dpi,
        ('  （已跳过 %d 个转换过的）' % n_skipped) if n_skipped else ''))
    log('  进度日志：%s' % plog_path)
    log('=' * 62)
    log('')

    n_done = n_fail = 0
    n_text = n_ocr = n_noocr = n_pairs = 0
    ocr_err_total = Counter()

    def job(p):
        out = _outname(p)
        tmp = None
        try:
            base, md, st = convert(p, a.dpi)
            # 原子写入：先写 .part，成功后再改名。
            # 否则中断时留下半截 .md，续跑会误判成「已完成」而跳过
            tmp = out + '.part'
            with open(tmp, 'w', encoding='utf-8') as f:
                f.write(md)
                f.flush()
                os.fsync(f.fileno())
            os.replace(tmp, out)
            return p, out, st, None
        except Exception as e:
            # 清掉残留的 .part，避免脏文件堆积
            if tmp and os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except Exception:
                    pass
            return p, None, None, repr(e)

    with ThreadPoolExecutor(a.jobs) as ex:
        for p, out, st, err in ex.map(job, files):
            n_done += 1
            elapsed = time.time() - t0
            pct = n_done * 100.0 / total
            # 剩余时间：按平均速度估（至少跑完 2 份再估，否则不准）
            if n_done >= 2 and n_done < total:
                eta = elapsed / n_done * (total - n_done)
                eta_s = '  预计剩余 ~%s' % _fmt_dur(eta)
            elif n_done >= total:
                eta_s = ''
            else:
                eta_s = '  预计剩余 计算中'

            head = '[%d/%d %5.1f%%] 已用 %s%s' % (
                n_done, total, pct, _fmt_dur(elapsed), eta_s)

            if err:
                n_fail += 1
                log('%s  ❌ %s  %s' % (head, os.path.basename(p), err))
                continue

            n_text += st['text']
            n_ocr += st['ocr']
            n_noocr += st['noocr']
            n_pairs += st['pairs']
            if st.get('ocr_err'):
                ocr_err_total.update(st['ocr_err'])

            if a.quiet:
                # 安静模式：只每 10 份或最后一份刷一次
                if n_done % 10 == 0 or n_done == total:
                    log(head)
            else:
                log('%s  ✅ %s  (文本页 %d ／ 扫描页 %d ／ 数据行 %d)%s' % (
                    head, os.path.basename(out), st['text'], st['ocr'], st['pairs'],
                    '  ⚠ %d 页未OCR' % st['noocr'] if st['noocr'] else ''))

    dur = time.time() - t0
    log('')
    log('=' * 62)
    log('  完成 %d 个（失败 %d）／ 用时 %s' % (n_done, n_fail, _fmt_dur(dur)))
    log('  原生文本页 %d ／ 扫描页 %d（其中 OCR 成功 %d ／ 失败 %d）'
        % (n_text, n_ocr, n_ocr - n_noocr, n_noocr))
    for w in _OCR_WARN:
        log(w)
    if n_noocr:
        log('')
        log('  ⚠ 有 %d 页扫描件没识别出来，这些页在 md 里是空的：' % n_noocr)
        for k, v in ocr_err_total.most_common(5):
            log('      %-24s %d 页' % (k, v))
        log('  → 按原因分别处理：')
        if any(k.startswith('no-tesseract') or k.startswith('lang') for k in ocr_err_total):
            log('      no-tesseract / lang*  → 确认 tesseract 与 chi_sim、eng 语言包已就位')
        if ocr_err_total.get('empty-output'):
            log('      empty-output        → 该页几乎是空白页/极低对比图，tesseract 识别不出东西，')
            log('                            多半本来就没内容，可人工扫一眼确认')
        if any(k.startswith('rc=') for k in ocr_err_total):
            log('      rc=<非0>             → tesseract 进程崩溃，常见是单页图片过大或内存不足，')
            log('                            可对该文件单独用 --dpi 200 重跑')
        if any(k.startswith('timeout') for k in ocr_err_total):
            log('      timeout             → 该页太复杂，可单独提高 OCR_TIMEOUT 或降 dpi 重跑')
        log('  → 只重跑失败的那几个文件即可，不用全量重来。')
    log('  识别数据行 %d' % n_pairs)
    log('  输出目录：%s' % outdir)
    log('=' * 62)
    if plog:
        plog.close()


if __name__ == '__main__':
    main()
