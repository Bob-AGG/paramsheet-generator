#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
verify_md.py — 在【有原始 PDF 的机器上】自动校验 pdf2md 的转换结果

解决的核心问题：转完之后怎么知道对不对？Mac 上没有原始文件，肉眼看不出来。
本脚本在原地比对 PDF 与 .md，只输出一份小报告（CSV + TXT），传回 Mac 即可。

校验三类问题：
  ① 数值丢失 —— PDF 文本层里的每个数字，必须能在 md 里找到（含 <details> 兜底块）
  ② 数值错列 —— md 表格每一行的数字序列，必须能在 PDF 某一行（或连续 ≤3 行拼接）里按顺序找到
  ③ 结构缺失 —— 页数对不上、md 为空、扫描页没 OCR

带页标记（## 第 N 页）的 md 按页比对；老格式无页标记则整篇比对。

用法：
  python verify_md.py "D:\\参数单目录"
  python verify_md.py "D:\\参数单目录" --md-dir "D:\\参数单目录\\md_out"
  python verify_md.py "D:\\参数单目录" --limit 50

输出（默认 md 目录下 _verify/）：
  _verify.csv          每份一行，Excel 直接开
  _verify_report.txt   人读版，只列有问题的文件 + 具体缺什么
"""
import sys, os, re, csv, argparse
from collections import Counter

try:
    import fitz
except ImportError:
    sys.exit("缺少 PyMuPDF，请先安装：\n  python -m pip install pymupdf -i https://pypi.tuna.tsinghua.edu.cn/simple")

HERE = os.path.dirname(os.path.abspath(__file__))

NUM_RE = re.compile(r'\d[\d,]*(?:\.\d+)?')


# Windows 控制台默认 cp936，输出 GBK 打不出的字符（如 ×、／）会直接崩
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(errors='replace')
    except Exception:
        pass


def norm_num(s):
    s = s.replace(',', '').strip('.')
    if not s:
        return ''
    if re.fullmatch(r'0\d+', s):
        s = s.lstrip('0') or '0'
    return s


def nums_of(text):
    return [n for n in (norm_num(m) for m in NUM_RE.findall(text or '')) if n]


# ---------------- PDF 侧 ----------------

# ---------------- 版面：版缝检测（自带，不依赖 pdf2md.py）----------------

def find_gutters(words, page_w):
    """竖直版缝：所有词 x 覆盖画直方图，找 ≥12pt 且位于中间区域的空隙"""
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


def rows_of(words, tol=3.5):
    """y 聚类成行 → [[word, ...] ...] 按 y 升序，行内按 x 升序"""
    rows = []
    for w in sorted(words, key=lambda x: ((x[1] + x[3]) / 2, x[0])):
        yc = (w[1] + w[3]) / 2
        for r in rows:
            if abs(r[0] - yc) <= tol:
                r[1].append(w)
                break
        else:
            rows.append([yc, [w]])
    rows.sort(key=lambda r: r[0])
    return [sorted(r[1], key=lambda w: w[0]) for r in rows]


def page_row_sigs(page):
    words = page.get_text("words")
    if not words:
        return []
    gut = find_gutters(words, page.rect.width)
    chunks = split_into_columns(words, gut) if gut else [words]
    sigs = []
    for chunk in chunks:
        for row in rows_of(chunk):
            sig = [n for w in row for n in nums_of(w[4])]
            if sig:
                sigs.append(sig)
    return sigs


# ---------------- md 侧 ----------------

def md_pages(md_text):
    """[(page_no, page_text)]；无页标记则返回 [(0, 全文)]"""
    parts = re.split(r'^##\s*第\s*(\d+)\s*页.*$', md_text, flags=re.M)
    pages = []
    for i in range(1, len(parts), 2):
        pages.append((int(parts[i]) if parts[i].isdigit() else 0,
                      parts[i + 1] if i + 1 < len(parts) else ''))
    return pages or [(0, md_text)]


def strip_fallback(page_text):
    return re.sub(r'<details>.*?</details>', '', page_text, flags=re.S)


def md_table_rows(page_text):
    rows = []
    for line in strip_fallback(page_text).splitlines():
        t = line.strip()
        if not t.startswith('|'):
            continue
        cells = [c.strip() for c in t.strip('|').split('|')]
        if all(re.fullmatch(r':?-{2,}:?', c) for c in cells if c):
            continue
        if len(cells) < 2:
            continue
        rows.append((t, [n for c in cells for n in nums_of(c)]))
    return rows


def row_matches(sig, pdf_sigs):
    if not sig:
        return True, 'no-number'
    for r in pdf_sigs:
        if r == sig:
            return True, 'exact'
    for i in range(len(pdf_sigs)):
        acc = []
        for j in range(i, min(i + 3, len(pdf_sigs))):
            acc.extend(pdf_sigs[j])
            if acc == sig:
                return True, 'joined%d' % (j - i + 1)
            if len(acc) > len(sig):
                break
    return False, 'unmatched'


# ---------------- 主流程 ----------------

def verify_one(pdf_path, md_path):
    doc = fitz.open(pdf_path)
    md_text = open(md_path, encoding='utf-8', errors='replace').read()
    r = dict(pdf=os.path.basename(pdf_path), quality='ok', pages=doc.page_count,
            md_pages=0, ocr_pages=0, num_pdf=0, num_missing=0, dup_deficit=0,
            missing_sample='', rows=0, rows_bad=0, bad_sample='', flags=[])

    pages = md_pages(md_text)
    r['md_pages'] = 0 if (len(pages) == 1 and pages[0][0] == 0) else len(pages)
    if r['md_pages'] and r['md_pages'] != doc.page_count:
        r['flags'].append('页数不符(%d/%d)' % (r['md_pages'], doc.page_count))

    per_page, all_sigs = {}, []
    pdf_counts, md_counts = Counter(), Counter()
    for i, page in enumerate(doc):
        if len(page.get_text().strip()) < 30:
            r['ocr_pages'] += 1
            continue
        sigs = page_row_sigs(page)
        per_page[i + 1] = sigs
        all_sigs.extend(sigs)
        for s in sigs:
            pdf_counts.update(s)

    # 结构化区（表格/列表）里的数字 —— 这才是 clean2db 真正能抽到的
    for _, ptext in pages:
        md_counts.update(nums_of(strip_fallback(ptext)))

    # 全文（含 <details> 兜底原文块）里的数字 —— 人眼能看到，但抽取拿不到
    full_counts = Counter()
    for _, ptext in pages:
        full_counts.update(nums_of(ptext))

    # 判据分三级，别再混为一谈：
    #   ① 真丢   —— PDF 里有、md 全文都找不到  → 数据真的没了，最严重
    #   ② 只兜底 —— md 全文有、但只在 <details> 原文块里，没进结构化表格
    #               → 人看得到，clean2db 抽不到，等于抽取失败
    #   ③ 结构化区有、只是次数不足 → 合并单元格 / 跨行重复印，属正常排版，忽略
    gone, only_fb = [], []
    for n in pdf_counts:
        if not full_counts.get(n):
            gone.append(n)
        elif not md_counts.get(n):
            only_fb.append(n)
    gone.sort(key=lambda x: (-len(x), x))
    only_fb.sort(key=lambda x: (-len(x), x))

    r['num_pdf'] = len(pdf_counts)
    r['num_missing'] = len(gone)          # 真丢
    r['num_fallback_only'] = len(only_fb)  # 只在兜底块
    if gone:
        r['missing_sample'] = ' '.join(gone[:8])
        r['flags'].append('真丢%d个' % len(gone))
    if only_fb:
        r['fb_sample'] = ' '.join(only_fb[:8])
        r['flags'].append('未入表%d个' % len(only_fb))

    weak = sum(max(0, pdf_counts[n] - md_counts.get(n, 0)) for n in pdf_counts)
    r['dup_deficit'] = weak
    if weak and not gone:
        r['flags'].append('重复数偏差%d(忽略)' % weak)

    for no, ptext in pages:
        sigs = per_page.get(no) if no else None
        if sigs is None:
            sigs = all_sigs
        for text, sig in md_table_rows(ptext):
            if len(sig) < 2:
                continue
            r['rows'] += 1
            ok, _ = row_matches(sig, sigs)
            if not ok:
                r['rows_bad'] += 1
                if not r['bad_sample']:
                    r['bad_sample'] = text[:120]

    if r['rows_bad']:
        r['flags'].append('错列%d行' % r['rows_bad'])
    if r['ocr_pages']:
        r['flags'].append('扫描页%d' % r['ocr_pages'])
    if not md_text.strip():
        r['flags'].append('md空')
    if r['rows'] == 0:
        r['flags'].append('无表格行')

    if not md_text.strip() or r['rows'] == 0:
        r['quality'] = 'bad'
    elif r['num_missing'] or r['num_fallback_only'] or r['rows_bad']:
        r['quality'] = 'check'
    doc.close()
    return r


def resolve_target(path):
    """把用户拖进来的东西归一成 (pdf_dir, pdf_files, md_dirs)
    - 拖的是文件 → 只校这一个
    - 拖的是目录 → 整目录（并自动找 md_out 之类子目录）
    """
    path = path.strip().strip('"').rstrip('\\/')
    if not path:
        raise SystemExit('没有收到路径。')
    if os.path.isfile(path):
        if not path.lower().endswith('.pdf'):
            raise SystemExit('拖进来的不是 PDF：%s' % path)
        d = os.path.dirname(os.path.abspath(path))
        return d, [os.path.abspath(path)]
    if not os.path.isdir(path):
        raise SystemExit('路径不存在：%s' % path)
    pdf_dir = os.path.abspath(path)
    pdfs = []
    for root, dirs, files in os.walk(pdf_dir):
        dirs[:] = [d for d in dirs if d not in ('_verify', 'md_out', '__pycache__')]
        for f in files:
            if f.lower().endswith('.pdf'):
                pdfs.append(os.path.join(root, f))
    pdfs.sort()
    return pdf_dir, pdfs


def expected_md_name(pdf_path, pdf_dir):
    """与 pdf2md 的重名处理保持一致：同名 PDF 会输出 base__<relpath哈希6位>.md"""
    import hashlib
    base = os.path.splitext(os.path.basename(pdf_path))[0]
    rel = os.path.relpath(os.path.abspath(pdf_path), pdf_dir)
    tag = hashlib.sha1(rel.encode('utf-8')).hexdigest()[:6]
    return '%s__%s' % (base, tag), base


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('pdf_dir')
    ap.add_argument('--md-dir', default=None)
    ap.add_argument('--out', default=None)
    ap.add_argument('--limit', type=int, default=0)
    a = ap.parse_args()

    pdf_dir, pdfs = resolve_target(a.pdf_dir)
    md_dir = a.md_dir or pdf_dir

    # md 可能在 md_out / md_out_new / md / markdown 等子目录里，自动找。
    # 坑：跑过两次就会同时存在 md_out（旧）和 md_out_new（新），
    # 旧逻辑写死只认 md_out → 拿旧 md 去比，配对一片失败。
    # 改为：把所有候选目录都列出来，选 .md 文件最多的那个；并列时取新的。
    if not a.md_dir:
        cands = []
        try:
            for name in sorted(os.listdir(md_dir)):
                sub = os.path.join(md_dir, name)
                if not os.path.isdir(sub):
                    continue
                if not (name.lower().startswith('md') or name.lower() == 'markdown'):
                    continue
                n = sum(1 for f in os.listdir(sub) if f.lower().endswith('.md'))
                if n:
                    cands.append((n, os.path.getmtime(sub), sub))
        except OSError:
            pass
        if cands:
            cands.sort(key=lambda x: (x[0], x[1]))
            best = cands[-1][2]
            if best != md_dir:
                md_dir = best
            if len(cands) > 1:
                print('发现多个 md 目录，选中的是：%s' % os.path.basename(md_dir))
                for n, _, p in reversed(cands):
                    print('   %5d 个 md  %s%s' % (n, os.path.basename(p),
                                                '   ← 用这个' if p == best else ''))
                print('   （要指定别的目录，加 --md-dir "完整路径"）')
                print()
    out_dir = a.out or os.path.join(md_dir, '_verify')
    try:
        os.makedirs(out_dir, exist_ok=True)
        open(os.path.join(out_dir, '.w'), 'w').close()
        os.remove(os.path.join(out_dir, '.w'))
    except OSError:
        import tempfile
        out_dir = os.path.join(tempfile.gettempdir(), '_verify')
        os.makedirs(out_dir, exist_ok=True)

    md_index = {}
    for root, _, files in os.walk(md_dir):
        if os.path.abspath(root).startswith(os.path.abspath(out_dir)):
            continue
        for f in files:
            if f.lower().endswith('.md'):
                # 按 casefold 建索引：Windows 文件系统不区分大小写，
                # B010082310.md 与 b010082310.md 属同一个文件
                md_index.setdefault(os.path.splitext(f)[0].casefold(), []).append(
                    os.path.join(root, f))

    # pdf2md 按「文件名去掉扩展名」输出 md，同名 PDF 会共用一个 md，
    # 谁最后写完算谁 → 其余同名的比对结果全是假的。这里单独标出来。
    # ⚠️ 分组也必须 casefold：B010082310.pdf 和 b010082310.pdf 在 Windows 上
    #    属于同一输出名，pdf2md 会给它们各加哈希后缀，这里要按同一组处理。
    pdf_groups = {}
    for p in pdfs:
        pdf_groups.setdefault(
            os.path.splitext(os.path.basename(p))[0].casefold(), []).append(p)

    todo, no_md, dup = [], [], []
    for base, group in pdf_groups.items():
        if len(group) == 1:
            cands = md_index.get(base.casefold()) or []
            if cands:
                todo.append((group[0], max(cands, key=os.path.getmtime)))
            else:
                no_md.append(os.path.basename(group[0]))
            continue
        # 重名组：新版 pdf2md 会输出 base__<hash>.md，逐个精确配对。
        # 旧版只输出一个 base.md → 无法配对，单独归类，不能算成「缺 md」。
        matched, unmatched = [], []
        for p in group:
            hashed, _ = expected_md_name(p, pdf_dir)
            c = md_index.get(hashed.casefold()) or []
            (matched if c else unmatched).append(p)
            if c:
                matched_md = max(c, key=os.path.getmtime)
                todo.append((p, matched_md))
        if unmatched:
            dup.append((unmatched, md_index.get(base.casefold()) or []))
    if a.limit:
        todo = todo[:a.limit]

    print('PDF 目录：%s' % pdf_dir)
    print('md  目录：%s' % md_dir)
    print('PDF %d 份 / 唯一文件名 %d 个' % (len(pdfs), len(pdf_groups)))
    print('  可比对 %d 份 ／ 缺 md %d 份 ／ 同名无法配对 %d 份'
          % (len(todo), len(no_md), sum(len(g) for g, _ in dup)))
    if not pdfs:
        raise SystemExit('这个目录里没有找到 PDF 文件。')
    results = []
    dup_rows = []
    for i, (pdf, md) in enumerate(todo, 1):
        try:
            results.append(verify_one(pdf, md))
        except Exception as e:
            results.append(dict(pdf=os.path.basename(pdf), quality='error', pages=0,
                                md_pages=0, ocr_pages=0, num_pdf=0, num_missing=0,
                                num_fallback_only=0, dup_deficit=0, missing_sample='',
                                fb_sample='', rows=0, rows_bad=0, bad_sample='',
                                flags=['脚本异常:%s' % e]))
        if i % 20 == 0 or i == len(todo):
            pct = 100.0 * i / max(1, len(todo))
            print('  [%5.1f%%] 校验 %d/%d' % (pct, i, len(todo)), flush=True)
    cols = ['pdf', 'quality', 'pages', 'md_pages', 'ocr_pages', 'num_pdf',
            'num_missing', 'num_fallback_only', 'dup_deficit', 'rows', 'rows_bad',
            'missing_sample', 'fb_sample', 'bad_sample', 'flags']
    with open(os.path.join(out_dir, '_verify.csv'), 'w', encoding='utf-8-sig', newline='') as fh:
        w = csv.writer(fh)
        w.writerow(cols)
        for r in results:
            w.writerow([' / '.join(r['flags']) if c == 'flags' else r.get(c, '') for c in cols])

    with open(os.path.join(out_dir, '_duplicate_names.csv'), 'w', encoding='utf-8-sig', newline='') as fh:
        w = csv.writer(fh)
        w.writerow(['组', 'PDF路径', '找到的md'])
        for gi, (group, md_paths) in enumerate(dup, 1):
            for p in group:
                w.writerow([gi, p, ' | '.join(os.path.basename(x) for x in md_paths)])


    ok = [r for r in results if r['quality'] == 'ok']
    chk = [r for r in results if r['quality'] == 'check']
    bad = [r for r in results if r['quality'] in ('bad', 'error')]
    L = ['参数单 md 转换校验报告', '',
         'PDF 总数 %d ／ 唯一文件名 %d' % (len(pdfs), len(pdf_groups)),
         '可比对 %d ／ ok %d ／ 需核对 %d ／ 失败 %d ／ 缺md %d ／ 同名冲突 %d 组'
         % (len(results), len(ok), len(chk), len(bad), len(no_md), len(dup)),
         '数字总数 %d' % sum(r['num_pdf'] for r in results),
         '  真丢失  %d（%.2f%%）  ← PDF 有、md 全文都找不到，数据真没了' % (
             sum(r['num_missing'] for r in results),
             100.0 * sum(r['num_missing'] for r in results) /
             max(1, sum(r['num_pdf'] for r in results))),
         '  未入表  %d（%.2f%%）  ← md 里有，但只在 <details> 兜底原文块，'
         'clean2db 抽不到' % (
             sum(r['num_fallback_only'] for r in results),
             100.0 * sum(r['num_fallback_only'] for r in results) /
             max(1, sum(r['num_pdf'] for r in results))),
         '表格行 %d，错列 %d（%.2f%%）' % (
             sum(r['rows'] for r in results), sum(r['rows_bad'] for r in results),
             100.0 * sum(r['rows_bad'] for r in results) /
             max(1, sum(r['rows'] for r in results))),
         '扫描页合计 %d（靠 OCR，准确率天然低，需人工过一眼）' %
         sum(r['ocr_pages'] for r in results), '']
    if dup:
        L.append('=== 同名 PDF 无法配对 %d 份 ===' % sum(len(g) for g, _ in dup))
        L.append('  这些 PDF 文件名重复（在不同子目录），旧版 pdf2md 只输出一个 base.md，')
        L.append('  所以只有最后写完的那份是真结果。')
        L.append('  处理：用新版 pdf2md 重跑（会给重名的加 __哈希 后缀），然后重校。')
        for group, _ in dup[:10]:
            L.append('  · %s  ←  %d 份' % (os.path.basename(group[0]), len(group)))
        if len(dup) > 10:
            L.append('  ... 其余 %d 组见 _duplicate_names.csv' % (len(dup) - 10))
        L.append('')
    if chk:
        L.append('=== 需核对（缺数/错列）%d 份 ===' % len(chk))
        for r in chk:
            L.append('  [%s] 缺数%d 错列%d行｜%s' % (r['pdf'], r['num_missing'],
                                                 r['rows_bad'], ' / '.join(r['flags'])))
            if r['missing_sample']:
                L.append('      缺：%s' % r['missing_sample'])
            if r['bad_sample']:
                L.append('      疑错列：%s' % r['bad_sample'])
        L.append('')
    if bad:
        L.append('=== 失败 %d 份 ===' % len(bad))
        for r in bad:
            L.append('  [%s] %s' % (r['pdf'], ' / '.join(r['flags'])))
        L.append('')
    if no_md:
        L.append('=== 缺 md %d 份 ===' % len(no_md))
        L.extend('  %s' % f for f in no_md[:50])
        if len(no_md) > 50:
            L.append('  ... 其余 %d 份' % (len(no_md) - 50))
    txt = '\n'.join(L)
    rep = os.path.join(out_dir, '_verify_report.txt')
    open(rep, 'w', encoding='utf-8').write(txt)

    # 窗口关了也不怕：报告副本落在脚本同目录
    for name in ('last_report.txt', 'last_verify.csv'):
        try:
            src = os.path.join(out_dir, '_verify_report.txt' if name.endswith('.txt')
                               else '_verify.csv')
            dst = os.path.join(HERE, name)
            with open(src, 'rb') as fsrc, open(dst, 'wb') as fdst:
                fdst.write(fsrc.read())
        except Exception:
            pass

    print(txt)
    print('\n报告文件：%s' % rep)
    print('明细表格：%s' % os.path.join(out_dir, '_verify.csv'))
    print('副本：%s' % os.path.join(HERE, 'last_report.txt'))


if __name__ == '__main__':
    main()
