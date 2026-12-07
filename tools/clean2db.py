# -*- coding: utf-8 -*-
"""clean2db.py — 把 pdf2md 产出的 .md 清洗成结构化数据

用法:
    python clean2db.py <md目录> [-o 输出目录] [--min-fields 2]

输出:
    <out>/cleaned/<原名>.json   每份的结构化结果（完整保真）
    <out>/_summary.csv          汇总表（Excel 直接打开）
    <out>/_report.txt           质量报告 + 待人工复核清单

设计原则:
  1. 表格行一律当数据保留，噪声过滤只作用于文本行
  2. 读不到的字段留空，不填 0、不猜
  3. OCR 低置信页产生的数据单独标记，不混进高置信数据
  4. 原文 .md 不动，清洗结果另存
"""

import sys
import os
import re
import json
import csv
import argparse
from collections import Counter, OrderedDict

# ---------------------------------------------------------------- 噪声判定

NOISE_RULES = [
    ('目录', re.compile(r'\.{6,}')),
    ('标准', re.compile(r'\b(EN|IEC|ISO|NEMA|UL|CSA|DIN)\s*\d{3,}', re.I)),
    ('标准', re.compile(r'\bGB/?T?\s*\d{3,}')),
    ('法规', re.compile(r'\b\d{4}/\d+/(EC|EU|EEC)\b')),
    ('联系', re.compile(r'\b(Tel|Fax|Phone|Mobile|E-?mail)\b\s*[:：]?', re.I)),
    ('邮箱', re.compile(r'[\w.\-]+@[\w.\-]+\.\w+')),
    ('联系', re.compile(r'(联系人|联系方式|联系电话|地址|电话|传真)')),
    ('地址', re.compile(r'\b(ROAD|ZONE|STREET|AVENUE|PROVINCE|CHINA)\b', re.I)),
    ('页码', re.compile(r'^\d{1,3}$')),
]

# 兜底噪声：整行都是"释义性"长句（PRP/ESP 定义、条件说明）
NOISE_KEYWORDS = [
    'prime power is available', 'standby power rating',
    'in accordance with ISO', 'overload is not allowed',
    'nominal power assigned', 'barometric pressure',
    'relative humidity', 'for an unlimited number',
    'variable load applications', 'emergency power',
]


def noise_kind(s):
    """返回噪声类型，非噪声返回 None"""
    for kind, pat in NOISE_RULES:
        if pat.search(s):
            return kind
    low = s.lower()
    for kw in NOISE_KEYWORDS:
        if kw in low:
            return '释义'
    return None


def looks_garbage(s):
    """OCR 乱码判定：有效字符占比过低"""
    if len(s) < 4:
        return False
    good = 0
    for c in s:
        if c.isalnum() or c in ' -_/.,:%()[]{}°³²×√±~#&*+=<>' or ord(c) > 0x2E80:
            good += 1
    return good / len(s) < 0.55


# ---------------------------------------------------------------- 表格解析

def is_sep_row(cells):
    return all(re.fullmatch(r':?-{2,}:?', c.strip()) for c in cells if c.strip()) \
        and any(c.strip() for c in cells)


def parse_table_row(line):
    s = line.strip()
    if s.startswith('|'):
        s = s[1:]
    if s.endswith('|'):
        s = s[:-1]
    return [c.strip() for c in s.split('|')]


def is_placeholder_header(cells):
    """pdf2md 生成的 `| 字段 | 值 |` 是标记，不是真表头"""
    return len(cells) == 2 and cells[0] == '字段' and cells[1] == '值'


# 页码交叉引用 / 表格导航标记 —— 不是参数
XREF_RE = re.compile(
    r'第\s*\d+(?:\s*/\s*\d+)*\s*页|咨询工厂|根据需要|\(第\d'
    r'|^\(?续\)?$|^页$|^\(?续\)?\s*第$|^\.{3,}$')

# 纯数字，或「数字+单位」（650kVA / 84.4L / 18 m3/s / 1500R.P.M.）
NUM_RE = re.compile(r'^-?\d+(?:\.\d+)?$')
# 单元格内「标签 : 值」——发动机数据单常见（No. of Cylinders : 16）
INNER_PAIR_RE = re.compile(r'^([^:：]{2,40})\s*[:：]\s*(\S.*)$')

NUM_UNIT_RE = re.compile(
    r'^-?\d+(?:\.\d+)?\s*'
    r'(?:k?[Vv][Aa]|[Kk][Ww]|[Vv]|[Aa]|[Hh]z|[Kk][Gg]|[Mm][Mm]|[Cc][Mm]|'
    r'[Mm]|[Ll]|[Hh]|dB\(?[Aa]\)?|[Kk][Pp][Aa]|[Bb]ar|°[CF]|%|[Ss])$')

# 尺寸三元组/二元组：3300*1360*2145、4376×1554×2557、1200x800
# 不认这个会导致「Dimension(L*W*H)」行被判成表头，把尺寸整行吞掉
# 允许尾随单位（1787×918×1304mm）和 * 两侧空格（4320*1354* 2320）
# 也允许每个数后面带 L/W/H 标注（图纸常见：4120(L)X1146(W)X2357(H)）
DIM_RE = re.compile(
    r'^-?\d+(?:\.\d+)?\s*(?:\([lwh]\))?'
    r'(?:\s*[*x×]\s*-?\d+(?:\.\d+)?\s*(?:\([lwh]\))?)+'
    r'\s*(?:mm|cm|m)?$', re.I)


def _is_num(c):
    t = c.strip()
    return bool(NUM_RE.match(t) or NUM_UNIT_RE.match(t) or DIM_RE.match(t))


def count_data_rows(rows):
    """统计「像数据行」的行数：首格非空 且 至少 2 个数值格"""
    n = 0
    for r in rows:
        if not r or not r[0].strip():
            continue
        nums = sum(1 for c in r[1:] if _is_num(c))
        if nums >= 2:
            n += 1
    return n


def build_table(rows):
    """把多行嵌套表头的表格拆成 (headers, records)

    pdf2md 的输出里，表头是多行堆叠的（电压组 → 温升 → KW/KVA），
    数据行的首格是型号。这里按列把表头上每层的文字叠起来当列名。
    """
    # 数据行宽度取众数。
    # 先用严格判据（≥2 个数值格）；整表都是 TBA / 只有一栏有值时严格判据会
    # 一个都不剩（如 `| Weight(kg) | TBA | 1250 |`），此时退化为按行宽众数。
    widths = Counter(len(r) for r in rows if count_data_rows([r]))
    if not widths:
        widths = Counter(len(r) for r in rows if r)
    if not widths:
        return None, []
    w = widths.most_common(1)[0][0]

    # 数据行：首格非空 + ≥2 个数值格。
    # 例外：首格是字段名（Weight/Dimension/Fuel tank）时，1 个数值也算 ——
    # 另一栏常是 TBA（如 `| Weight(kg) | TBA | 1250 |`），否则整行被漏掉。
    def _is_data_row(r):
        if len(r) != w or not r or not r[0].strip():
            return False
        nums = sum(1 for c in r[1:] if _is_num(c))
        if nums >= 2:
            return True
        return nums >= 1 and match_key(r[0]) is not None

    data_idx = [i for i, r in enumerate(rows) if _is_data_row(r)]
    if not data_idx:
        return None, []

    first = data_idx[0]
    header_rows = rows[:first]
    data_rows = [rows[i] for i in data_idx]

    # 逐列叠表头
    headers = []
    for j in range(w):
        parts = []
        for hr in header_rows:
            if j >= len(hr):
                continue
            t = hr[j].strip()
            if not t or t in ('-', '—'):
                continue
            if not parts or parts[-1] != t:
                parts.append(t)
        headers.append(' / '.join(parts) if parts else 'col%d' % (j + 1))

    # 重名列加序号
    seen = Counter()
    out_h = []
    for h in headers:
        seen[h] += 1
        out_h.append(h if seen[h] == 1 else '%s_%d' % (h, seen[h]))
    headers = out_h

    records = []
    for r in data_rows:
        rec = OrderedDict()
        rec['model'] = r[0].strip()
        for j in range(1, w):
            v = r[j].strip() if j < len(r) else ''
            if v and v not in ('-', '—', 'TBA'):
                rec[headers[j]] = v
        records.append(rec)

    return headers, records


def is_empty_header(cells):
    return not any(c.strip() for c in cells)


# ---------------------------------------------------------------- 关键字段

KEY_ALIASES = OrderedDict([
    ('model',     ['型号', '机型', 'model', 'type']),
    ('power_kva', ['kva', '额定容量', '视在功率']),
    ('power_kw',  ['kw', '额定功率', '有功功率']),
    ('voltage',   ['电压', 'voltage', 'standard voltage', 'available voltage']),
    ('frequency', ['频率', 'frequency']),
    ('engine',    ['engine', '发动机', '引擎', '柴油机']),
    ('weight',    ['重量', 'weight', '净重']),
    # ⚠️ 'demension' 是图纸上的真实拼写错误（少一个 i），9A 系列 2689 份都这么写，
    #    只认正确的 dimension 会导致整批图纸尺寸抽不到。'demension' 是 'dimension'
    #    的子串吗？不是，所以必须单独列出来。
    ('dimension', ['dimension', 'demension', '尺寸', '外形尺寸']),
    ('fuel',      ['燃油', 'fuel', '油箱']),
])


def match_key(label):
    """把表格标签映射到标准字段名"""
    ll = label.lower().strip()
    # ⚠️ `Engine model` / `发动机型号` 里的 model 子串会把**发动机型号**误判成**机组型号**
    #    （真实数据：model = {"label":"Engine model","value":"KTA38-G3"}，机组其实是 CU1000D6A）。
    #    ⚠️ 但**不能整条拦截含 engine 的标签** —— `Engine brand` 正是发动机品牌字段！
    #    第一版写成「含 engine 就 return None」，直接把发动机字段从 5058 打到 29，已修正。
    #    正确做法：只针对 model 这一个字段做排除。
    if re.search(r'engine\s*model|发动机型号|引擎型号|engine\s*type', ll) \
            and not re.search(r'genset|机组|generator|发电机组', ll):
        return None
    for std, aliases in KEY_ALIASES.items():
        for a in aliases:
            if a in ll:
                return std
    return None


# 必须是数值的字段：只收数字 / 数字+单位 / 尺寸三元组，
# 组内用 "/" 分隔（OPEN / SILENT 两栏）。
# 否则 `Dry weight | kg`（值是单位）、`Total weight | Cooling water ...`
# （值是一段说明）这类会被当成重量写进库 —— 错数据比缺数据更糟。
NUMERIC_FIELDS = {'weight', 'dimension'}
KG_RE = re.compile(r'^-?\d+(?:\.\d+)?\s*kg$', re.I)


# 机型型号一定含数字（CU1000D6A / LSA 44.3 M6 / P22D5 / 12V2000G26F）。
# 含 0 个数字的「型号」全是表格首列标签被误当型号：
#   Self-excited(3197 次) / Advanced Model (Optional) / 备 注 / PMG / AREP /
#   Belt driven pusher / Overhead valve / H class / Brushless ...
def _valid_model(v):
    v = (v or '').strip()
    if not v or len(v) < 2 or len(v) > 60:
        return False
    if not re.search(r'\d', v):
        return False              # 没数字 → 不是型号
    if re.search(r'\.{4,}', v):   # 省略号填充
        return False
    # 含尺寸三元组 / 单位 / 计量词 → 是表格标签不是型号。
    # 真实假值：`Dimension(L*W*H) (mm) 4000*1610*2172`（21 份）、`250 kVA (50Hz) 50 200`
    if re.search(r'\d\s*[*x×]\s*\d\s*[*x×]\s*\d', v):
        return False
    if re.search(r'dimension|weight|demension|\(mm\)|\(kg\)|\bmm\b|\bkg\b|\bkva\b|\bkw\b|\bhz\b|\bamp\b|\bvolt',
                 v, re.I):
        return False
    # 励磁/选配说明被当成型号：`AREP + PMI + D550`、`PMG`、`SHUNT`
    if re.search(r'arep|pmg|pmi|shunt|brushless|self-excited|excitat', v, re.I):
        return False
    if '+' in v:                  # 型号里不会有加号，是拼接说明
        return False
    return True


def _valid_field_value(std, v):
    """数值字段的值合法性校验；非数值字段一律放行"""
    if std not in NUMERIC_FIELDS:
        return True
    if not v:
        return False
    parts = [p.strip() for p in v.split('/')]
    if not parts:
        return False
    # 允许空槽：` / 2150*780*2015` 表示「开架无数据、静音有值」，
    # 空槽是用来占列位置的，不能因为它就把整行丢掉，
    # 更不能把静音值挤到开架位置上。
    if not any(parts):
        return False
    for p in parts:
        if not p:
            continue
        if p.upper() in ('NA', 'N/A', 'TBA', '-', '—'):
            return False
        # 尺寸必须是 NxNxN（或带单位）；单个数字（75 / 2998 / 125mm）
        # 多半是缸径、行程、重量之类的别的量，不能当整机尺寸
        if std == 'dimension':
            if not DIM_RE.match(p):
                return False
            # 挡住 PDF 转换阶段被截断的尺寸：5680*2280*248（应为 2480）、
            # 4915*1600*24（应为 24xx）。机组高度不可能小于 500mm，
            # 前两段都是 4 位数而末段不到 500 → 判定截断，宁可留空也不写错值。
            seg = re.findall(r'\d+(?:\.\d+)?', p)
            if len(seg) >= 3:
                lungs = [len(x.split('.')[0]) for x in seg[:2]]
                last = float(seg[2])
                if max(lungs) >= 4 and last < 500:
                    return False
        else:
            if not (_is_num(p) or KG_RE.match(p)):
                return False
    return True


# ---------------------------------------------------------------- 主流程

PAGE_RE = re.compile(r'^## 第 (\d+) 页\s*`([^`]*)`\s*$', re.M)
COL_RE = re.compile(r'^#### 第 (\d+) 栏\s*$', re.M)


def split_pages(body):
    """按页标记切分，返回 [(页码, 页标记, 内容)]"""
    marks = list(PAGE_RE.finditer(body))
    if not marks:
        return [(1, '', body)]
    out = []
    for i, m in enumerate(marks):
        start = m.end()
        end = marks[i + 1].start() if i + 1 < len(marks) else len(body)
        out.append((int(m.group(1)), m.group(2), body[start:end]))
    return out


def parse_file(path):
    raw = open(path, encoding='utf-8').read()
    base = os.path.splitext(os.path.basename(path))[0]

    m = re.search(r'>\s*页数：(\d+)\s*／\s*SHA256：`([0-9a-f]+)`', raw)
    n_pages = int(m.group(1)) if m else 0
    sha = m.group(2) if m else ''

    # 去掉兜底 details 块，避免重复计数
    body = re.sub(r'<details>.*?</details>', '', raw, flags=re.S)
    # 砍掉 pdf2md 自己追加的统计段（不是源文件内容，读回来自我污染）
    body = re.sub(r'\n---\s*\n##\s*提取统计.*\Z', '', body, flags=re.S)

    fields = OrderedDict()      # 字段→值
    tables = []                 # 多列数据表
    headings = []               # 小标题（结构参考）
    noise_stat = Counter()
    n_ocr_lowconf = 0
    ocr_pages = []

    for pno, mark, content in split_pages(body):
        lowconf = 'OCR' in mark and '低置信度' in mark
        noocr = '未安装OCR' in mark or '未安装 OCR' in mark
        if lowconf:
            n_ocr_lowconf += 1
            ocr_pages.append(pno)

        lines = content.split('\n')
        i = 0
        while i < len(lines):
            line = lines[i]
            s = line.strip()

            if not s:
                i += 1
                continue
            if s.startswith('<!--') or s.startswith('####') or s.startswith('```'):
                i += 1
                continue

            # ---- 表格块 ----
            if s.startswith('|'):
                block = []
                while i < len(lines) and lines[i].strip().startswith('|'):
                    block.append(lines[i])
                    i += 1
                rows = []
                for b in block:
                    cells = parse_table_row(b)
                    if is_sep_row(cells) or is_empty_header(cells):
                        continue
                    rows.append(cells)
                if not rows:
                    continue

                # ① 宽表（>=3 列）：多行嵌套表头 → 结构化记录
                ncol = Counter(len(r) for r in rows).most_common(1)[0][0]
                if ncol >= 3:
                    hdr, recs = build_table(rows)
                    if recs:
                        tables.append({'page': pno, 'lowconf': lowconf,
                                       'cols': ncol, 'headers': hdr,
                                       'records': recs})
                        continue

                # ② 2 列表格 → 绝大多数是「字段 | 值」
                #    注意：不能只认 `| 字段 | 值 |` 这个占位表头，
                #    参数单里的 Engine brand / Weight 这类表没有占位表头
                if ncol == 2:
                    pairs = []
                    for r in rows:
                        if is_placeholder_header(r):
                            continue
                        if len(r) < 2:
                            continue
                        k, v = r[0].strip(), r[1].strip()
                        if not k or not v or v in ('TBA', '-', '—', ''):
                            continue
                        pairs.append((k, v))

                    data_pairs = [(k, v) for k, v in pairs
                                  if _is_num(k) and _is_num(v)]
                    # 键是数字 → 是丢了表头的数据行，不是字段
                    if pairs and len(data_pairs) >= max(2, len(pairs) * 0.5):
                        tables.append({
                            'page': pno, 'lowconf': lowconf, 'cols': 2,
                            'headers': ['col1', 'col2'],
                            'records': [OrderedDict([('model', k), ('col2', v)])
                                        for k, v in pairs]})
                        continue

                    for k, v in pairs:
                        # 型号被误判成字段名（如 QYK354C2 = QY12）→ 不是字段
                        if re.match(r'^[A-Z]{2,}[\d.]*[A-Z]?\d+$', k):
                            continue
                        # 纯数字键（563.0 = 477.4）也不是字段
                        if _is_num(k):
                            continue
                        if len(k) > 60:
                            continue
                        # 页码交叉引用 / 电压档对照，不是参数（如「(第7/9页)」）
                        if XREF_RE.search(k) or k.startswith('('):
                            continue
                        if k == v:      # 键值相同 = 排版产物
                            continue
                        # 单元格内自带「标签 : 值」→ 拆开（发动机数据单常见）
                        m_in = INNER_PAIR_RE.match(k)
                        if m_in and not _is_num(m_in.group(1)):
                            fields.setdefault(m_in.group(1).strip(), v)
                            continue
                        fields.setdefault(k, v)
                    continue

                # ③ 其它：留下来备查
                if len(rows) >= 2:
                    tables.append({'page': pno, 'lowconf': lowconf,
                                   'cols': ncol, 'headers': [],
                                   'records': [{'model': r[0] if r else ''} for r in rows]})
                continue

            # ---- 文本行 ----
            kind = noise_kind(s)
            if kind:
                noise_stat[kind] += 1
                i += 1
                continue
            if looks_garbage(s) and not lowconf:
                noise_stat['乱码'] += 1
                i += 1
                continue
            # 短行、无句末标点 → 当小标题
            if len(s) <= 40 and not re.search(r'[。.!?；;：:]\s*$', s):
                headings.append(s)
            else:
                noise_stat['正文'] += 1
            i += 1

    # ---- 关键字段抽取（从键值对 + 表头里找）----
    # 3 列表里「首列是标签」的情况（OPEN / SILENT 分栏）：
    #   | ITEMS | OPEN | SILENT |
    #   | Weight(kg) | 3400 | 4005 |
    # 这类行被当成数据行存进 records，首列标签要回捞成字段。
    # ⚠️ 必须严格限定标签白名单：match_key 是子串匹配，放任会误命中
    #    （`kWb` 含 `kw`、`Voltage` 数据行被整行拼接）→ 写出 `电压=R/24/VDC` 这种错值。
    SHIP_LABEL_RE = re.compile(
        r'^(?:net\s*)?weight|^weight|^dimension|^fuel\s*tank|'
        r'^length|^width|^height|^净重|^重量|^尺寸|^外形尺寸|^油箱|^燃油箱',
        re.I)
    SHIP_KEYS = {'weight', 'dimension'}
    for t in tables:
        for rec in (t.get('records') or []):
            label = (rec.get('model') or '').strip()
            if not label or len(label) > 40:
                continue
            if not SHIP_LABEL_RE.search(label):
                continue
            std = match_key(label)
            if not std or std not in SHIP_KEYS or std in fields:
                continue
            # ⚠️ 必须**按列位置**收集，不能只把有效值挤在一起。
            # 真实数据 `| Dimension(L*W*H) (mm) | TBA | 2150*780*2015 |`：
            # 第一栏 TBA（开架无数据）、第二栏才是静音。若丢掉空位，
            # 静音值会被下游当成开架值（下游按「第1段=开架 / 第2段=静音」解析）。
            slots = []
            # ⚠️ 标签单元格里粘连了第一个值，必须捞回来。
            # 真实数据：`| Dimension(L*W*H) (mm) 3730*1930*2338 |   | 5612*2190*2520 |`
            # 开架尺寸粘在标签后面 → 只取后两格会把开架当成静音（曾致 151 份错位）。
            for m in re.finditer(r'\d+(?:\.\d+)?(?:\s*[*x×]\s*\d+(?:\.\d+)?)+', label):
                glued = m.group(0)
                if std == 'dimension' and DIM_RE.match(glued):
                    slots.append(glued)
                    break
            for k, v in rec.items():
                if k == 'model':
                    continue
                v = (v or '').strip()
                if std == 'dimension':
                    ok = bool(v) and bool(DIM_RE.match(v))
                else:
                    ok = bool(v) and (_is_num(v) or bool(KG_RE.match(v)))
                # 保留空位（TBA/无效值），只为占住列位置
                slots.append(v if ok else '')
            while slots and not slots[-1]:
                slots.pop()
            if any(slots):
                fields[label] = ' / '.join(slots)

    key_fields = OrderedDict()
    for k, v in fields.items():
        std = match_key(k)
        if not std or std in key_fields:
            continue
        # 数值字段做类型校验，挡掉「Dry weight | kg」这类把单位当值的情况
        if not _valid_field_value(std, v.strip()):
            continue
        # 型号必须是真型号（含数字），挡掉 Self-excited / PMG / 备注 这类标签
        if std == 'model' and not _valid_model(v):
            continue
        if std not in key_fields:
            key_fields[std] = {'label': k, 'value': v}

    # ---- 功率表识别：有结构化记录、且记录带型号 + 多个数值列 ----
    power_tables = []
    for t in tables:
        recs = t.get('records') or []
        if len(recs) < 2:
            continue
        numeric_cols = 0
        for j in range(1, min(t.get('cols', 0), 12)):
            hit = 0
            for rec in recs:
                vals = list(rec.values())
                if j < len(vals) and _is_num(vals[j]):
                    hit += 1
            if hit >= max(1, len(recs) * 0.5):
                numeric_cols += 1
        if numeric_cols >= 2:
            power_tables.append(t)

    # ---- 从功率表里抽「型号 / kVA / kW」（这些在列里，不在键值对里）----
    KVA_RE = re.compile(r'^(\d+(?:\.\d+)?)\s*kVA$', re.I)
    KW_RE = re.compile(r'^(\d+(?:\.\d+)?)\s*kW$', re.I)
    POWER_LABELS = ('power', '功率', '额定功率', '容量', 'output')

    # ⚠️ PRP（主用/常用）和 EPS（备用/待机）**必须分开存**。
    #    旧库 prp_kva / eps_kva 是两个字段，混填会让选型直接错。
    #    列头真实形态：items/prp/eps（3154 张）、items/prp/esp（207 张）、
    #    名称/单位/备用/常用、designation/unit/standby/prime ...
    def _col_role(h):
        h = str(h or '').lower()
        # ⚠️ COP = Continuous Power（持续功率），比 PRP 小，**绝不能当 PRP**。
        #    真实数据：`| ITEMS | COP | PRP | EPS |` + `| Power | 1000kVA | 1280kVA | 1400kVA |`
        #    原逻辑把认不出的首列默认当 PRP，于是 PRP 全部抓成 COP（系统性偏低）：
        #    CU1675D5A 抓到 1400（旧库 1650 才对）、B3500E6 抓到 2200（应 3200）。
        if re.search(r'\bcop\b|continuous|持续功率|持续', h):
            return 'cop'
        if re.search(r'\bprp\b|prime|常用|主用|连续|continuous', h):
            return 'prp'
        if re.search(r'\beps\b|\besp\b|standby|stand-by|备用|待机', h):
            return 'eps'
        return None

    models = []
    for t in power_tables:
        heads = [str(h or '') for h in (t.get('headers') or [])]
        # 这张表有没有明确标注 prp/eps 的列？
        #   有 → 严格只收明确命中的列（认不出的 col1/col2 一律不收，避免抓成 COP）
        #   没有 → 退回原来的按顺序兜底（第一值列当 PRP）
        has_explicit = any(_col_role(h) in ('prp', 'eps') for h in heads)
        for rec in (t.get('records') or []):
            label = (rec.get('model') or '').strip()
            if not label:
                continue
            # 型号列表（首列是型号的功率表）
            if re.search(r'[A-Za-z]', label) and re.search(r'\d', label) \
                    and label.lower() not in POWER_LABELS:
                if label not in models:
                    models.append(label)
            # 功率行：label 是 Power/功率，值里带 kVA/kW 单位
            if any(pl in label.lower() for pl in POWER_LABELS) or label.lower() == 'power':
                keys = list(rec.keys())
                for j, k in enumerate(keys):
                    if k == 'model':
                        continue
                    v = rec[k]
                    m_kva = KVA_RE.match(v.strip())
                    m_kw = KW_RE.match(v.strip())
                    role = _col_role(heads[j] if j < len(heads) else k)
                    if not role:
                        role = _col_role(k)
                    if not role:
                        if has_explicit:
                            continue      # 表里有明确 PRP/EPS → 认不出的列不要
                        # 列头认不出（col1/col2）→ 按惯例第一值列当 PRP
                        role = 'prp'
                    if role == 'cop':
                        continue          # COP 单独不要，绝不混进 PRP
                    if m_kva:
                        fld = 'power_kva_' + role
                        if fld not in key_fields:
                            key_fields[fld] = {'label': '%s(%s)' % (label, k),
                                               'value': m_kva.group(1)}
                    elif m_kw:
                        fld = 'power_kw_' + role
                        if fld not in key_fields:
                            key_fields[fld] = {'label': '%s(%s)' % (label, k),
                                               'value': m_kw.group(1)}

    # ⚠️ 功率自洽校验：kW / kVA 必须约等于功率因数。
    #    **三相 PF≈0.8，单相 PF=1.0**（真实数据里单相机组原文写 `1P / PF 1.0`，
    #    此时 kW == kVA 是正常的，不能当错值删掉 —— 第一版一律按 0.8 判，
    #    把 AF13D5/AF17D6/CU20D6 等 14 条正确单相数据误判成异常）。
    #    比值明显不对 → 列抓串了，或**源 PDF 自己写错**，两种都不能入库。
    #    真实反例：B3500E6 抽到 2200kVA / 2650kW（比值 1.20，kW 比 kVA 还大，不可能）；
    #    同型号另一份文件是 3200kVA / 2650kW（0.83，正确）→ 说明 2200 是源文件笔误。
    #    错数据比缺数据更糟 → 留空。
    _freq_str = ''
    try:
        _freq_str = str(key_fields.get('frequency', {}).get('value') or '')
    except Exception:
        _freq_str = ''
    # 判定基准优先级：
    #   ① 原文显式写了 PF 值 → **就用它当基准**（最可靠）
    #   ② 没写 PF → 单相按 1.0、三相按 0.8
    _pf_exp = None
    _m_pf = re.search(r'pf\s*[:=]?\s*([01](?:\.\d+)?)', _freq_str, re.I)
    if _m_pf:
        try:
            _v = float(_m_pf.group(1))
            if 0.5 <= _v <= 1.0:
                _pf_exp = _v
        except ValueError:
            pass
    if _pf_exp is not None:
        _lo, _hi = _pf_exp - 0.12, _pf_exp + 0.12
    else:
        # 单相判定：`1P` / `1 P` / `single phase` / `单相`
        _single = bool(re.search(r'\b1\s*p\b|single\s*phase|单相', _freq_str, re.I))
        _lo, _hi = (0.9, 1.05) if _single else (0.6, 0.95)
    for role in ('prp', 'eps'):
        kva_k, kw_k = 'power_kva_' + role, 'power_kw_' + role
        if kva_k in key_fields and kw_k in key_fields:
            try:
                kv = float(key_fields[kva_k]['value'])
                kwv2 = float(key_fields[kw_k]['value'])
            except (TypeError, ValueError):
                continue
            if kv > 0 and not (_lo <= kwv2 / kv <= _hi):
                key_fields.pop(kva_k, None)
                key_fields.pop(kw_k, None)

    # 兼容旧字段名：power_kva / power_kw 取 PRP（没有 PRP 就取 EPS）
    for base_name in ('power_kva', 'power_kw'):
        for role in ('prp', 'eps'):
            src_k = base_name + '_' + role
            if src_k in key_fields and base_name not in key_fields:
                key_fields[base_name] = key_fields[src_k]
                break

    # 型号兜底：键值对里没有就取表格里第一个像型号的
    JUNK_MODEL_RE = re.compile(r'\.{4,}|^[•·\-]|\s{2,}|^(页|值|项|备注)$')
    models = [m for m in models
              if not JUNK_MODEL_RE.search(m) and len(m) <= 40
              and _valid_model(m)]        # 必须含数字，挡掉 Self-excited/PMG/备注
    if 'model' not in key_fields:
        cand = None
        # ⚠️ 绝不能拿 `Engine model` 当机组型号（那是 KTA38-G3 这类发动机型号，
        #    机组型号是 CU1000D6A）。原先这里优先取 Engine model，把整批 9A 图纸的
        #    型号写成了发动机型号。改为：先从文件名/表格里找，找不到才留空。
        if models:
            cand = models[0]
        else:
            # 从文件名里捞（CU713E5 / LSA 40 VS1 这种）
            m_fn = re.search(r'\b([A-Z]{2,}[\d.]*[A-Z]?\d+[A-Z]?)\b', base)
            if m_fn:
                cand = m_fn.group(1)
        if cand:
            if _valid_model(cand):
                key_fields['model'] = {'label': '推断（型号）', 'value': cand}

    # ---- 文件类型识别（三大类：图纸 / 机组参数单 / 动力参数单）----
    body_low = body.lower()
    DRAW_HINT = ['图纸', '总成', '钣金', '焊接', 'outline', 'dimension',
                 'drawing', 'lifting lug', 'gland plate', 'flange face',
                 'to shaft end', 'clearance', 'thk', 'rev', 'scale',
                 'drawn', 'checked', 'sheet']
    ENGINE_HINT = ['engine model', 'engine data', '发动机型号', '性能参数',
                   'aspiration', 'bore', 'stroke', 'displacement', 'cpl',
                   'performance curve', 'derate', '缸径', '行程', '排量']

    draw_hits = sum(1 for h in DRAW_HINT if h in body_low)
    eng_hits = sum(1 for h in ENGINE_HINT if h in body_low)

    has_key = bool(key_fields)
    n_power_rows = sum(len(t.get('records') or []) for t in power_tables)

    # 优先级：文件名线索 > kVA 判据 > 内容特征
    # 关键判据：机组参数单必有 kVA（视在功率）；发动机数据单只有 kW/BHP
    FN_DRAW = ['总成', '图纸', '钣金', 'outline', '托盘', '叠装', '铁架',
               '排气', '防漏液', 'drawing', 'dimension']
    FN_ENGINE = ['datasheet', 'data_sheet', '性能参数', '数据单', 'omm',
                 'inste', '技术文档', '说明书', 'spec_']
    FN_GENSET = ['paramsheet', 'dg spec', 'dg_spec', 'dg-spec']

    fn = base.lower()
    fn_draw = any(h.lower() in fn for h in FN_DRAW)
    fn_engine = any(h.lower() in fn for h in FN_ENGINE)
    fn_genset = any(h.lower() in fn for h in FN_GENSET)

    has_kva = ('power_kva' in key_fields) or bool(re.search(r'\bkva\b', body_low))
    has_bhp = bool(re.search(r'\bbhp\b', body_low))

    if fn_draw:
        doc_type = 'drawing'
    elif fn_genset:
        doc_type = 'genset_spec'
    elif fn_engine:
        doc_type = 'engine_spec'
    elif has_kva:
        doc_type = 'genset_spec'          # 有 kVA → 机组
    elif has_bhp:
        doc_type = 'engine_spec'          # 只有 BHP → 发动机
    elif draw_hits >= 5:
        doc_type = 'drawing'
    elif eng_hits >= 2:
        doc_type = 'engine_spec'
    elif has_key:
        doc_type = 'genset_spec'
    else:
        doc_type = 'unknown'

    # ---- 质量判定 ----
    n_data_rows = sum(len(t.get('records') or []) for t in tables)
    quality = 'ok'
    flags = []
    if doc_type == 'drawing':
        quality = 'drawing'
        flags.append('图纸：尺寸离散、无字段-值对应，仅 BOM 可参考')
    elif not fields and not tables:
        quality = 'noise'
        flags.append('无任何结构化数据')
    elif n_ocr_lowconf and n_ocr_lowconf >= max(1, n_pages // 2):
        quality = 'ocr_lowconf'
        flags.append('%d/%d 页为扫描件低置信' % (n_ocr_lowconf, n_pages))
    if not has_key and not power_tables:
        flags.append('未找到关键字段/功率表')
    if len(fields) < 2 and not power_tables:
        flags.append('字段过少')

    return {
        'file': base,
        'sha256': sha,
        'pages': n_pages,
        'quality': quality,
        'doc_type': doc_type,
        'flags': flags,
        'key_fields': key_fields,
        'n_fields': len(fields),
        'n_tables': len(tables),
        'n_data_rows': n_data_rows,
        'n_power_tables': len(power_tables),
        'models': models[:50],
        'n_models': len(models),
        'ocr_lowconf_pages': ocr_pages,
        'noise_stat': dict(noise_stat),
        'headings': headings[:30],
        'fields': dict(fields),
        'power_tables': power_tables,
        'all_tables': tables,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src', help='pdf2md 输出的 md 目录')
    ap.add_argument('-o', '--outdir', help='清洗结果输出目录（默认 <src>/cleaned_out）')
    ap.add_argument('--keep-tables', action='store_true',
                    help='JSON 里保留全部表格（体积大）')
    a = ap.parse_args()

    src = os.path.expanduser(a.src)
    if not os.path.isdir(src):
        sys.exit('不是目录：%s' % src)
    outdir = a.outdir or os.path.join(src, 'cleaned_out')
    cdir = os.path.join(outdir, 'cleaned')
    os.makedirs(cdir, exist_ok=True)

    files = sorted(os.path.join(src, n) for n in os.listdir(src)
                   if n.lower().endswith('.md') and not n.startswith('_'))
    if not files:
        sys.exit('目录里没有 .md 文件')

    print('=' * 60)
    print('  清洗 %d 份 Markdown' % len(files))
    print('=' * 60)

    results = []
    seen_sha = {}
    dupes = []

    for idx, f in enumerate(files, 1):
        try:
            r = parse_file(f)
        except Exception as e:
            print('[%d/%d] ❌ %s  %r' % (idx, len(files), os.path.basename(f), e))
            continue

        # 去重（同 SHA 视为同一份）
        sha = r['sha256']
        if sha:
            if sha in seen_sha:
                dupes.append((r['file'], seen_sha[sha]))
                r['flags'].append('与 %s 内容相同' % seen_sha[sha])
            else:
                seen_sha[sha] = r['file']

        results.append(r)
        out = os.path.join(cdir, re.sub(r'[\\/:*?"<>|]', '_', r['file']) + '.json')
        keep = dict(r)
        if not a.keep_tables:
            keep.pop('all_tables', None)
        with open(out, 'w', encoding='utf-8') as fh:
            json.dump(keep, fh, ensure_ascii=False, indent=1)

        if idx % 50 == 0 or idx == len(files):
            print('  已处理 %d/%d' % (idx, len(files)))

    # ---- 汇总 CSV ----
    csv_path = os.path.join(outdir, '_summary.csv')
    with open(csv_path, 'w', encoding='utf-8-sig', newline='') as fh:
        w = csv.writer(fh)
        w.writerow(['文件名', '类型', '质量', '页数', '字段数', '表格数', '数据行',
                    '功率表', 'OCR低置信页',
                    '型号', '功率kVA', '功率kW', '电压',
                    '主用kVA(PRP)', '主用kW(PRP)', '备用kVA(EPS)', '备用kW(EPS)',
                    '频率',
                    '发动机', '重量', '尺寸', '燃油', '标记'])
        for r in results:
            kf = r['key_fields']

            def g(k):
                v = kf.get(k)
                return v['value'] if v else ''

            w.writerow([r['file'], r.get('doc_type', ''), r['quality'],
                        r['pages'], r['n_fields'],
                        r['n_tables'], r['n_data_rows'], r['n_power_tables'],
                        len(r['ocr_lowconf_pages']),
                        g('model'), g('power_kva'), g('power_kw'), g('voltage'),
                        g('power_kva_prp'), g('power_kw_prp'),
                        g('power_kva_eps'), g('power_kw_eps'),
                        g('frequency'), g('engine'), g('weight'), g('dimension'),
                        g('fuel'), ' / '.join(r['flags'])])

    # ---- 报告 ----
    qc = Counter(r['quality'] for r in results)
    noise_num = Counter()
    for r in results:
        for k, v in r['noise_stat'].items():
            noise_num[k] += v

    rpt = os.path.join(outdir, '_report.txt')
    with open(rpt, 'w', encoding='utf-8') as fh:
        def P(s=''):
            fh.write(s + '\n')

        P('=' * 60)
        P('  清洗报告')
        P('=' * 60)
        P('输入：%s' % src)
        P('份数：%d' % len(results))
        P()
        P('--- 质量分布 ---')
        for k, v in qc.most_common():
            P('  %-14s %d 份 (%.1f%%)' % (k, v, v * 100.0 / max(1, len(results))))
        P()
        P('--- 剔除的噪声行（按类型）---')
        for k, v in noise_num.most_common():
            P('  %-8s %d 行' % (k, v))
        P()
        if dupes:
            P('--- 内容重复的文件（%d 组）---' % len(dupes))
            for a_, b_ in dupes[:40]:
                P('  %s  ==  %s' % (a_, b_))
            P()
        need = [r for r in results if r['quality'] != 'ok' or r['flags']]
        if need:
            P('--- 待处理/待复核（%d 份）---' % len(need))
            for r in need:
                P('  [%s] %s' % (r['quality'], r['file']))
                for fl in r['flags']:
                    P('        - %s' % fl)
        else:
            P('--- 无待复核项 ---')

    print()
    print('质量分布：' + '  '.join('%s=%d' % (k, v) for k, v in qc.most_common()))
    print('输出目录：%s' % outdir)
    print('  汇总表：%s' % csv_path)
    print('  报告  ：%s' % rpt)
    print('  明细  ：%s/ (%d 个 json)' % (cdir, len(results)))


if __name__ == '__main__':
    main()
