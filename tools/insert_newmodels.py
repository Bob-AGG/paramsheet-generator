#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
把新库（clean2db 清洗结果）里**旧库没有的型号**筛选入库。

用户 2026-12-07 定：A 方案 —— 集装箱尺寸按原样保留；筛选出的新机型入库。

筛选铁律（宁缺勿错）：
  - 型号必须含数字（挡 Self-excited / PMG / 备注 这类标签）
  - 必须有功率（PRP 或 EPS 至少一个）
  - 必须有电压 + 频率
  - 型号已在旧库（按 model 名比对）→ 跳过
  - 同一型号多个文件 → 各字段分别多数表决

用法：
  python3 insert_newmodels.py --csv <_summary.csv>            # 预演
  python3 insert_newmodels.py --csv <_summary.csv> --apply    # 真写
"""
import argparse, csv, json, os, re, sqlite3, collections, datetime, shutil

_HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(os.path.dirname(_HERE), 'paramsheet.db')

# 旧库已有的 family_code -> family_name（用于新记录归类）
FAMILY_NAMES = {
    'AF': 'AGG版锡柴', 'AFT': 'AGG版FPT', 'AS': 'AGG版上柴', 'B': '博杜安',
    'CU': '康明斯', 'DC': '待分类', 'DE': '道依茨', 'F': '锡柴', 'FP': 'FPT',
    'H': '现代', 'IS': '五十铃', 'K': '久保田', 'KL': '科勒', 'M': 'MTU',
    'MS': '上海菱重', 'MT': '三菱', 'MW': 'MWM', 'NK': '科孚', 'P': '帕金斯',
    'S': '斯堪尼亚', 'SC': '上柴', 'V': '沃尔沃', 'W': '待分类', 'WP': '潍柴',
    'YC': '玉柴', 'YD': '扬动', 'YM': '洋马',
}

# ⚠️ 按**品牌名**归类比按型号前缀可靠：
#    型号 `C1000D5A` 前缀是 C，但它是康明斯（CU）；`M1100E5` 是 MTU；
#    按前缀会全掉进「待分类」。品牌名来自表格 `Engine brand` 字段。
BRAND_TO_CODE = {
    'CUMMINS': 'CU', '康明斯': 'CU',
    'PERKINS': 'P', '帕金斯': 'P',
    'AGG': 'AS', 'AGG版上柴': 'AS', '上柴': 'SC',
    'SCANIA': 'S', '斯堪尼亚': 'S',
    'MTU': 'M', 'DEUTZ': 'DE', '道依茨': 'DE',
    'VOLVO': 'V', '沃尔沃': 'V', '玉柴': 'YC', '潍柴': 'WP',
    '博杜安': 'B', '现代': 'H', '五十铃': 'IS', '洋马': 'YM',
    '久保田': 'K', '三菱': 'MT', 'FPT': 'FP', '锡柴': 'F',
    '科勒': 'KL', 'MWM': 'MW', '扬动': 'YD', '上海菱重': 'MS',
}


def family_of(model, brand):
    """先按品牌名归类，认不出再退回型号前缀。"""
    b = (brand or '').strip().upper()
    # ⚠️ brand 为空时必须整段跳过：`'' in 'CUMMINS'` 恒为 True，
    #    会把没写品牌的记录（如 AS2250E5）全归到字典第一个品牌（CUMMINS）。已踩过。
    if b:
        for k, code in BRAND_TO_CODE.items():
            if k in b or b in k:
                return code
    m = re.match(r'^([A-Za-z]+)', model or '')
    fcode = m.group(1).upper() if m else ''
    for cand in (fcode, fcode[:3], fcode[:2]):
        if cand in FAMILY_NAMES and cand != 'W':
            return cand
    return 'W'

def cb(s):
    s = re.sub(r'\.pptx$', '', (s or '').strip(), flags=re.I)
    s = re.sub(r'__[0-9a-f]{6}$', '', s, flags=re.I)
    return re.sub(r'\s+', ' ', s).strip().lower()


def pick(rs, f):
    vals = [(r.get(f) or '').strip() for r in rs]
    vals = [v for v in vals if v]
    return collections.Counter(vals).most_common(1)[0][0] if vals else ''


def parse_hz(v):
    """'50Hz / 3P / PF0.8' -> (50, '3P', '0.8')"""
    m = re.search(r'(\d{2})\s*hz', v or '', re.I)
    hz = m.group(1) if m else ''
    ph = re.search(r'(\d)\s*p\b', v or '', re.I)
    pf = re.search(r'pf\s*([\d.]+)', v or '', re.I)
    return hz, (ph.group(1) + 'P' if ph else ''), (pf.group(1) if pf else '')


def model_from_filename(k):
    """从文件名里提取**机组型号**（比表格抽取可靠）。
    例：
      `dg spec s330e5-dc09 071a 02-03`        -> S330E5   （DC09 是发动机）
      `dg spec cu1000d6a-...`                 -> CU1000D6A
      `9a230710us-cu1000d6a-机组总图-a101...`  -> CU1000D6A
      `de110d5-bf4m1013ec g1 (mechanical)`    -> DE110D5
    """
    s = (k or '').strip().lower()

    def _pick(seg):
        """从 `vps-s1400e5-dc16` 这类串里取**第一个含数字的段**。
        型号一定含数字；`vps` 这种前缀段不含数字，不是型号。"""
        for part in re.split(r'[-_]', seg):
            part = part.strip('. ')
            if part and re.search(r'\d', part):
                return part
        return seg

    # 9a 图号前缀：9a230710us-cu1000d6a-...
    m = re.match(r'^9a\d{6}[a-z]{2}-([a-z0-9][a-z0-9./-]*?)-(?:机组|集装箱|总成|总图|to)', s)
    if m:
        return _pick(m.group(1).strip('-'))
    # dg spec <model>-<engine>：整段抓住，再由 _pick 取「第一个含数字的段」。
    # 非贪婪到第一个 '-' 会只拿到 `vps`（不含数字，不是型号），必须整段。
    m = re.match(r'^dg\s*spec\s+([a-z0-9][a-z0-9./\s-]*)', s)
    if m:
        return _pick(m.group(1).strip('-'))
    # <model>-<engine 型号> (其它形态，形如 de110d5-bf4m1013ec)
    m = re.match(r'^([a-z]{1,4}\d[a-z0-9./]*?)-[a-z0-9]', s)
    if m:
        return _pick(m.group(1).strip('-'))
    return ''


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--csv', required=True)
    ap.add_argument('--apply', action='store_true')
    ap.add_argument('--db', default=DB)
    a = ap.parse_args()

    rows = list(csv.DictReader(open(a.csv, encoding='utf-8-sig')))
    con = sqlite3.connect(a.db)
    con.row_factory = sqlite3.Row
    used, oldm = set(), {}
    for r in con.execute('select name,model,src,data from models'):
        if r['model']:
            mu = r['model'].strip().upper()
            oldm.setdefault(mu, [])
            # 记下该型号在旧库已有的「功率指纹」，用于区分同型号不同功率的变体
            try:
                dd = json.loads(r['data'] or '{}')
                for fr in (dd.get('freqs') or {}).values():
                    pk = (fr.get('prp_kva') or fr.get('eps_kva') or '').strip()
                    ek = (fr.get('eps_kva') or '').strip()
                    oldm[mu].append((pk, ek))
            except Exception:
                oldm[mu].append(('', ''))
        for f in re.split(r'\s*;\s*', r['src'] or ''):
            if f.strip():
                used.add(cb(f))

    byfile = collections.defaultdict(list)
    for r in rows:
        byfile[cb(r['文件名'])].append(r)

    stat = collections.Counter()
    cand = []
    for k, rs in byfile.items():
        if k in used:
            stat['旧库已引用(已合并)'] += 1
            continue
        model = pick(rs, '型号')
        fn_model = model_from_filename(k)
        # ⚠️ 表格里抽到的可能是**发动机型号**（DC09 / KTA38-G3 / QSK19-G18），
        #    文件名里的才是机组型号（S330E5 / CU1000D6A）。
        #    判定：文件名能提出机组型号，且表格型号看起来像发动机（无 E5/D5/E6/D6 代号）
        #    → 用文件名的。
        if fn_model and model:
            looks_engine = not re.search(r'[DE]\d|/\dP|G\d', model, re.I)
            same = fn_model.replace('-', '').upper() == model.replace('-', '').upper()
            if looks_engine and not same:
                stat['型号改用文件名'] += 1
                model = fn_model.upper()
            elif not same and fn_model:
                # 两者都像机组型号但不一致 → 表格优先（更完整），记一笔
                stat['型号表格与文件名不一致'] += 1
        elif not model and fn_model:
            stat['型号取自文件名'] += 1
            model = fn_model.upper()
        if not model:
            stat['无型号'] += 1
            continue
        prp_kva, prp_kw = pick(rs, '主用kVA(PRP)'), pick(rs, '主用kW(PRP)')
        eps_kva, eps_kw = pick(rs, '备用kVA(EPS)'), pick(rs, '备用kW(EPS)')
        volt, hzr = pick(rs, '电压'), pick(rs, '频率')
        # ⚠️ 严格模式：型号已在旧库 → 一律跳过，不做「功率变体」尝试。
        #    实测发现「同型号不同功率」几乎都是**抽取错列**的假象：
        #      CU1675D5A 新 PRP 1400 / 旧 1650（1650 才对得上型号 1675）
        #      B3500E6   新 PRP 2200 / 旧 3200（3200 才对得上型号 3500）
        #    规律是 EPS 吻合、PRP 系统性偏低 → PRP 列抓到了别的栏位（发动机功率/不同转速）。
        #    错数据比缺数据更糟 → 一律不入库，留待将来按列头精修 PRP 抽取。
        if model.upper() in oldm:
            stat['型号旧库已有(跳过)'] += 1
            continue
        if not (prp_kva or eps_kva or prp_kw or eps_kw):
            stat['无功率'] += 1
            continue
        if not volt:
            stat['无电压'] += 1
            continue
        hz, phase, pf = parse_hz(hzr)
        if not hz:
            stat['无频率'] += 1
            continue
        cand.append(dict(
            file=k, model=model, prp_kva=prp_kva, prp_kw=prp_kw,
            eps_kva=eps_kva, eps_kw=eps_kw, volt=volt,
            hz=hz, hzraw=hzr, phase=phase, pf=pf,
            eng=pick(rs, '发动机'), lwh=pick(rs, '尺寸'),
            wt=pick(rs, '重量'), fuel=pick(rs, '燃油'),
            typ=rs[0].get('类型', ''), src=rs[0].get('文件名', ''),
        ))
        stat['✅ 可入库'] += 1

    print('筛选结果（新库 %d 个文件）：' % len(byfile))
    for k2, v in stat.most_common():
        print('  %-20s %d' % (k2, v))
    print('\n可入库 %d 个型号' % len(cand))
    for t, n in collections.Counter(x['typ'] for x in cand).most_common():
        print('    %-14s %d' % (t, n))

    # 同型号重复（不同文件抽到同一型号）
    dup = collections.Counter(x['model'].upper() for x in cand)
    dups = {k2: v for k2, v in dup.items() if v > 1}
    print('\n⚠️ 同型号多文件（入库时只取第一条，其余记入 report）：%d 个' % len(dups))
    for k2, v in list(dups.items())[:10]:
        print('    %-18s %d 份' % (k2, v))

    print('\n=== 前 12 条将要写入的记录 ===')
    for x in cand[:12]:
        print('  %-16s PRP %-7s/%-7s EPS %-7s/%-7s %-10s %-14s' % (
            x['model'][:16], x['prp_kva'] or '-', x['prp_kw'] or '-',
            x['eps_kva'] or '-', x['eps_kw'] or '-', x['hz'] + 'Hz', x['volt'][:14]))

    out = os.path.join(os.path.dirname(a.csv), '_insert_preview.txt')
    with open(out, 'w', encoding='utf-8') as fh:
        fh.write('新机型入库预演 %s\n\n' % datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
        for k2, v in stat.most_common():
            fh.write('  %-20s %d\n' % (k2, v))
        fh.write('\n可入库 %d\n\n' % len(cand))
        for x in cand:
            fh.write('%s | %s | PRP %s/%s | EPS %s/%s | %s | %s | %s\n' % (
                x['model'], x['hz'] + 'Hz', x['prp_kva'], x['prp_kw'],
                x['eps_kva'], x['eps_kw'], x['volt'], x['eng'], x['file']))
    print('\n预演清单：%s' % out)

    if not a.apply:
        print('\n[预演模式] 未改动数据库。')
        return

    # ---------- 写库 ----------
    ts = datetime.datetime.now().strftime('%Y%m%d_%H%M')
    bak = '%s.bak_%s_before_insert' % (a.db, ts)
    shutil.copy2(a.db, bak)
    print('\n已备份：%s' % bak)

    now = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    # 去重指纹：型号 + PRP + EPS（同型号不同功率是不同产品，不能当重复）
    seen = set()
    for mu2, sigs in oldm.items():
        # ⚠️ 循环变量不能叫 a —— 会覆盖上面的 argparse 结果 args 对象（a.csv/a.db），
        #    导致收尾写报告时 a.csv 报 'str' object has no attribute 'csv'。已踩过。
        for pk_old, ek_old in sigs:
            seen.add((mu2, (pk_old or '').strip(), (ek_old or '').strip()))
    added = 0
    skipped = []
    for x in cand:
        mu = x['model'].upper()
        key = (mu, x['prp_kva'].strip(), x['eps_kva'].strip())
        if key in seen:
            skipped.append((x['model'], x['file'],
                            '同型号同功率重复 PRP%s/EPS%s' % (x['prp_kva'], x['eps_kva'])))
            continue
        seen.add(key)
        hz = x['hz'] + 'Hz'
        fr = {}
        if x['prp_kva'] or x['eps_kva'] or x['prp_kw'] or x['eps_kw']:
            fr['prp_kva'] = x['prp_kva']
            fr['eps_kva'] = x['eps_kva']
            fr['prp_kw'] = x['prp_kw']
            fr['eps_kw'] = x['eps_kw']
            fr['freq'] = x['hzraw']
            fr['rpm'] = '1500' if hz == '50Hz' else '1800'
        data = {
            'model': x['model'],
            'curFreq': hz,
            'freqs': {hz: {k2: v for k2, v in fr.items() if v}},
            'common': {k2: v for k2, v in {
                'std_v': x['volt'], 'e_brand': x['eng'],
                'o_lwh': x['lwh'], 'o_wt': x['wt'],
            }.items() if v},
        }
        # 开架/静音尺寸是「A / B」形态 → 拆开存
        for fld, key in ((x['lwh'], 'lwh'), (x['wt'], 'wt')):
            if '/' in fld:
                parts = [p.strip() for p in fld.split('/')]
                if len(parts) == 2:
                    data['common']['o_' + key] = parts[0]
                    data['common']['s_' + key] = parts[1]

        # 重量统一成整数（旧库没有 `895.60` 这种小数；PDF 里是 kg 小数）
        for wk in ('o_wt', 's_wt'):
            wv = (data['common'].get(wk) or '').strip()
            mv = re.match(r'^(\d+(?:\.\d+)?)$', wv)
            if mv:
                data['common'][wk] = str(int(round(float(mv.group(1)))))

        fcode = family_of(x['model'], x['eng'])
        name = '%s (%s) [%s]' % (x['model'], x['volt'], x['eng']) if x['eng'] \
            else '%s (%s)' % (x['model'], x['volt'])
        con.execute(
            'insert into models(name,model,family,freq_list,src,data,created_at,updated_at,'
            'shell_code,shell_name,family_code,family_name,zone,version) '
            'values(?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
            (name, x['model'], fcode, json.dumps([hz]), x['src'],
             json.dumps(data, ensure_ascii=False), now, now,
             'A', 'A', fcode, FAMILY_NAMES.get(fcode, '待分类'), 'std', 'V20261021-01'))
        added += 1

    con.commit()
    print('已新增 %d 条' % added)
    if skipped:
        print('跳过重复 %d 条' % len(skipped))
        with open(os.path.join(os.path.dirname(a.csv), '_insert_skipped.txt'), 'w',
                  encoding='utf-8') as fh:
            for s in skipped:
                fh.write('%s | %s | %s\n' % s)

    # 补 FTS 索引
    # ⚠️ models_fts 是**普通 fts5 表**（不是 external-content），
    #    `insert into models_fts(models_fts) values('rebuild')` 对它**无效** —— 没有内容源可读，
    #    跑完 fts 条数还是老的（曾出现 models 2045 / fts 1945，新记录搜不到）。
    #    正确做法：把 models 里 fts 缺的行手动补进去。
    try:
        have = set(r[0] for r in con.execute('select name from models_fts'))
        rows = list(con.execute(
            "select name,model,shell_name,family_name,"
            "json_extract(data,'$.common.e_model'),"
            "json_extract(data,'$.common.e_brand'),"
            "json_extract(data,'$.common.std_v'),zone from models"))
        miss = [r for r in rows if r[0] not in have]
        if miss:
            con.executemany(
                'insert into models_fts(name,model,shell_name,family_name,'
                'e_model,e_brand,std_v,zone) values(?,?,?,?,?,?,?,?)',
                [(r[0], r[1] or '', r[2] or '', r[3] or '', r[4] or '',
                  r[5] or '', r[6] or '', r[7] or '') for r in miss])
            con.commit()
        print('FTS 补齐 %d 条，fts 现有 %d 条' % (
            len(miss), con.execute('select count(*) from models_fts').fetchone()[0]))
    except Exception as e:
        print('FTS 补索引失败：%s' % e)
    total = con.execute('select count(*) from models').fetchone()[0]
    print('库内总记录：%d' % total)
    con.close()


if __name__ == '__main__':
    main()
