#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
新库(md清洗结果) -> 旧库(paramsheet.db) 合并器
用户 2026-12-07 定：**以新库为标准**，旧库对比清洗。

规则：
  - 新库 `重量` / `尺寸` 形如 "开架值 / 静音值"，拆成 o_wt/s_wt、o_lwh/s_lwh
  - 旧库记录用 src（可为多个 ; 分隔）匹配新库文件
  - 默认 dry-run（只出报告），--apply 才写库
  - 写库前自动备份 + 重建 FTS
用法：
  python3 merge_newdb.py --csv <_summary.csv>            # 预演
  python3 merge_newdb.py --csv <_summary.csv> --apply    # 真写
"""
import argparse, csv, json, re, sqlite3, sys, collections, os, datetime

# 本脚本在 tools/ 下，数据库在项目根目录（上一级）
_HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(os.path.dirname(_HERE), 'paramsheet.db')


def cb(s):
    """文件名归一键"""
    s = re.sub(r'\.pptx$', '', (s or '').strip(), flags=re.I)
    s = re.sub(r'__[0-9a-f]{6}$', '', s, flags=re.I)
    return re.sub(r'\s+', ' ', s).strip().lower()


def split_pair(v):
    """"开架 / 静音" -> ('开架','静音')；单值 -> ('值','')"""
    v = (v or '').strip()
    if not v:
        return '', ''
    parts = [p.strip() for p in v.split('/')]
    if len(parts) == 1:
        return parts[0], ''
    return parts[0], parts[1]


def norm_num(v):
    """数值归一键：只留数字和 *，用于判等"""
    return re.sub(r'[^0-9*.]', '', (v or '')).upper()


def nn2(v):
    """尺寸/重量判等键：× x -> *，去 mm/cm，去空格"""
    s = (v or '').lower().replace('×', '*').replace('x', '*')
    s = re.sub(r'(mm|cm)\s*$', '', s.strip())
    return re.sub(r'[^0-9*.]', '', s)


def dnorm(v):
    """入库前归一尺寸格式：× -> *、去 mm/cm 后缀、去多余空格。
    下游 build_pptx / flat_layer 按 `数字*数字*数字` 用，混着 `mm` 会坑到它们。"""
    s = (v or '').replace('×', '*').replace('X', '*').replace('x', '*')
    s = re.sub(r'\s+', '', s)
    s = re.sub(r'(mm|cm|m)$', '', s, flags=re.I)
    return s


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--csv', required=True, help='clean2db 输出的 _summary.csv')
    ap.add_argument('--apply', action='store_true', help='真写库（默认只预演）')
    ap.add_argument('--db', default=DB)
    args = ap.parse_args()

    # ---------- 读新库 ----------
    new = collections.defaultdict(list)
    for r in csv.DictReader(open(args.csv, encoding='utf-8-sig')):
        new[cb(r['文件名'])].append(r)
    print('新库文件：%d 个唯一名 / %d 行' %
          (len(new), sum(len(v) for v in new.values())))

    # ---------- 读旧库 ----------
    con = sqlite3.connect(args.db)
    con.row_factory = sqlite3.Row
    old = con.execute('select * from models').fetchall()
    print('旧库记录：%d 条' % len(old))

    plan = []          # (row, 新值dict, 来源文件名列表)
    stat = collections.Counter()
    unmatched = []

    for row in old:
        files = [cb(x) for x in re.split(r'\s*;\s*', row['src'] or '') if x.strip()]
        # 收集该记录引用的所有新库行
        cands = []
        for f in files:
            cands.extend(new.get(f, []))
        if not cands:
            stat['无匹配'] += 1
            unmatched.append((row['name'], row['src']))
            continue

        # 多份候选：**不能只挑字段最全的** —— 同名 PDF 有多个变体
        # （如 P10D5-403A-11G1 有 (D type)、__1d6d41、__378a6c、__66c2a8 四份，
        #  其中一份第一栏是 TBA、尺寸又是另一台机的）。
        # 也不能把「只有静音值」和「开架/静音两个值」当成同一个值比 —
        # 必须**按栏位（第1栏=开架 / 第2栏=静音）分别投票**。

        def vote_slot(field, idx):
            """在第 idx 个栏位上投票。返回 (值, 是否无分歧)"""
            vals = []
            for r in cands:
                a, b = split_pair(r.get(field))
                v = (a if idx == 0 else b).strip()
                if v and v.upper() != 'TBA':
                    vals.append(v)
            if not vals:
                return '', True
            cnt = collections.Counter(nn2(v) for v in vals)
            ranked = cnt.most_common()
            top, n_top = ranked[0]
            # 只出现一次、或与第二名票数相同 → 有分歧，不敢相信
            tied = len(ranked) > 1 and ranked[1][1] == n_top
            picked = next(v for v in vals if nn2(v) == top)
            return picked, (not tied and n_top > len(vals) / 2)

        o_wt, w_ok1 = vote_slot('重量', 0)
        s_wt, w_ok2 = vote_slot('重量', 1)
        o_lwh, d_ok1 = vote_slot('尺寸', 0)
        s_lwh, d_ok2 = vote_slot('尺寸', 1)
        o_lwh, s_lwh = dnorm(o_lwh), dnorm(s_lwh)
        v_val, _ = vote_slot('电压', 0)
        b_val, _ = vote_slot('发动机', 0)
        f_val, _ = vote_slot('燃油', 0)
        newvals = {
            'o_wt': o_wt, 's_wt': s_wt,
            'o_lwh': o_lwh, 's_lwh': s_lwh,
            'std_v': v_val,
            'e_brand': b_val,
            'e_fuel': f_val,
        }
        srcnames = [r['文件名'] for r in cands]
        plan.append((row, newvals, srcnames,
                     d_ok1 and w_ok1, d_ok2 and w_ok2))

        # 统计变化
        com = (json.loads(row['data']).get('common') or {})
        for k in ['o_wt', 's_wt', 'o_lwh', 's_lwh']:
            ov, nv = (com.get(k) or ''), newvals[k]
            if not ov and nv:
                stat[k + ':新增'] += 1
            elif ov and not nv:
                stat[k + ':新库无(保留旧)'] += 1
            elif ov and nv and norm_num(ov) != norm_num(nv):
                stat[k + ':值不同'] += 1
            elif ov and nv:
                stat[k + ':一致'] += 1

    # ---------- 报告 ----------
    print('\n===== 匹配情况 =====')
    print('  可合并记录：%d' % len(plan))
    print('  无匹配记录：%d' % stat['无匹配'])
    print('\n===== 字段变化（以新库为标准）=====')
    for k in ['o_wt', 's_wt', 'o_lwh', 's_lwh']:
        line = '  %-6s ' % k
        for s in ['新增', '值不同', '一致', '新库无(保留旧)']:
            line += '%-8s %4d  ' % (s, stat[k + ':' + s])
        print(line)

    # 新库真新增（旧库没有的型号）
    used = set()
    for row in old:
        for f in [cb(x) for x in re.split(r'\s*;\s*', row['src'] or '') if x.strip()]:
            used.add(f)
    fresh = [k for k in new if k not in used]
    print('\n新库独有的文件名（旧库没有对应记录）：%d' % len(fresh))

    out = os.path.join(os.path.dirname(args.csv), '_merge_report.txt')
    with open(out, 'w', encoding='utf-8') as f:
        f.write('合并预演报告 %s\n\n' % datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
        f.write('旧库 %d 条 / 可合并 %d / 无匹配 %d\n\n' % (len(old), len(plan), stat['无匹配']))
        f.write('字段变化（以新库为标准）\n')
        for k in ['o_wt', 's_wt', 'o_lwh', 's_lwh']:
            f.write('  %s: ' % k + ' / '.join('%s %d' % (s, stat[k + ':' + s])
                                              for s in ['新增', '值不同', '一致', '新库无(保留旧)']) + '\n')
        f.write('\n无匹配记录（%d 条）:\n' % len(unmatched))
        for n, s in unmatched:
            f.write('  %s | %s\n' % (n, s))
        f.write('\n新库独有文件（%d 个，未入库）:\n' % len(fresh))
        for k in sorted(fresh):
            f.write('  %s\n' % k)
    print('报告已写：%s' % out)

    if not args.apply:
        print('\n[预演模式] 未改动数据库。确认无误后加 --apply 正式写入。')
        return

    # ---------- 写库 ----------
    ts = datetime.datetime.now().strftime('%Y%m%d_%H%M')
    bak = '%s.bak_%s_before_merge' % (args.db, ts)
    with sqlite3.connect(args.db) as b:
        pass
    import shutil
    shutil.copy2(args.db, bak)
    print('\n已备份：%s' % bak)

    n = 0
    kept = collections.Counter()
    for row, nv, srcs, ok_open, ok_silent in plan:
        d = json.loads(row['data'])
        com = d.setdefault('common', {})
        # ⚠️ 冲突保护：多份同名 PDF 互相矛盾时（ok=False）不敢采信新值，
        #    宁可保留旧值 —— 错数据比缺数据更糟。
        for k, ok in [('o_wt', ok_open), ('o_lwh', ok_open),
                      ('s_wt', ok_silent), ('s_lwh', ok_silent)]:
            if not nv.get(k):
                continue          # 新库没有 → 保留旧值（不删数据）
            if not ok:
                if (com.get(k) or '').strip():
                    kept[k] += 1  # 旧值保留，记一笔
                    continue
                # 旧值也没有 → 新值虽矛盾但仍比空着强，先用着
            com[k] = nv[k]
        for k in ['std_v', 'e_brand', 'e_fuel']:
            if nv.get(k):
                com[k] = nv[k]
        con.execute('update models set data=?, updated_at=? where name=?',
                    (json.dumps(d, ensure_ascii=False),
                     datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                     row['name']))
        n += 1
    con.commit()
    print('已更新 %d 条' % n)
    if kept:
        print('冲突保留旧值：' + ' / '.join('%s %d' % (k, v) for k, v in kept.items()))
    # 重建 FTS 索引（name 未变，但保险起见保持一致）
    try:
        con.execute("insert into models_fts(models_fts) values('rebuild')")
        con.commit()
        print('FTS 索引已重建')
    except Exception as e:
        print('FTS 重建跳过：%s' % e)
    con.close()


if __name__ == '__main__':
    main()
