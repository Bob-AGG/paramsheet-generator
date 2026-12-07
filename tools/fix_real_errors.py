#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fix_real_errors.py — 修复 GPT-6.2 复核清单里「真正落到库」的错误

原则（用户 2026-12-07 16:36 定）：
  模板层错误（1867 条 EPS→ESP）**不动**，只改库内真实错误。
  能由源 PDF / 同族记录确证的 → 填对；源表自身矛盾且无旁证的 → 清空留空；绝不脑补。

用法：
    python3 fix_real_errors.py            # 预演（默认，不写库）
    python3 fix_real_errors.py --apply    # 真正写库（自动备份 + 重建 FTS）

每处改动的依据都打印在报告里。
"""
import argparse
import json
import os
import re
import shutil
import sqlite3
import sys
from datetime import datetime

_HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(os.path.dirname(_HERE), 'paramsheet.db')


def load(con, rowid):
    r = con.execute('select name, data from models where rowid=?', (rowid,)).fetchone()
    if not r:
        raise SystemExit('rowid %s 不存在' % rowid)
    return r[0], json.loads(r[1])


# ============ 改动清单 ============
# (rowid, 字段, 新值(None=清空), 分类, 依据)
FIXES = [
    # ---------- A. 可由源 PDF / 同族记录确证 → 填正确值 ----------
    (1581, 'cyl_arr', '6', '缸数栏垃圾值',
     '源 PDF `No. of cyl / arrangement` 栏被写成 `7.527 L`（排量数字），缸数必须为整数；'
     'GPT 判定可直接确认，建议 6 cylinders in-line'),
    (1581, 'e_cyl', '6', '缸数格式',
     '`6 L` 带单位不规范，统一为纯缸数 6'),
    (1581, 'displ', '7.527', '排量错',
     '几何复算 π/4×110²×132×6 = 7.527L；同族 8 条 DP086C* 记录（H240E5/H250E5/H275E5/H313D6/'
     'H313E5/H330E5/H375D6）displ 全为 7.527L；GPT 可直接确认=是。库原值 8.071 实为 DP086LA 的排量'),
    (1085, 'e_model', 'QST30-G3', '发动机型号取到模板残留',
     '源 `DG SPEC CU1125E6-QST30-G3` 内两处 Engine model：L81=`KTA38-G2A`（前段残留）、'
     'L206=`QST30-G3`（正表，与记录名/型号一致）→ 取正表值'),

    # ---------- A2. 缸数栏塞了排量（与 H250D6 同一模式）----------
    (520, 'cyl_arr', '4', '缸数栏垃圾值',
     '库内 `4.412L` 是排量数字不是缸数；同族 YM60D5/YM75D6（同为 4TNV106，bore 106x125）'
     'cyl_arr 均为 `4L`'),
    (520, 'displ', '4.412', '排量取错',
     '几何复算 π/4×106²×125×4 = 4.412L，恰等于原缸数栏里的数字；'
     '同族 YM60D5/YM75D6 三条记录 displ 均为 4.412 → 库原值 3.319 错'),
    (995, 'cyl_arr', '4', '缸数栏垃圾值',
     '库内 `4.75 L` 是排量数字不是缸数（AF4750 名义排量 4.75L）'),
    (995, 'displ', '4.75', '排量取错',
     '几何复算 π/4×110²×125×4 = 4.752L，与缸数栏里的 4.75 一致 → 库原值 3.86 错'),

    # ---------- B. 源表自身矛盾、无旁证 → 清空（错数据比缺数据更糟） ----------
    (1521, 'displ', None, '排量源表错',
     '源 PDF 原文 11.9L，但 bore 94×112 / 4 缸几何复算 3.109L，偏差 74%；'
     '查无 BF4M2011 原厂 datasheet 可佐证（库里只有 BF4M2012）。GPT 标可直接确认=否'),
    (1906, 'displ', None, '排量源表错',
     '源 PDF 原文 26.6L，但 bore 135×155 / 6 缸几何复算 13.312L，偏差 50%；无原厂单可佐证'),
    (1304, 'bore', None, '缸径行程源表错',
     '源 PDF 原文 170×190mm，但 displ=95L / 16 缸反算需 190×210；'
     '同族 QSK95-G4/G5 两条记录均为 190×210 → bore 栏错，displ 95 正确 → 只清 bore'),
    (1853, 'displ', None, '排量源表错（多机并联）',
     '源 PDF 原文 12.7L，但该记录 e_model=`2x DC16 093A 02-52`（双机并联），'
     '单台 DC16 为 16.4L；12.7L 既不匹配单机也不匹配并联总量 → 清空'),
    (1854, 'displ', None, '排量源表错（多机并联）',
     '同上，e_model=`2x DC16 093A 02-53`，12.7L 无法解释'),
    (1892, 'displ', None, '排量源表错',
     '源 PDF 原文 12.7L，但 bore 130×154 / 8 缸复算 16.353L；'
     '同族 SCANIA DC16 全部 16.4L（含同型号 S660E6 440V 那条）→ 源表笔误'),
    (1714, 'displ', None, '排量源表错',
     '源 PDF 原文 89L，但 bore 180×215 / 20 缸复算 109.4L；'
     '查到 TCG3020-V16 原厂 datasheet 为 170×195/16 缸=70.8L，无 V20 数据可佐证 → 清空不猜'),
]


def fts_sync(con):
    """models_fts 是普通 fts5 表（非 external-content），rebuild 无效；只补缺行"""
    tot = con.execute('select count(*) from models').fetchone()[0]
    ft = con.execute('select count(*) from models_fts').fetchone()[0]
    if tot == ft:
        return tot, ft, 0
    have = set(r[0] for r in con.execute('select name from models_fts'))
    rows = [r for r in con.execute(
        'select name,model,shell_name,family_name,'
        "json_extract(data,'$.common.e_model'),json_extract(data,'$.common.e_brand'),"
        "json_extract(data,'$.common.std_v'),zone from models") if r[0] not in have]
    if rows:
        con.executemany('insert into models_fts(name,model,shell_name,family_name,'
                        'e_model,e_brand,std_v,zone) values(?,?,?,?,?,?,?,?)', rows)
    return tot, con.execute('select count(*) from models_fts').fetchone()[0], len(rows)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true', help='真正写库')
    a = ap.parse_args()

    con = sqlite3.connect(DB)
    backup = None
    if a.apply:
        backup = DB + '.bak_%s_before_fixreal' % datetime.now().strftime('%Y%m%d_%H%M')
        con.close()
        shutil.copy2(DB, backup)
        con = sqlite3.connect(DB)

    print('=' * 78)
    print('修复 GPT 复核确认的真错 — %s' % ('写入模式' if a.apply else '预演(未改动)'))
    print('数据库：%s' % DB)
    if backup:
        print('备份：%s' % os.path.basename(backup))
    print('=' * 78)

    touched = {}
    for rowid, field, newval, cat, why in FIXES:
        name, d = load(con, rowid)
        com = d.get('common') or {}
        old = com.get(field)
        if old == newval:
            print('\n[跳过] %s  %s 已是 %r' % (name, field, newval))
            continue
        print('\n[%s] %s' % (cat, name))
        print('    %s: %r → %r' % (field, old, newval))
        print('    依据: %s' % why)
        if newval is None:
            com.pop(field, None)
        else:
            com[field] = newval
        d['common'] = com
        touched.setdefault(rowid, (name, []))[1].append(field)
        if a.apply:
            con.execute('update models set data=?, updated_at=? where rowid=?',
                        (json.dumps(d, ensure_ascii=False),
                         datetime.now().isoformat(timespec='seconds'), rowid))

    # ---------- C. 单相 PF 标签（数据对、标签错，只改标签） ----------
    print('\n' + '=' * 78)
    print('单相机组：PF 标签与 kW/kVA 实际比值不符 → 只改标签，不动数据')
    print('=' * 78)
    nlab = 0
    pf_rows = set()
    for rowid, name, data in con.execute('select rowid,name,data from models').fetchall():
        d = json.loads(data)
        frs = d.get('freqs') or {}
        changed = False
        for fz, v in frs.items():
            fs = str(v.get('freq') or '')
            if not re.search(r'\b1\s*P\b', fs, re.I):
                continue
            try:
                kv = float(str(v.get('prp_kva')))
                kw = float(str(v.get('prp_kw')))
            except (TypeError, ValueError):
                continue
            if kv <= 0:
                continue
            ratio = kw / kv
            m = re.search(r'PF\s*([01](?:\.\d+)?)', fs, re.I)
            cur = float(m.group(1)) if m else None
            want = 1.0 if abs(ratio - 1.0) < 0.05 else (0.8 if abs(ratio - 0.8) < 0.06 else None)
            if want is None or cur is None or abs(cur - want) < 0.01:
                continue
            v['freq'] = re.sub(r'PF\s*[01](?:\.\d+)?', 'PF%s' % want, fs, flags=re.I)
            nlab += 1
            print('  %-42s %s  %s → %s  (kVA/kW=%s/%s 比=%.3f)'
                  % (name[:42], fz, fs, v['freq'], v.get('prp_kva'), v.get('prp_kw'), ratio))
            pf_rows.add(rowid)
            changed = True
        if changed:
            d['freqs'] = frs
            if a.apply:
                con.execute('update models set data=?, updated_at=? where rowid=?',
                            (json.dumps(d, ensure_ascii=False),
                             datetime.now().isoformat(timespec='seconds'), rowid))

    n_field = len(FIXES)
    n_rec = len(touched)
    ap_field = sum(1 for x in FIXES)
    print('\n' + '=' * 78)
    print('合计：数值修复 %d 处（涉及 %d 条记录） + PF 标签 %d 处（涉及 %d 条记录）'
          % (n_field, n_rec, nlab, len(pf_rows)))

    if a.apply:
        con.commit()
        tot, ft, added = fts_sync(con)
        con.commit()
        if added:
            print('FTS 补齐 %d 行' % added)
        print('\n✅ 已写入。models=%d  fts=%d  完整性=%s'
              % (tot, ft, con.execute('pragma integrity_check').fetchone()[0]))
    else:
        print('\n（预演结束，未改动。确认无误后加 --apply）')
    con.close()


if __name__ == '__main__':
    main()
