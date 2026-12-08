#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""标准库 / 非标库 对账审计

用户 2026-12-08 定的规则（原话）：
  「标准参数单，电压都要遵循 50Hz 400V、60Hz 220 或 440V 的标准，
    然后不同的电压就放到非标。不能出现一款机组出现在非标库里但是没有在标准库里。
    非标是由标准的延伸来的。」

本工具只**审计不改数据**，输出 5 类归属，供人工确认后再决定迁移：
  ① STD_OK      标准库 · 三相 · 标准电压        → 留在标准库
  ② STD_1P      标准库 · 单相                    → 留在标准库（用户：单相先不管）
  ③ HV_NONSTD   标准库 · 三相 · 非标准电压       → 应迁非标
  ④ IN_NONSTD   非标库记录                       → 已在非标
  ⑤ ORPHAN      非标库中「标准库找不到同型号」    → 违规，必须处理

判定「同型号」用 model_code 归一化（去空白/括号内容/符号，统一大写）。
判定「有标准基准」= 标准库中存在同 model_code 且三相标准电压的记录进 std_index。

用法：
  python3 tools/std_nonstd_audit.py            # 报告
  python3 tools/std_nonstd_audit.py --csv out.csv
"""
import argparse
import csv
import json
import os
import re
import sqlite3
import sys

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STD_DB = os.path.join(BASE, 'paramsheet.db')
NON_DB = os.path.join(BASE, 'paramsheet_nonstd.db')

# 用户 2026-12-08 定的三相标准电压（线电压首段）
STD_VOLT = {'50Hz': {'400'}, '60Hz': {'220', '440'}}


def norm_code(name):
    """型号代码归一化：取括号前第一段，去非字母数字，大写"""
    m = re.match(r'^([^\s\(（]+)', str(name or ''))
    code = m.group(1) if m else str(name or '')
    return re.sub(r'[^A-Z0-9]', '', code.upper())


def line_volt(sv):
    """取电压串的线电压首段：'400/230V' -> '400'，'10000/5773V' -> '10000'"""
    m = re.match(r'^(\d+)', str(sv or '').strip())
    return m.group(1) if m else ''


def is_hv(vol):
    try:
        return int(vol) >= 1000
    except Exception:
        return False


def is_single(freqs, cur):
    """判单相：库里 '1P' 与 '1 P'(带空格) 两种写法都有，先去空白"""
    fv = (freqs or {}).get(cur)
    if not isinstance(fv, dict) or not fv.get('freq'):
        for v in (freqs or {}).values():
            if isinstance(v, dict) and v.get('freq'):
                fv = v
                break
    s = str((fv or {}).get('freq') or '').replace(' ', '').upper()
    return '1P' in s


def load_records(db, zones):
    """读指定 zone 的记录，返回结构化 dict 列表"""
    out = []
    c = sqlite3.connect(db)
    c.row_factory = sqlite3.Row
    ph = ','.join('?' * len(zones))
    for r in c.execute(
            "select name, model, shell_code, family_code, zone, data from models "
            "where zone in (%s)" % ph, zones):
        try:
            d = json.loads(r['data'])
        except Exception:
            continue
        cm = d.get('common') or {}
        freqs = d.get('freqs') or {}
        cur = d.get('curFreq') or '50Hz'
        fv = freqs.get(cur) or {}
        sv = str(cm.get('std_v') or '').strip()
        vol = line_volt(sv)
        one = is_single(freqs, cur)
        out.append(dict(
            db=os.path.basename(db), zone=r['zone'], name=r['name'],
            code=norm_code(r['name']), model=r['model'] or '',
            e_model=str(cm.get('e_model') or '').strip(),
            e_brand=str(cm.get('e_brand') or '').strip(),
            freq=cur, std_v=sv, vol=vol, is_1p=one,
            kva=fv.get('prp_kva') or '', kw=fv.get('prp_kw') or '',
            is_std_volt=(one or vol in STD_VOLT.get(cur, set())),
            hv=is_hv(vol),
        ))
    c.close()
    return out


def audit():
    std = load_records(STD_DB, ['std', 'pending'])
    non = load_records(NON_DB, ['nonstd'])

    # 标准基准池：标准库里 三相 且 标准电压
    base_pool = {}
    for r in std:
        if r['is_std_volt'] and not r['hv']:
            base_pool.setdefault(r['code'], []).append(r)

    # 标准库里所有型号代码（含非标准电压版），用于区分「同型号有记录」和「完全没记录」
    std_codes = {}
    for r in std:
        std_codes.setdefault(r['code'], []).append(r)

    for r in std:
        if r['is_1p']:
            r['cat'] = 'STD_1P'
            r['note'] = '单相，按用户指示不做电压过滤'
        elif r['is_std_volt']:
            r['cat'] = 'STD_OK'
            r['note'] = ''
        else:
            r['cat'] = 'HV_NONSTD' if r['hv'] else 'LV_NONSTD'
            sib = base_pool.get(r['code'])
            r['note'] = ('同型号有标准基准：%s' % sib[0]['name']) if sib \
                else '同型号无标准电压版（无法派生）'

    for r in non:
        r['cat'] = 'IN_NONSTD'
        sib = base_pool.get(r['code'])
        if sib:
            r['note'] = '基准：%s' % sib[0]['name']
            r['has_base'] = True
        else:
            r['has_base'] = False
            if std_codes.get(r['code']):
                others = std_codes[r['code']]
                r['note'] = '标准库有同型号但均非标准电压：' + '、'.join(
                    '%s(%s)' % (o['name'], o['std_v']) for o in others[:3])
                r['cat'] = 'IN_NONSTD_NOBASE'      # 同型号在标准库，但都不是标准电压
            else:
                r['note'] = '标准库无此型号'
                r['cat'] = 'ORPHAN'
    return std, non, base_pool


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--csv')
    args = ap.parse_args()

    std, non, base_pool = audit()

    print('=' * 78)
    print('标准库/非标库 对账（规则：三相 50Hz=400V；60Hz=220V 或 440V）')
    print('=' * 78)
    print('标准库 (paramsheet.db  zone=std/pending) : %d 条' % len(std))
    print('非标库 (paramsheet_nonstd.db zone=nonstd): %d 条' % len(non))
    print('可作基准的记录（三相·标准电压）        : %d 条 / 覆盖 %d 个型号'
          % (sum(len(v) for v in base_pool.values()), len(base_pool)))
    print()

    from collections import Counter
    def show(rows, title):
        c = Counter(r['cat'] for r in rows)
        print('【%s】' % title)
        for k, n in sorted(c.items(), key=lambda x: -x[1]):
            print('   %-18s %4d' % (k, n))
        print()

    show(std, '标准库')
    show(non, '非标库')

    # ---- 违规清单 ----
    orphan = [r for r in non if r['cat'] == 'ORPHAN']
    nobase = [r for r in non if r['cat'] == 'IN_NONSTD_NOBASE']
    print('─' * 78)
    print('❌ 违规 1：非标库有、标准库完全没有这个型号 —— %d 条' % len(orphan))
    for r in orphan:
        print('     %-52s %s' % (r['name'][:52], r['std_v']))
    print()
    print('⚠️  违规 2：非标库有、标准库同型号但只有非标准电压 —— %d 条' % len(nobase))
    for r in nobase:
        print('     %-52s %s' % (r['name'][:52], r['note']))
    print()

    # ---- 待迁移 ----
    move = [r for r in std if r['cat'] in ('HV_NONSTD', 'LV_NONSTD')]
    print('─' * 78)
    print('📦 标准库里「非标准电压」应迁非标 —— %d 条' % len(move))
    for k, n in sorted(Counter(('中高压' if r['hv'] else '低压', r['std_v'])
                               for r in move).items(), key=lambda x: -x[1]):
        print('     %s %-14s %d' % (k[0], k[1], n))
    withbase = sum(1 for r in move if base_pool.get(r['code']))
    print('     其中同型号已有标准基准(可直接派生): %d 条' % withbase)
    print('     其中同型号无标准电压版(无基准)    : %d 条' % (len(move) - withbase))
    print()

    if args.csv:
        cols = ['db', 'zone', 'cat', 'name', 'code', 'freq', 'std_v', 'vol',
                'is_1p', 'hv', 'kva', 'kw', 'e_brand', 'e_model', 'note']
        with open(args.csv, 'w', newline='', encoding='utf-8-sig') as f:
            w = csv.DictWriter(f, fieldnames=cols, extrasaction='ignore')
            w.writeheader()
            for r in std + non:
                w.writerow(r)
        print('已导出：%s（%d 行）' % (args.csv, len(std) + len(non)))
    return 0


if __name__ == '__main__':
    sys.exit(main())
