#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""参数单输出字段统一化（用户 2026-12-08 14:50 指令）

用户原话：
  「Standard voltage 这里统一改成我发你的标准电压。
    Available voltage 这里跟 Standard voltage 写一样的。
    第二页的 Winding connections (standard) 统一写 star」

对应库里字段：
  Standard voltage        -> data.common.std_v
  Available voltage       -> data.common.opt_v
  Winding connections     -> data.common.g_conn

标准电压（用户 2026-12-08 口径）：
  三相 50Hz -> 400/230V
  三相 60Hz -> 线电压 < 260 取 220/127V，>= 260 取 440/254V

默认行为（不带 --apply 时只报告不写）：
  ① 三相记录：std_v 归一为标准串，opt_v 复制 std_v，g_conn = 'Star'
  ② 单相记录：**不动**（用户 11:30「单相先不管」），单独统计报告
  ③ 中高压（线电压 >= 1000V）：**不动**，需显式加 --include-hv
     （10kV 机组标成 400V 会让参数单显示错误电压，必须人工确认）

用法：
  python3 tools/normalize_voltage_conn.py                 # 试运行，只报告
  python3 tools/normalize_voltage_conn.py --apply         # 落盘
  python3 tools/normalize_voltage_conn.py --include-hv    # 连中高压一起改
  python3 tools/normalize_voltage_conn.py --include-1p    # 连单相一起改
"""
import argparse
import json
import os
import re
import shutil
import sqlite3
import sys
from collections import Counter
from datetime import datetime

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DBS = [os.path.join(BASE, 'paramsheet.db'),
       os.path.join(BASE, 'paramsheet_nonstd.db')]

STD_50 = '400/230V'
STD_60_LOW = '220/127V'     # 线电压 < 260
STD_60_HIGH = '440/254V'    # 线电压 >= 260
CONN = 'Star'


def line_volt(sv):
    m = re.match(r'^(\d+)', str(sv or '').strip())
    return int(m.group(1)) if m else None


def is_single(freqs, cur):
    fv = (freqs or {}).get(cur)
    if not isinstance(fv, dict) or not fv.get('freq'):
        for v in (freqs or {}).values():
            if isinstance(v, dict) and v.get('freq'):
                fv = v
                break
    s = str((fv or {}).get('freq') or '').replace(' ', '').upper()
    return '1P' in s


def target_volt(freq, vol):
    """按用户口径给出标准电压串；无法判定返回 None（不猜）"""
    if vol is None:
        return None            # 电压缺失，不编
    if freq == '50Hz':
        return STD_50
    if freq == '60Hz':
        return STD_60_LOW if vol < 260 else STD_60_HIGH
    return None                # 频率缺失，不猜


def plan(db, include_hv, include_1p):
    """返回 (待改列表, 各类计数)"""
    c = sqlite3.connect(db)
    c.row_factory = sqlite3.Row
    todo, skip = [], []
    cnt = Counter()
    for r in c.execute("select name, zone, data from models"):
        try:
            d = json.loads(r['data'])
        except Exception:
            cnt['解析失败'] += 1
            continue
        cm = d.get('common') or {}
        freqs = d.get('freqs') or {}
        cur = d.get('curFreq') or '50Hz'
        fv = freqs.get(cur) or {}
        sv = str(cm.get('std_v') or '').strip()
        vol = line_volt(sv)
        hv = (vol is not None and vol >= 1000)
        one = is_single(freqs, cur)

        if one and not include_1p:
            cnt['单相(不动)'] += 1
            skip.append((r['name'], '单相', sv))
            continue
        if hv and not include_hv:
            cnt['中高压(不动)'] += 1
            skip.append((r['name'], '中高压', sv))
            continue
        if vol is None:
            cnt['电压缺失(不动)'] += 1
            skip.append((r['name'], '电压缺失', sv))
            continue

        tgt = target_volt(cur, vol)
        if tgt is None:
            cnt['频率异常(不动)'] += 1
            skip.append((r['name'], '频率异常:%s' % cur, sv))
            continue

        new_opt = tgt                      # Available voltage = Standard voltage
        old_conn = str(cm.get('g_conn') or '')
        need = (sv != tgt) or (str(cm.get('opt_v') or '') != new_opt) or (old_conn != CONN)
        if not need:
            cnt['已是目标值'] += 1
            continue
        todo.append(dict(name=r['name'], zone=r['zone'], data=d, cur=cur,
                         old_sv=sv, new_sv=tgt, old_opt=str(cm.get('opt_v') or ''),
                         old_conn=old_conn, hv=hv, one=one))
        cnt['待改'] += 1
    c.close()
    return todo, skip, cnt


def apply_one(db, item):
    """写回单条：data JSON + FTS std_v"""
    cm = item['data'].get('common') or {}
    cm['std_v'] = item['new_sv']
    cm['opt_v'] = item['new_sv']
    cm['g_conn'] = CONN
    item['data']['common'] = cm
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    c = sqlite3.connect(db)
    c.execute("update models set data=?, updated_at=? where name=?",
              (json.dumps(item['data'], ensure_ascii=False), now, item['name']))
    try:
        c.execute("update models_fts set std_v=? where name=?", (item['new_sv'], item['name']))
    except Exception:
        pass
    c.commit()
    c.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true', help='真正落盘（默认只报告）')
    ap.add_argument('--include-hv', action='store_true', help='中高压也归一')
    ap.add_argument('--include-1p', action='store_true', help='单相也归一')
    args = ap.parse_args()

    print('=' * 74)
    print('参数单字段统一化：Standard voltage / Available voltage / Winding connections')
    print('  规则  50Hz -> %s ；60Hz 线电压<260 -> %s，>=260 -> %s'
          % (STD_50, STD_60_LOW, STD_60_HIGH))
    print('  Available voltage = Standard voltage ；Winding connections = %s' % CONN)
    print('  中高压：%s    单相：%s'
          % ('一并改' if args.include_hv else '不动', '一并改' if args.include_1p else '不动'))
    print('=' * 74)

    grand = []
    for db in DBS:
        if not os.path.exists(db):
            continue
        todo, skip, cnt = plan(db, args.include_hv, args.include_1p)
        print('\n■ %s' % os.path.basename(db))
        print('   总记录 %d ｜ 待改 %d' % (sum(cnt.values()), len(todo)))
        for k, v in sorted(cnt.items(), key=lambda x: -x[1]):
            print('      %-14s %4d' % (k, v))

        if todo:
            vc = Counter((t['cur'], t['old_sv'], t['new_sv']) for t in todo)
            print('   ── 待改映射（频率 / 原值 → 目标 / 条数）')
            for (f, o, n), v in sorted(vc.items(), key=lambda x: -x[1])[:15]:
                print('      %-6s %-16s → %-12s %4d' % (f, o, n, v))
            if len(vc) > 15:
                print('      ...共 %d 种组合' % len(vc))
            conn = Counter(t['old_conn'] or '(空)' for t in todo)
            print('   ── g_conn 现状：%s → 全部改 %s'
                  % (dict(conn.most_common(6)), CONN))
        grand.append((db, todo, skip, cnt))

    if not args.apply:
        print('\n' + '─' * 74)
        print('试运行结束，未写入任何数据。确认无误后加 --apply 执行。')
        return 0

    # ---- 备份 ----
    stamp = datetime.now().strftime('%Y%m%d_%H%M')
    for db, todo, skip, cnt in grand:
        if not todo:
            continue
        bak = '%s.bak_%s_before_voltconn' % (db, stamp)
        shutil.copy2(db, bak)
        print('\n已备份：%s' % os.path.basename(bak))

    # ---- 写入 ----
    for db, todo, skip, cnt in grand:
        for it in todo:
            apply_one(db, it)
        print('■ %s 已更新 %d 条' % (os.path.basename(db), len(todo)))

    # ---- 校验 ----
    print('\n' + '=' * 74)
    print('写后校验')
    for db in DBS:
        if not os.path.exists(db):
            continue
        c = sqlite3.connect(db)
        bad = Counter()
        for (name, data) in c.execute("select name, data from models"):
            d = json.loads(data)
            cm = d.get('common') or {}
            freqs = d.get('freqs') or {}
            cur = d.get('curFreq') or '50Hz'
            sv = str(cm.get('std_v') or '')
            vol = line_volt(sv)
            if is_single(freqs, cur) and not args.include_1p:
                continue
            if vol is not None and vol >= 1000 and not args.include_hv:
                continue
            if vol is None:
                bad['电压仍缺失'] += 1
                continue
            tgt = target_volt(cur, vol)
            if sv != tgt:
                bad['std_v 未达标'] += 1
            if str(cm.get('opt_v') or '') != sv:
                bad['opt_v 与 std_v 不一致'] += 1
            if str(cm.get('g_conn') or '') != CONN:
                bad['g_conn 非 %s' % CONN] += 1
        c.close()
        if bad:
            print('  ❌ %s：%s' % (os.path.basename(db), dict(bad)))
        else:
            print('  ✅ %s：范围内全部达标' % os.path.basename(db))
    return 0


if __name__ == '__main__':
    sys.exit(main())
