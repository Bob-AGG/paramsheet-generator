#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""重建 paramsheet_nonstd.db 里的 std_index（标准单索引）

背景（2026-12-08）：
  12-07 从新库合并后电压语义变了 —— 旧记录 std_v='400/230V'，
  新记录 std_v='400' + opt_v='380/220V · 415/240V'。
  索引仍按旧口径（只收 400/230V）建，导致 702 条标准单搜不到，
  派生非标时选不到基准。

用法：
  python3 tools/rebuild_std_index.py            # dry-run，只报告
  python3 tools/rebuild_std_index.py --apply    # 写库（自动备份）
"""
import argparse
import json
import os
import shutil
import sqlite3
import sys
from datetime import datetime

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STD_DB = os.path.join(BASE, 'paramsheet.db')
NON_DB = os.path.join(BASE, 'paramsheet_nonstd.db')


def parse_name(name):
    """与 web/api.py 的 parse_name 保持一致"""
    import re
    m = re.match(r'^([^\s\(]+)\s*\(([^)]*)\)\s*(?:\[([^\]]+)\])?', name or '')
    if not m:
        return {'model_code': name, 'engine_model': None}
    return {'model_code': m.group(1), 'engine_model': m.group(3)}


def std_line_voltages(std_db=STD_DB):
    """标准电压清单 → {(freq, is_single): {线电压段}}

    2026-12-08 修：原实现把所有相数/频率的电压混成一个集合，导致
      60Hz 的 400V、50Hz 的 440V 之类也会被判为标准（因为别的频率里含该段）。
    改为按 (频率, 是否单相) 分开取标准集，逐条按自身频率/相数校核。
    """
    import re
    c = sqlite3.connect(std_db)
    out = {}
    for phase, freq, v in c.execute("select phase,freq,voltage from dict_voltage"):
        m = re.match(r'^(\d+)', (v or '').strip())
        if not m:
            continue
        is_single = str(phase).strip() == '1'
        out.setdefault((str(freq).strip(), is_single), set()).add(m.group(1))
    c.close()
    return out


def phase_of(rec_freqs, cur):
    """取该记录当前频率的「频率串」（如 '50Hz / 1P / PF1.0'），判单相用

    2026-12-08 踩坑：库里单相写法不统一，'1P' 和 '1 P'（带空格）都有，
    直接 `'1P' in s` 会漏掉 '1 P' 把单相误判成三相 → 必须先归一化去空白。
    """
    if not isinstance(rec_freqs, dict):
        return ''
    fv = rec_freqs.get(cur)
    if isinstance(fv, dict) and fv.get('freq'):
        return str(fv['freq'])
    for fv in rec_freqs.values():
        if isinstance(fv, dict) and fv.get('freq'):
            return str(fv['freq'])
    return ''


def is_single_phase(freq_str):
    """'60Hz / 1 P / PF 1.0'、'50Hz / 1P / PF1.0' 均判为单相"""
    return '1P' in str(freq_str or '').replace(' ', '').upper()


def line_of(sv):
    import re
    m = re.match(r'^(\d+)', (sv or '').strip())
    return m.group(1) if m else None


def collect(std_db=STD_DB):
    """从标准库收集索引行：zone='std' 且线电压在标准清单内

    2026-12-08：12-07 合并后电压语义变为 std_v='400' + opt_v='380/220V · 415/240V'，
    旧脚本按 std_v=='400/230V' 字符串比对 → 漏收 702 条。改为按线电压段匹配
    dict_voltage（用户 2026-11-17 定的标准电压清单），规则本身不变。

    2026-12-08 用户二次指示：「电压与刚才发你不符合的不要直接放到非标。
    把电压改掉然后放到标准一份」→ 三相电压不合口径的，不再一律踢去非标，
    而是按该动力的标准档改写后收进标准索引，原值写 orig_std_v 备查。
      ① 中高压（线电压 >= 1000V）不改 —— 那是真高压机组，改成 400 等于编数据
      ② 该动力在同频率已有标准档 → 对齐过去（有据可依）
      ③ 该动力无任何标准档 → 按就近原则：50Hz→400；60Hz 线电压 <260→220，>=260→440
    """
    valid_sets = std_line_voltages(std_db)
    c = sqlite3.connect(std_db)
    c.row_factory = sqlite3.Row
    # ---------- 第一遍：读全部 zone=std 记录，并按「动力」收集其标准档 ----------
    recs = []
    for r in c.execute("select name, model, shell_code, family_code, data, updated_at "
                       "from models where zone='std'"):
        try:
            d = json.loads(r['data'])
        except Exception:
            continue
        cm = d.get('common') or {}
        freqs = d.get('freqs') or {}
        cur = d.get('curFreq') or '50Hz'
        fv = freqs.get(cur) or {}
        pn = parse_name(r['name'])
        sv = (cm.get('std_v') or '').strip()
        is_single = is_single_phase(phase_of(freqs, cur))
        recs.append(dict(row=r, cm=cm, fv=fv, cur=cur, pn=pn, sv=sv,
                         is_single=is_single, ok=None, new_sv=sv))
    c.close()

    # 动力 -> 频率 -> 已有标准档集合（只统计三相，判依据用）
    eng_std = {}
    for it in recs:
        if it['is_single']:
            continue
        vol = line_of(it['sv'])
        valid = valid_sets.get((it['cur'], False), set())
        if vol not in valid:
            continue
        key = _eng_key(it['cm'])
        if not key:
            continue
        eng_std.setdefault(key, {}).setdefault(it['cur'], set()).add(vol)

    # ---------- 第二遍：判定/改写 ----------
    out = []
    skipped = []      # 仍不收进索引（中高压）
    rewritten = []    # 改了电压的
    for it in recs:
        cur, sv = it['cur'], it['sv']
        if it['is_single']:
            # 用户 2026-12-08：「单相先不管，提取到多少就多少」→ 不判电压
            it['ok'] = True
        else:
            vol = line_of(sv)
            valid = valid_sets.get((cur, False), set())
            if vol in valid:
                it['ok'] = True
            elif _is_hv(vol):
                # 中高压绝不改写（DECISIONS 第 3 条：中高压一律视为非标）
                it['ok'] = False
                skipped.append((it['row']['name'], sv))
            else:
                tgt = _pick_std_volt(eng_std, _eng_key(it['cm']), cur, vol)
                if tgt:
                    it['ok'] = True
                    it['new_sv'] = tgt
                    rewritten.append((it['row']['name'], sv, tgt))
                else:
                    it['ok'] = False
                    skipped.append((it['row']['name'], sv))

        if not it['ok']:
            continue
        r, pn = it['row'], it['pn']
        cm, fv = it['cm'], it['fv']
        out.append({
            'name': r['name'],
            'model_code': pn['model_code'] or r['model'] or '',
            'e_model': (cm.get('e_model') or pn['engine_model'] or '').strip(),
            'e_brand': (cm.get('e_brand') or '').strip(),
            'std_v': it['new_sv'],
            'shell_code': r['shell_code'],
            'family_code': r['family_code'],
            'prp_kva': fv.get('prp_kva') or '',
            'updated_at': r['updated_at'],
            'orig_std_v': it['sv'] if it['new_sv'] != it['sv'] else None,
        })
    return out, skipped, rewritten


def _eng_key(cm):
    """动力标识：品牌 + 发动机型号，做归一化（去符号/大写）便于跨记录对齐"""
    import re
    e = re.sub(r'[^A-Z0-9]', '', str(cm.get('e_model') or '').upper())
    b = re.sub(r'[^A-Z0-9]', '', str(cm.get('e_brand') or '').upper())
    return (b, e) if e else None


def _is_hv(vol):
    """线电压 >= 1000V 视为中高压，不参与低压标准档改写"""
    try:
        return int(str(vol)) >= 1000
    except Exception:
        return False


def _pick_std_volt(eng_std, key, cur, vol):
    """把非标准电压就近映射到该频率的标准档

    只按电压数值就近，不用「同动力推断」—— 后者会让同一个原电压
    在 A 型号映射到 440、B 型号映射到 220（实测 60Hz 400V 就分裂成 18/8 两条路），
    同一个电压两种结果不可接受，故统一规则：
      50Hz → 400（唯一标准档）
      60Hz → 线电压 < 260 归 220，>= 260 归 440
    原电压缺失的返回 None（不猜，保持不收进索引）。
    """
    try:
        v = int(str(vol).strip())
    except Exception:
        return None
    if cur == '50Hz':
        return '400'
    if cur == '60Hz':
        return '220' if v < 260 else '440'
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    args = ap.parse_args()

    rows, skipped, rewritten = collect()
    print('收进标准索引：%d 条' % len(rows))
    print('  其中改写了电压：%d 条（原值存 orig_std_v）' % len(rewritten))
    print('  仍不收进索引（中高压 / 无依据）：%d 条' % len(skipped))
    from collections import Counter
    rc = Counter((a, b) for _, a, b in rewritten)
    print('  ── 改写明细（原电压 → 标准档）')
    for (a, b), n in sorted(rc.items(), key=lambda x: (-x[1], str(x[0][0]))):
        print('    %-10r → %-5s %3d 条' % (a, b, n))
    if skipped:
        print('  ── 不收进索引明细')
        for k, v in Counter(s for _, s in skipped).most_common():
            ex = [n for n, s in skipped if s == k][:2]
            print('    %-14r %3d  %s' % (k, v, ex))

    n = sqlite3.connect(NON_DB)
    n.row_factory = sqlite3.Row
    old = {r['name'] for r in n.execute("select name from std_index")}
    new = {r['name'] for r in rows}
    print('旧索引：%d 条' % len(old))
    print('  索引有、库里已无（将删除）：%d' % len(old - new))
    print('  库里有、索引缺失（将新增）：%d' % len(new - old))
    miss = sorted(new - old)
    for x in miss[:8]:
        print('    +', x)
    if len(miss) > 8:
        print('    ... 还有 %d 条' % (len(miss) - 8))

    if not args.apply:
        print('\n[DRY-RUN] 未写库。加 --apply 执行。')
        return 0

    bak = NON_DB + '.bak_' + datetime.now().strftime('%Y%m%d_%H%M') + '_before_stdindex'
    shutil.copy2(NON_DB, bak)
    print('\n已备份：%s' % bak)

    # orig_std_v 列（存被改写前的原电压，便于追溯/回滚）
    cols = [x[1] for x in n.execute("PRAGMA table_info(std_index)")]
    if 'orig_std_v' not in cols:
        n.execute("ALTER TABLE std_index ADD COLUMN orig_std_v TEXT")
        print('已新增列 orig_std_v')

    n.execute("delete from std_index")
    n.executemany("""insert into std_index(name,model_code,e_model,e_brand,std_v,
                       shell_code,family_code,prp_kva,updated_at,orig_std_v)
                     values(:name,:model_code,:e_model,:e_brand,:std_v,
                       :shell_code,:family_code,:prp_kva,:updated_at,:orig_std_v)""", rows)
    n.commit()
    cnt = n.execute("select count(*) from std_index").fetchone()[0]
    j = n.execute("select count(*) from std_index where e_model is null or e_model=''").fetchone()[0]
    n.close()
    print('重建完成：std_index %d 条（其中无发动机型号 %d 条）' % (cnt, j))
    return 0


if __name__ == '__main__':
    sys.exit(main())
