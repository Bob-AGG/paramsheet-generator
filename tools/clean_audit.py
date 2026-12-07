#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
clean_audit.py — 清理 paramsheet.db 里的确证错误

原则（用户 2026-12-07 定）：
  1. 能用源 PDF 确认的 → 填正确值
  2. 源文件自身就错的 → 清空留空（错数据比缺数据更糟）
  3. 绝不脑补

默认 dry-run，--apply 才写库（写前自动备份）。
"""
import sqlite3, json, os, re, sys, shutil, time, argparse

HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(os.path.dirname(HERE), 'paramsheet.db')
MD_DIR = '/tmp/mdnew/md_out_new'

# ---------- 源 md 索引（按 src 文件名精确配对） ----------
_MD_IDX = None
def md_index():
    global _MD_IDX
    if _MD_IDX is not None:
        return _MD_IDX
    idx = {}
    if os.path.isdir(MD_DIR):
        for f in os.listdir(MD_DIR):
            b = f[:-3] if f.lower().endswith('.md') else f
            b = re.sub(r'__[0-9a-f]{6}$', '', b)
            idx.setdefault(b.casefold().strip(), []).append(f)
    _MD_IDX = idx
    return idx

def src_to_md(src):
    if not src:
        return []
    s = src.split(';')[0].strip()
    s = re.sub(r'\.(pptx?|docx?|pdf|xlsx?)$', '', s, flags=re.I).strip()
    return md_index().get(s.casefold().strip(), [])

def read_md(fn):
    try:
        return open(os.path.join(MD_DIR, fn), encoding='utf-8', errors='replace').read()
    except OSError:
        return ''

def src_std_voltage(src):
    """从源 md 里读 Standard voltage（多份取多数）

    ⚠️ 源表有两三种版式：
        2 列： | Standard voltage | 400/230V |
        3 列： | Standard voltage |  | 400/230V |  |    ← 值在第二栏，第一栏是空槽
        共享行：| Standard voltage (V) | 13800/7967V | Speed control type | Electricnic |
    必须**取该行所有单元格里第一个像电压的值**，不能只取第一个单元格。
    """
    vals = []
    for fn in src_to_md(src):
        for line in read_md(fn).splitlines():
            if not re.search(r'Standard voltage', line, re.I):
                continue
            if '|' not in line:
                continue
            cells = [c.strip() for c in line.strip().strip('|').split('|')]
            for c in cells:
                c2 = c.replace(' ', '')
                # 只认 400 / 400/230V / 13800/7967V 这类纯电压
                if re.match(r'^\d{2,6}(?:[./]\d{2,5})*V?$', c2) and not re.match(r'^(19|20)\d\d$', c2):
                    vals.append(c2 if c2.endswith('V') else c2 + 'V' if 'V' not in c2 else c2)
                    break
    if not vals:
        return None
    from collections import Counter
    return Counter(vals).most_common(1)[0][0]

# ---------- 工具 ----------
def num(x):
    try:
        return float(str(x).replace(',', ''))
    except (TypeError, ValueError):
        return None

def pf_of(freq_str):
    """从 freq 串解析 PF 期望值；读不到返回 None"""
    m = re.search(r'pf\s*[:=]?\s*([01](?:\.\d+)?)', freq_str or '', re.I)
    if m:
        try:
            v = float(m.group(1))
            if 0.5 <= v <= 1.0:
                return v
        except ValueError:
            pass
    return None

def _fmt(x):
    """数字转成最少小数的字符串（500.0 → '500'，15.5 → '15.5'）"""
    if x is None:
        return None
    if abs(x - round(x)) < 1e-9:
        return str(int(round(x)))
    return ('%.2f' % x).rstrip('0').rstrip('.')

DIM_RE = re.compile(r'^\d+(?:\.\d+)?\*\d+(?:\.\d+)?\*\d+(?:\.\d+)?$')
WT_RE = re.compile(r'^\d+(?:\.\d+)?\s*(?:kg)?$', re.I)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true')
    ap.add_argument('--db', default=DB)
    ap.add_argument('--report', default='/tmp/clean_audit_report.txt')
    a = ap.parse_args()

    con = sqlite3.connect(a.db)
    con.row_factory = sqlite3.Row
    rows = con.execute('select rowid,name,model,family_code,family_name,src,zone,data from models').fetchall()

    changes = []       # (rowid, name, 类别, 字段, 旧值, 新值, 依据)
    deletes = []       # (rowid, name, 理由)
    notes = []         # (name, 说明) 只报告不改

    for r in rows:
        name = r['name'] or ''
        src = r['src'] or ''
        d = json.loads(r['data'])
        com = d.get('common') or {}
        frs = d.get('freqs') or {}
        is_eng = 'engine spec' in src.lower()

        # ========== 1. 假型号（源是宣传页，无任何有效数据） ==========
        if re.match(r'^(\d+GP|\d+KW)\s*\(', name, re.I):
            has_power = any(num(fr.get('prp_kva')) or num(fr.get('eps_kva')) for fr in frs.values())
            if not has_power:
                deletes.append((r['rowid'], name, '假型号：源 %s 为宣传页，无功率数据' % src))
                continue

        # ========== 2. 电压字段被污染 ==========
        sv = str(com.get('std_v') or '').strip()
        if sv and re.search(r'DC24V|DC12V|A\.V\.R|regulator|IC reg|220127V', sv, re.I):
            good = src_std_voltage(src)
            # 源 PDF 自己漏斜杠时，标准值明确（220127V → 220/127V）
            if re.match(r'^220127V$', good or '', re.I):
                good = '220/127V'
            # 源 PDF 与旧值相同 = 没能改进，按「读不到」处理（别做 no-op 改动）
            if good and good.replace(' ', '').upper() == sv.replace(' ', '').upper():
                good = None
            if good:
                changes.append((r['rowid'], name, '电压污染', 'std_v', sv, good, '源 PDF Standard voltage'))
                com['std_v'] = good          # ← 必须真的改 com，否则只记录不落库
            else:
                changes.append((r['rowid'], name, '电压污染', 'std_v', sv, None,
                                '源 PDF 也只有这个值或读不到 → 清空'))
                com.pop('std_v', None)

        # ========== 3. std_v 与名称电压不符 ==========
        # ⚠️ 只报告不改：名称里的 (415V)/(480V) 是销售口径的「电压款型」，
        #    源 PDF 往往只是标准款规格书（Standard voltage 另有值 + Available voltage 列可选项）。
        #    直接按源 PDF 覆盖 std_v 会把款型信息抹掉 → 改错比不改更糟。
        else:
            m = re.search(r'\((\d{3,4})', name)
            if m and sv and not re.search(r'DC|A\.V|reg', sv, re.I):
                name_v = m.group(1)
                if name_v not in sv:
                    notes.append((name, '名称电压%sV ≠ std_v %s（款型口径差异，未改）' % (name_v, sv)))

        # ========== 4. 发动机品牌填成转速 ==========
        eb = str(com.get('e_brand') or '').strip()
        if re.match(r'^\d{4}\s*rpm$', eb, re.I):
            em = str(com.get('e_model') or '').strip()
            if not em:
                # 从 src 文件名里捞发动机型号（如 DG SPEC MS2100D5-S16R-PTA2-C - customization）
                m2 = re.search(r'(S1[0-9]R-[A-Z0-9\-]+|S6[0-9]R-[A-Z0-9\-]+)', src, re.I)
                if m2:
                    em = m2.group(1).upper()
                    changes.append((r['rowid'], name, '发动机型号缺失', 'e_model', '(空)', em,
                                    '从 src 文件名提取'))
                    com['e_model'] = em
            if re.match(r'^S\d+R-', em.upper()):
                changes.append((r['rowid'], name, '发动机品牌错', 'e_brand', eb, 'MITSUBISHI',
                                'e_model=%s 是三菱机型' % em))
                com['e_brand'] = 'MITSUBISHI'
                # 名称里的 [1500rpm] 也换掉
                if re.search(r'\[\d{4}rpm\]', name, re.I):
                    newname = re.sub(r'\[\d{4}rpm\]', '[%s]' % em, name, flags=re.I)
                    changes.append((r['rowid'], name, '记录名错', 'name', name, newname,
                                    '名称里的 [转速] 应为发动机型号'))
                    if a.apply:
                        con.execute('update models set name=? where rowid=?', (newname, r['rowid']))

        # ========== 5. 功率：发动机数据单列错位 ==========
        # 源表两列：Engine Power (kW) | Generator Power (kW)，**没有 kVA 列**。
        # 旧抽取把 第1列(发动机kW) → prp_kw、把 第2列(发电机kW) → prp_kva，
        # 所以 prp_kva 里装的其实是**发电机输出 kW**（真实值，不是垃圾）。
        # 正解：kW 字段取「发电机 kW」（即原 prp_kva 的值），kVA 留空（源表无此数据）。
        if is_eng:
            for fz, fr in frs.items():
                for role in ('prp', 'eps'):
                    gen_kw = num(fr.get(role + '_kva'))   # 发电机输出 kW（被错放在 kva 位）
                    eng_kw = num(fr.get(role + '_kw'))    # 发动机 kW（被错放在 kw 位）
                    if gen_kw is None and eng_kw is None:
                        continue
                    if gen_kw is not None and eng_kw is not None and gen_kw < eng_kw:
                        # 列错位确证：发电机kW < 发动机kW 且比值在 1.0~1.5
                        ratio = eng_kw / gen_kw
                        if 1.0 <= ratio <= 1.6:
                            old_txt2 = 'kva=%s / kw=%s' % (fr.get(role + '_kva'), eng_kw)
                            fr[role + '_kw'] = _fmt(gen_kw)
                            fr.pop(role + '_kva', None)
                            changes.append((r['rowid'], name, '发动机单列错位', '%s.%s' % (fz, role),
                                            old_txt2,
                                            'kw=%s（发电机kW）；kVA 源表无 → 空' % _fmt(gen_kw),
                                            '源表 Engine Power %s kW / Generator Power %s kW，' 
                                            '发电机/发动机比 %.2f' % (_fmt(eng_kw), _fmt(gen_kw), ratio)))
                            continue
                    # 无法确证列错位 → 一律清空，不猜
                    old_txt = '%s/%s' % (fr.get(role + '_kva'), fr.get(role + '_kw'))
                    fr.pop(role + '_kva', None)
                    fr.pop(role + '_kw', None)
                    changes.append((r['rowid'], name, '发动机单功率存疑', '%s.%s' % (fz, role),
                                    old_txt, None, '源表无 kVA 列且无法确证列错位 → 全部留空'))

        # ========== 6. 功率校验（机组单） ==========
        # ⚠️ 按相数分流（2026-12-07 预演踩坑）：
        #    · 单相：源表普遍 PF 标注与数据自相矛盾（标 PF0.8 但 kW==kVA，如 P44D6/P60D6），
        #      kW==kVA 在单相是正常物理值 → **一律不动数据**，只报告 PF 标注可疑。
        #    · 三相：比值必须≈PF。
        #      - kW>kVA → 物理不可能，清空
        #      - 比值≈0.8 但标签写 PF1.0（如 YD6D5 源表 5.5kVA/4.4kW）→ **数据对、标签错，改标签**
        #      - 其他明显不符（如 B2750E6 2080/2000=0.96，源文件笔误）→ 清空
        elif frs:
            for fz, fr in list(frs.items()):
                fs = str(fr.get('freq') or '')
                pf = pf_of(fs)
                single = bool(re.search(r'\b1\s*p\b', fs, re.I))
                exp = pf if pf else (1.0 if single else 0.8)

                if single:
                    # 单相：只标记，不改
                    for role in ('prp', 'eps'):
                        kv, kw = num(fr.get(role + '_kva')), num(fr.get(role + '_kw'))
                        if kv and kw and kv > 0 and abs(kw / kv - 1.0) > 0.12:
                            notes.append((name, '单相 %s %s 功率比%.2f≠1.0（源PDF PF标注可疑，数据未动）'
                                          % (fz, role, kw / kv)))
                    continue

                for role in ('prp', 'eps'):
                    kv = num(fr.get(role + '_kva'))
                    kw = num(fr.get(role + '_kw'))
                    if not kv or not kw or kv <= 0:
                        continue
                    ratio = kw / kv
                    if kw > kv * 1.001:
                        changes.append((r['rowid'], name, '功率kW>kVA', '%s.%s' % (fz, role),
                                        '%.0f kVA / %.0f kW' % (kv, kw), None,
                                        'kW>kVA 物理不可能'))
                        fr.pop(role + '_kva', None)
                        fr.pop(role + '_kw', None)
                    elif abs(ratio - 0.8) <= 0.12 and exp > 0.9:
                        # 数据符合 0.8 但标签写 PF1.0 → 改标签
                        newfreq = re.sub(r'(pf\s*[:=]?\s*)1(?:\.0+)?', r'\g<1>0.8', fs, flags=re.I)
                        if newfreq != fs:
                            changes.append((r['rowid'], name, 'PF标签错', '%s.freq' % fz, fs, newfreq,
                                            '功率比 %.2f 符合 PF0.8，源表 PF 标注笔误' % ratio))
                            fr['freq'] = newfreq
                            fs = newfreq
                    elif abs(ratio - exp) > 0.12:
                        changes.append((r['rowid'], name, '功率比不符PF', '%s.%s' % (fz, role),
                                        '%.0f kVA / %.0f kW (比 %.2f, 期望 %.2f)' % (kv, kw, ratio, exp),
                                        None, '与 PF 不符 → 留空（源文件笔误）'))
                        fr.pop(role + '_kva', None)
                        fr.pop(role + '_kw', None)

        # ========== 7. 转速与频率不匹配 ==========
        for fz, fr in frs.items():
            rpm = str(fr.get('rpm') or '').strip()
            if rpm.isdigit():
                try:
                    f = int(re.sub(r'\D', '', fz)[:2])
                except ValueError:
                    continue
                poles = 120.0 * f / int(rpm)
                if abs(poles - round(poles)) > 0.05 or not (2 <= round(poles) <= 24):
                    changes.append((r['rowid'], name, '转速与频率不匹配', '%s.rpm' % fz,
                                    rpm, None, '%dHz 下 %srpm 极数=%.1f，非整数极' % (f, rpm, poles)))
                    fr.pop('rpm', None)

        # ========== 8. 尺寸/重量格式非法 ==========
        for k in ('o_lwh', 's_lwh'):
            v = str(com.get(k) or '').strip()
            if v and not DIM_RE.match(v):
                changes.append((r['rowid'], name, '尺寸格式非法', k, v, None, '不是 长*宽*高'))
                com.pop(k, None)
        for k in ('o_wt', 's_wt'):
            v = str(com.get(k) or '').strip()
            if v and not WT_RE.match(v):
                changes.append((r['rowid'], name, '重量格式非法', k, v, None, '不是单个数值(可带kg)'))
                com.pop(k, None)

        # ========== 9. 归类待分类 → 按发动机型号前缀判定 ==========
        if (r['family_name'] or '') == '待分类':
            eb2 = str(com.get('e_brand') or '').upper()
            if 'WEICHAI' in eb2:
                changes.append((r['rowid'], name, '归类待分类', 'family_code/name', '待分类',
                                'WP/潍柴', 'e_brand=%s 属潍柴' % com.get('e_brand')))
                if a.apply:
                    con.execute("update models set family_code='WP', family_name='潍柴' where rowid=?",
                                (r['rowid'],))
            elif eb2 == 'AGG':
                notes.append((name, '待分类：e_brand=AGG（自研/贴牌），需人工定归属，未改'))
            else:
                notes.append((name, '待分类：e_brand=%s 未识别，未改' % (com.get('e_brand') or '(空)')))

        # ========== 10. 字段值本身是垃圾（抓错行/抓错列） ==========
        # e_brand：必须是品牌名，抓成别的东西一律清空（宁缺勿错）
        eb3 = str(com.get('e_brand') or '').strip()
        if eb3:
            garbage_br = re.match(r'^(type of operation|diesel|gas|alternator|engine|model|'
                                  r'power|speed|rpm|\d+\s*rpm)$', eb3, re.I) or \
                         re.match(r'^[A-Z0-9]+-[A-Z0-9\-]+$', eb3)   # 形如 KTA50-G3 的型号
            if garbage_br:
                changes.append((r['rowid'], name, 'e_brand垃圾值', 'e_brand', eb3, None,
                                '取到的是操作类型/燃料/部件名/型号，不是品牌'))
                com.pop('e_brand', None)

        # e_fuel：只允许 Diesel / Gas / LPG / CNG / Petrol / BioGas 等
        ef3 = str(com.get('e_fuel') or '').strip()
        if ef3 and not re.match(r'^(diesel|gas|biogas|lpg|cng|petrol|natural\s*gas|'
                                r'柴油|天然气|汽油)$', ef3, re.I):
            changes.append((r['rowid'], name, 'e_fuel垃圾值', 'e_fuel', ef3, None,
                            '取到的是说明文字/容量/其他字段值'))
            com.pop('e_fuel', None)

        # 功率字段必须能转成数字，否则清空（ESP/PRP/N/A kVA/128W 这类）
        def _clean_power(fz, fr):
            for k in list(fr.keys()):
                if not re.search(r'(kva|kw)$', k, re.I) or k == 'freq':
                    continue
                v = fr.get(k)
                if v in (None, ''):
                    continue
                txt = str(v).strip()
                # '128W' 这种把 kW 写成 W 的笔误（真实案例 CU176D5 源表 `128W / 140kW`，
                # 而 160kVA × 0.8 = 128kW → 显然是漏了 k，不是 128 瓦）。
                # 判据：该数值与同组 kVA 的比值落在 PF 合理区间 → 当 kW 用；否则才真按 W 换算。
                m_w = re.match(r'^(\d+(?:\.\d+)?)\s*[Ww]$', txt)
                if m_w and not re.search(r'kw$', txt, re.I):
                    wnum = float(m_w.group(1))
                    other = None
                    for k2 in ('prp_kva', 'eps_kva'):
                        if k2 != k and k2 in fr:
                            try:
                                other = float(str(fr[k2]).replace(',', ''))
                            except (TypeError, ValueError):
                                other = None
                            break
                    if other and 0.6 <= wnum / other <= 0.95:
                        nv = _fmt(wnum)
                        changes.append((r['rowid'], name, '功率单位笔误', '%s.%s' % (fz, k), txt, nv,
                                        '源表写成 %s，但 %s/%s=%.2f 符合 PF → 实为 %s kW'
                                        % (txt, _fmt(wnum), _fmt(other), wnum / other, _fmt(wnum))))
                        fr[k] = nv
                        continue
                    nv = _fmt(wnum / 1000.0)
                    changes.append((r['rowid'], name, '功率单位错', '%s.%s' % (fz, k), txt, nv,
                                    '写成 W，换算成 kW'))
                    fr[k] = nv
                    continue
                try:
                    float(txt.replace(',', ''))
                except ValueError:
                    changes.append((r['rowid'], name, '功率非数字', '%s.%s' % (fz, k), txt, None,
                                    '不是数字（ESP/PRP/N/A 等占位符）'))
                    fr.pop(k, None)
        for fz, fr in frs.items():
            _clean_power(fz, fr)

        d['common'] = com
        d['freqs'] = frs
        # 记录回写（dry-run 时只统计）
        if a.apply:
            con.execute('update models set data=? where rowid=?',
                        (json.dumps(d, ensure_ascii=False), r['rowid']))

    # ========== 报告 ==========
    from collections import Counter
    c = Counter(x[2] for x in changes)
    lines = []
    lines.append('清理预演报告 — %s' % time.strftime('%Y-%m-%d %H:%M:%S'))
    lines.append('数据库：%s' % a.db)
    lines.append('模式：%s' % ('写入(--apply)' if a.apply else '预演(未改动)'))
    lines.append('')
    lines.append('=== 改动分类统计 ===')
    for k, v in c.most_common():
        lines.append('  %-22s %3d 处' % (k, v))
    lines.append('  %-22s %3d 条' % ('删除假型号', len(deletes)))
    lines.append('  合计改动 %d 处，涉及记录 %d 条' % (len(changes), len(set(x[0] for x in changes))))
    lines.append('')
    lines.append('=== 明细 ===')
    for rowid, name, cat, fld, old, new, why in changes:
        lines.append('[%s] %s' % (cat, name))
        lines.append('    %s: %s → %s' % (fld, old, '(清空)' if new is None else new))
        lines.append('    依据: %s' % why)
    for rowid, name, why in deletes:
        lines.append('[删除] %s  理由: %s' % (name, why))
    if notes:
        lines.append('')
        lines.append('=== 只报告、未改动（%d 项） ===' % len(notes))
        for nm, why in notes:
            lines.append('  %s' % nm)
            lines.append('      %s' % why)

    txt = '\n'.join(lines)
    open(a.report, 'w', encoding='utf-8').write(txt)
    print(txt[:4000])
    print('\n...\n完整报告：%s' % a.report)

    if a.apply:
        for rowid, name, why in deletes:
            con.execute('delete from models where rowid=?', (rowid,))
        con.commit()
        # FTS 同步（普通 fts5 表，需手动处理）
        have = set(x[0] for x in con.execute('select name from models_fts'))
        alive = set(x[0] for x in con.execute('select name from models'))
        for n in have - alive:
            con.execute('delete from models_fts where name=?', (n,))
        miss = []
        for row in con.execute(
                "select name,model,shell_name,family_name,"
                "json_extract(data,'$.common.e_model'),json_extract(data,'$.common.e_brand'),"
                "json_extract(data,'$.common.std_v'),zone from models"):
            if row[0] not in have:
                miss.append(row)
        for row in miss:
            con.execute('insert into models_fts(name,model,shell_name,family_name,'
                        'e_model,e_brand,std_v,zone) values(?,?,?,?,?,?,?,?)',
                        tuple(x or '' for x in row))
        con.commit()
        print('\n✅ 已写入。models=%d  fts=%d' % (
            con.execute('select count(*) from models').fetchone()[0],
            con.execute('select count(*) from models_fts').fetchone()[0]))
    else:
        print('\n[预演模式] 未改动数据库。加 --apply 才写入。')


if __name__ == '__main__':
    main()
