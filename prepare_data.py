# -*- coding: utf-8 -*-
"""
Wind 导出数据整理脚本（方案 B：账号无量化接口权限时的取数链路）

职责：把从 Wind 终端 / Wind Excel 插件导出的原始文件（Excel/CSV 宽表），
     整理成应用标准格式的本地缓存 cache/wealth.csv + cache/curve.csv。
     应用（app.py）启动或刷新页面时会自动读取该缓存，无需改任何代码。

用法：
    python prepare_data.py                  # 扫描 ./raw/ 下所有 .xlsx/.xls/.csv
    python prepare_data.py a.xlsx b.csv     # 显式指定文件

自动识别能力：
    - 表头行位置（第 1 行的常规导出，或模板式的第 2/3 行表头）
    - 列名（Wind 代码 CBA11411.CS / Wind 指标中文名 / 应用标准列名 均可）
    - 日期（datetime / 字符串日期 / Excel 序列数）
    - 千分位数字、全角括号等格式噪声
    - 多文件、多 sheet，指标分散在多个文件也能合并
"""

import glob
import io
import os
import sys

import numpy as np
import pandas as pd

from wind_data import to_datetime_robust

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RAW_DIR = os.path.join(BASE_DIR, 'raw')
CACHE_DIR = os.path.join(BASE_DIR, 'cache')

# ============================================================
# 指标别名表：标准列名 -> 识别关键词（子串匹配，不区分大小写/全半角/空格）
# ============================================================
ALIAS = {
    # ---- 财富指数（行情：中债AA+信用债财富指数）----
    '财富1年':    ['CBA11411.CS', 'CBA11411', '中债AA+信用债财富1年指数', '财富1年'],
    '财富3年':    ['CBA11421.CS', 'CBA11421', '中债AA+信用债财富3年指数', '财富3年'],
    '财富5年':    ['CBA11431.CS', 'CBA11431', '中债AA+信用债财富5年指数', '财富5年'],
    '财富7年':    ['CBA11441.CS', 'CBA11441', '中债AA+信用债财富7年指数', '财富7年'],
    '财富10年':   ['CBA11451.CS', 'CBA11451', '中债AA+信用债财富10年指数', '财富10年'],
    '财富10年+':  ['CBA11461.CS', 'CBA11461', '中债AA+信用债财富10年以上指数', '财富10年以上', '财富10年+'],
    # ---- 收益率（EDB：中债估值中心）----
    '收益率3Y':   ['M1000561', 'S0059724', '中短期票据到期收益率(AA+):3年', '中短期票据到期收益率(AA+)3年'],
    '收益率5Y':   ['M1000563', 'S0059725', '中短期票据到期收益率(AA+):5年', '中短期票据到期收益率(AA+)5年'],
    '收益率7Y':   ['M1002753', 'S0167432', '中短期票据到期收益率(AA+):7年', '中短期票据到期收益率(AA+)7年'],
    '收益率10Y':  ['M1004359', '中短期票据到期收益率(AA+):10年', '中短期票据到期收益率(AA+)10年'],
    '国开7Y':     ['M1004269', '国开债到期收益率:7年', '国开债到期收益率7年'],
    '国开10Y':    ['M1004271', '国开债到期收益率:10年', '国开债到期收益率10年'],
    # ---- 可选：导出文件若已含派生列，可直接识别 ----
    '短端平均':   ['短端财富指数平均', '短端平均'],
    '长端平均':   ['长端财富指数平均', '长端平均'],
    '信用利差7Y': ['7YAA+信用利差', '信用利差7Y'],
    '信用利差10Y': ['10YAA+信用利差', '信用利差10Y'],
}

# 各表必需列（缺失则报错退出）
REQUIRED = {
    'wealth': ['财富1年', '财富3年', '财富5年', '财富7年', '财富10年', '财富10年+'],
    'curve':  ['收益率7Y', '国开7Y'],
}
# 各表可选列（缺失则置 NaN 并警告，不影响核心信号——策略仅依赖财富6列+收益率7Y+国开7Y）
OPTIONAL = {
    'wealth': ['短端平均', '长端平均'],
    'curve':  ['收益率3Y', '收益率5Y', '收益率10Y', '国开10Y', '信用利差7Y', '信用利差10Y'],
}


# ============================================================
# 工具函数
# ============================================================
def norm(s):
    """规范化字符串：全角括号转半角、去空格、小写，用于宽容匹配"""
    if not isinstance(s, str):
        return ''
    return (s.replace('（', '(').replace('）', ')')
             .replace(' ', '').replace('\u3000', '')
             .replace('\t', '').strip().lower())


def parse_date_series(s):
    """把一列解析成日期：支持 datetime / 字符串日期 / Excel 序列数。返回 (Series, 有效比例)"""
    if pd.api.types.is_datetime64_any_dtype(s):
        return s, float(s.notna().mean())
    # Excel 序列数（40000≈2009年，60000≈2064年）
    n = pd.to_numeric(s, errors='coerce')
    m = n.between(40000, 60000)
    if float(m.mean()) >= 0.6:
        p2 = pd.to_datetime(n.where(m), unit='D', origin='1899-12-30', errors='coerce')
        return p2, float(m.mean())
    # 字符串日期（健壮解析，绕开 pandas 3.0 推断 bug）
    p = to_datetime_robust(s)
    ok = p.notna() & p.dt.year.between(1990, 2100)
    return p.where(ok), float(ok.mean())


def to_num(s):
    """把一列转成数值：容忍千分位逗号/空白"""
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_numeric(s, errors='coerce')
    return pd.to_numeric(s.astype(str).str.replace(',', '', regex=False).str.strip(),
                         errors='coerce')


def detect_header_row(df_raw, max_scan=8):
    """在 header=None 的原始表中，找命中指标别名最多的行作为表头行"""
    best_row, best_hit = 0, -1
    for i in range(min(max_scan, len(df_raw))):
        vals = [norm(v) for v in df_raw.iloc[i].tolist()]
        hit = 0
        for aliases in ALIAS.values():
            if any(a in v for a in (norm(x) for x in aliases) for v in vals if v):
                hit += 1
        if hit > best_hit:
            best_row, best_hit = i, hit
    return best_row, best_hit


def match_columns(col_names):
    """把原始列名映射到标准列名。别名按长度降序尝试，一列只分配一次，避免
    '财富10年' 抢走 '财富10年以上' 这类子串冲突。"""
    rules = []
    for std, aliases in ALIAS.items():
        for a in aliases:
            rules.append((std, norm(a)))
    rules.sort(key=lambda r: -len(r[1]))

    assigned = {}
    used = set()
    for std, alias in rules:
        if std in assigned:
            continue
        for col in col_names:
            if col in used:
                continue
            if alias and alias in norm(str(col)):
                assigned[std] = col
                used.add(col)
                break
    return assigned, used


def _read_one_source(name, data_bytes, report):
    """读取一个文件（bytes），返回 [(sheet_label, DataFrame_headerNone)]"""
    frames = []
    lname = name.lower()
    if lname.endswith('.csv') or lname.endswith('.txt'):
        raw = None
        for enc in ('utf-8-sig', 'gb18030', 'utf-8'):
            try:
                raw = pd.read_csv(io.BytesIO(data_bytes), header=None, dtype=object, encoding=enc)
                break
            except Exception:
                continue
        if raw is None:
            report.append(f'  ⚠️ {name}: CSV 读取失败（编码问题）')
            return frames
        frames.append((name, raw))
    else:
        try:
            xl = pd.ExcelFile(io.BytesIO(data_bytes))
            for sn in xl.sheet_names:
                try:
                    frames.append((f'{name}[{sn}]', xl.parse(sn, header=None, dtype=object)))
                except Exception as e:
                    report.append(f'  ⚠️ {name}[{sn}]: sheet 读取失败 {e}')
        except Exception as e:
            report.append(f'  ⚠️ {name}: Excel 读取失败 {e}')
    return frames


def parse_sources(sources, report=None):
    """
    解析一批数据源。sources: [(文件名, bytes)]。
    返回 (wealth_df, curve_df, report_lines)。任一必需列缺失时抛 ValueError。
    """
    own_report = report is None
    report = report if report is not None else []
    # std列 -> (非空值计数, 日期Series, 值Series, 来源标签)
    pool = {}

    for name, data_bytes in sources:
        frames = _read_one_source(name, data_bytes, report)
        for label, raw in frames:
            if raw.empty:
                continue
            hdr_row, hit = detect_header_row(raw)
            if hit <= 0:
                report.append(f'  ⚠️ {label}: 未识别到指标表头（跳过）')
                continue
            header = raw.iloc[hdr_row].tolist()
            # NaN 列名占位，避免 pandas 重复列名问题
            header = [h if (isinstance(h, str) and h.strip()) else f'__col{j}'
                      for j, h in enumerate(header)]
            body = raw.iloc[hdr_row + 1:].reset_index(drop=True)
            body.columns = header
            # 去掉整行全空的行
            body = body.dropna(how='all').reset_index(drop=True)
            if body.empty:
                continue

            assigned, used = match_columns(header)
            if not assigned:
                report.append(f'  ⚠️ {label}: 表头命中但无指标列匹配（跳过）')
                continue

            # 日期列：在未占用的列中选解析得分最高者
            best_date, best_score, best_col = None, 0.0, None
            for col in header:
                if col in used:
                    continue
                d, sc = parse_date_series(body[col])
                if sc > best_score:
                    best_date, best_score, best_col = d, sc, col
            if best_date is None or best_score < 0.5:
                report.append(f'  ⚠️ {label}: 未找到有效日期列（跳过）')
                continue

            report.append(f'  ✔ {label}: 表头第{hdr_row + 1}行, 匹配 {len(assigned)} 个指标, '
                          f'日期列「{best_col}」({best_score:.0%})')
            for std, col in assigned.items():
                vals = to_num(body[col])
                cnt = int(vals.notna().sum())
                if cnt == 0:
                    continue
                cand = (cnt, best_date, vals, label)
                if std not in pool or cnt > pool[std][0][0]:
                    pool.setdefault(std, []).insert(0, cand)
                else:
                    pool[std].append(cand)

    report.append('')
    report.append('【指标匹配结果】')
    matched = {}
    for std in ALIAS:
        if std in pool:
            cnt, dates, vals, src = pool[std][0]
            matched[std] = pd.Series(vals.values, index=pd.DatetimeIndex(dates.values), name=std)
            matched[std] = matched[std].dropna()
            report.append(f'  ✔ {std:<8} ← {src}（{cnt} 条）')
        else:
            tag = '必需' if std in REQUIRED['wealth'] + REQUIRED['curve'] else '可选'
            report.append(f'  ✘ {std:<8} 未找到（{tag}）')

    # ---------- 构造 wealth_df ----------
    missing_w = [c for c in REQUIRED['wealth'] if c not in matched]
    if missing_w:
        raise ValueError(f'财富指数必需列缺失: {missing_w}。'
                         f'请检查导出文件是否包含 CBA11411~CBA11461 六个指数的收盘价序列。')

    wealth = pd.DataFrame({c: matched[c] for c in REQUIRED['wealth']})
    if '短端平均' in matched:
        wealth['短端平均'] = matched['短端平均']
    else:
        wealth['短端平均'] = wealth[['财富1年', '财富3年', '财富5年']].mean(axis=1)
    if '长端平均' in matched:
        wealth['长端平均'] = matched['长端平均']
    else:
        wealth['长端平均'] = wealth[['财富7年', '财富10年', '财富10年+']].mean(axis=1)
    wealth = wealth.dropna(subset=REQUIRED['wealth'], how='any').sort_index()
    wealth = wealth[~wealth.index.duplicated(keep='last')]
    wealth = wealth.reset_index().rename(columns={'index': '日期'})

    # ---------- 构造 curve_df ----------
    if '收益率7Y' not in matched or '国开7Y' not in matched:
        if '信用利差7Y' not in matched:
            raise ValueError('收益率曲线必需列缺失: 需要「收益率7Y + 国开7Y」'
                             '（或至少含「7YAA+信用利差」列）。')
        # 兜底：只有利差列。单位启发式：中位数 < 5 视为 %，×100 转 bp
        spr = matched['信用利差7Y'].copy()
        med = float(np.nanmedian(spr.values)) if len(spr) else 0
        unit = '%' if 0 < med < 5 else 'bp'
        if unit == '%':
            spr = spr * 100
        report.append(f'  ℹ️ 缺收益率/国开列，已用导入的信用利差7Y（识别单位: {unit}）')
        curve = pd.DataFrame({'收益率7Y': np.nan, '国开7Y': np.nan, '信用利差7Y': spr})
        for c in ['收益率3Y', '收益率5Y', '收益率10Y', '国开10Y', '信用利差10Y']:
            curve[c] = matched.get(c, np.nan)
        curve = curve.dropna(subset=['信用利差7Y']).sort_index()
        curve = curve[~curve.index.duplicated(keep='last')]
        curve = curve.reset_index().rename(columns={'index': '日期'})
        report.append('')
        report.append('【⚠️ 警告】缺少 7Y收益率/国开7Y，回测的票息与资本利得将无法计算，'
                      '请在 Wind 中补充导出「中债中短期票据到期收益率(AA+):7年」与'
                      '「中债国开债到期收益率:7年」。')
    else:
        curve = pd.DataFrame({'收益率7Y': matched['收益率7Y'], '国开7Y': matched['国开7Y']})
        for c in ['收益率3Y', '收益率5Y', '收益率10Y', '国开10Y']:
            curve[c] = matched.get(c, np.nan)
        # 信用利差一律按标准口径重算（bp），保证与原策略一致
        curve['信用利差7Y'] = (curve['收益率7Y'] - curve['国开7Y']) * 100
        curve['信用利差10Y'] = ((curve['收益率10Y'] - curve['国开10Y']) * 100
                                if '收益率10Y' in matched and '国开10Y' in matched else np.nan)
        curve = curve.dropna(subset=['收益率7Y', '国开7Y']).sort_index()
        curve = curve[~curve.index.duplicated(keep='last')]
        curve = curve.reset_index().rename(columns={'index': '日期'})

    report.append('')
    if wealth.empty or curve.empty:
        raise ValueError('解析后无有效数据行，请检查导出文件内容。')
    report.append(f'【结果】')
    report.append(f'  财富指数表: {len(wealth)} 行, '
                  f'{wealth["日期"].min():%Y-%m-%d} ~ {wealth["日期"].max():%Y-%m-%d}')
    report.append(f'  收益率曲线: {len(curve)} 行, '
                  f'{curve["日期"].min():%Y-%m-%d} ~ {curve["日期"].max():%Y-%m-%d}')
    if own_report:
        print('\n'.join(report))
    return wealth, curve, report


def parse_wind_export_bytes(items, report=None):
    """供 app.py 调用：items = [(文件名, bytes)]"""
    return parse_sources(items, report=report)


def collect_files(paths):
    if paths:
        files = []
        for p in paths:
            if os.path.isdir(p):
                files.extend(sorted(glob.glob(os.path.join(p, '*.xlsx'))
                                    + glob.glob(os.path.join(p, '*.xls'))
                                    + glob.glob(os.path.join(p, '*.csv'))))
            else:
                files.append(p)
        return files
    if os.path.isdir(RAW_DIR):
        return sorted(glob.glob(os.path.join(RAW_DIR, '*.xlsx'))
                      + glob.glob(os.path.join(RAW_DIR, '*.xls'))
                      + glob.glob(os.path.join(RAW_DIR, '*.csv')))
    return []


def write_cache(wealth_df, curve_df):
    os.makedirs(CACHE_DIR, exist_ok=True)
    w_path = os.path.join(CACHE_DIR, 'wealth.csv')
    c_path = os.path.join(CACHE_DIR, 'curve.csv')
    wealth_df.to_csv(w_path, index=False, encoding='utf-8-sig')
    curve_df.to_csv(c_path, index=False, encoding='utf-8-sig')
    return w_path, c_path


# ============================================================
# R2026xx.xlsx 专用解析（用户指定的日常取数文件）
#   - sheet1: 收益率曲线，带日期列（第3行起，倒序，第0列日期，1~6列收益率）
#   - Sheet2: 财富指数，仅 6 列数值、无日期列（按交易日正序，缺值日跳过）
#   - Sheet3: 代码清单/派生字段说明
# 日期对齐：用原版模板数据的财富指数 6 列整行数值精确匹配锚定历史日期，
#          尾部新增行按 sheet1 交易日历顺延；再统一截断到前一交易日。
# ============================================================
WEALTH_COLS = ['财富1年', '财富3年', '财富5年', '财富7年', '财富10年', '财富10年+']
CURVE_COLS = ['收益率3Y', '收益率5Y', '收益率7Y', '收益率10Y', '国开7Y', '国开10Y']


def is_r2026_format(path):
    """判断是否为 R2026 专用格式：含 sheet1 + Sheet2，且 sheet1 首格为 'Wind'"""
    try:
        xl = pd.ExcelFile(path)
        names = [str(s).lower() for s in xl.sheet_names]
        if 'sheet1' not in names or 'sheet2' not in names:
            return False
        s1 = xl.parse('sheet1', header=None, nrows=1)
        return str(s1.iloc[0, 0]).strip().upper() == 'WIND'
    except Exception:
        return False


def parse_r2026(path, end_date=None, anchor_path=None, report=None):
    """
    解析 R2026xx.xlsx 专用格式，返回 (wealth_df, curve_df, report_lines)。
    end_date 默认取前一交易日（wind_data.last_trading_day）。
    """
    import wind_data as wd
    report = report if report is not None else []
    if end_date is None:
        end_date = wd.last_trading_day(w=None)
    end_dt = pd.Timestamp(end_date)

    # ---------- sheet1: 收益率曲线 ----------
    s1 = pd.read_excel(path, sheet_name='sheet1', header=None)
    c = s1.iloc[2:].copy()
    c['日期'] = pd.to_datetime(c[0], errors='coerce')
    curve = c[['日期'] + [1, 2, 3, 4, 5, 6]].copy()
    curve.columns = ['日期'] + CURVE_COLS
    for col in CURVE_COLS:
        curve[col] = to_num(curve[col])
    curve = curve.dropna(subset=['日期']).sort_values('日期').reset_index(drop=True)
    curve = curve[curve['日期'] <= end_dt].dropna(subset=['收益率7Y', '国开7Y']).reset_index(drop=True)
    curve['信用利差7Y'] = (curve['收益率7Y'] - curve['国开7Y']) * 100
    curve['信用利差10Y'] = (curve['收益率10Y'] - curve['国开10Y']) * 100
    curve = curve[['日期'] + CURVE_COLS + ['信用利差7Y', '信用利差10Y']]

    # ---------- 交易日历（sheet1 全量日期，不受截断影响）----------
    cal = pd.to_datetime(s1.iloc[2:, 0], errors='coerce').dropna().sort_values().reset_index(drop=True)
    cal_pos = {d: i for i, d in enumerate(cal)}

    # ---------- Sheet2: 财富指数（无日期，需对齐）----------
    s2 = pd.read_excel(path, sheet_name='Sheet2', header=None)
    w = s2.iloc[:, :6].copy()
    w.columns = WEALTH_COLS
    for col in WEALTH_COLS:
        w[col] = to_num(w[col])
    w = w.dropna(how='all').reset_index(drop=True)
    # 相邻完全重复行去重（Wind 导出末行可能重复拖拽；同一财富指数值不会对应两个交易日）
    dup_mask = w[WEALTH_COLS].round(4).eq(w[WEALTH_COLS].round(4).shift()).all(axis=1)
    if dup_mask.any():
        report.append(f'  ⚠️ Sheet2 发现 {int(dup_mask.sum())} 行相邻重复值（导出末行重复），已去重')
        w = w[~dup_mask].reset_index(drop=True)

    # 锚点：原版模板数据的财富指数 6 列整行数值 -> 日期
    if anchor_path is None:
        anchor_path = os.path.join(RAW_DIR, '原版模板数据.xlsx')
    anchor = pd.read_excel(anchor_path, sheet_name='财富指数—趋势', header=None)
    anchor = anchor.iloc[2:].copy()
    anchor['日期'] = pd.to_datetime(anchor[0], errors='coerce')
    anchor_map = {}
    for _, r in anchor.iterrows():
        key = tuple(round(float(r[j]), 4) for j in range(1, 7))
        anchor_map[key] = r['日期']

    positions = []
    unmatched = []
    for i in range(len(w)):
        key = tuple(round(float(w.iloc[i, j]), 4) for j in range(6))
        d = anchor_map.get(key)
        if d is not None and d in cal_pos:
            positions.append(cal_pos[d])
        else:
            positions.append(None)
            unmatched.append(i)
    # 未匹配行必须全部在尾部，按交易日历顺延补日期
    tail_start = len(w) - len(unmatched)
    if unmatched and unmatched != list(range(tail_start, len(w))):
        raise ValueError('Sheet2 财富指数中间存在无法匹配日期的行，'
                         '请导出时保留日期列，或联系维护者更新锚点。')
    last_pos = max(p for p in positions if p is not None)
    for i in unmatched:
        last_pos += 1
        positions[i] = last_pos
    if any(positions[i] >= positions[i + 1] for i in range(len(positions) - 1)):
        raise ValueError('Sheet2 日期对齐校验失败（位置非严格递增）。')
    w['日期'] = [cal[p] for p in positions]

    w = w.sort_values('日期').reset_index(drop=True)
    w = w[w['日期'] <= end_dt].dropna(subset=WEALTH_COLS, how='any').reset_index(drop=True)
    w['短端平均'] = w[['财富1年', '财富3年', '财富5年']].mean(axis=1)
    w['长端平均'] = w[['财富7年', '财富10年', '财富10年+']].mean(axis=1)
    w = w[['日期'] + WEALTH_COLS + ['短端平均', '长端平均']]

    report.append(f'  ✔ 专用格式 R2026: sheet1 收益率 + Sheet2 财富指数（按原版数值锚定日期 + 尾部交易日历顺延）')
    report.append(f'  ✔ 截止日（前一交易日）: {end_dt:%Y-%m-%d}')
    report.append(f'【结果】')
    report.append(f'  财富指数表: {len(w)} 行, {w["日期"].min():%Y-%m-%d} ~ {w["日期"].max():%Y-%m-%d}')
    report.append(f'  收益率曲线: {len(curve)} 行, {curve["日期"].min():%Y-%m-%d} ~ {curve["日期"].max():%Y-%m-%d}')
    return w, curve, report


def find_r2026_file(paths):
    """在显式路径或项目根目录查找 R2026xx.xlsx（取修改时间最新的一个）"""
    cands = []
    for p in paths:
        if os.path.isfile(p) and is_r2026_format(p):
            cands.append(p)
    if not cands:
        cands = [os.path.join(BASE_DIR, f) for f in os.listdir(BASE_DIR)
                 if f.lower().startswith('r20') and f.lower().endswith('.xlsx')
                 and is_r2026_format(os.path.join(BASE_DIR, f))]
    if cands:
        return max(cands, key=os.path.getmtime)
    return None


def main():
    r2026 = find_r2026_file(sys.argv[1:])
    if r2026:
        print('=== R2026 专用数据整理 ===')
        print(f'数据源: {r2026}')
        report = []
        try:
            wealth, curve, _ = parse_r2026(r2026, report=report)
        except ValueError as e:
            print('\n'.join(report))
            print(f'\n❌ 解析失败: {e}')
            sys.exit(1)
        w_path, c_path = write_cache(wealth, curve)
        print('\n'.join(report))
        print(f'\n✅ 已写入缓存: {w_path}')
        print(f'              {c_path}')
        print('现在启动/刷新应用即可: streamlit run app.py （页面会自动读取缓存）')
        return

    files = collect_files(sys.argv[1:])
    if not files:
        print(f'未找到数据文件。请把 Wind 导出的 Excel/CSV 放入 {RAW_DIR} 目录，')
        print('或直接指定文件: python prepare_data.py 你的文件.xlsx')
        sys.exit(1)

    print('=== Wind 导出数据整理 ===')
    print(f'输入文件 {len(files)} 个:')
    sources = []
    for f in files:
        print(f'  - {f}')
        with open(f, 'rb') as fh:
            sources.append((os.path.basename(f), fh.read()))

    report = []
    try:
        wealth, curve, _ = parse_sources(sources, report)
    except ValueError as e:
        print('\n'.join(report))
        print(f'\n❌ 解析失败: {e}')
        sys.exit(1)

    w_path, c_path = write_cache(wealth, curve)
    print('\n'.join(report))
    print(f'\n✅ 已写入缓存: {w_path}')
    print(f'              {c_path}')
    print('现在启动/刷新应用即可: streamlit run app.py （页面会自动读取缓存）')


if __name__ == '__main__':
    main()
