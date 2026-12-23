# -*- coding: utf-8 -*-
"""
Wind 数据获取层

职责：
  1. 定义 Wind 代码 → 原网页字段 的映射关系（Wind 字段映射表）
  2. 从 Wind 拉取数据（WindPy 优先），并构造与原网页完全一致的 DataFrame 结构
  3. 本地 CSV 缓存（离线可用 / 加速）
  4. 原 Excel 文件兼容（向后兼容旧数据文件）

数据源说明（与原网页 Excel 内嵌的 Wind 代码一致）：
  - 财富指数：中债 AA+ 信用债财富指数（6 个期限档），Wind 指数代码 CBA114xx.CS
  - 收益率曲线：中债估值中心 EDB 指标（中债中短期票据 AA+ 收益率 3/5/7/10Y + 国开债 7/10Y）
"""

import io
import os
import time

import pandas as pd

# ============================================================
# Wind 字段映射表（核心）
# ============================================================
WIND_MAPPING = {
    # ---- 财富指数—趋势 sheet（中债 AA+ 信用债财富指数）----
    'wealth': {
        '财富1年':  'CBA11411.CS',   # 中债AA+信用债财富1年指数
        '财富3年':  'CBA11421.CS',   # 中债AA+信用债财富3年指数
        '财富5年':  'CBA11431.CS',   # 中债AA+信用债财富5年指数
        '财富7年':  'CBA11441.CS',   # 中债AA+信用债财富7年指数
        '财富10年': 'CBA11451.CS',   # 中债AA+信用债财富10年指数
        '财富10年+': 'CBA11461.CS',  # 中债AA+信用债财富10年以上指数
    },
    # ---- 信用曲线—价格 sheet（中债估值中心 EDB 指标，单位 %）----
    # 说明：中债收益率曲线这类指标在 Wind EDB 中存在 M 前缀 / S 前缀两套编号，
    #       指向同一数据源（中债估值中心），数值一致。M 系列覆盖全部期限（含 10Y、国开），
    #       故统一采用 M 系列。若公司内部固定使用 S 系列，可将下方代码替换为注释中的备用码：
    #         AA+ 3Y 备用 S0059724 | AA+ 5Y 备用 S0059725 | AA+ 7Y 备用 S0167432
    'yields': {
        '收益率3Y':  'M1000561',   # 中债中短期票据到期收益率(AA+):3年
        '收益率5Y':  'M1000563',   # 中债中短期票据到期收益率(AA+):5年
        '收益率7Y':  'M1002753',   # 中债中短期票据到期收益率(AA+):7年
        '收益率10Y': 'M1004359',   # 中债中短期票据到期收益率(AA+):10年
        '国开7Y':    'M1004269',   # 中债国开债到期收益率:7年
        '国开10Y':   'M1004271',   # 中债国开债到期收益率:10年
    },
}

# 财富指数固定字段顺序（与原 Excel 列序一致）
WEALTH_COLUMNS = ['日期', '财富1年', '财富3年', '财富5年', '财富7年', '财富10年', '财富10年+', '短端平均', '长端平均']
CURVE_COLUMNS = ['日期', '收益率3Y', '收益率5Y', '收益率7Y', '收益率10Y', '国开7Y', '国开10Y', '信用利差7Y', '信用利差10Y']

# 本地缓存目录/文件
CACHE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'cache')
CACHE_WEALTH = os.path.join(CACHE_DIR, 'wealth.csv')
CACHE_CURVE = os.path.join(CACHE_DIR, 'curve.csv')

# ============================================================
# GitHub 数据源（Streamlit Cloud 部署时使用）
# 部署前把下面的地址改成你的仓库 raw 地址，例如：
#   "https://raw.githubusercontent.com/<用户名>/<仓库名>/main"
# 也可通过环境变量 GITHUB_RAW_BASE 覆盖。
# ============================================================
GITHUB_RAW_BASE = os.environ.get("GITHUB_RAW_BASE", "")


def to_datetime_robust(col):
    """健壮的日期解析。
    pandas 3.0.x 的 to_datetime 在无 format 时会对字符串列触发推断 bug
    （TypeError: '_result' object is not iterable），故按常见格式显式尝试，
    最后以 format='mixed' 逐元素解析兜底。"""
    if pd.api.types.is_datetime64_any_dtype(col):
        return col
    for fmt in ('%Y-%m-%d', '%Y/%m/%d', '%Y%m%d', '%Y-%m-%d %H:%M:%S'):
        try:
            r = pd.to_datetime(col, format=fmt, errors='coerce')
            if float(r.notna().mean()) > 0.6:
                return r
        except Exception:
            continue
    for kw in ({'format': 'mixed'}, {}):
        try:
            return pd.to_datetime(col, errors='coerce', **kw)
        except Exception:
            continue
    return pd.Series(pd.NaT, index=col.index, dtype='datetime64[ns]')


# ============================================================
# WindPy 取数
# ============================================================
def _get_windpy():
    """尝试导入并启动 WindPy，失败返回 None"""
    try:
        from WindPy import w
        if not w.isconnected():
            w.start()
        if not w.isconnected():
            return None
        return w
    except Exception:
        return None


def last_trading_day(w=None):
    """返回前一个交易日（T-1）。
    优先用 WindPy 交易日历（可正确处理节假日），连接失败时回退为「上一个工作日」。
    """
    if w is not None:
        today = pd.Timestamp.today().strftime('%Y-%m-%d')
        try:
            r = w.tdaysoffset(-1, today, "")
            if getattr(r, 'ErrorCode', -1) == 0 and r.Data and r.Data[0]:
                d = r.Data[0][0]
                if hasattr(d, 'strftime'):
                    return d.strftime('%Y-%m-%d')
                return str(d)[:10]
        except Exception:
            pass
    d = pd.Timestamp.today().normalize() - pd.Timedelta(days=1)
    while d.weekday() >= 5:
        d -= pd.Timedelta(days=1)
    return d.strftime('%Y-%m-%d')


def fetch_from_wind(begin_date="2022-01-01", end_date=None):
    """
    从 Wind 拉取数据并构造 wealth_df / curve_df。
    返回 (wealth_df, curve_df, meta)，meta 含数据来源/更新时间等信息。
    失败抛异常。
    """
    w = _get_windpy()
    if w is None:
        raise RuntimeError("WindPy 未连接：请确保本机已安装并登录 Wind 金融终端，且已安装 WindPy Python 接口")

    # 数据默认更新到「前一个交易日」（当日盘中数据不完整，收盘后才更新）
    if end_date is None:
        end_date = last_trading_day(w)

    # ---- 财富指数：6 个指数日频收盘价 ----
    wealth_codes = list(WIND_MAPPING['wealth'].values())
    wealth_code_str = ",".join(wealth_codes)
    wsd = w.wsd(wealth_code_str, "close", begin_date, end_date, "")
    if wsd.ErrorCode != 0:
        raise RuntimeError(f"Wind 财富指数取数失败: {wsd.ErrorCode} {wsd.Data}")

    # wsd.Data: list[list]，每行对应一个指数的序列（与输入顺序一致）；wsd.Times: 日期序列
    wealth_df = pd.DataFrame({'日期': pd.to_datetime(wsd.Times)})
    for col, data_row in zip(WEALTH_COLUMNS[1:7], wsd.Data):
        wealth_df[col] = data_row
    # 短端 = (1Y+3Y+5Y)/3，长端 = (7Y+10Y+10Y+)/3（与原 Excel 口径一致）
    wealth_df['短端平均'] = wealth_df[['财富1年', '财富3年', '财富5年']].mean(axis=1)
    wealth_df['长端平均'] = wealth_df[['财富7年', '财富10年', '财富10年+']].mean(axis=1)
    wealth_df = wealth_df[WEALTH_COLUMNS].astype({c: float for c in WEALTH_COLUMNS[1:]}, errors='ignore')
    wealth_df = wealth_df.dropna(subset=['财富1年']).reset_index(drop=True)

    # ---- 收益率曲线：6 个 EDB 指标 ----
    yield_codes = list(WIND_MAPPING['yields'].values())
    edb = w.edb(",".join(yield_codes), begin_date, end_date, "Fill=Previous")
    if edb.ErrorCode != 0:
        raise RuntimeError(f"Wind 收益率曲线取数失败: {edb.ErrorCode} {edb.Data}")

    curve_df = pd.DataFrame({'日期': pd.to_datetime(edb.Times)})
    for col, data_row in zip(['收益率3Y', '收益率5Y', '收益率7Y', '收益率10Y', '国开7Y', '国开10Y'], edb.Data):
        curve_df[col] = data_row
    # 信用利差(bp) = (AA+ 收益率 - 国开收益率) × 100
    curve_df['信用利差7Y'] = (curve_df['收益率7Y'] - curve_df['国开7Y']) * 100
    curve_df['信用利差10Y'] = (curve_df['收益率10Y'] - curve_df['国开10Y']) * 100
    curve_df = curve_df[CURVE_COLUMNS].astype({c: float for c in CURVE_COLUMNS[1:]}, errors='ignore')
    curve_df = curve_df.dropna(subset=['收益率7Y']).reset_index(drop=True)

    # 对齐两个表到公共日期（inner join）
    common = pd.merge(wealth_df[['日期']], curve_df[['日期']], on='日期', how='inner')
    wealth_df = wealth_df[wealth_df['日期'].isin(common['日期'])].reset_index(drop=True)
    curve_df = curve_df[curve_df['日期'].isin(common['日期'])].reset_index(drop=True)

    meta = {
        '来源': 'Wind 实时获取',
        '更新日期': curve_df['日期'].max().strftime('%Y-%m-%d'),
        '财富指数条数': len(wealth_df),
        '收益率条数': len(curve_df),
        '取数时间': time.strftime('%Y-%m-%d %H:%M:%S'),
    }
    return wealth_df, curve_df, meta


# ============================================================
# 本地缓存
# ============================================================
def save_cache(wealth_df, curve_df):
    try:
        os.makedirs(CACHE_DIR, exist_ok=True)
        wealth_df.to_csv(CACHE_WEALTH, index=False)
        curve_df.to_csv(CACHE_CURVE, index=False)
        return True
    except Exception:
        return False


def load_cache():
    """读取本地缓存，返回 (wealth_df, curve_df, meta) 或 None"""
    if not (os.path.exists(CACHE_WEALTH) and os.path.exists(CACHE_CURVE)):
        return None
    try:
        wealth_df = pd.read_csv(CACHE_WEALTH)
        curve_df = pd.read_csv(CACHE_CURVE)
        # 显式解析日期（兼容不同 pandas 版本的 parse_dates 行为差异）
        for df in (wealth_df, curve_df):
            df['日期'] = to_datetime_robust(df['日期'])
        wealth_df = wealth_df.dropna(subset=['日期']).sort_values('日期').reset_index(drop=True)
        curve_df = curve_df.dropna(subset=['日期']).sort_values('日期').reset_index(drop=True)
        meta = {
            '来源': '本地缓存',
            '更新日期': curve_df['日期'].max().strftime('%Y-%m-%d'),
            '财富指数条数': len(wealth_df),
            '收益率条数': len(curve_df),
            '取数时间': time.strftime('%Y-%m-%d %H:%M:%S'),
        }
        return wealth_df, curve_df, meta
    except Exception:
        return None


def cache_mtime_str():
    if not (os.path.exists(CACHE_WEALTH) and os.path.exists(CACHE_CURVE)):
        return '无缓存'
    m = max(os.path.getmtime(CACHE_WEALTH), os.path.getmtime(CACHE_CURVE))
    return time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(m))


# ============================================================
# GitHub 数据源（Streamlit Cloud 部署）
# ============================================================
def fetch_from_github(raw_base=None):
    """从 GitHub 仓库 raw 地址读取 cache/wealth.csv 与 cache/curve.csv。
    用于 Streamlit Cloud 部署：数据更新只需 push 这两个 CSV 到 GitHub，
    应用下次刷新即可读到新数据，无需重新部署。返回 (wealth_df, curve_df, meta) 或 None。
    """
    base = (raw_base or GITHUB_RAW_BASE).strip().rstrip('/')
    if not base:
        return None
    try:
        import requests
        wealth_url = f"{base}/cache/wealth.csv"
        curve_url = f"{base}/cache/curve.csv"
        r1 = requests.get(wealth_url, timeout=15)
        r1.raise_for_status()
        r2 = requests.get(curve_url, timeout=15)
        r2.raise_for_status()
        wealth_df = pd.read_csv(io.StringIO(r1.text))
        curve_df = pd.read_csv(io.StringIO(r2.text))
        for df in (wealth_df, curve_df):
            df['日期'] = to_datetime_robust(df['日期'])
        wealth_df = wealth_df.dropna(subset=['日期']).sort_values('日期').reset_index(drop=True)
        curve_df = curve_df.dropna(subset=['日期']).sort_values('日期').reset_index(drop=True)
        meta = {
            '来源': 'GitHub 仓库数据',
            '更新日期': curve_df['日期'].max().strftime('%Y-%m-%d'),
            '财富指数条数': len(wealth_df),
            '收益率条数': len(curve_df),
            '取数时间': time.strftime('%Y-%m-%d %H:%M:%S'),
        }
        return wealth_df, curve_df, meta
    except Exception:
        return None


# ============================================================
# 原 Excel 兼容（向后兼容旧数据文件）
# ============================================================
def load_excel_to_dfs(excel_bytes):
    """读取原 Excel，返回 (wealth_df, curve_df)。列名已规范化为标准结构。"""
    from io import BytesIO
    w_raw = pd.read_excel(BytesIO(excel_bytes), sheet_name='财富指数—趋势', header=None)
    wealth_df = pd.DataFrame({
        '日期': pd.to_datetime(w_raw.iloc[2:, 0].values),
        '财富1年': w_raw.iloc[2:, 1].astype(float).values,
        '财富3年': w_raw.iloc[2:, 2].astype(float).values,
        '财富5年': w_raw.iloc[2:, 3].astype(float).values,
        '财富7年': w_raw.iloc[2:, 4].astype(float).values,
        '财富10年': w_raw.iloc[2:, 5].astype(float).values,
        '财富10年+': w_raw.iloc[2:, 6].astype(float).values,
        '短端平均': w_raw.iloc[2:, 7].astype(float).values,
        '长端平均': w_raw.iloc[2:, 8].astype(float).values,
    })
    c_raw = pd.read_excel(BytesIO(excel_bytes), sheet_name='信用曲线—价格', header=None)
    curve_df = pd.DataFrame({
        '日期': pd.to_datetime(c_raw.iloc[2:, 0].values),
        '收益率3Y': c_raw.iloc[2:, 1].astype(float).values,
        '收益率5Y': c_raw.iloc[2:, 2].astype(float).values,
        '收益率7Y': c_raw.iloc[2:, 3].astype(float).values,
        '收益率10Y': c_raw.iloc[2:, 4].astype(float).values,
        '国开7Y': c_raw.iloc[2:, 5].astype(float).values,
        '国开10Y': c_raw.iloc[2:, 6].astype(float).values,
        '信用利差7Y': c_raw.iloc[2:, 7].astype(float).values,
        '信用利差10Y': c_raw.iloc[2:, 8].astype(float).values,
    })
    return wealth_df, curve_df
