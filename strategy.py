# -*- coding: utf-8 -*-
"""
策略计算核心模块（与原网页 server.py / app.py 逻辑完全一致）

本模块只负责「计算」，不负责「取数」与「展示」。
数据来源由 wind_data.py 注入，UI 由 app.py 呈现。

指标口径速览：
  - RRG 趋势维度：
      比值     = 长端平均财富指数 / 短端平均财富指数
      比值MA   = 比值的 ratio_ma 日移动平均（默认 42）
      X轴      = (比值 - 比值MA) / 比值MA × 100      —— 相对强度
      X轴N日MA = X轴 的 x_ma 日移动平均（默认 21）     —— 趋势方向判据
      Y轴      = X轴 - X轴.shift(momentum_days-1)    —— 动量（默认 14 日）
      四象限   = 由 X轴/Y轴 正负号划分：领先/减弱/改善/滞后
  - 价格维度（基于 7Y AA+ 收益率 + 7Y AA+ 信用利差）：
      布林带位置   = (值 - 下轨) / (上轨 - 下轨) × 100
      收益率分位数 = PERCENTRANK.EXC(收益率7Y, 252)
      利差分位数   = PERCENTRANK.EXC(信用利差7Y, 252)
      综合分位数   = (收益率分位数 + 利差分位数) / 2
      价格区间     = 便宜(>=55%) / 中性(15~55%) / 贵(<15%)
  - 信号（确认期 confirm_days，默认 3）：
      买入：四象限 改善→领先 且 价格∈{便宜,中性,待定} 且 空仓
      卖出1：四象限 减弱→滞后 且 持仓
      卖出2：趋势方向 上升→下降 且 持仓
  - 回测（无未来函数）：
      票息日收益 = 收益率7Y/100 × 实际自然日天数 / 365
      资本利得   = -修正久期 × Δ收益率7Y / 100
      日总收益   = 票息 + 资本利得
      策略日收益 = 昨日持仓状态决定今日是否享受收益（shift(1)）
"""

import pandas as pd
import numpy as np


def calc_modified_duration(yield_rate, years=7, freq=1):
    """计算平价债券的修正久期（麦考利久期 / (1+y)）"""
    y = yield_rate / 100 / freq
    n = years * freq
    if y == 0:
        return years
    macaulay = (1 + y) / y * (1 - 1 / (1 + y) ** n)
    return macaulay / (1 + y)


class StrategyCalculator:
    """核心策略计算类（逻辑与原网页完全一致）"""

    def __init__(self, wealth_df=None, curve_df=None, excel_bytes=None):
        """
        三种初始化方式（任选其一）：
          - wealth_df / curve_df ：直接注入已构造好的 DataFrame（Wind 取数后）
          - excel_bytes           ：读取原 Excel 文件（向后兼容）
        """
        self.wealth_df = None
        self.curve_df = None
        self.rrg_df = None
        self.price_df = None
        self.signal_df = None

        if wealth_df is not None and curve_df is not None:
            self.wealth_df = wealth_df
            self.curve_df = curve_df
        elif excel_bytes is not None:
            self.load_excel(excel_bytes)
        else:
            raise ValueError("需提供 wealth_df/curve_df 或 excel_bytes")

    # ---------- 原始 Excel 读取（向后兼容原数据文件） ----------
    def load_excel(self, excel_bytes):
        from io import BytesIO
        w_raw = pd.read_excel(BytesIO(excel_bytes), sheet_name='财富指数—趋势', header=None)
        self.wealth_df = pd.DataFrame({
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
        self.curve_df = pd.DataFrame({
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

    # ---------- RRG 趋势维度 ----------
    def calculate_rrg(self, ratio_ma=42, x_ma=21, momentum_days=14):
        df = self.wealth_df.copy()
        df['比值'] = df['长端平均'] / df['短端平均']
        df['比值MA'] = df['比值'].rolling(window=ratio_ma, min_periods=ratio_ma).mean()
        df['X轴'] = (df['比值'] - df['比值MA']) / df['比值MA'] * 100
        df[f'X轴{x_ma}日MA'] = df['X轴'].rolling(window=x_ma, min_periods=x_ma).mean()
        df['趋势方向'] = '下降'
        df.loc[df[f'X轴{x_ma}日MA'] > 0, '趋势方向'] = '上升'
        df.loc[df[f'X轴{x_ma}日MA'].isna(), '趋势方向'] = np.nan
        shift_days = max(1, momentum_days - 1)
        df['Y轴'] = df['X轴'] - df['X轴'].shift(shift_days)

        conditions = [
            (df['X轴'] > 0) & (df['Y轴'] > 0),
            (df['X轴'] > 0) & (df['Y轴'] <= 0),
            (df['X轴'] <= 0) & (df['Y轴'] > 0),
            (df['X轴'] <= 0) & (df['Y轴'] <= 0),
        ]
        df['四象限'] = '待定'
        df.loc[conditions[0], '四象限'] = '领先'
        df.loc[conditions[1], '四象限'] = '减弱'
        df.loc[conditions[2], '四象限'] = '改善'
        df.loc[conditions[3], '四象限'] = '滞后'
        df.loc[df[f'X轴{x_ma}日MA'].isna(), '四象限'] = np.nan
        self.rrg_df = df
        return df

    # ---------- 价格维度 ----------
    def calculate_price(self, bollinger_ma=60, bollinger_std=2.0,
                        percentile_window=252, cheap_threshold=0.55, expensive_threshold=0.15):
        df = self.curve_df.copy()

        # 收益率布林带
        df['收益率MA'] = df['收益率7Y'].rolling(window=bollinger_ma, min_periods=bollinger_ma).mean()
        df['收益率STD'] = df['收益率7Y'].rolling(window=bollinger_ma, min_periods=bollinger_ma).std()
        df['收益率上轨'] = df['收益率MA'] + bollinger_std * df['收益率STD']
        df['收益率下轨'] = df['收益率MA'] - bollinger_std * df['收益率STD']
        bw = df['收益率上轨'] - df['收益率下轨']
        df['收益率布林带位置'] = np.where(bw != 0, (df['收益率7Y'] - df['收益率下轨']) / bw * 100, np.nan)

        # 信用利差布林带
        df['利差MA'] = df['信用利差7Y'].rolling(window=bollinger_ma, min_periods=bollinger_ma).mean()
        df['利差STD'] = df['信用利差7Y'].rolling(window=bollinger_ma, min_periods=bollinger_ma).std()
        df['利差上轨'] = df['利差MA'] + bollinger_std * df['利差STD']
        df['利差下轨'] = df['利差MA'] - bollinger_std * df['利差STD']
        bw2 = df['利差上轨'] - df['利差下轨']
        df['利差布林带位置'] = np.where(bw2 != 0, (df['信用利差7Y'] - df['利差下轨']) / bw2 * 100, np.nan)
        df['布林带平均位置'] = (df['收益率布林带位置'] + df['利差布林带位置']) / 2

        # PERCENTRANK.EXC
        df['收益率分位数'] = self._percentrank_exc(df['收益率7Y'], percentile_window)
        df['利差分位数'] = self._percentrank_exc(df['信用利差7Y'], percentile_window)
        df['综合分位数'] = (df['收益率分位数'] + df['利差分位数']) / 2

        conds = [
            df['综合分位数'] >= cheap_threshold,
            (df['综合分位数'] >= expensive_threshold) & (df['综合分位数'] < cheap_threshold),
            df['综合分位数'] < expensive_threshold,
        ]
        df['价格区间'] = np.select(conds, ['便宜', '中性', '贵'], default='待定')
        df.loc[df['综合分位数'].isna(), '价格区间'] = np.nan
        self.price_df = df
        return df

    @staticmethod
    def _percentrank_exc(series, window):
        """PERCENTRANK.EXC：历史 window 日（不含当日）中 (小于值 + 0.5×等于值)/(n+1)"""
        result = np.full(len(series), np.nan)
        for i in range(window - 1, len(series)):
            hist = series.iloc[i - window + 1:i].values
            if len(hist) > 0 and not np.all(np.isnan(hist)):
                count_less = np.sum(hist < series.iloc[i])
                count_equal = np.sum(hist == series.iloc[i])
                n = len(hist)
                result[i] = (count_less + count_equal * 0.5) / (n + 1)
        return result

    # ---------- 信号 ----------
    def calculate_signals(self, confirm_days=3):
        df = pd.merge(
            self.rrg_df[['日期', '四象限', '趋势方向', 'Y轴', 'X轴']],
            self.price_df[['日期', '价格区间', '综合分位数', '收益率7Y']],
            on='日期', how='outer'
        )
        df = df.sort_values('日期').reset_index(drop=True)
        df['价格区间'] = df['价格区间'].fillna('待定')

        position = '空仓'
        df['确认后持仓'] = '空仓'
        df['交易动作'] = ''
        df['信号原因'] = ''

        for i in range(1, len(df)):
            prev = df.iloc[i - 1]
            curr = df.iloc[i]

            if (prev['四象限'] == '改善' and curr['四象限'] == '领先' and
                    curr['价格区间'] in ['便宜', '中性', '待定'] and
                    position == '空仓'):
                position = '持仓'
                df.loc[i, '交易动作'] = '买入'
                df.loc[i, '信号原因'] = '改善→领先,买入'

            elif (prev['四象限'] == '减弱' and curr['四象限'] == '滞后' and
                  position == '持仓'):
                position = '空仓'
                df.loc[i, '交易动作'] = '卖出'
                df.loc[i, '信号原因'] = '减弱→滞后,卖出'

            elif (prev['趋势方向'] == '上升' and curr['趋势方向'] == '下降' and
                  position == '持仓'):
                position = '空仓'
                df.loc[i, '交易动作'] = '卖出'
                df.loc[i, '信号原因'] = '趋势转降,卖出'

            df.loc[i, '确认后持仓'] = position

        self.signal_df = df
        return df

    # ---------- 回测统计 ----------
    def get_backtest_stats(self):
        df = self.signal_df.copy()
        trades = df[df['交易动作'].isin(['买入', '卖出'])]
        hold = len(df[df['确认后持仓'] == '持仓'])
        empty = len(df[df['确认后持仓'] == '空仓'])
        coverage = hold / len(df) * 100

        df['修正久期'] = df['收益率7Y'].apply(lambda y: calc_modified_duration(y, years=7))
        天数 = df['日期'].diff().dt.days
        df['票息日收益'] = df['收益率7Y'] / 100 * 天数 / 365
        df['资本利得'] = -df['修正久期'] * df['收益率7Y'].diff() / 100
        df['日总收益'] = df['票息日收益'] + df['资本利得']
        df['策略日收益'] = np.where(df['确认后持仓'].shift(1) == '持仓', df['日总收益'].fillna(0), 0)
        df['策略累计'] = (1 + df['策略日收益']).cumprod() - 1
        df['买入持有累计'] = (1 + df['日总收益'].fillna(0)).cumprod() - 1

        latest = df.iloc[-1]
        return {
            '总天数': len(df),
            '交易次数': len(trades),
            '持仓天数': hold,
            '空仓天数': empty,
            '覆盖率': round(coverage, 1),
            '策略收益': round(df['策略累计'].iloc[-1] * 100, 2),
            '买入持有收益': round(df['买入持有累计'].iloc[-1] * 100, 2),
            '超额收益': round((df['策略累计'].iloc[-1] - df['买入持有累计'].iloc[-1]) * 100, 2),
            '最新信号': latest['确认后持仓'],
            '最新四象限': latest['四象限'],
            '最新价格区间': latest['价格区间'],
            '最新趋势': latest['趋势方向'],
            '最新综合分位数': round(latest['综合分位数'] * 100, 2) if pd.notna(latest['综合分位数']) else 'N/A',
            '最新收益率': round(latest['收益率7Y'], 4),
        }

    def run_full(self, params):
        """执行完整计算"""
        rrg = self.calculate_rrg(params['ratio_ma'], params['x_ma'], params['momentum_days'])
        price = self.calculate_price(params['bollinger_ma'], params['bollinger_std'],
                                     params['percentile_window'], params['cheap_threshold'] / 100,
                                     params['expensive_threshold'] / 100)
        signal = self.calculate_signals(params.get('confirm_days', 3))
        stats = self.get_backtest_stats()
        return rrg, price, signal, stats
