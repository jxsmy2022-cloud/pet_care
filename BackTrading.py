#!/usr/bin/env python3
"""
Simple backtesting script (移动平均交叉策略).

用法示例:
  python BackTrading.py --file prices.csv --short 20 --long 50 --capital 10000
如果未提供 --file，将尝试使用仓库根目录下的默认爬虫输出文件: `DJI_Monthly_Data.xlsx`。
如果未找到默认文件，程序将退出并提示运行 `爬虫.py` 或使用 --file 指定路径。

输出: 在控制台打印绩效指标和资金曲线（CSV 可选）。
"""

import argparse
import math
import sys
import os
from datetime import datetime, timedelta

try:
    import pandas as pd
    import numpy as np
except Exception as e:
    print("需要安装 pandas 和 numpy 来运行回测。请运行: pip install pandas numpy")
    sys.exit(1)


# 已移除合成数据生成函数。数据来源应为爬虫输出的文件（例如 `DJI_Monthly_Data.xlsx`），通过 --file 指定或将其放在仓库根目录。


def load_prices(path: str, ticker: str | None = None):
    """读取 CSV 或 Excel 数据。

    - 支持 CSV 带 Date/Close 格式，也支持多列 CSV/Excel（列为代码或资产名）
    - 当文件是多列时，可通过 ticker 指定要回测的列名
    - 返回 DataFrame，索引为日期，列名为 Close
    """
    path = os.path.abspath(path)
    if not os.path.exists(path):
        raise FileNotFoundError(f"文件不存在: {path}")

    ext = os.path.splitext(path)[1].lower()
    if ext in (".xls", ".xlsx"):
        df = pd.read_excel(path, index_col=0, parse_dates=True)
    elif ext in (".csv", ".txt"):
        # 尝试读取为时间序列（第一列为 Date）
        df = pd.read_csv(path, parse_dates=[0], index_col=0)
    else:
        # 尝试 pandas 自动读取
        df = pd.read_csv(path, parse_dates=[0], index_col=0)

    # 清理列名
    df.columns = [c.strip() for c in df.columns]

    # 如果只有一列，直接当作 Close
    if df.shape[1] == 1:
        df = df.rename(columns={df.columns[0]: "Close"})
    else:
        # 多列情况，需要 ticker 指定或选择第一列
        if ticker:
            if ticker not in df.columns:
                raise ValueError(f"在文件中找不到 ticker/列: {ticker}")
            df = df[[ticker]].rename(columns={ticker: "Close"})
        else:
            # 默认选择第一列并警告
            chosen = df.columns[0]
            print(f"警告: 输入文件包含多列，默认选择第一列进行回测: {chosen}. 可使用 --ticker 指定其它列。")
            df = df[[chosen]].rename(columns={chosen: "Close"})

    df = df.dropna(subset=["Close"]).sort_index()
    return df


def add_moving_averages(df: pd.DataFrame, short: int, long: int):
    df = df.copy()
    df["short_ma"] = df["Close"].rolling(window=short, min_periods=1).mean()
    df["long_ma"] = df["Close"].rolling(window=long, min_periods=1).mean()
    df["signal"] = 0
    df.loc[df["short_ma"] > df["long_ma"], "signal"] = 1
    return df


def run_backtest(df: pd.DataFrame, initial_capital: float = 10000.0, risk_free_rate: float = 0.0):
    df = df.copy()
    # 以次日收盘价执行（避免未来函数）：将信号移位一位
    df["position"] = df["signal"].shift(1).fillna(0)
    df["pct_change"] = df["Close"].pct_change().fillna(0)
    df["strategy_return"] = df["position"] * df["pct_change"]

    df["equity_curve"] = (1 + df["strategy_return"]).cumprod() * initial_capital

    # 性能指标
    total_return = df["equity_curve"].iloc[-1] / initial_capital - 1
    days = (df.index[-1] - df.index[0]).days if len(df.index) > 1 else 1
    years = max(days / 365.25, 1 / 252)
    cagr = (df["equity_curve"].iloc[-1] / initial_capital) ** (1 / years) - 1

    # 最大回撤
    rolling_max = df["equity_curve"].cummax()
    drawdown = df["equity_curve"] / rolling_max - 1
    max_drawdown = drawdown.min()

    # 根据数据频率自适应年化因子（daily=252, weekly=52, monthly=12）
    def detect_ann_factor(index):
        if len(index) < 2:
            return 252
        # 计算中位时间间隔（天）
        deltas = np.diff(index.astype('datetime64[D]')).astype(int)
        median_days = float(np.median(deltas))
        if median_days > 45:
            return 12
        elif median_days > 10:
            return 52
        else:
            return 252

    ann_factor = detect_ann_factor(df.index.to_numpy())
    ann_vol = df["strategy_return"].std() * math.sqrt(ann_factor)
    ann_return = df["strategy_return"].mean() * ann_factor
    sharpe = (ann_return - risk_free_rate) / ann_vol if ann_vol != 0 else float("nan")

    stats = {
        "initial_capital": initial_capital,
        "final_capital": float(df["equity_curve"].iloc[-1]),
        "total_return": float(total_return),
        "cagr": float(cagr),
        "max_drawdown": float(max_drawdown),
        "annual_volatility": float(ann_vol),
        "sharpe": float(sharpe),
        "annualization_factor": int(ann_factor),
    }

    return df, stats


def print_stats(stats: dict):
    print("\n回测结果:\n" + "-" * 40)
    print(f"初始资金: {stats['initial_capital']:.2f}")
    print(f"结束资金: {stats['final_capital']:.2f}")
    print(f"总收益: {stats['total_return'] * 100:.2f}%")
    print(f"CAGR: {stats['cagr'] * 100:.2f}%")
    print(f"最大回撤: {stats['max_drawdown'] * 100:.2f}%")
    print(f"年化波动率: {stats['annual_volatility'] * 100:.2f}%")
    print(f"夏普比率(年化): {stats['sharpe']:.2f}")
    print("-" * 40)


def main():
    parser = argparse.ArgumentParser(description="简单的移动平均交叉回测工具")
    parser.add_argument("--file", type=str, help="CSV 或 Excel 数据文件（Excel 可包含多支股票列）。可选。")
    parser.add_argument("--ticker", type=str, help="当输入文件包含多列时，指定要回测的列名/代码（例如 AAPL）。可选。")
    parser.add_argument("--short", type=int, default=20, help="短期均线窗口，默认 20")
    parser.add_argument("--long", type=int, default=50, help="长期均线窗口，默认 50")
    parser.add_argument("--capital", type=float, default=10000.0, help="初始资金，默认 10000")
    parser.add_argument("--out", type=str, help="可选：保存包含资金曲线的 CSV 文件路径")
    args = parser.parse_args()

    if args.file:
        try:
            df = load_prices(args.file, ticker=args.ticker)
        except Exception as e:
            print(f"读取数据文件失败: {e}")
            sys.exit(1)
    else:
        # 优先使用默认爬虫输出文件
        default_file = "DJI_Monthly_Data.xlsx"
        if os.path.exists(default_file):
            print(f"未指定 --file，检测到默认爬虫输出文件 {default_file}，将使用它作为数据源。")
            try:
                df = load_prices(default_file, ticker=args.ticker)
            except Exception as e:
                print(f"读取默认数据文件失败: {e}")
                sys.exit(1)
        else:
            print("未发现数据文件。请运行 'python 爬虫.py' 生成 'DJI_Monthly_Data.xlsx'，或使用 --file 指定其他数据文件路径。")
            sys.exit(1)

    if args.short >= args.long:
        print("警告: 短期窗口应小于长期窗口，继续运行但建议传入 short < long")

    df = add_moving_averages(df, args.short, args.long)
    df, stats = run_backtest(df, initial_capital=args.capital)
    print_stats(stats)

    if args.out:
        out_df = df[["Close", "short_ma", "long_ma", "signal", "position", "equity_curve"]]
        out_df.to_csv(args.out)
        print(f"资金曲线已保存到 {args.out}")


if __name__ == "__main__":
    main()
