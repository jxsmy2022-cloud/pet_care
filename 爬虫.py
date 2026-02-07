# 如未安装库，请运行: pip install yfinance pandas openpyxl
import yfinance as yf
import pandas as pd

# 2026年道指30支成分股列表
tickers = [
    'AAPL', 'AMGN', 'AMZN', 'AXP', 'BA', 'CAT', 'CRM', 'CSCO', 'CVX', 'DIS',
    'GS', 'HD', 'HON', 'IBM', 'JNJ', 'JPM', 'KO', 'MCD', 'MMM', 'MRK',
    'MSFT', 'NKE', 'NVDA', 'PG', 'SHW', 'TRV', 'UNH', 'V', 'VZ', 'WMT'
]

print("正在从 Yahoo Finance 下载数据...")
# 使用 auto_adjust=True 获取调整后的价格
data = yf.download(
    tickers, 
    start="2021-01-01", 
    end="2026-01-02", 
    interval="1mo",
    auto_adjust=True  # 自动调整价格（包括分红和拆股）
)['Close']  # 当 auto_adjust=True 时，Close 就是调整后的价格

# 整合并保存至 Excel
output_file = "DJI_Monthly_Data.xlsx"
data.to_excel(output_file)
print(f"处理完成！文件已保存至: {output_file}")