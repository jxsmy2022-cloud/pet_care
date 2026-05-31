#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
爬虫代码教学PPT生成器
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

def add_title_slide(prs, title, subtitle):
    """添加标题页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # 空白布局
    
    # 背景颜色
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(41, 128, 185)  # 深蓝色
    
    # 标题
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.word_wrap = True
    p = title_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(60)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER
    
    # 副标题
    subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(3.8), Inches(9), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    p = subtitle_frame.paragraphs[0]
    p.text = subtitle
    p.font.size = Pt(28)
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER


def add_content_slide(prs, title, content_items):
    """添加内容页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # 空白布局
    
    # 背景颜色
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    
    # 标题栏
    title_shape = slide.shapes.add_shape(
        1,  # 矩形
        Inches(0), Inches(0), Inches(10), Inches(0.8)
    )
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(41, 128, 185)
    title_shape.line.color.rgb = RGBColor(41, 128, 185)
    
    # 标题文字
    title_frame = title_shape.text_frame
    title_frame.clear()
    p = title_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.space_before = Pt(10)
    p.space_after = Pt(10)
    
    # 内容
    content_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(9), Inches(6.5))
    text_frame = content_box.text_frame
    text_frame.word_wrap = True
    
    for i, item in enumerate(content_items):
        if i > 0:
            text_frame.add_paragraph()
        p = text_frame.paragraphs[i]
        p.text = item
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(50, 50, 50)
        p.space_before = Pt(8)
        p.space_after = Pt(8)
        p.level = 0


def add_code_slide(prs, title, code_text):
    """添加代码页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # 空白布局
    
    # 背景颜色
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    
    # 标题栏
    title_shape = slide.shapes.add_shape(
        1,
        Inches(0), Inches(0), Inches(10), Inches(0.8)
    )
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(41, 128, 185)
    title_shape.line.color.rgb = RGBColor(41, 128, 185)
    
    title_frame = title_shape.text_frame
    title_frame.clear()
    p = title_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.space_before = Pt(10)
    p.space_after = Pt(10)
    
    # 代码框背景
    code_shape = slide.shapes.add_shape(
        1,
        Inches(0.3), Inches(1.0), Inches(9.4), Inches(6.5)
    )
    code_shape.fill.solid()
    code_shape.fill.fore_color.rgb = RGBColor(240, 240, 240)
    code_shape.line.color.rgb = RGBColor(200, 200, 200)
    code_shape.line.width = Pt(1)
    
    # 代码文字
    code_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(9), Inches(6.3))
    text_frame = code_box.text_frame
    text_frame.word_wrap = True
    p = text_frame.paragraphs[0]
    p.text = code_text
    p.font.name = 'Courier New'
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(0, 0, 0)


def create_ppt():
    """创建PPT"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # 第1页：标题页
    add_title_slide(prs, "Python网络爬虫教学", "从零开始学习数据爬取")
    
    # 第2页：什么是爬虫
    add_content_slide(prs, "什么是网络爬虫？", [
        "• 网络爬虫是一种自动化的软件程序",
        "• 用于访问网站并提取数据",
        "• 模拟浏览器行为获取网页内容",
        "• 广泛应用于：搜索引擎、数据挖掘、价格监控等",
        "• 爬虫工作流程：请求→解析→提取→存储"
    ])
    
    # 第3页：爬虫的基本流程
    add_content_slide(prs, "爬虫的基本流程", [
        "1️⃣ 发送HTTP请求  → 获取网页内容",
        "2️⃣ 解析HTML/JSON  → 提取有用数据",
        "3️⃣ 数据清洗处理   → 格式化和验证",
        "4️⃣ 存储数据       → 保存到文件或数据库",
        "5️⃣ 错误处理       → 异常捕获和重试"
    ])
    
    # 第4页：常用库介绍
    add_content_slide(prs, "常用爬虫库", [
        "📚 requests  → 发送HTTP请求",
        "📚 BeautifulSoup  → 解析HTML文档",
        "📚 Selenium  → 模拟浏览器操作（处理JS）",
        "📚 yfinance  → 获取金融数据",
        "📚 pandas  → 数据处理和分析",
        "📚 json  → 处理JSON数据"
    ])
    
    # 第5页：案例1 - 财务数据爬虫
    add_content_slide(prs, "案例1：财务数据爬虫 (yfinance)", [
        "功能：获取道指30支成分股的月度数据",
        "数据源：Yahoo Finance",
        "时间范围：2021年1月 ~ 2026年1月",
        "输出格式：Excel文件",
        "主要步骤：",
        "  • 定义股票代码列表",
        "  • 下载历史价格数据",
        "  • 导出到Excel"
    ])
    
    # 第6页：案例1代码展示
    add_code_slide(prs, "案例1：代码示例", """import yfinance as yf
import pandas as pd

tickers = ['AAPL', 'MSFT', 'NVDA', ...]
data = yf.download(
    tickers, 
    start="2021-01-01", 
    end="2026-01-02",
    interval="1mo"
)['Close']
data.to_excel("DJI_Monthly_Data.xlsx")""")
    
    # 第7页：案例2 - IPO数据爬虫
    add_content_slide(prs, "案例2：港股IPO爬虫", [
        "功能：自动爬取港股IPO信息",
        "数据源：港交所、财经网站等多个源",
        "采用技术：",
        "  • requests库发送请求",
        "  • BeautifulSoup解析HTML",
        "  • Session管理请求头",
        "存储方式：CSV文件"
    ])
    
    # 第8页：案例2代码展示
    add_code_slide(prs, "案例2：代码示例", """from bs4 import BeautifulSoup
import requests

session = requests.Session()
session.headers.update({
    'User-Agent': 'Mozilla/5.0...'
})

url = "https://www.hkexnews.hk/..."
response = session.get(url, timeout=10)
soup = BeautifulSoup(response.content, 
                     'html.parser')
data = soup.find_all('tr')""")
    
    # 第9页：爬虫必备技能
    add_content_slide(prs, "爬虫开发必备技能", [
        "✅ HTTP协议基础  → 请求方法、状态码",
        "✅ HTML/CSS选择器  → 精准定位元素",
        "✅ JSON数据格式  → API响应解析",
        "✅ 正则表达式  → 文本匹配和提取",
        "✅ 异常处理  → try/except/finally",
        "✅ 文件操作  → 数据存储"
    ])
    
    # 第10页：爬虫最佳实践
    add_content_slide(prs, "爬虫最佳实践", [
        "🎯 设置合理的请求间隔（避免被封IP）",
        "🎯 伪装User-Agent头（模拟真实浏览器）",
        "🎯 添加超时设置（防止程序卡死）",
        "🎯 实现重试机制（处理网络异常）",
        "🎯 规范User-Agent（遵守robots.txt）",
        "🎯 日志记录（便于调试和监控）"
    ])
    
    # 第11页：常见错误及解决
    add_content_slide(prs, "常见问题排查", [
        "❌ 403 Forbidden → 添加正确的User-Agent",
        "❌ 连接超时 → 增加timeout参数",
        "❌ 找不到元素 → 检查HTML结构或等待加载",
        "❌ 编码错误 → 设置正确的encoding",
        "❌ 被限流 → 添加请求间隔或换IP",
        "❌ JS渲染内容 → 使用Selenium"
    ])
    
    # 第12页：法律和伦理
    add_content_slide(prs, "爬虫的法律和伦理", [
        "⚖️ 尊重robots.txt规则",
        "⚖️ 不违反网站服务条款",
        "⚖️ 不爬取个人隐私信息",
        "⚖️ 合理控制爬虫频率",
        "⚖️ 公开数据 vs 受保护内容",
        "⚖️ 了解国家法律规定"
    ])
    
    # 第13页：总结
    add_content_slide(prs, "学习路线图", [
        "第1阶段：掌握requests和BeautifulSoup基础",
        "第2阶段：学习API调用和JSON处理",
        "第3阶段：处理动态网页（Selenium/Playwright）",
        "第4阶段：数据存储和大规模爬虫架构",
        "第5阶段：反爬虫对抗和性能优化"
    ])
    
    # 第14页：结束页
    add_title_slide(prs, "感谢观看", "开始你的爬虫之旅 🚀")
    
    # 保存PPT
    output_path = "爬虫代码教学.pptx"
    prs.save(output_path)
    print(f"✅ PPT已生成：{output_path}")


if __name__ == "__main__":
    create_ppt()
