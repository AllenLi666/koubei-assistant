"""把 规划与技术架构.html 排版成 A4 PDF。用法：python3 docs/source/build_pdf.py（需要 playwright 和中文字体 Noto Sans CJK SC）"""
import asyncio
from pathlib import Path

from playwright.async_api import async_playwright

HERE = Path(__file__).resolve().parent
SRC = HERE / '规划与技术架构.html'
OUT = HERE.parent / '餐饮口碑智能体_规划与技术架构_v0.1.pdf'
FOOTER = ('<div style="width:100%;font-size:8px;color:#8A938D;padding:0 18mm;display:flex;'
          'justify-content:space-between;font-family:Noto Sans CJK SC">'
          '<span>餐饮口碑智能体 · 规划与技术架构 · 内部讨论稿</span>'
          '<span><span class="pageNumber"></span> / <span class="totalPages"></span></span></div>')


async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch()
        page = await browser.new_page()
        await page.goto(SRC.as_uri())
        await page.wait_for_timeout(800)
        await page.pdf(path=str(OUT), format='A4', print_background=True, display_header_footer=True,
                       header_template='<div></div>', footer_template=FOOTER,
                       margin={'top': '20mm', 'bottom': '20mm', 'left': '18mm', 'right': '18mm'})
        await browser.close()
    print('已生成', OUT)


asyncio.run(main())
