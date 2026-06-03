# -*- coding: utf-8 -*-
"""
网页数据采集器
功能: 从指定网页抓取结构化数据，导出为 CSV/Excel
适用场景: 竞品价格监控、公开数据收集、资讯聚合

⚠️ 使用前请确认目标网站的 robots.txt 和服务条款
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
import argparse
import sys
from urllib.parse import urljoin, urlparse
from datetime import datetime


class WebScraper:
    """轻量级网页采集器"""

    def __init__(self, base_url, delay=1.0, timeout=10):
        """
        Args:
            base_url: 目标网页 URL
            delay: 请求间隔 (秒)，避免给服务器造成压力
            timeout: 请求超时 (秒)
        """
        self.base_url = base_url
        self.delay = delay
        self.timeout = timeout
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        })

    def fetch_page(self, url):
        """获取页面内容"""
        print(f"📡 请求: {url}")
        try:
            resp = self.session.get(url, timeout=self.timeout)
            resp.raise_for_status()
            # 自动检测编码
            if resp.encoding == 'ISO-8859-1':
                resp.encoding = resp.apparent_encoding
            return resp
        except requests.RequestException as e:
            print(f"❌ 请求失败: {e}")
            return None

    def parse_table(self, html, table_index=0):
        """
        解析 HTML 中的表格
        返回: (headers, rows)
        """
        soup = BeautifulSoup(html, 'html.parser')
        tables = soup.find_all('table')

        if not tables:
            print("⚠️ 页面中未找到表格元素")
            return [], []

        if table_index >= len(tables):
            print(f"⚠️ 表格索引 {table_index} 超出范围 (共 {len(tables)} 个表格)")
            table_index = 0

        table = tables[table_index]

        # 提取表头
        headers = []
        thead = table.find('thead')
        if thead:
            headers = [th.get_text(strip=True) for th in thead.find_all('th')]

        if not headers:
            # 尝试从第一行获取表头
            first_row = table.find('tr')
            if first_row:
                headers = [th.get_text(strip=True) for th in first_row.find_all(['th', 'td'])]

        # 提取数据行
        rows = []
        tbody = table.find('tbody') or table
        for tr in tbody.find_all('tr'):
            cells = [td.get_text(strip=True) for td in tr.find_all(['td', 'th'])]
            if cells and cells != headers:
                rows.append(cells)

        return headers, rows

    def parse_links(self, html, base_url=None):
        """提取页面中的所有链接"""
        soup = BeautifulSoup(html, 'html.parser')
        base = base_url or self.base_url
        links = []

        for a in soup.find_all('a', href=True):
            url = urljoin(base, a['href'])
            text = a.get_text(strip=True)
            links.append({'链接文本': text, 'URL': url})

        return links

    def parse_list_items(self, html, selector=None):
        """
        通用列表提取 - 按 CSS 选择器提取
        例如: selector=".product-card" 提取所有产品卡片
        """
        soup = BeautifulSoup(html, 'html.parser')
        items = []

        if selector:
            elements = soup.select(selector)
        else:
            # 默认: 尝试提取 li 元素
            elements = soup.find_all('li')

        for elem in elements:
            items.append(elem.get_text(strip=True))

        return items


def main():
    parser = argparse.ArgumentParser(
        description="网页数据采集器 — 抓取网页表格/链接并导出",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  # 提取网页中的表格
  python web_scraper.py https://example.com/data --mode table

  # 提取所有链接
  python web_scraper.py https://example.com --mode links

  # 提取指定 CSS 选择器的内容
  python web_scraper.py https://example.com --mode list --selector ".product-title"
        """
    )
    parser.add_argument("url", help="目标网页 URL")
    parser.add_argument("--mode", choices=["table", "links", "list"], default="table",
                        help="采集模式: table(表格) / links(链接) / list(列表)")
    parser.add_argument("--output", default=None, help="输出文件路径 (.csv 或 .xlsx)")
    parser.add_argument("--delay", type=float, default=1.0, help="请求间隔秒数 (默认: 1.0)")
    parser.add_argument("--table-index", type=int, default=0, help="表格索引 (默认: 0)")
    parser.add_argument("--selector", default=None, help="CSS 选择器 (mode=list 时使用)")

    args = parser.parse_args()

    scraper = WebScraper(args.url, delay=args.delay)
    resp = scraper.fetch_page(args.url)

    if resp is None:
        sys.exit(1)

    print(f"✅ 页面获取成功 ({len(resp.text)} 字符)")

    # 根据模式解析
    if args.mode == "table":
        headers, rows = scraper.parse_table(resp.text, args.table_index)
        if not rows:
            print("❌ 未提取到表格数据")
            sys.exit(1)
        df = pd.DataFrame(rows, columns=headers if len(headers) == len(rows[0]) else None)

    elif args.mode == "links":
        links = scraper.parse_links(resp.text)
        if not links:
            print("❌ 未提取到链接")
            sys.exit(1)
        df = pd.DataFrame(links)
        print(f"🔗 提取到 {len(links)} 个链接")

    elif args.mode == "list":
        items = scraper.parse_list_items(resp.text, args.selector)
        if not items:
            print("❌ 未提取到列表项")
            sys.exit(1)
        df = pd.DataFrame({'内容': items})
        print(f"📋 提取到 {len(items)} 个列表项")

    # 输出
    if args.output:
        if args.output.endswith('.csv'):
            df.to_csv(args.output, index=False, encoding='utf-8-sig')
        else:
            df.to_excel(args.output, index=False, engine='openpyxl')
        print(f"💾 已保存: {args.output} ({len(df)} 行 × {len(df.columns)} 列)")
    else:
        # 默认输出到控制台
        print(f"\n{'='*60}")
        print(df.to_string(max_rows=20))
        if len(df) > 20:
            print(f"... (共 {len(df)} 行, 仅显示前 20 行)")
        print(f"{'='*60}")
        print(f"\n💡 提示: 使用 --output result.csv 保存结果")


if __name__ == "__main__":
    main()
