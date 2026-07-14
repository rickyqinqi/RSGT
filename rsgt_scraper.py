#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
RSGT Vessel Schedule Scraper
=============================
从 RSGT 港口门户系统抓取船舶到港时刻表，导出为 Excel 文件。

数据字段: Vessel Name, Visit ID, Voyage, ETB, Cargo Cut Off Time

用法:
    python rsgt_scraper.py                    # 默认输出到当前目录
    python rsgt_scraper.py -o output.xlsx     # 指定输出文件路径
    python rsgt_scraper.py --cache html_dump  # 同时保存 HTML 缓存

依赖:
    pip install openpyxl beautifulsoup4
"""

import argparse
import os
import sys
import urllib.request
import urllib.error
from datetime import datetime
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side


# ============================================================
# 配置
# ============================================================
RSGT_URL = (
    "https://portal.rsgt.com/VesselSchedule/VesselScheduleInfo"
    "?fstrSelectedTab=VesselArrivalTab"
)
REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}
TIMEOUT_SECONDS = 30

# 表格列定义 (HTML 中的顺序)
COLUMNS = ["#", "Vessel Name", "Visit ID", "Voyage", "ETB", "Cargo Cut Off Time"]
HIDDEN_COL_INDEX = 4  # Service ID 列在 HTML 中存在但隐藏，跳过


# ============================================================
# 第一步: 下载页面 HTML
# ============================================================
def fetch_html(url: str) -> str:
    """从指定 URL 下载 HTML 内容。"""
    print(f"[1/4] 正在下载页面: {url}")
    req = urllib.request.Request(url, headers=REQUEST_HEADERS)
    try:
        with urllib.request.urlopen(req, timeout=TIMEOUT_SECONDS) as resp:
            html = resp.read().decode("utf-8", errors="replace")
        print(f"      已下载 {len(html):,} 字符")
        return html
    except urllib.error.URLError as e:
        print(f"[错误] 无法访问网站: {e}")
        sys.exit(1)
    except Exception as e:
        print(f"[错误] 下载失败: {e}")
        sys.exit(1)


# ============================================================
# 第二步: 解析 HTML 表格
# ============================================================
def parse_vessel_table(html: str) -> list[list[str]]:
    """从 HTML 中解析船舶时刻表，返回行数据列表。"""
    print("[2/4] 正在解析表格数据...")
    soup = BeautifulSoup(html, "html.parser")

    # 定位包含 Vessel Name 表头的表格
    table = None
    for tbl in soup.find_all("table"):
        headers = [th.get_text(strip=True) for th in tbl.find_all("th")]
        if "Vessel Name" in headers and "Visit ID" in headers:
            table = tbl
            break

    if table is None:
        print("[错误] 未找到船舶时刻表表格")
        sys.exit(1)

    rows = []
    for tr in table.find_all("tr"):
        cells = [td.get_text(strip=True) for td in tr.find_all(["td", "th"])]
        if not cells or all(not c for c in cells):
            continue
        # 跳过表头行
        if len(cells) > 1 and cells[1] == "Vessel Name":
            continue
        # 确保数据行有足够列 (至少 7 列: #, Vessel, Visit, Voyage, ServiceID, ETB, CargoCutOff)
        if len(cells) >= 7:
            row = [
                cells[0],   # #
                cells[1],   # Vessel Name
                cells[2],   # Visit ID
                cells[3],   # Voyage
                # cells[4] = Service ID (隐藏列，跳过)
                cells[5],   # ETB
                cells[6],   # Cargo Cut Off Time
            ]
            rows.append(row)

    print(f"      已提取 {len(rows)} 条船舶记录")
    return rows


# ============================================================
# 第三步: 写入 Excel
# ============================================================
def write_excel(rows: list[list[str]], output_path: str) -> str:
    """将数据写入 Excel 文件，带格式化样式。"""
    print(f"[3/4] 正在生成 Excel: {output_path}")

    wb = Workbook()
    ws = wb.active
    ws.title = "Vessel Schedule"

    # --- 样式定义 ---
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    cell_font = Font(name="Calibri", size=10)
    cell_align = Alignment(horizontal="left", vertical="center")
    center_align = Alignment(horizontal="center", vertical="center")

    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    # --- 写表头 ---
    for col_idx, col_name in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    # --- 写数据 ---
    for row_idx, row_data in enumerate(rows, 2):
        for col_idx, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = cell_font
            cell.border = thin_border
            # 序号列居中，其余左对齐
            cell.alignment = center_align if col_idx == 1 else cell_align

    # --- 自动列宽 ---
    col_widths = {
        "A": 6,   # #
        "B": 28,  # Vessel Name
        "C": 20,  # Visit ID
        "D": 18,  # Voyage
        "E": 22,  # ETB
        "F": 22,  # Cargo Cut Off Time
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    # --- 冻结表头 ---
    ws.freeze_panes = "A2"

    # --- 添加元数据 ---
    ws_props = ws.sheet_properties
    ws.cell(row=1, column=1)  # ensure header exists

    # 在数据下方添加抓取时间戳
    ts_row = len(rows) + 3
    ws.cell(row=ts_row, column=1, value=f"数据抓取时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    ws.cell(row=ts_row, column=1).font = Font(name="Calibri", size=9, italic=True, color="808080")

    # --- 保存 ---
    wb.save(output_path)
    abs_path = os.path.abspath(output_path)
    print(f"      Excel 已保存: {abs_path}")
    return abs_path


# ============================================================
# 第四步: 可选保存 HTML 缓存
# ============================================================
def save_html_cache(html: str, cache_path: str):
    """保存 HTML 到本地文件作为缓存。"""
    with open(cache_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"      HTML 缓存已保存: {os.path.abspath(cache_path)}")


# ============================================================
# 主函数
# ============================================================
def main():
    parser = argparse.ArgumentParser(
        description="RSGT 港口船舶时刻表抓取工具",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python rsgt_scraper.py                     # 默认输出 RSGT_Vessel_Schedule.xlsx
  python rsgt_scraper.py -o report.xlsx      # 指定输出文件名
  python rsgt_scraper.py --cache page.html   # 同时保存 HTML 缓存
        """,
    )
    parser.add_argument(
        "-o", "--output",
        default="RSGT_Vessel_Schedule.xlsx",
        help="输出 Excel 文件路径 (默认: RSGT_Vessel_Schedule.xlsx)",
    )
    parser.add_argument(
        "--cache",
        metavar="FILE",
        help="保存 HTML 缓存到指定文件",
    )
    parser.add_argument(
        "--url",
        default=RSGT_URL,
        help=f"目标 URL (默认: RSGT 门户)",
    )
    args = parser.parse_args()

    print("=" * 60)
    print("  RSGT Vessel Schedule Scraper")
    print("=" * 60)

    # Step 1: 下载
    html = fetch_html(args.url)

    # Step 2: 解析
    rows = parse_vessel_table(html)

    if not rows:
        print("[警告] 未提取到任何数据，请检查页面是否正常")
        sys.exit(0)

    # Step 3: 写 Excel
    excel_path = write_excel(rows, args.output)

    # Step 4: 可选缓存
    if args.cache:
        save_html_cache(html, args.cache)

    # 完成
    print(f"[4/4] 完成! 共 {len(rows)} 条记录 → {excel_path}")
    print("=" * 60)


if __name__ == "__main__":
    main()
