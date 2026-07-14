# RSGT Vessel Schedule Scraper

从 [RSGT 港口门户系统](https://portal.rsgt.com/VesselSchedule/VesselScheduleInfo?fstrSelectedTab=VesselArrivalTab) 抓取船舶到港时刻表数据，导出为 Excel 文件。

## 数据字段

| # | Vessel Name | Visit ID | Voyage | ETB | Cargo Cut Off Time |
|---|-------------|----------|--------|-----|---------------------|

## 快速开始

```bash
# 安装依赖
pip install -r requirements.txt

# 运行抓取（默认输出 RSGT_Vessel_Schedule.xlsx）
python rsgt_scraper.py

# 指定输出文件
python rsgt_scraper.py -o report.xlsx

# 同时保存 HTML 缓存
python rsgt_scraper.py --cache page.html

# 自定义目标 URL
python rsgt_scraper.py --url "https://portal.rsgt.com/..."
```

## 工作流程

1. **下载** — 使用 `urllib.request` 从 RSGT 门户下载完整 HTML 页面
2. **解析** — 使用 BeautifulSoup 定位船舶时刻表表格，提取 6 列数据（跳过隐藏的 Service ID 列）
3. **导出** — 使用 openpyxl 生成带格式 Excel（表头样式、边框、冻结首行、自动列宽、时间戳）

## 文件说明

| 文件 | 说明 |
|------|------|
| `rsgt_scraper.py` | 主程序（CLI 工具） |
| `requirements.txt` | Python 依赖清单 |
| `parse_vessel.py` | 早期解析脚本（已被 rsgt_scraper.py 取代） |
| `RSGT_Vessel_Schedule.xlsx` | 示例输出文件 |

## 技术栈

- Python 3.10+
- BeautifulSoup4 — HTML 解析
- openpyxl — Excel 生成

## 数据来源

- URL: https://portal.rsgt.com/VesselSchedule/VesselScheduleInfo?fstrSelectedTab=VesselArrivalTab
