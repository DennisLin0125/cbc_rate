"""下載央行每日美元對新臺幣匯率。"""
import argparse
from openpyxl import Workbook, load_workbook
from pathlib import Path
import re
import time
from datetime import datetime
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

URL = "https://www.cbc.gov.tw/tw/lp-645-1.html"


def fetch_rates(pages=1):
    rates = {}
    url = URL
    with requests.Session() as session:
        for page in range(1, pages + 1):
            if page > 1:
                time.sleep(1)
            response = session.get(url, timeout=20)
            response.raise_for_status()
            soup = BeautifulSoup(response.content, "html.parser")
            table = soup.select_one("table.rwd-table")
            if not table or "NTD/USD" not in table.get_text():
                raise ValueError(f"找不到匯率表格 {url}")
            count = len(rates)
            for row in table.select("tr"):
                cells = [td.get_text(strip=True) for td in row.select("td")]
                if not cells:
                    continue
                date, rate = cells
                datetime.strptime(date, "%Y/%m/%d")
                if not re.fullmatch(r"[0-9]+[.][0-9]+", rate):
                    raise ValueError(f"{date} 匯率格式異常 {rate}")
                rates[date] = rate
            if len(rates) == count:
                raise ValueError(f"沒有取得新資料 {url}")
            path = f"lp-645-1-{page + 1}-20.html"
            if not soup.find("a", href=path):
                break
            url = urljoin(URL, path)
    return sorted(rates.items(), reverse=True)



# 臺銀 2026 年已結束月份最後營業日的即期買入、賣出與出處（歷史快照）
BOT_2026 = [
    ["2026/01/30",["31.415","31.515","https://rate.bot.com.tw/xrt/quote/2026-01/USD"],["4","4.06","https://rate.bot.com.tw/xrt/quote/2026-01-30/HKD/spot"],["4.504","4.554","https://rate.bot.com.tw/xrt/quote/2026-01-30/CNY/spot"]],
    ["2026/02/26",["31.175","31.275","https://rate.bot.com.tw/xrt/quote/2026-02-26/USD/spot"],["3.961","4.021","https://rate.bot.com.tw/xrt/quote/2026-02-26/HKD/spot"],["4.543","4.593","https://rate.bot.com.tw/xrt/quote/2026-02-26/CNY/spot"]],
    ["2026/03/31",["31.945","32.045","https://rate.bot.com.tw/xrt/quote/2026-03-31/USD/spot"],["4.051","4.111","https://rate.bot.com.tw/xrt/quote/2026-03-31/HKD/spot"],["4.604","4.654","https://rate.bot.com.tw/xrt/quote/2026-03-31/CNY/spot"]],
    ["2026/04/30",["31.61","31.71","https://rate.bot.com.tw/xrt/quote/2026-04-30/USD/spot"],["4.011","4.071","https://rate.bot.com.tw/xrt/quote/2026-04-30/HKD/spot"],["4.605","4.655","https://rate.bot.com.tw/xrt/quote/2026-04-30/CNY/spot"]],
    ["2026/05/29",["31.305","31.405","https://rate.bot.com.tw/xrt/quote/2026-05-29/USD/spot"],["3.971","4.031","https://rate.bot.com.tw/xrt/quote/l6m/HKD?Lang=zh-TW"],["4.607","4.657","https://rate.bot.com.tw/xrt/quote/2026-05-29/CNY/spot"]],
    ["2026/06/30",["31.8","31.9","https://rate.bot.com.tw/xrt/quote/2026-06-30/USD/spot"],["4.031","4.091","https://rate.bot.com.tw/xrt/quote/l6m/HKD"],["4.665","4.715","https://rate.bot.com.tw/xrt/quote/2026-06-30/CNY/spot"]],
    ["2026/07/31",["32.26","32.36","https://rate.bot.com.tw/xrt/quote/2026-07-31/USD/spot"],["4.09","4.15","https://rate.bot.com.tw/xrt/quote/2026-07-31/HKD/spot"],["4.764","4.814","https://rate.bot.com.tw/xrt/quote/2026-07-31/CNY/spot"]],
    ["2026/08/31",["31.635","31.735","https://rate.bot.com.tw/xrt/quote/2026-08-31/USD/spot"],["4.012","4.072","https://rate.bot.com.tw/xrt/quote/l6m/HKD?Lang=zh-TW"],["4.689","4.739","https://rate.bot.com.tw/xrt/quote/2026-08-31/CNY/spot?Lang=zh-TW"]],
    ["2026/09/30",["31.8","31.9","https://rate.bot.com.tw/xrt/quote/ltm/USD"],["4.029","4.089","https://rate.bot.com.tw/xrt/quote/ltm/HKD"],["4.723","4.773","https://rate.bot.com.tw/xrt/quote/ltm/CNY"]],
    ["2026/10/30",["32.43","32.53","https://rate.bot.com.tw/xrt/quote/ltm/USD"],["4.11","4.17","https://rate.bot.com.tw/xrt/quote/ltm/HKD"],["4.857","4.907","https://rate.bot.com.tw/xrt/quote/ltm/CNY"]],
    ["2026/11/30",["32.905","33.005","https://rate.bot.com.tw/xrt/quote/ltm/USD"],["4.177","4.237","https://rate.bot.com.tw/xrt/quote/ltm/HKD"],["4.927","4.977","https://rate.bot.com.tw/xrt/quote/ltm/CNY"]],
]


def ensure_bot_sheet(book):
    from decimal import Decimal
    from openpyxl.comments import Comment

    title = "臺銀即期平均價"
    if title in book.sheetnames:
        return book[title]
    sheet = book.create_sheet(title)
    sheet.append(["月底牌告日", "美金 (USD)", "港幣 (HKD)", "人民幣 (CNY)"])
    for row, (day, *quotes) in enumerate(BOT_2026, 2):
        sheet.cell(row, 1, datetime.strptime(day, "%Y/%m/%d")).number_format = "yyyy/mm/dd"
        for col, (buy, sell, url) in enumerate(quotes, 2):
            cell = sheet.cell(row, col, (Decimal(buy) + Decimal(sell)) / 2)
            cell.number_format = "0.000"
            cell.comment = Comment(f"{day} 臺銀即期（買入 {buy} + 賣出 {sell}）÷ 2\n{url}", "臺銀牌告")
            cell.comment.width = 390
    sheet.append(["2026/12（待公布）"])
    sheet.freeze_panes = "B2"
    sheet.sheet_properties.tabColor = "C00040"
    for cell in sheet[1]:
        cell.style = "Headline 3"
        sheet.column_dimensions[cell.column_letter].width = 23
    return sheet


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pages", type=int, default=1, help="最多抓取頁數，預設 1 頁")
    parser.add_argument("--output", default="cbc_rates.xlsx", help="Excel 路徑")
    args = parser.parse_args()
    if args.pages < 1:
        parser.error("頁數必須大於 0")
    if not args.output.lower().endswith(".xlsx"):
        parser.error("輸出檔名須以 .xlsx 結尾")
    try:
        rows = fetch_rates(args.pages)
        if Path(args.output).is_file():
            book = load_workbook(args.output)
            if "央行匯率" in book.sheetnames:
                sheet = book["央行匯率"]
                sheet.delete_rows(1, sheet.max_row)
            else:
                sheet = book.create_sheet("央行匯率", 0)
        else:
            book = Workbook()
            sheet = book.active
        sheet.title = "央行匯率"
        sheet.append(["日期", "NTD/USD"])
        # Dates are newest first. Pair each date with the preceding trading day's rate.
        for index, (date, _) in enumerate(rows):
            previous = float(rows[index + 1][1]) if index + 1 < len(rows) else None
            sheet.append([datetime.strptime(date, "%Y/%m/%d"), previous])
            sheet.cell(index + 2, 1).number_format = "yyyy/mm/dd"
            sheet.cell(index + 2, 2).number_format = "0.000"
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        sheet.column_dimensions["A"].width = 16
        sheet.column_dimensions["B"].width = 15
        ensure_bot_sheet(book)
        book.save(args.output)
    except (requests.RequestException, ValueError, OSError) as error:
        parser.exit(1, f"下載或儲存失敗：{error}\n")
    date = rows[0][0]
    print(f"{date}  前一交易日匯率 {rows[1][1] if len(rows) > 1 else None}")
    print(f"已儲存 {len(rows)} 筆至 {args.output}")


if __name__ == "__main__":
    main()



