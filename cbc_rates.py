"""下載央行每日美元對新臺幣匯率。"""
import argparse
from calendar import monthrange
from datetime import date
from itertools import count as page_numbers
from datetime import timezone, timedelta
from tempfile import NamedTemporaryFile
from openpyxl import Workbook, load_workbook
from pathlib import Path
import re
import time
from datetime import datetime
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

URL = "https://www.cbc.gov.tw/tw/lp-645-1.html"
CUSTOMS_URL = "https://portal.sw.nat.gov.tw/APGQ/GC331!downLoad?formBean.downLoadFile=CURRENT_JSON"
HISTORY_URL = "https://portal.sw.nat.gov.tw/APGQ/GC331!query?formBean.year={}"


def customs_history(today):
    rates = {}
    for year in (today.year, today.year - 1):
        response = requests.get(HISTORY_URL.format(year), timeout=20)
        response.raise_for_status()
        data = response.json()
        if data["status"] != "ok":
            raise ValueError(f"{year} 年報關匯率查詢失敗")
        for item in data["data"]:
            if item["CRRN_CD"] != "USD" or int(item["YEAR"]) != year:
                continue
            month, part = int(item["MON"]), int(item["TEN_DAY"])
            if part not in (1, 2, 3):
                raise ValueError("旬別異常")
            start = date(year, month, 10 * part - 9)
            if start > today:
                continue
            end = date(year, month, 10 * part if part < 3 else monthrange(year, month)[1])
            buy, sell = float(item["IN_RATE"]), float(item["EX_RATE"])
            if start in rates or not 0 < buy <= sell < float("inf"):
                raise ValueError(f"{start} 美元報關匯率異常")
            rates[start] = (end, buy, sell)
    expected = 36 + (today.month - 1) * 3 + min(3, (today.day - 1) // 10 + 1)
    if len(rates) != expected:
        raise ValueError(f"應有 {expected} 旬，取得 {len(rates)} 旬")
    return [(day, *rates[day]) for day in sorted(rates, reverse=True)]


def fetch_customs_usd(today):
    response = requests.get(CUSTOMS_URL, timeout=15)
    response.raise_for_status()
    data = response.json()
    start = datetime.strptime(data["start"], "%Y%m%d").date()
    end = datetime.strptime(data["end"], "%Y%m%d").date()
    if not start <= today <= end:
        raise ValueError("報關匯率不在當旬")
    usd, = [item for item in data["items"] if item["code"] == "USD"]
    buy, sell = float(usd["buyValue"]), float(usd["sellValue"])
    if not 0 < buy <= sell < float("inf"):
        raise ValueError("美元報關匯率異常")
    return start, end, buy, sell


def update_customs_sheet(book, today):
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Font, PatternFill

    title = "美元報關匯率"
    sheet = book[title] if title in book.sheetnames else book.create_sheet(title)
    history = []
    try:
        history = customs_history(today)
    except (requests.RequestException, ValueError, KeyError, TypeError) as error:
        print(f"歷史報關匯率未更新：{error}")
    try:
        start, end, buy, sell = history[0] if history else fetch_customs_usd(today)
        period = f"美元 USD  ｜  {start:%Y/%m/%d} 至 {end:%Y/%m/%d}"
    except (requests.RequestException, ValueError, KeyError, TypeError) as error:
        print(f"當旬美元報關匯率未取得：{error}")
        period = f"美元 USD  ｜  {today:%Y/%m/%d} 當旬資料未取得"
        buy = sell = None
    sheet.merge_cells("A1:B1")
    sheet["A1"] = period
    sheet["A1"].comment = Comment(CUSTOMS_URL, "關港貿單一窗口 GC331")
    sheet["A2"], sheet["B2"] = "買進匯率（對台幣）", "賣出匯率（對台幣）"
    sheet["A3"], sheet["B3"] = buy, sell
    sheet.sheet_properties.tabColor = "087A74"
    for col in "AB":
        sheet.column_dimensions[col].width = 26
        sheet[col + "3"].number_format = "0.00###"
    for row, color in enumerate(("16405B", "087A74", "E5F4F2"), 1):
        sheet.row_dimensions[row].height = 32
        for cell in sheet[row][:2]:
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill = PatternFill("solid", fgColor=color)
            cell.font = Font(name="Microsoft JhengHei", bold=True,
                             size=15 if row == 3 else 11,
                             color="16405B" if row == 3 else "FFFFFF")
    if not history:
        sheet["A4"] = "歷史資料未更新"
        return
    sheet["A4"] = None
    if sheet.max_row >= 5:
        sheet.delete_rows(5, sheet.max_row - 4)
    sheet.freeze_panes = "A6"
    sheet.column_dimensions["C"].width = sheet.column_dimensions["D"].width = 19
    sheet.append(["適用起日", "適用迄日", "買進（台幣）", "賣出（台幣）"])
    for cell in sheet[5]:
        cell.fill = PatternFill("solid", fgColor="16405B")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")
    sheet["A5"].comment = Comment("\n".join(HISTORY_URL.format(y) for y in
                                  (today.year, today.year - 1)), "關港貿單一窗口 GC331")
    for index, record in enumerate(history, 6):
        sheet.append(record)
        for cell in sheet[index][:4]:
            cell.number_format = "yyyy/mm/dd" if cell.column <= 2 else "0.000##"
            cell.alignment = Alignment(horizontal="center")
            if index % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="E5F4F2")
    sheet.auto_filter.ref = f"A5:D{sheet.max_row}"


def fetch_rates(pages=None, year=None):
    year = year or taipei_today().year
    rates = {}
    url = URL
    with requests.Session() as session:
        for page in page_numbers(1):
            if page > 1:
                time.sleep(1)
            try:
                response = session.get(url, timeout=(8, 20))
            except (requests.Timeout, requests.ConnectionError):
                time.sleep(1)
                response = session.get(url, timeout=(8, 30))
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
            if pages is None and min(rates) < str(year):
                break
            if pages is not None and page >= pages:
                break
            path = f"lp-645-1-{page + 1}-20.html"
            if not soup.find("a", href=path):
                if pages is None:
                    raise ValueError("央行分頁中斷，未取得完整年度")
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


def taipei_today():
    return datetime.now(timezone(timedelta(hours=8))).date()


def bot_browser_html(url):
    try:
        from playwright.sync_api import sync_playwright, Error
    except ImportError as error:
        raise ValueError("缺少 Playwright") from error
    try:
        with sync_playwright() as driver:
            browser = driver.chromium.launch(channel="msedge", headless=False)
            try:
                page = browser.new_page(locale="zh-TW")
                page.goto(url, wait_until="domcontentloaded", timeout=30000)
                page.locator("tbody tr").filter(has_text="USD").first.wait_for(
                    state="attached", timeout=45000)
                return page.content()
            finally:
                browser.close()
    except (Error, OSError) as error:
        raise ValueError("Edge 未能載入臺銀牌告") from error


def fetch_bot(day):
    url = "https://rate.bot.com.tw/xrt/all/" + day.replace("/", "-")
    local = Path("bot-" + day.replace("/", "-") + ".html")
    if local.is_file():
        content = local.read_bytes()
        url += f"（本機檔案 {local.name}）"
    else:
        try:
            response = requests.get(url, timeout=12)
            response.raise_for_status()
            return parse_bot(response.content, day, url)
        except (requests.RequestException, ValueError):
            try:
                content = bot_browser_html(url)
            except ValueError as error:
                raise ValueError(f"{error}，請將 {url} 另存為 {local.name} 後重試") from error
    return parse_bot(content, day, url)


def parse_bot(content, day, url):
    soup = BeautifulSoup(content, "html.parser")
    if day not in soup.get_text() and day.replace("/", "-") not in soup.get_text():
        raise ValueError("臺銀未回傳指定日期")
    quotes = {}
    for tr in soup.select("tbody tr"):
        cells = [td.get_text(strip=True) for td in tr.find_all("td", recursive=False)]
        if len(cells) < 5:
            continue
        code = re.search(r"\b(USD|HKD|CNY)\b", cells[0])
        if (code and all(re.fullmatch(r"[0-9]+(?:[.][0-9]+)?", v) for v in cells[3:5])
                and 0 < float(cells[3]) <= float(cells[4]) < float("inf")):
            quotes[code[1]] = (*cells[3:5], url)
    if len(quotes) != 3:
        raise ValueError("臺銀即期報價不完整")
    return [day, *(quotes[c] for c in ("USD", "HKD", "CNY"))]


def ensure_bot_sheet(book, today, rows, annual):
    from decimal import Decimal
    from openpyxl.comments import Comment

    title = "臺銀即期平均價"
    year = today.year
    if title in book.sheetnames:
        sheet = book[title]
        first = sheet["A2"].value
        old_year = first.year if isinstance(first, datetime) else str(first)[:4]
        if str(old_year) != str(year):
            sheet.title = f"{title} {old_year}"
            sheet = book.create_sheet(title, 1)
    else:
        sheet = book.create_sheet(title, 1)
    history = {int(item[0][5:7]): item for item in BOT_2026 if item[0].startswith(str(year))}
    ends = {}
    if annual:
        for day, _ in rows:
            ends.setdefault(int(day[5:7]), day)
    last = date(year, today.month, monthrange(year, today.month)[1])
    while last.weekday() >= 5:
        last -= timedelta(days=1)
    if annual and today >= last:
        ends[today.month] = last.strftime("%Y/%m/%d")
    sheet["A1"], sheet["B1"], sheet["C1"], sheet["D1"] = "月底牌告日", "美金 (USD)", "港幣 (HKD)", "人民幣 (CNY)"
    missing = []
    for month in range(1, 13):
        row = month + 1
        cell = sheet.cell(row, 1)
        filled = isinstance(cell.value, datetime) and cell.value.month == month and all(
                sheet.cell(row, col).value is not None for col in range(2, 5))
        if filled and not (annual and month == today.month and today >= last):
            continue
        if month > today.month or (month == today.month and (today < last or not annual)):
            cell.value = f"{year}/{month:02d}（待公布）"
            continue
        item = history.get(month)
        if not item and month in ends:
            try:
                time.sleep(0.5)
                item = fetch_bot(ends[month])
            except (requests.RequestException, ValueError, OSError) as error:
                print(f"臺銀 {ends[month]}：{error}")
        if not item:
            if filled:
                print(f"臺銀 {month} 月未更新，保留原值")
                continue
            cell.value = f"{year}/{month:02d}（待補）"
            missing.append(str(month))
            continue
        day, *quotes = item
        cell.value = datetime.strptime(day, "%Y/%m/%d")
        cell.number_format = "yyyy/mm/dd"
        for col, (buy, sell, url) in enumerate(quotes, 2):
            cell = sheet.cell(row, col, (Decimal(buy) + Decimal(sell)) / 2)
            cell.number_format = "0.000"
            cell.comment = Comment(f"{day} 臺銀即期（買入 {buy} + 賣出 {sell}）÷ 2\n{url}", "臺銀牌告")
            cell.comment.width = 390
    if missing:
        print("臺銀待補月份：" + "、".join(missing))
    sheet.freeze_panes = "B2"
    sheet.sheet_properties.tabColor = "C00040"
    for cell in sheet[1]:
        cell.style = "Headline 3"
        sheet.column_dimensions[cell.column_letter].width = 23
    return sheet


def update_cbc_sheet(book, today, pages):
    source = fetch_rates(pages, today.year)
    rows = source if pages else [
        row for row in source if str(today.year) <= row[0] <= today.strftime("%Y/%m/%d")
    ]
    # Keep unpublished dates out of the BOT month-end lookup.
    today_key = today.strftime("%Y/%m/%d")
    latest = next((item for item in source if item[0] <= today_key), None)
    add_today = today.weekday() < 5 and latest and latest[0] < today_key
    offset = source.index(rows[0]) if rows else 0
    if "央行匯率" in book.sheetnames:
        sheet = book["央行匯率"]
        sheet.delete_rows(1, sheet.max_row)
    else:
        sheet = book.create_sheet("央行匯率", 0)
    sheet.append(["日期", "NTD/USD"])
    if add_today:
        sheet.append([today, float(latest[1])])
        sheet["A2"].number_format = "yyyy/mm/dd"
        sheet["B2"].number_format = "0.000"
    # Dates are newest first. Pair each date with the preceding trading day's rate.
    for index, (date, _) in enumerate(rows):
        previous = float(source[offset + index + 1][1]) if offset + index + 1 < len(source) else None
        sheet.append([datetime.strptime(date, "%Y/%m/%d"), previous])
        sheet.cell(sheet.max_row, 1).number_format = "yyyy/mm/dd"
        sheet.cell(sheet.max_row, 2).number_format = "0.000"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.column_dimensions["A"].width = 16
    sheet.column_dimensions["B"].width = 15
    if add_today:
        print(f"{today_key} 使用最近公布的 {latest[0]} 匯率")
        rows = [(today_key, None)] + rows
    if rows:
        print(f"{rows[-1][0]} 至 {rows[0][0]}")
    else:
        print(f"{today.year} 年尚無央行牌告")
    return rows[1:] if add_today else rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pages", type=int, default=None, help="最多抓取頁數，預設抓取當年度")
    parser.add_argument("--output", default="cbc_rates.xlsx", help="Excel 路徑")
    args = parser.parse_args()
    if args.pages is not None and args.pages < 1:
        parser.error("頁數必須大於 0")
    if not args.output.lower().endswith(".xlsx"):
        parser.error("輸出檔名須以 .xlsx 結尾")
    try:
        today = taipei_today()
        if Path(args.output).is_file():
            book = load_workbook(args.output)
        else:
            book = Workbook()
            book.active.title = "央行匯率"
        try:
            rows = update_cbc_sheet(book, today, args.pages)
        except (requests.RequestException, ValueError) as error:
            reason = "連線逾時" if isinstance(error, requests.Timeout) else str(error)
            print(f"央行匯率未更新（{reason}），請稍後重試。")
            rows = []
            if "央行匯率" in book.sheetnames and book["央行匯率"]["A1"].value is None:
                book["央行匯率"]["A1"] = "央行資料尚未取得"
        ensure_bot_sheet(book, today, rows, args.pages is None)
        update_customs_sheet(book, today)
        with NamedTemporaryFile(dir=Path(args.output).parent, suffix=".xlsx", delete=False) as tmp:
            temp = Path(tmp.name)
        try:
            book.save(temp)
            temp.replace(args.output)
        finally:
            temp.unlink(missing_ok=True)
    except (requests.RequestException, ValueError, OSError) as error:
        parser.exit(1, f"下載或儲存失敗：{error}\n")
    print(f"已儲存至 {args.output}")


if __name__ == "__main__":
    main()



