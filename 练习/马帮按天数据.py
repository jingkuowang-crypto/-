import json
import re
import time
import os
from datetime import datetime, timedelta
from collections import OrderedDict

import requests
import urllib3
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# 禁用代理
os.environ['NO_PROXY'] = '*'
os.environ['no_proxy'] = '*'
PROXIES = {"http": None, "https": None}


# ============================================================
# 配置
# ============================================================
USERNAME = "15101115113"
PASSWORD = "Wjk.15101115113"

# 时间范围
START_DATE = "2025-01-01"
END_DATE = datetime.now().strftime("%Y-%m-%d")


# 每段天数（API限制31天）
SEGMENT_DAYS = 30

# 每页条数
ROWS_PER_PAGE = 2000



# API地址
SSO_LOGIN_URL = "https://api-private.mabangerp.com/sso/api/v1/login"
OLD_TOKEN_LOGIN = "https://private.mabangerp.com/index.php?mod=main.tokenLogin"
OLD_DO_LOGIN = "https://private.mabangerp.com/index.php?mod=main.doLogin"
DATA_URL = "https://private.mabangerp.com/index.php?mod=reports.daySaleByProduct"


# ============================================================
# 1. 登录获取Token
# ============================================================
def get_token():
    headers = {
        "Accept": "application/json, text/plain, */*",
        "Content-Type": "application/json",
        "Origin": "https://amazon-private.mabangerp.com",
        "Referer": "https://amazon-private.mabangerp.com/",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "lang": "zh",
    }
    data = {
        "username": USERNAME,
        "password": PASSWORD,
        "verificationSource": 1,
        "projectId": "amz"
    }
    response = requests.post(
        SSO_LOGIN_URL,
        headers=headers,
        data=json.dumps(data, separators=(",", ":")),
        timeout=(7, 10),
        verify=False,
        proxies=PROXIES
    ).json()

    return response["data"]["employeeInfo"]["token"]


# ============================================================
# 2. 登录旧版系统
# ============================================================
def login_old_system(token):
    session = requests.Session()
    session.verify = False
    session.trust_env = False
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36",
    })

    session.get(f"{OLD_TOKEN_LOGIN}&token={token}", timeout=(10, 30), proxies=PROXIES)
    resp = session.post(
        OLD_DO_LOGIN,
        data={
            "username": USERNAME,
            "password": PASSWORD,
            "token": token
        },
        timeout=(10, 30),
        headers={
            "X-Requested-With": "XMLHttpRequest",
            "Referer": "https://private.mabangerp.com/index.php?mod=login"
        },
        proxies=PROXIES,
    )


    return session


# ============================================================
# 3. 解析表头，提取日期列
# ============================================================
def parse_table_head(head_html):
    """从表头HTML中提取日期列表"""
    ths = re.findall(r'<th[^>]*>(.*?)</th>', head_html, re.DOTALL)
    th_texts = [re.sub(r'<[^>]+>', '', t).strip() for t in ths]
    # 日期列格式: YYYY-MM-DD
    dates = [t for t in th_texts if re.match(r'\d{4}-\d{2}-\d{2}', t)]
    return dates


# ============================================================
# 4. 解析表格数据
# ============================================================
def parse_table(html_str, dates):
    """
    解析tableContent HTML，提取每行数据。
    
    列结构:
      td[0] = 商品信息（图片+SKU+品名）
      td[1] = 店铺
      td[2] = 库存
      td[3] = 总销量
      td[4..4+len(dates)-1] = 每日销量
      td[-1] = 操作（忽略）
    """
    soup = BeautifulSoup(html_str, "lxml")
    rows = []

    for tr in soup.find_all("tr"):
        tds = tr.find_all("td", recursive=False)
        if len(tds) < 5:
            continue

        # td[0]: 商品信息
        p_tags = tds[0].find_all("p")
        sku = p_tags[0].get_text(strip=True) if len(p_tags) > 0 else ""
        product_name = p_tags[1].get_text(strip=True) if len(p_tags) > 1 else ""

        # td[1]: 店铺
        shop = tds[1].get_text(strip=True)
        # td[2]: 库存
        stock = tds[2].get_text(strip=True)
        # td[3]: 总销量
        total_sales = tds[3].get_text(strip=True)

        # 每日销量
        daily_data = {}
        for i, date in enumerate(dates):
            td_idx = 4 + i
            if td_idx < len(tds):
                daily_data[date] = tds[td_idx].get_text(strip=True)

        row = {
            "库存SKU": sku,
            "品名": product_name,
            "店铺": shop,
            "库存": stock,
            "总销量": total_sales,
        }
        row.update(daily_data)
        rows.append(row)

    return rows


# ============================================================
# 5. 分段获取数据
# ============================================================
def fetch_segment(session, start, end):
    """获取一个时间段的数据（不超过31天）"""
    all_rows = []
    page = 1
    total = 0
    dates = []

    while True:
        post_data = {
            "formType": "1",
            "searchType": "stockSku",
            "operate": "eq",
            "orderByField": "",
            "orderByValue": "",
            "supplierId": "",
            "salesSwitch": "",
            "historyType": "1",
            "timeKey": "payTime",
            "timeStart": start,
            "timeEnd": end,
            "timeStart2": "2021-12-01",
            "timeEnd2": "2021-12-31",
            "timeStart3": "2019-12-01",
            "timeEnd3": "2019-12-31",
            "searchValue": "",
            "page": str(page),
            "rowsPerPage": str(ROWS_PER_PAGE),
        }

        try:
            resp = session.post(DATA_URL, data=post_data, timeout=(30, 120),
                headers={
                    "Referer": "https://private.mabangerp.com/index.php?mod=reports.daySaleByProduct",
                    "Accept": "application/json, text/javascript, */*; q=0.01",
                    "X-Requested-With": "XMLHttpRequest",
                },
                proxies=PROXIES,
            )
            result = resp.json()

        except Exception as e:
            print(f"    请求失败: {e}")
            break

        if not result.get("success"):
            print(f"    API失败: {result.get('message')}")
            break

        # 第一次请求时解析表头
        if not dates:
            dates = parse_table_head(result.get("tableHead", ""))

        table_content = result.get("tableContent", "")
        rows = parse_table(table_content, dates)

        # 提取总记录数
        page_html = result.get("pageHtml", "")
        total_match = re.search(r'共<span class="semibold">(\d+)</span>', page_html)
        if total_match:
            total = int(total_match.group(1))

        if not rows:
            break

        all_rows.extend(rows)
        print(f"    第{page}页: {len(rows)}行, 累计 {len(all_rows)}/{total}")

        if len(all_rows) >= total or len(rows) < ROWS_PER_PAGE:
            break

        page += 1
        time.sleep(0.3)

    return all_rows, dates


# ============================================================
# 6. 生成时间段
# ============================================================



# ============================================================
# 7. 主程序
# ============================================================
if __name__ == "__main__":

    # 1. 登录
    token = get_token()
    session = login_old_system(token)

    # # 2. 生成时间段
    # segments = generate_segments(START_DATE, END_DATE)

    # 3. 分段获取数
    all_sku_data = OrderedDict()
    all_dates = []


    today = datetime.today()


    current_month_start = today.replace(day=1).strftime('%Y-%m-%d')
    current_month_end = today.strftime('%Y-%m-%d')


    last_day_of_prev_month = (today.replace(day=1) - timedelta(days=1))
    prev_month_start = last_day_of_prev_month.replace(day=1).strftime('%Y-%m-%d')
    prev_month_end = last_day_of_prev_month.strftime('%Y-%m-%d')

    bb = {}
    bb[current_month_start] = current_month_end
    bb[prev_month_start] = prev_month_end


    for i, (seg_start, seg_end) in enumerate(bb.items()):
        print(i, seg_start, seg_end)
        rows, dates = fetch_segment(session, seg_start, seg_end)
        # print(rows, dates)
        df = pd.DataFrame(rows)
        first_ym_col = next(col for col in df.columns if '-' in str(col))

        # 提取年月（假设就是列名本身）
        ym = pd.to_datetime(first_ym_col).strftime('%Y年%m月')
        df.to_excel(rf"\\Ds220\影刀开发组\数据下载\精益部\目标销量跟踪表数据源\销量数据源\全平台_销量统计_{ym}.xlsx", index = False)

