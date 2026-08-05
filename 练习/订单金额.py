import json
import re
import time
import os
from datetime import datetime, timedelta

import requests
import urllib3
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# ============================================================
# 配置
# ============================================================
USERNAME = "15101115113"
PASSWORD = "Wjk.15101115113"



# API地址
SSO_LOGIN_URL = "https://api-private.mabangerp.com/sso/api/v1/login"
OLD_LOGIN_PAGE = "https://private.mabangerp.com/index.php?mod=main.tokenLogin"
OLD_DO_LOGIN = "https://private.mabangerp.com/index.php?mod=main.doLogin"
DATA_URL = "https://private.mabangerp.com/index.php?mod=reports.goodsItemSalesProduct"

# 每页条数
ROWS_PER_PAGE = 2000


# ============================================================
# 1. 登录获取Token（新版API）
# ============================================================
def get_token():
    """登录新版API，返回tokenn"""
    headers = {
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "zh-CN,zh;q=0.9,en-US;q=0.8,en;q=0.7",
        "Cache-Control": "no-cache",
        "Connection": "keep-alive",
        "Content-Type": "application/json",
        "Origin": "https://amazon-private.mabangerp.com",
        "Pragma": "no-cache",
        "Referer": "https://amazon-private.mabangerp.com/",
        "Sec-Fetch-Dest": "empty",
        "Sec-Fetch-Mode": "cors",
        "Sec-Fetch-Site": "same-site",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36",
        "lang": "zh",
        "sec-ch-ua": '"Chromium";v="148", "Google Chrome";v="148", "Not/A)Brand";v="99"',
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": '"Windows"',
    }
    data = {
        "username": USERNAME,
        "password": PASSWORD,
        "verificationSource": 1,
        "projectId": "amz",
    }
    data = json.dumps(data, separators=(",", ":"))
    response = requests.post(
        SSO_LOGIN_URL, headers=headers, data=data, timeout=(7, 10), verify=False
    ).json()
    print(f"  新版登录成功: {response['data']['employeeInfo']['name']}")
    return response["data"]["employeeInfo"]["token"]


# ============================================================
# 2. 登录旧版系统
# ============================================================
def login_old_system(token):
    """用token登录旧版马帮ERP系统，返回已认证的session"""
    session = requests.Session()
    session.verify = False
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36",
    })

    # 第1步: GET main.tokenLogin 获取初始session
    session.get(
        f"{OLD_LOGIN_PAGE}&token={token}",
        timeout=(10, 30),
    )

    # 第2步: POST main.doLogin 完成登录
    login_data = {
        "username": USERNAME,
        "password": PASSWORD,
        "token": token,
    }
    resp = session.post(
        OLD_DO_LOGIN,
        data=login_data,
        timeout=(10, 30),
        headers={
            "X-Requested-With": "XMLHttpRequest",
            "Referer": "https://private.mabangerp.com/index.php?mod=login",
        },
    )
    result = resp.json()
    if result.get("success"):
        print("  旧版系统登录成功")
    else:
        print(f"  旧版系统登录失败: {result.get('message')}")
    return session


# ============================================================
# 3. 解析表格HTML，提取6列数据
# ============================================================
def parse_table(html_str):
    """
    解析tableContent HTML，提取每一行的6列数据。
    
    列位置:
      td[1] = 平台
      td[2] = 店铺
      td[3] = SKU(第一个p) + 品名(第二个p)
      td[13] = 付款时间
      td[37] = 收入-合计
    """
    soup = BeautifulSoup(html_str, "lxml")
    rows = []

    for tr in soup.find_all("tr", class_="view-select"):
        tds = tr.find_all("td", recursive=False)
        if len(tds) < 38:
            continue

        # td[3]: SKU和品名
        p_tags = tds[3].find_all("p")
        sku = p_tags[0].get_text(strip=True) if len(p_tags) > 0 else ""
        product_name = p_tags[1].get_text(strip=True) if len(p_tags) > 1 else ""

        row = {
            "平台": tds[1].get_text(strip=True),
            "店铺": tds[2].get_text(strip=True),
            "SKU": sku,
            "品名": product_name,
            "支付时间": tds[13].get_text(strip=True),
            "收入-合计": tds[37].get_text(strip=True),
            "销量": tds[28].get_text(strip=True),
            "退款金额": tds[50].get_text(strip=True),
        }
        rows.append(row)

    return rows


# ============================================================
# 4. 分页获取全部数据
# ============================================================
def fetch_all_data(session, time_start, time_end):
    """分页拉取全部数据"""
    all_rows = []
    page = 1
    total = 0

    while True:
        post_data = {
            "formType": "",
            "platformOrShop": "country",
            "table": "country",
            "historyType": "1",
            "timeStart": time_start,
            "timeEnd": time_end,
            "timeStart2": "2021-12-01 00:00:00",
            "timeEnd2": "2021-12-31 23:59:59",
            "timeStart3": "2019-12-01 00:00:00",
            "timeEnd3": "2019-12-31 23:59:59",
            "isGift": "",
            "isSettle": "",
            "searchTypeNew": "itemTotalCost",
            "minValue": "",
            "maxValue": "",
            "searchValue": "",
            "timeKey": "paidTime",
            "searchType": "platformOrderId",
            "operate": "=",
            "currency": "RMB",
            "orderByField": "",
            "orderByValue": "",
            "fbaFlag": "",
            "page": str(page),
            "rowsPerPage": str(ROWS_PER_PAGE),
        }

        print(f"  正在获取第 {page} 页 (每页{ROWS_PER_PAGE}条)...")

        try:
            resp = session.post(
                DATA_URL,
                data=post_data,
                timeout=(20, 70),
                headers={
                    "Referer": "https://private.mabangerp.com/index.php?mod=reports.goodsItemSalesProduct",
                    "Accept": "application/json, text/javascript, */*; q=0.01",
                    "X-Requested-With": "XMLHttpRequest",
                },
            )
            result = resp.json()
        except Exception as e:
            print(f"  请求失败: {e}")
            break

        if not result.get("success"):
            print(f"  API返回失败: {result.get('message')}")
            break

        table_content = result.get("tableContent", "")
        rows = parse_table(table_content)

        # 提取总记录数
        page_html = result.get("pageHtml", "")
        total_match = re.search(r'共<span class="semibold">(\d+)</span>', page_html)
        if total_match:
            total = int(total_match.group(1))

        if not rows:
            print(f"  第 {page} 页无数据，停止")
            break

        all_rows.extend(rows)
        print(f"  获取 {len(rows)} 行，累计 {len(all_rows)}/{total}")

        if len(all_rows) >= total or len(rows) < ROWS_PER_PAGE:
            break

        page += 1
        time.sleep(0.5)

    print(f"\n数据获取完成: 共 {len(all_rows)} 条记录 (总计 {total})")
    return all_rows


# ============================================================
# 5. 导出Excel
# ============================================================
def export_to_excel(rows, output_path, time_start, time_end):


    df = pd.DataFrame(rows)

    # 收入-合计转数值
    df["收入-合计"] = pd.to_numeric(
        df["收入-合计"].replace({"--": None, "-": None, "": None}),
        errors="coerce",
    )

    # 写入Excel
    sheet_name = f"销售数据_{time_start[:10]}~{time_end[:10]}"
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name[:31], index=False)

        # 自动调整列宽
        worksheet = writer.sheets[sheet_name[:31]]
        for idx, col in enumerate(df.columns, 1):
            max_len = max(
                df[col].astype(str).map(lambda x: len(str(x).encode("utf-8"))).max()
                if len(df) > 0
                else 0,
                len(str(col).encode("utf-8")),
            )
            col_letter = get_column_letter(idx)
            worksheet.column_dimensions[col_letter].width = min(max_len + 4, 40)

    print(f"\nExcel已导出: {output_path}")
    print(f"  数据行数: {len(df)}")
    print(f"  数据列数: {len(df.columns)}")
    print(f"  时间范围: {time_start} ~ {time_end}")


# ============================================================
# 主程序
# ============================================================
if __name__ == "__main__":
    # 计算时间范围: 当天及前60天
    today = datetime.now() - timedelta(days=1)
    start_date = today - timedelta(days=59)
    print(start_date)

    time_start = start_date.strftime("%Y-%m-%d 00:00:00")
    time_end = today.strftime("%Y-%m-%d 23:59:59")
    # time_start = "2026-01-01 00:00:00"
    # time_end = "2026-07-27 23:59:59"

    print("=" * 60)
    print("马帮ERP旧版 - 商品销售报表数据获取")
    print(f"时间范围: {time_start} ~ {time_end}")
    print("=" * 60)

    # 1. 登录获取token
    print("\n[1/4] 登录新版API获取Token...")
    token = get_token()

    # 2. 登录旧版系统
    print("\n[2/4] 登录旧版系统...")
    session = login_old_system(token)

    # 3. 获取数据
    print(f"\n[3/4] 获取数据...")
    rows = fetch_all_data(session, time_start, time_end)
    rows = pd.DataFrame(rows)

    # df = pd.read_csv(r'\\Ds220\影刀开发组\数据下载\精益部\目标销量跟踪表数据源\商品销量报表_商品明细.csv', encoding='gbk')
    # df['支付时间'] = pd.to_datetime(df['支付时间'], errors="coerce")
    # df_filtered = df[df['支付时间'] < start_date]
    
    # 拉取新数据变量
    # final_data = pd.concat( [df_filtered, rows], axis = 0)
    rows.to_csv(r'\\Ds220\影刀开发组\数据下载\精益部\目标销量跟踪表数据源\商品销量报表_商品明细.csv',index = False)

    print("\n" + "=" * 60)
    print("完成!")
    print("=" * 60)
