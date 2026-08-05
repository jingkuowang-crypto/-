# 使用提醒:
# 1. xbot包提供软件自动化、数据表格、Excel、日志、AI等功能
# 2. package包提供访问当前应用数据的功能，如获取元素、访问全局变量、获取资源文件等功能
# 3. 当此模块作为流程独立运行时执行main函数
# 4. 可视化流程中可以通过"调用模块"的指令使用此模块

import json
import random
import time
from datetime import datetime
from typing import *

import pandas as pd
import requests
import xbot
from dateutil.relativedelta import relativedelta
from xbot import print, sleep

from . import package
from .package import variables as glv

try:
    from xbot.app.logging import trace as print
except Exception:
    from xbot import print


REQUEST_TIMEOUT = (20, 60)
MAX_RETRIES = 5
RETRY_BASE_SECONDS = 3

session = requests.Session()


def main(args):
    return get_data()


def post_json_with_retry(url, headers, data, retries=MAX_RETRIES):
    """请求马帮接口，遇到连接/读取超时或临时网络错误时自动重试。"""
    last_error = None

    for attempt in range(1, retries + 1):
        try:
            response = session.post(
                url,
                headers=headers,
                data=data,
                timeout=REQUEST_TIMEOUT
            )
            response.raise_for_status()
            return response.json()
        except requests.exceptions.Timeout as exc:
            last_error = exc
            wait_seconds = min(30, attempt * RETRY_BASE_SECONDS + random.random())
            print(f"请求超时，第 {attempt}/{retries} 次重试，等待 {wait_seconds:.1f} 秒：{url}")
            time.sleep(wait_seconds)
        except requests.exceptions.RequestException as exc:
            last_error = exc
            wait_seconds = min(30, attempt * RETRY_BASE_SECONDS + random.random())
            print(f"请求失败，第 {attempt}/{retries} 次重试，等待 {wait_seconds:.1f} 秒：{exc}")
            time.sleep(wait_seconds)
        except ValueError as exc:
            raise RuntimeError(f"接口返回内容不是合法 JSON：{url}") from exc

    raise RuntimeError(f"请求多次失败：{url}，最后错误：{last_error}")


def get_current_and_past_dates():
    def _calculate_dates():
        now = datetime.now()
        today_str = now.strftime("%Y-%m-%d")

        # relativedelta 会自动处理月份天数不一致的情况（如5月31日的三个月前是2月28/29日）
        past_date = now - relativedelta(months=3)
        past_str = past_date.strftime("%Y-%m-%d")

        return today_str, past_str

    try:
        today_date, three_months_ago = _calculate_dates()
    except Exception as e:
        raise RuntimeError(f"日期计算失败: {str(e)}")

    return today_date, three_months_ago


def get_token():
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
        "sec-ch-ua": "\"Chromium\";v=\"148\", \"Google Chrome\";v=\"148\", \"Not/A)Brand\";v=\"99\"",
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": "\"Windows\""
    }
    url = "https://api-private.mabangerp.com/sso/api/v1/login"
    data = {
        "username": "15101115113",
        "password": "Wjk.15101115113",
        "verificationSource": 1,
        "projectId": "amz"
    }
    data = json.dumps(data, separators=(',', ':'))
    response = post_json_with_retry(url, headers, data)

    try:
        token = response["data"]["employeeInfo"]["token"]
    except KeyError as exc:
        raise RuntimeError(f"登录接口未返回 token：{response}") from exc

    print("登录成功，已获取 token")
    return token


def build_api_headers(token):
    return {
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "zh-CN,zh;q=0.9,en-US;q=0.8,en;q=0.7",
        "Authorization": f"Bearer {token}",
        "Cache-Control": "no-cache",
        "Connection": "keep-alive",
        "Content-Type": "application/json",
        "Origin": "https://amazon-private.mabangerp.com",
        "Pragma": "no-cache",
        "ProjectId": "erp",
        "Referer": "https://amazon-private.mabangerp.com/",
        "Sec-Fetch-Dest": "empty",
        "Sec-Fetch-Mode": "cors",
        "Sec-Fetch-Site": "same-site",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36",
        "lang": "zh",
        "sec-ch-ua": "\"Not;A=Brand\";v=\"8\", \"Chromium\";v=\"150\", \"Google Chrome\";v=\"150\"",
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": "\"Windows\""
    }


def get_response_data_list(response, url):
    try:
        return response["data"]["data"]
    except KeyError as exc:
        raise RuntimeError(f"接口返回结构异常：{url}，返回内容：{response}") from exc


def get_data_v2(token, shippNoParam):
    headers = build_api_headers(token)
    url = "https://api-private.mabangerp.com/fba/api/v1/fbaShippDimension/getShippNoInfo"
    content = []
    i = 1

    while True:
        data = {
            "shippNoParam": shippNoParam,
            "page": i,
            "prePage": 20,
            "msku": "",
            "trade_name": "",
            "fnsku": "",
            "title": "",
            "sku": "",
            "asin": ""
        }
        data = json.dumps(data, separators=(',', ':'))
        response = post_json_with_retry(url, headers, data)
        rows = get_response_data_list(response, url)

        if len(rows) == 0:
            return content

        content += rows
        time.sleep(random.uniform(0.5, 1.5))
        i += 1


def get_data():
    token = get_token()
    date_range = get_current_and_past_dates()
    headers = build_api_headers(token)
    url = "https://api-private.mabangerp.com/fba/api/v1/fbaShippDimension/getShippNoList"
    i = 1
    content = []

    while True:
        data = {
            "page": i,
            "prePage": 200,
            "status": [
                {
                    "value": "WORKING"
                },
                {
                    "value": "IN_TRANSIT"
                },
                {
                    "value": "SHIPPED"
                }
            ],
            "create_time_start": date_range[1],
            "create_time_end": date_range[0]
        }
        data = json.dumps(data, separators=(',', ':'))
        response = post_json_with_retry(url, headers, data)
        rows = get_response_data_list(response, url)

        if len(rows) == 0:
            break

        content += rows
        time.sleep(random.uniform(0.5, 1.5))
        i += 1

    contents = []
    for item in content:
        item_content = get_data_v2(token, item["shippNo"])
        for get_item in item_content:
            print(f"已完成{get_item}")
            new_data = {
                "货件单号": get_item["shippNo"],
                "msku": get_item["msku"],
                "标题": get_item["title"],
                "asin": get_item["asin"],
                "FNSKU": get_item["FNSKU"],
                "sku": get_item["sku"],
                "品名": get_item["shippName"],
                "申报量": get_item["applyQuantity"],
                "已发货": get_item["deliveryQuantity"],
                "签收量": get_item["receivedQuantity"],
                "申发差异": get_item["applyForQuantity"],
                "更新时间": get_item["updateTime"],
                "操作": get_item["overTime"]
            }
            contents.append(new_data)

    df = pd.DataFrame(contents)
    with pd.ExcelWriter(
        r"\\ds220\影刀开发组\数据下载\精益部\亚马逊\FBA货件数据源.xlsx",
        mode="a",
        engine="openpyxl",
        if_sheet_exists="overlay"
    ) as writer:
        df.to_excel(writer, sheet_name="货件_里", index=False)

    print(f"导出完成，共 {len(contents)} 条明细")
    return contents
