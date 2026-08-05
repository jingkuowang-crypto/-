# 使用提醒:
# 1. xbot包提供软件自动化、数据表格、Excel、日志、AI等功能
# 2. package包提供访问当前应用数据的功能，如获取元素、访问全局变量、获取资源文件等功能
# 3. 当此模块作为流程独立运行时执行main函数
# 4. 可视化流程中可以通过"调用模块"的指令使用此模块

import xbot
from xbot import print, sleep
try:
    from . import package
    from .package import variables as glv
except Exception:
    import package
    from package import variables as glv

def main(args):
    input_date = None
    if isinstance(args, dict):
        input_date = (
            args.get("data")
            or args.get("date")
            or args.get("input_date")
            or args.get("new_itme_text")
        )
    elif args:
        input_date = str(args)

    if not input_date:
        input_date = datetime.now().strftime("%Y-%m-%d")

    return get_data(input_date)

import requests
import json
import pandas as pd
import sys
import os
import gc
import time


current_dir = os.path.dirname(os.path.abspath(__file__))
if current_dir not in sys.path:
    sys.path.insert(0, current_dir)
from js_hash_function import h_js_style


from datetime import datetime, timedelta

from typing import *
try:
    from xbot.app.logging import trace as print
except:
    from xbot import print


REQUEST_TIMEOUT = (60, 120)
MAX_RETRIES = 5
RETRY_BASE_SECONDS = 5


def request_json(url, headers, data):
    last_error = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = requests.post(url, headers=headers, data=data, timeout=REQUEST_TIMEOUT)
            break
        except requests.exceptions.RequestException as exc:
            last_error = exc
            if attempt >= MAX_RETRIES:
                raise RuntimeError(f"请求接口失败：{url}，已重试 {MAX_RETRIES} 次，最后错误：{exc}") from exc

            wait_seconds = min(60, RETRY_BASE_SECONDS * attempt)
            print(f"请求接口失败，第 {attempt}/{MAX_RETRIES} 次，{wait_seconds} 秒后重试：{url}，错误：{exc}")
            time.sleep(wait_seconds)
    else:
        raise RuntimeError(f"请求接口失败：{url}，最后错误：{last_error}")

    try:
        return response.json()
    except ValueError as exc:
        raise RuntimeError(f"接口返回不是合法 JSON：{url}，HTTP状态码：{response.status_code}，返回内容：{response.text[:500]}") from exc


def require_response_data(response, url):
    if not isinstance(response, dict) or "data" not in response:
        raise RuntimeError(f"接口返回缺少 data：{url}，返回内容：{response}")
    return response["data"]


def get_date_ranges(input_date):
    target_date = datetime.strptime(input_date, "%Y-%m-%d")
    base_date = target_date - timedelta(days=2)

    def _format_range(end_date, days_count):
        """
        计算并格式化日期范围：结束日期, 开始日期
        """
        start_date = end_date - timedelta(days=days_count)
        return end_date.strftime('%Y-%m-%d'), start_date.strftime('%Y-%m-%d')

    
    yesterday_range = base_date.strftime('%Y-%m-%d'), base_date.strftime('%Y-%m-%d')
 
    last_7_days_range = _format_range(base_date, 6)
 
    last_14_days_range = _format_range(base_date, 13)
 
    last_30_days_range = _format_range(base_date, 29)

    last_60_days_range = _format_range(base_date - timedelta(days=29), 29)

    last_365_days_range = _format_range(base_date - timedelta(days=364), 30)

    return {
        "昨日": yesterday_range, # 5-28,5-28
        "近7日": last_7_days_range,# 5-28,5-22
        "近14日": last_14_days_range,#5-28,5-15
        "近30日": last_30_days_range,#5-28,4-29
        "上个月": last_60_days_range,#4-29,3-31
        "去年同期" : last_365_days_range
    }



 


def get_token():
    headers = {
        "accept": "application/json, text/plain, */*",
        "accept-language": "zh-CN",
        "cache-control": "no-cache",
        "content-type": "application/json;charset=UTF-8",
        "origin": "https://app.startop.com",
        "pragma": "no-cache",
        "priority": "u=1, i",
        "referer": "https://app.startop.com/",
        "sec-ch-ua": "\"Chromium\";v=\"148\", \"Google Chrome\";v=\"148\", \"Not/A)Brand\";v=\"99\"",
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": "\"Windows\"",
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-site",
        "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36",
        "yignite-sign": "26f9f6678dd5843c5162d5f501a18770"
    }
    url = "https://api-prod.startop.com/api/rbac/merchant/login/"
    data = {
        "visitorId": "946232630bbe724660a3542f76c6a49d",
        "osName": "Windows",
        "browserName": "Chrome",
        "email": "16n_nixb4u150i@dingtalk.com",
        "password": "kIGPQxbfzr32T4Znk/mbew==",
        "uuid": "8d06df4b-fd54-4c6e-878c-dc31506b5d62",
        "loginType": 0
    }
    data = json.dumps(data, separators=(',', ':'))
    response = request_json(url, headers, data)
    response_data = require_response_data(response, url)
    if "token" not in response_data or "userCode" not in response_data:
        raise RuntimeError(f"登录接口返回缺少 token 或 userCode：{response}")
    return response_data['token'], response_data['userCode']

def sort_dict(obj):
    """字典排序,按26个字母顺序排序"""
    if isinstance(obj, dict):
        return {k: sort_dict(obj[k]) for k in sorted(obj)}
    elif isinstance(obj, list):
        return [sort_dict(i) for i in obj]
    else:
        return obj




def get_linxing_api(start_date,end_date,page,user_code,token):
    """
    获取领星的销售明细数据
    https://app.startop.com/product-listing
    """
    url = "https://api-prod.startop.com/api/yy-advertisement-sp/amz/sku/asin/report"
    data = {
        "siteStores": [
            {
                "site": "US",
                "storeId": "A2BOC2LPMOB5VZ",
                "profileId": "710745319139418",
                "accountType": "seller"
            },
            {
                "site": "US",
                "storeId": "A3EOS5VWMTY7PM",
                "profileId": "595244070063349",
                "accountType": "seller"
            },
            {
                "site": "US",
                "storeId": "AJXDKDYI9NJQC",
                "profileId": "3098125341464150",
                "accountType": "seller"
            },
            {
                "site": "US",
                "storeId": "A2X9X68EZGX82E",
                "profileId": "669950296659877",
                "accountType": "seller"
            },
            {
                "site": "US",
                "storeId": "A1FW3AZ0ASFHOT",
                "profileId": "2578410777024739",
                "accountType": "seller"
            },
            {
                "site": "US",
                "storeId": "A2BMH247H0ID3K",
                "profileId": "3828756873684316",
                "accountType": "seller"
            },
            {
                "site": "US",
                "storeId": "A20YE9KFTGIGP7",
                "profileId": "3975702492653487",
                "accountType": "seller"
            },
            {
                "site": "UK",
                "storeId": "AOBPBHAV7EPQO",
                "profileId": "3559589320891858",
                "accountType": "seller"
            },
            {
                "site": "DE",
                "storeId": "A3SPCUBL379HRA",
                "profileId": "4232181280042105",
                "accountType": "seller"
            },
            {
                "site": "DE",
                "storeId": "AOBPBHAV7EPQO",
                "profileId": "1837185517047534",
                "accountType": "seller"
            },
            {
                "site": "JP",
                "storeId": "A138XCBEAUA7OU",
                "profileId": "2925437865997032",
                "accountType": "seller"
            },
            {
                "site": "JP",
                "storeId": "A3E1DBMIFPXIS4",
                "profileId": "3770003668458105",
                "accountType": "seller"
            },
            {
                "site": "CA",
                "storeId": "A2BMH247H0ID3K",
                "profileId": "569749733516912",
                "accountType": "seller"
            },
            {
                "site": "CA",
                "storeId": "AJXDKDYI9NJQC",
                "profileId": "3574912920025562",
                "accountType": "seller"
            },
            {
                "site": "CA",
                "storeId": "A3EOS5VWMTY7PM",
                "profileId": "1446572558889043",
                "accountType": "seller"
            },
            {
                "site": "CA",
                "storeId": "A2BOC2LPMOB5VZ",
                "profileId": "245493528530800",
                "accountType": "seller"
            },
            {
                "site": "CA",
                "storeId": "A2X9X68EZGX82E",
                "profileId": "1836462485088891",
                "accountType": "seller"
            },
            {
                "site": "CA",
                "storeId": "A1FW3AZ0ASFHOT",
                "profileId": "1113985882845723",
                "accountType": "seller"
            },
            {
                "site": "CA",
                "storeId": "A20YE9KFTGIGP7",
                "profileId": "928667338700788",
                "accountType": "seller"
            },
            {
                "site": "FR",
                "storeId": "A3SPCUBL379HRA",
                "profileId": "975153477449162",
                "accountType": "seller"
            },
            {
                "site": "FR",
                "storeId": "AOBPBHAV7EPQO",
                "profileId": "2486151104550711",
                "accountType": "seller"
            },
            {
                "site": "ES",
                "storeId": "AOBPBHAV7EPQO",
                "profileId": "2235859892865316",
                "accountType": "seller"
            },
            {
                "site": "IT",
                "storeId": "A3SPCUBL379HRA",
                "profileId": "3290092518549642",
                "accountType": "seller"
            },
            {
                "site": "IT",
                "storeId": "AOBPBHAV7EPQO",
                "profileId": "2717534532887743",
                "accountType": "seller"
            },
            {
                "site": "MX",
                "storeId": "A3EOS5VWMTY7PM",
                "profileId": "227515551211754",
                "accountType": "seller"
            },
            {
                "site": "MX",
                "storeId": "A2BOC2LPMOB5VZ",
                "profileId": "4050434704860677",
                "accountType": "seller"
            },
            {
                "site": "MX",
                "storeId": "A20YE9KFTGIGP7",
                "profileId": "1394049691121391",
                "accountType": "seller"
            },
            {
                "site": "MX",
                "storeId": "A2X9X68EZGX82E",
                "profileId": "1152467988528334",
                "accountType": "seller"
            },
            {
                "site": "MX",
                "storeId": "A1FW3AZ0ASFHOT",
                "profileId": "2031342015346587",
                "accountType": "seller"
            },
            {
                "site": "MX",
                "storeId": "AJXDKDYI9NJQC",
                "profileId": "1838471345905548",
                "accountType": "seller"
            },
            {
                "site": "MX",
                "storeId": "A2BMH247H0ID3K",
                "profileId": "1547137660470342",
                "accountType": "seller"
            },
            {
                "site": "BR",
                "storeId": "A20YE9KFTGIGP7",
                "profileId": "630600969768961",
                "accountType": "seller"
            },
            {
                "site": "NL",
                "storeId": "AOBPBHAV7EPQO",
                "profileId": "3281376612079158",
                "accountType": "seller"
            },
            {
                "site": "SE",
                "storeId": "AOBPBHAV7EPQO",
                "profileId": "4377681687907961",
                "accountType": "seller"
            },
            {
                "site": "PL",
                "storeId": "AOBPBHAV7EPQO",
                "profileId": "3360977209791431",
                "accountType": "seller"
            }
        ],
        "beginDate": start_date,
        "endDate": end_date,
        "profileIds": [
            "710745319139418",
            "595244070063349",
            "3098125341464150",
            "669950296659877",
            "2578410777024739",
            "3828756873684316",
            "3975702492653487",
            "3559589320891858",
            "4232181280042105",
            "1837185517047534",
            "2925437865997032",
            "3770003668458105",
            "569749733516912",
            "3574912920025562",
            "1446572558889043",
            "245493528530800",
            "1836462485088891",
            "1113985882845723",
            "928667338700788",
            "975153477449162",
            "2486151104550711",
            "2235859892865316",
            "3290092518549642",
            "2717534532887743",
            "227515551211754",
            "4050434704860677",
            "1394049691121391",
            "1152467988528334",
            "2031342015346587",
            "1838471345905548",
            "1547137660470342",
            "630600969768961",
            "3281376612079158",
            "4377681687907961",
            "3360977209791431"
        ],
        "isDefaultPage": False,
        "storeIds": [
            "A2BOC2LPMOB5VZ",
            "A3EOS5VWMTY7PM",
            "AJXDKDYI9NJQC",
            "A2X9X68EZGX82E",
            "A1FW3AZ0ASFHOT",
            "A2BMH247H0ID3K",
            "A20YE9KFTGIGP7",
            "AOBPBHAV7EPQO",
            "A3SPCUBL379HRA",
            "A138XCBEAUA7OU",
            "A3E1DBMIFPXIS4"
        ],
        "sites": [
            "US",
            "UK",
            "DE",
            "JP",
            "CA",
            "FR",
            "ES",
            "IT",
            "MX",
            "BR",
            "NL",
            "SE",
            "PL"
        ],
        "size": 500,
        "current": page,
        "accurateQuery": False,
        "includeChildAsin": False,
        "sortField": "sales desc",
        "sortFieldCode": "PRODUCT_LIST_ASIN",
        "openMoM": True,
        "momStartTime": "2026-03-28",
        "momEndTime": "2026-04-26",
        "viewType": "2",
        "queryPgFlag": False
    }
    sorted_data = sort_dict(data)
    result_str = json.dumps(sorted_data, ensure_ascii=False).replace(': ', ':').replace(", ", ',')
    yignite_sign = h_js_style(f"{result_str}&{user_code}")
    headers = {
        "accept": "application/json, text/plain, */*",
        "accept-language": "zh-CN",
        "authorization": f"Bearer {token}",
        "cache-control": "no-cache",
        "content-type": "application/json;charset=UTF-8",
        "origin": "https://app.startop.com",
        "pragma": "no-cache",
        "priority": "u=1, i",
        "referer": "https://app.startop.com/",
        "sec-ch-ua": "\"Not;A=Brand\";v=\"8\", \"Chromium\";v=\"150\", \"Google Chrome\";v=\"150\"",
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": "\"Windows\"",
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-site",
        "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36",
        "yignite-sign": yignite_sign
    }
    data = json.dumps(data, separators=(',', ':'))
    response = request_json(url, headers, data)
    return response

def flatten_data(record):
    flat_dict = {}

    # 遍历顶层键值对
    for key, value in record.items():
        # 处理简单的键值对 (如 sku: xxx)
        if not isinstance(value, (dict, list)):
            flat_dict[key] = value

        # 处理嵌套的字典 (如 salesList: [...])
        elif isinstance(value, dict):
            for sub_key, sub_value in value.items():
                if not isinstance(sub_value, (dict, list)):
                    flat_dict[f"{key}_{sub_key}"] = sub_value

        # 处理列表 (如 categoryList: [...])
        elif isinstance(value, list):
            # 如果列表里是字典 (通常是这种情况)
            if value and isinstance(value[0], dict):
                # 按顺序拼接，例如 categoryList_0_title: 摩托车滤芯
                for idx, item in enumerate(value):
                    prefix = f"{key}_{idx}"
                    for k, v in item.items():
                        if not isinstance(v, (dict, list)):
                            flat_dict[f"{prefix}_{k}"] = v
            # 如果是简单的字符串/数字列表
            else:
                flat_dict[key] = ", ".join(map(str, value))

    return flat_dict


def get_data(new_itme_text):
    token, user_code = get_token()
    itme_text = get_date_ranges(new_itme_text)

    output_file = r"\\ds220\影刀开发组\数据下载\精益部\亚马逊\产品表现数据源.csv"

    all_data = []
    for zuixin_itme, zuixin_itme_value in itme_text.items():
        end_date, start_date = zuixin_itme_value

        page = 1
        content = []
        seen_page_keys = set()
        while True:
            get_linxing_data = get_linxing_api(start_date, end_date, page, user_code, token)
            response_data = require_response_data(get_linxing_data, "https://api-prod.startop.com/api/yy-advertisement-sp/amz/sku/asin/report")
            records = response_data.get("records")
            if records is None:
                raise RuntimeError(f"列表接口返回缺少 records：{get_linxing_data}")

            page_key = h_js_style(json.dumps(records, ensure_ascii=False, sort_keys=True))
            if page_key in seen_page_keys:
                print(f"{zuixin_itme} 第 {page} 页返回了重复数据，停止继续翻页")
                break
            seen_page_keys.add(page_key)

            content += records
            # time.sleep(random.randint(1, 4))
            print(f"{zuixin_itme} 第 {page} 页已完成:{len(content)}")
            if len(records) < 500:
                break
            page += 1

        cleaned_data = [flatten_data(x) for x in content]
        temp_df = pd.DataFrame(cleaned_data)
        temp_df["时间范围"] = zuixin_itme
        all_data.append(temp_df)

    final_df = pd.concat(all_data, ignore_index=True)
    final_df.to_csv(output_file, index=False)
    
            
   
    
    

