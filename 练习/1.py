import requests
import json
import pandas as pd
import time
import random

from 开发目录.练习.js_hash_function import h_js_style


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
    response = requests.post(url, headers=headers, data=data).json()
    return response['data']['token'], response['data']['userCode']

def sort_dict(obj):
    if isinstance(obj, dict):
        return {k: sort_dict(obj[k]) for k in sorted(obj)}
    elif isinstance(obj, list):
        return [sort_dict(i) for i in obj]
    else:
        return obj


def get_data(new_itme):
    token, user_code = get_token()
    url = "https://api-prod.startop.com/api/yy-advertisement-sp/amz/sku/asin/report"
    i = 1
    content = []
    while True:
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
                "beginDate": "2026-04-27",
                "endDate": "2026-05-26",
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
                "current": i,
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
            "sec-ch-ua": "\"Chromium\";v=\"148\", \"Google Chrome\";v=\"148\", \"Not/A)Brand\";v=\"99\"",
            "sec-ch-ua-mobile": "?0",
            "sec-ch-ua-platform": "\"Windows\"",
            "sec-fetch-dest": "empty",
            "sec-fetch-mode": "cors",
            "sec-fetch-site": "same-site",
            "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36",
            "yignite-sign": h_js_style(f"{result_str}&{user_code}")
        }
        data = json.dumps(data, separators=(',', ':'))
        response = requests.post(url, headers=headers, data=data).json()
        if len(response['data']['records']) < 500:
            break
        content += response['data']['records']
        time.sleep(random.randint(1, 3))
        i += 1

    df = pd.DataFrame(content)
    df['日期范围'] = new_itme
    df.to_excel(r"C:\Users\Admin\Desktop\终极数据.xlsx", index=False)


get_data("近7日")