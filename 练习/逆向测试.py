import json
import hashlib
import requests

def normalize(obj):
    if isinstance(obj, list):
        return [normalize(x) for x in obj]
    if isinstance(obj, dict):
        out = {}
        for k in sorted(obj.keys()):
            v = obj[k]
            if v is None:
                continue
            out[k] = normalize(v)
        return out
    return obj

def make_yignite_sign(payload, user_code):
    normalized = normalize(payload)
    text = json.dumps(normalized, ensure_ascii=False, separators=(",", ":"))
    return hashlib.md5((text + "&" + user_code).encode("utf-8")).hexdigest()

payload = {
    "siteStores": [
        {
            "site": "US",
            "storeId": "你的storeId",
            "profileId": "你的profileId",
            "accountType": "seller"
        }
    ],
    """{"userName":"陈杨飞",
    "email":"16n_nixb4u150i@dingtalk.com",
    "token":"",
    "phoneNumber":null,
    "isAdmin":0,
    "registerType":0,
    "userCode":""
    "existInvite":false,
    "isMain":0,
    "registerSource":2,
    "companyId":"60661602"}"""
    
    
    "beginDate": "2026-05-29",
    "endDate": "2026-06-04",
    "site": "US",
    "storeId": "你的storeId",
    "profileId": "你的profileId",
    "profileIds": ["你的profileId"],
    "isDefaultPage": False,
    "storeIds": ["你的storeId"],
    "sites": ["US"],
    "size": 50,
    "current": 1,
    "accurateQuery": False,
    "includeChildAsin": False,
    "search": [],
    "sortField": "sales desc",
    "sortFieldCode": "PRODUCT_LIST_ASIN",
    "openMoM": True,
    "momStartTime": "2026-05-22",
    "momEndTime": "2026-05-28",
    "viewType": "2",
    "queryPgFlag": False
}

user_code = "2059466295244423169"
token = "eyJ0eXAiOiJKV1QiLCJhbGciOiJIUzUxMiJ9.eyJpc3MiOiIyIiwiaWQiOiJtL2VBbWs4Y0JrRkZIdW5nclV6djhveTIrbWhZMHdVejdET0pHRHF1L2k4PSIsImV4cCI6MTc4MzI2MjgwMiwiaWF0IjoxNzgwNjcwODAyfQ.6AnkHC9vtEFz0fQh3SRo_60wMPsgzbUzLDEaQLtaUnYhY3-ZJT-IDHBYIYU8fmUce8eoR0jGSUtxo_etjhRRZg"

headers = {
    "accept": "application/json, text/plain, */*",
    "accept-language": "zh-CN",
    "content-type": "application/json;charset=UTF-8",
    "origin": "https://app.startop.com",
    "referer": "https://app.startop.com/",
    "authorization": f"Bearer {token}",
    "yignite-sign": make_yignite_sign(payload, user_code),
}

resp = requests.post(
    "https://api-prod.startop.com/api/yy-advertisement-sp/amz/sku/asin/report",
    headers=headers,
    json=payload,
    timeout=30,
)
print(resp.status_code)
print(resp.json())