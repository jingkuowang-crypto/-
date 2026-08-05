import requests
import json


headers = {
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "zh-CN,zh;q=0.9,en-US;q=0.8,en;q=0.7",
    "Authorization": "Bearer eyJpdiI6IjJBMUR3T2VNVmVXMlJqKzNBc3BmdHc9PSIsInZhbHVlIjoiQUdQN1IzWFBNWWhSVFpOWDZHT1IxbU1hTk1tdXBSNnZhWm1GK1NrRFhRZXRGdEFaWXRpRVA2Qk1lRGdCSXBGejhFK09IaGZZQXRDc29ObkJqXC9hcmFBPT0iLCJtYWMiOiIyNWI4MjI3Y2U4ZDA3MjgzYzgxOGMwOTAyNDY1ZTVjZTM1NGE0ZTFkMGZiMjljNDIyMzcxMzBlNGYxODgzNzlmIn0=",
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
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36",
    "lang": "zh",
    "sec-ch-ua": "\"Chromium\";v=\"148\", \"Google Chrome\";v=\"148\", \"Not/A)Brand\";v=\"99\"",
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": "\"Windows\""
}
url = "https://api-private.mabangerp.com/fba/api/v1/shippBatchDelivery/getBatchDeliveryList"
data = {
    "status": 6,
    "page": 1,
    "prePage": 20,
    "delivery_type": 2,
    "create_time_start": "2026-03-01",
    "create_time_end": "2026-05-29",
    "is_batch_create": 1
}
data = json.dumps(data, separators=(',', ':'))
response = requests.post(url, headers=headers, data=data).json()


print(response)


"""eyJpdiI6IjJBMUR3T2VNVmVXMlJqKzNBc3BmdHc9PSIsInZhbHVlIjoiQUdQN1IzWFBNWWhSVFpOWDZHT1IxbU1
 hTk1tdXBSNnZhWm1GK1NrRFhRZXRGdEFaWXRpRVA2Qk1lRGdCSXBGejhFK09IaGZZQXRDc29ObkJqXC9hcmFBPT0iLC
 JtYWMiOiIyNWI4MjI3Y2U4ZDA3MjgzYzgxOGMwOTAyNDY1ZTVjZTM1NGE0ZTFkMGZiMjljNDIyMzcxMzBlNGYxODgzNzlmIn0="""