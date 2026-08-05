import requests


headers = {
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7",
    "Accept-Language": "zh-CN,zh;q=0.9,en-US;q=0.8,en;q=0.7",
    "Cache-Control": "no-cache",
    "Connection": "keep-alive",
    "Pragma": "no-cache",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "same-origin",
    "Sec-Fetch-User": "?1",
    "Upgrade-Insecure-Requests": "1",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36",
    "sec-ch-ua": "\"Not;A=Brand\";v=\"8\", \"Chromium\";v=\"150\", \"Google Chrome\";v=\"150\"",
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": "\"Windows\""
}
cookies = {
    "login_js_cookie_phone_cookie": "",
    "lang": "cn",
    "order_rows_per_page_data_cookie": "100",
    "order_data_js_cookie_get_custom_item": "1",
    "MULTI_LANGUAGE_TYPE": "%2BYjZ6oacL7xJ%2FKOcmBg9Z7cTOqi7UgOUgujRs4KQ4Ms%3D",
    "print_picking_key_cookie": "number%2Cwarehouse%2CnameCN%2CstockRemark%2CquantityInterval%2ConPassage%2C",
    "sensorsdata2015jssdkcross": "%7B%22distinct_id%22%3A%2219f2233bdfe26d6-063d42cab168b7c-26061051-2073600-19f2233bdff2b57%22%2C%22first_id%22%3A%22%22%2C%22props%22%3A%7B%22%24latest_traffic_source_type%22%3A%22%E7%9B%B4%E6%8E%A5%E6%B5%81%E9%87%8F%22%2C%22%24latest_search_keyword%22%3A%22%E6%9C%AA%E5%8F%96%E5%88%B0%E5%80%BC_%E7%9B%B4%E6%8E%A5%E6%89%93%E5%BC%80%22%2C%22%24latest_referrer%22%3A%22%22%7D%2C%22identities%22%3A%22eyIkaWRlbnRpdHlfY29va2llX2lkIjoiMTlmMjIzM2JkZmUyNmQ2LTA2M2Q0MmNhYjE2OGI3Yy0yNjA2MTA1MS0yMDczNjAwLTE5ZjIyMzNiZGZmMmI1NyJ9%22%2C%22history_login_id%22%3A%7B%22name%22%3A%22%22%2C%22value%22%3A%22%22%7D%2C%22%24device_id%22%3A%2219f2233bdfe26d6-063d42cab168b7c-26061051-2073600-19f2233bdff2b57%22%7D",
    "PHPSESSID": "63utgsinq4rpe6nu9ph51d3kt2",
    "MABANG_ERP_PRO_MEMBERINFO_LOGIN_COOKIE": "5301942442b1df40bea166b3b5448f92",
    "MABANG_ERP_PRO_MEMBERINFO_LOGIN_PLUS": "Dttw76rg4fc9lj2SpuYhU5xsBoDripTkVS1Ta6AxvgNYRsHkuFYsh%2BmO2MXatypgSJAxE6rhuIRsSnylksA64trtTrUpyXUusUl8%2FBdRYo5bcunQViIr1ppJiOgGyGLQ",
    "MABANG_ERP_PRO_UNIQUE_ID": "eyJlbXBsb3llZUlkIjoiMTEwOTMwNSIsInNlcnZlck5hbWUiOiJwcml2YXRlLm1hYmFuZ2VycC5jb20ifQ%3D%3D",
    "ce": "RThm6gcfMyeZokDKeb3zYW6aCjfSzLbOfHRGj1QsojM%3D",
    "CRAWL_KANDENG_KEY": "dToeca8KLP9PeniHBNu4oYxD7A9UZtX%2Btq9pOK29Eo3CEJEnyMHX3qX6JeQne8JRw7JtKZVtHd2Z8qs2ue%2Btrg%3D%3D",
    "CustomitemsPurchaseflag": "1"
}
url = "https://private.mabangerp.com/index.php"
params = {
    "mod": "reports.goodsItemSalesProduct",
    "salesSwitch": "",
    "supplierId": ""
}
response = requests.get(url, headers=headers, cookies=cookies, params=params)

print(response.text)
print(response)