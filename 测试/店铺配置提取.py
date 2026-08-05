# import os
# import json


# def get_shop_list(platform):
#
#     desktop = os.path.join(os.path.expanduser("~"), "Desktop")
#     with open(f'{desktop}/店铺配置.json', 'r',encoding='UTF-8') as f:

#         shop_list = json.loads(f.read())
#     return shop_list[platform]
#
# df = get_shop_list('EBAY')
#
# for item in df:
#     print(item)
#     for shop in item.get("店铺列表"):
#         print(shop)
#


import os
import json


def get_shop_list(platform, subject_name):
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    with open(os.path.join(desktop, "店铺配置.json"), 'r', encoding='UTF-8') as f:
        shop_list = json.load(f)

    # 找到指定平台下的所有主体
    if platform not in shop_list:
        return []

    for item in shop_list[platform]:
        if item["主体"] == subject_name:
            return item["店铺列表"]
    return []  # 未找到


# 使用：提取 EBAY 平台下 "HC" 的店铺列表
df = get_shop_list('EBAY', 'HC')
for item in df:
    print(item)
