"""
卖家精灵 - 竞品店铺数据批量抓取与字段提取工具
================================================
功能:
  1. 从卖家精灵API批量抓取多个店铺在多个月份的竞品数据
  2. 将英文API字段按WOWTK中文列名进行提取和转换
  3. 导出为格式美化的Excel文件 (带表头样式、斑马纹、冻结首行)

工作流程:
  第1步: 从"竞对资料汇总-美国站点.xlsx"读取店铺名称列表
  第2步: 生成 (店铺 × 月份) 的所有任务组合
  第3步: 用线程池并发抓取, 每个任务内部按页顺序翻页
  第4步: 汇总所有原始数据
  第5步: 按WOWTK列名映射提取字段 (含时间戳转日期、JSON解析等)
  第6步: 导出为美化格式的Excel
"""

import random
import time
import ast
import json
import os
import numpy as np
import pandas as pd
import requests
from datetime import datetime
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule


# ============================================================
# 一、可配置参数
# ============================================================
MAX_WORKERS = 2           # 最大并发线程数 (同时处理的 店铺×月份 任务数)
MAX_RETRIES = 3           # 单页请求失败时的最大重试次数
PAGE_DELAY = (2, 4)       # 翻页间隔(秒), 随机取值避免请求过于规律
RETRY_DELAY = 5           # 重试前的等待时间(秒)
PAGE_SIZE = 100           # 每页请求的数据条数


# ============================================================
# 二、请求头 & Cookie (从浏览器开发者工具复制, 需定期更新)
# ============================================================
HEADERS = {
    "accept": "application/json, text/plain, */*",
    "accept-language": "zh-CN,zh;q=0.9,en;q=0.8,en-GB;q=0.7,en-US;q=0.6",
    "content-type": "application/json;charset=UTF-8",
    "origin": "https://www.sellersprite.com",
    "priority": "u=1, i",
    "referer": "https://www.sellersprite.com/v3/competitor-lookup?market=US&monthName=bsr_sales_monthly_202606&asins=%5B%5D&includeSellers=HDBUBALUS&page=1&nodeIdPaths=%5B%5D&symbolFlag=true&size=60&order%5Bfield%5D=amz_unit&order%5Bdesc%5D=true&lowPrice=N&salesGrowthType=30d",
    "sec-ch-ua": "\"Not;A=Brand\";v=\"8\", \"Chromium\";v=\"150\", \"Microsoft Edge\";v=\"150\"",
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": "\"Windows\"",
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-origin",
    "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36 Edg/150.0.0.0"
}
COOKIES = {
    "HMACCOUNT": "58F0F2D7C3F1C716",
    "Hm_lpvt_e0dfc78949a2d7c553713cb5c573a486": "1784345738",
    "Hm_lvt_e0dfc78949a2d7c553713cb5c573a486": "1784078404",
    "MEIQIA_TRACK_ID": "3C7KvPBGA9J5MUwEweRxrdmIgJd",
    "MEIQIA_VISIT_ID": "3C7KvOslp6zhVALkY7F5f1Y0bZT",
    "Sprite-X-Token": "eyJhbGciOiJSUzI1NiIsImtpZCI6IjE2Nzk5NjI2YmZlMDQzZTBiYzI5NTEwMTE4ODA3YWExIn0.eyJqdGkiOiJ3dWs3dTM2ZlhQSnU1d1U1VFFteWdnIiwiaWF0IjoxNzg0MzQ1NzM4LCJleHAiOjE3ODQ0MzIxMzgsIm5iZiI6MTc4NDM0NTY3OCwic3ViIjoieXVueWEiLCJpc3MiOiJyYW5rIiwiYXVkIjoic2VsbGVyU3BhY2UiLCJpZCI6MTI4MzgwNywicGkiOjkyMjA0Miwibm4iOiLlvbHliIDnu4QiLCJzeXMiOiJTU19DTiIsImVkIjoiTiIsImVtIjoiWUQwMDA2QHNlbGxlcnNwcml0ZS5jb20iLCJtbCI6IlYiLCJlbmQiOjE4MDIyMzA1Mzg0NTN9.Xb-5M3qjOqzXbUqcg9YbaOvb93DnUfx-OG3NU4FcPvPQxS_v9k0zyzfUS1E1AI9YSA1RRBU6YRVqQa3KWK95j_XBoO8UnEOJpyH07fnUMV31TMidGXeHLIvVOCy9khKZSdIVgVToNslk-lmkXAlqVujg9mktGZkajql0I7YxniwXrbzNRv6kdBwI3T1qZSXkKyPBOmSSgLnx3qQPaMGBn5p68lu0UsxD8M9aRpJHYq-Jmaa2_HNpynb0KJTUbfkD66-Fy1mnXWGRiA_1Jbqvp70-Ch0LhhckLrdmvfRaBpvoBhQx25eqDICOVpldPniwypq4_3XVZd2-MRIHBc9Eww",
    "_clck": "1pq4yoo%5E2%5Eg7u%5E0%5E2290",
    "_clsk": "1ka79tp%5E1784345738529%5E9%5E1%5Et.clarity.ms%2Fcollect",
    "_fp": "f90f86f6a0ff0117c0ffc448c34a81d7",
    "_ga": "GA1.1.2092474965.1775731393",
    "_ga_38NCVF2XST": "GS2.1.s1784344059$o16$g1$t1784345738$j54$l0$h1600015179",
    "_ga_CN0F80S6GL": "GS2.1.s1784344059$o12$g1$t1784345738$j54$l0$h0",
    "_gaf_fp": "e9832976055a5ebe8727c6a84a1256b9",
    "_gcl_au": "1.1.1071188931.1784078404",
    "ao_lo_to_n": "\"8333044871d60BYibPuFV4sTMQfkWpfuGA/DL6hFLxWtEzeGZ5oAx3Pzr/vNRb5w1YqqexhjQQcl9ULpns4xjrLcBVBK3JnO3SNv2kRL23QUvK7PEHvd8=\"",
    "bd872c1c2f14a8de4a30": "e9ac828ec7a61f5c1f18ce92c37f6cf3",
    "cjConsent": "MHxOfDB8Tnww",
    "cjUser": "62b47ff2-6bf9-4b13-a22d-6e599a0b8453",
    "current_guest": "6OFdASorKDge_260409-180465",
    "ecookie": "Xyz4yLgWNsfl2M0n_CN",
    "rank-login-user": "8333044871d60BYibPuFV4sTMQfkWpfh9z/ixTyub775TnzzmS+DDuThhGaIwvxMhN+afgQ/y9",
    "rank-login-user-info": "eyJuaWNrbmFtZSI6IllEMDAwNiIsImlzQWRtaW4iOmZhbHNlLCJhY2NvdW50IjoiWUQwMDA2IiwidG9rZW4iOiI4MzMzMDQ0ODcxZDYwQllpYlB1RlY0c1RNUWZrV3BmaDl6L2l4VHl1Yjc3NVRuenptUytERHVUaGhHYUl3dnhNaE4rYWZnUS95OSJ9",
    "x-hng": "lang=zh-CN&domain=www.sellersprite.com",
}

COOKIE_FILE_CANDIDATES = [
    Path(os.environ["SELLERSPRITE_COOKIE_FILE"])
    if os.environ.get("SELLERSPRITE_COOKIE_FILE")
    else None,
    Path(__file__).with_name("sellersprite_cookie.txt"),
    Path.home() / "Desktop" / "sellersprite_cookie.txt",
    Path.home() / "Desktop" / "卖家精灵_cookie.txt",
]
_RUNTIME_COOKIES = None


def _parse_cookie_string(raw):
    """Parse a browser Cookie header into a requests-compatible dict."""
    raw = raw.strip()
    if not raw:
        return {}
    if raw.lower().startswith("cookie:"):
        raw = raw.split(":", 1)[1].strip()
    if raw.startswith("{"):
        data = json.loads(raw)
        return {str(k): str(v) for k, v in data.items() if v is not None}

    cookies = {}
    for part in raw.split(";"):
        if "=" not in part:
            continue
        name, value = part.split("=", 1)
        name = name.strip()
        if name:
            cookies[name] = value.strip()
    return cookies


def get_runtime_cookies():
    """Load fresh cookies from env/file first, then fall back to hard-coded cookies."""
    global _RUNTIME_COOKIES
    if _RUNTIME_COOKIES is not None:
        return _RUNTIME_COOKIES

    raw = os.environ.get("SELLERSPRITE_COOKIE", "").strip()
    source = "SELLERSPRITE_COOKIE"
    if not raw:
        for cookie_path in COOKIE_FILE_CANDIDATES:
            if cookie_path and cookie_path.exists():
                raw = cookie_path.read_text(encoding="utf-8").strip()
                source = str(cookie_path)
                break

    cookies = COOKIES.copy()
    if raw:
        cookies.update(_parse_cookie_string(raw))
        print(f"已加载外部Cookie: {source}")
    else:
        print("未发现外部Cookie，使用脚本内置Cookie；若登录失效，请更新 sellersprite_cookie.txt。")

    _RUNTIME_COOKIES = cookies
    return _RUNTIME_COOKIES


# ============================================================
# 三、WOWTK列名 → 卖家精灵字段 映射关系
# ============================================================
# 格式: (WOWTK列名, 卖家精灵字段名, 匹配状态)
# 匹配状态: "已匹配" = 直接取值
#           "部分匹配" = 需转换处理(时间戳转日期、JSON解析、URL拼接等)
#           "无直接对应" = 卖家精灵中无此字段, 留空
MAPPING = [
    ("#",                "",                    "无直接对应"),
    ("图片",             "imageUrl",            "已匹配"),
    ("ASIN",             "asin",                "已匹配"),
    ("SKU",              "sku",                 "已匹配"),
    ("详细参数",         "overviews",           "已匹配"),
    ("品牌",             "brand",               "已匹配"),
    ("品牌链接",         "brandUrl",            "已匹配"),
    ("商品标题",         "title",               "已匹配"),
    ("产品卖点",         "",                    "无直接对应"),
    ("商品详情页链接",   "asinUrl",             "部分匹配"),
    ("商品主图",         "bigImageUrl",         "已匹配"),
    ("父ASIN",           "parent",              "已匹配"),
    ("类目路径",         "nodeLabelPath",       "已匹配"),
    ("大类目",           "bsrLabel",            "已匹配"),
    ("大类BSR",          "bsrRank",             "已匹配"),
    ("大类BSR增长数",   "bsrRankCv",           "已匹配"),
    ("大类BSR增长率",   "bsrRankCr",           "已匹配"),
    ("小类目",           "subcategories",      "部分匹配"),
    ("小类BSR",          "subcategories",      "部分匹配"),
    ("月销量",           "totalUnits",          "已匹配"),
    ("月销量增长率",     "totalUnitsGrowth",    "已匹配"),
    ("月销售额($)",     "totalAmount",         "已匹配"),
    ("子体销量",         "",                    "无直接对应"),
    ("子体销售额($)",   "subTotalAmount",      "已匹配"),
    ("变体数",           "variations",          "已匹配"),
    ("价格($)",         "price",               "已匹配"),
    ("Prime价格($)",   "primeExclusivePrice", "已匹配"),
    ("Coupon",          "coupon",              "已匹配"),
    ("Q&A数",           "questions",           "已匹配"),
    ("评分数",           "reviews",             "已匹配"),
    ("月新增\n评分数",   "reviewsIncreasement", "已匹配"),
    ("评分",             "rating",              "已匹配"),
    ("留评率",           "reviewsRate",         "已匹配"),
    ("FBA($)",          "fba",                 "已匹配"),
    ("毛利率",           "profit",              "已匹配"),
    ("评级",             "",                    "无直接对应"),
    ("上架时间",         "availableDate",       "部分匹配"),
    ("上架天数",         "availableDays",       "已匹配"),
    ("配送方式",         "",                    "无直接对应"),
    ("买家运费($)",     "deliveryPrice",       "已匹配"),
    ("LQS",              "lqs",                 "已匹配"),
    ("卖家数",           "sellers",             "已匹配"),
    ("Buybox卖家",       "sellerName",          "已匹配"),
    ("BuyBox类型",       "sellerType",          "已匹配"),
    ("卖家所属地",       "sellerNation",        "已匹配"),
    ("卖家信息",         "sellerDto",           "已匹配"),
    ("卖家首页",         "sellerId",            "部分匹配"),
    ("Best Seller标识",  "bestSeller",          "已匹配"),
    ("Amazon's Choice", "amazonChoice",        "已匹配"),
    ("CPF绿标",         "",                    "无直接对应"),
    ("CPF绿标信息",     "",                    "无直接对应"),
    ("New Release标识",  "newRelease",          "已匹配"),
    ("A+页面",          "ebc",                 "已匹配"),
    ("视频介绍",        "video",               "已匹配"),
    ("SP广告",          "",                    "无直接对应"),
    ("品牌故事",        "",                    "无直接对应"),
    ("品牌广告",        "",                    "无直接对应"),
    ("7天促销",         "",                    "无直接对应"),
    ("AC关键词",        "",                    "无直接对应"),
    ("商品重量",         "weight",              "已匹配"),
    ("商品重量（单位换算）", "weightTag",        "已匹配"),
    ("商品尺寸",         "dimensions",          "已匹配"),
    ("商品尺寸（单位换算）", "dimensionsTag",    "已匹配"),
    ("包装重量",         "pkgWeight",           "已匹配"),
    ("包装重量（单位换算）", "pkgWeightTag",     "已匹配"),
    ("包装尺寸",         "pkgDimensions",       "已匹配"),
    ("包装尺寸（单位换算）", "pkgDimensionsTag", "已匹配"),
    ("包装尺寸分段",     "pkgVolumeWeights",    "已匹配"),
]


# ============================================================
# 四、Excel样式常量
# ============================================================
HEADER_FONT = Font(name='Arial', bold=True, color='FFFFFF', size=11)
HEADER_FILL = PatternFill(fill_type='solid', fgColor='2F5496')
ZEBRA_FILL = PatternFill(fill_type='solid', fgColor='F2F6FC')
THIN_BORDER = Border(
    left=Side(style='thin', color='D9DEE7'),
    right=Side(style='thin', color='D9DEE7'),
    top=Side(style='thin', color='D9DEE7'),
    bottom=Side(style='thin', color='D9DEE7'),
)


def _excel_safe_value(value):
    """Convert values that openpyxl cannot write directly."""
    if value is None:
        return None
    if isinstance(value, (float, np.floating)) and np.isnan(value):
        return None
    try:
        if not isinstance(value, (dict, list, tuple, set)) and pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(value, (np.bool_,)):
        return bool(value)
    if isinstance(value, (np.integer,)):
        return int(value)
    if isinstance(value, (np.floating,)):
        return float(value)
    if isinstance(value, (dict, list, tuple, set)):
        return json.dumps(value, ensure_ascii=False, default=str)
    if not isinstance(value, (str, int, float, bool, datetime)):
        return json.dumps(value, ensure_ascii=False, default=str)
    return value


# ============================================================
# 五、数据转换辅助函数
# ============================================================

def parse_subcategories(val, field='label'):
    """
    从subcategories字段中提取信息。
    该字段可能是以下几种类型:
      - list  : API直接返回的Python对象 [{'code':'xxx', 'rank':12, 'label':'...'}, ...]
      - str   : 从Excel读取的字符串形式, 需用ast.literal_eval解析
      - None  : 空值
    field='label' → 返回小类目名称
    field='rank'  → 返回小类BSR排名
    """
    # 空值判断 (先排除list/dict, 避免pd.isna对list返回数组报错)
    if val is None:
        return None
    if isinstance(val, float):
        try:
            if pd.isna(val):
                return None
        except (ValueError, TypeError):
            pass

    # 情况1: val本身就是list (API直接返回的Python对象)
    if isinstance(val, list):
        if len(val) > 0 and isinstance(val[0], dict):
            return val[0].get(field)
        return None

    # 情况2: val是字符串 (从Excel读取的), 需要解析
    if isinstance(val, str):
        if val == '' or val == 'nan' or val == 'None':
            return None
        try:
            data = ast.literal_eval(val)
            if isinstance(data, list) and len(data) > 0:
                return data[0].get(field)
        except Exception:
            return None

    return None


def timestamp_to_date(val):
    """将毫秒级时间戳(卖家精灵API格式)转换为 YYYY-MM-DD 日期字符串"""
    if val is None or val == '' or val == -1:
        return None
    if isinstance(val, float):
        try:
            if pd.isna(val):
                return None
        except (ValueError, TypeError):
            pass
    try:
        ts = float(val)
        if ts > 0:
            return datetime.fromtimestamp(ts / 1000).strftime('%Y-%m-%d')
    except Exception:
        return None
    return None


# ============================================================
# 六、数据抓取函数
# ============================================================

def data_1(page, shuju, months):
    """
    单次API请求: 请求卖家精灵竞品查询接口的某一页数据。

    参数:
        page   : 页码 (从1开始)
        shuju  : 店铺名称 (用于includeSellers字段)
        months : 月份标识 (如 "bsr_sales_202601")

    返回:
        items列表: 当前页的商品数据列表
    """
    url = "https://www.sellersprite.com/v3/api/competing-lookup"

    # 构造请求体: 按销量降序排列, 筛选指定店铺的竞品数据
    payload = {
        "market": "US",              # 站点: 美国
        "monthName": months,          # 数据月份
        "asins": [],                 # 不指定ASIN, 获取全部
        "includeSellers": shuju,     # 按店铺名筛选
        "page": page,                 # 当前页码
        "nodeIdPaths": [],            # 不限定类目
        "symbolFlag": False,          # 不显示符号标记
        "size": PAGE_SIZE,           # 每页条数
        "order": {
            "field": "amz_unit",     # 按预估销量排序
            "desc": True             # 降序
        },
        "lowPrice": "N"              # 不筛选低价商品
    }

    # 序列化为紧凑JSON (去掉空格, 减少传输量)
    payload = json.dumps(payload, separators=(',', ':'))

    # 发送POST请求, 超时设为(连接3秒, 读取10秒)
    resp = requests.post(
        url, headers=HEADERS, cookies=get_runtime_cookies(), data=payload, timeout=(3, 10)
    )

    # 响应不是JSON时的诊断 (常见原因: 登录失效返回HTML登录页、被反爬拦截、服务端错误)
    try:
        response = resp.json()
    except Exception:
        # 打印HTTP状态码 + 响应内容前500字符, 帮助定位原因
        snippet = resp.text[:500] if resp.text else "(空响应)"
        raise Exception(f"HTTP {resp.status_code} 响应非JSON: {snippet}")

    # 检查API返回状态, 定位登录失效/权限不足等问题
    # code可能是数字200, 也可能是字符串"OK", 都算成功
    code = response.get("code")
    if code not in (200, "OK", "ok", 0, None):
        msg = response.get("msg") or response.get("message") or "未知错误"
        raise Exception(f"API返回错误 code={code} msg={msg}")

    # 返回当前页的商品列表
    data = response.get("data") or {}
    return data.get("items", [])


def fetch_all_pages(store_name, month):
    """
    获取单个店铺在某个月份的所有分页数据。

    翻页逻辑: 顺序翻页 (必须知道当前页条数才能决定是否继续),
    但不同 (店铺, 月份) 组合之间由外层线程池并发调度。

    参数:
        store_name : 店铺名称
        month      : 月份标识

    返回:
        (month, store_name, results): 月份、店铺名、该组合下所有页的商品列表
    """
    results = []
    page = 1

    while True:
        items = None

        # 重试机制: 单页最多重试MAX_RETRIES次
        for attempt in range(1, MAX_RETRIES + 1):
            try:
                items = data_1(page, store_name, month)
                break  # 请求成功, 跳出重试循环
            except Exception as e:
                last_error = str(e)
                if attempt < MAX_RETRIES:
                    time.sleep(RETRY_DELAY)  # 等待后重试

        # 重试全部失败, 记录错误并放弃当前(店铺, 月份)任务
        if items is None:
            print(f"  [失败] {store_name} - {month}: {last_error}")
            break

        # 将当前页数据追加到结果列表
        results.extend(items)

        # 如果当前页条数小于PAGE_SIZE, 说明已是最后一页, 停止翻页
        if len(items) < PAGE_SIZE:
            break

        # 翻到下一页, 随机延迟避免触发反爬
        page += 1
        time.sleep(random.uniform(*PAGE_DELAY))

    return month, store_name, results


# ============================================================
# 七、字段提取函数
# ============================================================

def extract_data(df):
    """
    根据映射关系, 将卖家精灵英文API字段提取为WOWTK中文列名格式。

    处理逻辑:
      - "已匹配"     : 直接取对应字段值
      - "部分匹配"   : 需要转换处理
        · availableDate  → 时间戳转日期
        · subcategories → JSON解析出小类目名称/小类BSR排名
        · asinUrl       → 由ASIN拼接商品详情页URL
        · sellerId      → 拼接卖家首页URL
      - "无直接对应" : 留空(None)

    参数:
        df: 卖家精灵原始数据的DataFrame

    返回:
        提取后的DataFrame, 列名为WOWTK中文列名
    """
    result = {}

    for wowtk_col, seller_col, status in MAPPING:
        col_key = str(wowtk_col).replace('\n', '')  # 去掉列名中的换行符

        if status == "已匹配" and seller_col and seller_col in df.columns:
            # 直接取值
            result[col_key] = df[seller_col].copy()
            # 上架时间特殊处理: 时间戳转日期
            if seller_col == 'availableDate':
                result[col_key] = df[seller_col].apply(timestamp_to_date)

        elif status == "部分匹配" and seller_col == 'subcategories':
            # 从subcategories的JSON中提取小类目名称或BSR排名
            if col_key == '小类目':
                result[col_key] = df['subcategories'].apply(lambda x: parse_subcategories(x, 'label'))
            elif col_key == '小类BSR':
                result[col_key] = df['subcategories'].apply(lambda x: parse_subcategories(x, 'rank'))

        elif status == "部分匹配" and seller_col == 'asinUrl':
            # 商品详情页链接: 由ASIN拼接
            result[col_key] = 'https://www.amazon.com/dp/' + df['asin'].astype(str)

        elif status == "部分匹配" and seller_col == 'sellerId':
            # 卖家首页: 由sellerId拼接
            result[col_key] = df['sellerId'].apply(
                lambda x: f"https://www.amazon.com/gp/help/seller/at-a-glance.html?seller={x}" if pd.notna(x) else None
            )

        elif status == "部分匹配" and seller_col == 'availableDate':
            # 上架时间: 时间戳转日期
            result[col_key] = df['availableDate'].apply(timestamp_to_date)

        else:
            # 无直接对应的列, 留空
            result[col_key] = pd.Series([None] * len(df))

    return pd.DataFrame(result)


# ============================================================
# 八、Excel导出函数 (带格式美化)
# ============================================================

def _write_sheet(ws, df):
    """
    将一个DataFrame写入指定的工作表, 并应用格式美化。
    供 export_excel 按月调用, 每个月份写一个Sheet。

    美化内容包括:
      - 蓝色表头 (白字加粗, 居中)
      - 斑马纹 (隔行浅蓝底色, 用条件格式实现, 大数据量也很快)
      - 首行冻结 (滚动时表头始终可见)
      - 统一列宽
      - 细边框

    参数:
        ws : openpyxl的Worksheet对象
        df : 要写入的DataFrame
    """
    # ---- 写表头 ----
    headers = [str(c) for c in df.columns]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = THIN_BORDER

    # ---- 批量写数据 ----
    # 用 itertuples 保留 object 列的原始 Python 类型，避免 dict/list 被 numpy record 包装后漏转。
    for record in df.itertuples(index=False, name=None):
        ws.append([_excel_safe_value(v) for v in record])

    # ---- 斑马纹 (条件格式, 比逐行设置fill快100倍) ----
    max_row = len(df) + 1
    max_col = len(df.columns)
    data_range = f"A2:{get_column_letter(max_col)}{max_row}"
    zebra_rule = FormulaRule(formula=["MOD(ROW(),2)=0"], fill=ZEBRA_FILL)
    ws.conditional_formatting.add(data_range, zebra_rule)

    # ---- 列宽 & 冻结首行 ----
    for col_idx in range(1, len(df.columns) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 18
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = 'A2'


def export_excel(data_by_month, output_path):
    """
    将按月分组的数据导出为美化格式的Excel文件。
    每个月份一个Sheet页, Sheet名为月份的可读格式 (如 2026-01)。

    参数:
        data_by_month : dict, {月份标识: 提取后的DataFrame}
                        月份标识如 "bsr_sales_202601"
        output_path   : 输出文件路径
    """
    wb = Workbook()

    # 月份标识 → 可读名称 的映射 (bsr_sales_202601 → 2026-01)
    def month_label(month_id):
        # 从 "bsr_sales_202601" 中提取年份和月份
        parts = month_id.split('_')
        if len(parts) >= 3:
            ym = parts[-1]  # "202601"
            if len(ym) == 6:
                return f"{ym[:4]}-{ym[4:]}"
        return month_id

    # 按月份顺序写入Sheet
    # 第一个月份: 复用Workbook自带的默认Sheet (避免删除后active索引失效报错)
    first = True
    for month_id, df in data_by_month.items():
        sheet_name = month_label(month_id)
        if first:
            # 复用默认创建的Sheet, 直接改名
            ws = wb.active
            ws.title = sheet_name
            first = False
        else:
            ws = wb.create_sheet(title=sheet_name)
        _write_sheet(ws, df)

    # ---- 保存文件 ----
    wb.save(output_path)


# ============================================================
# 九、主函数
# ============================================================

def get_data():
    """
    主函数: 读取店铺列表 → 并发抓取 → 字段提取 → 导出Excel。

    完整流程:
        第1步: 从Excel读取店铺名称
        第2步: 定义要抓取的月份
        第3步: 生成 (店铺 × 月份) 任务组合
        第4步: 线程池并发抓取数据
        第5步: 字段提取 (英文API字段 → WOWTK中文列名)
        第6步: 导出美化格式的Excel
    """
    start_time = time.time()

    # ---- 第1步: 读取店铺列表 ----
    df1 = pd.read_excel(r"C:\Users\Admin\Desktop\竞对资料汇总-美国站点.xlsx", sheet_name="Sheet1")
    stores = df1['店铺名称'].dropna().unique().tolist()

    # ---- 第2步: 定义要抓取的月份 ----
    months = [
        "bsr_sales_202601",
        "bsr_sales_202602",
        "bsr_sales_202603",
        "bsr_sales_202604",
        "bsr_sales_202605",
        "bsr_sales_202606",
    ]

    # ---- 第3步: 生成所有 (店铺, 月份) 任务组合 ----
    tasks = [(store, month) for month in months for store in stores]

    # 按月分组收集数据: {月份标识: [商品数据, ...]}
    data_by_month = {month: [] for month in months}

    # ---- 第4步: 线程池并发抓取 ----
    # 每个任务 = 一个(店铺, 月份)组合, 内部顺序翻页
    # 不同任务之间由线程池并发执行
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_to_task = {
            executor.submit(fetch_all_pages, store, month): (store, month)
            for store, month in tasks
        }

        # 按完成顺序收集结果, 按月份分组
        for future in as_completed(future_to_task):
            store, month = future_to_task[future]
            try:
                _, _, results = future.result()
                data_by_month[month].extend(results)
            except Exception as e:
                print(f"  [任务异常] {store} - {month}: {e}")

    # ---- 第5步: 字段提取 (按月分别提取) ----
    # 每个月份的原始数据转为DataFrame, 再按WOWTK列名提取
    extract_by_month = {}
    for month in months:
        if data_by_month[month]:
            df_raw = pd.DataFrame(data_by_month[month])
            extract_by_month[month] = extract_data(df_raw)

    # ---- 第6步: 导出美化格式的Excel (每月一个Sheet) ----
    output_path = r"C:\Users\Admin\Desktop\卖家精灵.xlsx"
    export_excel(extract_by_month, output_path)

    total_count = sum(len(v) for v in data_by_month.values())
    total_time = time.time() - start_time
    print(f"完成! 共 {total_count} 条, 用时 {total_time:.0f}s, 已保存至 {output_path}")


if __name__ == "__main__":
    get_data()
