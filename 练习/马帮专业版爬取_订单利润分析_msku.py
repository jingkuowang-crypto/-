# -*- coding: utf-8 -*-
"""
马帮ERP亚马逊专业版 - 订单利润分析数据获取工具
通过API接口登录获取token，分页拉取全部数据并导出Excel

API结构:
  登录: POST https://api-private.mabangerp.com/sso/api/v1/login
  数据: POST https://api-private.mabangerp.com/fba/api/v1/orderProfit/item/list
  汇总: POST https://api-private.mabangerp.com/fba/api/v1/orderProfit/item/summary
"""

import json
import time
import os
import requests
import urllib3
import pandas as pd
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# ============================================================
# 配置
# ============================================================
USERNAME = "15101115113"
PASSWORD = "Wjk.15101115113"

# 时间范围（付款时间）
TIME_START = "2026-07-01"
TIME_END = "2026-07-08"

# 每页条数（最大200）
PER_PAGE = 200

# 输出路径
OUTPUT_DIR = r"C:\Users\Admin\AppData\Roaming\TRAE SOLO CN\ModularData\ai-agent\work-mode-projects\6a4f1adf13be838b71828f8e"
OUTPUT_PATH = os.path.join(OUTPUT_DIR, "马帮ERP_订单利润分析.xlsx")

# API地址
LOGIN_URL = "https://api-private.mabangerp.com/sso/api/v1/login"
DATA_URL = "https://api-private.mabangerp.com/fba/api/v1/orderProfit/item/list"
SUMMARY_URL = "https://api-private.mabangerp.com/fba/api/v1/orderProfit/item/summary"


# ============================================================
# 登录获取Token
# ============================================================
def get_token():
    """登录马帮ERP，返回token字符串"""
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
        LOGIN_URL, headers=headers, data=data, timeout=(7, 10), verify=False
    ).json()
    print(f"登录成功: {response['data']['employeeInfo']['name']}")
    return response["data"]["employeeInfo"]["token"]


# ============================================================
# 构建请求头
# ============================================================
def build_headers(token):
    return {
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "zh-CN,zh;q=0.9,en-US;q=0.8,en;q=0.7",
        "Content-Type": "application/json",
        "Authorization": f"Bearer {token}",
        "ProjectId": "erp",
        "lang": "zh",
        "Origin": "https://amazon-private.mabangerp.com",
        "Referer": "https://amazon-private.mabangerp.com/",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36",
    }


# ============================================================
# 构建请求体
# ============================================================
def build_body(page=1, per_page=PER_PAGE, start_date=TIME_START, end_date=TIME_END):
    return {
        "amazonSite": [],
        "shopId": [],
        "managerId": [],
        "currency": "",
        "dateType": "3",          # 3 = 付款时间
        "startDate": start_date,
        "endDate": end_date,
        "searchContent": "",
        "searchType": "platform_sku",
        "groupBy": "platform_sku",
        "saleId": [],
        "extendSearch": [],
        "shelfStartTime": "",
        "shelfEndTime": "",
        "sortField": "",
        "sortType": "",
        "page": page,
        "perPage": per_page,
    }


# ============================================================
# 获取数据（分页）
# ============================================================
def fetch_all_data(token, start_date=TIME_START, end_date=TIME_END):
    """分页拉取全部数据，返回 list[dict]"""
    headers = build_headers(token)
    all_rows = []
    page = 1
    total = 0

    while True:
        body = build_body(page=page, start_date=start_date, end_date=end_date)
        print(f"  正在获取第 {page} 页 (每页{PER_PAGE}条)...")

        try:
            resp = requests.post(
                DATA_URL,
                headers=headers,
                json=body,
                timeout=(10, 60),
                verify=False,
            )
            resp.raise_for_status()
            result = resp.json()
        except Exception as e:
            print(f"  请求失败: {e}")
            break

        if result.get("code") != 200:
            print(f"  API返回错误: code={result.get('code')}, msg={result.get('msg')}")
            break

        data = result.get("data", {})
        items = data.get("list", [])
        total = data.get("total", 0)

        if not items:
            print(f"  第 {page} 页无数据，停止")
            break

        all_rows.extend(items)
        print(f"  获取 {len(items)} 行，累计 {len(all_rows)}/{total}")

        if len(all_rows) >= total or len(items) < PER_PAGE:
            break

        page += 1
        time.sleep(0.5)

    print(f"\n数据获取完成: 共 {len(all_rows)} 条记录 (总计 {total})")
    return all_rows


# ============================================================
# 获取汇总数据
# ============================================================
def fetch_summary(token, start_date=TIME_START, end_date=TIME_END):
    """获取汇总（合计行）数据"""
    headers = build_headers(token)
    body = build_body(start_date=start_date, end_date=end_date)

    try:
        resp = requests.post(
            SUMMARY_URL,
            headers=headers,
            json=body,
            timeout=(10, 60),
            verify=False,
        )
        resp.raise_for_status()
        result = resp.json()
        if result.get("code") == 200:
            return result.get("data", {})
    except Exception as e:
        print(f"  获取汇总数据失败: {e}")
    return {}


# ============================================================
# 字段映射：API字段 -> Excel列名
# ============================================================
FIELD_MAP = [
    # 基本信息
    ("platform_sku", "平台SKU"),
    ("sku", "SKU"),
    ("asin", "ASIN"),
    ("parent_asin", "父ASIN"),
    ("main_sku", "主SKU"),
    ("stock_name", "品名"),
    ("image_url", "商品图片"),
    ("shop_name", "店铺"),
    ("site_name", "站点"),
    ("shop_manager", "店铺负责人"),
    ("amazon_site", "站点代码"),
    ("currency", "币种"),
    ("currency_rate", "汇率"),
    ("posted_month", "月份"),
    ("month", "时间范围"),
    ("shelf_time", "上架时间"),
    ("purchase_date", "付款日期"),

    # 销量数据
    ("sales", "销量"),
    ("order_num", "订单量"),
    ("fba_sales", "FBA销量"),
    ("fbm_sales", "FBM销量"),
    ("refund_quantity", "退款数量"),
    ("fba_refund_quantity", "FBA退款量"),
    ("fbm_refund_quantity", "FBM退款量"),
    ("replenish_quantity", "补货数量"),
    ("compensate_quantity", "赔偿数量"),
    ("evaluation_quantity", "测评数量"),
    ("return_quantity", "退货数量"),
    ("customer_returns_quantity", "客户退货量"),
    ("warehouse_damage_quantity", "仓库损坏量"),
    ("warehouse_lost_quantity", "仓库丢失量"),

    # 广告数据
    ("ad_order_num", "广告订单数"),
    ("ad_product_sales", "广告销售额"),
    ("ad_sp_product_sales", "SP广告销售额"),
    ("ad_sd_product_sales", "SD广告销售额"),
    ("ad_sb_product_sales", "SB广告销售额"),
    ("ad_sbv_product_sales", "SBV广告销售额"),
    ("cost_of_advertising", "广告花费"),
    ("sp_advert_cost", "SP广告花费"),
    ("sd_advert_cost", "SD广告花费"),
    ("sb_advert_cost", "SB广告花费"),
    ("sbv_advert_cost", "SBV广告花费"),
    ("ad_order_num_scale", "广告订单占比"),
    ("ad_product_sales_scale", "广告销售额占比"),

    # 收入
    ("product_sales", "产品销售额"),
    ("shipping_credits", "运费收入"),
    ("gift_packaging_fee", "礼品包装费"),
    ("promotional_rebate_refunds", "促销返点退款"),
    ("score_income", "积分收入"),
    ("cod", "COD"),
    ("liquidation", "清算"),
    ("fba_liquidation_proceeds", "FBA清算收入"),
    ("advert_product_sales", "广告产品销售"),
    ("evaluation_product_sales", "测评销售额"),
    ("guarantee", "担保赔偿"),
    ("other_compensation", "其他补偿"),
    ("safe_t_reimbursement", "SAFE-T报销"),
    ("shipping_reimbursement", "运费报销"),

    # 退款收入
    ("product_sale_refunds", "产品销售退款"),
    ("shipping_credit_refunds", "运费退款"),
    ("gift_wrap_credit_refunds", "礼品包装退款"),
    ("selling_fee_refunds", "销售佣金退款"),
    ("transaction_fee_refunds", "交易费退款"),
    ("refund_for_advertiser", "广告退款"),
    ("score_refund", "积分退款"),
    ("charge_backs", "拒付"),
    ("a_to_z_guarantee_claims_charge_backs", "A-to-Z索赔拒付"),

    # 支出-平台费用
    ("selling_fees", "销售佣金"),
    ("promotional_rebates", "促销返点"),
    ("transaction_fees", "交易费"),
    ("fba_transaction_fees", "FBA交易费"),
    ("trial_fba_transaction_fees", "试用FBA交易费"),
    ("multi_channel_transaction_fees", "多渠道交易费"),
    ("fba_transportation_fee", "FBA运输费"),
    ("other_shipping_fees", "其他运费"),
    ("month_storage_fees", "月仓储费"),
    ("long_storage_fees", "长期仓储费"),
    ("excess_storage_fees", "超额仓储费"),
    ("other_storage_fee", "其他仓储费"),
    ("fba_inventory_and_inbound_services_fees", "FBA库存和入库服务费"),
    ("shipping_label_purchases", "运输标签购买"),
    ("inventory_placement_service_fee", "库存放置服务费"),
    ("manual_processing_fee", "人工处理费"),
    ("order_related_fee", "订单相关费用"),
    ("other_transaction_fees", "其他交易费"),
    ("other_fees", "其他费用"),
    ("service_fees", "服务费"),
    ("subscription_fee", "订阅费"),
    ("additional_service_charge", "附加服务费"),
    ("other_platform_fees", "其他平台费用"),
    ("inventory_adjustment_fee", "库存调整费"),
    ("other_inventory_adjustment_fee", "其他库存调整"),
    ("amazon_partner_shipping_fee", "亚马逊合作运费"),
    ("remove_disposal_fee", "移除/处置费"),
    ("remove_restocking_fee", "移除补货费"),
    ("other_warehousing_service_fees", "其他仓储服务费"),
    ("fba_inbound_defect_fee", "FBA入库缺陷费"),
    ("return_processing_fee", "退货处理费"),
    ("not_matched_fee", "未匹配费用"),

    # 支出-成本
    ("cost", "商品成本"),
    ("order_cost", "订单成本"),
    ("order_package_cost", "订单包材费"),
    ("order_head_shipping", "订单头程运费"),
    ("order_shipping_cost", "订单运费"),
    ("head_shipping", "头程运费"),
    ("package_cost", "包材费"),
    ("shipping_cost", "运费"),
    ("multi_channel_cost", "多渠道成本"),
    ("multi_channel_head_shipping", "多渠道头程"),
    ("multi_channel_package_cost", "多渠道包材"),
    ("return_cost", "退货成本"),
    ("return_package_cost", "退货包材费"),
    ("return_head_shipping", "退货头程运费"),
    ("return_unsellable_cost", "不可售退货成本"),
    ("return_unsellable_head_shipping", "不可售退货头程"),
    ("return_unsellable_package_cost", "不可售退货包材"),
    ("remove_cost", "移除成本"),
    ("remove_package_cost", "移除包材费"),
    ("remove_head_shipping", "移除头程运费"),
    ("adjustment_cost", "调整成本"),
    ("adjustment_package_cost", "调整包材费"),
    ("adjustment_head_shipping", "调整头程运费"),

    # 支出-其他
    ("vat_tax", "VAT税费"),
    ("transfers", "转账费"),
    ("evaluation_fee", "测评费"),
    ("promotion_fee", "促销费"),
    ("spike", "秒杀"),
    ("coupon", "优惠券"),
    ("early_reviewer", "早期评论人"),
    ("vine", "Vine"),
    ("shop_other_fee", "店铺其他费用"),
    ("item_other_fee", "商品其他费用"),
    ("employee_other_fee", "员工其他费用"),
    ("withholding_tax", "预扣税"),

    # 利润
    ("profit", "毛利"),
    ("rate", "毛利率"),

    # 占比
    ("product_sale_refunds_scale", "退款率"),
    ("transaction_fees_scale", "交易费占比"),
    ("selling_fees_scale", "佣金占比"),
    ("month_storage_fees_scale", "仓储费占比"),
    ("cost_of_advertising_scale", "广告占比"),
    ("promotion_fee_scale", "促销占比"),
    ("head_shipping_scale", "头程占比"),
    ("cost_scale", "成本占比"),
    ("local_fees_scale", "本地费用占比"),

    # 税务相关
    ("product_sales_tax", "产品销售税"),
    ("shipping_credits_tax", "运费税"),
    ("gift_wrap_credits_tax", "包装税"),
    ("promotional_rebates_tax", "促销税"),
    ("order_regulatory_fee", "监管费"),
    ("amazon_obligated_tax_withheld", "亚马逊代扣税"),
    ("collection_and_payment_marketplace_tax", "代收代缴税"),
    ("product_shipping_and_gift_wrap_taxes_collected", "包装运费税"),
    ("commingling_vat_expense", "混储VAT支出"),
    ("commingling_vat_income", "混储VAT收入"),

    # 链接
    ("asin_url", "ASIN链接"),
]


# ============================================================
# 导出Excel
# ============================================================
def export_to_excel(rows, summary, output_path, start_date, end_date):
    if not rows:
        print("没有数据可导出")
        return

    # 转换数据
    data = []
    for i, row in enumerate(rows):
        item = {"序号": i + 1}
        # 从sku_list中提取品名（优先取第一个）
        sku_list = row.get("sku_list", [])
        if sku_list and isinstance(sku_list, list) and len(sku_list) > 0:
            product_name = sku_list[0].get("stock_name", "") or ""
        else:
            product_name = ""
        for api_field, col_name in FIELD_MAP:
            if api_field == "stock_name":
                # 优先用sku_list中的品名，其次用顶层的stock_name
                val = product_name if product_name else row.get(api_field, "")
            else:
                val = row.get(api_field, "")
            item[col_name] = val
        data.append(item)

    df = pd.DataFrame(data)

    # 数值列转换
    numeric_fields = set()
    for api_field, _ in FIELD_MAP:
        if api_field in [
            "sales", "order_num", "fba_sales", "fbm_sales",
            "refund_quantity", "fba_refund_quantity", "fbm_refund_quantity",
            "replenish_quantity", "compensate_quantity", "evaluation_quantity",
            "return_quantity", "customer_returns_quantity",
            "warehouse_damage_quantity", "warehouse_lost_quantity",
            "ad_order_num", "ad_sp_order_num", "ad_sd_order_num",
            "ad_sb_order_num", "ad_sbv_order_num",
            "currency_rate",
            "product_sales", "shipping_credits", "gift_packaging_fee",
            "promotional_rebate_refunds", "transaction_fee_refunds",
            "selling_fee_refunds", "refund_for_advertiser",
            "shipping_reimbursement", "safe_t_reimbursement",
            "liquidation", "fba_liquidation_proceeds",
            "fba_liquidations_proceeds_adjustments", "cod",
            "product_sale_refunds", "shipping_credit_refunds",
            "gift_wrap_credit_refunds", "charge_backs",
            "a_to_z_guarantee_claims_charge_backs",
            "selling_fees", "score_income", "score_refund",
            "promotional_rebates", "month_storage_fees",
            "long_storage_fees", "excess_storage_fees",
            "agl_logistics_freight", "agl_tax",
            "fba_inventory_and_inbound_services_fees",
            "shipping_label_purchases", "inventory_placement_service_fee",
            "manual_processing_fee", "order_related_fee",
            "cost_of_advertising", "other_transaction_fees",
            "other_fees", "shop_other_fee", "item_other_fee",
            "employee_other_fee", "vat_tax", "transfers",
            "evaluation_fee", "order_cost", "order_package_cost",
            "order_head_shipping", "order_shipping_cost",
            "return_cost", "return_package_cost", "return_head_shipping",
            "remove_cost", "remove_package_cost", "remove_head_shipping",
            "adjustment_cost", "adjustment_package_cost",
            "adjustment_head_shipping", "evaluation_product_sales",
            "shipping_cost", "other_transaction_fees_refunds",
            "return_unsellable_cost", "return_unsellable_head_shipping",
            "return_unsellable_package_cost",
            "commingling_vat_expense", "commingling_vat_income",
            "fba_inbound_defect_fee", "not_matched_fee",
            "return_processing_fee", "fba_transaction_fee_refunds",
            "adjustment_fba_transaction_fees_refund",
            "product_shipping_and_gift_wrap_taxes_collected",
            "product_sales_tax", "shipping_credits_tax",
            "gift_wrap_credits_tax", "promotional_rebates_tax",
            "order_regulatory_fee", "order_retro_charge_marketplace_tax",
            "product_shipping_and_gift_wrap_taxes_refunded",
            "refund_product_sales_tax", "refund_shipping_credits_tax",
            "refund_gift_wrap_credits_tax", "refund_promotional_rebates_tax",
            "refund_regulatory_fee", "refund_retro_charge_marketplace_tax",
            "amazon_obligated_tax_withheld",
            "collection_and_payment_marketplace_tax",
            "collection_and_payment_refund_marketplace_tax",
            "collection_and_payment_order_tax_on_regulatory_fee",
            "collection_and_payment_refund_tax_on_regulatory_fee",
            "collection_and_payment_lvig",
            "collection_and_payment_refund_lvig",
            "withholding_tax",
            "sd_advert_cost", "sp_advert_cost", "sb_advert_cost",
            "sbv_advert_cost", "advert_difference",
            "promotion_fee", "spike", "coupon", "early_reviewer", "vine",
            "other_storage_fee", "amazon_partner_shipping_fee",
            "remove_disposal_fee", "remove_restocking_fee",
            "other_warehousing_service_fees", "service_fees",
            "subscription_fee", "additional_service_charge",
            "other_platform_fees", "inventory_adjustment_fee",
            "other_inventory_adjustment_fee",
            "transaction_fees", "fba_transaction_fees",
            "trial_fba_transaction_fees",
            "multi_channel_transaction_fees", "fba_transportation_fee",
            "other_shipping_fees",
            "guarantee", "customer_returns", "customer_service_questions",
            "warehouse_damage", "warehouse_lost", "other_compensation",
            "advert_product_sales", "ad_product_sales",
            "ad_sp_product_sales", "ad_sd_product_sales",
            "ad_sb_product_sales", "ad_sbv_product_sales",
            "cost", "multi_channel_cost", "head_shipping",
            "multi_channel_head_shipping", "package_cost",
            "multi_channel_package_cost",
            "fba_sales", "fbm_sales", "multi_channel_sales",
            "fba_product_sales", "product_sales_non_fba",
            "fba_shipping_credits", "shipping_credits_non_fba",
            "fba_product_sale_refunds", "product_sale_refunds_non_fba",
            "fba_shipping_credit_refunds", "shipping_credit_refunds_non_fba",
            "fba_selling_fees", "seller_fulfilled_selling_fees",
            "weight_handling_fee", "order_processing_fee",
            "pick_and_pack_fee",
            "liquidations_marketplace_tax",
            "month_storage_fees_report", "month_storage_fees_difference",
            "long_storage_fees_report", "long_storage_fees_difference",
            "profit", "rate",
            "product_shipping_and_gift_wrap_taxes_collected",
            "available_return_quantity", "not_for_sale_return_quantity",
        ]:
            numeric_fields.add(api_field)

    for api_field, col_name in FIELD_MAP:
        if api_field in numeric_fields and col_name in df.columns:
            df[col_name] = pd.to_numeric(
                df[col_name].replace({"--": None, "-": None, "": None, None: None}),
                errors="coerce",
            )

    # 写入Excel
    sheet_name = f"订单利润_{start_date}~{end_date}"
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name[:31], index=False)

        # 汇总数据sheet
        if summary:
            summary_rows = []
            for k, v in summary.items():
                summary_rows.append({"字段": k, "值": str(v)})
            summary_df = pd.DataFrame(summary_rows)
            summary_df.to_excel(writer, sheet_name="汇总数据", index=False)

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
            worksheet.column_dimensions[col_letter].width = min(max_len + 4, 30)

    print(f"\nExcel已导出: {output_path}")
    print(f"  数据行数: {len(df)}")
    print(f"  数据列数: {len(df.columns)}")
    print(f"  时间范围: {start_date} ~ {end_date}")


# ============================================================
# 主程序
# ============================================================
if __name__ == "__main__":
    print("=" * 60)
    print("马帮ERP - 订单利润分析数据获取")
    print(f"时间范围: {TIME_START} ~ {TIME_END}")
    print("=" * 60)

    # 1. 登录获取token
    print("\n[1/3] 登录获取Token...")
    token = get_token()

    # 2. 获取数据
    print(f"\n[2/3] 获取数据...")
    rows = fetch_all_data(token, start_date=TIME_START, end_date=TIME_END)

    # 获取汇总
    print(f"\n  获取汇总数据...")
    summary = fetch_summary(token, start_date=TIME_START, end_date=TIME_END)

    # 3. 导出Excel
    print(f"\n[3/3] 导出Excel...")
    export_to_excel(rows, summary, OUTPUT_PATH, TIME_START, TIME_END)

    print("\n" + "=" * 60)
    print("完成!")
    print("=" * 60)
