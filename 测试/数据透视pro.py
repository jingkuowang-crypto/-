import pandas as pd


def data_dialysis(path):
    def transformation_zero(value):
        if str(value) == '--':
            return 0.0
        value = str(value).replace(',', '').strip()
        return float(value)

    df = pd.read_excel(path)
    for col in ['運費與處理費', '物品小計', '交易總額', '成交費 — 固定', '成交費 — 因類別而異',
                '非常高「物品與說明不符」率的費用', '跨國交易費', '表現低於標準的費用', '淨額']:
        df[col] = df[col].apply(transformation_zero)
    pivot_df = pd.pivot_table(
        data=df,
        index=['類型', '說明'],  # 行标签（多级索引）
        values=['運費與處理費', '物品小計', '交易總額', '成交費 — 固定', '成交費 — 因類別而異',
                '非常高「物品與說明不符」率的費用', '跨國交易費', '表現低於標準的費用', '淨額'],  # 要聚合的列
        aggfunc='sum'  # 聚合函数：求和
    )
    pivot_df = pivot_df.reset_index()

    desired_columns = [
        '類型',
        '說明',
        '物品小計',
        '運費與處理費',
        '交易總額',  # 交易金额
        '成交費 — 固定',
        '成交費 — 因類別而異',
        '非常高「物品與說明不符」率的費用',
        '跨國交易費',
        '表現低於標準的費用',
        '淨額'  # 结算金额USD
    ]

    # 重排列顺序
    pivot_df = pivot_df[desired_columns]
    pivot_df = pivot_df.rename(
        columns={"物品小計": "求和项:售价", "類型": "类型", "說明": "说明", "運費與處理費": "运费",
                 "交易總額": "交易金额", "成交費 — 固定": "成交费 — 固定", "成交費 — 因類別而異": "成交费-因品类而异",
                 "非常高「物品與說明不符」率的費用": "成交费-其他", "跨國交易費": "跨国交易费",
                 "表現低於標準的費用": "其他", "淨額": "结算金额USD"})

    total_row = pivot_df[['运费', '求和项:售价', '交易金额', '成交费 — 固定', '成交费-因品类而异', '成交费-其他', '跨国交易费', '其他','结算金额USD']].sum()
    total_row['类型'] = '总计'
    total_row['说明'] = ''  # 或 '-'、'合计' 等
    pivot_df = pd.concat([pivot_df, total_row.to_frame().T], ignore_index=True)
    data = [
        {"会计科目": "主营业务收入", "明细": "收入", "金额1": ((pivot_df[pivot_df['类型'] == "訂單"]["结算金额USD"].sum() +pivot_df[pivot_df['类型'] == "退款"]["结算金额USD"].sum()) / (
                                                        pivot_df[pivot_df['类型'] == "訂單"]["交易金额"].sum() +pivot_df[pivot_df['类型'] == "退款"]["交易金额"].sum() +pivot_df[pivot_df['类型'] == "总计"][
                                                                           "成交费 — 固定"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "成交费-因品类而异"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "成交费-其他"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "跨国交易费"].sum()))                          *
                                                              pivot_df[pivot_df['类型'] == "訂單"]["交易金额"].sum(),
         "结算币种": "USD", "金额2": pivot_df[pivot_df['类型'] == "訂單"]["交易金额"].sum(), "交易币种": "AUD"},
        {"会计科目": "主营业务收入", "明细": "退款", "金额1": ((pivot_df[pivot_df['类型'] == "訂單"][
                                                                    "结算金额USD"].sum() +
                                                                pivot_df[pivot_df['类型'] == "退款"][
                                                                    "结算金额USD"].sum()) / (
                                                                       pivot_df[pivot_df['类型'] == "訂單"][
                                                                           "交易金额"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "退款"][
                                                                           "交易金额"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "成交费 — 固定"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "成交费-因品类而异"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "成交费-其他"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "跨国交易费"].sum())) *
                                                              pivot_df[pivot_df['类型'] == "退款"]["交易金额"].sum(),
         "结算币种": "USD", "金额2": pivot_df[pivot_df['类型'] == "退款"]["交易金额"].sum(), "交易币种": "AUD"},
        {"会计科目": "销售费用", "明细": "平台佣金", "金额1": ((pivot_df[pivot_df['类型'] == "訂單"][
                                                                    "结算金额USD"].sum() +
                                                                pivot_df[pivot_df['类型'] == "退款"][
                                                                    "结算金额USD"].sum()) / (
                                                                       pivot_df[pivot_df['类型'] == "訂單"][
                                                                           "交易金额"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "退款"][
                                                                           "交易金额"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "成交费 — 固定"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "成交费-因品类而异"].sum() +
                                                                       pivot_df[pivot_df['类型'] == "总计"][
                                                                           "成交费-其他"].sum()+
                                                                         pivot_df[pivot_df['类型'] == "总计"][
                                                                             "跨国交易费"].sum())) *
                                                              (pivot_df[pivot_df['类型'] == "总计"][
                                                                  "成交费 — 固定"].sum() +
                                                              pivot_df[pivot_df['类型'] == "总计"][
                                                                  "成交费-因品类而异"].sum() +
                                                              pivot_df[pivot_df['类型'] == "总计"]["成交费-其他"].sum()),
         "结算币种": "USD",
         "金额2": pivot_df[pivot_df['类型'] == "总计"]["成交费 — 固定"].sum() + pivot_df[pivot_df['类型'] == "总计"]["成交费-因品类而异"].sum() +
                  pivot_df[pivot_df['类型'] == "总计"]["成交费-其他"].sum(), "交易币种": "AUD",
                  },
        {"会计科目": "销售费用", "明细": "跨国交易费", "金额1": ((pivot_df[pivot_df['类型'] == "訂單"][
                                                                      "结算金额USD"].sum() +
                                                                  pivot_df[pivot_df['类型'] == "退款"][
                                                                      "结算金额USD"].sum()) / (
                                                                         pivot_df[pivot_df['类型'] == "訂單"][
                                                                             "交易金额"].sum() +
                                                                         pivot_df[pivot_df['类型'] == "退款"][
                                                                             "交易金额"].sum() +
                                                                         pivot_df[pivot_df['类型'] == "总计"][
                                                                             "成交费 — 固定"].sum() +
                                                                         pivot_df[pivot_df['类型'] == "总计"][
                                                                             "成交费-因品类而异"].sum() +
                                                                         pivot_df[pivot_df['类型'] == "总计"][
                                                                             "成交费-其他"].sum() +
                                                                         pivot_df[pivot_df['类型'] == "总计"][
                                                                             "跨国交易费"].sum())) *
                                                                pivot_df[pivot_df['类型'] == "总计"][
                                                                    "跨国交易费"].sum(), "结算币种": "USD",
         "金额2": pivot_df[pivot_df['类型'] == "总计"]["跨国交易费"].sum(), "交易币种": "AUD"},

        {"会计科目": "销售费用", "明细": "邮寄费用",        "金额1": pivot_df[pivot_df['类型'] == "郵寄標籤"]["结算金额USD"].sum(), "结算币种": "USD"},

        {"会计科目": "其他货币资金", "明细": "提现到外币卡", "金额1": pivot_df[pivot_df['类型'] == "發款"]["结算金额USD"].sum(), "结算币种": "USD"}

    ]
    # 賣家共同出資的優惠券費用
    is_advertising_costs = len(pivot_df[(pivot_df['类型'] == '調整') & (pivot_df['说明'] == '賣家共同出資的優惠券費用')])
    platform_commission_index = None
    for i, item in enumerate(data):
        if item["明细"] == "跨国交易费":
            platform_commission_index = i
            break

    if is_advertising_costs > 0:
        # 在 "平台佣金" 后插入优惠券
        data.insert(platform_commission_index + 1, {"会计科目": "销售费用","明细": "优惠券",
            "金额1": pivot_df[pivot_df['说明'] == '賣家共同出資的優惠券費用']["结算金额USD"].sum(),
            "结算币种": "USD",
            "金额2": pivot_df[pivot_df['类型'] == "訂單"]["交易金额"].sum() +
                              pivot_df[pivot_df['类型'] == "退款"]["交易金额"].sum() +
                              pivot_df[pivot_df['类型'] == "总计"]["成交费 — 固定"].sum() +
                              pivot_df[pivot_df['类型'] == "总计"]["成交费-因品类而异"].sum() +
                              pivot_df[pivot_df['类型'] == "总计"]["成交费-其他"].sum() +
                              pivot_df[pivot_df['类型'] == "总计"]["跨国交易费"].sum()})
    else:
        data.insert(platform_commission_index + 1,{"会计科目": "销售费用","明细":"优惠券","金额1":"0","结算币种":"USD" ,"金额2":pivot_df[pivot_df['类型'] == "訂單"]["交易金额"].sum() + pivot_df[pivot_df['类型'] == "退款"]["交易金额"].sum() + pivot_df[pivot_df['类型'] == "总计"]["成交费 — 固定"].sum() + pivot_df[pivot_df['类型'] == "总计"]["成交费-因品类而异"].sum() + pivot_df[pivot_df['类型'] == "总计"]["成交费-其他"].sum() + pivot_df[pivot_df['类型'] == "总计"]["跨国交易费"].sum()}),

#--------------------------------------------------------------------------------------

    is_advertising_costs = len(pivot_df[(pivot_df['类型'] == '其他費用') & ((pivot_df['说明'] == '一般推廣刊登費 ') | (pivot_df['说明'] == '站外推廣刊登費 '))])
    platform_commission_index = None
    for i, item in enumerate(data):
        if item["明细"] == "优惠券":
            platform_commission_index = i
            break

    if is_advertising_costs > 0:
        # 在 "平台佣金" 后插入优惠券
        data.insert(platform_commission_index + 1, {"会计科目": "销售费用","明细": "广告费",
            "金额1": pivot_df[pivot_df['说明'] == '一般推廣刊登費 ']["结算金额USD"].sum() + pivot_df[pivot_df['说明'] == '站外推廣刊登費 ']["结算金额USD"].sum(),
            "结算币种": "USD","金额2": pivot_df[pivot_df['类型'] == "訂單"]["结算金额USD"].sum() + pivot_df[pivot_df['类型'] == "退款"]["结算金额USD"].sum()})
    else:
        data.insert(platform_commission_index + 1,{"会计科目": "销售费用", "明细": "广告费", "金额1": "0", "结算币种": "USD",
                                                   "金额2": pivot_df[pivot_df['类型'] == "訂單"]["结算金额USD"].sum() + pivot_df[pivot_df['类型'] == "退款"]["结算金额USD"].sum()}),

    # --------------------------------------------------------------------------------------

    is_advertising_costs = len(pivot_df[(pivot_df['类型'] == '其他費用') & ((pivot_df['说明'] == '物品副標題費 ') | (pivot_df['说明'] == '刊登費 '))])
    platform_commission_index = None
    for i, item in enumerate(data):
        if item["明细"] == "广告费":
            platform_commission_index = i
            break

    if is_advertising_costs > 0:
        # 在 "平台佣金" 后插入优惠券
        data.insert(platform_commission_index + 1, {"会计科目": "销售费用","明细": "物品刊登費",
            "金额1": pivot_df[pivot_df['说明'] == '物品副標題費 ']["结算金额USD"].sum() + pivot_df[pivot_df['说明'] == '刊登費 ']["结算金额USD"].sum(),
            "结算币种": "USD"})
    else:
        data.insert(platform_commission_index + 1,{"会计科目": "销售费用", "明细": "物品刊登費", "金额1": "0", "结算币种": "USD"}),


    # --------------------------------------------------------------------------------------

    is_advertising_costs = len(pivot_df[(pivot_df['类型'] == '其他費用') &  (pivot_df['说明'].str.contains('成交費',na=False))])
    platform_commission_index = None
    for i, item in enumerate(data):
        if item["明细"] == "物品刊登費":
            platform_commission_index = i
            break

    if is_advertising_costs > 0:
        # 在 "平台佣金" 后插入优惠券
        data.insert(platform_commission_index + 1, {"会计科目": "销售费用","明细": "成交費",
            "金额1": pivot_df[(pivot_df['类型'] == "其他費用") & (pivot_df['说明'] == '成交費 ')]['结算金额USD'].sum(),
            "结算币种": "USD"})
    else:
        data.insert(platform_commission_index + 1,{"会计科目": "销售费用", "明细": "成交費", "金额1": "0", "结算币种": "USD"}),

    # --------------------------------------------------------------------------------------

    is_advertising_costs = len(pivot_df[(pivot_df['类型'] == '索償')])
    platform_commission_index = None
    for i, item in enumerate(data):
        if item["明细"] == "成交費":
            platform_commission_index = i
            break

    if is_advertising_costs > 0:
        # 在 "平台佣金" 后插入优惠券
        data.insert(platform_commission_index + 1, {"会计科目": "销售费用","明细": "索償",
            "金额1": pivot_df[pivot_df['类型'] == "索償"]["结算金额USD"].sum(),
            "结算币种": "USD"})
    else:
        data.insert(platform_commission_index + 1,{"会计科目": "销售费用", "明细": "索償", "金额1": "0", "结算币种": "USD"}),

    # --------------------------------------------------------------------------------------

    is_advertising_costs = len(pivot_df[(pivot_df['类型'] == '收費') &  (pivot_df['说明'].str.contains('轉賬',na=False))])
    platform_commission_index = None
    for i, item in enumerate(data):
        if item["明细"] == "索償":
            platform_commission_index = i
            break

    if is_advertising_costs > 0:
        # 在 "平台佣金" 后插入优惠券
        data.insert(platform_commission_index + 1, {"会计科目": "销售费用","明细": "林总转入",
            "金额1": pivot_df[pivot_df['说明'].str.contains('轉賬',na=False)]["结算金额USD"].sum(),
            "结算币种": "USD"})
    else:
        data.insert(platform_commission_index + 1,{"会计科目": "销售费用", "明细": "林总转入", "金额1": "0", "结算币种": "USD"}),

    # --------------------------------------------------------------------------------------

    is_advertising_costs = len(pivot_df[(pivot_df['类型'] == '其他費用') &  (pivot_df['说明'].str.contains('訂用費',na=False))])
    platform_commission_index = None
    for i, item in enumerate(data):
        if item["明细"] == "物品刊登費":
            platform_commission_index = i
            break

    if is_advertising_costs > 0:
        # 在 "平台佣金" 后插入优惠券
        data.insert(platform_commission_index + 1, {"会计科目": "销售费用","明细": "账号费",
            "金额1": pivot_df[pivot_df['说明'].str.contains('訂用費',na=False)]["结算金额USD"].sum(),
            "结算币种": "USD"})
    else:
        data.insert(platform_commission_index + 1,{"会计科目": "销售费用", "明细": "账号费", "金额1": "0", "结算币种": "USD"}),

    # --------------------------------------------------------------------------------------

    platform_commission_index = None
    for i, item in enumerate(data):
        if item["明细"] == "提现到外币卡":
            platform_commission_index = i
            break

    data.insert(platform_commission_index + 1,{"会计科目": "交易流水", "明细": "交易流水", "金额1":"娟姐填写", "结算币种": "USD"}),


    # --------------------------------------------------------------------------------------
    for item in data:
        for key in ['金额1', '金额2']:
            if key in item and item[key] is not None and item[key] != '':
                try:
                    # 统一转为浮点数并四舍五入到2位小数
                    num = float(item[key])
                    item[key] = round(num, 2)  # 保留为 float 类型（非字符串），确保Excel可计算
                except (ValueError, TypeError):
                    item[key] = 0.0  # 转换失败时设为0.0（如原为"0"字符串等）
            elif key in item:  # 处理 None 或空字符串
                item[key] = 0.0
    # ["会计科目", "明细", "金额", "结算币种", "金额", "交易币种"]
    new_df = pd.DataFrame(data=data)
    with pd.ExcelWriter(path, engine='openpyxl',mode='a', if_sheet_exists='replace') as writer:
        pivot_df.to_excel(writer, sheet_name='交易汇总', index=False)
        new_df.to_excel(writer, sheet_name='会计科目', index=False)


data_dialysis(r"C:\Users\Admin\Desktop\YS．US交易明细.xlsx")
