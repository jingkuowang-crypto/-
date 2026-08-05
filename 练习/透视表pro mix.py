import pandas as pd

# ===== 映射规则配置 =====
ACCOUNT_MAPPING = [
    # 1. 主营业务收入 - 收入
    {
        "会计科目": "主营业务收入",
        "明细": "收入",
        "source": [
            {"类型": "訂單", "字段": "交易金额"},
            {"类型": "退款", "字段": "交易金额"},
        ],
        "calc_type": "proportional_to_revenue",
        "amount_field": "结算金额USD",
    },
    # 2. 主营业务收入 - 退款
    {
        "会计科目": "主营业务收入",
        "明细": "退款",
        "source": [{"类型": "退款", "字段": "交易金额"}],
        "calc_type": "proportional_to_revenue",
        "amount_field": "结算金额USD",
    },
    # 3. 销售费用 - 平台佣金
    {
        "会计科目": "销售费用",
        "明细": "平台佣金",
        "source": [
            {"类型": "总计", "字段": "成交费 — 固定"},
            {"类型": "总计", "字段": "成交费-因品类而异"},
            {"类型": "总计", "字段": "成交费-其他"},
        ],
        "calc_type": "sum",
        "amount_field": "结算金额USD",
    },
    # 4. 销售费用 - 跨国交易费
    {
        "会计科目": "销售费用",
        "明细": "跨国交易费",
        "source": [{"类型": "总计", "字段": "跨国交易费"}],
        "calc_type": "sum",
        "amount_field": "结算金额USD",
    },
    # 5. 销售费用 - 优惠券
    {
        "会计科目": "销售费用",
        "明细": "优惠券",
        "source": [{"类型": "調整", "说明": "賣家共同出資的優惠券費用"}],
        "calc_type": "sum",
        "amount_field": "结算金额USD",
    },
    # 6. 销售费用 - 广告费
    {
        "会计科目": "销售费用",
        "明细": "广告费",
        "source": [
            {"类型": "其他費用", "说明": "一般推廣刊登費 "},
            {"类型": "其他費用", "说明": "站外推廣刊登費 "},
        ],
        "calc_type": "sum",
        "amount_field": "结算金额USD",
    },
    # 7. 销售费用 - 物品刊登費
    {
        "会计科目": "销售费用",
        "明细": "物品刊登費",
        "source": [
            {"类型": "其他費用", "说明": "物品副標題費 "},
            {"类型": "其他費用", "说明": "刊登費 "},
        ],
        "calc_type": "sum",
        "amount_field": "结算金额USD",
    },
    # 8. 销售费用 - 账号费
    {
        "会计科目": "销售费用",
        "明细": "账号费",
        "source": [{"类型": "其他費用", "说明_contains": "訂用費"}],
        "calc_type": "sum",
        "amount_field": "结算金额USD",
    },
    # 9. 销售费用 - 邮寄费用
    {
        "会计科目": "销售费用",
        "明细": "邮寄费用",
        "source": [{"类型": "郵寄標籤"}],
        "calc_type": "sum",
        "amount_field": "结算金额USD",
    },
    # 10. 其他货币资金 - 提现到外币卡
    {
        "会计科目": "其他货币资金",
        "明细": "提现到外币卡",
        "source": [{"类型": "發款"}],
        "calc_type": "sum",
        "amount_field": "结算金额USD",
    },
    # 11. 交易流水（固定行）
    {
        "会计科目": "交易流水",
        "明细": "交易流水",
        "amount1_value": "娟姐填写",
        "calc_type": "fixed",
    },
    # 12. 成交费
    {
        "会计科目": "销售费用",
        "明细": "成交费",
        "source": [{"类型": "其他費用"}],
        "amount1_value": "",
        "calc_type": "sum",
    },
    # 13. 营业外收入 - 赔偿收入
    {
        "会计科目": "营业外收入",
        "明细": "赔偿收入",
        "amount1_value": "",
        "calc_type": "fixed",
    },
]


def build_account_data(pivot_df, mapping_rules):
    """
    根据映射规则从 pivot_df 构建会计科目表
    """
    data = []

    # 预计算总金额（避免重复计算）
    total_revenue_usd = (
            pivot_df[pivot_df['类型'] == "訂單"]["结算金额USD"].sum() +
            pivot_df[pivot_df['类型'] == "退款"]["结算金额USD"].sum()
    )
    total_transaction_amount = (
            pivot_df[pivot_df['类型'] == "訂單"]["交易金额"].sum() +
            pivot_df[pivot_df['类型'] == "退款"]["交易金额"].sum() +
            pivot_df[pivot_df['类型'] == "总计"]["成交费 — 固定"].sum() +
            pivot_df[pivot_df['类型'] == "总计"]["成交费-因品类而异"].sum() +
            pivot_df[pivot_df['类型'] == "总计"]["成交费-其他"].sum() +
            pivot_df[pivot_df['类型'] == "总计"]["跨国交易费"].sum()
    )

    for rule in mapping_rules:
        amount1 = 0.0
        amount2 = 0.0

        # 固定值处理
        if rule.get("calc_type") == "fixed":
            amount1 = rule.get("amount1_value", 0.0)
        # 求和处理
        elif rule.get("calc_type") == "sum":
            for src in rule["source"]:
                mask = pivot_df["类型"] == src["类型"]

                # 如果有说明字段，则添加说明筛选
                if "说明" in src:
                    mask &= pivot_df["说明"] == src["说明"]
                elif "说明_contains" in src:
                    mask &= pivot_df["说明"].str.contains(src["说明_contains"], na=False)

                # 计算该条件下的金额总和
                val = pivot_df.loc[mask, rule["amount_field"]].sum()
                amount1 += val
        # 按比例分摊处理
        elif rule.get("calc_type") == "proportional_to_revenue":
            base_sum = 0.0
            for src in rule["source"]:
                mask = pivot_df["类型"] == src["类型"]
                if "说明" in src:
                    mask &= pivot_df["说明"] == src["说明"]
                base_val = pivot_df.loc[mask, src["字段"]].sum()
                base_sum += base_val

            # 计算比例并分摊
            ratio = base_sum / total_transaction_amount if total_transaction_amount != 0 else 0
            amount1 = ratio * total_revenue_usd
            amount2 = base_sum

        # 构建行数据
        row = {
            "会计科目": rule["会计科目"],
            "明细": rule["明细"],
            "金额1": amount1,
            "结算币种": "USD"
        }

        # 添加金额2和交易币种（如果需要）
        if rule.get("calc_type") == "proportional_to_revenue":
            row["金额2"] = amount2
            row["交易币种"] = "AUD"
        elif rule.get("calc_type") == "sum":
            row["金额2"] = amount1
            row["交易币种"] = "AUD"
        elif "金额2" in rule:
            row["金额2"] = rule.get("金额2", 0.0)
            row["交易币种"] = rule.get("交易币种", "AUD")

        data.append(row)

    return data


def data_dialysis(path):
    def transformation_zero(value):
        if str(value) == '--':
            return 0.0
        value = str(value).replace(',', '').strip()
        try:
            return float(value)
        except ValueError:
            return 0.0

    # 读取数据
    df = pd.read_excel(path)

    # 数据清洗
    for col in ['運費與處理費', '物品小計', '交易總額', '成交費 — 固定', '成交費 — 因類別而異',
                '非常高「物品與說明不符」率的費用', '跨國交易費', '表現低於標準的費用', '淨額']:
        df[col] = df[col].apply(transformation_zero)

    # 创建数据透视表
    pivot_df = pd.pivot_table(
        data=df,
        index=['類型', '說明'],
        values=['運費與處理費', '物品小計', '交易總額', '成交費 — 固定', '成交費 — 因類別而異',
                '非常高「物品與說明不符」率的費用', '跨國交易費', '表現低於標準的費用', '淨額'],
        aggfunc='sum'
    )
    pivot_df = pivot_df.reset_index()

    # 重排列顺序
    desired_columns = [
        '類型', '說明', '物品小計', '運費與處理費', '交易總額', '成交費 — 固定',
        '成交費 — 因類別而異', '非常高「物品與說明不符」率的費用', '跨國交易費',
        '表現低於標準的費用', '淨額'
    ]
    pivot_df = pivot_df[desired_columns]

    # 重命名列
    pivot_df = pivot_df.rename(columns={
        "物品小計": "求和项:售价", "類型": "类型", "說明": "说明", "運費與處理費": "运费",
        "交易總額": "交易金额", "成交費 — 固定": "成交费 — 固定", "成交費 — 因類別而異": "成交费-因品类而异",
        "非常高「物品與說明不符」率的費用": "成交费-其他", "跨國交易費": "跨国交易费",
        "表現低於標準的費用": "其他", "淨額": "结算金额USD"
    })

    # 添加总计行
    total_row = pivot_df[['运费', '求和项:售价', '交易金额', '成交费 — 固定', '成交费-因品类而异',
                          '成交费-其他', '跨国交易费', '其他', '结算金额USD']].sum()
    total_row['类型'] = '总计'
    total_row['说明'] = ''
    pivot_df = pd.concat([pivot_df, total_row.to_frame().T], ignore_index=True)

    # 使用映射规则生成会计科目表
    new_df = pd.DataFrame(build_account_data(pivot_df, ACCOUNT_MAPPING))

    # 数值格式化
    for col in ['金额1', '金额2']:
        if col in new_df.columns:
            new_df[col] = pd.to_numeric(new_df[col], errors='coerce').fillna(0).round(2)

    # 写入Excel
    with pd.ExcelWriter(path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        pivot_df.to_excel(writer, sheet_name='交易汇总', index=False)
        new_df.to_excel(writer, sheet_name='会计科目', index=False)


# 调用函数
data_dialysis(r"C:\Users\Admin\Desktop\测试文件\AU．AU交易明细.xlsx")