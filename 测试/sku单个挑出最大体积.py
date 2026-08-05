import pandas as pd
import numpy as np

# ================= 配置区 =================
FILE_PATH = r"C:\Users\Admin\Desktop\2026.6月仓储费尺寸差异.xlsx"      # 替换为你的文件路径（支持 .xlsx / .csv）
SKU_COL = "SKU"                   # SKU 列名（根据实际表头修改）
VOL_COL = "体积2"                  # 体积2 列名
TARGET_DIFF = 0.0005               # 目标差值
TOLERANCE = 1e-6                  # 浮点容差
# ==========================================

def find_sku_vol_diff(file_path, sku_col, vol_col, target, tol=1e-6):
    """找出相同SKU下体积2最大值与最小值之差等于target的数据"""

    # 1. 读取文件
    if file_path.endswith(".csv"):
        df = pd.read_csv(file_path)
    else:
        df = pd.read_excel(file_path)

    # 2. 确保数值列为数字类型
    df[vol_col] = pd.to_numeric(df[vol_col], errors="coerce")

    # 3. 按 SKU 分组，计算每组体积2的 max、min 及差值
    grouped = df.groupby(sku_col)[vol_col].agg(["min", "max"])
    grouped["diff"] = grouped["max"] - grouped["min"]

    # 4. 筛选差值 ≈ target 的 SKU（浮点安全比较）
    mask = np.isclose(grouped["diff"], target, atol=tol)
    result_skus = grouped[mask]

    if result_skus.empty:
        print(f"未找到体积2极差为 {target} 的SKU")
        return pd.DataFrame()

    print(f"✅ 找到 {len(result_skus)} 个满足条件的SKU：")
    print(result_skus.to_string())

    # 5. 返回原始明细数据（仅保留匹配的SKU）
    matched_detail = df[df[sku_col].isin(result_skus.index)].sort_values([sku_col, vol_col])
    return matched_detail


if __name__ == "__main__":
    result = find_sku_vol_diff(FILE_PATH, SKU_COL, VOL_COL, TARGET_DIFF)

    # 可选：导出结果
    if not result.empty:
        result.to_excel("matched_result.xlsx", index=False)
        print("\n结果已保存至 matched_result.xlsx")