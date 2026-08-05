import cv2
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
import os


def crop_by_template(image_path, template_path, output_excel):
    # 1. 读取原图和模板图
    img = cv2.imread(image_path)
    template = cv2.imread(template_path)

    if img is None:
        print(f"错误：找不到原图 {image_path}")
        return
    if template is None:
        print(f"错误：找不到模板图 {template_path}，请确保文件名正确且已截图保存。")
        return

    # 获取模板的宽高
    h, w = template.shape[:2]

    # 2. 模板匹配
    # 使用标准相关性匹配方法
    result = cv2.matchTemplate(img, template, cv2.TM_CCOEFF_NORMED)

    # 设定阈值，只有相似度大于 0.8 才算匹配成功
    threshold = 0.8
    loc = np.where(result >= threshold)

    min_val, max_val, min_loc, max_loc = cv2.minMaxLoc(result)

    if max_val < threshold:
        print(f"未找到匹配区域。相似度最高仅为: {max_val} (需大于 {threshold})")
        print("提示：请确保 template.png 是从原图中截取的清晰文字。")
        return

    # max_loc 是匹配区域左上角的坐标 (x, y)
    top_left = max_loc

    print(f"成功定位到'交易摘要'，位置: {top_left}, 相似度: {max_val}")

    # 3. 定义裁剪区域
    # 表格在文字下方，我们需要向下偏移
    start_y = top_left[1] + h  # 从文字底部开始
    end_y = img.shape[0]  # 到底部
    start_x = top_left[0]  # 从文字左侧开始（或者你可以微调）
    end_x = img.shape[1]  # 到右侧

    # 裁剪图片 (注意 numpy 的索引是 [y, x])
    cropped_img = img[start_y:end_y, start_x:end_x]

    # 4. 保存裁剪后的图片
    crop_filename = "cropped_table.png"
    cv2.imwrite(crop_filename, cropped_img)
    print(f"截图已保存为: {crop_filename}")

    # 5. 保存到 Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "交易摘要"

    # 插入图片
    # 注意：openpyxl 的 Image 需要文件路径
    img_excel = XLImage(crop_filename)
    ws.add_image(img_excel, 'A1')

    # 自动调整列宽（简单估算）
    ws.column_dimensions['A'].width = 50

    wb.save(output_excel)
    print(f"Excel 已生成: {output_excel}")


# --- 运行配置 ---
# 确保你已经在当前目录下保存了 template.png (只包含"交易摘要"四个字的截图)
if __name__ == "__main__":
    # 这里的 1_0407113508_1.png 是你的原图文件名
    crop_by_template(r"C:\Users\Admin\Desktop\22\1_0407113508_1.png", r"C:\Users\Admin\Desktop\22\PixPin_2026-04-07_11-53-57.png", r"C:\Users\Admin\Desktop\2.png")