import base64
import json

import httpx

# 图片路径 文件格式不对，把文件转化为png或者jpg我试过jpg不行，你确定你试过？
image_path = r"C:\Users\Admin\Desktop\活动备注\PixPin_2026-02-11_15-16-54.png"
with open(image_path, "rb") as image_file:
    image_data = image_file.read()
    base64_str = base64.b64encode(image_data).decode("utf-8")
url = "http://127.0.0.1:1224/api/ocr" # 127.0.0.1代表本地，1224代表端口
data = {
    "base64": base64_str,
    # 可选参数示例
    "options": {
        "data.format": "text",
    }
}
headers = {"Content-Type": "application/json"}
response = httpx.post(url, json=data, headers=headers)
print(response.json())
print(response.json()['data'])
# 这个工具是本地运行的,可以用代码调用本地，然后提取文字，想了解更多，自己上官网看看
# 官网是