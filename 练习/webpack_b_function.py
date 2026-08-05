# -*- coding: utf-8 -*-
"""
JavaScript `return b()(e).toString()` 的 Python 实现
分析并模拟 webpack 打包代码中的模块加载和调用模式
"""

import base64
import json
from typing import Any, Callable, Dict, Optional


class Module:
    """模拟 JavaScript 模块"""

    def __init__(self, exports: Optional[Dict] = None, default: Optional[Any] = None, is_es_module: bool = False):
        self.exports = exports or {}
        self.default = default
        self.__esModule = is_es_module

    def __getattr__(self, name: str) -> Any:
        if name == 'default':
            return self.default
        return self.exports.get(name)

    def __repr__(self) -> str:
        return f"Module(esModule={self.__esModule}, default={self.default})"


class WebpackModuleSystem:
    """模拟 webpack 模块系统"""

    def __init__(self):
        self.cache = {}
        self.modules = {}
        self._init_modules()

    def _init_modules(self):
        """初始化模块 - 模拟 n("72fe") 加载的 CryptoJS 模块"""

        # 模拟 CryptoJS 库
        class CryptoJS:
            """模拟 CryptoJS"""

            class enc:
                """编码器"""

                class Base64:
                    @staticmethod
                    def stringify(data) -> str:
                        """将 bytes 转为 Base64 字符串"""
                        if isinstance(data, bytes):
                            return base64.b64encode(data).decode('utf-8')
                        return str(data)

                    @staticmethod
                    def parse(base64_str: str) -> bytes:
                        """将 Base64 字符串转为 bytes"""
                        return base64.b64decode(base64_str)

                class Hex:
                    @staticmethod
                    def stringify(data) -> str:
                        """将 bytes 转为 Hex 字符串"""
                        if isinstance(data, bytes):
                            return data.hex()
                        return hex(data)

                    @staticmethod
                    def parse(hex_str: str) -> bytes:
                        """将 Hex 字符串转为 bytes"""
                        return bytes.fromhex(hex_str)

            class AES:
                """AES 加密"""

                @staticmethod
                def encrypt(data, key, config=None):
                    """模拟 AES 加密"""
                    # 简化实现
                    if isinstance(data, str):
                        data = data.encode('utf-8')
                    if isinstance(key, str):
                        key = key.encode('utf-8')

                    # 返回模拟的加密结果
                    return {
                        'ciphertext': base64.b64encode(data[:16]),
                        'key': key,
                        'iv': config.get('iv', b'\x00' * 16) if config else b'\x00' * 16
                    }

        # 创建模块
        crypto_module = CryptoJS()
        self.modules["72fe"] = Module(default=crypto_module, is_es_module=True)

    def require(self, module_id: str) -> Module:
        """
        模拟 webpack_require / n() 函数
        加载模块
        """
        if module_id in self.cache:
            return self.cache[module_id]

        if module_id not in self.modules:
            raise ModuleNotFoundError(f"Module {module_id} not found")

        module = self.modules[module_id]
        self.cache[module_id] = module
        return module

    def n(self, module: Module) -> Callable:
        """
        模拟 webpack n() 函数
        获取模块的默认导出
        
        JavaScript 等价代码:
        u.n = function(e) {
            var t = e && e.__esModule ? function() {
                return e["default"]
            } : function() {
                return e
            };
            return u.d(t, "a", t), t
        }
        """

        def getter():
            if hasattr(module, '_Module__esModule') and module._Module__esModule:
                return module.default
            return module

        return getter


# 全局模块系统实例
webpack = WebpackModuleSystem()


def simulate_javascript_code():
    """
    模拟原始 JavaScript 代码:
    
    p = n("72fe")
    b = n.n(p)
    h = function(e) {
        return b()(e).toString()
    }
    """
    print("=" * 60)
    print("模拟 JavaScript webpack 代码")
    print("=" * 60)

    # 1. p = n("72fe") - 加载模块 "72fe"
    p = webpack.require("72fe")
    print(f"\n[Step 1] p = n(\"72fe\")")
    print(f"  p = {p}")
    print(f"  p.default = {p.default}")

    # 2. b = n.n(p) - 获取模块的默认导出函数
    b = webpack.n(p)
    print(f"\n[Step 2] b = n.n(p)")
    print(f"  b = {b}")
    print(f"  b() = {b()}")

    # 3. h = function(e) { return b()(e).toString() }
    def h(e):
        """
        等价于 JavaScript:
        h = function(e) {
            return b()(e).toString()
        }
        """
        # b() 获取模块默认导出 (CryptoJS)
        module_default = b()

        # 根据上下文，这里的 b()(e) 可能是:
        # - module_default.enc.Base64.stringify(e)
        # - module_default.enc.Hex.stringify(e)
        # - 或其他编码转换

        # 假设是 Base64 编码:
        if hasattr(module_default, 'enc'):
            result = module_default.enc.Base64.stringify(e)
        else:
            result = str(module_default(e)) if callable(module_default) else str(module_default)

        return result

    print(f"\n[Step 3] h = function(e) {{ return b()(e).toString() }}")
    print(f"  h 函数已创建")

    return h, b


def test_cases(test_data):
    """测试用例"""
    # 模拟代码
    h, b = simulate_javascript_code()
    result = h(test_data)
    print(f"  输入: {test_data}")
    print(f"  输出 (Base64): {result}")

    # 测试 2: 模拟 CryptoJS 加密流程
    print("\n[测试 2] 模拟 CryptoJS 加密流程")

    # Python 等价实现
    def encrypt_and_stringify(data, key):
        """
        等价于 JavaScript 的 m 函数
        return b()(e).toString() 其中 b()(e) 是 CryptoJS.enc.Base64.stringify(e)
        """
        crypto = b()

        # 模拟解析
        parsed_data = crypto.enc.Hex.parse(data) if isinstance(data, str) else data
        parsed_key = crypto.enc.Hex.parse(key) if isinstance(key, str) else key

        # 模拟加密
        encrypted = crypto.AES.encrypt(parsed_data, parsed_key)

        # 转为字符串 (这就是 return b()(e).toString() 做的事情)
        result = crypto.enc.Base64.stringify(encrypted['ciphertext'])

        return result

    key = "6162636465666768"  # "abcdefgh" in hex
    encrypted_result = encrypt_and_stringify(test_data,
    key)

    print(f"  输入 data: {test_data}")
    print(f"  输入 key: {key}")
    print(f"  加密结果 (Base64): {encrypted_result}")

    print("\n" + "=" * 60)
    print("测试完成")
    print("=" * 60)


if __name__ == "__main__":
    test_cases('1234')
