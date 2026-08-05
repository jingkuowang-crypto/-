import hashlib


def h_md5(e):
    """
    实现 JS 中的 h(e) 功能 - MD5 版本
    :param e: 输入字符串或字节
    :return: MD5 哈希值的十六进制字符串
    """
    if isinstance(e, str):
        e = e.encode('utf-8')
    return hashlib.md5(e).hexdigest()


def h_sha1(e):
    """
    实现 JS 中的 h(e) 功能 - SHA1 版本
    :param e: 输入字符串或字节
    :return: SHA1 哈希值的十六进制字符串
    """
    if isinstance(e, str):
        e = e.encode('utf-8')
    return hashlib.sha1(e).hexdigest()


def h_sha256(e):
    """
    实现 JS 中的 h(e) 功能 - SHA256 版本
    :param e: 输入字符串或字节
    :return: SHA256 哈希值的十六进制字符串
    """
    if isinstance(e, str):
        e = e.encode('utf-8')
    return hashlib.sha256(e).hexdigest()


def h_sha512(e):
    """
    实现 JS 中的 h(e) 功能 - SHA512 版本
    :param e: 输入字符串或字节
    :return: SHA512 哈希值的十六进制字符串
    """
    if isinstance(e, str):
        e = e.encode('utf-8')
    return hashlib.sha512(e).hexdigest()


# 根据 JS 代码分析，b 可能是 crypto-js 的哈希函数
# 这里假设 b 是 MD5（最常见的情况）
# 如果你的 JS 代码中 b 是其他哈希函数，请使用对应的函数

# 默认使用 MD5（根据常见使用情况）
h = h_md5


def crypto_js_style(data, hash_func='md5'):
    """
    模拟 crypto-js 的调用风格
    :param data: 输入数据
    :param hash_func: 哈希函数类型 ('md5', 'sha1', 'sha256', 'sha512')
    :return: 哈希对象，支持 toString() 返回十六进制
    """
    if isinstance(data, str):
        data = data.encode('utf-8')

    hash_functions = {
        'md5': hashlib.md5,
        'sha1': hashlib.sha1,
        'sha256': hashlib.sha256,
        'sha512': hashlib.sha512,
    }

    if hash_func not in hash_functions:
        raise ValueError(f"不支持的哈希函数: {hash_func}")

    hash_obj = hash_functions[hash_func](data)

    class CryptoJS_Hash:
        def __init__(self, hash_bytes):
            self._bytes = hash_bytes

        def toString(self, encoder='hex'):
            if encoder == 'hex':
                return self._bytes.hex()
            else:
                raise ValueError(f"不支持的编码器: {encoder}")

        def __str__(self):
            return self.toString()

    return CryptoJS_Hash(hash_obj.digest())


# 模拟 JS 中的 b() 函数
def b(hash_func='md5'):
    """
    模拟 JS 中的 b() 函数，返回一个哈希函数
    :param hash_func: 哈希函数类型
    :return: 哈希计算函数
    """

    def hash_function(e):
        if isinstance(e, str):
            e = e.encode('utf-8')

        hash_functions = {
            'md5': hashlib.md5,
            'sha1': hashlib.sha1,
            'sha256': hashlib.sha256,
            'sha512': hashlib.sha512,
        }

        if hash_func not in hash_functions:
            raise ValueError(f"不支持的哈希函数: {hash_func}")

        return hash_functions[hash_func](e).hexdigest()

    return hash_function


# 完整的 JS 等价实现
def h_js_style(e):
    """
    完全模拟 JS 代码: h = function(e) { return b()(e).toString() }
    """
    hash_func = b('md5')  # 假设 b 是 MD5
    result = hash_func(e)
    return result


if __name__ == "__main__":
    test_data = '{"accurateQuery":false,"beginDate":"2026-05-20","current":1,"endDate":"2026-05-26","includeChildAsin":false,"isDefaultPage":false,"openMoM":false,"profileId":"710745319139418","profileIds":["710745319139418"],"queryPgFlag":false,"site":"US","siteStores":[{"accountType":"seller","profileId":"710745319139418","site":"US","storeId":"A2BOC2LPMOB5VZ"}],"sites":["US"],"size":50,"sortField":"salesdesc","sortFieldCode":"PRODUCT_LIST_ASIN","storeId":"A2BOC2LPMOB5VZ","storeIds":["A2BOC2LPMOB5VZ"],"viewType":"2"}&2059466295244423169'
    test_data = '{"accurateQuery":false,"beginDate":"2026-05-20","current":1,"endDate":"2026-05-26","includeChildAsin":false,"isDefaultPage":false,"openMoM":false,"profileId":"710745319139418","profileIds":["710745319139418"],"queryPgFlag":false,"site":"US","siteStores":[{"accountType":"seller","profileId":"710745319139418","site":"US","storeId":"A2BOC2LPMOB5VZ"}],"sites":["US"],"size":50,"sortField":"sales desc","sortFieldCode":"PRODUCT_LIST_ASIN","storeId":"A2BOC2LPMOB5VZ","storeIds":["A2BOC2LPMOB5VZ"],"viewType":"2"}&2059466295244423169'
    sign = h_js_style(test_data)
    print(sign)
