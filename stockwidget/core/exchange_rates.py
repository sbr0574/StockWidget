"""内置新浪即期汇率品种。代码方向为一单位左侧货币可兑换的右侧货币数。"""

CURRENCY_NAMES = {
    "CNY": "人民币", "USD": "美元", "HKD": "港元", "EUR": "欧元", "GBP": "英镑",
    "JPY": "日元", "AUD": "澳元", "CAD": "加元", "CHF": "瑞士法郎", "NZD": "新西兰元",
    "SGD": "新加坡元", "KRW": "韩元", "RUB": "卢布", "THB": "泰铢", "MYR": "林吉特",
    "MOP": "澳门元", "TWD": "新台币", "CNH": "离岸人民币",
}
_PAIRS = (
    *(currency + "CNY" for currency in CURRENCY_NAMES if currency not in {"CNY", "CNH"}),
    "CNYHKD", "USDHKD", "USDCNH", "EURUSD", "GBPUSD", "USDJPY", "AUDUSD", "USDCAD", "USDCHF", "NZDUSD",
)


def _instrument(pair):
    left, right = pair[:3], pair[3:]
    name = CURRENCY_NAMES[left] + "兑" + CURRENCY_NAMES[right]
    return {
        "market": "fx", "code": pair, "type": "汇", "name": name,
        "name_en": f"{left}/{right} {left}-{right} 汇率 外汇 {name.replace('兑', '')} {name.replace('港元', '港币')}",
    }


FX_CODES = {"fx" + pair.lower(): _instrument(pair) for pair in _PAIRS}
