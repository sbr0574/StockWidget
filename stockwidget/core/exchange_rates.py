"""内置新浪即期汇率品种。代码方向为一单位左侧货币可兑换的右侧货币数。"""

from stockwidget.core.prices import currency_for_market, effective_quote_prices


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


def instrument_currency(entry):
    return currency_for_market(entry.get("market"), entry.get("type"), entry.get("code"), entry.get("currency"))


def rate_key(currency):
    return "fx" + currency.lower() + "cny"


def rate_instruments(holdings):
    """仅订阅实际持仓所需的人民币直兑汇率，相同币种只请求一次。"""
    return {key: FX_CODES[key] for entry in holdings.values()
            if (key := rate_key(instrument_currency(entry))) in FX_CODES}


def cny_rate(currency, quotes):
    if currency == "CNY":
        return 1.0
    rate, _ = effective_quote_prices(quotes.get(rate_key(currency)), allow_previous=False)
    return rate
