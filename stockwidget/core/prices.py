"""报价取值规则。原始字段保持不变，盘前展示与历史成交分别处理。"""

from math import isfinite


def _positive(value):
    try:
        number = float(value)
        return number if isfinite(number) and number > 0 else None
    except (TypeError, ValueError, OverflowError):
        return None


def effective_quote_prices(quote, *, allow_previous=True):
    """集合竞价优先取相等的买卖一价。盘前可显示昨收，历史合并不得据此生成成交。"""
    if not quote or quote.get("stale"):
        return None, None
    previous = _positive(quote.get("prev_close"))
    current = _positive(quote.get("current_price"))
    bid, ask = quote.get("purchaser_price"), quote.get("seller_price")
    if isinstance(bid, (list, tuple)) and bid and isinstance(ask, (list, tuple)) and ask:
        value = _positive(bid[0])
        if value and value == _positive(ask[0]):
            current = value
    return current or (previous if allow_previous else None), previous


def _shanghai_b(market, code):
    code = str(code)
    return market == "sh" and len(code) == 6 and code.isdigit() and code.startswith("900")


def currency_for_market(market, kind="", code="", currency=None):
    """优先使用明确的交易币种，兼容没有币种字段的旧版证券代码表。"""
    if currency:
        return str(currency).strip().upper()
    market = str(market or "").strip().lower()
    if market == "us" or _shanghai_b(market, code):
        return "USD"
    if market == "hk":
        number = int(code) if str(code).isdigit() and len(str(code)) <= 5 else 0
        if 80000 <= number <= 89999:
            return "CNY"
        if 9000 <= number <= 9599 or 9700 <= number <= 9849 or 41500 <= number <= 41599:
            return "USD"
        return "HKD"
    if market == "sz" and len(str(code)) == 6 and str(code).startswith("200") and str(code).isdigit():
        return "HKD"
    if market in {"sh", "sz", "bj"} or kind == "期":
        return "CNY"
    return "OTHER"


def price_precision(security_type, market="", code=""):
    """同一证券在浮窗、盘口、持仓和图表中使用同一精度。"""
    if market == "fx":
        return 6
    return 3 if security_type == "基" or market == "us" or _shanghai_b(market, code) else 2
