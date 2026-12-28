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
