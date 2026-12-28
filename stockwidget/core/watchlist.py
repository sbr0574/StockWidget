"""证券元数据、自选校验与搜索索引；界面和代码缓存共用这些纯规则。"""

from dataclasses import dataclass
from math import isfinite
import re
import unicodedata

from stockwidget.diagnostics import log_error


_DIRECT_REGIONS = frozenset(("sh", "sz", "bj", "hk", "us"))
_SPECIAL_CATEGORIES = {
    "基": "fund",
    "指": "index",
    "期": "futures",
}
_WHITESPACE_RE = re.compile(r"\s+")


def _normalize_text(value) -> str:
    """统一全半角、大小写和首尾空白，供搜索字段比较。"""
    return unicodedata.normalize("NFKC", str(value or "")).strip().casefold()


def _compact_text(value) -> str:
    """返回移除全部空白的搜索文本，兼容代码表名称中的排版空格。"""
    return _WHITESPACE_RE.sub("", _normalize_text(value))


def normalize_stock_entry(item: dict) -> dict:
    """把代码列表中的原始条目规范化为统一的搜索字段 dict。"""
    market = _normalize_text(item.get("market", ""))
    code = unicodedata.normalize("NFKC", str(item.get("code", "") or "")).strip()
    if market in {"sh", "sz", "bj"} and code.isdigit():
        code = code.zfill(6)
    if market == "hk" and code.isdigit():
        code = code.zfill(5)
    key = _normalize_text(item.get("key", ""))
    if not key and market and code:
        key = f"{market}{code}"
    name_en = _normalize_text(item.get("name_en", "") or item.get("engname", ""))
    return {
        "key": key,
        "market": market,
        "code": code,
        "name": str(item.get("name", "") or "").strip(),
        "type": str(item.get("type", "") or "").strip(),
        "py": _normalize_text(item.get("py", "")),
        "abbr": _normalize_text(item.get("abbr", "")),
        "name_en": name_en,
    }


def _entry_category(type_: str) -> str:
    """将现有 type 标签归入四个互斥类别。"""
    return _SPECIAL_CATEGORIES.get(str(type_ or "").strip(), "stock")


def _entry_region(market: str) -> str:
    """将市场标识归入添加面板的六个地区。"""
    value = _normalize_text(market)
    return value if value in _DIRECT_REGIONS else "other"


@dataclass(frozen=True, slots=True)
class SearchRecord:
    """一条预规范化的搜索记录，避免每次按键重复整理代码表。"""

    entry: dict
    category: str
    region: str
    # key, code, name, compact name, pinyin, abbreviation,
    # English name, compact English name
    fields: tuple[str, str, str, str, str, str, str, str]


def build_search_index(codes: dict) -> tuple[SearchRecord, ...]:
    """将代码表预处理成可重复查询的只读搜索索引。"""
    if not isinstance(codes, dict):
        return ()

    records = []
    for raw_key, raw_info in codes.items():
        raw_entry = raw_info if isinstance(raw_info, dict) else {}
        info = normalize_stock_entry({"key": raw_key, **raw_entry})
        name = _normalize_text(info["name"])
        name_en = _normalize_text(info["name_en"])
        records.append(SearchRecord(
            entry=info,
            category=_entry_category(info["type"]),
            region=_entry_region(info["market"]),
            fields=(
                _normalize_text(info["key"]),
                _normalize_text(info["code"]),
                name,
                _WHITESPACE_RE.sub("", name),
                _normalize_text(info["py"]),
                _normalize_text(info["abbr"]),
                name_en,
                _WHITESPACE_RE.sub("", name_en),
            ),
        ))
    return tuple(records)


@dataclass(frozen=True, slots=True)
class SearchPage:
    """添加面板的一页搜索结果。"""

    items: tuple[dict, ...]
    total: int
    page: int
    page_size: int
    page_count: int


def _query_variants(text: str) -> tuple[str, ...]:
    """把一个关键词扩展成候选查询（包括数字代码补零）。"""
    query = _compact_text(text)
    variants = [query]
    if query.isdigit():
        if len(query) <= 5:
            variants.append(query.zfill(5))
        if len(query) <= 6:
            variants.append(query.zfill(6))
    return tuple(dict.fromkeys(variant for variant in variants if variant))


def _query_tokens(text: str) -> tuple[tuple[str, ...], ...]:
    normalized = _normalize_text(text)
    if not normalized:
        return ()
    return tuple(_query_variants(token) for token in _WHITESPACE_RE.split(normalized))


def _match_score(fields: tuple[str, ...], query: str) -> int:
    """计算单个关键词对一条记录的最佳相关度。"""
    key, code, name, compact_name, py, abbr, name_en, compact_name_en = fields
    if query in (key, code, name, compact_name, py, abbr, name_en, compact_name_en):
        return 120
    if key.startswith(query):
        return 110
    if code.startswith(query):
        return 105
    if query in key or query in code:
        return 95
    if (name.startswith(query) or compact_name.startswith(query)
            or name_en.startswith(query) or compact_name_en.startswith(query)):
        return 90
    if (query in name or query in compact_name
            or query in name_en or query in compact_name_en):
        return 80
    if abbr.startswith(query):
        return 75
    if query in abbr:
        return 65
    if py.startswith(query):
        return 60
    if query in py:
        return 50
    return 0


def _record_score(record: SearchRecord, tokens) -> int | None:
    total = 0
    for variants in tokens:
        token_score = 0
        for query in variants:
            token_score = max(token_score, _match_score(record.fields, query))
        if not token_score:
            return None
        total += token_score
    return total


def query_search_index(index, text: str = "", *, categories=None, regions=None,
                       page: int = 1, page_size: int = 10) -> SearchPage:
    """按类别和地区查询索引，允许空关键词并返回分页信息。

    ``None`` 表示不过滤该维度，空集合表示没有结果。同一维度内取并集，
    类别与地区之间取交集。
    """
    try:
        requested_page = max(1, int(page))
    except (TypeError, ValueError):
        requested_page = 1
    try:
        normalized_page_size = max(1, int(page_size))
    except (TypeError, ValueError):
        normalized_page_size = 10

    category_filter = None if categories is None else frozenset(categories)
    region_filter = None if regions is None else frozenset(regions)
    tokens = _query_tokens(text)
    matched = []

    for position, record in enumerate(index or ()):
        if category_filter is not None and record.category not in category_filter:
            continue
        if region_filter is not None and record.region not in region_filter:
            continue
        score = _record_score(record, tokens) if tokens else 0
        if score is not None:
            matched.append((score, position, record.entry))

    if tokens:
        matched.sort(key=lambda item: (-item[0], item[2]["code"], item[2]["key"]))
    # 空查询保留代码表顺序，跨页稳定且无需额外排序。

    total = len(matched)
    page_count = (total + normalized_page_size - 1) // normalized_page_size
    current_page = min(requested_page, page_count) if page_count else 0
    start = (current_page - 1) * normalized_page_size if current_page else 0
    items = tuple(item[2] for item in matched[start:start + normalized_page_size])
    return SearchPage(
        items=items,
        total=total,
        page=current_page,
        page_size=normalized_page_size,
        page_count=page_count,
    )


def search_suggestions(index, text: str, limit: int = 20) -> list[dict]:
    """在预构建索引中搜索；多个关键词全部命中才返回结果。"""
    tokens = _query_tokens(text)
    if not tokens or limit <= 0:
        return []

    result = query_search_index(
        index,
        text,
        page=1,
        page_size=limit,
    )
    return list(result.items)


def parse_positive_cost(value) -> float | None:
    """成本只接受有限正数，供配置读取与界面编辑共用。"""
    try:
        cost = float(value)
    except (TypeError, ValueError):
        return None
    return cost if isfinite(cost) and cost > 0 else None


def parse_holding_shares(value) -> float | None:
    """持仓数量接受有限非负小数；空白、0 或非法值统一视为无持仓（None）。"""
    if isinstance(value, str):
        value = value.strip().replace(",", "")
        if not value:
            return None
    try:
        shares = float(value)
    except (TypeError, ValueError):
        return None
    return shares if isfinite(shares) and shares > 0 else None


CURRENCY_ORDER = ("CNY", "HKD", "USD", "OTHER")
CURRENCY_LABELS = {
    "CNY": "人民币",
    "HKD": "港币",
    "USD": "美元",
    "OTHER": "其他",
}


def currency_for_market(market: str, kind: str = "") -> str:
    """按市场标识归类持仓币种；沪深北及国内期货归人民币。"""
    normalized = _normalize_text(market)
    if normalized == "hk":
        return "HKD"
    if normalized == "us":
        return "USD"
    if normalized in {"sh", "sz", "bj", ""} or str(kind or "").strip() == "期":
        return "CNY"
    return "OTHER"


def effective_quote_prices(quote: dict | None) -> tuple[float | None, float | None]:
    """返回行情快照的有效现价与昨收，与主行情表集合竞价和盘前补全口径一致。"""
    if not isinstance(quote, dict):
        return None, None
    try:
        current = float(quote.get("current_price") or 0)
    except (TypeError, ValueError):
        log_error("现价格式异常")
        current = 0.0
    try:
        prev_close = float(quote.get("prev_close") or 0)
    except (TypeError, ValueError):
        log_error("昨收价格式异常")
        prev_close = 0.0
    purchaser = quote.get("purchaser_price") or ()
    seller = quote.get("seller_price") or ()
    if purchaser and seller:
        try:
            pur_1, sell_1 = float(purchaser[0] or 0), float(seller[0] or 0)
            if isfinite(pur_1) and isfinite(sell_1) and pur_1 == sell_1 > 0:
                current = sell_1
        except (TypeError, ValueError):
            log_error("买卖价格式异常")
    if (not isfinite(current) or current <= 0) and isfinite(prev_close) and prev_close > 0:
        current = prev_close
    eff_current = current if isfinite(current) and current > 0 else None
    eff_prev = prev_close if isfinite(prev_close) and prev_close > 0 else None
    return eff_current, eff_prev


def format_shares(value: float | None, *, editable: bool = False) -> str:
    """格式化持仓数量：编辑态无千分位，展示态带千分位且保留有效小数。"""
    parsed = parse_holding_shares(value)
    if parsed is None:
        return "" if editable else "—"
    if parsed.is_integer():
        return str(int(parsed)) if editable else f"{int(parsed):,}"
    if editable:
        return str(parsed)
    text = f"{parsed:.4f}".rstrip("0").rstrip(".")
    whole, _, frac = text.partition(".")
    formatted_whole = f"{int(whole):,}"
    return f"{formatted_whole}.{frac}" if frac else formatted_whole


def format_money(value: float | None, *, signed: bool = False) -> str:
    """格式化持仓市值与盈亏金额。"""
    if value is None or not isfinite(value):
        return "—"
    if abs(value) < 0.005:
        value = 0.0
    sign = "+" if signed and value > 0 else ""
    if abs(value) >= 1e8:
        return f"{sign}{value / 1e8:.2f}亿"
    if abs(value) >= 1e6:
        return f"{sign}{value / 1e4:.2f}万"
    return f"{sign}{value:,.2f}"


def format_pnl_percent(value: float | None) -> str:
    if value is None or not isfinite(value):
        return "—"
    if abs(value) < 0.005:
        value = 0.0
    return f"{value:+.2f}%" if value > 0 else f"{value:.2f}%"


def _pnl_role(value: float | None) -> str:
    if value is None or not isfinite(value):
        return ""
    if abs(value) < 0.005:
        return "neutral"
    return "up" if value > 0 else "down"


@dataclass(frozen=True, slots=True)
class WatchlistRowHolding:
    key: str
    currency: str
    shares: float | None
    cost: float | None
    current_price: float | None
    market_value: float | None
    total_pnl: float | None
    total_pnl_pct: float | None
    daily_pnl: float | None
    daily_pnl_pct: float | None
    weight_pct: float | None
    precision: int

    @property
    def has_holding(self) -> bool:
        return self.shares is not None and self.shares > 0

    @property
    def has_position_info(self) -> bool:
        return self.has_holding or self.cost is not None

    @property
    def total_pnl_role(self) -> str:
        return _pnl_role(self.total_pnl if self.total_pnl is not None else self.total_pnl_pct)

    @property
    def daily_pnl_role(self) -> str:
        return _pnl_role(self.daily_pnl if self.daily_pnl is not None else self.daily_pnl_pct)


@dataclass(frozen=True, slots=True)
class CurrencyHoldingSummary:
    currency: str
    label: str
    holding_count: int
    market_value: float | None
    total_pnl: float | None
    total_pnl_pct: float | None
    daily_pnl: float | None
    daily_pnl_pct: float | None

    @property
    def total_pnl_role(self) -> str:
        return _pnl_role(self.total_pnl)

    @property
    def daily_pnl_role(self) -> str:
        return _pnl_role(self.daily_pnl)


def compute_watchlist_holdings(
    watchlist: dict,
    quotes: dict | None = None,
) -> tuple[dict[str, WatchlistRowHolding], tuple[CurrencyHoldingSummary, ...]]:
    """计算自选列表逐行持仓/市值/盈亏/人民币占比以及按币种分组的底部汇总。"""
    quotes = quotes or {}
    preliminary = []
    cny_total_mv = 0.0
    groups: dict[str, dict] = {}

    for key, entry in (watchlist or {}).items():
        info = entry if isinstance(entry, dict) else {}
        market = _normalize_text(info.get("market", ""))
        kind = str(info.get("type", "") or "").strip()
        currency = currency_for_market(market, kind)
        precision = 3 if kind == "基" or market == "us" else 2
        shares = None if kind == "指" else parse_holding_shares(info.get("shares"))
        cost = None if kind == "指" else parse_positive_cost(info.get("cost"))
        current_price, prev_close = effective_quote_prices(quotes.get(key))

        market_value = None
        total_pnl = None
        total_pnl_pct = None
        daily_pnl = None
        daily_pnl_pct = None

        if shares is not None and shares > 0:
            bucket = groups.setdefault(currency, {
                "count": 0,
                "mv": 0.0,
                "has_mv": False,
                "total_pnl": 0.0,
                "cost_basis": 0.0,
                "has_total_pnl": False,
                "daily_pnl": 0.0,
                "prev_basis": 0.0,
                "has_daily_pnl": False,
            })
            bucket["count"] += 1
            if current_price is not None:
                market_value = shares * current_price
                bucket["mv"] += market_value
                bucket["has_mv"] = True
                if currency == "CNY":
                    cny_total_mv += market_value
                if cost is not None:
                    cost_basis = shares * cost
                    total_pnl = (current_price - cost) * shares
                    total_pnl_pct = (current_price / cost - 1.0) * 100.0
                    bucket["total_pnl"] += total_pnl
                    bucket["cost_basis"] += cost_basis
                    bucket["has_total_pnl"] = True
                if prev_close is not None:
                    prev_basis = shares * prev_close
                    daily_pnl = (current_price - prev_close) * shares
                    daily_pnl_pct = (current_price / prev_close - 1.0) * 100.0
                    bucket["daily_pnl"] += daily_pnl
                    bucket["prev_basis"] += prev_basis
                    bucket["has_daily_pnl"] = True
        elif cost is not None and current_price is not None:
            total_pnl_pct = (current_price / cost - 1.0) * 100.0
            if prev_close is not None:
                daily_pnl_pct = (current_price / prev_close - 1.0) * 100.0

        preliminary.append((
            key, currency, shares, cost, current_price, market_value,
            total_pnl, total_pnl_pct, daily_pnl, daily_pnl_pct, precision,
        ))

    rows: dict[str, WatchlistRowHolding] = {}
    for (
        key, currency, shares, cost, current_price, market_value,
        total_pnl, total_pnl_pct, daily_pnl, daily_pnl_pct, precision,
    ) in preliminary:
        weight_pct = (
            (market_value / cny_total_mv) * 100.0
            if currency == "CNY" and market_value is not None and cny_total_mv > 0
            else None
        )
        rows[key] = WatchlistRowHolding(
            key=key,
            currency=currency,
            shares=shares,
            cost=cost,
            current_price=current_price,
            market_value=market_value,
            total_pnl=total_pnl,
            total_pnl_pct=total_pnl_pct,
            daily_pnl=daily_pnl,
            daily_pnl_pct=daily_pnl_pct,
            weight_pct=weight_pct,
            precision=precision,
        )

    summaries: list[CurrencyHoldingSummary] = []
    for currency in CURRENCY_ORDER:
        bucket = groups.get(currency)
        if not bucket:
            continue
        total_pnl = bucket["total_pnl"] if bucket["has_total_pnl"] else None
        total_pnl_pct = (
            (bucket["total_pnl"] / bucket["cost_basis"]) * 100.0
            if bucket["has_total_pnl"] and bucket["cost_basis"] > 0
            else None
        )
        daily_pnl = bucket["daily_pnl"] if bucket["has_daily_pnl"] else None
        daily_pnl_pct = (
            (bucket["daily_pnl"] / bucket["prev_basis"]) * 100.0
            if bucket["has_daily_pnl"] and bucket["prev_basis"] > 0
            else None
        )
        summaries.append(CurrencyHoldingSummary(
            currency=currency,
            label=CURRENCY_LABELS.get(currency, currency),
            holding_count=bucket["count"],
            market_value=bucket["mv"] if bucket["has_mv"] else None,
            total_pnl=total_pnl,
            total_pnl_pct=total_pnl_pct,
            daily_pnl=daily_pnl,
            daily_pnl_pct=daily_pnl_pct,
        ))
    return rows, tuple(summaries)


def normalize_watchlist(watchlist: dict, codes: dict | None = None) -> dict:
    """规范化自选列表，并从代码表补齐旧配置缺少的证券元数据。"""
    result = {}
    if not isinstance(watchlist, dict):
        return result
    for key, info in watchlist.items():
        if not isinstance(info, dict):
            continue
        key = str(key).strip().lower()
        if not key:
            continue
        metadata = (codes or {}).get(key) or {}
        entry = {**metadata, **info}
        for field in ("name", "code", "type", "market", "timezone"):
            if not entry.get(field) and metadata.get(field):
                entry[field] = metadata[field]
        entry["checked"] = bool(entry.get("checked", True))
        entry["type"] = str(entry.get("type", "") or "").strip()
        is_index = entry["type"] == "指"
        val = None if is_index else parse_positive_cost(entry.get("cost"))
        if val is not None and val.is_integer():
            val = int(val)
        entry["cost"] = val
        shares = None if is_index else parse_holding_shares(entry.get("shares"))
        if shares is not None and shares.is_integer():
            shares = int(shares)
        entry["shares"] = shares
        entry["name"] = str(entry.get("name", "") or "").strip()
        entry["market"] = str(entry.get("market", "") or "").strip().lower()
        entry["code"] = str(entry.get("code", "") or "").strip().lower()
        result[key] = entry
    return result
