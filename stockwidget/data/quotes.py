from dataclasses import dataclass, field
import math
import re

import requests

from stockwidget.core.window_rules import quote_timestamp
from stockwidget.data.network_errors import RequestBackoff, permanent_failure, report_request_error, retry_after_seconds
from stockwidget.diagnostics import log_error


# 新浪行情统一为价格、成交量额、买卖盘和北京时间字段。
_SINA_HEADERS = {"Referer": "https://finance.sina.com.cn", "User-Agent": "Mozilla/5.0"}
_Z5 = (0, 0, 0, 0, 0)   # 空五档（港美股/期货只有一档或无盘口）
MARKET_BREADTH_SYMBOL = "zdp_updown"
MARKET_BREADTH_KEY = "_market_breadth"


@dataclass
class QuoteRetries:
    snapshots: RequestBackoff = field(default_factory=RequestBackoff)
    fundamentals: RequestBackoff = field(default_factory=RequestBackoff)
    activity: RequestBackoff = field(default_factory=RequestBackoff)

    @property
    def can_retry(self):
        return any(service.can_retry for service in (self.snapshots, self.fundamentals, self.activity))

    def reset(self):
        for service in (self.snapshots, self.fundamentals, self.activity):
            service.reset()


def _optional_number(value):
    if value in (None, "", "-", "--"):
        return None
    try:
        result = float(value)
        return result if math.isfinite(result) else None
    except (TypeError, ValueError):
        log_error("行情详情数值格式异常")
        return None


def _quote_text(url, *, params=None, headers=_SINA_HEADERS):
    response = requests.get(url, params=params, headers=headers, timeout=3)
    try:
        response.raise_for_status()
        response.encoding = "gb18030"
        return response.text
    finally:
        response.close()


def parse_sina_fundamentals(text, instrument):
    """Optional values retain missingness; share counts are normalized to shares.

    Domestic profit fields are CNY 100-million units; report aggregates use
    CNY. EPS isn't used as a denominator: its weighted share basis can differ
    from today's capital. HK listed shares are not treated as free float.
    """
    if instrument.get("type") in {"指", "基", "期"}:
        return {}
    label = _sina_code(instrument).removeprefix("rt_") + "_i"
    match = re.search(r'hq_str_' + re.escape(label) + r'="([^"]*)"', text, re.I)
    if not match or not match[1]:
        return {}
    parts = match[1].split(",")
    market = instrument.get("market")
    if market in {"sh", "sz", "bj"}:
        fields = {"annual_profit": 12, "ttm_profit": 13,
                  "book_value_per_share": 5, "total_shares": 7, "float_shares": 9}
        # B shares need FX conversion before using company earnings/equity.
        if len(parts) < 16 or parts[0] != "A":
            return {}
        result = {key: _optional_number(parts[index]) for key, index in fields.items()}
        for key in ("total_shares", "float_shares"):
            result[key] = result[key] * 10000 if result[key] is not None and result[key] > 0 else None
        for key in ("annual_profit", "ttm_profit"):
            result[key] = result[key] * 100000000 if result[key] is not None else None
        result["annualized_profit"] = None
        report = parts[39].split("|") if len(parts) > 39 else []
        if len(report) > 1 and re.fullmatch(r"\d{4}(?:03|06|09|12)\d{2}", report[0]):
            profit = _optional_number(report[1])
            result["report_date"] = report[0]
            if profit is not None:
                result["annualized_profit"] = profit * 12 / int(report[0][4:6])
        if result["annualized_profit"] is None and len(parts) > 25:
            quarter = parts[25].split("|")
            if len(quarter) == 2 and re.fullmatch(r"\d{4}(?:03|06|09|12)\d{2}", quarter[0]):
                profit = _optional_number(quarter[1])  # Average of disclosed YTD quarters.
                result["report_date"] = quarter[0]
                result["annualized_profit"] = profit * 4 if profit is not None else None
        if len(parts) > 29:
            ratio = parts[29].split("/")
            if len(ratio) == 2:
                numerator, denominator = map(_optional_number, ratio)
                if numerator and denominator and result["book_value_per_share"] is not None:
                    result["book_value_per_share"] *= numerator / denominator
        return result
    if market == "hk" and len(parts) > 13:
        return {"total_shares": _optional_number(parts[7])}
    return {}


def parse_tencent_trade_volumes(text, instrument):
    """Domestic trade classifications, in shares, with their own snapshot clock.

    Unclassified trades and rounding can leave a remainder; do not allocate it.
    """
    market, code = instrument.get("market"), str(instrument.get("code", ""))
    if market not in {"sh", "sz", "bj"} or instrument.get("type") in {"指", "基", "期"}:
        return {}
    match = re.search(r'\bv_' + re.escape(market + code) + r'="([^"]*)"', text)
    if not match:
        return {}
    fields = match[1].split("~")
    if len(fields) <= 30 or fields[2] != code or not re.fullmatch(r"\d{14}", fields[30]):
        return {}
    total, outside, inside = (_optional_number(fields[index]) for index in (6, 7, 8))
    if any(value is None or value < 0 for value in (total, outside, inside)) or outside + inside > total + 2:
        return {}
    clock = fields[30]
    date, time = f"{clock[:4]}-{clock[4:6]}-{clock[6:8]}", f"{clock[8:10]}:{clock[10:12]}:{clock[12:14]}"
    stamp = quote_timestamp({"date": date, "time": time})
    if stamp is None:
        return {}
    return {"outside_volume": outside * 100, "inside_volume": inside * 100,
            "activity_volume": total * 100, "activity_timestamp": stamp,
            "activity_date": date, "activity_source": "tencent"}


def request_quote_details(instrument, fundamentals=None, *, retries=None):
    """Sina fundamentals and Tencent activity for the selected chart.

    Reuse a recently fetched fundamentals dict; activity is a fresh cumulative
    snapshot. Each optional endpoint fails independently without fake zeros.
    """
    market = instrument.get("market")
    if instrument.get("type") in {"指", "基", "期"} or market not in {"sh", "sz", "bj", "hk", "us"}:
        return {}, {}
    retries = retries or QuoteRetries()
    if fundamentals is None:
        fundamentals = {}
        if market != "us" and retries.fundamentals.ready and retries.snapshots.ready:
            try:
                label = _sina_code(instrument).removeprefix("rt_") + "_i"
                fundamentals = parse_sina_fundamentals(_quote_text("https://hq.sinajs.cn/list=" + label), instrument)
                retries.fundamentals.reset()
            except requests.RequestException as exc:
                retries.fundamentals.failed(exc)
                report_request_error("新浪财务资料", exc)
            except (ValueError, IndexError):
                retries.fundamentals.failed()
                log_error("新浪财务资料解析失败")
    activity = {}
    if market in {"sh", "sz", "bj"} and retries.activity.ready:
        try:
            activity = parse_tencent_trade_volumes(_quote_text(
                "https://qt.gtimg.cn/q=" + _sina_code(instrument),
                headers={"Referer": "https://gu.qq.com", "User-Agent": "Mozilla/5.0"},
            ), instrument)
            retries.activity.reset()
        except requests.RequestException as exc:
            retries.activity.failed(exc)
            report_request_error("腾讯内外盘", exc)
        except ValueError:
            retries.activity.failed()
            log_error("腾讯内外盘解析失败")
    return fundamentals, activity


def _as_float(value) -> float:
    """把行情数字转为 float；盘前的 '-'、空值等占位符按 0 处理。"""
    number = float(value) if value not in (None, "", "-", "--") else 0.0
    if not math.isfinite(number):
        raise ValueError("行情数值不是有限数")
    return number


def _as_int(value) -> int:
    return int(_as_float(value))


def _new_entry(name, opening, prev_close, current, high, low,
               vol, amt, pur_vol, pur_price, sell_vol, sell_price,
               date, time) -> dict:
    """按统一 schema 构造行情条目。"""
    return {
        "name": str(name or ""),
        "opening_price": _as_float(opening),
        "prev_close": _as_float(prev_close),
        "current_price": _as_float(current),
        "high_price": _as_float(high),
        "low_price": _as_float(low),
        "deals_vol": _as_int(vol),
        "deals_amt": _as_float(amt),
        "purchaser_vol": [_as_int(value) for value in pur_vol],
        "purchaser_price": [_as_float(value) for value in pur_price],
        "seller_vol": [_as_int(value) for value in sell_vol],
        "seller_price": [_as_float(value) for value in sell_price],
        "date": str(date or ""),
        "time": str(time or ""),
    }


# ---------------- 统一代码 <-> 数据源代码转换 ----------------
# 统一代码格式：
#   A股    sh600000 / sz000001 / bj920000
#   港股   hk00700
#   美股   usaapl（us + 小写代码）
#   全球指数 gbnky
#   期货   au2512（具体合约）/ au0（主力连续）

def _sina_code(instrument: dict) -> str:
    """根据显式 market/code 元数据生成新浪请求代码。"""
    market = str(instrument.get("market", "") or "").strip().lower()
    code = str(instrument.get("code", "") or "").strip().lower()
    if not code:
        return ""
    if instrument.get("type") == "期":
        return "nf_" + code.upper()
    if market in {"sh", "sz", "bj"}:
        return market + code
    if market == "hk":
        return "rt_hk" + code.upper()
    if market == "us":
        return "gb_" + code
    if market == "fx" and re.fullmatch("[a-z]{6}", code):
        return "fx_s" + code
    if market == "gb":
        return "b_" + code.upper()
    if not market:
        return "nf_" + code.upper()
    return ""


# ---------------- 新浪解析 ----------------

def _parse_sina_a(parts: list, is_index: bool = False, market: str = "") -> dict:
    """A股: 0名称 1今开 2昨收 3最新 4最高 5最低 6买一 7卖一 8量 9额
    10~29 五档(量,价...) 30日期 31时间。指数无五档；上证指数的量为手，
    深证指数的量为股，统一转换为股后写入 schema。"""
    if is_index:
        volume = _as_int(parts[8])
        if market == "sh":
            volume *= 100
        return _new_entry(
            name=parts[0],
            opening=parts[1], prev_close=parts[2], current=parts[3],
            high=parts[4], low=parts[5],
            vol=volume, amt=parts[9],
            pur_vol=_Z5, pur_price=_Z5, sell_vol=_Z5, sell_price=_Z5,
            date=parts[30] if len(parts) > 30 else "",
            time=parts[31] if len(parts) > 31 else "",
        )
    return _new_entry(
        name=parts[0],
        opening=parts[1], prev_close=parts[2], current=parts[3],
        high=parts[4], low=parts[5],
        vol=parts[8], amt=parts[9],
        pur_vol=[int(x or 0) for x in parts[10:20:2]],
        pur_price=[float(x or 0) for x in parts[11:20:2]],
        sell_vol=[int(x or 0) for x in parts[20:30:2]],
        sell_price=[float(x or 0) for x in parts[21:30:2]],
        date=parts[30] if len(parts) > 30 else "",
        time=parts[31] if len(parts) > 31 else "",
    )


def _parse_sina_hk(parts: list, is_index: bool = False) -> dict:
    """港股: 0英文名 1中文名 2今开 3昨收 4最高 5最低 6最新
    7涨跌额 8涨跌幅 9买一价 10卖一价 11成交额 12成交量 ... 17日期 18时间
    港股指数无盘口，成交量已是股，成交额为千元(×1000)。"""
    if is_index:
        return _new_entry(
            name=parts[1],
            opening=parts[2], prev_close=parts[3], current=parts[6],
            high=parts[4], low=parts[5],
            vol=parts[12],
            amt=float(parts[11] or 0) * 1000,
            pur_vol=_Z5, pur_price=_Z5, sell_vol=_Z5, sell_price=_Z5,
            date=parts[17] if len(parts) > 17 else "",
            time=parts[18] if len(parts) > 18 else "",
        )
    return _new_entry(
        name=parts[1],
        opening=parts[2], prev_close=parts[3], current=parts[6],
        high=parts[4], low=parts[5],
        vol=parts[12], amt=parts[11],
        pur_vol=_Z5, pur_price=[float(parts[9] or 0), 0, 0, 0, 0],
        sell_vol=_Z5, sell_price=[float(parts[10] or 0), 0, 0, 0, 0],
        date=parts[17] if len(parts) > 17 else "",
        time=parts[18] if len(parts) > 18 else "",
    )


def _parse_sina_us(parts: list, is_index: bool = False) -> dict:
    """美股: 0名称 1最新 2涨跌幅 3时间 4涨跌额 5今开 6最高 7最低
    10成交量 ... 26昨收 ... 30成交额；成交量已是股，美股指数无成交额。"""
    t = (parts[3].split() + ["", ""])[:2] if len(parts) > 3 else ["", ""]
    if is_index:
        return _new_entry(
            name=parts[0],
            opening=parts[5], prev_close=parts[26] if len(parts) > 26 else 0,
            current=parts[1], high=parts[6], low=parts[7],
            vol=parts[10],
            amt=0,   # 美股指数无成交额
            pur_vol=_Z5, pur_price=_Z5, sell_vol=_Z5, sell_price=_Z5,
            date=t[0], time=t[1],
        )
    entry = _new_entry(
        name=parts[0],
        opening=parts[5], prev_close=parts[26] if len(parts) > 26 else 0,
        current=parts[1], high=parts[6], low=parts[7],
        vol=parts[10] if len(parts) > 10 else 0,
        amt=parts[30] if len(parts) > 30 else 0,
        pur_vol=_Z5, pur_price=_Z5, sell_vol=_Z5, sell_price=_Z5,
        date=t[0], time=t[1],
    )
    entry.update({key: _optional_number(parts[index]) if len(parts) > index else None
                  for key, index in (("market_cap", 12), ("eps_ttm", 13), ("total_shares", 19))})
    return entry


def _parse_sina_futures(parts: list) -> dict:
    """上期所期货: 0名称 1时间(HHMMSS) 2今开 3最高 4最低 5买价 6卖价
    7最新 8结算价 9昨收(主连为0) 10昨结算 11买量 12卖量 13持仓量
    14成交量 15交易所 16品种 17日期 ... 27均价"""
    tt = str(parts[1] or "")
    time_str = f"{tt[0:2]}:{tt[2:4]}:{tt[4:6]}" if len(tt) >= 6 else ""
    return _new_entry(
        name=parts[0],
        opening=parts[2], prev_close=parts[10] if len(parts) > 10 else 0,
        current=parts[7], high=parts[3], low=parts[4],
        vol=parts[14] if len(parts) > 14 else 0,
        amt=0,   # 新浪期货响应不含成交额
        pur_vol=_Z5, pur_price=[float(parts[5] or 0), 0, 0, 0, 0],
        sell_vol=_Z5, sell_price=[float(parts[6] or 0), 0, 0, 0, 0],
        date=parts[17] if len(parts) > 17 else "",
        time=time_str,
    )


def _parse_sina_global(parts: list) -> dict:
    """全球指数 b_；部分市场第5项是旧日期，第7项才是最新北京时间。"""
    clock = parts[5] if len(parts) > 5 else ""
    if len(clock) != 8 or clock[2:3] != ":" or clock[5:6] != ":":
        clock = parts[7] if len(parts) > 7 else ""
    return _new_entry(
        name=parts[0],
        opening=parts[8], prev_close=parts[9], current=parts[1],
        high=parts[10], low=parts[11],
        vol=0, amt=0,
        pur_vol=_Z5, pur_price=_Z5, sell_vol=_Z5, sell_price=_Z5,
        date=parts[6] if len(parts) > 6 else "",
        time=clock,
    )


def parse_sina_market_breadth(parts: list) -> dict | None:
    """解析新浪全市场 11 档涨跌分布（zdp_updown）。

    字段顺序：0序号 1日期 2~6上涨五档(>10%,7~10%,5~7%,2~5%,0~2%)
    7平盘(0%) 8~12下跌五档(0~-2%,-2~-5%,-5~-7%,-7~-10%,<-10%) 13时间。
    """
    if len(parts) < 14:
        return None
    buckets = []
    for raw in parts[2:13]:
        text = str(raw or "").strip()
        if not text.isdigit():
            return None
        buckets.append(int(text))
    seq_text = str(parts[0] or "").strip()
    date = str(parts[1] or "").strip()
    time_text = str(parts[13] or "").strip()
    up = sum(buckets[:5])
    flat = buckets[5]
    down = sum(buckets[6:])
    return {
        "seq": int(seq_text) if seq_text.isdigit() else None,
        "date": date,
        "time": time_text,
        "timestamp": quote_timestamp({"date": date, "time": time_text}),
        "buckets": tuple(buckets),
        "up": up,
        "flat": flat,
        "down": down,
        "total": up + flat + down,
    }


def _parse_sina_fx(parts, instrument):
    """新浪 fx_s 快照中第 8 项为最新价，3 为昨收，5 至 7 为开高低。"""
    return _new_entry(
        name=instrument.get("name") or parts[9], opening=parts[5], prev_close=parts[3], current=parts[8],
        high=parts[6], low=parts[7], vol=0, amt=0,
        pur_vol=_Z5, pur_price=_Z5, sell_vol=_Z5, sell_price=_Z5, date=parts[17], time=parts[0],
    )


def _parse_sina_record(instrument, parts):
    market = str(instrument.get("market") or "").strip().lower()
    is_index = instrument.get("type") == "指"
    if instrument.get("type") == "期" or not market:
        required, parser, args = 18, _parse_sina_futures, ()
    elif market == "fx":
        required, parser, args = 18, _parse_sina_fx, (instrument,)
    elif market == "hk":
        required, parser, args = 19, _parse_sina_hk, (is_index,)
    elif market == "us":
        required, parser, args = 27, _parse_sina_us, (is_index,)
    elif market == "gb":
        required, parser, args = 12, _parse_sina_global, ()
    else:
        required, parser, args = 32, _parse_sina_a, (is_index, market)
    if len(parts) < required:
        raise ValueError("行情字段不完整")
    entry = parser(parts, *args)
    if any(len(entry[field]) != 5 for field in ("purchaser_vol", "purchaser_price", "seller_vol", "seller_price")):
        raise ValueError("行情盘口不完整")
    if entry["date"] not in ("", "0") and quote_timestamp(entry) is None:
        raise ValueError("行情时间无效")
    if max(entry["current_price"], entry["prev_close"], entry["purchaser_price"][0]) <= 0:
        raise ValueError("行情价格不可用")
    return entry


def request_quote(instruments: dict[str, dict], *, include_breadth: bool = False, retry=None) -> dict:
    """按批收集新浪有效快照，单批故障不能丢弃其他批已返回的报价。"""
    data = {}
    items = list(instruments.items())
    failure = None
    for offset in range(0, len(items), 120):
        batch = dict(items[offset:offset + 120])
        try:
            data.update(_request_batch(batch, include_breadth and offset == 0))
        except (requests.RequestException, ValueError) as error:
            failure = error
            response = getattr(error, "response", None)
            if (permanent_failure(error) or getattr(response, "status_code", None) == 429
                    or retry_after_seconds(response) or isinstance(error, requests.exceptions.ProxyError)):
                break
    if failure is not None:
        if not any(key != MARKET_BREADTH_KEY for key in data):
            raise failure
        if retry:
            retry.failed(failure)
        if isinstance(failure, requests.RequestException):
            report_request_error("新浪部分行情", failure)
        else:
            log_error("新浪部分行情批次解析失败")
    elif retry and any(key != MARKET_BREADTH_KEY for key in data):
        retry.reset()
    return data


def _request_batch(instruments, include_breadth):
    data = {}
    requested = {}
    labels = []
    for key, instrument in instruments.items():
        label = _sina_code(instrument)
        if label:
            requested[label.lower()] = (str(key).lower(), instrument)
            labels.append(label)
    if not requested:
        return {}
    if include_breadth:
        labels.append(MARKET_BREADTH_SYMBOL)
    url = "https://hq.sinajs.cn/list=" + ",".join(labels)
    response = requests.get(url, headers=_SINA_HEADERS, timeout=3)
    try:
        response.raise_for_status()
        response.encoding = "gbk"
        text = response.text
    finally:
        response.close()
    matched = False
    rejected = 0
    for symbol, body in re.findall(r'hq_str_([A-Za-z0-9_.-]+)\s*=\s*"([^"\r\n]*)"', text):
        sname = symbol.lower()
        parts = body.split(",")
        try:
            if include_breadth and sname == MARKET_BREADTH_SYMBOL:
                breadth = parse_sina_market_breadth(parts)
                if breadth is not None:
                    data[MARKET_BREADTH_KEY] = breadth
                continue
            if sname not in requested:
                continue
            matched = True
            if not body:
                continue
            canonical_key, instrument = requested[sname]
            data[canonical_key] = _parse_sina_record(instrument, parts)
        except (ValueError, TypeError, IndexError, OverflowError):
            rejected += 1
    if rejected:
        log_error(f"新浪行情忽略 {rejected} 条无效记录")
    if not matched:
        raise ValueError("Invalid Sina quote response")
    return data


def fetch_quote_result(codes: dict, *, include_breadth: bool = False, retry=None):
    """Return (ok, quotes, safe_error) for consumers without Qt dependencies."""
    try:
        data = request_quote(codes, include_breadth=include_breadth, retry=retry)
        if codes and not any(key != MARKET_BREADTH_KEY for key in data):
            if retry:
                retry.failed()
            log_error("新浪未返回有效行情")
            return False, None, "新浪：未返回有效行情"
        return True, data, None
    except requests.exceptions.RequestException as exc:
        if retry:
            retry.failed(exc)
        reason = report_request_error("新浪行情", exc)
        if retry and retry.paused:
            reason += "（右键重试行情）"
        return False, None, "新浪：" + reason
    except Exception as exc:
        if retry:
            retry.failed()
        log_error("新浪行情处理失败")
        return False, None, f"新浪：行情处理失败（{type(exc).__name__}）"
