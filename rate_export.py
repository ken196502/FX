"""
rate_export.py - 汇率整合导出
================================

从 BOCHK（中银香港）网站获取牌价与非主要货币汇率表 PDF，参照 TFISF
汇率表的公式计算自定义汇率（Bid Mark down / Ask Mark up），按模板格式生成：

  1. 自定义汇率yymmdd.xlsx — 来源: BOCHK 牌价及汇率表 PDF（按公式计算）
  2. base_rateyymmdd.xlsx — 来源: BOCHK 港元最优惠利率页面
     （saving_rate 固定 0，prime_rate 为页面利率的小数值，
     vaild_date 是有效期限，固定 20991231）

自定义汇率计算公式（参照 TFISF Excel）：
  F = Bid  = BOCHK 客户卖出价 (银行买入价)
  H = Ask  = BOCHK 客户买入价 (银行卖出价)
  L = Bid (Mark down) = F * markdown_factor  → 模板 Buy
  N = Ask (Mark up)    = H * markup_factor    → 模板 Sell
  USD/CNY 等交叉汇率来自 BOCHK 美元电汇牌价页面

模板格式 (Ledger_Spot Rate Import):
  Sheet 名: 各国CNY、HKD汇率
  Row 0: 日期Date | <excel 日期序列号>
  Row 1: 源币种Currency | 目标币种  To_Currency |
         源币种单位 Currency Unit |
         目标币种等值(买入)  Equivalent(Buy) |
         目标币种等值(卖出)  Equivalent(Sell)
  Row 2+: 数据行 (CNY/HKD, USD/HKD, USD/CNY, JPY/HKD, ...)

仅在企业微信 webhook 上发送异常通知；正常情况下不发 webhook。
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
from copy import copy
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
from pathlib import Path

from log_setup import get_logger
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from sc_infra import send_error
from web_rates import (
    fetch_bochk_fxrates,
    fetch_bochk_hkdrates,
    fetch_bochk_prime_rate,
    fetch_bochk_ratesheet,
    fetch_bochk_usdrates,
)
from web_shot import resolve_rate_page_shots

logger = get_logger(__name__)


def _env(key: str) -> str:
    return os.getenv(key, "").strip().strip('"').strip("'")


# ---------------------------------------------------------------------------
# 汇率对白名单配置
# ---------------------------------------------------------------------------

# 保持 env 中书写顺序：既作白名单，也作导出行的排列顺序
RATE_PAIRS: list[str] = [
    s.strip().upper()
    for s in _env("RATE_PAIRS").split(",")
    if s.strip()
]

# RATE_PAIRS 未配置时的默认排列顺序（原硬编码优先级）
DEFAULT_RATE_PAIR_ORDER: tuple[str, ...] = (
    "CNY/HKD",
    "USD/HKD",
    "USD/CNY",
    "USD/KRW",
)


def _is_pair_allowed(from_ccy: str, to_ccy: str) -> bool:
    """检查汇率对是否在 RATE_PAIRS 白名单中。

    RATE_PAIRS 为空时表示不限制，全部允许。
    RATE_PAIRS 的书写顺序同时决定导出行的排列顺序。

    Args:
        from_ccy: 源币种代码
        to_ccy: 目标币种代码

    Returns:
        True 表示允许写入
    """
    if not RATE_PAIRS:
        return True
    return f"{from_ccy}/{to_ccy}".upper() in RATE_PAIRS


# ---------------------------------------------------------------------------
# 模板常量
# ---------------------------------------------------------------------------

SHEET_NAME = "各国CNY、HKD汇率"

# FIS 标准汇率导入表（无 markup / markdown，正向用 BOCHK 客户卖出价 Bid/F，
# 反向用 1 / 客户买入价 Ask/H，如 HKD/USD = 1 / (USD/HKD 客户买入价)）
FIS_TEMPLATE_PATH = Path(__file__).resolve().parent / "templates" / "FIS_Standard_FX.xlsx"
FIS_SHEET_NAME = "FIS_Standard_FX"
FIS_HEADERS: list[str] = ["From Ccy", "To Ccy", "Rate"]
FIS_REVERSE_RATE_DIGITS = 5
FIS_REVERSE_RATE_QUANT = Decimal(1).scaleb(-FIS_REVERSE_RATE_DIGITS)

TEMPLATE_HEADERS: list[str] = [
    "源币种Currency",
    "目标币种  To_Currency",
    "源币种单位 Currency Unit",
    "目标币种等值(买入)  Equivalent(Buy)",
    "目标币种等值(卖出)  Equivalent(Sell)",
]

# BOCHK 港币牌价 货币中文名 -> ISO 币种代码
BOCHK_CURRENCY_MAP: dict[str, str] = {
    "人民幣(在岸)": "CNY",
    "人民幣(離岸)": "CNH",
    "美元": "USD",
    "英鎊": "GBP",
    "日圓": "JPY",
    "澳元": "AUD",
    "紐元": "NZD",
    "加元": "CAD",
    "歐羅": "EUR",
    "瑞士法郎": "CHF",
    "丹麥克郎": "DKK",
    "挪威克郎": "NOK",
    "瑞典克郎": "SEK",
    "新加坡元": "SGD",
    "泰國銖": "THB",
    "文萊元": "BND",
    "南非蘭特": "ZAR",
}

# BOCHK 现钞牌价 货币中文名 -> ISO 币种代码
# 现钞牌价页比电汇牌价页多出部分币种（如韓國圜 KRW、新台幣 TWD 等），
# 电汇牌价取不到的币对从这里补充。
BOCHK_FX_CURRENCY_MAP: dict[str, str] = {
    "人民幣": "CNY",
    "澳元": "AUD",
    "加拿大元": "CAD",
    "瑞士法郎": "CHF",
    "歐羅": "EUR",
    "英鎊": "GBP",
    "日圓": "JPY",
    "紐西蘭元": "NZD",
    "新加坡元": "SGD",
    "泰國銖": "THB",
    "美元": "USD",
    "印尼盾": "IDR",
    "印度盧比": "INR",
    "韓國圜": "KRW",
    "澳門元": "MOP",
    "菲律賓彼索": "PHP",
    "俄羅斯盧布": "RUB",
    "新台幣": "TWD",
    "文萊元": "BND",
    "南非蘭特": "ZAR",
}

# BOCHK 美元牌价 货币对中文名 -> (FROM_ISO, TO_ISO)
# 格式为 "源币/目标币"，如 "美元/人民幣" -> ("USD", "CNY")
BOCHK_USD_PAIR_MAP: dict[str, tuple[str, str]] = {
    "美元/人民幣": ("USD", "CNY"),
    "美元/港元": ("USD", "HKD"),
    "美元/加元": ("USD", "CAD"),
    "美元/瑞士法郎": ("USD", "CHF"),
    "美元/丹麥克郎": ("USD", "DKK"),
    "美元/日元": ("USD", "JPY"),
    "美元/挪威克郎": ("USD", "NOK"),
    "美元/瑞典克郎": ("USD", "SEK"),
    "美元/新加坡元": ("USD", "SGD"),
    "美元/泰國銖": ("USD", "THB"),
    "美元/文萊元": ("USD", "BND"),
    "美元/南非蘭特": ("USD", "ZAR"),
    "澳元/美元": ("AUD", "USD"),
    "歐羅/美元": ("EUR", "USD"),
    "英鎊/美元": ("GBP", "USD"),
    "紐元/美元": ("NZD", "USD"),
}

# BOCHK 非主要货币汇率表(PDF) 币种代码 -> 自定义汇率表中的币对
# PDF 的牌价口径是「1 USD 兑换若干单位目标货币」，因此固定为 USD/XXX
RATESHEET_PAIR_MAP: dict[str, str] = {
    "KRW": "USD/KRW",
}

# Markdown / Markup 因子配置（参照 TFISF Excel 2026 sheet 公式）
# key = "FROM/TO", value = (markdown_factor, markup_factor)
#   L (Bid Mark down) = F * markdown_factor  → 模板 Buy
#   N (Ask Mark up)    = H * markup_factor    → 模板 Sell

MARKDOWN_FACTORS: dict[str, tuple[float, float]] = {
    "CNY/HKD": (0.98, 1.02),
    "USD/HKD": (0.998, 1.002),
    "USD/CNY": (0.98, 1.02),
    "KRW/HKD": (0.95, 1.05),
    "USD/KRW": (0.95, 1.05),
}
# 默认因子（未配置的币对）：1.0 表示不加价差，
# Buy/Sell 直接等于 BOCHK 原始牌价
DEFAULT_MARKDOWN_FACTOR: tuple[float, float] = (1.0, 1.0)

# 港元最优惠利率导入表（base_rate<yymmdd>.xlsx）
# 字段名沿用业务模板拼写（vaild_date）
BASE_RATE_HEADERS: list[str] = [
    "base_rate_code",
    "base_rate_name",
    "money_type",
    "saving_rate",
    "prime_rate",
    "day_year",
    "vaild_date",
    "remark",
]
BASE_RATE_CODE = 0
BASE_RATE_NAME = "HKD 5"
BASE_RATE_MONEY_TYPE = "HKD"
BASE_RATE_SAVING_RATE = 0
BASE_RATE_DAY_YEAR = 365
# vaild_date 是有效期限，不是抓取日期，按业务默认值写死
BASE_RATE_VALID_DATE = 20991231


# ---------------------------------------------------------------------------
# 数据收集
# ---------------------------------------------------------------------------

# 匹配资料更新时间中的日期部分，如 "2026/09/29 13:42:59"
_UPDATE_DATE_RE = re.compile(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})")


def _fetch_safe(label: str, errors: list[str], func, *args) -> dict:
    """安全调用抓取函数，将网络/解析异常记录为错误。

    任何「页面打不开、请求失败、解析失败」的异常都会转成一条
    错误信息，不会中断整个流程。

    Args:
        label: 数据源名称，用于错误信息前缀
        errors: 错误信息收集列表
        func: 抓取函数
        *args: 传给抓取函数的位置参数

    Returns:
        抓取结果的字典，失败时为空字典
    """
    logger.info("[RE] 开始抓取 %s", label)
    try:
        data = func(*args) or {}
    except Exception as exc:
        msg = f"{label}: 页面无法打开或抓取失败 ({type(exc).__name__}: {exc})"
        errors.append(msg)
        logger.error("[RE] %s", msg)
        return {}
    logger.info("[RE] %s 抓取完成", label)
    return data


# 香港公众假期（用于判断香港工作日）。加载失败则回退到仅按工作日判断，
# 以免依赖缺失导致整个流程崩溃。
try:
    import holidays as _holidays_lib
    _HK_HOLIDAYS = _holidays_lib.country_holidays(
        "HK", years=range(2020, 2041),
    )
except Exception:  # pragma: no cover - 依赖缺失时仅按工作日判断
    _HK_HOLIDAYS = None
    logger.warning(
        "未能加载 holidays 库，将仅按周一至周五判断香港工作日（不含公众假期）"
    )


def _is_hk_business_day(date_str: str) -> bool:
    """判断日期是否为香港工作日（周一至周五 且非香港公众假期）。

    中银香港(BOCHK)在假期仍可能提供参考汇率，因此「非工作日」只用于放宽
    对当日更新时间的校验，不作为错误。

    Args:
        date_str: YYYYMMDD 格式日期

    Returns:
        True 表示香港工作日
    """
    try:
        d = dt.datetime.strptime(date_str, "%Y%m%d").date()
    except ValueError:
        return True
    if d.weekday() >= 5:
        return False
    if _HK_HOLIDAYS is not None and d in _HK_HOLIDAYS:
        return False
    return True


def _check_update_date(
    label: str,
    date_str: str,
    update_time: str,
    errors: list[str],
) -> None:
    """校验数据的资料更新时间是否为目标日期，不是当日则记为错误。

    目标日期本身非香港工作日（周末/公众假期）时，BOCHK 不会发布
    当日牌价，此时只记录日志，不算错误。

    Args:
        label: 数据源名称
        date_str: 目标日期 YYYYMMDD
        update_time: 页面上的资料更新时间字符串
        errors: 错误信息收集列表
    """
    if not update_time:
        errors.append(f"{label}: 未获取到资料更新时间，无法确认是否为当日汇率")
        return

    m = _UPDATE_DATE_RE.search(update_time)
    if not m:
        errors.append(f"{label}: 资料更新时间格式无法解析: {update_time}")
        return

    upd = f"{int(m.group(1)):04d}{int(m.group(2)):02d}{int(m.group(3)):02d}"
    if upd == date_str:
        return

    msg = (
        f"{label}: 汇率不是当日的 "
        f"(资料更新时间 {update_time}, 期望日期 {date_str})"
    )
    if _is_hk_business_day(date_str):
        errors.append(msg)
        logger.warning("[RE] %s", msg)
    else:
        logger.info("[RE] %s (目标日期非交易日, 仅记录)", msg)


def _collect_bochk_rates(
    date_str: str,
    errors: list[str],
) -> tuple[list[dict], str]:
    """从 BOCHK 网站获取港币电汇牌价。

    Args:
        date_str: 目标日期 YYYYMMDD，用于校验是否为当日汇率
        errors: 错误信息收集列表

    Returns:
        (汇率字典列表, 页面资料更新时间字符串)
        汇率字典每项含 currency / sell / buy
    """
    data = _fetch_safe("BOCHK 港币电汇牌价", errors, fetch_bochk_hkdrates)
    rates = data.get("rates", [])
    if not rates:
        errors.append("BOCHK: 未获取到港币电汇牌价数据")
    _check_update_date(
        "BOCHK 港币电汇牌价", date_str, data.get("update_time", ""), errors,
    )
    return rates, data.get("update_time", "")


def _collect_bochk_usd_rates(
    date_str: str,
    errors: list[str],
) -> tuple[list[dict], str]:
    """从 BOCHK 网站获取美元电汇牌价。

    美元牌价页面提供各币种兑美元的汇率，
    货币名格式为 "美元/人民幣" 等。

    Args:
        date_str: 目标日期 YYYYMMDD，用于校验是否为当日汇率
        errors: 错误信息收集列表

    Returns:
        (汇率字典列表, 页面资料更新时间字符串)
    """
    data = _fetch_safe("BOCHK 美元电汇牌价", errors, fetch_bochk_usdrates)
    rates = data.get("rates", [])
    if not rates:
        errors.append("BOCHK-USD: 未获取到美元电汇牌价数据")
    _check_update_date(
        "BOCHK 美元电汇牌价", date_str, data.get("update_time", ""), errors,
    )
    return rates, data.get("update_time", "")


def _collect_bochk_fx_rates(
    date_str: str,
    errors: list[str],
) -> tuple[list[dict], str]:
    """从 BOCHK 网站获取港币现钞牌价。

    现钞牌价页包含电汇牌价页没有的币种（如韓國圜 KRW、新台幣 TWD），
    用于补充电汇牌价取不到的 XXX/HKD 币对。

    Args:
        date_str: 目标日期 YYYYMMDD，用于校验是否为当日汇率
        errors: 错误信息收集列表

    Returns:
        (汇率字典列表, 页面资料更新时间字符串)
    """
    data = _fetch_safe("BOCHK 港币现钞牌价", errors, fetch_bochk_fxrates)
    rates = data.get("rates", [])
    if not rates:
        errors.append("BOCHK-FX: 未获取到港币现钞牌价数据")
    _check_update_date(
        "BOCHK 港币现钞牌价", date_str, data.get("update_time", ""), errors,
    )
    return rates, data.get("update_time", "")


def _collect_bochk_ratesheet(
    date_str: str,
    errors: list[str],
    save_path: Path | None = None,
) -> tuple[list[dict], str]:
    """从 BOCHK 非主要货币汇率表 PDF 获取兑美元牌价。

    Args:
        date_str: 目标日期 YYYYMMDD，用于校验 PDF 的生效日期
        errors: 错误信息收集列表
        save_path: 可选，解析成功后保存 PDF 原件（邮件附件）

    Returns:
        (汇率字典列表, PDF 生效日期字符串)
    """
    data = _fetch_safe(
        "BOCHK 非主要货币汇率表(PDF)", errors, fetch_bochk_ratesheet,
        save_path,
    )
    rates = data.get("rates", [])
    if not rates:
        errors.append("BOCHK-RATESHEET: 未获取到非主要货币汇率表数据")
    else:
        got = {r.get("currency") for r in rates}
        wanted = [
            ccy for ccy, pair in RATESHEET_PAIR_MAP.items()
            if not RATE_PAIRS or pair in RATE_PAIRS
        ]
        missing = [ccy for ccy in wanted if ccy not in got]
        if missing:
            errors.append(
                "BOCHK-RATESHEET: PDF 中缺少币种 " + ", ".join(missing)
            )
    _check_update_date(
        "BOCHK 非主要货币汇率表(PDF)", date_str, data.get("update_time", ""),
        errors,
    )
    return rates, data.get("update_time", "")


def _collect_bochk_prime_rate(errors: list[str]) -> dict:
    """从 BOCHK 港元最优惠利率页面抓取利率。

    页面解析/请求失败时记录错误并返回空字典，由调用方决定是否继续。

    Args:
        errors: 错误信息收集列表

    Returns:
        含 rate_percent / update_time 的字典，失败时为空
    """
    return _fetch_safe("BOCHK 港元最优惠利率", errors, fetch_bochk_prime_rate)


# ---------------------------------------------------------------------------
# 数据转换
# ---------------------------------------------------------------------------

def _bochk_to_raw_dict(rates: list[dict]) -> dict[str, dict[str, float]]:
    """将 BOCHK 港币牌价解析为 {币种代码: {"bid": F, "ask": H}} 字典。

    BOCHK 的 sell 是客户卖出价(银行买入价)，对应 Excel 的 Bid(F)。
    BOCHK 的 buy 是客户买入价(银行卖出价)，对应 Excel 的 Ask(H)。

    Args:
        rates: BOCHK 汇率列表，每项含 currency / sell / buy

    Returns:
        {币种代码: {"bid": float, "ask": float}} 字典
    """
    result: dict[str, dict[str, float]] = {}
    for r in rates:
        ccy_name = r.get("currency", "")
        ccy_code = BOCHK_CURRENCY_MAP.get(ccy_name)
        if not ccy_code:
            logger.warning("[RE] BOCHK 未知货币: %s, 跳过", ccy_name)
            continue
        bid = _to_float(r.get("sell"))
        ask = _to_float(r.get("buy"))
        result[ccy_code] = {"bid": bid, "ask": ask}
    return result


def _bochk_usd_to_raw_dict(
    rates: list[dict],
) -> dict[str, dict[str, float]]:
    """将 BOCHK 美元牌价解析为 {"FROM/TO": {"bid": F, "ask": H}} 字典。

    美元牌价的 currency 格式为 "美元/人民幣" 等，
    通过 BOCHK_USD_PAIR_MAP 映射为 ISO 币种对。

    Args:
        rates: BOCHK 美元牌价列表，每项含 currency / sell / buy

    Returns:
        {"USD/CNY": {"bid": float, "ask": float}} 字典
    """
    result: dict[str, dict[str, float]] = {}
    for r in rates:
        ccy_name = r.get("currency", "")
        pair = BOCHK_USD_PAIR_MAP.get(ccy_name)
        if not pair:
            logger.warning("[RE] BOCHK-USD 未知货币对: %s, 跳过", ccy_name)
            continue
        pair_key = f"{pair[0]}/{pair[1]}"
        bid = _to_float(r.get("sell"))
        ask = _to_float(r.get("buy"))
        result[pair_key] = {"bid": bid, "ask": ask}
    return result


def _bochk_fx_to_raw_dict(
    rates: list[dict],
) -> dict[str, dict[str, float]]:
    """将 BOCHK 现钞牌价解析为 {币种代码: {"bid": F, "ask": H}} 字典。

    Args:
        rates: BOCHK 现钞牌价列表，每项含 currency / sell / buy

    Returns:
        {币种代码: {"bid": float, "ask": float}} 字典
    """
    result: dict[str, dict[str, float]] = {}
    for r in rates:
        ccy_name = r.get("currency", "")
        ccy_code = BOCHK_FX_CURRENCY_MAP.get(ccy_name)
        if not ccy_code:
            logger.warning("[RE] BOCHK-FX 未知货币: %s, 跳过", ccy_name)
            continue
        bid = _to_float(r.get("sell"))
        ask = _to_float(r.get("buy"))
        result[ccy_code] = {"bid": bid, "ask": ask}
    return result


def _bochk_ratesheet_to_raw_dict(
    rates: list[dict],
) -> dict[str, dict[str, float]]:
    """将 PDF 非主要货币兑美元牌价转为 {币种代码: {"bid": rate, "ask": rate}}。

    PDF 只有单一 Sell 价（1 USD 兑换的目标货币数量），
    因此 Bid/Ask 同值，后续不加 Mark down / Mark up 因子。
    只保留 RATESHEET_PAIR_MAP 中配置的币种。

    Args:
        rates: fetch_bochk_ratesheet 返回的汇率列表

    Returns:
        {币种代码: {"bid": float, "ask": float}} 字典

    Raises:
        RuntimeError: 需要的币种牌价缺失或数值非正
    """
    result: dict[str, dict[str, float]] = {}
    if not rates:
        # 抓取失败已由 _collect_bochk_ratesheet 记入 errors，此处不再抛异常
        return {}
    for r in rates:
        ccy_code = r.get("currency", "")
        if ccy_code not in RATESHEET_PAIR_MAP:
            continue
        sell = _to_float(r.get("sell"))
        if sell <= 0:
            raise RuntimeError(
                f"BOCHK-RATESHEET: {ccy_code} 牌价无效 ({r.get('sell')!r})"
            )
        result[ccy_code] = {"bid": sell, "ask": sell}

    wanted = [
        ccy for ccy, pair in RATESHEET_PAIR_MAP.items()
        if not RATE_PAIRS or pair in RATE_PAIRS
    ]
    missing = [ccy for ccy in wanted if ccy not in result]
    if missing:
        raise RuntimeError(
            "BOCHK-RATESHEET: 缺少需要的币种牌价 " + ", ".join(missing)
        )
    return result


def _apply_markdown(
    pair_key: str,
    bid: float,
    ask: float,
) -> tuple[float, float]:
    """参照 TFISF Excel 公式计算 Buy (Mark down) 和 Sell (Mark up)。

    L = Bid * markdown_factor  → Buy
    N = Ask * markup_factor    → Sell

    Args:
        pair_key: 币种对，如 "CNY/HKD"
        bid: BOCHK 客户卖出价 (银行买入价)
        ask: BOCHK 客户买入价 (银行卖出价)

    Returns:
        (buy, sell) 元组
    """
    md_factor, mu_factor = MARKDOWN_FACTORS.get(
        pair_key, DEFAULT_MARKDOWN_FACTOR,
    )
    return bid * md_factor, ask * mu_factor


def _collect_raw_pair_rates(
    bochk_hkd: dict[str, dict[str, float]],
    bochk_usd: dict[str, dict[str, float]],
    bochk_fx: dict[str, dict[str, float]] | None = None,
    bochk_ratesheet: dict[str, dict[str, float]] | None = None,
) -> list[tuple[str, float, float]]:
    """按来源优先级汇总 BOCHK 原始 (FROM/TO, bid, ask)，不施加任何加价/减价。

    数据来源:
      - 各币种/HKD: 来自 BOCHK 港币电汇牌价
      - USD/CNY 等: 来自 BOCHK 美元电汇牌价
      USD/HKD 不会从美元牌价重复添加（港币牌价已有）
      - 电汇牌价没有的币种（如 KRW/HKD）: 来自 BOCHK 港币现钞牌价，
        仅在 RATE_PAIRS 显式配置了该币对时补充
      - USD/KRW 等: 来自 BOCHK 非主要货币汇率表 PDF，Bid/Ask 同值

    Returns:
        (pair_key, bid, ask) 元组列表，含 from_ccy / to_ccy 的 "FROM/TO" 键
    """
    pairs: list[tuple[str, float, float]] = []
    seen: set[str] = set()

    # 1. 各币种兑 HKD 的直接汇率（港币牌价）
    for ccy_code, val in bochk_hkd.items():
        pair_key = f"{ccy_code}/HKD"
        seen.add(pair_key)
        pairs.append((pair_key, val["bid"], val["ask"]))

    # 2. 美元牌价中的交叉汇率对（如 USD/CNY）
    #    跳过 USD/HKD 等已在港币牌价中存在的对
    for pair_key, val in bochk_usd.items():
        if pair_key in seen:
            continue
        seen.add(pair_key)
        pairs.append((pair_key, val["bid"], val["ask"]))

    # 3. 现钞牌价补充：电汇牌价没有的币种（如 KRW）
    #    仅在 RATE_PAIRS 显式配置了该币对时补充，避免未配置白名单时
    #    把现钞页的多余币种（IDR/INR/MOP/PHP/RUB/TWD 等）也导出。
    if bochk_fx and RATE_PAIRS:
        for ccy_code, val in bochk_fx.items():
            pair_key = f"{ccy_code}/HKD"
            if pair_key in seen or not _is_pair_allowed(ccy_code, "HKD"):
                continue
            seen.add(pair_key)
            pairs.append((pair_key, val["bid"], val["ask"]))
            logger.info("[RE] %s 由 BOCHK 现钞牌价补充", pair_key)

    # 4. 非主要货币兑美元（如 USD/KRW）：来自 BOCHK 汇率表 PDF，Bid/Ask 同值
    if bochk_ratesheet:
        for ccy_code, val in bochk_ratesheet.items():
            pair_key = RATESHEET_PAIR_MAP.get(ccy_code)
            if not pair_key or pair_key in seen:
                continue
            from_ccy, to_ccy = pair_key.split("/", 1)
            if not _is_pair_allowed(from_ccy, to_ccy):
                continue
            seen.add(pair_key)
            pairs.append((pair_key, val["bid"], val["ask"]))
            logger.info("[RE] %s 由 BOCHK 非主要货币汇率表(PDF) 补充", pair_key)

    return pairs


def _compute_custom_rows(
    bochk_hkd: dict[str, dict[str, float]],
    bochk_usd: dict[str, dict[str, float]],
    bochk_fx: dict[str, dict[str, float]] | None = None,
    bochk_ratesheet: dict[str, dict[str, float]] | None = None,
) -> list[dict]:
    """根据 BOCHK 原始汇率，参照 TFISF Excel 公式计算自定义汇率。

    计算规则（参照 TFISF Excel 2026 sheet）：
      F = Bid（BOCHK 客户卖出价 = 银行买入价）
      H = Ask（BOCHK 客户买入价 = 银行卖出价）
      L = Bid (Mark down) = F * markdown_factor  → 模板 Buy
      N = Ask (Mark up)    = H * markup_factor    → 模板 Sell

    Args:
        bochk_hkd: {币种代码: {"bid": F, "ask": H}} 港币电汇牌价字典
        bochk_usd: {"FROM/TO": {"bid": F, "ask": H}} 美元电汇牌价字典
        bochk_fx: {币种代码: {"bid": F, "ask": H}} 港币现钞牌价字典，可选
        bochk_ratesheet: {币种代码: {"bid": rate, "ask": rate}} PDF 牌价，可选

    Returns:
        模板行字典列表，含 from_ccy / to_ccy / unit / buy / sell
    """
    rows: list[dict] = []
    for pair_key, bid, ask in _collect_raw_pair_rates(
        bochk_hkd, bochk_usd, bochk_fx, bochk_ratesheet,
    ):
        from_ccy, to_ccy = pair_key.split("/", 1)
        buy, sell = _apply_markdown(pair_key, bid, ask)
        rows.append({
            "from_ccy": from_ccy,
            "to_ccy": to_ccy,
            "unit": 1,
            "buy": buy,
            "sell": sell,
        })
    return rows


def _to_float(val) -> float:
    """安全转换为 float，空值返回 0.0。"""
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return 0.0
    return float(s)


def _filter_rows(rows: list[dict]) -> list[dict]:
    """过滤掉不在 RATE_PAIRS 白名单中的汇率行。

    Args:
        rows: 汇率行字典列表

    Returns:
        过滤后的行列表
    """
    if not RATE_PAIRS:
        return rows
    return [
        r for r in rows
        if _is_pair_allowed(r["from_ccy"], r["to_ccy"])
    ]


def _missing_pairs(rows: list[dict]) -> list[str]:
    """返回 RATE_PAIRS 中配置了、但实际没取到数据的币对。

    RATE_PAIRS 只是过滤白名单，抓不到的币对会被静默丢掉；
    本函数用于把这种情况显式暴露出来，避免再出现「配了却没输出」。

    Args:
        rows: 汇率行字典列表

    Returns:
        缺失的币对字符串列表，RATE_PAIRS 未配置时恒为空
    """
    if not RATE_PAIRS:
        return []
    got = {f"{r['from_ccy']}/{r['to_ccy']}" for r in rows}
    return [p for p in RATE_PAIRS if p not in got]


# ---------------------------------------------------------------------------
# 数据排序
# ---------------------------------------------------------------------------

def _sort_rows(rows: list[dict]) -> list[dict]:
    """按 RATE_PAIRS 配置顺序排列汇率行。

    配置了 RATE_PAIRS 时，严格按 env 中书写的先后顺序排列；
    未配置时回退到默认顺序 CNY/HKD, USD/HKD, USD/CNY。
    两种情况中，未列出的币对都排在后面并按 from_ccy/to_ccy 字母序。

    Args:
        rows: 汇率行列表

    Returns:
        排序后的行列表
    """
    order = RATE_PAIRS or list(DEFAULT_RATE_PAIR_ORDER)
    rank = {pair: idx for idx, pair in enumerate(order)}

    def sort_key(row: dict) -> tuple:
        key = f"{row['from_ccy']}/{row['to_ccy']}"
        pri = rank.get(key, len(order))
        return (pri, row["from_ccy"], row["to_ccy"])

    return sorted(rows, key=sort_key)


# ---------------------------------------------------------------------------
# Excel 生成
# ---------------------------------------------------------------------------

def _write_xlsx(
    rows: list[dict],
    output_path: Path,
    date_val: dt.date,
) -> None:
    """按模板格式生成 xlsx 文件。

    Args:
        rows: 汇率行字典列表
        output_path: 输出文件路径
        date_val: 汇率日期
    """
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    # Row 0: 日期Date | 日期值
    ws.cell(row=1, column=1, value="日期Date")
    date_cell = ws.cell(row=1, column=2, value=date_val)
    date_cell.number_format = "yyyy/m/d"

    # Row 1: 表头
    for col_idx, header in enumerate(TEMPLATE_HEADERS, start=1):
        ws.cell(row=2, column=col_idx, value=header)

    # Row 2+: 数据
    for row_idx, row_data in enumerate(rows, start=3):
        ws.cell(row=row_idx, column=1, value=row_data["from_ccy"])
        ws.cell(row=row_idx, column=2, value=row_data["to_ccy"])
        ws.cell(row=row_idx, column=3, value=row_data["unit"])
        buy_cell = ws.cell(row=row_idx, column=4, value=row_data["buy"])
        buy_cell.number_format = "0.0000000"
        sell_cell = ws.cell(row=row_idx, column=5, value=row_data["sell"])
        sell_cell.number_format = "0.0000000"

    # 自动列宽
    for col_idx in range(1, len(TEMPLATE_HEADERS) + 1):
        max_len = len(TEMPLATE_HEADERS[col_idx - 1])
        for row_idx in range(3, len(rows) + 3):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col_idx)].width = max_len + 4

    wb.save(str(output_path))


def _compute_fis_standard_rows(
    bochk_hkd: dict[str, dict[str, float]],
    bochk_usd: dict[str, dict[str, float]],
    bochk_fx: dict[str, dict[str, float]] | None = None,
    bochk_ratesheet: dict[str, dict[str, float]] | None = None,
) -> list[dict]:
    """按 FIS_Standard_FX 格式生成无 markup / markdown 的汇率行。

    对每个白名单币对 FROM/TO：
      - 正向行 Rate = BOCHK 客户卖出价 (Bid/F)，不乘任何 markdown / markup 因子；
      - 紧跟一条反向行 TO/FROM，Rate = 1 / 客户买入价 (Ask/H)，
        四舍五入保留 5 位小数（如新增 HKD/USD 行）。

    Args:
        bochk_hkd: {币种代码: {"bid": F, "ask": H}} 港币电汇牌价字典
        bochk_usd: {"FROM/TO": {"bid": F, "ask": H}} 美元电汇牌价字典
        bochk_fx: {币种代码: {"bid": F, "ask": H}} 港币现钞牌价字典，可选
        bochk_ratesheet: {币种代码: {"bid": rate, "ask": rate}} PDF 牌价，可选

    Returns:
        行字典列表，含 from_ccy / to_ccy / rate
    """
    raw_rows = [
        {
            "from_ccy": pair_key.split("/", 1)[0],
            "to_ccy": pair_key.split("/", 1)[1],
            "bid": bid,
            "ask": ask,
        }
        for pair_key, bid, ask in _collect_raw_pair_rates(
            bochk_hkd, bochk_usd, bochk_fx, bochk_ratesheet,
        )
    ]
    forward_rows = _sort_rows(_filter_rows(raw_rows))

    rows: list[dict] = []
    for row_data in forward_rows:
        bid = row_data["bid"]
        ask = row_data["ask"]
        if ask <= 0:
            raise ValueError(
                f"{row_data['from_ccy']}/{row_data['to_ccy']} 客户买入价非正数 "
                f"({ask})，无法计算反向汇率"
            )
        rows.append({
            "from_ccy": row_data["from_ccy"],
            "to_ccy": row_data["to_ccy"],
            "rate": bid,
            "direction": "forward",
        })
        rows.append({
            "from_ccy": row_data["to_ccy"],
            "to_ccy": row_data["from_ccy"],
            "rate": float(
                (Decimal("1") / Decimal(str(ask))).quantize(
                    FIS_REVERSE_RATE_QUANT, rounding=ROUND_HALF_UP,
                )
            ),
            "direction": "reverse",
        })
    return rows


def _build_fis_standard_xlsx_bytes(rows: list[dict]) -> bytes:
    """基于 templates/FIS_Standard_FX.xlsx 生成无 markup / markdown 的汇率表字节。

    保留模板的 sheet 名、表头与单元格样式，清空模板示例数据行后写入
    From Ccy / To Ccy / Rate。不落本地文件，供直接上传共享盘使用。

    Args:
        rows: _compute_fis_standard_rows 生成的行字典列表

    Returns:
        xlsx 文件字节
    """
    if not FIS_TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"FIS 汇率模板不存在: {FIS_TEMPLATE_PATH}")

    wb = load_workbook(str(FIS_TEMPLATE_PATH))
    ws = wb[FIS_SHEET_NAME] if FIS_SHEET_NAME in wb.sheetnames else wb.active
    actual_headers = [ws.cell(row=1, column=i).value for i in range(1, 4)]
    if actual_headers != FIS_HEADERS:
        raise ValueError(
            f"FIS 模板表头不符: {actual_headers}，期望 {FIS_HEADERS}"
        )

    # 记录模板示例数据行的样式，清掉示例行后复用到真实数据行
    row_style = [copy(ws.cell(row=2, column=i)._style) for i in range(1, 4)]
    if ws.max_row >= 2:
        ws.delete_rows(2, ws.max_row - 1)

    for row_idx, row_data in enumerate(rows, start=2):
        values = (row_data["from_ccy"], row_data["to_ccy"], row_data["rate"])
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell._style = copy(row_style[col_idx - 1])

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _write_fis_standard_xlsx(
    rows: list[dict],
    output_path: Path,
) -> None:
    """基于模板生成 FIS 标准汇率表并写到本地路径（默认流程用）。"""
    output_path.write_bytes(_build_fis_standard_xlsx_bytes(rows))


def _write_base_rate_xlsx(
    prime_data: dict,
    output_path: Path,
) -> None:
    """生成港元最优惠利率导入表 base_rate<yymmdd>.xlsx。

    saving_rate 固定为 0（不取抓取值）；prime_rate 取页面利率的百分数，
    除以 100 换成小数（5.00000% -> 0.05）；vaild_date 是有效期限，
    固定 20991231，与抓取日期无关。

    Args:
        prime_data: fetch_bochk_prime_rate 的返回字典
        output_path: 输出文件路径

    Raises:
        RuntimeError: 未取到有效利率
    """
    rate_percent = _to_float(prime_data.get("rate_percent"))
    if rate_percent <= 0:
        raise RuntimeError(
            f"港元最优惠利率数据无效 (rate_percent={prime_data.get('rate_percent')!r})"
        )
    rate_decimal = round(rate_percent / 100.0, 8)

    row = [
        BASE_RATE_CODE,
        BASE_RATE_NAME,
        BASE_RATE_MONEY_TYPE,
        BASE_RATE_SAVING_RATE,
        rate_decimal,
        BASE_RATE_DAY_YEAR,
        BASE_RATE_VALID_DATE,
        "",
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "base_rate"
    for col_idx, header in enumerate(BASE_RATE_HEADERS, start=1):
        ws.cell(row=1, column=col_idx, value=header)
    for col_idx, value in enumerate(row, start=1):
        ws.cell(row=2, column=col_idx, value=value)

    for col_idx, header in enumerate(BASE_RATE_HEADERS, start=1):
        max_len = max(len(header), len(str(row[col_idx - 1])))
        ws.column_dimensions[get_column_letter(col_idx)].width = max_len + 4

    wb.save(str(output_path))


# ---------------------------------------------------------------------------
# 日期解析
# ---------------------------------------------------------------------------

def _date_from_yyyymmdd(date_str: str) -> dt.date:
    """将 YYYYMMDD 字符串转为 dt.date。"""
    return dt.datetime.strptime(date_str, "%Y%m%d").date()


def _short_yymmdd(date_str: str) -> str:
    """将 YYYYMMDD 转为 YYMMDD。"""
    return date_str[2:]


# ---------------------------------------------------------------------------
# 当日汇率快照（同日多次运行时复用，避免重复抓取 BOCHK）
# ---------------------------------------------------------------------------

def _snapshot_path(out_dir: Path, date_str: str) -> Path:
    """当日自定义汇率快照文件路径。

    Args:
        out_dir: 输出目录
        date_str: 目标日期 YYYYMMDD

    Returns:
        快照 json 文件路径
    """
    return out_dir / f"custom_snapshot_{date_str}.json"


def _ratesheet_pdf_path(out_dir: Path, date_str: str) -> Path:
    """当日 BOCHK 非主要货币汇率表 PDF 附件的本地路径。

    文件名带日期，与当日快照同生命周期，方便同日多次运行复用。
    """
    return out_dir / f"Ratesheet_ENG_{date_str}.pdf"


def _load_snapshot(snapshot_path: Path, date_str: str) -> dict | None:
    """读取当日已生成的自定义汇率快照。

    快照不存在、损坏、日期不匹配或无有效数据时返回 None，
    调用方据此回退到重新抓取 BOCHK。

    Args:
        snapshot_path: 快照文件路径
        date_str: 目标日期 YYYYMMDD

    Returns:
        快照字典，不可用时返回 None
    """
    if not snapshot_path.exists():
        return None
    try:
        data = json.loads(snapshot_path.read_text(encoding="utf-8"))
    except Exception as exc:
        logger.warning(
            "[RE] 当日汇率快照读取失败，将重新抓取 BOCHK: %s (%s)",
            snapshot_path.name, exc,
        )
        return None
    if not isinstance(data, dict) or data.get("date_str") != date_str:
        logger.warning(
            "[RE] 当日汇率快照日期不匹配(exp=%s)，将重新抓取 BOCHK",
            date_str,
        )
        return None
    rows = data.get("custom_rows")
    if not isinstance(rows, list) or not rows:
        logger.warning("[RE] 当日汇率快照无有效数据，将重新抓取 BOCHK")
        return None
    return data


def _last_recorded_prime_rate(out_dir: Path, date_str: str) -> float | None:
    """从历史快照中读取最近一次记录的港元最优惠利率。

    历史数据复用已有的 custom_snapshot_YYYYMMDD.json，不额外维护状态文件。
    只看日期早于 date_str 的快照，按日期倒序取第一个有利率的记录；
    快照损坏或没有 prime_rate_data 时跳过继续往前找。

    Args:
        out_dir: 快照所在目录
        date_str: 目标日期 YYYYMMDD（不包含在历史里）

    Returns:
        最近一次记录的利率百分数，没有任何历史记录时返回 None
    """
    prefix = "custom_snapshot_"
    candidates = [
        p for p in out_dir.glob(f"{prefix}*.json")
        if (p.stem[len(prefix):].isdigit()
            and len(p.stem[len(prefix):]) == 8
            and p.stem[len(prefix):] < date_str)
    ]
    for path in sorted(candidates, reverse=True):
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            logger.debug("[RE] 历史快照读取失败，跳过: %s", path.name)
            continue
        if not isinstance(data, dict):
            continue
        prime = data.get("prime_rate_data") or {}
        rate = _to_float(prime.get("rate_percent"))
        if rate > 0:
            logger.info(
                "[RE] 上次记录的港元最优惠利率: %.5f%% (快照 %s)",
                rate, path.name,
            )
            return rate
    logger.info("[RE] 未找到历史港元最优惠利率记录，视为首次")
    return None


def _save_snapshot(
    snapshot_path: Path,
    date_str: str,
    custom_rows: list[dict],
    bochk_hkd_raw: dict,
    bochk_usd_raw: dict,
    bochk_fx_raw: dict,
    bochk_update_times: dict[str, str],
    bochk_ratesheet_raw: dict | None = None,
) -> None:
    """写入当日汇率快照，供同日后续运行复用。

    保存自定义汇率及 BOCHK 原始牌价，使同日第二次及以后的运行无需再抓
    这些页面、也不会重复改写 Excel 文件（文件字节保持稳定，
    SMB「不重复上传」的大小判断才可靠）。

    港元最优惠利率由独立的 baserate-update 命令记录到同一快照；本函数
    不抓取利率，写入时会保留快照文件中已有的 prime_rate_data，避免
    fxmail 流程抹掉利率命令记录的历史。

    Args:
        snapshot_path: 快照文件路径
        date_str: 目标日期 YYYYMMDD
        custom_rows: 自定义汇率行列表
        bochk_hkd_raw: 港币电汇牌价原始字典
        bochk_usd_raw: 美元电汇牌价原始字典
        bochk_fx_raw: 港币现钞牌价原始字典
        bochk_update_times: 各牌价来源的资料更新时间
        bochk_ratesheet_raw: 非主要货币汇率表(PDF) 原始字典
    """
    # 保留 baserate-update 已写入的利率记录，勿用空值覆盖
    prime_rate_data: dict = {}
    if snapshot_path.exists():
        try:
            existing = json.loads(snapshot_path.read_text(encoding="utf-8"))
            if isinstance(existing, dict) and existing.get("date_str") == date_str:
                prime_rate_data = existing.get("prime_rate_data") or {}
        except Exception as exc:
            logger.debug("[RE] 读取旧快照利率记录失败，忽略: %s", exc)
    payload = {
        "date_str": date_str,
        "created_at": dt.datetime.now().isoformat(timespec="seconds"),
        "custom_rows": custom_rows,
        "bochk_hkd_raw": bochk_hkd_raw,
        "bochk_usd_raw": bochk_usd_raw,
        "bochk_fx_raw": bochk_fx_raw,
        "bochk_ratesheet_raw": bochk_ratesheet_raw or {},
        "bochk_update_times": bochk_update_times,
        "prime_rate_data": prime_rate_data,
    }
    try:
        snapshot_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        logger.info("[RE] 已写入当日汇率快照: %s", snapshot_path.name)
    except Exception as exc:
        logger.warning(
            "[RE] 写入当日汇率快照失败(不影响本次发送): %s (%s)",
            snapshot_path.name, exc,
        )


_RAW_BUNDLE_KEYS = (
    "bochk_hkd_raw",
    "bochk_usd_raw",
    "bochk_fx_raw",
    "bochk_ratesheet_raw",
)


def _load_raw_bundle_from_snapshot(
    out_dir: Path,
    date_str: str,
) -> tuple[dict, dict, dict, dict, dict[str, str]]:
    """从当日快照读取 BOCHK 四类原始牌价字典，供 FIS 标准汇率表构造使用。

    快照不存在、日期不符或任一 raw 字典缺失/为空时抛 RuntimeError；
    不做任何回退抓取 BOCHK。
    """
    snapshot_path = _snapshot_path(out_dir, date_str)
    if not snapshot_path.exists():
        raise RuntimeError(
            f"当日原始汇率快照不存在: {snapshot_path}（需先运行 fxmail "
            "或 fis-standard-fx --fresh 生成）"
        )
    try:
        data = json.loads(snapshot_path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise RuntimeError(
            f"当日原始汇率快照读取失败: {snapshot_path.name} ({exc})"
        ) from exc
    if not isinstance(data, dict) or data.get("date_str") != date_str:
        raise RuntimeError(
            f"当日原始汇率快照日期不匹配(期望 {date_str}): {snapshot_path.name}"
        )
    bundle: list[dict] = []
    for key in _RAW_BUNDLE_KEYS:
        val = data.get(key)
        if not isinstance(val, dict) or not val:
            raise RuntimeError(
                f"当日原始汇率快照缺少 {key}: {snapshot_path.name}"
            )
        bundle.append(val)
    update_times = data.get("bochk_update_times") or {}
    return (*bundle, update_times)


def _save_raw_bundle_to_snapshot(
    out_dir: Path,
    date_str: str,
    bochk_hkd_raw: dict,
    bochk_usd_raw: dict,
    bochk_fx_raw: dict,
    bochk_ratesheet_raw: dict,
    bochk_update_times: dict[str, str],
) -> None:
    """--fresh 抓取后把四类原始牌价写入当日快照，供默认模式复用。

    保留已有快照的 custom_rows / prime_rate_data，不破坏 fxmail /
    baserate-update 已写入的数据。
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    snapshot_path = _snapshot_path(out_dir, date_str)
    payload: dict = {}
    if snapshot_path.exists():
        try:
            existing = json.loads(snapshot_path.read_text(encoding="utf-8"))
            if isinstance(existing, dict) and existing.get("date_str") == date_str:
                payload = existing
        except Exception as exc:
            logger.debug("[RE] 读取旧快照失败，将新建: %s", exc)
    payload.update({
        "date_str": date_str,
        "created_at": dt.datetime.now().isoformat(timespec="seconds"),
        "bochk_hkd_raw": bochk_hkd_raw,
        "bochk_usd_raw": bochk_usd_raw,
        "bochk_fx_raw": bochk_fx_raw,
        "bochk_ratesheet_raw": bochk_ratesheet_raw or {},
        "bochk_update_times": bochk_update_times,
    })
    payload.setdefault("custom_rows", [])
    payload.setdefault("prime_rate_data", {})
    try:
        snapshot_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        logger.info("[RE] 已写入当日原始汇率快照: %s", snapshot_path.name)
    except Exception as exc:
        logger.warning("[RE] 写入当日原始汇率快照失败: %s (%s)", snapshot_path.name, exc)


def _notify_fis_error(
    date_str: str,
    errors: list[str],
    send_error_notify: bool,
) -> None:
    """FIS 标准汇率异常时打日志并按需发企业微信通知。"""
    logger.error("[RE] FIS 标准汇率生成异常，未上传: %d 条错误", len(errors))
    for idx, e in enumerate(errors, start=1):
        logger.error("[RE] 错误 %d/%d: %s", idx, len(errors), e)
    if send_error_notify:
        error_lines = [f"【FIS 标准汇率异常 {date_str}】"]
        error_lines += [f"  - {e}" for e in errors]
        try:
            send_error("\n".join(error_lines))
        except Exception as exc:
            logger.error("[RE] 企业微信错误通知发送失败: %s", exc)


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def _fetch_bochk_raw_bundle(
    date_str: str,
    errors: list[str],
    save_ratesheet_pdf: Path | None = None,
) -> tuple[
    dict[str, dict[str, float]],
    dict[str, dict[str, float]],
    dict[str, dict[str, float]],
    dict[str, dict[str, float]],
    dict[str, str],
]:
    """抓取 BOCHK 全部四类牌价并转成原始字典，同时返回各来源更新时间。

    Args:
        date_str: 目标日期 YYYYMMDD，用于校验是否为当日汇率
        errors: 错误信息收集列表
        save_ratesheet_pdf: 可选，解析成功后保存汇率表 PDF 原件

    Returns:
        (bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw, bochk_ratesheet_raw,
         bochk_update_times)
    """
    bochk_rates, upd_hkd = _collect_bochk_rates(date_str, errors)
    bochk_hkd_raw = _bochk_to_raw_dict(bochk_rates)
    logger.info("[RE] BOCHK-HKD: %d 种货币", len(bochk_hkd_raw))

    bochk_usd_rates, upd_usd = _collect_bochk_usd_rates(date_str, errors)
    bochk_usd_raw = _bochk_usd_to_raw_dict(bochk_usd_rates)
    logger.info("[RE] BOCHK-USD: %d 个货币对", len(bochk_usd_raw))

    bochk_fx_rates, upd_fx = _collect_bochk_fx_rates(date_str, errors)
    bochk_fx_raw = _bochk_fx_to_raw_dict(bochk_fx_rates)
    logger.info("[RE] BOCHK-FX: %d 种货币", len(bochk_fx_raw))

    bochk_ratesheet_rates, upd_ratesheet = _collect_bochk_ratesheet(
        date_str, errors, save_path=save_ratesheet_pdf,
    )
    bochk_ratesheet_raw = _bochk_ratesheet_to_raw_dict(bochk_ratesheet_rates)
    logger.info("[RE] BOCHK-RATESHEET: %d 种货币", len(bochk_ratesheet_raw))

    bochk_update_times = {
        "HKD": upd_hkd, "USD": upd_usd, "FX": upd_fx,
        "RATESHEET": upd_ratesheet,
    }
    return (
        bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw,
        bochk_ratesheet_raw, bochk_update_times,
    )


def process_rate_export(
    date_str: str | None = None,
    mailbox: str | None = None,
    output_dir: str | None = None,
    send_error_notify: bool = True,
    capture_screenshots: bool = True,
    reuse_daily: bool = True,
    fis_force: bool = False,
    upload_fis: bool = True,
) -> dict:
    """从 BOCHK 获取汇率并按 TFISF Excel 公式计算自定义汇率，生成 xlsx 文件。

    本函数只处理外汇汇率（自定义汇率）；港元最优惠利率已拆到独立的
    baserate-update 命令，此处不抓取、不生成 base_rate 表。

    当日已经跑过一次时，默认复用当日快照中的自定义汇率与 BOCHK 截图：
    不再抓取 BOCHK，也不重复改写 Excel 文件（文件字节保持稳定，SMB
    「不重复上传」的大小判断才可靠）；只有当日快照不存在时才真正抓取。
    写入快照时会保留 baserate-update 记录的利率字段。

    Args:
        date_str: YYYYMMDD 格式日期，None 表示今天
        mailbox: 保留兼容，当前未使用
        output_dir: 输出目录，默认 ./temp
        send_error_notify: 出错时是否发送企业微信通知，默认 True
        capture_screenshots: 是否截图 BOCHK 牌价页面作为邮件附件，
            默认 True；截图失败只记录警告，不影响主流程
        reuse_daily: 是否复用当日快照（自定义汇率与截图），
            默认 True；False 则强制重新抓取 BOCHK 并重新生成文件
        fis_force: FIS 标准汇率上传到两个共享盘时是否覆盖同名文件，默认 False
        upload_fis: 是否生成并上传 FIS 标准汇率表到 FIS/MO 两个共享盘，
            默认 True；False 时完全跳过（只重发邮件场景）

    Returns:
        包含以下键的字典：
          - date_str: 日期字符串 YYYYMMDD
          - date_val: dt.date 日期对象
          - custom_path: 自定义汇率 xlsx 文件路径
          - fis_standard_fx_path: FIS 标准汇率(无 markup/markdown) 本地 xlsx 路径
          - fis_standard_fx_remote_paths: FIS 上传到的两个共享盘远端路径列表
          - fis_standard_fx_upload_errors: FIS 各共享盘独立上传错误列表
          - fis_standard_fx_rows: FIS 标准汇率行列表
          - ratesheet_pdf_path: BOCHK 汇率表 PDF 附件路径，缺失时为 None
          - custom_rows: 自定义汇率行列表
          - bochk_hkd_raw: BOCHK 港币原始汇率字典
          - bochk_usd_raw: BOCHK 美元原始汇率字典
          - bochk_fx_raw: BOCHK 现钞原始汇率字典
          - bochk_ratesheet_raw: BOCHK 非主要货币汇率表(PDF) 原始字典
          - bochk_update_times: 各牌价来源的资料更新时间
            {"HKD": ..., "USD": ..., "FX": ..., "RATESHEET": ...}
          - screenshots: BOCHK 页面截图列表，每项含 label / url / path /
            captured_at（截图时间 YYYY-MM-DD HH:MM）
          - errors: 错误信息列表
    """
    if date_str is None:
        date_str = dt.date.today().strftime("%Y%m%d")

    date_val = _date_from_yyyymmdd(date_str)
    yymmdd = _short_yymmdd(date_str)

    out_dir = Path(output_dir) if output_dir else Path.cwd() / "temp"
    out_dir.mkdir(parents=True, exist_ok=True)
    ratesheet_pdf_path = _ratesheet_pdf_path(out_dir, date_str)

    started_at = dt.datetime.now()
    logger.info(
        "[RE] 开始汇率整合导出, date=%s, 输出目录=%s, "
        "reuse_daily=%s, capture_screenshots=%s",
        date_str, out_dir, reuse_daily, capture_screenshots,
    )
    logger.debug(
        "[RE] RATE_PAIRS 白名单: %s",
        ", ".join(RATE_PAIRS) or "(未配置, 不限制)",
    )

    errors: list[str] = []

    # 当日已生成过（如已给 BOC_RECIEVER 发过）则复用，不再抓 BOCHK
    snapshot_path = _snapshot_path(out_dir, date_str)
    snapshot = _load_snapshot(snapshot_path, date_str) if reuse_daily else None
    # 各牌价来源的更新时间：三个 HTML 页为「資料更新於香港時間」，
    # 汇率表 PDF 为 Effective Date，用于声明数据时点
    bochk_update_times: dict[str, str] = {}

    if snapshot:
        custom_rows_raw = [
            dict(r) for r in snapshot.get("custom_rows") or []
            if isinstance(r, dict)
        ]
        bochk_hkd_raw = snapshot.get("bochk_hkd_raw") or {}
        bochk_usd_raw = snapshot.get("bochk_usd_raw") or {}
        bochk_fx_raw = snapshot.get("bochk_fx_raw") or {}
        bochk_ratesheet_raw = snapshot.get("bochk_ratesheet_raw") or {}
        bochk_update_times = snapshot.get("bochk_update_times") or {}
        logger.info(
            "[RE] 复用当日已有自定义汇率(date=%s, 快照 %s，生成于 %s)，"
            "跳过 BOCHK 抓取",
            date_str, snapshot_path.name, snapshot.get("created_at", "未知时间"),
        )
    else:
        (
            bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw,
            bochk_ratesheet_raw, bochk_update_times,
        ) = _fetch_bochk_raw_bundle(date_str, errors, ratesheet_pdf_path)

        custom_rows_raw = _compute_custom_rows(
            bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw, bochk_ratesheet_raw,
        )

    # BOCHK 页面截图（作为邮件附件，供人工核对当时页面数字）
    # 紧跟汇率抓取执行，保证截图与正文汇率取自同一时间点，
    # 且不再拖到发邮件前才补截；当日已截过的页面直接复用，只对缺失的补截图
    screenshots: list[dict] = []
    if capture_screenshots:
        screenshots = resolve_rate_page_shots(
            date_str, out_dir, allow_reuse=reuse_daily,
        )
        logger.info(
            "[RE] BOCHK 页面截图: %d 张 (%s)",
            len(screenshots),
            ", ".join(s["path"].name for s in screenshots) or "(无)",
        )
    else:
        logger.info("[RE] 已禁用页面截图")

    # 复用当日快照时，PDF 附件文件可能被清理；只补抓 PDF 并核对牌价，
    # 与快照不一致则记错，不拿旧表格配新附件发送。
    if not ratesheet_pdf_path.exists():
        if snapshot and bochk_ratesheet_raw:
            logger.info(
                "[RE] 当日汇率表 PDF 附件缺失，仅补抓 PDF: %s",
                ratesheet_pdf_path.name,
            )
            fresh_rates, _ = _collect_bochk_ratesheet(
                date_str, errors, save_path=ratesheet_pdf_path,
            )
            fresh_raw = _bochk_ratesheet_to_raw_dict(fresh_rates)
            for ccy, val in bochk_ratesheet_raw.items():
                fresh_bid = fresh_raw.get(ccy, {}).get("bid")
                if fresh_bid != val["bid"]:
                    errors.append(
                        "BOCHK-RATESHEET: 补抓的 PDF 汇率与当日快照不一致 "
                        f"({ccy}: {fresh_bid} vs {val['bid']})"
                    )
        else:
            logger.info("[RE] 本次未取到汇率表 PDF 原件，邮件将不附该文件")

    custom_rows = _filter_rows(custom_rows_raw)
    custom_rows = _sort_rows(custom_rows)

    missing = _missing_pairs(custom_rows)
    if missing:
        msg = (
            "RATE_PAIRS 中配置的币对未取到数据: " + ", ".join(missing) +
            "（BOCHK 电汇/美元/现钞牌价及非主要货币汇率表 PDF 均无该币对）"
        )
        errors.append(msg)
        logger.warning("[RE] %s", msg)

    # 先生成无 markup / markdown 的 FIS 标准汇率表，保存到 temp 并上传到
    # FIS 与 MO 两个共享盘，不随邮件发送；--resend-mail 时完全跳过
    fis_remote_paths: list[str] = []
    fis_upload_errors: list[str] = []
    fis_path: Path | None = None
    fis_rows: list[dict] = []
    if upload_fis:
        fis_rows = _compute_fis_standard_rows(
            bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw, bochk_ratesheet_raw,
        )
        fis_path = out_dir / f"FIS_Standard_FX_{date_str}.xlsx"
        if snapshot and fis_path.exists():
            logger.info("[RE] 复用 FIS 标准汇率文件: %s (%d 行)", fis_path.name, len(fis_rows))
        else:
            _write_fis_standard_xlsx(fis_rows, fis_path)
            logger.info("[RE] 生成 FIS 标准汇率(无 markup/markdown): %s (%d 行)", fis_path.name, len(fis_rows))

        # 两个共享盘各自独立处理：一个失败不影响另一个，也不阻断主流程
        try:
            from smb_upload import upload_fis_bytes

            upload_result = upload_fis_bytes(
                fis_path.read_bytes(), fis_path.name, force=fis_force,
            )
            fis_remote_paths = upload_result["paths"]
            fis_upload_errors = upload_result["errors"]
            logger.info(
                "[RE] FIS 标准汇率上传共享盘(%d 行): 成功/跳过 %d 个, 失败 %d 个: %s",
                len(fis_rows), len(fis_remote_paths), len(fis_upload_errors),
                ", ".join(fis_remote_paths) or "(无)",
            )
            for idx, e in enumerate(fis_upload_errors, start=1):
                logger.error("[RE] FIS 上传错误 %d/%d: %s", idx, len(fis_upload_errors), e)
        except Exception as exc:
            msg = f"FIS 标准汇率上传共享盘失败: {type(exc).__name__}: {exc}"
            fis_upload_errors.append(msg)
            logger.error("[RE] %s", msg)
    else:
        logger.info("[RE] 跳过 FIS 标准汇率生成与上传（仅重发邮件）")

    custom_path = out_dir / f"自定义汇率{yymmdd}.xlsx"
    if snapshot:
        # 复用快照时保留当日已生成的文件；文件缺失时才按快照数据重建
        logger.info("[RE] 复用自定义汇率文件: %s (%d 行)", custom_path, len(custom_rows))
    if not snapshot or not custom_path.exists():
        _write_xlsx(custom_rows, custom_path, date_val)
        logger.info("[RE] 生成自定义汇率: %s (%d 行)", custom_path, len(custom_rows))

    if not snapshot:
        _save_snapshot(
            snapshot_path, date_str, custom_rows,
            bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw,
            bochk_update_times,
            bochk_ratesheet_raw=bochk_ratesheet_raw,
        )

    all_errors = list(errors) + [f"FIS 上传: {e}" for e in fis_upload_errors]
    if all_errors and send_error_notify:
        error_lines = [f"【汇率导出异常 {date_str}】"]
        for e in all_errors:
            error_lines.append(f"  - {e}")
        try:
            send_error("\n".join(error_lines))
        except Exception as exc:
            logger.error("[RE] 企业微信错误通知发送失败: %s", exc)

    elapsed = (dt.datetime.now() - started_at).total_seconds()
    if all_errors:
        logger.error("[RE] 汇率整合导出完成(有异常): 错误 %d 条", len(all_errors))
        for idx, e in enumerate(all_errors, start=1):
            logger.error("[RE] 错误 %d/%d: %s", idx, len(all_errors), e)
    else:
        logger.info("[RE] 汇率整合导出完成，本次无数据异常")
    logger.info(
        "[RE] 汇总: 自定义 %d 行, 截图 %d 张, 耗时 %.1fs",
        len(custom_rows), len(screenshots), elapsed,
    )

    return {
        "date_str": date_str,
        "date_val": date_val,
        "custom_path": custom_path,
        "fis_standard_fx_path": fis_path,
        "fis_standard_fx_remote_paths": fis_remote_paths,
        "fis_standard_fx_upload_errors": fis_upload_errors,
        "fis_standard_fx_rows": fis_rows,
        "ratesheet_pdf_path": (
            ratesheet_pdf_path if ratesheet_pdf_path.exists() else None
        ),
        "custom_rows": custom_rows,
        "bochk_hkd_raw": bochk_hkd_raw,
        "bochk_usd_raw": bochk_usd_raw,
        "bochk_fx_raw": bochk_fx_raw,
        "bochk_ratesheet_raw": bochk_ratesheet_raw,
        "bochk_update_times": bochk_update_times,
        "screenshots": screenshots,
        "errors": errors,
    }


def generate_fis_standard_fx_only(
    date_str: str | None = None,
    send_error_notify: bool = True,
    force: bool = False,
    fresh: bool = False,
    output_dir: str | None = None,
) -> dict:
    """从当日快照的 BOCHK 原始牌价生成 FIS_Standard_FX_<YYYYMMDD>.xlsx 到共享盘。

    默认（fresh=False）不抓 BOCHK，直接从 temp/custom_snapshot_<YYYYMMDD>.json
    读取四类原始牌价，在内存中按模板生成表格并上传两个 SMB（远端均为
    <目录>/<文件名>）：FIS 专用（后缀 _FIS 配置）与默认 SMB（与 HKEx 印花税
    汇率 FXRATE 同路径）。快照不存在或缺少原始牌价时报错，不回退抓取、不上传。

    fresh=True 才去 BOCHK 抓取四类原始牌价，并把 raw 写回当日快照供后续默认
    运行复用。文件内容始终在内存中生成，不落本地 FIS xlsx，不写自定义汇率表 /
    截图 / PDF 原件，不发邮件。两个共享盘各自独立处理：已存在同名文件即跳过
    （除非 force），一个失败不影响另一个；有关键数据异常时不上传，交给调用方
    以退出码 1 结束。

    Args:
        date_str: YYYYMMDD 格式日期，None 表示今天
        send_error_notify: 出错时是否发送企业微信通知，默认 True
        force: True 时覆盖共享盘同名文件
        fresh: True 时才抓 BOCHK 并写回快照；默认从当日快照读取 raw
        output_dir: 快照输出目录，默认 ./temp

    Returns:
        含 fis_standard_fx_path（成功/跳过的远端路径列表）/ fis_standard_fx_rows
        / errors（数据异常或各目标独立上传错误）的字典；数据异常时
        fis_standard_fx_path 为 None
    """
    if date_str is None:
        date_str = dt.date.today().strftime("%Y%m%d")

    logger.info(
        "[RE] 单独生成 FIS 标准汇率到共享盘, date=%s, fresh=%s", date_str, fresh,
    )

    errors: list[str] = []
    out_dir = Path(output_dir) if output_dir else Path.cwd() / "temp"

    if fresh:
        (
            bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw,
            bochk_ratesheet_raw, bochk_update_times,
        ) = _fetch_bochk_raw_bundle(date_str, errors)
    else:
        try:
            (
                bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw,
                bochk_ratesheet_raw, bochk_update_times,
            ) = _load_raw_bundle_from_snapshot(out_dir, date_str)
        except RuntimeError as exc:
            _notify_fis_error(date_str, [str(exc)], send_error_notify)
            return {
                "fis_standard_fx_path": None,
                "fis_standard_fx_rows": [],
                "errors": [str(exc)],
            }
        logger.info(
            "[RE] 从当日快照读取原始牌价: %s",
            _snapshot_path(out_dir, date_str).name,
        )

    fis_rows = _compute_fis_standard_rows(
        bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw, bochk_ratesheet_raw,
    )
    missing = _missing_pairs([
        r for r in fis_rows if r["direction"] == "forward"
    ])
    if missing:
        msg = (
            "RATE_PAIRS 中配置的币对未取到数据: " + ", ".join(missing) +
            "（BOCHK 电汇/美元/现钞牌价及非主要货币汇率表 PDF 均无该币对）"
        )
        errors.append(msg)
        logger.warning("[RE] %s", msg)

    if errors:
        _notify_fis_error(date_str, errors, send_error_notify)
        return {
            "fis_standard_fx_path": None,
            "fis_standard_fx_rows": fis_rows,
            "errors": errors,
        }

    if fresh:
        _save_raw_bundle_to_snapshot(
            out_dir, date_str, bochk_hkd_raw, bochk_usd_raw,
            bochk_fx_raw, bochk_ratesheet_raw, bochk_update_times,
        )

    from smb_upload import upload_fis_bytes

    filename = f"FIS_Standard_FX_{date_str}.xlsx"
    content = _build_fis_standard_xlsx_bytes(fis_rows)
    upload_result = upload_fis_bytes(content, filename, force=force)
    remote_paths = upload_result["paths"]
    upload_errors = upload_result["errors"]
    logger.info(
        "[RE] FIS 标准汇率上传共享盘完成(%d 行): 成功/跳过 %d 个, 失败 %d 个: %s",
        len(fis_rows), len(remote_paths), len(upload_errors),
        ", ".join(remote_paths) or "(无)",
    )
    if upload_errors:
        for idx, e in enumerate(upload_errors, start=1):
            logger.error("[RE] FIS 上传错误 %d/%d: %s", idx, len(upload_errors), e)
        if send_error_notify:
            error_lines = [f"【FIS 标准汇率上传异常 {date_str}】"]
            error_lines += [f"  - {e}" for e in upload_errors]
            try:
                send_error("\n".join(error_lines))
            except Exception as exc:
                logger.error("[RE] 企业微信错误通知发送失败: %s", exc)
    return {
        "fis_standard_fx_path": remote_paths,
        "fis_standard_fx_rows": fis_rows,
        "errors": upload_errors,
    }


# ---------------------------------------------------------------------------
# 仅更新港元最优惠利率（独立命令使用）
# ---------------------------------------------------------------------------

def _record_prime_in_snapshot(
    out_dir: Path,
    date_str: str,
    prime_rate_data: dict,
) -> None:
    """把港元最优惠利率合并写入当日快照，保留快照中已有的其他字段。

    当日快照已存在且有效时只覆盖 prime_rate_data，不清空自定义汇率等
    字段；快照不存在或损坏时新建一个最小快照（custom_rows
    为空，主流程复用时会判定为无效并重新抓取，不影响正常流程）。
    这样后续日期比较历史利率时能读到本次结果。

    Args:
        out_dir: 快照所在目录
        date_str: 目标日期 YYYYMMDD
        prime_rate_data: fetch_bochk_prime_rate 的返回字典
    """
    snapshot_path = _snapshot_path(out_dir, date_str)
    payload: dict = {}
    if snapshot_path.exists():
        try:
            loaded = json.loads(snapshot_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict) and loaded.get("date_str") == date_str:
                payload = loaded
        except Exception as exc:
            logger.warning(
                "[RE] 当日快照读取失败，将重建仅含利率的快照: %s", exc,
            )
    if not payload:
        payload = {
            "date_str": date_str,
            "created_at": dt.datetime.now().isoformat(timespec="seconds"),
            "custom_rows": [],
            "bochk_hkd_raw": {},
            "bochk_usd_raw": {},
            "bochk_fx_raw": {},
            "bochk_update_times": {},
        }
    payload["prime_rate_data"] = prime_rate_data or {}
    try:
        snapshot_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        logger.info("[RE] 港元最优惠利率已写入当日快照: %s", snapshot_path.name)
    except Exception as exc:
        logger.warning("[RE] 写入当日快照失败(不影响本次上传): %s", exc)


def update_base_rate_only(
    date_str: str | None = None,
    output_dir: str | None = None,
    force: bool = False,
    write: bool = True,
) -> dict:
    """只抓取港元最优惠利率，与历史比较，按需生成 base_rate xlsx。

    不抓 BOCHK 牌价，不截图、不发邮件、不发 webhook，供独立命令
    「更新利率 + 上传共享 + 完成通知」使用。每次都重新抓取利率（不复用
    当日快照的利率），并把抓到的利率合并写入当日快照供后续日期比较。

    Args:
        date_str: YYYYMMDD 格式日期，None 表示今天
        output_dir: 输出目录，默认 ./temp
        force: True 时即使利率无变化也生成 base_rate 文件
        write: False 时只抓取并比较利率，不生成 xlsx、不写当日快照。供
            「当日已跑过、只需删除 SFTP 当日文件」分支使用，避免产生
            「生成 base_rate」「写入快照」这类与实际删除动作矛盾的日志。
            历史利率只取日期早于 date_str 的快照，跳过当日快照的写入
            不影响 current_rate / previous_rate 的比较结果。

    Returns:
        字典，包含 date_str / date_val / base_rate_path / base_rate_changed /
        prime_rate_data / current_rate / previous_rate / errors
    """
    if date_str is None:
        date_str = dt.date.today().strftime("%Y%m%d")

    date_val = _date_from_yyyymmdd(date_str)
    yymmdd = _short_yymmdd(date_str)
    out_dir = Path(output_dir) if output_dir else Path.cwd() / "temp"
    out_dir.mkdir(parents=True, exist_ok=True)

    started_at = dt.datetime.now()
    errors: list[str] = []
    logger.info("[RE] 开始单独更新港元最优惠利率: date=%s, force=%s", date_str, force)

    prime_rate_data = _collect_bochk_prime_rate(errors)

    base_rate_path: Path | None = None
    base_rate_changed = False
    current_rate: float | None = None
    previous_rate: float | None = None

    if prime_rate_data:
        current_rate = _to_float(prime_rate_data.get("rate_percent"))
        previous_rate = _last_recorded_prime_rate(out_dir, date_str)
        actual_change = (
            previous_rate is None
            or round(current_rate, 6) != round(previous_rate, 6)
        )
        base_rate_changed = force or actual_change
        if write:
            if base_rate_changed:
                base_rate_path = out_dir / f"base_rate{yymmdd}.xlsx"
                _write_base_rate_xlsx(prime_rate_data, base_rate_path)
                if actual_change:
                    prev_text = (
                        f"{previous_rate:.5f}%"
                        if previous_rate is not None else "无记录"
                    )
                    reason = f"上次 {prev_text} -> 本次 {current_rate:.5f}%"
                else:
                    reason = f"强制生成，利率未变化 ({current_rate:.5f}%)"
                logger.info("[RE] 港元最优惠利率%s，生成: %s", reason, base_rate_path)
            else:
                logger.info(
                    "[RE] 港元最优惠利率与上次一致 (%.5f%%)，不生成 base_rate 文件",
                    current_rate,
                )

            # 记录本次利率到当日快照，供后续日期历史比较（合并，不覆盖其他字段）
            _record_prime_in_snapshot(out_dir, date_str, prime_rate_data)
        else:
            # 当日已跑过、本次只清理 SFTP：只读取利率用于播报，绝不落地文件
            logger.info(
                "[RE] 当日已跑过，仅检查利率，不生成 base_rate 文件、不写快照 "
                "(当前 %.5f%%，上次 %s)",
                current_rate,
                f"{previous_rate:.5f}%" if previous_rate is not None else "无",
            )
    else:
        logger.warning("[RE] 未获取到港元最优惠利率，不生成 base_rate 文件")

    elapsed = (dt.datetime.now() - started_at).total_seconds()
    if not write:
        action = "仅检查(不生成不写快照)"
    elif base_rate_path:
        action = f"生成文件={base_rate_path.name}"
    else:
        action = "生成文件=否"
    logger.info(
        "[RE] 单独更新利率完成: 当前 %s, 上次 %s, %s, 耗时 %.1fs",
        f"{current_rate:.5f}%" if current_rate is not None else "无",
        f"{previous_rate:.5f}%" if previous_rate is not None else "无",
        action,
        elapsed,
    )

    return {
        "date_str": date_str,
        "date_val": date_val,
        "base_rate_path": base_rate_path,
        "base_rate_changed": base_rate_changed,
        "prime_rate_data": prime_rate_data,
        "current_rate": current_rate,
        "previous_rate": previous_rate,
        "errors": errors,
    }
