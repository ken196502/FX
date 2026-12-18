"""
web_rates.py - 从网站抓取银行汇率
=================================

数据来源：
  1. BOCHK 中銀香港「各類貨幣兌港元電匯牌價」
     https://www.bochk.com/tc/investment/rates/hkdrates.html
     — iframe 加载，含各币种兑港元的电汇买入/卖出价。

  2. BOCHK 中銀香港「各類貨幣兌港元現鈔牌價」
     https://www.bochk.com/tc/investment/rates/fxrates.html
     — iframe 加载，含各币种兑港元的现钞买入/卖出价。

  3. BOCHK 中銀香港「港元最優惠利率」
     https://www.bochk.com/en/investment/rates/hkprime.html
     — iframe 加载，含港元最优惠利率（如 5.00000%）与资料更新时间。

  4. BOCHK 中銀香港「非主要貨幣兌美元匯率表」
     https://www.bochk.com/dam/rmbservice/Ratesheet_ENG.pdf
     — PDF，列示 1 USD 可兑换的各非主要货币数量（如 KRW South Korean Won），
       含当日 Effective Date。
"""

from __future__ import annotations

import datetime as dt
import re
from io import BytesIO
from pathlib import Path

import requests
from pypdf import PdfReader

from log_setup import get_logger

logger = get_logger(__name__)


# ---------------------------------------------------------------------------
# 通用配置
# ---------------------------------------------------------------------------

_TIMEOUT = 30
_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
}

BOCHK_HKDRATES_IFRAME = (
    "https://www.bochk.com/whk/rates/exchangeRatesHKD/"
    "exchangeRatesHKD-input.action?lang=hk"
)
BOCHK_FXRATES_IFRAME = (
    "https://www.bochk.com/whk/rates/exchangeRatesForCurrency/"
    "exchangeRatesForCurrency-input.action?lang=hk"
)
BOCHK_USDRATES_IFRAME = (
    "https://www.bochk.com/whk/rates/exchangeRatesUSD/"
    "exchangeRatesUSD-input.action?lang=hk"
)

# 面向用户的页面 URL（用于邮件正文展示来源链接）
BOCHK_HKDRATES_PAGE = "https://www.bochk.com/tc/investment/rates/hkdrates.html"
BOCHK_USDRATES_PAGE = "https://www.bochk.com/tc/investment/rates/usdrates.html"
BOCHK_FXRATES_PAGE = "https://www.bochk.com/tc/investment/rates/fxrates.html"
BOCHK_HKPRIME_PAGE = "https://www.bochk.com/en/investment/rates/hkprime.html"
BOCHK_RATESHEET_PDF = "https://www.bochk.com/dam/rmbservice/Ratesheet_ENG.pdf"
BOCHK_HKPRIME_IFRAME = (
    "https://www.bochk.com/whk/rates/hkDollarPrimeRate/"
    "hkDollarPrimeRate-enquiry.action?lang=en"
)


def _http_get(url: str, headers: dict | None = None, timeout: int = _TIMEOUT):
    """发送 GET 请求并统一记录日志。

    请求异常、非 2xx 响应都会先记日志（含响应片段）再抛出，
    便于事后从日志里判断是网络问题还是页面结构变化。

    Args:
        url: 请求地址
        headers: 请求头，None 时用默认 _HEADERS
        timeout: 超时秒数

    Returns:
        requests.Response 对象
    """
    logger.debug("[HTTP] GET %s", url)
    try:
        resp = requests.get(url, headers=headers or _HEADERS, timeout=timeout)
    except Exception as exc:
        logger.error("[HTTP] 请求失败 %s (%s: %s)", url, type(exc).__name__, exc)
        raise
    logger.debug(
        "[HTTP] %s -> HTTP %s, %d 字节",
        url, resp.status_code, len(resp.content or b""),
    )
    if not resp.ok:
        logger.error(
            "[HTTP] 非 2xx 响应 %s -> %s, 响应片段: %s",
            url, resp.status_code, (resp.text or "")[:300],
        )
        resp.raise_for_status()
    return resp


# ---------------------------------------------------------------------------
# BOCHK 中銀香港 — 港币电汇牌价 / 现钞牌价
# ---------------------------------------------------------------------------

# 匹配 <tr> 中的三个 <td> 内容
_BOCHK_TD_RE = re.compile(
    r'<td[^>]*>(.*?)</td>',
    re.DOTALL,
)

# 匹配表格中的数字（含小数）
_NUMBER_RE = re.compile(r'[\d.,]+')


def fetch_bochk_hkdrates() -> dict:
    """抓取 BOCHK 各類貨幣兌港元電匯牌價。

    通过 iframe URL 直接获取 HTML，解析 table 中的
    货币名称、客户卖出价、客户买入价。

    Returns:
        包含以下键的字典：
          - rates: 汇率列表，每项含 currency / sell / buy
          - update_time: 资料更新时间字符串
    """
    logger.info("[BOCHK-HKD] 抓取港币电汇牌价")
    html = _fetch_bochk_iframe(BOCHK_HKDRATES_IFRAME)
    rates, update_time = _parse_bochk_rates_table(html)
    logger.info(
        "[BOCHK-HKD] 抓取完成: %d 条牌价, 资料更新时间=%s",
        len(rates), update_time or "(未获取到)",
    )
    return {"rates": rates, "update_time": update_time}


def fetch_bochk_fxrates() -> dict:
    """抓取 BOCHK 各類貨幣兌港元現鈔牌價。

    Returns:
        包含以下键的字典：
          - rates: 汇率列表，每项含 currency / sell / buy
          - update_time: 资料更新时间字符串
    """
    logger.info("[BOCHK-FX] 抓取港币现钞牌价")
    html = _fetch_bochk_iframe(BOCHK_FXRATES_IFRAME)
    rates, update_time = _parse_bochk_rates_table(html)
    logger.info(
        "[BOCHK-FX] 抓取完成: %d 条牌价, 资料更新时间=%s",
        len(rates), update_time or "(未获取到)",
    )
    return {"rates": rates, "update_time": update_time}


def fetch_bochk_usdrates() -> dict:
    """抓取 BOCHK 各類貨幣兌美元電匯牌價。

    页面提供各币种兑美元的汇率，货币名格式为 "美元/人民幣"、
    "美元/港元" 等，部分为反向如 "澳元/美元"、"英鎊/美元"。

    Returns:
        包含以下键的字典：
          - rates: 汇率列表，每项含 currency / sell / buy
          - update_time: 资料更新时间字符串
    """
    logger.info("[BOCHK-USD] 抓取美元电汇牌价")
    html = _fetch_bochk_iframe(
        BOCHK_USDRATES_IFRAME,
        referer=BOCHK_USDRATES_PAGE,
    )
    rates, update_time = _parse_bochk_rates_table(html)
    logger.info(
        "[BOCHK-USD] 抓取完成: %d 条牌价, 资料更新时间=%s",
        len(rates), update_time or "(未获取到)",
    )
    return {"rates": rates, "update_time": update_time}


# PDF 中「Effective Date : 18 December, 2026 from 9am to 5pm」
_RATESHEET_DATE_RE = re.compile(
    r"Effective Date\s*[：:]\s*(\d{1,2}\s+[A-Za-z]+\s*,?\s*\d{4})",
    re.IGNORECASE,
)
# pypdf layout 模式下每行形如：
#   KRW  South Korean Won   1314.15   ZMW  Zambian Kwacha   21.14
_RATESHEET_ROW_RE = re.compile(
    r"\b([A-Z]{3})\s+([A-Za-z][A-Za-z .&'\-]*?)\s{2,}([0-9][0-9,]*(?:\.[0-9]+)?)\b",
)


def fetch_bochk_ratesheet(save_path: str | Path | None = None) -> dict:
    """抓取 BOCHK「非主要货币兑美元汇率表」PDF 并解析全部币种。

    汇率口径：PDF 明确说明 1 USD 对应若干单位的非主要货币，
    因此 Sell 即 1 USD 可兑换的目标货币数量（如 KRW 1314.15）。

    Args:
        save_path: 可选，解析成功后把 PDF 原件写到该路径，供邮件作为附件

    Returns:
        包含以下键的字典：
          - rates: 列表，每项含 currency(3 位 ISO 代码) / name / sell
          - update_time: PDF 上的生效日期，格式 YYYY/MM/DD
          - pdf_url: PDF 地址
          - pdf_path: 保存的 PDF 本地路径，未指定 save_path 时为空字符串

    Raises:
        RuntimeError: 下载内容不是 PDF、PDF 无文本、生效日期或
            汇率行无法解析（页面版式变化时不静默兜底）
    """
    logger.info("[BOCHK-RATESHEET] 抓取非主要货币汇率 PDF: %s", BOCHK_RATESHEET_PDF)
    resp = _http_get(
        BOCHK_RATESHEET_PDF,
        headers={**_HEADERS, "Referer": BOCHK_HKDRATES_PAGE},
    )
    if not resp.content or not resp.content.lstrip()[:5] == b"%PDF-":
        raise RuntimeError(
            "BOCHK 非主要货币汇率表: 下载内容不是 PDF "
            f"(Content-Type={resp.headers.get('Content-Type', '')!r})"
        )

    reader = PdfReader(BytesIO(resp.content))
    if not reader.pages:
        raise RuntimeError("BOCHK 非主要货币汇率表: PDF 无页面")
    text = "\n".join(
        page.extract_text(extraction_mode="layout") or "" for page in reader.pages
    )
    if not text.strip():
        raise RuntimeError("BOCHK 非主要货币汇率表: PDF 无可提取文本")

    date_match = _RATESHEET_DATE_RE.search(text)
    if not date_match:
        raise RuntimeError("BOCHK 非主要货币汇率表: 未找到 Effective Date")
    effective_raw = date_match.group(1).replace(",", "").strip()
    try:
        effective = dt.datetime.strptime(effective_raw, "%d %B %Y").date()
    except ValueError as exc:
        raise RuntimeError(
            f"BOCHK 非主要货币汇率表: 生效日期无法解析 ({effective_raw!r})"
        ) from exc

    rates: list[dict] = []
    seen: set[str] = set()
    for code, name, sell_str in _RATESHEET_ROW_RE.findall(text):
        code = code.upper()
        if code in seen:
            continue
        seen.add(code)
        rates.append({
            "currency": code,
            "name": name.strip(),
            "sell": float(sell_str.replace(",", "")),
        })
    if not rates:
        raise RuntimeError("BOCHK 非主要货币汇率表: PDF 中未解析到任何汇率行")

    update_time = effective.strftime("%Y/%m/%d")
    pdf_path = ""
    if save_path is not None:
        pdf_file = Path(save_path)
        pdf_file.write_bytes(resp.content)
        pdf_path = str(pdf_file)
        logger.info("[BOCHK-RATESHEET] PDF 原件已保存: %s", pdf_path)
    logger.info(
        "[BOCHK-RATESHEET] 抓取完成: %d 条牌价, 生效日期=%s",
        len(rates), update_time,
    )
    return {
        "rates": rates,
        "update_time": update_time,
        "pdf_url": BOCHK_RATESHEET_PDF,
        "pdf_path": pdf_path,
    }


# 港元最优惠利率 iframe 页面结构：#   <tr class="best-rate">
#     <td>中銀香港的港元最優惠利率：</td>
#     <td>5.00000<span>%</span></td>
#   </tr>
#   資料更新於香港時間： 2026/11/20 14:00:02
_PRIME_RATE_BLOCK_RE = re.compile(
    r'<tr[^>]*class="[^"]*best-rate[^"]*"[^>]*>(.*?)</tr>',
    re.DOTALL | re.IGNORECASE,
)
_PRIME_RATE_VALUE_RE = re.compile(
    r'(\d+(?:\.\d+)?)\s*<span[^>]*>\s*%\s*</span>',
    re.IGNORECASE,
)
_PRIME_UPDATE_RE = re.compile(
    r'(?:資料更新於香港時間|Information last updated at HK Time)'
    r'\s*[：:]\s*([\d/\s:]+)',
    re.IGNORECASE,
)


def fetch_bochk_prime_rate() -> dict:
    """抓取 BOCHK「港元最優惠利率」页面，返回利率百分比与资料更新时间。

    页面数据位于 iframe 中，iframe HTML 由父页面 hkprime.html 加载。

    Returns:
        字典含 rate_percent (float, 如 5.0 代表 5%) 与 update_time

    Raises:
        RuntimeError: 页面结构变化导致利率值无法解析，或利率数值异常
    """
    logger.info("[BOCHK-PRIME] 抓取港元最优惠利率")
    html = _fetch_bochk_iframe(
        BOCHK_HKPRIME_IFRAME,
        referer=BOCHK_HKPRIME_PAGE,
    )
    block = _PRIME_RATE_BLOCK_RE.search(html)
    if not block:
        raise RuntimeError(
            "BOCHK 港元最优惠利率: 页面未找到 best-rate 行（页面结构可能已变化）"
        )
    value = _PRIME_RATE_VALUE_RE.search(block.group(1))
    if not value:
        raise RuntimeError(
            "BOCHK 港元最优惠利率: best-rate 行中未找到百分比数值: "
            + _clean_html_text(block.group(1))[:200]
        )
    rate_percent = float(value.group(1))
    if rate_percent <= 0:
        raise RuntimeError(
            f"BOCHK 港元最优惠利率: 利率数值异常 ({rate_percent})"
        )

    update_time = ""
    upd = _PRIME_UPDATE_RE.search(html)
    if upd:
        update_time = _clean_html_text(upd.group(1)).strip()
    else:
        logger.warning("[BOCHK-PRIME] 未匹配到资料更新时间（不影响利率取值）")

    logger.info(
        "[BOCHK-PRIME] 抓取完成: %.5f%%, 资料更新时间=%s",
        rate_percent, update_time or "(未获取到)",
    )
    return {"rate_percent": rate_percent, "update_time": update_time}


def _fetch_bochk_iframe(url: str, referer: str = "") -> str:
    """获取 BOCHK iframe 页面 HTML 内容。

    Args:
        url: iframe 的 URL
        referer: Referer 页面 URL，默认用 HKD 牌价页

    Returns:
        HTML 文本
    """
    headers = {
        **_HEADERS,
        "Referer": referer or BOCHK_HKDRATES_PAGE,
    }
    resp = _http_get(url, headers=headers)
    resp.encoding = "utf-8"
    return resp.text


def _parse_bochk_rates_table(html: str) -> tuple[list[dict], str]:
    """解析 BOCHK 汇率表格 HTML。

    表格结构：
      <table class="form_table import-data second-right">
        <tr><th>貨幣</th><th>客戶賣出</th><th>客戶買入</th></tr>
        <tr><td>人民幣(在岸)</td><td>1.162780</td><td>1.175420</td></tr>
        ...
      </table>
      <table class="form_table">
        <tr><td><b>資料更新於香港時間： 2026/09/29 13:42:59</b></td></tr>
      </table>

    Args:
        html: iframe 页面的 HTML 文本

    Returns:
        (汇率列表, 更新时间字符串)
        汇率列表每项含 currency / sell / buy
    """
    rates: list[dict] = []
    update_time = ""
    skipped = 0

    # 提取更新时间
    time_match = re.search(
        r'資料更新於香港時間[：:]\s*([\d/ :]+)',
        html,
    )
    if time_match:
        update_time = time_match.group(1).strip()
    else:
        logger.debug("[BOCHK] 未匹配到「資料更新於香港時間」字段")

    # 找到 form_table import-data 表格区域
    # 按 <tr> 分割，找到含三个 <td> 且后两个为数字的行
    tr_re = re.compile(r'<tr[^>]*>(.*?)</tr>', re.DOTALL)
    for tr_match in tr_re.finditer(html):
        tr_content = tr_match.group(1)
        tds = _BOCHK_TD_RE.findall(tr_content)
        if len(tds) < 3:
            continue

        currency = _clean_html_text(tds[0])
        sell_str = _clean_html_text(tds[1])
        buy_str = _clean_html_text(tds[2])

        # 跳过表头行
        if "貨幣" in currency or "客户" in sell_str or "客戶" in sell_str:
            continue

        # 跳过空行
        if not currency:
            continue

        sell = _extract_number(sell_str)
        buy = _extract_number(buy_str)

        if sell is None and buy is None:
            skipped += 1
            logger.debug(
                "[BOCHK] 跳过无汇率数字的行: %s (卖出=%r, 买入=%r)",
                currency, sell_str, buy_str,
            )
            continue

        rates.append({
            "currency": currency,
            "sell": sell,
            "buy": buy,
        })

    logger.debug(
        "[BOCHK] 表格解析完成: %d 条有效, %d 行被跳过, 更新时间=%s",
        len(rates), skipped, update_time or "(无)",
    )
    return rates, update_time


def _clean_html_text(text: str) -> str:
    """清理 HTML 标签和多余空白。

    Args:
        text: 含 HTML 标签的原始文本

    Returns:
        清理后的纯文本
    """
    # 去掉所有 HTML 标签
    cleaned = re.sub(r'<[^>]+>', '', text)
    # 替换 &nbsp; 和多余空白
    cleaned = cleaned.replace('\xa0', ' ')
    cleaned = re.sub(r'\s+', ' ', cleaned).strip()
    return cleaned


def _extract_number(text: str) -> float | None:
    """从文本中提取第一个数字（支持小数和千分位逗号）。

    Args:
        text: 可能含数字的文本

    Returns:
        float 或 None
    """
    m = _NUMBER_RE.search(text)
    if not m:
        return None
    num_str = m.group().replace(',', '')
    return float(num_str)


# ---------------------------------------------------------------------------
# 输出
# ---------------------------------------------------------------------------

def _print_bochk(title: str, data: dict) -> None:
    """打印 BOCHK 汇率结果。"""
    rates = data.get("rates", [])
    update_time = data.get("update_time", "")

    print(f"\n[{title}]")
    if update_time:
        print(f"  资料更新于香港时间: {update_time}")
    if not rates:
        print("  未获取到汇率数据")
        return

    print(f"  共 {len(rates)} 种货币:")
    for r in rates:
        sell = f"{r['sell']:.6f}" if r['sell'] is not None else "N/A"
        buy = f"{r['buy']:.6f}" if r['buy'] is not None else "N/A"
        print(f"    {r['currency']}: 客户卖出={sell}, 客户买入={buy}")


def _print_bochk_ratesheet(data: dict) -> None:
    """打印 BOCHK 非主要货币汇率表结果（1 USD = X 目标货币）。"""
    print("\n[BOCHK 非主要货币汇率表(PDF) — 1 USD 兑目标货币]")
    print(f"  来源: {data.get('pdf_url', '')}")
    print(f"  生效日期: {data.get('update_time', '')}")
    rates = data.get("rates", [])
    print(f"  共 {len(rates)} 种货币:")
    for r in rates:
        print(f"    {r['currency']} {r['name']}: {r['sell']:.6f}")


# ---------------------------------------------------------------------------
# 主入口
# ---------------------------------------------------------------------------

def process_web_rates(
    date_str: str | None = None,
    output_dir: str | None = None,
) -> None:
    """抓取 BOCHK 银行汇率并打印。

    依次抓取：
      1. BOCHK 港币电汇牌价
      2. BOCHK 港币现钞牌价
      3. BOCHK 非主要货币兑美元汇率表（PDF）

    如指定 output_dir，同时将结果保存为文本文件。

    Args:
        date_str: YYYYMMDD 格式日期，None 表示今天（仅用于输出文件名）
        output_dir: 输出目录，None 则不保存文件
    """
    if date_str is None:
        date_str = dt.date.today().strftime("%Y%m%d")

    started_at = dt.datetime.now()
    logger.info("[WEB] 开始抓取汇率, date=%s", date_str)

    # 1. BOCHK 港币电汇牌价
    bochk_hkd = fetch_bochk_hkdrates()
    _print_bochk("BOCHK 港币电汇牌价", bochk_hkd)

    # 2. BOCHK 港币现钞牌价
    bochk_fx = fetch_bochk_fxrates()
    _print_bochk("BOCHK 港币现钞牌价", bochk_fx)

    # 3. BOCHK 非主要货币兑美元汇率表（PDF）
    bochk_ratesheet = fetch_bochk_ratesheet()
    _print_bochk_ratesheet(bochk_ratesheet)

    # 保存到文件
    if output_dir:
        out_dir = Path(output_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        out_path = out_dir / f"web_rates_{date_str}.txt"
        _save_to_file(out_path, bochk_hkd, bochk_fx, bochk_ratesheet)
        print(f"\n[WEB] 结果已保存到: {out_path}")
        logger.info("[WEB] 结果已保存到: %s", out_path)

    logger.info(
        "[WEB] 抓取完成, 耗时 %.1fs",
        (dt.datetime.now() - started_at).total_seconds(),
    )


def _save_to_file(
    path: Path,
    bochk_hkd: dict,
    bochk_fx: dict,
    bochk_ratesheet: dict,
) -> None:
    """将抓取结果保存到文本文件。

    Args:
        path: 输出文件路径
        bochk_hkd: BOCHK 电汇牌价数据
        bochk_fx: BOCHK 现钞牌价数据
        bochk_ratesheet: BOCHK 非主要货币汇率表(PDF) 数据
    """
    lines: list[str] = []

    lines.append(f"汇率抓取结果 — {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append("")

    # BOCHK HKD
    lines.append(f"[BOCHK 港币电汇牌价]")
    if bochk_hkd.get("update_time"):
        lines.append(f"  资料更新于香港时间: {bochk_hkd['update_time']}")
    for r in bochk_hkd.get("rates", []):
        sell = f"{r['sell']:.6f}" if r['sell'] is not None else "N/A"
        buy = f"{r['buy']:.6f}" if r['buy'] is not None else "N/A"
        lines.append(f"  {r['currency']}: 客户卖出={sell}, 客户买入={buy}")
    lines.append("")

    # BOCHK FX
    lines.append(f"[BOCHK 港币现钞牌价]")
    if bochk_fx.get("update_time"):
        lines.append(f"  资料更新于香港时间: {bochk_fx['update_time']}")
    for r in bochk_fx.get("rates", []):
        sell = f"{r['sell']:.6f}" if r['sell'] is not None else "N/A"
        buy = f"{r['buy']:.6f}" if r['buy'] is not None else "N/A"
        lines.append(f"  {r['currency']}: 客户卖出={sell}, 客户买入={buy}")
    lines.append("")

    # BOCHK 非主要货币汇率表（PDF）
    lines.append("[BOCHK 非主要货币汇率表(PDF) — 1 USD 兑目标货币]")
    lines.append(f"  来源: {bochk_ratesheet.get('pdf_url', '')}")
    lines.append(f"  生效日期: {bochk_ratesheet.get('update_time', '')}")
    for r in bochk_ratesheet.get("rates", []):
        lines.append(f"  {r['currency']} {r['name']}: {r['sell']:.6f}")

    path.write_text("\n".join(lines), encoding="utf-8")
