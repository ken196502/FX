"""
main.py - FX 汇率邮件发送入口
==============================

用法：
    uv run fxmail              # 默认流程：抓汇率→上传 SMB→按上传情况发邮件
    uv run fxmail --date 20260930  # 默认流程，指定日期
    uv run fxmail --upload-smb 20261009  # 只上传 SMB，不发邮件
    uv run fxmail --log-level DEBUG --log-dir ./logs  # 排障：输出调试日志
    uv run fxmail --sftp-tree          # 只列出 SFTP 根目录第一层后退出（不发邮件）
    uv run fxmail --sftp-tree 20261009 --sftp-depth 2
    uv run fxmail --upload-smb 20261009 --force   # 强制覆盖 SMB 同名文件
    uv run fxmail --upload-sftp 20261009 --force  # 强制覆盖 SFTP 同名文件
    uv run fxmail --force              # 强制重抓 BOCHK + 覆盖 SMB/SFTP，照常发邮件
    uv run baserate-update            # 单独更新利率+上传 SFTP+每次发完成播报
    uv run baserate-update -d 20261009 --force  # 指定日期、强制生成并上传
    uv run fis-standard-fx            # 单独抓 BOCHK 上传 FIS_Standard_FX_yyyymmdd.xlsx 到共享盘
    uv run fis-standard-fx -d 20261009 --force  # 指定日期、覆盖共享盘同名文件

日志：
    运行日志同时写入控制台和文件（默认 ./logs/fx_YYYYMMDD.log，
    单文件 5MB 后轮转，保留 10 份）。可用 --log-level / --log-dir，
    或环境变量 LOG_LEVEL / LOG_DIR / LOG_FILE_PREFIX 调整。

收件人（环境变量，可选）：
    BOC_RECIEVER / BOC_RECEIVER - 唯一的汇率邮件收件人（来源 BOCHK）
    两种拼写均支持；多个邮箱可用逗号、分号或空格分隔，如
    BOC_RECEIVER="a@xx.com;b@xx.com"。未配置时只上传 SMB、不发邮件。

SFTP 上传（环境变量，可选）：
    SFTP=host[:port] / SFTP_DIR / SFTP_USER / SFTP_PWD
    给 BOC_RECIEVER 发出汇率邮件后，会把该 Excel 同步上传到
    <SFTP_DIR>/<YYYYMMDD>/ 下（目录不存在自动创建）。
    港元最优惠利率表 base_rate<yymmdd>.xlsx 不由本流程处理，改由独立的
    baserate-update 命令生成并上传到同一日期目录。
    远端已存在同名文件时默认跳过；--force 覆盖 SFTP 同名文件。
    未配置 SFTP / SFTP_USER 时跳过；上传失败只记日志并发企业微信通知，
    不影响已发出的邮件。
    用 --sftp-tree [PATH] 可只列出 SFTP 目录后退出（不发邮件）：
    PATH 省略表示整个 SFTP 根目录（登录后的默认目录，通常 /，不套用 SFTP_DIR），
    默认层级由 sftp_upload.DEFAULT_TREE_DEPTH 决定，可用 --sftp-depth N 覆盖。

抄送（环境变量，可选，多个地址用 , 或 ; 分隔）：
    BOC_CC  - 汇率邮件（发给 BOC_RECIEVER 那封）的抄送人
    未配置时不抄送；抄送地址与收件人相同时会自动去重，不会重复收到。

SMB 上传（默认流程，可选）：
    SMB_SERVER / SMB_SHARE / SMB_REMOTE_DIR / SMB_USERNAME / SMB_PASSWORD
    默认流程会把当天已抓取的汇率 Excel 上传到
    <SMB_REMOTE_DIR>/<YYYY>/<YYYYMMDD>/ 下，远端已存在同大小同名文件时跳过，
    不重复上传（--force 时强制覆盖）；当天还没抓取过时会先尝试抓取。
    未配置 SMB 时只在本地生成 Excel，不上传（此时所有本地文件按「未上传过」
    处理，照常发邮件）。
    邮件闸门：只有本轮真正上传过自定义汇率 Excel 才触发邮件——
    已经上传过（本轮跳过）就不发。

流程（默认流程）：
    1. 当天还没有生成过汇率 Excel 时，先抓取 BOCHK 牌价及非主要货币
       汇率表 PDF，生成自定义汇率 xlsx。本流程不抓港元最优惠利率、
       不生成 base_rate（由 baserate-update 命令单独处理）；
    2. 已配置 SMB 时把当天已抓取的 Excel 上传到
       <SMB_REMOTE_DIR>/<YYYY>/<YYYYMMDD>/，远端已存在同大小同名文件时跳过
       （--force 时强制覆盖）；
    3. 自定义汇率本轮新上传过（未配 SMB 则视为新上传）才发一封邮件给
       BOC_RECIEVER，附件为 xlsx + BOCHK 截图 + 汇率表 PDF，并把 xlsx
       上传到 SFTP；已经上传过则不发；
    4. 未配置 SMB 时只在本地生成 Excel，不上传，照常发邮件。

当日复用：
    自定义汇率（含 自定义汇率yymmdd.xlsx 与 BOCHK 页面截图）以日期为维度
    缓存到输出目录（默认 ./temp/custom_snapshot_yyyymmdd.json）。
    同一天第二次及之后的运行（如先上传过、再发邮件）会直接复用当日的
    自定义汇率与截图，不再抓取 BOCHK，也不会重复改写 Excel 文件
    （保证同日多次运行时文件字节稳定，「已上传」判断可靠）；
    只有当日尚无缓存时才真正抓取并截图。
    需要强制重新抓取时用 --no-reuse 或 --force（后者同时覆盖远端同名文件）。
    当日截图会被保留到下一日运行的清理阶段，以便同日多次运行复用。

异常策略：
    正常时只发汇率邮件，不发企业微信 webhook；
    出现 BOCHK / 汇率表 PDF 等关键数据异常（网页打不开 / 汇率获取不到 /
    汇率不是当日）时，不上传、不发汇率邮件，只发企业微信错误通知 +
    一封【错误报告】邮件（发给 BOC_RECIEVER），并以退出码 1 结束。
"""

from __future__ import annotations

import argparse
import datetime as dt
import os
import re
import sys
import traceback
from pathlib import Path

from dotenv import load_dotenv

load_dotenv(Path(__file__).resolve().parent / ".env")

from log_setup import get_logger, log_file_path, setup_logging
from ms_mail import fetch_sent_eml, send_mail
from sc_infra import send_error, send_finish
from smb_upload import smb_enabled, upload_mo_bytes
from smb_upload import upload_rate_file as upload_rate_file_to_smb
from sftp_upload import (
    DEFAULT_TREE_DEPTH,
    delete_rate_file,
    list_tree,
    sftp_enabled,
    upload_rate_file,
)
from rate_export import (
    DEFAULT_MARKDOWN_FACTOR,
    MARKDOWN_FACTORS,
    RATESHEET_PAIR_MAP,
    generate_fis_standard_fx_only,
    process_rate_export,
    update_base_rate_only,
)
from web_rates import (
    BOCHK_FXRATES_PAGE,
    BOCHK_HKDRATES_PAGE,
    BOCHK_RATESHEET_PDF,
    BOCHK_USDRATES_PAGE,
)
from web_shot import cleanup_previous_shots, shot_captured_times

logger = get_logger(__name__)

# 自定义汇率 / 截图 / 当日快照的输出目录
# 与 rate_export.process_rate_export 的默认输出目录保持一致
_TEMP_DIR = Path.cwd() / "temp"


def _env(key: str) -> str:
    return os.getenv(key, "").strip().strip('"').strip("'")


def _recipients(*keys: str) -> list[str]:
    """读取收件人/抄送人环境变量，支持多个地址用 , / ; / 空白分隔。

    依次尝试给定的环境变量名（兼容 RECIEVER / RECEIVER 两种拼写），
    所有非空变量中的邮箱都会合并；多个邮箱地址可用逗号、分号或空格分隔。
    解析结果去重并保持原有顺序，格式明显非法的地址会被忽略并记录警告。

    Args:
        *keys: 依次读取的环境变量名，全部非空变量的结果会合并

    Returns:
        收件邮箱地址列表，未配置时为空列表
    """
    result: list[str] = []
    seen: set[str] = set()
    for key in keys:
        raw = _env(key)
        if not raw:
            continue
        parsed: list[str] = []
        for addr in re.split(r"[,;\s]+", raw):
            addr = addr.strip().strip('"').strip("'")
            if not addr:
                continue
            if "@" not in addr or "." not in addr.rsplit("@", 1)[-1]:
                logger.warning("[FX] 忽略无效的邮箱地址 (%s): %s", key, addr)
                continue
            key_l = addr.lower()
            if key_l in seen:
                continue
            seen.add(key_l)
            parsed.append(addr)
        logger.info(
            "[FX] %s 解析到 %d 个地址: %s", key, len(parsed), ", ".join(parsed),
        )
        result.extend(parsed)

    return result


# -----------------------------------------------------------------------
# 邮件正文构建
# -----------------------------------------------------------------------

def _link(url: str, text: str | None = None) -> str:
    """生成可点击的 HTML 超链接。

    Args:
        url: 链接地址
        text: 显示文本，None 则显示 URL 本身

    Returns:
        HTML <a> 标签字符串
    """
    if not url:
        return ""
    display = text or url
    return (
        f"<a href='{url}' style='color: #1a73e8; "
        f"text-decoration: underline;'>{display}</a>"
    )


def _build_sources_html(result: dict) -> str:
    """构建「数据来源」区块，列出各数据项的来源页面 URL。

    Args:
        result: process_rate_export 返回的结果字典

    Returns:
        HTML 片段字符串
    """
    sources: list[tuple[str, str, str]] = [
        (
            "自定义汇率（F/H，各币种兑港元）",
            BOCHK_HKDRATES_PAGE,
            "中銀香港 — 各類貨幣兌港元電匯牌價",
        ),
        (
            "自定义汇率（交叉汇率，如 USD/CNY）",
            BOCHK_USDRATES_PAGE,
            "中銀香港 — 各類貨幣兌美元電匯牌價",
        ),
    ]

    # 非主要货币兑美元：来自 BOCHK 汇率表 PDF（如 USD/KRW）
    bochk_ratesheet_raw = result.get("bochk_ratesheet_raw") or {}
    ratesheet_pairs = [
        pair for ccy, pair in RATESHEET_PAIR_MAP.items()
        if ccy in bochk_ratesheet_raw
    ]
    if ratesheet_pairs:
        sources.append(
            (
                f"自定义汇率（{'、'.join(ratesheet_pairs)}，非主要货币兑美元）",
                BOCHK_RATESHEET_PDF,
                "中銀香港 — 非主要貨幣兌美元匯率表 (PDF)",
            )
        )

    # 电汇牌价没有、靠现钞牌价补充的币种（如 KRW/HKD）
    bochk_hkd_raw = result.get("bochk_hkd_raw") or {}
    bochk_fx_raw = result.get("bochk_fx_raw") or {}
    fx_only_ccys = sorted(
        row["from_ccy"]
        for row in (result.get("custom_rows") or [])
        if row["to_ccy"] == "HKD"
        and row["from_ccy"] not in bochk_hkd_raw
        and row["from_ccy"] in bochk_fx_raw
    )
    if fx_only_ccys:
        sources.append(
            (
                f"自定义汇率（{'、'.join(fx_only_ccys)} 兑港元，"
                "电汇牌价无此币种）",
                BOCHK_FXRATES_PAGE,
                "中銀香港 — 各類貨幣兌港元現鈔牌價",
            )
        )

    parts: list[str] = []
    parts.append("<h3 style='color: #2c3e50;'>数据来源</h3>")
    parts.append(
        "<table style='border-collapse: collapse; width: 100%; margin: 10px 0;'>"
        "<tr style='background: #e8f4f8;'>"
        "<th style='border: 1px solid #ddd; padding: 8px; text-align: left;'>数据项</th>"
        "<th style='border: 1px solid #ddd; padding: 8px; text-align: left;'>来源页面 URL</th>"
        "</tr>"
    )
    for item, url, label in sources:
        parts.append(
            f"<tr>"
            f"<td style='border: 1px solid #ddd; padding: 8px;'>{item}</td>"
            f"<td style='border: 1px solid #ddd; padding: 8px; "
            f"word-break: break-all;'>{_link(url, label)}<br>"
            f"<span style='font-size: 12px; color: #888;'>{url}</span></td>"
            f"</tr>"
        )
    parts.append("</table>")
    return "".join(parts)


def _build_email_html(result: dict) -> str:
    """构建自定义汇率邮件 HTML 正文，包含公式说明和计算结果。

    Args:
        result: process_rate_export 返回的结果字典

    Returns:
        HTML 格式的邮件正文
    """
    date_val = result["date_val"]
    custom_rows = result["custom_rows"]
    bochk_hkd_raw = result["bochk_hkd_raw"]
    bochk_usd_raw = result["bochk_usd_raw"]
    bochk_fx_raw = result.get("bochk_fx_raw") or {}
    bochk_ratesheet_raw = result.get("bochk_ratesheet_raw") or {}
    # 各牌价页截图的抓取时间，用于标明每行汇率的获取时间
    shot_times = shot_captured_times(result.get("screenshots"))
    errors = result["errors"]

    date_display = date_val.strftime("%Y-%m-%d")

    parts: list[str] = []
    parts.append("<html><body style='font-family: Arial, sans-serif; font-size: 14px; color: #333;'>")

    # 标题
    parts.append(
        f"<h2 style='color: #1a5276; border-bottom: 2px solid #1a5276; "
        f"padding-bottom: 8px;'>汇率报告 — {date_display}</h2>"
    )

    # 错误提示
    if errors:
        parts.append(
            "<div style='background: #fdf2f2; border: 1px solid #e74c3c; "
            "padding: 10px; margin: 10px 0; border-radius: 4px;'>"
            "<b style='color: #e74c3c;'>⚠ 数据获取异常：</b><ul>"
        )
        for e in errors:
            parts.append(f"<li>{e}</li>")
        parts.append("</ul></div>")

    # 自定义汇率计算结果（表头含计算公式，并附 Mark down / Mark up 因子列）
    # 表头里的 F/H/L/N 是原始 TFISF Excel 的列标：F=Bid、H=Ask，
    # L=F×Mark down(Buy)、N=H×Mark up(Sell)，沿用以便与对方表格口径对齐。
    parts.append("<h3 style='color: #2c3e50;'>自定义汇率计算结果</h3>")
    parts.append(
        "<p style='color: #666; font-size: 13px;'>"
        "计算公式：<b>L (Buy) = F × Mark down</b>，"
        "<b>N (Sell) = H × Mark up</b>；"
        "F = BOCHK 客户卖出价(Bid)，H = BOCHK 客户买入价(Ask)。"
        "「获取时间」为来源页截图的抓取时间；PDF 来源取原件的实际抓取时间。"
        "（数据来源见文末「数据来源」）</p>"
    )
    _th = "border: 1px solid #ddd; padding: 8px; text-align: center;"
    _sub = "font-weight: normal; font-size: 11px; color: #555;"
    parts.append(
        "<table style='border-collapse: collapse; width: 100%; margin: 10px 0;'>"
        "<tr style='background: #d5f5e3;'>"
        f"<th style='{_th}'>源币种</th>"
        f"<th style='{_th}'>目标币种</th>"
        f"<th style='{_th}'>F (Bid)<br>"
        f"<span style='{_sub}'>BOCHK 客户卖出价</span></th>"
        f"<th style='{_th}'>H (Ask)<br>"
        f"<span style='{_sub}'>BOCHK 客户买入价</span></th>"
        f"<th style='{_th}'>来源页<br>"
        f"<span style='{_sub}'>电汇 / 现钞</span></th>"
        f"<th style='{_th}'>获取时间<br>"
        f"<span style='{_sub}'>页面截图时间</span></th>"
        f"<th style='{_th}'>Mark down<br>"
        f"<span style='{_sub}'>因子</span></th>"
        f"<th style='{_th}'>Mark up<br>"
        f"<span style='{_sub}'>因子</span></th>"
        f"<th style='{_th}'>L (Buy)<br>"
        f"<span style='{_sub}'>= F × Mark down</span></th>"
        f"<th style='{_th}'>N (Sell)<br>"
        f"<span style='{_sub}'>= H × Mark up</span></th>"
        f"<th style='{_th}'>计算过程</th>"
        "</tr>"
    )
    for row in custom_rows:
        pair_key = f"{row['from_ccy']}/{row['to_ccy']}"
        raw, src_page, src_key = _find_raw_rate(
            pair_key, bochk_hkd_raw, bochk_usd_raw, bochk_fx_raw,
            bochk_ratesheet_raw,
        )
        f_val = raw.get("bid", 0.0) if raw else 0.0
        h_val = raw.get("ask", 0.0) if raw else 0.0
        # 获取时间优先取来源页截图的抓取时间；PDF 无截图，
        # 取 PDF 原件的实际下载/写入时间（同日复用时也保持不变）
        got_at = shot_times.get(src_key, "")
        if not got_at and src_key == "RATESHEET":
            pdf_path = result.get("ratesheet_pdf_path")
            if pdf_path and Path(pdf_path).exists():
                got_at = dt.datetime.fromtimestamp(
                    Path(pdf_path).stat().st_mtime
                ).strftime("%H:%M")
        if not got_at:
            got_at = "—"
        md, mu = MARKDOWN_FACTORS.get(pair_key, DEFAULT_MARKDOWN_FACTOR)
        # 因子为 1 时 Buy/Sell 就是 BOCHK 原始牌价，展示计算过程没有意义
        if md == 1.0 and mu == 1.0:
            calc = (
                "<span style='color: #999;'>"
                "— 无加减点，直接取 BOCHK 原始牌价</span>"
            )
        else:
            calc = (
                f"L = {f_val:.7f} × {md} = {row['buy']:.7f}"
                f"<br>N = {h_val:.7f} × {mu} = {row['sell']:.7f}"
            )
        parts.append(
            f"<tr>"
            f"<td style='border: 1px solid #ddd; padding: 8px;'>{row['from_ccy']}</td>"
            f"<td style='border: 1px solid #ddd; padding: 8px;'>{row['to_ccy']}</td>"
            f"<td style='border: 1px solid #ddd; padding: 8px;'>{f_val:.7f}</td>"
            f"<td style='border: 1px solid #ddd; padding: 8px;'>{h_val:.7f}</td>"
            f"<td style='border: 1px solid #ddd; padding: 8px; "
            f"white-space: nowrap;'>{src_page}</td>"
            f"<td style='border: 1px solid #ddd; padding: 8px; "
            f"white-space: nowrap;'>{got_at}</td>"
            f"<td style='border: 1px solid #ddd; padding: 8px;'>{md}</td>"
            f"<td style='border: 1px solid #ddd; padding: 8px;'>{mu}</td>"
            f"<td style='border: 1px solid #ddd; padding: 8px; color: #27ae60;'><b>{row['buy']:.7f}</b></td>"
            f"<td style='border: 1px solid #ddd; padding: 8px; color: #e74c3c;'><b>{row['sell']:.7f}</b></td>"
            f"<td style='border: 1px solid #ddd; padding: 8px; font-size: 12px;'>{calc}</td>"
            f"</tr>"
        )
    parts.append("</table>")

    # 数据来源
    parts.append(_build_sources_html(result))

    # 附件说明
    parts.append(_build_attachments_html(result))

    parts.append(_build_signature_html())
    parts.append("</body></html>")

    return "".join(parts)


def _build_attachments_html(result: dict) -> str:
    """构建「附件」区块，列出本次邮件附带的 xlsx / PDF 文件名。

    Args:
        result: process_rate_export 返回的结果字典

    Returns:
        HTML 片段字符串
    """
    yymmdd = result["date_str"][2:]
    parts = [
        "<h3 style='color: #2c3e50;'>附件</h3>",
        "<ul>",
        f"<li>自定义汇率{yymmdd}.xlsx — BOCHK 来源，按公式计算</li>",
    ]
    ratesheet_pdf = result.get("ratesheet_pdf_path")
    if ratesheet_pdf and Path(ratesheet_pdf).exists():
        parts.append(
            f"<li>{Path(ratesheet_pdf).name} — "
            "BOCHK 非主要货币汇率表 PDF 原件（USD/KRW 来源）</li>"
        )
    shots = result.get("screenshots") or []
    for shot in shots:
        captured = shot.get("captured_at", "")
        suffix = f"（{captured} 截取）" if captured else ""
        parts.append(
            f"<li>{shot['path'].name} — {shot['label']}页面截图{suffix}</li>"
        )
    parts.append("</ul>")

    # 声明截图与正文汇率取自同一时间点
    if shots:
        update_times = result.get("bochk_update_times") or {}
        upd = (
            update_times.get("HKD")
            or update_times.get("USD")
            or update_times.get("FX")
            or ""
        )
        captured_times = sorted(
            {s["captured_at"] for s in shots if s.get("captured_at")}
        )
        if len(captured_times) > 1:
            shot_desc = f"{captured_times[0]} ~ {captured_times[-1]}"
        elif captured_times:
            shot_desc = captured_times[0]
        else:
            shot_desc = ""
        upd_desc = f"页面「資料更新於香港時間 {upd}」" if upd else "同一批 BOCHK 牌价页面"
        shot_part = f"，截图抓取于 {shot_desc}" if shot_desc else ""
        parts.append(
            "<p style='color: #666; font-size: 13px;'>"
            f"以上页面截图与正文汇率取自同一时间点"
            f"（{upd_desc}{shot_part}），"
            "截图中的牌价数字与正文/附件中的自定义汇率一致。</p>"
        )
    return "".join(parts)


def _build_signature_html() -> str:
    """构建邮件末尾的自动发送签名。

    Returns:
        HTML 片段字符串
    """
    return (
        f"<hr style='border: none; border-top: 1px solid #ddd; margin: 20px 0;'>"
        f"<p style='color: #999; font-size: 12px;'>"
        f"此邮件由系统自动发送 — {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        f"</p>"
    )


def _date_display(date_str: str) -> str:
    """将 YYYYMMDD 转为 YYYY-MM-DD 显示格式。"""
    return dt.datetime.strptime(date_str, "%Y%m%d").strftime("%Y-%m-%d")


def _build_error_email_html(
    errors: list[str],
    date_str: str,
    traceback_text: str = "",
) -> str:
    """构建错误报告邮件 HTML 正文。

    Args:
        errors: 错误信息列表
        date_str: 目标日期 YYYYMMDD
        traceback_text: 异常的 traceback 文本，可为空

    Returns:
        HTML 格式的邮件正文
    """
    parts: list[str] = []
    parts.append("<html><body style='font-family: Arial, sans-serif; font-size: 14px; color: #333;'>")
    parts.append(
        f"<h2 style='color: #c0392b; border-bottom: 2px solid #c0392b; "
        f"padding-bottom: 8px;'>⚠ 汇率报告错误报告 — {_date_display(date_str)}</h2>"
    )
    parts.append(
        "<div style='background: #fdf2f2; border: 1px solid #e74c3c; "
        "padding: 10px; margin: 10px 0; border-radius: 4px;'>"
        "<b style='color: #e74c3c;'>本次汇率获取/导出出现以下问题，请人工核查：</b>"
        "<ul>"
    )
    for e in errors:
        parts.append(f"<li>{e}</li>")
    parts.append("</ul></div>")
    parts.append(
        "<p style='color: #c0392b;'><b>本次未发送汇率邮件，也未附带任何汇率附件，"
        "请修复后重新执行。</b></p>"
    )

    parts.append("<h3 style='color: #2c3e50;'>数据来源</h3><ul>")
    parts.append(f"<li>{_link(BOCHK_HKDRATES_PAGE, 'BOCHK 港币电汇牌价')}</li>")
    parts.append(f"<li>{_link(BOCHK_USDRATES_PAGE, 'BOCHK 美元电汇牌价')}</li>")
    parts.append(
        f"<li>{_link(BOCHK_RATESHEET_PDF, 'BOCHK 非主要货币汇率表 (PDF)')}</li>"
    )
    parts.append("</ul>")

    if traceback_text:
        parts.append("<h3 style='color: #2c3e50;'>异常堆栈</h3>")
        parts.append(
            "<pre style='background: #f7f7f7; border: 1px solid #ddd; "
            "padding: 10px; font-size: 12px; white-space: pre-wrap;'>"
            f"{traceback_text}</pre>"
        )

    parts.append(
        f"<hr style='border: none; border-top: 1px solid #ddd; margin: 20px 0;'>"
        f"<p style='color: #999; font-size: 12px;'>"
        f"此邮件由系统自动发送 — {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        f"</p>"
    )
    parts.append("</body></html>")
    return "".join(parts)


def _find_raw_rate(
    pair_key: str,
    bochk_hkd: dict[str, dict[str, float]],
    bochk_usd: dict[str, dict[str, float]],
    bochk_fx: dict[str, dict[str, float]] | None = None,
    bochk_ratesheet: dict[str, dict[str, float]] | None = None,
) -> tuple[dict[str, float] | None, str, str]:
    """从 BOCHK 原始汇率字典中查找指定币种对的汇率、来源页与来源标识。

    依次在港币电汇牌价、美元电汇牌价、港币现钞牌价、
    非主要货币汇率表(PDF) 中查找。

    Args:
        pair_key: 币种对字符串，如 "CNY/HKD" 或 "USD/CNY"
        bochk_hkd: 港币电汇牌价字典 {币种代码: {"bid": F, "ask": H}}
        bochk_usd: 美元电汇牌价字典 {"FROM/TO": {"bid": F, "ask": H}}
        bochk_fx: 港币现钞牌价字典 {币种代码: {"bid": F, "ask": H}}，可选
        bochk_ratesheet: 非主要货币汇率表(PDF) 字典
            {币种代码: {"bid": rate, "ask": rate}}，可选

    Returns:
        ({"bid": float, "ask": float} 或 None, 来源页, 来源标识)
        来源页取值："电汇" / "现钞" / "汇率表(PDF)" / "—"（未找到）
        来源标识取值 "HKD" / "USD" / "FX" / "RATESHEET" / ""，
        用于匹配页面截图的抓取时间或 PDF 的生效日期，
        其中 "HKD" / "USD" 均为电汇页
    """
    from_ccy, to_ccy = pair_key.split("/", 1)
    if to_ccy == "HKD" and from_ccy in bochk_hkd:
        return bochk_hkd[from_ccy], "电汇", "HKD"
    if pair_key in bochk_usd:
        return bochk_usd[pair_key], "电汇", "USD"
    if bochk_fx and to_ccy == "HKD" and from_ccy in bochk_fx:
        return bochk_fx[from_ccy], "现钞", "FX"
    if bochk_ratesheet and from_ccy == "USD" and to_ccy in bochk_ratesheet:
        return bochk_ratesheet[to_ccy], "汇率表(PDF)", "RATESHEET"
    return None, "—", ""


# -----------------------------------------------------------------------
# 邮件发送
# -----------------------------------------------------------------------

def _send_rate_mail(
    recipients: list[str],
    subject: str,
    body_html: str,
    attachments: list[Path],
    cc: list[str] | None = None,
) -> bool:
    """发送汇率邮件（带 xlsx 附件）。

    Args:
        recipients: 收件邮箱地址列表
        subject: 邮件主题
        body_html: 邮件正文 HTML
        attachments: 附件路径列表
        cc: 抄送邮箱地址列表，None 表示不抄送

    Returns:
        True 表示发送成功；发送失败时抛出异常
    """
    logger.info(
        "[FX] 发送邮件到 %s (抄送 %s): %s (附件 %d 个)",
        ", ".join(recipients), ", ".join(cc) if cc else "(无)",
        subject, len(attachments or []),
    )
    logger.debug(
        "[FX] 附件清单: %s",
        ", ".join(str(p.name) for p in (attachments or [])) or "(无)",
    )
    send_mail(
        subject=subject,
        body_html=body_html,
        recipients=recipients,
        attachments=attachments,
        cc_recipients=cc,
    )
    logger.info(
        "✅ 邮件已发送到 %s%s: %s",
        ", ".join(recipients),
        f"（抄送 {', '.join(cc)}）" if cc else "",
        subject,
    )
    return True


def _backup_sent_eml_to_mo(subject: str, sent_at: dt.datetime, date_str: str) -> str:
    """把刚发出的汇率邮件原件 .eml 备份到 MO 共享盘的 SMB_REMOTE_DIR_MO。

    Args:
        subject: 邮件主题（用于从 SentItems 定位刚发出的邮件）
        sent_at: 发送时刻（UTC）
        date_str: 目标日期 YYYYMMDD，用于 .eml 文件名

    Returns:
        实际写入的 MO 远端路径
    """
    eml_bytes = fetch_sent_eml(subject, sent_after=sent_at)
    filename = f"汇率报告_{date_str}.eml"
    remote_path = upload_mo_bytes(eml_bytes, filename, force=True)
    logger.info("[FX] 已备份已发送邮件 .eml 到 MO: %s (%d 字节)", remote_path, len(eml_bytes))
    return remote_path


def _cleanup_old_screenshots(date_str: str) -> None:
    """删除历史日期的 BOCHK 页面截图。

    截图只是邮件的临时附件，但当日截图需要保留到当日所有邮件发完，
    供同日后续运行复用，因此只在每次运行开始时清理早于目标日期的 png，
    避免长期堆积。删除失败只记录警告。

    Args:
        date_str: 目标日期 YYYYMMDD，该日期及之后的截图保留
    """
    try:
        removed = cleanup_previous_shots(_TEMP_DIR, date_str)
    except Exception as exc:
        logger.warning("[FX] 清理历史截图失败: %s", exc)
        return
    if removed:
        logger.info(
            "[FX] 已清理 %d 个历史日期(%s 之前)的 BOCHK 截图", removed, date_str,
        )


def _cleanup_old_ratesheet_pdfs(date_str: str) -> None:
    """删除早于目标日期的 BOCHK 汇率表 PDF 附件。

    PDF 与截图一样是邮件临时附件，当日文件需保留供同日多次运行复用，
    因此只清理历史日期的文件。删除失败只记警告。
    """
    prefix = "Ratesheet_ENG_"
    removed = 0
    for path in _TEMP_DIR.glob(f"{prefix}*.pdf"):
        file_date = path.stem[len(prefix):]
        if not (file_date.isdigit() and len(file_date) == 8):
            continue
        if file_date >= date_str:
            continue
        try:
            path.unlink()
            removed += 1
        except OSError as exc:
            logger.warning("[FX] 清理历史汇率表 PDF 失败 (%s): %s", path.name, exc)
    if removed:
        logger.info(
            "[FX] 已清理 %d 个历史日期(%s 之前)的汇率表 PDF", removed, date_str,
        )


def _print_sftp_tree(remote_dir: str, max_depth: int | None) -> int:
    """打印 SFTP 上的目录树（--sftp-tree）。

    Args:
        remote_dir: 起始远端目录，空字符串表示整个 SFTP 根目录
        max_depth: 最大递归层级，None 时用 list_tree 的默认值
            （DEFAULT_TREE_DEPTH）

    Returns:
        进程退出码：0 成功，1 失败
    """
    if max_depth is not None and max_depth < 1:
        print("错误: --sftp-depth 必须 >= 1", file=sys.stderr)
        return 1
    # 未指定 --sftp-depth 时不传参，交给 list_tree 的默认值
    kwargs = {} if max_depth is None else {"max_depth": max_depth}
    logger.info(
        "[FX] --sftp-tree 列出目录树: path=%s, depth=%s",
        remote_dir or "(整个 SFTP 根)",
        max_depth if max_depth is not None else f"(默认 {DEFAULT_TREE_DEPTH})",
    )
    try:
        lines = list_tree(remote_dir or None, **kwargs)
    except Exception as exc:
        logger.error("[FX] 列出 SFTP 目录树失败: %s", exc)
        print(f"错误: 列出 SFTP 目录树失败: {exc}", file=sys.stderr)
        return 1
    print("\n".join(lines))
    return 0


def _upload_boc_excel_to_sftp(
    custom_path: Path | None,
    date_str: str,
    force: bool = False,
) -> None:
    """把自定义汇率 Excel 上传到 SFTP 的日期目录下。

    远端路径为 <SFTP_DIR>/<YYYYMMDD>/<文件名>，目录不存在时自动创建。
    远端已存在同名文件时跳过（force=True 才覆盖）；未配置 SFTP 时直接
    跳过；上传失败只记录错误并发企业微信通知，不影响已发出的邮件。

    Args:
        custom_path: 自定义汇率 xlsx 本地路径，None 或文件不存在时跳过
        date_str: 目标日期 YYYYMMDD，用作 SFTP 上的子目录名
        force: True 时覆盖远端同名文件
    """
    if not custom_path or not Path(custom_path).exists():
        logger.warning(
            "[FX] 自定义汇率文件不存在，跳过 SFTP 上传 (date=%s, path=%s)",
            date_str, custom_path,
        )
        return
    if not sftp_enabled():
        logger.info("[FX] 未配置 SFTP（SFTP / SFTP_USER），跳过上传")
        return
    try:
        remote_path = upload_rate_file(Path(custom_path), date_str, force=force)
    except Exception as exc:
        logger.error("[FX] 上传自定义汇率到 SFTP 失败: %s", exc)
        try:
            send_error(f"【汇率导出异常 {date_str}】SFTP 上传失败: {exc}")
        except Exception as we:
            logger.error("[FX] 企业微信错误通知发送失败: %s", we)
        return
    if remote_path is None:
        logger.info("[FX] 自定义汇率远端已存在，未重复上传 (date=%s)", date_str)
        return
    logger.info("[FX] 自定义汇率已上传到 SFTP: %s", remote_path)


def _upload_custom_to_sftp(
    date_str: str,
    force: bool = False,
) -> int:
    """只把 temp 里的自定义汇率 Excel 上传到 SFTP 后退出，不发邮件。

    远端路径与 --upload-boc 一致：<SFTP_DIR>/<YYYYMMDD>/<文件名>。
    远端已存在同名文件时跳过（仅在 force=True 时覆盖）；
    港元最优惠利率由独立的 baserate-update 命令上传，此处不涉及。
    找不到本地文件或未配置 SFTP 时报错退出（退出码 1）。

    Args:
        date_str: 目标日期 YYYYMMDD，用作 SFTP 上的子目录名
        force: True 时覆盖 SFTP 同名文件

    Returns:
        进程退出码：0 成功，1 失败
    """
    yymmdd = date_str[2:]
    local_path = _TEMP_DIR / f"自定义汇率{yymmdd}.xlsx"
    if not local_path.exists():
        logger.error("[FX] 本地自定义汇率文件不存在: %s", local_path)
        print(f"错误: 本地自定义汇率文件不存在: {local_path}", file=sys.stderr)
        return 1
    if not sftp_enabled():
        logger.error("[FX] 未配置 SFTP（缺少 SFTP / SFTP_USER），无法上传")
        print("错误: 未配置 SFTP（缺少 SFTP / SFTP_USER）", file=sys.stderr)
        return 1
    try:
        remote_path = upload_rate_file(local_path, date_str, force=force)
    except Exception as exc:
        logger.error("[FX] 上传自定义汇率到 SFTP 失败: %s", exc)
        print(f"错误: 上传自定义汇率到 SFTP 失败: {exc}", file=sys.stderr)
        return 1
    if remote_path is None:
        logger.info(
            "[FX] 自定义汇率远端已存在，未重复上传: %s (date=%s)",
            local_path, date_str,
        )
        print(f"已跳过(远端已存在): {local_path}")
    else:
        logger.info(
            "[FX] 自定义汇率已上传到 SFTP: %s -> %s", local_path, remote_path,
        )
        print(f"已上传: {local_path} -> {remote_path}")
    return 0


def _run_smb_mode(args: argparse.Namespace, date_str: str) -> int:
    """SMB 上传模式（--upload-smb）：只上传，不发邮件。

    1. 当天还没有自定义汇率 Excel 时，先抓取 BOCHK 并在 temp/ 生成本地文件；
    2. 已配置 SMB 时把自定义汇率 Excel 上传到
       <SMB_REMOTE_DIR>/<YYYY>/<YYYYMMDD>/ 下，远端已存在同大小同名文件时跳过
       （--force 时强制覆盖）；
    3. 未配置 SMB 时只在本地生成 Excel，不上传。

    Args:
        args: 命令行参数命名空间（用 no_wechat / no_reuse / force）
        date_str: 目标日期 YYYYMMDD

    Returns:
        进程退出码：0 成功，1 失败
    """
    yymmdd = date_str[2:]
    custom_path = _TEMP_DIR / f"自定义汇率{yymmdd}.xlsx"

    # 1. 当天还没抓取、或指定 --force：抓取 BOCHK，失败则不继续上传
    if not custom_path.exists() or args.force:
        rc = _capture_rate_files(args, date_str)
        if rc != 0:
            return rc

    local_files = [custom_path] if custom_path.exists() else []
    if not local_files:
        logger.error(
            "[FX] %s 当天没有可上传的汇率 Excel（%s）",
            date_str, custom_path.name,
        )
        print(
            f"错误: {date_str} 当天没有可上传的汇率 Excel", file=sys.stderr,
        )
        return 1

    # 2. 未配置 SMB：文件已在本地就绪，不上传
    if not smb_enabled():
        logger.info(
            "[FX] 未配置 SMB（SMB_SERVER / SMB_USERNAME），汇率 Excel "
            "已就绪但不上传: %s",
            ", ".join(p.name for p in local_files),
        )
        print(
            "未配置 SMB，汇率 Excel 已就绪（未上传）: "
            + ", ".join(p.name for p in local_files)
        )
        return 0

    # 3. 已配置 SMB：逐个上传，远端已存在同大小文件时跳过
    failed = False
    for local_path in local_files:
        try:
            remote_path = upload_rate_file_to_smb(
                local_path, date_str, force=args.force,
            )
        except Exception as exc:
            logger.error("[FX] 上传 %s 到 SMB 失败: %s", local_path.name, exc)
            print(f"错误: 上传 {local_path.name} 到 SMB 失败: {exc}", file=sys.stderr)
            failed = True
            if not args.no_wechat:
                try:
                    send_error(
                        f"【汇率导出异常 {date_str}】SMB 上传失败 "
                        f"({local_path.name}): {exc}"
                    )
                except Exception as we:
                    logger.error("[FX] 企业微信错误通知发送失败: %s", we)
            continue
        if remote_path is None:
            logger.info(
                "[FX] %s 远端已存在，未重复上传", local_path.name,
            )
            print(f"已跳过(远端已存在): {local_path.name}")
        else:
            logger.info(
                "[FX] 已上传到 SMB: %s -> %s", local_path, remote_path,
            )
            print(f"已上传: {local_path} -> {remote_path}")

    return 1 if failed else 0


def _capture_rate_files(args: argparse.Namespace, date_str: str) -> int:
    """尝试抓取当日 BOCHK 汇率，在 temp/ 生成自定义汇率 Excel。

    Args:
        args: 命令行参数命名空间（用 no_wechat / no_reuse / force）
        date_str: 目标日期 YYYYMMDD

    Returns:
        进程退出码：0 成功，1 失败
    """
    logger.info("[FX] 尝试抓取当日 BOCHK 汇率, date=%s", date_str)
    print("尝试抓取当日汇率（BOCHK）...")
    try:
        result = process_rate_export(
            date_str=date_str,
            send_error_notify=not args.no_wechat,
            reuse_daily=not (args.no_reuse or getattr(args, "force", False)),
            fis_force=getattr(args, "force", False),
        )
    except Exception as exc:
        logger.error("[FX] 汇率抓取失败: %s\n%s", exc, traceback.format_exc())
        print(f"错误: 汇率抓取失败: {exc}", file=sys.stderr)
        if not args.no_wechat:
            try:
                send_error(
                    f"【汇率导出异常 {date_str}】汇率抓取失败: "
                    f"{type(exc).__name__}: {exc}"
                )
            except Exception as we:
                logger.error("[FX] 企业微信错误通知发送失败: %s", we)
        return 1

    if result.get("errors"):
        for e in result["errors"]:
            logger.error("[FX] 汇率抓取错误: %s", e)
        print("错误: 汇率抓取存在异常，详见日志", file=sys.stderr)
        return 1

    generated = [
        str(p) for p in (
            result.get("fis_standard_fx_path"),
            result.get("custom_path"),
        ) if p
    ]
    logger.info(
        "[FX] 汇率抓取完成，已生成: %s", ", ".join(generated) or "(无)",
    )
    print("已生成: " + ", ".join(generated) if generated else "未生成任何文件")
    return 0


def _send_error_report(
    recipients: list[str],
    errors: list[str],
    date_str: str,
    traceback_text: str = "",
    cc: list[str] | None = None,
) -> None:
    """发送数据异常的错误报告邮件（不带汇率附件）。

    Args:
        recipients: 收件邮箱地址列表
        errors: 错误信息列表
        date_str: 目标日期 YYYYMMDD
        traceback_text: 异常堆栈文本，可为空
        cc: 抄送邮箱地址列表，None 表示不抄送
    """
    subject = f"【错误报告】汇率报告 — {_date_display(date_str)} 数据异常"
    html_body = _build_error_email_html(errors, date_str, traceback_text)

    logger.error(
        "发送错误报告邮件到 %s (抄送 %s): %s (错误 %d 条)",
        ", ".join(recipients), ", ".join(cc) if cc else "(无)",
        subject, len(errors),
    )
    for e in errors:
        logger.error("[FX] 错误明细: %s", e)
    send_mail(
        subject=subject,
        body_html=html_body,
        recipients=recipients,
        attachments=None,
        cc_recipients=cc,
    )
    logger.warning(
        "⚠ 错误报告邮件已发送到 %s%s: %s",
        ", ".join(recipients),
        f"（抄送 {', '.join(cc)}）" if cc else "",
        subject,
    )


# -----------------------------------------------------------------------
# 主入口
# -----------------------------------------------------------------------

def main() -> None:
    """fxmail 命令入口：获取汇率 → 生成 Excel → 发送邮件。"""
    parser = argparse.ArgumentParser(description="发送当日汇率邮件")
    parser.add_argument(
        "--date", "-d",
        help="指定日期 YYYYMMDD，默认今天",
    )
    parser.add_argument(
        "--no-wechat",
        action="store_true",
        help="不发送企业微信错误通知",
    )
    parser.add_argument(
        "--no-reuse",
        action="store_true",
        help="不使用当日已生成的自定义汇率/截图缓存，强制重新抓取 BOCHK",
    )
    parser.add_argument(
        "--log-level",
        help="日志级别 DEBUG/INFO/WARNING/ERROR，默认 INFO（也可用 LOG_LEVEL）",
    )
    parser.add_argument(
        "--log-dir",
        help="日志目录，默认 ./logs（也可用 LOG_DIR）",
    )
    parser.add_argument(
        "--sftp-tree",
        nargs="?",
        const="",
        default=None,
        metavar="PATH",
        help="只列出 SFTP 目录并退出（不发邮件）；PATH 缺省表示整个 SFTP 根目录，"
             "也可指定子目录如 FX_Rates",
    )
    parser.add_argument(
        "--upload-sftp",
        metavar="YYYYMMDD",
        help="只把 temp 里的自定义汇率(自定义汇率{yymmdd}.xlsx)上传到 SFTP "
             "并退出，不抓取、不发邮件、不发企业微信；"
             "港元最优惠利率请用 baserate-update",
    )
    parser.add_argument(
        "--upload-smb",
        metavar="YYYYMMDD",
        help="只上传不发邮件：当天没抓取过则先抓取 BOCHK；"
             "已配置 SMB 时把自定义汇率 Excel 上传到 "
             "<SMB_REMOTE_DIR>/<YYYY>/<YYYYMMDD>/，远端已存在同大小文件时跳过；"
             "未配置 SMB 时只在本地生成 Excel",
    )
    parser.add_argument(
        "--sftp-depth",
        type=int,
        default=None,
        metavar="N",
        help=f"--sftp-tree 的递归层级，默认 {DEFAULT_TREE_DEPTH}",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="强制重新抓取 BOCHK（等同 --no-reuse，获取时间刷新），"
             "并覆盖 SMB / SFTP 上已存在的同名文件（默认已存在则跳过）",
    )
    parser.add_argument(
        "--resend-mail",
        action="store_true",
        help="复用当日缓存，跳过 SMB / FIS / MO / SFTP 全部上传，只重发 BOC 汇率邮件；"
             "需当日已正常跑过一次（有快照与自定义汇率文件），与 --force/--no-reuse 互斥",
    )
    args = parser.parse_args()

    # 按命令行参数重新初始化日志（模块导入时已用默认配置过一次）
    setup_logging(level=args.log_level, log_dir=args.log_dir, force=True)
    logger.info(
        "[FX] 命令行参数: date=%s, no_wechat=%s, no_reuse=%s, force=%s, "
        "log_level=%s",
        args.date or "(今天)", args.no_wechat, args.no_reuse, args.force,
        args.log_level or "(默认 INFO)",
    )
    logger.info("[FX] 日志文件: %s", log_file_path() or "(仅控制台)")

    # 仅列出 SFTP 目录树：连上 SFTP 打印后直接退出，不做汇率/邮件流程
    if args.sftp_tree is not None:
        sys.exit(_print_sftp_tree(args.sftp_tree, args.sftp_depth))

    # 仅上传 temp 里的自定义汇率到 SFTP：不做汇率抓取，不发邮件/企业微信
    if args.upload_sftp:
        date_str = args.upload_sftp
        try:
            _date_display(date_str)
        except ValueError:
            logger.error("日期格式不正确 %s (应为 YYYYMMDD)", date_str)
            print(f"错误: 日期格式不正确 {date_str} (应为 YYYYMMDD)", file=sys.stderr)
            sys.exit(1)
        sys.exit(_upload_custom_to_sftp(date_str, force=args.force))

    # SMB 模式：已配置 SMB 则上传当日已抓取的汇率 Excel；未配置则改为抓取
    if args.upload_smb:
        date_str = args.upload_smb
        try:
            _date_display(date_str)
        except ValueError:
            logger.error("日期格式不正确 %s (应为 YYYYMMDD)", date_str)
            print(f"错误: 日期格式不正确 {date_str} (应为 YYYYMMDD)", file=sys.stderr)
            sys.exit(1)
        sys.exit(_run_smb_mode(args, date_str))

    date_str = args.date
    if date_str is None:
        date_str = dt.date.today().strftime("%Y%m%d")
    try:
        _date_display(date_str)
    except ValueError:
        logger.error("日期格式不正确 %s (应为 YYYYMMDD)", date_str)
        print(f"错误: 日期格式不正确 {date_str} (应为 YYYYMMDD)", file=sys.stderr)
        sys.exit(1)

    # 默认流程：SMB 流程（当天没抓过就先抓银行+交易所，再按配置上传 SMB，
    # 并只对本次新上传的文件发邮件）
    logger.info("[FX] 执行默认流程, date=%s", date_str)
    sys.exit(_run_default_flow(args, date_str))


def _run_default_flow(args: argparse.Namespace, date_str: str) -> int:
    """默认流程：抓 BOCHK 汇率 → 生成 Excel → 上传 SMB（跳过已上传）→
    只对本次新上传的文件发一封邮件。

    规则：
      - 当天没抓取过则先抓 BOCHK 牌价及汇率表 PDF，生成自定义汇率 Excel；
      - 已配置 SMB 时上传到 <SMB_REMOTE_DIR>/<YYYY>/<YYYYMMDD>/，远端
        已存在同大小同名文件时跳过；
      - BOC_RECIEVER：自定义汇率本次新上传过才发邮件（附件含 xlsx、
        截图与 PDF），发完把该邮件原件 .eml 备份到 MO 共享盘的
        SMB_REMOTE_DIR_MO，并把 xlsx 发往 SFTP；
      - 未配置 SMB 时无从判断是否上传过，本地文件按「未上传过」处理；
      - --resend-mail：复用当日缓存，跳过 SMB / FIS / MO / SFTP 全部上传，
        强制重发邮件给 BOC_RECIEVER（无当日缓存或与 force/no-reuse 同用则报错）。

    Args:
        args: 命令行参数命名空间（用 no_wechat / no_reuse / force / resend_mail）
        date_str: 目标日期 YYYYMMDD

    Returns:
        进程退出码：0 成功，1 失败
    """
    started_at = dt.datetime.now()
    resend_mail = getattr(args, "resend_mail", False)

    # 0. 先清理历史日期的截图/PDF（当日文件需保留供同日复用）
    _cleanup_old_screenshots(date_str)
    _cleanup_old_ratesheet_pdfs(date_str)

    # 收件人（两种拼写都支持：RECIEVER 历史拼写 / RECEIVER）
    boc_recipients = _recipients("BOC_RECIEVER", "BOC_RECEIVER")
    boc_cc = _recipients("BOC_CC")
    if not boc_recipients and boc_cc:
        logger.warning(
            "[FX] 配置了 BOC_CC 但没有 BOC_RECIEVER/BOC_RECEIVER，"
            "汇率邮件不会发出，抄送 %s 不生效", ", ".join(boc_cc),
        )

    if resend_mail:
        if args.no_reuse or getattr(args, "force", False):
            logger.error("[FX] --resend-mail 与 --force/--no-reuse 互斥")
            print("错误: --resend-mail 不能与 --force/--no-reuse 同时使用", file=sys.stderr)
            return 1
        if not boc_recipients:
            logger.error("[FX] --resend-mail 但未配置 BOC_RECIEVER，无法重发邮件")
            print("错误: 未配置 BOC_RECIEVER，无法重发邮件", file=sys.stderr)
            return 1
        snapshot = _TEMP_DIR / f"custom_snapshot_{date_str}.json"
        cached_custom = _TEMP_DIR / f"自定义汇率{date_str[2:]}.xlsx"
        if not snapshot.exists() or not cached_custom.exists():
            logger.error(
                "[FX] --resend-mail 缺少当日缓存(快照=%s, 自定义汇率=%s)，"
                "请先正常运行一次 uv run fxmail", snapshot, cached_custom,
            )
            print(
                f"错误: {date_str} 缺少当日缓存，无法只重发邮件，"
                "请先正常运行一次 uv run fxmail",
                file=sys.stderr,
            )
            return 1

    logger.info(
        "===== FX 开始, date=%s, reuse=%s =====",
        date_str,
        "否(强制重抓)" if (args.no_reuse or getattr(args, "force", False)) else "是",
    )

    # 1. 获取汇率并生成 Excel（当日快照复用，不重复抓取/不重复改写文件）
    tb_text = ""
    try:
        result = process_rate_export(
            date_str=date_str,
            send_error_notify=not args.no_wechat,
            reuse_daily=not (args.no_reuse or getattr(args, "force", False)),
            fis_force=getattr(args, "force", False),
            upload_fis=not resend_mail,
        )
    except Exception as exc:
        tb_text = traceback.format_exc()
        logger.error("[FX] 汇率处理失败:\n%s", tb_text)
        if not args.no_wechat:
            try:
                send_error(
                    f"【汇率导出异常 {date_str}】"
                    f"{type(exc).__name__}: {exc}"
                )
            except Exception as we:
                logger.error("[FX] 企业微信错误通知发送失败: %s", we)
        print(f"错误: 汇率处理失败: {exc}", file=sys.stderr)
        return 1

    errors = list(result.get("errors") or [])
    for idx, e in enumerate(errors, start=1):
        logger.warning("[FX] 错误汇总 %d/%d: %s", idx, len(errors), e)

    # 关键数据异常：不上传、不发汇率邮件
    if errors:
        logger.error("[FX] 本次存在 %d 条数据异常，不上传、不发邮件", len(errors))
        if boc_recipients:
            _send_error_report(
                boc_recipients, errors, date_str, tb_text, cc=boc_cc,
            )
        print("错误: 汇率数据异常，未上传、未发邮件", file=sys.stderr)
        return 1

    # 2. 上传 SMB，记录本次真正上传（而非跳过）的文件
    custom_path: Path | None = result["custom_path"]
    local_files = [p for p in (custom_path,) if p]
    newly_uploaded: set[str] = set()

    if resend_mail:
        logger.info("[FX] --resend-mail：跳过 SMB 上传，直接重发邮件")
        print("已跳过 SMB 上传（仅重发邮件）")
    elif not smb_enabled():
        # 未配置 SMB：无从判断是否上传过，按「未上传过」处理
        newly_uploaded = {p.name for p in local_files}
        logger.info(
            "[FX] 未配置 SMB（SMB_SERVER / SMB_USERNAME），跳过上传；"
            "汇率 Excel 已就绪: %s",
            ", ".join(p.name for p in local_files) or "(无)",
        )
    else:
        for local_path in local_files:
            try:
                remote_path = upload_rate_file_to_smb(
                    local_path, date_str, force=args.force,
                )
            except Exception as exc:
                logger.error("[FX] 上传 %s 到 SMB 失败: %s", local_path.name, exc)
                print(
                    f"错误: 上传 {local_path.name} 到 SMB 失败: {exc}",
                    file=sys.stderr,
                )
                if not args.no_wechat:
                    try:
                        send_error(
                            f"【汇率导出异常 {date_str}】SMB 上传失败 "
                            f"({local_path.name}): {exc}"
                        )
                    except Exception as we:
                        logger.error("[FX] 企业微信错误通知发送失败: %s", we)
                return 1
            if remote_path is None:
                logger.info("[FX] %s 远端已存在，未重复上传", local_path.name)
                print(f"已跳过(远端已存在): {local_path.name}")
            else:
                newly_uploaded.add(local_path.name)
                logger.info(
                    "[FX] 已上传到 SMB: %s -> %s", local_path, remote_path,
                )
                print(f"已上传: {local_path} -> {remote_path}")

    # 3. 发邮件：只有本轮新上传过自定义汇率才发（--resend-mail 强制重发）
    if boc_recipients:
        new_custom = bool(custom_path) and custom_path.name in newly_uploaded
        if not new_custom and not resend_mail:
            logger.info(
                "[FX] 自定义汇率本轮已上传过，不发邮件给 BOC_RECIEVER: %s",
                ", ".join(boc_recipients),
            )
            print("自定义汇率本轮已上传过，未发 BOC 邮件")
        else:
            logger.info(
                "[FX] 汇率数据就绪: 自定义 %d 行, 截图 %d 张",
                len(result["custom_rows"]),
                len(result.get("screenshots") or []),
            )
            html_body = _build_email_html(result)
            subject = f"汇率报告 — {result['date_val'].strftime('%Y-%m-%d')}"
            attachments = [custom_path] if custom_path else []
            ratesheet_pdf = result.get("ratesheet_pdf_path")
            if ratesheet_pdf and Path(ratesheet_pdf).exists():
                attachments.append(Path(ratesheet_pdf))
            attachments += [
                s["path"] for s in (result.get("screenshots") or [])
            ]
            sent_at = dt.datetime.now(dt.timezone.utc)
            _send_rate_mail(
                boc_recipients, subject, html_body, attachments, cc=boc_cc,
            )
            try:
                _backup_sent_eml_to_mo(subject, sent_at, date_str)
            except Exception as exc:
                logger.error("[FX] 备份已发送邮件 .eml 到 MO 失败: %s", exc)
                if not args.no_wechat:
                    try:
                        send_error(
                            f"【汇率导出异常 {date_str}】备份已发送邮件 .eml "
                            f"到 MO 失败: {type(exc).__name__}: {exc}"
                        )
                    except Exception as we:
                        logger.error("[FX] 企业微信错误通知发送失败: %s", we)
                return 1
            if resend_mail:
                logger.info("[FX] --resend-mail：跳过 SFTP 同步，避免影响下游")
            else:
                # 自定义汇率 Excel 同步放到 SFTP 的 YYYYMMDD 目录下
                _upload_boc_excel_to_sftp(
                    custom_path, date_str, force=args.force,
                )
    else:
        logger.info("[FX] 未配置收件人（BOC_RECIEVER），本次仅上传不发邮件")

    elapsed = (dt.datetime.now() - started_at).total_seconds()
    logger.info(
        "[FX] 本次运行耗时 %.1fs, 日志文件: %s",
        elapsed, log_file_path() or "(仅控制台)",
    )
    logger.info("===== FX 完成 =====")
    return 0


# -----------------------------------------------------------------------
# 单独更新利率 + 上传 SFTP + 完成通知（baserate-update）
# -----------------------------------------------------------------------

def _already_broadcast_unchanged_today() -> bool:
    """当日日志里是否已经发送过「利率未变化」的完成播报。

    send_finish 成功后本模块会写一条带「利率完成播报已发送」标记的完整文案
    （兼容早期 DEBUG 级别的「完成报告内容」日志）。以此作为同日幂等依据：
    当天已播报过未变化、且本次抓取仍未变化时不再重复播报。

    Returns:
        True 表示当日已播报过未变化；日志路径不可用或读取失败时按 False
        处理并在日志里显式告警（不静默跳过播报）。
    """
    path = log_file_path()
    if path is None:
        logger.debug("[FX] 无日志文件，无法判断是否已播报过未变化")
        return False
    try:
        text = path.read_text(encoding="utf-8", errors="replace")
    except OSError as exc:
        logger.warning("[FX] 读取当日日志失败，按未播报过处理: %s", exc)
        return False
    return any(
        ("利率完成播报已发送" in line or "完成报告内容" in line)
        and "监控中银汇率未变化" in line
        for line in text.splitlines()
    )


def _build_rate_update_finish_text(
    current_rate: float | None,
    previous_rate: float | None,
    sftp_synced: bool = False,
) -> str:
    """构建中银利率监控播报文案。

    上传分支（sftp_synced=False）：
      - 利率变化：监控中银利率变化：5.12500%，前值5.00000%，已上传sftp等待恒生同步
      - 利率未变化：监控中银汇率未变化（5.00000%）
    删除分支（sftp_synced=True，当日已跑过、SFTP 文件已清除）：结尾改为
      「恒生已同步」，不再声称本次上传。

    Args:
        current_rate: 本次利率百分数
        previous_rate: 上次利率百分数，无历史记录时为 None
        sftp_synced: True 表示走的是删除分支（今天已跑过、恒生已同步）

    Returns:
        完成通知文本
    """
    rate_text = (
        f"{current_rate:.5f}%" if current_rate is not None else "未取到"
    )
    changed = (
        previous_rate is not None
        and current_rate is not None
        and round(previous_rate, 6) != round(current_rate, 6)
    )
    if sftp_synced:
        tail = "恒生已同步"
    else:
        tail = "已上传sftp等待恒生同步"
    if changed:
        return (
            f"监控中银利率变化：{rate_text}，"
            f"前值{previous_rate:.5f}%，{tail}"
        )
    if sftp_synced:
        return f"监控中银汇率未变化（{rate_text}），恒生已同步"
    return f"监控中银汇率未变化（{rate_text}）"


def _run_rate_update_mode(args: argparse.Namespace, date_str: str) -> int:
    """单独更新港元最优惠利率 → 按当日本地文件决定上传/删除 → 每次发完成播报。

    幂等标记逻辑（本地当日文件即「今天是否已生成过」）：
      - 运行前 temp/base_rate<yymmdd>.xlsx 已存在 → 今天已跑过一次，删除
        SFTP 上当日 base_rate 文件（清除待处理标记）、不再上传，避免下游
        误以为还有待处理利率；此分支只读取利率供播报，不生成/改写本地文件，
        也不写当日快照；
      - 本地当日文件不存在 → 抓取利率并与历史比较：只有利率变化（或指定
        --force）才生成当日文件并上传到 SFTP 的 <SFTP_DIR>/<YYYYMMDD>/
        （--force 时覆盖远端同名文件）；利率未变化则不生成、不上传；
      - 未配置 SFTP 或删除/上传失败按失败处理，发 send_error、退出码 1。

    播报：每次运行都走 send_finish（FINISH_REPORT_WEBHOOK_KEY）。上传分支文案
    「监控中银汇率未变化（X%）」/「监控中银利率变化：X%，前值Y%，已上传sftp
    等待恒生同步」；删除分支（当日已跑过）结尾改为「恒生已同步」，不再声称
    本次上传。首次运行无历史利率时不播报。--no-wechat 时不发通知。当日日志
    已有「监控中银汇率未变化」的发送记录且本次仍未变化时跳过重复播报。

    Args:
        args: 命令行参数命名空间（用 force / no_wechat）
        date_str: 目标日期 YYYYMMDD

    Returns:
        进程退出码：0 成功，1 失败
    """
    yymmdd = date_str[2:]
    local_today = _TEMP_DIR / f"base_rate{yymmdd}.xlsx"
    # 运行前是否已存在当日本地文件：是则代表今天已生成过 → 只清理远端、不重传
    had_local_today = local_today.exists()
    action = (
        "删除SFTP当日文件(不上传)"
        if had_local_today else "检查利率，有变化才生成上传"
    )
    logger.info(
        "===== 利率更新开始, date=%s, force=%s, 本地当日文件=%s, 本次动作=%s =====",
        date_str, args.force, "已存在" if had_local_today else "不存在", action,
    )

    # 1. 抓取利率与历史比较：删除分支只读不落地；上传分支只在利率变化或
    #    --force 时生成文件，利率未变化不生成、不上传（异常直接失败）
    try:
        result = update_base_rate_only(
            date_str=date_str,
            force=args.force,
            write=not had_local_today,
        )
    except Exception as exc:
        logger.error("[FX] 利率更新失败:\n%s", traceback.format_exc())
        if not args.no_wechat:
            try:
                send_error(
                    f"【利率更新异常 {date_str}】"
                    f"{type(exc).__name__}: {exc}"
                )
            except Exception as we:
                logger.error("[FX] 企业微信错误通知发送失败: %s", we)
        print(f"错误: 利率更新失败: {exc}", file=sys.stderr)
        return 1

    for idx, err in enumerate(result.get("errors") or [], start=1):
        logger.error("[FX] 利率更新错误 %d: %s", idx, err)
    if result.get("errors"):
        if not args.no_wechat:
            try:
                send_error(
                    f"【利率更新异常 {date_str}】"
                    + "；".join(result["errors"])
                )
            except Exception as we:
                logger.error("[FX] 企业微信错误通知发送失败: %s", we)
        print("错误: 利率抓取存在异常，未上传", file=sys.stderr)
        return 1

    base_rate_path: Path | None = result["base_rate_path"]
    current_rate = result["current_rate"]
    previous_rate = result["previous_rate"]

    # 2. 按「运行前当日本地文件是否已存在」决定删除远端标记 / 上传
    if not sftp_enabled():
        logger.error("[FX] 未配置 SFTP（SFTP / SFTP_USER），无法处理 base_rate")
        if not args.no_wechat:
            try:
                send_error(
                    f"【利率更新异常 {date_str}】未配置 SFTP，"
                    f"无法{'删除当日远端利率文件' if had_local_today else '上传 base_rate'}"
                )
            except Exception as we:
                logger.error("[FX] 企业微信错误通知发送失败: %s", we)
        print("错误: 未配置 SFTP，无法处理 base_rate", file=sys.stderr)
        return 1

    if had_local_today:
        # 今天已生成过：删除 SFTP 上当日利率文件，不再上传（清除待处理标记）
        try:
            deleted = delete_rate_file(date_str)
        except Exception as exc:
            logger.error("[FX] 删除 SFTP 当日利率文件失败: %s", exc)
            if not args.no_wechat:
                try:
                    send_error(
                        f"【利率更新异常 {date_str}】删除 SFTP 当日利率文件失败: {exc}"
                    )
                except Exception as we:
                    logger.error("[FX] 企业微信错误通知发送失败: %s", we)
            print(f"错误: 删除 SFTP 当日利率文件失败: {exc}", file=sys.stderr)
            return 1
        if deleted:
            logger.info("[FX] 当日已跑过，已删除 SFTP 上当日利率文件，不再上传")
            print("当日已跑过: 已删除 SFTP 上当日利率文件，不再上传")
        else:
            logger.info("[FX] 当日已跑过，SFTP 上无当日利率文件，无需删除")
            print("当日已跑过: SFTP 上无当日利率文件，未上传")
    else:
        # 本地当日文件不存在：只有利率变化（或 --force）生成了文件才上传
        if base_rate_path is None:
            logger.info(
                "[FX] 利率未变化，未生成 base_rate，跳过 SFTP 上传 (date=%s)",
                date_str,
            )
            print("利率未变化: 未生成 base_rate，未上传")
        elif not base_rate_path.exists():
            # 声称生成了文件却不存在属于真实异常，不做兜底
            logger.error("[FX] 本地当日利率文件未生成，无法上传: %s", base_rate_path)
            if not args.no_wechat:
                try:
                    send_error(
                        f"【利率更新异常 {date_str}】本地当日利率文件未生成，无法上传"
                    )
                except Exception as we:
                    logger.error("[FX] 企业微信错误通知发送失败: %s", we)
            print("错误: 本地当日利率文件未生成，无法上传", file=sys.stderr)
            return 1
        else:
            try:
                remote_path = upload_rate_file(
                    base_rate_path, date_str, force=args.force,
                )
            except Exception as exc:
                logger.error("[FX] 上传 %s 到 SFTP 失败: %s", base_rate_path.name, exc)
                if not args.no_wechat:
                    try:
                        send_error(
                            f"【利率更新异常 {date_str}】SFTP 上传失败 "
                            f"({base_rate_path.name}): {exc}"
                        )
                    except Exception as we:
                        logger.error("[FX] 企业微信错误通知发送失败: %s", we)
                print(f"错误: 上传 {base_rate_path.name} 到 SFTP 失败: {exc}", file=sys.stderr)
                return 1
            if remote_path is None:
                logger.info("[FX] %s 远端已存在，未重复上传", base_rate_path.name)
                print(f"已跳过(远端已存在): {base_rate_path.name}")
            else:
                logger.info(
                    "[FX] 已上传到 SFTP: %s -> %s", base_rate_path, remote_path,
                )
                print(f"已上传: {base_rate_path} -> {remote_path}")

    # 3. 播报完成通知（成功用 FINISH key）；首次运行无历史利率时不播报。
    #    当日已播报过「未变化」且本次仍未变化时不重复播报。
    if not args.no_wechat:
        if previous_rate is None:
            logger.info(
                "[FX] 无历史利率记录（首次运行），不发送完成播报",
            )
        else:
            rate_changed = (
                current_rate is not None
                and round(previous_rate, 6) != round(current_rate, 6)
            )
            if not rate_changed and _already_broadcast_unchanged_today():
                logger.info(
                    "[FX] 当日已播报过利率未变化，本次同样未变化，跳过重复播报 "
                    "(%.5f%%)",
                    current_rate,
                )
            else:
                text = _build_rate_update_finish_text(
                    current_rate, previous_rate, sftp_synced=had_local_today,
                )
                try:
                    send_finish(text)
                except Exception as exc:
                    logger.error("[FX] 完成通知发送失败: %s", exc)
                    try:
                        send_error(
                            f"【利率更新异常 {date_str}】完成通知发送失败: {exc}"
                        )
                    except Exception as we:
                        logger.error("[FX] 企业微信错误通知发送失败: %s", we)
                    return 1
                # 成功后落一条完整文案到当日日志，供同日后续运行做幂等判断
                logger.info("[FX] 利率完成播报已发送: %s", text)

    logger.info("===== 利率更新完成(%s) =====", action)
    return 0


def rate_update_main() -> None:
    """baserate-update 命令入口：只更新利率 → 上传 SFTP → 发送完成播报。"""
    parser = argparse.ArgumentParser(description="更新港元最优惠利率并上传 SFTP")
    parser.add_argument(
        "--date", "-d",
        help="指定日期 YYYYMMDD，默认今天",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="强制生成 base_rate<yymmdd>.xlsx，并覆盖 SFTP 上当日同名文件；"
             "不影响「当日已跑过则删除远端、不上传」的判定",
    )
    parser.add_argument(
        "--no-wechat",
        action="store_true",
        help="不发送企业微信通知（错误与完成报告）",
    )
    parser.add_argument(
        "--log-level",
        help="日志级别 DEBUG/INFO/WARNING/ERROR，默认 INFO（也可用 LOG_LEVEL）",
    )
    parser.add_argument(
        "--log-dir",
        help="日志目录，默认 ./logs（也可用 LOG_DIR）",
    )
    args = parser.parse_args()

    setup_logging(level=args.log_level, log_dir=args.log_dir, force=True)
    logger.info(
        "[FX] 命令行参数(rate-update): date=%s, force=%s, no_wechat=%s, "
        "log_level=%s",
        args.date or "(今天)", args.force, args.no_wechat,
        args.log_level or "(默认 INFO)",
    )
    logger.info("[FX] 日志文件: %s", log_file_path() or "(仅控制台)")

    date_str = args.date or dt.date.today().strftime("%Y%m%d")
    try:
        _date_display(date_str)
    except ValueError:
        logger.error("日期格式不正确 %s (应为 YYYYMMDD)", date_str)
        print(f"错误: 日期格式不正确 {date_str} (应为 YYYYMMDD)", file=sys.stderr)
        sys.exit(1)

    sys.exit(_run_rate_update_mode(args, date_str))


def fis_standard_fx_main() -> None:
    """fis-standard-fx 命令入口：抓 BOCHK 生成 FIS_Standard_FX 并上传到共享盘。"""
    parser = argparse.ArgumentParser(
        description="从当日快照原始牌价生成 FIS_Standard_FX_yyyymmdd.xlsx 并上传共享盘"
    )
    parser.add_argument(
        "--date", "-d",
        help="指定日期 YYYYMMDD，默认今天",
    )
    parser.add_argument(
        "--fresh",
        action="store_true",
        help="去 BOCHK 重新抓取原始牌价并写回当日快照（默认从 temp 快照读取）",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="覆盖共享盘上已存在的同名文件（默认同大小则跳过）",
    )
    parser.add_argument(
        "--no-wechat",
        action="store_true",
        help="不发送企业微信错误通知",
    )
    parser.add_argument(
        "--log-level",
        help="日志级别 DEBUG/INFO/WARNING/ERROR，默认 INFO（也可用 LOG_LEVEL）",
    )
    parser.add_argument(
        "--log-dir",
        help="日志目录，默认 ./logs（也可用 LOG_DIR）",
    )
    args = parser.parse_args()

    setup_logging(level=args.log_level, log_dir=args.log_dir, force=True)
    logger.info(
        "[FX] 命令行参数(fis-standard-fx): date=%s, fresh=%s, force=%s, "
        "no_wechat=%s, log_level=%s",
        args.date or "(今天)", args.fresh, args.force, args.no_wechat,
        args.log_level or "(默认 INFO)",
    )
    logger.info("[FX] 日志文件: %s", log_file_path() or "(仅控制台)")

    date_str = args.date or dt.date.today().strftime("%Y%m%d")
    try:
        _date_display(date_str)
    except ValueError:
        logger.error("日期格式不正确 %s (应为 YYYYMMDD)", date_str)
        print(f"错误: 日期格式不正确 {date_str} (应为 YYYYMMDD)", file=sys.stderr)
        sys.exit(1)

    try:
        result = generate_fis_standard_fx_only(
            date_str=date_str,
            send_error_notify=not args.no_wechat,
            force=args.force,
            fresh=args.fresh,
        )
    except Exception as exc:
        logger.error("[FX] FIS 标准汇率生成失败:\n%s", traceback.format_exc())
        if not args.no_wechat:
            try:
                send_error(
                    f"【FIS 标准汇率异常 {date_str}】"
                    f"{type(exc).__name__}: {exc}"
                )
            except Exception as we:
                logger.error("[FX] 企业微信错误通知发送失败: %s", we)
        print(f"错误: FIS 标准汇率生成失败: {exc}", file=sys.stderr)
        sys.exit(1)

    paths = result["fis_standard_fx_path"] or []
    if isinstance(paths, str):
        paths = [paths]
    if paths:
        print("已上传到共享盘:\n  " + "\n  ".join(paths))
    if result.get("errors"):
        for err in result["errors"]:
            print(f"错误: {err}", file=sys.stderr)
        sys.exit(1)
    sys.exit(0)


if __name__ == "__main__":
    main()
