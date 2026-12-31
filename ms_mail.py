"""
ms_mail.py - 通过 Microsoft Graph API 发送邮件
================================================

使用 client credentials flow 获取 access token，
通过 Graph API 以指定邮箱身份发送邮件（含附件）。

所需环境变量（通过 ms_graph 模块读取）：
  MS_TENANT_ID     - Azure AD 租户 ID
  MS_CLIENT_ID     - 应用注册的 client ID
  MS_CLIENT_SECRET - 应用注册的 client secret
  SENDER           - 发件邮箱地址
  BOC_RECIEVER     - 收件邮箱地址（BOCHK 汇率报告），
                     也支持 BOC_RECEIVER 拼写
  BOC_CC           - 抄送邮箱地址，可选

收件人 / 抄送人环境变量都支持多个邮箱地址，用 , 或 ; 分隔，
统一转换为 Graph API 的 toRecipients / ccRecipients 列表
（即一封邮件多个收件人、多个抄送人）。
"""

from __future__ import annotations

import base64
import datetime as dt
from pathlib import Path

from log_setup import get_logger
from ms_graph import get_access_token, MS_MAILBOX

logger = get_logger(__name__)

_GRAPH_BASE = "https://graph.microsoft.com/v1.0"


def _read_file_b64(path: Path) -> str:
    """读取文件并返回 base64 编码字符串。

    Args:
        path: 文件路径

    Returns:
        base64 编码的文件内容字符串
    """
    data = path.read_bytes()
    return base64.b64encode(data).decode("ascii")


def _build_attachment(path: Path) -> dict:
    """构建 Graph API 邮件附件 JSON 结构。

    Args:
        path: 附件文件路径

    Returns:
        附件字典，含 @odata.type / name / contentType / contentBytes
    """
    if not path.exists():
        logger.error("[MS Mail] 附件文件不存在: %s", path)
    else:
        logger.debug(
            "[MS Mail] 读取附件: %s (%.0f KB)",
            path.name, path.stat().st_size / 1024,
        )
    return {
        "@odata.type": "#microsoft.graph.fileAttachment",
        "name": path.name,
        "contentType": _guess_content_type(path.suffix),
        "contentBytes": _read_file_b64(path),
    }


def _guess_content_type(suffix: str) -> str:
    """根据文件扩展名猜测 MIME 类型。

    Args:
        suffix: 文件扩展名（含点，如 .xlsx）

    Returns:
        MIME 类型字符串
    """
    mapping = {
        ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".xls": "application/vnd.ms-excel",
        ".csv": "text/csv",
        ".pdf": "application/pdf",
        ".txt": "text/plain",
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".gif": "image/gif",
    }
    return mapping.get(suffix.lower(), "application/octet-stream")


def _clean_addresses(addresses: list[str] | None) -> list[str]:
    """清洗邮箱地址列表：去空白 / 引号，丢弃空字符串。

    Args:
        addresses: 原始邮箱地址列表，可为 None

    Returns:
        清洗后的邮箱地址列表
    """
    return [
        a.strip().strip('"').strip("'")
        for a in (addresses or [])
        if a and a.strip()
    ]


def send_mail(
    subject: str,
    body_html: str,
    recipients: list[str],
    attachments: list[Path] | None = None,
    sender: str | None = None,
    cc_recipients: list[str] | None = None,
) -> dict:
    """通过 Microsoft Graph API 发送邮件。

    使用 client credentials flow，以 sender 邮箱身份发送。
    需要 Mail.Send 应用级权限（application permission）。

    Args:
        subject: 邮件主题
        body_html: 邮件正文 HTML 内容
        recipients: 收件人邮箱地址列表
        attachments: 附件文件路径列表
        sender: 发件邮箱地址，None 则使用 MS_MAILBOX/SENDER
        cc_recipients: 抄送人邮箱地址列表，None / 空表示不抄送；
            已在收件人中的地址会自动去重，不会重复出现在抄送里

    Returns:
        Graph API 返回的 JSON 字典
    """
    token = get_access_token()
    mbox = sender or MS_MAILBOX
    if not mbox:
        raise RuntimeError("未指定发件邮箱地址 (MS_MAILBOX/SENDER 未配置)")

    recipients = _clean_addresses(recipients)
    if not recipients:
        raise ValueError("收件人为空，无法发送邮件")

    to_recipients = [
        {"emailAddress": {"address": addr}}
        for addr in recipients
    ]

    # 抄送：去掉已在收件人中的地址，避免同一个人同时收到收件和抄送
    to_lower = {addr.lower() for addr in recipients}
    cc: list[str] = []
    for addr in _clean_addresses(cc_recipients):
        if addr.lower() in to_lower:
            logger.debug("[MS Mail] 抄送地址已在收件人中，跳过: %s", addr)
            continue
        to_lower.add(addr.lower())
        cc.append(addr)
    cc_recipients_payload = [
        {"emailAddress": {"address": addr}} for addr in cc
    ]

    message: dict = {
        "subject": subject,
        "body": {
            "contentType": "HTML",
            "content": body_html,
        },
        "toRecipients": to_recipients,
    }
    if cc_recipients_payload:
        message["ccRecipients"] = cc_recipients_payload

    if attachments:
        message["attachments"] = [_build_attachment(p) for p in attachments]

    url = f"{_GRAPH_BASE}/users/{mbox}/sendMail"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
    }
    payload = {"message": message, "saveToSentItems": True}

    logger.info(
        "[MS Mail] 发送邮件: from=%s, to=%s, cc=%s, subject=%s, attachments=%d",
        mbox, recipients, cc or "(无)", subject, len(attachments or []),
    )
    logger.debug("[MS Mail] 请求地址: %s", url)
    for path in attachments or []:
        path = Path(path)
        if not path.exists():
            logger.warning("[MS Mail] 附件不存在，将被跳过: %s", path)
        else:
            logger.debug(
                "[MS Mail] 附件: %s (%.0f KB)",
                path.name, path.stat().st_size / 1024,
            )

    import requests
    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=60)
    except Exception as exc:
        logger.error(
            "[MS Mail] 邮件发送请求异常 (%s: %s)", type(exc).__name__, exc
        )
        raise
    if not resp.ok:
        logger.error(
            "[MS Mail] 邮件发送失败: %s %s", resp.status_code, resp.text[:500]
        )
        resp.raise_for_status()

    logger.info("[MS Mail] 邮件发送成功 (HTTP %s)", resp.status_code)
    return {"status": "ok", "status_code": resp.status_code}


def fetch_sent_eml(
    subject: str,
    sent_after: dt.datetime | None = None,
    mailbox: str | None = None,
    max_wait: float = 90.0,
    poll_interval: float = 3.0,
) -> bytes:
    """从已发送邮件中取回刚发出邮件的 .eml 原件（RFC 822 MIME 字节）。

    Graph 的 sendMail 只返回 202、不带 message id，因此按主题与发送时间
    从 SentItems 倒序定位刚发出的那封，再用 /messages/{id}/$value 取 MIME 原文。
    需要 Mail.Read 应用级权限（与 ms_graph 读取邮件一致），且 sendMail 时
    saveToSentItems=True（当前已开启）。

    202 是异步受理，邮件落库到 SentItems 有延迟（通常数秒），因此按
    poll_interval 轮询直到找到或超过 max_wait，既确认邮件确实已发出，
    也避免立即查一次就报「未找到」。超时仍找不到则抛 RuntimeError，
    不做静默兜底。

    Args:
        subject: 邮件主题（精确匹配）
        sent_after: 发送时刻（UTC）；只接受 sentDateTime 不早于此值减去 60 秒
            容忍时钟偏差的邮件，避免取到当日更早的同主题邮件。None 表示不限
        mailbox: 发件邮箱地址，None 则使用 MS_MAILBOX/SENDER
        max_wait: 轮询等待上限（秒），默认 90
        poll_interval: 每次轮询间隔（秒），默认 3

    Returns:
        .eml 原始字节内容

    Raises:
        RuntimeError: 等待超时仍未找到匹配邮件，或 .eml 内容异常/请求失败
    """
    import time

    import requests

    token = get_access_token()
    mbox = mailbox or MS_MAILBOX
    if not mbox:
        raise RuntimeError("未指定发件邮箱地址 (MS_MAILBOX/SENDER 未配置)")

    headers = {"Authorization": f"Bearer {token}"}
    list_url = f"{_GRAPH_BASE}/users/{mbox}/mailFolders/sentitems/messages"
    params = {
        "$select": "id,subject,sentDateTime",
        "$orderby": "sentDateTime desc",
        "$top": "20",
    }

    cutoff = None
    if sent_after is not None:
        if sent_after.tzinfo is None:
            sent_after = sent_after.replace(tzinfo=dt.timezone.utc)
        cutoff = sent_after - dt.timedelta(seconds=60)

    started = time.monotonic()
    attempt = 0
    message_id = None
    while True:
        attempt += 1
        try:
            resp = requests.get(list_url, headers=headers, params=params, timeout=30)
        except Exception as exc:
            raise RuntimeError(
                f"查询已发送邮件异常 ({type(exc).__name__}: {exc})"
            ) from exc
        if not resp.ok:
            raise RuntimeError(
                f"查询已发送邮件失败: {resp.status_code} {resp.text[:500]}"
            )

        for msg in resp.json().get("value", []):
            if msg.get("subject") != subject:
                continue
            if cutoff is not None:
                sent_str = msg.get("sentDateTime") or ""
                try:
                    sent_dt = dt.datetime.fromisoformat(sent_str.replace("Z", "+00:00"))
                except ValueError:
                    logger.warning("[MS Mail] 无法解析已发送时间: %s", sent_str)
                    continue
                if sent_dt.tzinfo is None:
                    sent_dt = sent_dt.replace(tzinfo=dt.timezone.utc)
                if sent_dt < cutoff:
                    continue
            message_id = msg.get("id")
            if message_id:
                break

        if message_id:
            logger.info(
                "[MS Mail] 已在 SentItems 确认邮件已发送 (第 %d 次查询, 等待 %.1fs): subject=%s",
                attempt, time.monotonic() - started, subject,
            )
            break

        elapsed = time.monotonic() - started
        if elapsed >= max_wait:
            raise RuntimeError(
                f"未在 SentItems 中找到刚发送的邮件 (等待 {elapsed:.1f}s, "
                f"查询 {attempt} 次): subject={subject!r}, sent_after={sent_after}"
            )
        wait = min(poll_interval, max_wait - elapsed)
        logger.info(
            "[MS Mail] SentItems 尚未出现刚发送邮件，%.1fs 后重试 "
            "(第 %d 次, 已等待 %.1fs): subject=%s",
            wait, attempt, elapsed, subject,
        )
        time.sleep(wait)

    eml_url = f"{_GRAPH_BASE}/users/{mbox}/messages/{message_id}/$value"
    try:
        eml_resp = requests.get(eml_url, headers=headers, timeout=60)
    except Exception as exc:
        raise RuntimeError(
            f"下载已发送邮件 .eml 异常 ({type(exc).__name__}: {exc})"
        ) from exc
    if not eml_resp.ok:
        raise RuntimeError(
            f"下载已发送邮件 .eml 失败: {eml_resp.status_code} "
            f"{eml_resp.text[:500]}"
        )
    content = eml_resp.content
    if not content or b"From:" not in content[:8192]:
        raise RuntimeError(
            f"已发送邮件 .eml 内容异常 (message_id={message_id}, "
            f"{len(content or b'')} 字节)"
        )
    logger.info(
        "[MS Mail] 取回已发送邮件 .eml: subject=%s, message_id=%s, %d 字节",
        subject, message_id, len(content),
    )
    return content
