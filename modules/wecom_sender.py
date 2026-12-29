"""企业微信群机器人 webhook 发送（v1.8.0）。

纯 HTTP 发送，不依赖微信客户端，供监控轮询任务作为独立发送渠道：
- send_text    → 文本消息（超 2000 字符截断，企微 text 上限 2048 字节）
- send_file    → 先 upload_media(type=file) 拿 media_id，再发文件消息
- send_image   → 先 upload_media(type=image) 拿 media_id，再发图片消息
- send_failure_notice → 发送失败摘要文本

判定：响应 JSON 的 errcode == 0 为成功（errcode 非 0 时 errmsg 为失败原因）。
upload_media 的 URL 由 webhook 推导：/webhook/send → /webhook/upload_media 并追加 &type=xxx。
"""
import logging
import mimetypes
import os

logger = logging.getLogger("ExcelSendWx.wecom")

TEXT_MAX_CHARS = 2000  # 企微 text 上限 2048 字节，按字符截断留余量
IMAGE_MAX_BYTES = 2 * 1024 * 1024  # 企微图片消息上限 2MB


def _err(detail: str) -> tuple:
    logger.warning("企微 webhook 发送失败: %s", detail)
    return False, detail


def _post_json(webhook: str, payload: dict, timeout: float):
    """POST 一次企微 webhook，返回 (ok, detail)。"""
    import requests
    try:
        resp = requests.post(webhook, json=payload, timeout=timeout)
    except Exception as exc:
        return False, f"网络异常: {exc!r}"
    try:
        body = resp.json()
    except ValueError:
        return False, f"响应非 JSON: {resp.text[:120]}"
    if body.get("errcode") != 0:
        return False, f"errcode={body.get('errcode')} errmsg={body.get('errmsg')}"
    return True, "ok"


def _guess_mime(path: str, media_type: str) -> str:
    """按扩展名推断上传的 Content-Type。

    企微 upload_media 会按 multipart 里的 Content-Type 校验媒体类型：
    统一写 application/octet-stream 会被判 errcode=40004 invalid media type。
    """
    guessed = mimetypes.guess_type(path)[0]
    if guessed:
        return guessed
    return "image/png" if media_type == "image" else "application/octet-stream"


def _upload_media(webhook: str, path: str, media_type: str, timeout: float):
    """上传临时素材（file/image），返回 (ok, media_id or detail)。"""
    import requests
    if not webhook or not os.path.isfile(path):
        return False, "webhook 为空或文件不存在"
    if media_type == "image":
        size = os.path.getsize(path)
        if size > IMAGE_MAX_BYTES:
            return False, (
                f"图片 {size / 1024 / 1024:.1f}MB 超过企业微信 2MB 上限，"
                "请减少列数或缩短内容")
    upload_url = webhook.replace("/webhook/send", "/webhook/upload_media")
    sep = "&" if "?" in upload_url else "?"
    upload_url = f"{upload_url}{sep}type={media_type}"
    try:
        with open(path, "rb") as fh:
            resp = requests.post(
                upload_url,
                files={"media": (os.path.basename(path), fh,
                                 _guess_mime(path, media_type))},
                timeout=timeout,
            )
    except Exception as exc:
        return False, f"上传失败（{media_type}）: {exc!r}"
    try:
        body = resp.json()
    except ValueError:
        return False, f"上传响应非 JSON: {resp.text[:120]}"
    if body.get("errcode") != 0:
        detail = (f"上传 errcode={body.get('errcode')} "
                  f"errmsg={body.get('errmsg')}")
        if body.get("errcode") == 40004:
            detail += "（机器人可能只允许 file 类型上传，将自动改用文件方式）"
        return False, detail
    media_id = body.get("media_id")
    if not media_id:
        return False, "上传成功但未返回 media_id"
    return True, media_id


def send_text(webhook: str, content: str, timeout: float = 15.0) -> tuple:
    """发送文本消息到企微群，返回 (ok, detail)。"""
    content = str(content or "")
    if len(content) > TEXT_MAX_CHARS:
        content = content[:TEXT_MAX_CHARS] + "\n…(内容过长已截断)"
    if not content.strip():
        return True, "空内容，跳过"
    return _post_json(webhook, {"msgtype": "text", "text": {"content": content}},
                      timeout)


def send_file(webhook: str, path: str, timeout: float = 30.0) -> tuple:
    """上传并发送文件消息，返回 (ok, detail)。"""
    ok, media = _upload_media(webhook, path, "file", timeout)
    if not ok:
        return _err(media)
    return _post_json(webhook, {"msgtype": "file", "file": {"media_id": media}},
                      timeout)


def send_image(webhook: str, path: str, timeout: float = 30.0) -> tuple:
    """发送图片消息，返回 (ok, detail)。

    按官方文档（消息推送 91770）：image 消息用 base64 + md5 直发，
    不需要 upload_media（该接口的 type 只支持 voice/file，没有 image）。
    图片 base64 编码前不能超过 2MB，支持 JPG/PNG。
    直发失败时兜底用 type=file 上传 + 文件消息，至少把内容发出去。
    """
    import base64
    import hashlib

    if not webhook or not os.path.isfile(path):
        return False, "webhook 为空或图片不存在"
    with open(path, "rb") as fh:
        raw = fh.read()
    if not raw:
        return False, "图片内容为空"
    if len(raw) > IMAGE_MAX_BYTES:
        return _err(f"图片 {len(raw) / 1024 / 1024:.1f}MB 超过企业微信 2MB 上限，"
                    "请减少列数或缩短内容")
    payload = {
        "msgtype": "image",
        "image": {
            "base64": base64.b64encode(raw).decode(),
            "md5": hashlib.md5(raw).hexdigest(),
        },
    }
    ok, detail = _post_json(webhook, payload, timeout)
    if ok:
        return True, "ok"

    # 兜底：按文件上传（type=file 是官方支持的），以文件消息发送同一张图
    ok2, media = _upload_media(webhook, path, "file", timeout)
    if not ok2:
        return _err(f"图片发送失败（{detail}）；文件方式也失败（{media}）")
    ok3, detail3 = _post_json(
        webhook, {"msgtype": "file", "file": {"media_id": media}}, timeout)
    if ok3:
        logger.warning("企微图片直发失败（%s），已改用文件方式发送", detail)
        return True, "已按文件方式发送图片（图片消息被拒绝）"
    return _err(f"图片直发失败（{detail}），文件方式失败（{detail3}）")


def send_failure_notice(webhook: str, lines, timeout: float = 15.0) -> tuple:
    """发送失败摘要文本（多行内容），返回 (ok, detail)。"""
    content = "\n".join(str(x) for x in lines if str(x).strip())
    return send_text(webhook, content, timeout=timeout)
