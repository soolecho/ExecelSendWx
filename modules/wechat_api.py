# -*- coding: utf-8 -*-
"""微信 HTTP 接口网关（供外部程序调用）。

对外接口（全部挂在网页服务的 /api/wechat/ 下，沿用网页登录鉴权）：

- 读：群列表 / 会话列表 / 聊天记录（含增量）；
- 写：发文字、图片、视频、文件（支持文字+文件合并成一条）；
- 监听：轮询指定群或个人，新消息 POST 到回调地址。

实现全部复用项目现有自动化方案：
- 读消息用 ``wechatauto.db.WeChatDB`` 直读微信 4.x 本地加密库（不依赖窗口）；
- 发送用 ``modules.wechat_sender.WeChatSender``（UIA + 剪贴板），
  与手动/定时/监控共用全局批次锁，不会和现有任务抢微信窗口；
- 监听用 ``wechatauto.db.Listener`` 增量轮询（水位落盘，重启不重复推送）。
"""

from __future__ import annotations

import json
import logging
import os
import threading
import time
import urllib.request
from typing import Dict, List

logger = logging.getLogger("ExcelSendWx.wechat_api")

CHATROOM_SUFFIX = "@chatroom"
DB_WAIT_TIMEOUT = 30.0      # 首次初始化（提取密钥）等待上限（秒）
DB_RETRY_INTERVAL = 60.0    # 初始化失败后多久允许重试（秒）
SEND_QUEUE_TIMEOUT = 180.0  # 排队等微信窗口的最长时间（秒）
WEBHOOK_TIMEOUT = 8.0       # 回调 POST 超时（秒）


class WeChatApiError(Exception):
    """带 HTTP 状态码的业务异常。"""

    def __init__(self, message: str, status: int = 400):
        super().__init__(message)
        self.status = status


class WeChatGateway:
    """微信读写网关。所有方法都可在 HTTP 线程直接调用（内部自行加锁）。"""

    def __init__(self):
        self._db = None
        self._self_info: Dict[str, str] = {}
        self._db_error = ""
        self._db_loading = False
        self._db_ts = 0.0
        self._db_lock = threading.Lock()
        # 发送串行：一个 HTTP 线程一次只驱动一个发送动作
        self._send_lock = threading.Lock()
        # 监听状态
        self._listener = None
        self._listen_lock = threading.Lock()
        self._listen_chats: List[str] = []
        self._listen_callback = ""
        self._listen_interval = 2.0
        self._pushed = 0
        self._listen_error = ""
        self._last_msg_ts = 0.0

    # ------------------------------------------------------------------
    # 数据库（微信本地库）
    # ------------------------------------------------------------------
    def _start_db_load(self) -> None:
        with self._db_lock:
            if self._db is not None or self._db_loading:
                return
            # 失败后冷却一段时间再重试，避免每次请求都去扫微信进程内存
            if self._db_error and time.time() - self._db_ts < DB_RETRY_INTERVAL:
                return
            self._db_loading = True
        threading.Thread(
            target=self._load_db, name="wechat-db-load", daemon=True).start()

    def _load_db(self) -> None:
        try:
            from wechatauto.db import WeChatDB
            db = WeChatDB()
            info = db.get_self_info()
            account = {
                "wxid": str(info.get("username") or db.wxid),
                "nick_name": str(info.get("nick_name") or ""),
                "account_dir": db.account,
            }
            with self._db_lock:
                self._db = db
                self._self_info = account
                self._db_error = ""
            logger.info("[wechat-api] 微信数据库就绪：%s", account)
        except Exception as exc:
            with self._db_lock:
                self._db = None
                self._db_error = str(exc) or exc.__class__.__name__
                self._db_ts = time.time()
            logger.warning("[wechat-api] 微信数据库初始化失败：%s", exc)
        finally:
            with self._db_lock:
                self._db_loading = False

    def database(self, timeout: float = DB_WAIT_TIMEOUT):
        """取数据库实例；首次调用会在后台提取密钥并等待就绪。"""
        self._start_db_load()
        deadline = time.time() + max(1.0, float(timeout))
        while True:
            with self._db_lock:
                if self._db is not None:
                    return self._db
                if self._db_error:
                    raise WeChatApiError(
                        "微信数据库初始化失败：%s" % self._db_error, 503)
            if time.time() >= deadline:
                raise WeChatApiError(
                    "微信数据库仍在初始化，请稍后重试（首次需从微信进程提取密钥）", 503)
            time.sleep(0.2)

    # ------------------------------------------------------------------
    # 状态
    # ------------------------------------------------------------------
    def status(self) -> dict:
        # 状态接口顺带触发初始化，调用方第一次访问即可开始加载
        self._start_db_load()
        with self._db_lock:
            ready = self._db is not None
            loading = self._db_loading
            error = self._db_error
            account = dict(self._self_info)
        return {
            "ok": True,
            "ready": ready,
            "loading": loading,
            "error": error,
            "account": account,
            "listen": self.listen_status(),
        }

    # ------------------------------------------------------------------
    # 读：群 / 会话 / 消息
    # ------------------------------------------------------------------
    def groups(self) -> dict:
        db = self.database()
        items = []
        for g in db.get_groups():
            items.append({
                "username": g.get("username", ""),
                "name": g.get("name", ""),
                "owner": g.get("owner", ""),
                "member_count": int(g.get("member_count") or 0),
            })
        items.sort(key=lambda x: x["name"])
        return {"ok": True, "count": len(items), "items": items}

    def sessions(self, limit: int = 100) -> dict:
        try:
            limit = max(1, min(int(limit), 500))
        except (TypeError, ValueError):
            limit = 100
        db = self.database()
        nicks = db.nickname_map()
        items = []
        for s in db.get_sessions(limit=limit):
            username = str(s.get("username") or "")
            items.append({
                "username": username,
                "name": self._text(nicks.get(username) or username),
                "is_group": username.endswith(CHATROOM_SUFFIX),
                "unread": int(s.get("unread") or 0),
                "summary": self._text(s.get("summary") or ""),
                "last_time": int(s.get("last_time") or 0),
            })
        return {"ok": True, "count": len(items), "items": items}

    def messages(self, chat: str, limit=50, offset=0, since_seq=None) -> dict:
        """读聊天记录。

        since_seq 传入时返回「比该水位新」的消息（升序，供增量轮询）；
        不传则按 offset/limit 分页返回最近消息（升序）。
        """
        chat = str(chat or "").strip()
        if not chat:
            raise WeChatApiError("请提供 chat（群名 / 群 wxid / 会话 username）")
        try:
            limit = max(1, min(int(limit), 500))
        except (TypeError, ValueError):
            limit = 50
        try:
            offset = max(0, int(offset))
        except (TypeError, ValueError):
            offset = 0
        db = self.database()
        username = self.resolve_username(db, chat)
        if since_seq is not None and str(since_seq).strip() != "":
            try:
                since = max(0, int(since_seq))
            except (TypeError, ValueError):
                raise WeChatApiError("since_seq 必须是整数")
            rows = db.get_new_messages(username, since_seq=since, limit=limit)
        else:
            rows = list(reversed(db.get_messages(username, limit, offset)))
        nicks = db.nickname_map()
        items = [self._msg_view(r, nicks) for r in rows]
        return {
            "ok": True,
            "count": len(items),
            "chat": {
                "username": username,
                "name": self._text(nicks.get(username) or username),
            },
            "items": items,
        }

    # ------------------------------------------------------------------
    # 写：发送
    # ------------------------------------------------------------------
    def send(self, chat: str, text: str = "", file_paths=None) -> dict:
        """发送文字 / 图片 / 视频 / 文件；文字与文件可合并成一条消息。"""
        chat = str(chat or "").strip()
        if not chat:
            raise WeChatApiError("请提供 chat（群名 / 群 wxid / 会话 username）")
        text = str(text or "")
        paths = [p for p in (file_paths or []) if p]
        for path in paths:
            if not os.path.isfile(path):
                raise WeChatApiError("文件不存在：%s" % os.path.basename(path))
        if not text.strip() and not paths:
            raise WeChatApiError("请提供 text 或 files")

        recipient = self._recipient_name(chat)
        from .wechat_sender import WeChatSender

        with self._send_lock:
            deadline = time.time() + SEND_QUEUE_TIMEOUT

            def _should_stop() -> bool:
                return time.time() > deadline

            acquired = WeChatSender.acquire_batch(
                log_fn=logger.info, should_stop=_should_stop)
            if not acquired:
                raise WeChatApiError("微信正忙于其他发送任务，请稍后重试", 503)
            try:
                sender = WeChatSender.shared_instance()
                if paths and text.strip():
                    ok = sender.send_text_and_files(text, paths, recipient)
                elif paths:
                    ok = sender.send_files_batch(paths, recipient)
                else:
                    ok = sender.send_message(text, recipient)
            finally:
                WeChatSender.release_batch()
        if not ok:
            raise WeChatApiError(
                "发送失败（微信窗口未就绪或找不到该联系人），详见程序日志", 502)
        return {
            "ok": True,
            "chat": {"username": chat, "name": recipient},
            "sent": {"text": bool(text.strip()), "files": len(paths)},
        }

    # ------------------------------------------------------------------
    # 监听（新消息回调）
    # ------------------------------------------------------------------
    def listen_start(self, chats=None, callback_url: str = "",
                     interval=2.0) -> dict:
        try:
            interval = float(interval or 2.0)
        except (TypeError, ValueError):
            interval = 2.0
        interval = max(1.0, min(interval, 30.0))
        callback_url = str(callback_url or "").strip()
        if callback_url and not callback_url.lower().startswith(
                ("http://", "https://")):
            raise WeChatApiError("callback_url 必须是 http:// 或 https:// 地址")
        db = self.database()
        with self._listen_lock:
            if self._listener is not None:
                raise WeChatApiError("监听已在运行，请先停止")
        from wechatauto.db import Listener

        listener = Listener(db, interval=interval)
        targets: List[str] = []
        for raw in (chats or []):
            raw = str(raw or "").strip()
            if not raw:
                continue
            username = self.resolve_username(db, raw)
            if username:
                targets.append(username)
                listener.add_listener(username, self._on_new_message)
        if not targets:
            # 未指定会话 = 监听全部（含运行中新建的群）
            listener.add_all(self._on_new_message, discover=True)
        listener.start()
        with self._listen_lock:
            self._listener = listener
            self._listen_chats = targets
            self._listen_callback = callback_url
            self._listen_interval = interval
            self._pushed = 0
            self._listen_error = ""
        logger.info("[wechat-api] 开始监听：%s", targets or "全部会话")
        return {"ok": True, "listen": self.listen_status()}

    def listen_stop(self) -> dict:
        with self._listen_lock:
            listener = self._listener
            self._listener = None
        if listener is not None:
            try:
                listener.stop()
            except Exception as exc:
                logger.warning("[wechat-api] 停止监听异常：%s", exc)
        with self._listen_lock:
            self._listen_chats = []
            self._listen_callback = ""
        logger.info("[wechat-api] 已停止监听")
        return {"ok": True, "listen": self.listen_status()}

    def listen_status(self) -> dict:
        with self._listen_lock:
            return {
                "running": self._listener is not None,
                "chats": list(self._listen_chats),
                "callback_url": self._listen_callback,
                "interval": self._listen_interval,
                "pushed": self._pushed,
                "last_error": self._listen_error,
                "last_message_at": int(self._last_msg_ts),
            }

    def _on_new_message(self, msg: dict, _listener) -> None:
        """Listener 回调：组装 payload 并推送到回调地址。"""
        db = self._db
        nicks = db.nickname_map() if db is not None else {}
        chat = str(msg.get("username") or "")
        payload = {
            "event": "message",
            "chat": {"username": chat, "name": self._text(nicks.get(chat) or chat)},
            "message": self._msg_view(msg, nicks),
            "timestamp": int(time.time()),
        }
        with self._listen_lock:
            self._pushed += 1
            self._last_msg_ts = time.time()
            url = self._listen_callback
        logger.info("[wechat-api] 新消息 %s：%s",
                    payload["chat"]["name"],
                    str(payload["message"]["content"])[:60])
        if not url:
            return
        try:
            self._post_json(url, payload)
            with self._listen_lock:
                self._listen_error = ""
        except Exception as exc:
            with self._listen_lock:
                self._listen_error = "%s: %s" % (type(exc).__name__, exc)
            # 抛给 Listener 重试（内置 3 次），仍失败则记录并丢弃
            raise

    @staticmethod
    def _post_json(url: str, payload: dict) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            url, data=body, method="POST",
            headers={
                "Content-Type": "application/json; charset=utf-8",
                "User-Agent": "ExcelSendWx-WeChatApi/1.0",
            })
        with urllib.request.urlopen(req, timeout=WEBHOOK_TIMEOUT) as resp:
            if resp.status >= 400:
                raise OSError("回调返回 HTTP %s" % resp.status)

    def shutdown(self) -> None:
        try:
            self.listen_stop()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # 工具
    # ------------------------------------------------------------------
    @staticmethod
    def resolve_username(db, chat: str) -> str:
        """把群名 / 昵称 / 备注 / wxid 统一解析成会话 username。"""
        chat = str(chat or "").strip()
        if not chat:
            return ""
        if chat.endswith(CHATROOM_SUFFIX) or chat.startswith("wxid_"):
            return chat
        try:
            hits = db.search_contact(chat) or []
        except Exception:
            hits = []
        for hit in hits:
            if chat in (hit.get("nick_name"), hit.get("remark"),
                        hit.get("username")):
                return str(hit.get("username") or chat)
        if hits:
            return str(hits[0].get("username") or chat)
        return chat

    def _recipient_name(self, chat: str) -> str:
        """发送用的显示名：UIA 搜索框按「群名/备注」找会话，wxid 需先翻译。"""
        if chat.endswith(CHATROOM_SUFFIX) or chat.startswith("wxid_"):
            try:
                db = self.database(timeout=8)
                if chat.endswith(CHATROOM_SUFFIX):
                    name = db.group_id_to_name(chat)
                else:
                    name = db.get_nickname(chat)
                if name and name != chat:
                    return name
            except WeChatApiError:
                pass
        return chat

    @staticmethod
    def _msg_view(row: dict, nicks: Dict[str, str]) -> dict:
        content = row.get("content")
        if isinstance(content, bytes):
            content = content.decode("utf-8", "replace")
        sender_id = row.get("sender_id")
        sender_username = str(row.get("sender_username") or "")
        if sender_id == 2:
            sender = "我"
        elif sender_username:
            sender = nicks.get(sender_username, sender_username)
        else:
            sender = ""
        created = int(row.get("create_time") or 0)
        return {
            "local_id": row.get("local_id"),
            "sort_seq": row.get("sort_seq"),
            "type": row.get("type") or "",
            "content": content if isinstance(content, str) else "",
            "sender": sender,
            "sender_username": sender_username,
            "create_time": created,
            "time": time.strftime("%Y-%m-%d %H:%M:%S",
                                  time.localtime(created)) if created else "",
        }

    @staticmethod
    def _text(value) -> str:
        if isinstance(value, bytes):
            return value.decode("utf-8", "replace")
        return str(value or "")
