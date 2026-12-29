# -*- coding: utf-8 -*-
"""微信在线巡检：检测微信进程与本地聊天库可读性，异常/恢复时推企业微信。

只做只读检测（不发送任何微信消息），因此不会触发风控：
1. 进程：是否存在 ``Weixin.exe``；
2. 登录：能否从微信进程取到密钥、解密本地聊天库并读出会话。

状态发生变化时才推送（正常 → 异常、异常 → 正常），避免重复刷屏。
"""

from __future__ import annotations

import logging
import threading
import time
from typing import Callable, Optional, Tuple

logger = logging.getLogger("ExcelSendWx.wechat_health")

WEIXIN_PROCESS = "weixin.exe"
FIRST_CHECK_DELAY = 30.0  # 启动后先等 30 秒，避开程序启动高峰


class WeChatHealthMonitor:
    """微信在线巡检器（后台线程，状态变化时推企微群机器人）。"""

    def __init__(self, gateway_getter: Callable, settings_getter: Callable):
        self._gateway_getter = gateway_getter
        self._settings_getter = settings_getter
        self._lock = threading.Lock()
        self._stop = threading.Event()
        self._wake = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._interval_min = 5
        self._last_ok: Optional[bool] = None
        self._last_reason = ""
        self._last_check_ts = 0.0
        self._last_push_ts = 0.0
        self._last_push_ok: Optional[bool] = None

    # ------------------------------------------------------------------
    # 生命周期
    # ------------------------------------------------------------------
    def start(self, interval_min: int = 5) -> None:
        with self._lock:
            self._interval_min = max(1, min(int(interval_min or 5), 120))
            alive = bool(self._thread and self._thread.is_alive())
        if alive:
            self._wake.set()  # 已在运行：唤醒循环以使用新间隔
            return
        self._stop.clear()
        self._thread = threading.Thread(
            target=self._run, name="wx-health", daemon=True)
        self._thread.start()

    def stop(self) -> None:
        self._stop.set()
        self._wake.set()
        thread = self._thread
        if thread and thread.is_alive():
            thread.join(timeout=3)
        self._thread = None

    @property
    def running(self) -> bool:
        return bool(self._thread and self._thread.is_alive())

    def snapshot(self) -> dict:
        with self._lock:
            return {
                "running": self.running,
                "interval": self._interval_min,
                "ok": self._last_ok,
                "reason": self._last_reason,
                "checked_at": int(self._last_check_ts),
                "pushed_at": int(self._last_push_ts),
            }

    # ------------------------------------------------------------------
    # 检测 + 推送
    # ------------------------------------------------------------------
    def check_now(self) -> Tuple[bool, str]:
        """立即检测一次；状态变化（含首次异常）时推送企微。"""
        ok, reason = self._detect()
        with self._lock:
            prev = self._last_ok
            self._last_ok = ok
            self._last_reason = reason
            self._last_check_ts = time.time()
        if prev is not None and prev == ok:
            return ok, reason
        if prev is None and ok:
            logger.info("[wx-health] 首次检测：微信在线")
            return ok, reason
        self._push(self._build_message(ok, reason))
        return ok, reason

    def _detect(self) -> Tuple[bool, str]:
        if not self._weixin_running():
            return False, "未检测到微信进程（Weixin.exe），微信可能已退出"
        gateway = self._gateway_getter()
        if gateway is None:
            return False, "网页服务未初始化，无法读取微信状态"
        # 首次检测可能要等密钥提取 + 本地库首次解密，给足时间避免误报
        timeout = 120.0 if self._last_ok is None else 20.0
        try:
            db = gateway.database(timeout=timeout)
        except Exception as exc:
            return False, "微信未登录或本地聊天库不可读：%s" % exc
        try:
            db.get_sessions(limit=1)
        except Exception as exc:
            return False, "读取微信本地聊天库失败：%s" % exc
        return True, ""

    @staticmethod
    def _weixin_running() -> bool:
        try:
            import psutil
        except Exception:
            return True  # 没有 psutil 时跳过进程检查，只靠数据库判断
        for proc in psutil.process_iter(["name"]):
            try:
                if (proc.info.get("name") or "").lower() == WEIXIN_PROCESS:
                    return True
            except Exception:
                continue
        return False

    def _build_message(self, ok: bool, reason: str) -> str:
        now = time.strftime("%Y-%m-%d %H:%M")
        if ok:
            return (
                "【微信已恢复】%s\n"
                "状态：微信在线，本地聊天库可正常读取。\n"
                "发送与聊天监控可以继续使用。" % now)
        return (
            "【微信掉线提醒】%s\n"
            "原因：%s\n"
            "影响：微信发送与聊天监控会失败，请到电脑上检查微信并重新登录。\n"
            "恢复后本巡检会自动再推一条「已恢复」。" % (now, reason))

    def _push(self, text: str) -> None:
        settings = self._settings_getter() or {}
        webhook = str(settings.get("wx_health_webhook", "") or "").strip()
        with self._lock:
            self._last_push_ts = time.time()
        if not webhook:
            logger.info("[wx-health] 未配置企业微信 webhook，跳过推送")
            return
        try:
            from . import wecom_sender
            ok, detail = wecom_sender.send_text(webhook, text)
        except Exception as exc:
            ok, detail = False, str(exc)
        if ok:
            logger.info("[wx-health] 已推送企业微信通知")
        else:
            logger.warning("[wx-health] 企业微信通知推送失败：%s", detail)

    # ------------------------------------------------------------------
    # 循环
    # ------------------------------------------------------------------
    def _run(self) -> None:
        if self._stop.wait(FIRST_CHECK_DELAY):
            return
        while not self._stop.is_set():
            try:
                self.check_now()
            except Exception:
                logger.exception("[wx-health] 巡检异常")
            with self._lock:
                wait_sec = max(60, int(self._interval_min) * 60)
            # 间隔变更时 _wake 会被置位，立刻进入下一轮
            if self._wake.wait(wait_sec):
                self._wake.clear()
