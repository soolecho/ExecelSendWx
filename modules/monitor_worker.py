"""监控轮询后台线程。

在 QThread 中运行，不直接操作 QWidget；日志与进度全部经 pyqtSignal 投递主线程
（遵循工程惯例：跨线程日志用 signal，不能直接写 GUI）。

两种模式（每个任务独立）：
- compare_enabled=True ：筛选后与 baseline 增量对比，只推送新增行，无新增则跳过
- compare_enabled=False：检测到"新的/指纹变化"的文件即推送其筛选结果

发送复用 wechat_sender 的 send_message / send_file（含弹窗守护、重试）。
"""
import glob
import logging
import os
import re
import shutil
import tempfile
import threading
import time
import datetime as _dt
from datetime import datetime
from typing import Dict, List, Optional

from PyQt6.QtCore import QThread, pyqtSignal

from . import monitor_engine
from .monitor_config import (
    AT_CONDITION_LABELS,
    MonitorManager,
    MonitorTask,
    _now_in_window,
    _now_in_send_window,
    normalize_at_attach,
    normalize_sort_rules,
    should_mention,
)
from .profile_runner import _split_rm_values
from .wechat_sender import WeChatSender

logger = logging.getLogger("ExcelSendWx.monitor")


def _safe_mtime(path: str) -> float:
    """文件修改时间；文件在扫描与读取之间被删除/占用时返回 0，不抛异常。"""
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0.0


def _render_placeholders(text: str) -> str:
    """渲染自定义文案里的占位符（{{date}}/{{time:HH点mm分}}/{{weather}} 等）。

    按本轮发送时刻取值；渲染失败保留原文，不影响推送。
    """
    if not text or "{{" not in text:
        return text
    try:
        from .weather_fetcher import render_message_safe
        return render_message_safe(text)
    except Exception as exc:
        logger.warning("监控文案占位符渲染失败（保留原文）: %s", exc)
        return text


# 表格字段去重占位符：{{unique:小区}} / {{去重:小区}} / {{uniq:小区}}
_TABLE_UNIQUE_RE = re.compile(
    r"\{\{\s*(?:unique|uniq|去重)\s*[:：]\s*([^{}]+?)\s*\}\}", re.IGNORECASE)


def _find_column(headers, name: str):
    """按列名查找下标：先全等（去首尾空格），再忽略大小写。"""
    target = str(name or "").strip()
    if not target:
        return None
    norm = [str(h).strip() for h in headers]
    if target in norm:
        return norm.index(target)
    low = target.lower()
    for idx, head in enumerate(norm):
        if head.lower() == low:
            return idx
    return None


# 排序列的日期时间/时间文本格式（按顺序尝试，覆盖常见 Excel 写法）
_SORT_DATETIME_FORMATS = (
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y-%m-%d",
    "%Y/%m/%d %H:%M:%S",
    "%Y/%m/%d %H:%M",
    "%Y/%m/%d",
    "%Y.%m.%d %H:%M:%S",
    "%Y.%m.%d %H:%M",
    "%Y.%m.%d",
    "%Y年%m月%d日 %H:%M:%S",
    "%Y年%m月%d日 %H:%M",
    "%Y年%m月%d日",
    "%m-%d %H:%M:%S",
    "%m-%d %H:%M",
    "%m-%d",
    "%m/%d %H:%M:%S",
    "%m/%d %H:%M",
    "%m/%d",
    "%m月%d日 %H:%M:%S",
    "%m月%d日 %H:%M",
    "%m月%d日",
    "%H:%M:%S",
    "%H:%M",
)


def _sort_key(value):
    """输出排序键：日期时间/时间→时间戳，数字→数值，其余→小写文本。

    返回 (类型序号, 可比较值)，避免同一列混排时间与文本时比较报错。
    """
    if value is None:
        return (1, "")
    if isinstance(value, _dt.datetime):
        return (0, value.timestamp())
    if isinstance(value, _dt.date):
        return (0, _dt.datetime(value.year, value.month, value.day).timestamp())
    if isinstance(value, _dt.time):
        return (0, value.hour * 3600 + value.minute * 60 + value.second)
    if isinstance(value, bool):
        return (1, str(value).lower())
    if isinstance(value, (int, float)):
        return (0, float(value))
    text = str(value).strip()
    if not text:
        return (1, "")
    for fmt in _SORT_DATETIME_FORMATS:
        try:
            return (0, _dt.datetime.strptime(text, fmt).timestamp())
        except ValueError:
            continue
    try:
        # 纯数字文本按数值比较，避免 "10" 排在 "9" 前面
        return (0, float(text.replace(",", "")))
    except ValueError:
        return (1, text.lower())


def _sort_rows_multi(rows, headers, rules):
    """多条件排序：按 rules 顺序逐级比较（先按第一条件，再按第二条件…）。

    实现为稳定排序：从最后一个条件往前依次排序，最终第一条件优先。
    任一列不存在时返回 (None, 缺失列名)，调用方保留原顺序。
    """
    resolved = []
    for rule in rules:
        column = str(rule.get("column") or "").strip()
        idx = _find_column(headers, column)
        if idx is None:
            return None, column
        resolved.append(
            (idx, str(rule.get("order") or "asc").lower() == "desc"))
    out = list(rows)
    for idx, reverse in reversed(resolved):
        out = sorted(
            out,
            key=lambda r: _sort_key(r[idx] if idx < len(r) else ""),
            reverse=reverse,
        )
    return out, ""


def _resolve_mapping_values(src: str, header_index: dict, rows, remark_text: str):
    """解析一条列映射的来源，返回 (每行值列表, 是否成功)。

    支持三种写法：
    - 固定值：`固定:文案` / `固定值:文案` / `=文案`，所有行写同一段文字；
    - `@备注` / `@备注列`：引用「备注列」配置的文案；
    - 普通列名：按原始数据表表头取值（精确优先，其次忽略大小写）。
    固定值与备注都支持 {{date}}、{{time}} 等占位符。
    """
    for prefix in ("固定值:", "固定:", "="):
        if src.startswith(prefix):
            text = _render_placeholders(src[len(prefix):]).strip()
            return [text] * len(rows), True
    if src in ("@备注", "@备注列"):
        text = _render_placeholders(str(remark_text or "")).strip()
        return [text] * len(rows), True
    idx = header_index.get(src)
    if idx is None:
        idx = header_index.get(src.casefold())
    if idx is None:
        return None, False
    return [(row[idx] if idx < len(row) else "") for row in rows], True


def _format_sort_rules(rules) -> str:
    """把排序规则转成日志文案，如「告警发生时间↑、小区名称↑」。"""
    parts = []
    for rule in rules:
        col = str(rule.get("column") or "").strip()
        if not col:
            continue
        parts.append(f"{col}{'↓' if str(rule.get('order') or 'asc').lower() == 'desc' else '↑'}")
    return "、".join(parts)


def _unique_column_values(headers, rows, name: str):
    """取某列的去重值（保持首次出现顺序，忽略空值）；列不存在返回 None。"""
    idx = _find_column(headers, name)
    if idx is None:
        return None
    seen = set()
    values = []
    for row in rows or []:
        if idx >= len(row):
            continue
        value = str(row[idx]).strip()
        if not value or value in seen:
            continue
        seen.add(value)
        values.append(value)
    return values


def _render_table_placeholders(text: str, headers, rows,
                               fallback_headers=None, fallback_rows=None,
                               log_fn=None) -> str:
    """渲染表格字段占位符：把 {{unique:列名}} 替换为该列去重值（顿号连接）。

    优先在「提取后的表格」里找列；找不到再回退到清洗后的完整数据，
    这样即使该列没被勾选为提取列，也能用于标题汇总。
    列不存在时保留原占位符并记录日志，不影响本轮推送。
    """
    if not text or "{{" not in text:
        return text

    def _replace(match):
        name = match.group(1).strip()
        values = _unique_column_values(headers, rows, name)
        used = "提取表"
        if values is None and fallback_headers is not None:
            values = _unique_column_values(fallback_headers, fallback_rows, name)
            used = "数据表"
        if values is None:
            if log_fn:
                log_fn(f"⚠ 自定义信息列「{name}」不存在，占位符保留原样")
            return match.group(0)
        if log_fn and used == "数据表":
            logger.info("自定义信息列「%s」不在提取列中，已从清洗后的数据表取值", name)
        return "、".join(values)

    return _TABLE_UNIQUE_RE.sub(_replace, text)


def _render_snapshot_image(snapshot_headers, snapshot_rows, snapshot_spec, tmp):
    """监控「指定区域截图」→ PNG。

    优先按源表原始样式渲染（合并单元格/底色/数字格式，与 Excel 中看到的一致）；
    源文件不可用或渲染失败时回退到旧的表格重绘。返回 (png_path, styled)。
    """
    if snapshot_spec:
        try:
            # ensure_region_png 按（文件/修改时间/sheet/区域）缓存，轮询多轮
            # 只有文件变化时才重新解析工作簿（大表解析较慢）
            from .region_snapshot import ensure_region_png
            cached = ensure_region_png(
                snapshot_spec, log_fn=lambda m: logger.info("monitor img: %s", m))
            if cached and os.path.isfile(cached):
                shutil.copyfile(cached, tmp)  # 本轮图片会被删除，缓存图另存
                return tmp, True
        except Exception as exc:
            logger.warning("monitor region render failed: %s", exc)
    png = monitor_engine.render_rows_image(
        snapshot_headers, snapshot_rows, tmp,
        log_fn=lambda m: logger.info("monitor img: %s", m))
    return png, False


class MonitorWorker(QThread):
    log = pyqtSignal(str)
    task_started = pyqtSignal(str, int)  # task_name, 接收人总数（仅 HTTP 推送时为 0）
    task_progress = pyqtSignal(str, int, int)  # task_name, current, total
    # 最后一项包含智能表格/企微等微信接收人计数之外的失败
    task_finished = pyqtSignal(str, int, int, bool)
    run_finished = pyqtSignal()  # 一轮（manual/一次循环）完成
    # 连续发送失败达阈值、被暂停自动重试时发出（只在「未暂停→已暂停」边沿发一次）
    task_paused = pyqtSignal(str)

    # 连续发送失败阈值：达到后暂停自动重试「该批次旧内容」，新文件到来自动恢复
    PAUSE_THRESHOLD = 3

    # 任务级互斥：同一任务可能同时被「常驻轮询」与「手动执行」两个 worker 处理，
    # 用 busy 标志保证同一时刻只有一个 worker 在处理同一任务，避免重复推送
    _TASK_BUSY: Dict[str, bool] = {}
    _TASK_BUSY_LOCK = threading.Lock()

    def __init__(self, store: Optional[MonitorManager] = None, one_shot: bool = False,
                 poll_floor_sec: float = 30.0, only_task_id: Optional[str] = None):
        super().__init__()
        self.store = store or MonitorManager()
        self.one_shot = one_shot
        self.poll_floor_sec = max(5.0, float(poll_floor_sec))
        # 仅处理指定任务（网页「立即执行」用）：跳过其他任务，且不受 enabled 限制
        self.only_task_id = str(only_task_id).strip() if only_task_id else ""
        self._stop = False
        self._last_run: Dict[str, float] = {}

    def stop(self) -> None:
        self._stop = True

    def run(self) -> None:
        try:
            if self.one_shot:
                self._pass()
            else:
                # 常驻轮询：每 poll_floor_sec 扫一次，按任务各自 poll_interval_min 节流
                self.emit(f"[监控] 轮询线程已启动，间隔 {self.poll_floor_sec:.0f}s")
                while not self._stop:
                    try:
                        self._pass()
                    except Exception as exc:
                        self.emit(f"[监控] 轮询异常: {exc}")
                    # 支持提前结束
                    start = time.time()
                    while not self._stop and time.time() - start < self.poll_floor_sec:
                        time.sleep(1.0)
            self.run_finished.emit()
        except Exception as exc:
            logger.exception("监控线程异常")
            self.emit(f"[监控] 线程异常退出: {exc}")
            self.run_finished.emit()

    # ------------------------------------------------------------ 一轮扫描
    def _pass(self) -> None:
        now = datetime.now()
        tasks = self.store.load_all()
        for task in tasks:
            if self._stop:
                break
            if self.only_task_id and task.id != self.only_task_id:
                continue
            # 指定任务模式是用户显式「立即执行」，即使任务已停用也执行一次
            if not task.enabled and not self.only_task_id:
                continue
            if not _now_in_window(task, now):
                continue
            if self.one_shot:
                self._process_task(task, log_prefix="[监控·手动]")
            else:
                last = self._last_run.get(task.id, 0.0)
                interval = max(1, task.poll_interval_min) * 60.0
                if time.time() - last >= interval:
                    self._last_run[task.id] = time.time()
                    self._process_task(task, log_prefix="[监控]")

    # ------------------------------------------------------------ 单个任务处理
    def _process_task(self, task: MonitorTask, log_prefix: str) -> None:
        # 任务级互斥：该任务正在被其他 worker（常驻轮询/手动执行）处理则本轮跳过
        with self._TASK_BUSY_LOCK:
            if self._TASK_BUSY.get(task.id, False):
                self.emit(f"{log_prefix} 任务「{task.name}」正在执行中（手动/轮询），本轮跳过")
                return
            self._TASK_BUSY[task.id] = True
        try:
            self._process_task_inner(task, log_prefix)
        finally:
            with self._TASK_BUSY_LOCK:
                self._TASK_BUSY.pop(task.id, None)

    def _process_task_inner(self, task: MonitorTask, log_prefix: str) -> None:
        if not task.watch_path or not os.path.isdir(task.watch_path):
            self.emit(f"{log_prefix} 任务「{task.name}」目录不存在: {task.watch_path}")
            return
        # 上一轮写表失败入队的数据先补写（只写表格，不重发微信/企微）
        if getattr(task, "airsync_pending", None):
            self._airsync_replay_pending(task, log_prefix)
        files = self._match_files(task)
        # 首次启动基线：自动轮询第一次处理该任务时，把目录里已有文件视为历史遗留，
        # 不推送，只处理基线之后新增的文件。基线持久化在 task.file_baseline_ts，
        # 程序重启后不重设（关机期间新到的文件不会漏掉）；手动执行（one_shot）
        # 是用户显式操作，不受基线限制。
        baseline_ts = float(getattr(task, "file_baseline_ts", 0.0) or 0.0)
        if not self.one_shot and baseline_ts <= 0:
            task.file_baseline_ts = time.time()
            self.store.save(task)
            self.emit(
                f"{log_prefix} 任务「{task.name}」首次启动：已建立监控基线，"
                f"忽略目录中 {len(files)} 个历史文件，只处理之后新增的文件"
            )
            return
        if not files:
            return
        if not self.one_shot:
            files = [p for p in files if _safe_mtime(p) > baseline_ts]
            if not files:
                return
        # 监控目录可能堆积大量历史文件：每个轮询周期只处理「时间最新」的那一个。
        # 开启对比时，基于已记录的 baseline 做行增量（等同与上一个时间点的内容对比），
        # 避免首次/每次轮询把目录里的历史表全部读一遍并重复推送。
        latest = files[-1]  # _match_files 已按 mtime 升序，最后一个是最新
        # 连续失败暂停重试：仅作用于自动轮询（one_shot=False），手动执行不受影响；
        # 检测到新文件（latest 与上次失败文件不同）自动清零连败并恢复正常推送，不丢新数据。
        if not self.one_shot and task.fail_streak >= MonitorWorker.PAUSE_THRESHOLD:
            cur_name = os.path.basename(latest)
            if cur_name == task.fail_file:
                self.emit(f"{log_prefix} 任务「{task.name}」连续失败达 {MonitorWorker.PAUSE_THRESHOLD} 次，已暂停自动重试该批次，等待新文件到来自动恢复")
                return
            else:
                task.fail_streak = 0
                task.fail_file = ""
                self.store.save(task)
                self.emit(f"{log_prefix} 任务「{task.name}」检测到新文件，恢复正常推送")
        success = 0
        failed = 0
        notify_failed = False
        try:
            outcome = self._process_file(task, latest, log_prefix)
            if outcome is None:
                # 无新增/文件未变：_process_file 已打出原因日志，不发完成信号
                # （避免每轮「成功 0 / 失败 0」噪音，无新增不涉及发送结果）
                return
            # outcome = (成功接收人数, 失败接收人数, 任一渠道是否失败)
            success += outcome[0]
            failed += outcome[1]
            notify_failed = bool(outcome[2])
        except Exception as exc:
            failed += 1
            notify_failed = True
            logger.exception("监控处理文件失败 %s", latest)
            self.emit(f"{log_prefix} 处理失败「{os.path.basename(latest)}」: {exc}")
        self.task_finished.emit(task.name, success, failed, notify_failed)

    def _match_files(self, task: MonitorTask):
        patterns = [p.strip() for p in str(task.file_pattern or "*.*").split(";") if p.strip()]
        if not patterns:
            patterns = ["*.xlsx"]
        seen = set()
        out = []
        recursive = bool(getattr(task, "include_subdir", False))
        for pat in patterns:
            search = pat
            if recursive and not search.startswith("**/"):
                search = "**/" + pat
            for p in glob.glob(os.path.join(task.watch_path, search),
                               recursive=recursive):
                if not os.path.isfile(p) or p in seen:
                    continue
                base = os.path.basename(p)
                # 跳过 Excel 打开编辑时的临时锁文件（~$xxx.xlsx）与临时备份（~xxx.tmp）
                if base.startswith("~$") or (base.startswith("~") and base.lower().endswith(".tmp")):
                    continue
                # 文件名前缀过滤：非空时只处理以该前缀开头的文件（如"主干及分支"）
                if getattr(task, "file_prefix", "") and not base.startswith(
                        str(task.file_prefix).strip()):
                    continue
                seen.add(p)
                out.append(p)
        out.sort(key=lambda p: os.path.getmtime(p))
        return out

    def _process_file(self, task: MonitorTask, fp: str, log_prefix: str) -> Optional[tuple]:
        name = os.path.basename(fp)
        # 读取并筛选
        headers, all_rows = monitor_engine.read_sheet_rows(
            fp, sheet_name=task.sheet_name,
            log_fn=lambda m: logger.info("monitor: %s", m),
        )
        rows = monitor_engine.filter_rows(
            headers, all_rows, task.filter_column, task.filter_values
        )
        key_columns = list(task.compare_columns) or ([task.filter_column] if task.filter_column else None)

        new_rows: list = rows
        if task.compare_enabled:
            # 语义：只跟「上一个时间点的文件」对比（滚动快照），找出相对上一份新增的行。
            # 因此基线只用最近一份文件的行键，而非累积所有历史文件。
            prev_keys = (task.baseline or {}).get("__prev__", [])
            new_rows, new_keys = monitor_engine.diff_incremental(
                headers, rows, prev_keys, key_columns
            )
            if not new_rows:
                # 相对上一份无新增：打日志说明原因，避免"无新增"被误认为发送失败
                cols = "、".join(key_columns) if key_columns else "全部列"
                self.emit(f"{log_prefix} 任务「{task.name}」文件「{name}」无新增数据：与上一份文件对比（对比列: {cols}）无新行，跳过")
                return None  # 无新增，跳过（不算成功也不算失败）
        else:
            # 关闭对比：文件未见过/指纹变 → 视为新文件
            if not monitor_engine.is_new_file(task.seen_files, fp):
                # 文件未变化：打日志说明原因，避免被误认为发送失败
                self.emit(f"{log_prefix} 任务「{task.name}」文件「{name}」文件未变化（大小/修改时间相同），跳过")
                return None  # 文件未变化，无新内容，跳过（不算失败）
            new_keys = monitor_engine.build_baseline(headers, rows, key_columns)

        # 有新内容 → 清洗/校验 → 按提取列裁剪 → 生成并推送
        clean_rows, dropped = monitor_engine.apply_clean_rules(
            headers, new_rows, task.clean_rules
        )
        for d in dropped:
            self.emit(f"{log_prefix} 任务「{task.name}」行{d['row_idx'] + 1} 清洗剔除（{d['column']}）: {d['reason']}")

        # 自定义备注列：非空时在提取列每行末尾追加一列固定文案（所有行相同，紧随提取列之后），
        # 作用于文字/图片/文件/智能表格四个共享 view_rows 的输出。
        remark = getattr(task, "remark_text", "") or ""
        remark = _render_placeholders(remark).strip()  # 支持 {{date}}/{{time:HH点}} 等

        # 可选排序：清洗后的行先按排序条件逐级排序，再统一生成文字/图片/文件/智能表格，
        # 保证各出口顺序一致。时间列按日期时间比较，数字列按数值比较。
        sort_rules = normalize_sort_rules(getattr(task, "sort_rules", None))
        if not sort_rules:
            # 兼容未迁移的旧对象：只有单列字段时临时转成一条规则
            _col = str(getattr(task, "sort_column", "") or "").strip()
            if _col:
                sort_rules = [{
                    "column": _col,
                    "order": str(getattr(task, "sort_order", "asc") or "asc").lower(),
                }]
        if getattr(task, "sort_enabled", False) and sort_rules and len(clean_rows) > 1:
            sorted_rows, missing_col = _sort_rows_multi(clean_rows, headers, sort_rules)
            if sorted_rows is None:
                self.emit(
                    f"{log_prefix} 任务「{task.name}」排序列「{missing_col}」不存在，本轮不排序")
            else:
                clean_rows = sorted_rows
                self.emit(
                    f"{log_prefix} 任务「{task.name}」已按 {_format_sort_rules(sort_rules)} "
                    f"排序（{len(clean_rows)} 行）")

        # 推送/生成基于清洗后的行 + 指定的提取列；文字说明基于裁剪后的结果
        view_headers, view_rows = monitor_engine.extract_columns_by(
            headers, clean_rows, task.extract_columns
        )
        # 备注文案已在条数判断前算好，这里只负责追加到提取列末尾
        if remark:
            view_headers = [*view_headers, "备注"]
            view_rows = [list(r) + [remark] for r in view_rows]

        # 清洗后条数判断拦截：若 len(clean_rows) OP limit_count 命中，则本次不发送。
        # 基线照常推进（等同"已处理"），避免同批数据被反复拦截刷日志。
        # 勾选「拦截时仍写入智能表格」时只跳过发送，仍按映射把数据写进在线表。
        if task.limit_enabled and task.limit_op and self._limit_hit(task, len(clean_rows)):
            self.emit(f"{log_prefix} 任务「{task.name}」文件「{name}」清洗后 {len(clean_rows)} 条命中条数判断（{task.limit_op} {task.limit_count}），本次不发送")
            if (getattr(task, "limit_write_airsync", False)
                    and task.airsync_enabled and clean_rows):
                write_failed = self._write_airsync(
                    task, headers, clean_rows, view_rows, remark,
                    key_columns, log_prefix)
                if write_failed:
                    self.emit(
                        f"{log_prefix} 任务「{task.name}」拦截时写表失败，"
                        "本轮不推进基线，下一轮重试")
                    return None
            self._advance_baseline(task, fp, headers, rows, key_columns)
            return None

        # 消息发送时间段：时段外照常扫描并写表，只是不给微信/企微/Agent 发消息。
        # 未配置时（空或起止相同）= 全天发送，与旧版本行为一致。
        send_window_ok = _now_in_send_window(task, datetime.now())
        if not send_window_ok:
            self.emit(
                f"{log_prefix} 任务「{task.name}」当前不在发送时间段"
                f"（{task.send_start}-{task.send_end}），本轮只写表不发消息")

        # 指定区域截图（仅「关闭对比」模式生效，与筛选/清洗/提取列并存、独立勾选）：
        # 勾选后图片内容改为截取 sheet 原始区域（不参与筛选/清洗），留空范围 = 整表已用区域。
        # 开启对比时忽略本功能并给出提示，图片仍按筛选数据渲染。
        snapshot_headers: Optional[List[str]] = None
        snapshot_rows: Optional[List[List[str]]] = None
        snapshot_spec: Optional[dict] = None
        if getattr(task, "snapshot_enabled", False) and send_window_ok:
            if not task.compare_enabled:
                # 截图可指定另一个工作表：留空/与数据表相同 → 用当前读入的整表
                snap_sheet = (getattr(task, "snapshot_sheet", "") or "").strip()
                data_sheet = (task.sheet_name or "").strip()
                effective_sheet = data_sheet
                snap_headers, snap_rows = headers, all_rows
                if snap_sheet and snap_sheet != data_sheet:
                    try:
                        names = monitor_engine.wps_cloud.read_sheet_names(
                            fp, log_fn=lambda m: logger.info("monitor: %s", m))
                        if names and snap_sheet not in names:
                            self.emit(
                                f"{log_prefix} ⚠ 任务「{task.name}」截图工作表「{snap_sheet}」不存在，"
                                f"改用数据表「{task.sheet_name or '第一个 sheet'}」")
                        else:
                            snap_headers, snap_rows = monitor_engine.read_sheet_rows(
                                fp, sheet_name=snap_sheet,
                                log_fn=lambda m: logger.info("monitor: %s", m),
                            )
                            effective_sheet = snap_sheet
                            self.emit(
                                f"{log_prefix} 任务「{task.name}」区域截图使用工作表: {snap_sheet}")
                    except Exception as exc:
                        snap_headers, snap_rows = headers, all_rows
                        self.emit(
                            f"{log_prefix} ⚠ 任务「{task.name}」读取截图工作表「{snap_sheet}」失败，"
                            f"改用数据表: {exc}")
                # 按源表原始样式渲染（合并单元格/底色/数字格式），失败再回退重绘
                try:
                    mtime = os.path.getmtime(fp)
                except OSError:
                    mtime = 0
                snapshot_spec = {
                    "source_path": fp,
                    "sheet": effective_sheet,
                    "range": getattr(task, "snapshot_range", "") or "",
                    "mtime": mtime,
                }
                grid = [list(snap_headers)] + [list(r) for r in snap_rows]  # 整表已用区域（含表头行）
                region = monitor_engine.parse_region(getattr(task, "snapshot_range", ""))
                if region:
                    region_rows = monitor_engine.slice_region(grid, *region)
                    self.emit(f"{log_prefix} 任务「{task.name}」指定区域截图: {task.snapshot_range}")
                else:
                    region_rows = grid
                    self.emit(f"{log_prefix} 任务「{task.name}」指定区域截图: 整表已用区域")
                if region_rows:
                    snapshot_headers, snapshot_rows = region_rows[0], region_rows[1:]
            else:
                self.emit(f"{log_prefix} 任务「{task.name}」已勾选指定区域截图，但当前为开启对比模式，本轮忽略，使用筛选图片")

        texts = []
        png_path: Optional[str] = None
        out_file: Optional[str] = None
        if task.send_text and send_window_ok:
            # 先替换表格字段占位符（如 {{unique:小区}}），再渲染时间/天气等占位符
            title = _render_table_placeholders(
                task.text_title, view_headers, view_rows,
                fallback_headers=headers, fallback_rows=clean_rows,
                log_fn=self.emit)
            texts.append(monitor_engine.render_rows_text(
                view_headers, view_rows,
                title=_render_placeholders(title),
                show_detail=task.text_detail,
            ))
        if task.send_image and send_window_ok:
            tmp = os.path.join(tempfile.gettempdir(),
                               f"monitor_{datetime.now().strftime('%H%M%S%f')}.png")
            if snapshot_headers is not None:
                # 指定区域截图优先：按源表原始样式（合并单元格/底色/数字格式）
                # 渲染，尽量还原用户在 Excel 里看到的样子；失败才回退重绘。
                png_path, styled = _render_snapshot_image(
                    snapshot_headers, snapshot_rows, snapshot_spec, tmp)
                if styled:
                    self.emit(
                        f"{log_prefix} 任务「{task.name}」区域截图已按原表样式渲染")
            else:
                png_path = monitor_engine.render_rows_image(view_headers, view_rows, tmp,
                                                            log_fn=lambda m: logger.info("monitor img: %s", m))
        if task.send_file and send_window_ok:
            tmpx = os.path.join(tempfile.gettempdir(),
                                f"monitor_{datetime.now().strftime('%H%M%S%f')}.xlsx")
            out_file = monitor_engine.build_out_file(view_headers, view_rows, tmpx)

        # 只有本轮确有内容和有效推送渠道时才创建运行卡片；无新增/无接收人不打扰。
        _has_wx_target = bool(task.recipients) and (
            task.wx_enabled or getattr(task, "agent_api_enabled", False))
        recipient_total = sum(1 for p in task.recipients if p) if _has_wx_target else 0
        has_push = bool(clean_rows) and bool(
            recipient_total
            or task.airsync_enabled
            or (task.wxwork_enabled and task.wxwork_webhook)
        )
        if has_push:
            self.task_started.emit(task.name, recipient_total)

        # 可选出口：写入智能表格（AirScript webhook）。纯 HTTP，不占用微信发送批次锁。
        # 将清洗/提取后的行（去掉首行标题）追加写入用户自己的金山智能表格指定 sheet 指定列。
        # 写表失败不再算「整批失败」：失败数据入待补写队列，只补写表格、不重发消息。
        if task.airsync_enabled and clean_rows:
            self._write_airsync(
                task, headers, clean_rows, view_rows, remark,
                key_columns, log_prefix)

        _stage = "开始推送…" if send_window_ok else "开始写表（不在发送时段）…"
        self.emit(f"{log_prefix} 任务「{task.name}」文件「{name}」检出新增 {len(new_rows)} 条，清洗后保留 {len(clean_rows)} 条，{_stage}")

        # 企业微信 webhook 发送（v1.8.0）：纯 HTTP，不占用微信发送批次锁。
        # 企微失败不参与 any_failed/基线推进/连败计数——否则企微失败会让下轮把同批
        # 数据重复发给已成功的微信；企微失败只记日志并触发失败通知（有通知兜底）。
        wxwork_failed = False
        if (send_window_ok and task.wxwork_enabled and task.wxwork_webhook
                and clean_rows):
            try:
                ok, detail = self._send_wecom(
                    task, texts, png_path, out_file, fp, log_prefix)
                if not ok:
                    wxwork_failed = True
                    self.emit(f"{log_prefix} 任务「{task.name}」企业微信发送失败: {detail}")
            except Exception as exc:
                wxwork_failed = True
                logger.exception("企业微信发送失败 %s", task.name)
                self.emit(f"{log_prefix} 任务「{task.name}」企业微信发送失败: {exc}")
        elif send_window_ok and task.wxwork_enabled and clean_rows:
            self.emit(f"{log_prefix} 任务「{task.name}」已勾选企业微信发送但 webhook 为空，跳过企微渠道")

        any_failed = False  # 仅微信渠道失败才保留基线重推（表格失败走待补写队列）

        # 本轮推送内容（微信 / Agent WeChat API 两个消息渠道共用同一份内容）
        push_text = "\n".join(texts) if texts else None
        push_files, text_first = self._resolve_send_order(task, png_path, out_file)
        if task.send_source_file and fp and os.path.exists(fp):
            push_files = list(push_files) + [fp]

        # Agent WeChat API 额外推送渠道：纯 HTTP，不占用微信批次锁。
        # 与微信同时开启时视为额外渠道（失败不推进基线，避免重复推送）；
        # 关闭微信只开 Agent 时，Agent 即主渠道，结果计入完成统计与基线重试。
        msg_delivered = 0
        msg_failed = 0
        wx_channel_used = bool(
            send_window_ok and task.wx_enabled and task.recipients and clean_rows)
        agent_failed = False
        if (send_window_ok and getattr(task, "agent_api_enabled", False)
                and clean_rows):
            if not task.recipients:
                self.emit(
                    f"{log_prefix} 任务「{task.name}」已勾选 Agent WeChat API 但接收人为空，跳过该渠道")
            else:
                agent_delivered = 0
                agent_failed_count = 0
                try:
                    agent_delivered, agent_failed_count = self._send_agent_api(
                        task, push_text, push_files, log_prefix, len(clean_rows))
                except Exception as exc:
                    agent_failed_count = len(task.recipients)
                    logger.exception("Agent WeChat API 推送失败 %s", task.name)
                    self.emit(
                        f"{log_prefix} 任务「{task.name}」Agent WeChat API 推送失败: {exc}")
                agent_failed = agent_failed_count > 0
                if not task.wx_enabled:
                    msg_delivered += agent_delivered
                    msg_failed += agent_failed_count

        if wx_channel_used:
            # 全局发送批次锁：与其他发送任务（手动/定时/链路）排队串行，
            # 避免多个 worker 同时驱动同一份微信句柄导致窗口争抢发错对象。
            # 排队无时间上限；队列期间被停止则返回 None（跳过本轮）。
            acquired = WeChatSender.acquire_batch(
                log_fn=lambda m: self.emit(m),
                should_stop=lambda: self._stop,
            )
            if not acquired:
                self.emit(f"{log_prefix} 任务「{task.name}」已停止，取消排队")
                return None
            # v1.5.0 批处理合并：文字/图片/附件合并为一次粘贴 + 一次 Enter 发送（text+files 混合
            # 走两步粘贴、一次 Enter），绝不逐条发送；与本轮内容同批推送，保持消息完整。
            # 粘贴顺序按任务配置 send_order（文字/图片/文件）联动：文字在前 → 先粘文字再粘文件。
            # v1.8.0 源文件发送：勾选后把本轮检出的最新源 Excel 随附件一并发给各接收人。
            text = push_text
            files = push_files
            # @ 条数条件：本轮推送条数（clean_rows）满足任务配置的比较式才 @
            at_ok = should_mention(task, len(clean_rows))
            if task.at_enabled and not at_ok:
                if not (str(task.at_members or "").strip() or task.at_all):
                    self.emit(f"{log_prefix} 任务「{task.name}」已开启 @ 但未填写 @成员/@所有人，本条消息不 @")
                else:
                    cond_label = AT_CONDITION_LABELS.get(task.at_condition, "不限条数")
                    self.emit(
                        f"{log_prefix} 任务「{task.name}」本轮 {len(clean_rows)} 条"
                        f"不满足 @ 条件（{cond_label} {task.at_count} 条），本条消息不 @"
                    )
            elif at_ok and normalize_at_attach(task.at_attach) == "text" and files and not text:
                self.emit(
                    f"{log_prefix} 任务「{task.name}」本轮没有文字内容，@ 需跟随文字，本条不 @"
                )
            try:
                for person in task.recipients:
                    if self._stop or not person or not clean_rows:
                        continue
                    try:
                        self._send_merged(person, text, files, task, log_prefix,
                                          text_first, len(clean_rows))
                        msg_delivered += 1
                    except Exception as exc:
                        msg_failed += 1
                        logger.exception("推送失败 %s", person)
                        self.emit(f"{log_prefix} → 「{person}」推送失败: {exc}")
                    self.task_progress.emit(
                        task.name, msg_delivered + msg_failed, recipient_total
                    )
            finally:
                # 释放全局发送批次锁（推送结束/异常都必须放锁，避免后续任务死等）
                try:
                    WeChatSender.release_batch()
                except Exception:
                    pass
                # 发送完成后按配置最小化微信（隐私保护），避免窗口长时间停留前台/全屏
                if task.minimize_after and wx_channel_used:
                    try:
                        WeChatSender.shared_instance().minimize_window()
                    except Exception:
                        pass
        # 微信推送失败才视为本次未完成 → 保留基线重试；写表失败只入队补写
        any_failed = bool(msg_failed)
        # v1.8.0：企微失败不推进基线/连败，仅参与失败通知判定（有独立 webhook 兜底）
        notify_failed = any_failed or wxwork_failed or agent_failed

        # 连续失败计数：发送/写入全部成功则清零；任一失败则累加并记录当前失败文件。
        # 从「未暂停」刚达到阈值（fail_streak 从 <N 升到 >=N）的边沿只发一次暂停信号，
        # 由 GUI 弹常驻提醒；成功清零后下次再次达到会重新提醒。
        was_paused = task.fail_streak >= MonitorWorker.PAUSE_THRESHOLD
        if any_failed:
            task.fail_streak += 1
            task.fail_file = name  # name = os.path.basename(fp)
        else:
            task.fail_streak = 0
            task.fail_file = ""
        if not was_paused and task.fail_streak >= MonitorWorker.PAUSE_THRESHOLD:
            self.task_paused.emit(task.name)
        # 微信全部发送成功时，清空 airsync 已写标记（该批已完全处理，后续新增行重新正常写入）
        if not any_failed and task.airsync_written_keys:
            task.airsync_written_keys = []

        # 更新基线 / 已见文件：只有发送全部成功才推进，否则保留上一基线，
        # 让下次轮询重新检出同一批新增并重试（避免"有新增但发送失败"被当作已处理而永久丢失）
        if task.compare_enabled:
            if any_failed:
                # 存在发送/写入失败：不更新 __prev__ 基线 → 下次轮询重新检出新增行重试
                self.emit(f"{log_prefix} 任务「{task.name}」存在失败（微信），保留对比基线，下次轮询将重试推送")
            else:
                # 只保留「当前这份文件的全部行键」作为下一轮对比基线（滚动快照，只对比上一个时间点）。
                # 注意必须存当前文件所有行的键，而非仅 new_keys（新增行），否则下轮会重复推上轮已存在的行。
                task.baseline = {"__prev__": monitor_engine.build_baseline(headers, rows, key_columns)}
        else:
            if not any_failed:
                task.seen_files[name] = monitor_engine.file_fingerprint(fp)
            else:
                self.emit(f"{log_prefix} 任务「{task.name}」存在失败（微信/写入智能表格），不标记已见文件，下次轮询将重试推送")
        self.store.save(task)

        # v1.8.0：任一渠道发送失败（微信/智能表格/企微）时，按配置向独立 webhook 推送失败摘要。
        # 纯 HTTP，不占用批次锁；失败只记日志，不影响本轮基线推进结果。
        if (notify_failed and task.wxwork_fail_enabled
                and task.wxwork_fail_webhook and send_window_ok):
            try:
                from . import wecom_sender
                lines = [
                    "监控发送失败通知",
                    f"任务: {task.name}",
                    f"源文件: {name}",
                    f"微信失败接收人: {msg_failed}",
                    f"企业微信失败: {'是' if wxwork_failed else '否'}",
                    f"智能表格待补写: {len(getattr(task, 'airsync_pending', []) or [])} 批",
                    f"时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
                ]
                ok, detail = wecom_sender.send_failure_notice(
                    task.wxwork_fail_webhook, lines)
                if ok:
                    self.emit(f"{log_prefix} 任务「{task.name}」已发送失败通知到企微 webhook")
                else:
                    self.emit(f"{log_prefix} 任务「{task.name}」发送失败通知到企微 webhook 失败: {detail}")
            except Exception as exc:
                logger.exception("发送企微失败通知失败 %s", task.name)
                self.emit(f"{log_prefix} 任务「{task.name}」发送失败通知到企微 webhook 失败: {exc}")

        # 清理临时图/表：延迟 15s 再删。wxauto 的 SendFiles 返回时微信只是开始异步上传，
        # 立即删除会导致上传读到一半文件消失而发送失败。
        # 注意：threading.Timer 不接受 daemon 直接关键字（daemon 只支持经 kwargs 传入，
        # 且仅 Python 3.10+），直接传 daemon=True 会抛 TypeError 导致任务被误判失败，
        # 因此这里不传 daemon（Python 3.10+ Timer 默认即 daemon）。
        def _delayed_remove(path: str) -> None:
            def _rm() -> None:
                try:
                    if os.path.exists(path):
                        os.remove(path)
                        logger.info("监控临时文件已删除: %s", path)
                        # 已删除提示（GUI 面板日志；Timer 线程 emit 线程安全）
                        try:
                            self.emit(f"[监控] 临时文件已删除: {os.path.basename(path)}")
                        except Exception:
                            pass
                except OSError as exc:
                    logger.warning("删除监控临时文件失败 %s: %s", path, exc)
            threading.Timer(15.0, _rm).start()

        # 清理环节异常（如定时器创建失败）只记录日志，不得中断/误判本轮发送结果
        try:
            for tmp in (png_path, out_file):
                if tmp and os.path.exists(tmp):
                    _delayed_remove(tmp)
        except Exception as exc:
            logger.warning("清理监控临时文件失败（不影响发送结果）: %s", exc)
        if msg_delivered:
            self.emit(f"{log_prefix} 任务「{task.name}」推送完成，接收人 {msg_delivered} 个")
        elif msg_failed:
            self.emit(f"{log_prefix} 任务「{task.name}」所有接收人推送均失败")
        elif not task.wx_enabled:
            self.emit(f"{log_prefix} 任务「{task.name}」微信渠道未启用，跳过微信发送")
        elif not task.recipients:
            self.emit(f"{log_prefix} 任务「{task.name}」未配置微信接收人，跳过微信发送")
        else:
            self.emit(f"{log_prefix} 任务「{task.name}」无可用接收人，跳过发送；已记录处理进度")
        return (msg_delivered, msg_failed, notify_failed)

    def _write_airsync(self, task: MonitorTask, headers, clean_rows,
                       view_rows, remark, key_columns, log_prefix: str) -> bool:
        """把本轮数据追加写入智能表格，返回是否「影响整批重推」。

        逐行去重：微信发送失败保留基线后，下一轮对比旧基线检出的行
        = 上轮已写行 + 新文件新增行（集合变大）。按行键过滤掉已写过的行，
        只追加真正新增的行，避免同批数据写两次。行键算法与
        diff_incremental/build_baseline 一致（key_columns 对应列值 / 整行哈希）。

        写表失败一律返回 False（不让整批重推）：本轮数据进入「待补写」队列，
        微信/企微已发出去的内容不再重复发送，下一轮轮询只补写表格。
        """
        written_keys = set(task.airsync_written_keys or [])
        _, clean_keys = monitor_engine.diff_incremental(
            headers, clean_rows, [], key_columns)
        mappings = list(getattr(task, "airsync_mappings", []) or [])
        # 只有配置了列映射才走映射写入；只开公式下拉时仍按原方式写数据，写完再下拉
        use_mapped = (
            bool(getattr(task, "airsync_mapping_enabled", False)) and bool(mappings)
        )

        rows: List = []
        keys: List[str] = []
        source_rows = clean_rows if use_mapped else view_rows
        for r, k in zip(source_rows, clean_keys):
            if k not in written_keys:
                rows.append(r)
                keys.append(k)
        if not rows:
            self.emit(f"{log_prefix} 任务「{task.name}」本轮新增已写入过智能表格，跳过重复写入（仅重试微信）")
            return False
        return self._airsync_finish(
            task, "mapped" if use_mapped else "raw",
            rows, keys, remark, headers, written_keys, log_prefix)

    def _airsync_finish(self, task: MonitorTask, kind: str, rows, keys,
                        remark, headers, written_keys, log_prefix: str) -> bool:
        """写一批数据并处理结果：成功记已写标记，失败入「待补写」队列。"""
        ok, detail = self._airsync_write_batch(
            task, kind, rows, keys, remark, headers)
        if ok:
            # 合并（并集）而非覆盖：本轮真正新增的行键并入历史已写记录，
            # 保留上一轮已写但本轮因失败被再次检出的行键，防止重复写入。
            task.airsync_written_keys = sorted(written_keys | set(keys))
            self.store.save(task)
            self.emit(f"{log_prefix} 任务「{task.name}」已写入智能表格（{detail}）")
            return False
        self.emit(f"{log_prefix} 任务「{task.name}」写入智能表格失败: {detail}")
        if detail.startswith("来源列不存在"):
            # 配置问题（映射里的来源列写错了），重试永远不会成功，不入队
            return False
        self._airsync_enqueue(task, kind, rows, keys, remark, headers)
        self.emit(
            f"{log_prefix} 任务「{task.name}」本轮 {len(rows)} 行已入「待补写」队列："
            f"微信/企微不再整批重发，下一轮轮询只补写表格")
        return False

    def _airsync_write_batch(self, task: MonitorTask, kind: str, rows, keys,
                             remark, headers):
        """写一批数据到智能表格，返回 (成功?, 详情)。

        kind="mapped"：按列映射逐列写入（rows 为原始表整行列表，headers 用于定位来源列）；
        kind="raw"：按「起始列/列数」整块追加（rows 为提取后的视图行）。
        """
        fill_cols = [
            str(c).strip()
            for c in (getattr(task, "airsync_fill_columns", []) or [])
            if str(c).strip()
        ]
        fill_enabled = (
            bool(getattr(task, "airsync_fill_enabled", False)) and bool(fill_cols)
        )
        try:
            if kind == "mapped":
                header_index = {}
                for i, h in enumerate(headers or []):
                    name = str(h).strip()
                    if not name:
                        continue
                    header_index.setdefault(name, i)
                    header_index.setdefault(name.casefold(), i)
                mapped_columns = []
                missing = []
                for m in (getattr(task, "airsync_mappings", []) or []):
                    src = str(m.get("source") or "").strip()
                    tgt = str(m.get("target") or "").strip()
                    if not src or not tgt:
                        continue
                    values, resolved = _resolve_mapping_values(
                        src, header_index, rows, remark)
                    if not resolved:
                        missing.append(src)
                        continue
                    mapped_columns.append((tgt, values))
                if missing:
                    return False, "来源列不存在 " + ", ".join(missing)
                return monitor_engine.airsync_append_mapped(
                    task.airsync_webhook, task.airsync_token,
                    task.airsync_sheet, task.airsync_start_col,
                    mapped_columns,
                    fill_cols if fill_enabled else [],
                    len(rows),
                    fill_lookback=getattr(task, "airsync_fill_lookback", 50),
                    fill_repair=bool(getattr(task, "airsync_fill_repair", False)),
                )
            return monitor_engine.airsync_append(
                task.airsync_webhook, task.airsync_token,
                task.airsync_sheet, task.airsync_start_col,
                task.airsync_col_count, rows,
                fill_columns=fill_cols if fill_enabled else None,
                fill_lookback=getattr(task, "airsync_fill_lookback", 50),
                fill_repair=bool(getattr(task, "airsync_fill_repair", False)),
            )
        except Exception as exc:
            logger.exception("写入智能表格失败 %s", task.name)
            return False, str(exc)

    def _airsync_enqueue(self, task: MonitorTask, kind: str, rows, keys,
                         remark, headers) -> None:
        """把写表失败的一批数据放入待补写队列（最多保留最近 20 批）。"""
        queue = [b for b in (getattr(task, "airsync_pending", []) or [])
                 if isinstance(b, dict)]
        queue.append({
            "kind": kind,
            "rows": rows,
            "keys": list(keys),
            "remark": str(remark or ""),
            "headers": list(headers or []),
        })
        task.airsync_pending = queue[-20:]
        # 这批行的写入已交给队列：同时并入「已写标记」，避免下轮因微信发送失败
        # 保留基线、同一批行被再次检出后又走 _write_airsync 写第二遍。
        if keys:
            merged = set(task.airsync_written_keys or []) | set(keys)
            task.airsync_written_keys = sorted(merged)
        self.store.save(task)

    def _airsync_replay_pending(self, task: MonitorTask, log_prefix: str) -> None:
        """补写上一轮写表失败而入队的数据：只写表格，不重发微信/企微。"""
        queue = [b for b in (getattr(task, "airsync_pending", []) or [])
                 if isinstance(b, dict)]
        if not queue:
            return
        if not getattr(task, "airsync_enabled", False):
            # 任务已关掉智能表格写入：清空队列，避免一直挂着
            task.airsync_pending = []
            self.store.save(task)
            return
        remaining = []
        for pos, batch in enumerate(queue):
            ok, detail = self._airsync_write_batch(
                task,
                str(batch.get("kind") or "raw"),
                batch.get("rows") or [],
                batch.get("keys") or [],
                str(batch.get("remark") or ""),
                batch.get("headers") or [],
            )
            if ok:
                self.emit(f"{log_prefix} 任务「{task.name}」补写智能表格成功（{detail}）")
                continue
            self.emit(f"{log_prefix} 任务「{task.name}」补写智能表格仍失败: {detail}")
            # 仍在失败：本批及之后的批次留到下一轮，别接着硬打
            remaining.extend(queue[pos:])
            break
        task.airsync_pending = remaining
        self.store.save(task)

    @staticmethod
    def _limit_hit(task: MonitorTask, n: int) -> bool:
        """清洗后条数判断：len(clean_rows) OP limit_count 为真即拦截（本次不发送）。"""
        op = task.limit_op
        c = task.limit_count
        if op == ">":
            return n > c
        if op == "<":
            return n < c
        if op == "==":
            return n == c
        return False

    def _advance_baseline(self, task: MonitorTask, fp: str,
                          headers, rows, key_columns) -> None:
        """把当前文件推进为"已处理"基线（与发送成功语义一致），供条数判断拦截后调用。"""
        if task.compare_enabled:
            task.baseline = {"__prev__":
                             monitor_engine.build_baseline(headers, rows, key_columns)}
        else:
            task.seen_files[os.path.basename(fp)] = monitor_engine.file_fingerprint(fp)
        self.store.save(task)

    @staticmethod
    def _resolve_send_order(task, png_path, out_file):
        """按任务配置的发送顺序（text/image/attachment）解析本轮粘贴方案。

        返回 (files, text_first)：
        - files：图片/附件按顺序排成的文件列表（一次 CF_HDROP 粘贴，卡片顺序=列表顺序）
        - text_first：文字类排最前 → 先粘文字再粘文件（文字在前）；否则文件在前
        send_order 缺失或非法时回退默认（文字在前，然后图片、文件），兼容旧配置。
        """
        order = list(getattr(task, "send_order", None)
                     or ["text", "image", "attachment"])
        files_map = {}
        if png_path and os.path.exists(png_path):
            files_map["image"] = png_path
        if out_file and os.path.exists(out_file):
            files_map["attachment"] = out_file
        kinds = [k for k in order if k in files_map]
        for k in ("image", "attachment"):
            if k in files_map and k not in kinds:
                kinds.append(k)
        files = [files_map[k] for k in kinds]
        text_first = bool(order) and order[0] == "text"
        return files, text_first

    def _send_merged(self, person: str, text, files, task: MonitorTask,
                     prefix: str, text_first: bool = False,
                     row_count: int = 0, sender=None) -> None:
        """合并推送：文字/图片/附件一次粘贴 + 一次 Enter（v1.5.0 批处理合并约束）。

        - text+files → send_text_and_files（两步粘贴：文字/文件先后由 text_first 决定）
        - 仅 files → send_files_batch（一次粘贴 + Enter）
        - 仅 text → send_message（原逻辑）
        发送返回 False 视为失败（抛异常由调用方计入 msg_failed）。
        row_count = 本轮推送条数，用于 @ 的条数阈值条件（大于/小于/等于…）。
        """
        sender = sender or WeChatSender.shared_instance()
        # 群聊 @（随本条监控任务配置走）：@ 开关 + @目标 + 本轮条数条件都满足才 @
        at_kwargs = {}
        if should_mention(task, row_count):
            at_kwargs = {
                "at_members": _split_rm_values(getattr(task, "at_members", "")),
                "at_all": bool(getattr(task, "at_all", False)),
            }
        at_mode = normalize_at_attach(getattr(task, "at_attach", "text"))
        if files and text and at_kwargs and at_mode == "text":
            # @ 跟随文字：文字单独一条（带 @），图片/附件另发一批，@ 与文字同一个气泡
            if text_first:
                ok = sender.send_message(
                    content=text, recipient=person, first_send=False,
                    chat_delay=task.chat_delay, fast_mode=True,
                    **at_kwargs,
                )
                if ok:
                    ok = sender.send_files_batch(
                        file_paths=files, recipient=person,
                        chat_delay=task.chat_delay, fast_mode=True,
                    )
            else:
                ok = sender.send_files_batch(
                    file_paths=files, recipient=person,
                    chat_delay=task.chat_delay, fast_mode=True,
                )
                if ok:
                    ok = sender.send_message(
                        content=text, recipient=person, first_send=False,
                        chat_delay=task.chat_delay, fast_mode=True,
                        **at_kwargs,
                    )
        elif files and text:
            ok = sender.send_text_and_files(
                text=text, file_paths=files, recipient=person,
                chat_delay=task.chat_delay, fast_mode=True,
                text_first=text_first,
                **at_kwargs,
            )
        elif files:
            # 「跟随文字」模式但没有文字可挂 → 不 @（避免又冒出一条单独的 @）
            ok = sender.send_files_batch(
                file_paths=files, recipient=person,
                chat_delay=task.chat_delay, fast_mode=True,
                **({} if at_mode == "text" else at_kwargs),
            )
        else:
            ok = sender.send_message(
                content=text or "", recipient=person, first_send=False,
                chat_delay=task.chat_delay, fast_mode=True,
                **at_kwargs,
            )
        if not ok:
            raise RuntimeError("微信合并发送返回失败")
        names = [os.path.basename(f) for f in files]
        if text and names:
            self.emit(f"{prefix} → 「{person}」已发送文字+{len(names)}个文件")
        elif names:
            self.emit(f"{prefix} → 「{person}」已发送{len(names)}个文件")
        else:
            self.emit(f"{prefix} → 「{person}」已发送文字")

    def _send_agent_api(self, task: MonitorTask, text, files, prefix: str,
                        row_count: int = 0):
        """Agent WeChat API 额外渠道：逐接收人发送本轮同一份内容。

        连接信息取全局设置；发送复用 _send_merged（含 @ 条数条件与合并顺序）。
        返回 (成功人数, 失败人数)。
        """
        from .agent_wechat import AgentWeChatClient, AgentWeChatSender
        from .config_manager import ConfigManager

        settings = ConfigManager().load_global_settings()
        base = str(settings.get("agent_api_base_url", "") or "")
        token = str(settings.get("agent_api_token", "") or "")
        account = str(settings.get("agent_api_account", "") or "")
        if not base.strip() and not token.strip():
            self.emit(
                f"{prefix} 任务「{task.name}」未配置 Agent WeChat API，跳过该渠道")
            return 0, len(task.recipients)
        sender = AgentWeChatSender(
            AgentWeChatClient(
                base, token, account, log=lambda m: self.emit(m)),
            log=lambda m: self.emit(m),
        )
        if not sender.initialize():
            return 0, len(task.recipients)
        _, text_first = self._resolve_send_order(task, None, None)
        delivered = 0
        failed = 0
        total = max(1, len(task.recipients))
        for person in task.recipients:
            if self._stop:
                failed += len(task.recipients) - delivered - failed
                break
            if not str(person or "").strip():
                continue
            try:
                self._send_merged(
                    person, text, files, task, prefix,
                    text_first=text_first, row_count=row_count,
                    sender=sender,
                )
                delivered += 1
            except Exception as exc:
                failed += 1
                logger.exception("Agent API 推送失败 %s", person)
                self.emit(f"{prefix} → 「{person}」Agent API 推送失败: {exc}")
            self.task_progress.emit(task.name, delivered + failed, total)
        return delivered, failed

    def _send_wecom(self, task: MonitorTask, texts, png_path, out_file,
                    source_fp: str, prefix: str):
        """企业微信群机器人 webhook 发送（v1.8.0）：纯 HTTP，不占用微信批次锁。

        内容复用本轮生成的文字/图片/表格文件；勾选「发送源文件」时把最新源 Excel 一并发送。
        任一子项失败即返回 (False, 失败详情)，由调用方记录日志并触发失败通知。
        """
        from . import wecom_sender

        items = []  # (标签, 发送函数)
        if task.send_text and texts:
            items.append(("文字", lambda: wecom_sender.send_text(
                task.wxwork_webhook, "\n".join(texts))))
        if task.send_image and png_path and os.path.exists(png_path):
            items.append(("图片", lambda: wecom_sender.send_image(
                task.wxwork_webhook, png_path)))
        if task.send_file and out_file and os.path.exists(out_file):
            items.append(("表格文件", lambda: wecom_sender.send_file(
                task.wxwork_webhook, out_file)))
        if task.send_source_file and source_fp and os.path.exists(source_fp):
            items.append(("源文件", lambda: wecom_sender.send_file(
                task.wxwork_webhook, source_fp)))
        if not items:
            return True, "无内容可发"
        for label, send in items:
            try:
                ok, detail = send()
            except Exception as exc:
                logger.exception("企微发送%s失败 %s", label, task.name)
                return False, f"{label}: {exc}"
            if not ok:
                return False, f"{label}: {detail}"
            # 图片降级为文件方式发送时，把原因落到日志里，方便排查
            extra = f"（{detail}）" if detail and detail != "ok" else ""
            self.emit(f"{prefix} 任务「{task.name}」企业微信已发送{label}{extra}")
        return True, "ok"

    def emit(self, msg: str) -> None:
        self.log.emit(msg)
        logger.info(msg)