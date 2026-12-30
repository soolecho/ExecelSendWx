"""监控配置模型与持久化。

监控场景：企业微信客户端「聊天文件自动下载」会把群文件自动保存到本地
固定目录。本模块负责新建/编辑/删除监控任务，并持久化到
%LOCALAPPDATA%\\ExcelSendWx\\monitors\\monitors.json。

每个监控任务：监控一个本地目录 → 按规则筛选数据 → 可选与上次对比找增量
→ 有新内容才推送（文字/图片/生成表格文件）到个人微信（复用 wxauto）。

时间窗语义与 ScheduleTask 保持一致（daily/weekly/once + HH:MM 时间点），
空 times 表示 24 小时轮询；poll_interval_min 控制扫描周期。
"""
import json
import os
import tempfile
import threading
from dataclasses import dataclass, field, asdict
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional


MONITOR_VERSION = 11

# 监控任务 @ 触发的「本轮条数」条件：clean_rows 与阈值比较，满足才 @。
# 旧配置 at_condition=always → 保持"只要 @ 开关打开就 @"的原行为。
AT_CONDITION_LABELS = {
    "always": "不限条数",
    "gt": "大于",
    "ge": "大于等于",
    "lt": "小于",
    "le": "小于等于",
    "eq": "等于",
}

# @ 与内容的组合方式：text=@ 和文字同一条（图片/附件另发）；first=@ 随首条内容（旧行为）
AT_ATTACH_LABELS = {
    "text": "跟随文字消息（@和文字同一条）",
    "first": "随首条内容（@单独一条）",
}


def normalize_at_attach(value) -> str:
    v = str(value or "text").strip()
    return v if v in AT_ATTACH_LABELS else "text"


def at_condition_met(task: "MonitorTask", row_count: int) -> bool:
    """本轮推送条数是否满足该监控任务的 @ 条件（仅判断条数，不看 @ 开关）。"""
    cond = str(getattr(task, "at_condition", "always") or "always").strip()
    if cond not in AT_CONDITION_LABELS or cond == "always":
        return True
    try:
        threshold = int(getattr(task, "at_count", 0) or 0)
    except (TypeError, ValueError):
        threshold = 0
    try:
        count = int(row_count or 0)
    except (TypeError, ValueError):
        count = 0
    if cond == "gt":
        return count > threshold
    if cond == "ge":
        return count >= threshold
    if cond == "lt":
        return count < threshold
    if cond == "le":
        return count <= threshold
    if cond == "eq":
        return count == threshold
    return True


def should_mention(task: "MonitorTask", row_count: int) -> bool:
    """本轮是否需要 @：@ 开关打开 + 有 @ 目标 + 条数条件满足，三者都成立。"""
    if not bool(getattr(task, "at_enabled", False)):
        return False
    has_target = bool(str(getattr(task, "at_members", "") or "").strip()) or bool(
        getattr(task, "at_all", False)
    )
    if not has_target:
        return False
    return at_condition_met(task, row_count)


def _default_send_order() -> List[str]:
    """监控合并发送默认顺序：文字 → 图片 → 表格文件（旧行为兼容）。"""
    return ["text", "image", "attachment"]


def _parse_send_order(data: Dict) -> List[str]:
    """解析发送顺序配置：仅允许 text/image/attachment，去重保序并补全缺项。

    旧配置无 send_order 或值非法时回退默认（文字在前，然后图片、文件），
    保证升级后行为与旧版一致。
    """
    allowed = ("text", "image", "attachment")
    raw = data.get("send_order")
    if not isinstance(raw, list):
        return _default_send_order()
    seen = set()
    out = []
    for it in raw:
        k = str(it).strip()
        if k in allowed and k not in seen:
            seen.add(k)
            out.append(k)
    for k in allowed:
        if k not in seen:
            out.append(k)
    return out


@dataclass
class CleanRule:
    """单条数据清洗/校验规则。

    加工顺序：去空格(strip_space) -> 去空(drop_empty，空值剔除) ->
    去非数字(keep_digits_only) -> 取前 N 位(take_first_n>0) -> 前缀校验(require_prefix 非空时 startswith)。
    on_fail="drop" 整行剔除；on_fail="keep" 保留清洗后的值但不本行剔除外。
    """
    column: str = ""
    strip_space: bool = True
    drop_empty: bool = False     # 清洗后为空则按 on_fail 处理（drop=剔除该行）
    keep_digits_only: bool = False
    take_first_n: int = 0        # 0=不截取
    require_prefix: str = ""
    on_fail: str = "drop"        # "drop" | "keep"

    def to_dict(self) -> Dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict) -> "CleanRule":
        def _s(key, default=""):
            v = data.get(key)
            return str(v) if v is not None else default

        def _b(key, default):
            v = data.get(key)
            return bool(v) if isinstance(v, bool) else default

        def _i(key, default):
            try:
                return int(data.get(key, default))
            except (TypeError, ValueError):
                return default

        on_fail = _s("on_fail", "drop")
        if on_fail not in ("drop", "keep"):
            on_fail = "drop"
        return cls(
            column=_s("column"),
            strip_space=_b("strip_space", True),
            drop_empty=_b("drop_empty", False),
            keep_digits_only=_b("keep_digits_only", False),
            take_first_n=max(0, _i("take_first_n", 0)),
            require_prefix=_s("require_prefix"),
            on_fail=on_fail,
        )


def _monitors_dir() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        base = Path(local_app_data) / "ExcelSendWx" / "monitors"
    else:
        base = Path(tempfile.gettempdir()) / "ExcelSendWx" / "monitors"
    base.mkdir(parents=True, exist_ok=True)
    return base


MONITOR_INDEX_FILE = _monitors_dir() / "monitors.json"


def _new_task_id() -> str:
    return datetime.now().strftime("mon_%Y%m%d%H%M%S%f")


def normalize_sort_rules(value) -> List[Dict[str, str]]:
    """规范化多条件排序：[{column, order}]，去空、按列名去重（保留先出现的）。"""
    result: List[Dict[str, str]] = []
    seen = set()
    if not isinstance(value, list):
        return result
    for item in value:
        column = order = ""
        if isinstance(item, dict):
            column = str(item.get("column") or "").strip()
            order = str(item.get("order") or "").strip().lower()
        elif isinstance(item, (list, tuple)) and len(item) >= 1:
            column = str(item[0] or "").strip()
            if len(item) >= 2:
                order = str(item[1] or "").strip().lower()
        if not column:
            continue
        if order not in ("asc", "desc"):
            order = "asc"
        key = column.casefold()
        if key in seen:
            continue
        seen.add(key)
        result.append({"column": column, "order": order})
    return result


def _parse_sort_rules(data: Dict) -> List[Dict[str, str]]:
    """读取多条件排序；旧配置只有 sort_column/sort_order 时自动迁移成一条。"""
    rules = normalize_sort_rules(data.get("sort_rules"))
    if rules:
        return rules
    column = str(data.get("sort_column") or "").strip()
    if not column:
        return []
    order = str(data.get("sort_order") or "asc").strip().lower()
    return [{"column": column, "order": order if order in ("asc", "desc") else "asc"}]


def _normalize_mappings(value) -> List[Dict[str, str]]:
    """规范化列映射列表：[{target, source}]，去空、按目标列去重。"""
    result: List[Dict[str, str]] = []
    seen = set()
    if not isinstance(value, list):
        return result
    for item in value:
        target = source = ""
        if isinstance(item, dict):
            target = str(item.get("target") or "").strip()
            source = str(item.get("source") or "").strip()
        elif isinstance(item, (list, tuple)) and len(item) >= 2:
            target, source = str(item[0] or "").strip(), str(item[1] or "").strip()
        if not target or not source:
            continue
        key = target.upper()
        if key in seen:
            continue
        seen.add(key)
        result.append({"target": target, "source": source})
    return result


def _split_list(value) -> List[str]:
    """逗号/分号/换行分隔多值 → 去空去重列表。"""
    if isinstance(value, list):
        items = value
    else:
        items = str(value or "").split()
    result = []
    seen = set()
    for it in items:
        for part in str(it).replace("；", ";").replace("，", ",").replace("\n", ",").split(","):
            part = part.strip()
            if part and part not in seen:
                seen.add(part)
                result.append(part)
    return result


@dataclass
class MonitorTask:
    id: str
    name: str
    enabled: bool = True
    # 文件来源
    watch_path: str = ""
    file_pattern: str = "*.xlsx;*.xls"
    # 文件名前缀过滤：非空时只处理文件名以该前缀开头的文件；留空=全量
    file_prefix: str = ""
    # 筛选规则：sheet_name 空=第一个 sheet；filter_column 空=不筛选(全表)
    sheet_name: str = ""
    filter_column: str = ""
    filter_values: List[str] = field(default_factory=list)
    # 对比增量（可选项）：compare_enabled=False 则不对比，检测到新文件即推送
    compare_enabled: bool = True
    # 开启对比时使用：baseline[file_key] -> List[row_key] 已处理行键集合
    baseline: Dict[str, List[str]] = field(default_factory=dict)
    # 关闭对比时使用：seen_files[文件名] -> 指纹（size/mtime），判定"新文件"
    seen_files: Dict[str, str] = field(default_factory=dict)
    # 推送选项（可多选）
    send_text: bool = True
    send_image: bool = False
    send_file: bool = False
    # 推送目标（个人微信名）
    recipients: List[str] = field(default_factory=list)
    # 群聊 @ 成员（随本条监控任务配置走）：开关 + 成员名单（/ ; 、 ， , 分隔）+ @所有人
    at_enabled: bool = False
    at_members: str = ""
    at_all: bool = False
    # 本轮 @ 触发条数条件（随任务保存）：always/gt/ge/lt/le/eq + 阈值条数。
    # 例：at_condition="gt", at_count=10 → 本轮新增超过 10 条才 @。
    at_condition: str = "always"
    at_count: int = 0
    # @ 组合方式（随任务保存）：text=@和文字同一条；first=@随首条内容
    at_attach: str = "text"
    # 时间窗 + 轮询周期：times 空=全天；repeat_mode/days/run_dates 同 ScheduleTask
    repeat_mode: str = "daily"
    days: List[int] = field(default_factory=list)
    run_dates: List[str] = field(default_factory=list)
    times: List[str] = field(default_factory=list)
    poll_interval_min: int = 5
    # 发送参数
    chat_delay: float = 0.3
    send_interval: float = 0.5
    minimize_after: bool = True
    keep_unlocked: bool = False
    relock_after: bool = False
    # 对比列：决定"新增"用哪些列（空 = 全部列）
    compare_columns: List[str] = field(default_factory=list)
    # 数据清洗/校验规则（每条规则针对一列，由"列设置"面板统一生成）
    clean_rules: List[CleanRule] = field(default_factory=list)
    # 发送提取列：只把这几列写入推送文字/图片/文件（空 = 全部列）
    extract_columns: List[str] = field(default_factory=list)
    # 输出排序（可选）：清洗后的行先按指定列排序，再生成文字/图片/文件/智能表格。
    # sort_order：asc=升序（旧→新），desc=降序（新→旧）；sort_column 为空=不排序。
    sort_enabled: bool = False
    sort_column: str = ""
    sort_order: str = "asc"
    # 多条件排序：[{column, order}] 逐级比较；为空时回退上面的单列字段（兼容旧配置）
    sort_rules: List[Dict[str, str]] = field(default_factory=list)
    # 指定区域截图（仅「关闭对比」模式生效）：勾选后图片内容改为截取 sheet 指定区域
    snapshot_enabled: bool = False
    snapshot_range: str = ""  # 如 "A1:F20"；留空 = 整表已用区域
    # 截图来源工作表：留空/与 sheet_name 相同 = 用数据表；可指定另一个 sheet
    snapshot_sheet: str = ""
    # 推送文字自定义标题（如"光缆故障新增提醒"），未配置用默认
    text_title: str = ""
    # 自定义备注列：非空时，在提取列每行末尾追加一列该固定文案（所有行相同）。
    # 紧随提取列之后（如提取3列 → 第4列为备注），作用于文字/图片/文件/智能表格。
    remark_text: str = ""
    # 推送文字是否附带逐行明细（勾选才显示 列:值；否则只显示标题+条数）
    text_detail: bool = True
    # 合并发送的粘贴/排列顺序（text/image/attachment；缺省=文字在前，然后图片、文件）
    send_order: List[str] = field(default_factory=_default_send_order)
    # 清洗后条数判断拦截：当 len(clean_rows) OP limit_count 为真时，本次不发送（命中拦截）。
    # limit_op: ''=不启用（兼容旧配置）；'>'=条数大于阈值时拦截；'<'=条数小于阈值时拦截；
    #          '=='=条数等于阈值时拦截。不发送时基线照常推进（避免被反复拦截刷日志）。
    limit_enabled: bool = False
    limit_op: str = ""          # ''/'>'/'<'/'=='
    limit_count: int = 0
    # 命中条数判断（本次不发微信）时，是否仍把清洗后的数据写入智能表格。
    # 默认关闭：保持旧行为（拦截时整轮跳过，不写表）。勾选后可做到「只汇总不打扰」。
    limit_write_airsync: bool = False
    # 是否递归扫描监控目录的子文件夹（默认仅当前层，避免大目录过慢）
    include_subdir: bool = False
    # 首次开始自动监控的时间基线（time.time()）：首次轮询时把目录里已有文件
    # 视为历史遗留，不推送，只处理基线之后新增的文件；0 = 尚未建立基线。
    # 手动执行（一键执行一次）不受该基线限制。修改监控目录/匹配规则/前缀时重置。
    file_baseline_ts: float = 0.0
    # 每天运行时间段（HH:MM，起:止）。空=全天；支持跨夜如 22:00-07:00。
    active_start: str = ""
    active_end: str = ""
    # 消息发送时间段（HH:MM，起:止）：只限制发微信/企业微信/Agent，
    # 时段外照常扫描并写入智能表格，只是不发消息。空=全天发送（兼容旧配置）；
    # 起止相同=全天；支持跨夜如 22:00-07:00。
    send_start: str = ""
    send_end: str = ""
    # 写入智能表格（AirScript webhook，独立可选出口）：把清洗/提取后的行"去掉首行标题"
    # 追加写入自己拥有的金山智能表格指定 sheet 的指定列，从最后一个非空行往下逐行写入。
    # 凭证使用 AirScript-Token（webhook 请求头），与现有 wps_sid 读取链路完全独立。
    airsync_enabled: bool = False
    airsync_webhook: str = ""   # 脚本 webhook 链接
    airsync_token: str = ""     # AirScript 脚本令牌（放请求头 AirScript-Token）
    airsync_sheet: str = ""     # 目标 sheet 名；留空 = 表内活动表
    airsync_start_col: int = 1  # 起始列，1=A，2=B ...
    airsync_col_count: int = 0  # 每行写入列数；0=写入该行全部列
    # 列映射写入：按「目标列 ← 来源列」逐列写入，目标列支持 A/1/表头名。
    # 开启后忽略「起始列/列数」，只写映射中配置的列，未配置的列不动。
    airsync_mapping_enabled: bool = False
    airsync_mappings: List[Dict[str, str]] = field(default_factory=list)
    # 公式下拉填充：把目标表最后一行的公式/内容向下填充到本次新增行（相对引用随行调整）。
    airsync_fill_enabled: bool = False
    airsync_fill_columns: List[str] = field(default_factory=list)
    # 上一行为空时向上回溯的行数；找不到模板时再从数据区开头向后兜底查找。
    airsync_fill_lookback: int = 50
    # 修复历史空白：把历史行里空白的公式单元格按上方最近的公式补齐。
    airsync_fill_repair: bool = False
    # airsync 已写标记：记录最近一次成功写入智能表格的行键（new_keys 副本）。
    # 同一批因微信发送失败保留基线重试时，若行键与已写标记一致则跳过 airsync 重复写入；
    # 微信发送全部成功后随基线推进一并清空。旧配置默认空 = 正常写入。
    airsync_written_keys: List[str] = field(default_factory=list)
    # 智能表格「待补写」队列：写表失败（WPS 正忙/操作被中断）时本轮数据先入队，
    # 微信/企微照常发送且不再整批重推；下一轮轮询只补写表格、不重发消息。
    # 每批 {"kind","rows","keys","remark","headers"}，最多保留最近 20 批。
    airsync_pending: List[Dict] = field(default_factory=list)
    # 发送渠道（v1.8.0）：微信发送开关（默认开，兼容旧配置）；企业微信 webhook 群机器人发送。
    # 两渠道各自独立开关，可单用可同用；企微发送为纯 HTTP，不占用微信发送批次锁。
    wx_enabled: bool = True
    wxwork_enabled: bool = False
    wxwork_webhook: str = ""          # 企微群机器人 webhook（含 key）
    # Agent WeChat API 额外推送渠道（连接信息在全局设置，任务级独立开关）。
    # 纯 HTTP，不占用微信发送批次锁；失败只记日志，不参与基线推进。
    agent_api_enabled: bool = False
    wxwork_fail_enabled: bool = False # 发送失败时向另一个 webhook 推送失败摘要的开关
    wxwork_fail_webhook: str = ""     # 失败通知 webhook
    send_source_file: bool = False    # 源文件发送：把本轮检出的最新源 Excel 随渠道一起发
    # 连续发送失败暂停重试：fail_streak 记录连续失败次数，达到阈值后暂停自动重试
    # 「该批次旧内容」；fail_file 记录最近一次失败处理的文件名，用于判定下轮是否仍是
    # 同一批旧内容（新文件到来自动清零恢复）。旧配置默认 0/空，不影响既有行为。
    fail_streak: int = 0
    fail_file: str = ""
    created_at: str = ""
    updated_at: str = ""

    # ------- 序列化 -------
    def to_dict(self) -> Dict:
        data = asdict(self)
        data["version"] = MONITOR_VERSION
        return data

    @classmethod
    def from_dict(cls, data: Dict) -> "MonitorTask":
        def _s(key, default=""):
            v = data.get(key)
            return str(v) if v is not None else default

        def _b(key, default):
            v = data.get(key)
            return bool(v) if isinstance(v, bool) else default

        def _f(key, default):
            try:
                return float(data.get(key, default))
            except (TypeError, ValueError):
                return default

        def _i(key, default):
            try:
                return int(data.get(key, default))
            except (TypeError, ValueError):
                return default

        days = [d for d in data.get("days", []) if isinstance(d, int)] if isinstance(
            data.get("days"), list
        ) else []
        days = sorted(d for d in set(days) if 1 <= d <= 7)
        run_dates = sorted(
            d for d in dict.fromkeys(str(x).strip() for x in data.get("run_dates", [])) if d
        )
        times = _split_list(data.get("times"))
        base = data.get("baseline")
        seen = data.get("seen_files")
        task = cls(
            id=_s("id", _new_task_id()),
            name=_s("name", "未命名监控"),
            enabled=_b("enabled", True),
            watch_path=_s("watch_path"),
            file_pattern=_s("file_pattern", "*.xlsx;*.xls"),
            file_prefix=_s("file_prefix"),
            sheet_name=_s("sheet_name"),
            filter_column=_s("filter_column"),
            filter_values=_split_list(data.get("filter_values")),
            compare_enabled=_b("compare_enabled", True),
            baseline={
                str(k): list(v) for k, v in base.items()
            } if isinstance(base, dict) else {},
            seen_files={
                str(k): str(v) for k, v in seen.items()
            } if isinstance(seen, dict) else {},
            send_text=_b("send_text", True),
            send_image=_b("send_image", False),
            send_file=_b("send_file", False),
            recipients=_split_list(data.get("recipients")),
            at_enabled=_b("at_enabled", False),
            at_members=_s("at_members"),
            at_all=_b("at_all", False),
            at_condition=_s("at_condition", "always") or "always",
            at_count=max(0, _i("at_count", 0)),
            at_attach=normalize_at_attach(data.get("at_attach", "text")),
            repeat_mode=_s("repeat_mode", "daily") or "daily",
            days=days,
            run_dates=run_dates,
            times=times,
            poll_interval_min=max(1, _i("poll_interval_min", 5)),
            chat_delay=_f("chat_delay", 0.3),
            send_interval=_f("send_interval", 0.5),
            minimize_after=_b("minimize_after", True),
            keep_unlocked=_b("keep_unlocked", False),
            relock_after=_b("relock_after", False),
            clean_rules=[
                CleanRule.from_dict(c) for c in data.get("clean_rules", [])
                if isinstance(c, dict)
            ],
            compare_columns=_split_list(data.get("compare_columns")),
            extract_columns=_split_list(data.get("extract_columns")),
            sort_enabled=_b("sort_enabled", False),
            sort_column=_s("sort_column"),
            sort_rules=_parse_sort_rules(data),
            sort_order=(
                _s("sort_order", "asc").lower()
                if _s("sort_order", "asc").lower() in ("asc", "desc")
                else "asc"
            ),
            snapshot_enabled=_b("snapshot_enabled", False),
            snapshot_range=_s("snapshot_range"),
            snapshot_sheet=_s("snapshot_sheet"),
            text_title=_s("text_title"),
            text_detail=_b("text_detail", True),
            remark_text=_s("remark_text"),
            send_order=_parse_send_order(data),
            limit_enabled=_b("limit_enabled", False),
            limit_op=_s("limit_op", ""),
            limit_count=max(0, _i("limit_count", 0)),
            limit_write_airsync=_b("limit_write_airsync", False),
            include_subdir=_b("include_subdir", False),
            file_baseline_ts=max(0.0, _f("file_baseline_ts", 0.0)),
            active_start=_s("active_start"),
            active_end=_s("active_end"),
            send_start=_s("send_start"),
            send_end=_s("send_end"),
            airsync_enabled=_b("airsync_enabled", False),
            airsync_webhook=_s("airsync_webhook"),
            airsync_token=_s("airsync_token"),
            airsync_sheet=_s("airsync_sheet"),
            airsync_start_col=max(1, _i("airsync_start_col", 1)),
            airsync_col_count=max(0, _i("airsync_col_count", 0)),
            airsync_mapping_enabled=_b("airsync_mapping_enabled", False),
            airsync_mappings=_normalize_mappings(data.get("airsync_mappings")),
            airsync_fill_enabled=_b("airsync_fill_enabled", False),
            airsync_fill_columns=_split_list(data.get("airsync_fill_columns")),
            airsync_fill_lookback=min(
                500, max(1, _i("airsync_fill_lookback", 50))),
            airsync_fill_repair=_b("airsync_fill_repair", False),
            airsync_written_keys=[
                str(k) for k in data.get("airsync_written_keys", [])
                if isinstance(k, (str, int, float))
            ],
            airsync_pending=[
                b for b in (data.get("airsync_pending") or [])
                if isinstance(b, dict) and isinstance(b.get("rows"), list)
            ][-20:],
            fail_streak=max(0, _i("fail_streak", 0)),
            fail_file=_s("fail_file"),
            wx_enabled=_b("wx_enabled", True),
            wxwork_enabled=_b("wxwork_enabled", False),
            wxwork_webhook=_s("wxwork_webhook"),
            wxwork_fail_enabled=_b("wxwork_fail_enabled", False),
            wxwork_fail_webhook=_s("wxwork_fail_webhook"),
            agent_api_enabled=_b("agent_api_enabled", False),
            send_source_file=_b("send_source_file", False),
            created_at=_s("created_at"),
            updated_at=_s("updated_at"),
        )
        return task


def carry_file_baseline_ts(task: MonitorTask, source: Optional[MonitorTask]) -> None:
    """编辑已有监控任务时沿用首次启动基线；监控来源变更则清空，让下次轮询重建。

    来源 = 监控目录 / 文件匹配 / 文件名前缀 / 是否递归子目录。任一变化后旧基线
    不再代表"该目录的历史文件"，必须重新建立，否则会把新目录里的历史文件当新增。
    """
    if source is None:
        return
    task.file_baseline_ts = max(
        0.0, float(getattr(source, "file_baseline_ts", 0.0) or 0.0))
    if (
        source.watch_path != task.watch_path
        or source.file_pattern != task.file_pattern
        or source.file_prefix != task.file_prefix
        or bool(source.include_subdir) != bool(task.include_subdir)
    ):
        task.file_baseline_ts = 0.0


def _now_in_window(task: MonitorTask, now: datetime) -> bool:
    """判断当前是否为任务的活动监控日。

    daily=每天；weekly=指定的周几；once=指定的执行日期之一。
    监控采用轮询（poll_interval_min 节流），times 字段暂不参与日期判定，
    保留仅供将来按时间片收窄使用。

    每天运行时间段（active_start~active_end，HH:MM）：空=全天；起止相同=
    全天；支持跨夜（如 22:00-07:00 表示晚上10点到次日早上7点之间活动）。
    """
    # 时段窗口判定（对所有 repeat_mode 生效）
    s = str(task.active_start or "").strip()
    e = str(task.active_end or "").strip()
    if s and e and s != e:
        cur = now.strftime("%H:%M")
        if s < e:
            if not (s <= cur <= e):
                return False
        else:  # 跨夜
            if not (cur >= s or cur <= e):
                return False

    if task.repeat_mode == "weekly":
        return now.isoweekday() in set(task.days)
    if task.repeat_mode == "once":
        return now.strftime("%Y-%m-%d") in set(task.run_dates)
    return True  # daily


def _now_in_send_window(task: MonitorTask, now: datetime) -> bool:
    """当前是否处于「消息发送时间段」内（只影响发送，不影响写表）。

    send_start/send_end 为空或起止相同 = 全天发送（兼容未配置的老任务）；
    支持跨夜，如 22:00-07:00 表示当天 22 点后到次日 7 点前发送。
    """
    s = str(getattr(task, "send_start", "") or "").strip()
    e = str(getattr(task, "send_end", "") or "").strip()
    if not s or not e or s == e:
        return True
    cur = now.strftime("%H:%M")
    if s < e:
        return s <= cur <= e
    return cur >= s or cur <= e


def _profiles_dir() -> Path:
    """独立配置文件目录：monitors/profiles/<名称>.json，一个监控配置一个文件。"""
    base = _monitors_dir() / "profiles"
    base.mkdir(parents=True, exist_ok=True)
    return base


def _sanitize_name(name: str) -> str:
    name = "".join(c for c in (name or "")
                   if c not in '\\/:*?"<>|').strip()
    return name or "监控"


def _profile_path(name: str) -> Path:
    return _profiles_dir() / (_sanitize_name(name) + ".json")


class MonitorManager:
    """监控配置文件管理：每个监控配置 = profiles 目录下一个独立的 .json 文件。

    左侧列表 = 扫描 profiles 目录；保存/加载针对单个配置文件，便于导出、导入、
    切换运行不同的监控配置（符合"能运行不同的监控配置文件"诉求）。
    worker 的 load_all() 返回全部配置作为常驻运行池。
    旧版单索引 monitors.json 若存在且无独立配置时，自动迁移为独立文件。
    """

    def __init__(self, index_file: Optional[Path] = None):
        # index_file 仅作兼容参数保留；实际改用 profiles 目录
        self._lock = threading.Lock()
        self._migrate_legacy()

    # ---------------- 旧单索引自动迁移 ----------------
    def _migrate_legacy(self) -> None:
        try:
            with self._lock:
                legacy = MONITOR_INDEX_FILE
                if not legacy.exists():
                    return
                if list(_profiles_dir().glob("*.json")):
                    return
                with legacy.open("r", encoding="utf-8") as fp:
                    raw = json.load(fp)
                items = raw.get("monitors") if isinstance(raw, dict) else None
                if isinstance(items, list):
                    for item in items:
                        try:
                            self._save_file(MonitorTask.from_dict(item))
                        except Exception:
                            continue
                try:
                    legacy.unlink()
                except OSError:
                    pass
        except Exception:
            pass

    # ---------------- 列表 ----------------
    def load_all(self) -> List[MonitorTask]:
        with self._lock:
            tasks = []
            for p in sorted(
                _profiles_dir().glob("*.json"),
                key=lambda x: x.stat().st_mtime if x.exists() else 0,
            ):
                try:
                    with p.open("r", encoding="utf-8") as fp:
                        raw = json.load(fp)
                    tasks.append(MonitorTask.from_dict(raw))
                except Exception:
                    continue
            tasks.sort(key=lambda t: (not t.enabled, t.name.lower()))
            return tasks

    def list_profiles(self) -> List[dict]:
        with self._lock:
            out = []
            for p in sorted(_profiles_dir().glob("*.json")):
                d = {"path": str(p), "name": p.stem, "enabled": False, "updated_at": ""}
                try:
                    with p.open("r", encoding="utf-8") as fp:
                        raw = json.load(fp)
                    d["enabled"] = bool(raw.get("enabled", True))
                    d["updated_at"] = str(raw.get("updated_at", ""))
                except Exception:
                    pass
                out.append(d)
            return out

    # ---------------- 存取 ----------------
    def _save_file(self, task: MonitorTask) -> None:
        p = _profile_path(task.name)
        with p.open("w", encoding="utf-8") as fp:
            json.dump(task.to_dict(), fp, ensure_ascii=False, indent=2)

    def save(self, task: MonitorTask) -> MonitorTask:
        with self._lock:
            if not task.id:
                task.id = _new_task_id()
            now = datetime.now().isoformat(timespec="seconds")
            if not task.created_at:
                task.created_at = now
            task.updated_at = now
            # 改名或旧文件位置不同 → 删除旧 id 对应文件，避免残留
            new_name = _sanitize_name(task.name) + ".json"
            for p in _profiles_dir().glob("*.json"):
                if p.name == new_name:
                    continue
                try:
                    with p.open("r", encoding="utf-8") as fp:
                        raw = json.load(fp)
                except Exception:
                    continue
                if str(raw.get("id")) == task.id:
                    try:
                        p.unlink()
                    except OSError:
                        pass
            self._save_file(task)
            return task

    def get(self, task_id: str) -> Optional[MonitorTask]:
        for t in self.load_all():
            if t.id == task_id:
                return t
        return None

    def load_profile(self, name: str) -> Optional[MonitorTask]:
        p = _profile_path(name)
        if not p.exists():
            return None
        with self._lock:
            try:
                with p.open("r", encoding="utf-8") as fp:
                    raw = json.load(fp)
                return MonitorTask.from_dict(raw)
            except Exception:
                return None

    def delete(self, task_id: str) -> bool:
        with self._lock:
            for p in _profiles_dir().glob("*.json"):
                try:
                    with p.open("r", encoding="utf-8") as fp:
                        raw = json.load(fp)
                except Exception:
                    continue
                if str(raw.get("id")) == task_id:
                    try:
                        p.unlink()
                        return True
                    except OSError:
                        return False
            return False

    def set_enabled(self, task_id: str, enabled: bool) -> bool:
        with self._lock:
            for p in _profiles_dir().glob("*.json"):
                try:
                    with p.open("r", encoding="utf-8") as fp:
                        raw = json.load(fp)
                except Exception:
                    continue
                if str(raw.get("id")) == task_id:
                    raw["enabled"] = bool(enabled)
                    raw["updated_at"] = datetime.now().isoformat(timespec="seconds")
                    try:
                        with p.open("w", encoding="utf-8") as fp:
                            json.dump(raw, fp, ensure_ascii=False, indent=2)
                        return True
                    except OSError:
                        return False
            return False

    def save_profile_as(self, task: MonitorTask) -> str:
        """另存为：以当前 name 落成独立配置文件，返回文件路径。"""
        with self._lock:
            if not task.id:
                task.id = _new_task_id()
            if not task.created_at:
                task.created_at = datetime.now().isoformat(timespec="seconds")
            task.updated_at = task.created_at
            self._save_file(task)
            return str(_profile_path(task.name))