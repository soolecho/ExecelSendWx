import sys
import os
import glob
import html
import logging
import math
import re
import secrets
import threading
import time
from collections import deque
from typing import List, Optional, Set, Dict, Tuple, Any
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QTextEdit,
    QComboBox, QListWidget, QListWidgetItem, QGroupBox,
    QCheckBox, QProgressBar, QMessageBox, QSplitter, QTabWidget,
    QDoubleSpinBox, QDialog, QDialogButtonBox, QFileDialog,
    QMenu, QStyle, QSystemTrayIcon, QSpinBox, QTimeEdit, QDateEdit,
    QStackedWidget,
    QLayout, QRadioButton, QButtonGroup, QFrame,
    QScrollArea,
    QTableWidget, QTableWidgetItem, QHeaderView, QAbstractItemView,
    QPlainTextEdit,
    QSizePolicy,
)
from PyQt6.QtCore import (
    Qt, pyqtSignal, QObject, QThread, QTimer, QLockFile, QStandardPaths,
    QTime, QDate, QEvent, QSize, QRect, QPoint, QPropertyAnimation, QEasingCurve,
    QAbstractAnimation, QVariantAnimation, QUrl,
    QRectF,
)
from PyQt6.QtGui import (
    QAction, QFont, QIcon, QGuiApplication, QDesktopServices,
    QPainterPath, QRegion,
)

from modules.config_manager import ConfigError, ConfigManager
from modules.wechat_sender import WeChatSender
from modules.table_processor import TableProcessor, normalize_rows
from modules.schedule_manager import (
    ScheduleStore,
    ScheduleDispatcher,
    ScheduleTask,
    _new_task_id,
    _normalize_time,
    WEEKDAY_NAMES,
)
from modules.workstation_guard import (
    WorkstationGuard,
    is_workstation_locked,
)
from modules.monitor_config import (
    AT_ATTACH_LABELS,
    AT_CONDITION_LABELS,
    MonitorManager,
    MonitorTask,
    carry_file_baseline_ts,
    normalize_sort_rules,
)
from modules.monitor_worker import MonitorWorker
from modules import wps_cloud
from modules.wps_cloud import (
    WpsOAuthStore,
    WpsCloudClient,
    WpsCloudError,
    WpsAuthExpired,
    parse_file_input,
    new_temp_xlsx_path,
    cleanup_temp_file,
    read_all_sheets,
)
from modules import updater
from modules.updater import (
    APP_VERSION,
    UpdateCheckWorker,
    UpdateDialog,
    UpdateState,
)
from modules import ui_theme
from modules import ui_shell
from modules.web_server import WebActions, WebBridge, WebService
from modules.wechat_health import WeChatHealthMonitor


# gui 模块自己的日志（Toast、定时触发/完成、跨线程信号等关键路径均需可追溯）
logger = logging.getLogger(__name__)


# 日志面板着色：按内容关键词区分级别（红=失败/错误，橙=警告/跳过，绿=成功/完成）
_LOG_COLOR_ERR = "#d93025"
_LOG_COLOR_WARN = "#e67e22"
_LOG_COLOR_OK = "#1e8e3e"


def _colorize_log(text: str) -> str:
    """按内容关键词给日志行着色，返回带 HTML 的字符串。

    红色：失败/出错/错误/异常；橙色：警告/跳过/超时；绿色：成功/完成/启动。
    "失败 0"（无失败计数）不视为失败，避免「成功 X / 失败 0」被误标红。
    """
    esc = html.escape(str(text))
    if re.search(r"失败(?!\s*0\b)|出错|错误|异常|❌|Error|Traceback", text):
        color = _LOG_COLOR_ERR
    elif re.search(r"警告|⚠|跳过|超时|WARN", text):
        color = _LOG_COLOR_WARN
    elif re.search(r"成功|完成|已启动|运行中|✅|恢复", text):
        color = _LOG_COLOR_OK
    else:
        return esc
    return f'<span style="color:{color};">{esc}</span>'


def _append_log_rich(edit, message: str, ts: str = "") -> None:
    """把日志行按级别着色后追加到 QTextEdit 日志框（ts 为空则不显示时间）。"""
    line = f"[{ts}] {message}" if ts else str(message)
    edit.append(_colorize_log(line))


APP_TITLE = "表格自动发送By春风予Lu"
INSTANCE_LOCK_NAME = "ExcelSendWx.lock"
# 无边框主窗口的背板圆角半径（与内部卡片 14px 圆角视觉一致，略大更自然）
WINDOW_CORNER_RADIUS = 16
# AirScript 公式下拉函数：向上回溯找最近的公式/内容作模板，再写入新增行。
# 不再只认"上一行"：上一行为空时继续向上找（默认 50 行），并用锚点列的空行
# 作为数据区分界，避免跨区块取错公式。写入后用首/末行校验，失败会明确报错。
_AIRSCRIPT_FILL_SNIPPET = """// 放入 AirScript 脚本，并在入口按 function 分发处增加：
// if (fn === 'copyFillDown') return copyFillDown(argv);
function copyFillDown(params) {
  var name = params.thisSheetName || "";
  var sheet = name ? _fillSheet(name) : Application.ActiveSheet;
  var fromRow = Number(params.fromRow || 0);
  var count = Number(params.count || 0);
  var cols = params.columns || [];
  var lookback = Number(params.lookback || 50);
  if (lookback < 1) { lookback = 1; }
  if (lookback > 500) { lookback = 500; }
  if (!fromRow || count <= 0 || !cols.length) {
    return { success: false, error: "copyFillDown 参数不完整" };
  }
  var anchorCol = String(params.anchorColumn || "")
    .replace(/[^A-Za-z]/g, "").toUpperCase();
  var firstDst = fromRow + 1;
  var lastDst = fromRow + count;
  var startRow = Math.max(1, fromRow - lookback + 1);
  var dataStart = Number(params.dataStartRow || 0);
  if (dataStart < 1) { dataStart = 1; }
  if (dataStart > fromRow) { dataStart = fromRow; }
  var repair = !!params.repair;
  var out = { success: true, filled: [], copied: [], missing: [],
              srcRows: {}, repaired: {} };

  function cellFormula(addr) {
    try {
      var f = sheet.Range(addr).Formula;
      return f === null || f === undefined ? "" : String(f);
    } catch (e) { return ""; }
  }
  function cellValue(addr) {
    try {
      var v = sheet.Range(addr).Value2;
      return v === null || v === undefined ? "" : v;
    } catch (e) { return ""; }
  }
  function hasContent(addr) {
    if (cellFormula(addr) !== "") { return true; }
    return String(cellValue(addr)) !== "";
  }
  function filledOk(col) {
    // 首行和末行都要有内容，防止只写进了第一格
    return hasContent(col + firstDst) && hasContent(col + lastDst);
  }
  function toList(v) {
    if (v === null || v === undefined) { return []; }
    if (!Array.isArray(v)) { return [v]; }
    var arr = [];
    for (var i = 0; i < v.length; i++) {
      arr.push(Array.isArray(v[i]) ? v[i][0] : v[i]);
    }
    return arr;
  }
  // 兜底：从数据区开头向后找第一个非空公式，避免上方整段空白时无法填充
  function firstNonEmptyFromFront(col, start, end) {
    if (!end || start > end) { return 0; }
    var fs = null, vs = null;
    try { fs = sheet.Range(col + start + ":" + col + end).Formula; } catch (e) {}
    try { vs = sheet.Range(col + start + ":" + col + end).Value2; } catch (e) {}
    var fl = toList(fs), vl = toList(vs);
    var n = Math.max(fl.length, vl.length);
    for (var k = 0; k < n; k++) {
      var f = fl[k]; f = f === null || f === undefined ? "" : String(f);
      var v = vl[k];
      if (f !== "" || (v !== null && v !== undefined && String(v) !== "")) {
        return start + k;
      }
    }
    return 0;
  }
  // 修复历史空白：只补空白段，已有公式/内容一律不动
  function repairColumn(col) {
    if (dataStart < 1 || dataStart >= fromRow) { return; }
    var fs = null, vs = null;
    try { fs = sheet.Range(col + dataStart + ":" + col + fromRow).Formula; } catch (e) {}
    try { vs = sheet.Range(col + dataStart + ":" + col + fromRow).Value2; } catch (e) {}
    if (!Array.isArray(fs) && !Array.isArray(vs)) { return; }
    var fl = toList(fs), vl = toList(vs);
    var n = Math.max(fl.length, vl.length);
    if (n <= 0) { return; }
    var runEnd = 0;
    var fixed = 0;
    for (var k = n; k >= -1; k--) {
      var isBlank;
      if (k >= 0) {
        var f = fl[k]; f = f === null || f === undefined ? "" : String(f);
        var v = vl[k];
        isBlank = f === "" && (v === null || v === undefined || String(v) === "");
      } else {
        isBlank = false;
      }
      if (isBlank) {
        if (!runEnd) { runEnd = k; }
        continue;
      }
      if (!runEnd) { continue; }
      var top = dataStart + k + 1;
      var bottom = dataStart + runEnd;
      var okFill = false;
      if (k >= 0) {
        try {
          sheet.Range(col + (dataStart + k) + ":" + col + bottom).FillDown();
          okFill = true;
        } catch (e1) {}
      } else if (bottom + 1 <= fromRow) {
        try {
          sheet.Range(col + (bottom + 1)).Copy(sheet.Range(col + top));
          sheet.Range(col + top + ":" + col + bottom).FillDown();
          okFill = true;
        } catch (e2) {}
      }
      if (okFill) { fixed += bottom - top + 1; }
      runEnd = 0;
    }
    if (fixed > 0) {
      out.repaired[col] = (out.repaired[col] || 0) + fixed;
    }
  }

  for (var i = 0; i < cols.length; i++) {
    var col = String(cols[i] || "").replace(/[^A-Za-z]/g, "").toUpperCase();
    if (!col) { continue; }

    // 先修复历史空白（可选），再找模板：fromRow 被修复后可直接 FillDown
    if (repair) { repairColumn(col); }

    // 向上回溯：找最近一个非空单元格（公式或常量）当模板。
    // 锚点列在中间出现空行时视为数据区分界，不再往上找。
    var srcRow = 0;
    for (var r = fromRow; r >= startRow; r--) {
      if (anchorCol && r < fromRow && !hasContent(anchorCol + r)) { break; }
      if (hasContent(col + r)) { srcRow = r; break; }
    }
    // 兜底：回溯范围内没有模板时，从数据区开头向后找第一个非空
    if (!srcRow) {
      srcRow = firstNonEmptyFromFront(col, dataStart, fromRow);
    }
    if (!srcRow) {
      out.missing.push(col);
      continue;
    }
    out.srcRows[col] = srcRow;

    var dst = sheet.Range(col + firstDst + ":" + col + lastDst);
    var done = false;
    var formula = cellFormula(col + srcRow);

    if (formula && formula.charAt(0) === "=") {
      // 1) 模板正好是上一行：直接 FillDown（与手工下拉一致）
      if (srcRow === fromRow) {
        try {
          sheet.Range(col + fromRow + ":" + col + lastDst).FillDown();
          if (filledOk(col)) { done = true; }
        } catch (e1) {}
      }
      // 2) 跨空行：把模板复制到新增首行，再 FillDown
      if (!done) {
        try {
          sheet.Range(col + srcRow).Copy(sheet.Range(col + firstDst));
          sheet.Range(col + firstDst + ":" + col + lastDst).FillDown();
          if (filledOk(col)) { done = true; }
        } catch (e2) {}
      }
      // 3) 兜底：模板整段复制（WPS 会按目标行调整相对引用）
      if (!done) {
        try {
          sheet.Range(col + srcRow).Copy(dst);
          if (filledOk(col)) { done = true; }
        } catch (e3) {}
      }
      if (done) {
        out.filled.push(col);
      } else {
        out.success = false;
        out.error = "列 " + col + " 公式写入失败（参考第 " + srcRow + " 行）";
        break;
      }
      continue;
    }

    // 常量：整段复制保留格式，失败则逐格写值
    try {
      sheet.Range(col + srcRow).Copy(dst);
      if (filledOk(col)) { done = true; }
    } catch (e4) {}
    if (!done) {
      try {
        var v = cellValue(col + srcRow);
        for (var rr = firstDst; rr <= lastDst; rr++) {
          sheet.Range(col + rr).Value2 = v;
        }
        done = true;
      } catch (e5) {}
    }
    if (done) {
      out.copied.push(col);
    } else {
      out.success = false;
      out.error = "列 " + col + " 内容写入失败（参考第 " + srcRow + " 行）";
      break;
    }
  }
  if (out.missing.length) {
    out.success = false;
    out.error = "列 " + out.missing.join("/") + " 往前 " + lookback +
      " 行没有可参考的公式或内容";
  }
  return out;
}

function _fillSheet(name) {
  try {
    var wb = Application.ActiveWorkbook;
    if (wb && wb.Sheets) {
      for (var i = 1; i <= wb.Sheets.Count; i++) {
        var s = _sheetAt(wb, i);
        if (s && s.Name === name) { return s; }
      }
      for (var j = 1; j <= wb.Sheets.Count; j++) {
        var t = _sheetAt(wb, j);
        if (t && t.Name && t.Name.indexOf(name) >= 0) { return t; }
      }
    }
  } catch (e) {}
  return Application.Sheets.Item(name);
}

function _sheetAt(wb, index) {
  try { return wb.Sheets(index); } catch (e) {}
  return wb.Sheets.Item(index);
}
"""
# 与 installer.iss 的 Run 键值名一致，确保安装器勾选和托盘菜单勾选操作同一注册表项
_AUTOSTART_REG_PATH = r"Software\Microsoft\Windows\CurrentVersion\Run"
_AUTOSTART_REG_NAME = "ExcelSendWx"


def _app_is_dark() -> bool:
    """根据当前应用调色板判断是否为深色（夜间）模式。"""
    try:
        window_lightness = QApplication.palette().color(
            QApplication.palette().ColorRole.Window
        ).lightness()
        return window_lightness < 128
    except Exception:
        return False


# 视为「软件内有人操作」的事件：鼠标/键盘/触摸/拖放，以及窗口激活与焦点进入。
# 装在 QApplication 上，所有窗口（含弹窗、菜单、托盘菜单）里的操作都会刷新计时。
_APP_ACTIVITY_EVENTS = frozenset({
    QEvent.Type.MouseButtonPress,
    QEvent.Type.MouseButtonRelease,
    QEvent.Type.MouseButtonDblClick,
    QEvent.Type.MouseMove,
    QEvent.Type.Wheel,
    QEvent.Type.KeyPress,
    QEvent.Type.KeyRelease,
    QEvent.Type.TouchBegin,
    QEvent.Type.TouchUpdate,
    QEvent.Type.TouchEnd,
    QEvent.Type.DragEnter,
    QEvent.Type.DragMove,
    QEvent.Type.Drop,
    QEvent.Type.WindowActivate,
    QEvent.Type.FocusIn,
})


def _chip_css() -> str:
    """芯片按钮样式：玻璃胶囊，选中态高亮；明/暗主题均清晰可读。"""
    c = ui_theme.colors_for(ui_theme.DARK if _app_is_dark() else ui_theme.LIGHT)
    return (
        "QPushButton{text-align:center;padding:4px 14px;font-size:12px;"
        "border-radius:13px;"
        f"background:{c['glass']};color:{c['text']};"
        f"border:1px solid {c['glass_border']};"
        "}"
        "QPushButton:hover{"
        f"background:{c['glass_strong']};border-color:{c['accent']};"
        "}"
        "QPushButton:checked{"
        f"background:{c['accent']};border-color:{c['accent']};"
        "color:#ffffff;font-weight:bold;"
        "}"
        "QPushButton:checked:hover{"
        f"background:{c['accent']};border-color:{c['accent']};"
        "color:#ffffff;"
        "}"
    )


def _compact_btn_css() -> str:
    """全局精简/详细按钮样式：玻璃质感，明暗主题适配。"""
    c = ui_theme.colors_for(ui_theme.DARK if _app_is_dark() else ui_theme.LIGHT)
    return (
        "QPushButton{padding:3px 10px;font-size:12px;"
        f"color:{c['text']};border:1px solid {c['glass_border']};"
        f"border-radius:9px;background:{c['glass']};"
        "}"
        "QPushButton:hover{"
        f"background:{c['glass_strong']};border-color:{c['accent']};"
        "}"
    )


_AGENT_CALL_WORKERS: Set["AgentCallWorker"] = set()


def wait_agent_workers(timeout_ms: int = 10000) -> None:
    """退出前等待后台 Agent 请求结束，避免 QThread 运行中被销毁导致崩溃。"""
    deadline = time.monotonic() + max(0, int(timeout_ms)) / 1000.0
    for worker in list(_AGENT_CALL_WORKERS):
        try:
            if worker.isRunning():
                remaining = int((deadline - time.monotonic()) * 1000)
                if remaining <= 0:
                    break
                worker.wait(remaining)
        except RuntimeError:
            continue


class AgentCallWorker(QThread):
    """后台执行 Agent 网络调用，避免域名不通时阻塞界面。"""

    done = pyqtSignal(bool, object, str)

    def __init__(self, func, parent=None):
        super().__init__(parent)
        self._func = func
        _AGENT_CALL_WORKERS.add(self)

    def run(self):
        try:
            self.done.emit(True, self._func(), "")
        except Exception as exc:
            self.done.emit(False, None, str(exc))
        finally:
            _AGENT_CALL_WORKERS.discard(self)


class AgentIdLookupDialog(QDialog):
    """查询 Agent WeChat 的群 / 联系人 ID（供 WPS、第三方系统填写）。"""

    def __init__(self, base_url: str = "", token: str = "",
                 account: str = "", parent=None):
        super().__init__(parent)
        self.setWindowTitle("查询 Agent WeChat 群/联系人 ID")
        self.resize(640, 480)
        self._base_url = str(base_url or "").strip()
        self._token = str(token or "").strip()
        self._account = str(account or "").strip()
        self._groups: List[dict] = []

        layout = QVBoxLayout(self)

        search_row = QHBoxLayout()
        search_row.addWidget(QLabel("搜索名称:"))
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("输入群名或人名，留空显示全部群")
        search_row.addWidget(self.search_edit, 1)
        self.search_btn = QPushButton("查询")
        search_row.addWidget(self.search_btn)
        layout.addLayout(search_row)

        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["名称", "类型", "ID"])
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(
            QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(
            QAbstractItemView.SelectionMode.SingleSelection)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.table.setMinimumHeight(260)
        layout.addWidget(self.table, 1)

        self.status = QLabel("")
        self.status.setWordWrap(True)
        ui_theme.apply_tone(self.status, "muted", small=True)
        layout.addWidget(self.status)

        tip = QLabel(
            "群 ID 以 @chatroom 结尾；联系人是账号 ID（wxid_... 或用户名）。\n"
            "WPS 等外部系统需要填这里的 ID；本软件内部可直接填群名/人名。")
        tip.setWordWrap(True)
        ui_theme.apply_tone(tip, "muted", small=True)
        layout.addWidget(tip)

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        self.copy_btn = QPushButton("复制选中 ID")
        buttons.addWidget(self.copy_btn)
        close_btn = QPushButton("关闭")
        buttons.addWidget(close_btn)
        layout.addLayout(buttons)

        self.search_btn.clicked.connect(self._search)
        self.search_edit.returnPressed.connect(self._search)
        self.copy_btn.clicked.connect(self._copy_selected)
        self.table.cellDoubleClicked.connect(self._on_double_click)
        close_btn.clicked.connect(self.accept)
        self._worker = None
        self._contact_worker = None
        self._pending_keyword = ""
        self._pending_seq = 0
        self._search_seq = 0
        QTimer.singleShot(60, self._load_groups)

    # ------------------------------------------------------------ 数据加载
    def _client(self):
        from modules.agent_wechat import AgentWeChatClient
        return AgentWeChatClient(self._base_url, self._token,
                                 self._account, timeout=8.0)

    @staticmethod
    def _name_of(item: dict) -> str:
        for key in ("displayName", "nickname", "remark", "alias",
                    "name", "title", "username", "id"):
            value = item.get(key)
            if isinstance(value, str) and value.strip():
                return value.strip()
        return ""

    @staticmethod
    def _id_of(item: dict) -> str:
        return str(item.get("id") or item.get("username") or "").strip()

    @staticmethod
    def _kind_of(thread_id: str) -> str:
        return "群聊" if thread_id.endswith("@chatroom") else "联系人"

    def _load_groups(self):
        if self._worker is not None and self._worker.isRunning():
            return
        self.status.setText("正在读取群列表…")
        self.search_btn.setEnabled(False)
        worker = AgentCallWorker(
            lambda: self._client().list_groups(), QApplication.instance())
        self._worker = worker
        worker.done.connect(self._on_groups_loaded)
        worker.finished.connect(self._on_groups_worker_finished)
        worker.finished.connect(worker.deleteLater)
        worker.start()

    def _on_groups_loaded(self, ok: bool, result, error: str) -> None:
        self.search_btn.setEnabled(True)
        if not ok:
            self.status.setText(f"❌ 读取群列表失败：{error}")
            return
        self._groups = list(result or [])
        self._render(self._groups)
        self.status.setText(
            f"✅ 已读取 {len(self._groups)} 个群；"
            f"输入名称可搜索联系人")

    def _on_groups_worker_finished(self) -> None:
        self._worker = None

    def _search(self):
        keyword = self.search_edit.text().strip()
        if not keyword:
            self._render(self._groups)
            self.status.setText(
                f"共 {len(self._groups)} 个群；输入名称可搜索联系人")
            return

        # 序号防止旧请求晚返回覆盖新结果
        self._search_seq += 1
        seq = self._search_seq
        self._pending_keyword = keyword
        self._pending_seq = seq
        self.search_btn.setEnabled(False)
        self.status.setText("正在搜索联系人…")
        worker = AgentCallWorker(
            lambda: self._client().search_contacts(keyword),
            QApplication.instance())
        self._contact_worker = worker
        worker.done.connect(self._on_contacts_loaded)
        worker.finished.connect(self._on_contacts_worker_finished)
        worker.finished.connect(worker.deleteLater)
        worker.start()

    def _on_contacts_worker_finished(self) -> None:
        self._contact_worker = None

    def _on_contacts_loaded(self, ok: bool, result, error: str) -> None:
        self.search_btn.setEnabled(True)
        if self._pending_seq != self._search_seq:
            return
        keyword = self._pending_keyword
        lowered = keyword.casefold()

        rows = []
        for item in self._groups:
            name = self._name_of(item)
            if lowered in name.casefold():
                rows.append(item)
        note = ""
        if ok:
            rows.extend(result or [])
        else:
            note = f"（联系人搜索失败：{error}）"

        seen = set()
        unique = []
        for item in rows:
            thread_id = self._id_of(item)
            if not thread_id or thread_id in seen:
                continue
            seen.add(thread_id)
            unique.append(item)

        self._render(unique)
        if not unique:
            self.status.setText(f"未找到匹配的群或联系人{note}")
        else:
            self.status.setText(
                f"✅ 找到 {len(unique)} 条，双击或选中后点「复制选中 ID」{note}")

    def _render(self, items: List[dict]) -> None:
        rows = []
        for item in items:
            thread_id = self._id_of(item)
            if not thread_id:
                continue
            rows.append((self._name_of(item) or "(未命名)",
                         self._kind_of(thread_id), thread_id))
        # 群聊排前面，再按名称排序，方便查找
        rows.sort(key=lambda row: (row[1] != "群聊", row[0].casefold()))
        self.table.setRowCount(len(rows))
        for index, (name, kind, thread_id) in enumerate(rows):
            name_item = QTableWidgetItem(name)
            name_item.setData(Qt.ItemDataRole.UserRole, thread_id)
            self.table.setItem(index, 0, name_item)
            self.table.setItem(index, 1, QTableWidgetItem(kind))
            self.table.setItem(index, 2, QTableWidgetItem(thread_id))

    # ------------------------------------------------------------ 交互
    def _selected_id(self) -> str:
        row = self.table.currentRow()
        if row < 0:
            return ""
        item = self.table.item(row, 0)
        return str(item.data(Qt.ItemDataRole.UserRole) or "") if item else ""

    def _copy_selected(self) -> None:
        thread_id = self._selected_id()
        if not thread_id:
            self.status.setText("请先选中一行")
            return
        QApplication.clipboard().setText(thread_id)
        self.status.setText(f"✅ 已复制：{thread_id}")

    def _on_double_click(self, row: int, _column: int) -> None:
        item = self.table.item(row, 0)
        thread_id = str(item.data(Qt.ItemDataRole.UserRole) or "") if item else ""
        if not thread_id:
            return
        QApplication.clipboard().setText(thread_id)
        self.status.setText(f"✅ 已复制：{thread_id}")


class AgentGroupMemberPicker(QDialog):
    """从 Agent WeChat API 读取群成员，多选后返回昵称列表。

    供手动发送 / 定时任务 / 监控任务的「@成员」旁「读取成员」按钮复用：
    连接信息取全局设置，群名可手填，也可由调用方预填（取自已填接收人）。
    """

    def __init__(self, group_hint: str = "", parent=None):
        super().__init__(parent)
        self.setWindowTitle("读取 Agent WeChat 群成员")
        self.setMinimumWidth(430)
        layout = QVBoxLayout(self)

        row = QHBoxLayout()
        row.addWidget(QLabel("群名称/群ID:"))
        self.group_edit = QLineEdit()
        self.group_edit.setPlaceholderText("群名称或 xxx@chatroom")
        self.group_edit.setText(str(group_hint or "").strip())
        row.addWidget(self.group_edit, 1)
        self.load_btn = QPushButton("读取")
        row.addWidget(self.load_btn)
        layout.addLayout(row)

        self.status = QLabel("")
        self.status.setWordWrap(True)
        ui_theme.apply_tone(self.status, "muted", small=True)
        layout.addWidget(self.status)

        search_row = QHBoxLayout()
        search_row.addWidget(QLabel("搜索成员:"))
        self.member_search = QLineEdit()
        self.member_search.setPlaceholderText("输入昵称过滤，勾选要 @ 的人")
        search_row.addWidget(self.member_search, 1)
        layout.addLayout(search_row)

        self.members_list = QListWidget()
        # 用复选框勾选，不再依赖反色高亮，选中状态更直观
        self.members_list.setSelectionMode(
            QListWidget.SelectionMode.NoSelection)
        layout.addWidget(self.members_list)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok
            | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self.load_btn.clicked.connect(self._load_members)
        self.member_search.textChanged.connect(self._apply_member_filter)
        self.members_list.itemChanged.connect(self._on_member_checked)
        self._member_total = 0
        self._member_worker = None

    def _load_members(self):
        group = self.group_edit.text().strip()
        if not group:
            self.status.setText("请先填写群名称或群 ID")
            return
        if self._member_worker is not None and self._member_worker.isRunning():
            return
        self.status.setText("正在读取…")
        self.load_btn.setEnabled(False)
        self.members_list.clear()
        self._member_total = 0

        def job():
            from modules.agent_wechat import AgentWeChatClient
            settings = ConfigManager().load_global_settings()
            client = AgentWeChatClient(
                settings.get("agent_api_base_url", ""),
                settings.get("agent_api_token", ""),
                settings.get("agent_api_account", ""),
                timeout=8.0,
            )
            thread_id = client.find_thread(group)
            return client.list_members(thread_id)

        worker = AgentCallWorker(job, QApplication.instance())
        self._member_worker = worker
        worker.done.connect(self._on_members_loaded)
        worker.finished.connect(self._on_members_worker_finished)
        worker.finished.connect(worker.deleteLater)
        worker.start()

    def _on_members_worker_finished(self) -> None:
        self._member_worker = None

    def _on_members_loaded(self, ok: bool, result, error: str) -> None:
        self.load_btn.setEnabled(True)
        if not ok:
            self.status.setText(f"❌ 读取失败：{error}")
            return
        self.members_list.blockSignals(True)
        for m in list(result or []):
            name = str(
                m.get("displayName") or m.get("nickname") or m.get("remark")
                or m.get("alias") or m.get("id") or ""
            ).strip()
            item = QListWidgetItem(name or "(未命名成员)")
            item.setData(Qt.ItemDataRole.UserRole, name)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Unchecked)
            self.members_list.addItem(item)
        self.members_list.blockSignals(False)
        self._member_total = self.members_list.count()
        self.member_search.clear()
        self._apply_member_filter()
        self._refresh_member_status()

    def _apply_member_filter(self) -> None:
        keyword = self.member_search.text().strip().casefold()
        for index in range(self.members_list.count()):
            item = self.members_list.item(index)
            name = str(item.data(Qt.ItemDataRole.UserRole) or "").casefold()
            item.setHidden(bool(keyword) and keyword not in name)

    def _on_member_checked(self, _item) -> None:
        self._refresh_member_status()

    def _refresh_member_status(self) -> None:
        checked = sum(
            1 for index in range(self.members_list.count())
            if self.members_list.item(index).checkState()
            == Qt.CheckState.Checked)
        self.status.setText(
            f"✅ 已读取 {self._member_total} 位成员，已勾选 {checked} 位")

    def selected_names(self) -> List[str]:
        names = []
        for index in range(self.members_list.count()):
            item = self.members_list.item(index)
            if item.checkState() != Qt.CheckState.Checked:
                continue
            name = str(item.data(Qt.ItemDataRole.UserRole) or "").strip()
            if name:
                names.append(name)
        return names


class ElasticPage(QWidget):
    """弹性 tab 页面容器：非当前显示的页不报告尺寸提示。

    QTabWidget 内部 QStackedLayout 枚举所有页面的 sizeHint/minimumSizeHint
    （不跳过隐藏页），导致当前页分组全部折叠后，窗口仍被另一个未折叠的 tab
    页顶住而无法收缩。本容器在非当前页时返回 (0,0)，当前页时透传布局真实
    尺寸；切换 tab 后窗口会按新页重新弹性适应。
    """

    def _is_noncurrent(self) -> bool:
        p = self.parent()
        # QTabWidget 内部用 QStackedWidget 承载页面
        while p is not None:
            if isinstance(p, QStackedWidget):
                return p.currentWidget() is not self
            p = p.parent()
        return False

    def sizeHint(self):
        if self._is_noncurrent():
            return QSize(0, 0)
        return super().sizeHint()

    def minimumSizeHint(self):
        if self._is_noncurrent():
            return QSize(0, 0)
        return super().minimumSizeHint()

    def content_widget(self) -> QWidget:
        """返回容器内承载的真实内容（优先返回滚动区，其次第一个子控件）。"""
        lay = self.layout()
        if lay is not None:
            for index in range(lay.count()):
                w = lay.itemAt(index).widget()
                if isinstance(w, QScrollArea):
                    return w
            if lay.count():
                w = lay.itemAt(0).widget()
                if w is not None:
                    return w
        return self


class _ElasticTabWidget(QTabWidget):
    """弹性 TabWidget（配套 ElasticPage 使用，保留 tab 基础行为）。"""
    pass


class ChipSection(QWidget):
    """芯片面板：无独立标题，由所属 ChipBar 上的芯片按钮控制果冻展开/折叠。

    与 ChipBar 配套使用::

        bar = ChipBar(exclusive=True)
        parent_layout.addWidget(bar)
        section = bar.add_section("发送设置")
        parent_layout.addWidget(section)
        section.contentLayout().addWidget(...)
    """

    collapsedChanged = pyqtSignal(bool)  # True = 已折叠

    def __init__(self, parent=None, collapsed: bool = False):
        super().__init__(parent)
        # 浅色线条卡片：每个功能模块用 1px 细描边勾勒（QSS 见 ui_theme）
        self.setObjectName("SectionCard")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setProperty("section_expanded", True)
        self._collapsed = False
        self._title_text = ""
        self._chip: Optional[QPushButton] = None
        self._chip_bar = None
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        self._content = QWidget()
        self._content_layout = QVBoxLayout(self._content)
        self._content_layout.setContentsMargins(8, 6, 8, 8)
        self._content_layout.setSpacing(5)
        # 面板内小节标题：顶部小节按钮负责切换，这里只作为内容块的小标题，
        # 让单列长页面里每块内容都能被一眼认出（多块同时展开时尤其明显）
        self._header = QLabel(self._content)
        self._header.setObjectName("SectionHeader")
        self._header.setVisible(False)
        self._content_layout.addWidget(self._header)
        outer.addWidget(self._content)

        # 单一持久动画对象：反复折叠/展开时只 stop + 重设参数重启，
        # 不频繁创建/销毁动画对象（避免极端连点时 deleteLater 堆积引发原生崩溃）
        self._anim = QPropertyAnimation(self._content, b"maximumHeight", self)
        self._anim.finished.connect(self._on_anim_finished)
        self._anim_target_collapsed = False
        self._no_accordion_close = False
        if collapsed:
            self.set_collapsed(True)

    # ---- public API ----
    def contentLayout(self) -> QVBoxLayout:
        """返回内容区布局，供外部 addWidget / addLayout。"""
        return self._content_layout

    def set_title(self, title: str) -> None:
        self._title_text = title
        if self._header is not None:
            self._header.setText(str(title))
            self._header.setVisible(bool(title))
        chip = self._live_chip()
        if chip is not None:
            chip.setText(title)

    def _live_chip(self) -> Optional["QPushButton"]:
        """返回仍然存活的芯片按钮。

        单列化后旧分栏芯片条只是隐藏，但若容器被回收，芯片会随之销毁；
        这里做一次存活探测，避免访问已销毁的 C++ 对象（会直接崩溃）。
        """
        chip = self._chip
        if chip is None:
            return None
        try:
            chip.isChecked()
        except RuntimeError:
            self._chip = None
            return None
        return chip

    def is_collapsed(self) -> bool:
        return self._collapsed

    def _sync_divider(self) -> None:
        """只有展开的模块才显示底部浅色分割线，折叠模块不留下空线条。"""
        expanded = not self._collapsed
        if bool(self.property("section_expanded")) == expanded:
            return
        self.setProperty("section_expanded", expanded)
        style = self.style()
        style.unpolish(self)
        style.polish(self)
        self.update()

    def _kill_anim(self) -> None:
        """停止进行中的折叠动画并解除高度限制（stop 不触发 finished，
        可防止旧动画结束回调把内容显示状态写反）。"""
        try:
            self._anim.stop()
        except Exception:
            pass
        self._content.setMaximumHeight(16777215)

    def set_collapsed(self, collapsed: bool, animate: bool = False,
                      accordion_close: bool = True) -> None:
        """折叠/展开面板。

        :param accordion_close: 手风琴排中，程序自动展开时传 False 可避免
            挤掉用户正在查看/编辑的其他面板（如打字时脏检测弹出操作区）；
            用户手动点芯片始终为 True，保持手风琴体验。
        """
        collapsed = bool(collapsed)
        if collapsed == self._collapsed:
            return
        # 一次性标志：供 ChipBar._on_section_changed 读取
        self._no_accordion_close = not accordion_close and not collapsed
        if animate:
            self._animated_set_collapsed(collapsed)
            return
        # 即时切换：若动画仍在跑（如自动展开与点击动画并发），
        # 必须先终止旧动画，否则旧动画结束回调会把内容显示状态写反
        self._kill_anim()
        self._collapsed = collapsed
        self._sync_divider()
        self._content.setVisible(not collapsed)
        self.collapsedChanged.emit(collapsed)
        self._notify_window(not collapsed)

    def _notify_window(self, expanding: bool, animate_window: bool = False) -> None:
        """通知顶层窗口弹性适应（折叠→收缩 / 展开→放大）。"""
        win = self.window()
        if win is not None and win.isVisible() and hasattr(win, "fit_to_content"):
            if animate_window:
                win.fit_to_content(expanding, animate_window=True)
            else:
                QTimer.singleShot(0, lambda: win.fit_to_content(expanding))

    def _animated_set_collapsed(self, collapsed: bool) -> None:
        """果冻式折叠/展开：展开轻柔回弹（允吸感），折叠平滑吸入；窗口弹性跟随。"""
        content = self._content
        anim = self._anim
        # 上一次动画未结束：定格当前高度（stop 不触发 finished），从该处续动
        if anim.state() == QAbstractAnimation.State.Running:
            anim.stop()
        cur_max = max(0, content.maximumHeight())
        if collapsed:
            # 折叠：从当前可见高度收到 0（完全展开时取实际高度）
            if cur_max >= 16777215:
                cur_max = content.height() or content.sizeHint().height()
        else:
            # 展开：完全折叠态（不可见）从 0 弹到理想高度；
            # 动画中途反转则从当前已弹出高度续动
            if cur_max >= 16777215:
                cur_max = 0

        self._collapsed = collapsed
        self._sync_divider()
        self.collapsedChanged.emit(collapsed)

        content.setVisible(True)
        content.setMaximumHeight(cur_max)
        anim.setStartValue(cur_max)
        if collapsed:
            anim.setEndValue(0)
            anim.setDuration(260)
            # 吸入感：平滑加速收起
            anim.setEasingCurve(QEasingCurve.Type.InQuart)
        else:
            target_h = content.sizeHint().height()
            if target_h <= 0:
                # 尺寸提示异常（控件尚未布局完成）：放弃动画走即时展开，避免空转
                content.setMaximumHeight(16777215)
                content.setVisible(True)
                self._notify_window(True)
                return
            anim.setEndValue(target_h)
            anim.setDuration(420)
            # 轻微 OutBack 回弹（过冲 1.05，柔和的果冻/允吸感）
            soft_curve = QEasingCurve(QEasingCurve.Type.OutBack)
            try:
                soft_curve.setOvershoot(1.05)
            except Exception:
                pass
            anim.setEasingCurve(soft_curve)
            # 展开时窗口同步放大，给内容腾出弹跳空间
            self._notify_window(True, animate_window=True)
        self._anim_target_collapsed = collapsed
        anim.start()

    def _on_anim_finished(self) -> None:
        collapsed = self._anim_target_collapsed
        if collapsed:
            self._content.setVisible(False)
        self._content.setMaximumHeight(16777215)  # 解除高度限制
        # 动画结束后窗口弹性跟随（折叠收缩 / 展开放大补齐）
        self._notify_window(not collapsed, animate_window=True)

    def toggle(self) -> None:
        self.set_collapsed(not self._collapsed, animate=True)

    def setEnabled(self, enabled: bool) -> None:
        """只禁用/启用内容区，芯片按钮始终可点（面板仍可展开查看）。"""
        self._content.setEnabled(enabled)


class FlowLayout(QLayout):
    """自动换行流式布局：窄宽度下芯片自动竖向换行（空栏收缩成芯片导轨用）。"""

    def __init__(self, parent=None, margin=0, h_spacing=6, v_spacing=4):
        super().__init__(parent)
        if parent is not None:
            self.setContentsMargins(margin, margin, margin, margin)
        self._items: List = []
        self._h_space = h_spacing
        self._v_space = v_spacing

    def __del__(self):
        while self.count():
            self.takeAt(0)

    def addItem(self, item):
        self._items.append(item)

    def count(self):
        return len(self._items)

    def itemAt(self, index):
        if 0 <= index < len(self._items):
            return self._items[index]
        return None

    def takeAt(self, index):
        if 0 <= index < len(self._items):
            return self._items.pop(index)
        return None

    def expandingDirections(self):
        return Qt.Orientation(0)

    def hasHeightForWidth(self):
        return True

    def heightForWidth(self, width):
        return self._do_layout(QRect(0, 0, width, 0), True)

    def setGeometry(self, rect):
        super().setGeometry(rect)
        self._do_layout(rect, False)

    def sizeHint(self):
        return self.minimumSize()

    def minimumSize(self):
        size = QSize()
        for item in self._items:
            size = size.expandedTo(item.minimumSize())
        m = self.contentsMargins()
        size += QSize(m.left() + m.right(), m.top() + m.bottom())
        return size

    def _spacing(self, pm):
        opt = None
        widget = self.parentWidget()
        if widget is not None:
            opt = widget.style()
        result = opt.pixelMetric(pm, None, widget) if opt is not None else 0
        return max(result, 0)

    def _h_spacing(self):
        return self._h_space if self._h_space >= 0 else self._spacing(
            QStyle.PixelMetric.PM_LayoutHorizontalSpacing)

    def _v_spacing(self):
        return self._v_space if self._v_space >= 0 else self._spacing(
            QStyle.PixelMetric.PM_LayoutVerticalSpacing)

    def _do_layout(self, rect, test_only):
        m = self.contentsMargins()
        effective = rect.adjusted(m.left(), m.top(), -m.right(), -m.bottom())
        x, y, line_height = effective.x(), effective.y(), 0
        for item in self._items:
            wsize = item.sizeHint()
            next_x = x + wsize.width() + self._h_spacing()
            if next_x - self._h_spacing() > effective.right() and line_height > 0:
                x = effective.x()
                y = y + line_height + self._v_spacing()
                next_x = x + wsize.width() + self._h_spacing()
                line_height = 0
            if not test_only:
                item.setGeometry(QRect(QPoint(x, y), wsize))
            x = next_x
            line_height = max(line_height, wsize.height())
        return y + line_height - rect.y() + m.bottom()


class ChipBar(QWidget):
    """一排胶囊芯片按钮：点击果冻展开/折叠对应 ChipSection。

    - exclusive=False（默认，数据发送页）：多个面板可同时展开；
    - exclusive=True（定时任务页）：手风琴，展开一个自动收起同排其他面板。
    """

    def __init__(self, exclusive: bool = False, parent=None):
        super().__init__(parent)
        self._exclusive = exclusive
        self.sections: List[ChipSection] = []
        self._syncing = False
        # 流式布局：宽度够时芯片一横排，栏收缩后芯片自动换行成"导轨"
        self._bar_layout = FlowLayout(self, margin=0, h_spacing=6, v_spacing=4)
        # 宽度随父栏收缩，高度按宽度换行自适应
        self.setMinimumWidth(108)

    def set_exclusive(self, exclusive: bool) -> None:
        self._exclusive = bool(exclusive)

    def add_section(self, title: str, collapsed: bool = False) -> ChipSection:
        """创建芯片按钮+面板并登记；面板需由调用方 addWidget 到同列布局。"""
        section = ChipSection(collapsed=collapsed)
        section._chip_bar = self
        section.set_title(title)

        btn = QPushButton(title)
        btn.setCheckable(True)
        btn.setChecked(not collapsed)
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.setStyleSheet(_chip_css())
        btn.clicked.connect(
            lambda _checked=False, s=section:
                s.set_collapsed(not s.is_collapsed(), animate=True)
        )
        self._bar_layout.addWidget(btn)
        section._chip = btn
        section.collapsedChanged.connect(
            lambda c, s=section: self._on_section_changed(s, c)
        )
        self.sections.append(section)
        return section

    def _on_section_changed(self, section: ChipSection, collapsed: bool) -> None:
        # 同步芯片选中态（用户点击 / 程序自动折叠都一致）
        chip = section._live_chip()
        if chip is not None:
            chip.setChecked(not collapsed)
        # 程序自动展开且声明不挤掉其他面板（如打字中脏检测弹操作区）：跳过手风琴
        no_close = getattr(section, "_no_accordion_close", False)
        section._no_accordion_close = False
        # 手风琴：展开一个，自动收起同排其他面板
        if (self._exclusive and not collapsed and not no_close
                and not self._syncing):
            self._syncing = True
            try:
                for other in self.sections:
                    if other is not section and not other.is_collapsed():
                        other.set_collapsed(True, animate=True)
            finally:
                self._syncing = False

    def changeEvent(self, event):
        """系统/应用明暗主题切换时重刷所有芯片配色。"""
        super().changeEvent(event)
        if event.type() == QEvent.Type.PaletteChange:
            css = _chip_css()
            for s in self.sections:
                if s._chip is not None:
                    s._chip.setStyleSheet(css)


def _get_autostart_command() -> str:
    """获取用于注册表 Run 键的启动命令。

    打包后：直接用 exe 路径；
    开发模式：用 pythonw.exe + main.py。
    """
    if getattr(sys, "frozen", False):
        return f'"{sys.executable}"'
    pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if not os.path.exists(pythonw):
        pythonw = sys.executable
    main_py = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "main.py"))
    return f'"{pythonw}" "{main_py}"'


def is_autostart_enabled() -> bool:
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _AUTOSTART_REG_PATH, 0, winreg.KEY_READ) as key:
            winreg.QueryValueEx(key, _AUTOSTART_REG_NAME)
        return True
    except FileNotFoundError:
        return False
    except OSError:
        return False


def set_autostart(enabled: bool) -> bool:
    try:
        import winreg
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER, _AUTOSTART_REG_PATH, 0, winreg.KEY_SET_VALUE
        ) as key:
            if enabled:
                winreg.SetValueEx(key, _AUTOSTART_REG_NAME, 0, winreg.REG_SZ, _get_autostart_command())
            else:
                try:
                    winreg.DeleteValue(key, _AUTOSTART_REG_NAME)
                except FileNotFoundError:
                    pass
        return True
    except OSError:
        return False


def get_application_icon():
    icon_path = os.path.abspath(
        os.path.join(os.path.dirname(__file__), "..", "love.ico")
    )
    icon = QIcon(icon_path)
    if icon.isNull():
        icon = QIcon(sys.executable)
    return icon


def acquire_instance_lock(lock_path=None):
    if not lock_path:
        lock_dir = QStandardPaths.writableLocation(
            QStandardPaths.StandardLocation.TempLocation
        )
        lock_path = os.path.join(lock_dir or os.getcwd(), INSTANCE_LOCK_NAME)

    instance_lock = QLockFile(lock_path)
    if instance_lock.tryLock(100):
        return instance_lock

    if (
        instance_lock.removeStaleLockFile()
        and instance_lock.tryLock(100)
    ):
        return instance_lock
    return None


def _show_request_flag_path():
    """重复启动唤醒标志文件路径：第二个实例写入，运行中的实例轮询检测后自行动作。"""
    local_app_data = os.environ.get("LOCALAPPDATA")
    if not local_app_data:
        local_app_data = QStandardPaths.writableLocation(
            QStandardPaths.StandardLocation.AppLocalDataLocation
        )
    base = local_app_data or os.getcwd()
    return os.path.join(base, "ExcelSendWx", "show_request.flag")


def _request_existing_instance_show():
    """向已运行实例发出「把主窗口带到前台」请求，返回是否写入成功。

    不能在本进程跨进程 ShowWindow/SetForegroundWindow：对托盘隐藏的 Qt 窗口
    外部显示会让 Qt 内部可见性状态失同步，窗口白屏且无法响应（v1.7.4 实测
    「弹出界面但白色卡死」）。改为写一个唤醒标志文件，由已运行实例自己的
    定时器在主线程内 show/raise，避免跨进程 SendMessage 阻塞与可见性失同步。
    """
    flag = _show_request_flag_path()
    try:
        os.makedirs(os.path.dirname(flag), exist_ok=True)
        with open(flag, "w", encoding="utf-8") as f:
            f.write(str(time.time()))
        return True
    except OSError:
        logger.warning("写入实例唤醒标志失败: %s", flag, exc_info=True)
        return False


def _consume_show_request():
    """读取并清除唤醒标志；返回 (内容, 是否存在)。内容为空视为不存在。"""
    flag = _show_request_flag_path()
    try:
        if not os.path.exists(flag):
            return None, False
        with open(flag, "r", encoding="utf-8", errors="ignore") as f:
            content = f.read().strip()
        os.unlink(flag)
        return content, bool(content)
    except OSError:
        return None, False



class WorkerSignals(QObject):
    error = pyqtSignal(str)
    progress = pyqtSignal(int, int)  # current, total
    result = pyqtSignal(object)
    log = pyqtSignal(str)





class ExcelReadWorker(QThread):
    def __init__(self, file_path, sheet_name=None):
        super().__init__()
        self.file_path = file_path
        self.sheet_name = sheet_name
        self.signals = WorkerSignals()
        self.stopped_event = threading.Event()

    def stop(self):
        self.stopped_event.set()

    def run(self):
        try:
            if self.stopped_event.is_set():
                return
                
            self.signals.log.emit("正在读取Excel文件...")
            
            result = self._read_excel(self.file_path)
            
            if self.stopped_event.is_set():
                return
                
            self.signals.result.emit(result)
            self.signals.log.emit("Excel文件读取完成")
            
        except Exception as e:
            import traceback
            error_msg = f"读取Excel文件失败: {e}"
            self.signals.log.emit(f"✗ {error_msg}")
            self.signals.log.emit(f"详细错误: {traceback.format_exc()[:300]}")
            self.signals.error.emit(error_msg)

    def _read_excel(self, file_path):
        import pandas as pd
        
        with pd.ExcelFile(file_path) as xls:
            sheet_names = list(xls.sheet_names)
        self.signals.log.emit(f"找到 {len(sheet_names)} 个Sheet")
        
        if self.sheet_name and self.sheet_name in sheet_names:
            current_sheet = self.sheet_name
        else:
            current_sheet = sheet_names[0]
        
        headers, data = self._read_sheet_fast(file_path, current_sheet)
        
        return {
            'sheet_names': sheet_names,
            'current_sheet': current_sheet,
            'headers': headers,
            'data': data
        }

    def _read_sheet_fast(self, file_path, sheet_name):
        try:
            import pandas as pd
            
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
            df = df.fillna("")
            
            # 整数型浮点（如手机号 13800138000.0）统一转 int，避免后续显示带“.0”
            values = normalize_rows(df.values.tolist())
            
            if len(values) == 0:
                raise Exception("Sheet为空")
            
            headers = []
            first_row = values[0]
            for i, val in enumerate(first_row):
                if val == "" or (hasattr(val, 'strip') and val.strip() == ""):
                    headers.append(f"列{i + 1}")
                else:
                    headers.append(str(val))
            
            self.signals.log.emit(f"表头: {headers}")
            return headers, values
            
        except Exception as e:
            self.signals.log.emit(f"✗ pandas读取失败: {e}")
            self.signals.log.emit("尝试使用openpyxl直接读取...")
            
            try:
                from openpyxl import load_workbook

                wb = load_workbook(file_path, read_only=True, data_only=True)
                try:
                    ws = wb[sheet_name]
                    data = normalize_rows([
                        [cell if cell is not None else "" for cell in row]
                        for row in ws.iter_rows(values_only=True)
                    ])
                finally:
                    wb.close()

                if len(data) > 0:
                    headers = [str(h) if h is not None else "" for h in data[0]]
                    headers = [h if h.strip() != "" else f"列{i+1}" for i, h in enumerate(headers)]
                    self.signals.log.emit(f"表头(openpyxl): {headers}")
                    return headers, data
                else:
                    raise Exception("Sheet为空")

            except Exception as e2:
                raise Exception(f"openpyxl读取也失败: {e2}")


class WpsFileListWorker(QThread):
    """获取在线表格列表，供“浏览在线文档”对话框使用。"""

    def __init__(self, store):
        super().__init__()
        self.store = store
        self.signals = WorkerSignals()

    def run(self):
        try:
            client = WpsCloudClient(
                self.store, log_fn=lambda m: self.signals.log.emit(str(m))
            )
            raw = client.list_spreadsheets()
            items = []
            for f in raw:
                items.append((
                    f.get("name") or f.get("id") or "",
                    f.get("id", ""),
                    f.get("group_id", ""),
                    f.get("mtime", 0),
                ))
            self.signals.result.emit({"files": items})
        except Exception as e:
            self.signals.error.emit(str(e))


class CloudExcelReadWorker(QThread):
    """读取金山文档在线表格：

    下载 xlsx 到 %TEMP% → 一次性解析全部 sheet → finally 立即删除临时文件
    （读完即清缓存，切换 sheet 使用内存缓存，不重复下载）。
    """

    def __init__(self, file_token, file_name="", sheet_name=None):
        super().__init__()
        self.file_token = file_token
        self.file_name = file_name or file_token
        self.sheet_name = sheet_name
        # 兼容现有回调中对 worker.file_path 的引用
        self.file_path = f"wps-cloud://{file_token}"
        self.signals = WorkerSignals()
        self.stopped_event = threading.Event()

    def stop(self):
        self.stopped_event.set()

    def run(self):
        temp_path = None
        try:
            store = WpsOAuthStore()
            client = WpsCloudClient(
                store, log_fn=lambda m: self.signals.log.emit(str(m))
            )
            temp_path = new_temp_xlsx_path()
            client.download_to(self.file_token, temp_path)
            if self.stopped_event.is_set():
                return

            all_sheets = read_all_sheets(
                temp_path,
                log_fn=lambda m: self.signals.log.emit(str(m)),
            )
            if not all_sheets:
                raise Exception("在线表格为空")

            sheet_names = list(all_sheets.keys())
            current_sheet = (
                self.sheet_name
                if self.sheet_name and self.sheet_name in all_sheets
                else sheet_names[0]
            )
            values = all_sheets[current_sheet]
            if not values:
                raise Exception(f"工作表 {current_sheet} 为空")

            headers = TableProcessor.derive_headers(values[0])
            self.signals.log.emit(f"在线文档读取完成：{self.file_name} / {current_sheet}")
            self.signals.result.emit({
                "sheet_names": sheet_names,
                "current_sheet": current_sheet,
                "headers": headers,
                "data": values,
                "all_sheets_data": all_sheets,
                "source": "wps_cloud",
                "cloud_file_id": self.file_token,
                "cloud_file_name": self.file_name,
            })
        except Exception as e:
            import traceback
            self.signals.log.emit(f"✗ 在线文档读取失败: {e}")
            self.signals.log.emit(traceback.format_exc()[:300])
            self.signals.error.emit(str(e))
        finally:
            # 关键：读完立即删除临时文件，不落地缓存
            cleanup_temp_file(temp_path)


class AgentWatchWorker(QThread):
    """后台探测 Agent WeChat 服务/微信是否在线。

    只做 GET /health + GET /v1/accounts 只读查询，不发送消息，
    因此不会产生聊天流量，也不涉及微信发送风控。
    """

    checked = pyqtSignal(bool, str)  # 是否在线, 说明

    def __init__(self, base_url: str, token: str, account: str = "",
                 parent=None):
        super().__init__(parent)
        self._base_url = base_url
        self._token = token
        self._account = account

    def run(self):
        from modules.agent_wechat import AgentWeChatClient
        try:
            client = AgentWeChatClient(
                self._base_url, self._token, self._account, timeout=6.0)
            ok, detail = client.probe_status()
            if not ok and not self.isInterruptionRequested():
                # 失败二次短时确认：网络抖动/服务瞬时忙时先复核一次，
                # 复核通过就按在线处理，避免误弹掉线提醒；之后仍按原间隔检测。
                time.sleep(4.0)
                if self.isInterruptionRequested():
                    return
                ok2, detail2 = client.probe_status()
                if ok2:
                    ok, detail = True, f"{detail2}（首次探测失败，4 秒后复核通过）"
                else:
                    detail = f"{detail}；4 秒后复核仍失败：{detail2}"
        except Exception as exc:
            ok, detail = False, f"探测异常：{exc}"
        self.checked.emit(bool(ok), str(detail))


class SendWorker(QThread):
    def __init__(
        self,
        tasks,
        send_interval=2,
        chat_delay=0.8,
        send_order=None,
        send_mode=None,
        minimize_after=True,
        attachment="",
        retry_mode=False,
        agent_api=False
    ):
        super().__init__()
        self.tasks = tasks
        self.send_interval = send_interval
        self.chat_delay = chat_delay
        self.minimize_after = bool(minimize_after)
        self.attachment = str(attachment or "").strip()
        # Agent WeChat API 通道：勾选后不操作微信窗口，连接信息取全局设置
        self.agent_api = bool(agent_api)
        # 用户手动"重试发送"：忽略收件人负预检缓存，强制重新搜索切换
        self.retry_mode = bool(retry_mode)
        # 发送顺序：显式 send_order 优先；兼容旧 send_mode 参数
        if send_order:
            order = list(send_order)
        elif send_mode in ("image",):
            order = ["image"]
        elif send_mode == "image_text":
            order = ["image", "text"]
        else:
            order = ["text"]
        # 去重保序，只保留合法类型
        self.send_order = []
        for k in order:
            if k in ("text", "image", "region", "custom", "attachment") and k not in self.send_order:
                self.send_order.append(k)
        self.signals = WorkerSignals()
        self.paused_event = threading.Event()
        self.stopped_event = threading.Event()

    def _normalize_task(self, task):
        if isinstance(task, dict):
            if "pending_steps" not in task:
                task["pending_steps"] = self._create_steps(
                    task.get("custom_msg", ""), task.get("region_data")
                )
            return task

        name, person_data, table_data, recipient, custom_msg = task
        return {
            "name": name,
            "person_data": person_data,
            "table_data": table_data,
            "recipient": recipient,
            "custom_msg": custom_msg,
            "pending_steps": self._create_steps(custom_msg)
        }

    def _create_steps(self, custom_msg, region_data=None):
        """按用户配置的发送顺序生成步骤；内容为空的步骤跳过。"""
        steps = []
        for kind in self.send_order:
            if kind == "image":
                steps.append({"type": "image", "index": 0})
            elif kind == "region" and region_data:
                steps.append({"type": "region", "index": 0})
            elif kind == "text":
                steps.append({"type": "text", "index": 0})
            elif kind == "custom" and custom_msg:
                steps.append({"type": "custom", "index": 0})
            elif kind == "attachment" and self.attachment:
                steps.append({"type": "attachment", "index": 0})
        return steps

    def run(self):
        from modules.send_executor import run_send_tasks

        total_count = len(self.tasks)
        sender = None
        result_emitted = False
        acquired = False  # 是否已获得全局发送批次锁
        # 预初始化：若在赋值前抛异常，finally 还原时不能引用未定义变量
        _orig_sender_log = None

        # 附加文件预检：配置了附件但文件不存在时提示并按无附件继续。
        if self.attachment and not os.path.exists(self.attachment):
            self.signals.log.emit(
                f"\u26a0 附加文件不存在，本次发送不带附件: {self.attachment}"
            )
            self.attachment = ""

        try:
            self.tasks = [self._normalize_task(t) for t in self.tasks]
            if self.agent_api:
                from modules.agent_wechat import (
                    AgentWeChatClient,
                    AgentWeChatSender,
                )
                settings = ConfigManager().load_global_settings()
                self.signals.log.emit("初始化 Agent WeChat API 通道...")
                sender = AgentWeChatSender(
                    AgentWeChatClient(
                        settings.get("agent_api_base_url", ""),
                        settings.get("agent_api_token", ""),
                        settings.get("agent_api_account", ""),
                        log=self.signals.log.emit,
                    ),
                    log=self.signals.log.emit,
                )
                if not sender.initialize():
                    self.signals.result.emit(
                        (0, total_count, total_count, list(self.tasks))
                    )
                    result_emitted = True
                    return
                _orig_sender_log = sender.log
            else:
                # 全局发送批次锁：与其他发送任务（定时/监控）排队串行
                acquired = WeChatSender.acquire_batch(
                    log_fn=self.signals.log.emit,
                    should_stop=self.stopped_event.is_set,
                )
                if not acquired:
                    self.signals.log.emit("❌ 发送已停止，取消排队")
                    self.signals.result.emit(
                        (0, total_count, total_count, list(self.tasks))
                    )
                    result_emitted = True
                    return
                self.signals.log.emit("初始化微信客户端...")
                sender = WeChatSender.shared_instance()
                sender.cleanup_temp_images()
                if not sender.initialize():
                    # 单例失败不影响下次，清空让后续尝试重新 new WeChat
                    WeChatSender.reset_shared_instance()
                    # 只走 result 单通道（失败数=总数，支持一键重试）
                    self.signals.log.emit("❌ 微信未登录或未打开，本次发送全部失败")
                    self.signals.result.emit(
                        (0, total_count, total_count, list(self.tasks))
                    )
                    result_emitted = True
                    return
                self.signals.log.emit("微信客户端初始化成功")
                # 保存原始 log 方法，在 finally 中还原，避免共享单例的 log
                # 指向已销毁 QThread 的信号
                _orig_sender_log = sender.log
                try:
                    import logging as _logging
                    _py_logger = _logging.getLogger("wechat_sender")

                    def _send_log_hook(m, _cb=self.signals.log.emit,
                                       _lg=_py_logger.info):
                        try:
                            _lg(str(m))
                        except Exception:
                            pass
                        try:
                            _cb(str(m))
                        except Exception:
                            pass
                    sender.log = _send_log_hook
                except Exception:
                    pass

            # 自定义消息占位符：{{date}}/{{time:HH点mm分}}/{{weather}} 等按发送时刻渲染
            try:
                from modules.weather_fetcher import render_message_safe
                for _task in self.tasks:
                    _msg = _task.get("custom_msg")
                    if _msg and "{{" in _msg:
                        _rendered = render_message_safe(_msg)
                        if _rendered != _msg:
                            self.signals.log.emit("已渲染自定义消息占位符")
                            _task["custom_msg"] = _rendered
            except Exception as _exc:
                self.signals.log.emit(f"⚠ 自定义消息占位符渲染失败: {_exc}")

            success_count, failed_tasks = run_send_tasks(
                self.tasks,
                sender,
                send_order=self.send_order,
                attachment=self.attachment,
                send_interval=0 if self.agent_api else self.send_interval,
                chat_delay=0 if self.agent_api else self.chat_delay,
                log=self.signals.log.emit,
                progress=lambda c, t: self.signals.progress.emit(c, t),
                stop_event=self.stopped_event,
                pause_event=self.paused_event,
                retry_mode=self.retry_mode,
            )

            failed_count = len(failed_tasks)
            if failed_tasks:
                self.signals.log.emit(f"\n--- 发送失败列表 ({failed_count}人) ---")
                for failed_task in failed_tasks:
                    self.signals.log.emit(
                        f"❌ {failed_task['name']} → {failed_task['recipient']}"
                    )

            self.signals.log.emit(
                f"\n发送完成！成功: {success_count}, "
                f"失败: {failed_count}, 总计: {total_count}"
            )
            self.signals.result.emit(
                (success_count, failed_count, total_count, failed_tasks)
            )
            result_emitted = True

        except Exception as e:
            import traceback
            self.signals.log.emit(f"❌ 发送线程异常: {str(e)}")
            self.signals.log.emit(f"详细错误: {traceback.format_exc()[:300]}")
            # 统一只走 result 单通道（错误详情已在上面日志给出）
            if not result_emitted:
                self.signals.result.emit(
                    (0, total_count, total_count, list(self.tasks))
                )
        finally:
            if sender:
                # 整个发送任务结束后统一最小化微信窗口（隐私保护，任务级一次）
                if self.minimize_after:
                    try:
                        sender.minimize_window()
                    except Exception:
                        pass
                # 还原 sender.log，避免共享单例的 log 回调指向已销毁的 QThread 信号
                if _orig_sender_log is not None:
                    try:
                        sender.log = _orig_sender_log
                    except Exception:
                        pass
                try:
                    # 本批区域截图源图已在 run_send_tasks 收尾时按批删除；
                    # 这里只兜底清发送副本，不整体清缓存（避免删掉监控/配置链在用图）
                    sender.cleanup_temp_images(include_region_cache=False)
                except Exception:
                    pass
            # 释放全局发送批次锁（排在最后，保证窗口/清理完成后才轮到下一批次）
            if acquired:
                try:
                    WeChatSender.release_batch()
                except Exception:
                    pass

    def set_paused(self, value):
        if value:
            self.paused_event.set()
        else:
            self.paused_event.clear()

    def set_stopped(self, value):
        if value:
            self.stopped_event.set()
        else:
            self.stopped_event.clear()

    def is_paused(self):
        return self.paused_event.is_set()

    def is_stopped(self):
        return self.stopped_event.is_set()


class _SenderLogCb:
    """把 WeChatSender.log 映射到定时任务的 GUI 日志面板。

    设计成类 + 闭包是因为：
    1) 需要可 pickle 弱引用（sender.log 可能被反复设置），lambda 容易循环引用；
    2) 吞掉所有异常，避免 wxauto4 调用链在 GUI 面板写入异常时被连带中断。
    3) 同时写入 GUI 面板和 app.log（logging）：
       定时任务无人值守执行，仅写面板时一旦任务卡死/异常，事后无任何
       文件日志可查（2026-09-28 孙中枢弹窗卡死事件即因此无日志定位）。
    """
    __slots__ = ("_cb", "_lg")

    def __init__(self, cb):
        self._cb = cb
        self._lg = logging.getLogger("wechat_sender").info

    def log(self, message):
        try:
            self._lg(str(message))
        except Exception:
            pass
        cb = self._cb
        if cb is None:
            return
        try:
            cb(str(message))
        except Exception:
            # 面板写入失败（控件销毁/UI线程异常）只吞掉，不能阻断微信发送链路。
            pass


class ScheduleSendWorker(QThread):
    """定时消息发送 Worker：为多个接收人逐条发送自定义文字，含3次重试+模糊匹配。"""

    finished_with_result = pyqtSignal(int, int, list)  # success, failed, failed_recipients
    progress = pyqtSignal(int, int)  # current, total：用于任务栏/标题进度（主线程连接）
    log_signal = pyqtSignal(str)  # 运行卡片按 worker 接收日志，避免串入其他任务

    def __init__(
        self,
        recipients,
        message,
        chat_delay=0.3,
        send_interval=0.5,
        log_callback=None,
        default_city="",
        minimize_after=True,
        attachment="",
        attach_order="after",
        send_order=None,
        region_spec=None,
        at_members=None,
        at_all=False,
        at_attach="text",
        agent_api=False,
    ):
        super().__init__()
        self.recipients = list(recipients or [])
        self.message = message or ""
        self.chat_delay = max(0.0, min(10.0, float(chat_delay)))
        self.send_interval = max(0.0, min(30.0, float(send_interval)))
        self.default_city = str(default_city or "")
        self.minimize_after = bool(minimize_after)
        self.attachment = str(attachment or "").strip()
        # 群聊 @：成员名单 + @所有人；at_attach: text=跟文字 / first=跟首条内容
        self.at_members = [str(m).strip() for m in (at_members or []) if str(m).strip()]
        self.at_all = bool(at_all)
        self.at_attach = "first" if str(at_attach) == "first" else "text"
        # Agent WeChat API 通道：连接信息取全局设置，本任务自身独立开关
        self.agent_api = bool(agent_api)
        # 指定区域截图（在线表格）：{cloud_file_id, cloud_file_name, sheet, range}
        self.region_spec = dict(region_spec) if isinstance(region_spec, dict) else {}
        # 发送顺序：显式 send_order 优先；否则按 attach_order 兼容旧调用
        if isinstance(send_order, list) and send_order:
            order = [k for k in send_order
                     if k in ("message", "attachment", "region")]
            if "message" not in order:
                order.append("message")
            self.send_order = order
        else:
            self.send_order = (
                ["attachment", "message"] if str(attach_order) == "before"
                else ["message", "attachment"]
            )
        self._log_cb = log_callback
        self.stopped_event = threading.Event()
        self._sender = None
        # 是否已获得全局发送批次锁（供调度线程区分"排队中"与"已开始发送"）
        self._batch_acquired = False

    def stop(self):
        self.stopped_event.set()

    @property
    def _effective_chat_delay(self) -> float:
        """Agent 通道用专属拟人节奏，忽略微信窗口的聊天延迟。"""
        return 0.0 if self.agent_api else self.chat_delay

    def log(self, msg):
        try:
            self.log_signal.emit(str(msg))
        except Exception:
            pass
        if self._log_cb:
            try:
                self._log_cb(msg)
            except Exception:
                pass

    def run(self):
        success = 0
        failed_recipients = []
        # 锁屏预警：Windows 安全桌面限制导致程序无法对已锁定的会话自动解锁
        try:
            if is_workstation_locked():
                self.log(
                    "[定时] ⚠ 电脑处于锁定状态且无法自动解锁，本次发送很可能失败；"
                    "请保持电脑解锁或开启'定时期间保持电脑解锁'"
                )
        except Exception:
            pass
        if not (self.message.strip() or self.attachment or self.region_spec):
            self.log("[定时] 消息为空，跳过发送")
            self.finished_with_result.emit(0, len(self.recipients), list(self.recipients))
            return
        if not self.recipients:
            self.log("[定时] 接收人为空，跳过发送")
            self.finished_with_result.emit(0, 0, [])
            return

        # 天气占位符渲染：消息里若含 {{weather}}/{{temp}} 等占位符，调用
        # weather_fetcher 替换为真实值；无 API key 时跳过渲染保留原文
        try:
            from modules import weather_fetcher
            cfg = weather_fetcher.load_weather_config()
            placeholders = weather_fetcher.find_placeholders(self.message)
            if placeholders:
                self.log(f"[定时] 检测到消息占位符: {', '.join(placeholders)}")
                # 不需要天气 key 的占位符（news/date/weekday/time）也会被渲染
                rendered = weather_fetcher.render_message(
                    self.message,
                    task_default_city=self.default_city,
                    api_key=cfg.get("api_key", ""),
                    base_url=cfg.get("base_url", ""),
                    global_default_city=cfg.get("default_city", ""),
                )
                if rendered != self.message:
                    self.log("[定时] 占位符渲染完成")
                    self.message = rendered
                else:
                    self.log("[定时] 占位符未生效（检查天气 API key/城市/网络）")
        except Exception as exc:
            self.log(f"[定时] 天气渲染异常: {exc}")

        self.log("[定时] 初始化发送通道...")
        _orig_sender_log = None
        if self.agent_api:
            from modules.agent_wechat import AgentWeChatClient, AgentWeChatSender
            settings = ConfigManager().load_global_settings()
            self._sender = AgentWeChatSender(
                AgentWeChatClient(
                    settings.get("agent_api_base_url", ""),
                    settings.get("agent_api_token", ""),
                    settings.get("agent_api_account", ""),
                    log=self.log,
                ),
                log=self.log,
            )
            if not self._sender.initialize():
                self.log("[定时] Agent WeChat API 连接失败，本次任务失败")
                self.finished_with_result.emit(
                    0, len(self.recipients), list(self.recipients))
                return
            _orig_sender_log = self._sender.log
            self.log("[定时] Agent WeChat API 通道已就绪")
        else:
            try:
                # 全局发送批次锁：与其他发送任务（手动/监控）排队串行
                self._batch_acquired = WeChatSender.acquire_batch(
                    log_fn=self.log,
                    should_stop=self.stopped_event.is_set,
                )
                if not self._batch_acquired:
                    self.log("[定时] ❌ 已停止，取消排队")
                    self.finished_with_result.emit(
                        0, len(self.recipients), list(self.recipients))
                    return
                self._sender = WeChatSender.shared_instance()
                # 保存原始 log 方法，在结束时还原，避免共享单例的 log 指向已销毁的 QThread
                _orig_sender_log = self._sender.log
                if self._log_cb:
                    self._sender.log = _SenderLogCb(self._log_cb).log
                if not self._sender.initialize():
                    WeChatSender.reset_shared_instance()
                    self.log("[定时] 微信初始化失败，本次任务失败")
                    if self._batch_acquired:
                        try:
                            WeChatSender.release_batch()
                        except Exception:
                            pass
                        self._batch_acquired = False
                    self.finished_with_result.emit(
                        0, len(self.recipients), list(self.recipients))
                    return
                self.log("[定时] 微信客户端初始化成功")
            except Exception as exc:
                self.log(f"[定时] 初始化异常: {exc}")
                WeChatSender.reset_shared_instance()
                if self._batch_acquired:
                    try:
                        WeChatSender.release_batch()
                    except Exception:
                        pass
                    self._batch_acquired = False
                self.finished_with_result.emit(
                    0, len(self.recipients), list(self.recipients))
                return

        total = len(self.recipients)
        # 附加文件预检：配置了附件但文件不存在时提示并跳过附件（文字照常发送）
        attachment_ok = False
        if self.attachment:
            if os.path.exists(self.attachment):
                attachment_ok = True
                self.log(f"[定时] 本任务将附加发送文件: {os.path.basename(self.attachment)}")
            else:
                self.log(f"[定时] ⚠ 附加文件不存在，跳过附件发送: {self.attachment}")
        # 指定区域截图：与「数据发送」页一致——按需下载在线表格，再按原表样式渲染。
        # 整批只渲染一张、所有接收人共用，结束后删除缓存文件。
        region_png = ""
        region_ok = False
        if "region" in self.send_order and self.region_spec:
            try:
                from modules.region_snapshot import ensure_region_png
                self.log("[定时] 正在生成在线表格指定区域截图…")
                rendered = ensure_region_png(self.region_spec, log_fn=self.log)
                if rendered and os.path.isfile(rendered):
                    region_png = rendered
                    region_ok = True
                    self.log("[定时] 区域截图已生成")
                else:
                    self.log("[定时] ⚠ 区域截图生成失败，本次不发送区域图")
            except Exception as exc:
                self.log(f"[定时] ⚠ 区域截图生成异常，本次不发送区域图: {exc}")
        current_idx = 0
        try:
            for idx, recipient in enumerate(self.recipients):
                current_idx = idx
                if self.stopped_event.is_set():
                    self.log("[定时] 已手动停止")
                    failed_recipients.extend(self.recipients[idx:])
                    break
                if (idx > 0 and not self.agent_api and self.send_interval > 0):
                    if self.stopped_event.wait(self.send_interval):
                        failed_recipients.extend(self.recipients[idx:])
                        break
                recipient = str(recipient).strip()
                if not recipient:
                    continue
                self.log(f"[定时] [{idx+1}/{total}] 发送到 {recipient}")
                self.progress.emit(idx + 1, total)

                text_ok = False
                # 每个收件人只在第一个发送项前切换一次聊天窗口；后续
                # 文字/附件直接在当前窗口用 fast_mode 发送，不再重复
                # "搜索-切换-确认"（与数据发送 Tab 逻辑一致）。
                chat_opened = False
                # v1.5.0 批处理合并：文字 + 文件/图片合并为一次 send_text_and_files
                # （一次粘贴 + 一次 Enter），绝不逐条发；仅文件时用批量文件发送。
                # 接收人成败以消息文字（或唯一的文件内容）为准。
                kinds = [k for k in self.send_order
                         if (k == "message" and self.message.strip())
                         or (k == "attachment" and attachment_ok)
                         or (k == "region" and region_ok)]
                has_msg = "message" in kinds
                file_paths = []
                for k in kinds:
                    if k == "attachment":
                        file_paths.append(self.attachment)
                    elif k == "region":
                        file_paths.append(region_png)
                # 发送顺序联动粘贴顺序：message 排在最前 → 先粘文字再粘文件
                text_first = bool(kinds) and kinds[0] == "message"
                if kinds:
                    if self.stopped_event.is_set():
                        break
                    if not self._sender.open_chat(
                        recipient,
                        chat_delay=self._effective_chat_delay,
                        stop_event=self.stopped_event,
                    ):
                        self.log(f"[定时] ✗ 打开聊天窗口失败: {recipient}")
                        chat_opened = False
                    else:
                        chat_opened = True
                if chat_opened:
                    # 群聊 @：文字与文件合并发送时 @ 跟文字；纯文件时仅「@跟首条内容」生效
                    msg_at_members = list(self.at_members) or None
                    msg_at_all = self.at_all
                    file_at_members = (
                        msg_at_members if self.at_attach == "first" else None
                    )
                    file_at_all = (
                        msg_at_all if self.at_attach == "first" else False
                    )
                    if has_msg and file_paths:
                        self.log(f"[定时] 合并发送文字+{len(file_paths)}个文件给 {recipient}")
                        text_ok = self._sender.send_text_and_files(
                            text=self.message,
                            file_paths=file_paths,
                            recipient=recipient,
                            chat_delay=self._effective_chat_delay,
                            fast_mode=True,
                            stop_event=self.stopped_event,
                            text_first=text_first,
                            at_members=msg_at_members,
                            at_all=msg_at_all,
                        )
                    elif has_msg:
                        text_ok = self._sender.send_message(
                            content=self.message,
                            recipient=recipient,
                            chat_delay=self._effective_chat_delay,
                            fast_mode=True,
                            stop_event=self.stopped_event,
                            at_members=msg_at_members,
                            at_all=msg_at_all,
                        )
                    elif file_paths:
                        sender_ok = self._sender.send_files_batch(
                            file_paths,
                            recipient,
                            chat_delay=self._effective_chat_delay,
                            fast_mode=True,
                            stop_event=self.stopped_event,
                            at_members=file_at_members,
                            at_all=file_at_all,
                        )
                        if not sender_ok:
                            self.log(f"[定时] ⚠ 文件发送失败: {recipient}")
                            text_ok = False
                        else:
                            text_ok = True
                ok = text_ok
                if ok:
                    success += 1
                else:
                    failed_recipients.append(recipient)
                    self.log(f"[定时] ✗ 发送失败: {recipient}")
        except Exception as exc:
            # 循环内任何未预期异常都不能让结束信号丢失，
            # 否则主窗口标题会永远停在“发送中…”
            try:
                self.log(f"[定时] ⚠ 发送循环异常中断: {exc}")
            except Exception:
                pass
            # 当前及之后的接收人都未完成，补入失败列表（去重）以便用户重试
            existing = set(failed_recipients)
            for r in self.recipients[current_idx:]:
                r = str(r).strip()
                if r and r not in existing:
                    failed_recipients.append(r)
                    existing.add(r)
        finally:
            # 区域截图是整批共用的临时渲染图：发送结束后立即删除缓存/临时文件
            if region_png:
                try:
                    from modules.region_snapshot import drop_cached_file
                    drop_cached_file(region_png)
                except Exception:
                    pass
            if self.region_spec:
                try:
                    from modules.region_snapshot import drop_cache_for
                    drop_cache_for(self.region_spec)
                except Exception:
                    pass
            if self._sender is not None:
                # 整个定时任务结束后统一最小化微信窗口（任务级一次，按任务开关）
                if self.minimize_after:
                    try:
                        self._sender.minimize_window()
                    except Exception:
                        pass
                # 还原 sender.log，避免共享单例的 log 回调指向已结束的 worker
                if _orig_sender_log is not None:
                    try:
                        self._sender.log = _orig_sender_log
                    except Exception:
                        pass
            # 释放全局发送批次锁（排在最后，保证窗口/清理完成后才轮到下一批次）
            if self._batch_acquired:
                try:
                    WeChatSender.release_batch()
                except Exception:
                    pass
                self._batch_acquired = False
            # 关键：无论正常结束、手动停止还是异常中断，都必须发出结束信号，
            # 主线程据此恢复标题/清除任务栏进度
            self.finished_with_result.emit(
                success, len(failed_recipients), failed_recipients
            )


def _failed_label(task: dict) -> str:
    """失败任务的可读标识：优先“姓名（接收人）”，便于回查具体是谁失败。"""
    try:
        name = str(task.get("name") or "").strip()
        recipient = str(task.get("recipient") or "").strip()
        if name and recipient and name != recipient:
            return f"{name}（{recipient}）"
        return recipient or name
    except Exception:
        return ""


def _failed_name_lines(names, tag: str = "[定时]", per_line: int = 20) -> List[str]:
    """把失败名单整理成日志行：完整列出（每行最多 per_line 个），不截断。

    返回空列表表示没有失败名单。
    """
    cleaned = [str(n).strip() for n in (names or []) if str(n).strip()]
    if not cleaned:
        return []
    lines = []
    header = f"{tag} ⚠ 失败名单（{len(cleaned)}）："
    for index in range(0, len(cleaned), per_line):
        chunk = "、".join(cleaned[index:index + per_line])
        lines.append(header + chunk if index == 0 else f"{tag}   {chunk}")
    return lines


class ProfileChainWorker(QThread):
    """按顺序执行多个配置文件。

    每个配置：读本地/云端表格（云端临时文件读完即删）→ 按配置筛选人员
    → 发送表格文字/图片/自定义消息/附件；一个配置完成后再执行下一个。
    微信客户端全程只初始化一次。
    """

    finished_with_result = pyqtSignal(int, int, list)  # success, failed, failed_names
    progress = pyqtSignal(int, int)  # 第几个配置 / 配置总数
    send_progress = pyqtSignal(int, int, int, int)  # 链路当前, 链路总数, 发送当前, 发送总数

    def __init__(self, profile_paths, log_callback=None, minimize_after=True):
        super().__init__()
        self.profile_paths = [str(p) for p in (profile_paths or [])]
        self.minimize_after = bool(minimize_after)
        self._log_cb = log_callback
        self.signals = WorkerSignals()
        self.stopped_event = threading.Event()
        self._sender = None
        # 是否已获得全局发送批次锁（供调度线程区分"排队中"与"已开始发送"）
        self._batch_acquired = False

    def stop(self):
        self.stopped_event.set()

    def log(self, msg):
        try:
            self.signals.log.emit(str(msg))
        except Exception:
            pass
        if self._log_cb:
            try:
                self._log_cb(msg)
            except Exception:
                pass

    def run(self):
        from modules.config_manager import ConfigManager, ConfigError
        from modules.profile_runner import prepare_profile, ProfilePrepareError
        from modules.send_executor import run_send_tasks

        total = len(self.profile_paths)
        success_total = 0
        failed_names = []
        sender = None
        wechat_sender = None
        _orig_sender_log = None
        # 结束信号全函数只允许发一次（early return 与 finally 竞态保护）
        _finished_emitted = False

        def _emit_finished():
            nonlocal _finished_emitted
            if _finished_emitted:
                return
            _finished_emitted = True
            try:
                self.finished_with_result.emit(
                    success_total, len(failed_names), failed_names
                )
            except Exception:
                pass

        if total == 0:
            self.log("[配置链] 没有要执行的配置文件")
            _emit_finished()
            return

        try:
            if is_workstation_locked():
                self.log(
                    "[配置链] ⚠ 电脑处于锁定状态且无法自动解锁，本次发送很可能失败；"
                    "请保持电脑解锁或开启'执行期间防自动锁定'"
                )
        except Exception:
            pass

        try:
            # 全局发送批次锁：与其他发送任务（手动/定时/监控）排队串行
            self._batch_acquired = WeChatSender.acquire_batch(
                log_fn=self.log,
                should_stop=self.stopped_event.is_set,
            )
            if not self._batch_acquired:
                self.log("[配置链] ❌ 已停止，取消排队")
                _emit_finished()
                return

            mgr = ConfigManager()
            wechat_sender = None
            _wechat_ready = False
            agent_sender = None

            def _get_wechat_sender():
                """按需初始化微信客户端（仅当链路里有走微信窗口的配置）。"""
                nonlocal wechat_sender, _wechat_ready, _orig_sender_log
                if _wechat_ready:
                    return wechat_sender
                self.log("[配置链] 初始化微信客户端...")
                ws = WeChatSender.shared_instance()
                _orig_sender_log = ws.log
                if self._log_cb:
                    ws.log = _SenderLogCb(self._log_cb).log
                try:
                    init_ok = bool(ws.initialize())
                except Exception as exc:
                    self.log(f"[配置链] ❌ 微信初始化异常：{exc}")
                    init_ok = False
                if not init_ok:
                    WeChatSender.reset_shared_instance()
                    self.log("[配置链] ❌ 微信初始化失败")
                    return None
                ws.cleanup_temp_images()
                wechat_sender = ws
                _wechat_ready = True
                self.log("[配置链] 微信客户端初始化成功")
                return ws

            def _get_agent_sender():
                """按需初始化 Agent WeChat API 通道（连接信息取全局设置）。"""
                nonlocal agent_sender
                if agent_sender is not None:
                    return agent_sender
                from modules.agent_wechat import (
                    AgentWeChatClient,
                    AgentWeChatSender,
                )
                settings = mgr.load_global_settings()
                ag = AgentWeChatSender(
                    AgentWeChatClient(
                        settings.get("agent_api_base_url", ""),
                        settings.get("agent_api_token", ""),
                        settings.get("agent_api_account", ""),
                        log=self.log,
                    ),
                    log=self.log,
                )
                if not ag.initialize():
                    self.log("[配置链] ❌ Agent WeChat API 连接失败")
                    return None
                agent_sender = ag
                self.log("[配置链] Agent WeChat API 通道已就绪")
                return ag

            for idx, path in enumerate(self.profile_paths):
                if self.stopped_event.is_set():
                    self.log("[配置链] 已手动停止，后续配置不再执行")
                    remaining = [
                        os.path.splitext(os.path.basename(p))[0]
                        for p in self.profile_paths[idx:]
                    ]
                    failed_names.extend(remaining)
                    break
                self.progress.emit(idx + 1, total)
                name = os.path.splitext(os.path.basename(path))[0]
                self.log(f"[配置链] ({idx + 1}/{total}) 开始执行配置「{name}」")
                try:
                    profile = mgr.load_profile(path)
                    prep = prepare_profile(
                        profile, log_fn=lambda m: self.log(str(m))
                    )
                    tasks = prep["tasks"]
                    self.log(
                        f"[配置链] 「{name}」准备完成："
                        f"{prep['sheet']} 共 {len(tasks)} 人，"
                        f"顺序 {'/'.join(prep['send_order']) or '(空)'}"
                    )
                    # 本条配置按自身开关选择发送通道：Agent WeChat API 或微信窗口
                    _use_agent = bool(
                        (profile.get("send") or {}).get("agent_api", False))
                    if _use_agent:
                        sender = _get_agent_sender()
                    else:
                        sender = _get_wechat_sender()
                    if sender is None:
                        self.log(
                            f"[配置链] ❌ 配置「{name}」发送通道初始化失败，跳过")
                        failed_names.append(name)
                        continue
                    # 先发一次 0/该链路人数：进度条在开始发送前就切到本条链路的
                    # 总人数并显示“发送中配置链 N”，不会残留上一条链路的进度。
                    self.send_progress.emit(idx + 1, total, 0, len(tasks))
                    ok, failed = run_send_tasks(
                        tasks,
                        sender,
                        send_order=prep["send_order"],
                        attachment=prep["attachment"],
                        send_interval=0 if _use_agent else prep["send_interval"],
                        chat_delay=0 if _use_agent else prep["chat_delay"],
                        log=self.log,
                        progress=lambda c, t: self.send_progress.emit(
                            idx + 1, total, c, t),
                        stop_event=self.stopped_event,
                        label=f"{idx + 1}/{total}",
                    )
                    success_total += ok
                    failed_names.extend(_failed_label(t) for t in failed)
                    self.log(
                        f"[配置链] 「{name}」完成：成功 {ok}，失败 {len(failed)}"
                    )
                except (ConfigError, ProfilePrepareError) as exc:
                    self.log(f"[配置链] ❌ 配置「{name}」无法执行：{exc}")
                    failed_names.append(name)
                except Exception as exc:
                    self.log(f"[配置链] ❌ 配置「{name}」执行异常：{exc}")
                    failed_names.append(name)
        except Exception as exc:
            # 初始化/外层任何意外异常都不能丢结束信号，否则标题永久“发送中…”
            self.log(f"[配置链] ❌ 任务异常中断：{exc}")
        finally:
            # 最小化只对微信窗口通道有意义（Agent API 的 minimize_window 为空操作）
            if wechat_sender is not None and self.minimize_after:
                try:
                    wechat_sender.minimize_window()
                except Exception:
                    pass
            if wechat_sender is not None and _orig_sender_log is not None:
                try:
                    wechat_sender.log = _orig_sender_log
                except Exception:
                    pass
            # 释放全局发送批次锁
            if self._batch_acquired:
                try:
                    WeChatSender.release_batch()
                except Exception:
                    pass
            self.log(
                f"[配置链] 全部结束：{total} 个配置，"
                f"累计成功 {success_total}，失败 {len(failed_names)}"
            )
            _emit_finished()


class WpsCredentialDialog(QDialog):
    """金山文档 Cookie 凭证（wps_sid）设置对话框。"""
    credentials_changed = pyqtSignal()

    def __init__(self, store: WpsOAuthStore, parent=None):
        super().__init__(parent)
        self.store = store
        self.setWindowTitle("云文档 Cookie 凭证设置（金山文档）")
        self.setMinimumWidth(560)

        layout = QVBoxLayout(self)

        tip = QLabel(
            "使用浏览器登录态（wps_sid）读取金山文档，无需申请开放平台应用：\n"
            "1. 用 Edge/Chrome 打开 https://www.kdocs.cn 并登录你的账号；\n"
            "2. 按 F12 → 应用/Application → Cookie → https://www.kdocs.cn；\n"
            "3. 找到 wps_sid，复制它的值粘贴到下面保存（仅保存在本机）。\n"
            "Cookie 失效后（读取报登录失效），重新复制一次即可。"
        )
        tip.setWordWrap(True)
        ui_theme.apply_tone(tip, "muted")
        layout.addWidget(tip)

        row = QHBoxLayout()
        row.addWidget(QLabel("wps_sid:"))
        self.sid_edit = QLineEdit()
        self.sid_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.sid_edit.setPlaceholderText("浏览器 Cookie 中 wps_sid 的值")
        row.addWidget(self.sid_edit, 1)
        self.show_sid_btn = QPushButton("显示")
        self.show_sid_btn.setCheckable(True)
        self.show_sid_btn.toggled.connect(self._toggle_sid_visible)
        row.addWidget(self.show_sid_btn)
        layout.addLayout(row)

        btn_row = QHBoxLayout()
        self.save_cred_btn = QPushButton("💾 保存凭证")
        self.save_cred_btn.clicked.connect(self._save_credentials)
        btn_row.addWidget(self.save_cred_btn)
        self.verify_btn = QPushButton("🔍 验证登录态")
        self.verify_btn.setStyleSheet(
            "background-color: #009688; color: white; padding: 6px 12px;"
        )
        self.verify_btn.clicked.connect(self._verify_cookie)
        btn_row.addWidget(self.verify_btn)
        self.reauth_btn = QPushButton("清除凭证")
        self.reauth_btn.setToolTip("删除本机保存的 wps_sid")
        self.reauth_btn.clicked.connect(self._clear_tokens)
        btn_row.addWidget(self.reauth_btn)
        btn_row.addStretch(1)
        layout.addLayout(btn_row)

        self.status_label = QLabel("")
        self.status_label.setWordWrap(True)
        self.status_label.setStyleSheet("font-size: 12px;")
        layout.addWidget(self.status_label)

        self.log_edit = QTextEdit()
        self.log_edit.setReadOnly(True)
        self.log_edit.setPlaceholderText("验证/读取日志…")
        self.log_edit.setMaximumHeight(120)
        layout.addWidget(self.log_edit)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Close
        )
        buttons.rejected.connect(self.reject)
        buttons.accepted.connect(self.accept)
        layout.addWidget(buttons)

        self.sid_edit.setText(self.store.wps_sid)
        self._refresh_status()

    def _toggle_sid_visible(self, checked):
        self.sid_edit.setEchoMode(
            QLineEdit.EchoMode.Normal
            if checked
            else QLineEdit.EchoMode.Password
        )
        self.show_sid_btn.setText("隐藏" if checked else "显示")

    def _log(self, msg):
        self.log_edit.append(str(msg))

    def _save_credentials(self):
        sid = self.sid_edit.text().strip()
        if not sid:
            QMessageBox.warning(self, "提示", "请先粘贴 wps_sid 的值")
            return
        self.store.data["wps_sid"] = sid
        try:
            self.store.save()
        except OSError as exc:
            QMessageBox.warning(self, "保存失败", f"凭证写入失败：{exc}")
            return
        self._log("Cookie 凭证已保存到本机配置文件")
        self.credentials_changed.emit()
        self._refresh_status()
        QMessageBox.information(self, "已保存", "wps_sid 已保存到本机。")

    def _verify_cookie(self):
        sid = self.sid_edit.text().strip()
        if not sid:
            QMessageBox.warning(self, "提示", "请先粘贴 wps_sid 的值")
            return
        self.store.data["wps_sid"] = sid
        try:
            self.store.save()
        except OSError:
            pass
        self.verify_btn.setEnabled(False)
        self.status_label.setText("⏳ 正在验证登录态…")
        ui_theme.apply_tone(self.status_label, "warn")
        self._log("调用金山文档接口验证 wps_sid…")
        worker = WpsFileListWorker(self.store)
        self.verify_worker = worker
        worker.signals.log.connect(self._log)
        worker.signals.result.connect(self._on_verify_result)
        worker.signals.error.connect(self._on_verify_error)
        worker.start()

    def _on_verify_result(self, result):
        self.verify_btn.setEnabled(True)
        files = (result or {}).get("files") or []
        self.status_label.setText(
            f"✅ 登录态有效，识别到 {len(files)} 个在线表格"
        )
        ui_theme.apply_tone(self.status_label, "ok")
        self.credentials_changed.emit()

    def _on_verify_error(self, error):
        self.verify_btn.setEnabled(True)
        self.status_label.setText(f"❌ 验证失败：{error}")
        ui_theme.apply_tone(self.status_label, "err")
        self._log(f"验证失败：{error}")

    def _clear_tokens(self):
        self.store.clear_tokens()
        self.sid_edit.clear()
        self._log("已清除本机 Cookie 凭证")
        self.credentials_changed.emit()
        self._refresh_status()

    def _refresh_status(self):
        if not self.store.is_configured():
            self.status_label.setText("状态：未配置（请粘贴浏览器里的 wps_sid）")
            ui_theme.apply_tone(self.status_label, "err")
        else:
            self.status_label.setText("状态：已保存 wps_sid（失效时重新复制即可）")
            ui_theme.apply_tone(self.status_label, "ok")

    def reject(self):
        # 若验证请求仍在进行，等线程收尾，避免 QThread 运行中被销毁
        worker = getattr(self, "verify_worker", None)
        if worker is not None and worker.isRunning():
            worker.wait(3000)
        super().reject()


class CloudFilePickerDialog(QDialog):
    """从账号下在线表格列表中选择一个云文档。"""

    def __init__(self, files, parent=None):
        super().__init__(parent)
        self.selected = None
        self.setWindowTitle("选择在线表格")
        self.resize(560, 460)

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("账号下的在线表格（双击选择）："))

        from datetime import datetime
        self.list_widget = QListWidget()
        for name, file_id, group_id, mtime in files:
            when = (
                datetime.fromtimestamp(mtime).strftime("%Y-%m-%d %H:%M")
                if mtime
                else ""
            )
            item = QListWidgetItem(f"{name}    {when}")
            item.setData(
                Qt.ItemDataRole.UserRole, (name, file_id, group_id)
            )
            self.list_widget.addItem(item)
        self.list_widget.itemDoubleClicked.connect(self._accept_item)
        layout.addWidget(self.list_widget, 1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok
            | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self._on_ok)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _accept_item(self, item):
        self.selected = item.data(Qt.ItemDataRole.UserRole)
        self.accept()

    def _on_ok(self):
        item = self.list_widget.currentItem()
        if item:
            self.selected = item.data(Qt.ItemDataRole.UserRole)
        self.accept()


class TableFilterTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.table_data = None
        self.processor = None
        self.wechat_mapping = {}
        self.filter_conditions = []
        self.current_excel_path = None
        self.sheet_names = []
        self.current_sheet = None
        self.headers = []
        self._current_header_row = 1
        # 数据来源：local 本地文件 / wps_cloud 金山文档在线表格
        self.data_source = "local"
        self.wps_store = WpsOAuthStore()
        self.cloud_file_id = ""
        self.cloud_file_name = ""
        # 在线表格一次下载全部 sheet 后缓存在内存，切 sheet 不重复下载
        self._cloud_sheets_cache = {}
        # 指定区域截图可选用「另一个工作表」：本地文件按需读取后缓存，避免重复解析
        self._region_sheet_cache = {}
        self.cloud_worker = None
        self._cloud_list_worker = None
        self.excel_worker = None
        self.worker = None
        # 由 MainWindow 注入：worker 创建后回调，用于连接任务栏进度等全局信号
        self.worker_created_cb = None
        # 由 MainWindow 注入：完成/错误弹窗被用户点掉后回调，用于恢复任务栏与标题
        self.progress_dismissed_cb = None
        self.last_failed_tasks = []
        self.config_manager = ConfigManager()
        self.current_config_path = None
        self.pending_config = None
        # 程序化回填配置期间为 True：避免触发「有修改自动弹出保存面板」
        self._loading_profile = False
        self._config_dirty_bound = False
        # 由 MainWindow 注入：日志统一写到底部全局日志坞
        self._log_sink = None
        
        self.init_ui()
        self.connect_signals()
        self.refresh_recent_configs()

    def init_ui(self):
        main_layout = QVBoxLayout()
        
        splitter = QSplitter(Qt.Orientation.Horizontal)
        
        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)

        # 左栏芯片排：配置管理 / 文档设置 / 筛选条件（可多个同时展开）
        left_bar = ChipBar(exclusive=False)
        left_layout.addWidget(left_bar)

        config_group = left_bar.add_section("⚙ 配置管理", collapsed=True)
        config_layout = config_group.contentLayout()

        self.current_config_label = QLabel("当前配置: 未加载")
        self.current_config_label.setWordWrap(True)
        ui_theme.apply_tone(self.current_config_label, "muted", small=True)
        config_layout.addWidget(self.current_config_label)

        config_btn_layout = QHBoxLayout()
        self.save_config_btn = QPushButton("保存配置")
        self.save_config_btn.setEnabled(False)
        config_btn_layout.addWidget(self.save_config_btn)

        self.save_as_config_btn = QPushButton("另存为配置")
        self.save_as_config_btn.setEnabled(False)
        config_btn_layout.addWidget(self.save_as_config_btn)

        self.load_config_btn = QPushButton("加载配置")
        config_btn_layout.addWidget(self.load_config_btn)

        self.edit_config_btn = QPushButton("编辑配置")
        self.edit_config_btn.setToolTip(
            "把配置加载到界面进行修改，但不触发自动发送（适合编辑"
            "勾选了「加载后自动发送」的配置）；改完点「保存配置」即可"
        )
        config_btn_layout.addWidget(self.edit_config_btn)
        config_layout.addLayout(config_btn_layout)

        config_layout.addWidget(QLabel("最近配置（双击加载，右键可编辑）:"))
        self.recent_config_list = QListWidget()
        self.recent_config_list.setMinimumHeight(50)
        self.recent_config_list.setMaximumHeight(72)
        # 右键菜单：加载 / 编辑（不自动发送）
        self.recent_config_list.setContextMenuPolicy(
            Qt.ContextMenuPolicy.CustomContextMenu)
        config_layout.addWidget(self.recent_config_list)

        left_layout.addWidget(config_group)

        url_group = left_bar.add_section("📄 文档设置")
        url_layout = url_group.contentLayout()

        # 数据来源切换：本地文件 / 金山文档在线表格
        source_layout = QHBoxLayout()
        source_layout.addWidget(QLabel("数据来源:"))
        self.local_source_radio = QRadioButton("本地文件")
        self.cloud_source_radio = QRadioButton("☁ 金山在线文档")
        self.local_source_radio.setChecked(True)
        self.source_button_group = QButtonGroup(self)
        self.source_button_group.addButton(self.local_source_radio)
        self.source_button_group.addButton(self.cloud_source_radio)
        source_layout.addWidget(self.local_source_radio)
        source_layout.addWidget(self.cloud_source_radio)
        source_layout.addStretch(1)
        self.wps_settings_btn = QPushButton("Cookie 凭证设置")
        self.wps_settings_btn.setStyleSheet(
            "background-color: #607D8B; color: white; padding: 3px 8px; font-size: 11px;"
        )
        source_layout.addWidget(self.wps_settings_btn)
        url_layout.addLayout(source_layout)

        # 本地文件行
        self.local_row_widget = QWidget()
        excel_btn_layout = QHBoxLayout(self.local_row_widget)
        excel_btn_layout.setContentsMargins(0, 0, 0, 0)
        self.excel_btn = QPushButton("📂 选择Excel文件")
        self.excel_btn.setStyleSheet("background-color: #4CAF50; color: white; padding: 5px 8px; font-size: 12px;")
        excel_btn_layout.addWidget(self.excel_btn)

        self.reload_btn = QPushButton("🔄 重新读取")
        self.reload_btn.setStyleSheet("background-color: #FF9800; color: white; padding: 5px 8px; font-size: 12px;")
        self.reload_btn.setEnabled(False)
        excel_btn_layout.addWidget(self.reload_btn)

        self.open_excel_btn = QPushButton("📝 打开文件")
        self.open_excel_btn.setStyleSheet("background-color: #2196F3; color: white; padding: 5px 8px; font-size: 12px;")
        self.open_excel_btn.setEnabled(False)
        excel_btn_layout.addWidget(self.open_excel_btn)

        url_layout.addWidget(self.local_row_widget)

        # 在线文档行（默认隐藏，切到云来源时显示）
        self.cloud_row_widget = QWidget()
        cloud_layout = QHBoxLayout(self.cloud_row_widget)
        cloud_layout.setContentsMargins(0, 0, 0, 0)
        self.cloud_file_edit = QLineEdit()
        self.cloud_file_edit.setPlaceholderText("在线文档 ID 或 kdocs.cn 链接")
        self.cloud_file_edit.setEnabled(False)
        cloud_layout.addWidget(self.cloud_file_edit, 1)
        self.cloud_browse_btn = QPushButton("浏览…")
        self.cloud_browse_btn.setStyleSheet("padding: 4px 8px; font-size: 12px;")
        self.cloud_browse_btn.setEnabled(False)
        cloud_layout.addWidget(self.cloud_browse_btn)
        self.cloud_read_btn = QPushButton("☁ 读取")
        self.cloud_read_btn.setStyleSheet(
            "background-color: #009688; color: white; padding: 4px 8px; font-size: 12px;"
        )
        self.cloud_read_btn.setEnabled(False)
        cloud_layout.addWidget(self.cloud_read_btn)
        self.cloud_row_widget.setVisible(False)
        url_layout.addWidget(self.cloud_row_widget)

        self.cloud_status_label = QLabel("")
        self.cloud_status_label.setWordWrap(True)
        ui_theme.apply_tone(self.cloud_status_label, "muted", small=True)
        self.cloud_status_label.setVisible(False)
        url_layout.addWidget(self.cloud_status_label)

        self.current_file_label = QLabel("当前文件: 未选择")
        self.current_file_label.setWordWrap(True)
        ui_theme.apply_tone(self.current_file_label, "muted")
        url_layout.addWidget(self.current_file_label)

        url_layout.addWidget(QLabel("Sheet名称:"))
        self.sheet_combo = QComboBox()
        self.sheet_combo.setPlaceholderText("请先选择Excel文件")
        self.sheet_combo.setEnabled(False)
        url_layout.addWidget(self.sheet_combo)

        url_layout.addWidget(QLabel("表头所在行:"))
        self.header_row_spin = QSpinBox()
        self.header_row_spin.setMinimum(1)
        self.header_row_spin.setMaximum(1)
        self.header_row_spin.setValue(1)
        self.header_row_spin.setEnabled(False)
        self.header_row_spin.setToolTip(
            "分类标题（表头）所在的 Excel 行号，默认为第 1 行；\n"
            "若表头在第 2 行或更靠下，请改成对应行号后再选择列、加载数据。"
        )
        url_layout.addWidget(self.header_row_spin)

        url_layout.addWidget(QLabel("人名所在列:"))
        self.name_column_combo = QComboBox()
        self.name_column_combo.setPlaceholderText("请先选择Excel文件")
        self.name_column_combo.setEnabled(False)
        url_layout.addWidget(self.name_column_combo)
        
        url_layout.addWidget(QLabel("要提取的列(多选):"))
        self.extract_columns_btn = QPushButton("点击选择要提取的列")
        self.extract_columns_btn.setEnabled(False)
        url_layout.addWidget(self.extract_columns_btn)
        
        self.selected_columns_label = QLabel("已选择: 0列")
        ui_theme.apply_tone(self.selected_columns_label, "muted", small=True)
        url_layout.addWidget(self.selected_columns_label)
        
        self.selected_columns = []
        
        url_layout.addWidget(QLabel("微信昵称所在列(可选):"))
        self.wechat_column_combo = QComboBox()
        self.wechat_column_combo.setPlaceholderText("请先选择Excel文件")
        self.wechat_column_combo.setEnabled(False)
        url_layout.addWidget(self.wechat_column_combo)
        
        self.load_data_btn = QPushButton("🚀 加载数据")
        self.load_data_btn.setStyleSheet("background-color: #9C27B0; color: white; padding: 6px; font-size: 12px; font-weight: bold;")
        self.load_data_btn.setEnabled(False)
        url_layout.addWidget(self.load_data_btn)
        
        left_layout.addWidget(url_group)

        filter_group = left_bar.add_section("🔍 筛选条件", collapsed=True)
        filter_layout = filter_group.contentLayout()
        
        self.filter_conditions_layout = QVBoxLayout()
        filter_layout.addLayout(self.filter_conditions_layout)
        
        filter_btn_layout = QHBoxLayout()
        self.add_filter_btn = QPushButton("+ 添加条件")
        self.add_filter_btn.setStyleSheet("background-color: #FF9800; color: white; padding: 4px;")
        filter_btn_layout.addWidget(self.add_filter_btn)
        
        self.clear_filter_btn = QPushButton("清除条件")
        self.clear_filter_btn.setStyleSheet("background-color: #f44336; color: white; padding: 4px;")
        filter_btn_layout.addWidget(self.clear_filter_btn)
        
        filter_layout.addLayout(filter_btn_layout)
        
        self.apply_filter_btn = QPushButton("应用筛选")
        self.apply_filter_btn.setStyleSheet("background-color: #00BCD4; color: white; padding: 4px;")
        self.apply_filter_btn.setEnabled(False)
        filter_layout.addWidget(self.apply_filter_btn)
        
        left_layout.addWidget(filter_group)
        
        left_layout.addStretch()
        splitter.addWidget(left_panel)
        
        middle_panel = QWidget()
        middle_layout = QVBoxLayout(middle_panel)

        # 中栏芯片排：人员列表 / 数据预览
        middle_bar = ChipBar(exclusive=False)
        middle_layout.addWidget(middle_bar)

        persons_group = middle_bar.add_section("👥 人员列表")
        persons_layout = persons_group.contentLayout()
        
        self.persons_list = QListWidget()
        self.persons_list.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        self.persons_list.setMinimumHeight(150)
        persons_layout.addWidget(self.persons_list)
        
        btn_layout = QHBoxLayout()
        self.select_all_btn = QPushButton("全选")
        self.deselect_all_btn = QPushButton("取消全选")
        btn_layout.addWidget(self.select_all_btn)
        btn_layout.addWidget(self.deselect_all_btn)
        persons_layout.addLayout(btn_layout)
        
        middle_layout.addWidget(persons_group)
        
        preview_group = middle_bar.add_section("👀 数据预览", collapsed=True)
        preview_layout = preview_group.contentLayout()
        
        self.preview_text = QTextEdit()
        self.preview_text.setReadOnly(True)
        self.preview_text.setMinimumHeight(150)
        self.preview_text.setMaximumHeight(200)
        preview_layout.addWidget(self.preview_text)
        
        middle_layout.addWidget(preview_group)
        
        middle_layout.addStretch()
        splitter.addWidget(middle_panel)
        
        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)

        # 右栏芯片排：发送设置 / 发送进度 / 日志 / 发送控制（默认只打开发送设置，
        # 发送时自动切换为只保留进度+控制）
        right_bar = ChipBar(exclusive=False)
        right_layout.addWidget(right_bar)

        send_group = right_bar.add_section("✉ 发送设置")
        send_layout = send_group.contentLayout()

        self.auto_send_check = QCheckBox(
            "⚡ 加载本配置后自动全选筛选人员并直接发送"
        )
        self.auto_send_check.setToolTip(
            "勾选后保存配置：以后每次加载该配置（含定时任务/配置链调用），\n"
            "应用筛选条件、自动全选筛选结果中的人员并立即开始发送，无需手动确认。\n"
            "请确认筛选条件准确后再开启，避免误发。"
        )
        send_layout.addWidget(self.auto_send_check)

        # 发送通道：勾选后走 Agent WeChat HTTP API（self-hosted），不再操作微信窗口。
        # 连接信息在「全量设置 → Agent WeChat API」里统一配置，本开关随配置保存。
        self.agent_api_check = QCheckBox("🤖 通过 Agent WeChat API 通道发送（替代微信窗口）")
        self.agent_api_check.setToolTip(
            "勾选后本配置的发送改走 Agent WeChat HTTP API（需在全局设置配置 Base URL/Token）。\n"
            "不会打开/操作微信桌面窗口，也不会与企业微信等其它渠道重复发送。\n"
            "@ 成员仍按本页填写，由 API 按群成员昵称自动匹配。"
        )
        send_layout.addWidget(self.agent_api_check)

        send_layout.addWidget(QLabel("微信接收人(手动指定):"))
        self.wechat_edit = QLineEdit()
        send_layout.addWidget(self.wechat_edit)
        
        send_mode_layout = QHBoxLayout()
        send_mode_layout.addWidget(QLabel("发送内容顺序(勾选启用，选中后点右侧按钮调整先后):"))
        send_layout.addLayout(send_mode_layout)
        order_row = QHBoxLayout()
        self.send_order_list = QListWidget()
        self.send_order_list.setMaximumHeight(120)
        # 顺序即发送先后：每项带勾选框表示是否发送该内容
        self._ORDER_ITEMS = [
            ("text", "表格文字（提取的数据）"),
            ("image", "表格图片（数据截图）"),
            ("region", "指定区域截图（Excel 区域）"),
            ("custom", "自定义消息"),
            ("attachment", "附加文件"),
        ]
        for key, label in self._ORDER_ITEMS:
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, key)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(
                Qt.CheckState.Checked if key == "text" else Qt.CheckState.Unchecked
            )
            self.send_order_list.addItem(item)
        order_row.addWidget(self.send_order_list, 1)
        order_btns = QVBoxLayout()
        self.order_up_btn = QPushButton("⬆ 上移")
        self.order_down_btn = QPushButton("⬇ 下移")
        order_btns.addWidget(self.order_up_btn)
        order_btns.addWidget(self.order_down_btn)
        order_btns.addStretch()
        order_row.addLayout(order_btns)
        send_layout.addLayout(order_row)
        # 指定区域截图：勾选后把源表指定区域原样渲染成图片发送（在线文档同样适用，
        # 因为数据已下载到本地并解析成表格矩阵）。留空 = 整表已用区域。
        region_row = QHBoxLayout()
        region_row.addWidget(QLabel("指定区域(如 A1:F20):"))
        self.region_range_edit = QLineEdit()
        self.region_range_edit.setPlaceholderText(
            "留空=整表已用区域；区域第一行作为图片表头；每个接收人发送同一张区域图"
        )
        self.region_range_edit.setEnabled(False)
        region_row.addWidget(self.region_range_edit, 1)
        # 区域截图可选另一个工作表（如数据表是「汇总」、截图要发「明细」）
        region_row.addWidget(QLabel("工作表:"))
        self.region_sheet_combo = QComboBox()
        self.region_sheet_combo.addItem("（当前数据表）", "")
        self.region_sheet_combo.setEnabled(False)
        self.region_sheet_combo.setToolTip(
            "留空/（当前数据表）= 用当前加载数据的工作表；也可选择其他工作表作为截图来源"
        )
        region_row.addWidget(self.region_sheet_combo, 0)
        send_layout.addLayout(region_row)
        # 保留一个隐藏兼容属性：部分旧逻辑读取 send_mode_combo 时不再报错
        self.send_mode_combo = None

        interval_layout = QHBoxLayout()
        interval_layout.addWidget(QLabel("发送间隔(秒):"))
        self.send_interval_spin = QDoubleSpinBox()
        self.send_interval_spin.setRange(0.0, 30.0)
        self.send_interval_spin.setSingleStep(0.1)
        self.send_interval_spin.setValue(0.5)
        interval_layout.addWidget(self.send_interval_spin)
        send_layout.addLayout(interval_layout)
        
        chat_delay_layout = QHBoxLayout()
        chat_delay_layout.addWidget(QLabel("聊天窗口延迟(秒):"))
        self.chat_delay_spin = QDoubleSpinBox()
        self.chat_delay_spin.setRange(0.0, 10.0)
        self.chat_delay_spin.setSingleStep(0.1)
        self.chat_delay_spin.setValue(0.3)
        self.chat_delay_spin.setFixedWidth(100)
        chat_delay_layout.addWidget(self.chat_delay_spin)
        send_layout.addLayout(chat_delay_layout)
        
        self.custom_msg_checkbox = QCheckBox("发送后追加自定义消息")
        send_layout.addWidget(self.custom_msg_checkbox)
        
        send_layout.addWidget(QLabel("自定义消息内容:"))
        self.custom_msg_edit = QTextEdit()
        self.custom_msg_edit.setPlaceholderText(
            "发送完表格数据后，会额外发送这条消息...\n"
            "支持时间占位符：{{date}} {{weekday}} {{time}} {{time:H点}} "
            "{{time:HH点mm分}} {{date:yyyy年M月d日}}"
        )
        self.custom_msg_edit.setMaximumHeight(60)
        self.custom_msg_edit.setEnabled(False)
        send_layout.addWidget(self.custom_msg_edit)

        # 群聊 @ 成员：随当前配置一起保存（手动发送/加载配置自动发送都按这份走）
        self.at_checkbox = QCheckBox("群聊发送时 @ 成员（仅群聊生效）")
        self.at_checkbox.setToolTip(
            "勾选后，给每个接收人的第一条消息会在群里 @ 下面填写的成员。\n"
            "私聊没有 @ 候选弹层，会自动降级为普通消息（不会发出字面量「@昵称」）。\n"
            "该设置随本配置保存，切换配置时一起回填。"
        )
        send_layout.addWidget(self.at_checkbox)

        at_row = QHBoxLayout()
        at_row.addWidget(QLabel("@成员:"))
        self.at_members_edit = QLineEdit()
        self.at_members_edit.setPlaceholderText(
            "群成员昵称，多个用 / 或 , 分隔（可留空，只勾下方「@所有人」）"
        )
        self.at_members_edit.setEnabled(False)
        at_row.addWidget(self.at_members_edit, 1)
        self.at_all_check = QCheckBox("@所有人")
        self.at_all_check.setEnabled(False)
        at_row.addWidget(self.at_all_check)
        self.at_read_btn = QPushButton("读取成员")
        self.at_read_btn.setFixedWidth(72)
        self.at_read_btn.setToolTip(
            "从 Agent WeChat API 读取群成员并多选填入 @成员。\n"
            "群名默认取上方「微信接收人」；需先在全局设置配置连接信息。"
        )
        self.at_read_btn.setEnabled(False)
        at_row.addWidget(self.at_read_btn)
        send_layout.addLayout(at_row)
        # @ 与谁一起发：跟随文字（@和文字同一个气泡）或随首条内容（@单独一条）
        at_mode_row = QHBoxLayout()
        at_mode_row.addWidget(QLabel("@位置:"))
        self.at_mode_combo = QComboBox()
        for _mode_key, _mode_label in AT_ATTACH_LABELS.items():
            self.at_mode_combo.addItem(_mode_label, _mode_key)
        self.at_mode_combo.setEnabled(False)
        at_mode_row.addWidget(self.at_mode_combo, 1)
        send_layout.addLayout(at_mode_row)

        attach_row = QHBoxLayout()
        attach_row.addWidget(QLabel("附加文件:"))
        self.attachment_edit = QLineEdit()
        self.attachment_edit.setReadOnly(True)
        self.attachment_edit.setPlaceholderText("可选，选择文件/图片随消息一起发送")
        attach_row.addWidget(self.attachment_edit, 1)
        self.attach_pick_btn = QPushButton("选择...")
        self.attach_clear_btn = QPushButton("清除")
        self.attach_pick_btn.setFixedWidth(60)
        self.attach_clear_btn.setFixedWidth(50)
        attach_row.addWidget(self.attach_pick_btn)
        attach_row.addWidget(self.attach_clear_btn)
        send_layout.addLayout(attach_row)
        
        self.send_btn = QPushButton("发送选中人员数据")
        self.send_btn.setStyleSheet("background-color: #2196F3; color: white; padding: 5px 8px; font-size: 12px;")
        self.send_btn.setEnabled(False)
        send_layout.addWidget(self.send_btn)
        
        right_layout.addWidget(send_group)

        # 联系人映射面板：把"人员列"筛选出来的值（可能是组名）映射到微信接收人
        recipient_group = right_bar.add_section("🔗 联系人映射", collapsed=True)
        recipient_layout = recipient_group.contentLayout()

        self.recipient_mapping_enabled_check = QCheckBox(
            "启用联系人映射（启用后，下方映射表会替代\"微信接收人\"逻辑）"
        )
        self.recipient_mapping_enabled_check.setToolTip(
            "勾选后：\n"
            "  • 命中映射 → 按映射展开（一对多时一个组发给多个人，每人都收完整数据）\n"
            "  • 未命中但有兜底接收人 → 用兜底\n"
            "  • 未命中且无兜底 → 回退原\"筛选列\"逻辑（wechat_column / 手动 / 筛选值本身）\n"
            "不勾选时本面板被忽略，完全走旧逻辑（向后兼容）。"
        )
        recipient_layout.addWidget(self.recipient_mapping_enabled_check)

        recipient_layout.addWidget(QLabel("兜底接收人(未命中映射时使用，可选):"))
        self.recipient_mapping_default_edit = QLineEdit()
        self.recipient_mapping_default_edit.setPlaceholderText(
            "未命中映射时的兜底接收人（可选）"
        )
        recipient_layout.addWidget(self.recipient_mapping_default_edit)

        self.recipient_mapping_table = QTableWidget(0, 2)
        self.recipient_mapping_table.setHorizontalHeaderLabels(
            ["筛选值", "接收人(多人用 / 或 ; 分隔)"]
        )
        self.recipient_mapping_table.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.ResizeMode.Stretch
        )
        self.recipient_mapping_table.horizontalHeader().setSectionResizeMode(
            1, QHeaderView.ResizeMode.Stretch
        )
        self.recipient_mapping_table.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows
        )
        self.recipient_mapping_table.setMinimumHeight(140)
        recipient_layout.addWidget(self.recipient_mapping_table)

        rm_btn_row1 = QHBoxLayout()
        self.rm_add_row_btn = QPushButton("➕ 添加行")
        self.rm_del_row_btn = QPushButton("➖ 删除选中行")
        self.rm_clear_btn = QPushButton("🗑 清空")
        rm_btn_row1.addWidget(self.rm_add_row_btn)
        rm_btn_row1.addWidget(self.rm_del_row_btn)
        rm_btn_row1.addWidget(self.rm_clear_btn)
        recipient_layout.addLayout(rm_btn_row1)

        rm_btn_row2 = QHBoxLayout()
        self.rm_import_btn = QPushButton("📥 导入表格")
        self.rm_open_file_btn = QPushButton("📂 打开映射表")
        self.rm_link_file_btn = QPushButton("🔗 关联文件")
        rm_btn_row2.addWidget(self.rm_import_btn)
        rm_btn_row2.addWidget(self.rm_open_file_btn)
        rm_btn_row2.addWidget(self.rm_link_file_btn)
        recipient_layout.addLayout(rm_btn_row2)

        right_layout.addWidget(recipient_group)

        # 发送预检缓存：控制"发送前验证微信联系人"结果缓存的有效期与手动清理。
        # 有效期选「永久」即不自动清理，需手动点「清除缓存」。
        precheck_group = right_bar.add_section("⚙️ 发送预检缓存", collapsed=True)
        precheck_layout = precheck_group.contentLayout()

        ttl_row = QHBoxLayout()
        ttl_row.addWidget(QLabel("缓存有效期:"))
        self.precheck_ttl_combo = QComboBox()
        self.precheck_ttl_combo.addItem("5 分钟", 300)
        self.precheck_ttl_combo.addItem("30 分钟", 1800)
        self.precheck_ttl_combo.addItem("1 小时", 3600)
        self.precheck_ttl_combo.addItem("24 小时", 86400)
        self.precheck_ttl_combo.addItem("永久（不自动清理）", 0)
        self.precheck_ttl_combo.setFixedWidth(170)
        ttl_row.addWidget(self.precheck_ttl_combo)
        precheck_layout.addLayout(ttl_row)

        self.precheck_cache_info = QLabel("预检缓存: -")
        precheck_layout.addWidget(self.precheck_cache_info)

        self.precheck_cache_clear_btn = QPushButton("🧹 清除缓存")
        precheck_layout.addWidget(self.precheck_cache_clear_btn)

        self.precheck_ttl_combo.currentIndexChanged.connect(
            self._on_precheck_ttl_changed
        )
        self.precheck_cache_clear_btn.clicked.connect(
            self._on_clear_precheck_cache
        )

        right_layout.addWidget(precheck_group)

        # 发送进度 / 日志：已上移到主窗口底部常驻坞（BottomDock），
        # 这里只保留逻辑分组占位（仍注册进 _collapsible_groups），
        # 由 MainWindow 把底部坞的进度条/日志控件注入本页引用。
        progress_group = ChipSection()
        log_group = ChipSection(collapsed=True)
        self.progress_bar = None
        self.progress_label = None
        self.log_text = None
        # 由 MainWindow 注入：日志统一写底部全局日志坞（单一入口，天然不重复）
        self._log_sink = None

        control_group = right_bar.add_section("🎛 发送控制", collapsed=True)
        control_layout = QVBoxLayout()
        control_layout.setContentsMargins(0, 0, 0, 0)
        control_layout.setSpacing(6)
        control_group.contentLayout().addLayout(control_layout)

        # 四个动作按钮：单列窄页面里不要用一排大按钮（原来 14px 字号 + 左右各
        # 补白会把面板撑到 ~470px，还挤占纵向空间），改成紧凑圆角按钮 + 左对齐。
        btn_row = QHBoxLayout()
        btn_row.setContentsMargins(0, 0, 0, 0)
        btn_row.setSpacing(8)
        control_layout.addLayout(btn_row)

        def _action_btn(text: str, color: str) -> QPushButton:
            btn = QPushButton(text)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setMinimumHeight(32)
            btn.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
            btn.setStyleSheet(
                "QPushButton{padding:6px 14px;font-size:13px;border-radius:8px;"
                f"background-color:{color};color:#ffffff;font-weight:bold;"
                "border:1px solid rgba(255,255,255,60);}"
                "QPushButton:hover{border-color:rgba(255,255,255,190);}"
                "QPushButton:disabled{background-color:#aab2bc;color:#f4f6f8;"
                "border-color:transparent;}"
            )
            return btn

        self.start_send_btn = _action_btn("▶ 开始发送", "#4CAF50")
        self.start_send_btn.setEnabled(False)
        btn_row.addWidget(self.start_send_btn)

        self.pause_send_btn = _action_btn("⏸ 暂停", "#FF9800")
        self.pause_send_btn.setEnabled(False)
        btn_row.addWidget(self.pause_send_btn)

        self.stop_send_btn = _action_btn("⏹ 停止", "#f44336")
        self.stop_send_btn.setEnabled(False)
        btn_row.addWidget(self.stop_send_btn)

        self.retry_send_btn = _action_btn("🔄 重试发送", "#00BCD4")
        self.retry_send_btn.setEnabled(False)
        btn_row.addWidget(self.retry_send_btn)
        btn_row.addStretch(1)

        self.minimize_check = QCheckBox("发送后最小化微信")
        self.minimize_check.setToolTip(
            "开启后：整个发送任务完成后把微信窗口最小化一次（保护隐私）。\n"
            "关闭后微信窗口保持原样，不会被最小化。"
        )
        self.minimize_check.setChecked(
            bool(self.config_manager.load_global_settings().get(
                "manual_minimize_wechat", True
            ))
        )
        self.minimize_check.toggled.connect(
            self._on_minimize_preference_changed
        )
        control_layout.addWidget(self.minimize_check, 0,
                                 Qt.AlignmentFlag.AlignLeft)
        
        right_layout.addWidget(control_group)
        
        right_layout.addStretch()
        splitter.addWidget(right_panel)
        
        splitter.setSizes([285, 280, 285])

        # ---- 单列风琴布局（不再分栏：分栏会把每栏挤得过窄）----
        # 所有面板按「数据来源 → 筛选 → 人员预览 → 发送配置 → 发送控制」排成一列，
        # 顶部由 SectionTabs 分组小按钮切换；原来的三栏芯片条隐藏（仍负责选中态同步）。
        self.body = QWidget()
        self.body_layout = QVBoxLayout(self.body)
        self.body_layout.setContentsMargins(0, 0, 0, 0)
        self.body_layout.setSpacing(8)
        for _group in (config_group, url_group, filter_group,
                       persons_group, preview_group, send_group,
                       recipient_group, precheck_group, control_group):
            self.body_layout.addWidget(_group)
        self.body_layout.addStretch(1)

        main_layout.setContentsMargins(8, 8, 8, 8)
        main_layout.setSpacing(8)
        main_layout.addWidget(self.body, 1)
        self.setLayout(main_layout)

        for _bar in (left_bar, middle_bar, right_bar):
            _bar.setVisible(False)
        # 旧三栏结构不再参与布局，仅保留引用以维持芯片按钮存活（选中态同步用）
        self._legacy_columns = (splitter, left_panel, middle_panel, right_panel)
        self.data_splitter = None
        self._rail_columns = []

        # 注册所有可折叠面板，供全局精简开关遍历
        self._collapsible_groups = [
            config_group, url_group, filter_group,
            persons_group, preview_group,
            send_group, progress_group, log_group, control_group,
            recipient_group, precheck_group,
        ]
        # 保存各面板引用（自动折叠/发送时自动切换视图用）
        self.config_group = config_group
        self.url_group = url_group
        self.filter_group = filter_group
        self.persons_group = persons_group
        self.preview_group = preview_group
        self.send_group = send_group
        self.progress_group = progress_group
        self.log_group = log_group
        self.control_group = control_group
        self.recipient_group = recipient_group
        self.precheck_group = precheck_group
        # 左侧导航子菜单映射：点某个子菜单 → 展开本页对应的折叠面板（其余收起）
        self.nav_sections = [
            ("source", "数据来源", [config_group, url_group]),
            ("filter", "筛选条件", [filter_group]),
            ("persons", "人员预览", [persons_group, preview_group]),
            ("send", "发送设置", [send_group]),
            ("mapping", "联系人映射", [recipient_group]),
            ("precheck", "发送预检", [precheck_group]),
            ("control", "发送控制", [control_group]),
        ]
        # 右侧顶部小节按钮的分组展示（组标题 + 小节按钮）
        self.section_spec = [
            ("📄 数据与筛选", [("source", "数据来源"), ("filter", "筛选条件"),
                              ("persons", "人员预览")]),
            ("⚙ 发送配置", [("send", "发送设置"), ("mapping", "联系人映射"),
                            ("precheck", "发送预检")]),
            ("🎛 发送执行", [("control", "发送控制")]),
        ]
        # 加载配置后自动展开：人员列表/数据预览/发送进度/发送控制
        self._load_expand_groups = [
            persons_group, preview_group, progress_group, control_group,
        ]
        # 启动时同步一次预检缓存状态（TTL 下拉与磁盘持久化保持一致）
        self._refresh_precheck_cache_info()
        # 有修改时自动弹出「配置管理（保存）」面板
        self._bind_config_dirty()

    def _collapse_groups(self, *groups):
        """批量折叠指定面板（忽略 None）。"""
        for g in groups:
            if g is not None:
                g.set_collapsed(True)

    def _bind_config_dirty(self):
        """把「有修改 → 自动弹出保存面板」绑定到会改动配置的控件上。"""
        if self._config_dirty_bound:
            return
        self._config_dirty_bound = True
        bindings = [
            ("valueChanged", getattr(self, "send_interval_spin", None)),
            ("valueChanged", getattr(self, "chat_delay_spin", None)),
            ("valueChanged", getattr(self, "header_row_spin", None)),
            ("textChanged", getattr(self, "wechat_edit", None)),
            ("textChanged", getattr(self, "custom_msg_edit", None)),
            ("textChanged", getattr(self, "at_members_edit", None)),
            ("toggled", getattr(self, "at_checkbox", None)),
            ("toggled", getattr(self, "at_all_check", None)),
            ("currentIndexChanged", getattr(self, "at_mode_combo", None)),
            ("textChanged", getattr(self, "region_range_edit", None)),
            ("textChanged", getattr(self, "recipient_mapping_default_edit", None)),
            ("toggled", getattr(self, "auto_send_check", None)),
            ("toggled", getattr(self, "custom_msg_checkbox", None)),
            ("toggled", getattr(self, "recipient_mapping_enabled_check", None)),
            ("currentIndexChanged", getattr(self, "sheet_combo", None)),
            ("currentIndexChanged", getattr(self, "name_column_combo", None)),
            ("currentIndexChanged", getattr(self, "wechat_column_combo", None)),
            ("currentIndexChanged", getattr(self, "region_sheet_combo", None)),
            ("itemChanged", getattr(self, "send_order_list", None)),
            ("clicked", getattr(self, "add_filter_btn", None)),
            ("clicked", getattr(self, "clear_filter_btn", None)),
            ("clicked", getattr(self, "apply_filter_btn", None)),
        ]
        for signal_name, widget in bindings:
            if widget is None:
                continue
            signal = getattr(widget, signal_name, None)
            if signal is None:
                continue
            try:
                signal.connect(self._mark_config_dirty)
            except Exception:
                pass

    def _mark_config_dirty(self, *_args):
        """检测到用户改动配置时自动展开「配置管理」面板（不挤掉正在编辑的面板）。"""
        if self._loading_profile:
            return
        group = getattr(self, "config_group", None)
        if group is None or not group.is_collapsed():
            return
        save_btn = getattr(self, "save_config_btn", None)
        if save_btn is not None and not save_btn.isEnabled():
            return
        try:
            group.set_collapsed(False, animate=True, accordion_close=False)
        except Exception:
            pass

    def _enter_sending_view(self):
        """点发送后自动切换视图：只保留发送控制+发送进度，其他面板果冻收起。"""
        keep = {self.control_group, self.progress_group}
        for g in self._collapsible_groups:
            should_open = g in keep
            if should_open and g.is_collapsed():
                g.set_collapsed(False, animate=True)
            elif not should_open and not g.is_collapsed():
                g.set_collapsed(True, animate=True)

    def connect_signals(self):
        self.save_config_btn.clicked.connect(self.save_config)
        self.save_as_config_btn.clicked.connect(self.save_config_as)
        self.load_config_btn.clicked.connect(self.load_config)
        self.edit_config_btn.clicked.connect(self.edit_config)
        self.recent_config_list.itemDoubleClicked.connect(
            self.load_recent_config
        )
        self.recent_config_list.customContextMenuRequested.connect(
            self._on_recent_config_context_menu
        )
        self.excel_btn.clicked.connect(self.select_excel_file)
        self.reload_btn.clicked.connect(self.reload_excel_file)
        self.open_excel_btn.clicked.connect(self.open_current_excel)
        self.sheet_combo.currentIndexChanged.connect(self.on_sheet_changed)
        self.header_row_spin.valueChanged.connect(self.on_header_row_changed)
        self.local_source_radio.toggled.connect(self._on_data_source_changed)
        self.wps_settings_btn.clicked.connect(self.open_wps_settings)
        self.cloud_browse_btn.clicked.connect(self.browse_cloud_files)
        self.cloud_read_btn.clicked.connect(self.read_cloud_file)
        self.extract_columns_btn.clicked.connect(self.open_extract_columns_dialog)
        self.load_data_btn.clicked.connect(self.load_data)
        self.start_send_btn.clicked.connect(self.send_data)
        self.pause_send_btn.clicked.connect(self.pause_send)
        self.stop_send_btn.clicked.connect(self.stop_send)
        self.retry_send_btn.clicked.connect(self.retry_send)
        self.send_btn.clicked.connect(self.send_data)
        self.select_all_btn.clicked.connect(lambda: self.persons_list.selectAll())
        self.deselect_all_btn.clicked.connect(lambda: self.persons_list.clearSelection())
        self.persons_list.itemSelectionChanged.connect(self.on_person_selection)
        self.add_filter_btn.clicked.connect(self.add_filter_condition)
        self.clear_filter_btn.clicked.connect(self.clear_filter_conditions)
        self.apply_filter_btn.clicked.connect(self.apply_filter)
        self.custom_msg_checkbox.stateChanged.connect(self.on_custom_msg_checkbox_changed)
        self.at_checkbox.toggled.connect(self.on_at_checkbox_changed)
        self.at_read_btn.clicked.connect(self._on_read_agent_members)
        self.attach_pick_btn.clicked.connect(self._on_pick_attachment)
        self.attach_clear_btn.clicked.connect(self._on_clear_attachment)
        self.order_up_btn.clicked.connect(lambda: self._move_order_item(-1))
        self.order_down_btn.clicked.connect(lambda: self._move_order_item(1))
        self.send_order_list.itemChanged.connect(self._on_send_order_item_changed)

        # 联系人映射面板按钮
        self.rm_add_row_btn.clicked.connect(self._on_rm_add_row)
        self.rm_del_row_btn.clicked.connect(self._on_rm_del_row)
        self.rm_clear_btn.clicked.connect(self._on_rm_clear)
        self.rm_import_btn.clicked.connect(self._on_rm_import_table)
        self.rm_open_file_btn.clicked.connect(self._on_rm_open_mapping_file)
        self.rm_link_file_btn.clicked.connect(self._on_rm_link_mapping_file)

    def refresh_recent_configs(self):
        self.recent_config_list.clear()
        for config_path in self.config_manager.get_recent_profiles():
            item = QListWidgetItem(os.path.basename(config_path))
            item.setToolTip(config_path)
            item.setData(Qt.ItemDataRole.UserRole, config_path)
            self.recent_config_list.addItem(item)

    def _set_current_config(self, config_path):
        self.current_config_path = os.path.abspath(config_path)
        self.current_config_label.setText(
            f"当前配置: {os.path.basename(self.current_config_path)}"
        )
        self.current_config_label.setToolTip(self.current_config_path)

    def _build_profile_data(self):
        if self.excel_worker and self.excel_worker.isRunning():
            QMessageBox.warning(self, "警告", "Excel 正在读取，请稍候再保存配置")
            return None

        if not self.current_excel_path or not self.headers:
            QMessageBox.warning(self, "警告", "请先读取 Excel 文件")
            return None

        name_column = self.name_column_combo.currentText().strip()
        if not name_column:
            QMessageBox.warning(self, "警告", "请选择人员所在列")
            return None

        if not self.selected_columns:
            QMessageBox.warning(self, "警告", "请至少选择一列提取信息")
            return None

        wechat_column = ""
        if self.wechat_column_combo.currentIndex() > 0:
            wechat_column = self.wechat_column_combo.currentText().strip()

        # 序列化当前 UI 中的筛选条件（即使未点"应用筛选"也保存）
        filter_conditions = []
        for cond in self.build_filter_conditions():
            filter_conditions.append(
                {"column_name": cond.column_name, "operator": cond.operator, "value": cond.value}
            )

        excel_block = {
            "path": (
                os.path.abspath(self.current_excel_path)
                if self.data_source == "local"
                else f"wps-cloud://{self.cloud_file_id}"
            ),
            "sheet": self.sheet_combo.currentText().strip(),
            "header_row": int(self.header_row_spin.value()),
            "name_column": name_column,
            "extract_columns": list(self.selected_columns),
            "wechat_column": wechat_column,
            "source": self.data_source,
            "cloud_file_id": self.cloud_file_id if self.data_source == "wps_cloud" else "",
            "cloud_file_name": (
                self.cloud_file_name if self.data_source == "wps_cloud" else ""
            ),
        }

        return {
            "version": ConfigManager.PROFILE_VERSION,
            "excel": excel_block,
            "send": {
                "manual_recipient": self.wechat_edit.text().strip(),
                "mode": "custom",
                "send_order": self._get_send_order(),
                "interval": self.send_interval_spin.value(),
                "chat_delay": self.chat_delay_spin.value(),
                "custom_message_enabled": (
                    self.custom_msg_checkbox.isChecked()
                ),
                "custom_message": self.custom_msg_edit.toPlainText(),
                "attachment": self.attachment_edit.text().strip(),
                # 指定区域截图范围（如 A1:F20；留空=整表已用区域）
                "region_range": self.region_range_edit.text().strip(),
                # 区域截图所用工作表（留空=当前数据表；可与提取数据的工作表不同）
                "region_sheet": str(self.region_sheet_combo.currentData() or ""),
                "auto_send": self.auto_send_check.isChecked(),
                # 群聊 @ 成员（随本配置走）：开关 + 成员名单（多值分隔）+ @所有人
                "at_enabled": self.at_checkbox.isChecked(),
                "at_members": self.at_members_edit.text().strip(),
                "at_all": self.at_all_check.isChecked(),
                "at_attach": (
                    self.at_mode_combo.currentData() or "text"
                ),
                # 本配置是否通过 Agent WeChat API 通道发送（连接信息在全局设置）
                "agent_api": self.agent_api_check.isChecked(),
            },
            "filter_conditions": filter_conditions,
            "recipient_mapping": self._collect_recipient_mapping_from_ui(),
        }

    def save_config(self):
        if not self.current_config_path:
            self.save_config_as()
            return
        self._save_config_to(self.current_config_path)

    def save_config_as(self):
        profile = self._build_profile_data()
        if not profile:
            return

        if self.current_config_path:
            current_name = os.path.splitext(
                os.path.basename(self.current_config_path)
            )[0]
            default_path = os.path.join(
                os.path.dirname(self.current_config_path),
                f"{current_name}_副本.json",
            )
        else:
            if self.data_source == "wps_cloud":
                excel_name = self.cloud_file_name or self.cloud_file_id or "云文档"
            else:
                excel_name = os.path.splitext(
                    os.path.basename(self.current_excel_path)
                )[0]
            default_path = os.path.join(
                str(self.config_manager.profile_dir),
                f"{excel_name}.json",
            )

        config_path, _ = QFileDialog.getSaveFileName(
            self,
            "另存为配置",
            default_path,
            "表格发送配置 (*.json)",
        )
        if config_path:
            self._save_config_to(config_path, profile)

    def _save_config_to(self, config_path, profile=None):
        profile = profile or self._build_profile_data()
        if not profile:
            return False

        try:
            saved_path = self.config_manager.save_profile(
                config_path,
                profile,
            )
        except ConfigError as error:
            QMessageBox.warning(self, "保存失败", str(error))
            self.log(f"✗ 配置保存失败: {error}")
            return False

        self._set_current_config(saved_path)
        self.refresh_recent_configs()
        self.log(f"配置已保存: {saved_path}")
        QMessageBox.information(
            self,
            "保存成功",
            f"配置已保存到:\n{saved_path}",
        )
        # 保存成功后自动折叠配置管理区
        self._collapse_groups(self.config_group)
        return True

    def load_config(self):
        if not self._can_load_config():
            return
        config_path = self._pick_config_file("加载配置")
        if config_path:
            self._load_config_file(config_path)

    def edit_config(self):
        """选择一个配置以"编辑模式"加载：只还原到界面，不触发 auto_send。"""
        if not self._can_load_config():
            return
        config_path = self._pick_config_file("编辑配置（不自动发送）")
        if config_path:
            self._load_config_file(config_path, trigger_auto_send=False)

    def _pick_config_file(self, dialog_title):
        start_path = (
            os.path.dirname(self.current_config_path)
            if self.current_config_path
            else str(self.config_manager.profile_dir)
        )
        config_path, _ = QFileDialog.getOpenFileName(
            self,
            dialog_title,
            start_path,
            "表格发送配置 (*.json)",
        )
        return config_path

    def load_recent_config(self, item):
        config_path = item.data(Qt.ItemDataRole.UserRole)
        if not config_path:
            return
        self._load_recent_path(config_path, trigger_auto_send=True)

    def edit_recent_config(self, item):
        config_path = item.data(Qt.ItemDataRole.UserRole)
        if not config_path:
            return
        self._load_recent_path(config_path, trigger_auto_send=False)

    def _load_recent_path(self, config_path, *, trigger_auto_send):
        if not os.path.isfile(config_path):
            self.config_manager.remove_recent(config_path)
            self.refresh_recent_configs()
            QMessageBox.warning(self, "配置不存在", "该配置文件已被移动或删除")
            return
        self._load_config_file(
            config_path, trigger_auto_send=trigger_auto_send)

    def _on_recent_config_context_menu(self, pos):
        item = self.recent_config_list.itemAt(pos)
        if item is None:
            return
        menu = QMenu(self)
        act_load = menu.addAction("加载配置（按配置自动发送）")
        act_edit = menu.addAction("编辑配置（不自动发送）")
        chosen = menu.exec(
            self.recent_config_list.viewport().mapToGlobal(pos))
        if chosen == act_load:
            self.load_recent_config(item)
        elif chosen == act_edit:
            self.edit_recent_config(item)

    def _can_load_config(self, silent=False):
        if self.excel_worker and self.excel_worker.isRunning():
            if silent:
                self.log("配置加载失败：Excel 正在读取，请稍候")
                return False
            QMessageBox.warning(self, "请稍候", "Excel 正在读取，暂时不能加载配置")
            return False
        if self.worker and self.worker.isRunning():
            if silent:
                self.log("配置加载失败：正在发送消息，请稍候")
                return False
            QMessageBox.warning(self, "请稍候", "正在发送消息，暂时不能加载配置")
            return False
        return True

    def _load_config_file(self, config_path, *, trigger_auto_send=True,
                          force_auto_send=False, silent=False):
        if not self._can_load_config(silent=silent):
            return False

        try:
            profile = self.config_manager.load_profile(config_path)
        except ConfigError as error:
            self.log(f"✗ 配置加载失败: {error}")
            if not silent:
                QMessageBox.warning(self, "加载失败", str(error))
            return False

        excel_settings = profile["excel"]
        source = excel_settings.get("source", "local")

        self._set_current_config(config_path)
        self.config_manager.add_recent(self.current_config_path)
        self.refresh_recent_configs()
        if trigger_auto_send:
            self.log(
                f"正在加载配置: {os.path.basename(self.current_config_path)}"
            )
        else:
            self.log(
                f"正在以编辑模式加载配置（不会自动发送）: "
                f"{os.path.basename(self.current_config_path)}"
            )

        if source == "wps_cloud":
            file_token = excel_settings.get("cloud_file_id", "").strip()
            if not file_token:
                self.log("✗ 配置加载失败：该配置缺少云文档 ID")
                if not silent:
                    QMessageBox.warning(self, "加载失败", "该配置缺少云文档 ID")
                return False
            file_name = excel_settings.get("cloud_file_name", "")
            self._set_data_source("wps_cloud", refresh=False)
            self.cloud_file_edit.setText(file_token)
            self.cloud_file_id = file_token
            self.cloud_file_name = file_name
            self.pending_config = {
                "profile": profile,
                "excel_path": f"wps-cloud://{file_token}",
                "suppress_auto_send": not trigger_auto_send,
                "force_auto_send": bool(force_auto_send),
                "silent": bool(silent),
            }
            sheet_name = excel_settings.get("sheet") or None
            if not self._load_cloud_data(file_token, file_name, sheet_name,
                                         silent=silent):
                self.pending_config = None
                return False
            return True

        excel_path = excel_settings["path"]
        if not os.path.isfile(excel_path):
            if silent:
                self.log(
                    f"✗ 配置加载失败：Excel 文件不存在，请先在电脑端重新定位: {excel_path}")
                return False
            QMessageBox.warning(
                self,
                "Excel 文件不存在",
                "配置中的 Excel 文件已被移动或删除，请重新选择该文件。",
            )
            excel_path, _ = QFileDialog.getOpenFileName(
                self,
                "重新定位 Excel 文件",
                os.path.dirname(excel_path),
                "Excel文件 (*.xlsx *.xls)",
            )
            if not excel_path:
                return False
            profile["excel"]["path"] = os.path.abspath(excel_path)

        self._set_data_source("local", refresh=False)
        self.pending_config = {
            "profile": profile,
            "excel_path": os.path.abspath(excel_path),
            "suppress_auto_send": not trigger_auto_send,
            "force_auto_send": bool(force_auto_send),
            "silent": bool(silent),
        }
        sheet_name = excel_settings.get("sheet") or None
        if not self._load_excel_data(excel_path, sheet_name):
            self.pending_config = None
            return False

        return True

    def _apply_pending_config(self, worker):
        if not self.pending_config:
            return False

        expected_path = os.path.normcase(
            os.path.abspath(self.pending_config["excel_path"])
        )
        actual_path = os.path.normcase(os.path.abspath(worker.file_path))
        if expected_path != actual_path:
            return False

        profile = self.pending_config["profile"]
        # 编辑模式加载时抑制本次 auto_send（标志随 pending_config 同生命周期）
        suppress_auto_send = bool(
            self.pending_config.get("suppress_auto_send", False))
        force_auto_send = bool(
            self.pending_config.get("force_auto_send", False))
        silent = bool(self.pending_config.get("silent", False))
        self.pending_config = None
        excel_settings = profile["excel"]
        send_settings = profile["send"]
        missing_settings = []

        saved_sheet = excel_settings.get("sheet", "")
        if saved_sheet and saved_sheet != self.current_sheet:
            missing_settings.append(
                f"Sheet“{saved_sheet}”不存在，已使用“{self.current_sheet}”"
            )

        # 表头行在 on_excel_read_result 已按配置静默应用；此处仅做越界提示
        try:
            saved_header_row = int(excel_settings.get("header_row", 1))
        except (TypeError, ValueError):
            saved_header_row = 1
        total_rows = len(self.table_data or [])
        if saved_header_row < 1 or saved_header_row > total_rows:
            missing_settings.append(
                f"表头行 {saved_header_row} 超出范围（共 {total_rows} 行），"
                f"已回退到第 {self.header_row_spin.value()} 行"
            )

        name_column = excel_settings["name_column"]
        if name_column in self.headers:
            self.name_column_combo.setCurrentText(name_column)
        else:
            missing_settings.append(f"人员列“{name_column}”不存在")

        selected_columns = [
            column
            for column in excel_settings["extract_columns"]
            if column in self.headers
        ]
        missing_columns = [
            column
            for column in excel_settings["extract_columns"]
            if column not in self.headers
        ]
        self.selected_columns = selected_columns
        self._update_selected_columns_label()
        if missing_columns:
            missing_settings.append(
                f"提取列不存在: {', '.join(missing_columns)}"
            )

        wechat_column = excel_settings.get("wechat_column", "")
        if not wechat_column:
            self.wechat_column_combo.setCurrentIndex(0)
        elif wechat_column in self.headers:
            self.wechat_column_combo.setCurrentText(wechat_column)
        else:
            self.wechat_column_combo.setCurrentIndex(0)
            missing_settings.append(f"微信列“{wechat_column}”不存在")

        self.wechat_edit.setText(
            send_settings.get("manual_recipient", "")
        )
        self.send_interval_spin.setValue(send_settings.get("interval", 0.5))
        self.chat_delay_spin.setValue(
            send_settings.get("chat_delay", 0.3)
        )
        self.custom_msg_edit.setPlainText(
            send_settings.get("custom_message", "")
        )
        self.attachment_edit.setText(
            send_settings.get("attachment", "") or ""
        )
        self.region_range_edit.setText(
            str(send_settings.get("region_range", "") or "").strip()
        )
        # 区域截图工作表：配置里的 sheet 不在当前工作簿时回退「（当前数据表）」
        want_region_sheet = str(
            send_settings.get("region_sheet", "") or ""
        ).strip()
        idx = self.region_sheet_combo.findData(want_region_sheet) if want_region_sheet else 0
        self.region_sheet_combo.setCurrentIndex(idx if idx is not None and idx >= 0 else 0)
        self.auto_send_check.setChecked(
            bool(send_settings.get("auto_send", False))
        )
        # 群聊 @ 成员：随本配置回填（旧配置无此字段 → 默认关闭/空）
        self.at_checkbox.blockSignals(True)
        self.at_checkbox.setChecked(bool(send_settings.get("at_enabled", False)))
        self.at_checkbox.blockSignals(False)
        self.at_members_edit.setText(
            str(send_settings.get("at_members", "") or "").strip()
        )
        self.at_all_check.setChecked(bool(send_settings.get("at_all", False)))
        _attach_idx = self.at_mode_combo.findData(
            str(send_settings.get("at_attach", "text") or "text")
        )
        self.at_mode_combo.setCurrentIndex(_attach_idx if _attach_idx >= 0 else 0)
        self.on_at_checkbox_changed(self.at_checkbox.isChecked())
        # Agent WeChat API 通道开关（旧配置无此字段 → 默认关闭）
        self.agent_api_check.setChecked(bool(send_settings.get("agent_api", False)))

        # 联系人映射：旧配置无此字段时按禁用+空表初始化（向后兼容）
        rm_cfg = profile.get("recipient_mapping") or {}
        self.recipient_mapping_enabled_check.setChecked(
            bool(rm_cfg.get("enabled", False))
        )
        self.recipient_mapping_default_edit.setText(
            str(rm_cfg.get("default_recipient", "") or "")
        )
        rm_file = str(rm_cfg.get("mapping_file", "") or "").strip()
        self._rm_linked_file = rm_file
        if rm_file:
            self.rm_link_file_btn.setToolTip(f"已关联: {rm_file}")
        else:
            self.rm_link_file_btn.setToolTip("关联一个映射表文件路径")
        # 把 mappings 列表（每项 source_value -> recipients）填到表格
        merged = {}
        for m in (rm_cfg.get("mappings") or []):
            src = str(m.get("source_value", "") or "").strip()
            recips_raw = m.get("recipients") or []
            if not isinstance(recips_raw, list):
                continue
            recips = [str(r).strip() for r in recips_raw if str(r).strip()]
            if src and recips:
                merged[src] = recips
        self._populate_recipient_mapping_table(merged)

        # 发送顺序：优先读新字段 send_order；旧配置从 mode 迁移
        custom_enabled = bool(send_settings.get("custom_message_enabled", False))
        attachment_path = self.attachment_edit.text().strip()
        raw_order = send_settings.get("send_order")
        valid_keys = {k for k, _ in self._ORDER_ITEMS}
        if isinstance(raw_order, list) and raw_order:
            order = [k for k in raw_order if k in valid_keys]
            if custom_enabled and "custom" not in order:
                order.append("custom")
            if attachment_path and "attachment" not in order:
                order.append("attachment")
        else:
            mode = send_settings.get("mode", "text")
            if mode == "image":
                order = ["image"]
            elif mode == "image_text":
                order = ["image", "text"]
            else:
                order = ["text"]
            if custom_enabled:
                order.append("custom")
            if attachment_path:
                order.append("attachment")
        # 勾选了但内容为空的不发送（防止误发空附件步骤）
        if not custom_enabled and "custom" in order:
            order.remove("custom")
        if not attachment_path and "attachment" in order:
            order.remove("attachment")
        self._set_send_order(order)
        self.custom_msg_checkbox.setChecked("custom" in order)

        # 恢复筛选条件：先清空旧 UI 行，再按配置逐条重建
        saved_filters = profile.get("filter_conditions", [])
        # 直接清空旧筛选行（不用 clear_filter_conditions 避免其 refresh 副作用）
        while self.filter_conditions_layout.count() > 0:
            item = self.filter_conditions_layout.takeAt(0)
            if item and item.widget():
                item.widget().deleteLater()
        self.filter_conditions = []

        str_headers = [str(h) for h in (self.headers or [])]
        for cond in saved_filters:
            col = cond.get("column_name", "")
            op = cond.get("operator", "")
            val = cond.get("value", "")
            if not (col and op):
                continue
            # 内联创建筛选行（不调用 add_filter_condition，绕过 processor 守卫）
            row_widget = QWidget()
            row_layout = QHBoxLayout(row_widget)
            row_layout.setContentsMargins(2, 2, 2, 2)

            col_combo = QComboBox()
            col_combo.addItems(str_headers)
            if col in str_headers:
                col_combo.setCurrentText(col)
            row_layout.addWidget(col_combo)

            op_combo = QComboBox()
            op_combo.addItems([name for name, _ in self.get_available_operators()])
            for i, (_, key) in enumerate(self.get_available_operators()):
                if key == op:
                    op_combo.setCurrentIndex(i)
                    break
            row_layout.addWidget(op_combo)

            value_edit = QLineEdit(val)
            value_edit.setPlaceholderText("条件值")
            row_layout.addWidget(value_edit)

            remove_btn = QPushButton("×")
            remove_btn.setStyleSheet("background-color: #f44336; color: white; padding: 2px 6px;")
            row_layout.addWidget(remove_btn)
            remove_btn.clicked.connect(
                lambda checked=False, w=row_widget: self.remove_filter_condition(w)
            )

            col_combo.currentTextChanged.connect(self.on_filter_change)
            op_combo.currentTextChanged.connect(self.on_filter_change)
            value_edit.textChanged.connect(self.on_filter_change)

            self.filter_conditions_layout.addWidget(row_widget)

        self.apply_filter_btn.setEnabled(self.filter_conditions_layout.count() > 0)

        can_load_data = (
            name_column in self.headers
            and bool(self.selected_columns)
        )
        if can_load_data:
            self.load_data()
            self.log("配置已应用，并已自动加载人员数据")
        else:
            self.log("⚠ 配置已部分应用，请重新选择缺失的列")

        # load_data 创建 processor 后再应用筛选，否则 apply_filter 因 processor=None 直接返回
        if saved_filters:
            self.apply_filter()

        if missing_settings:
            if silent:
                self.log("⚠ 配置部分失效：" + "；".join(missing_settings))
            else:
                QMessageBox.warning(
                    self,
                    "配置部分失效",
                    "\n".join(missing_settings),
                )

        # auto_send：配置要求加载后自动全选筛选人员并直接发送。
        # 延迟到本轮 UI 处理完成后再执行，确保列表已渲染、弹窗已关闭。
        # 编辑模式加载（suppress_auto_send）只把配置还原到界面供修改，不触发发送。
        want_send = (
            bool(send_settings.get("auto_send", False)) or force_auto_send
        )
        if can_load_data and want_send and suppress_auto_send:
            self.log(
                "⚙ 该配置勾选了「加载后自动发送」，当前为编辑模式，已跳过"
                "自动发送；修改后请点「保存配置」"
            )

        if can_load_data and want_send and not suppress_auto_send:
            def _auto_start_send():
                try:
                    if not self.processor:
                        return
                    self.persons_list.selectAll()
                    selected = self.persons_list.selectedItems()
                    if selected:
                        self.send_data(auto=True)
                    else:
                        self.log("⚡ 自动发送：筛选结果为空，未发送")
                except Exception as exc:
                    self.log(f"⚡ 自动发送启动失败: {exc}")

            QTimer.singleShot(300, _auto_start_send)
        return True

    def get_available_operators(self):
        return [
            ("等于", "equals"),
            ("包含", "contains"),
            ("不包含", "not_contains"),
            ("为空", "empty"),
            ("不为空", "not_empty"),
            ("大于", "greater_than"),
            ("小于", "less_than"),
            ("大于等于", "equals_or_greater"),
            ("小于等于", "equals_or_less"),
            ("日期等于", "date_equals"),
            ("日期之后", "date_after"),
            ("日期之前", "date_before")
        ]

    def add_filter_condition(self):
        if not self.processor:
            QMessageBox.warning(self, "警告", "请先提取表格数据")
            return
        
        headers = self.processor.get_headers()
        
        row_widget = QWidget()
        row_layout = QHBoxLayout(row_widget)
        row_layout.setContentsMargins(2, 2, 2, 2)
        
        col_combo = QComboBox()
        col_combo.addItems([str(h) for h in headers])
        row_layout.addWidget(col_combo)
        
        op_combo = QComboBox()
        op_names = [name for name, _ in self.get_available_operators()]
        op_combo.addItems(op_names)
        row_layout.addWidget(op_combo)
        
        value_edit = QLineEdit()
        value_edit.setPlaceholderText("条件值")
        row_layout.addWidget(value_edit)
        
        remove_btn = QPushButton("×")
        remove_btn.setStyleSheet("background-color: #f44336; color: white; padding: 2px 6px;")
        row_layout.addWidget(remove_btn)
        
        remove_btn.clicked.connect(lambda: self.remove_filter_condition(row_widget))
        
        self.filter_conditions_layout.addWidget(row_widget)
        self.apply_filter_btn.setEnabled(True)
        
        col_combo.currentTextChanged.connect(self.on_filter_change)
        op_combo.currentTextChanged.connect(self.on_filter_change)
        value_edit.textChanged.connect(self.on_filter_change)

    def remove_filter_condition(self, widget):
        self.filter_conditions_layout.removeWidget(widget)
        widget.deleteLater()
        
        if self.filter_conditions_layout.count() == 0:
            self.apply_filter_btn.setEnabled(False)
            self.filter_conditions = []

    def clear_filter_conditions(self):
        while self.filter_conditions_layout.count() > 0:
            item = self.filter_conditions_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        
        self.apply_filter_btn.setEnabled(False)
        self.filter_conditions = []
        
        if self.processor:
            self.refresh_persons_list()

    def on_filter_change(self):
        pass

    def on_custom_msg_checkbox_changed(self, state):
        checked = state == Qt.CheckState.Checked.value
        self.custom_msg_edit.setEnabled(checked)
        # 同步发送顺序列表里的“自定义消息”勾选状态
        self._set_order_item_checked("custom", checked)

    def on_at_checkbox_changed(self, checked):
        """@ 开关：联动成员输入框/@所有人/@位置 的可编辑状态。"""
        enabled = bool(checked)
        self.at_members_edit.setEnabled(enabled)
        self.at_all_check.setEnabled(enabled)
        self.at_mode_combo.setEnabled(enabled)
        if getattr(self, "at_read_btn", None) is not None:
            self.at_read_btn.setEnabled(enabled)

    def _on_read_agent_members(self):
        """从 Agent WeChat API 读取群成员，多选后追加到 @成员。"""
        dlg = AgentGroupMemberPicker(self.wechat_edit.text().strip(), self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        names = dlg.selected_names()
        if not names:
            self.log("未选择任何群成员")
            return
        existing = self._split_rm_values(self.at_members_edit.text())
        for name in names:
            if name not in existing:
                existing.append(name)
        self.at_members_edit.setText(" / ".join(existing))
        if not self.at_checkbox.isChecked():
            self.at_checkbox.setChecked(True)
        self.log(f"已从 Agent WeChat API 读取并填入 @成员: {'、'.join(names)}")

    def _on_pick_attachment(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择附加文件(文件/图片)",
            "",
            "常用文件 (*.png *.jpg *.jpeg *.gif *.bmp *.webp *.pdf *.doc *.docx *.xls *.xlsx *.ppt *.pptx *.txt *.zip *.rar *.7z);;所有文件 (*.*)",
        )
        if path:
            self.attachment_edit.setText(path)
            # 选中文件自动勾选发送顺序里的“附加文件”
            self._set_order_item_checked("attachment", True)

    def _on_clear_attachment(self):
        self.attachment_edit.clear()
        self._set_order_item_checked("attachment", False)

    # ------------------------- 联系人映射面板 -------------------------
    _RM_SEPARATORS = ("/", ";", "、", "，", ",")

    @classmethod
    def _split_rm_values(cls, raw):
        """按 / ; 、 ， , 拆分多值，去空白和空串。

        引号包裹的整串视为一个完整值：其内部的分隔符（含逗号）不生效，
        并去掉两端引号——如 `"孙中枢,孙中枢"` 应保留为单个 `孙中枢,孙中枢`，
        而不是被拆成 `孙中枢` 与 `孙中枢"`（与全量默认映射导入
        _plain_split_values 行为一致，名字本身可能含逗号）。
        """
        if not raw:
            return []
        text = str(raw).strip()
        if not text:
            return []
        parts = []
        buf = []
        in_quote = False
        for ch in text:
            if ch == '"':
                in_quote = not in_quote
                buf.append(ch)
            elif ch in cls._RM_SEPARATORS and not in_quote:
                parts.append("".join(buf).strip())
                buf = []
            else:
                buf.append(ch)
        parts.append("".join(buf).strip())
        out = []
        for p in parts:
            p = p.strip()
            if p.startswith('"') and p.endswith('"') and len(p) >= 2:
                p = p[1:-1].strip()
            if p:
                out.append(p)
        return out

    def _on_rm_add_row(self):
        """添加一行空白映射，方便手动填写。"""
        table = self.recipient_mapping_table
        row = table.rowCount()
        table.insertRow(row)
        table.setItem(row, 0, QTableWidgetItem(""))
        table.setItem(row, 1, QTableWidgetItem(""))
        table.editItem(table.item(row, 0))

    def _on_rm_del_row(self):
        """删除选中的所有行。"""
        table = self.recipient_mapping_table
        rows = sorted(
            {idx.row() for idx in table.selectedIndexes()},
            reverse=True,
        )
        for r in rows:
            table.removeRow(r)

    def _on_rm_clear(self):
        """清空映射表所有行。"""
        self.recipient_mapping_table.setRowCount(0)

    def _on_rm_link_mapping_file(self):
        """关联一个映射表文件（.xlsx/.csv），保存到当前 profile 的 mapping_file 字段。"""
        start_dir = ""
        cur = self._rm_linked_file
        if cur and os.path.isdir(os.path.dirname(cur)):
            start_dir = os.path.dirname(cur)
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择映射表文件",
            start_dir,
            "映射表 (*.xlsx *.xls *.csv);;所有文件 (*.*)",
        )
        if not path:
            return
        self._rm_linked_file = os.path.abspath(path)
        self.rm_link_file_btn.setToolTip(f"已关联: {self._rm_linked_file}")
        self.log(f"已关联映射表文件: {self._rm_linked_file}")

    @property
    def _rm_linked_file(self):
        """当前 profile 关联的映射表文件路径（内存态，保存配置时持久化）。"""
        return getattr(self, "_rm_linked_file_path", "") or ""

    @_rm_linked_file.setter
    def _rm_linked_file(self, path):
        self._rm_linked_file_path = path or ""

    def _on_rm_open_mapping_file(self):
        """用系统默认编辑器（Excel/WPS）打开已关联的映射表文件。

        若未关联则先弹出文件选择框，记下路径再打开。
        """
        path = self._rm_linked_file
        if not path or not os.path.isfile(path):
            # 未关联或文件丢失 → 让用户先选一个
            start_dir = ""
            if path and os.path.isdir(os.path.dirname(path)):
                start_dir = os.path.dirname(path)
            picked, _ = QFileDialog.getOpenFileName(
                self,
                "选择要打开的映射表文件",
                start_dir,
                "映射表 (*.xlsx *.xls *.csv);;所有文件 (*.*)",
            )
            if not picked:
                return
            path = os.path.abspath(picked)
            self._rm_linked_file = path
            self.rm_link_file_btn.setToolTip(f"已关联: {path}")
        try:
            # Windows: os.startfile；其他平台兜底用 QDesktopServices
            if hasattr(os, "startfile"):
                os.startfile(path)
            else:
                QDesktopServices.openUrl(QUrl.fromLocalFile(path))
            self.log(f"已用系统默认程序打开映射表: {path}")
        except OSError as exc:
            QMessageBox.warning(
                self, "打开失败", f"无法打开映射表文件:\n{path}\n\n错误: {exc}"
            )

    def _on_rm_import_table(self):
        """从 .xlsx/.csv 导入映射关系，合并到当前表格。

        文件两列结构：
          第一列 = 筛选值（可含 / 或 ; 分隔多个值，多个值共享同一组接收人）
          第二列 = 接收人（可含 / 或 ; 分隔多人）

        合并规则：同 source_value 已存在则覆盖，不存在则新增。
        """
        start_dir = ""
        cur = self._rm_linked_file
        if cur and os.path.isdir(os.path.dirname(cur)):
            start_dir = os.path.dirname(cur)
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择映射表文件",
            start_dir,
            "映射表 (*.xlsx *.xls *.csv);;所有文件 (*.*)",
        )
        if not path:
            return

        # 复用项目内的 read_one_sheet 读取（不依赖 pandas 直接调用 Qt 线程）
        try:
            from modules.wps_cloud import read_one_sheet, read_sheet_names
        except ImportError as exc:
            QMessageBox.critical(self, "导入失败", f"缺少必要模块: {exc}")
            return

        # read_one_sheet 对 sheet_name=None 会返回 None（None 不在 sheet 列表里），
        # 必须先取 sheet 名称列表，再显式指定第一个 sheet 读取
        try:
            names = read_sheet_names(path, log_fn=self.log)
            if not names:
                QMessageBox.warning(
                    self, "导入失败",
                    "无法读取工作表名称，文件可能为空或格式不支持"
                )
                return
            rows = read_one_sheet(path, names[0], log_fn=self.log)
        except Exception as exc:
            QMessageBox.warning(
                self, "导入失败", f"读取映射表失败:\n{path}\n\n错误: {exc}"
            )
            return

        if not rows:
            QMessageBox.warning(self, "导入失败", "映射表为空或无有效数据")
            return

        # 解析为 dict[source_value] -> list[recipients]，便于合并覆盖
        merged = {}
        # 先把当前 UI 中的映射读出来
        for r in range(self.recipient_mapping_table.rowCount()):
            src_item = self.recipient_mapping_table.item(r, 0)
            rec_item = self.recipient_mapping_table.item(r, 1)
            if not src_item:
                continue
            for s in self._split_rm_values(src_item.text()):
                recips = self._split_rm_values(rec_item.text() if rec_item else "")
                if s and recips:
                    merged[s] = recips

        # 合并导入的数据
        imported_count = 0
        for row in rows:
            if not row or len(row) < 2:
                continue
            srcs = self._split_rm_values(row[0])
            recips = self._split_rm_values(row[1])
            if not srcs or not recips:
                continue
            for s in srcs:
                merged[s] = list(recips)  # 覆盖式合并
                imported_count += 1

        # 写回表格
        self._populate_recipient_mapping_table(merged)

        # 记下文件路径，便于后续"打开"
        self._rm_linked_file = os.path.abspath(path)
        self.rm_link_file_btn.setToolTip(f"已关联: {self._rm_linked_file}")

        self.log(
            f"导入完成：合并后共 {len(merged)} 条映射"
            f"（本次新增/覆盖 {imported_count} 条），来源: {path}"
        )

    def _populate_recipient_mapping_table(self, merged_dict):
        """把 dict[source_value -> list[recipients]] 写到表格，每行一个 source_value。"""
        table = self.recipient_mapping_table
        table.setRowCount(0)
        for src, recips in merged_dict.items():
            row = table.rowCount()
            table.insertRow(row)
            table.setItem(row, 0, QTableWidgetItem(src))
            table.setItem(row, 1, QTableWidgetItem(" / ".join(recips)))

    def _collect_recipient_mapping_from_ui(self):
        """从 UI 收集联系人映射配置，返回与 profile JSON 一致的 dict。

        返回 dict 中额外有 value_to_recipients 字段，方便发送逻辑直接使用。
        """
        enabled = self.recipient_mapping_enabled_check.isChecked()
        default_recipient = self.recipient_mapping_default_edit.text().strip()

        # UI 表格每行允许 raw 多值（含分隔符）；保存时按分隔符拆分两列，
        # 每行的多个 source_value 共享同一组 recipients，最终序列化为扁平的 mappings。
        merged = {}
        for r in range(self.recipient_mapping_table.rowCount()):
            src_item = self.recipient_mapping_table.item(r, 0)
            rec_item = self.recipient_mapping_table.item(r, 1)
            if not src_item:
                continue
            srcs = self._split_rm_values(src_item.text())
            recips = self._split_rm_values(rec_item.text() if rec_item else "")
            if not srcs or not recips:
                continue
            for s in srcs:
                # 同 source_value 出现多次时，后者覆盖前者
                merged[s] = list(recips)

        mappings = [
            {"source_value": s, "recipients": rs}
            for s, rs in merged.items()
        ]

        return {
            "enabled": enabled,
            "default_recipient": default_recipient,
            "mapping_file": self._rm_linked_file,
            "mappings": mappings,
            # 发送逻辑辅助字段（不持久化，仅内存使用）
            "value_to_recipients": merged if enabled else {},
        }

    def _resolve_recipients_for_person(
        self, name, value_to_recipients, default_recipient, mapping_enabled,
        fallback_recipient,
    ):
        """统一的接收人解析：映射优先 → 兜底 → fallback。

        fallback_recipient 通常来自原"筛选列"逻辑（wechat_mapping / manual_recipient / name）。
        返回 list[str]（一对多时多个）。
        """
        if mapping_enabled and name in value_to_recipients:
            return list(value_to_recipients[name])
        if mapping_enabled and default_recipient:
            return [default_recipient]
        return [fallback_recipient] if fallback_recipient else []

    def _profile_mapping_to_dict(self, profile):
        """把 profile 里的 recipient_mapping 展开为 (enabled, value_to_recipients, default_recipient, mapping_file)。"""
        rm = profile.get("recipient_mapping") or {}
        enabled = bool(rm.get("enabled", False))
        default_recipient = str(rm.get("default_recipient", "") or "").strip()
        mapping_file = str(rm.get("mapping_file", "") or "").strip()
        value_to_recipients = {}
        if enabled:
            for m in (rm.get("mappings") or []):
                src = str(m.get("source_value", "") or "").strip()
                recips_raw = m.get("recipients") or []
                if not isinstance(recips_raw, list):
                    continue
                recips = [str(r).strip() for r in recips_raw if str(r).strip()]
                if src and recips:
                    value_to_recipients[src] = recips
        return enabled, value_to_recipients, default_recipient, mapping_file

    def _resolve_mapping_for_send(self):
        """统一解析本次发送应使用的联系人映射。

        优先用 UI 联系人映射面板当前状态；若面板未配置任何映射
        （手动选 Excel 发送、未先加载配置的场景），则回退从"当前配置
        /最近使用的配置"恢复已保存的联系人映射，确保手动选人/全选同
        自动发送一样走映射关系。
        返回 (enabled, value_to_recipients, default_recipient, mapping_file, from_ui)。
        """
        rm_cfg = self._collect_recipient_mapping_from_ui()
        enabled = rm_cfg.get("enabled", False)
        value_to_recipients = rm_cfg.get("value_to_recipients", {})
        default_recipient = rm_cfg.get("default_recipient", "")
        mapping_file = str(rm_cfg.get("mapping_file", "") or "")
        from_ui = True

        if enabled and value_to_recipients:
            return enabled, value_to_recipients, default_recipient, mapping_file, from_ui

        # 面板无有效映射 → 尝试从配置恢复。
        # 显式加载了配置（current_config_path 非空）时**只**认当前配置自身的映射：
        # 若用户关闭了该配置的「启用映射表」，应继续走到全量默认映射兜底，而不是
        # 被「最近使用的配置」里其他配置的映射抢占（否则全量兜底永远轮不到）。
        # 仅当未加载任何配置（纯手动选 Excel 发送）时才从最近使用的配置恢复映射。
        candidates = []
        if self.current_config_path:
            candidates.append(self.current_config_path)
        else:
            for p in self.config_manager.get_recent_profiles():
                candidates.append(p)

        for path in candidates:
            try:
                profile = self.config_manager.load_profile(path)
            except Exception:
                continue
            rm = profile.get("recipient_mapping") or {}
            if not rm.get("enabled"):
                continue
            pe, p2r, pdefault, pfile = self._profile_mapping_to_dict(profile)
            if pe and p2r:
                self.log(
                    f"⚙ 手动发送：UI 未配置联系人映射，已从配置恢复 "
                    f"{len(p2r)} 条映射（{os.path.basename(path)}）"
                )
                return pe, p2r, pdefault, pfile, False

        # 最后兜底：全量默认映射（仅当 UI 面板、当前/最近配置都未启用映射时）
        try:
            gs_settings = self.config_manager.load_global_settings()
        except Exception:
            gs_settings = {}
        g_dm = gs_settings.get("default_mapping") or {}
        if g_dm.get("enabled"):
            g_v2r = {}
            for m in (g_dm.get("mappings") or []):
                src = str(m.get("source_value", "") or "").strip()
                recips = [str(r).strip() for r in (m.get("recipients") or []) if str(r).strip()]
                if src and recips:
                    g_v2r[src] = recips
            g_default = str(g_dm.get("default_recipient", "") or "").strip()
            if g_v2r or g_default:
                self.log(
                    f"⚙ 未匹配到配置映射，已应用「全量默认映射」"
                    f"{len(g_v2r)} 条作为最后兜底"
                )
                return True, g_v2r, g_default, "", False
        return enabled, value_to_recipients, default_recipient, mapping_file, from_ui

    # ------------------------- 发送预检缓存 -------------------------
    def _on_precheck_ttl_changed(self, _idx=None):
        """缓存有效期下拉变化：写入 WeChatSender 并持久化。"""
        try:
            from modules.wechat_sender import WeChatSender
            sender = WeChatSender.shared_instance()
            ttl = int(self.precheck_ttl_combo.currentData() or 0)
            sender.set_precheck_ttl(ttl)
            self.log(
                f"发送预检缓存有效期已设置为: {self.precheck_ttl_combo.currentText()}"
            )
            self._refresh_precheck_cache_info()
        except Exception as exc:
            self.log(f"⚠ 设置预检缓存有效期失败: {exc}")

    def _on_clear_precheck_cache(self):
        """手动清空发送预检缓存。"""
        try:
            from modules.wechat_sender import WeChatSender
            sender = WeChatSender.shared_instance()
            n = sender.clear_precheck_cache()
            self.log(f"🧹 已清除发送预检缓存 {n} 条")
            self._refresh_precheck_cache_info()
        except Exception as exc:
            self.log(f"⚠ 清除预检缓存失败: {exc}")

    def _refresh_precheck_cache_info(self):
        """刷新缓存状态标签 + 下拉框与持久化 TTL 同步（不触发变更信号）。"""
        try:
            from modules.wechat_sender import WeChatSender
            sender = WeChatSender.shared_instance()
            count, ttl = sender.get_precheck_cache_stats()
            ttl_text = "永久" if ttl <= 0 else f"{ttl} 秒"
            self.precheck_cache_info.setText(f"当前缓存: {count} 条 · 有效期: {ttl_text}")
            idx = self.precheck_ttl_combo.findData(ttl)
            if idx >= 0 and idx != self.precheck_ttl_combo.currentIndex():
                self.precheck_ttl_combo.blockSignals(True)
                self.precheck_ttl_combo.setCurrentIndex(idx)
                self.precheck_ttl_combo.blockSignals(False)
        except Exception:
            self.precheck_cache_info.setText("预检缓存: -")

    # ------------------------- 发送顺序 -------------------------
    def _get_send_order(self):
        """按列表行顺序返回已勾选的内容类型 key 列表。"""
        order = []
        for i in range(self.send_order_list.count()):
            item = self.send_order_list.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                order.append(item.data(Qt.ItemDataRole.UserRole))
        return order

    def _find_order_item(self, key):
        for i in range(self.send_order_list.count()):
            item = self.send_order_list.item(i)
            if item.data(Qt.ItemDataRole.UserRole) == key:
                return i, item
        return -1, None

    def _set_order_item_checked(self, key, checked):
        _idx, item = self._find_order_item(key)
        if item is None:
            return
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        if item.checkState() != state:
            self.send_order_list.blockSignals(True)
            try:
                item.setCheckState(state)
            finally:
                self.send_order_list.blockSignals(False)
        if key == "custom":
            self.custom_msg_edit.setEnabled(checked)
        elif key == "region":
            self.region_range_edit.setEnabled(checked)
            self.region_sheet_combo.setEnabled(checked)

    def _set_send_order(self, order_keys):
        """按给定顺序重建列表行并设置勾选状态。"""
        label_map = dict(self._ORDER_ITEMS)
        self.send_order_list.blockSignals(True)
        try:
            self.send_order_list.clear()
            enabled = set(order_keys)
            ordered = list(order_keys)
            # 未包含的类型追加在后面（未勾选），保证四项始终可见可勾选
            for key, _label in self._ORDER_ITEMS:
                if key not in enabled and key not in ordered:
                    ordered.append(key)
            for key in ordered:
                item = QListWidgetItem(label_map.get(key, key))
                item.setData(Qt.ItemDataRole.UserRole, key)
                item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                item.setCheckState(
                    Qt.CheckState.Checked if key in enabled else Qt.CheckState.Unchecked
                )
                self.send_order_list.addItem(item)
        finally:
            self.send_order_list.blockSignals(False)
        self.custom_msg_edit.setEnabled("custom" in enabled)
        self.region_range_edit.setEnabled("region" in enabled)
        self.region_sheet_combo.setEnabled("region" in enabled)

    def _move_order_item(self, delta):
        row = self.send_order_list.currentRow()
        if row < 0:
            return
        target = row + delta
        if target < 0 or target >= self.send_order_list.count():
            return
        item = self.send_order_list.takeItem(row)
        self.send_order_list.insertItem(target, item)
        self.send_order_list.setCurrentRow(target)

    def _on_send_order_item_changed(self, item):
        # 自定义消息勾选状态联动编辑框可用性 + 顶部复选框
        key = item.data(Qt.ItemDataRole.UserRole)
        checked = item.checkState() == Qt.CheckState.Checked
        if key == "custom":
            self.custom_msg_edit.setEnabled(checked)
            self.custom_msg_checkbox.blockSignals(True)
            try:
                self.custom_msg_checkbox.setChecked(checked)
            finally:
                self.custom_msg_checkbox.blockSignals(False)
        elif key == "region":
            self.region_range_edit.setEnabled(checked)
            self.region_sheet_combo.setEnabled(checked)

    def open_extract_columns_dialog(self):
        if not hasattr(self, 'headers') or not self.headers:
            return
        
        dialog = MultiSelectDialog("选择要提取的列", self.headers, self.selected_columns, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.selected_columns = dialog.selected_columns
            self._update_selected_columns_label()

    def _update_selected_columns_label(self):
        if not self.selected_columns:
            self.selected_columns_label.setText("已选择: 0列")
        elif len(self.selected_columns) <= 3:
            self.selected_columns_label.setText(
                f"已选择: {', '.join(self.selected_columns)}"
            )
        else:
            self.selected_columns_label.setText(
                f"已选择: {len(self.selected_columns)}列"
            )

    def build_filter_conditions(self):
        conditions = []
        from modules.table_processor import FilterCondition
        
        for i in range(self.filter_conditions_layout.count()):
            item = self.filter_conditions_layout.itemAt(i)
            if item and item.widget():
                widget = item.widget()
                layout = widget.layout()
                
                col_combo = layout.itemAt(0).widget()
                op_combo = layout.itemAt(1).widget()
                value_edit = layout.itemAt(2).widget()
                
                column_name = col_combo.currentText()
                op_index = op_combo.currentIndex()
                operator = self.get_available_operators()[op_index][1]
                value = value_edit.text().strip()
                
                conditions.append(FilterCondition(column_name, operator, value))
        
        return conditions

    def apply_filter(self):
        if not self.processor:
            return

        self.filter_conditions = self.build_filter_conditions()
        self.refresh_persons_list()

        condition_descriptions = []
        for cond in self.filter_conditions:
            op_name = dict(self.get_available_operators()).get(cond.operator, cond.operator)
            if cond.operator in ["empty", "not_empty"]:
                condition_descriptions.append(f"{cond.column_name} {op_name}")
            else:
                condition_descriptions.append(f"{cond.column_name} {op_name} '{cond.value}'")

        if condition_descriptions:
            self.log(f"应用筛选条件: {'，'.join(condition_descriptions)}")
            if self.persons_list.count() == 0:
                self.log("⚠ 筛选结果为空，没有符合条件的人员，请调整筛选条件")
                QMessageBox.information(
                    self,
                    "筛选结果为空",
                    "当前筛选条件下没有匹配的人员，请调整或清除筛选条件后重试。",
                )
        else:
            self.log("清除筛选条件，显示全部人员")

        # 应用筛选后自动展开人员列表面板（筛选后面板可能处于折叠状态）
        if self.persons_group.is_collapsed():
            self.persons_group.set_collapsed(False)

    def refresh_persons_list(self):
        if not self.processor:
            return
        
        name_column = self.name_column_combo.currentText()
        persons = self.processor.get_all_persons(name_column, self.filter_conditions)
        
        self.persons_list.clear()
        for person in persons:
            # 异常行可能把 datetime 等非字符串值带进人名，直接转 str 显示，避免 addItem 崩溃
            self.persons_list.addItem(str(person))

        # 列表重建会丢失选中项：只要还有人员就保持"开始发送"可点击，
        # 未选中人员时点击会弹提示，避免禁用按钮导致"点击毫无反应"
        self.start_send_btn.setEnabled(self.persons_list.count() > 0)

        self.log(f"筛选后找到 {len(persons)} 个人")

    def on_person_selection(self):
        selected_items = self.persons_list.selectedItems()
        if selected_items and self.table_data:
            self.send_btn.setEnabled(True)
            self.start_send_btn.setEnabled(True)
            self.preview_selected_data()
            # 选中人员后自动展开数据预览面板（若当前折叠）
            if self.preview_group.is_collapsed():
                self.preview_group.set_collapsed(False, animate=True)
        else:
            self.send_btn.setEnabled(False)
            # 列表还有人员时保持"开始发送"可点击（未选中时点击会弹提示）
            self.start_send_btn.setEnabled(self.persons_list.count() > 0)

    def preview_selected_data(self):
        if not self.processor:
            return
        
        selected_items = self.persons_list.selectedItems()
        if not selected_items:
            return
        
        extract_columns = self.selected_columns
        if not extract_columns:
            extract_columns = [self.headers[0]] if self.headers else []
        
        preview_content = []
        
        for item in selected_items:
            name = item.text()
            person_data = self.processor.get_person_data(
                name, 
                self.name_column_combo.currentText(), 
                extract_columns,
                self.filter_conditions
            )
            if person_data:
                preview_content.append(f"=== {name} ===")
                preview_content.append(person_data)
                preview_content.append("")
        
        self.preview_text.setPlainText("\n".join(preview_content))

    def select_excel_file(self):
        if self.excel_worker and self.excel_worker.isRunning():
            self.log("Excel文件正在读取，请稍候...")
            return

        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "选择Excel文件",
            "",
            "Excel文件 (*.xlsx *.xls)"
        )
        
        if file_path:
            self.pending_config = None
            self._load_excel_data(file_path)
    
    def reload_excel_file(self):
        if self.data_source == "wps_cloud":
            if not self.cloud_file_id:
                QMessageBox.warning(self, "警告", "请先填写在线文档 ID")
                return
            if self.excel_worker and self.excel_worker.isRunning():
                self.log("云文档正在读取，请稍候...")
                return
            self.log("重新读取云文档...")
            self._load_cloud_data(
                self.cloud_file_id,
                self.cloud_file_name,
                self.current_sheet,
            )
            return

        if not getattr(self, 'current_excel_path', None):
            QMessageBox.warning(self, "警告", "请先选择Excel文件")
            return

        if self.excel_worker and self.excel_worker.isRunning():
            self.log("Excel文件正在读取，请稍候...")
            return

        self.log("重新读取Excel文件...")
        self._load_excel_data(self.current_excel_path)

    def open_current_excel(self):
        if self.data_source == "wps_cloud":
            if not self.cloud_file_id:
                return
            url = f"https://www.kdocs.cn/office/{self.cloud_file_id}"
            try:
                import webbrowser
                webbrowser.open(url, new=1)
                self.log(f"已在浏览器打开云文档: {url}")
            except Exception as e:
                self.log(f"✗ 打开云文档失败: {e}")
            return
        if hasattr(self, 'current_excel_path') and self.current_excel_path:
            try:
                os.startfile(self.current_excel_path)
                self.log(f"已打开文件: {self.current_excel_path}")
            except Exception as e:
                self.log(f"✗ 打开文件失败: {e}")
                QMessageBox.warning(self, "打开失败", f"无法打开文件: {e}")

    def _set_excel_loading(self, loading):
        is_cloud = self.data_source == "wps_cloud"
        self.excel_btn.setEnabled(not loading and not is_cloud)
        has_file = bool(self.current_excel_path)
        has_data = bool(self.headers and self.table_data)
        self.reload_btn.setEnabled(
            not loading and (has_file if not is_cloud else bool(self.cloud_file_id))
        )
        self.open_excel_btn.setEnabled(
            not loading and has_file and not is_cloud
        )
        self.sheet_combo.setEnabled(
            not loading and self.sheet_combo.count() > 0
        )
        self.header_row_spin.setEnabled(not loading and bool(self.table_data))
        self.name_column_combo.setEnabled(not loading and has_data)
        self.extract_columns_btn.setEnabled(not loading and has_data)
        self.wechat_column_combo.setEnabled(not loading and has_data)
        self.load_data_btn.setEnabled(not loading and has_data)
        self.save_config_btn.setEnabled(not loading and has_data)
        self.save_as_config_btn.setEnabled(not loading and has_data)
        self.load_config_btn.setEnabled(not loading)
        self.edit_config_btn.setEnabled(not loading)
        self.recent_config_list.setEnabled(not loading)
        if is_cloud:
            self.cloud_file_edit.setEnabled(not loading)
            self.cloud_browse_btn.setEnabled(not loading)
            self.cloud_read_btn.setEnabled(not loading)

    def _load_excel_data(self, file_path, sheet_name=None):
        if self.excel_worker and self.excel_worker.isRunning():
            self.log("Excel文件正在读取，已忽略重复请求")
            return False

        self.log(f"选择Excel文件: {file_path}")
        self._set_excel_loading(True)

        worker = ExcelReadWorker(file_path, sheet_name)
        self.excel_worker = worker
        worker.signals.result.connect(
            lambda result, current=worker: self.on_excel_read_result(current, result)
        )
        worker.signals.error.connect(
            lambda error, current=worker: self.on_excel_read_error(current, error)
        )
        worker.signals.log.connect(self.log)
        worker.finished.connect(
            lambda current=worker: self.on_excel_read_finished(current)
        )
        worker.start()
        return True

    # ------------------------------------------------------------------
    # 金山文档在线表格
    # ------------------------------------------------------------------

    def _on_data_source_changed(self):
        source = "wps_cloud" if self.cloud_source_radio.isChecked() else "local"
        self._set_data_source(source)

    def _set_data_source(self, source, refresh=True):
        self.data_source = source
        is_cloud = source == "wps_cloud"

        self.local_source_radio.blockSignals(True)
        self.cloud_source_radio.blockSignals(True)
        try:
            self.local_source_radio.setChecked(not is_cloud)
            self.cloud_source_radio.setChecked(is_cloud)
        finally:
            self.local_source_radio.blockSignals(False)
            self.cloud_source_radio.blockSignals(False)

        self.local_row_widget.setVisible(not is_cloud)
        self.cloud_row_widget.setVisible(is_cloud)
        self.cloud_status_label.setVisible(is_cloud)
        if is_cloud:
            configured = self.wps_store.is_configured()
            self.cloud_file_edit.setEnabled(configured)
            self.cloud_browse_btn.setEnabled(configured)
            self.cloud_read_btn.setEnabled(configured)
        else:
            # 切回本地模式必须恢复按钮启用状态（云文档模式下 excel_btn 会被禁用）
            loading = bool(self.excel_worker and self.excel_worker.isRunning())
            self._set_excel_loading(loading)
        self._update_cloud_status()
        if refresh and is_cloud and not self.wps_store.is_configured():
            self.log("当前为云文档来源，请先点击“Cookie 凭证设置”粘贴浏览器里的 wps_sid")

    def _update_cloud_status(self):
        if not hasattr(self, "cloud_status_label"):
            return
        if self.wps_store.is_configured():
            self.cloud_status_label.setText(
                "登录凭证已配置（wps_sid 失效时在“Cookie 凭证设置”重新粘贴）"
            )
            ui_theme.apply_tone(self.cloud_status_label, "ok", small=True)
        else:
            self.cloud_status_label.setText(
                "未配置登录凭证 → 点击“Cookie 凭证设置”粘贴 wps_sid"
            )
            ui_theme.apply_tone(self.cloud_status_label, "err", small=True)

    def open_wps_settings(self):
        dialog = WpsCredentialDialog(self.wps_store, self)
        dialog.credentials_changed.connect(self._on_credentials_changed)
        dialog.exec()

    def _on_credentials_changed(self):
        self._update_cloud_status()
        if self.data_source == "wps_cloud":
            configured = self.wps_store.is_configured()
            self.cloud_file_edit.setEnabled(configured)
            self.cloud_browse_btn.setEnabled(configured)
            self.cloud_read_btn.setEnabled(configured)

    def read_cloud_file(self):
        if self.excel_worker and self.excel_worker.isRunning():
            self.log("云文档正在读取，请稍候...")
            return
        raw = self.cloud_file_edit.text().strip()
        try:
            file_token = parse_file_input(raw)
        except WpsCloudError as exc:
            QMessageBox.warning(self, "文档 ID 无效", str(exc))
            return
        # 直接粘贴 ID 时文件名未知，清空旧文件名
        if raw == file_token:
            self.cloud_file_name = ""
        self.pending_config = None
        self._load_cloud_data(file_token, self.cloud_file_name)

    def _load_cloud_data(self, file_token, file_name="", sheet_name=None,
                         silent=False):
        if self.excel_worker and self.excel_worker.isRunning():
            self.log("文件正在读取，已忽略重复请求")
            return False
        if not self.wps_store.is_configured():
            self.log("✗ 云文档读取失败：未配置金山登录凭证")
            if not silent:
                QMessageBox.warning(
                    self, "未配置凭证",
                    "请先点击“Cookie 凭证设置”粘贴浏览器里的 wps_sid",
                )
            return False

        self.cloud_file_id = file_token
        self.log(f"开始读取金山云文档: {file_name or file_token}")
        self._set_excel_loading(True)

        worker = CloudExcelReadWorker(file_token, file_name, sheet_name)
        self.excel_worker = worker
        worker.signals.result.connect(
            lambda result, current=worker: self.on_excel_read_result(current, result)
        )
        worker.signals.error.connect(
            lambda error, current=worker: self.on_excel_read_error(current, error)
        )
        worker.signals.log.connect(self.log)
        worker.finished.connect(
            lambda current=worker: self.on_excel_read_finished(current)
        )
        worker.start()
        return True

    def browse_cloud_files(self):
        if not self.wps_store.is_configured():
            QMessageBox.warning(
                self, "未配置凭证",
                "请先点击“Cookie 凭证设置”粘贴浏览器里的 wps_sid",
            )
            return
        if self.excel_worker and self.excel_worker.isRunning():
            self.log("请等待当前读取完成")
            return
        self.log("正在获取云文档列表…")
        self.cloud_browse_btn.setEnabled(False)
        worker = WpsFileListWorker(self.wps_store)
        self._cloud_list_worker = worker
        worker.signals.result.connect(self.on_cloud_list_result)
        worker.signals.error.connect(self.on_cloud_list_error)
        worker.signals.log.connect(self.log)
        worker.finished.connect(worker.deleteLater)
        worker.start()

    def on_cloud_list_result(self, result):
        self.cloud_browse_btn.setEnabled(True)
        files = result.get("files") or []
        if not files:
            QMessageBox.information(
                self, "云文档列表",
                "未获取到在线表格文件（账号下需要存在 xlsx/xls/et 在线表格）",
            )
            return
        dialog = CloudFilePickerDialog(files, self)
        if dialog.exec() == QDialog.DialogCode.Accepted and dialog.selected:
            name, file_id, group_id = dialog.selected
            token = f"{group_id}:{file_id}" if group_id else file_id
            self.cloud_file_edit.setText(token)
            self.cloud_file_id = token
            self.cloud_file_name = name
            self.pending_config = None
            self._load_cloud_data(token, name)

    def on_cloud_list_error(self, error):
        self.cloud_browse_btn.setEnabled(True)
        self.log(f"✗ 获取云文档列表失败: {error}")
        QMessageBox.warning(self, "获取列表失败", error)

    def on_excel_read_result(self, worker, result):
        if worker is not self.excel_worker:
            return

        self.sheet_names = result['sheet_names']
        self.current_sheet = result['current_sheet']
        self.table_data = result['data']
        # 表头行：加载配置时用配置中的行号；手动切换 Sheet/重新读取时保留用户选择
        pending_hr = getattr(self, "_current_header_row", 1)
        if self.pending_config:
            try:
                pending_hr = int(
                    self.pending_config["profile"]["excel"].get("header_row", 1)
                )
            except (KeyError, TypeError, ValueError):
                pending_hr = 1
        self._apply_header_row(pending_hr)
        self.current_excel_path = worker.file_path

        if result.get("source") == "wps_cloud":
            self.data_source = "wps_cloud"
            self.cloud_file_id = result.get("cloud_file_id", self.cloud_file_id)
            self.cloud_file_name = result.get(
                "cloud_file_name", self.cloud_file_name
            )
            # 全部 sheet 留在内存，切 sheet 不重新下载
            self._cloud_sheets_cache = result.get("all_sheets_data") or {}
            display_name = self.cloud_file_name or self.cloud_file_id
            self.current_file_label.setText(f"☁ 云文档: {display_name}")
        else:
            self.data_source = "local"
            self._cloud_sheets_cache = {}
            self.current_file_label.setText(
                f"当前文件: {os.path.basename(self.current_excel_path)}"
            )
        self.processor = None
        self.wechat_mapping = {}
        self.persons_list.clear()
        self.preview_text.clear()
        self.send_btn.setEnabled(False)
        self.start_send_btn.setEnabled(False)
        self.last_failed_tasks = []
        self.retry_send_btn.setEnabled(False)
        self.clear_filter_conditions()

        self.sheet_combo.blockSignals(True)
        try:
            self.sheet_combo.clear()
            self.sheet_combo.addItems(self.sheet_names)
            self.sheet_combo.setCurrentText(self.current_sheet)
        finally:
            self.sheet_combo.blockSignals(False)

        # 区域截图工作表候选：默认「（当前数据表）」，其余为本工作簿的 sheet
        prev_region_sheet = self.region_sheet_combo.currentData() or ""
        self.region_sheet_combo.blockSignals(True)
        try:
            self.region_sheet_combo.clear()
            self.region_sheet_combo.addItem("（当前数据表）", "")
            for name in self.sheet_names:
                self.region_sheet_combo.addItem(name, name)
            idx = self.region_sheet_combo.findData(prev_region_sheet)
            self.region_sheet_combo.setCurrentIndex(idx if idx >= 0 else 0)
        finally:
            self.region_sheet_combo.blockSignals(False)
        # 新文件加载：清空区域工作表缓存（本地文件按需读取）
        self._region_sheet_cache = {}

        self._update_column_combos()
        self._loading_profile = True
        try:
            applied_profile = self._apply_pending_config(worker)
        finally:
            self._loading_profile = False
        if not applied_profile:
            if self.data_source == "wps_cloud":
                self.log("云文档读取完成（临时文件已自动清理）！请选择Sheet和列，然后点击'加载数据'")
            else:
                self.log("Excel文件读取完成！请选择Sheet和列，然后点击'加载数据'")
    
    def on_excel_read_error(self, worker, error):
        if worker is not self.excel_worker:
            return

        if self.current_sheet:
            self.sheet_combo.blockSignals(True)
            self.sheet_combo.setCurrentText(self.current_sheet)
            self.sheet_combo.blockSignals(False)
        silent = bool(
            self.pending_config and self.pending_config.get("silent"))
        if silent:
            # 网页触发的加载：不弹模态框，只写日志
            self.pending_config = None
            self.log(f"✗ 配置加载失败：读取表格出错: {error}")
            return
        QMessageBox.warning(self, "读取失败", error)
    
    def on_excel_read_finished(self, worker):
        if worker is self.excel_worker:
            self.excel_worker = None
            self._set_excel_loading(False)
        worker.deleteLater()
    
    def on_sheet_changed(self, index):
        if index < 0 or not self.current_excel_path:
            return
        sheet_name = self.sheet_combo.itemText(index)

        # 云文档：全部 sheet 已在内存，直接切换，不重新下载
        if self.data_source == "wps_cloud":
            values = self._cloud_sheets_cache.get(sheet_name)
            if values is None:
                self.log(f"云文档缓存中没有 Sheet: {sheet_name}，请点“重新读取”")
                return
            self.log(f"--- 切换到云文档Sheet: {sheet_name}（内存缓存）---")
            self._switch_sheet_in_memory(sheet_name, values)
            return

        self.log(f"--- 切换到Sheet: {sheet_name} ---")

        if self.excel_worker and self.excel_worker.isRunning():
            self.log("Excel文件正在读取，请稍候再切换Sheet")
            return

        self._load_excel_data(self.current_excel_path, sheet_name)

    def _switch_sheet_in_memory(self, sheet_name, values):
        """云文档切 Sheet：复用已下载到内存的数据（临时文件已删除）。"""
        self.current_sheet = sheet_name
        self.table_data = values
        self.headers = TableProcessor.derive_headers(values[0])
        self._apply_header_row(self._current_header_row)
        self.processor = None
        self.wechat_mapping = {}
        self.persons_list.clear()
        self.preview_text.clear()
        self.send_btn.setEnabled(False)
        self.start_send_btn.setEnabled(False)
        self.last_failed_tasks = []
        self.retry_send_btn.setEnabled(False)
        self.clear_filter_conditions()
        self._update_column_combos()

    def _apply_header_row(self, hr):
        """按表头行号(1-based)设置 spin 并据该行重建 self.headers（静默，不重置选择）。"""
        data = self.table_data or []
        if not data:
            return
        try:
            hr = int(hr)
        except (TypeError, ValueError):
            hr = 1
        hr = max(1, min(hr, len(data)))
        self.header_row_spin.blockSignals(True)
        try:
            self.header_row_spin.setMaximum(max(1, len(data)))
            self.header_row_spin.setValue(hr)
        finally:
            self.header_row_spin.blockSignals(False)
        self.headers = TableProcessor.derive_headers(data[hr - 1])
        self._current_header_row = hr

    def on_header_row_changed(self, hr):
        """用户手动改表头行：列结构随之变化，重置列选择与已加载数据。"""
        if not self.table_data:
            return
        if self.excel_worker and self.excel_worker.isRunning():
            return
        # 发送进行中改动表头行会导致进行中的任务数据错乱，直接回退
        if self.worker and self.worker.isRunning():
            QMessageBox.warning(self, "警告", "发送进行中不能修改表头行")
            self.header_row_spin.blockSignals(True)
            self.header_row_spin.setValue(getattr(self, "_current_header_row", 1))
            self.header_row_spin.blockSignals(False)
            return

        hr = max(1, min(int(hr), len(self.table_data)))
        if hr != self.header_row_spin.value():
            self.header_row_spin.blockSignals(True)
            self.header_row_spin.setValue(hr)
            self.header_row_spin.blockSignals(False)
        self.headers = TableProcessor.derive_headers(self.table_data[hr - 1])
        self._current_header_row = hr

        self._update_column_combos()
        self.processor = None
        self.wechat_mapping = {}
        self.persons_list.clear()
        self.preview_text.clear()
        self.send_btn.setEnabled(False)
        self.start_send_btn.setEnabled(False)
        self.last_failed_tasks = []
        self.retry_send_btn.setEnabled(False)
        self.clear_filter_conditions()
        self.log(f"表头行已切换为第 {hr} 行，请重新选择列并点击“加载数据”")

    def _update_column_combos(self):
        self.name_column_combo.clear()
        self.name_column_combo.addItems(self.headers)
        
        self.wechat_column_combo.clear()
        self.wechat_column_combo.addItems([""] + self.headers)
        
        self.selected_columns = []
        self._update_selected_columns_label()
    
    def load_data(self):
        name_column = self.name_column_combo.currentText()
        extract_columns = self.selected_columns
        wechat_column = self.wechat_column_combo.currentText() if self.wechat_column_combo.currentIndex() > 0 else ""
        
        if not name_column:
            QMessageBox.warning(self, "警告", "请选择人名所在列")
            return
        
        if not extract_columns:
            QMessageBox.warning(self, "警告", "请至少选择一列要提取的数据")
            return
        
        self.processor = TableProcessor(
            self.table_data,
            header_row=self.header_row_spin.value(),
        )
        # 读取表格结构异常行检测：仅日志提示，不拦截任何数据
        try:
            anomalies = self.processor.detect_anomalous_name_rows(name_column)
            if anomalies:
                log_list = "；".join(f"第{r}行(值: {v})" for r, v in anomalies[:20])
                if len(anomalies) > 20:
                    log_list += f"；…共 {len(anomalies)} 行"
                self.log(f"⚠ 读取表格发现 {len(anomalies)} 行人名列类型异常，请核对：{log_list}")
            else:
                self.log(f"读取表格校验通过：人名列「{name_column}」无类型异常行")
        except Exception as e:
            self.log(f"⚠ 读取表格异常行检测失败: {e}")
        self.refresh_persons_list()
        
        if wechat_column:
            try:
                self.wechat_mapping = self.processor.get_person_to_wechat_mapping(name_column, wechat_column)
                self.log(f"已建立 {len(self.wechat_mapping)} 个微信映射")
            except Exception as e:
                self.log(f"⚠ 建立微信映射失败: {e}")
        
        self.log(f"数据加载完成！找到 {self.persons_list.count()} 个人")
        # 自动折叠左侧配置区，让人员列表和发送区更宽敞
        self._collapse_groups(self.config_group, self.url_group, self.filter_group)
        # 自动展开人员列表/数据预览/发送进度/发送控制。
        # 无论手动点“加载数据”还是加载配置后自动调用，都收敛到这一个入口，
        # 保证两条路径加载后的视图状态一致。
        for g in getattr(self, "_load_expand_groups", []):
            if g is not None and g.is_collapsed():
                g.set_collapsed(False)

    def log(self, message):
        # 日志统一走 MainWindow 注入的全局日志坞（单一入口，不会重复显示）
        if getattr(self, "_log_sink", None) is not None:
            try:
                self._log_sink(message)
            except Exception:
                pass
            return
        if self.log_text is None:
            return
        _append_log_rich(self.log_text, message)
        self.log_text.verticalScrollBar().setValue(self.log_text.verticalScrollBar().maximum())
        
        # 用 QTextDocument 原生上限做裁剪，CPU 比手动逐块删除更低
        if not hasattr(self, "_log_max_lines_applied"):
            self.log_text.document().setMaximumBlockCount(1200)
            self._log_max_lines_applied = True

    def _get_region_grid(self, sheet_name):
        """取「指定区域截图」所用的整表网格。

        sheet_name 为空（或等于当前数据表）→ 直接用已加载的 table_data；
        指定其他工作表时：云文档走内存里的全部 sheet 缓存，本地文件从源文件
        按需读取一次并缓存（同一文件同一 sheet 不重复解析）。
        """
        if not sheet_name or sheet_name == (self.current_sheet or ""):
            return self.table_data or []

        if self.data_source == "wps_cloud":
            values = (self._cloud_sheets_cache or {}).get(sheet_name)
            if not values:
                self.log(f"⚠ 云文档缓存中没有工作表 {sheet_name}，区域截图改用当前数据表")
                return self.table_data or []
            self.log(f"区域截图工作表: {sheet_name}（云文档内存缓存）")
            return values

        cache_key = (self.current_excel_path, sheet_name)
        cache = getattr(self, "_region_sheet_cache", None)
        if cache is None:
            cache = {}
            self._region_sheet_cache = cache
        if cache_key in cache:
            return cache[cache_key]

        path = self.current_excel_path
        if not path or not os.path.isfile(path):
            self.log(f"⚠ 源文件不存在，区域截图改用当前数据表: {path}")
            return self.table_data or []
        try:
            from modules.wps_cloud import read_one_sheet
            t0 = time.time()
            values = read_one_sheet(path, sheet_name, log_fn=self.log) or []
            cache[cache_key] = values
            self.log(
                f"区域截图工作表: {sheet_name}（本地文件读取，{time.time() - t0:.1f}秒）"
            )
            return values
        except Exception as exc:
            self.log(f"⚠ 读取区域截图工作表 {sheet_name} 失败，改用当前数据表: {exc}")
            return self.table_data or []

    def _region_render_spec(self, sheet_name, region_range):
        """「指定区域截图」的原表样式渲染规格（供发送线程懒渲染）。

        本地文件给路径 + 修改时间（缓存失效用）；云文档给文件 ID，由发送线程
        下载临时 xlsx 后渲染（此时传 sheet + 区域）。不可用时返回 None，
        发送侧回退到旧的重绘表格逻辑。
        """
        sheet = (sheet_name or self.current_sheet or "").strip()
        if self.data_source == "wps_cloud":
            if not self.cloud_file_id:
                return None
            return {
                "cloud_file_id": self.cloud_file_id,
                "sheet": sheet,
                "range": region_range or "",
            }
        path = getattr(self, "current_excel_path", None)
        if not path or not os.path.isfile(path):
            return None
        try:
            mtime = os.path.getmtime(path)
        except OSError:
            mtime = 0
        return {
            "source_path": path,
            "sheet": sheet,
            "range": region_range or "",
            "mtime": mtime,
        }

    def web_run_profile(self, config_path, trigger_auto_send=True, silent=True):
        """网页触发执行电脑端「数据发送 → 最近配置」里保存的配置。

        trigger_auto_send=True：按配置立即发送（即使配置里的「加载后自动发送」
        未勾选，也强制触发一次）；False：只载入到界面供编辑，不发送。
        全程不弹模态框，失败原因写入运行日志。
        """
        path = os.path.abspath(str(config_path or ""))
        if not path or not os.path.isfile(path):
            return {"ok": False, "error": "配置文件不存在或已被移动"}
        if self.worker is not None:
            try:
                if self.worker.isRunning():
                    return {"ok": False, "error": "busy",
                            "message": "电脑端正在发送，请稍后再试"}
            except Exception:
                pass
        mw = self.window()
        if mw is not None and hasattr(mw, "_is_other_send_running"):
            try:
                if mw._is_other_send_running(exclude=self.worker):
                    return {"ok": False, "error": "busy",
                            "message": "微信正在执行其他发送任务，请稍后再试"}
            except Exception:
                pass
        if self.excel_worker and self.excel_worker.isRunning():
            return {"ok": False, "error": "busy",
                    "message": "表格正在读取，请稍后再试"}
        ok = self._load_config_file(
            path,
            trigger_auto_send=bool(trigger_auto_send),
            force_auto_send=bool(trigger_auto_send),
            silent=bool(silent),
        )
        if not ok:
            return {"ok": False, "error": "加载配置失败，请查看运行日志"}
        return {
            "ok": True,
            "message": ("正在加载配置并发送" if trigger_auto_send
                        else "已载入配置（编辑模式，未发送）"),
        }

    def web_send(self, opts, grid, file_path):
        """网页端手动发送入口（只在主线程调用）。

        用网页上传/预览得到的二维数据直接装配发送状态，复用桌面端同一套
        ``send_data(auto=True)`` 流程（映射、接收人、区域截图、附件、@、通道、
        并发互斥全部一致），不弹任何模态框。返回 dict：
        ``{"ok":True,"worker":...,"total":N}`` 或 ``{"ok":False,"error":...}``。
        """
        # 并发守卫：与桌面手动发送 / 定时任务共用微信单例
        if self.worker is not None:
            try:
                if self.worker.isRunning():
                    return {"ok": False, "error": "busy",
                            "message": "电脑端正在发送，请稍后再试"}
            except Exception:
                pass
        mw = self.window()
        if mw is not None and hasattr(mw, "_is_other_send_running"):
            try:
                if mw._is_other_send_running(exclude=self.worker):
                    return {"ok": False, "error": "busy",
                            "message": "微信正在执行其他发送任务，请稍后再试"}
            except Exception:
                pass
        if not grid:
            return {"ok": False, "error": "表格内容为空"}

        try:
            header_row = int(opts.get("header_row", 1) or 1)
        except (TypeError, ValueError):
            header_row = 1

        self._loading_profile = True
        try:
            # 数据源状态（区域截图按本地临时文件渲染原表样式）
            self.current_excel_path = file_path
            self.data_source = "local"
            self.cloud_file_id = ""
            self.current_sheet = str(opts.get("sheet", "") or "")
            self.table_data = grid
            self._apply_header_row(header_row)
            # 按新表头重建列下拉（否则开始发送时人名下拉还停留在旧表头）
            self._update_column_combos()
            headers = list(self.headers or [])
            name_column = str(opts.get("name_column", "") or "").strip()
            if not name_column or name_column not in headers:
                name_column = headers[0] if headers else ""
            extract_columns = [
                str(c) for c in (opts.get("extract_columns") or [])
                if str(c) in headers
            ]
            if not extract_columns:
                extract_columns = [h for h in headers if h]

            self.name_column_combo.blockSignals(True)
            try:
                idx = self.name_column_combo.findText(name_column)
                if idx < 0 and headers:
                    idx = 0
                if idx >= 0:
                    self.name_column_combo.setCurrentIndex(idx)
            finally:
                self.name_column_combo.blockSignals(False)

            self.selected_columns = list(extract_columns)
            self._update_selected_columns_label()
            self.filter_conditions = []
            self.wechat_mapping = {}
            self.wechat_edit.setText("")
            self.processor = TableProcessor(
                self.table_data, header_row=max(1, header_row))
            self.refresh_persons_list()

            # 按网页勾选的人员选中；未勾选则全选
            wanted = [str(n) for n in (opts.get("recipients") or []) if str(n)]
            wanted_set = set(wanted)
            self.persons_list.clearSelection()
            selected_count = 0
            missing = []
            for i in range(self.persons_list.count()):
                item = self.persons_list.item(i)
                text = item.text()
                if wanted_set and text not in wanted_set:
                    continue
                item.setSelected(True)
                selected_count += 1
            if wanted_set:
                available = {self.persons_list.item(i).text()
                             for i in range(self.persons_list.count())}
                missing = [n for n in wanted if n not in available]
            if selected_count == 0:
                return {"ok": False, "error": "没有匹配的接收人",
                        "message": "没有匹配的接收人，请检查人名所在列"}
            if missing:
                self.log(f"网页发送：以下人员不在当前筛选结果中，已跳过: {', '.join(missing)}")

            # 发送内容与参数
            send_order = [str(k) for k in (opts.get("send_order") or [])]
            if not send_order:
                send_order = ["text", "image"]
            self._set_send_order(send_order)

            custom_msg = str(opts.get("custom_msg", "") or "").strip()
            self.custom_msg_checkbox.setChecked(bool(custom_msg))
            self.custom_msg_edit.setPlainText(custom_msg)

            region = opts.get("region") or {}
            region_range = str(region.get("range", "") or "").strip()
            region_sheet = str(region.get("sheet", "") or "").strip()
            self.region_range_edit.setText(region_range)
            ridx = self.region_sheet_combo.findData(region_sheet)
            self.region_sheet_combo.setCurrentIndex(ridx if ridx >= 0 else 0)

            attachment_path = str(opts.get("attachment_path", "") or "")
            self.attachment_edit.setText(attachment_path)

            at = opts.get("at") or {}
            at_enabled = bool(at.get("enabled", False))
            self.at_checkbox.setChecked(at_enabled)
            self.at_members_edit.setText(str(at.get("members", "") or ""))
            self.at_all_check.setChecked(bool(at.get("all", False)) and at_enabled)
            midx = self.at_mode_combo.findData(
                str(at.get("attach", "text") or "text"))
            self.at_mode_combo.setCurrentIndex(midx if midx >= 0 else 0)

            self.agent_api_check.setChecked(
                str(opts.get("channel", "desktop")) == "agent")
            try:
                self.send_interval_spin.setValue(
                    float(opts.get("send_interval", 0.5)))
                self.chat_delay_spin.setValue(
                    float(opts.get("chat_delay", 0.3)))
            except (TypeError, ValueError):
                pass
        except Exception as exc:
            logger.exception("网页发送参数装配失败")
            return {"ok": False, "error": f"参数错误：{exc}"}
        finally:
            self._loading_profile = False

        # 复用桌面发送流程（auto=True：不弹确认/结果模态框）
        before = self.worker
        self.send_data(auto=True)
        worker = self.worker
        if worker is None or worker is before:
            return {"ok": False, "error": "发送任务未能启动",
                    "message": "发送任务未能启动"}
        try:
            total = len(getattr(worker, "tasks", []) or [])
        except Exception:
            total = 0
        return {"ok": True, "worker": worker, "total": total}

    def send_data(self, auto=False):
        # 并发守卫：手动发送/重试/auto_send 共用同一个微信单例，
        # 两个 worker 同时跑会争抢微信窗口、把消息发错对象。
        if self.worker is not None:
            try:
                busy = self.worker.isRunning()
            except Exception:
                busy = False
            if busy:
                if auto:
                    self.log("⚡ 自动发送：已有发送任务进行中，本次跳过（避免并发操作微信）")
                else:
                    QMessageBox.information(self, "提示", "已有发送任务进行中，请等待完成")
                return
        selected_items = self.persons_list.selectedItems()
        if not selected_items:
            if auto:
                self.log("自动发送：筛选结果为空，未发送")
                return
            QMessageBox.warning(self, "警告", "请选择要发送的人员")
            return
        
        extract_columns = self.selected_columns
        if not extract_columns:
            if auto:
                self.log("自动发送：未选择要提取的数据列，本次未发送")
                return
            QMessageBox.warning(self, "警告", "请至少选择一列要提取的数据")
            return
        
        name_column = self.name_column_combo.currentText()
        
        custom_msg = ""
        if self.custom_msg_checkbox.isChecked():
            custom_msg = self.custom_msg_edit.toPlainText().strip()
        send_order = self._get_send_order()
        attachment_path = self.attachment_edit.text().strip()
        region_range = self.region_range_edit.text().strip()
        region_sheet = str(self.region_sheet_combo.currentData() or "").strip()
        # 群聊 @（随本配置/当前 UI）：成员名单按 / ; 、 ， , 拆分；@所有人 单独勾选
        at_enabled = bool(self.at_checkbox.isChecked())
        at_members = (
            self._split_rm_values(self.at_members_edit.text()) if at_enabled else []
        )
        at_all = bool(self.at_all_check.isChecked()) and at_enabled
        at_attach = str(self.at_mode_combo.currentData() or "text")

        # 指定区域截图：按源表「原始样式」（合并单元格/底色/字体/数字格式）渲染，
        # 而不是把数据重新排一遍版。本地文件直接给路径，云文档给文件 ID（发送线程
        # 里下载临时文件再渲染，避免卡界面）；渲染失败自动回退旧的重绘逻辑。
        # 区域图可指定另一个工作表（region_sheet），与提取数据的工作表无关。
        region_data = None
        if "region" in send_order:
            try:
                from modules.monitor_engine import region_table_data
                grid = self._get_region_grid(region_sheet)
                region_data = region_table_data(grid, region_range)
            except Exception as exc:
                self.log(f"⚠ 指定区域截图解析失败: {exc}")
                region_data = None
            if region_data:
                spec = self._region_render_spec(region_sheet, region_range)
                if spec:
                    region_data["render"] = spec
                self.log(
                    f"指定区域截图: {region_sheet or self.current_sheet or '当前数据表'}"
                    f" / {region_range or '整表已用区域'}，"
                    f"共 {len(region_data['rows'])} 行 / "
                    f"{len(region_data['headers'])} 列"
                    f"{'（按原表样式渲染）' if spec else '（样式渲染不可用，改用重绘）'}"
                )
            else:
                self.log("⚠ 指定区域截图无有效内容，本次不发送区域图")

        # 至少要勾选一种实际会发送的内容
        effective_order = [k for k in send_order if not (
            (k == "custom" and not custom_msg)
            or (k == "attachment" and not attachment_path)
            or (k == "region" and not region_data)
        )]
        if not effective_order:
            if auto:
                self.log("自动发送：没有勾选任何实际可发送的内容，本次未发送")
                return
            QMessageBox.warning(self, "警告", "请至少勾选一种要发送的内容（表格文字/表格图片/指定区域截图/自定义消息/附加文件）")
            return
        
        tasks = []
        missing_wechat = []

        # 联系人映射：统一解析（优先 UI 面板，面板缺失时从当前/最近配置恢复）
        (_enabled, value_to_recipients, default_recipient, mapping_file,
         _from_ui) = self._resolve_mapping_for_send()
        mapping_enabled = _enabled
        # 未启用但已有映射条目/关联文件时醒目标志提醒，
        # 避免用户以为映射已生效（需勾选「启用联系人映射」）
        if not mapping_enabled and (
            value_to_recipients or mapping_file
        ):
            self.log(
                "⚠️ 检测到联系人映射条目/关联文件，但「启用联系人映射」未勾选，"
                "本次发送未应用映射，将按默认接收人逻辑发送（如需映射请勾选该开关）"
            )
        # 关联了映射表文件 → 发送前自动读取最新内容，
        # 用户改了文件不用手动"导入表格"
        if mapping_enabled:
            if mapping_file and os.path.isfile(mapping_file):
                try:
                    from modules.profile_runner import _load_mappings_from_file
                    fresh = _load_mappings_from_file(mapping_file, self.log)
                    if fresh:
                        fresh_map = {
                            m["source_value"]: list(m["recipients"])
                            for m in fresh
                        }
                        # 覆盖式合并：文件覆盖同名 key，UI 中有而文件没有的保留
                        value_to_recipients.update(fresh_map)
                        self.log(
                            f"已从关联文件自动加载 {len(fresh_map)} 条映射: {mapping_file}"
                        )
                except Exception as exc:
                    self.log(f"⚠ 自动读取映射表失败，使用 UI 当前数据: {exc}")

        for item in selected_items:
            name = item.text()
            table_data = self.processor.get_person_table_data(
                name,
                name_column,
                extract_columns,
                self.filter_conditions
            )

            if not table_data:
                self.log(f"未找到 {name} 的数据，跳过")
                continue
            person_data = self.processor.format_table_data(table_data)

            # 接收人解析：映射优先 → 兜底 → 原"筛选列"逻辑
            fallback = (
                self.wechat_mapping.get(name, "")
                or self.wechat_edit.text().strip()
                or name
            )
            recipients_list = self._resolve_recipients_for_person(
                name, value_to_recipients, default_recipient,
                mapping_enabled, fallback,
            )
            if not recipients_list:
                # 全部兜底失败（仅当映射启用但未命中且无 fallback 时可能）
                missing_wechat.append(name)
                continue

            # 命中映射时明确提示"谁 → 映射给谁发送"，便于核对哪个名字被替换
            if mapping_enabled and name in value_to_recipients and len(recipients_list) > 0:
                self.log(f"◈ {name} → 映射给 {', '.join(recipients_list)} 发送")
            elif name != recipients_list[0]:
                self.log(f"◈ {name} → 发送给 {', '.join(recipients_list)}")

            for recipient in recipients_list:
                tasks.append({
                    "name": name,
                    "person_data": person_data,
                    "table_data": table_data,
                    "recipient": recipient,
                    "custom_msg": custom_msg,
                    # 指定区域截图的图片数据（{headers, rows}，对每人相同；未勾选为 None）
                    "region_data": region_data,
                    # 群聊 @（随本条任务走，仅在每个接收人的首条消息上生效）
                    "at_members": list(at_members),
                    "at_all": at_all,
                    "at_attach": at_attach,
                })
        
        if missing_wechat:
            if auto:
                self.log(
                    f"自动发送：以下人员缺少微信接收人，已跳过: {', '.join(missing_wechat)}")
            else:
                QMessageBox.warning(self, "警告", f"以下人员缺少微信接收人，已跳过:\n{', '.join(missing_wechat)}")
        
        if not tasks:
            if auto:
                self.log("自动发送：没有可发送的任务，本次未发送")
                return
            QMessageBox.warning(self, "警告", "没有可发送的任务")
            return
        
        max_display = 20
        confirm_text = f"即将向以下 {len(tasks)} 人发送消息:\n\n"
        for i, task in enumerate(tasks):
            if i >= max_display:
                confirm_text += f"  • ... 还有 {len(tasks) - max_display} 人\n"
                break
            confirm_text += f"  • {task['name']} → {task['recipient']}\n"
        confirm_text += f"\n发送间隔: {self.send_interval_spin.value()}秒"
        _order_label = {"text": "表格文字", "image": "表格图片", "region": "指定区域截图",
                        "custom": "自定义消息", "attachment": "附加文件"}
        confirm_text += "\n发送顺序: " + " → ".join(_order_label.get(k, k) for k in effective_order)
        if custom_msg:
            confirm_text += f"\n包含自定义消息: {custom_msg[:30]}..." if len(custom_msg) > 30 else f"\n包含自定义消息: {custom_msg}"
        if at_members or at_all:
            at_tip = "、".join(list(at_members) + (["所有人"] if at_all else []))
            at_stage = "文字消息" if at_attach == "text" else "首条消息"
            confirm_text += f"\n群聊{at_stage}将 @: {at_tip}"
        if self.agent_api_check.isChecked():
            confirm_text += "\n发送通道: Agent WeChat API（不操作微信窗口）"
        
        if auto:
            # 加载配置后自动发送：已按配置全选，跳过人工确认直接发送
            self.log(f"⚡ 自动发送：已全选筛选出的 {len(tasks)} 人，开始发送")
        else:
            reply = QMessageBox.question(
                self, "确认发送", confirm_text,
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No
            )

            if reply != QMessageBox.StandardButton.Yes:
                self.log("用户取消发送")
                return
        
        self.send_btn.setEnabled(False)
        self.start_send_btn.setEnabled(False)
        self.pause_send_btn.setEnabled(True)
        self.stop_send_btn.setEnabled(True)
        self.progress_bar.setValue(0)
        self.progress_bar.setRange(0, len(tasks))
        self.progress_label.setText("正在发送...")
        self.last_send_order = list(send_order)
        self.last_send_agent_api = bool(self.agent_api_check.isChecked())

        worker = SendWorker(
            tasks=tasks,
            send_interval=self.send_interval_spin.value(),
            chat_delay=self.chat_delay_spin.value(),
            send_order=list(send_order),
            minimize_after=self.minimize_check.isChecked(),
            attachment=self.attachment_edit.text().strip(),
            agent_api=self.agent_api_check.isChecked(),
        )
        self.worker = worker
        # 记录本轮是否为自动发送（加载配置后无人值守）：完成后不弹模态确认框
        self._current_send_auto = bool(auto)
        if self.worker_created_cb:
            try:
                self.worker_created_cb(worker)
            except Exception:
                pass
        worker.signals.result.connect(self.on_send_result)
        worker.signals.error.connect(self.on_send_error)
        worker.signals.log.connect(self.log)
        worker.signals.progress.connect(self.on_send_progress)
        worker.finished.connect(
            lambda current=worker: self.on_send_finished(current)
        )
        worker.start()
        # 自动切换视图：只保留发送控制+发送进度，其他面板收起
        self._enter_sending_view()

    def pause_send(self):
        if self.worker and self.worker.isRunning():
            if self.worker.is_paused():
                self.worker.set_paused(False)
                self.pause_send_btn.setText("⏸ 暂停")
                self.log("▶ 继续发送")
            else:
                self.worker.set_paused(True)
                self.pause_send_btn.setText("▶ 继续")
                self.log("⏸ 发送已暂停")
    
    def stop_send(self):
        if self.worker and self.worker.isRunning():
            self.worker.set_stopped(True)
            self.worker.set_paused(False)
            self.log("⏹ 正在停止发送，当前操作结束后将清理临时图片...")

    def retry_send(self):
        if self.worker and self.worker.isRunning():
            self.log("发送线程仍在结束，请稍候再重试")
            return

        if not hasattr(self, 'last_failed_tasks') or not self.last_failed_tasks:
            QMessageBox.warning(self, "警告", "没有可重试的任务")
            return
        
        failed_tasks = self.last_failed_tasks
        self.log(f"🔄 开始重试发送，共 {len(failed_tasks)} 个失败任务")
        
        self.send_btn.setEnabled(False)
        self.start_send_btn.setEnabled(False)
        self.retry_send_btn.setEnabled(False)
        self.pause_send_btn.setEnabled(True)
        self.stop_send_btn.setEnabled(True)
        self.progress_bar.setValue(0)
        self.progress_bar.setRange(0, len(failed_tasks))
        self.progress_label.setText("正在重试发送...")
        
        worker = SendWorker(
            tasks=failed_tasks,
            send_interval=self.send_interval_spin.value(),
            chat_delay=self.chat_delay_spin.value(),
            send_order=list(getattr(self, 'last_send_order', ['text'])),
            minimize_after=self.minimize_check.isChecked(),
            attachment=self.attachment_edit.text().strip(),
            agent_api=bool(getattr(self, "last_send_agent_api", False)),
            # 手动重试必须重新搜索：上次失败可能是窗口被遮挡/最小化/搜索浮层
            # 卡住，不能沿用"最近 120 秒找不到"的负缓存（否则连搜索框都不激活）
            retry_mode=True
        )
        self.worker = worker
        # 重试均为用户手动操作，完成后正常弹确认框
        self._current_send_auto = False
        if self.worker_created_cb:
            try:
                self.worker_created_cb(worker)
            except Exception:
                pass
        worker.signals.result.connect(self.on_send_result)
        worker.signals.error.connect(self.on_send_error)
        worker.signals.log.connect(self.log)
        worker.signals.progress.connect(self.on_send_progress)
        worker.finished.connect(
            lambda current=worker: self.on_send_finished(current)
        )
        worker.start()
        self._enter_sending_view()

    def on_send_finished(self, worker):
        if worker is self.worker:
            self.worker = None
            self.send_btn.setEnabled(True)
            self.start_send_btn.setEnabled(True)
            self.pause_send_btn.setEnabled(False)
            self.stop_send_btn.setEnabled(False)
            self.pause_send_btn.setText("⏸ 暂停")
        worker.deleteLater()

    def on_send_progress(self, current, total):
        # 进度信号为 (当前人数, 总人数)；进度条范围在发送开始时已按总人数设置
        total = max(1, int(total))
        current = max(0, min(int(current), total))
        self.progress_bar.setValue(current)
        pct = int(current * 100 / total)
        self.progress_label.setText(f"发送进度: {current}/{total} ({pct}%)")

    def _on_minimize_preference_changed(self, checked):
        """持久化“手动发送后最小化微信”，并同步全局设置页的内存副本。"""
        try:
            settings = self.config_manager.load_global_settings()
            settings["manual_minimize_wechat"] = bool(checked)
            self.config_manager.save_global_settings(settings)
            settings_page = getattr(self.window(), "global_settings_tab", None)
            if settings_page is not None:
                settings_page.settings["manual_minimize_wechat"] = bool(checked)
        except Exception as exc:
            logger.warning("保存手动发送后最小化微信偏好失败: %s", exc)

    def on_send_result(self, result):
        success_count, failed_count, total_count, failed_tasks = result
        self.last_failed_tasks = failed_tasks
        mw = self.window()

        # 自动发送（加载配置后无人值守）：不弹模态确认框，否则弹窗无人关闭，
        # 窗口标题/任务栏会一直定格在发送态。改用 Toast 通知 + 日志，并立即收尾。
        if getattr(self, "_current_send_auto", False):
            tip = f"自动发送完成：成功 {success_count}，失败 {failed_count}，总计 {total_count}"
            self.log(f"⚡ {tip}")
            try:
                ToastNotification.finish_progress(
                    getattr(self.worker, "progress_toast", None),
                    "表格自动发送", tip,
                    success=(failed_count == 0),
                    duration=8000, parent=mw)
            except Exception:
                pass
            # 无条件复位门闩并恢复标题/任务栏（失败时内部红色停留 4 秒）
            if self.progress_dismissed_cb:
                self.progress_dismissed_cb(failed_count)
            self.progress_label.setText(f"自动发送完成: 成功 {success_count}, 失败 {failed_count}")
            if failed_tasks:
                self.retry_send_btn.setEnabled(True)
                self.log(f"⚠ 有 {len(failed_tasks)} 个发送失败，可点击'重试发送'按钮重新发送")
                # auto_send 有失败时也自动展开日志面板
                mw2 = self.window()
                if mw2 is not None and hasattr(mw2, "_expand_log_on_failure"):
                    try:
                        mw2._expand_log_on_failure()
                    except Exception:
                        pass
            else:
                self.retry_send_btn.setEnabled(False)
            return

        # 手动发送完成：用 Toast 通知替代模态弹窗，避免无人值守时弹窗无人关闭
        # 导致标题/任务栏永久卡在发送态。Toast 自动消失且不阻塞。
        try:
            ToastNotification.finish_progress(
                getattr(self.worker, "progress_toast", None),
                "发送完成",
                f"成功 {success_count}，失败 {failed_count}，总计 {total_count}",
                success=(failed_count == 0),
                duration=5000, parent=mw)
        except Exception:
            pass
        finally:
            # try/finally 兜底：无论 Toast 是否成功弹出，都必须复位门闩
            if self.progress_dismissed_cb:
                self.progress_dismissed_cb(failed_count)
        # 用户点掉完成弹窗后，再恢复窗口标题并清除任务栏定格进度
        self.progress_label.setText(f"发送完成: 成功 {success_count}, 失败 {failed_count}")

        if failed_tasks:
            self.retry_send_btn.setEnabled(True)
            self.log(f"⚠ 有 {len(failed_tasks)} 个发送失败，可点击'重试发送'按钮重新发送")
            # 手动发送有失败时也自动展开日志面板
            if mw is not None and hasattr(mw, "_expand_log_on_failure"):
                try:
                    mw._expand_log_on_failure()
                except Exception:
                    pass
        else:
            self.retry_send_btn.setEnabled(False)

    def on_send_error(self, error):
        mw = self.window()
        try:
            ToastNotification.finish_progress(
                getattr(self.worker, "progress_toast", None),
                "发送出错", f"发送失败: {error}",
                success=False, duration=8000, parent=mw)
        except Exception:
            pass
        finally:
            # 同 on_send_result：Toast 异常时也必须复位门闩、恢复任务栏与标题
            if self.progress_dismissed_cb:
                self.progress_dismissed_cb(1)
        self.log(f"发送失败: {error}")
        self.progress_label.setText("发送出错")
        # 发送出错也自动展开日志面板
        if mw is not None and hasattr(mw, "_expand_log_on_failure"):
            try:
                mw._expand_log_on_failure()
            except Exception:
                pass


class ToastNotification(QFrame):
    """右下角弹出的通知窗口（类似 Windows Toast / 其他软件通知）。

    无边框、80% 不透明圆角、跟随系统亮/暗配色、自动消失、点击可关闭。
    主线程创建和操作，所有信号都走主线程事件循环，线程安全。
    失败通知不自动隐藏，需手动关闭。
    """

    # 类属性：当前显示中的通知实例（用列表支持多个通知叠加）
    _active_instances: list = []

    @classmethod
    def _is_dark_mode(cls) -> bool:
        """检测系统当前是否暗色模式（通知是瞬时弹出的，无需监听切换）。"""
        try:
            return QGuiApplication.styleHints().colorScheme() == \
                Qt.ColorScheme.Dark
        except Exception:
            return False

    @classmethod
    def show_toast(cls, title: str, message: str, *,
                    success: bool = True, duration: int = 8000,
                    parent=None, on_click=None, running: bool = False,
                    total: int = 0, role: str = "task"):
        """弹出通知窗口；``running=True`` 时创建可更新的任务进度卡片。"""
        try:
            # 有发送失败的通知常驻，必须手动关闭；运行卡片在结束前也常驻
            if not success or running:
                duration = 0
            toast = cls(title, message, success=success,
                        duration=duration, parent=parent, on_click=on_click,
                        running=running, total=total, role=role)
            cls._active_instances.append(toast)
            toast.destroyed.connect(
                lambda *_: cls._active_instances.remove(toast)
                if toast in cls._active_instances else None)
            toast.show()
            toast.raise_()
            # 注意：主窗口最小化到托盘时本进程没有前台窗口，Windows 前台锁定
            # 会让 activateWindow() 失效甚至使窗口停留在不可见的"鬼影"状态。
            # Toast 已带 WindowDoesNotAcceptFocus（WS_EX_NOACTIVATE），无需
            # 也不能抢焦点，因此这里不再调用 activateWindow()。
            # show 之后再用原生 API 强制置顶（后台进程首次 show 时 Qt 的
            # WindowStaysOnTopHint 可能被 Windows 忽略）。
            try:
                import ctypes
                hwnd = int(toast.winId())
                # HWND_TOPMOST=-1；SWP_NOMOVE|NOSIZE|NOACTIVATE|SHOWWINDOW
                ctypes.windll.user32.SetWindowPos(
                    hwnd, -1, 0, 0, 0, 0, 0x0002 | 0x0001 | 0x0010 | 0x0040)
            except Exception:
                pass
            # 入场动画
            toast._animate_in()
            try:
                logger.info(
                    "[Toast] 显示通知 title=%s success=%s 位置=(%s,%s) 尺寸=%sx%s 可见=%s",
                    title, success, toast.x(), toast.y(),
                    toast.width(), toast.height(), toast.isVisible())
            except Exception:
                pass
            return toast
        except Exception:
            # 不再静默吞掉：记录异常便于定位"通知不显示"类问题
            logger.exception("[Toast] show_toast 失败 title=%s", title)

    @classmethod
    def show_progress(cls, title: str, total: int = 0, parent=None,
                      role: str = "task"):
        """在右下角创建运行中卡片，不抢微信的鼠标、键盘或前台焦点。"""
        return cls.show_toast(
            title, "正在准备任务…", duration=0, parent=parent,
            running=True, total=total, role=role,
        )

    @classmethod
    def running_cards(cls, exclude=None):
        """返回当前仍在运行且可见的任务卡片（可按实例排除）。"""
        out = []
        for toast in cls._active_instances:
            try:
                if toast is exclude or not toast.isVisible():
                    continue
                if getattr(toast, "_running", False):
                    out.append(toast)
            except RuntimeError:
                continue
        return out

    @classmethod
    def _reposition_all(cls) -> None:
        """有卡片关闭后把其余卡片重新贴回右下角，避免底部留出空档。"""
        for toast in list(cls._active_instances):
            try:
                if toast.isVisible():
                    toast._reposition()
            except RuntimeError:
                continue

    @classmethod
    def finish_progress(cls, toast, title: str, message: str, *,
                        success: bool = True, duration: int = 8000, parent=None):
        """把运行卡片切换为结果；卡片已被关闭时补发普通结果通知。"""
        if toast is not None:
            try:
                if toast._running:
                    if toast.isVisible() and not toast._closing:
                        toast.finish(
                            title, message, success=success, duration=duration
                        )
                        return toast
                    # 已点击 X 但 C++ 对象可能尚未 deleteLater：不能重新 show，
                    # 否则随后仍会被销毁，落到下面补发一张普通结果通知。
                else:
                    # 正常完成的卡片：重复完成信号直接忽略，避免双通知；
                    # 运行中被关闭/销毁的卡片则继续走下面的补发通知。
                    if getattr(toast, "_finished", False):
                        return toast
            except (RuntimeError, AttributeError):
                pass
        return cls.show_toast(
            title, message, success=success, duration=duration, parent=parent,
        )

    def __init__(self, title: str, message: str, *,
                 success: bool = True, duration: int = 8000,
                 parent=None, on_click=None, running: bool = False,
                 total: int = 0, role: str = "task"):
        # parent 用于点击时把主窗口带到前台；不强设为 Qt 父对象，避免窗口嵌入
        self._main_window = parent
        # 自定义点击回调（如“发现新版本”点击后打开更新对话框）
        self._on_click = on_click
        super().__init__(None)
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint |
            Qt.WindowType.Tool |
            Qt.WindowType.WindowStaysOnTopHint |
            # WS_EX_NOACTIVATE：主窗口隐藏到托盘、本进程无前台窗口时，
            # Windows 前台锁定会阻止通知窗口显现；不接受焦点的窗口不受此
            # 限制，可直接在右下角显示，且仍能正常接收鼠标点击。
            Qt.WindowType.WindowDoesNotAcceptFocus
        )
        # WA_StyledBackground 确保 stylesheet 背景色在打包后也生效
        # （WA_TranslucentBackground 在 Nuitka 打包后可能导致背景全透，弃用）
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        self._duration = duration
        self._closing = False
        self._closed = False
        self._finished = False
        self._running = bool(running)
        self._role = str(role or "task")
        self._recent_logs = []
        self._dark = self._is_dark_mode()

        # 跟随系统亮/暗模式的配色（完全不透明，确保文字清晰可读）
        if self._dark:
            bg_color = "rgb(37, 38, 41)"
            border_color = "rgba(255, 255, 255, 0.14)"
            title_color = "#f0f0f0"
            msg_color = "#c9ccd1"
            close_color = "#9aa0a6"
        else:
            bg_color = "rgb(255, 255, 255)"
            border_color = "rgba(0, 0, 0, 0.10)"
            title_color = "#2c3e50"
            msg_color = "#34495e"
            close_color = "#95a5a6"

        # 布局
        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 12, 16, 12)
        layout.setSpacing(12)

        # 图标
        icon_label = QLabel()
        icon_label.setFixedSize(32, 32)
        self._icon_label = icon_label
        if running:
            self._set_icon_state("running")
        else:
            self._set_icon_state("success" if success else "error")

        # 文字区
        text_layout = QVBoxLayout()
        text_layout.setSpacing(4)
        title_label = QLabel(title)
        self._title_label = title_label
        title_label.setStyleSheet(
            f"color: {title_color}; font-size: 14px; "
            f"font-weight: bold; background: transparent;")
        msg_label = QLabel(message)
        self._msg_label = msg_label
        msg_label.setStyleSheet(
            f"color: {msg_color}; font-size: 12px; "
            f"background: transparent;")
        msg_label.setWordWrap(True)
        msg_label.setMaximumWidth(310)
        text_layout.addWidget(title_label)
        text_layout.addWidget(msg_label)

        self._progress_bar = QProgressBar()
        self._progress_bar.setFixedHeight(16)
        self._progress_bar.setTextVisible(True)
        self._progress_bar.setStyleSheet(
            "QProgressBar { border: none; border-radius: 6px; "
            "background: rgba(127, 127, 127, 45); font-size: 10px; }"
            "QProgressBar::chunk { border-radius: 6px; background: #3498db; }"
        )
        self._log_label = QLabel("等待任务日志…")
        self._log_label.setWordWrap(True)
        self._log_label.setMaximumWidth(310)
        self._log_label.setStyleSheet(
            f"color: {msg_color}; font-size: 11px; background: transparent;")
        if running:
            # 运行卡片位置固定：进度文字单行、日志区固定高度；
            # 日志自动换行，只保留能放进固定框内的最新几行，卡片不随文字伸缩。
            msg_label.setWordWrap(False)
            msg_label.setFixedHeight(18)
            self._log_label.setWordWrap(True)
            self._log_label.setFixedHeight(self._log_height())
            self._log_label.setAlignment(
                Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        text_layout.addWidget(self._progress_bar)
        text_layout.addWidget(self._log_label)
        if running:
            text_layout.addStretch(1)
        self._progress_bar.setVisible(running)
        self._log_label.setVisible(running)
        if running:
            self.update_progress(0, total, "正在准备任务…")

        layout.addWidget(icon_label)
        layout.addLayout(text_layout, 1)

        # 关闭按钮（仅关闭，不带主窗口到前台）
        close_btn = QPushButton("✕")
        close_btn.setFixedSize(20, 20)
        close_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        close_btn.setStyleSheet(
            f"QPushButton {{ border: none; color: {close_color}; "
            f"font-size: 14px; background: transparent; }}"
            "QPushButton:hover { color: #e74c3c; }")
        close_btn.clicked.connect(self.close)
        layout.addWidget(close_btn, 0, Qt.AlignmentFlag.AlignTop)

        # 整体样式
        self.setStyleSheet(
            f"ToastNotification {{ "
            f"background: {bg_color}; "
            f"border-radius: 10px; "
            f"border: 1px solid {border_color}; }}")
        # 鼠标手型，提示可点击
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        if running:
            self.setFixedSize(400, 176)
        else:
            self.setFixedSize(380, max(70, 30 + 20 * (message.count('\n') + 1)))

        # 非按钮子 widget 鼠标事件穿透，使点击通知任意区域都触发 QFrame.mousePressEvent
        for w in (icon_label, title_label, msg_label,
                  self._progress_bar, self._log_label):
            w.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)

        self._reposition()

        # 自动消失定时器（失败/运行中 duration=0，常驻直到状态切换或手动关闭）
        if duration > 0 and not running:
            QTimer.singleShot(duration, self._fade_out)

    def _set_icon_state(self, state: str) -> None:
        colors = {"running": "#3498db", "success": "#27ae60", "error": "#e74c3c"}
        texts = {"running": "…", "success": "✓", "error": "✕"}
        state = state if state in colors else "running"
        self._icon_label.setStyleSheet(
            f"QLabel {{ background: {colors[state]}; border-radius: 16px; "
            "color: white; font-size: 18px; font-weight: bold; }"
        )
        self._icon_label.setText(texts[state])
        self._icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

    def _reposition(self) -> None:
        """定位到当前主屏幕右下角；多张通知向上叠加。"""
        screen = QApplication.primaryScreen()
        geo = screen.availableGeometry() if screen is not None else self.geometry()
        offset_y = 10
        for prev in ToastNotification._active_instances:
            try:
                if prev is not self and prev.isVisible():
                    offset_y += prev.height() + 8
            except RuntimeError:
                continue
        x = geo.x() + geo.width() - self.width() - 16
        y = geo.y() + geo.height() - self.height() - offset_y
        # 卡片过多时不要顶出屏幕外，至少保证整张卡片可见
        y = max(geo.y() + 8, y)
        self.move(x, y)

    def _log_height(self) -> int:
        """日志区固定高度（5 行），保证任务运行中卡片内部不上下抖动。"""
        try:
            self._log_label.ensurePolished()
            return max(48, self._log_label.fontMetrics().lineSpacing() * 5 + 2)
        except Exception:
            return 78

    @staticmethod
    def _elide_label_text(label, text, width: int = 290) -> str:
        """按控件实际宽度省略文字，避免长日志换行把进度条位置顶动。"""
        try:
            label.ensurePolished()
            fm = label.fontMetrics()
            avail = label.width() if label.width() > 60 else width
            return fm.elidedText(str(text), Qt.TextElideMode.ElideRight,
                                 max(60, avail - 2))
        except Exception:
            return str(text)

    def _ui_alive(self) -> bool:
        """卡片底层控件是否仍存在（关闭后 WA_DeleteOnClose 会销毁 C++ 对象）。"""
        try:
            self._title_label.objectName()
            return True
        except RuntimeError:
            self._running = False
            self._closing = True
            self._closed = True
            return False

    def update_progress(self, current, total, text: str = "") -> None:
        """更新任务进度；total<=0 时使用忙碌条，不伪造百分比。"""
        if not self._running or self._closing or self._closed or not self._ui_alive():
            return
        try:
            total = int(total or 0)
            current = max(0, int(current or 0))
        except (TypeError, ValueError):
            total, current = 0, 0
        if total > 0:
            current = min(current, total)
            self._progress_bar.setRange(0, total)
            self._progress_bar.setValue(current)
            pct = int(current * 100 / total)
            status = text or f"任务进度：{current}/{total}（{pct}%）"
        else:
            self._progress_bar.setRange(0, 0)
            status = text or "任务正在执行…"
        self._msg_label.setText(
            self._elide_label_text(self._msg_label, status))

    def update_from_chain(self, _p_cur, _p_total, s_cur, s_total) -> None:
        """配置链 worker 的 send_progress(当前链/总链/当前人/总人数) 直连入口。"""
        self.update_progress(s_cur, s_total)

    def _rebuild_log_view(self) -> None:
        """在固定高度的日志框内自动换行显示最新日志。

        从最新一条向上累加，直到再加一条会超出日志框高度为止，保证：
        - 日志长时自动换行，不截断成“…”，能看到具体的写入行内容；
        - 卡片日志框尺寸固定，进度条和日志区位置不随文字长短变化。
        """
        if not self._running or not self._recent_logs or not self._ui_alive():
            return
        try:
            self._log_label.ensurePolished()
            fm = self._log_label.fontMetrics()
            avail = self._log_label.width()
            if avail < 60:
                avail = 288
            avail = max(60, avail - 2)
            box_h = max(24, self._log_label.height())
            chosen = []
            for line in reversed(self._recent_logs):
                trial = [line] + chosen
                rect = fm.boundingRect(
                    QRect(0, 0, avail, 10000),
                    Qt.TextFlag.TextWordWrap, "\n".join(trial))
                if rect.height() > box_h:
                    if not chosen:
                        # 极端超长单行：至少保证最新一条有内容可见
                        chosen = [fm.elidedText(
                            line, Qt.TextElideMode.ElideRight, avail)]
                    break
                chosen = trial
            self._log_label.setText("\n".join(chosen))
        except RuntimeError:
            # 卡片已被销毁，停止后续日志更新（避免异常反复刷屏）
            self._running = False
            self._closing = True
            self._closed = True
        except Exception:
            try:
                self._log_label.setText("\n".join(self._recent_logs[-3:]))
            except RuntimeError:
                self._running = False
                self._closing = True
                self._closed = True

    def append_log(self, message) -> None:
        """保留最近若干行日志，自动换行塞进固定日志框，卡片内部尺寸不变。"""
        if not self._running or self._closing or self._closed or not self._ui_alive():
            return
        lines = [line.strip()[:120] for line in str(message or "").splitlines()
                 if line.strip()]
        if not lines:
            return
        self._recent_logs = (self._recent_logs + lines)[-6:]
        self._rebuild_log_view()

    def finish(self, title: str, message: str, *,
               success: bool = True, duration: int = 8000) -> None:
        """运行卡片原位切换为结果卡片，沿用原成功/失败关闭规则。"""
        if not self._running or self._closing or self._closed or not self._ui_alive():
            return
        self._running = False
        self._finished = True
        self._closing = False
        # 运行态限制过进度文字为单行，切换结果时恢复为可换行，避免长结果被裁掉
        self._msg_label.setMinimumHeight(0)
        self._msg_label.setMaximumHeight(16777215)
        self._msg_label.setWordWrap(True)
        self._title_label.setText(str(title))
        self._msg_label.setText(str(message))
        self._set_icon_state("success" if success else "error")
        self._progress_bar.hide()
        self._log_label.hide()
        target = QSize(380, max(70, 30 + 20 * (str(message).count('\n') + 1)))
        if self.isVisible():
            # 运行卡片 → 结果卡片：右下角锚定，平滑收拢尺寸
            self._animate_to_size(target)
        else:
            self.setFixedSize(target)
            self._reposition()
            self.show()
        self.raise_()
        if success and duration > 0:
            QTimer.singleShot(duration, self._fade_out)

    def _animate_to_size(self, target) -> None:
        """运行卡片切换结果时的尺寸过渡：保持右下角不动，平滑收缩/展开。"""
        try:
            cur = self.geometry()
            start = QRect(cur)
            end = QRect(
                cur.x() + cur.width() - target.width(),
                cur.y() + cur.height() - target.height(),
                target.width(), target.height(),
            )
            # 固定尺寸会阻止 geometry 动画，先解除，动画结束后再恢复
            self.setMinimumSize(0, 0)
            self.setMaximumSize(16777215, 16777215)
            self._size_anim = QPropertyAnimation(self, b"geometry", self)
            self._size_anim.setDuration(220)
            self._size_anim.setStartValue(start)
            self._size_anim.setEndValue(end)
            self._size_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
            self._size_anim.finished.connect(
                lambda: self._apply_final_size(target))
            self._size_anim.start()
        except Exception:
            self.setFixedSize(target)
            self._reposition()

    def _apply_final_size(self, target) -> None:
        try:
            self.setFixedSize(target)
            self._reposition()
        except RuntimeError:
            pass

    def closeEvent(self, event):
        # WA_DeleteOnClose 关闭后会销毁 C++ 控件；先标记关闭态，
        # 避免后台线程继续 append_log / update_progress 访问已删除对象。
        # 注意不要改 _running：finish_progress 需要据此补发“已提前关闭”的结果通知。
        self._closing = True
        self._closed = True
        super().closeEvent(event)
        # 本卡片关掉后，其余卡片重新贴回右下角（否则会留下悬空的位置）
        QTimer.singleShot(0, ToastNotification._reposition_all)

    def _find_main_window(self):
        """找到主窗口：优先 parent，其次顶层 MainWindow。"""
        mw = self._main_window
        if mw is not None:
            return mw
        for w in QApplication.topLevelWidgets():
            if w.isWindow() and w.__class__.__name__ == "MainWindow":
                return w
        return None

    def _bring_main_to_front(self):
        """把主窗口从托盘/最小化恢复到前台。"""
        try:
            mw = self._find_main_window()
            if mw is not None:
                mw.showNormal()
                mw.raise_()
                mw.activateWindow()
        except Exception:
            pass

    def _animate_in(self):
        """入场动画：从右侧滑入 + 渐显。"""
        self._anim = QPropertyAnimation(self, b"pos")
        start = self.pos()
        end = QPoint(start.x() + 50, start.y())
        # 渐显
        self.setWindowOpacity(0.0)
        self._fade_anim = QPropertyAnimation(self, b"windowOpacity")
        self._fade_anim.setDuration(300)
        self._fade_anim.setStartValue(0.0)
        self._fade_anim.setEndValue(1.0)
        self._fade_anim.start()
        self._anim.setDuration(300)
        self._anim.setStartValue(end)
        self._anim.setEndValue(start)
        self._anim.start()

    def _fade_out(self):
        """退场动画：渐隐后关闭。"""
        if self._closing:
            return
        self._closing = True
        self._fade_out_anim = QPropertyAnimation(self, b"windowOpacity")
        self._fade_out_anim.setDuration(300)
        self._fade_out_anim.setStartValue(1.0)
        self._fade_out_anim.setEndValue(0.0)
        self._fade_out_anim.finished.connect(self.close)
        self._fade_out_anim.start()

    def mousePressEvent(self, event):
        """点击通知区域：有自定义回调走回调；默认把主窗口带到前台并关闭。"""
        if event.button() == Qt.MouseButton.LeftButton:
            if self._on_click is not None:
                try:
                    self._on_click()
                except Exception:
                    logger.exception("Toast 点击回调执行失败")
                return
            self._bring_main_to_front()
            self.close()


class MultiSelectDialog(QDialog):
    def __init__(self, title, items, selected_items=None, parent=None):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setGeometry(300, 300, 400, 350)
        
        self.selected_columns = []
        self.init_ui(items, selected_items or [])
    
    def init_ui(self, items, selected_items):
        layout = QVBoxLayout()
        
        self.list_widget = QListWidget()
        self.list_widget.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        
        for item in items:
            list_item = QListWidgetItem(item)
            if item in selected_items:
                list_item.setSelected(True)
            self.list_widget.addItem(list_item)
        
        layout.addWidget(self.list_widget)
        
        btn_layout = QHBoxLayout()
        
        select_all_btn = QPushButton("全选")
        select_all_btn.clicked.connect(self.select_all)
        btn_layout.addWidget(select_all_btn)
        
        deselect_all_btn = QPushButton("取消全选")
        deselect_all_btn.clicked.connect(self.deselect_all)
        btn_layout.addWidget(deselect_all_btn)
        
        layout.addLayout(btn_layout)
        
        button_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)
        
        self.setLayout(layout)
    
    def select_all(self):
        self.list_widget.selectAll()
    
    def deselect_all(self):
        self.list_widget.clearSelection()
    
    def get_selected(self):
        return [item.text() for item in self.list_widget.selectedItems()]
    
    def accept(self):
        self.selected_columns = self.get_selected()
        super().accept()


class ScheduleTab(QWidget):
    """定时发送标签页：任务列表、编辑表单、保存/加载配置、手动立即发送。"""

    # worker 线程日志 → 信号投递回主线程再写入日志面板（QThread 无 event loop，
    # QTimer.singleShot 不会触发；signal.emit 走 QueuedConnection 自动排队到主线程）
    _worker_log_signal = pyqtSignal(str)

    def __init__(self, store: ScheduleStore, dispatcher: ScheduleDispatcher, parent=None):
        super().__init__(parent)
        self.store = store
        self.dispatcher = dispatcher
        self.tasks: Dict[str, ScheduleTask] = {}
        self.current_task_id: Optional[str] = None
        self._worker_log_signal.connect(self._on_worker_log)
        self.send_worker: Optional[ScheduleSendWorker] = None
        # 接收 MainWindow 的统一日志回调，外部赋值
        self.log_callback = None
        # MainWindow 注入：worker 创建后回调，用于连接任务栏进度等全局信号
        self.worker_created_cb = None
        # 表单脏检测：_loading_form 期间程序化填充表单不视为改动；
        # _form_ready 在首次任务加载完成前为 False（避免启动时误弹保存区）
        self._loading_form = False
        self._form_dirty = False
        self._form_ready = False
        self.init_ui()
        self.connect_signals()
        self.reload_tasks()
        self._form_ready = True

    # ----------------------------- UI -----------------------------
    def init_ui(self):
        main_layout = QHBoxLayout(self)
        main_layout.setContentsMargins(8, 8, 8, 8)
        main_layout.setSpacing(8)

        # --- 左侧：任务列表 + 配置保存（芯片排，可同开；保存区默认收起，
        #     表单有改动/新建任务时自动果冻弹出，保存成功后自动收起） ---
        left_panel = QWidget()
        left_column = QVBoxLayout(left_panel)
        left_column.setContentsMargins(0, 0, 0, 0)
        left_column.setSpacing(6)
        left_bar = ChipBar(exclusive=False)
        left_column.addWidget(left_bar)

        list_group = left_bar.add_section("📋 任务列表")
        left_layout = list_group.contentLayout()

        self.task_list = QListWidget()
        self.task_list.setMinimumWidth(240)
        left_layout.addWidget(self.task_list)

        left_btn1 = QHBoxLayout()
        self.add_task_btn = QPushButton("新建任务")
        self.clone_task_btn = QPushButton("复制任务")
        self.delete_task_btn = QPushButton("删除任务")
        left_btn1.addWidget(self.add_task_btn)
        left_btn1.addWidget(self.clone_task_btn)
        left_btn1.addWidget(self.delete_task_btn)
        left_layout.addLayout(left_btn1)

        left_column.addWidget(list_group)

        save_group = left_bar.add_section("💾 配置保存", collapsed=True)
        save_layout = save_group.contentLayout()
        left_btn2 = QHBoxLayout()
        self.save_all_btn = QPushButton("保存为定时配置")
        self.load_config_btn = QPushButton("加载定时配置")
        left_btn2.addWidget(self.save_all_btn)
        left_btn2.addWidget(self.load_config_btn)
        save_layout.addLayout(left_btn2)
        left_column.addWidget(save_group)

        left_btn3 = QHBoxLayout()
        self.run_now_btn = QPushButton("立即执行所选任务")
        self.stop_send_btn = QPushButton("停止当前发送")
        self.stop_send_btn.setEnabled(False)
        left_btn3.addWidget(self.run_now_btn)
        left_btn3.addWidget(self.stop_send_btn)
        left_layout.addLayout(left_btn3)

        left_btn4 = QHBoxLayout()
        self.weather_settings_btn = QPushButton("🌤 天气设置")
        left_btn4.addWidget(self.weather_settings_btn)
        left_btn4.addStretch()
        left_layout.addLayout(left_btn4)

        self.dispatcher_status_label = QLabel("调度器状态: 未启动")
        ui_theme.apply_tone(self.dispatcher_status_label, "muted", small=True)
        left_layout.addWidget(self.dispatcher_status_label)

        left_layout.addStretch()
        main_layout.addWidget(left_panel, 0)

        # --- 右侧：编辑表单（手风琴芯片排：同一时间只展开一个面板） ---
        right = QWidget()
        right_layout = QVBoxLayout(right)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(6)
        right_bar = ChipBar(exclusive=True)
        right_layout.addWidget(right_bar)

        # 基本
        base_group = right_bar.add_section("📌 任务基础")
        base_layout = base_group.contentLayout()
        row = QHBoxLayout()
        row.addWidget(QLabel("任务名称:"))
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("例如：周一早会提醒")
        row.addWidget(self.name_edit, 1)
        self.enabled_check = QCheckBox("启用")
        self.enabled_check.setChecked(True)
        row.addWidget(self.enabled_check)
        base_layout.addLayout(row)
        right_layout.addWidget(base_group)

        # 重复规则
        repeat_group = right_bar.add_section("🔁 重复规则", collapsed=True)
        repeat_layout = repeat_group.contentLayout()
        row1 = QHBoxLayout()
        row1.addWidget(QLabel("模式:"))
        self.repeat_mode_combo = QComboBox()
        self.repeat_mode_combo.addItem("每天", "daily")
        self.repeat_mode_combo.addItem("每周指定日期", "weekly")
        self.repeat_mode_combo.addItem("指定日期执行(一次)", "once")
        row1.addWidget(self.repeat_mode_combo, 1)
        repeat_layout.addLayout(row1)

        self.weekday_group_box = QGroupBox("选择周几(每周模式生效):")
        weekday_layout = QHBoxLayout(self.weekday_group_box)
        self.weekday_checks: Dict[int, QCheckBox] = {}
        for idx, name in enumerate(WEEKDAY_NAMES, start=1):
            cb = QCheckBox(name)
            self.weekday_checks[idx] = cb
            weekday_layout.addWidget(cb)
        repeat_layout.addWidget(self.weekday_group_box)

        self.date_group_box = QGroupBox("执行日期(一次性模式生效，可添加多个):")
        date_layout = QVBoxLayout(self.date_group_box)
        self.date_list = QListWidget()
        self.date_list.setMaximumHeight(72)
        date_layout.addWidget(self.date_list)
        date_row = QHBoxLayout()
        self.run_date_edit = QDateEdit()
        self.run_date_edit.setCalendarPopup(True)
        self.run_date_edit.setDisplayFormat("yyyy-MM-dd")
        self.run_date_edit.setDate(QDate.currentDate())
        date_row.addWidget(self.run_date_edit)
        self.add_date_btn = QPushButton("添加")
        self.del_date_btn = QPushButton("删除选中")
        date_row.addWidget(self.add_date_btn)
        date_row.addWidget(self.del_date_btn)
        date_layout.addLayout(date_row)
        repeat_layout.addWidget(self.date_group_box)
        self._on_repeat_mode_changed(self.repeat_mode_combo.currentIndex())

        time_group = QGroupBox("发送时间点(HH:MM)，点击右侧按钮新增/删除:")
        time_layout = QVBoxLayout(time_group)
        self.time_list = QListWidget()
        self.time_list.setMaximumHeight(72)
        time_layout.addWidget(self.time_list)
        time_row = QHBoxLayout()
        self.time_edit = QTimeEdit()
        self.time_edit.setDisplayFormat("HH:mm")
        self.time_edit.setTime(QTime(9, 0))
        time_row.addWidget(self.time_edit)
        self.add_time_btn = QPushButton("添加")
        self.del_time_btn = QPushButton("删除选中")
        time_row.addWidget(self.add_time_btn)
        time_row.addWidget(self.del_time_btn)
        time_layout.addLayout(time_row)
        repeat_layout.addWidget(time_group)
        right_layout.addWidget(repeat_group)

        # 发送内容
        send_group = right_bar.add_section("✉ 发送内容", collapsed=True)
        send_layout = send_group.contentLayout()

        # 任务类型：纯文字消息 / 执行表格配置（可多个链式执行）
        kind_row = QHBoxLayout()
        kind_row.addWidget(QLabel("任务类型:"))
        self.kind_combo = QComboBox()
        self.kind_combo.addItem("发送文字消息", "message")
        self.kind_combo.addItem(
            "执行表格配置（可多个配置链式执行）", "profiles"
        )
        kind_row.addWidget(self.kind_combo, 1)
        send_layout.addLayout(kind_row)

        # profiles 模式：配置文件列表 + 添加/移除/上移/下移
        self.profile_panel = QWidget()
        profile_panel_layout = QVBoxLayout(self.profile_panel)
        profile_panel_layout.setContentsMargins(0, 0, 0, 0)
        profile_panel_layout.addWidget(
            QLabel("按顺序执行的配置文件（执行完上一个再执行下一个）:")
        )
        self.profile_list = QListWidget()
        self.profile_list.setMinimumHeight(120)
        profile_panel_layout.addWidget(self.profile_list)
        profile_btn_row = QHBoxLayout()
        self.profile_add_btn = QPushButton("➕ 添加配置")
        self.profile_remove_btn = QPushButton("➖ 移除选中")
        self.profile_up_btn = QPushButton("⬆ 上移")
        self.profile_down_btn = QPushButton("⬇ 下移")
        profile_btn_row.addWidget(self.profile_add_btn)
        profile_btn_row.addWidget(self.profile_remove_btn)
        profile_btn_row.addWidget(self.profile_up_btn)
        profile_btn_row.addWidget(self.profile_down_btn)
        profile_btn_row.addStretch()
        profile_panel_layout.addLayout(profile_btn_row)
        profile_hint = QLabel(
            "提示：配置来自「数据发送」页保存的配置文件，\n"
            "本地表格和云文档配置都支持；接收人/筛选/发送顺序\n"
            "均以各配置自己的设置为准。"
        )
        ui_theme.apply_tone(profile_hint, "muted", small=True)
        profile_panel_layout.addWidget(profile_hint)
        send_layout.addWidget(self.profile_panel)

        # message 模式面板（原接收人/消息/附件/顺序/延迟设置）
        self.message_panel = QWidget()
        msg_layout = QVBoxLayout(self.message_panel)
        msg_layout.setContentsMargins(0, 0, 0, 0)

        msg_layout.addWidget(QLabel("接收人(好友/群名，支持模糊匹配，每行一个或英文逗号分隔):"))
        self.recipients_edit = QTextEdit()
        self.recipients_edit.setMaximumHeight(70)
        self.recipients_edit.setPlaceholderText("张三\n文件传输助手\n工作群A")
        msg_layout.addWidget(self.recipients_edit)

        msg_layout.addWidget(QLabel("自定义文字消息:"))
        self.message_edit = QTextEdit()
        self.message_edit.setMinimumHeight(110)
        self.message_edit.setPlaceholderText(
            "早安！今天记得填写日报。\n"
            "支持占位符：\n"
            "  天气(需在「天气设置」配置 API key)：\n"
            "    {{weather}}        简洁：多云 30°C\n"
            "    {{weather_full}}   完整：实时+最高最低+白天夜间+风力+建议\n"
            "    {{weather:北京}}   指定城市\n"
            "    {{weather_max}} {{weather_min}}  最高/最低温\n"
            "    {{weather_day}} {{weather_night}} 白天/夜间天气\n"
            "    {{weather_wind}} {{weather_advice}} 风力/生活建议\n"
            "  热搜(无 key)：{{news}} {{news:zhihu}} {{news:toutiao}} {{news:bilibili}} {{news:5}}\n"
            "  时间(无需 key，支持格式)：\n"
            "    {{date}}          2026-10-29\n"
            "    {{date:yyyy年M月d日}}  2026年10月29日\n"
            "    {{time}}          14:05\n"
            "    {{time:H点}}       14点\n"
            "    {{time:HH点mm分}}  14点05分\n"
            "    {{datetime}} {{weekday}} {{hour}} {{minute}} {{ampm}}"
        )
        msg_layout.addWidget(self.message_edit)

        city_row = QHBoxLayout()
        city_row.addWidget(QLabel("默认城市(天气占位符不带参时用此):"))
        self.default_city_edit = QLineEdit()
        self.default_city_edit.setPlaceholderText("如：北京；留空则用「天气设置」里的全局默认城市")
        city_row.addWidget(self.default_city_edit, 1)
        msg_layout.addLayout(city_row)

        attach_row = QHBoxLayout()
        attach_row.addWidget(QLabel("附加文件:"))
        self.attachment_edit = QLineEdit()
        self.attachment_edit.setReadOnly(True)
        self.attachment_edit.setPlaceholderText("可选，选择文件/图片随消息一起发送")
        attach_row.addWidget(self.attachment_edit, 1)
        self.attach_pick_btn = QPushButton("选择...")
        self.attach_clear_btn = QPushButton("清除")
        self.attach_pick_btn.setFixedWidth(60)
        self.attach_clear_btn.setFixedWidth(50)
        attach_row.addWidget(self.attach_pick_btn)
        attach_row.addWidget(self.attach_clear_btn)
        msg_layout.addLayout(attach_row)

        # 群聊 @（随任务保存）：成员名单按 / 或 , 分隔；@位置与手动发送页一致
        at_row = QHBoxLayout()
        self.sched_at_check = QCheckBox("群聊 @")
        at_row.addWidget(self.sched_at_check)
        self.sched_at_members_edit = QLineEdit()
        self.sched_at_members_edit.setPlaceholderText(
            "群成员昵称，多个用 / 或 , 分隔（可留空，只勾「@所有人」）"
        )
        self.sched_at_members_edit.setEnabled(False)
        at_row.addWidget(self.sched_at_members_edit, 1)
        self.sched_at_all_check = QCheckBox("@所有人")
        self.sched_at_all_check.setEnabled(False)
        at_row.addWidget(self.sched_at_all_check)
        self.sched_at_read_btn = QPushButton("读取成员")
        self.sched_at_read_btn.setFixedWidth(72)
        self.sched_at_read_btn.setEnabled(False)
        self.sched_at_read_btn.setToolTip(
            "从 Agent WeChat API 读取群成员并多选填入 @成员（群名取第一个接收人）")
        at_row.addWidget(self.sched_at_read_btn)
        at_row.addWidget(QLabel("@位置:"))
        self.sched_at_mode_combo = QComboBox()
        self.sched_at_mode_combo.addItem("跟随文字", "text")
        self.sched_at_mode_combo.addItem("跟随首条内容", "first")
        self.sched_at_mode_combo.setEnabled(False)
        at_row.addWidget(self.sched_at_mode_combo)
        msg_layout.addLayout(at_row)

        # 发送通道：勾选后走 Agent WeChat API（连接信息在全局设置统一配置）
        self.sched_agent_api_check = QCheckBox(
            "通过 Agent WeChat API 通道发送（替代微信窗口）"
        )
        self.sched_agent_api_check.setToolTip(
            "勾选后本任务改走 Agent WeChat HTTP API，不打开/操作微信桌面窗口。\n"
            "需先在「全量设置 → Agent WeChat API」配置 Base URL/Token；"
            "@ 成员按群成员昵称自动匹配。"
        )
        msg_layout.addWidget(self.sched_agent_api_check)

        # 在线表格指定区域截图：复用「数据发送」页的区域截图逻辑——任务触发时
        # 按需下载在线表格、按原表样式渲染，发送结束后自动删除下载与缓存文件。
        region_row = QHBoxLayout()
        region_row.addWidget(QLabel("在线表格:"))
        self.region_cloud_edit = QLineEdit()
        # 选中的在线表格名（仅用于显示提示，保存时不参与渲染）
        self._region_cloud_name = ""
        self.region_cloud_edit.setPlaceholderText(
            "粘贴金山文档链接/ID，或点“选择...”从在线表格中挑选"
        )
        region_row.addWidget(self.region_cloud_edit, 1)
        self.region_pick_btn = QPushButton("选择...")
        self.region_pick_btn.setFixedWidth(60)
        region_row.addWidget(self.region_pick_btn)
        msg_layout.addLayout(region_row)

        region_cfg_row = QHBoxLayout()
        region_cfg_row.addWidget(QLabel("工作表:"))
        self.region_sheet_combo = QComboBox()
        self.region_sheet_combo.addItem("（第一个工作表）", "")
        self.region_sheet_combo.setToolTip(
            "点右侧「读取」从在线表格加载工作表列表后选择；留空=第一个工作表"
        )
        self.region_sheet_combo.setEnabled(False)
        region_cfg_row.addWidget(self.region_sheet_combo, 1)
        self.region_read_btn = QPushButton("读取")
        self.region_read_btn.setFixedWidth(56)
        self.region_read_btn.setEnabled(False)
        region_cfg_row.addWidget(self.region_read_btn)
        region_cfg_row.addWidget(QLabel("区域:"))
        self.region_range_edit = QLineEdit()
        self.region_range_edit.setPlaceholderText("如 A1:F20，留空=整表已用区域")
        region_cfg_row.addWidget(self.region_range_edit, 1)
        msg_layout.addLayout(region_cfg_row)

        self.region_tip = QLabel(
            "勾选“在线表格截图”后生效：选好在线表格后点「读取」加载工作表列表并选择，"
            "发送时按原表样式截图，任务结束后自动删除下载与缓存文件；"
            "需先在「数据发送」页配置 Cookie 凭证。"
        )
        self.region_tip.setWordWrap(True)
        ui_theme.apply_tone(self.region_tip, "muted", small=True)
        msg_layout.addWidget(self.region_tip)

        order_caption = QLabel("发送顺序(勾选要发送的内容，选中后点右侧按钮调整先后):")
        msg_layout.addWidget(order_caption)
        sched_order_row = QHBoxLayout()
        self.sched_order_list = QListWidget()
        self.sched_order_list.setMaximumHeight(54)
        self._SCHED_ORDER_ITEMS = [
            ("message", "消息文字"),
            ("attachment", "附加文件"),
            ("region", "在线表格截图"),
        ]
        for key, label in self._SCHED_ORDER_ITEMS:
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, key)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(
                Qt.CheckState.Checked if key == "message" else Qt.CheckState.Unchecked
            )
            self.sched_order_list.addItem(item)
        sched_order_row.addWidget(self.sched_order_list, 1)
        sched_order_btns = QVBoxLayout()
        self.sched_order_up_btn = QPushButton("⬆ 上移")
        self.sched_order_down_btn = QPushButton("⬇ 下移")
        sched_order_btns.addWidget(self.sched_order_up_btn)
        sched_order_btns.addWidget(self.sched_order_down_btn)
        sched_order_row.addLayout(sched_order_btns)
        msg_layout.addLayout(sched_order_row)

        delay_row = QHBoxLayout()
        delay_row.addWidget(QLabel("聊天窗口切换延迟(秒):"))
        self.chat_delay_spin = QDoubleSpinBox()
        self.chat_delay_spin.setRange(0.0, 10.0)
        self.chat_delay_spin.setSingleStep(0.1)
        self.chat_delay_spin.setValue(0.3)
        delay_row.addWidget(self.chat_delay_spin)
        delay_row.addWidget(QLabel("每人发送间隔(秒):"))
        self.send_interval_spin = QDoubleSpinBox()
        self.send_interval_spin.setRange(0.0, 30.0)
        self.send_interval_spin.setSingleStep(0.1)
        self.send_interval_spin.setValue(0.5)
        delay_row.addWidget(self.send_interval_spin)
        delay_row.addStretch()
        msg_layout.addLayout(delay_row)

        send_layout.addWidget(self.message_panel)

        right_layout.addWidget(send_group)

        # 电脑锁定/完成后行为配置（任务级，每个任务可单独设置）
        lock_group = right_bar.add_section("🔒 锁定 / 完成后行为", collapsed=True)
        lock_layout = QHBoxLayout()
        lock_group.contentLayout().addLayout(lock_layout)
        self.keep_unlock_check = QCheckBox("执行期间防自动锁定")
        self.keep_unlock_check.setToolTip(
            "开启后：任务执行期间阻止电脑自动锁定/休眠，确保发送不被打断。\n"
            "注意：若电脑已被手动锁定(Win+L)，程序无法自动解锁，任务会失败。"
        )
        self.relock_check = QCheckBox("发送完成后自动锁定")
        self.relock_check.setToolTip(
            "开启后：任务发送完成后自动锁定电脑（等同 Win+L）。\n"
            "若近期 15 分钟内还有其他定时任务，会等最后一个任务完成后再锁定。"
        )
        self.minimize_check = QCheckBox("发送后最小化微信")
        self.minimize_check.setToolTip(
            "开启后：整个任务发送完成后把微信窗口最小化一次（保护隐私）。\n"
            "关闭后微信窗口保持原样，不会被最小化。"
        )
        self.minimize_check.setChecked(True)
        lock_layout.addWidget(self.keep_unlock_check)
        lock_layout.addWidget(self.relock_check)
        lock_layout.addWidget(self.minimize_check)
        lock_layout.addStretch()
        right_layout.addWidget(lock_group)

        # 操作区（默认收起：表单有改动/新建任务时自动弹出，也可手动点开）
        action_group = right_bar.add_section("💾 保存 / 重置", collapsed=True)
        action_row = QHBoxLayout()
        self.save_task_btn = QPushButton("💾 保存当前任务")
        self.save_task_btn.setStyleSheet(
            "background-color:#2196F3; color:white; padding:6px;"
        )
        self.reset_form_btn = QPushButton("重置表单")
        action_row.addWidget(self.save_task_btn)
        action_row.addWidget(self.reset_form_btn)
        action_row.addStretch()
        action_group.contentLayout().addLayout(action_row)
        right_layout.addWidget(action_group)

        # 日志已统一到底部常驻日志坞（BottomDock），这里不再放独立日志面板
        right_layout.addStretch(1)

        # ---- 单列布局（不再左右分栏）：任务列表 + 全部编辑面板排成一列 ----
        self.body = QWidget()
        self.body_layout = QVBoxLayout(self.body)
        self.body_layout.setContentsMargins(0, 0, 0, 0)
        self.body_layout.setSpacing(6)
        for _group in (list_group, save_group, base_group, repeat_group,
                       send_group, lock_group, action_group):
            self.body_layout.addWidget(_group)
        self.body_layout.addStretch(1)

        left_panel.setVisible(False)
        right.setVisible(False)
        # 旧分栏容器已退出布局，但里面的芯片/控件仍被代码引用：
        # 必须挂回 self 并保留引用，否则会被 Python 回收连带销毁，
        # 之后芯片选中态同步就会访问已销毁对象而崩溃
        right.setParent(self)
        self._legacy_columns = (left_panel, right)
        main_layout.addWidget(self.body, 1)

        # 注册所有可折叠面板，供全局精简开关遍历
        self._collapsible_groups = [
            list_group, save_group, base_group, repeat_group,
            send_group, lock_group, action_group,
        ]
        self.list_group = list_group
        self.save_group = save_group
        self.base_group = base_group
        self.repeat_group = repeat_group
        self.send_group = send_group
        self.lock_group = lock_group
        self.action_group = action_group
        # 兼容旧逻辑：定时页没有独立日志面板了
        self.schedule_log_group = None
        # 左侧导航子菜单映射
        self.nav_sections = [
            ("list", "任务列表", [list_group]),
            ("save", "配置保存", [save_group]),
            ("base", "任务基础", [base_group]),
            ("repeat", "重复规则", [repeat_group]),
            ("content", "发送内容", [send_group]),
            ("lock", "锁屏行为", [lock_group]),
            ("action", "保存重置", [action_group]),
        ]
        # 右侧顶部小节按钮的分组展示
        self.section_spec = [
            ("📋 任务", [("list", "任务列表"), ("save", "配置保存")]),
            ("⚙ 发送配置", [("base", "任务基础"), ("repeat", "重复规则"),
                            ("content", "发送内容")]),
            ("🔒 执行与安全", [("lock", "锁屏行为"), ("action", "保存重置")]),
        ]

    def _collapse_groups(self, *groups):
        """批量折叠指定分组（忽略 None）。"""
        for g in groups:
            if g is not None:
                g.set_collapsed(True)

    # ------------------------- 信号绑定 -------------------------
    def connect_signals(self):
        self.task_list.currentItemChanged.connect(self._on_task_selected)
        self.task_list.itemChanged.connect(self._on_task_item_changed)
        self.add_task_btn.clicked.connect(self._on_new_task)
        self.clone_task_btn.clicked.connect(self._on_clone_task)
        self.delete_task_btn.clicked.connect(self._on_delete_task)
        self.save_task_btn.clicked.connect(self._on_save_current_task)
        self.reset_form_btn.clicked.connect(self._reset_form)
        self.add_time_btn.clicked.connect(self._on_add_time)
        self.del_time_btn.clicked.connect(self._on_del_time)
        self.add_date_btn.clicked.connect(self._on_add_date)
        self.del_date_btn.clicked.connect(self._on_del_date)
        self.repeat_mode_combo.currentIndexChanged.connect(self._on_repeat_mode_changed)
        self.attach_pick_btn.clicked.connect(self._on_pick_attachment)
        self.attach_clear_btn.clicked.connect(self._on_clear_attachment)
        self.sched_order_up_btn.clicked.connect(lambda: self._move_sched_order_item(-1))
        self.sched_order_down_btn.clicked.connect(lambda: self._move_sched_order_item(1))
        self.sched_order_list.itemChanged.connect(self._on_sched_order_item_changed)
        self.region_pick_btn.clicked.connect(self._on_pick_region_cloud)
        self.region_read_btn.clicked.connect(self._on_read_region_sheets)
        self.region_cloud_edit.textChanged.connect(self._on_region_cloud_text_changed)
        self.sched_at_check.toggled.connect(self._on_sched_at_toggled)
        self.sched_at_read_btn.clicked.connect(self._on_sched_read_members)
        self._update_region_controls()
        self.kind_combo.currentIndexChanged.connect(self._on_kind_changed)
        self.profile_add_btn.clicked.connect(self._on_add_profiles)
        self.profile_remove_btn.clicked.connect(self._on_remove_profile)
        self.profile_up_btn.clicked.connect(lambda: self._move_profile_item(-1))
        self.profile_down_btn.clicked.connect(lambda: self._move_profile_item(1))
        self.save_all_btn.clicked.connect(self._on_save_all)
        self.load_config_btn.clicked.connect(self._on_load_all)
        self.run_now_btn.clicked.connect(self._on_run_now)
        self.stop_send_btn.clicked.connect(self._on_stop_send)
        self.weather_settings_btn.clicked.connect(self._on_open_weather_settings)
        self._connect_form_dirty_signals()

    # ------------------------- 表单脏检测 -------------------------
    def _connect_form_dirty_signals(self):
        """所有表单控件改动 → 标记脏并自动果冻弹出「配置保存」面板。"""
        mark = self._mark_form_dirty
        self.name_edit.textChanged.connect(mark)
        self.enabled_check.stateChanged.connect(mark)
        self.repeat_mode_combo.currentIndexChanged.connect(mark)
        for cb in self.weekday_checks.values():
            cb.stateChanged.connect(mark)
        self.time_list.model().rowsInserted.connect(lambda *a: mark())
        self.time_list.model().rowsRemoved.connect(lambda *a: mark())
        self.date_list.model().rowsInserted.connect(lambda *a: mark())
        self.date_list.model().rowsRemoved.connect(lambda *a: mark())
        self.recipients_edit.textChanged.connect(mark)
        self.message_edit.textChanged.connect(mark)
        self.default_city_edit.textChanged.connect(mark)
        self.chat_delay_spin.valueChanged.connect(mark)
        self.send_interval_spin.valueChanged.connect(mark)
        self.keep_unlock_check.stateChanged.connect(mark)
        self.relock_check.stateChanged.connect(mark)
        self.minimize_check.stateChanged.connect(mark)
        self.sched_order_list.itemChanged.connect(lambda *a: mark())
        self.kind_combo.currentIndexChanged.connect(mark)
        self.sched_at_check.stateChanged.connect(mark)
        self.sched_at_members_edit.textChanged.connect(mark)
        self.sched_at_all_check.stateChanged.connect(mark)
        self.sched_at_mode_combo.currentIndexChanged.connect(mark)
        self.sched_agent_api_check.stateChanged.connect(mark)
        self.profile_list.model().rowsInserted.connect(lambda *a: mark())
        self.profile_list.model().rowsRemoved.connect(lambda *a: mark())

    def _mark_form_dirty(self, *_args):
        """表单被用户改动：置脏并自动弹出左侧配置保存区+右侧保存/重置操作区
        （程序填充阶段忽略）。"""
        if not self._form_ready or self._loading_form:
            return
        self._form_dirty = True
        if self.save_group.is_collapsed():
            self.save_group.set_collapsed(
                False, animate=True, accordion_close=False)
        if self.action_group.is_collapsed():
            self.action_group.set_collapsed(
                False, animate=True, accordion_close=False)

    def _clear_form_dirty(self):
        """保存/加载成功后清脏并自动收起保存区与操作区。"""
        self._form_dirty = False
        if not self.save_group.is_collapsed():
            self.save_group.set_collapsed(True, animate=True)
        if not self.action_group.is_collapsed():
            self.action_group.set_collapsed(True, animate=True)

    # ------------------------- 日志 -------------------------
    # 最大日志行数（交给 QTextDocument 原生裁剪，CPU/内存都更省）
    _MAX_LOG_LINES = 1200

    def _on_worker_log(self, message: str) -> None:
        # 主线程槽：接收 worker 线程通过 _worker_log_signal 投递的日志
        self.log(message)

    def log(self, message: str) -> None:
        # 只推送给 MainWindow 的底部全局日志坞，避免同一行在两个面板重复显示
        if self.log_callback:
            try:
                self.log_callback(message)
            except Exception:
                pass

    # ------------------------- 任务列表 -------------------------
    def reload_tasks(self):
        self.task_list.blockSignals(True)
        self.task_list.clear()
        tasks = self.store.load_all()
        self.tasks = {t.id: t for t in tasks}
        for t in tasks:
            item = QListWidgetItem(self._format_task_label(t))
            item.setData(Qt.ItemDataRole.UserRole, t.id)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(
                Qt.CheckState.Checked if t.enabled else Qt.CheckState.Unchecked
            )
            self.task_list.addItem(item)
        self.task_list.blockSignals(False)
        if tasks:
            self.task_list.setCurrentRow(0)
        else:
            self._reset_form()

    def _format_task_label(self, task: ScheduleTask) -> str:
        mark = "●" if task.enabled else "○"
        if task.repeat_mode == "daily":
            rule = "每天"
        elif task.repeat_mode == "once":
            dates = getattr(task, "run_dates", None) or []
            rule = f"一次: {'、'.join(dates) if dates else '未指定日期'}"
        else:
            days = ",".join(WEEKDAY_NAMES[d - 1] for d in task.days) if task.days else "未选"
            rule = f"每周: {days}"
        times = "、".join(task.times) if task.times else "(无时间点)"
        if getattr(task, "kind", "message") == "profiles":
            target = f"配置链:{len(task.profile_paths or [])}个"
        else:
            target = f"人数:{len(task.recipients)}"
        return f"{mark} {task.name}  | {rule} | {times} | {target}"

    def _current_task_id_from_list(self) -> Optional[str]:
        item = self.task_list.currentItem()
        if item is None:
            return None
        return item.data(Qt.ItemDataRole.UserRole)

    def _on_task_selected(self, current, previous):
        tid = None
        if current:
            tid = current.data(Qt.ItemDataRole.UserRole)
        if not tid or tid not in self.tasks:
            self.current_task_id = None
            return
        self.current_task_id = tid
        self._load_task_to_form(self.tasks[tid])

    def _on_task_item_changed(self, item):
        tid = item.data(Qt.ItemDataRole.UserRole)
        if not tid:
            return
        task = self.tasks.get(tid)
        if not task:
            return
        new_enabled = item.checkState() == Qt.CheckState.Checked
        if task.enabled == new_enabled:
            return
        task.enabled = new_enabled
        self.store.save(task)
        self.tasks[tid] = task
        self.task_list.blockSignals(True)
        try:
            item.setText(self._format_task_label(task))
        finally:
            self.task_list.blockSignals(False)
        self.log(f"[定时] {task.name} 已{'启用' if new_enabled else '禁用'}")

    def _load_task_to_form(self, task: ScheduleTask):
        # 程序化填充：屏蔽脏信号，避免加载已有任务也弹出保存区
        self._loading_form = True
        try:
            self.name_edit.setText(task.name)
            self.enabled_check.setChecked(task.enabled)
            mode_index = {"daily": 0, "weekly": 1, "once": 2}.get(
                getattr(task, "repeat_mode", "daily"), 0
            )
            self.repeat_mode_combo.setCurrentIndex(mode_index)
            self.date_list.clear()
            for rd in (getattr(task, "run_dates", None) or []):
                self.date_list.addItem(rd)
            for d, cb in self.weekday_checks.items():
                cb.setChecked(d in set(task.days))
            self.time_list.clear()
            for slot in task.times:
                self.time_list.addItem(slot)
            self.recipients_edit.setPlainText("\n".join(task.recipients))
            self.message_edit.setPlainText(task.message)
            self.chat_delay_spin.setValue(task.chat_delay)
            self.send_interval_spin.setValue(task.send_interval)
            self.default_city_edit.setText(task.default_city or "")
            self.keep_unlock_check.setChecked(bool(getattr(task, "keep_unlocked", False)))
            self.relock_check.setChecked(bool(getattr(task, "relock_after", False)))
            self.minimize_check.setChecked(bool(getattr(task, "minimize_after", True)))
            self.attachment_edit.setText(getattr(task, "attachment", "") or "")
            # 在线表格指定区域截图（旧任务无此配置时为空）
            region_cfg = getattr(task, "region", None) or {}
            self.region_cloud_edit.setText(
                str(region_cfg.get("cloud_file_id", "") or "")
            )
            self._region_cloud_name = str(
                region_cfg.get("cloud_file_name", "") or ""
            )
            self.region_cloud_edit.setToolTip(self._region_cloud_name)
            self.region_sheet_combo.blockSignals(True)
            self._set_region_sheet_value(str(region_cfg.get("sheet", "") or ""))
            self.region_sheet_combo.blockSignals(False)
            self.region_range_edit.setText(
                str(region_cfg.get("range", "") or "")
            )
            # 群聊 @（旧任务无此配置时为关闭）
            self.sched_at_check.setChecked(bool(getattr(task, "at_enabled", False)))
            self.sched_at_members_edit.setText(
                str(getattr(task, "at_members", "") or "")
            )
            self.sched_at_all_check.setChecked(bool(getattr(task, "at_all", False)))
            mode = "first" if str(getattr(task, "at_attach", "text")) == "first" else "text"
            mi = self.sched_at_mode_combo.findData(mode)
            self.sched_at_mode_combo.setCurrentIndex(mi if mi >= 0 else 0)
            self._on_sched_at_toggled(self.sched_at_check.isChecked())
            self.sched_agent_api_check.setChecked(
                bool(getattr(task, "agent_api", False))
            )
            order = getattr(task, "send_order", None) or ["message"]
            # 附件为空时即使顺序里含 attachment 也不勾选
            if not self.attachment_edit.text().strip():
                order = [k for k in order if k != "attachment"]
                if "message" not in order:
                    order = ["message"] + order
            # 未配置在线表格时同样不勾选区域截图，避免保存时校验失败
            if not self.region_cloud_edit.text().strip():
                order = [k for k in order if k != "region"]
                if "message" not in order:
                    order = ["message"] + order
            self._set_sched_order(order)
            self._update_region_controls()
            kind = getattr(task, "kind", "message") or "message"
            kind_idx = 0
            for ki in range(self.kind_combo.count()):
                if self.kind_combo.itemData(ki) == kind:
                    kind_idx = ki
                    break
            self.kind_combo.setCurrentIndex(kind_idx)
            self._set_profile_paths(getattr(task, "profile_paths", None) or [])
            self._on_kind_changed()
            self._on_repeat_mode_changed(mode_index)
        finally:
            self._loading_form = False
        self._form_dirty = False
        # 加载已有任务 = 干净状态：自动收起保存区与操作区
        # （即时，避免连续切任务时动画打架）
        if not self.save_group.is_collapsed():
            self.save_group.set_collapsed(True)
        if not self.action_group.is_collapsed():
            self.action_group.set_collapsed(True)

    def _reset_form(self):
        self._loading_form = True
        try:
            self.current_task_id = None
            self.name_edit.clear()
            self.enabled_check.setChecked(True)
            self.repeat_mode_combo.setCurrentIndex(0)
            self.run_date_edit.setDate(QDate.currentDate())
            self.date_list.clear()
            for cb in self.weekday_checks.values():
                cb.setChecked(False)
            self.time_list.clear()
            self.time_edit.setTime(QTime(9, 0))
            self.recipients_edit.clear()
            self.message_edit.clear()
            self.chat_delay_spin.setValue(0.3)
            self.send_interval_spin.setValue(0.5)
            self.default_city_edit.clear()
            self.keep_unlock_check.setChecked(False)
            self.relock_check.setChecked(False)
            self.minimize_check.setChecked(True)
            self.attachment_edit.clear()
            self.region_cloud_edit.clear()
            self.region_cloud_edit.setToolTip("")
            self._region_cloud_name = ""
            self._set_region_sheet_value("")
            self.region_range_edit.clear()
            self.sched_at_check.setChecked(False)
            self.sched_at_members_edit.clear()
            self.sched_at_all_check.setChecked(False)
            self.sched_at_mode_combo.setCurrentIndex(0)
            self.sched_agent_api_check.setChecked(False)
            self._set_sched_order(["message"])
            self._update_region_controls()
            self.kind_combo.setCurrentIndex(0)
            self._set_profile_paths([])
            self._on_kind_changed()
        finally:
            self._loading_form = False
        self._form_dirty = False

    # ------------------------- 增删改 -------------------------
    def _on_new_task(self):
        self._reset_form()
        self.name_edit.setFocus()
        # 新任务 = 待保存的新配置：自动弹出左侧保存区+右侧操作区
        self._form_dirty = True
        if self.save_group.is_collapsed():
            self.save_group.set_collapsed(False, animate=True)
        if self.action_group.is_collapsed():
            self.action_group.set_collapsed(
                False, animate=True, accordion_close=False)

    def _on_clone_task(self):
        task = self._form_to_task(new_id=True)
        task.name = f"{task.name} - 副本"
        self.store.save(task)
        self.reload_tasks()
        self._select_task_by_id(task.id)
        self.log(f"[定时] 已复制任务: {task.name}")

    def _on_delete_task(self):
        tid = self._current_task_id_from_list()
        if not tid:
            QMessageBox.information(self, "提示", "请先选择要删除的任务")
            return
        task = self.tasks.get(tid)
        name = task.name if task else tid
        ans = QMessageBox.question(
            self,
            "删除确认",
            f"确定要删除任务「{name}」吗？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return
        if self.store.delete(tid):
            self.log(f"[定时] 已删除任务: {name}")
            self.reload_tasks()

    def _on_save_current_task(self):
        try:
            task = self._form_to_task(new_id=self.current_task_id is None)
        except ValueError as exc:
            QMessageBox.warning(self, "任务信息不完整", str(exc))
            return
        if self.current_task_id:
            task.id = self.current_task_id
        self.store.save(task)
        self.current_task_id = task.id
        self.log(f"[定时] 已保存任务: {task.name}")
        self.reload_tasks()
        self._select_task_by_id(task.id)
        # 保存成功：清脏并自动收起保存区
        self._clear_form_dirty()

    def _select_task_by_id(self, task_id):
        for i in range(self.task_list.count()):
            item = self.task_list.item(i)
            if item.data(Qt.ItemDataRole.UserRole) == task_id:
                self.task_list.setCurrentRow(i)
                return

    def _form_to_task(self, new_id: bool = True) -> ScheduleTask:
        name = self.name_edit.text().strip() or "未命名任务"
        repeat_mode = self.repeat_mode_combo.currentData()
        days: List[int] = []
        run_dates: List[str] = []
        if repeat_mode == "weekly":
            days = sorted([d for d, cb in self.weekday_checks.items() if cb.isChecked()])
            if not days:
                raise ValueError("每周模式请至少选择一个周几")
        elif repeat_mode == "once":
            from datetime import datetime as _dt
            for i in range(self.date_list.count()):
                d = self.date_list.item(i).text().strip()
                try:
                    _dt.strptime(d, "%Y-%m-%d")
                except ValueError:
                    continue
                if d not in run_dates:
                    run_dates.append(d)
            if not run_dates:
                raise ValueError("请至少添加一个执行日期")
        times: List[str] = []
        for i in range(self.time_list.count()):
            slot = _normalize_time(self.time_list.item(i).text())
            if slot and slot not in times:
                times.append(slot)
        if not times:
            raise ValueError("请至少添加一个发送时间点")
        kind = self.kind_combo.currentData() or "message"
        profile_paths = self._profile_paths_in_list()
        recipients = []
        message = ""
        attachment = ""
        send_order = ["message"]
        region = {}
        if kind == "profiles":
            if not profile_paths:
                raise ValueError("请至少添加一个要执行的配置文件")
        else:
            recipients = _parse_recipients(self.recipients_edit.toPlainText())
            if not recipients:
                raise ValueError("请至少填写一个接收人(好友名/群名)")
            message = self.message_edit.toPlainText()
            if not message.strip():
                raise ValueError("请填写自定义文字消息")
            attachment = self.attachment_edit.text().strip()
            send_order = self._get_sched_order()
            if "region" in send_order:
                raw_cloud = self.region_cloud_edit.text().strip()
                if not raw_cloud:
                    raise ValueError(
                        "勾选了「在线表格截图」，请填写或选择在线表格"
                    )
                try:
                    cloud_token = parse_file_input(raw_cloud)
                except WpsCloudError as exc:
                    raise ValueError(f"在线表格链接/ID 无效: {exc}")
                region = {
                    "cloud_file_id": cloud_token,
                    "cloud_file_name": self._region_cloud_name or "",
                    "sheet": self._region_sheet_value(),
                    "range": self.region_range_edit.text().strip(),
                }
        task = ScheduleTask(
            id=_new_task_id() if new_id else (self.current_task_id or _new_task_id()),
            name=name,
            enabled=self.enabled_check.isChecked(),
            repeat_mode=repeat_mode,
            days=days,
            run_dates=run_dates,
            times=times,
            recipients=recipients,
            message=message,
            chat_delay=float(self.chat_delay_spin.value()),
            send_interval=float(self.send_interval_spin.value()),
            default_city=self.default_city_edit.text().strip(),
            keep_unlocked=self.keep_unlock_check.isChecked(),
            relock_after=self.relock_check.isChecked(),
            minimize_after=self.minimize_check.isChecked(),
            attachment=attachment,
            region=region,
            send_order=send_order,
            at_enabled=self.sched_at_check.isChecked(),
            at_members=self.sched_at_members_edit.text().strip(),
            at_all=self.sched_at_all_check.isChecked(),
            at_attach=str(self.sched_at_mode_combo.currentData() or "text"),
            agent_api=self.sched_agent_api_check.isChecked(),
            kind=kind,
            profile_paths=profile_paths,
        )
        return task

    # ------------------------- 发送顺序 -------------------------
    def _get_sched_order(self):
        order = []
        for i in range(self.sched_order_list.count()):
            item = self.sched_order_list.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                order.append(item.data(Qt.ItemDataRole.UserRole))
        if "message" not in order:
            order.append("message")
        return order

    def _find_sched_order_item(self, key):
        for i in range(self.sched_order_list.count()):
            item = self.sched_order_list.item(i)
            if item.data(Qt.ItemDataRole.UserRole) == key:
                return i, item
        return -1, None

    def _set_sched_item_checked(self, key, checked):
        _idx, item = self._find_sched_order_item(key)
        if item is None:
            return
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        if item.checkState() != state:
            self.sched_order_list.blockSignals(True)
            try:
                item.setCheckState(state)
            finally:
                self.sched_order_list.blockSignals(False)

    def _set_sched_order(self, order_keys):
        label_map = dict(self._SCHED_ORDER_ITEMS)
        self.sched_order_list.blockSignals(True)
        try:
            self.sched_order_list.clear()
            enabled = set(order_keys)
            ordered = list(order_keys)
            for key, _label in self._SCHED_ORDER_ITEMS:
                if key not in enabled and key not in ordered:
                    ordered.append(key)
            for key in ordered:
                item = QListWidgetItem(label_map.get(key, key))
                item.setData(Qt.ItemDataRole.UserRole, key)
                item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                item.setCheckState(
                    Qt.CheckState.Checked if key in enabled else Qt.CheckState.Unchecked
                )
                self.sched_order_list.addItem(item)
        finally:
            self.sched_order_list.blockSignals(False)

    def _move_sched_order_item(self, delta):
        row = self.sched_order_list.currentRow()
        if row < 0:
            return
        target = row + delta
        if target < 0 or target >= self.sched_order_list.count():
            return
        item = self.sched_order_list.takeItem(row)
        self.sched_order_list.insertItem(target, item)
        self.sched_order_list.setCurrentRow(target)
        self._mark_form_dirty()

    def _on_sched_order_item_changed(self, _item):
        # 消息文字是定时任务的根本，若被取消勾选则提示并恢复勾选
        _idx, msg_item = self._find_sched_order_item("message")
        if msg_item is not None and msg_item.checkState() != Qt.CheckState.Checked:
            self.sched_order_list.blockSignals(True)
            try:
                msg_item.setCheckState(Qt.CheckState.Checked)
            finally:
                self.sched_order_list.blockSignals(False)
            self.log("[定时] 消息文字为必发项，已保持勾选")
        self._update_region_controls()

    def _update_region_controls(self):
        """在线表格截图的输入项仅在勾选「在线表格截图」时可编辑。"""
        _idx, item = self._find_sched_order_item("region")
        enabled = item is not None and item.checkState() == Qt.CheckState.Checked
        for w in (self.region_cloud_edit, self.region_pick_btn,
                  self.region_sheet_combo, self.region_read_btn,
                  self.region_range_edit):
            w.setEnabled(enabled)

    def _on_pick_region_cloud(self):
        """从金山云文档列表中选择在线表格（复用数据发送页的列表与选择框）。"""
        store = WpsOAuthStore()
        if not store.is_configured():
            QMessageBox.warning(
                self, "未配置凭证",
                "请先到「数据发送」页 → 在线文档 → Cookie 凭证设置，"
                "粘贴浏览器里的 wps_sid",
            )
            return
        self.region_pick_btn.setEnabled(False)
        worker = WpsFileListWorker(store)
        self._region_cloud_worker = worker
        worker.signals.result.connect(self._on_region_cloud_files)
        worker.signals.error.connect(self._on_region_cloud_error)
        worker.finished.connect(worker.deleteLater)
        worker.start()

    def _on_region_cloud_files(self, result):
        self.region_pick_btn.setEnabled(True)
        files = (result or {}).get("files") or []
        if not files:
            QMessageBox.information(
                self, "在线表格",
                "未获取到在线表格文件（账号下需要存在 xlsx/xls/et 在线表格）",
            )
            return
        dialog = CloudFilePickerDialog(files, self)
        if dialog.exec() == QDialog.DialogCode.Accepted and dialog.selected:
            name, file_id, group_id = dialog.selected
            token = f"{group_id}:{file_id}" if group_id else file_id
            self._region_cloud_name = name
            self.region_cloud_edit.setText(token)
            self.region_cloud_edit.setToolTip(name)
            self._mark_form_dirty()

    def _on_region_cloud_text_changed(self, _text):
        """更换在线表格后清空旧的工作表选择，避免选到另一个文件的表名。"""
        if getattr(self, "_loading_form", False):
            return
        if self.region_sheet_combo.count() > 1:
            self._set_region_sheet_value("")

    def _on_region_cloud_error(self, error):
        self.region_pick_btn.setEnabled(True)
        QMessageBox.warning(self, "获取在线表格失败", str(error))

    # ------------------------- 在线表格工作表读取 -------------------------
    def _region_sheet_value(self):
        data = self.region_sheet_combo.currentData()
        return str(data or "").strip()

    def _set_region_sheet_value(self, name):
        """回填工作表下拉：保留配置里的自定义名称，即使当前还没读取过列表。"""
        name = str(name or "").strip()
        self.region_sheet_combo.blockSignals(True)
        try:
            self.region_sheet_combo.clear()
            self.region_sheet_combo.addItem("（第一个工作表）", "")
            if name:
                self.region_sheet_combo.addItem(name, name)
            idx = self.region_sheet_combo.findData(name) if name else 0
            self.region_sheet_combo.setCurrentIndex(idx if idx >= 0 else 0)
        finally:
            self.region_sheet_combo.blockSignals(False)

    def _on_read_region_sheets(self):
        """读取在线表格的工作表列表，供下拉选择（与手动发送页选表逻辑一致）。"""
        raw = self.region_cloud_edit.text().strip()
        if not raw:
            QMessageBox.warning(self, "提示", "请先填写或选择在线表格")
            return
        try:
            cloud_token = parse_file_input(raw)
        except WpsCloudError as exc:
            QMessageBox.warning(self, "在线表格链接/ID 无效", str(exc))
            return
        if not WpsOAuthStore().is_configured():
            QMessageBox.warning(
                self, "未配置凭证",
                "请先到「数据发送」页 → 在线文档 → Cookie 凭证设置，"
                "粘贴浏览器里的 wps_sid",
            )
            return
        self.region_read_btn.setEnabled(False)
        self.region_read_btn.setText("读取中…")
        prev_sheet = self._region_sheet_value()
        worker = CloudExcelReadWorker(
            cloud_token, getattr(self, "_region_cloud_name", "") or ""
        )
        self._region_sheet_worker = worker
        worker.signals.log.connect(self.log)
        worker.signals.result.connect(
            lambda result: self._on_region_sheets_loaded(result, prev_sheet))
        worker.signals.error.connect(self._on_region_sheets_error)
        worker.finished.connect(worker.deleteLater)
        worker.start()

    def _on_region_sheets_loaded(self, result, prev_sheet=""):
        self.region_read_btn.setEnabled(True)
        self.region_read_btn.setText("读取")
        names = [str(n) for n in ((result or {}).get("sheet_names") or []) if str(n).strip()]
        self.region_sheet_combo.blockSignals(True)
        try:
            self.region_sheet_combo.clear()
            self.region_sheet_combo.addItem("（第一个工作表）", "")
            for name in names:
                self.region_sheet_combo.addItem(name, name)
            want = prev_sheet if prev_sheet in names else ""
            idx = self.region_sheet_combo.findData(want) if want else 0
            self.region_sheet_combo.setCurrentIndex(idx if idx >= 0 else 0)
        finally:
            self.region_sheet_combo.blockSignals(False)
        self.log(f"[定时] 已读取在线表格工作表: {', '.join(names) or '无'}")
        self._mark_form_dirty()

    def _on_region_sheets_error(self, error):
        self.region_read_btn.setEnabled(True)
        self.region_read_btn.setText("读取")
        QMessageBox.warning(self, "读取工作表失败", str(error))

    def _on_sched_at_toggled(self, enabled):
        """定时任务 @ 开关：联动成员输入框与 @所有人/@位置。"""
        self.sched_at_members_edit.setEnabled(bool(enabled))
        self.sched_at_all_check.setEnabled(bool(enabled))
        self.sched_at_mode_combo.setEnabled(bool(enabled))
        if getattr(self, "sched_at_read_btn", None) is not None:
            self.sched_at_read_btn.setEnabled(bool(enabled))

    def _on_sched_read_members(self):
        """从 Agent WeChat API 读取群成员，多选后追加到定时任务 @成员。"""
        hint = ""
        text = self.recipients_edit.toPlainText().strip()
        if text:
            hint = re.split(r"[/;、，,\s]+", text)[0].strip()
        dlg = AgentGroupMemberPicker(hint, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        names = dlg.selected_names()
        if not names:
            return
        existing = [p.strip() for p in re.split(
            r"[/;、，,]", self.sched_at_members_edit.text()) if p.strip()]
        for name in names:
            if name not in existing:
                existing.append(name)
        self.sched_at_members_edit.setText(" / ".join(existing))
        if not self.sched_at_check.isChecked():
            self.sched_at_check.setChecked(True)
        self.log(f"[定时] 已读取并填入 @成员: {'、'.join(names)}")

    @staticmethod
    def _sched_at_args(task_like):
        """任务级 @ 配置 → (成员列表, @所有人, @位置)。"""
        if not bool(getattr(task_like, "at_enabled", False)):
            return [], False, "text"
        raw = str(getattr(task_like, "at_members", "") or "")
        members = [p.strip() for p in re.split(r"[/;、，,]", raw) if p.strip()]
        attach = "first" if str(getattr(task_like, "at_attach", "text")) == "first" else "text"
        return members, bool(getattr(task_like, "at_all", False)), attach

    # ------------------------- 任务类型 / 配置链 -------------------------
    def _on_kind_changed(self, _index=None):
        is_profiles = self.kind_combo.currentData() == "profiles"
        self.profile_panel.setVisible(is_profiles)
        self.message_panel.setVisible(not is_profiles)

    def _profile_paths_in_list(self):
        paths = []
        for i in range(self.profile_list.count()):
            p = self.profile_list.item(i).data(Qt.ItemDataRole.UserRole)
            if p:
                paths.append(str(p))
        return paths

    def _on_add_profiles(self):
        try:
            from modules.config_manager import ConfigManager
            start_dir = str(ConfigManager().profile_dir)
            if not os.path.isdir(start_dir):
                start_dir = os.path.expanduser("~")
        except Exception:
            start_dir = os.path.expanduser("~")
        paths, _ = QFileDialog.getOpenFileNames(
            self,
            "选择一个或多个数据发送配置（可多选，按选择顺序链式执行）",
            start_dir,
            "数据发送配置 (*.json)",
        )
        if not paths:
            return
        existing = set(self._profile_paths_in_list())
        for p in paths:
            p = os.path.normpath(str(p))
            if p in existing:
                continue
            existing.add(p)
            item = QListWidgetItem(
                f"{self.profile_list.count() + 1}. {os.path.basename(p)}"
            )
            item.setData(Qt.ItemDataRole.UserRole, p)
            item.setToolTip(p)
            self.profile_list.addItem(item)
        self._mark_form_dirty()

    def _on_remove_profile(self):
        for item in list(self.profile_list.selectedItems()):
            self.profile_list.takeItem(self.profile_list.row(item))
        self._renumber_profile_items()
        self._mark_form_dirty()

    def _move_profile_item(self, delta):
        row = self.profile_list.currentRow()
        if row < 0:
            return
        target = row + delta
        if target < 0 or target >= self.profile_list.count():
            return
        item = self.profile_list.takeItem(row)
        self.profile_list.insertItem(target, item)
        self.profile_list.setCurrentRow(target)
        self._renumber_profile_items()
        self._mark_form_dirty()

    def _renumber_profile_items(self):
        for i in range(self.profile_list.count()):
            item = self.profile_list.item(i)
            p = item.data(Qt.ItemDataRole.UserRole) or ""
            item.setText(f"{i + 1}. {os.path.basename(str(p))}")

    def _set_profile_paths(self, paths):
        self.profile_list.clear()
        for p in paths or []:
            p = os.path.normpath(str(p))
            item = QListWidgetItem(
                f"{self.profile_list.count() + 1}. {os.path.basename(p)}"
            )
            item.setData(Qt.ItemDataRole.UserRole, p)
            item.setToolTip(p)
            self.profile_list.addItem(item)

    # ------------------------- 附加文件 -------------------------
    def _on_pick_attachment(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择附加文件(文件/图片)",
            "",
            "常用文件 (*.png *.jpg *.jpeg *.gif *.bmp *.webp *.pdf *.doc *.docx *.xls *.xlsx *.ppt *.pptx *.txt *.zip *.rar *.7z);;所有文件 (*.*)",
        )
        if path:
            self.attachment_edit.setText(path)
            self._set_sched_item_checked("attachment", True)
            self._mark_form_dirty()

    def _on_clear_attachment(self):
        self.attachment_edit.clear()
        self._set_sched_item_checked("attachment", False)
        self._mark_form_dirty()

    # ------------------------- 重复模式/时间点 -------------------------
    def _on_repeat_mode_changed(self, index):
        mode = self.repeat_mode_combo.currentData()
        weekly = mode == "weekly"
        once = mode == "once"
        self.weekday_group_box.setEnabled(weekly)
        self.date_group_box.setVisible(once)

    def _on_add_time(self):
        t = self.time_edit.time().toString("HH:mm")
        slot = _normalize_time(t)
        if not slot:
            return
        for i in range(self.time_list.count()):
            if self.time_list.item(i).text() == slot:
                return
        self.time_list.addItem(slot)

    def _on_del_time(self):
        for item in list(self.time_list.selectedItems()):
            self.time_list.takeItem(self.time_list.row(item))

    def _on_add_date(self):
        d = self.run_date_edit.date().toString("yyyy-MM-dd")
        for i in range(self.date_list.count()):
            if self.date_list.item(i).text() == d:
                return
        self.date_list.addItem(d)

    def _on_del_date(self):
        for item in list(self.date_list.selectedItems()):
            self.date_list.takeItem(self.date_list.row(item))

    # ------------------------- 配置保存/加载（独立 JSON 文件）-------------------------
    def _collect_all_tasks(self):
        # 先把当前编辑中的任务表单保存到内存中再导出？不，只导出已保存的列表
        return self.store.load_all()

    def _on_save_all(self):
        path, _ = QFileDialog.getSaveFileName(
            self,
            "保存定时发送配置",
            os.path.join(os.path.expanduser("~"), "定时发送配置.json"),
            "JSON 配置 (*.json)",
        )
        if not path:
            return
        tasks = self._collect_all_tasks()
        data = {
            "version": 1,
            "type": "schedule_profile",
            "saved_at": "",
            "tasks": [t.to_dict() for t in tasks],
        }
        try:
            from modules.schedule_manager import _write_json
            from datetime import datetime
            data["saved_at"] = datetime.now().isoformat(timespec="seconds")
            _write_json(path, data)
        except Exception as exc:
            QMessageBox.critical(self, "保存失败", str(exc))
            return
        self.log(f"[定时] 配置已保存到: {path}")
        QMessageBox.information(self, "保存成功", f"已保存 {len(tasks)} 个定时任务配置")
        # 保存成功：清脏并自动收起保存区
        self._clear_form_dirty()

    def _on_load_all(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "加载定时发送配置", "", "JSON 配置 (*.json)"
        )
        if not path:
            return
        try:
            import json
            with open(path, "r", encoding="utf-8") as fp:
                raw = json.load(fp)
            items = raw.get("tasks") if isinstance(raw, dict) else None
            if not isinstance(items, list):
                raise ValueError("配置文件中没有 tasks 列表")
            loaded = [ScheduleTask.from_dict(it) for it in items]
        except Exception as exc:
            QMessageBox.critical(self, "加载失败", f"读取配置失败: {exc}")
            return
        ans = QMessageBox.question(
            self,
            "导入方式",
            "是否覆盖现有定时任务？\n选择【是】=覆盖；【否】=追加。",
            QMessageBox.StandardButton.Yes
            | QMessageBox.StandardButton.No
            | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Cancel,
        )
        if ans == QMessageBox.StandardButton.Cancel:
            return
        overwrite = ans == QMessageBox.StandardButton.Yes
        if overwrite:
            for old in self.store.load_all():
                self.store.delete(old.id)
        for t in loaded:
            # 避免 ID 冲突时覆盖，统一生成新 ID
            t.id = _new_task_id()
            self.store.save(t)
        self.reload_tasks()
        self.log(f"[定时] 已导入 {len(loaded)} 个任务配置: {os.path.basename(path)}")
        QMessageBox.information(self, "导入成功", f"已导入 {len(loaded)} 个定时任务")
        # 加载完成 = 干净状态：收起保存区与操作区
        self._form_dirty = False
        if not self.save_group.is_collapsed():
            self.save_group.set_collapsed(True)
        if not self.action_group.is_collapsed():
            self.action_group.set_collapsed(True)

    # ------------------------- 立即执行 -------------------------
    def _on_run_now(self):
        if self.send_worker and self.send_worker.isRunning():
            QMessageBox.information(self, "提示", "已有定时发送正在进行中")
            return
        # 与手动表格发送/后台定时触发互斥：共用微信单例，不能并发驱动 wxauto
        mw = self.window()
        if mw is not None and hasattr(mw, "_is_other_send_running"):
            try:
                if mw._is_other_send_running(exclude=self.send_worker):
                    QMessageBox.information(
                        self,
                        "提示",
                        "微信正在执行其他发送任务（手动发送或定时任务），请等待完成后再执行",
                    )
                    return
            except Exception:
                pass
        tid = self._current_task_id_from_list()
        if not tid:
            QMessageBox.information(self, "提示", "请先选择要执行的任务")
            return
        task = self.tasks.get(tid)
        if not task:
            return
        # 保存当前表单到任务（保留用户临时修改）
        try:
            current = self._form_to_task(new_id=False)
            current.id = task.id
        except ValueError as exc:
            QMessageBox.warning(self, "任务信息不完整", str(exc))
            return

        # 关键：worker 在子线程里调用 log_callback，不能直接碰 QWidget。
        # 这里把日志投递切回主线程，避免跨线程访问控件导致的偶发崩溃/挂起。
        worker = self._build_schedule_worker(current, agent_source=task)
        self._launch_worker(worker, current)

    def _build_schedule_worker(self, current, agent_source=None):
        """按任务配置创建发送 worker（配置链或普通消息任务）。"""
        if getattr(current, "kind", "message") == "profiles":
            return ProfileChainWorker(
                profile_paths=list(current.profile_paths or []),
                log_callback=self._worker_log_signal.emit,
                minimize_after=getattr(current, "minimize_after", True),
            )
        _at_members, _at_all, _at_attach = self._sched_at_args(current)
        agent_task = agent_source if agent_source is not None else current
        return ScheduleSendWorker(
            recipients=current.recipients,
            message=current.message,
            chat_delay=current.chat_delay,
            send_interval=current.send_interval,
            log_callback=self._worker_log_signal.emit,
            default_city=current.default_city,
            minimize_after=getattr(current, "minimize_after", True),
            attachment=getattr(current, "attachment", "") or "",
            send_order=list(getattr(current, "send_order", None) or ["message"]),
            region_spec=getattr(current, "region", None) or {},
            at_members=_at_members,
            at_all=_at_all,
            at_attach=_at_attach,
            agent_api=bool(getattr(agent_task, "agent_api", False)),
        )

    def _launch_worker(self, worker, current):
        """启动已创建好的定时发送 worker，并接管进度/按钮状态。"""
        # 保存任务配置供完成回调使用
        self._current_run_task = current

        worker.finished_with_result.connect(self._on_send_finished)
        # 让 QThread 自动回收 C++ 对象，避免反复启动后 Qt 对象堆积
        worker.finished.connect(lambda: self._cleanup_schedule_worker_after(worker))
        self.send_worker = worker
        self.stop_send_btn.setEnabled(True)
        self.run_now_btn.setEnabled(False)

        # 按任务配置启动防锁定守护
        if getattr(current, "keep_unlocked", False):
            mw = self.window()
            if mw and hasattr(mw, "workstation_guard"):
                if not mw.workstation_guard.is_running():
                    mw.workstation_guard.start()
                    self.log(f"[定时] 任务「{current.name}」已开启防锁定守护")

        self.log(f"[定时] 立即执行任务: {current.name}")
        if self.worker_created_cb:
            try:
                self.worker_created_cb(worker)
            except Exception:
                pass
        worker.start()

    def start_task_now(self, task):
        """无弹窗启动指定定时任务（供局域网网页复用）。

        返回 ``(ok, message)``；与手动发送/其他定时任务互斥，busy 时返回 False。
        """
        if self.send_worker and self.send_worker.isRunning():
            return False, "已有定时发送正在进行中，请稍候"
        mw = self.window()
        if mw is not None and hasattr(mw, "_is_other_send_running"):
            try:
                if mw._is_other_send_running(exclude=self.send_worker):
                    return False, "微信正在执行其他发送任务，请等待完成后再执行"
            except Exception:
                pass
        if task is None:
            return False, "任务不存在"
        try:
            worker = self._build_schedule_worker(task)
        except Exception as exc:
            return False, f"创建任务失败：{exc}"
        self._launch_worker(worker, task)
        return True, f"已开始执行任务「{task.name}」"

    def _cleanup_schedule_worker_after(self, worker):
        try:
            if worker is self.send_worker:
                # finished 之后已经 isRunning() == False，可以安全解除引用
                self.send_worker = None
        finally:
            try:
                worker.deleteLater()
            except Exception:
                pass

    def _on_stop_send(self):
        stopped_any = False
        if self.send_worker and self.send_worker.isRunning():
            self.send_worker.stop()
            stopped_any = True
        # 调度器后台触发的 worker（可能是长时间运行的配置链）也要能停
        mw = self.window()
        main_worker = getattr(mw, "_schedule_worker", None) if mw is not None else None
        if main_worker is not None:
            try:
                if main_worker.isRunning() and hasattr(main_worker, "stop"):
                    main_worker.stop()
                    stopped_any = True
            except Exception:
                pass
        if stopped_any:
            self.log("[定时] 已请求停止当前发送")

    def _on_send_finished(self, success: int, failed: int, failed_recipients: list):
        self.stop_send_btn.setEnabled(False)
        self.run_now_btn.setEnabled(True)
        self.log(f"[定时] 本轮完成，成功: {success}，失败: {failed}")
        for line in _failed_name_lines(failed_recipients):
            self.log(line)
        # Toast 通知（立即执行完成）
        mw = self.window()
        try:
            ToastNotification.finish_progress(
                getattr(getattr(self, "send_worker", None), "progress_toast", None),
                "发送完成",
                f"成功 {success}，失败 {failed}",
                success=(failed == 0),
                duration=5000, parent=mw)
        except Exception:
            pass
        # 强制兜底恢复标题/任务栏：立即执行路径同样不依赖进度信号是否正确到达
        mw = self.window()
        if mw is not None and hasattr(mw, "_force_finish_schedule_progress"):
            try:
                mw._force_finish_schedule_progress(failed, success)
            except Exception:
                pass
        if failed:
            # 日志已常驻底部：有失败时让底部日志坞呼吸高亮提示
            mw = self.window()
            if mw is not None and hasattr(mw, "_expand_log_on_failure"):
                try:
                    mw._expand_log_on_failure()
                except Exception:
                    pass
        # 按任务配置决定是否发送后锁定
        task = getattr(self, "_current_run_task", None)
        if task and getattr(task, "relock_after", False):
            if mw and hasattr(mw, "workstation_guard"):
                try:
                    mw.workstation_guard.maybe_relock_after_task(mw.schedule_store)
                except Exception:
                    pass

    # ------------------------- 天气设置 -------------------------
    def _on_open_weather_settings(self):
        from modules import weather_fetcher
        dlg = QDialog(self)
        dlg.setWindowTitle("天气设置 - 和风天气 API")
        dlg.setMinimumWidth(480)
        layout = QVBoxLayout(dlg)

        cfg = weather_fetcher.load_weather_config()

        layout.addWidget(QLabel("和风天气 API Key:"))
        key_edit = QLineEdit(cfg.get("api_key", ""))
        key_edit.setEchoMode(QLineEdit.EchoMode.Password)
        key_edit.setPlaceholderText("在和风天气控制台 https://console.qweather.com 获取")
        layout.addWidget(key_edit)

        layout.addWidget(QLabel("接入域名(免费版 devapi.qweather.com，商业版 api.qweather.com):"))
        url_edit = QLineEdit(cfg.get("base_url", weather_fetcher.DEFAULT_BASE_URL))
        url_edit.setPlaceholderText(weather_fetcher.DEFAULT_BASE_URL)
        layout.addWidget(url_edit)

        layout.addWidget(QLabel("全局默认城市(任务表单里没填默认城市时用此):"))
        city_edit = QLineEdit(cfg.get("default_city", ""))
        city_edit.setPlaceholderText("如：北京 / 上海 / 杭州")
        layout.addWidget(city_edit)

        result_label = QLabel("")
        result_label.setWordWrap(True)
        layout.addWidget(result_label)

        btn_row = QHBoxLayout()
        test_btn = QPushButton("测试连接")
        save_btn = QPushButton("💾 保存")
        cancel_btn = QPushButton("取消")
        btn_row.addWidget(test_btn)
        btn_row.addStretch()
        btn_row.addWidget(save_btn)
        btn_row.addWidget(cancel_btn)
        layout.addLayout(btn_row)

        # 测试连接状态：防重复点击 + 对话框关闭后回调安全处理
        test_state = {"running": False, "sig": None}

        def on_test():
            # 重入保护：测试进行中直接忽略后续点击（按钮也已置灰，双保险）
            if test_state["running"]:
                return
            if not dlg.isVisible():
                return
            test_city = city_edit.text().strip() or "北京"
            base_url = url_edit.text().strip()
            api_key = key_edit.text().strip()
            self.log(f"[天气] 开始测试连接：city={test_city} url={base_url}")
            # 防止重复点击 + 网络请求放后台线程，避免阻塞主线程导致界面卡死
            test_state["running"] = True
            test_btn.setEnabled(False)
            test_btn.setText("测试中...")
            result_label.setText("正在测试连接，请稍候（最多约 8 秒）...")

            class _TestSignal(QObject):
                done = pyqtSignal(bool, str)
                log = pyqtSignal(str)

            sig = _TestSignal()
            test_state["sig"] = sig

            def on_log(msg):
                try:
                    self.log(f"[天气] {msg}")
                except Exception:
                    pass

            def on_done(ok, m):
                # 回调到达时对话框可能已关闭，控件已销毁——整段保护
                try:
                    if dlg.isVisible():
                        color = "#2e7d32" if ok else "#c62828"
                        result_label.setText(f'<span style="color:{color}">{m}</span>')
                        result_label.setTextFormat(Qt.TextFormat.RichText)
                        test_btn.setEnabled(True)
                        test_btn.setText("测试连接")
                except Exception:
                    pass
                test_state["running"] = False
                test_state["sig"] = None
                try:
                    sig.deleteLater()
                except Exception:
                    pass

            sig.log.connect(on_log)
            sig.done.connect(on_done)

            def _worker():
                try:
                    ok, m = weather_fetcher.test_connection(
                        api_key,
                        base_url,
                        test_city,
                        log_fn=lambda msg: sig.log.emit(str(msg)),
                    )
                except Exception as exc:
                    ok, m = False, f"测试异常: {exc}"
                    try:
                        sig.log.emit(str(m))
                    except Exception:
                        pass
                try:
                    sig.done.emit(bool(ok), str(m))
                except Exception:
                    pass

            threading.Thread(target=_worker, daemon=True, name="WeatherTest").start()

        def on_save():
            try:
                weather_fetcher.save_weather_config(
                    api_key=key_edit.text().strip(),
                    base_url=url_edit.text().strip(),
                    default_city=city_edit.text().strip(),
                )
                self.log("[定时] 天气配置已保存")
                dlg.accept()
            except Exception as exc:
                QMessageBox.critical(self, "保存失败", str(exc))

        test_btn.clicked.connect(on_test)
        save_btn.clicked.connect(on_save)
        cancel_btn.clicked.connect(dlg.reject)
        dlg.exec()


def _parse_recipients(text: str) -> List[str]:
    recipients: List[str] = []
    if not text:
        return recipients
    raw = str(text).replace("，", ",").replace(";", ",").replace("；", ",")
    for line in raw.splitlines():
        for part in line.split(","):
            name = part.strip()
            if name and name not in recipients:
                recipients.append(name)
    return recipients


class MonitorTab(QWidget):
    """📡 监控 标签页：本地目录监控 → 筛选/增量对比 → 推送微信。

    任务列表(左) + 编辑表单(右，芯片排面板)。持有一个常驻轮询 MonitorWorker，
    可手动"立即执行一次"。日志经信号投递回主线程写入面板与 app.log。
    """

    # worker 线程日志 → 信号投递回主线程再写面板（遵循 ScheduleTab 跨线程惯例）
    _worker_log_signal = pyqtSignal(str)

    def __init__(self, store: MonitorManager, parent=None):
        super().__init__(parent)
        self.store = store
        self.tasks: Dict[str, MonitorTask] = {}
        self.current_task_id: Optional[str] = None
        self._one_shot_worker: Optional[MonitorWorker] = None
        self._poll_worker: Optional[MonitorWorker] = None
        self.progress_toast_enabled = True
        self._log_max_applied = False
        self._loading_form = False
        # 接收 MainWindow 的统一日志回调，外部赋值（复用定时页主面板汇总）
        self.log_callback = None
        self._worker_log_signal.connect(self._on_worker_log)
        self.filter_column_loaded = False
        self._col_combos: Dict[int, QComboBox] = {}
        self.init_ui()
        self.connect_signals()
        self.reload_tasks()
        # 每次启动都重建常驻轮询线程，保证与 UI 同生命周期的干净状态
        self._start_polling()

    # ----------------------------- UI -----------------------------
    def init_ui(self):
        main_layout = QHBoxLayout(self)
        main_layout.setContentsMargins(8, 8, 8, 8)
        main_layout.setSpacing(8)

        # --- 左侧：任务列表 + 操作按钮 ---
        left_panel = QWidget()
        left_column = QVBoxLayout(left_panel)
        left_column.setContentsMargins(0, 0, 0, 0)
        left_column.setSpacing(6)
        left_bar = ChipBar(exclusive=False)
        left_column.addWidget(left_bar)

        list_group = left_bar.add_section("📋 监控配置", collapsed=True)
        left_layout = list_group.contentLayout()

        self.task_list = QListWidget()
        self.task_list.setMinimumWidth(240)
        left_layout.addWidget(self.task_list)

        left_btn1 = QHBoxLayout()
        self.add_task_btn = QPushButton("新建配置")
        self.import_btn = QPushButton("导入配置")
        left_btn1.addWidget(self.add_task_btn)
        left_btn1.addWidget(self.import_btn)
        left_layout.addLayout(left_btn1)

        left_btn2 = QHBoxLayout()
        self.delete_btn = QPushButton("删除配置")
        self.toggle_btn = QPushButton("启用/禁用")
        left_btn2.addWidget(self.delete_btn)
        left_btn2.addWidget(self.toggle_btn)
        left_layout.addLayout(left_btn2)

        self.run_once_btn = QPushButton("立即执行一次")
        left_layout.addWidget(self.run_once_btn)

        self.poll_status_label = QLabel("轮询状态: 运行中")
        ui_theme.apply_tone(self.poll_status_label, "muted", small=True)
        left_layout.addWidget(self.poll_status_label)

        # 关键：把「监控配置」ChipSection 加入左侧列布局，否则面板是孤儿不可见
        left_column.addWidget(list_group)
        left_column.addStretch()
        main_layout.addWidget(left_panel, 0)

        # --- 右侧：编辑表单（芯片排，可同开，简洁纵向布局） ---
        right = QWidget()
        right_layout = QVBoxLayout(right)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(6)
        right_bar = ChipBar(exclusive=True)  # 手风琴：右栏设置一次只展开一个
        right_layout.addWidget(right_bar)

        # 1. 基本设置
        base_group = right_bar.add_section("📌 基本设置", collapsed=True)
        base_layout = base_group.contentLayout()
        row = QHBoxLayout()
        row.addWidget(QLabel("名称:"))
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("例如：群文件监控")
        row.addWidget(self.name_edit, 1)
        base_layout.addLayout(row)

        row = QHBoxLayout()
        row.addWidget(QLabel("监控目录:"))
        self.watch_path_edit = QLineEdit()
        row.addWidget(self.watch_path_edit, 1)
        self.browse_btn = QPushButton("浏览")
        row.addWidget(self.browse_btn)
        base_layout.addLayout(row)

        row = QHBoxLayout()
        row.addWidget(QLabel("文件匹配:"))
        self.pattern_edit = QLineEdit("*.xlsx;*.xls")
        self.pattern_edit.setPlaceholderText("多个用分号;分隔，如 *.xlsx;*.xls")
        row.addWidget(self.pattern_edit, 1)
        base_layout.addLayout(row)

        row = QHBoxLayout()
        row.addWidget(QLabel("文件前缀:"))
        self.file_prefix_edit = QLineEdit()
        self.file_prefix_edit.setPlaceholderText("留空匹配全部文件；填如 主干及分支 只处理同名开头的文件")
        row.addWidget(self.file_prefix_edit, 1)
        base_layout.addLayout(row)

        row = QHBoxLayout()
        row.addWidget(QLabel("扫描周期(分钟):"))
        self.interval_spin = QSpinBox()
        self.interval_spin.setRange(1, 1440)
        self.interval_spin.setValue(5)
        row.addWidget(self.interval_spin, 1)
        base_layout.addLayout(row)

        self.include_subdir_check = QCheckBox("包含子文件夹中的匹配文件")
        self.include_subdir_check.setChecked(False)
        self.include_subdir_check.setToolTip("勾选后递归扫描监控目录的子文件夹（默认仅当前层）")
        base_layout.addWidget(self.include_subdir_check)
        right_layout.addWidget(base_group)

        # 2. 筛选与对比
        filter_group = right_bar.add_section("🔍 筛选与对比", collapsed=True)
        filter_layout = filter_group.contentLayout()

        row = QHBoxLayout()
        row.addWidget(QLabel("Sheet名称:"))
        self.sheet_combo = QComboBox()
        self.sheet_combo.setEditable(True)
        self.sheet_combo.addItem("（第一个工作表）", "")
        self.sheet_combo.lineEdit().setPlaceholderText("留空 = 第一个 sheet")
        row.addWidget(self.sheet_combo, 1)
        self.sheet_read_btn = QPushButton("读取工作表")
        self.sheet_read_btn.setToolTip(
            "从监控目录最新匹配文件读取全部 Sheet 名称，供下拉选择（也可手动填写）"
        )
        row.addWidget(self.sheet_read_btn)
        self.read_header_btn = QPushButton("读取表头")
        row.addWidget(self.read_header_btn)
        filter_layout.addLayout(row)

        row = QHBoxLayout()
        row.addWidget(QLabel("筛选列:"))
        self.filter_column_combo = QComboBox()
        self.filter_column_combo.setEditable(True)
        self.filter_column_combo.setPlaceholderText("留空 = 全表")
        row.addWidget(self.filter_column_combo, 1)
        filter_layout.addLayout(row)

        filter_layout.addWidget(QLabel("筛选值(每行一个 / 逗号分隔):"))
        self.filter_values_edit = QTextEdit()
        self.filter_values_edit.setMaximumHeight(80)
        self.filter_values_edit.setPlaceholderText("例如：\n北京\n上海\n或：北京,上海")
        filter_layout.addWidget(self.filter_values_edit)

        self.compare_check = QCheckBox("开启内容对比(增量，只推送新增)")
        self.compare_check.setChecked(True)
        self.no_compare_check = QCheckBox("关闭对比(有新文件即推送)")
        self.compare_check.toggled.connect(self._on_compare_toggled)
        self.no_compare_check.toggled.connect(self._on_compare_toggled)
        filter_layout.addWidget(self.compare_check)
        filter_layout.addWidget(self.no_compare_check)
        right_layout.addWidget(filter_group)

        # 3. 推送内容
        send_group = right_bar.add_section("📤 推送内容", collapsed=True)
        send_layout = send_group.contentLayout()
        title_row = QHBoxLayout()
        title_row.addWidget(QLabel("文字标题:"))
        self.text_title_edit = QPlainTextEdit()
        self.text_title_edit.setPlaceholderText(
            "留空 = 默认「监控新增提醒」 （支持回车多行）\n"
            "支持占位符：{{date}} {{weekday}} {{time:H点}} {{time:HH点mm分}} 等\n"
            "表格字段去重：{{unique:小区}} → 全部小区去重后用「、」连接（也支持 {{去重:列名}}）"
        )
        self.text_title_edit.setFixedHeight(54)
        title_row.addWidget(self.text_title_edit, 1)
        send_layout.addLayout(title_row)
        self.send_text_check = QCheckBox("推送文字说明")
        self.send_text_check.setChecked(True)
        self.text_detail_check = QCheckBox("文字附带逐行明细")
        self.text_detail_check.setChecked(True)
        self.send_image_check = QCheckBox("推送图片")
        self.send_file_check = QCheckBox("推送表格文件")
        self.monitor_minimize_check = QCheckBox("发送后最小化微信")
        self.monitor_minimize_check.setChecked(True)
        self.monitor_minimize_check.setToolTip("监控推送完成后最小化微信窗口（隐私保护）；取消勾选则保持微信窗口不变")
        send_layout.addWidget(self.send_text_check)
        send_layout.addWidget(self.text_detail_check)
        send_layout.addWidget(self.send_image_check)
        send_layout.addWidget(self.send_file_check)
        send_layout.addWidget(self.monitor_minimize_check)

        # 自定义备注列（v1.5.7 新增）：非空时在提取列每行末尾追加一列固定文案（所有行相同）
        remark_row = QHBoxLayout()
        remark_row.addWidget(QLabel("备注列:"))
        self.remark_edit = QLineEdit()
        self.remark_edit.setPlaceholderText(
            "留空 = 不追加备注列（在提取列后加一列固定备注，作用于图片/文件/智能表格/文字）；"
            "支持 {{date}} {{time:HH点mm分}} 等时间占位符"
        )
        remark_row.addWidget(self.remark_edit, 1)
        send_layout.addLayout(remark_row)

        # 合并发送顺序（文字/图片/文件）：决定两步粘贴先后与文件卡片排列（未勾选内容自动跳过）
        order_row = QHBoxLayout()
        order_row.addWidget(QLabel("发送顺序:"))
        self.send_order_combo = QComboBox()
        self.send_order_combo.addItem("文字 → 图片 → 文件", ["text", "image", "attachment"])
        self.send_order_combo.addItem("文字 → 文件 → 图片", ["text", "attachment", "image"])
        self.send_order_combo.addItem("图片 → 文字 → 文件", ["image", "text", "attachment"])
        self.send_order_combo.addItem("图片 → 文件 → 文字", ["image", "attachment", "text"])
        self.send_order_combo.addItem("文件 → 文字 → 图片", ["attachment", "text", "image"])
        self.send_order_combo.addItem("文件 → 图片 → 文字", ["attachment", "image", "text"])
        self.send_order_combo.setToolTip("合并发送时消息里的排列顺序：文字在前则先粘文字再粘文件卡片；文件间按图片/文件先后一次粘贴")
        order_row.addWidget(self.send_order_combo, 1)
        send_layout.addLayout(order_row)

        # 发送渠道（v1.8.0）：微信 / 企业微信 webhook 各自独立开关，可单用可同用。
        self.wx_enabled_check = QCheckBox("微信发送")
        self.wx_enabled_check.setChecked(True)
        self.wx_enabled_check.setToolTip("通过个人微信发送（原发送方式）；取消勾选则本任务只走企业微信")
        send_layout.addWidget(self.wx_enabled_check)

        self.wxwork_check = QCheckBox("企业微信Webhook发送")
        self.wxwork_check.setToolTip(
            "通过企业微信群机器人 webhook 发送（纯 HTTP，无需微信客户端）。\n"
            "内容复用上方勾选：推送文字/图片/表格文件均会发到企微群。")
        send_layout.addWidget(self.wxwork_check)

        self.wxwork_detail = QWidget()
        wdl = QVBoxLayout(self.wxwork_detail)
        wdl.setContentsMargins(0, 0, 0, 0)

        row_web = QHBoxLayout()
        row_web.addWidget(QLabel("Webhook:"))
        self.wxwork_webhook_edit = QLineEdit()
        self.wxwork_webhook_edit.setPlaceholderText("企微群机器人 webhook 地址（含 key）")
        row_web.addWidget(self.wxwork_webhook_edit, 1)
        wdl.addLayout(row_web)

        fail_row = QHBoxLayout()
        self.wxwork_fail_check = QCheckBox("失败时企微通知")
        self.wxwork_fail_check.setToolTip("任一发送渠道（微信/企微）发送失败时，向下方通知 webhook 推送失败摘要")
        fail_row.addWidget(self.wxwork_fail_check)
        self.wxwork_fail_webhook_edit = QLineEdit()
        self.wxwork_fail_webhook_edit.setPlaceholderText("失败通知 webhook（可换一个群）")
        self.wxwork_fail_webhook_edit.setEnabled(False)
        fail_row.addWidget(self.wxwork_fail_webhook_edit, 1)
        wdl.addLayout(fail_row)

        self.wxwork_hint = QLabel("企微发送不占用微信发送批次锁；发送失败只记日志并触发失败通知，不影响微信基线重试语义。")
        self.wxwork_hint.setWordWrap(True)
        ui_theme.apply_tone(self.wxwork_hint, "muted")
        wdl.addWidget(self.wxwork_hint)

        self.wxwork_detail.setVisible(False)
        send_layout.addWidget(self.wxwork_detail)
        self.wxwork_check.toggled.connect(self._on_wxwork_toggled)
        self.wxwork_fail_check.toggled.connect(self._on_wxwork_fail_toggled)

        # Agent WeChat API 额外推送渠道（连接信息在全局设置统一配置）
        self.monitor_agent_api_check = QCheckBox("Agent WeChat API 发送")
        self.monitor_agent_api_check.setToolTip(
            "通过你自建的 agent-wechat HTTP 服务发送（纯 HTTP，无需微信客户端，\n"
            "不占用微信发送批次锁）。需先在「全量设置 → Agent WeChat API」配置连接信息；\n"
            "@ 成员按群成员昵称自动匹配。该渠道失败只记日志，不影响微信基线重试。"
        )
        send_layout.addWidget(self.monitor_agent_api_check)

        self.send_source_check = QCheckBox("发送源文件")
        self.send_source_check.setToolTip("把本轮监控检出的最新源文件（Excel）作为附件，随已开启渠道一起发送（微信/企微均发）")
        send_layout.addWidget(self.send_source_check)

        # 写入智能表格（AirScript webhook，独立可选出口）：勾选后显示配置。
        self.airsync_check = QCheckBox("写入智能表格(AirScript)")
        self.airsync_check.setToolTip(
            "把清洗/提取后的数据（去掉首行标题）追加写入自己拥有的金山智能表格\n"
            "指定 sheet 的指定列，从最后一个非空行往下逐行写入。\n"
            "凭证使用脚本令牌 AirScript-Token（webhook 请求头），与现有 wps_sid 读取链路完全独立。")
        send_layout.addWidget(self.airsync_check)

        self.airsync_detail = QWidget()
        adl = QVBoxLayout(self.airsync_detail)
        adl.setContentsMargins(0, 0, 0, 0)

        row_web = QHBoxLayout()
        row_web.addWidget(QLabel("Webhook:"))
        self.airsync_webhook_edit = QLineEdit()
        self.airsync_webhook_edit.setPlaceholderText("脚本 webhook 链接（脚本编辑器复制）")
        row_web.addWidget(self.airsync_webhook_edit, 1)
        adl.addLayout(row_web)

        row_tok = QHBoxLayout()
        row_tok.addWidget(QLabel("脚本令牌:"))
        self.airsync_token_edit = QLineEdit()
        self.airsync_token_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.airsync_token_edit.setPlaceholderText("AirScript-Token（脚本编辑器盾牌图标创建）")
        row_tok.addWidget(self.airsync_token_edit, 1)
        adl.addLayout(row_tok)

        row_sheet = QHBoxLayout()
        row_sheet.addWidget(QLabel("目标Sheet:"))
        self.airsync_sheet_edit = QLineEdit()
        self.airsync_sheet_edit.setPlaceholderText("留空 = 表内活动表")
        row_sheet.addWidget(self.airsync_sheet_edit, 1)
        adl.addLayout(row_sheet)

        row_col = QHBoxLayout()
        row_col.addWidget(QLabel("起始列:"))
        self.airsync_start_col_spin = QSpinBox()
        self.airsync_start_col_spin.setRange(1, 702)
        self.airsync_start_col_spin.setValue(1)
        self.airsync_start_col_spin.setToolTip("数据追加写入的起始列，1=A，2=B …")
        row_col.addWidget(self.airsync_start_col_spin)
        row_col.addSpacing(8)
        row_col.addWidget(QLabel("列数:"))
        self.airsync_col_count_spin = QSpinBox()
        self.airsync_col_count_spin.setRange(0, 200)
        self.airsync_col_count_spin.setValue(0)
        self.airsync_col_count_spin.setSpecialValueText("全部")
        self.airsync_col_count_spin.setToolTip("0=写入每行全部列；>0=只写前 N 列")
        row_col.addWidget(self.airsync_col_count_spin)
        row_col.addStretch(1)
        adl.addLayout(row_col)

        # 列映射写入：逐列指定「目标列 ← 来源列」，未配置的列不触碰
        self._airsync_target_headers: List[str] = []
        self.airsync_mapping_check = QCheckBox("列映射写入（按目标列指定来源列）")
        self.airsync_mapping_check.setToolTip(
            "勾选后按下方映射逐列写入，不再使用起始列/列数（起始列只用于定位最后一行）。\n"
            "目标列支持 A、B、1、2 或目标表表头名称；来源列与「发送保留列」同一批表头，\n"
            "也可选 @备注 引用备注列文案。\n"
            "来源列也可填固定值：固定:已处理 / 固定值:待跟进 / =已完成，所有行写同一段文字；\n"
            "填 @备注 则引用「备注列」里的文案；固定值支持 {{date}}、{{time}} 等占位符。")
        adl.addWidget(self.airsync_mapping_check)
        self.airsync_mapping_table = QTableWidget(0, 2)
        self.airsync_mapping_table.setHorizontalHeaderLabels(["目标列", "来源列"])
        self.airsync_mapping_table.verticalHeader().setVisible(False)
        self.airsync_mapping_table.setMinimumHeight(96)
        self.airsync_mapping_table.setMaximumHeight(150)
        _mh = self.airsync_mapping_table.horizontalHeader()
        _mh.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        _mh.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        adl.addWidget(self.airsync_mapping_table)
        map_btns = QHBoxLayout()
        self.airsync_map_add_btn = QPushButton("添加映射")
        self.airsync_map_del_btn = QPushButton("删除选中")
        self.airsync_headers_btn = QPushButton("读取目标表表头")
        self.airsync_headers_btn.setToolTip(
            "按上方 Webhook / 令牌 / 目标Sheet 读取在线表表头，填入目标列候选；\n"
            "映射表为空时会按表头自动建行，之后只需选择来源列。")
        self.airsync_source_btn = QPushButton("读取来源表表头")
        self.airsync_source_btn.setToolTip(
            "按「监控目录」和「文件匹配」读取本地数据表表头，填入来源列候选；\n"
            "与上方筛选区的「读取表头」等效。")
        map_btns.addWidget(self.airsync_map_add_btn)
        map_btns.addWidget(self.airsync_map_del_btn)
        map_btns.addWidget(self.airsync_headers_btn)
        map_btns.addWidget(self.airsync_source_btn)
        map_btns.addStretch(1)
        adl.addLayout(map_btns)

        # 公式下拉：把目标表最后一条已有数据行的公式/内容复制到本次新增行
        self.airsync_fill_check = QCheckBox("公式下拉填充（复制上一行公式到新增行）")
        self.airsync_fill_check.setToolTip(
            "勾选后，把目标表最后一行的公式向下填充到本次新增的每一行，\n"
            "相对引用由 WPS 自动调整；需要在 AirScript 脚本中新增 copyFillDown 函数。\n"
            "只勾选此项也会正常写入数据行，无需另外配置列映射。\n"
            "目标列可填单个（G）、区间（G:J）、多列（G,H,J）或表头名称。")
        adl.addWidget(self.airsync_fill_check)
        self.airsync_fill_table = QTableWidget(0, 1)
        self.airsync_fill_table.setHorizontalHeaderLabels(["目标列"])
        self.airsync_fill_table.verticalHeader().setVisible(False)
        self.airsync_fill_table.setMinimumHeight(76)
        self.airsync_fill_table.setMaximumHeight(120)
        self.airsync_fill_table.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.ResizeMode.Stretch)
        adl.addWidget(self.airsync_fill_table)
        fill_btns = QHBoxLayout()
        self.airsync_fill_add_btn = QPushButton("添加下拉列")
        self.airsync_fill_del_btn = QPushButton("删除选中")
        self.airsync_script_btn = QPushButton("复制 AirScript 下拉函数")
        self.airsync_script_btn.setToolTip(
            "复制 copyFillDown 函数到剪贴板，粘贴到 WPS AirScript 脚本并在入口分发。")
        fill_btns.addWidget(self.airsync_fill_add_btn)
        fill_btns.addWidget(self.airsync_fill_del_btn)
        fill_btns.addWidget(self.airsync_script_btn)
        fill_btns.addStretch(1)
        adl.addLayout(fill_btns)
        fill_opts = QHBoxLayout()
        fill_opts.addWidget(QLabel("向上回溯行数:"))
        self.airsync_fill_lookback_spin = QSpinBox()
        self.airsync_fill_lookback_spin.setRange(1, 500)
        self.airsync_fill_lookback_spin.setValue(50)
        self.airsync_fill_lookback_spin.setToolTip(
            "上一行为空时最多向上找多少行；找到模板后按行调整相对引用。\n"
            "回溯范围内找不到时，再从数据区开头向后兜底查找第一个公式。")
        fill_opts.addWidget(self.airsync_fill_lookback_spin)
        self.airsync_fill_repair_check = QCheckBox("修复历史空白")
        self.airsync_fill_repair_check.setToolTip(
            "勾选后，把目标列里历史空白的单元格按上方最近的公式补齐；\n"
            "只补空白，不改动已有公式或内容。")
        fill_opts.addWidget(self.airsync_fill_repair_check)
        fill_opts.addStretch(1)
        adl.addLayout(fill_opts)
        self._on_airsync_mapping_toggled(False)
        self._on_airsync_fill_toggled(False)

        self.airsync_hint = QLabel("写入列 = 清洗后提取列；去首行标题，从末尾非空行往下追加。")
        self.airsync_hint.setWordWrap(True)
        ui_theme.apply_tone(self.airsync_hint, "muted")
        adl.addWidget(self.airsync_hint)

        self.airsync_detail.setVisible(False)
        send_layout.addWidget(self.airsync_detail)
        self.airsync_check.toggled.connect(self._on_airsync_toggled)

        # 清洗后条数判断拦截：len(clean_rows) 与 阈值 满足 操作符 关系时，本次不发送
        self.limit_enabled_check = QCheckBox("条数判断拦截")
        self.limit_enabled_check.setToolTip("对清洗后待发送的行数做判断：满足【大于/小于/等于】设定条数时本次不发送。基线照常推进")
        send_layout.addWidget(self.limit_enabled_check)
        limit_row = QHBoxLayout()
        self.limit_op_combo = QComboBox()
        self.limit_op_combo.addItem("条数不满足时不拦截(关闭)", "")
        self.limit_op_combo.addItem("条数大于阈值 → 不发送", ">")
        self.limit_op_combo.addItem("条数小于阈值 → 不发送", "<")
        self.limit_op_combo.addItem("条数等于阈值 → 不发送", "==")
        self.limit_op_combo.setEnabled(False)
        limit_row.addWidget(QLabel("清洗后"))
        limit_row.addWidget(self.limit_op_combo, 1)
        self.limit_count_spin = QSpinBox()
        self.limit_count_spin.setRange(0, 999999)
        self.limit_count_spin.setValue(0)
        self.limit_count_spin.setEnabled(False)
        limit_row.addWidget(self.limit_count_spin)
        limit_row.addWidget(QLabel("条"))
        self.limit_airsync_check = QCheckBox("拦截时仍写入智能表格")
        self.limit_airsync_check.setToolTip(
            "勾选后：命中条数判断时只跳过微信/企微发送，仍把清洗后的数据写入智能表格。\n"
            "不勾选（默认）保持旧行为：整轮跳过，不写表也不发送。")
        self.limit_airsync_check.setEnabled(False)
        self.limit_enabled_check.toggled.connect(
            lambda on: (self.limit_op_combo.setEnabled(on),
                        self.limit_count_spin.setEnabled(on),
                        self.limit_airsync_check.setEnabled(on)))
        send_layout.addLayout(limit_row)
        send_layout.addWidget(self.limit_airsync_check)

        # 指定区域截图（与筛选/清洗/提取列并存、独立勾选；仅「关闭对比」模式生效）
        self.snapshot_check = QCheckBox("指定区域截图（仅关闭对比时生效）")
        self.snapshot_check.setToolTip("勾选后，图片内容改为截取 Sheet 指定区域（留空范围 = 整表已用区域）")
        self.snapshot_check.setChecked(False)
        row = QHBoxLayout()
        row.addWidget(QLabel("截图区域:"))
        self.snapshot_range_edit = QLineEdit()
        self.snapshot_range_edit.setPlaceholderText("如 A1:F20；留空 = 整表已用区域")
        row.addWidget(self.snapshot_range_edit, 1)
        # 截图来源工作表：可与数据表不同（如数据表是汇总、区域图要发明细）
        row.addWidget(QLabel("工作表:"))
        self.snapshot_sheet_combo = QComboBox()
        self.snapshot_sheet_combo.setEditable(True)
        self.snapshot_sheet_combo.addItem("（同数据表）", "")
        self.snapshot_sheet_combo.setToolTip(
            "（同数据表）= 用上方「Sheet名称」的数据表；选其他 sheet 名则区域图从该表截取"
        )
        self.snapshot_sheet_combo.setMaximumWidth(170)
        row.addWidget(self.snapshot_sheet_combo, 0)
        self.snapshot_hint = QLabel("⚠ 指定区域截图仅在「关闭对比」模式下生效")
        ui_theme.apply_tone(self.snapshot_hint, "warn", small=True)
        self.snapshot_hint.setVisible(False)
        send_layout.addWidget(self.snapshot_check)
        send_layout.addLayout(row)
        send_layout.addWidget(self.snapshot_hint)
        right_layout.addWidget(send_group)

        # 3.5. 列设置：清洗列 + 发送保留列 + 对比列（统一面板）
        col_group = right_bar.add_section("🧰 列设置", collapsed=True)
        col_layout = col_group.contentLayout()

        col_layout.addWidget(QLabel("清洗列（要清洗的列，可多选/手动添加）:"))
        self.clean_cols_list = QListWidget()
        self.clean_cols_list.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        self.clean_cols_list.setMaximumHeight(90)
        col_layout.addWidget(self.clean_cols_list)
        self._add_col_input_row(col_layout, self.clean_cols_list)

        row = QHBoxLayout()
        row.addWidget(QLabel("清洗方式:"))
        self.strip_space_check = QCheckBox("去空格")
        self.strip_space_check.setChecked(True)
        self.drop_empty_check = QCheckBox("去空(空剔除)")
        self.drop_empty_check.setToolTip("勾选后，该列清洗后为空的单元格所在行按下方规则剔除/保留")
        self.digits_check = QCheckBox("去非数字")
        row.addWidget(self.strip_space_check)
        row.addWidget(self.drop_empty_check)
        row.addWidget(self.digits_check)
        col_layout.addLayout(row)

        row = QHBoxLayout()
        row.addWidget(QLabel("取前N位:"))
        self.take_first_spin = QSpinBox()
        self.take_first_spin.setRange(0, 50)
        self.take_first_spin.setValue(0)
        self.take_first_spin.setToolTip("0 = 不截取")
        row.addWidget(self.take_first_spin)
        row.addWidget(QLabel("前缀(须相符):"))
        self.prefix_edit = QLineEdit()
        self.prefix_edit.setPlaceholderText("空 = 不校验前缀")
        row.addWidget(self.prefix_edit, 1)
        col_layout.addLayout(row)

        row = QHBoxLayout()
        row.addWidget(QLabel("前缀不符时:"))
        self.clean_fail_combo = QComboBox()
        self.clean_fail_combo.addItem("剔除该行", "drop")
        self.clean_fail_combo.addItem("保留", "keep")
        row.addWidget(self.clean_fail_combo, 1)
        col_layout.addLayout(row)

        col_layout.addWidget(QLabel("发送保留列（提取/只写这些列；留空 = 全部列）:"))
        self.extract_cols_list = QListWidget()
        self.extract_cols_list.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        self.extract_cols_list.setMaximumHeight(90)
        col_layout.addWidget(self.extract_cols_list)
        self._add_col_input_row(col_layout, self.extract_cols_list)

        # 可选排序（支持多条件）：清洗后的行按条件逐级排序，再统一生成文字/图片/表格文件/智能表格。
        sort_row = QHBoxLayout()
        self.monitor_sort_check = QCheckBox("按列排序输出")
        self.monitor_sort_check.setToolTip(
            "勾选后，本轮新增行先按下方排序条件逐级排序，再写入文字、图片、表格文件和智能表格。\n"
            "先按第一行条件排序，值相同时再按第二行，依此类推。\n"
            "时间列按日期时间比较，数字列按数值比较，其余按文本比较。")
        sort_row.addWidget(self.monitor_sort_check, 1)
        self.monitor_sort_add_btn = QPushButton("＋添加条件")
        self.monitor_sort_add_btn.setEnabled(False)
        self.monitor_sort_del_btn = QPushButton("−删除选中")
        self.monitor_sort_del_btn.setEnabled(False)
        sort_row.addWidget(self.monitor_sort_add_btn)
        sort_row.addWidget(self.monitor_sort_del_btn)
        col_layout.addLayout(sort_row)

        self.monitor_sort_table = QTableWidget(0, 2)
        self.monitor_sort_table.setHorizontalHeaderLabels(["排序列", "方向"])
        self.monitor_sort_table.verticalHeader().setVisible(False)
        self.monitor_sort_table.setMinimumHeight(84)
        self.monitor_sort_table.setMaximumHeight(140)
        self.monitor_sort_table.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows)
        self.monitor_sort_table.setEditTriggers(
            QAbstractItemView.EditTrigger.NoEditTriggers)
        _sh = self.monitor_sort_table.horizontalHeader()
        _sh.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        _sh.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.monitor_sort_table.setEnabled(False)
        col_layout.addWidget(self.monitor_sort_table)

        self.monitor_sort_check.toggled.connect(self._on_sort_toggled)
        self.monitor_sort_add_btn.clicked.connect(lambda: self._add_sort_row())
        self.monitor_sort_del_btn.clicked.connect(self._del_sort_rows)

        col_layout.addWidget(QLabel("对比列（决定「新增」依据；留空 = 比对全部列）:"))
        self.compare_cols_list = QListWidget()
        self.compare_cols_list.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        self.compare_cols_list.setMaximumHeight(90)
        col_layout.addWidget(self.compare_cols_list)
        self._add_col_input_row(col_layout, self.compare_cols_list)

        right_layout.addWidget(col_group)

        # 4. 微信接收人
        recv_group = right_bar.add_section("👤 微信接收人", collapsed=True)
        recv_layout = recv_group.contentLayout()
        self.recipients_edit = QTextEdit()
        self.recipients_edit.setMaximumHeight(90)
        self.recipients_edit.setPlaceholderText("每个微信昵称一行，或用逗号分隔")
        recv_layout.addWidget(self.recipients_edit)
        # 群聊 @ 成员：随本条监控任务保存（仅群聊生效，私聊自动降级为普通消息）
        self.monitor_at_check = QCheckBox("群聊发送时 @ 成员（仅群聊生效）")
        self.monitor_at_check.setToolTip(
            "勾选后，每条监控推送的首条消息会在群里 @ 下面填写的成员。\n"
            "私聊没有 @ 候选弹层，会自动降级为普通消息（不会发出「@昵称」字面量）。\n"
            "该设置随本监控任务保存。"
        )
        recv_layout.addWidget(self.monitor_at_check)
        at_row = QHBoxLayout()
        at_row.addWidget(QLabel("@成员:"))
        self.monitor_at_members_edit = QLineEdit()
        self.monitor_at_members_edit.setPlaceholderText(
            "群成员昵称，多个用 / 或 , 分隔（可留空，只勾「@所有人」）"
        )
        self.monitor_at_members_edit.setEnabled(False)
        at_row.addWidget(self.monitor_at_members_edit, 1)
        self.monitor_at_all_check = QCheckBox("@所有人")
        self.monitor_at_all_check.setEnabled(False)
        at_row.addWidget(self.monitor_at_all_check)
        self.monitor_at_read_btn = QPushButton("读取成员")
        self.monitor_at_read_btn.setFixedWidth(72)
        self.monitor_at_read_btn.setEnabled(False)
        self.monitor_at_read_btn.setToolTip(
            "从 Agent WeChat API 读取群成员并多选填入 @成员（群名取第一个接收人）")
        at_row.addWidget(self.monitor_at_read_btn)
        recv_layout.addLayout(at_row)
        # @ 条数条件：本轮推送条数满足 大于/小于/等于… 才 @（随任务保存）
        at_cond_row = QHBoxLayout()
        at_cond_row.addWidget(QLabel("@条件:"))
        self.monitor_at_condition_combo = QComboBox()
        for _cond_key, _cond_label in AT_CONDITION_LABELS.items():
            self.monitor_at_condition_combo.addItem(_cond_label, _cond_key)
        self.monitor_at_condition_combo.setEnabled(False)
        at_cond_row.addWidget(self.monitor_at_condition_combo)
        self.monitor_at_count_spin = QSpinBox()
        self.monitor_at_count_spin.setRange(0, 1000000)
        self.monitor_at_count_spin.setSuffix(" 条")
        self.monitor_at_count_spin.setEnabled(False)
        at_cond_row.addWidget(self.monitor_at_count_spin)
        at_cond_row.addWidget(
            QLabel("（本轮推送条数满足该条件时才 @，默认不限）")
        )
        recv_layout.addLayout(at_cond_row)
        # @ 位置：跟随文字（@和文字同一气泡）/ 随首条内容（@单独一条）
        at_mode_row = QHBoxLayout()
        at_mode_row.addWidget(QLabel("@位置:"))
        self.monitor_at_mode_combo = QComboBox()
        for _mode_key, _mode_label in AT_ATTACH_LABELS.items():
            self.monitor_at_mode_combo.addItem(_mode_label, _mode_key)
        self.monitor_at_mode_combo.setEnabled(False)
        at_mode_row.addWidget(self.monitor_at_mode_combo, 1)
        recv_layout.addLayout(at_mode_row)
        self.monitor_at_check.toggled.connect(self._on_monitor_at_toggled)
        self.monitor_at_read_btn.clicked.connect(self._on_monitor_read_members)
        self.monitor_at_condition_combo.currentIndexChanged.connect(
            self._on_monitor_at_condition_changed
        )
        right_layout.addWidget(recv_group)

        # 5. 时间窗
        time_group = right_bar.add_section("🕐 时间窗", collapsed=True)
        time_layout = time_group.contentLayout()
        row1 = QHBoxLayout()
        row1.addWidget(QLabel("重复模式:"))
        self.repeat_mode_combo = QComboBox()
        self.repeat_mode_combo.addItem("每天", "daily")
        self.repeat_mode_combo.addItem("每周指定日期", "weekly")
        self.repeat_mode_combo.addItem("指定日期(一次)", "once")
        row1.addWidget(self.repeat_mode_combo, 1)
        time_layout.addLayout(row1)

        self.weekday_group_box = QGroupBox("选择周几(每周模式生效):")
        weekday_layout = QHBoxLayout(self.weekday_group_box)
        self.weekday_checks: Dict[int, QCheckBox] = {}
        for idx, name in enumerate(WEEKDAY_NAMES, start=1):
            cb = QCheckBox(name)
            self.weekday_checks[idx] = cb
            weekday_layout.addWidget(cb)
        time_layout.addWidget(self.weekday_group_box)

        self.date_group_box = QGroupBox("执行日期(一次性模式生效，YYYY-MM-DD 逗号分隔):")
        date_layout = QVBoxLayout(self.date_group_box)
        self.run_dates_edit = QLineEdit()
        self.run_dates_edit.setPlaceholderText("例如：2026-10-01,2026-10-02")
        date_layout.addWidget(self.run_dates_edit)
        time_layout.addWidget(self.date_group_box)
        self._sync_time_window(self.repeat_mode_combo.currentIndex())

        # 每天运行时间段（限定在起止时间内才监控/推送；起止相同或未勾选=全天）
        time_row = QHBoxLayout()
        self.active_window_check = QCheckBox("限定每天时段")
        self.active_window_check.setToolTip("勾选后，只在起止时间段内扫描并推送；\n未勾选 = 全天监控")
        time_row.addWidget(self.active_window_check)
        time_row.addWidget(QLabel("起:"))
        self.active_start_edit = QTimeEdit()
        self.active_start_edit.setDisplayFormat("HH:mm")
        self.active_start_edit.setTime(QTime(7, 0))
        time_row.addWidget(self.active_start_edit)
        time_row.addWidget(QLabel("止:"))
        self.active_end_edit = QTimeEdit()
        self.active_end_edit.setDisplayFormat("HH:mm")
        self.active_end_edit.setTime(QTime(22, 0))
        self.active_end_edit.setToolTip("起止相同 = 全天")
        time_row.addWidget(self.active_end_edit)
        self.active_start_edit.setEnabled(False)
        self.active_end_edit.setEnabled(False)
        self.active_window_check.toggled.connect(self.active_start_edit.setEnabled)
        self.active_window_check.toggled.connect(self.active_end_edit.setEnabled)
        time_layout.addLayout(time_row)

        # 消息发送时间段：只限制发微信/企业微信/Agent，时段外照常扫描并写表。
        # 未勾选/空 = 全天发送，老任务行为不变。
        send_row = QHBoxLayout()
        self.send_window_check = QCheckBox("仅在此时间段发消息")
        self.send_window_check.setToolTip(
            "勾选后只有该时间段内才发微信/企业微信/Agent 消息；\n"
            "时段外仍然扫描数据并写入智能表格，只是不发消息。\n"
            "未勾选 = 全天发送（老任务保持原行为）")
        send_row.addWidget(self.send_window_check)
        send_row.addWidget(QLabel("发送起:"))
        self.send_start_edit = QTimeEdit()
        self.send_start_edit.setDisplayFormat("HH:mm")
        self.send_start_edit.setTime(QTime(8, 0))
        send_row.addWidget(self.send_start_edit)
        send_row.addWidget(QLabel("止:"))
        self.send_end_edit = QTimeEdit()
        self.send_end_edit.setDisplayFormat("HH:mm")
        self.send_end_edit.setTime(QTime(22, 0))
        self.send_end_edit.setToolTip("起止相同 = 全天发送；支持跨夜，如 22:00-07:00")
        send_row.addWidget(self.send_end_edit)
        self.send_start_edit.setEnabled(False)
        self.send_end_edit.setEnabled(False)
        self.send_window_check.toggled.connect(self.send_start_edit.setEnabled)
        self.send_window_check.toggled.connect(self.send_end_edit.setEnabled)
        time_layout.addLayout(send_row)

        right_layout.addWidget(time_group)

        # 6. 保存 + 停止轮询
        save_group = right_bar.add_section("💾 保存", collapsed=True)
        save_layout = save_group.contentLayout()
        save_row = QHBoxLayout()
        self.save_btn = QPushButton("保存配置")
        self.clear_btn = QPushButton("清空表单")
        self.stop_poll_btn = QPushButton("停止轮询")
        self.stop_poll_btn.setToolTip("立即停止当前监控任务正在进行的轮询")
        save_row.addWidget(self.save_btn)
        save_row.addWidget(self.clear_btn)
        save_row.addWidget(self.stop_poll_btn)
        save_layout.addLayout(save_row)
        right_layout.addWidget(save_group)

        # 运行日志已统一到底部常驻日志坞（BottomDock），不再占用页面空间
        self.log_text = None
        self.auto_follow_check = None
        self.log_group = None

        right_layout.addStretch()

        # ---- 单列布局（不再左右分栏）：监控配置 + 全部编辑面板排成一列 ----
        self.body = QWidget()
        self.body_layout = QVBoxLayout(self.body)
        self.body_layout.setContentsMargins(0, 0, 0, 0)
        self.body_layout.setSpacing(6)
        for _group in (list_group, base_group, filter_group, send_group,
                       col_group, recv_group, time_group, save_group):
            self.body_layout.addWidget(_group)
        self.body_layout.addStretch(1)

        left_panel.setVisible(False)
        right.setVisible(False)
        # 旧分栏容器退出布局后仍需存活（里面的芯片/控件被后续代码引用）
        right.setParent(self)
        self._legacy_columns = (left_panel, right)
        main_layout.addWidget(self.body, 1)

        # 注册所有可折叠分组，供手风琴与窗口弹性遍历（含左侧配置列表，与定时发送一致）
        self._collapsible_groups = [
            list_group, base_group, filter_group, send_group,
            col_group, recv_group, time_group, save_group,
        ]
        self.list_group = list_group
        self.base_group = base_group
        self.filter_group = filter_group
        self.send_group = send_group
        self.col_group = col_group
        self.recv_group = recv_group
        self.time_group = time_group
        self.save_group = save_group
        # 左侧导航子菜单映射
        self.nav_sections = [
            ("list", "监控配置", [list_group]),
            ("base", "基本设置", [base_group]),
            ("filter", "筛选对比", [filter_group, col_group]),
            ("send", "推送内容", [send_group]),
            ("recv", "微信接收", [recv_group]),
            ("time", "时间窗口", [time_group]),
            ("save", "保存配置", [save_group]),
        ]
        # 右侧顶部小节按钮的分组展示
        self.section_spec = [
            ("📡 监控", [("list", "监控配置"), ("base", "基本设置")]),
            ("🔍 筛选与推送", [("filter", "筛选对比"), ("send", "推送内容"),
                              ("recv", "微信接收")]),
            ("⏱ 时间与保存", [("time", "时间窗口"), ("save", "保存配置")]),
        ]
        # 表单脏检测：登录后 _form_ready=True 才生效（防止程序化填充误判为改动）
        self._form_dirty = False
        self._form_ready = False
        # 监控发送失败常驻通知去重：记录当前处于"失败未恢复"状态的任务名，
        # 仅在该任务由成功转入失败时弹一次，避免轮询反复失败导致通知堆积
        self._monitor_fail_notified: set = set()

    def connect_signals(self):
        self.task_list.currentItemChanged.connect(self._on_task_selected)
        self.add_task_btn.clicked.connect(self._on_add_task)
        self.delete_btn.clicked.connect(self._on_delete_task)
        self.toggle_btn.clicked.connect(self._on_toggle_enabled)
        self.run_once_btn.clicked.connect(self._on_run_once)
        self.browse_btn.clicked.connect(self._on_browse)
        self.read_header_btn.clicked.connect(self._on_read_headers)
        self.sheet_read_btn.clicked.connect(self._on_read_sheets)
        self.repeat_mode_combo.currentIndexChanged.connect(self._sync_time_window)
        self.save_btn.clicked.connect(self._on_save)
        self.clear_btn.clicked.connect(self._reset_form)
        self.stop_poll_btn.clicked.connect(self._on_toggle_polling)
        self.import_btn.clicked.connect(self._on_import_profile)
        self.snapshot_check.toggled.connect(self._on_snapshot_toggled)
        self._connect_form_dirty_signals()
        self._form_ready = True

    # ------------------------- 表单脏检测（改动自动弹开保存栏） -------------------------
    def _connect_form_dirty_signals(self):
        """所有表单控件改动 → 置脏并自动展开「💾 保存」栏（不挤掉正在编辑的栏）。"""
        mark = self._mark_form_dirty
        self.name_edit.textChanged.connect(mark)
        self.watch_path_edit.textChanged.connect(mark)
        self.pattern_edit.textChanged.connect(mark)
        self.file_prefix_edit.textChanged.connect(mark)
        self.interval_spin.valueChanged.connect(mark)
        self.sheet_combo.currentTextChanged.connect(mark)
        self.filter_column_combo.currentTextChanged.connect(mark)
        self.filter_values_edit.textChanged.connect(mark)
        self.compare_check.stateChanged.connect(mark)
        self.no_compare_check.stateChanged.connect(mark)
        self.send_text_check.stateChanged.connect(mark)
        self.send_image_check.stateChanged.connect(mark)
        self.send_file_check.stateChanged.connect(mark)
        self.monitor_minimize_check.stateChanged.connect(mark)
        self.limit_enabled_check.stateChanged.connect(mark)
        self.limit_op_combo.currentIndexChanged.connect(mark)
        self.limit_count_spin.valueChanged.connect(mark)
        self.limit_airsync_check.stateChanged.connect(mark)
        self.send_order_combo.currentIndexChanged.connect(mark)
        self.snapshot_check.stateChanged.connect(mark)
        self.snapshot_range_edit.textChanged.connect(mark)
        self.snapshot_sheet_combo.currentTextChanged.connect(mark)
        self.airsync_check.stateChanged.connect(mark)
        self.airsync_webhook_edit.textChanged.connect(mark)
        self.airsync_token_edit.textChanged.connect(mark)
        self.airsync_sheet_edit.textChanged.connect(mark)
        self.airsync_start_col_spin.valueChanged.connect(mark)
        self.airsync_col_count_spin.valueChanged.connect(mark)
        self.airsync_mapping_check.stateChanged.connect(mark)
        self.airsync_mapping_check.toggled.connect(self._on_airsync_mapping_toggled)
        self.airsync_fill_check.stateChanged.connect(mark)
        self.airsync_fill_check.toggled.connect(self._on_airsync_fill_toggled)
        self.airsync_fill_lookback_spin.valueChanged.connect(mark)
        self.airsync_fill_repair_check.stateChanged.connect(mark)
        self.airsync_mapping_table.itemChanged.connect(lambda *a: mark())
        self.airsync_fill_table.itemChanged.connect(lambda *a: mark())
        self.airsync_map_add_btn.clicked.connect(
            lambda: (self._airsync_add_mapping_row(), mark()))
        self.airsync_map_del_btn.clicked.connect(self._airsync_del_mapping_rows)
        self.airsync_headers_btn.clicked.connect(
            self._read_airsync_target_headers)
        self.airsync_source_btn.clicked.connect(
            self._read_airsync_source_headers)
        self.airsync_fill_add_btn.clicked.connect(
            lambda: (self._airsync_add_fill_row(), mark()))
        self.airsync_fill_del_btn.clicked.connect(self._airsync_del_fill_rows)
        self.airsync_script_btn.clicked.connect(self._copy_airsync_fill_script)
        self.wx_enabled_check.stateChanged.connect(mark)
        self.wxwork_check.stateChanged.connect(mark)
        self.wxwork_webhook_edit.textChanged.connect(mark)
        self.wxwork_fail_check.stateChanged.connect(mark)
        self.wxwork_fail_webhook_edit.textChanged.connect(mark)
        self.send_source_check.stateChanged.connect(mark)
        self.text_title_edit.textChanged.connect(mark)
        self.text_detail_check.stateChanged.connect(mark)
        self.remark_edit.textChanged.connect(mark)
        self.monitor_agent_api_check.stateChanged.connect(mark)
        self.monitor_sort_check.stateChanged.connect(mark)
        self.include_subdir_check.stateChanged.connect(mark)
        self.strip_space_check.stateChanged.connect(mark)
        self.drop_empty_check.stateChanged.connect(mark)
        self.digits_check.stateChanged.connect(mark)
        self.take_first_spin.valueChanged.connect(mark)
        self.prefix_edit.textChanged.connect(mark)
        self.clean_fail_combo.currentIndexChanged.connect(mark)
        for lw in (self.clean_cols_list, self.extract_cols_list,
                   self.compare_cols_list):
            lw.itemChanged.connect(lambda *a: mark())
        self.recipients_edit.textChanged.connect(mark)
        self.monitor_at_check.stateChanged.connect(mark)
        self.monitor_at_members_edit.textChanged.connect(mark)
        self.monitor_at_all_check.stateChanged.connect(mark)
        self.monitor_at_condition_combo.currentIndexChanged.connect(mark)
        self.monitor_at_count_spin.valueChanged.connect(mark)
        self.monitor_at_mode_combo.currentIndexChanged.connect(mark)
        self.repeat_mode_combo.currentIndexChanged.connect(mark)
        for cb in self.weekday_checks.values():
            cb.stateChanged.connect(mark)
        self.run_dates_edit.textChanged.connect(mark)
        self.active_window_check.stateChanged.connect(mark)
        self.active_start_edit.timeChanged.connect(mark)
        self.active_end_edit.timeChanged.connect(mark)
        self.send_window_check.stateChanged.connect(mark)
        self.send_start_edit.timeChanged.connect(mark)
        self.send_end_edit.timeChanged.connect(mark)

    def _mark_form_dirty(self, *_args):
        """表单项被用户改动：置脏并自动展开「保存」栏（程序填充阶段忽略）。"""
        if not self._form_ready or self._loading_form:
            return
        self._form_dirty = True
        if self.save_group.is_collapsed():
            self.save_group.set_collapsed(False, animate=True, accordion_close=False)

    def _clear_form_dirty(self):
        """保存/重置成功后清脏并可选收起保存栏。"""
        self._form_dirty = False

    # ----------------------------- 任务列表 -----------------------------
    def reload_tasks(self):
        self.task_list.blockSignals(True)
        self.task_list.clear()
        tasks = self.store.load_all()
        self.tasks = {t.id: t for t in tasks}
        for t in tasks:
            item = QListWidgetItem(self._format_visual_label(t))
            item.setData(Qt.ItemDataRole.UserRole, t.id)
            self.task_list.addItem(item)
        self.task_list.blockSignals(False)
        if tasks:
            self.task_list.setCurrentRow(0)

    def _format_visual_label(self, task: MonitorTask) -> str:
        mark = "✅" if task.enabled else "⬜"
        rule = {
            "weekly": "每周",
            "once": "一次",
        }.get(task.repeat_mode, "每天")
        target = f"人数:{len(task.recipients)}"
        return f"{mark} {task.name}  | {rule} | {target}"

    def _current_task_id_from_list(self) -> Optional[str]:
        item = self.task_list.currentItem()
        if item is None:
            return None
        return item.data(Qt.ItemDataRole.UserRole)

    def _on_task_selected(self, current, previous):
        if not self._loading_form:
            self.current_task_id = (current.data(Qt.ItemDataRole.UserRole)
                                    if current else None)
        tid = self.current_task_id
        if tid and tid in self.tasks:
            self._load_task_to_form(self.tasks[tid])

    # ----------------------------- 时间窗 -----------------------------
    def _sync_time_window(self, index):
        mode = self.repeat_mode_combo.itemData(index)
        self.weekday_group_box.setVisible(mode == "weekly")
        self.date_group_box.setVisible(mode == "once")

    # ----------------------------- 对比互斥 -----------------------------
    def _on_compare_toggled(self, _checked):
        # 手动互斥：勾选一个时清掉另一个的勾选
        if self.compare_check.isChecked() and self.no_compare_check.isChecked():
            if self.sender() is self.compare_check:
                self.no_compare_check.setChecked(False)
            else:
                self.compare_check.setChecked(False)
        self._refresh_snapshot_hint()

    # ----------------------------- 指定区域截图 -----------------------------
    def _on_snapshot_toggled(self, checked: bool):
        if self._loading_form:
            return
        # 勾选指定区域截图时自动开启「推送图片」，保证截图能被发出去（取消勾选不影响图片开关）
        if checked and not self.send_image_check.isChecked():
            self.send_image_check.setChecked(True)
        self._refresh_snapshot_hint()

    def _on_airsync_toggled(self, _checked=None):
        # 勾选「写入智能表格」才显示其配置区（程序填充阶段无需额外处理）
        self.airsync_detail.setVisible(self.airsync_check.isChecked())

    def _on_wxwork_toggled(self, _checked=None):
        # 勾选「企业微信Webhook发送」才显示其配置区（程序填充阶段无需额外处理）
        self.wxwork_detail.setVisible(self.wxwork_check.isChecked())

    def _on_monitor_at_toggled(self, checked):
        """监控任务 @ 开关：联动成员输入框/@所有人/条数条件/@位置 的可编辑状态。"""
        enabled = bool(checked)
        self.monitor_at_members_edit.setEnabled(enabled)
        self.monitor_at_all_check.setEnabled(enabled)
        self.monitor_at_condition_combo.setEnabled(enabled)
        self.monitor_at_mode_combo.setEnabled(enabled)
        if getattr(self, "monitor_at_read_btn", None) is not None:
            self.monitor_at_read_btn.setEnabled(enabled)
        self._on_monitor_at_condition_changed()

    def _on_monitor_read_members(self):
        """从 Agent WeChat API 读取群成员，多选后追加到监控任务 @成员。"""
        hint = ""
        text = self.recipients_edit.toPlainText().strip()
        if text:
            hint = re.split(r"[/;、，,\s]+", text)[0].strip()
        dlg = AgentGroupMemberPicker(hint, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        names = dlg.selected_names()
        if not names:
            return
        existing = [p.strip() for p in re.split(
            r"[/;、，,]", self.monitor_at_members_edit.text()) if p.strip()]
        for name in names:
            if name not in existing:
                existing.append(name)
        self.monitor_at_members_edit.setText(" / ".join(existing))
        if not self.monitor_at_check.isChecked():
            self.monitor_at_check.setChecked(True)
        self.log(f"[监控] 已读取并填入 @成员: {'、'.join(names)}")

    def _on_monitor_at_condition_changed(self, _index=-1):
        """@ 条数条件：只有选择了比较式（非「不限条数」）才启用阈值输入。"""
        enabled = (
            self.monitor_at_check.isChecked()
            and (self.monitor_at_condition_combo.currentData() or "always") != "always"
        )
        self.monitor_at_count_spin.setEnabled(enabled)

    def _set_monitor_at_condition(self, condition, count):
        """载入任务时回填 @ 条数条件（阻断信号，避免误标配置为已修改）。"""
        idx = self.monitor_at_condition_combo.findData(str(condition or "always"))
        if idx < 0:
            idx = self.monitor_at_condition_combo.findData("always")
        self.monitor_at_condition_combo.blockSignals(True)
        self.monitor_at_condition_combo.setCurrentIndex(max(0, idx))
        self.monitor_at_condition_combo.blockSignals(False)
        self.monitor_at_count_spin.blockSignals(True)
        try:
            self.monitor_at_count_spin.setValue(max(0, int(count or 0)))
        except (TypeError, ValueError):
            self.monitor_at_count_spin.setValue(0)
        self.monitor_at_count_spin.blockSignals(False)

    def _on_wxwork_fail_toggled(self, _checked=None):
        # 勾选「失败时企微通知」才启用通知 webhook 输入框
        self.wxwork_fail_webhook_edit.setEnabled(self.wxwork_fail_check.isChecked())

    def _refresh_snapshot_hint(self):
        # 开启对比时提示该功能不生效（与关闭对比模式并存，用户自由选择）
        self.snapshot_hint.setVisible(
            self.compare_check.isChecked() and self.snapshot_check.isChecked()
        )

    # ----------------------------- 浏览目录 / 读取表头 -----------------------------
    def _on_browse(self):
        path = QFileDialog.getExistingDirectory(
            self, "选择监控目录", self.watch_path_edit.text().strip())
        if path:
            self.watch_path_edit.setText(path)

    @staticmethod
    def _sheet_combo_value(combo):
        """取得可编辑 Sheet 下拉的当前值：占位项返回空，手填文本原样返回。"""
        text = combo.currentText().strip()
        idx = combo.currentIndex()
        if idx >= 0 and text == combo.itemText(idx):
            return str(combo.itemData(idx) or "").strip()
        return text

    def _fill_sheet_combo(self, combo, names, current, placeholder):
        """把读取到的工作表名填入可编辑下拉，保留已选/已填的自定义名称。"""
        current = str(current or "").strip()
        combo.blockSignals(True)
        try:
            combo.clear()
            combo.addItem(placeholder, "")
            for name in names:
                combo.addItem(name, name)
            if current and current not in names:
                combo.addItem(current, current)
            idx = combo.findData(current) if current else 0
            combo.setCurrentIndex(idx if idx >= 0 else 0)
        finally:
            combo.blockSignals(False)

    def _on_read_sheets(self):
        """从监控目录最新匹配文件读取 Sheet 列表，供数据表与截图工作表下拉选择。"""
        watch_path = self.watch_path_edit.text().strip()
        if not watch_path or not os.path.isdir(watch_path):
            self.log("请先填写有效的监控目录")
            return
        patterns = [p.strip() for p in
                    (self.pattern_edit.text() or "*.*").split(";") if p.strip()]
        candidates = []
        for pat in patterns or ["*.*"]:
            for hit in glob.glob(os.path.join(watch_path, pat)):
                base = os.path.basename(hit)
                if not os.path.isfile(hit) or base.startswith("~$"):
                    continue
                candidates.append(hit)
        if not candidates:
            self.log("目录下没有匹配的文件，无法读取工作表")
            return
        latest = max(candidates, key=lambda p: os.path.getmtime(p))
        try:
            from modules.wps_cloud import read_sheet_names
            names = read_sheet_names(
                latest, log_fn=lambda m: self.log(f"[监控] {m}"))
        except Exception as exc:
            self.log(f"读取工作表失败: {exc}")
            return
        names = [str(n) for n in (names or []) if str(n).strip()]
        if not names:
            self.log(f"{os.path.basename(latest)} 中未读取到工作表")
            return
        self._fill_sheet_combo(
            self.sheet_combo, names,
            self._sheet_combo_value(self.sheet_combo), "（第一个工作表）")
        self._fill_sheet_combo(
            self.snapshot_sheet_combo, names,
            self._sheet_combo_value(self.snapshot_sheet_combo), "（同数据表）")
        self.log(f"已读取 {os.path.basename(latest)} 的工作表: {', '.join(names)}")

    def _find_source_file(self) -> Optional[str]:
        """按监控目录/文件匹配/前缀/子文件夹找来源文件，取最新一个。

        规则与轮询 worker 保持一致：跳过多选前缀不符的文件、
        Excel 锁文件（~$xxx.xlsx）与临时备份（~xxx.tmp）。
        找不到时把目录、匹配规则、前缀写进日志，便于排查。
        """
        watch_path = self.watch_path_edit.text().strip()
        if not watch_path or not os.path.isdir(watch_path):
            self.log(f"监控目录无效：{watch_path or '(空)'}"
                     "（请检查目录是否存在、是否可访问）")
            return None
        patterns = [p.strip() for p in
                    (self.pattern_edit.text() or "*.*").split(";") if p.strip()]
        patterns = patterns or ["*.*"]
        recursive = self.include_subdir_check.isChecked()
        prefix = self.file_prefix_edit.text().strip()
        candidates = []
        for pat in patterns:
            search = pat
            if recursive and not search.startswith("**/"):
                search = "**/" + pat
            for p in glob.glob(os.path.join(watch_path, search),
                               recursive=recursive):
                if not os.path.isfile(p):
                    continue
                base = os.path.basename(p)
                if base.startswith("~$") or (
                        base.startswith("~") and base.lower().endswith(".tmp")):
                    continue
                if prefix and not base.startswith(prefix):
                    continue
                candidates.append(p)
        if not candidates:
            self.log(
                f"目录下没有匹配的文件：目录={watch_path}，"
                f"匹配={';'.join(patterns)}"
                + (f"，文件名前缀={prefix}" if prefix else "")
                + ("，已开启包含子文件夹" if recursive else ""))
            return None
        return max(candidates, key=os.path.getmtime)

    def _load_headers_from(self, file_path: str) -> List[str]:
        """读取指定数据文件的表头并回填各列下拉候选，返回表头（失败为空列表）。"""
        try:
            from modules import monitor_engine
            headers, _rows = monitor_engine.read_sheet_rows(
                file_path, sheet_name=self._sheet_combo_value(self.sheet_combo))
            self.filter_column_combo.clear()
            self.filter_column_combo.addItem("")  # 空=全表
            for h in headers:
                self.filter_column_combo.addItem(h)
            # 同步填充三个列设置列表（保留当前选中）
            keep = {
                "clean": self._selected_cols(self.clean_cols_list),
                "extract": self._selected_cols(self.extract_cols_list),
                "compare": self._selected_cols(self.compare_cols_list),
            }
            self._fill_columns_list(self.clean_cols_list, headers, keep["clean"])
            self._fill_columns_list(self.extract_cols_list, headers, keep["extract"])
            self._fill_columns_list(self.compare_cols_list, headers, keep["compare"])
            # 表头回填到各下拉候选（去重保留已有项表达式）
            for lw in (self.clean_cols_list, self.extract_cols_list,
                       self.compare_cols_list):
                combo = self._col_combos.get(id(lw))
                if combo is None:
                    continue
                seen = set(combo.itemText(i) for i in range(combo.count()))
                for h in headers:
                    if str(h).strip() and str(h) not in seen:
                        combo.addItem(str(h))
                        seen.add(str(h))
            # 排序列下拉候选同样回填表头
            self._refresh_sort_column_choices()
            self._refresh_airsync_source_choices()
            self.filter_column_loaded = True
            if self._sheet_combo_value(self.sheet_combo):
                self.log(f"已读取 {os.path.basename(file_path)} 的表头 {len(headers)} 列")
            else:
                self.log(f"已读取 {os.path.basename(file_path)} 首个 sheet 的表头 {len(headers)} 列")
            return headers
        except Exception as exc:
            self.log(f"读取表头失败: {exc}")
            return []

    def _on_read_headers(self):
        file_path = self._find_source_file()
        if not file_path:
            return
        self._load_headers_from(file_path)

    # ----------------------------- 列设置(清洗/保留/对比) helper -----------------------------
    def _add_col_input_row(self, column_layout, list_widget):
        """为某个列列表添加『输入列名 + 添加/移除』一行，支持手动填写列名。

        不依赖"读取表头"即可录入列名：在可编辑下拉里输入列名回车或点「＋」，
        会加入对应列表并自动选中；选中列表项后点「−」可移除。
        """
        row = QHBoxLayout()
        combo = QComboBox()
        combo.setEditable(True)
        combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        combo.setPlaceholderText("输入或选择列名…")
        add_btn = QPushButton("＋添加")
        add_btn.setFixedWidth(58)
        del_btn = QPushButton("−移除选中")
        del_btn.setFixedWidth(70)

        def _add_col():
            text = combo.currentText().strip()
            if not text:
                return
            # 已存在则不重复添加
            for i in range(list_widget.count()):
                if list_widget.item(i).text() == text:
                    list_widget.item(i).setSelected(True)
                    combo.clearEditText()
                    return
            item = QListWidgetItem(text)
            list_widget.addItem(item)
            item.setSelected(True)
            combo.clearEditText()
            # addItem 不会触发 itemChanged，需显式置脏以弹开保存栏
            self._mark_form_dirty()

        def _del_col():
            removed = False
            for i in list(range(list_widget.count() - 1, -1, -1)):
                if list_widget.item(i).isSelected():
                    list_widget.takeItem(i)
                    removed = True
            # takeItem 不会触发 itemChanged，需显式置脏以弹开保存栏
            if removed:
                self._mark_form_dirty()

        combo.lineEdit().returnPressed.connect(_add_col)
        add_btn.clicked.connect(_add_col)
        del_btn.clicked.connect(_del_col)
        row.addWidget(combo, 1)
        row.addWidget(add_btn)
        row.addWidget(del_btn)
        column_layout.addLayout(row)
        # 记录每个列表对应的下拉，供读取表头后回填候选
        self._col_combos.setdefault(id(list_widget), combo)

    def _selected_cols(self, list_widget) -> List[str]:
        """返回某个列设置列表的全部项。

        自 v1.4.2 后列表体只放用户显式添加/配置的列，故保存一律取列表全部内容，
        不再依赖 isSelected() 选中态——避免三个列表内容相同导致选中态互相污染串台。
        """
        return [list_widget.item(i).text() for i in range(list_widget.count())]

    def _fill_columns_list(self, list_widget, headers, selected):
        """填充某个列设置列表。

        关键设计：列表体只显示用户显式添加/已配置的列（保序去重），
        不再把全部表头塞进列表体。表头仅作为各列表下拉候选供用户挑选添加
        （在 _add_col_input_row / _on_read_headers 里维护）。这样三个列表
        各自只含自己配置的列，天然隔离、不会串台，且顺序 = 用户录入顺序。
        headers 参数保留仅为兼容调用点，不再用于列表体填充。
        """
        seen = set()
        order = []
        for c in (selected or []):
            cs = str(c).strip()
            if cs and cs not in seen:
                seen.add(cs)
                order.append(cs)
        list_widget.blockSignals(True)
        list_widget.clear()
        for name in order:
            it = QListWidgetItem(name)
            list_widget.addItem(it)
            it.setSelected(True)
        list_widget.blockSignals(False)

    def _current_headers(self) -> List[str]:
        """当前表头候选：已加载到筛选列下拉的表头（不含跨列表合并）。"""
        headers = []
        for i in range(self.filter_column_combo.count()):
            h = self.filter_column_combo.itemText(i).strip()
            if h and h not in headers:
                headers.append(h)
        return headers

    # -------------------- AirScript 列映射 / 公式下拉 --------------------
    def _airsync_source_candidates(self) -> List[str]:
        """来源列候选：与「发送保留列」等列设置同一批表头，另加 @备注。

        表头来自筛选列下拉与清洗/保留/对比三个列列表的并集，
        这样即使没点「读取表头」、但任务里已保存过列名，这里也能直接选。
        """
        names: List[str] = []
        for h in self._current_headers():
            if h and h not in names:
                names.append(h)
        for lw in (self.extract_cols_list, self.clean_cols_list,
                   self.compare_cols_list):
            for i in range(lw.count()):
                text = lw.item(i).text().strip()
                if text and text not in names:
                    names.append(text)
        return names

    def _airsync_source_combo(self, current: str = "") -> QComboBox:
        combo = QComboBox()
        combo.setEditable(True)
        combo.setToolTip(
            "选择原始数据表列名（与「发送保留列」同一批表头）；也可直接输入固定值：\n"
            "固定:已处理 / 固定值:待跟进 / =已完成（所有行写同一段文字）\n"
            "@备注 表示引用「备注列」配置的文案；支持 {{date}}、{{time}} 等占位符。")
        combo.addItem("")
        combo.addItem("@备注")
        for h in self._airsync_source_candidates():
            combo.addItem(h)
        combo.setCurrentText(str(current or ""))
        combo.currentTextChanged.connect(self._mark_form_dirty)
        return combo

    def _airsync_target_combo(self, current: str = "") -> QComboBox:
        """目标列下拉：候选为读取到的目标表表头，也可手工输入列字母/列号。"""
        combo = QComboBox()
        combo.setEditable(True)
        combo.addItem("")
        for h in self._airsync_target_headers:
            combo.addItem(h)
        combo.setCurrentText(str(current or ""))
        combo.setToolTip(
            "选择目标表表头名称；也可直接输入列字母 A/B 或列号 1/2。\n"
            "点下方「读取目标表表头」可自动拉取候选并列。")
        combo.currentTextChanged.connect(self._mark_form_dirty)
        return combo

    def _airsync_add_mapping_row(self, target: str = "", source: str = ""):
        row = self.airsync_mapping_table.rowCount()
        self.airsync_mapping_table.insertRow(row)
        self.airsync_mapping_table.setCellWidget(
            row, 0, self._airsync_target_combo(target))
        self.airsync_mapping_table.setCellWidget(row, 1, self._airsync_source_combo(source))

    def _airsync_del_mapping_rows(self):
        rows = sorted(
            {i.row() for i in self.airsync_mapping_table.selectedIndexes()},
            reverse=True)
        for r in rows:
            self.airsync_mapping_table.removeRow(r)
        self._mark_form_dirty()

    def _airsync_add_fill_row(self, target: str = ""):
        row = self.airsync_fill_table.rowCount()
        self.airsync_fill_table.insertRow(row)
        self.airsync_fill_table.setItem(row, 0, QTableWidgetItem(str(target or "")))

    def _airsync_del_fill_rows(self):
        rows = sorted(
            {i.row() for i in self.airsync_fill_table.selectedIndexes()},
            reverse=True)
        for r in rows:
            self.airsync_fill_table.removeRow(r)
        self._mark_form_dirty()

    def _refresh_airsync_source_choices(self):
        """表头读取后刷新映射表来源列下拉（保留用户已填内容）。"""
        headers = self._airsync_source_candidates()
        for r in range(self.airsync_mapping_table.rowCount()):
            combo = self.airsync_mapping_table.cellWidget(r, 1)
            if not isinstance(combo, QComboBox):
                continue
            current = combo.currentText()
            combo.blockSignals(True)
            combo.clear()
            combo.addItem("")
            combo.addItem("@备注")
            for h in headers:
                combo.addItem(h)
            combo.setCurrentText(current)
            combo.blockSignals(False)

    def _refresh_airsync_target_choices(self):
        """目标表表头读取后刷新映射表目标列下拉（保留用户已填内容）。"""
        headers = self._airsync_target_headers
        for r in range(self.airsync_mapping_table.rowCount()):
            combo = self.airsync_mapping_table.cellWidget(r, 0)
            if not isinstance(combo, QComboBox):
                continue
            current = combo.currentText()
            combo.blockSignals(True)
            combo.clear()
            combo.addItem("")
            for h in headers:
                combo.addItem(h)
            combo.setCurrentText(current)
            combo.blockSignals(False)

    def _read_airsync_target_headers(self):
        """读取在线智能表格的目标表表头，填入目标列候选；空表按表头自动建行。"""
        from modules import monitor_engine
        webhook = self.airsync_webhook_edit.text().strip()
        token = self.airsync_token_edit.text().strip()
        sheet = self.airsync_sheet_edit.text().strip()
        if not webhook or not token:
            QMessageBox.warning(
                self, "读取目标表表头",
                "请先填写 AirScript Webhook 地址和 AirScript 令牌。")
            return
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            headers, _start_row = monitor_engine.airsync_read_target_headers(
                webhook, token, sheet)
        except Exception as exc:
            QMessageBox.warning(self, "读取目标表表头失败", str(exc))
            return
        finally:
            QApplication.restoreOverrideCursor()
        if not headers:
            QMessageBox.warning(
                self, "读取目标表表头",
                "目标表首行没有读到表头，请检查目标 Sheet 名称是否正确。")
            return
        self._airsync_target_headers = headers
        self._refresh_airsync_target_choices()
        if self.airsync_mapping_table.rowCount() == 0:
            for h in headers:
                self._airsync_add_mapping_row(h, "")
            self._mark_form_dirty()
        preview = "、".join(headers[:12]) + ("…" if len(headers) > 12 else "")
        QMessageBox.information(
            self, "读取成功",
            f"目标表共 {len(headers)} 列：{preview}\n"
            "已填入映射表目标列候选，接下来选择对应的来源列即可。")

    def _read_airsync_source_headers(self):
        """读取本地数据表表头，填入映射表来源列候选（与筛选区「读取表头」一致）。

        监控目录里没匹配文件时，允许手动指定一个数据文件读表头，
        方便在数据文件还没到目录前先把映射配好。
        """
        headers: List[str] = []
        file_path = self._find_source_file()
        if not file_path:
            answer = QMessageBox.question(
                self, "读取来源表表头",
                "监控目录里没有匹配的数据文件，是否手动选择一个文件读取表头？")
            if answer != QMessageBox.StandardButton.Yes:
                return
            picked, _ = QFileDialog.getOpenFileName(
                self, "选择来源数据文件",
                self.watch_path_edit.text().strip(),
                "Excel 文件 (*.xlsx *.xls *.xlsm *.csv);;所有文件 (*.*)")
            if not picked:
                return
            file_path = picked
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            headers = self._load_headers_from(file_path)
        finally:
            QApplication.restoreOverrideCursor()
        if not headers:
            QMessageBox.warning(
                self, "读取来源表表头",
                f"没读到「{os.path.basename(file_path)}」的表头，"
                "可能不是 Excel 文件或首行没有列名；具体原因见日志面板。")
            return
        self._refresh_airsync_source_choices()
        preview = "、".join(headers[:12]) + ("…" if len(headers) > 12 else "")
        QMessageBox.information(
            self, "读取成功",
            f"来源表共 {len(headers)} 列：{preview}\n"
            "已填入映射表来源列候选项。")

    def _collect_airsync_mappings(self) -> List[dict]:
        result = []
        for r in range(self.airsync_mapping_table.rowCount()):
            widget = self.airsync_mapping_table.cellWidget(r, 0)
            if isinstance(widget, QComboBox):
                target = widget.currentText().strip()
            else:
                item = self.airsync_mapping_table.item(r, 0)
                target = (item.text() if item else "").strip()
            combo = self.airsync_mapping_table.cellWidget(r, 1)
            source = combo.currentText().strip() if isinstance(combo, QComboBox) else ""
            if target and source:
                result.append({"target": target, "source": source})
        return result

    def _collect_airsync_fill_columns(self) -> List[str]:
        from modules.monitor_engine import expand_fill_columns

        result = []
        for r in range(self.airsync_fill_table.rowCount()):
            item = self.airsync_fill_table.item(r, 0)
            target = (item.text() if item else "").strip()
            if target:
                result.append(target)
        # 支持在一格里写 G:J 或 G,H,J，统一展开为逐列后保存
        return expand_fill_columns(result)

    def _populate_airsync_mapping_table(self, mappings):
        self.airsync_mapping_table.setRowCount(0)
        for m in (mappings or []):
            self._airsync_add_mapping_row(
                str(m.get("target") or ""), str(m.get("source") or ""))

    def _populate_airsync_fill_table(self, columns):
        self.airsync_fill_table.setRowCount(0)
        for col in (columns or []):
            self._airsync_add_fill_row(str(col))

    def _on_airsync_mapping_toggled(self, on: bool):
        self.airsync_mapping_table.setEnabled(on)
        self.airsync_map_add_btn.setEnabled(on)
        self.airsync_map_del_btn.setEnabled(on)

    def _on_airsync_fill_toggled(self, on: bool):
        self.airsync_fill_table.setEnabled(on)
        self.airsync_fill_add_btn.setEnabled(on)
        self.airsync_fill_del_btn.setEnabled(on)
        self.airsync_script_btn.setEnabled(on)
        self.airsync_fill_lookback_spin.setEnabled(on)
        self.airsync_fill_repair_check.setEnabled(on)

    def _copy_airsync_fill_script(self):
        QApplication.clipboard().setText(_AIRSCRIPT_FILL_SNIPPET)
        QMessageBox.information(
            self, "已复制",
            "copyFillDown 函数已复制到剪贴板。\n"
            "请粘贴到 WPS AirScript 脚本，并在入口按 function 分发处加入：\n"
            "if (fn === 'copyFillDown') return copyFillDown(argv);")

    # -------------------- 多条件排序 --------------------
    def _sort_column_combo(self, current: str = "") -> QComboBox:
        combo = QComboBox()
        combo.setEditable(True)
        combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        combo.addItem("")
        for h in self._current_headers():
            combo.addItem(h)
        combo.setCurrentText(str(current or ""))
        combo.currentTextChanged.connect(self._mark_form_dirty)
        return combo

    def _sort_order_combo(self, order: str = "asc") -> QComboBox:
        combo = QComboBox()
        combo.addItem("升序", "asc")
        combo.addItem("降序", "desc")
        idx = combo.findData(str(order or "asc"))
        combo.setCurrentIndex(idx if idx >= 0 else 0)
        combo.currentIndexChanged.connect(self._mark_form_dirty)
        return combo

    def _add_sort_row(self, column: str = "", order: str = "asc"):
        row = self.monitor_sort_table.rowCount()
        self.monitor_sort_table.insertRow(row)
        self.monitor_sort_table.setCellWidget(
            row, 0, self._sort_column_combo(column))
        self.monitor_sort_table.setCellWidget(
            row, 1, self._sort_order_combo(order))

    def _del_sort_rows(self):
        rows = sorted(
            {i.row() for i in self.monitor_sort_table.selectedIndexes()},
            reverse=True)
        for r in rows:
            self.monitor_sort_table.removeRow(r)
        self._mark_form_dirty()

    def _refresh_sort_column_choices(self):
        """表头读取后刷新排序表里的列下拉（保留用户已填内容）。"""
        headers = self._current_headers()
        for r in range(self.monitor_sort_table.rowCount()):
            combo = self.monitor_sort_table.cellWidget(r, 0)
            if not isinstance(combo, QComboBox):
                continue
            current = combo.currentText()
            combo.blockSignals(True)
            combo.clear()
            combo.addItem("")
            for h in headers:
                combo.addItem(h)
            combo.setCurrentText(current)
            combo.blockSignals(False)

    def _collect_sort_rules(self) -> List[dict]:
        result = []
        for r in range(self.monitor_sort_table.rowCount()):
            combo = self.monitor_sort_table.cellWidget(r, 0)
            order_combo = self.monitor_sort_table.cellWidget(r, 1)
            column = (combo.currentText().strip()
                      if isinstance(combo, QComboBox) else "")
            if not column:
                continue
            order = (order_combo.currentData()
                     if isinstance(order_combo, QComboBox) else "asc") or "asc"
            result.append({"column": column, "order": order})
        return normalize_sort_rules(result)

    def _populate_sort_rows(self, rules):
        self.monitor_sort_table.setRowCount(0)
        for rule in (rules or []):
            self._add_sort_row(
                str(rule.get("column") or ""), str(rule.get("order") or "asc"))

    def _on_sort_toggled(self, on: bool):
        self.monitor_sort_table.setEnabled(on)
        self.monitor_sort_add_btn.setEnabled(on)
        self.monitor_sort_del_btn.setEnabled(on)

    def _build_clean_rules(self, cols) -> List:
        from modules.monitor_config import CleanRule

        rules = []
        for c in cols:
            rules.append(CleanRule(
                column=c,
                strip_space=self.strip_space_check.isChecked(),
                drop_empty=self.drop_empty_check.isChecked(),
                keep_digits_only=self.digits_check.isChecked(),
                take_first_n=self.take_first_spin.value(),
                require_prefix=self.prefix_edit.text().strip(),
                on_fail=self.clean_fail_combo.currentData() or "drop",
            ))
        return rules

    def _on_import_profile(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "导入监控配置", "", "监控配置 (*.json)")
        if not path:
            return
        try:
            import json as _json
            from modules.monitor_config import MonitorTask as _MT

            with open(path, "r", encoding="utf-8") as fp:
                raw = _json.load(fp)
            task = _MT.from_dict(raw)
            task.id = task.id or ""
            self.store.save(task)          # 落成 profiles 独立配置
            self.current_task_id = task.id
            self.reload_tasks()
            self._set_list_selection(task.id)
            self._load_task_to_form(task)
            self.log(f"[监控] 已导入配置「{task.name}」")
        except Exception as exc:
            QMessageBox.warning(self, "导入失败", str(exc))

    # ----------------------------- 表单 <-> 任务 -----------------------------
    def _load_task_to_form(self, task: MonitorTask):
        self._loading_form = True
        try:
            self.name_edit.setText(task.name)
            self.watch_path_edit.setText(task.watch_path)
            self.pattern_edit.setText(task.file_pattern)
            self.file_prefix_edit.setText(task.file_prefix)
            self.interval_spin.setValue(task.poll_interval_min)
            self._fill_sheet_combo(
                self.sheet_combo, [], task.sheet_name, "（第一个工作表）")
            self.filter_column_combo.setCurrentText(task.filter_column)
            self.filter_values_edit.setPlainText("\n".join(task.filter_values))
            self.compare_check.setChecked(task.compare_enabled)
            self.no_compare_check.setChecked(not task.compare_enabled)
            self.send_text_check.setChecked(task.send_text)
            self.send_image_check.setChecked(task.send_image)
            self.send_file_check.setChecked(task.send_file)
            self.monitor_minimize_check.setChecked(getattr(task, "minimize_after", True))
            self.limit_enabled_check.setChecked(task.limit_enabled)
            self.limit_op_combo.setEnabled(task.limit_enabled)
            self.limit_count_spin.setEnabled(task.limit_enabled)
            idx_lim = self.limit_op_combo.findData(task.limit_op)
            self.limit_op_combo.setCurrentIndex(idx_lim if idx_lim >= 0 else 0)
            self.limit_count_spin.setValue(task.limit_count)
            self.limit_airsync_check.setChecked(
                bool(getattr(task, "limit_write_airsync", False)))
            self.limit_airsync_check.setEnabled(task.limit_enabled)
            self.snapshot_check.setChecked(task.snapshot_enabled)
            self.snapshot_range_edit.setText(task.snapshot_range)
            self._fill_sheet_combo(
                self.snapshot_sheet_combo, [],
                getattr(task, "snapshot_sheet", "") or "", "（同数据表）")
            self.text_title_edit.setPlainText(task.text_title)
            self.text_detail_check.setChecked(task.text_detail)
            self.remark_edit.setText(task.remark_text)
            self.monitor_sort_check.setChecked(
                bool(getattr(task, "sort_enabled", False)))
            _sort_rules = normalize_sort_rules(
                getattr(task, "sort_rules", None))
            if not _sort_rules:
                # 兼容旧任务：单列字段迁移成一条规则
                _legacy_col = str(getattr(task, "sort_column", "") or "").strip()
                if _legacy_col:
                    _sort_rules = [{
                        "column": _legacy_col,
                        "order": str(getattr(task, "sort_order", "asc") or "asc"),
                    }]
            self._populate_sort_rows(_sort_rules)
            self._on_sort_toggled(self.monitor_sort_check.isChecked())
            idx_order = self.send_order_combo.findData(
                getattr(task, "send_order", None))
            self.send_order_combo.setCurrentIndex(idx_order if idx_order >= 0 else 0)
            self.airsync_check.setChecked(task.airsync_enabled)
            self.airsync_webhook_edit.setText(task.airsync_webhook)
            self.airsync_token_edit.setText(task.airsync_token)
            self.airsync_sheet_edit.setText(task.airsync_sheet)
            self.airsync_start_col_spin.setValue(task.airsync_start_col)
            self.airsync_col_count_spin.setValue(task.airsync_col_count)
            self.airsync_mapping_check.setChecked(
                bool(getattr(task, "airsync_mapping_enabled", False)))
            self._populate_airsync_mapping_table(
                getattr(task, "airsync_mappings", []) or [])
            self.airsync_fill_check.setChecked(
                bool(getattr(task, "airsync_fill_enabled", False)))
            self._populate_airsync_fill_table(
                getattr(task, "airsync_fill_columns", []) or [])
            self.airsync_fill_lookback_spin.setValue(
                max(1, int(getattr(task, "airsync_fill_lookback", 50) or 50)))
            self.airsync_fill_repair_check.setChecked(
                bool(getattr(task, "airsync_fill_repair", False)))
            self.airsync_detail.setVisible(task.airsync_enabled)
            self.wx_enabled_check.setChecked(getattr(task, "wx_enabled", True))
            self.wxwork_check.setChecked(task.wxwork_enabled)
            self.wxwork_webhook_edit.setText(task.wxwork_webhook)
            self.monitor_agent_api_check.setChecked(
                bool(getattr(task, "agent_api_enabled", False))
            )
            self.wxwork_fail_check.setChecked(task.wxwork_fail_enabled)
            self.wxwork_fail_webhook_edit.setText(task.wxwork_fail_webhook)
            self.wxwork_fail_webhook_edit.setEnabled(task.wxwork_fail_enabled)
            self.wxwork_detail.setVisible(task.wxwork_enabled)
            self.send_source_check.setChecked(task.send_source_file)
            self.include_subdir_check.setChecked(task.include_subdir)
            # 列设置：勾选清洗/保留/对比列，并应用统一清洗方式
            self.strip_space_check.setChecked(True)
            self.drop_empty_check.setChecked(False)
            self.digits_check.setChecked(False)
            self.take_first_spin.setValue(0)
            self.prefix_edit.clear()
            self.clean_fail_combo.setCurrentIndex(0)
            if task.clean_rules:
                r0 = task.clean_rules[0]
                self.strip_space_check.setChecked(r0.strip_space)
                self.drop_empty_check.setChecked(getattr(r0, "drop_empty", False))
                self.digits_check.setChecked(r0.keep_digits_only)
                self.take_first_spin.setValue(r0.take_first_n)
                self.prefix_edit.setText(r0.require_prefix)
                self.clean_fail_combo.setCurrentIndex(
                    0 if getattr(r0, "on_fail", "drop") != "keep" else 1)
            clean_cols = [r.column for r in task.clean_rules if getattr(r, "column", "")]
            self._fill_columns_list(self.clean_cols_list, self._current_headers(),
                                    clean_cols)
            self._fill_columns_list(self.extract_cols_list, self._current_headers(),
                                    task.extract_columns)
            self._fill_columns_list(self.compare_cols_list, self._current_headers(),
                                    task.compare_columns)
            self.recipients_edit.setPlainText("\n".join(task.recipients))
            # 群聊 @ 成员（随任务保存；旧任务无此字段 → 默认关闭/空）
            self.monitor_at_check.setChecked(bool(getattr(task, "at_enabled", False)))
            self.monitor_at_members_edit.setText(
                str(getattr(task, "at_members", "") or "")
            )
            self.monitor_at_all_check.setChecked(bool(getattr(task, "at_all", False)))
            self._set_monitor_at_condition(
                str(getattr(task, "at_condition", "always") or "always"),
                int(getattr(task, "at_count", 0) or 0),
            )
            _mode_idx = self.monitor_at_mode_combo.findData(
                str(getattr(task, "at_attach", "text") or "text")
            )
            self.monitor_at_mode_combo.setCurrentIndex(
                _mode_idx if _mode_idx >= 0 else 0
            )
            self._on_monitor_at_toggled(self.monitor_at_check.isChecked())
            mode_index = {"daily": 0, "weekly": 1, "once": 2}.get(
                task.repeat_mode, 0)
            self.repeat_mode_combo.setCurrentIndex(mode_index)
            for d, cb in self.weekday_checks.items():
                cb.setChecked(d in set(task.days))
            self.run_dates_edit.setText(",".join(task.run_dates))
            has_win = bool(task.active_start and task.active_end)
            self.active_window_check.setChecked(has_win)
            self.active_start_edit.setEnabled(has_win)
            self.active_end_edit.setEnabled(has_win)
            if task.active_start:
                self.active_start_edit.setTime(
                    QTime.fromString(task.active_start, "HH:mm"))
            if task.active_end:
                self.active_end_edit.setTime(
                    QTime.fromString(task.active_end, "HH:mm"))
            has_send_win = bool(
                getattr(task, "send_start", "") and getattr(task, "send_end", ""))
            self.send_window_check.setChecked(has_send_win)
            self.send_start_edit.setEnabled(has_send_win)
            self.send_end_edit.setEnabled(has_send_win)
            if getattr(task, "send_start", ""):
                self.send_start_edit.setTime(
                    QTime.fromString(task.send_start, "HH:mm"))
            if getattr(task, "send_end", ""):
                self.send_end_edit.setTime(
                    QTime.fromString(task.send_end, "HH:mm"))
            self._sync_time_window(self.repeat_mode_combo.currentIndex())
            self._refresh_snapshot_hint()
        finally:
            self._loading_form = False

    def _form_to_task(self, new_id: bool) -> MonitorTask:
        name = self.name_edit.text().strip()
        if not name:
            raise ValueError("请填写监控名称")
        watch_path = self.watch_path_edit.text().strip()
        if not watch_path:
            raise ValueError("请选择监控目录")

        existing_id = None if new_id else self.current_task_id
        task = MonitorTask(id=existing_id or "", name=name)
        task.enabled = True
        task.watch_path = watch_path
        task.file_pattern = self.pattern_edit.text().strip() or "*.xlsx;*.xls"
        task.file_prefix = self.file_prefix_edit.text().strip()
        task.poll_interval_min = self.interval_spin.value()
        task.sheet_name = self._sheet_combo_value(self.sheet_combo)
        task.filter_column = self.filter_column_combo.currentText().strip()
        task.filter_values = self._parse_filter_values(self.filter_values_edit.toPlainText())
        task.compare_enabled = self.compare_check.isChecked()
        task.send_text = self.send_text_check.isChecked()
        task.send_image = self.send_image_check.isChecked()
        task.send_file = self.send_file_check.isChecked()
        task.minimize_after = self.monitor_minimize_check.isChecked()
        task.limit_enabled = self.limit_enabled_check.isChecked()
        task.limit_op = self.limit_op_combo.currentData() or ""
        task.limit_count = self.limit_count_spin.value()
        task.limit_write_airsync = self.limit_airsync_check.isChecked()
        task.snapshot_enabled = self.snapshot_check.isChecked()
        task.snapshot_range = self.snapshot_range_edit.text().strip()
        task.snapshot_sheet = self._sheet_combo_value(self.snapshot_sheet_combo)
        task.text_title = self.text_title_edit.toPlainText().strip()
        task.text_detail = self.text_detail_check.isChecked()
        task.remark_text = self.remark_edit.text().strip()
        task.sort_enabled = self.monitor_sort_check.isChecked()
        _sort_rules = self._collect_sort_rules()
        task.sort_rules = _sort_rules
        # 同步旧字段，保证旧版本/旧配置读取时仍能拿到第一条件
        task.sort_column = _sort_rules[0]["column"] if _sort_rules else ""
        task.sort_order = _sort_rules[0]["order"] if _sort_rules else "asc"
        task.send_order = list(
            self.send_order_combo.currentData() or ["text", "image", "attachment"])
        task.airsync_enabled = self.airsync_check.isChecked()
        task.airsync_webhook = self.airsync_webhook_edit.text().strip()
        task.airsync_token = self.airsync_token_edit.text().strip()
        task.airsync_sheet = self.airsync_sheet_edit.text().strip()
        task.airsync_start_col = self.airsync_start_col_spin.value()
        task.airsync_col_count = self.airsync_col_count_spin.value()
        task.airsync_mapping_enabled = self.airsync_mapping_check.isChecked()
        task.airsync_mappings = self._collect_airsync_mappings()
        task.airsync_fill_enabled = self.airsync_fill_check.isChecked()
        task.airsync_fill_columns = self._collect_airsync_fill_columns()
        task.airsync_fill_lookback = self.airsync_fill_lookback_spin.value()
        task.airsync_fill_repair = self.airsync_fill_repair_check.isChecked()
        if task.airsync_mapping_enabled:
            targets = [m["target"].upper() for m in task.airsync_mappings]
            dup = sorted({t for t in targets if targets.count(t) > 1})
            if dup:
                raise ValueError(f"列映射目标列重复：{', '.join(dup)}")
        if task.airsync_fill_enabled:
            fills = [c.upper() for c in task.airsync_fill_columns]
            dup = sorted({t for t in fills if fills.count(t) > 1})
            if dup:
                raise ValueError(f"公式下拉目标列重复：{', '.join(dup)}")
        if task.airsync_mapping_enabled and task.airsync_fill_enabled:
            overlap = sorted(
                {m["target"].upper() for m in task.airsync_mappings}
                & {c.upper() for c in task.airsync_fill_columns})
            if overlap:
                raise ValueError(
                    f"目标列同时配置了映射和公式下拉：{', '.join(overlap)}")
        task.wx_enabled = self.wx_enabled_check.isChecked()
        task.wxwork_enabled = self.wxwork_check.isChecked()
        task.wxwork_webhook = self.wxwork_webhook_edit.text().strip()
        task.wxwork_fail_enabled = self.wxwork_fail_check.isChecked()
        task.wxwork_fail_webhook = self.wxwork_fail_webhook_edit.text().strip()
        task.agent_api_enabled = self.monitor_agent_api_check.isChecked()
        task.send_source_file = self.send_source_check.isChecked()
        task.include_subdir = self.include_subdir_check.isChecked()
        task.compare_columns = self._selected_cols(self.compare_cols_list)
        task.extract_columns = self._selected_cols(self.extract_cols_list)
        task.clean_rules = self._build_clean_rules(
            self._selected_cols(self.clean_cols_list))
        task.recipients = _parse_recipients(self.recipients_edit.toPlainText())
        task.at_enabled = self.monitor_at_check.isChecked()
        task.at_members = self.monitor_at_members_edit.text().strip()
        task.at_all = self.monitor_at_all_check.isChecked()
        task.at_condition = self.monitor_at_condition_combo.currentData() or "always"
        task.at_count = int(self.monitor_at_count_spin.value())
        task.at_attach = self.monitor_at_mode_combo.currentData() or "text"
        task.repeat_mode = self.repeat_mode_combo.currentData() or "daily"
        task.days = sorted(d for d, cb in self.weekday_checks.items() if cb.isChecked())
        task.run_dates = [d.strip() for d in
                          self.run_dates_edit.text().replace("，", ",").split(",") if d.strip()]
        if self.active_window_check.isChecked():
            task.active_start = self.active_start_edit.time().toString("HH:mm")
            task.active_end = self.active_end_edit.time().toString("HH:mm")
        else:
            task.active_start = ""
            task.active_end = ""
        if self.send_window_check.isChecked():
            task.send_start = self.send_start_edit.time().toString("HH:mm")
            task.send_end = self.send_end_edit.time().toString("HH:mm")
        else:
            task.send_start = ""
            task.send_end = ""

        # 编辑已有任务时，保留历史 baseline/seen_files，避免重复推送。
        # 必须从磁盘读最新值：worker 轮询推进基线后只落盘，GUI 内存 self.tasks
        # 是加载时的旧快照——若用内存旧值覆盖保存，会冲掉 worker 刚推进的新基线，
        # 下一轮轮询把已推送过的行当"新增"重复推送（实测 07:20/07:25 同批数据重复发 3 次）。
        if existing_id:
            source = self.store.get(existing_id) or self.tasks.get(existing_id)
            if source is not None:
                task.baseline = dict(source.baseline)
                task.seen_files = dict(source.seen_files)
                task.created_at = source.created_at
                task.enabled = source.enabled
                # 保留首次启动基线；改动监控目录/规则/前缀时清空，下次轮询重建
                carry_file_baseline_ts(task, source)
        return task

    def _parse_filter_values(self, text: str) -> List[str]:
        values: List[str] = []
        raw = str(text).replace("，", ",").replace(";", ",").replace("；", ",")
        for line in raw.splitlines():
            for part in line.split(","):
                v = part.strip()
                if v and v not in values:
                    values.append(v)
        return values

    # ----------------------------- 操作 -----------------------------
    def _on_add_task(self):
        self.current_task_id = None
        self._set_list_selection(None)
        self._reset_form()

    def _set_list_selection(self, tid: Optional[str]):
        self.task_list.blockSignals(True)
        self.task_list.clearSelection()
        if tid is not None:
            for i in range(self.task_list.count()):
                if self.task_list.item(i).data(Qt.ItemDataRole.UserRole) == tid:
                    self.task_list.setCurrentRow(i)
                    break
        self.task_list.blockSignals(False)

    def _on_delete_task(self):
        tid = self._current_task_id_from_list()
        if not tid:
            QMessageBox.information(self, "提示", "请先选择一个监控任务")
            return
        task = self.tasks.get(tid)
        reply = QMessageBox.question(
            self, "确认删除", f"确定删除监控「{task.name}」吗？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if reply == QMessageBox.StandardButton.Yes:
            self.store.delete(tid)
            self.log(f"[监控] 已删除任务: {task.name}")
            self.current_task_id = None
            self.reload_tasks()

    def _on_toggle_enabled(self):
        tid = self._current_task_id_from_list()
        if not tid:
            QMessageBox.information(self, "提示", "请先选择一个监控任务")
            return
        task = self.tasks.get(tid)
        new_state = not task.enabled
        self.store.set_enabled(tid, new_state)
        task.enabled = new_state
        self.log(f"[监控] 任务「{task.name}」已{'启用' if new_state else '禁用'}")
        self.reload_tasks()

    def _on_save(self):
        try:
            task = self._form_to_task(new_id=self.current_task_id is None)
        except ValueError as exc:
            QMessageBox.warning(self, "信息不完整", str(exc))
            return
        saved = self.store.save(task)
        self.log(f"[监控] 已保存监控「{saved.name}」")
        self._clear_form_dirty()
        self.current_task_id = saved.id
        self.reload_tasks()

    def _reset_form(self):
        self._loading_form = True
        try:
            self.name_edit.clear()
            self.watch_path_edit.clear()
            self.pattern_edit.setText("*.xlsx;*.xls")
            self.prefix_edit.clear()
            self.interval_spin.setValue(5)
            self._fill_sheet_combo(
                self.sheet_combo, [], "", "（第一个工作表）")
            self.filter_column_combo.clear()
            self.filter_column_loaded = False
            self.filter_column_combo.setCurrentText("")
            self.filter_values_edit.clear()
            self.compare_check.setChecked(True)
            self.no_compare_check.setChecked(False)
            self.send_text_check.setChecked(True)
            self.send_image_check.setChecked(False)
            self.send_file_check.setChecked(False)
            self.monitor_minimize_check.setChecked(True)
            self.limit_enabled_check.setChecked(False)
            self.limit_op_combo.setCurrentIndex(0)
            self.limit_op_combo.setEnabled(False)
            self.limit_count_spin.setValue(0)
            self.limit_count_spin.setEnabled(False)
            self.limit_airsync_check.setChecked(False)
            self.limit_airsync_check.setEnabled(False)
            self.snapshot_check.setChecked(False)
            self.snapshot_range_edit.clear()
            self._fill_sheet_combo(
                self.snapshot_sheet_combo, [], "", "（同数据表）")
            self.text_title_edit.clear()
            self.text_detail_check.setChecked(True)
            self.remark_edit.clear()
            self.monitor_sort_check.setChecked(False)
            self._populate_sort_rows([])
            self.send_order_combo.setCurrentIndex(0)
            self.airsync_check.setChecked(False)
            self.airsync_webhook_edit.clear()
            self.airsync_token_edit.clear()
            self.airsync_sheet_edit.clear()
            self.airsync_start_col_spin.setValue(1)
            self.airsync_col_count_spin.setValue(0)
            self.airsync_mapping_check.setChecked(False)
            self._populate_airsync_mapping_table([])
            self.airsync_fill_check.setChecked(False)
            self._populate_airsync_fill_table([])
            self.airsync_fill_lookback_spin.setValue(50)
            self.airsync_fill_repair_check.setChecked(False)
            self.airsync_detail.setVisible(False)
            self.wx_enabled_check.setChecked(True)
            self.wxwork_check.setChecked(False)
            self.wxwork_webhook_edit.clear()
            self.wxwork_fail_check.setChecked(False)
            self.wxwork_fail_webhook_edit.clear()
            self.wxwork_fail_webhook_edit.setEnabled(False)
            self.wxwork_detail.setVisible(False)
            self.monitor_agent_api_check.setChecked(False)
            self.send_source_check.setChecked(False)
            self.include_subdir_check.setChecked(False)
            self.strip_space_check.setChecked(True)
            self.digits_check.setChecked(False)
            self.take_first_spin.setValue(0)
            self.prefix_edit.clear()
            self.clean_fail_combo.setCurrentIndex(0)
            for lw in (self.clean_cols_list, self.extract_cols_list,
                       self.compare_cols_list,):
                lw.blockSignals(True)
                lw.clear()
                lw.blockSignals(False)
            self.recipients_edit.clear()
            self.monitor_at_check.setChecked(False)
            self.monitor_at_members_edit.clear()
            self.monitor_at_all_check.setChecked(False)
            self._set_monitor_at_condition("always", 0)
            self.monitor_at_mode_combo.setCurrentIndex(0)
            self._on_monitor_at_toggled(False)
            self.repeat_mode_combo.setCurrentIndex(0)
            for cb in self.weekday_checks.values():
                cb.setChecked(False)
            self.run_dates_edit.clear()
            self.active_window_check.setChecked(False)
            self.active_start_edit.setTime(QTime(7, 0))
            self.active_end_edit.setTime(QTime(22, 0))
            self.active_start_edit.setEnabled(False)
            self.active_end_edit.setEnabled(False)
            self.send_window_check.setChecked(False)
            self.send_start_edit.setTime(QTime(8, 0))
            self.send_end_edit.setTime(QTime(22, 0))
            self.send_start_edit.setEnabled(False)
            self.send_end_edit.setEnabled(False)
            self._sync_time_window(0)
            self._refresh_snapshot_hint()
        finally:
            self._loading_form = False
        self._clear_form_dirty()

    # ----------------------------- 轮询 / 立即执行 -----------------------------
    def _start_polling(self):
        # 安全护栏：offscreen（自动化测试/无头环境）绝不启动真实轮询，
        # 否则测试进程会真实读取监控文件、写入智能表格并向微信推送。
        if os.environ.get("QT_QPA_PLATFORM", "").lower() == "offscreen":
            self.poll_status_label.setText("轮询状态: 测试模式未启动")
            self.stop_poll_btn.setText("开始轮询")
            self.log("[监控] 测试模式：未启动真实轮询")
            return
        if self._poll_worker is not None and self._poll_worker.isRunning():
            return
        worker = MonitorWorker(store=self.store, one_shot=False, poll_floor_sec=30.0)
        self._bind_worker_signals(worker)
        self._poll_worker = worker
        self.poll_status_label.setText("轮询状态: 运行中")
        self.stop_poll_btn.setText("停止轮询")
        worker.start()
        self.log("[监控] 轮询已启动 (后台常驻)")

    def _on_toggle_polling(self):
        if self._poll_worker is not None and self._poll_worker.isRunning():
            self._poll_worker.stop()
            self.poll_status_label.setText("轮询状态: 已停止")
            self.stop_poll_btn.setText("开始轮询")
            self.log("[监控] 轮询已停止")
        else:
            self._start_polling()

    def _on_run_once(self):
        # 防重叠：仅防止「手动执行」自身重复执行。与常驻轮询并行是允许的，
        # 由 MonitorWorker 的任务级互斥保证同一任务不会同时被两个 worker 处理
        if self._one_shot_worker is not None and self._one_shot_worker.isRunning():
            self.log("正在执行，请稍候")
            return
        # 保存当前表单到所选任务（保留用户临时修改）
        tid = self._current_task_id_from_list()
        if not tid:
            QMessageBox.information(self, "提示", "请先选择要执行的监控任务")
            return
        try:
            task = self._form_to_task(new_id=False)
        except ValueError as exc:
            QMessageBox.warning(self, "信息不完整", str(exc))
            return
        # 合并保留磁盘上已积累的运行期字段：表单重建会清空这些字段，
        # 若直接覆盖保存会导致手动执行时智能表格去重标记丢失而重复写入
        existing = self.store.get(tid)
        if existing is not None:
            task.airsync_written_keys = list(existing.airsync_written_keys or [])
            task.airsync_pending = list(getattr(existing, "airsync_pending", []) or [])
            task.baseline = dict(existing.baseline or {})
            task.seen_files = dict(existing.seen_files or {})
            task.fail_streak = int(getattr(existing, "fail_streak", 0) or 0)
            task.fail_file = getattr(existing, "fail_file", "") or ""
        # 回写并保存，让 worker 读到最新配置
        self.store.save(task)
        self.tasks[tid] = self.store.get(tid)

        worker = MonitorWorker(store=self.store, one_shot=True, poll_floor_sec=30.0)
        self._bind_worker_signals(worker)
        self._one_shot_worker = worker
        self.log(f"[监控] 手动执行一次: {task.name}")
        worker.start()

    def start_task_once(self, task_id):
        """无弹窗执行指定监控任务一次（供局域网网页复用），返回 (ok, message)。"""
        if self._one_shot_worker is not None and self._one_shot_worker.isRunning():
            return False, "正在执行监控任务，请稍候"
        task = self.store.get(str(task_id))
        if task is None:
            return False, "任务不存在"
        worker = MonitorWorker(store=self.store, one_shot=True,
                               poll_floor_sec=30.0, only_task_id=str(task_id))
        self._bind_worker_signals(worker)
        self._one_shot_worker = worker
        self.log(f"[监控] 手动执行一次: {task.name}")
        worker.start()
        return True, f"已开始执行监控任务「{task.name}」"

    def _bind_worker_signals(self, worker: MonitorWorker):
        worker.progress_toast = None
        worker.log.connect(self._worker_log_signal.emit)
        worker.log.connect(self._append_worker_progress_log)
        worker.task_started.connect(self._on_task_started)
        worker.task_progress.connect(self._on_task_progress)
        worker.task_finished.connect(self._on_task_finished)
        worker.task_paused.connect(self._on_task_paused)
        worker.run_finished.connect(self._on_run_finished)

    def _append_worker_progress_log(self, message: str):
        """worker 日志直接投递主线程，只追加到该 worker 自己的卡片。"""
        toast = getattr(self.sender(), "progress_toast", None)
        if toast is not None:
            try:
                toast.append_log(message)
            except RuntimeError:
                pass

    def _on_task_started(self, task_name: str, total: int):
        worker = self.sender()
        if worker is None:
            return
        try:
            previous = getattr(worker, "progress_toast", None)
            if previous is not None and previous._running:
                previous.close()
        except (RuntimeError, AttributeError):
            pass
        worker.progress_toast = None
        if not self.progress_toast_enabled:
            return
        # 已有其他任务卡片（手动/定时/另一个轮询任务）在显示时不再叠加：
        # 轮询频繁弹出会把用户正在看的任务卡片向上挤出屏幕。
        # 轮询日志仍会写入底部运行日志坞，不会丢失。
        if ToastNotification.running_cards():
            return
        worker.progress_toast = ToastNotification.show_progress(
            f"监控执行中：{task_name}", total=total, parent=self.window(),
            role="monitor",
        )

    def _on_task_progress(self, task_name: str, current: int, total: int):
        toast = getattr(self.sender(), "progress_toast", None)
        if toast is not None:
            try:
                toast.update_progress(
                    current, total, f"{task_name}：{current}/{total}"
                )
            except RuntimeError:
                pass

    def _on_task_finished(self, task_name: str, success: int, failed: int,
                          notify_failed: bool = False):
        self.log(f"[监控] 任务「{task_name}」完成: 成功 {success} / 失败 {failed}")
        # 失败弹窗已迁移至 _on_task_paused（连续失败达阈值才弹一次，避免每轮刷屏）。
        # 此处仅负责：全部成功（连败已清零）时对该任务的暂停通知重新布防，
        # 使下次连续失败再次达到阈值时能重新弹窗提醒。
        if failed == 0:
            self._monitor_fail_notified.discard(task_name)
        # 未创建运行卡片时保持原有监控通知策略，避免每轮额外弹完成通知。
        toast = getattr(self.sender(), "progress_toast", None)
        if toast is not None:
            message = f"监控「{task_name}」\n微信成功 {success}，失败 {failed}"
            if notify_failed and not failed:
                message += "\n其他推送或写入渠道存在失败，详情见日志"
            ToastNotification.finish_progress(
                toast,
                "监控任务失败" if notify_failed else "监控任务完成",
                message, success=not notify_failed,
                duration=8000, parent=self.window(),
            )

    def _on_task_paused(self, task_name: str):
        """监控任务连续发送失败达阈值、被暂停自动重试 → 弹一次红色常驻通知。
        不自动消失；点击关闭并跳转到该失败任务详情。同一任务只在暂停态弹一次，
        恢复成功后（failed==0）重新布防，下次再次达到阈值会重新提醒。"""
        if task_name in self._monitor_fail_notified:
            return
        self._monitor_fail_notified.add(task_name)
        try:
            toast = ToastNotification.show_toast(
                "监控发送失败",
                f"监控「{task_name}」连续发送失败多次，已暂停自动重试该批次；新数据到来会自动恢复（点击查看详情）",
                success=False, parent=self.window(),
                on_click=lambda: self._on_fail_toast_clicked(toast, task_name))
        except Exception:
            logger.exception("[监控] 暂停提醒通知弹出失败")

    def _on_fail_toast_clicked(self, toast, task_name):
        """点击失败通知：关闭通知并跳转到该失败任务详情。"""
        try:
            toast.close()
        except Exception:
            pass
        self._jump_to_failed_task(task_name)

    def _jump_to_failed_task(self, task_name):
        """跳转到失败任务详情：选中任务表单 + 底部日志坞定位到其最近日志。"""
        try:
            tid = next(
                (tid for tid, t in self.tasks.items() if t.name == task_name),
                None)
            if tid is not None:
                self._set_list_selection(tid)
                self.current_task_id = tid
                self._load_task_to_form(self.tasks[tid])
        except Exception:
            logger.exception("[监控] 跳转到失败任务表单失败")
        # 主窗口切到「📡 监控」页并前置
        log_view = None
        try:
            mw = self.window()
            if mw is not None and hasattr(mw, "focus_page"):
                mw.focus_page("monitor")
                mw.showNormal()
                mw.raise_()
                mw.activateWindow()
            dock = getattr(mw, "bottom_dock", None) if mw is not None else None
            if dock is not None:
                log_view = dock.log_text
                dock.flash_attention()
        except Exception:
            logger.exception("[监控] 切换到监控页失败")
        # 滚动到该任务最近一条日志（找不到则到底部）
        try:
            if log_view is None:
                return
            doc = log_view.document()
            cur = doc.find(task_name)
            last = None
            while not cur.isNull():
                last = cur
                cur = doc.find(task_name, cur)
            if last is not None:
                log_view.setTextCursor(last)
            else:
                sb = log_view.verticalScrollBar()
                sb.setValue(sb.maximum())
            log_view.ensureCursorVisible()
        except Exception:
            logger.exception("[监控] 滚动到失败日志失败")

    def _on_run_finished(self):
        # 停止排队中的任务时不会再发 task_finished，运行卡片在此收尾。
        toast = getattr(self.sender(), "progress_toast", None)
        if toast is not None:
            ToastNotification.finish_progress(
                toast, "监控任务已结束", "本轮执行已停止",
                success=True, duration=5000, parent=self.window(),
            )
        self.log("[监控] 本轮执行完毕")

    # ----------------------------- 日志 -----------------------------
    def log(self, message: str) -> None:
        # 只推送给 MainWindow 的底部全局日志坞，避免同一行重复显示
        logger.info(message)
        if self.log_callback:
            try:
                self.log_callback(message)
            except Exception:
                pass

    def _on_worker_log(self, message: str) -> None:
        self.log(message)

    # 停止所有 worker（主窗口退出时调用）
    def shutdown(self):
        for attr in ("_poll_worker", "_one_shot_worker"):
            worker = getattr(self, attr, None)
            if worker is not None:
                try:
                    worker.stop()
                except Exception:
                    pass

    def closeEvent(self, event):
        self.shutdown()
        super().closeEvent(event)


class GlobalSettingsTab(QWidget):
    """「⚙️ 全量设置」主页签：应用级全局设置（跨所有 profile）。

    手风琴栏组（exclusive）容纳：
    - 「🎯 拟人节流」：全局开关 + 档位 + 自定义写动作随机延迟区间，
      关闭可显著加快批量发送（第三方驱动内置拟人节奏默认很慢）。
    - 「🔁 全量默认映射」：作为映射的**最后兜底层**。优先级：
      profile 自身映射 > 最近配置恢复的映射 > 全量默认映射 > 按原名发送。
    """

    # 全局设置被修改后发出，MainWindow 可据此同步应用（如重新 apply_rhythm）
    settings_changed = pyqtSignal()
    # 外观主题切换请求（light / dark / auto）：由 MainWindow 真正应用并持久化
    theme_mode_changed = pyqtSignal(str)
    # 玻璃质感切换请求（standard / clear / solid）：与明暗主题独立组合
    glass_style_changed = pyqtSignal(str)
    # 「立即检测」Agent WeChat 在线状态（由 MainWindow 真正发起探测）
    agent_watch_now = pyqtSignal()
    # 「立即检测」微信登录状态（由 MainWindow 真正发起巡检）
    wx_health_now = pyqtSignal()
    # 请求打开局域网网页控制页面（由 MainWindow 用系统浏览器打开）
    web_open_requested = pyqtSignal()

    # (显示文本, 档位 key)；addItem(text, key) 存数据时以 key 为准
    _PROFILE_TEXT = [("关闭", "off"), ("快速", "fast"), ("自然", "natural"), ("保守", "calm")]
    # (显示文本, 主题模式)
    _THEME_TEXT = [
        ("跟随系统", ui_theme.AUTO),
        ("日间模式", ui_theme.LIGHT),
        ("夜间模式", ui_theme.DARK),
    ]
    # (显示文本, 玻璃质感)
    _GLASS_TEXT = [
        ("经典磨砂（默认）", ui_theme.GLASS_STANDARD),
        ("通透玻璃", ui_theme.GLASS_CLEAR),
        ("实心高对比", ui_theme.GLASS_SOLID),
    ]

    def __init__(self, config_manager):
        super().__init__()
        self.config_manager = config_manager
        self.settings = config_manager.load_global_settings()
        # UI 回填期间屏蔽 onChange 触发，避免写入未初始化控件值
        self._loading = True
        # 关联的映射表文件路径（内存态，随 _collect_settings 持久化）
        self._map_linked_file = ""
        self._change_timer = QTimer(self)
        self._change_timer.setSingleShot(True)
        self._change_timer.setInterval(400)
        self._change_timer.timeout.connect(self._flush_and_emit)

        main_layout = QVBoxLayout(self)
        bar = ChipBar(exclusive=True)
        main_layout.addWidget(bar)
        # 小节切换改由右侧顶部 SectionTabs 分组按钮承担，原芯片条只保留选中态同步
        bar.setVisible(False)

        # ---------------- 外观主题 ----------------
        theme_group = bar.add_section("🎨 外观主题", collapsed=True)
        main_layout.addWidget(theme_group)
        tl = theme_group.contentLayout()

        theme_row = QHBoxLayout()
        theme_row.addWidget(QLabel("界面主题："))
        self._theme_radios: Dict[str, QRadioButton] = {}
        self._theme_btn_group = QButtonGroup(self)
        for text, mode in self._THEME_TEXT:
            radio = QRadioButton(text)
            radio.setCursor(Qt.CursorShape.PointingHandCursor)
            self._theme_btn_group.addButton(radio)
            self._theme_radios[mode] = radio
            theme_row.addWidget(radio)
        theme_row.addStretch()
        tl.addLayout(theme_row)

        theme_tip = QLabel(
            "「跟随系统」会随 Windows 的深浅色设置自动切换；日间/夜间为手动固定。\n"
            "标题栏右上角也有一个 🌙/☀ 快捷按钮，可三态循环切换，两处效果一致。"
        )
        theme_tip.setWordWrap(True)
        ui_theme.apply_tone(theme_tip, "muted", small=True)
        tl.addWidget(theme_tip)

        for mode, radio in self._theme_radios.items():
            radio.toggled.connect(
                lambda checked, m=mode: self._on_theme_radio_toggled(m)
                if checked else None)

        # 玻璃质感：只调玻璃底透明度 / 高光 / 描边，与日间夜间配色自由组合
        glass_row = QHBoxLayout()
        glass_row.addWidget(QLabel("玻璃质感："))
        self._glass_radios: Dict[str, QRadioButton] = {}
        self._glass_btn_group = QButtonGroup(self)
        for text, style in self._GLASS_TEXT:
            radio = QRadioButton(text)
            radio.setCursor(Qt.CursorShape.PointingHandCursor)
            self._glass_btn_group.addButton(radio)
            self._glass_radios[style] = radio
            glass_row.addWidget(radio)
        glass_row.addStretch()
        tl.addLayout(glass_row)

        glass_tip = QLabel(
            "玻璃质感有 3 档：经典磨砂（默认，均衡）／通透玻璃（更透、层次感更强）"
            "／实心高对比（底更实、文字最清晰）。\n"
            "它只改变卡片、按钮、标题栏的半透明质感，不改变明暗配色，重启后保持。"
        )
        glass_tip.setWordWrap(True)
        ui_theme.apply_tone(glass_tip, "muted", small=True)
        tl.addWidget(glass_tip)

        for style, radio in self._glass_radios.items():
            radio.toggled.connect(
                lambda checked, s=style: self._on_glass_radio_toggled(s)
                if checked else None)

        # ---------------- 拟人节流 ----------------
        rhythm_group = bar.add_section("🎯 拟人节流", collapsed=True)
        ## add_section 只登记 section，面板必须由调用方 addWidget 到同列布局，
        ## 否则只有芯片按钮、点击不会显示内容区（与其余页面装配一致）
        main_layout.addWidget(rhythm_group)
        rl = rhythm_group.contentLayout()

        self.rhythm_enable_check = QCheckBox("启用拟人节流（关闭可显著提升批量发送速度）")
        rl.addWidget(self.rhythm_enable_check)

        row = QHBoxLayout()
        row.addWidget(QLabel("节流档位："))
        self.rhythm_profile_combo = QComboBox()
        for text, key in self._PROFILE_TEXT:
            self.rhythm_profile_combo.addItem(text, key)
        row.addWidget(self.rhythm_profile_combo)
        row.addWidget(QLabel("写动作随机间隔(秒)："))
        self.rhythm_min_spin = QDoubleSpinBox()
        self.rhythm_min_spin.setRange(0.0, 30.0)
        self.rhythm_min_spin.setDecimals(1)
        self.rhythm_min_spin.setSingleStep(0.5)
        row.addWidget(self.rhythm_min_spin)
        row.addWidget(QLabel("~"))
        self.rhythm_max_spin = QDoubleSpinBox()
        self.rhythm_max_spin.setRange(0.0, 30.0)
        self.rhythm_max_spin.setDecimals(1)
        self.rhythm_max_spin.setSingleStep(0.5)
        row.addWidget(self.rhythm_max_spin)
        row.addStretch()
        rl.addLayout(row)

        tip = QLabel(
            "拟人节流模拟真人操作节奏以降低微信风控风险。若批量发送等待过久，\n"
            "可将档位设为「快速」或手动把间隔调小，甚至直接关闭本开关。"
        )
        tip.setWordWrap(True)
        ui_theme.apply_tone(tip, "muted", small=True)
        rl.addWidget(tip)

        # ---------------- 群聊 @ 版式 ----------------
        at_group = bar.add_section("💬 群聊 @ 版式", collapsed=True)
        main_layout.addWidget(at_group)
        al = at_group.contentLayout()

        self.at_newline_check = QCheckBox(
            "「跟随文字」时 @ 单独占一行（不与正文连在同一行）")
        self.at_newline_check.setToolTip(
            "只在「@位置 = 跟随文字」且 @ 与文字同一条消息时生效；\n"
            "关闭则维持原样：@ 后面直接跟正文。"
        )
        al.addWidget(self.at_newline_check)

        at_row = QHBoxLayout()
        at_row.addWidget(QLabel("跟随文字时 @ 位置："))
        self.at_pos_combo = QComboBox()
        self.at_pos_combo.addItem("文字开头", "start")
        self.at_pos_combo.addItem("文字末尾", "end")
        at_row.addWidget(self.at_pos_combo)
        at_row.addStretch()
        al.addLayout(at_row)

        at_tip = QLabel(
            "桌面微信通道：开头/末尾均生效；Agent WeChat API 通道由接口固定在\n"
            "消息开头，只支持「单独一行」，末尾选项对 API 通道不生效。"
        )
        at_tip.setWordWrap(True)
        ui_theme.apply_tone(at_tip, "muted", small=True)
        al.addWidget(at_tip)

        # ---------------- 全量默认映射 ----------------
        map_group = bar.add_section("🔁 全量默认映射", collapsed=True)
        main_layout.addWidget(map_group)
        ml = map_group.contentLayout()

        self.map_enable_check = QCheckBox("启用全量默认映射（作为映射兜底层）")
        ml.addWidget(self.map_enable_check)

        drow = QHBoxLayout()
        drow.addWidget(QLabel("未命中映射时的兜底接收人："))
        self.map_default_edit = QLineEdit()
        self.map_default_edit.setPlaceholderText("留空则不使用兜底")
        drow.addWidget(self.map_default_edit)
        ml.addLayout(drow)

        # 映射表文件操作：导入 / 打开 / 关联，与「数据发送」的联系人映射一致
        mrow = QHBoxLayout()
        self.map_link_btn = QPushButton("🔗 关联映射表")
        self.map_import_btn = QPushButton("📥 导入映射表")
        self.map_open_btn = QPushButton("📂 打开映射表")
        self.map_link_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.map_import_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.map_open_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        mrow.addWidget(self.map_link_btn)
        mrow.addWidget(self.map_import_btn)
        mrow.addWidget(self.map_open_btn)
        self.map_file_label = QLabel("未关联映射表文件")
        ui_theme.apply_tone(self.map_file_label, "muted", small=True)
        self.map_file_label.setWordWrap(True)
        mrow.addWidget(self.map_file_label, 1)
        mrow.addStretch()
        ml.addLayout(mrow)

        ml.addWidget(QLabel("映射列表（每行一个，格式：来源1;来源2=接收人1;接收人2）："))
        self.map_edit = QPlainTextEdit()
        self.map_edit.setPlaceholderText('张三;李四=王五\n"孙中枢，孙中枢"=孙中枢')
        self.map_edit.setFixedHeight(140)
        ml.addWidget(self.map_edit)

        tip2 = QLabel(
            "等号左侧可写多个来源名（用 ; 分隔），每个都映射到右侧的接收人列表；\n"
            "逗号属于名字本身，不用作分隔；可用\"\"包裹含分号的完整名字。\n"
            "优先级：配置自身映射 > 最近配置恢复的映射 > 全量默认映射 > 按原名发送。"
        )
        tip2.setWordWrap(True)
        ui_theme.apply_tone(tip2, "muted", small=True)
        ml.addWidget(tip2)

        # ---------------- 任务通知 ----------------
        notification_group = bar.add_section("任务通知", collapsed=True)
        main_layout.addWidget(notification_group)
        nl = notification_group.contentLayout()

        self.progress_toast_check = QCheckBox("任务运行时显示右下角进度卡片")
        self.progress_toast_check.setToolTip(
            "手动发送、监控轮询和定时任务运行时，显示当前进度、进度条和最近日志；"
            "关闭后仍保留原有的完成结果通知"
        )
        nl.addWidget(self.progress_toast_check)
        notification_tip = QLabel(
            "运行中无需切回主界面即可查看进度。成功后卡片自动消失；有失败时常驻，"
            "点击 X 仅关闭，点击卡片其他位置关闭并打开主界面。"
        )
        notification_tip.setWordWrap(True)
        ui_theme.apply_tone(notification_tip, "muted", small=True)
        nl.addWidget(notification_tip)

        # ---------------- Agent WeChat API ----------------
        agent_group = bar.add_section("🤖 Agent WeChat API", collapsed=True)
        main_layout.addWidget(agent_group)
        agl = agent_group.contentLayout()

        ag_row = QHBoxLayout()
        ag_row.addWidget(QLabel("Base URL:"))
        self.agent_base_edit = QLineEdit()
        self.agent_base_edit.setPlaceholderText("http://127.0.0.1:6174/v1")
        ag_row.addWidget(self.agent_base_edit, 1)
        agl.addLayout(ag_row)

        ag_tok_row = QHBoxLayout()
        ag_tok_row.addWidget(QLabel("Token:"))
        self.agent_token_edit = QLineEdit()
        self.agent_token_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.agent_token_edit.setPlaceholderText("API token（请求头 Authorization: Bearer）")
        ag_tok_row.addWidget(self.agent_token_edit, 1)
        agl.addLayout(ag_tok_row)

        ag_acc_row = QHBoxLayout()
        ag_acc_row.addWidget(QLabel("Account(可选):"))
        self.agent_account_edit = QLineEdit()
        self.agent_account_edit.setPlaceholderText("留空 = 自动使用第一个已登录账号")
        ag_acc_row.addWidget(self.agent_account_edit, 1)
        self.agent_test_btn = QPushButton("测试连接")
        ag_acc_row.addWidget(self.agent_test_btn)
        agl.addLayout(ag_acc_row)

        self.agent_status_label = QLabel("")
        self.agent_status_label.setWordWrap(True)
        ui_theme.apply_tone(self.agent_status_label, "muted", small=True)
        agl.addWidget(self.agent_status_label)

        ag_id_row = QHBoxLayout()
        self.agent_id_btn = QPushButton("查询群/联系人 ID")
        self.agent_id_btn.setToolTip(
            "读取当前 Agent WeChat 服务的群和联系人 ID。\n"
            "WPS 等外部系统调用发送接口时需要填群 ID（xxx@chatroom）；\n"
            "可输入群名/人名搜索，选中后复制。")
        ag_id_row.addWidget(self.agent_id_btn)
        ag_id_row.addStretch(1)
        agl.addLayout(ag_id_row)

        agent_tip = QLabel(
            "在手动发送 / 定时任务 / 监控任务里可各自勾选「通过 Agent WeChat API 发送」。\n"
            "该通道直接调用你自建的 agent-wechat HTTP 服务，无需微信桌面窗口；"
            "@ 成员按昵称自动匹配，找不到的会跳过并记录日志。"
        )
        agent_tip.setWordWrap(True)
        ui_theme.apply_tone(agent_tip, "muted", small=True)
        agl.addWidget(agent_tip)

        # 掉线探测：只读 /health + /accounts，不发送消息，不影响微信风控
        watch_row = QHBoxLayout()
        self.agent_watch_check = QCheckBox("检测服务/微信掉线")
        self.agent_watch_check.setToolTip(
            "定时探测 Agent WeChat 服务与微信在线状态：\n"
            "服务器不可达、未登录、connection 非 online 时，右下角弹常驻卡片，"
            "点击卡片打开软件，点 X 关闭。\n"
            "只做只读状态查询，不发送消息，不会触发微信风控。"
        )
        watch_row.addWidget(self.agent_watch_check)
        watch_row.addWidget(QLabel("间隔"))
        self.agent_watch_interval_spin = QSpinBox()
        self.agent_watch_interval_spin.setRange(1, 60)
        self.agent_watch_interval_spin.setSuffix(" 分钟")
        self.agent_watch_interval_spin.setFixedWidth(86)
        self.agent_watch_interval_spin.setToolTip(
            "建议 3 分钟：发现及时，且每天请求量不到 1MB。"
        )
        watch_row.addWidget(self.agent_watch_interval_spin)
        self.agent_watch_now_btn = QPushButton("立即检测")
        watch_row.addWidget(self.agent_watch_now_btn)
        watch_row.addStretch(1)
        agl.addLayout(watch_row)

        self.agent_watch_status_label = QLabel("最近检测：—")
        self.agent_watch_status_label.setWordWrap(True)
        ui_theme.apply_tone(self.agent_watch_status_label, "muted", small=True)
        agl.addWidget(self.agent_watch_status_label)

        # Agent 专属拟人节奏：仅作用于 API 通道，与上方「拟人节流」互相独立
        self.agent_rhythm_check = QCheckBox(
            "启用 Agent 专属拟人节奏（仅本通道，不影响微信窗口发送）")
        self.agent_rhythm_check.setToolTip(
            "养号用：只对 Agent WeChat API 通道生效，与全局「拟人节流」互不影响。\n"
            "每条消息：同一接收人的第 2 条消息起，随机等待指定区间；\n"
            "每个人之间：切换到下一位接收人前，随机等待指定区间。"
        )
        agl.addWidget(self.agent_rhythm_check)

        ar_msg_row = QHBoxLayout()
        ar_msg_row.addWidget(QLabel("每条消息随机间隔(秒)："))
        self.agent_rhythm_msg_min = QDoubleSpinBox()
        self.agent_rhythm_msg_max = QDoubleSpinBox()
        for spin, value in ((self.agent_rhythm_msg_min, 2.0),
                            (self.agent_rhythm_msg_max, 5.0)):
            spin.setRange(0.0, 600.0)
            spin.setDecimals(1)
            spin.setSingleStep(0.5)
            spin.setValue(value)
            spin.setFixedWidth(90)
        ar_msg_row.addWidget(self.agent_rhythm_msg_min)
        ar_msg_row.addWidget(QLabel("~"))
        ar_msg_row.addWidget(self.agent_rhythm_msg_max)
        ar_msg_row.addStretch(1)
        agl.addLayout(ar_msg_row)

        ar_person_row = QHBoxLayout()
        ar_person_row.addWidget(QLabel("每个人之间随机间隔(秒)："))
        self.agent_rhythm_person_min = QDoubleSpinBox()
        self.agent_rhythm_person_max = QDoubleSpinBox()
        for spin, value in ((self.agent_rhythm_person_min, 3.0),
                            (self.agent_rhythm_person_max, 8.0)):
            spin.setRange(0.0, 600.0)
            spin.setDecimals(1)
            spin.setSingleStep(0.5)
            spin.setValue(value)
            spin.setFixedWidth(90)
        ar_person_row.addWidget(self.agent_rhythm_person_min)
        ar_person_row.addWidget(QLabel("~"))
        ar_person_row.addWidget(self.agent_rhythm_person_max)
        ar_person_row.addStretch(1)
        agl.addLayout(ar_person_row)

        ar_tip = QLabel(
            "这两个区间只作用于 Agent WeChat API 通道，与全局「拟人节流」独立；"
            "可在任务运行中随时修改，下一次发送任务生效。"
        )
        ar_tip.setWordWrap(True)
        ui_theme.apply_tone(ar_tip, "muted", small=True)
        agl.addWidget(ar_tip)

        # ---------------- 局域网网页控制 ----------------
        web_group = bar.add_section("🌐 局域网网页控制", collapsed=True)
        main_layout.addWidget(web_group)
        wl = web_group.contentLayout()

        self.web_enable_check = QCheckBox(
            "启用局域网网页控制（手机 / 平板浏览器访问）")
        self.web_enable_check.setToolTip(
            "在电脑上开启内置网页服务后，同一局域网内的手机/平板打开提示的网址，\n"
            "输入网页密码即可查看日志、手动发送、启停定时与监控任务。\n"
            "仅限内网使用，请勿在路由器上把该端口映射到公网。"
        )
        wl.addWidget(self.web_enable_check)

        web_row = QHBoxLayout()
        web_row.addWidget(QLabel("服务端口："))
        self.web_port_spin = QSpinBox()
        self.web_port_spin.setRange(1024, 65535)
        self.web_port_spin.setFixedWidth(110)
        web_row.addWidget(self.web_port_spin)
        self.web_open_btn = QPushButton("🌐 打开网页")
        self.web_open_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        web_row.addWidget(self.web_open_btn)
        web_row.addStretch(1)
        wl.addLayout(web_row)

        self.web_status_label = QLabel("网页服务：未启用")
        self.web_status_label.setWordWrap(True)
        ui_theme.apply_tone(self.web_status_label, "muted", small=True)
        wl.addWidget(self.web_status_label)

        pwd_row = QHBoxLayout()
        pwd_row.addWidget(QLabel("网页密码："))
        self.web_pwd_edit = QLineEdit()
        self.web_pwd_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.web_pwd_edit.setPlaceholderText("设置新密码（至少 4 位）")
        pwd_row.addWidget(self.web_pwd_edit, 1)
        self.web_pwd2_edit = QLineEdit()
        self.web_pwd2_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.web_pwd2_edit.setPlaceholderText("确认新密码")
        pwd_row.addWidget(self.web_pwd2_edit, 1)
        self.web_pwd_save_btn = QPushButton("保存密码")
        pwd_row.addWidget(self.web_pwd_save_btn)
        wl.addLayout(pwd_row)

        self.web_pwd_hint = QLabel("")
        self.web_pwd_hint.setWordWrap(True)
        ui_theme.apply_tone(self.web_pwd_hint, "muted", small=True)
        wl.addWidget(self.web_pwd_hint)

        sess_row = QHBoxLayout()
        sess_row.addWidget(QLabel("登录有效期："))
        self.web_session_combo = QComboBox()
        for text, hours in (("12 小时", 12), ("24 小时", 24),
                            ("3 天", 72), ("7 天", 168),
                            ("永久（不过期）", 0)):
            self.web_session_combo.addItem(text, hours)
        self.web_session_combo.setFixedWidth(140)
        self.web_session_combo.setToolTip(
            "网页/接口登录令牌的有效期，改完对下一次登录生效。\n"
            "外部程序不想处理过期，可在下面生成固定 API Key 免登录调用。")
        sess_row.addWidget(self.web_session_combo)
        sess_row.addStretch(1)
        wl.addLayout(sess_row)

        api_row = QHBoxLayout()
        api_row.addWidget(QLabel("API Key："))
        self.web_api_key_edit = QLineEdit()
        self.web_api_key_edit.setReadOnly(True)
        self.web_api_key_edit.setPlaceholderText("未生成（生成后外部程序免登录调用接口）")
        api_row.addWidget(self.web_api_key_edit, 1)
        self.web_api_key_btn = QPushButton("生成 / 重置")
        self.web_api_key_btn.setToolTip(
            "生成一个长期有效的接口密钥，调用时带请求头 X-Web-Token: <API Key>\n"
            "或 Authorization: Bearer <API Key>。重置后旧密钥立即失效。")
        api_row.addWidget(self.web_api_key_btn)
        self.web_api_key_copy_btn = QPushButton("复制")
        api_row.addWidget(self.web_api_key_copy_btn)
        wl.addLayout(api_row)

        web_tip = QLabel(
            "密码只保存加密摘要，不会以明文保存；忘记密码可直接设置新密码。\n"
            "网页与电脑端共用同一套发送互斥：一端正在发送时，另一端会提示稍后再试。"
        )
        web_tip.setWordWrap(True)
        ui_theme.apply_tone(web_tip, "muted", small=True)
        wl.addWidget(web_tip)

        # ---------------- 微信在线巡检 ----------------
        wx_health_group = bar.add_section("🩺 微信在线巡检", collapsed=True)
        main_layout.addWidget(wx_health_group)
        whl = wx_health_group.contentLayout()

        self.wx_health_check = QCheckBox(
            "微信掉线/未登录时推送企业微信提醒（恢复后也推一条）")
        self.wx_health_check.setToolTip(
            "定时检查微信进程（Weixin.exe）与本地聊天库能否读取：\n"
            "掉线或未登录 → 推一条「掉线提醒」；恢复正常 → 推一条「已恢复」。\n"
            "只做只读检测，不发送任何微信消息，不会触发风控。"
        )
        whl.addWidget(self.wx_health_check)

        wh_row = QHBoxLayout()
        wh_row.addWidget(QLabel("企业微信 webhook："))
        self.wx_health_webhook_edit = QLineEdit()
        self.wx_health_webhook_edit.setPlaceholderText(
            "https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key=...")
        wh_row.addWidget(self.wx_health_webhook_edit, 1)
        whl.addLayout(wh_row)

        wh_interval_row = QHBoxLayout()
        wh_interval_row.addWidget(QLabel("巡检间隔："))
        self.wx_health_interval_spin = QSpinBox()
        self.wx_health_interval_spin.setRange(1, 120)
        self.wx_health_interval_spin.setSuffix(" 分钟")
        self.wx_health_interval_spin.setFixedWidth(96)
        wh_interval_row.addWidget(self.wx_health_interval_spin)
        self.wx_health_now_btn = QPushButton("立即检测")
        wh_interval_row.addWidget(self.wx_health_now_btn)
        wh_interval_row.addStretch(1)
        whl.addLayout(wh_interval_row)

        self.wx_health_status_label = QLabel("微信巡检：未启用")
        self.wx_health_status_label.setWordWrap(True)
        ui_theme.apply_tone(self.wx_health_status_label, "muted", small=True)
        whl.addWidget(self.wx_health_status_label)

        wx_health_tip = QLabel(
            "巡检只看两个东西：微信进程在不在、本地聊天库能不能读。\n"
            "程序本身是否在运行，可用外部程序轮询网页接口 /api/wechat/status 判断。"
        )
        wx_health_tip.setWordWrap(True)
        ui_theme.apply_tone(wx_health_tip, "muted", small=True)
        whl.addWidget(wx_health_tip)

        # ---------------- 待机与空闲 ----------------
        standby_group = bar.add_section("🌙 待机与空闲", collapsed=True)
        main_layout.addWidget(standby_group)
        sl = standby_group.contentLayout()

        self.idle_standby_check = QCheckBox("无操作时自动进入待机画面")
        self.idle_standby_check.setToolTip(
            "只统计本软件内的鼠标/键盘操作；后台发送 / 定时 / 监控任务不受影响")
        sl.addWidget(self.idle_standby_check)

        srow = QHBoxLayout()
        srow.addWidget(QLabel("空闲判定：超过"))
        self.idle_minutes_spin = QSpinBox()
        self.idle_minutes_spin.setRange(1, 120)
        self.idle_minutes_spin.setSuffix(" 分钟")
        self.idle_minutes_spin.setToolTip(
            "超过该时长在本软件里没有任何鼠标/键盘操作，自动切到时钟待机画面")
        srow.addWidget(self.idle_minutes_spin)
        srow.addWidget(QLabel("无操作自动进入待机"))
        srow.addStretch()
        sl.addLayout(srow)

        standby_tip = QLabel(
            "只统计本软件内的操作：在 Excel / 微信等其它程序中工作不会被误判；\n"
            "待机只是把界面收成时钟画面，后台发送 / 定时 / 监控任务照常运行。"
        )
        standby_tip.setWordWrap(True)
        ui_theme.apply_tone(standby_tip, "muted", small=True)
        sl.addWidget(standby_tip)

        # 立即生效的信号连接
        self.rhythm_enable_check.toggled.connect(self._on_immediate_change)
        self.rhythm_profile_combo.currentIndexChanged.connect(self._on_immediate_change)
        # 文本类控件（含拖拽/粘贴）用防抖合并，避免一次编辑多次落盘
        self.map_enable_check.toggled.connect(self._on_debounced_change)
        self.map_default_edit.editingFinished.connect(self._on_debounced_change)
        self.map_edit.textChanged.connect(self._on_debounced_change)
        self.map_link_btn.clicked.connect(self._on_link_mapping_file)
        self.map_import_btn.clicked.connect(self._on_import_mapping_file)
        self.map_open_btn.clicked.connect(self._on_open_mapping_file)
        self.idle_standby_check.toggled.connect(self._on_debounced_change)
        self.idle_minutes_spin.valueChanged.connect(self._on_debounced_change)
        self.progress_toast_check.toggled.connect(self._on_immediate_change)
        self.at_newline_check.toggled.connect(self._on_immediate_change)
        self.at_pos_combo.currentIndexChanged.connect(self._on_immediate_change)
        self.agent_base_edit.editingFinished.connect(self._on_debounced_change)
        self.agent_token_edit.editingFinished.connect(self._on_debounced_change)
        self.agent_account_edit.editingFinished.connect(self._on_debounced_change)
        self.agent_test_btn.clicked.connect(self._on_test_agent_api)
        self.agent_id_btn.clicked.connect(self._open_agent_id_lookup)
        self.agent_watch_check.toggled.connect(self._on_immediate_change)
        self.agent_watch_interval_spin.valueChanged.connect(
            self._on_immediate_change)
        self.agent_watch_now_btn.clicked.connect(self.agent_watch_now.emit)
        self.agent_rhythm_check.toggled.connect(self._on_immediate_change)
        for _spin in (self.agent_rhythm_msg_min, self.agent_rhythm_msg_max,
                      self.agent_rhythm_person_min, self.agent_rhythm_person_max):
            _spin.valueChanged.connect(self._on_debounced_change)
        # 局域网网页控制：开关/端口改动后防抖重启服务；密码单独保存
        self.web_enable_check.toggled.connect(self._on_immediate_change)
        self.web_port_spin.valueChanged.connect(self._on_debounced_change)
        self.web_pwd_save_btn.clicked.connect(self._on_save_web_password)
        self.web_open_btn.clicked.connect(self.web_open_requested.emit)
        self.web_session_combo.currentIndexChanged.connect(
            self._on_debounced_change)
        self.web_api_key_btn.clicked.connect(self._on_generate_api_key)
        self.web_api_key_copy_btn.clicked.connect(self._on_copy_api_key)
        # 微信在线巡检：开关/间隔立即生效，webhook 用防抖
        self.wx_health_check.toggled.connect(self._on_immediate_change)
        self.wx_health_interval_spin.valueChanged.connect(
            self._on_debounced_change)
        self.wx_health_webhook_edit.editingFinished.connect(
            self._on_debounced_change)
        self.wx_health_now_btn.clicked.connect(self.wx_health_now.emit)

        self._load_to_ui()
        self._loading = False

        # 供手风琴 / 窗口弹性与左侧导航统一遍历
        self._collapsible_groups = [
            theme_group, rhythm_group, at_group, map_group, notification_group,
            agent_group, web_group, wx_health_group, standby_group
        ]
        self.theme_group = theme_group
        self.rhythm_group = rhythm_group
        self.at_group = at_group
        self.map_group = map_group
        self.notification_group = notification_group
        self.agent_group = agent_group
        self.web_group = web_group
        self.standby_group = standby_group
        self.nav_sections = [
            ("theme", "外观主题", [theme_group]),
            ("rhythm", "拟人节流", [rhythm_group]),
            ("at_layout", "群聊 @", [at_group]),
            ("mapping", "全量映射", [map_group]),
            ("notification", "任务通知", [notification_group]),
            ("agent_api", "Agent WeChat", [agent_group]),
            ("web", "网页控制", [web_group]),
            ("wx_health", "微信巡检", [wx_health_group]),
            ("standby", "待机与空闲", [standby_group]),
        ]
        # 右侧顶部小节按钮的分组展示
        self.section_spec = [
            ("⚙ 设置", [("theme", "外观主题"),
                        ("rhythm", "拟人节流"),
                        ("at_layout", "群聊 @"),
                        ("mapping", "全量映射"),
                        ("notification", "任务通知"),
                        ("agent_api", "Agent WeChat"),
                        ("web", "网页控制"),
                        ("wx_health", "微信巡检"),
                        ("standby", "待机与空闲")]),
        ]

    # ---------------- 外观主题 --------------
    def _on_theme_radio_toggled(self, mode: str) -> None:
        if self._loading:
            return
        self.theme_mode_changed.emit(mode)

    def sync_theme_mode(self, mode: str) -> None:
        """外部（标题栏快捷按钮 / 跟随系统）切换后回填单选，不触发信号。"""
        radio = self._theme_radios.get(str(mode or "").lower())
        if radio is None or radio.isChecked():
            return
        self._loading = True
        try:
            radio.setChecked(True)
        finally:
            self._loading = False

    # ---------------- 玻璃质感 --------------
    def _on_glass_radio_toggled(self, style: str) -> None:
        if self._loading:
            return
        self.glass_style_changed.emit(style)

    def sync_glass_style(self, style: str) -> None:
        """外部切换玻璃质感后回填单选，不触发信号。"""
        radio = self._glass_radios.get(str(style or "").lower())
        if radio is None or radio.isChecked():
            return
        prev = self._loading
        self._loading = True
        try:
            radio.setChecked(True)
        finally:
            self._loading = prev

    # ---------------- UI <-> 设置 -----------------
    def _load_to_ui(self):
        rh = self.settings.get("rhythm") or {}
        self.rhythm_enable_check.setChecked(bool(rh.get("enabled", False)))
        idx = self.rhythm_profile_combo.findData(str(rh.get("profile", "off")))
        if idx < 0:
            idx = 0
        self.rhythm_profile_combo.setCurrentIndex(idx)
        self.rhythm_min_spin.setValue(float(rh.get("min_delay", 0.0)))
        self.rhythm_max_spin.setValue(float(rh.get("max_delay", 0.0)))

        dm = self.settings.get("default_mapping") or {}
        self.map_enable_check.setChecked(bool(dm.get("enabled", False)))
        self.map_default_edit.setText(str(dm.get("default_recipient", "") or ""))
        self._map_linked_file = str(dm.get("mapping_file", "") or "").strip()
        self._update_map_file_label()
        lines = []
        for m in (dm.get("mappings") or []):
            src = str(m.get("source_value", "") or "").strip()
            recips = [str(r).strip() for r in (m.get("recipients") or []) if str(r).strip()]
            if src and recips:
                lines.append(
                    f"{self._fmt_mapping_name(src)}="
                    f"{';'.join(self._fmt_mapping_name(r) for r in recips)}"
                )
        self.map_edit.setPlainText("\n".join(lines))

        self.progress_toast_check.setChecked(
            bool(self.settings.get("progress_toast_enabled", True))
        )

        # 群聊 @ 版式：单独一行 + 开头/末尾
        self.at_newline_check.setChecked(
            bool(self.settings.get("at_newline", False))
        )
        _at_pos = str(self.settings.get("at_position", "start") or "start")
        _at_idx = self.at_pos_combo.findData(_at_pos)
        self.at_pos_combo.setCurrentIndex(_at_idx if _at_idx >= 0 else 0)

        # Agent WeChat API 连接信息（全局唯一，供各任务勾选后复用）
        self.agent_base_edit.setText(
            str(self.settings.get("agent_api_base_url", "") or "")
        )
        self.agent_token_edit.setText(
            str(self.settings.get("agent_api_token", "") or "")
        )
        self.agent_account_edit.setText(
            str(self.settings.get("agent_api_account", "") or "")
        )
        self.agent_watch_check.setChecked(
            bool(self.settings.get("agent_api_watch_enabled", False))
        )
        try:
            _watch_min = int(self.settings.get("agent_api_watch_interval_min", 3))
        except (TypeError, ValueError):
            _watch_min = 3
        self.agent_watch_interval_spin.setValue(max(1, min(60, _watch_min)))

        ar = self.settings.get("agent_api_rhythm") or {}
        if not isinstance(ar, dict):
            ar = {}
        self.agent_rhythm_check.setChecked(bool(ar.get("enabled", False)))
        for _spin, _key, _default in (
            (self.agent_rhythm_msg_min, "msg_min", 2.0),
            (self.agent_rhythm_msg_max, "msg_max", 5.0),
            (self.agent_rhythm_person_min, "person_min", 3.0),
            (self.agent_rhythm_person_max, "person_max", 8.0),
        ):
            try:
                _spin.setValue(float(ar.get(_key, _default)))
            except (TypeError, ValueError):
                _spin.setValue(_default)

        st = self.settings.get("standby") or {}
        self.idle_standby_check.setChecked(bool(st.get("idle_enabled", True)))
        try:
            idle_minutes = int(st.get("idle_minutes", 10))
        except (TypeError, ValueError):
            idle_minutes = 10
        self.idle_minutes_spin.setValue(max(1, min(120, idle_minutes)))

        # 局域网网页控制
        self.web_enable_check.setChecked(
            bool(self.settings.get("web_enabled", False)))
        try:
            web_port = int(self.settings.get("web_port", 8765))
        except (TypeError, ValueError):
            web_port = 8765
        self.web_port_spin.setValue(max(1024, min(65535, web_port)))
        self.web_pwd_hint.setText(
            f"已设置网页密码（摘要 {str(self.settings.get('web_password_hash'))[:8]}…）"
            if self.settings.get("web_password_hash") else
            "尚未设置网页密码，请先设置后再启用网页控制"
        )
        sess_idx = self.web_session_combo.findData(
            int(self.settings.get("web_session_hours", 12) or 0))
        self.web_session_combo.setCurrentIndex(sess_idx if sess_idx >= 0 else 0)
        self.web_api_key_edit.setText(
            str(self.settings.get("web_api_key", "") or ""))

        # 微信在线巡检
        self.wx_health_check.setChecked(
            bool(self.settings.get("wx_health_enabled", False)))
        self.wx_health_webhook_edit.setText(
            str(self.settings.get("wx_health_webhook", "") or ""))
        try:
            wx_minutes = int(self.settings.get("wx_health_interval_min", 5))
        except (TypeError, ValueError):
            wx_minutes = 5
        self.wx_health_interval_spin.setValue(max(1, min(120, wx_minutes)))

    @staticmethod
    def _fmt_mapping_name(name):
        """名字含分隔符/等号时用引号包裹，保证往返解析不歧义。"""
        if any(c in name for c in (";", "；", "=")):
            return f'"{name}"'
        return name

    @staticmethod
    def _split_mapping_names(text):
        """按分隔符切分名字；分隔符为 ; ；（引号内的分隔符不生效）。

        逗号**不是**分隔符——名字本身可能含逗号（如"孙中枢，孙中枢"）。
        返回去引号后的干净名字列表（含空串，由调用方过滤）。
        """
        parts = []
        buf = []
        in_quote = False
        for ch in text:
            if ch == '"':
                in_quote = not in_quote
                buf.append(ch)
            elif ch in (";", "；") and not in_quote:
                parts.append("".join(buf).strip())
                buf = []
            else:
                buf.append(ch)
        parts.append("".join(buf).strip())
        out = []
        for p in parts:
            p = p.strip()
            if p.startswith('"') and p.endswith('"') and len(p) >= 2:
                p = p[1:-1].strip()
            out.append(p)
        return out

    # ---------------- 映射表文件：关联 / 导入 / 打开 ----------------
    @staticmethod
    def _plain_split_values(raw):
        """把映射表文件单元格拆成多个值：按 / ; ；、。， 分隔，去空白空串。

        与 field 版 _split_rm_values 一致（普通联系人也用这套分隔符），
        保证「导入」与「数据发送」的映射表文件格式互通。

        引号包裹的整串视为一个完整值：其内部的分隔符（含逗号）不生效，
        并去掉两端引号——如 `"孙中枢,孙中枢"` 应保留为单个 `孙中枢,孙中枢`，
        而不是被拆成 `孙中枢` 与 `孙中枢"`（与 _split_mapping_names 行为一致）。
        """
        if not raw:
            return []
        text = str(raw).strip()
        if not text:
            return []
        seps = ("/", ";", "；", "、", "。", "，", ",", " ", "\t")
        parts = []
        buf = []
        in_quote = False
        for ch in text:
            if ch == '"':
                in_quote = not in_quote
                buf.append(ch)
            elif ch in seps and not in_quote:
                parts.append("".join(buf).strip())
                buf = []
            else:
                buf.append(ch)
        parts.append("".join(buf).strip())
        out = []
        for p in parts:
            p = p.strip()
            if p.startswith('"') and p.endswith('"') and len(p) >= 2:
                p = p[1:-1].strip()
            if p:
                out.append(p)
        return out

    def _update_map_file_label(self):
        if self._map_linked_file:
            self.map_file_label.setText("已关联: " + self._map_linked_file)
            self.map_link_btn.setToolTip(self._map_linked_file)
        else:
            self.map_file_label.setText("未关联映射表文件")
            self.map_link_btn.setToolTip("关联一个映射表文件路径")

    def _map_file_dir(self):
        cur = self._map_linked_file
        if cur and os.path.isdir(os.path.dirname(cur)):
            return os.path.dirname(cur)
        return ""

    def _on_link_mapping_file(self):
        """关联一个映射表文件（.xlsx/.csv），保存到 global settings 的 mapping_file。"""
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择映射表文件",
            self._map_file_dir(),
            "映射表 (*.xlsx *.xls *.csv);;所有文件 (*.*)",
        )
        if not path:
            return
        self._map_linked_file = os.path.abspath(path)
        self._update_map_file_label()
        logger.info(f"已关联全量默认映射表文件: {self._map_linked_file}")
        self._on_debounced_change()  # 持久化 mapping_file

    def _on_open_mapping_file(self):
        """用系统默认编辑器（Excel/WPS）打开已关联的映射表文件。"""
        path = self._map_linked_file
        if not path or not os.path.isfile(path):
            start_dir = self._map_file_dir()
            picked, _ = QFileDialog.getOpenFileName(
                self,
                "选择要打开的映射表文件",
                start_dir,
                "映射表 (*.xlsx *.xls *.csv);;所有文件 (*.*)",
            )
            if not picked:
                return
            path = os.path.abspath(picked)
            self._map_linked_file = path
            self._update_map_file_label()
            self._on_debounced_change()
        try:
            if hasattr(os, "startfile"):
                os.startfile(path)
            else:
                QDesktopServices.openUrl(QUrl.fromLocalFile(path))
            logger.info(f"已用系统默认程序打开全量映射表: {path}")
        except OSError as exc:
            QMessageBox.warning(
                self, "打开失败",
                f"无法打开映射表文件:\n{path}\n\n错误: {exc}",
            )

    def _on_import_mapping_file(self):
        """从 .xlsx/.csv 导入映射关系，合并进全量默认映射列表。

        两列结构（与「数据发送」映射表一致）：
          第一列 = 来源名（可 / ; 分隔多个，共享同一组接收人）
          第二列 = 接收人（可 / ; 分隔多人）
        合并规则：同一来源若已存在于文本里，用文件数据覆盖；文件里多行同源合并。
        """
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择映射表文件",
            self._map_file_dir(),
            "映射表 (*.xlsx *.xls *.csv);;所有文件 (*.*)",
        )
        if not path:
            return

        try:
            from modules.wps_cloud import read_one_sheet, read_sheet_names
        except ImportError as exc:
            QMessageBox.critical(self, "导入失败", f"缺少必要模块: {exc}")
            return

        try:
            names = read_sheet_names(path, log_fn=lambda m: logger.info(m))
            if not names:
                QMessageBox.warning(self, "导入失败", "无法读取工作表名称")
                return
            rows = read_one_sheet(path, names[0], log_fn=lambda m: logger.info(m))
        except Exception as exc:
            QMessageBox.warning(self, "导入失败", f"读取映射表失败:\n{path}\n\n错误: {exc}")
            return
        if not rows:
            QMessageBox.warning(self, "导入失败", "映射表为空或无有效数据")
            return

        # 先读回当前文本编辑框里的映射，合并后覆盖写回
        merged = {}
        for m in self._collect_mapping_rows_from_edit():
            merged[m["source_value"]] = m["recipients"]

        imported_count = 0
        for row in rows:
            if not row or len(row) < 2:
                continue
            srcs = self._plain_split_values(row[0])
            recips = self._plain_split_values(row[1])
            if not srcs or not recips:
                continue
            for s in srcs:
                merged[s] = list(recips)
                imported_count += 1

        lines = []
        for src, recips in merged.items():
            lines.append(
                f"{self._fmt_mapping_name(src)}="
                f"{';'.join(self._fmt_mapping_name(r) for r in recips)}"
            )
        self.map_edit.setPlainText("\n".join(lines))

        self._map_linked_file = os.path.abspath(path)
        self._update_map_file_label()
        self._on_debounced_change()
        logger.info(
            f"导入全量映射完成：合并后共 {len(merged)} 条映射"
            f"（本次新增/覆盖 {imported_count} 条），来源: {path}"
        )

    def _collect_mapping_rows_from_edit(self):
        """把全量映射文本解析为 [{source_value, recipients}]，key 去重合并。"""
        merged = {}
        for line in self.map_edit.toPlainText().splitlines():
            line = line.strip()
            if not line or "=" not in line:
                continue
            src_raw, recips_raw = line.split("=", 1)
            srcs = [s for s in self._split_mapping_names(src_raw) if s]
            recips = [r for r in self._split_mapping_names(recips_raw) if r]
            if not srcs or not recips:
                continue
            for src in srcs:
                merged.setdefault(src, []).extend(recips)
        return [
            {"source_value": src, "recipients": recips}
            for src, recips in merged.items()
        ]

    def _collect_settings(self):
        profile = str(self.rhythm_profile_combo.currentData() or "off")
        min_delay = round(float(self.rhythm_min_spin.value()), 1)
        max_delay = round(float(self.rhythm_max_spin.value()), 1)
        if min_delay > max_delay:
            min_delay, max_delay = max_delay, min_delay
            self.rhythm_min_spin.setValue(min_delay)
            self.rhythm_max_spin.setValue(max_delay)

        # 解析映射文本：来源1;来源2=接收人1;接收人2
        # - 等号左侧可含多个来源名（; 分隔），每个都映射到右侧整个接收人列表
        #   （"两个名字指向一个发送人" / 也可指向多个）
        # - 右侧接收人用 ; ； 分隔；"" 包裹的分隔符不生效
        # - 同一来源出现在多行时合并接收人，不做去重删除
        mappings = self._collect_mapping_rows_from_edit()
        return {
            "rhythm": {
                "enabled": self.rhythm_enable_check.isChecked(),
                "profile": profile,
                "min_delay": min_delay,
                "max_delay": max_delay,
            },
            "default_mapping": {
                "enabled": self.map_enable_check.isChecked(),
                "default_recipient": self.map_default_edit.text().strip(),
                "mapping_file": self._map_linked_file,
                "mappings": mappings,
            },
            "standby": {
                "idle_enabled": self.idle_standby_check.isChecked(),
                "idle_minutes": int(self.idle_minutes_spin.value()),
            },
            "progress_toast_enabled": self.progress_toast_check.isChecked(),
            # 群聊 @ 版式：@ 与文字同一条时是否单独一行、放开头还是末尾
            "at_newline": self.at_newline_check.isChecked(),
            "at_position": str(self.at_pos_combo.currentData() or "start"),
            # Agent WeChat API 全局连接信息（各任务的独立开关在其自身配置里）
            "agent_api_base_url": self.agent_base_edit.text().strip(),
            "agent_api_token": self.agent_token_edit.text(),
            "agent_api_account": self.agent_account_edit.text().strip(),
            "agent_api_watch_enabled": self.agent_watch_check.isChecked(),
            "agent_api_watch_interval_min": self.agent_watch_interval_spin.value(),
            "agent_api_rhythm": {
                "enabled": self.agent_rhythm_check.isChecked(),
                "msg_min": round(self.agent_rhythm_msg_min.value(), 1),
                "msg_max": round(self.agent_rhythm_msg_max.value(), 1),
                "person_min": round(self.agent_rhythm_person_min.value(), 1),
                "person_max": round(self.agent_rhythm_person_max.value(), 1),
            },
            # 该选项在数据发送页修改；保存其他全局设置时原样保留
            "manual_minimize_wechat": bool(
                self.settings.get("manual_minimize_wechat", True)
            ),
            # 局域网网页控制：密码摘要/盐由「保存密码」按钮单独写入，这里原样带出，
            # 否则普通设置保存会把已有密码清空。
            "web_enabled": self.web_enable_check.isChecked(),
            "web_port": int(self.web_port_spin.value()),
            "web_password_hash": str(
                self.settings.get("web_password_hash", "") or ""),
            "web_password_salt": str(
                self.settings.get("web_password_salt", "") or ""),
            "web_session_hours": int(
                self.web_session_combo.currentData() or 0),
            "web_api_key": self.web_api_key_edit.text().strip(),
            # 微信在线巡检
            "wx_health_enabled": self.wx_health_check.isChecked(),
            "wx_health_webhook": self.wx_health_webhook_edit.text().strip(),
            "wx_health_interval_min": int(
                self.wx_health_interval_spin.value()),
        }

    def _on_save_web_password(self):
        """保存网页登录密码（PBKDF2-SHA256 摘要 + 随机盐，不保存明文）。"""
        # 保存与登录都去掉首尾空格，避免手机输入法/复制粘贴带入空格导致对不上
        pwd = self.web_pwd_edit.text().strip()
        confirm = self.web_pwd2_edit.text().strip()
        if len(pwd) < 4:
            QMessageBox.warning(self, "密码过短", "网页密码至少 4 位")
            return
        if pwd != confirm:
            QMessageBox.warning(self, "密码不一致", "两次输入的密码不一致")
            return
        try:
            from modules.web_server import hash_password, verify_password
            hash_hex, salt_hex = hash_password(pwd)
        except Exception as exc:
            QMessageBox.warning(self, "保存失败", f"密码加密失败：{exc}")
            return
        self.settings["web_password_hash"] = hash_hex
        self.settings["web_password_salt"] = salt_hex
        # 不依赖内存副本：用当前界面值重新收集后写入摘要/盐，彻底落盘
        try:
            settings = self._collect_settings()
            settings["web_password_hash"] = hash_hex
            settings["web_password_salt"] = salt_hex
            self.settings = self.config_manager.save_global_settings(settings)
        except Exception as exc:
            logger.warning("[web] 保存网页密码失败: %s", exc)
            QMessageBox.warning(self, "保存失败", f"写入配置失败：{exc}")
            return
        # 落盘后立刻回读校验，确保下次启动登录一定对得上（防止保存链路丢字段）
        try:
            saved = self.config_manager.load_global_settings()
            ok = verify_password(
                pwd,
                str(saved.get("web_password_hash", "") or ""),
                str(saved.get("web_password_salt", "") or ""),
            )
        except Exception:
            ok = False
        if not ok:
            self.web_pwd_hint.setText("❌ 密码写入校验失败，请重试")
            QMessageBox.warning(
                self, "保存失败",
                "密码写入后回读校验不一致，请重试；若持续失败请检查配置目录权限。")
            return
        self.web_pwd_edit.clear()
        self.web_pwd2_edit.clear()
        self.web_pwd_hint.setText(
            f"✅ 网页密码已更新（摘要 {hash_hex[:8]}…，下次登录生效）")
        logger.info("[web] 网页登录密码已更新")
        # 改密后让所有已登录设备重新登录
        try:
            mw = self.window()
            if mw is not None and getattr(mw, "web_service", None) is not None:
                mw.web_service.revoke_all_sessions()
        except Exception:
            pass
        self.settings_changed.emit()

    def _on_generate_api_key(self):
        """生成 / 重置固定 API Key（外部程序免登录调用接口）。"""
        key = secrets.token_urlsafe(24)
        self.web_api_key_edit.setText(key)
        try:
            self.config_manager.save_global_settings(self._collect_settings())
            self.settings = self.config_manager.load_global_settings()
        except Exception as exc:
            QMessageBox.warning(self, "保存失败", f"API Key 保存失败：{exc}")
            return
        self.settings_changed.emit()
        self.web_api_key_edit.setToolTip("已生成，旧密钥立即失效；点「复制」可复制")

    def _on_copy_api_key(self):
        key = self.web_api_key_edit.text().strip()
        if not key:
            QMessageBox.information(self, "还没有 API Key", "请先点「生成 / 重置」")
            return
        QApplication.clipboard().setText(key)

    def set_web_status(self, text: str):
        """更新网页服务状态文字（由 MainWindow 调用）。"""
        try:
            self.web_status_label.setText(text)
        except Exception:
            pass

    def set_wx_health_status(self, text: str):
        """更新微信在线巡检状态文字（由 MainWindow 调用）。"""
        try:
            self.wx_health_status_label.setText(text)
        except Exception:
            pass

    def _open_agent_id_lookup(self):
        """打开群/联系人 ID 查询窗口（使用当前表单里未保存的连接信息）。"""
        dlg = AgentIdLookupDialog(
            self.agent_base_edit.text().strip(),
            self.agent_token_edit.text().strip(),
            self.agent_account_edit.text().strip(),
            self,
        )
        dlg.exec()

    def _on_test_agent_api(self):
        """测试 Agent WeChat API 连通性（后台线程，避免卡住界面）。"""
        worker = getattr(self, "_agent_test_worker", None)
        if worker is not None and worker.isRunning():
            return

        from modules.agent_wechat import AgentWeChatClient
        base = self.agent_base_edit.text().strip()
        token = self.agent_token_edit.text()
        account = self.agent_account_edit.text().strip()

        def job():
            client = AgentWeChatClient(base, token, account, timeout=8.0)
            # 先确认服务与 Token 可用（能读到账号），再查微信在线状态：
            # 避免「测试连接成功」但「立即检测失败」看起来互相矛盾
            account_id = client.ensure_account()
            online, detail = client.probe_status()
            return account_id, online, detail

        self.agent_test_btn.setEnabled(False)
        self.agent_status_label.setText("正在连接…")
        worker = AgentCallWorker(job, self)
        self._agent_test_worker = worker
        worker.done.connect(self._on_agent_test_done)
        worker.finished.connect(self._on_agent_test_finished)
        worker.finished.connect(worker.deleteLater)
        worker.start()

    def _on_agent_test_done(self, ok: bool, result, error: str) -> None:
        self.agent_test_btn.setEnabled(True)
        if ok:
            account, online, detail = result
            if online:
                self.agent_status_label.setText(
                    f"✅ 连接成功，account={account}；{detail}")
                logger.info("[Agent API] 测试连接成功 account=%s", account)
            else:
                # 服务和 Token 没问题，但微信登录态不在线，发送会失败
                self.agent_status_label.setText(
                    f"⚠️ 服务和 Token 正常，account={account}；{detail}")
                logger.warning("[Agent API] 服务可用但微信未在线：%s", detail)
        else:
            self.agent_status_label.setText(f"❌ 连接失败：{error}")
            logger.warning("[Agent API] 测试连接失败：%s", error)

    def _on_agent_test_finished(self) -> None:
        self._agent_test_worker = None

    def set_agent_watch_status(self, ok: bool, detail: str, ts: str = ""):
        """更新「最近检测」状态（由 MainWindow 的掉线探测回调调用）。"""
        when = f"{ts} " if ts else ""
        flag = "✅" if ok else "❌"
        self.agent_watch_status_label.setText(f"最近检测 {when}{flag} {detail}")

    # ---------------- 落盘 + 应用 -----------------
    def _save(self):
        try:
            data = self._collect_settings()
            # 保险：任何一次普通设置保存都不能把已设置的网页密码清空
            if not data.get("web_password_hash") or not data.get("web_password_salt"):
                try:
                    disk = self.config_manager.load_global_settings()
                except Exception:
                    disk = {}
                if (disk.get("web_password_hash")
                        and disk.get("web_password_salt")):
                    data["web_password_hash"] = disk["web_password_hash"]
                    data["web_password_salt"] = disk["web_password_salt"]
            self.settings = self.config_manager.save_global_settings(data)
        except Exception as exc:
            logger.warning(f"保存全量设置失败: {exc}")

    def apply_rhythm(self):
        """将当前拟人节流设置应用到第三方驱动（startup 与变更时调用）。"""
        try:
            from modules.rhythm_settings import apply_rhythm
            apply_rhythm(self._collect_settings().get("rhythm") or {})
        except Exception as exc:
            logger.warning(f"应用拟人节流失败: {exc}")

    def get_default_mapping(self):
        """返回全量默认映射 (enabled, value_to_recipients, default_recipient)。"""
        enabled = self.map_enable_check.isChecked()
        if not enabled:
            return False, {}, ""
        value_to_recipients = {}
        for m in self._collect_settings().get("default_mapping", {}).get("mappings", []):
            value_to_recipients[m["source_value"]] = m["recipients"]
        default = self.map_default_edit.text().strip()
        return enabled, value_to_recipients, default

    def _on_immediate_change(self, *_):
        if self._loading:
            return
        self._save()
        self.apply_rhythm()
        self.settings_changed.emit()

    def _on_debounced_change(self, *_):
        if self._loading:
            return
        self._change_timer.start()

    def _flush_and_emit(self):
        if self._loading:
            return
        self._save()
        self.settings_changed.emit()


class MainWindow(QMainWindow):
    # 跨线程日志投递：子线程 emit -> 主线程 slot 写 UI
    _schedule_log_signal = pyqtSignal(str)
    # 跨线程触发投递：调度器线程 emit -> 主线程创建 QThread（确保 affinity 正确）
    _schedule_trigger_signal = pyqtSignal(object, str)
    # 发送进度开始：attach 可能发生在调度线程，用信号排队到主线程再碰 GUI/COM
    _progress_begin_signal = pyqtSignal()
    # 定时任务（含配置链）开始：单独一路信号，确保即便手动发送的完成弹窗
    # 还开着（门闩 busy），定时进度也能接管底部坞/标题/任务栏
    _schedule_progress_begin_signal = pyqtSignal()
    # 定时任务执行完毕（成功/超时/异常）后强制恢复标题/任务栏，
    # 不依赖 worker 的 finished_with_result 信号是否正确到达，
    # 避免无人值守时窗口标题永久停在“发送中…”
    # 参数：失败数量, 成功数量, 失败人名列表（供兜底补发完成 Toast）
    _schedule_done_signal = pyqtSignal(int, int, list)
    # 定时任务异常（超时强制停止等）需要弹常驻通知时，从调度线程
    # 经此信号投递到主线程弹 Toast（msg, success）
    _schedule_toast_signal = pyqtSignal(str, bool)
    # 定时 worker 可能由调度子线程接入，进度卡片必须转到主线程创建
    _schedule_progress_toast_begin_signal = pyqtSignal(object)

    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        # 去掉 Windows 原生标题栏：最小化 / 最大化 / 关闭按钮改到软件自绘的
        # 顶部玻璃标题栏里（GlassHeaderBar），整体视觉更统一。
        self.setWindowFlags(
            self.windowFlags() | Qt.WindowType.FramelessWindowHint)
        self.setGeometry(50, 50, 1180, 820)
        # 弹性窗口最小地板：折叠后可缩到这个尺寸，不至于过小
        # （左侧导航固定 42px 图标 + 快捷操作 + 底部日志坞常驻，
        #  地板 680 才能保证导航不被挤压/遮挡）
        self.setMinimumSize(760, 680)
        # 无边框窗口的边缘缩放热区（懒创建，见 _install_edge_handles）
        self._edge_handles: Dict[str, ui_shell.WindowEdgeHandle] = {}
        self._closing_requested = False
        self._close_ready = False
        self._shutdown_poll_count = 0
        self._tray_hint_shown = False
        # 窗口弹性自适应状态：首次显示后按内容尺寸适配一次；几何动画句柄
        self._startup_fit_done = False
        self._geo_anim: Optional[QPropertyAnimation] = None

        self.schedule_store = ScheduleStore()
        self.schedule_dispatcher = ScheduleDispatcher(self.schedule_store)
        self.schedule_dispatcher.add_log_handler(self._schedule_dispatch_log)
        self.schedule_dispatcher.add_handler(self._on_schedule_triggered)
        # 定时触发时并发串行化（避免同时多个任务抢微信窗口）
        self._schedule_running_lock = threading.Lock()
        self._schedule_worker = None
        # 每次定时任务执行周期内"完成 Toast"只允许弹一次：
        # 正常路径（_on_schedule_result）与兜底路径（_schedule_done_signal）
        # 都会尝试弹，由该标志去重；新任务在主线程触发时复位
        self._schedule_result_toast_shown = False
        self._schedule_progress_toast = None

        # 全局日志环形缓冲：供局域网网页端增量拉取日志
        self._global_log_buffer = deque(maxlen=800)
        self._global_log_seq = 0
        self._global_log_lock = threading.Lock()
        # 网页控制服务对象（init_ui 末尾创建）
        self.web_bridge = None
        self.web_actions = None
        self.web_service = None
        self._web_restart_timer = None

        # 关键：跨线程日志用 pyqtSignal 投递，不能用 QTimer.singleShot(0,...)
        # 因为子线程没有 Qt event loop，singleShot 永远不会触发
        self._schedule_log_signal.connect(self._on_schedule_log_signal)
        self._schedule_trigger_signal.connect(self._on_schedule_trigger_in_main)
        # 进度开始信号始终在主线程执行（receiver=MainWindow），保证 setWindowTitle/
        # winId()/COM/托盘 全部在主线程，避免调度线程跨线程操作 GUI
        self._progress_begin_signal.connect(self._begin_send_progress)
        # 定时任务接管进度：先清门闩再把归属切到 schedule（见 _begin_schedule_progress）
        self._schedule_progress_begin_signal.connect(self._begin_schedule_progress)
        # 定时任务结束后强制恢复进度（兜底，不依赖 worker 结束信号），
        # 并在正常 Toast 信号意外丢失时补发完成通知
        self._schedule_done_signal.connect(self._on_schedule_done_fallback)
        # 定时任务异常通知（超时强制停止等）在主线程弹 Toast
        self._schedule_toast_signal.connect(self._show_schedule_toast)
        self._schedule_progress_toast_begin_signal.connect(
            self._begin_schedule_progress_toast
        )

        # 电脑锁定守护：阻止定时发送期间电脑自动锁定，任务完成后自动锁回
        self.workstation_guard = WorkstationGuard(
            log_fn=self._post_schedule_log_from_worker
        )

        self.init_ui()
        self.init_tray()

        # ---- 重复启动唤醒：第二个实例写标志文件，本实例在主线程内自行恢复显示 ----
        # 不能用跨进程 ShowWindow 直接显示（会让 Qt 窗口白屏卡死），
        # 只能在主线程事件循环里 show/raise；启动前先清掉陈旧标志，
        # 避免启动瞬间对自家窗口抢焦点。
        init_req, _ = _consume_show_request()
        self._last_show_req = init_req
        self._show_req_timer = QTimer(self)
        self._show_req_timer.setInterval(1000)
        self._show_req_timer.timeout.connect(self._check_show_request)
        self._show_req_timer.start()

        # ---- 在线更新状态 ----
        # 首次运行检查一次 + 长运行每满 24 小时检查一次；
        # 同一新版本自动提醒只弹一次，用户可跳过；手动检查不受限制
        self._update_state = UpdateState.load()
        self._update_check_worker: Optional[UpdateCheckWorker] = None
        self._update_dialog: Optional[UpdateDialog] = None
        self._update_auto_timer = QTimer(self)
        self._update_auto_timer.setInterval(updater.AUTO_TICK_MS)
        self._update_auto_timer.timeout.connect(self._on_update_timer_tick)
        # 安全护栏：offscreen（自动化测试/无头环境）绝不启动真实调度器，
        # 否则测试进程会加载并 mark_fired 用户真实的定时任务，导致当天任务被抢占
        if os.environ.get("QT_QPA_PLATFORM", "").lower() == "offscreen":
            self.schedule_tab.dispatcher_status_label.setText(
                "调度器状态: 测试模式未启动"
            )
        else:
            self.schedule_dispatcher.start()
            self.schedule_tab.dispatcher_status_label.setText("调度器状态: 运行中")

    def _check_show_request(self):
        """检测重复启动唤醒标志：出现新请求则把主窗口带回前台（主线程内操作）。"""
        content, exists = _consume_show_request()
        if not exists or content == self._last_show_req:
            return
        self._last_show_req = content
        self.show_main_window()
        logger.info("已收到重复启动请求，主窗口已带到前台")

    def init_ui(self):
        self.table_filter_tab = TableFilterTab()
        self.schedule_tab = ScheduleTab(self.schedule_store, self.schedule_dispatcher)
        self.monitor_store = MonitorManager()
        self.monitor_tab = MonitorTab(self.monitor_store)
        # 底部日志统一汇总；运行卡片日志由各 worker 独立连接，避免跨任务串日志
        self.schedule_tab.log_callback = self._schedule_log_to_main
        self.monitor_tab.log_callback = self._append_global_log
        # 全量设置：应用级全局设置（拟人节流 + 全量默认映射）
        self.config_manager = ConfigManager()
        self.global_settings_tab = GlobalSettingsTab(self.config_manager)
        self.monitor_tab.progress_toast_enabled = (
            self.global_settings_tab.progress_toast_check.isChecked()
        )

        # ---- 页面栈（取代原来的顶部标签页）----
        self.page_stack = QStackedWidget()
        self.page_map: Dict[str, QWidget] = {}
        self.page_scroll: Dict[str, QScrollArea] = {}
        self.section_tabs: Dict[str, ui_shell.SectionTabs] = {}
        for key, widget in (
            ("send", self.table_filter_tab),
            ("schedule", self.schedule_tab),
            ("monitor", self.monitor_tab),
            ("settings", self.global_settings_tab),
        ):
            # 页面内容可能高于窗口（小屏 / 展开多个面板）：
            # 用透明 QScrollArea 承载，内容被完整保留并可滚动，而不是被压扁裁切
            scroll = QScrollArea()
            scroll.setObjectName("PageScroll")
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.Shape.NoFrame)
            scroll.setHorizontalScrollBarPolicy(
                Qt.ScrollBarPolicy.ScrollBarAsNeeded)
            scroll.viewport().setAutoFillBackground(False)
            scroll.setWidget(widget)
            self.page_scroll[key] = scroll

            page = ElasticPage()
            lay = QVBoxLayout(page)
            lay.setContentsMargins(0, 0, 0, 0)
            lay.setSpacing(8)
            # 顶部小节切换条：分组小按钮，点击展开页面内对应的折叠面板
            spec = list(getattr(widget, "section_spec", []) or [])
            if spec:
                tabs = ui_shell.SectionTabs(spec)
                tabs.section_selected.connect(
                    lambda section, k=key: self._on_section_chip(k, section))
                tabs.active_changed.connect(
                    lambda section, k=key: self._on_section_active_changed(k, section))
                lay.addWidget(tabs, 0, Qt.AlignmentFlag.AlignLeft)
                self.section_tabs[key] = tabs
            lay.addWidget(scroll, 1)
            self.page_stack.addWidget(page)
            self.page_map[key] = page

        self._page_titles = {
            "send": "📊 数据发送",
            "schedule": "⏰ 定时发送",
            "monitor": "📡 监控轮询",
            "settings": "⚙️ 全量设置",
        }

        # ---- 待机画面：收起导航 + 右侧只留时钟（底部日志坞照常显示）----
        self.standby = ui_shell.StandbyView()
        self.standby.setVisible(False)
        # 新闻异步加载完成后内容高度会变，待机中再校正一次窗口高度
        self.standby.content_updated.connect(self._refit_standby_if_idle)
        # 待机页内置浏览器滑入 / 滑出：打开时放大窗口便于阅读，返回时收回
        self.standby.browser_open_changed.connect(self._on_standby_browser_open)
        self._standby_mode = False
        # 进入待机后按内容自适应得到的窗口几何（用于判断用户是否手动改过窗口）
        self._standby_fit_geo: Optional[QRect] = None
        # 打开待机页内嵌新闻页前的窗口几何（返回待机时恢复原来的宽度）
        self._pre_browser_geo: Optional[QRect] = None

        # ---- 空闲自动待机：本软件内无鼠标/键盘操作超过 N 分钟自动切待机画面 ----
        self._idle_standby_enabled = True
        self._idle_standby_minutes = 10
        self._last_app_action_ts = time.monotonic()
        # 装到 QApplication 上：本软件所有窗口/弹窗/菜单里的操作都能刷新计时
        app = QApplication.instance()
        if app is not None:
            app.installEventFilter(self)
        self._idle_standby_timer = QTimer(self)
        self._idle_standby_timer.setInterval(15000)
        self._idle_standby_timer.timeout.connect(self._on_idle_standby_tick)
        self.global_settings_tab.settings_changed.connect(
            self._apply_standby_idle_settings)
        self.global_settings_tab.settings_changed.connect(
            self._apply_progress_card_settings)
        self.global_settings_tab.settings_changed.connect(
            self._apply_at_layout_settings)
        self._apply_standby_idle_settings()
        self._apply_at_layout_settings()

        # ---- Agent WeChat 服务/微信掉线探测（只读，不发消息）----
        self._agent_watch_timer = QTimer(self)
        self._agent_watch_timer.timeout.connect(self._check_agent_online)
        self._agent_watch_worker = None
        self._agent_was_online = None
        self._agent_offline_toast = None
        self._agent_offline_dismissed = False
        self._agent_alert_dialog = None
        self._agent_alert_detail = ""
        self.global_settings_tab.settings_changed.connect(
            self._apply_agent_watch_settings)
        self.global_settings_tab.agent_watch_now.connect(
            lambda: self._check_agent_online(force=True))
        self._apply_agent_watch_settings()

        # ---- 底部常驻坞：发送进度 + 全局日志（不随页面切换隐藏）----
        self.bottom_dock = ui_shell.BottomDock()
        # 数据发送页的进度条/日志框改为指向底部坞，旧代码调用完全兼容
        self.table_filter_tab.log_text = None
        self.table_filter_tab._log_sink = self._append_global_log
        self.table_filter_tab.progress_bar = self.bottom_dock.progress_bar
        self.table_filter_tab.progress_label = self.bottom_dock.progress_label
        self.bottom_dock.follow_check.toggled.connect(
            self.bottom_dock.log_text.set_auto_follow)

        # ---- 顶部玻璃标题栏 ----
        self.header = ui_shell.GlassHeaderBar(APP_TITLE, APP_VERSION)
        self.header.set_theme_mode(ui_theme.current_mode())
        self.header.density_toggled.connect(self._on_compact_toggle)
        self.header.theme_toggled.connect(self._on_theme_toggled)
        self.header.hide_requested.connect(self._hide_to_tray)
        # 无边框标题栏上的最小化 / 最大化 / 关闭（关闭沿用 closeEvent：隐藏到托盘）
        self.header.minimize_requested.connect(self.showMinimized)
        self.header.maximize_requested.connect(self._toggle_maximize)
        self.header.close_requested.connect(self.close)
        self.header.set_maximized(self.isMaximized())
        # 全量设置 →「外观主题」：与标题栏快捷按钮共用同一套应用/持久化逻辑
        self.global_settings_tab.theme_mode_changed.connect(
            self._on_theme_mode_from_settings)
        self.global_settings_tab.sync_theme_mode(ui_theme.current_mode())
        # 全量设置 →「玻璃质感」（经典磨砂 / 通透玻璃 / 实心高对比）
        self.global_settings_tab.glass_style_changed.connect(
            self._on_glass_style_from_settings)
        self.global_settings_tab.sync_glass_style(ui_theme.current_glass_style())
        # 主题「跟随系统」：监听系统深浅色变化（Qt 信号 + 定时兜底）
        self._setup_theme_watch()
        # 兼容旧引用（原 QTabWidget 右上角按钮 → 现标题栏按钮）
        self.compact_btn = self.header.density_btn

        # ---- 左侧竖排导航（只保留主标签：子菜单已移到右侧顶部的小节按钮）----
        nav_spec = [
            {"key": "send", "icon": "📊", "title": "数据发送"},
            {"key": "schedule", "icon": "⏰", "title": "定时发送"},
            {"key": "monitor", "icon": "📡", "title": "监控轮询"},
            # 设置属于系统区，用一条细分隔线与业务页分开
            {"key": "settings", "icon": "⚙️", "title": "全量设置",
             "group_start": True},
        ]
        self.nav = ui_shell.SideNavPanel(nav_spec)
        self.nav.page_selected.connect(self._on_nav_page)
        self.nav.group_selected.connect(self._on_nav_group)
        self.nav.quick_action.connect(self._on_nav_quick_action)
        self.nav.layout_needed.connect(self._on_nav_layout_needed)

        # 二级菜单（分组）挂到左侧导航：当前页手风琴展开，其余页收起
        for key, tab in (
            ("send", self.table_filter_tab),
            ("schedule", self.schedule_tab),
            ("monitor", self.monitor_tab),
            ("settings", self.global_settings_tab),
        ):
            groups = []
            for index, (title, _items) in enumerate(
                    list(getattr(tab, "section_spec", []) or [])):
                icon, label = self._split_group_title(title)
                groups.append((f"group{index}", icon, label))
            self.nav.set_groups(key, groups)

        # 小节按钮 → 页面内折叠面板的映射（手风琴：只展开对应面板，其余收起）
        self._section_groups: Dict[str, Dict[str, List[Any]]] = {}
        for key, tab in (
            ("send", self.table_filter_tab),
            ("schedule", self.schedule_tab),
            ("monitor", self.monitor_tab),
            ("settings", self.global_settings_tab),
        ):
            self._section_groups[key] = {
                k: list(groups) for (k, _label, groups)
                in getattr(tab, "nav_sections", [])
            }
        # 折叠状态 ↔ 顶部小节按钮选中态双向同步
        for key, tabs in self.section_tabs.items():
            for section, groups in self._section_groups.get(key, {}).items():
                tabs.bind_group(section, groups)
        # 风琴式初始状态：每页只保留一个小节展开（避免多块内容堆叠、看不出归属）
        for key, tab in (
            ("send", self.table_filter_tab),
            ("schedule", self.schedule_tab),
            ("monitor", self.monitor_tab),
            ("settings", self.global_settings_tab),
        ):
            groups = [g for g in getattr(tab, "_collapsible_groups", [])
                      if g is not None]
            keep: Set[Any] = set()
            for _section, targets in self._section_groups.get(key, {}).items():
                if any(g is not None and not g.is_collapsed() for g in targets):
                    keep = {g for g in targets if g is not None}
                    break
            for g in groups:
                if g not in keep and not g.is_collapsed():
                    g.set_collapsed(True)
        self.nav.select_page("send")
        # 启动时同步一次顶部小节按钮选中态（与各页默认展开的面板一致）
        QTimer.singleShot(0, lambda: self._sync_section_tabs("send"))

        # ---- 组装窗口 ----
        central = QWidget()
        central.setObjectName("AppRoot")
        root = QVBoxLayout(central)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(10)

        root.addWidget(self.header, 0)
        body = QHBoxLayout()
        body.setSpacing(12)
        body.addWidget(self.nav, 0)
        # 编辑区与待机画面互斥：同一时刻只显示一个，占满右侧全部空间
        body.addWidget(self.page_stack, 1)
        body.addWidget(self.standby, 1)
        root.addLayout(body, 1)
        root.addWidget(self.bottom_dock, 0)
        self.setCentralWidget(central)
        # 无边框窗口四周的透明缩放把手（压在 10px 外层留白上）
        self._install_edge_handles()

        self.page_stack.currentChanged.connect(self._sync_compact_btn)

        # 注入 worker 创建回调：任何发送 worker 启动后，在任务栏/窗口标题显示进度，
        # 主窗口被微信窗口挡住时也能在任务栏看到发送进度
        self.table_filter_tab.worker_created_cb = self._attach_global_progress_table
        self.schedule_tab.worker_created_cb = self._attach_global_progress_schedule
        self.table_filter_tab.progress_dismissed_cb = self._dismiss_send_progress
        self._taskbar = None
        # 底部坞进度条是否处于“不确定进度（忙碌条）”状态
        self._dock_progress_busy = False
        self._send_progress_active = False
        # 进度归属：None / "manual"（数据发送弹窗流程）/ "schedule"（定时任务）。
        # 手动发送的完成弹窗还没点掉时，定时任务开始需要能接管进度显示，
        # 之后手动弹窗关闭也不能反过来清掉定时任务的进度与结果。
        self._progress_owner: Optional[str] = None
        # 门闩：数据发送完成弹窗等待用户点击期间，禁止 worker.finished 提前清除任务栏
        self._progress_waiting_dismiss = False

        # ---- 局域网网页控制服务（内置 HTTP，仅监听局域网）----
        self._init_web_service()

        # ---- 微信在线巡检（掉线/未登录时推企业微信）----
        self._wx_health = None
        self._init_wx_health()

    # ------------------------- 微信在线巡检 -------------------------
    def _init_wx_health(self):
        """按全局设置启动微信登录状态巡检；未启用时保持停止。"""
        try:
            self._wx_health = WeChatHealthMonitor(
                lambda: (self.web_service.wechat
                         if getattr(self, "web_service", None) else None),
                self.config_manager.load_global_settings)
            self.global_settings_tab.settings_changed.connect(
                self._apply_wx_health_settings)
            self.global_settings_tab.wx_health_now.connect(
                self._run_wx_health_now)
            self._wx_health_timer = QTimer(self)
            self._wx_health_timer.setInterval(5000)
            self._wx_health_timer.timeout.connect(self._refresh_wx_health_label)
            self._apply_wx_health_settings()
        except Exception as exc:
            logger.warning("初始化微信在线巡检失败: %s", exc)

    def _apply_wx_health_settings(self):
        monitor = getattr(self, "_wx_health", None)
        if monitor is None:
            return
        try:
            settings = self.config_manager.load_global_settings()
        except Exception:
            return
        enabled = bool(settings.get("wx_health_enabled", False))
        webhook = str(settings.get("wx_health_webhook", "") or "").strip()
        try:
            minutes = int(settings.get("wx_health_interval_min", 5) or 5)
        except (TypeError, ValueError):
            minutes = 5
        if not enabled:
            monitor.stop()
            self._wx_health_timer.stop()
            self.global_settings_tab.set_wx_health_status("微信巡检：未启用")
            return
        if not webhook:
            monitor.stop()
            self._wx_health_timer.stop()
            self.global_settings_tab.set_wx_health_status(
                "微信巡检：未填写企业微信 webhook，未启动")
            return
        monitor.start(minutes)
        # 只在启用时用定时器刷新状态文字，平时不占事件循环
        if not self._wx_health_timer.isActive():
            self._wx_health_timer.start()
        self.global_settings_tab.set_wx_health_status(
            f"微信巡检：运行中（每 {minutes} 分钟检查一次）")

    def _run_wx_health_now(self):
        monitor = getattr(self, "_wx_health", None)
        if monitor is None:
            return
        self.global_settings_tab.set_wx_health_status("微信巡检：检测中…")

        def _work():
            try:
                monitor.check_now()
            except Exception as exc:
                logger.warning("微信巡检检测失败: %s", exc)

        threading.Thread(
            target=_work, name="wx-health-now", daemon=True).start()

    def _refresh_wx_health_label(self):
        monitor = getattr(self, "_wx_health", None)
        if monitor is None:
            return
        snap = monitor.snapshot()
        if not snap["running"] or not snap["checked_at"]:
            return
        checked = time.strftime("%H:%M:%S", time.localtime(snap["checked_at"]))
        if snap["ok"]:
            text = f"微信巡检：最近检测 {checked} · 微信在线"
        else:
            text = f"微信巡检：最近检测 {checked} · 异常：{snap['reason']}"
        self.global_settings_tab.set_wx_health_status(text)

    # ------------------------- 局域网网页控制 -------------------------
    def _init_web_service(self):
        """创建网页服务对象，并按当前全局设置决定是否随程序启动。"""
        try:
            self.web_bridge = WebBridge(self)
            self.web_actions = WebActions(self)
            self.web_service = WebService(
                self.web_bridge, self.config_manager, self.web_actions)
            self._web_restart_timer = QTimer(self)
            self._web_restart_timer.setSingleShot(True)
            self._web_restart_timer.setInterval(700)
            self._web_restart_timer.timeout.connect(self._apply_web_settings)
            self.global_settings_tab.settings_changed.connect(
                self._schedule_web_restart)
            self.global_settings_tab.web_open_requested.connect(
                self._open_web_page)
            self._apply_web_settings()
        except Exception as exc:
            logger.warning("初始化网页控制服务失败: %s", exc)

    def _schedule_web_restart(self):
        """全局设置变更后防抖重启，避免拖端口/勾选时反复开关监听。"""
        if self._web_restart_timer is not None:
            self._web_restart_timer.start()

    def _apply_web_settings(self):
        """按全局设置启动/停止/重启网页服务，并刷新设置页状态文字。"""
        if self.web_service is None:
            return
        if os.environ.get("QT_QPA_PLATFORM", "").lower() == "offscreen":
            self.global_settings_tab.set_web_status("网页服务：测试模式未启动")
            return
        try:
            settings = self.config_manager.load_global_settings()
        except Exception:
            return
        enabled = bool(settings.get("web_enabled", False))
        try:
            port = int(settings.get("web_port", 8765) or 8765)
        except (TypeError, ValueError):
            port = 8765
        has_pwd = bool(
            settings.get("web_password_hash")
            and settings.get("web_password_salt"))
        logger.info(
            "[web] 配置检查：enabled=%s port=%s password=%s",
            enabled, port, "已设置" if has_pwd else "未设置")
        if not enabled or not has_pwd:
            if self.web_service.running:
                self.web_service.stop()
            self.global_settings_tab.set_web_status(
                "网页服务：未启用" if not enabled
                else "网页服务：未启动（请先设置网页密码）")
            return
        if self.web_service.running and self.web_service.port == port:
            self.global_settings_tab.set_web_status(
                f"✅ 网页服务运行中 · {self.web_service.url()}")
            return
        try:
            self.web_service.stop()
            self.web_service.start(port)
        except Exception as exc:
            logger.warning("网页控制服务启动失败: %s", exc)
            self.global_settings_tab.set_web_status(f"❌ 启动失败：{exc}")
            return
        self.global_settings_tab.set_web_status(
            f"✅ 网页服务运行中 · {self.web_service.url()}")

    def _open_web_page(self):
        if self.web_service is None or not self.web_service.running:
            QMessageBox.information(
                self, "网页服务未运行",
                "请先勾选「启用局域网网页控制」并设置网页密码。")
            return
        QDesktopServices.openUrl(QUrl(self.web_service.url()))

    def _shutdown_web_service(self):
        try:
            if self._web_restart_timer is not None:
                self._web_restart_timer.stop()
        except Exception:
            pass
        try:
            if self.web_bridge is not None:
                self.web_bridge.shutdown()
        except Exception:
            pass
        try:
            if self.web_service is not None:
                # 先停微信接口监听线程，再关 HTTP 服务
                self.web_service.wechat.shutdown()
        except Exception:
            pass
        try:
            if self.web_service is not None:
                self.web_service.stop()
                self.web_service.cleanup_all_uploads()
        except Exception:
            pass

    # ------------------------- 导航 / 主题 -------------------------
    def _unwrap_page(self, page: QWidget) -> QWidget:
        """穿透 ElasticPage / QScrollArea 包装层，取真实业务页面。"""
        target = page
        if isinstance(target, ElasticPage):
            target = target.content_widget()
        if isinstance(target, QScrollArea):
            inner = target.widget()
            if inner is not None:
                target = inner
        return target

    def _page_widget(self, key: str) -> Optional[QWidget]:
        page = self.page_map.get(key)
        if page is None:
            return None
        return self._unwrap_page(page)

    def _on_nav_page(self, key: str, ensure: bool = True):
        # 待机画面里点导航图标 → 退出待机回到编辑区（导航保持收起的图标栏状态）
        if getattr(self, "_standby_mode", False):
            self._set_standby(False)
        page = self.page_map.get(key)
        if page is None:
            return
        switched = self.page_stack.currentWidget() is not page
        if switched:
            self.page_stack.setCurrentWidget(page)
        self.header.set_page_name(self._page_titles.get(key, ""))
        self._sync_compact_btn(self.page_stack.currentIndex())
        if switched and ensure:
            self._ensure_page_visible(key)

    def _on_nav_quick_action(self, key: str) -> None:
        """左侧图标轨的快捷操作：点击直接执行，不切换页面。"""
        if key == "standby":
            self._set_standby(not getattr(self, "_standby_mode", False))
        elif key == "theme":
            self._on_theme_toggled()
        elif key == "web":
            self._open_web_page()

    @staticmethod
    def _split_group_title(title: str) -> Tuple[str, str]:
        """把「📄 数据与筛选」拆成图标和文字；没有空格时首字符当图标。"""
        text = str(title or "分组").strip()
        parts = text.split(" ", 1)
        if len(parts) == 2 and parts[0] and parts[1].strip():
            return parts[0].strip(), parts[1].strip()
        return text[:1], text[1:].strip()

    def _on_nav_layout_needed(self):
        """左侧导航内容变高（如展开二级菜单）时，按需把窗口撑高。

        品牌区始终显示，导航高度不足时不能靠隐藏内容解决，只能让窗口自适应。
        """
        if getattr(self, "_standby_mode", False):
            return
        if getattr(self, "_nav_fit_pending", False):
            return
        if self.nav.minimumSizeHint().height() <= self.nav.height():
            return
        self._nav_fit_pending = True

        def run():
            self._nav_fit_pending = False
            if getattr(self, "_standby_mode", False):
                return
            if self.nav.minimumSizeHint().height() > self.nav.height():
                self.fit_to_content(None, animate_window=True)

        QTimer.singleShot(0, run)

    def _on_section_active_changed(self, page_key: str,
                                   section_key: str) -> None:
        """内容区小节选中态变化 → 同步左侧二级菜单高亮。"""
        tabs = self.section_tabs.get(page_key)
        if tabs is None:
            return
        self.nav.set_active_group(page_key, tabs.group_of(section_key))

    def _on_nav_group(self, page_key: str, group_key: str) -> None:
        """左侧二级菜单点击：切到该分组并展开组内第一个小节。"""
        self._on_nav_page(page_key, ensure=False)
        tabs = self.section_tabs.get(page_key)
        if tabs is None:
            return
        sections = tabs.sections_of(group_key)
        if not sections:
            return
        active = tabs.active()
        target = active if tabs.group_of(active) == group_key else sections[0]
        self._on_section_chip(page_key, target or sections[0])

    def _sync_section_tabs(self, key: str, preferred: Optional[str] = None) -> None:
        """同步顶部小节按钮选中态：优先用指定小节，否则取第一个展开分组。"""
        tabs = self.section_tabs.get(key)
        if tabs is None:
            return
        if preferred:
            tabs.set_active(preferred)
            return
        for section, targets in self._section_groups.get(key, {}).items():
            if any(g is not None and not g.is_collapsed() for g in targets):
                tabs.set_active(section)
                return

    def _scroll_section_into_view(self, key: str, group: Optional[QWidget]) -> None:
        """把刚展开的小节面板滚到可视区顶部。

        窗口弹性放大已经足以展示内容时，滚动条上限为 0，这里不会产生副作用；
        屏幕高度不够 / 用户手动缩小窗口时，也能立刻看到点开的那块内容。
        """
        scroll = self.page_scroll.get(key)
        if scroll is None or group is None:
            return
        try:
            inner = scroll.widget()
            if inner is None:
                return
            pos = group.mapTo(inner, QPoint(0, 0))
            sb = scroll.verticalScrollBar()
            sb.setValue(max(sb.minimum(), min(pos.y() - 6, sb.maximum())))
        except RuntimeError:
            # group 可能已被销毁（页面重建），忽略即可
            pass

    def _ensure_page_visible(self, key: str) -> None:
        """切页后若该页所有面板都折叠，自动展开第一组并同步顶部小节按钮选中态。

        否则用户点左侧导航后，右侧只剩一排小节按钮，看起来像“空白页”。
        """
        widget = self._page_widget(key)
        if widget is None:
            return
        groups = [g for g in getattr(widget, "_collapsible_groups", []) if g is not None]
        if not groups:
            return
        if any(not g.is_collapsed() for g in groups):
            self._sync_section_tabs(key)
            # 左侧二级菜单展开后若导航高度不够，按最小尺寸重新适配窗口，
            # 避免导航内容与底部快捷操作被挤压重叠；已经放得下则不动窗口。
            if self.nav.minimumSizeHint().height() > self.nav.height():
                QTimer.singleShot(
                    0, lambda: self.fit_to_content(None, animate_window=True))
            return
        first = groups[0]
        first.set_collapsed(False, animate=True, accordion_close=False)
        section_key = None
        for sec, targets in self._section_groups.get(key, {}).items():
            if first in targets:
                section_key = sec
                break
        self._sync_section_tabs(key, section_key)
        QTimer.singleShot(0, lambda: self.fit_to_content(True, animate_window=True))
        QTimer.singleShot(500, lambda: self._scroll_section_into_view(key, first))

    def _on_section_chip(self, key: str, section: str):
        """顶部小节胶囊 → 展开对应折叠面板，其余同页面板手风琴收起。"""
        self._on_nav_page(key, ensure=False)
        tabs = self.section_tabs.get(key)
        if tabs is not None and tabs.active() != section:
            # 同步选中态（会顺带更新左侧二级菜单高亮）
            tabs.set_active(section)
        widget = self._page_widget(key)
        if widget is None:
            return
        groups = [g for g in getattr(widget, "_collapsible_groups", []) if g is not None]
        targets = [g for g in self._section_groups.get(key, {}).get(section, [])
                   if g is not None]
        if not targets:
            return
        # 一个小节可能对应多个面板：批量展开/折叠期间暂停折叠态回写，
        # 否则先折叠的那块会让同步逻辑把选中态抢回旧小节（表现为左侧背景色不动）。
        if tabs is not None:
            tabs.begin_batch()
        try:
            for g in groups:
                if g in targets:
                    if g.is_collapsed():
                        # 一个小节可能对应多个面板（如「筛选对比」= 筛选与对比 + 列设置）：
                        # 展开时关闭手风琴联动，否则后展开的面板会把前面的面板又收起来
                        g.set_collapsed(False, animate=True, accordion_close=False)
                elif not g.is_collapsed():
                    g.set_collapsed(True, animate=True)
        finally:
            if tabs is not None:
                tabs.end_batch()
        QTimer.singleShot(0, lambda: self.fit_to_content(True, animate_window=True))
        # 展开动画 420ms + 窗口弹性动画 300ms 结束后，再把面板滚入可视区
        first = targets[0]
        QTimer.singleShot(500, lambda: self._scroll_section_into_view(key, first))

    def focus_page(self, key: str):
        """程序切换页面（托盘通知点击、监控失败跳转等）：同步导航高亮。"""
        page = self.page_map.get(key)
        if page is None:
            return
        self.page_stack.setCurrentWidget(page)
        try:
            self.nav.select_page(key)
        except Exception:
            pass
        self.header.set_page_name(self._page_titles.get(key, ""))
        self._sync_compact_btn(self.page_stack.currentIndex())
        self._ensure_page_visible(key)

    def _append_global_log(self, message, ts: Optional[str] = None):
        """写底部全局日志坞（唯一入口，带时间戳与级别着色）。"""
        try:
            stamp = time.strftime("%H:%M:%S") if ts is None else ts
            self.bottom_dock.log_text.append_log(message, stamp)
        except Exception:
            pass
        # 同步写入环形缓冲，供网页端 /api/logs 增量拉取
        try:
            with self._global_log_lock:
                self._global_log_seq += 1
                self._global_log_buffer.append({
                    "seq": self._global_log_seq,
                    "ts": stamp,
                    "msg": str(message),
                })
        except Exception:
            pass

    def _on_theme_mode_from_settings(self, mode: str) -> None:
        """「全量设置 → 外观主题」里选择了主题：应用并持久化。"""
        if mode == ui_theme.current_mode():
            self.global_settings_tab.sync_theme_mode(mode)
            return
        self._apply_theme_mode(mode, announce=True)

    def _refresh_selfpainted(self) -> None:
        """全局 QSS / 玻璃质感变化后，通知自绘控件重绘（它们不走 QSS 背景）。"""
        try:
            self.header.update()
            self.nav.refresh_theme()
            self.bottom_dock.refresh_theme()
            for tabs in getattr(self, "section_tabs", {}).values():
                tabs.refresh_theme()
        except Exception:
            logger.debug("刷新自绘控件失败", exc_info=True)
        standby = getattr(self, "standby", None)
        if standby is not None:
            try:
                standby.update()
            except Exception:
                pass

    def _on_glass_style_from_settings(self, style: str) -> None:
        """「全量设置 → 外观主题」里选择了玻璃质感：应用并持久化。"""
        if style == ui_theme.current_glass_style():
            self.global_settings_tab.sync_glass_style(style)
            return
        self._apply_glass_style(style, announce=True)

    def _apply_glass_style(self, style: str, announce: bool = False) -> None:
        """应用玻璃质感（standard / clear / solid），与日间夜间主题独立组合。"""
        app = QApplication.instance()
        if app is None:
            return
        try:
            applied = ui_theme.apply_glass_style(app, style)
        except Exception:
            logger.exception("切换玻璃质感失败")
            return
        settings_page = getattr(self, "global_settings_tab", None)
        if settings_page is not None:
            try:
                settings_page.sync_glass_style(applied)
            except Exception:
                logger.debug("同步玻璃质感单选失败", exc_info=True)
        self._refresh_selfpainted()
        if not announce:
            return
        names = {
            ui_theme.GLASS_STANDARD: "经典磨砂",
            ui_theme.GLASS_CLEAR: "通透玻璃",
            ui_theme.GLASS_SOLID: "实心高对比",
        }
        self.log(f"[界面] 玻璃质感已改为{names.get(applied, applied)}")

    def _on_theme_toggled(self):
        """日间 → 夜间 → 跟随系统，循环切换（持久化，重启后保持）。"""
        app = QApplication.instance()
        if app is None:
            return
        mode = ui_theme.current_mode()
        if mode == ui_theme.LIGHT:
            nxt = ui_theme.DARK
        elif mode == ui_theme.DARK:
            nxt = ui_theme.AUTO
        else:
            nxt = ui_theme.LIGHT
        self._apply_theme_mode(nxt, announce=True)

    def _apply_theme_mode(self, mode: str, announce: bool = False) -> None:
        """应用主题（light / dark / auto）并刷新所有自绘控件。"""
        app = QApplication.instance()
        if app is None:
            return
        try:
            ui_theme.apply_theme(app, mode)
            ui_theme.save_theme(mode)
        except Exception:
            logger.exception("切换主题失败")
            return
        self.header.set_theme_mode(mode)
        # 全量设置页里的「外观主题」单选同步（跟随系统切换时也要回填）
        settings_page = getattr(self, "global_settings_tab", None)
        if settings_page is not None:
            try:
                settings_page.sync_theme_mode(mode)
            except Exception:
                logger.debug("同步主题单选失败", exc_info=True)
        self._refresh_selfpainted()
        self._sync_theme_watch()
        if not announce:
            return
        if mode == ui_theme.AUTO:
            theme = app.property("ui_theme")
            self.log("[界面] 主题已改为跟随系统（当前"
                     f"{'夜间' if theme == ui_theme.DARK else '日间'}模式）")
        else:
            self.log(f"[界面] 已切换到{'夜间' if mode == ui_theme.DARK else '日间'}模式")

    # ---- 跟随系统主题：Qt 信号 + 定时兜底（部分 Qt 版本没有 colorScheme 信号）----
    def _setup_theme_watch(self) -> None:
        try:
            hints = QApplication.instance().styleHints()
            signal = getattr(hints, "colorSchemeChanged", None)
            if signal is not None:
                signal.connect(self._on_system_theme_changed)
        except Exception:
            logger.debug("无法监听系统深浅色变化，改用定时检测", exc_info=True)
        self._theme_watch_timer = QTimer(self)
        self._theme_watch_timer.setInterval(8000)
        self._theme_watch_timer.timeout.connect(self._poll_system_theme)
        self._sync_theme_watch()

    def _sync_theme_watch(self) -> None:
        timers = getattr(self, "_theme_watch_timer", None)
        if timers is None:
            return
        app = QApplication.instance()
        mode = app.property("ui_theme_mode") if app is not None else ""
        if mode == ui_theme.AUTO:
            if not timers.isActive():
                timers.start()
        elif timers.isActive():
            timers.stop()

    def _on_system_theme_changed(self, *_args) -> None:
        self._poll_system_theme()

    def _poll_system_theme(self) -> None:
        """跟随系统时：系统深浅色变化了就立刻重刷主题。"""
        app = QApplication.instance()
        if app is None:
            return
        if app.property("ui_theme_mode") != ui_theme.AUTO:
            return
        if ui_theme.system_theme() != app.property("ui_theme"):
            self._apply_theme_mode(ui_theme.AUTO)

    # ---- 无边框窗口：最大化 / 边缘缩放 / 圆角背板 ----
    def _window_mask_region(self) -> QRegion:
        """按圆角矩形生成窗口遮罩，让最外层背板与内部部件一样是圆角。

        主窗口是 FramelessWindowHint（Windows 下为 WS_POPUP），系统不会自动
        做圆角；而内部导航/卡片/日志坞都是 14px 圆角，方形背板会显得突兀。
        这里用 QRegion 遮罩直接裁出圆角（不启用 WA_TranslucentBackground：
        该方案在 Nuitka 打包后曾出现整窗全透，不可靠）。
        最大化 / 全屏时返回整块矩形，避免贴边留缝或裁掉边缘热区。
        """
        rect = QRect(0, 0, max(1, self.width()), max(1, self.height()))
        if self.isMaximized() or self.isFullScreen():
            return QRegion(rect)
        radius = min(
            WINDOW_CORNER_RADIUS,
            rect.width() / 2.0,
            rect.height() / 2.0,
        )
        return self._rounded_rect_region(rect, float(radius))

    @staticmethod
    def _rounded_rect_region(rect: QRect, radius: float) -> QRegion:
        """按扫描行生成圆弧圆角区域，避免粗折线遮罩造成的颗粒感。

        QRegion 本身只能表示整像素，无法抗锯齿；但按每一行用圆的精确
        x 偏移生成 1px 高的矩形，边缘是一圈均匀的 1px 台阶，而不是
        QPainterPath 默认扁平化后几条长弦切出来的硬折角。
        """
        if rect.width() <= 0 or rect.height() <= 0:
            return QRegion()
        r = max(0.0, min(radius, rect.width() / 2.0, rect.height() / 2.0))
        if r < 1.0:
            return QRegion(rect)

        region = QRegion()
        rows = int(math.ceil(r))
        middle_top = rows
        middle_h = rect.height() - rows * 2
        if middle_h > 0:
            region = QRegion(
                QRect(rect.left(), rect.top() + middle_top,
                      rect.width(), middle_h)
            )
        for y in range(rows):
            # 取行中心到圆心的纵向距离，算该行圆弧的横向内缩量
            dy = max(0.0, r - (y + 0.5))
            inset = r - math.sqrt(max(0.0, r * r - dy * dy))
            x = int(round(inset))
            x = max(0, min(x, rect.width() // 2))
            span = QRegion(
                QRect(rect.left() + x, rect.top() + y,
                      rect.width() - x * 2, 1)
            )
            region = region.united(span)
            bottom_y = rect.bottom() - y
            region = region.united(QRegion(
                QRect(rect.left() + x, bottom_y,
                      rect.width() - x * 2, 1)
            ))
        return region

    def _apply_window_mask(self) -> None:
        """把主窗口形状同步为圆角背板（最大化/全屏自动恢复整块矩形）。"""
        try:
            if self.isMaximized() or self.isFullScreen():
                # 最大化贴边：清掉遮罩，避免系统缩放/贴边出现缝隙
                self.clearMask()
            else:
                self.setMask(self._window_mask_region())
        except Exception:
            logger.debug("设置窗口圆角遮罩失败", exc_info=True)

    def _toggle_maximize(self) -> None:
        """标题栏最大化按钮：在最大化与还原之间切换。"""
        if self.isMaximized():
            self.showNormal()
        else:
            self.showMaximized()

    def _install_edge_handles(self) -> None:
        """在窗口四周铺 8 条透明缩放热区（无边框窗口的“系统边框”）。"""
        central = self.centralWidget()
        if central is None or getattr(self, "_edge_handles", None):
            return
        specs = (
            ("left", Qt.Edge.LeftEdge, Qt.CursorShape.SizeHorCursor),
            ("right", Qt.Edge.RightEdge, Qt.CursorShape.SizeHorCursor),
            ("top", Qt.Edge.TopEdge, Qt.CursorShape.SizeVerCursor),
            ("bottom", Qt.Edge.BottomEdge, Qt.CursorShape.SizeVerCursor),
            ("top_left", Qt.Edge.LeftEdge | Qt.Edge.TopEdge,
             Qt.CursorShape.SizeFDiagCursor),
            ("top_right", Qt.Edge.RightEdge | Qt.Edge.TopEdge,
             Qt.CursorShape.SizeBDiagCursor),
            ("bottom_left", Qt.Edge.LeftEdge | Qt.Edge.BottomEdge,
             Qt.CursorShape.SizeBDiagCursor),
            ("bottom_right", Qt.Edge.RightEdge | Qt.Edge.BottomEdge,
             Qt.CursorShape.SizeFDiagCursor),
        )
        for name, edges, shape in specs:
            handle = ui_shell.WindowEdgeHandle(central, edges, shape)
            handle.raise_()
            self._edge_handles[name] = handle
        self._layout_edge_handles()

    def _layout_edge_handles(self) -> None:
        """把 8 条缩放热区贴到窗口四边（全部落在 10px 外层留白内）。"""
        central = self.centralWidget()
        handles = getattr(self, "_edge_handles", None)
        if central is None or not handles:
            return
        w, h = central.width(), central.height()
        t, corner = 6, 10
        rects = {
            "left": QRect(0, corner, t, max(0, h - 2 * corner)),
            "right": QRect(w - t, corner, t, max(0, h - 2 * corner)),
            "top": QRect(corner, 0, max(0, w - 2 * corner), t),
            "bottom": QRect(corner, h - t, max(0, w - 2 * corner), t),
            "top_left": QRect(0, 0, corner, corner),
            "top_right": QRect(w - corner, 0, corner, corner),
            "bottom_left": QRect(0, h - corner, corner, corner),
            "bottom_right": QRect(w - corner, h - corner, corner, corner),
        }
        for name, handle in handles.items():
            handle.setGeometry(rects[name])
            handle.raise_()

    def _sync_window_handles(self) -> None:
        """最大化/全屏时隐藏缩放把手，并同步标题栏的最大化图标。"""
        maximized = self.isMaximized() or self.isFullScreen()
        for handle in getattr(self, "_edge_handles", {}).values():
            handle.setVisible(not maximized)
        header = getattr(self, "header", None)
        if header is not None:
            try:
                header.set_maximized(self.isMaximized())
            except Exception:
                pass

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._layout_edge_handles()
        self._sync_window_handles()
        # 尺寸变化后重新裁圆角（最大化/还原同样会走到这里）
        self._apply_window_mask()

    def _hide_to_tray(self):
        """隐藏主窗口（继续在托盘运行）。"""
        try:
            self.hide()
            if getattr(self, "tray_icon", None) is not None and self._tray_available:
                self.tray_icon.showMessage(
                    APP_TITLE, "程序已隐藏到系统托盘，双击托盘图标可重新打开。",
                    QSystemTrayIcon.MessageIcon.Information, 3000)
        except Exception:
            logger.exception("隐藏到托盘失败")

    def _current_tab_content(self) -> QWidget:
        """取当前页内的真实业务页面（穿透 ElasticPage / QScrollArea 包装层）。"""
        page = self.page_stack.currentWidget()
        return self._unwrap_page(page) if page is not None else page

    def _set_standby(self, standby: bool) -> None:
        """进入 / 退出待机画面。

        进入后：左侧导航自动收成图标栏，右侧编辑区整体换成时钟待机画面，
        底部日志坞与后台的发送 / 定时 / 监控任务完全不受影响。
        """
        standby = bool(standby)
        if standby == getattr(self, "_standby_mode", False):
            return
        self._standby_mode = standby
        if standby:
            self.nav.set_rail(True)
            # 天气 / 热点由 StandbyView.showEvent 里的 refresh_now 统一处理
            # （只读缓存，按数据年龄决定要不要后台更新），这里不要重复触发
            self.header.set_page_name("待机中")
            self.standby.setVisible(True)
            self.page_stack.setVisible(False)
            # 关键：编辑区隐藏后窗口不会自动跟着待机内容走，若之前停在较大/较小
            # 的页面（如自动发送页），待机画面就会被裁掉、要滚动才能看全。
            # 这里按待机内容自适应窗口高度，并在导航收起动画、新闻/天气异步
            # 加载完成后分几拍校正（用户手动改过窗口则不再动）。
            self._standby_fit_geo = None
            QTimer.singleShot(0, self._fit_standby_window)
            for delay in (400, 1200, 3000):
                QTimer.singleShot(delay, self._refit_standby_if_idle)
        else:
            # 离开待机：先把内嵌新闻页收起来，回到编辑页时是干净状态
            self.standby.close_browser(animate=False)
            self._standby_fit_geo = None
            self._pre_browser_geo = None
            self.page_stack.setVisible(True)
            self.standby.setVisible(False)
            # 主动退出待机本身就是一次操作：刷新空闲计时，避免下一个 tick
            # 立刻又按“旧时间”自动进入待机
            self._last_app_action_ts = time.monotonic()
            self.header.set_page_name(
                self._page_titles.get(self.nav.active_page(), ""))
            QTimer.singleShot(0, lambda: self.fit_to_content(True))
        self.header.set_density(standby)

    def _apply_standby_idle_settings(self) -> None:
        """读取「全量设置 → 待机与空闲」，配置空闲自动待机定时器。"""
        tab = getattr(self, "global_settings_tab", None)
        settings = getattr(tab, "settings", {}) if tab is not None else {}
        standby = settings.get("standby") or {}
        self._idle_standby_enabled = bool(standby.get("idle_enabled", True))
        try:
            minutes = int(standby.get("idle_minutes", 10))
        except (TypeError, ValueError):
            minutes = 10
        self._idle_standby_minutes = max(1, min(120, minutes))
        timer = getattr(self, "_idle_standby_timer", None)
        if timer is None:
            return
        if self._idle_standby_enabled:
            if not timer.isActive():
                timer.start()
        else:
            timer.stop()

    def _on_idle_standby_tick(self) -> None:
        """空闲检查：本软件内无操作达到阈值时自动进入待机画面。"""
        if not getattr(self, "_idle_standby_enabled", True):
            return
        if getattr(self, "_standby_mode", False):
            return
        # 隐藏/最小化期间不计空闲；恢复显示后重新计时，避免一打开就立刻待机
        if not self.isVisible() or self.isMinimized():
            self._last_app_action_ts = time.monotonic()
            return
        # 弹窗（如详情/确认框）打开时不强制切画面，避免打断用户操作
        if QApplication.activeModalWidget() is not None:
            self._last_app_action_ts = time.monotonic()
            return
        idle_seconds = time.monotonic() - getattr(
            self, "_last_app_action_ts", time.monotonic())
        if idle_seconds < self._idle_standby_minutes * 60:
            return
        self._set_standby(True)
        self.log(f"[界面] 已空闲 {self._idle_standby_minutes} 分钟，自动进入待机画面")

    def _fit_standby_window(self, width: Optional[int] = None) -> None:
        """进入待机后按待机画面的内容自适应窗口大小（重点是高度）。

        宽度默认保持用户当前窗口宽度，只把高度调整到「待机内容刚好不需要滚动」，
        并约束在屏幕可用区域内；最大化 / 全屏时保持不动。
        :param width: 指定目标宽度（从内嵌新闻页返回时用来恢复打开前的宽度）。
        """
        if not getattr(self, "_standby_mode", False) or not self.isVisible():
            return
        if self.isMinimized() or self.isMaximized() or self.isFullScreen():
            return
        if self.standby.is_browser_open():
            return  # 正在看内嵌新闻页，不要把窗口收回到待机尺寸
        app = QApplication.instance()
        if app is not None:
            # 先吃掉挂起的布局事件，保证读到收起导航后的真实视口宽度
            app.sendPostedEvents(None, QEvent.Type.LayoutRequest)
        standby = self.standby
        scroll = standby.scroll_area()
        viewport_w = max(320, scroll.viewport().width())
        content_h = standby.preferred_height(viewport_w)
        chrome_h = max(0, standby.height() - scroll.viewport().height())
        delta_h = max(0, self.height() - standby.height())
        target_h = content_h + chrome_h + delta_h
        screen = (QGuiApplication.screenAt(self.geometry().center())
                  or QGuiApplication.primaryScreen())
        if screen is None:
            return
        avail = screen.availableGeometry()
        w = max(760, min(int(width or self.width()), avail.width()))
        h = max(self.minimumHeight(), min(target_h, avail.height()))
        geo = self.geometry()
        x = max(avail.left(), min(geo.x(), avail.right() - w + 1))
        y = max(avail.top(), min(geo.y(), avail.bottom() - h + 1))
        target = QRect(x, y, w, h)
        self._standby_fit_geo = QRect(target)
        self._animate_window_geometry(target)

    def _refit_standby_if_idle(self) -> None:
        """待机内容异步加载完成后再校正一次；用户手动改过窗口则不再干预。"""
        if not getattr(self, "_standby_mode", False):
            return
        if self.standby.is_browser_open():
            return
        fit = getattr(self, "_standby_fit_geo", None)
        if fit is None or self.geometry() != fit:
            return
        self._fit_standby_window()

    def _on_standby_browser_open(self, opened: bool) -> None:
        """待机页内嵌浏览器滑入 / 滑出：放大窗口便于阅读，返回时收回待机尺寸。"""
        if not getattr(self, "_standby_mode", False):
            return
        if opened:
            if getattr(self, "_pre_browser_geo", None) is None:
                self._pre_browser_geo = QRect(self.geometry())
            self._standby_fit_geo = None
            self._expand_for_browser()
        else:
            pre = getattr(self, "_pre_browser_geo", None)
            self._pre_browser_geo = None
            # 回到打开前的宽度，并按当前待机内容重新贴合高度
            self._fit_standby_window(width=pre.width() if pre is not None else None)

    def _expand_for_browser(self) -> None:
        """打开内嵌新闻页时把窗口放大到便于阅读的尺寸（不超出屏幕可用区）。"""
        if (not self.isVisible() or self.isMinimized()
                or self.isMaximized() or self.isFullScreen()):
            return
        screen = (QGuiApplication.screenAt(self.geometry().center())
                  or QGuiApplication.primaryScreen())
        if screen is None:
            return
        avail = screen.availableGeometry()
        w = max(self.width(), min(1180, max(760, avail.width() - 40)))
        h = max(self.height(), min(840, max(470, avail.height() - 60)))
        geo = self.geometry()
        x = max(avail.left(), min(geo.x(), avail.right() - w + 1))
        y = max(avail.top(), min(geo.y(), avail.bottom() - h + 1))
        self._standby_fit_geo = None
        self._animate_window_geometry(QRect(x, y, w, h))

    def _on_compact_toggle(self):
        """标题栏「待机 / 返回编辑」按钮（保留旧方法名以兼容既有连接）。"""
        self._set_standby(not getattr(self, "_standby_mode", False))

    def _sync_compact_btn(self, _index=0):
        """切换页面后按新页理想尺寸适应（待机模式下不干预窗口）。"""
        if getattr(self, "_standby_mode", False):
            return
        QTimer.singleShot(0, lambda: self.fit_to_content(True))

    def eventFilter(self, obj, event):
        """软件内任意窗口的鼠标/键盘操作都刷新空闲计时（用于自动待机）。"""
        try:
            if event.type() in _APP_ACTIVITY_EVENTS:
                self._last_app_action_ts = time.monotonic()
        except Exception:
            pass
        return super().eventFilter(obj, event)

    def changeEvent(self, event):
        """系统明暗（夜间/日间）主题切换时，重刷自绘导航与标题栏配色。"""
        super().changeEvent(event)
        if event.type() == QEvent.Type.PaletteChange:
            try:
                self.nav.refresh_theme()
                self.bottom_dock.refresh_theme()
                for tabs in getattr(self, "section_tabs", {}).values():
                    tabs.refresh_theme()
                self.header.set_theme_mode(ui_theme.current_mode())
            except Exception:
                pass
        elif event.type() == QEvent.Type.WindowStateChange:
            # 最大化/还原/最小化切换：同步标题栏图标与边缘缩放把手
            QTimer.singleShot(0, self._sync_window_handles)
            # 最大化时窗口需贴边（整块矩形），还原后再裁回圆角
            QTimer.singleShot(0, self._apply_window_mask)
            # 从最小化恢复：最小化期间折叠/展开被跳过，恢复后补一次自适应
            if not self.isMinimized() and not self.isMaximized() \
                    and not self.isFullScreen() and self._startup_fit_done:
                QTimer.singleShot(0, lambda: self.fit_to_content(True))

    def hideEvent(self, event):
        """隐藏到托盘 / 最小化：保持当前界面状态（待机画面原样保留）。

        以前这里会强制退出待机，导致“待机中最小化或关闭到托盘，再从托盘/桌面
        图标打开就变回编辑模式”。用户预期是保持待机，只有主动点“返回编辑”
        或点导航页面才退出，因此隐藏时不再改动待机状态。
        """
        super().hideEvent(event)

    def showEvent(self, event):
        """首次显示后按内容理想尺寸自适应一次，修复启动时部分文字被压缩。"""
        super().showEvent(event)
        # 无边框窗口：显示后再铺一次缩放把手，确保贴在最终窗口尺寸上
        self._layout_edge_handles()
        self._sync_window_handles()
        # 显示/重新显示后重新裁一次圆角（隐藏期间窗口尺寸可能被系统改过）
        self._apply_window_mask()
        if getattr(self, "_standby_mode", False):
            # 待机画面在最小化 / 隐藏到托盘后重新打开时保持原状（不切回编辑模式）。
            # 用户重新打开就是一次操作，先刷新空闲计时；再按待机内容补一次尺寸校正
            # （用户手动改过窗口时 _refit_standby_if_idle 不会动它）。
            self._last_app_action_ts = time.monotonic()
            if getattr(self, "_standby_fit_geo", None) is None:
                QTimer.singleShot(0, self._fit_standby_window)
            else:
                QTimer.singleShot(0, self._refit_standby_if_idle)
        if not self._startup_fit_done:
            self._startup_fit_done = True
            QTimer.singleShot(0, lambda: self.fit_to_content(True))
            # 首次运行：延迟后自动检查一次更新（避开启动高峰）；
            # offscreen 测试环境不发起真实网络请求
            if os.environ.get("QT_QPA_PLATFORM", "").lower() != "offscreen":
                QTimer.singleShot(
                    updater.STARTUP_CHECK_DELAY_MS,
                    lambda: self._start_update_check(manual=False))
                self._update_auto_timer.start()

    def _animate_window_geometry(self, target: QRect) -> None:
        """平滑动画过渡到目标窗口几何（折叠/展开时的果冻弹性跟随）。"""
        # 目标几何与当前一致：停掉可能在跑的旧动画，无需新建动画
        if self.geometry() == target:
            if (
                self._geo_anim is not None
                and self._geo_anim.state() == QAbstractAnimation.State.Running
            ):
                try:
                    self._geo_anim.stop()
                except Exception:
                    pass
            return
        if (
            self._geo_anim is not None
            and self._geo_anim.state() == QAbstractAnimation.State.Running
            and self._geo_anim.endValue() == target
        ):
            return  # 目标相同且动画进行中，无需重启
        if self._geo_anim is not None:
            try:
                self._geo_anim.stop()
            except Exception:
                pass
            self._geo_anim.deleteLater()
        anim = QPropertyAnimation(self, b"geometry", self)
        anim.setDuration(300)
        anim.setEasingCurve(QEasingCurve.Type.OutQuart)
        anim.setEndValue(target)
        self._geo_anim = anim
        anim.start()

    def fit_to_content(self, expanding=None, animate_window=False):
        """弹性窗口：折叠/展开分组后，窗口尺寸跟随内容自适应收缩或放大。

        - expanding=False（折叠触发）：目标取当前页 minimumSizeHint，窗口收缩到
          刚好不裁切内容的最小尺寸；
        - expanding=True（展开触发）：目标取当前页 sizeHint，窗口放大到理想尺寸；
        - expanding=None（如切换 tab）：仅保证不小于 minimumSizeHint，不强行放大。
        - 注意不能用整个页面栈的 sizeHint：QStackedWidget 会取所有页面的最大值，
          当前页折叠后它仍报其它页的大尺寸，无法用于弹性收缩。
        - 限制在屏幕可用区域内，保留最小尺寸地板；最大化/全屏/未显示时不干预。
        """
        try:
            if getattr(self, "_standby_mode", False):
                return  # 待机画面下编辑区已隐藏，不参与弹性尺寸计算
            if (
                not self.isVisible()
                or self.isMinimized()
                or self.isMaximized()
                or self.isFullScreen()
            ):
                return
            # 关键：先同步分发挂起的布局事件，刷新各 widget 的 sizeHint/minimumSizeHint
            # 缓存（QTimer(0) 回调可能先于 LayoutRequest 执行，否则会读到折叠前的旧尺寸）
            app = QApplication.instance()
            if app is not None:
                app.sendPostedEvents(None, QEvent.Type.LayoutRequest)
            page = self.page_stack.currentWidget()
            if page is None:
                return
            # 用真实业务页面（穿透 QScrollArea）的尺寸提示：
            # 滚动区只负责“装不下时可滚动”，不参与窗口弹性尺寸计算，
            # 否则滚动区的最小尺寸会让窗口过度收缩、内容藏进滚动条里。
            content = self._unwrap_page(page)
            # 页面内除业务内容外还有顶部小节切换条等“镶边”：目标尺寸必须把
            # 这部分算进去，否则展开面板后窗口会短一截（正好差切换条的高度），
            # 表现为「点开小节后还得往下滚动才能看到内容」。
            chrome_w = chrome_h = 0
            scroll = page.content_widget() if isinstance(page, ElasticPage) else None
            if isinstance(scroll, QScrollArea):
                chrome_w = max(0, page.width() - scroll.width())
                chrome_h = max(0, page.height() - scroll.height())
            min_hint = content.minimumSizeHint()
            if not min_hint.isValid() or min_hint.width() <= 0:
                min_hint = content.sizeHint()
            # 顶部小节切换条是固定宽度的页面镶边：它可能比滚动区业务内容更宽，
            # 不计入目标宽度时窗口会停在最小宽度，右侧小节按钮（如 Agent WeChat）
            # 被窗口右边缘裁掉。
            tabs_need = 0
            if isinstance(page, ElasticPage):
                page_lay = page.layout()
                if page_lay is not None:
                    for _i in range(page_lay.count()):
                        _item = page_lay.itemAt(_i)
                        _w = _item.widget() if _item is not None else None
                        if isinstance(_w, ui_shell.SectionTabs):
                            tabs_need = _w.width()
                            break
            if tabs_need > min_hint.width():
                min_hint = QSize(tabs_need, min_hint.height())
            if expanding:
                hint = content.sizeHint()
                if not hint.isValid() or hint.width() <= 0:
                    hint = min_hint
                if tabs_need > hint.width():
                    hint = QSize(tabs_need, hint.height())
                # 展开时理想尺寸与最小尺寸取较大者
                target_w = max(hint.width(), min_hint.width())
                target_h = max(hint.height(), min_hint.height())
            else:
                # expanding=False（折叠）或 None（切换 tab）：
                # 窗口收缩/适应到内容最小尺寸，不浪费空间
                target_w, target_h = min_hint.width(), min_hint.height()
            # 加上非页面部分增量（tab 栏高度、边框等）：当前窗口尺寸减去页面实际尺寸
            delta_w = self.width() - page.width()
            delta_h = self.height() - page.height()
            target_w += max(0, delta_w) + chrome_w
            target_h += max(0, delta_h) + chrome_h
            # 左侧导航（含二级菜单手风琴）有完整显示的最小高度：窗口不能再矮，
            # 否则布局会把导航项与底部快捷操作挤到重叠。
            try:
                nav_min_h = self.nav.minimumSizeHint().height()
            except Exception:
                nav_min_h = 0
            if nav_min_h > 0:
                target_h = max(target_h, nav_min_h + max(0, delta_h))

            screen = (
                QGuiApplication.screenAt(self.geometry().center())
                or QGuiApplication.primaryScreen()
            )
            if screen is None:
                return
            avail = screen.availableGeometry()
            min_w, min_h = 760, 680
            w = max(min_w, min(target_w, avail.width()))
            h = max(min_h, min(target_h, avail.height()))
            # 关键：setGeometry 设的是客户区几何，屏幕可用区约束的是整个窗口
            # 框架（含标题栏）。必须先把框架四边的开销（标题栏高度、边框宽度）
            # 扣除，否则内容接近满屏时窗口框架顶端会被顶出屏幕外，
            # 表现为"标题栏和最小化/最大化/关闭按钮不见了"。
            frame = self.frameGeometry()
            geo = self.geometry()
            # Qt 框架几何包围客户区：标题栏在客户区上方（frame.top < geo.top），
            # 故各方向开销为：上 = geo.top-frame.top，下/右 = frame-geo
            ft = max(0, geo.top() - frame.top())         # 标题栏高度
            fl = max(0, geo.left() - frame.left())       # 左边框宽度
            fr = max(0, frame.right() - geo.right())     # 右边框宽度
            fb = max(0, frame.bottom() - geo.bottom())   # 底边框宽度
            w = max(min_w, min(target_w, avail.width() - fl - fr))
            h = max(min_h, min(target_h, avail.height() - ft - fb))
            # 保持整个窗口框架（含标题栏）在屏幕可用区内
            x = max(avail.left() + fl, min(self.x(), avail.left() + avail.width() - fr - w))
            y = max(avail.top() + ft, min(self.y(), avail.top() + avail.height() - fb - h))
            if animate_window:
                # 果冻弹性：窗口平滑动画过渡到目标几何
                self._animate_window_geometry(QRect(x, y, w, h))
            else:
                # 立即适配：停掉进行中的几何动画，避免旧动画回写几何值
                if self._geo_anim is not None:
                    try:
                        self._geo_anim.stop()
                    except Exception:
                        pass
                    self._geo_anim.deleteLater()
                    self._geo_anim = None
                self.setGeometry(x, y, w, h)
        except Exception:
            pass

    # ------------------------- 全局发送进度（任务栏/标题/托盘） -------------------------
    def _ensure_taskbar(self):
        """懒加载任务栏进度条（需要 native 窗口 HWND，show 之后才有效）。"""
        if self._taskbar is not None:
            return self._taskbar
        hwnd = int(self.winId()) if self.winId() else 0
        try:
            from modules.taskbar_progress import TaskbarProgress
            tb = TaskbarProgress(hwnd)
            if tb.available:
                self._taskbar = tb
                self.log(f"[系统] 任务栏进度条已就绪(hwnd=0x{hwnd:X})")
            else:
                self._taskbar = False
                self.log("[系统] 任务栏进度条不可用(ITaskbarList3 初始化失败，已静默降级)")
        except Exception as exc:
            self._taskbar = False
            self.log(f"[系统] 任务栏进度条初始化异常: {exc}")
        return self._taskbar if self._taskbar is not False else None

    def _set_dock_progress(self, current, total, text: str) -> None:
        """更新底部常驻坞的“发送进度”条与状态文字（定时/配置链同样可见）。

        total 传 None 表示不确定进度（忙碌条），传数字则按 0..total 显示。
        """
        dock = getattr(self, "bottom_dock", None)
        if dock is None:
            return
        try:
            bar = dock.progress_bar
            if total is None:
                self._dock_progress_busy = True
                bar.setRange(0, 0)
            else:
                self._dock_progress_busy = False
                total = max(1, int(total))
                current = max(0, min(int(current), total))
                bar.setRange(0, total)
                bar.setValue(current)
            dock.progress_label.setText(str(text))
        except Exception:
            pass

    def _reset_dock_progress(self) -> None:
        """发送结束/取消后把底部进度条恢复为等待状态。"""
        dock = getattr(self, "bottom_dock", None)
        if dock is None:
            return
        try:
            dock.progress_bar.setRange(0, 100)
            dock.progress_bar.setValue(0)
            dock.progress_label.setText("等待发送…")
            self._dock_progress_busy = False
        except Exception:
            pass

    def _begin_send_progress(self, owner: str = "manual"):
        """开始一轮发送进度显示（任务栏 / 窗口标题 / 底部坞进度条）。

        :param owner: "manual" = 手动数据发送；"schedule" = 定时任务/配置链。
            手动发送的完成/出错弹窗还开着（门闩为 True）时，手动新发送会被
            忽略，避免把定格标题冲回“发送中…”；定时任务走
            _begin_schedule_progress，会先清门闩再进来，因此不会被挡住。
        """
        if owner == "manual":
            # 终态门禁：完成/出错弹窗正等待用户点击时，忽略新的“开始”（如定时任务
            # 恰好并发触发），不得把定格标题/任务栏冲回“发送中…”。
            if self._progress_waiting_dismiss:
                return
        else:
            # 定时任务接管：手动弹窗的门闩不再影响定时进度
            self._progress_waiting_dismiss = False
        self._progress_owner = owner
        self._send_progress_active = True
        tb = self._ensure_taskbar()
        if tb:
            tb.set_indeterminate()
            self.log("[系统] 任务栏进度条：开始显示发送进度")
        else:
            self.log("[系统] 任务栏进度条未就绪，仅在窗口标题和托盘显示进度")
        self._set_dock_progress(0, None, "发送中…")
        self.setWindowTitle(f"📤 发送中… - {APP_TITLE}")
        try:
            self.tray_icon.setToolTip(f"{APP_TITLE}\n📤 发送中…")
        except Exception:
            pass

    def _begin_schedule_progress(self):
        """定时任务（纯文字 / 配置链，含立即执行）接管进度显示。

        worker 刚创建时就会通知这里，但真正开始发送还要等全局批次锁；
        如果此时手动发送正在跑，先不抢进度显示（避免两条发送的进度互相覆盖），
        等定时任务发出第一条真实进度时由 _ensure_schedule_progress 接管。
        """
        if (self._send_progress_active and self._progress_owner == "manual"
                and not self._progress_waiting_dismiss):
            return
        self._begin_send_progress("schedule")

    def _ensure_schedule_progress(self):
        """定时任务真正开始发送（已拿到批次锁）→ 无条件接管进度显示。

        手动发送的完成弹窗此时可能还开着（门闩为 True）：必须清掉门闩并切换
        进度归属，否则定时任务的第一条进度会被门闩丢弃，表现为“没有进度条”。
        """
        if self._progress_owner == "schedule" and self._send_progress_active:
            return
        self._begin_send_progress("schedule")

    def _progress_blocked(self) -> bool:
        """进度更新是否应当丢弃：只有手动发送自己的完成弹窗等待期会拦截。"""
        return bool(self._progress_waiting_dismiss) and \
            self._progress_owner != "schedule"

    def _update_send_progress(self, current, total):
        # 终态门禁：定格期间迟到的 progress（队列残留/并发 worker）一律丢弃
        if self._progress_blocked():
            return
        if not self._send_progress_active:
            self._begin_send_progress()
        if self._progress_blocked():
            return
        try:
            current = max(0, int(current))
            total = max(1, int(total))
            pct = int(current * 100 / total)
        except Exception:
            return
        tb = self._ensure_taskbar()
        if tb:
            tb.set_value(current, total)
        label = f"发送中 {current}/{total} ({pct}%)"
        self._set_dock_progress(current, total, label)
        title = f"📤 {label} - {APP_TITLE}"
        self.setWindowTitle(title)
        try:
            self.tray_icon.setToolTip(f"{APP_TITLE}\n{title}")
        except Exception:
            pass

    def _update_schedule_text_progress(self, current, total):
        """纯文字定时任务的发送进度（格式与手动一致，但进度归属定时任务）。"""
        self._ensure_schedule_progress()
        self._update_send_progress(current, total)
        worker = self.sender()
        toast = (getattr(worker, "progress_toast", None)
                 if worker is not None else self._schedule_progress_toast)
        if toast is not None:
            try:
                toast.update_progress(current, total)
            except RuntimeError:
                pass

    def _update_schedule_send_progress(self, p_cur, p_total, s_cur, s_total):
        """定时配置链发送进度：底部进度条按当前配置链的人数单独计算。

        例如第 1 条链路 10 人：进度条 3/10，文字「发送中配置链 1/2：3/10」；
        第 2 条链路开始后进度条重新按第 2 条链路的人数计算。
        """
        self._ensure_schedule_progress()
        # 终态门禁：定格期间迟到的 progress 一律丢弃
        if self._progress_blocked():
            return
        try:
            p_cur = max(1, int(p_cur))
            p_total = max(1, int(p_total))
            s_cur = max(0, int(s_cur))
            s_total = max(0, int(s_total))
            pct = int(s_cur * 100 / s_total) if s_total else 0
        except Exception:
            return
        tb = self._ensure_taskbar()
        if tb:
            tb.set_value(s_cur, max(1, s_total))
        if p_total > 1:
            label = f"发送中配置链 {p_cur}/{p_total}：{s_cur}/{s_total} ({pct}%)"
        else:
            label = f"发送中配置链 {p_cur}：{s_cur}/{s_total} ({pct}%)"
        self._set_dock_progress(s_cur, s_total, label)
        worker = self.sender()
        toast = (getattr(worker, "progress_toast", None)
                 if worker is not None else self._schedule_progress_toast)
        if toast is not None:
            try:
                toast.update_progress(s_cur, s_total, label)
            except RuntimeError:
                pass
        title = f"📤 {label} - {APP_TITLE}"
        self.setWindowTitle(title)
        try:
            self.tray_icon.setToolTip(f"{APP_TITLE}\n{title}")
        except Exception:
            pass

    def _show_send_done(self, success, failed, total):
        """发送结束的“定格”展示：任务栏满进度（有失败变红），标题显示已发送。

        该状态一直保持到用户点掉完成弹窗（_dismiss_send_progress），
        不再像之前那样 result 一到就清除，导致弹窗还开着任务栏已无数。
        """
        if self._progress_owner == "schedule":
            # 定时任务已接管进度显示：手动发送迟到的完成态不得覆盖定时进度
            return
        if not self._send_progress_active:
            self._begin_send_progress()
        self._progress_owner = "manual"
        self._progress_waiting_dismiss = True
        # 看门狗：完成弹窗若因窗口在托盘/系统异常/无人值守长时间未关闭，
        # 60 秒后自动收尾，杜绝标题永久停在发送态
        QTimer.singleShot(60000, self._dismiss_progress_if_waiting)
        try:
            success = max(0, int(success))
            failed = max(0, int(failed))
            total = max(1, int(total))
        except Exception:
            success, failed, total = 0, 0, 1
        done = min(success + failed, total)
        tb = self._ensure_taskbar()
        if tb:
            tb.set_value(done, total)
            if failed:
                tb.set_error()
        if failed:
            title = f"⚠ 发送完成 成功{success} 失败{failed}（共{total}）- {APP_TITLE}"
        else:
            title = f"✅ 已发送完成 共{total}人 - {APP_TITLE}"
        self.setWindowTitle(title)
        try:
            self.tray_icon.setToolTip(f"{APP_TITLE}\n{title}")
        except Exception:
            pass

    def _show_send_error(self):
        """发送异常的“定格”展示：红色任务栏 + 标题提示，等用户点掉错误弹窗。"""
        if self._progress_owner == "schedule":
            # 定时任务已接管进度显示：手动发送迟到的错误态不得覆盖定时进度
            return
        if not self._send_progress_active:
            self._begin_send_progress()
        self._progress_owner = "manual"
        self._progress_waiting_dismiss = True
        # 看门狗：错误弹窗同样可能无人关闭，60 秒后自动收尾
        QTimer.singleShot(60000, self._dismiss_progress_if_waiting)
        tb = self._ensure_taskbar()
        if tb:
            tb.set_error()
        title = f"❌ 发送出错 - {APP_TITLE}"
        self.setWindowTitle(title)
        try:
            self.tray_icon.setToolTip(f"{APP_TITLE}\n{title}")
        except Exception:
            pass

    def _dismiss_send_progress(self, failed=0):
        """用户在完成/错误弹窗点击确定后调用：恢复标题、清除任务栏进度。

        只有进度仍归属于手动发送时才收尾：手动弹窗开着期间定时任务可能已接管
        进度（owner="schedule"），或定时任务已经完成（owner=None，底部坞保留
        定时结果），此时关闭旧的手动弹窗不得清掉定时进度/结果。
        """
        if self._progress_owner != "manual":
            return
        self._progress_waiting_dismiss = False
        self._finish_send_progress(failed)

    def _dismiss_progress_if_waiting(self):
        """看门狗兜底：弹窗超时未关闭时自动恢复标题/任务栏。"""
        if self._progress_waiting_dismiss and self._progress_owner == "manual":
            self._progress_waiting_dismiss = False
            self._finish_send_progress(0)

    def _finish_send_progress(self, failed=0, success=None, total=None):
        # 门闩保护：完成弹窗仍在等待点击时（可能是并发的定时任务结束来清理），
        # 不得提前清除定格状态；弹窗关闭时 _dismiss_send_progress 会统一收尾
        if self._progress_waiting_dismiss:
            return
        tb = self._ensure_taskbar()
        if tb and failed:
            tb.set_error()
        elif tb:
            tb.clear()
        self.setWindowTitle(APP_TITLE)
        try:
            self.tray_icon.setToolTip(APP_TITLE)
        except Exception:
            pass
        self._send_progress_active = False
        self._progress_owner = None
        if success is None:
            # 手动发送的弹窗收尾：底部进度条回到等待状态即可
            self._reset_dock_progress()
        else:
            # 定时任务收尾：把“成功/失败”结果留在底部坞，方便回头核对
            try:
                success = max(0, int(success))
            except (TypeError, ValueError):
                success = 0
            failed = max(0, int(failed or 0))
            total = max(1, int(total if total is not None else success + failed))
            label = (f"发送结束：成功 {success}，失败 {failed}"
                     if failed else f"发送完成：成功 {success} 人")
            self._set_dock_progress(success + failed, total, label)
        # 有失败时红色状态停留 4 秒再清，提示用户注意
        if tb and failed:
            QTimer.singleShot(4000, lambda: tb.clear() if tb else None)

    def _force_finish_schedule_progress(self, failed=0, success=None):
        """定时任务结束后强制恢复标题/任务栏（兜底机制）。

        不看门闩、不看 _send_progress_active，无条件清除，确保无人值守时
        窗口标题和任务栏进度条不会永久停在“发送中…”。
        _on_schedule_result 已做过正常收尾时这里是空操作，无副作用。
        传了 success 时会把成功/失败结果留在底部坞；否则仅把忙碌条收回。
        """
        self._progress_waiting_dismiss = False
        try:
            fail = max(0, int(failed or 0))
        except (TypeError, ValueError):
            fail = 0
        tb = self._ensure_taskbar()
        if tb:
            try:
                tb.clear()
            except Exception:
                pass
        try:
            self.setWindowTitle(APP_TITLE)
        except Exception:
            pass
        if success is not None:
            # 已知成功数：把本轮结果留在底部坞（与 _finish_send_progress 一致），
            # 避免结束后底部还停在最后一条链路的“发送中…”文字
            try:
                ok = max(0, int(success or 0))
            except (TypeError, ValueError):
                ok = 0
            label = (f"发送结束：成功 {ok}，失败 {fail}" if fail
                     else f"发送完成：成功 {ok} 人")
            self._set_dock_progress(ok + fail, max(1, ok + fail), label)
        elif getattr(self, "_dock_progress_busy", False):
            # 若界面还停在“不确定进度”的忙碌条（结束信号丢失的兜底路径），
            # 这里把底部进度条也收回去，避免永远转圈。
            self._reset_dock_progress()
            if fail:
                dock = getattr(self, "bottom_dock", None)
                if dock is not None:
                    try:
                        dock.progress_label.setText(f"发送结束：失败 {fail}")
                    except Exception:
                        pass
        try:
            self.tray_icon.setToolTip(APP_TITLE)
        except Exception:
            pass
        self._send_progress_active = False
        self._progress_owner = None
        # 有失败时自动展开日志面板，确保用户能看到失败详情
        if fail:
            self._expand_log_on_failure()

    def _show_schedule_toast(self, msg, success):
        """定时任务异常通知（超时强制停止等），主线程弹 Toast。
        success=False 时常驻等待手动关闭（ToastNotification 内强制）。"""
        try:
            ToastNotification.finish_progress(
                self._schedule_progress_toast,
                "定时任务", str(msg), success=bool(success),
                duration=8000, parent=self)
        except Exception:
            pass

    def _expand_log_on_failure(self):
        """发送有失败时让底部常驻日志坞呼吸高亮（日志一直可见，无需展开）。

        手动发送 / 定时任务 / 配置链 / 监控轮询的日志都写同一个底部入口，
        这里只做视觉提醒 + 保证自动跟随，且全部在主线程执行。
        """
        try:
            dock = getattr(self, "bottom_dock", None)
            if dock is None:
                return
            if not dock.follow_check.isChecked():
                dock.follow_check.setChecked(True)
            sb = dock.log_text.verticalScrollBar()
            sb.setValue(sb.maximum())
            dock.flash_attention()
        except Exception:
            pass

    def _progress_cards_enabled(self) -> bool:
        settings_page = getattr(self, "global_settings_tab", None)
        if settings_page is None:
            return True
        return bool(settings_page.progress_toast_check.isChecked())

    def _apply_progress_card_settings(self):
        """全局开关即时应用到后续监控轮询；已运行的卡片自然收尾。"""
        enabled = self._progress_cards_enabled()
        try:
            self.monitor_tab.progress_toast_enabled = enabled
        except Exception:
            pass

    def _apply_at_layout_settings(self):
        """把「群聊 @ 版式」同步到桌面微信桥接与 Agent 通道（即时生效）。"""
        try:
            settings = self.config_manager.load_global_settings()
            newline = bool(settings.get("at_newline", False))
            position = str(settings.get("at_position", "start") or "start")
            from modules import uia_bridge, agent_wechat
            uia_bridge.set_at_layout(newline, position)
            agent_wechat.set_at_layout(newline, position)
        except Exception as exc:
            logger.warning(f"应用群聊 @ 版式失败: {exc}")

    # ---------------- Agent WeChat 掉线探测 ----------------
    def _apply_agent_watch_settings(self):
        """按全局设置启动/停止掉线探测定时器（变更后即时生效）。"""
        try:
            settings = ConfigManager().load_global_settings()
        except Exception:
            return
        enabled = bool(settings.get("agent_api_watch_enabled", False))
        try:
            minutes = int(settings.get("agent_api_watch_interval_min", 3))
        except (TypeError, ValueError):
            minutes = 3
        minutes = max(1, min(60, minutes))
        interval_ms = minutes * 60 * 1000
        if enabled:
            if self._agent_watch_timer.isActive():
                self._agent_watch_timer.setInterval(interval_ms)
            else:
                self._agent_watch_timer.start(interval_ms)
                # 启动后延迟几秒做首次探测，避开启动高峰
                QTimer.singleShot(4000, self._check_agent_online)
        else:
            self._agent_watch_timer.stop()
            self._agent_was_online = None

    def _check_agent_online(self, force: bool = False):
        """发起一次后台只读探测（QThread，失败/离线不会卡界面）。

        force=True 供「立即检测」使用：即使自动探测未开启也执行一次。
        """
        if os.environ.get("QT_QPA_PLATFORM", "").lower() == "offscreen":
            return  # 离屏测试不发起真实网络请求
        if not force and not self._agent_watch_timer.isActive():
            return
        if (self._agent_watch_worker is not None
                and self._agent_watch_worker.isRunning()):
            return  # 上一次还没结束，跳过本轮
        try:
            settings = ConfigManager().load_global_settings()
        except Exception:
            return
        if not force and not bool(settings.get("agent_api_watch_enabled", False)):
            return
        worker = AgentWatchWorker(
            settings.get("agent_api_base_url", ""),
            settings.get("agent_api_token", ""),
            settings.get("agent_api_account", ""),
            self,
        )
        worker.checked.connect(self._on_agent_watch_result)
        worker.finished.connect(lambda w=worker: self._on_agent_watch_finished(w))
        self._agent_watch_worker = worker
        worker.start()

    def _on_agent_watch_finished(self, worker):
        if self._agent_watch_worker is worker:
            self._agent_watch_worker = None
        try:
            worker.deleteLater()
        except RuntimeError:
            pass

    def _on_agent_watch_result(self, ok: bool, detail: str):
        ts = time.strftime("%H:%M:%S")
        try:
            self.global_settings_tab.set_agent_watch_status(ok, detail, ts)
        except Exception:
            pass
        if ok:
            if self._agent_was_online is False:
                logger.info("[Agent Watch] 已恢复：%s", detail)
                toast = self._agent_offline_toast
                self._agent_offline_toast = None
                self._agent_offline_dismissed = False
                if toast is not None:
                    try:
                        toast.close()
                    except RuntimeError:
                        pass
                ToastNotification.show_toast(
                    "Agent WeChat 已恢复", detail,
                    success=True, duration=5000, parent=self)
                self._close_agent_alert_dialog()
            self._agent_was_online = True
            return

        was_offline = self._agent_was_online is False
        self._agent_was_online = False
        logger.warning("[Agent Watch] 离线：%s", detail)
        if not was_offline:
            # 本次掉线的第一轮：重置关闭标记并弹出常驻卡片 + 详情
            self._agent_offline_dismissed = False
            self._set_agent_offline_toast(detail)
            self._show_agent_alert_dialog(detail)
        elif not self._agent_offline_dismissed:
            # 持续离线：卡片还在就保留原卡片；被用户点 X 关闭后不再重复弹
            toast = self._agent_offline_toast
            if toast is None:
                self._set_agent_offline_toast(detail)
        else:
            # 用户已点 X 关闭本次掉线提醒，在恢复前不再打扰
            return

    def _set_agent_offline_toast(self, detail: str):
        """创建常驻掉线卡片：点击其他位置打开软件但不关闭，只有 X 能关闭。"""
        toast = ToastNotification.show_toast(
            "Agent WeChat 离线",
            detail,
            success=False,
            parent=self,
            on_click=self._on_agent_offline_click,
            role="agent",
        )
        self._agent_offline_toast = toast
        if toast is not None:
            try:
                toast.destroyed.connect(
                    lambda *_, t=toast: self._on_agent_toast_destroyed(t))
            except (RuntimeError, TypeError):
                pass

    def _on_agent_toast_destroyed(self, toast):
        if self._agent_offline_toast is toast:
            self._agent_offline_toast = None
            # 用户在离线期间点了 X：本轮掉线不再重复弹卡片
            if self._agent_was_online is False:
                self._agent_offline_dismissed = True

    def _on_agent_offline_click(self):
        """点击掉线卡片：打开软件并显示详情，卡片保持到用户点 X。"""
        self.show_main_window()
        if self._agent_alert_detail:
            self._show_agent_alert_dialog(self._agent_alert_detail)

    def _show_agent_alert_dialog(self, detail: str):
        self._agent_alert_detail = str(detail or "")
        try:
            if self._agent_alert_dialog is None:
                box = QMessageBox(self)
                box.setIcon(QMessageBox.Icon.Warning)
                box.setWindowTitle("Agent WeChat 离线")
                box.setStandardButtons(QMessageBox.StandardButton.Ok)
                box.setModal(False)
                box.finished.connect(self._on_agent_alert_dialog_closed)
                self._agent_alert_dialog = box
            self._agent_alert_dialog.setText("Agent WeChat 服务或微信当前不可用")
            self._agent_alert_dialog.setInformativeText(
                f"{detail}\n\n"
                "请检查：服务器是否开机、Agent WeChat 是否在线、Token 是否有效。\n"
                "可在「全量设置 → Agent WeChat API」点击「测试连接」查看详情。"
            )
            self._agent_alert_dialog.show()
            self._agent_alert_dialog.raise_()
            self._agent_alert_dialog.activateWindow()
        except Exception:
            logger.exception("显示 Agent 离线详情失败")

    def _on_agent_alert_dialog_closed(self, *_):
        self._agent_alert_dialog = None

    def _close_agent_alert_dialog(self):
        box = self._agent_alert_dialog
        self._agent_alert_dialog = None
        if box is not None:
            try:
                box.close()
            except RuntimeError:
                pass

    def _begin_schedule_progress_toast(self, worker):
        """主线程创建定时/配置链运行卡片，并绑定到所属 worker。"""
        try:
            previous = getattr(worker, "progress_toast", None)
            if previous is not None and previous._running:
                previous.close()
        except (RuntimeError, AttributeError):
            pass
        worker.progress_toast = None
        self._schedule_progress_toast = None
        if not self._progress_cards_enabled():
            return
        if hasattr(worker, "recipients"):
            total = len(getattr(worker, "recipients", []) or [])
        else:
            total = len(getattr(worker, "profile_paths", []) or [])
        toast = ToastNotification.show_progress(
            "定时任务执行中", total=total, parent=self
        )
        worker.progress_toast = toast
        self._schedule_progress_toast = toast
        if toast is not None:
            toast.append_log("任务已创建，等待执行…")
            if hasattr(worker, "log_signal"):
                worker.log_signal.connect(toast.append_log)
            elif hasattr(worker, "signals"):
                worker.signals.log.connect(toast.append_log)
            # 进度直连卡片：主窗口中转槽若因门闩/归属判断丢弃更新，卡片仍能刷新；
            # 日志与进度走同一套绑定方法连接，保证「日志有数字、进度条却是 0」不再出现。
            if hasattr(worker, "send_progress"):
                worker.send_progress.connect(toast.update_from_chain)
            elif hasattr(worker, "progress"):
                worker.progress.connect(toast.update_progress)

    def _attach_global_progress_table(self, worker):
        """数据发送 worker（进度信号为 0-100 百分比）。

        注意：这些信号由 worker 线程发出，槽必须是 MainWindow 的绑定方法
        （receiver 为主线程 QObject，AutoConnection 自动变 QueuedConnection，
        在主线程执行）。不能用 lambda——lambda 无 receiver，会在 worker 线程
        直接执行，跨线程操作 GUI/COM 会导致界面卡死。
        """
        try:
            worker.progress_toast = None
            if self._progress_cards_enabled():
                toast = ToastNotification.show_progress(
                    "手动发送执行中", total=len(worker.tasks), parent=self
                )
                worker.progress_toast = toast
                if toast is not None:
                    worker.signals.progress.connect(toast.update_progress)
                    worker.signals.log.connect(toast.append_log)
            self._progress_begin_signal.emit()
            worker.signals.progress.connect(self._on_table_progress_pct)
            # result = (success, failed, total, failed_tasks)
            worker.signals.result.connect(self._on_table_result)
            worker.signals.error.connect(self._on_table_error)
            worker.finished.connect(self._clear_progress_if_idle)
        except Exception:
            pass

    def _on_table_progress_pct(self, current, total):
        if self._progress_owner == "schedule":
            # 定时任务已接管进度：手动 worker 迟到的进度不得覆盖
            return
        self._update_send_progress(current, total)

    def _on_table_result(self, r):
        # 不立即清除：定格在“已发送完成”状态，保持到用户点掉完成弹窗
        if isinstance(r, (list, tuple)) and len(r) >= 3:
            success, failed, total = r[0], r[1], r[2]
        else:
            success, failed, total = 0, 0, 1
        self._show_send_done(success, failed, total)

    def _on_table_error(self, _e):
        # 不立即清除：定格在出错红色状态，保持到用户点掉错误弹窗
        self._show_send_error()

    def _attach_global_progress_schedule(self, worker):
        """定时发送 worker（进度信号为 current/total）。

        同理，finished_with_result 虽在另一处用 DirectConnection 连接，但本
        连接是独立的；绑定方法 receiver 在主线程，AutoConnection → 排队到主线程。
        """
        try:
            # emit 线程安全；卡片和底部进度都在主线程创建/更新。
            self._schedule_progress_toast_begin_signal.emit(worker)
            # 定时任务用独立信号：手动发送的完成弹窗还开着时也能接管进度显示。
            self._schedule_progress_begin_signal.emit()
            # 配置链特有的发送进度信号（链路当前, 链路总数, 发送当前, 发送总数）。
            # 配置链不再接 progress（那是“第几个配置”），否则会用链路序号
            # 覆盖掉按人数计算的进度条文字。
            if hasattr(worker, 'send_progress'):
                worker.send_progress.connect(self._update_schedule_send_progress)
            else:
                worker.progress.connect(self._update_schedule_text_progress)
            worker.finished_with_result.connect(self._on_schedule_result)
            # 兜底：若结束信号因任何原因未到达，QThread 结束时也恢复标题/清任务栏，
            # 避免窗口标题永久停留在“发送中…”
            worker.finished.connect(self._clear_progress_if_idle)
        except Exception:
            pass

    def _show_schedule_completion_toast(self, ok_n, fail, recipients, worker=None):
        """构造并弹出"定时任务完成"Toast；每个执行周期恰好一次（守卫去重）。

        正常路径与 _schedule_done_signal 兜底路径都会调用本方法。
        """
        try:
            if self._schedule_result_toast_shown:
                return
            self._schedule_result_toast_shown = True
            ok_n = int(ok_n) if isinstance(ok_n, (int, float)) else 0
            fail = int(fail) if isinstance(fail, (int, float)) else 0
            if fail == 0:
                toast_msg = f"定时任务发送成功，共 {ok_n} 人"
            else:
                names = [str(n) for n in (recipients or []) if str(n).strip()]
                total_n = ok_n + fail
                toast_msg = f"定时任务完成：共 {total_n} 人，成功 {ok_n}，失败 {fail}"
                if names:
                    shown = names[:8]
                    suffix = f" 等{len(names)}人" if len(names) > 8 else ""
                    toast_msg += f"\n失败：{'、'.join(shown)}{suffix}"
                toast_msg += "\n完整名单已写入运行日志（点击查看）"
            logger.info(
                "[定时] 弹出完成通知：成功=%s 失败=%s 失败人数=%s",
                ok_n, fail, len(recipients or []))
            toast = (getattr(worker, "progress_toast", None)
                     if worker is not None else self._schedule_progress_toast)
            ToastNotification.finish_progress(
                toast, "定时任务完成", toast_msg,
                success=(fail == 0),
                duration=8000, parent=self)
        except Exception:
            logger.exception("[定时] 完成通知弹出失败")

    def _on_schedule_result(self, _ok, fail, _recipients):
        # 定时任务（纯文字 / 配置链）没有完成确认弹窗，标题和任务栏必须在这里
        # 无条件恢复：即便残留了手动发送的"等待关闭弹窗"门闩，也不能挡住定时收尾，
        # 否则无人值守时窗口标题会永久停在"发送中…"。
        self._progress_waiting_dismiss = False
        self._finish_send_progress(fail, success=_ok)
        logger.info(
            "[定时] worker 完成信号到达：成功=%s 失败=%s", _ok, fail)
        worker = self.sender()
        # “立即执行”由 ScheduleTab 自己完成通知，不能再走后台定时通知路径。
        is_immediate = worker is not None and worker is getattr(
            self.schedule_tab, "send_worker", None
        )
        if not is_immediate:
            self._show_schedule_completion_toast(
                _ok, fail, _recipients, worker=worker
            )
        # 有失败时自动展开日志面板
        if fail:
            self._expand_log_on_failure()

    def _on_schedule_done_fallback(self, failed, success, failed_names):
        """_schedule_done_signal 的主线程槽：无条件收尾 + Toast 兜底。

        正常情况下 _on_schedule_result 已先到（同为排队事件，emit 更早），
        Toast 守卫会跳过这里的重复弹窗；若 worker 的 finished_with_result
        排队事件意外丢失，则由这里补发，保证无人值守时通知不缺席。
        """
        try:
            self._force_finish_schedule_progress(failed, success)
        except Exception:
            logger.exception("[定时] 兜底收尾异常")
        if not self._schedule_result_toast_shown:
            logger.warning(
                "[定时] worker 完成信号未到达，由 _schedule_done_signal 兜底弹通知")
            self._show_schedule_completion_toast(success, failed, failed_names)

    def _clear_progress_if_idle(self):
        # finished 在 result/error 之后触发，会借完成弹窗的局部事件循环投递到主线程。
        # 若完成弹窗仍在等待用户点击，必须保留“已发送完成”定格状态，禁止提前清除；
        # 仅在 result/error 都没到达的异常退出场景下做兜底清除。
        if self._progress_owner == "schedule":
            # 定时任务已接管进度：手动 worker 迟到的 finished 不得清掉定时进度
            return
        if self._progress_waiting_dismiss:
            return
        if self._send_progress_active:
            self._finish_send_progress(0)

    def _schedule_log_to_main(self, message):
        """定时/配置链日志写底部全局坞；卡片日志由所属 worker 独立接收。"""
        try:
            self._append_global_log(message)
        except Exception:
            pass

    def _is_other_send_running(self, exclude=None):
        """是否有其他微信发送 worker 正在运行（手动表格发送/立即执行/定时触发）。

        所有发送共用 WeChatSender 单例 + wxauto GUI 自动化，两个 worker
        并发会争抢微信窗口导致发错对象。QThread.isRunning() 可跨线程安全读取。
        只做线程安全的状态读取，不碰任何 QWidget。
        """
        candidates = []
        try:
            candidates.append(self.table_filter_tab.worker)
        except Exception:
            pass
        try:
            candidates.append(self.schedule_tab.send_worker)
        except Exception:
            pass
        candidates.append(getattr(self, "_schedule_worker", None))
        for worker in candidates:
            if worker is None or worker is exclude:
                continue
            try:
                if worker.isRunning():
                    return True
            except Exception:
                continue
        return False

    def _schedule_dispatch_log(self, message):
        # 关键修复：该回调在 ScheduleDispatcher 调度线程里被直接调用，
        # 绝不能在这里碰 QTextEdit 等 QWidget（跨线程操作会与主线程
        # 重绘/写入竞争，导致界面卡死"无响应"甚至崩溃）。
        # 统一走 _schedule_log_signal 投递到主线程再写面板。
        self._post_schedule_log_from_worker(message)

    def _on_schedule_triggered(self, task: ScheduleTask, slot: str):
        # 调度器在子线程触发，通过信号投递到主线程创建 QThread。
        # 关键：QThread 对象必须在主线程创建（affinity = 主线程），
        # 否则 finished 信号和 deleteLater 无法被主线程事件循环处理，
        # 导致 QThread C++ 资源泄漏甚至主线程事件循环卡死。
        self._schedule_trigger_signal.emit(task, slot)

    def _on_schedule_trigger_in_main(self, task: ScheduleTask, slot: str):
        """主线程 slot：创建 worker（affinity = 主线程），再交给 ScheduleRun 线程执行。

        不再做"与其他发送任务冲突则跳过"的预检：全局发送批次锁会让本任务
        排队等待其他发送完成后再继续（排队无时间上限，用户确认）。
        """
        # 主线程内容校验（调度器已校验一次，这里双保险，防止数据在窗口内被改坏）
        problem = ScheduleDispatcher._validate_task_content(task)
        if problem:
            self._post_schedule_log_from_worker(
                f"[定时] ⚠ 任务「{task.name}」时间点 {slot} 跳过执行：{problem}"
            )
            return
        if getattr(task, "kind", "message") == "profiles":
            # 过滤掉已被移动/删除的配置：存在的照常链式执行，缺失的逐个告警
            valid_paths, missing_paths = [], []
            for p in (task.profile_paths or []):
                (valid_paths if os.path.isfile(str(p)) else missing_paths).append(str(p))
            for p in missing_paths:
                self._post_schedule_log_from_worker(
                    f"[定时] ⚠ 配置文件不存在，已跳过：{p}"
                )
            worker = ProfileChainWorker(
                profile_paths=valid_paths,
                log_callback=self._post_schedule_log_from_worker,
                minimize_after=getattr(task, "minimize_after", True),
            )
        else:
            _sched_at = getattr(self, "schedule_tab", None)
            if _sched_at is not None:
                _at_members, _at_all, _at_attach = _sched_at._sched_at_args(task)
            else:
                _at_members, _at_all, _at_attach = [], False, "text"
            worker = ScheduleSendWorker(
                recipients=list(task.recipients),
                message=task.message,
                chat_delay=task.chat_delay,
                send_interval=task.send_interval,
                log_callback=self._post_schedule_log_from_worker,
                default_city=task.default_city,
                minimize_after=getattr(task, "minimize_after", True),
                attachment=getattr(task, "attachment", "") or "",
                send_order=list(getattr(task, "send_order", None) or ["message"]),
                region_spec=getattr(task, "region", None) or {},
                at_members=_at_members,
                at_all=_at_all,
                at_attach=_at_attach,
                agent_api=bool(getattr(task, "agent_api", False)),
            )
        self._schedule_worker = worker
        # 新执行周期：复位完成 Toast 去重守卫
        self._schedule_result_toast_shown = False
        logger.info(
            "[定时] 主线程创建 worker：任务=%s kind=%s 时间点=%s",
            getattr(task, "name", ""), getattr(task, "kind", "message"), slot)
        # 后台触发的任务（尤其配置链可能跑很久）：启用停止按钮，
        # worker 结束后（finished 在主线程排队执行）恢复按钮状态
        try:
            self.schedule_tab.stop_send_btn.setEnabled(True)
            worker.finished.connect(self._on_main_schedule_worker_finished_ui)
        except Exception:
            pass
        threading.Thread(
            target=self._run_schedule_task_serialized,
            args=(task, slot, worker),
            daemon=True,
            name=f"ScheduleRun-{task.id[:8]}",
        ).start()

    def _on_main_schedule_worker_finished_ui(self):
        """后台定时 worker 结束后恢复定时页按钮（主线程槽）。"""
        try:
            run_now_worker = self.schedule_tab.send_worker
            still_busy = bool(
                run_now_worker is not None and run_now_worker.isRunning()
            )
            self.schedule_tab.stop_send_btn.setEnabled(still_busy)
            self.schedule_tab.run_now_btn.setEnabled(True)
        except Exception:
            pass

    def _run_schedule_task_serialized(self, task: ScheduleTask, slot: str, worker: "ScheduleSendWorker"):
        with self._schedule_running_lock:
            # 与其他定时任务用本锁互斥；跨通道（手动/监控/立即执行）不再做
            # "冲突则跳过"，统一交给全局发送批次锁排队：本任务会在其他发送
            # 完成后自动继续（排队无时间上限）。worker 排队期间被手动停止
            # 时 acquire_batch 会返回 False，worker 自行结束并发出结束信号。
            # 按任务配置启动防锁定守护
            if getattr(task, "keep_unlocked", False):
                if not self.workstation_guard.is_running():
                    self.workstation_guard.start()
                    self._post_schedule_log_from_worker(
                        f"[定时] 任务「{task.name}」已开启防锁定守护"
                    )
            is_profile_chain = getattr(task, "kind", "message") == "profiles"
            if is_profile_chain:
                unit_count = len(task.profile_paths or [])
                self._post_schedule_log_from_worker(
                    f"[定时] 开始执行配置链任务「{task.name}」 时间点 {slot} "
                    f"配置数 {unit_count}"
                )
            else:
                self._post_schedule_log_from_worker(
                    f"[定时] 开始执行任务「{task.name}」 时间点 {slot} 接收人数 {len(task.recipients)}"
                )
            # worker 已在主线程创建（affinity = 主线程），这里只负责启动和等待

            finished = threading.Event()
            result = {"success": 0, "failed": 0, "failed_list": []}

            def on_finished(success, failed, failed_list):
                # DirectConnection 下本函数在 worker QThread 内同步执行；
                # 这里只做 dict 赋值 + Event.set()，不碰任何 GUI，线程安全。
                if finished.is_set():
                    # 兜底去重：超时路径已 set() 过则不再覆盖统计。
                    return
                result["success"] = int(success or 0)
                result["failed"] = int(failed or 0)
                result["failed_list"] = list(failed_list or [])
                finished.set()

            # finished_with_result 用 DirectConnection：
            #   on_finished 只做 dict 赋值 + Event.set()，不碰 GUI，
            #   在 worker 线程内同步执行，不依赖任何线程的事件循环。
            worker.finished_with_result.connect(
                on_finished, Qt.ConnectionType.DirectConnection)
            # finished 用默认连接（AutoConnection）：
            #   worker affinity = 主线程 → emit 在 worker 线程，receiver 在主线程
            #   → Qt 自动用 QueuedConnection → cleanup + deleteLater 在主线程事件循环执行。
            #   不再使用 DirectConnection（在正在退出的 worker 线程里 deleteLater
            #   是 Qt 明确警告的危险模式，会导致 QThread 内部状态混乱、主线程卡死）。
            worker.finished.connect(
                lambda: self._cleanup_main_schedule_worker_after(worker)
            )
            # 任务栏/标题进度：默认连接（AutoConnection），槽在主线程执行，可安全更新 GUI
            try:
                self._attach_global_progress_schedule(worker)
            except Exception:
                pass
            worker.start()

            if is_profile_chain:
                # 配置链：每个配置可能含多人，按 30 分钟/个配置估超时
                total_timeout = max(300.0, 1800.0 * max(1, unit_count))
            else:
                total_timeout = max(60.0, 60.0 * (len(task.recipients) or 1) * 10.0)
            total_timeout = min(total_timeout, 12 * 3600.0)

            # 等待策略：先等 worker 拿到全局发送批次锁（排队阶段无超时上限，
            # 用户确认"排队无时间上限"）；拿到锁后才开始计算任务总超时。
            # 排队期间被手动停止时，worker 未拿锁即结束（finished 置位）。
            run_started_ts = None  # worker 拿到批次锁、真正开始发送的时间
            timed_out = False
            while not finished.is_set():
                if run_started_ts is None and getattr(worker, "_batch_acquired", False):
                    run_started_ts = time.time()
                if run_started_ts is not None:
                    if time.time() - run_started_ts >= total_timeout:
                        timed_out = True
                        break
                # 兜底：worker 线程异常退出且从未拿到锁，避免无限轮询
                try:
                    if not worker.isRunning() and run_started_ts is None:
                        break
                except Exception:
                    pass
                if finished.wait(1.0):
                    break
            if timed_out:
                self._post_schedule_log_from_worker(
                    f"[定时] ⚠ 任务「{task.name}」执行超时（{int(total_timeout)}秒），强制停止"
                )
                try:
                    worker.stop()
                except Exception:
                    pass
                # stop() 只置标志位，若 worker 正阻塞在 wxauto 调用里需要等其退出，
                # 否则本锁释放后排队的下一个定时任务会与 zombie worker 并发抢微信。
                # QThread.wait() 跨线程安全；最多再等 30 秒，到期也放锁避免死等。
                try:
                    worker.wait(30000)
                except Exception:
                    pass
                # 超时（卡死）时 worker 的 finished_with_result 不会到达，
                # _on_schedule_result 的完成通知也不会弹；这里补发常驻失败通知，
                # 避免无人值守时任务挂了用户毫无感知（2026-09-28 弹窗卡死事件）
                try:
                    still_alive = worker.isRunning()
                except Exception:
                    still_alive = True
                timeout_msg = (
                    f"任务「{task.name}」执行超时已强制停止"
                    f"（成功 {result['success']}，失败 {result['failed']}，"
                    f"其余未发送），请查看日志"
                )
                if still_alive:
                    timeout_msg += "；发送线程仍阻塞，建议重启程序"
                try:
                    self._schedule_toast_signal.emit(timeout_msg, False)
                    # 超时已弹专属常驻失败通知：阻止兜底路径再弹一个
                    # "定时任务完成"通知，避免同一任务双弹窗。
                    # 超时意味着 finished_with_result 永不到达，无并发槽竞争，
                    # bool 赋值在 GIL 下原子，后台线程直接置位即可。
                    self._schedule_result_toast_shown = True
                except Exception:
                    pass
                # 让 _schedule_done_signal 携带非零失败数，触发日志面板自动展开
                if not result["failed"]:
                    result["failed"] = 1
            self._post_schedule_log_from_worker(
                f"[定时] 任务「{task.name}」时间点 {slot} 完成："
                f"成功{result['success']}，失败{result['failed']}"
            )
            for line in _failed_name_lines(result.get("failed_list")):
                self._post_schedule_log_from_worker(line)
            # 强制兜底恢复标题/任务栏：无论 worker 结束信号是否正确到达，
            # 分段等待循环一定退出（正常结束/超时/排队被停止），这里无条件恢复，
            # 杜绝标题永久停“发送中”
            try:
                self._schedule_done_signal.emit(
                    int(result.get("failed", 0)),
                    int(result.get("success", 0)),
                    list(result.get("failed_list") or []),
                )
            except Exception:
                pass
            # 发送完成后：按任务配置决定是否锁定电脑
            if getattr(task, "relock_after", False):
                try:
                    self.workstation_guard.maybe_relock_after_task(
                        self.schedule_store
                    )
                except Exception:
                    pass

    def _post_schedule_log_from_worker(self, message):
        # 关键修复：用 pyqtSignal 跨线程投递，不要用 QTimer.singleShot(0,...)
        # 因为 ScheduleSendWorker.run() 所在的 QThread 没有 Qt event loop，
        # singleShot 注册的 timer 永远不会触发；signal.emit 会通过 QueuedConnection
        # 自动投递到 receiver (MainWindow) 所在的主线程 event loop。
        try:
            self._schedule_log_signal.emit(str(message))
        except Exception:
            pass

    def _on_schedule_log_signal(self, message):
        # 主线程 slot：只写 schedule_tab.log 一个入口。
        # ScheduleTab.log 内部会通过 log_callback 转发到数据发送主面板，
        # 这里再直写 table_filter_tab 会导致主面板每条日志出现两行。
        try:
            self.schedule_tab.log(message)
        except Exception:
            pass

    def _cleanup_main_schedule_worker_after(self, worker):
        try:
            if worker is self._schedule_worker:
                self._schedule_worker = None
        finally:
            try:
                worker.deleteLater()
            except Exception:
                pass

    def _schedule_log_to_ui(self, message):
        try:
            self.schedule_tab.log(message)
        except Exception:
            pass

    def init_tray(self):
        self.tray_icon = QSystemTrayIcon(self)
        tray_icon = QApplication.instance().windowIcon()
        if tray_icon.isNull():
            tray_icon = self.style().standardIcon(
                QStyle.StandardPixmap.SP_ComputerIcon
            )
        self.setWindowIcon(tray_icon)
        self.tray_icon.setIcon(tray_icon)
        self.tray_icon.setToolTip(APP_TITLE)

        self.tray_menu = QMenu(self)
        self.show_window_action = QAction("显示主界面", self)
        self.show_window_action.triggered.connect(self.show_main_window)
        self.tray_menu.addAction(self.show_window_action)
        self.tray_menu.addSeparator()

        self.autostart_action = QAction("开机自启动", self)
        self.autostart_action.setCheckable(True)
        self.autostart_action.setChecked(is_autostart_enabled())
        self.autostart_action.toggled.connect(self._on_autostart_toggled)
        self.tray_menu.addAction(self.autostart_action)
        self.tray_menu.addSeparator()

        self.check_update_action = QAction("检查更新", self)
        self.check_update_action.triggered.connect(self._manual_check_update)
        self.tray_menu.addAction(self.check_update_action)
        self.tray_menu.addSeparator()

        self.exit_action = QAction("退出程序", self)
        self.exit_action.triggered.connect(self.request_exit)
        self.tray_menu.addAction(self.exit_action)

        self.tray_icon.setContextMenu(self.tray_menu)
        self.tray_icon.activated.connect(self.on_tray_activated)
        self._tray_available = QSystemTrayIcon.isSystemTrayAvailable()
        if self._tray_available:
            self.tray_icon.show()

    def log(self, message):
        self._append_global_log(message)

    def _on_autostart_toggled(self, checked: bool):
        ok = set_autostart(checked)
        if ok:
            self.log(f"开机自启动已{'开启' if checked else '关闭'}")
        else:
            # 写注册表失败，恢复 UI 勾选状态
            self.autostart_action.blockSignals(True)
            self.autostart_action.setChecked(not checked)
            self.autostart_action.blockSignals(False)
            QMessageBox.warning(self, "设置失败", "无法修改开机自启动设置，请检查权限。")

    # ------------------------- 在线更新 -------------------------
    def _manual_check_update(self):
        """托盘菜单“检查更新”：手动强制检查，不受间隔/跳过状态限制。"""
        self._start_update_check(manual=True)

    def _on_update_timer_tick(self):
        """长运行期间每小时 tick：距上次成功检查满 24 小时则自动检查。"""
        try:
            if self._update_state.should_periodic_check():
                self._start_update_check(manual=False)
        except Exception:
            logger.exception("定时更新检查 tick 异常")

    def _start_update_check(self, manual: bool):
        # 同一时刻只允许一个检查线程
        if self._update_check_worker is not None \
                and self._update_check_worker.isRunning():
            if manual:
                QMessageBox.information(self, "检查更新", "正在检查更新，请稍候…")
            return
        if manual:
            self.log(f"[更新] 正在检查更新（当前版本 v{APP_VERSION}）…")
            self.check_update_action.setEnabled(False)

        worker = UpdateCheckWorker(
            log_fn=self._post_schedule_log_from_worker, parent=self,
            preferred_mirror=UpdateState.load().preferred_mirror)
        # 信号跨线程自动排队到主线程；槽内只做 GUI/状态操作
        worker.succeeded.connect(
            lambda info: self._on_update_check_result(info, manual))
        worker.failed.connect(
            lambda msg: self._on_update_check_failed(msg, manual))
        worker.finished.connect(self._on_update_check_finished)
        self._update_check_worker = worker
        worker.start()

    def _on_update_check_finished(self):
        """检查线程结束后的统一清理（成功/失败都会到这里）。"""
        try:
            self.check_update_action.setEnabled(True)
        except Exception:
            pass
        worker = self._update_check_worker
        self._update_check_worker = None
        if worker is not None:
            try:
                worker.deleteLater()
            except Exception:
                pass

    def _on_update_check_result(self, info, manual: bool):
        # 成功拿到服务端结果（无论有无新版）都算一次成功检查
        self._update_state.mark_checked()
        if info is None:
            if manual:
                QMessageBox.information(
                    self, "检查更新", f"当前已是最新版本 v{APP_VERSION}。")
            else:
                self.log(f"[更新] 已是最新版本 v{APP_VERSION}")
            return

        if not manual:
            # 自动检查：跳过的版本、已提醒过的版本不再打扰
            if self._update_state.skipped_version == info.version:
                self.log(f"[更新] 新版本 v{info.version} 已被跳过，不再提醒")
                return
            if self._update_state.last_prompted_version == info.version:
                return
            self._update_state.last_prompted_version = info.version
            self._update_state.save()
            self._show_update_toast(info)
        else:
            self.log(f"[更新] 发现新版本 v{info.version}，请查看更新对话框")
            self._show_update_dialog(info)

    def _on_update_check_failed(self, msg: str, manual: bool):
        # 失败不刷新 last_check_at：下个 tick（1 小时后）自动重试
        self.log(f"[更新] 检查更新失败: {msg}")
        if manual:
            QMessageBox.warning(
                self, "检查更新失败",
                f"无法连接更新服务器：\n{msg}\n\n"
                f"请检查网络后重试（将自动尝试 GitHub 直连与国内镜像）。")

    def _show_update_toast(self, info):
        """自动检查发现新版：轻量 Toast，点击后打开更新对话框。"""
        def _on_click():
            try:
                self.show_main_window()
            finally:
                self._show_update_dialog(info)

        ToastNotification.show_toast(
            f"🔄 发现新版本 v{info.version}",
            "点击查看更新内容并立即更新",
            success=True,
            duration=15000,
            parent=self,
            on_click=_on_click,
        )

    def _show_update_dialog(self, info):
        """打开（或前置）更新对话框；非模态，不阻断主界面与日志查看。"""
        existing = self._update_dialog
        if existing is not None and existing.isVisible():
            existing.raise_()
            existing.activateWindow()
            return
        dlg = UpdateDialog(
            info,
            self._update_state,
            is_busy_cb=self._is_other_send_running,
            log_fn=self.log,
            parent=self,
        )
        self._update_dialog = dlg
        dlg.finished.connect(lambda *_: setattr(self, "_update_dialog", None)
                             if self._update_dialog is dlg else None)
        dlg.show()
        dlg.raise_()
        dlg.activateWindow()

    def show_main_window(self):
        if self._closing_requested:
            return
        self.showNormal()
        self.raise_()
        self.activateWindow()

    def on_tray_activated(self, reason):
        if reason in (
            QSystemTrayIcon.ActivationReason.Trigger,
            QSystemTrayIcon.ActivationReason.DoubleClick,
        ):
            self.show_main_window()

    def closeEvent(self, event):
        if self._close_ready:
            self.tray_icon.hide()
            event.accept()
            return

        if self._closing_requested:
            event.ignore()
            return

        if self._tray_available:
            event.ignore()
            self.hide()
            if not self._tray_hint_shown:
                self.tray_icon.showMessage(
                    "程序仍在运行",
                    "程序已隐藏到系统托盘。右键托盘图标可退出程序。",
                    QSystemTrayIcon.MessageIcon.Information,
                    3000,
                )
                self._tray_hint_shown = True
            return

        event.ignore()
        self.request_exit()

    def request_exit(self):
        if self._closing_requested:
            return

        reply = QMessageBox.question(
            None,
            "确认退出",
            "确定要退出程序吗？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply == QMessageBox.StandardButton.Yes:
            self._closing_requested = True
            self._shutdown_poll_count = 0
            self.setEnabled(False)
            self.setWindowTitle("正在安全退出，请稍候...")
            self._request_worker_stop()
            QTimer.singleShot(100, self._poll_worker_shutdown)

    def _request_worker_stop(self):
        # 停止微信在线巡检（后台线程）
        try:
            if getattr(self, "_wx_health", None) is not None:
                self._wx_health.stop()
        except Exception:
            pass
        # 停止局域网网页控制服务（先让挂起请求返回，再关监听）
        self._shutdown_web_service()
        # 停止 Agent WeChat 掉线探测（等待当前一次只读请求结束，避免线程被销毁）
        try:
            self._agent_watch_timer.stop()
        except Exception:
            pass
        try:
            agent_worker = self._agent_watch_worker
            if agent_worker is not None and agent_worker.isRunning():
                agent_worker.wait(7000)
            self._agent_watch_worker = None
        except Exception:
            pass
        # 等待「测试连接 / 查询 ID / 读取成员」等后台请求结束
        wait_agent_workers(10000)

        worker = self.table_filter_tab.worker
        if worker and worker.isRunning():
            worker.set_stopped(True)
            worker.set_paused(False)

        excel_worker = self.table_filter_tab.excel_worker
        if excel_worker and excel_worker.isRunning():
            excel_worker.stop()

        schedule_worker = getattr(self, "_schedule_worker", None)
        if schedule_worker and isinstance(schedule_worker, QThread):
            try:
                if schedule_worker.isRunning():
                    schedule_worker.stop()
            except Exception:
                pass

        # 定时页「立即执行」启动的 worker（ScheduleTab 自己持有）
        schedule_tab = getattr(self, "schedule_tab", None)
        if schedule_tab is not None:
            manual_worker = getattr(schedule_tab, "send_worker", None)
            if manual_worker and isinstance(manual_worker, QThread):
                try:
                    if manual_worker.isRunning():
                        manual_worker.stop()
                except Exception:
                    pass

        dispatcher = getattr(self, "schedule_dispatcher", None)
        if dispatcher is not None:
            try:
                dispatcher.stop()
            except Exception:
                pass

        # 停止监控页轮询 / 手动执行线程
        monitor_tab = getattr(self, "monitor_tab", None)
        if monitor_tab is not None:
            try:
                monitor_tab.shutdown()
            except Exception:
                pass

        # 停止电脑锁定守护并恢复屏保/锁屏策略原状
        guard = getattr(self, "workstation_guard", None)
        if guard is not None:
            try:
                guard.stop()
            except Exception:
                pass

    def _has_running_workers(self):
        worker = self.table_filter_tab.worker
        excel_worker = self.table_filter_tab.excel_worker
        schedule_worker = getattr(self, "_schedule_worker", None)
        manual_worker = None
        schedule_tab = getattr(self, "schedule_tab", None)
        if schedule_tab is not None:
            manual_worker = getattr(schedule_tab, "send_worker", None)
        running = bool(
            (worker and worker.isRunning())
            or (excel_worker and excel_worker.isRunning())
        )
        for w in (schedule_worker, manual_worker):
            if running:
                break
            if w is not None:
                try:
                    if isinstance(w, QThread) and w.isRunning():
                        running = True
                except Exception:
                    pass
        return running

    def _poll_worker_shutdown(self):
        if not self._closing_requested:
            return

        if not self._has_running_workers():
            self._close_ready = True
            self.close()
            QApplication.instance().quit()
            return

        self._shutdown_poll_count += 1
        if self._shutdown_poll_count >= 150:
            self.setEnabled(True)
            reply = QMessageBox.question(
                self,
                "后台操作仍在结束",
                "后台操作尚未结束，是否继续等待安全退出？\n"
                "选择“否”将返回程序，不会强制终止线程。",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes
            )
            if reply == QMessageBox.StandardButton.No:
                self._closing_requested = False
                self.setWindowTitle(APP_TITLE)
                self.show_main_window()
                return

            self._shutdown_poll_count = 0
            self.setEnabled(False)

        QTimer.singleShot(100, self._poll_worker_shutdown)


def run_gui():
    # QtWebEngine（待机页的内置浏览器）要求在创建 QApplication 之前开启
    # 共享 OpenGL 上下文；未安装 PyQt6-WebEngine 时该属性无副作用。
    try:
        QApplication.setAttribute(
            Qt.ApplicationAttribute.AA_ShareOpenGLContexts, True)
    except Exception:
        logger.debug("设置 AA_ShareOpenGLContexts 失败，内置浏览器可能不可用",
                     exc_info=True)

    app = QApplication(sys.argv)
    app.setApplicationName(APP_TITLE)
    app.setQuitOnLastWindowClosed(False)
    app.setStyle("Fusion")
    # 应用上次保存的日间/夜间主题（调色板 + 全局现代玻璃风 QSS）
    try:
        ui_theme.apply_theme(app, ui_theme.load_theme())
    except Exception:
        logger.exception("应用主题失败，使用默认 Fusion 样式")
    
    app_icon = get_application_icon()
    if not app_icon.isNull():
        app.setWindowIcon(app_icon)

    instance_lock = acquire_instance_lock()
    if instance_lock is None:
        # 已有实例在运行：写唤醒标志，由已运行实例自行把主窗口带到前台。
        # 不能在本进程直接跨进程 ShowWindow（会使 Qt 窗口白屏卡死），
        # 标志文件由运行中实例的定时器在主线程内消费。
        if _request_existing_instance_show():
            return
        QMessageBox.information(
            None,
            "程序正在运行",
            f"{APP_TITLE} 已经在运行，请从系统托盘打开。",
        )
        return
    app.instance_lock = instance_lock
    
    window = MainWindow()
    window.show()
    
    sys.exit(app.exec())
