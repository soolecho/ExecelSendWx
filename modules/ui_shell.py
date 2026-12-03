# -*- coding: utf-8 -*-
"""现代玻璃拟态 UI 组件：顶部标题栏 / 左侧抽屉导航 / 常驻底部日志坞。

设计说明：
- Qt 没有原生的“背景模糊”控件，这里用「半透明底色 + 顶部高光渐变 + 细描边」
  模拟磨砂玻璃（paint_glass），明暗主题色值统一取自 ui_theme；
- 所有动画对象都在 __init__ 建一次后复用（stop → 重设参数 → start），
  避免反复 new/deleteLater 造成的原生崩溃；
- 左侧导航为抽屉式：宽度在宽栏与图标栏之间平滑动画，并且只放主标签
  （子菜单不再挂在导航里，避免与右侧内容重复）；
- 右侧编辑区顶部是 SectionTabs 小节切换条：左侧分组名 + 右侧等宽小节按钮，
  对齐网格排布，点击后渐变换色并驱动页面内对应的折叠面板展开。
"""

import datetime
import html
import importlib.util
import math
import os
import re
import tempfile
import threading
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from PyQt6.QtCore import (
    QAbstractAnimation,
    QEasingCurve,
    QPoint,
    QPointF,
    QPropertyAnimation,
    QRect,
    QRectF,
    QSize,
    Qt,
    QTimer,
    QUrl,
    QVariantAnimation,
    pyqtProperty,
    pyqtSignal,
)
from PyQt6.QtGui import (
    QAction,
    QActionGroup,
    QBrush,
    QColor,
    QDesktopServices,
    QFont,
    QFontMetrics,
    QGuiApplication,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPen,
)
from PyQt6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFrame,
    QGraphicsOpacityEffect,
    QGridLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMenu,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from modules import news_fetcher
from modules import ui_theme
from modules import weather_fetcher

# 日志着色正则（与 gui._colorize_log 语义保持一致）
_LOG_ERR_RE = re.compile(r"失败(?!\s*0\b)|出错|错误|异常|❌|Error|Traceback")
_LOG_WARN_RE = re.compile(r"警告|⚠|跳过|超时|WARN")
_LOG_OK_RE = re.compile(r"成功|完成|已启动|运行中|✅|恢复")

# 相同日志行在该窗口内判为重复，直接丢弃（避免多路由重复写入同一面板）
_LOG_DEDUPE_SECONDS = 1.5
_LOG_MAX_BLOCKS = 1500


def _mode() -> str:
    """当前主题模式（优先读取 app 上由 ui_theme.apply_theme 写入的属性）。"""
    app = QApplication.instance()
    if app is not None:
        mode = app.property("ui_theme")
        if mode in (ui_theme.LIGHT, ui_theme.DARK):
            return mode
    return ui_theme.LIGHT


def _colors() -> Dict[str, str]:
    return ui_theme.colors_for(_mode())


def colorize_log(text: str, colors: Optional[Dict[str, str]] = None) -> str:
    """按关键词给单行日志着色（红=失败、橙=警告、绿=成功）。"""
    c = colors or _colors()
    esc = html.escape(str(text))
    if _LOG_ERR_RE.search(str(text)):
        return f'<span style="color:{c["danger"]};">{esc}</span>'
    if _LOG_WARN_RE.search(str(text)):
        return f'<span style="color:{c["warn"]};">{esc}</span>'
    if _LOG_OK_RE.search(str(text)):
        return f'<span style="color:{c["ok"]};">{esc}</span>'
    return esc


def squircle_path(rect: QRectF, radius: float,
                  exponent: float = 4.5, steps: int = 10) -> QPainterPath:
    """连续曲率圆角路径（超椭圆 / squircle）。

    普通圆角是「直线 + 1/4 圆弧」，接缝处曲率从 0 突跳到 1/r，所以看起来偏硬；
    超椭圆 |x|^n + |y|^n = 1（n≈4~5）在端点处曲率为 0，曲率连续增长，
    与 iOS 图标、Figma「圆角平滑」是同一思路。无法使用该特性的控件仍可退回
    addRoundedRect，这里是 UI 主面板 / 胶囊按钮的统一入口。
    """
    path = QPainterPath()
    r = max(0.0, min(float(radius),
                     rect.width() / 2.0, rect.height() / 2.0))
    if r <= 0.5 or rect.width() <= 1.0 or rect.height() <= 1.0:
        path.addRect(rect)
        return path

    power = 2.0 / max(2.0, float(exponent))
    left, top = rect.left(), rect.top()
    right, bottom = rect.right(), rect.bottom()
    half = math.pi / 2.0

    def corner(cx, cy, sx, sy, start, end):
        points = []
        for index in range(steps + 1):
            t = start + (end - start) * index / steps
            x = cx + sx * r * (abs(math.cos(t)) ** power)
            y = cy + sy * r * (abs(math.sin(t)) ** power)
            points.append((x, y))
        return points

    def add(points):
        for x, y in points:
            path.lineTo(x, y)

    path.moveTo(left + r, top)
    path.lineTo(right - r, top)
    add(corner(right - r, top + r, 1, -1, half, 0.0)[1:])
    path.lineTo(right, bottom - r)
    add(corner(right - r, bottom - r, 1, 1, 0.0, half)[1:])
    path.lineTo(left + r, bottom)
    add(corner(left + r, bottom - r, -1, 1, half, 0.0)[1:])
    path.lineTo(left, top + r)
    add(corner(left + r, top + r, -1, -1, 0.0, half)[1:])
    path.closeSubpath()
    return path


def paint_glass(painter: QPainter,
                rect: QRectF,
                radius: float = 14.0,
                strong: bool = False) -> None:
    """在给定矩形内绘制面板：浅色平涂底 + 1px 细描边（线性极简风格）。"""
    c = _colors()
    path = squircle_path(rect, radius)
    painter.fillPath(path, ui_theme.qcolor(c["glass_strong" if strong else "glass"]))

    pen = QPen(ui_theme.qcolor(c["glass_border"]))
    pen.setWidthF(1.0)
    painter.setPen(pen)
    painter.drawPath(path)


# ---------------------------------------------------------------------------
# 日志视图
# ---------------------------------------------------------------------------
class GlobalLogView(QTextEdit):
    """全局日志框：着色 + 自动滚底 + 短窗口去重（同一行不重复刷两遍）。"""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("GlobalLog")
        self.setReadOnly(True)
        self.setAcceptRichText(True)
        self.setUndoRedoEnabled(False)
        self.setFont(QFont("Cascadia Mono", 9))
        self.document().setMaximumBlockCount(_LOG_MAX_BLOCKS)
        self._last_line = ""
        self._last_at = 0.0
        self._auto_follow = True

    def set_auto_follow(self, follow: bool) -> None:
        self._auto_follow = bool(follow)

    def append_log(self, message: str, ts: str = "") -> None:
        """追加一行日志（ts 为空则不带时间前缀）。"""
        line = f"[{ts}] {message}" if ts else str(message)
        now = time.monotonic()
        # 去重：同一行在 1.5 秒内只保留一条（多条日志路由写同一面板时兜底）
        if line == self._last_line and now - self._last_at < _LOG_DEDUPE_SECONDS:
            self._last_at = now
            return
        self._last_line, self._last_at = line, now
        self.append(colorize_log(line))
        if self._auto_follow:
            sb = self.verticalScrollBar()
            sb.setValue(sb.maximum())

    def clear_log(self) -> None:
        self.clear()
        self._last_line = ""


# ---------------------------------------------------------------------------
# 进度条
# ---------------------------------------------------------------------------
class GlassProgressBar(QProgressBar):
    """玻璃质感进度条：圆角轨道 + 渐变进度 + 流动高光。"""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setRange(0, 100)
        self.setValue(0)
        self.setTextVisible(True)
        self.setFixedHeight(18)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self._phase = 0.0
        self._shine = QVariantAnimation(self)
        self._shine.setStartValue(0.0)
        self._shine.setEndValue(1.0)
        self._shine.setDuration(2400)
        self._shine.setLoopCount(-1)
        self._shine.setEasingCurve(QEasingCurve.Type.Linear)
        self._shine.valueChanged.connect(self._on_phase)

    def _on_phase(self, value) -> None:
        self._phase = float(value)
        self.update()

    def showEvent(self, event):
        super().showEvent(event)
        self._shine.start()

    def hideEvent(self, event):
        self._shine.stop()
        super().hideEvent(event)

    def paintEvent(self, event):
        c = _colors()
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        r = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        radius = max(1.0, r.height() / 2.0)

        track = QPainterPath()
        track.addRoundedRect(r, radius, radius)
        p.fillPath(track, ui_theme.qcolor(c["glass_track"]))
        p.setPen(QPen(ui_theme.qcolor(c["glass_border"])))
        p.drawPath(track)

        span = self.maximum() - self.minimum()
        frac = 0.0 if span <= 0 else (self.value() - self.minimum()) / float(span)
        frac = max(0.0, min(1.0, frac))
        if frac > 0.002:
            width = max(r.height(), r.width() * frac)
            fill_rect = QRectF(r.left(), r.top(), width, r.height())
            fill = QPainterPath()
            fill.addRoundedRect(fill_rect, radius, radius)
            grad = QLinearGradient(fill_rect.topLeft(), fill_rect.topRight())
            grad.setColorAt(0.0, ui_theme.qcolor(c["accent"]))
            grad.setColorAt(0.65, ui_theme.qcolor(c["accent"]))
            grad.setColorAt(1.0, ui_theme.qcolor(c["ok"]))
            p.fillPath(fill, QBrush(grad))

            # 流动高光：一条柔和的白色宽带从左到右循环扫过
            shine = QLinearGradient(fill_rect.topLeft(), fill_rect.topRight())
            clear = QColor(255, 255, 255, 0)
            glow = QColor(255, 255, 255, 150 if _mode() == ui_theme.LIGHT else 80)
            pos = self._phase
            shine.setColorAt(max(0.0, min(0.999, pos - 0.18)), clear)
            shine.setColorAt(max(0.001, min(0.999, pos)), glow)
            shine.setColorAt(min(1.0, pos + 0.18), clear)
            p.fillPath(fill, QBrush(shine))

        if self.isTextVisible():
            text = self.text()
            if text:
                p.setPen(ui_theme.qcolor(c["text"]))
                font = QFont(self.font())
                font.setPointSizeF(max(7.5, font.pointSizeF() * 0.92))
                p.setFont(font)
                p.drawText(QRectF(self.rect()), Qt.AlignmentFlag.AlignCenter, text)


# ---------------------------------------------------------------------------
# 右侧顶部：小节切换条（分组小按钮 + 动画）
# ---------------------------------------------------------------------------
def _mix(a: QColor, b: QColor, t: float) -> QColor:
    """按比例混合两个颜色（含 alpha），用于选中态/悬停动画插值。"""
    t = max(0.0, min(1.0, float(t)))
    return QColor(
        int(round(a.red() + (b.red() - a.red()) * t)),
        int(round(a.green() + (b.green() - a.green()) * t)),
        int(round(a.blue() + (b.blue() - a.blue()) * t)),
        int(round(a.alpha() + (b.alpha() - a.alpha()) * t)),
    )


# 三级小节图标：未选中时胶囊只显示图标，选中后展开「图标 + 文字」。
# 新增小节时若忘记登记，会退回「•」占位，不影响功能。
SECTION_ICONS: Dict[str, str] = {
    # 数据发送
    "source": "📄", "filter": "🔍", "persons": "👥",
    "send": "📤", "mapping": "🔗", "precheck": "✅", "control": "🎛",
    # 定时发送
    "list": "📋", "save": "💾", "base": "🧾",
    "repeat": "🔁", "content": "✉️", "lock": "🔒", "action": "♻️",
    # 监控轮询
    "recv": "📥", "time": "⏱",
    # 全量设置
    "theme": "🎨", "rhythm": "⏱", "at_layout": "📣", "notification": "🔔",
    "agent_api": "🤖", "web": "🌐", "standby": "🌙",
}


class SectionChip(QPushButton):
    """三级小节胶囊：未选中只显示图标，选中后展开「图标 + 文字」。

    一排小节因此能压在窄窗口内，同时当前小节始终能看到名字；
    选中态为浅色底 + 细描边，不再整块填满强调色。
    """

    COLLAPSED_WIDTH = 40

    def __init__(self, key: str, icon: str, label: str,
                 expanded_width: int, parent: Optional[QWidget] = None):
        super().__init__("", parent)
        self.key = key
        self._icon = str(icon or "•")
        self._label = str(label or "")
        self._collapsed_w = self.COLLAPSED_WIDTH
        self._expanded_w = max(self._collapsed_w, int(expanded_width))
        self.setCheckable(True)
        self.setFixedSize(self._collapsed_w, 26)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setToolTip(f"{label}（再次点击可收起）")
        self._t = 0.0       # 选中过渡 0→1
        self._hover = 0.0
        self._press = 0.0
        self._expand_t = 0.0

        self._sel_anim = self._make_anim(220, QEasingCurve.Type.OutCubic,
                                         self._set_t)
        self._hover_anim = self._make_anim(150, QEasingCurve.Type.OutCubic,
                                           self._set_hover)
        self._press_anim = self._make_anim(150, QEasingCurve.Type.OutBack,
                                           self._set_press)
        self._expand_anim = self._make_anim(220, QEasingCurve.Type.OutCubic,
                                            self._set_expand_t)

    def _make_anim(self, duration: int, curve, slot) -> QVariantAnimation:
        anim = QVariantAnimation(self)
        anim.setDuration(duration)
        anim.setEasingCurve(curve)
        anim.valueChanged.connect(slot)
        return anim

    def _set_t(self, value) -> None:
        self._t = float(value)
        self.update()

    def _set_hover(self, value) -> None:
        self._hover = float(value)
        self.update()

    def _set_press(self, value) -> None:
        self._press = float(value)
        self.update()

    def _set_expand_t(self, value) -> None:
        self._expand_t = float(value)
        width = round(self._collapsed_w
                      + (self._expanded_w - self._collapsed_w) * self._expand_t)
        self.setFixedWidth(max(self._collapsed_w, int(width)))
        self.update()

    def _run(self, anim: QVariantAnimation, start: float, end: float) -> None:
        anim.stop()
        anim.setStartValue(float(start))
        anim.setEndValue(float(end))
        anim.start()

    def _chip_font(self) -> QFont:
        font = QFont(self.font())
        font.setPixelSize(10)
        return font

    # ---- 状态 ----
    def setChecked(self, checked: bool) -> None:
        """选中态变化走动画（背景色与宽度一起过渡）。"""
        super().setChecked(checked)
        target = 1.0 if checked else 0.0
        self._run(self._sel_anim, self._t, target)
        self._run(self._expand_anim, self._expand_t, target)

    def enterEvent(self, event):
        self._run(self._hover_anim, self._hover, 1.0)
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._run(self._hover_anim, self._hover, 0.0)
        super().leaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._run(self._press_anim, self._press, 1.0)
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._run(self._press_anim, self._press, 0.0)
        super().mouseReleaseEvent(event)

    # ---- 绘制 ----
    def paintEvent(self, event):
        c = _colors()
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        radius = rect.height() / 2.0

        scale = 1.0 - 0.04 * self._press
        if scale != 1.0:
            center = rect.center()
            p.translate(center)
            p.scale(scale, scale)
            p.translate(-center)

        t = self._t
        hover = self._hover
        accent = ui_theme.qcolor(c["accent"])
        soft = ui_theme.qcolor(c["accent_soft"])
        border = ui_theme.qcolor(c["glass_border"])
        hover_bg = ui_theme.qcolor(c["hover"])
        muted = ui_theme.qcolor(c["muted"])

        path = squircle_path(rect, radius)
        if t > 0.01:
            p.fillPath(path, _mix(hover_bg, soft, t))
            pen = QPen(_mix(border, accent, t))
            pen.setWidthF(1.0)
            p.setPen(pen)
            p.drawPath(path)
        elif hover > 0.01:
            bg = QColor(hover_bg)
            bg.setAlpha(int(round(255 * 0.85 * hover)))
            p.fillPath(path, bg)
            edge = QColor(border)
            edge.setAlpha(int(round(255 * hover)))
            pen = QPen(edge)
            pen.setWidthF(1.0)
            p.setPen(pen)
            p.drawPath(path)

        icon_font = QFont(self.font())
        icon_font.setPixelSize(13)
        p.setFont(icon_font)
        metrics = QFontMetrics(icon_font)
        expand = self._expand_t
        icon_w = metrics.horizontalAdvance(self._icon)
        centered_x = rect.center().x() - icon_w / 2.0
        icon_x = centered_x + (11.0 - centered_x) * expand
        p.setPen(QPen(_mix(muted, accent, t)))
        p.drawText(QRectF(icon_x, rect.top(), icon_w + 1.0, rect.height()),
                   Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                   self._icon)

        if expand > 0.05 and self._label:
            font = self._chip_font()
            if t > 0.35:
                font.setBold(True)
            p.setFont(font)
            label_color = _mix(muted, accent, t)
            label_color.setAlpha(int(255 * min(1.0, (expand - 0.05) / 0.5)))
            p.setPen(QPen(label_color))
            label_x = icon_x + icon_w + 5.0
            label_w = rect.right() - 12.0 - label_x
            if label_w > 4.0:
                text_metrics = QFontMetrics(font)
                p.drawText(
                    QRectF(label_x, rect.top(), label_w, rect.height()),
                    Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                    text_metrics.elidedText(self._label,
                                            Qt.TextElideMode.ElideRight,
                                            int(label_w)))


class SectionTabs(QWidget):
    """编辑区顶部的小节切换条（三级菜单）。

    分组（二级菜单）已经移到左侧导航的手风琴里，这里只渲染「当前分组」的小节：
    未选中是纯图标胶囊，选中的那个展开成「图标 + 文字」。
    """

    section_selected = pyqtSignal(str)
    active_changed = pyqtSignal(str)

    _CHIP_H = 26
    _GAP = 6
    _PAD_X = 12
    _PAD_Y = 9

    def __init__(self, spec: Sequence[Tuple[str, Sequence[Tuple[str, str]]]],
                 parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("SectionTabs")
        self._chips: Dict[str, SectionChip] = {}
        self._groups: Dict[str, List[Any]] = {}
        self._group_of_section: Dict[str, str] = {}
        self._sections_of_group: Dict[str, List[str]] = {}
        self._group_order: List[str] = []
        self._open_group = ""
        self._active = ""
        # 批量切换小节时暂停折叠态回写：一个小节可能对应多个面板，
        # 逐个折叠第一块时另一块仍展开，_sync 会把选中态拉回旧小节。
        self._batch_depth = 0

        chip_font = QFont(self.font())
        chip_font.setPixelSize(10)
        chip_metrics = QFontMetrics(chip_font)
        # 选中时标题会加粗，宽度必须按加粗字体预留，否则中文会被截成两三个字
        bold_font = QFont(chip_font)
        bold_font.setBold(True)
        bold_metrics = QFontMetrics(bold_font)
        icon_font = QFont(self.font())
        icon_font.setPixelSize(13)
        icon_metrics = QFontMetrics(icon_font)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(self._PAD_X, self._PAD_Y,
                                  self._PAD_X, self._PAD_Y)
        layout.setSpacing(self._GAP)

        widest_row = 0
        for index, (_group_label, items) in enumerate(spec):
            group_key = f"group{index}"
            self._group_order.append(group_key)
            self._sections_of_group[group_key] = []
            widest_expanded = SectionChip.COLLAPSED_WIDTH
            for key, text in items:
                label = str(text)
                icon = SECTION_ICONS.get(key, "•")
                text_w = max(chip_metrics.horizontalAdvance(label),
                             bold_metrics.horizontalAdvance(label))
                # 图标左边距 11 + 图标宽 + 图标与文字间距 5 + 右侧留白 12 + 余量
                expanded = max(
                    58, icon_metrics.horizontalAdvance(icon) + text_w + 40)
                widest_expanded = max(widest_expanded, expanded)
                chip = SectionChip(key, icon, label, expanded, self)
                chip.setVisible(False)
                chip.clicked.connect(
                    lambda _checked=False, k=key: self._on_click(k))
                layout.addWidget(chip)
                self._chips[key] = chip
                self._group_of_section[key] = group_key
                self._sections_of_group[group_key].append(key)
            count = len(items)
            row_w = (count * SectionChip.COLLAPSED_WIDTH
                     + max(0, count - 1) * self._GAP
                     + max(0, widest_expanded - SectionChip.COLLAPSED_WIDTH))
            widest_row = max(widest_row, row_w)

        layout.addStretch(1)
        self.setFixedWidth(int(widest_row + self._PAD_X * 2))
        self.setFixedHeight(self._CHIP_H + self._PAD_Y * 2)
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)

    def sizeHint(self):
        return self.layout().sizeHint()

    def minimumSizeHint(self):
        return self.layout().sizeHint()

    # ---- 分组（由左侧导航手风琴驱动）----
    def open_group(self, group_key: str, animated: bool = True) -> None:
        """只显示指定分组的小节胶囊。"""
        if group_key not in self._sections_of_group:
            return
        self._open_group = group_key
        for key, chip in self._chips.items():
            chip.setVisible(self._group_of_section.get(key) == group_key)

    def sections_of(self, group_key: str) -> List[str]:
        return list(self._sections_of_group.get(group_key) or [])

    def group_of(self, section_key: str) -> str:
        return self._group_of_section.get(section_key, "")

    def active_group(self) -> str:
        return self._group_of_section.get(self._active, "")

    # ---- 状态同步 ----
    def begin_batch(self) -> None:
        """开始批量切换面板：期间折叠态变化不回写选中态。"""
        self._batch_depth += 1

    def end_batch(self) -> None:
        """结束批量切换面板，恢复折叠态回写。"""
        self._batch_depth = max(0, self._batch_depth - 1)

    def bind_group(self, section_key: str, groups: Sequence[Any]) -> None:
        """把页面内折叠面板的展开/收起状态同步到芯片选中态。"""
        items = [g for g in groups if g is not None]
        self._groups[section_key] = items
        for g in items:
            g.collapsedChanged.connect(
                lambda _collapsed, k=section_key: self._sync(k))

    def _sync(self, section_key: str) -> None:
        if self._batch_depth > 0:
            return
        chip = self._chips.get(section_key)
        items = self._groups.get(section_key) or []
        if chip is None or not items:
            return
        expanded = any(not g.is_collapsed() for g in items)
        if not expanded:
            if self._active == section_key:
                self._active = ""
                chip.setChecked(False)
            return
        if self._active != section_key:
            self.set_active(section_key)
        elif chip.isChecked() != expanded:
            chip.setChecked(expanded)

    def set_active(self, section_key: str) -> None:
        if section_key not in self._chips:
            return
        group_key = self._group_of_section.get(section_key, "")
        if group_key and self._open_group != group_key:
            self.open_group(group_key)
        self._active = section_key
        for key, chip in self._chips.items():
            chip.setChecked(key == section_key)
        self.active_changed.emit(section_key)

    def active(self) -> str:
        return self._active

    def _on_click(self, key: str) -> None:
        items = self._groups.get(key) or []
        # 已选中的小节再次点击：收起它的面板（背景色跟随动画淡出）
        if self._active == key and any(not g.is_collapsed() for g in items):
            self._active = ""
            for chip in self._chips.values():
                chip.setChecked(False)
            # 多面板小节逐块折叠时暂停回写，避免第一块收起后又被判为"仍展开"
            self.begin_batch()
            try:
                for g in items:
                    if not g.is_collapsed():
                        g.set_collapsed(True, animate=True)
            finally:
                self.end_batch()
            return
        self.set_active(key)
        self.section_selected.emit(key)

    # ---- 主题 / 绘制 ----
    def refresh_theme(self) -> None:
        self.update()
        for chip in self._chips.values():
            chip.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        paint_glass(painter, rect, 12.0, strong=True)

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == event.Type.PaletteChange:
            self.refresh_theme()


class _NavDivider(QWidget):
    """导航分组分隔线（图标轨与宽栏下都保持细而克制）。"""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setFixedHeight(9)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)

    def paintEvent(self, event):
        c = _colors()
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        pen = QPen(ui_theme.qcolor(c["glass_border"]))
        pen.setWidthF(1.0)
        painter.setPen(pen)
        y = self.height() / 2.0
        painter.drawLine(QPointF(10.0, y), QPointF(self.width() - 10.0, y))


class NavButton(QWidget):
    """自绘导航主按钮：hover 渐变、按下缩放回弹、选中填色带动画。"""

    clicked = pyqtSignal()
    arrow_clicked = pyqtSignal()

    def __init__(self, key: str, icon: str, title: str,
                 parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.key = key
        self._icon = icon
        self._title = title
        self._active = False
        self._active_t = 0.0
        self._hover = 0.0
        self._press = 0.0
        self._compact = False
        self._arrow_visible = False
        self._arrow_open = False
        self._arrow_t = 0.0
        self._arrow_press = False
        self.setFixedHeight(36)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        # 纯图标轨状态下靠悬停提示补全含义
        self.setToolTip(str(title))

        self._active_anim = QVariantAnimation(self)
        self._active_anim.setDuration(320)
        self._active_anim.setEasingCurve(QEasingCurve.Type.InOutCubic)
        self._active_anim.valueChanged.connect(self._on_active)

        self._hover_anim = QVariantAnimation(self)
        self._hover_anim.setDuration(170)
        self._hover_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._hover_anim.valueChanged.connect(self._on_hover)

        self._press_anim = QVariantAnimation(self)
        self._press_anim.setDuration(150)
        self._press_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._press_anim.valueChanged.connect(self._on_press)

        self._arrow_anim = QVariantAnimation(self)
        self._arrow_anim.setDuration(240)
        self._arrow_anim.setEasingCurve(QEasingCurve.Type.InOutCubic)
        self._arrow_anim.valueChanged.connect(self._on_arrow_t)

    # ---- 动画 ----
    def _animate(self, anim: QVariantAnimation, current: float, target: float,
                 duration: int, curve: QEasingCurve.Type) -> None:
        anim.stop()
        anim.setStartValue(float(current))
        anim.setEndValue(float(target))
        anim.setDuration(duration)
        anim.setEasingCurve(curve)
        anim.start()

    def _on_active(self, value) -> None:
        self._active_t = float(value)
        self.update()

    def _on_hover(self, value) -> None:
        self._hover = float(value)
        self.update()

    def _on_press(self, value) -> None:
        self._press = float(value)
        self.update()

    def _on_arrow_t(self, value) -> None:
        self._arrow_t = float(value)
        self.update()

    def _arrow_rect(self) -> QRectF:
        """右侧小箭头的可点击区域（只在宽栏展开态生效）。"""
        return QRectF(self.width() - 30.0, 0.0, 30.0, float(self.height()))

    # ---- 事件 ----
    def enterEvent(self, event):
        self._animate(self._hover_anim, self._hover, 1.0, 170,
                      QEasingCurve.Type.OutCubic)
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._animate(self._hover_anim, self._hover, 0.0, 220,
                      QEasingCurve.Type.OutCubic)
        super().leaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._arrow_press = (
                self._arrow_visible and not self._compact
                and self._arrow_rect().contains(event.position()))
            self._animate(self._press_anim, self._press, 1.0, 90,
                          QEasingCurve.Type.OutCubic)
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._animate(self._press_anim, self._press, 0.0, 220,
                          QEasingCurve.Type.OutBack)
            in_arrow = (self._arrow_visible and not self._compact
                        and self._arrow_rect().contains(event.position()))
            was_arrow = self._arrow_press
            self._arrow_press = False
            if was_arrow and in_arrow:
                self.arrow_clicked.emit()
            elif self.rect().contains(event.position().toPoint()):
                self.clicked.emit()
        super().mouseReleaseEvent(event)

    # ---- 状态 ----
    def set_active(self, active: bool) -> None:
        active = bool(active)
        if self._active == active:
            return
        self._active = active
        self._animate(self._active_anim, self._active_t,
                      1.0 if active else 0.0, 320,
                      QEasingCurve.Type.InOutCubic)

    def is_active(self) -> bool:
        return self._active

    def set_compact(self, compact: bool) -> None:
        self._compact = bool(compact)
        self.update()

    def set_arrow_visible(self, visible: bool) -> None:
        visible = bool(visible)
        if self._arrow_visible == visible:
            return
        self._arrow_visible = visible
        self.update()

    def set_arrow_open(self, opened: bool) -> None:
        target = 1.0 if opened else 0.0
        if abs(self._arrow_t - target) < 0.01:
            self._arrow_t = target
            self.update()
            return
        self._arrow_anim.stop()
        self._arrow_anim.setStartValue(self._arrow_t)
        self._arrow_anim.setEndValue(target)
        self._arrow_anim.start()

    def refresh_theme(self) -> None:
        self.update()

    def sizeHint(self):
        return QSize(72, 42)

    # ---- 绘制 ----
    def paintEvent(self, event):
        c = _colors()
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)

        rect = QRectF(self.rect()).adjusted(2.0, 2.0, -2.0, -2.0)
        scale = 1.0 - 0.035 * self._press
        if scale != 1.0:
            center = rect.center()
            p.translate(center)
            p.scale(scale, scale)
            p.translate(-center)

        path = squircle_path(rect, 11.0)

        t = self._active_t
        # 选中背景由导航面板里的滑动高亮块负责，按钮本身只在悬停时铺一层浅色；
        # 选中项通过强调色文字/图标表达，不再整块填色。
        if t <= 0.5 and self._hover > 0.01:
            bg = ui_theme.qcolor(c["hover"])
            bg.setAlpha(int(round(255 * 0.9 * self._hover)))
            p.fillPath(path, bg)
            pen = QPen(ui_theme.qcolor(c["glass_border"]))
            pen.setWidthF(1.0)
            p.setPen(pen)
            p.drawPath(path)

        # 选中/悬停都用强调色，未选中为正文色
        text_color = _mix(ui_theme.qcolor(c["text"]),
                          ui_theme.qcolor(c["accent"]),
                          max(t, 0.5 * self._hover))
        p.setPen(text_color)

        text_font = QFont(self.font())
        text_font.setPointSizeF(max(9.0, text_font.pointSizeF()))
        if t > 0.35:
            text_font.setBold(True)
        # 图标统一 15px：与右下快捷操作保持同一视觉大小
        icon_font = QFont(self.font())
        icon_font.setPixelSize(15)

        if self._compact:
            p.setFont(icon_font)
            p.drawText(rect, Qt.AlignmentFlag.AlignCenter, self._icon)
            return

        p.setFont(icon_font)
        icon_rect = QRectF(rect.left() + 14.0, rect.top(), 24.0, rect.height())
        p.drawText(icon_rect, Qt.AlignmentFlag.AlignVCenter
                   | Qt.AlignmentFlag.AlignLeft, self._icon)
        # 展开态就是正常侧边栏：所有项都显示文字。
        # 选中项蓝底白字，未选中项用正文色直接落在玻璃底上，不再反色。
        p.setFont(text_font)
        right_pad = 64.0 if (self._arrow_visible and not self._compact) else 54.0
        text_rect = QRectF(rect.left() + 44.0, rect.top(),
                           max(10.0, rect.width() - right_pad), rect.height())
        metrics = QFontMetrics(text_font)
        elided = metrics.elidedText(self._title, Qt.TextElideMode.ElideRight,
                                    int(text_rect.width()))
        p.drawText(text_rect, Qt.AlignmentFlag.AlignVCenter
                   | Qt.AlignmentFlag.AlignLeft, elided)

        # 右侧小箭头：收起 ▸ / 展开 ▾，随手风琴状态旋转
        if self._arrow_visible and not self._compact:
            arrow = _mix(ui_theme.qcolor(c["muted"]),
                         ui_theme.qcolor(c["accent"]),
                         max(t, 0.5 * self._hover))
            arrow.setAlpha(int(round(255 * min(1.0, 0.35 + 0.65 * t
                                               + 0.3 * self._hover))))
            p.save()
            p.translate(rect.right() - 13.0, rect.center().y())
            p.rotate(90.0 * self._arrow_t)
            tri = QPainterPath()
            tri.moveTo(-2.4, -4.2)
            tri.lineTo(3.2, 0.0)
            tri.lineTo(-2.4, 4.2)
            tri.closeSubpath()
            p.fillPath(tri, arrow)
            p.restore()


class QuickActionButton(QWidget):
    """圆形快捷操作按钮（自绘图标）。

    之前用 QPushButton + QSS 显示 emoji，悬停重新 polish 时字体会偶尔丢失
    emoji 回退，表现为图标时有时无。这里改成 QPainter 自绘，字体链稳定。
    """

    clicked = pyqtSignal()

    def __init__(self, icon: str, label: str, tooltip: str,
                 primary: bool = False,
                 parent: Optional[QWidget] = None):
        super().__init__(parent)
        self._icon = str(icon)
        self._label = str(label)
        self._primary = bool(primary)
        self._hover = 0.0
        self._pressed = False
        self._compact = True
        self.setFixedSize(28, 28)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setToolTip(tooltip)
        self.setAccessibleName(tooltip)
        self._hover_anim = QVariantAnimation(self)
        self._hover_anim.setDuration(140)
        self._hover_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._hover_anim.valueChanged.connect(self._set_hover)

    def set_compact(self, compact: bool) -> None:
        """图标轨：圆形纯图标；展开栏：与导航一致的「图标 + 文字」胶囊。"""
        compact = bool(compact)
        if compact == self._compact:
            return
        self._compact = compact
        if compact:
            self.setFixedSize(28, 28)
        else:
            self.setFixedSize(148, 30)
        self.update()

    def _set_hover(self, value) -> None:
        self._hover = float(value)
        self.update()

    def _animate_hover(self, target: float) -> None:
        self._hover_anim.stop()
        self._hover_anim.setStartValue(self._hover)
        self._hover_anim.setEndValue(float(target))
        self._hover_anim.start()

    def enterEvent(self, event):
        self._animate_hover(1.0)
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._animate_hover(0.0)
        super().leaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._pressed = True
            self.update()

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            was_pressed = self._pressed
            self._pressed = False
            self.update()
            if was_pressed and self.rect().contains(event.position().toPoint()):
                self.clicked.emit()

    def paintEvent(self, event):
        c = _colors()
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        accent = ui_theme.qcolor(c["accent"])
        radius = rect.height() / 2.0 if self._compact else 10.0
        path = squircle_path(rect, radius)
        if self._primary:
            # 主操作也走线性风格：浅色底 + 强调色描边/图标
            bg = _mix(ui_theme.qcolor(c["glass"]),
                      ui_theme.qcolor(c["accent_soft"]), 0.85)
            border = _mix(ui_theme.qcolor(c["glass_border"]), accent, 0.55)
            text = QColor(accent)
        else:
            bg = _mix(ui_theme.qcolor(c["glass"]),
                      ui_theme.qcolor(c["glass_strong"]), 0.85 * self._hover)
            border = ui_theme.qcolor(c["glass_border"])
            if self._hover > 0.01:
                border = _mix(border, accent, 0.6 * self._hover)
            text = ui_theme.qcolor(c["text"])
        if self._pressed:
            bg = _mix(bg, QColor(0, 0, 0, 70), 0.16)
        p.fillPath(path, bg)
        pen = QPen(border)
        pen.setWidthF(1.0)
        p.setPen(pen)
        p.drawPath(path)

        icon_font = QFont(self.font())
        icon_font.setPixelSize(15)
        p.setFont(icon_font)
        p.setPen(QPen(text))
        if self._compact:
            p.drawText(rect, Qt.AlignmentFlag.AlignCenter, self._icon)
            return
        icon_rect = QRectF(rect.left() + 10.0, rect.top(), 22.0, rect.height())
        p.drawText(icon_rect, Qt.AlignmentFlag.AlignVCenter
                   | Qt.AlignmentFlag.AlignLeft, self._icon)
        label_font = QFont(self.font())
        label_font.setPixelSize(12)
        p.setFont(label_font)
        label_rect = QRectF(rect.left() + 36.0, rect.top(),
                            rect.width() - 44.0, rect.height())
        p.drawText(label_rect, Qt.AlignmentFlag.AlignVCenter
                   | Qt.AlignmentFlag.AlignLeft, self._label)


class _NavPill(QWidget):
    """导航选中背景块：在导航项之间纵向滑动（切换页面时滑过去，不直接消失）。"""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        self.setVisible(False)

    def paintEvent(self, event):
        c = _colors()
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        path = squircle_path(rect, 11.0)
        p.fillPath(path, ui_theme.qcolor(c["nav_active"]))
        pen = QPen(_mix(ui_theme.qcolor(c["glass_border"]),
                        ui_theme.qcolor(c["accent"]), 0.30))
        pen.setWidthF(1.0)
        p.setPen(pen)
        p.drawPath(path)

        bar = QRectF(rect.left() + 4.0, rect.top() + 8.0, 3.0,
                     max(1.0, rect.height() - 16.0))
        bar_path = QPainterPath()
        bar_path.addRoundedRect(bar, 1.5, 1.5)
        p.fillPath(bar_path, ui_theme.qcolor(c["accent"]))


class NavSubButton(QWidget):
    """二级菜单项（分组）：缩进小行，选中为浅色底 + 左侧细线。"""

    clicked = pyqtSignal()

    def __init__(self, key: str, icon: str, title: str,
                 parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.key = key
        self._icon = str(icon or "•")
        self._title = str(title)
        self._active = False
        self._hover = 0.0
        self.setFixedHeight(28)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setToolTip(self._title)
        self._hover_anim = QVariantAnimation(self)
        self._hover_anim.setDuration(130)
        self._hover_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._hover_anim.valueChanged.connect(self._set_hover)

    def sizeHint(self):
        return QSize(120, 28)

    def _set_hover(self, value) -> None:
        self._hover = float(value)
        self.update()

    def _animate_hover(self, target: float) -> None:
        self._hover_anim.stop()
        self._hover_anim.setStartValue(self._hover)
        self._hover_anim.setEndValue(float(target))
        self._hover_anim.start()

    def set_active(self, active: bool) -> None:
        active = bool(active)
        if self._active == active:
            return
        self._active = active
        self.update()

    def enterEvent(self, event):
        self._animate_hover(1.0)
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._animate_hover(0.0)
        super().leaveEvent(event)

    def mouseReleaseEvent(self, event):
        if (event.button() == Qt.MouseButton.LeftButton
                and self.rect().contains(event.position().toPoint())):
            self.clicked.emit()
        super().mouseReleaseEvent(event)

    def paintEvent(self, event):
        c = _colors()
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)

        if self._active:
            path = squircle_path(rect, 8.0)
            p.fillPath(path, ui_theme.qcolor(c["accent_soft"]))
            bar = QRectF(rect.left() + 3.0, rect.top() + 7.0, 2.0,
                         max(1.0, rect.height() - 14.0))
            bar_path = QPainterPath()
            bar_path.addRoundedRect(bar, 1.0, 1.0)
            p.fillPath(bar_path, ui_theme.qcolor(c["accent"]))
        elif self._hover > 0.01:
            bg = ui_theme.qcolor(c["hover"])
            bg.setAlpha(int(round(255 * 0.9 * self._hover)))
            p.fillPath(squircle_path(rect, 8.0), bg)

        muted = ui_theme.qcolor(c["muted"])
        accent = ui_theme.qcolor(c["accent"])
        text_color = accent if self._active else _mix(
            muted, ui_theme.qcolor(c["text"]), 0.35 * self._hover)

        icon_font = QFont(self.font())
        icon_font.setPixelSize(12)
        p.setFont(icon_font)
        p.setPen(QPen(text_color))
        p.drawText(QRectF(rect.left() + 14.0, rect.top(), 18.0, rect.height()),
                   Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                   self._icon)

        label_font = QFont(self.font())
        label_font.setPixelSize(11)
        if self._active:
            label_font.setBold(True)
        p.setFont(label_font)
        p.setPen(QPen(text_color))
        label_rect = QRectF(rect.left() + 34.0, rect.top(),
                            max(10.0, rect.width() - 42.0), rect.height())
        metrics = QFontMetrics(label_font)
        p.drawText(label_rect, Qt.AlignmentFlag.AlignVCenter
                   | Qt.AlignmentFlag.AlignLeft,
                   metrics.elidedText(self._title, Qt.TextElideMode.ElideRight,
                                      int(label_rect.width())))


class _AccordionHost(QWidget):
    """手风琴容器：外层按内容高度裁切，内层始终按真实高度排布。

    若直接把带布局的容器压到 0 高度，布局会把每个子项压扁、互相重叠；
    这里内层内容保持原始行高，由外层裁切，展开/收起时行不会错位。
    """

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self._body = QWidget(self)
        self._layout = QVBoxLayout(self._body)
        self._layout.setContentsMargins(10, 2, 6, 4)
        self._layout.setSpacing(2)
        self.setMaximumHeight(0)
        self.setVisible(False)

    def body_layout(self) -> QVBoxLayout:
        return self._layout

    def content_height(self) -> int:
        margins = self._layout.contentsMargins()
        total = margins.top() + margins.bottom()
        count = 0
        for index in range(self._layout.count()):
            item = self._layout.itemAt(index)
            widget = item.widget() if item is not None else None
            if widget is None or widget.isHidden():
                continue
            total += max(widget.height(), widget.sizeHint().height())
            count += 1
        if count > 1:
            total += self._layout.spacing() * (count - 1)
        return total

    def sync_body(self) -> None:
        self._body.setGeometry(0, 0, self.width(),
                               max(0, self.content_height()))

    def sizeHint(self):
        return QSize(self.width(), self.maximumHeight())

    def minimumSizeHint(self):
        return QSize(0, 0)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.sync_body()


class SideNavPanel(QFrame):
    """左侧竖排导航：主标签 + 当前页的分组手风琴（二级菜单）。

    选中背景是一块在导航项之间纵向滑动的高亮块；切换页面时滑动过去，
    而不是直接消失。三级小节仍在右侧内容区顶部。
    """

    page_selected = pyqtSignal(str)
    group_selected = pyqtSignal(str, str)
    quick_action = pyqtSignal(str)
    layout_needed = pyqtSignal()

    WIDE = 178
    RAIL = 64

    def __init__(self, spec: Sequence[Dict], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("NavPanel")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, False)
        self.setMinimumWidth(self.WIDE)
        self.setMaximumWidth(self.WIDE)

        self._spec = list(spec)
        self._nav_buttons: Dict[str, NavButton] = {}
        self._group_hosts: Dict[str, QWidget] = {}
        self._group_layouts: Dict[str, QVBoxLayout] = {}
        self._sub_buttons: Dict[Tuple[str, str], NavSubButton] = {}
        self._group_active: Dict[str, str] = {}
        # 每一页的二级菜单独立记忆展开状态；默认只展开第一页，方便发现
        self._groups_open: Dict[str, bool] = {
            str(page.get("key", "")): (index == 0)
            for index, page in enumerate(self._spec)
        }
        self._current_page = ""
        self._rail = False

        self._width_anim = QVariantAnimation(self)
        self._width_anim.setDuration(300)
        self._width_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._width_anim.valueChanged.connect(self._on_width_value)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 8, 10, 8)
        layout.setSpacing(6)

        # ---- 品牌区 ----
        self._brand = QWidget(self)
        brand_row = QHBoxLayout(self._brand)
        brand_row.setContentsMargins(4, 2, 4, 2)
        brand_row.setSpacing(8)
        self.brand_icon = QLabel("📊", self._brand)
        self.brand_icon.setStyleSheet("font-size:20px; background:transparent;")
        brand_row.addWidget(self.brand_icon)
        self._brand_text = QWidget(self._brand)
        brand_text_col = QVBoxLayout(self._brand_text)
        brand_text_col.setContentsMargins(0, 0, 0, 0)
        brand_text_col.setSpacing(0)
        self.brand_title = QLabel("表格自动发送", self._brand_text)
        self.brand_title.setObjectName("NavBrand")
        self.brand_sub = QLabel("By 春风予Lu", self._brand_text)
        self.brand_sub.setObjectName("NavBrandSub")
        brand_text_col.addWidget(self.brand_title)
        brand_text_col.addWidget(self.brand_sub)
        brand_row.addWidget(self._brand_text, 1)
        layout.addWidget(self._brand)

        # ---- 导航项（滚动区域，窗口很矮时也不会溢出）----
        host = QWidget(self)
        self._nav_host = host
        host_layout = QVBoxLayout(host)
        host_layout.setContentsMargins(0, 0, 0, 0)
        host_layout.setSpacing(5)

        # 选中背景块：先创建并压到最底层，之后在导航项之间滑动
        self._pill = _NavPill(host)
        self._pill.lower()
        self._pill_anim = QPropertyAnimation(self._pill, b"geometry", self)
        self._pill_anim.setDuration(340)
        self._pill_anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        for page in self._spec:
            key = str(page.get("key", ""))
            if page.get("group_start"):
                host_layout.addWidget(_NavDivider(host))
            btn = NavButton(key, page.get("icon", "•"), page.get("title", key), host)
            btn.clicked.connect(lambda k=key: self._on_nav_click(k))
            btn.arrow_clicked.connect(lambda k=key: self._on_arrow_click(k))
            host_layout.addWidget(btn)
            self._nav_buttons[key] = btn

            # 二级菜单：该页的分组，手风琴展开在主导航项下方
            group_host = _AccordionHost(host)
            group_layout = group_host.body_layout()
            host_layout.addWidget(group_host)
            self._group_hosts[key] = group_host
            self._group_layouts[key] = group_layout
        host_layout.addStretch(1)

        self._scroll = QScrollArea(self)
        self._scroll.setObjectName("NavScroll")
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._scroll.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._scroll.viewport().setAutoFillBackground(False)
        self._scroll.setWidget(host)
        layout.addWidget(self._scroll, 1)
        # 导航永不出滚动条（否则图标会整体左移、上下不对齐）：
        # 内容需要多高就把导航最小高度撑到多高，由窗口最小高度兜底。
        self._scroll.setVerticalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._scroll.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

        # ---- 底部：快捷操作（不跳转页面，点一下直接执行）----
        self._quick_host = QWidget(self)
        quick_layout = QVBoxLayout(self._quick_host)
        quick_layout.setContentsMargins(0, 0, 0, 0)
        quick_layout.setSpacing(3)
        self._quick_buttons: List[QuickActionButton] = []
        for key, icon, label, tip, primary in (
            ("standby", "🌙", "待机", "进入待机画面", True),
            ("theme", "🌓", "主题", "切换日间 / 夜间主题", False),
            ("web", "🌐", "网页", "打开局域网网页控制", False),
        ):
            qb = QuickActionButton(icon, label, tip, primary,
                                   self._quick_host)
            qb.clicked.connect(
                lambda k=key: self.quick_action.emit(k))
            quick_layout.addWidget(qb, 0, Qt.AlignmentFlag.AlignHCenter)
            self._quick_buttons.append(qb)
        layout.addWidget(self._quick_host, 0, Qt.AlignmentFlag.AlignHCenter)

        # ---- 底部：抽屉收起/展开 ----
        self.rail_btn = QPushButton("⏴", self)
        self.rail_btn.setObjectName("NavRailBtn")
        self.rail_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.rail_btn.setFixedHeight(26)
        self.rail_btn.setToolTip("收起为图标导航")
        self.rail_btn.clicked.connect(lambda: self.set_rail(not self._rail))
        layout.addWidget(self.rail_btn)

        # 默认宽栏（左侧要展示二级菜单文字）；图标轨仅作为用户主动收起的状态
        for btn in self._nav_buttons.values():
            btn.set_compact(False)
        for qb in self._quick_buttons:
            qb.set_compact(False)
        self._brand.setVisible(True)
        self._brand_text.setVisible(True)
        self.setMinimumWidth(self.WIDE)
        self.setMaximumWidth(self.WIDE)
        # 面板最小高度：主图标 + 快捷操作 + 抽屉按钮都要完整可见
        self.setMinimumHeight(318)
        self._refresh_nav_height()

    # ---- 二级菜单（分组手风琴）----
    def set_groups(self, page_key: str,
                   groups: Sequence[Tuple[str, str, str]]) -> None:
        """登记某一页的二级菜单（group_key, 图标, 标题）。"""
        layout = self._group_layouts.get(page_key)
        host = self._group_hosts.get(page_key)
        if layout is None or host is None:
            return
        while layout.count():
            item = layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()
        for group_key, icon, title in groups:
            sub = NavSubButton(group_key, icon, title, host)
            sub.clicked.connect(
                lambda gk=group_key, pk=page_key: self._on_sub_click(pk, gk))
            layout.addWidget(sub)
            self._sub_buttons[(page_key, group_key)] = sub
        host.sync_body()
        btn = self._nav_buttons.get(page_key)
        if btn is not None:
            btn.set_arrow_visible(bool(groups))
        if page_key == self._current_page:
            self._refresh_group_visibility()
        self._refresh_nav_height()

    def set_active_group(self, page_key: str, group_key: str) -> None:
        """同步二级菜单高亮（由内容区小节选中态驱动）。"""
        self._group_active[page_key] = group_key
        for (pk, gk), sub in self._sub_buttons.items():
            if pk == page_key:
                sub.set_active(bool(group_key) and gk == group_key)

    def _on_sub_click(self, page_key: str, group_key: str) -> None:
        if page_key != self._current_page:
            self._set_page(page_key, animate=True)
            self.page_selected.emit(page_key)
        self.set_active_group(page_key, group_key)
        self.group_selected.emit(page_key, group_key)

    def _set_group_visible(self, page_key: str, visible: bool) -> None:
        host = self._group_hosts.get(page_key)
        if host is None:
            return
        target = host.content_height() if visible else 0
        if target <= 0:
            visible, target = False, 0
        host.setMaximumHeight(target)
        host.setVisible(visible)
        self._refresh_nav_height()

    def _refresh_group_visibility(self) -> None:
        """按「当前页 + 该页是否展开 + 非图标轨」刷新二级菜单与箭头状态。"""
        opened = bool(self._groups_open.get(self._current_page, False))
        show = opened and not self._rail
        for key, host in self._group_hosts.items():
            self._set_group_visible(key, show and key == self._current_page)
        for key, btn in self._nav_buttons.items():
            btn.set_arrow_open(key == self._current_page and show)
        nav_layout = self._nav_host.layout()
        if nav_layout is not None:
            nav_layout.activate()
        self._refresh_nav_height()

    def _refresh_nav_height(self) -> None:
        """按当前展开内容更新导航最小高度，避免出现滚动条或裁切。"""
        host = getattr(self, "_nav_host", None)
        scroll = getattr(self, "_scroll", None)
        if host is None or scroll is None:
            return
        layout = host.layout()
        need = 0
        count = 0
        if layout is not None:
            for index in range(layout.count()):
                item = layout.itemAt(index)
                widget = item.widget() if item is not None else None
                if widget is None or widget.isHidden():
                    continue
                if isinstance(widget, _AccordionHost):
                    need += widget.maximumHeight()
                else:
                    need += max(widget.height(), widget.sizeHint().height())
                count += 1
            if count > 1:
                need += layout.spacing() * (count - 1)
        if scroll.minimumHeight() != need:
            scroll.setMinimumHeight(need)
            # 导航内容变高后按可用高度重新决定品牌块是否显示，避免内部重叠
            self._fit_nav()
            # 通知主窗口按新的最小高度重新适配（否则展开二级菜单时窗口不够高）
            self.layout_needed.emit()

    # ---- 自适应：矮窗口下压缩导航项，保证四个主模块一眼看全 ----
    def showEvent(self, event):
        super().showEvent(event)
        self._fit_nav()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit_nav()
        QTimer.singleShot(0, lambda: self._sync_pill(False))

    def _fit_nav(self) -> None:
        """品牌区显示规则保持统一：宽栏始终完整显示软件名，不随二级菜单开合变化。

        图标轨（文字已隐藏）下没有空间放品牌，才整体收起。
        """
        if not self._nav_buttons:
            return
        wide = not self._rail
        self._brand.setVisible(wide)
        self._brand_text.setVisible(wide)
        self.brand_sub.setVisible(wide)

    # ---- 绘制 ----
    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        paint_glass(painter, rect, 16.0, strong=True)

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == event.Type.PaletteChange:
            self.refresh_theme()

    # ---- 主题 ----
    def refresh_theme(self) -> None:
        for btn in self._nav_buttons.values():
            btn.refresh_theme()
        for btn in getattr(self, "_quick_buttons", []):
            btn.update()
        for btn in getattr(self, "_sub_buttons", {}).values():
            btn.update()
        pill = getattr(self, "_pill", None)
        if pill is not None:
            pill.update()
        self.update()

    # ---- 抽屉 ----
    def set_rail(self, rail: bool) -> None:
        rail = bool(rail)
        if rail == self._rail:
            return
        menu = getattr(self, "_rail_menu", None)
        if menu is not None:
            menu.hide()
        self._rail = rail
        for btn in self._nav_buttons.values():
            btn.set_compact(rail)
        for qb in getattr(self, "_quick_buttons", []):
            qb.set_compact(rail)
        if getattr(self, "_quick_host", None) is not None:
            self._quick_host.updateGeometry()
        self._brand.setVisible(not rail)
        self._brand_text.setVisible(not rail)
        self.rail_btn.setText("⏵" if rail else "⏴")
        self.rail_btn.setToolTip("展开导航" if rail else "收起为图标导航")
        self._refresh_group_visibility()
        self._width_anim.stop()
        self._width_anim.setStartValue(self.width())
        self._width_anim.setEndValue(self.RAIL if rail else self.WIDE)
        self._width_anim.start()
        self._fit_nav()
        self._refresh_nav_height()
        self._sync_pill(False)

    def _on_width_value(self, value) -> None:
        width = int(value)
        self.setMinimumWidth(width)
        self.setMaximumWidth(width)
        self._sync_pill(False)

    def is_rail(self) -> bool:
        return self._rail

    # ---- 滑动高亮 ----
    def _sync_pill(self, animated: bool) -> None:
        """把选中背景块移动到当前导航项（切换页面时滑过去）。"""
        pill = getattr(self, "_pill", None)
        if pill is None:
            return
        btn = self._nav_buttons.get(self._current_page)
        if btn is None:
            pill.hide()
            return
        target = btn.geometry().adjusted(2, 2, -2, -2)
        pill.show()
        pill.lower()
        anim = self._pill_anim
        start = pill.geometry()
        if animated and start.width() > 10 and start != target:
            anim.stop()
            anim.setStartValue(start)
            anim.setEndValue(target)
            anim.start()
        else:
            anim.stop()
            pill.setGeometry(target)

    def _set_page(self, key: str, animate: bool = True,
                  open_groups: Optional[bool] = None) -> None:
        menu = getattr(self, "_rail_menu", None)
        if menu is not None:
            menu.hide()
        self._current_page = key
        if open_groups is not None:
            self._groups_open[key] = bool(open_groups)
        for k, btn in self._nav_buttons.items():
            btn.set_active(k == key)
        self._refresh_group_visibility()
        self.set_active_group(key, self._group_active.get(key, ""))
        self._sync_pill(animate)

    # ---- 导航交互 ----
    def _on_nav_click(self, key: str) -> None:
        # 图标轨（文字已隐藏）：点击图标切页后弹出二级菜单浮层，
        # 这样收起状态下也能选到分组，同时不把侧栏强行撑开。
        if self._rail:
            if key != self._current_page:
                self._set_page(key, animate=True)
                self.page_selected.emit(key)
            self._show_rail_group_menu(key)
            return
        if key == self._current_page:
            # 点当前一级菜单只保持高亮，不自动展开二级菜单
            return
        # 切换一级菜单：只做高亮 + 背景滑动，二级菜单交给右侧箭头控制
        self._set_page(key, animate=True)
        self.page_selected.emit(key)

    def _show_rail_group_menu(self, key: str) -> None:
        """图标轨下点击一级菜单：在图标右侧弹出该页的二级菜单。"""
        subs = [(gk, sub) for (pk, gk), sub in self._sub_buttons.items()
                if pk == key]
        if not subs:
            return
        menu = getattr(self, "_rail_menu", None)
        if menu is None:
            menu = QMenu(self)
            self._rail_menu = menu
        menu.clear()
        active = self._group_active.get(key, "")
        for group_key, sub in subs:
            action = menu.addAction(f"{sub._icon}  {sub._title}")
            action.setCheckable(True)
            action.setChecked(group_key == active)
            action.triggered.connect(
                lambda _checked=False, pk=key, gk=group_key:
                self._on_rail_group_pick(pk, gk))
        btn = self._nav_buttons.get(key)
        if btn is None:
            return
        menu.popup(btn.mapToGlobal(QPoint(btn.width() + 4, 0)))

    def _on_rail_group_pick(self, page_key: str, group_key: str) -> None:
        self.set_active_group(page_key, group_key)
        self.group_selected.emit(page_key, group_key)

    def _on_arrow_click(self, key: str) -> None:
        """右侧小箭头：展开 / 收起该页二级菜单（切到该页时同时切页）。"""
        if key != self._current_page:
            self._set_page(key, animate=True, open_groups=True)
            self.page_selected.emit(key)
            return
        self._groups_open[key] = not self._groups_open.get(key, False)
        self._refresh_group_visibility()
        self._sync_pill(False)

    # ---- 供 MainWindow 调用 ----
    def select_page(self, key: str) -> None:
        """程序切换页面：只高亮导航项（不重复发 page_selected）。"""
        if key not in self._nav_buttons:
            return
        self._set_page(key, animate=True)

    def active_page(self) -> str:
        return self._current_page


# ---------------------------------------------------------------------------
# 内置简易浏览器（可选：需要安装 PyQt6-WebEngine）
# ---------------------------------------------------------------------------
_WEBENGINE_READY: Optional[bool] = None
_WEBENGINE_INSTALLED: Optional[bool] = None


def webengine_installed() -> bool:
    """轻量探测：只查 PyQt6-WebEngine 是否装了，不加载 Chromium 内核。

    用于界面提示文案：启动时若真去 import QtWebEngineWidgets，会白白加载
    几十 MB 的 Chromium 动态库，拖慢冷启动；这里只查包目录是否存在。
    """
    global _WEBENGINE_INSTALLED
    if _WEBENGINE_INSTALLED is None:
        try:
            _WEBENGINE_INSTALLED = (
                importlib.util.find_spec("PyQt6.QtWebEngineWidgets") is not None)
        except Exception:
            _WEBENGINE_INSTALLED = False
    return _WEBENGINE_INSTALLED


def webengine_available() -> bool:
    """是否可以使用 Qt WebEngine 内核（PyQt6-WebEngine 已安装）。

    结果缓存一次；offscreen 测试环境直接视为不可用，避免加载浏览器内核。
    注意：调用方须在创建 QApplication 前设置 AA_ShareOpenGLContexts，
    否则 QtWebEngineWidgets 的延迟导入会抛 ImportError。
    """
    global _WEBENGINE_READY
    if _WEBENGINE_READY is not None:
        return _WEBENGINE_READY
    if os.environ.get("QT_QPA_PLATFORM", "").lower() == "offscreen":
        _WEBENGINE_READY = False
        return False
    try:
        from PyQt6.QtWebEngineWidgets import QWebEngineView  # noqa: F401
        from PyQt6.QtWebEngineCore import QWebEngineProfile  # noqa: F401
        _WEBENGINE_READY = True
    except Exception:
        _WEBENGINE_READY = False
    return _WEBENGINE_READY


_BROWSER_PROFILE: Optional[Any] = None


def browser_profile():
    """内置浏览器的持久化配置（Cookie / 缓存写入 LOCALAPPDATA）。

    Qt 的默认配置是「无痕」的：Cookie 不落盘，微博、知乎这类站点会把内嵌
    窗口当成访客或直接防盗链，表现为 "Sina Visitor System" 或加载失败。
    这里改用持久化配置 + 常规 Chrome UA，登录/验证一次后可长期复用。
    """
    global _BROWSER_PROFILE
    if _BROWSER_PROFILE is not None:
        return _BROWSER_PROFILE
    try:
        from PyQt6.QtWebEngineCore import QWebEngineProfile
    except Exception:
        return None
    local = os.environ.get("LOCALAPPDATA")
    base = (Path(local) / "ExcelSendWx" if local
            else Path(tempfile.gettempdir()) / "ExcelSendWx")
    try:
        base.mkdir(parents=True, exist_ok=True)
    except OSError:
        return None
    profile = QWebEngineProfile("wxauto-browser", QApplication.instance())
    try:
        profile.setPersistentStoragePath(str(base / "browser"))
        profile.setCachePath(str(base / "browser" / "cache"))
        profile.setPersistentCookiesPolicy(
            QWebEngineProfile.PersistentCookiesPolicy.ForcePersistentCookies)
        profile.setHttpUserAgent(
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36")
    except Exception:
        pass  # 配置失败时退回 Qt 默认行为，不影响浏览器可用性
    _BROWSER_PROFILE = profile
    return profile


class StandbyBrowser(QWidget):
    """待机画面里的内置浏览器（嵌在待机右侧，不弹新窗口）。

    由 StandbyView 覆盖在滚动区上：点新闻标题时从右侧滑入，
    点「← 待机」再滑出，回到时钟 / 天气视图；主窗口随之放大 / 收回。
    """

    back_requested = pyqtSignal()

    def __init__(self, parent: QWidget):
        super().__init__(parent)
        self.setObjectName("StandbyBrowser")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.view = None
        self._home_url = ""
        self._last_url = ""

        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)

        bar = QHBoxLayout()
        bar.setSpacing(6)
        self.back_btn = self._nav_btn("← 待机", "返回待机画面（Esc）")
        self.back_btn.setObjectName("BrowserBackBtn")
        self.hist_back_btn = self._nav_btn("◀", "后退")
        self.hist_forward_btn = self._nav_btn("▶", "前进")
        self.reload_btn = self._nav_btn("⟳", "刷新当前页面")
        self.home_btn = self._nav_btn("🏠", "回到新闻首页")
        self.address = QLineEdit(self)
        self.address.setObjectName("BrowserAddress")
        self.address.setReadOnly(True)
        self.edge_btn = self._nav_btn("在 Edge 打开", "用系统默认浏览器打开当前页")
        for btn in (self.back_btn, self.hist_back_btn, self.hist_forward_btn,
                    self.reload_btn, self.home_btn):
            bar.addWidget(btn)
        bar.addWidget(self.address, 1)
        bar.addWidget(self.edge_btn)
        layout.addLayout(bar)

        self._view_holder = QWidget(self)
        holder_layout = QVBoxLayout(self._view_holder)
        holder_layout.setContentsMargins(0, 0, 0, 0)
        holder_layout.setSpacing(0)
        layout.addWidget(self._view_holder, 1)

        self.back_btn.clicked.connect(self.back_requested)
        self.hist_back_btn.clicked.connect(self._go_back)
        self.hist_forward_btn.clicked.connect(self._go_forward)
        self.reload_btn.clicked.connect(self._reload)
        self.home_btn.clicked.connect(self._go_home)
        self.edge_btn.clicked.connect(self._open_external)
        self._update_nav()

    def _nav_btn(self, text: str, tip: str) -> QPushButton:
        btn = QPushButton(text, self)
        btn.setObjectName("BrowserBtn")
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.setToolTip(tip)
        btn.setMinimumHeight(26)
        return btn

    # ---- 视图（懒创建，之后复用；返回待机也不销毁，再点开是同一个页面）----
    def ensure_view(self) -> bool:
        """创建 Chromium 视图；内核不可用时返回 False（调用方回退 Edge）。"""
        if self.view is not None:
            return True
        try:
            from PyQt6.QtWebEngineWidgets import QWebEngineView
            from PyQt6.QtWebEngineCore import QWebEnginePage
        except Exception:
            return False

        class _BrowserView(QWebEngineView):
            def createWindow(self, _window_type):
                # 新闻站站内链接常要求“新窗口”，这里复用当前视图，避免点了没反应
                return self

        view = _BrowserView(self._view_holder)
        profile = browser_profile()
        if profile is not None:
            try:
                view.setPage(QWebEnginePage(profile, view))
            except Exception:
                pass
        view.urlChanged.connect(self._on_url_changed)
        view.loadFinished.connect(self._on_load_finished)
        self._view_holder.layout().addWidget(view)
        self.view = view
        self._update_nav()
        return True

    def open_url(self, url: str = "", home_url: str = "") -> bool:
        """加载指定页面（url 为空时退回新闻首页 / 上次页面）。"""
        if home_url:
            self._home_url = home_url
        if not self.ensure_view():
            return False
        target = str(url or "").strip()
        if target:
            self.view.setUrl(QUrl(target))
        elif self._home_url:
            self.view.setUrl(QUrl(self._home_url))
        elif self._last_url:
            self.view.setUrl(QUrl(self._last_url))
        self._update_nav()
        return True

    def stop_page(self) -> None:
        """滑出后停止加载，避免在后台白白占用网络 / CPU。"""
        if self.view is not None:
            try:
                self.view.stop()
            except Exception:
                pass

    def _go_back(self) -> None:
        if self.view is not None:
            self.view.back()

    def _go_forward(self) -> None:
        if self.view is not None:
            self.view.forward()

    def _reload(self) -> None:
        if self.view is not None:
            self.view.reload()

    def _go_home(self) -> None:
        if self.view is not None and self._home_url:
            self.view.setUrl(QUrl(self._home_url))
        self._update_nav()

    def _open_external(self) -> None:
        url = self.view.url().toString() if self.view is not None else ""
        if url:
            QDesktopServices.openUrl(QUrl(url))

    def _on_url_changed(self, url: QUrl) -> None:
        text = url.toString()
        self._last_url = text
        self.address.setText(text)
        self.address.setCursorPosition(0)
        self._update_nav()

    def _update_nav(self) -> None:
        history = self.view.history() if self.view is not None else None
        can_back = history.canGoBack() if history is not None else False
        can_forward = history.canGoForward() if history is not None else False
        self.hist_back_btn.setEnabled(can_back)
        self.hist_forward_btn.setEnabled(can_forward)
        self.reload_btn.setEnabled(self.view is not None)
        self.home_btn.setEnabled(self.view is not None and bool(self._home_url))
        self.edge_btn.setEnabled(self.view is not None)

    def _on_load_finished(self, ok: bool) -> None:
        """加载失败时给出退路提示（很多新闻站会拦内嵌浏览器）。"""
        if ok:
            self.address.setToolTip("")
            return
        self.address.setToolTip(
            "该页面可能限制了内嵌浏览：可点「⟳」重试，"
            "或点「在 Edge 打开」用系统浏览器查看")

    def keyPressEvent(self, event):
        if event.key() == Qt.Key.Key_Escape:
            self.back_requested.emit()
            event.accept()
            return
        super().keyPressEvent(event)


# ---------------------------------------------------------------------------
# 待机画面（取代原来的“精简模式”：收起导航 + 右侧只留一块优雅的待机区）
# ---------------------------------------------------------------------------
class StandbyView(QWidget):
    """待机画面：大时钟 + 多城市天气预报轮询 + 新闻热点。

    天气直接复用定时任务里的和风天气模块（api_key / base_url 来自 weather.json），
    城市列表单独存放（standby_cities），可手动切换 / 轮询 / 刷新；
    热点复用 news_fetcher，支持知乎 / 头条 / B站 / 微博四源切换。

    条目点击默认在「内置浏览器」里打开（需安装 PyQt6-WebEngine）；
    如果没装 WebEngine，则自动回退到系统默认浏览器（Edge），
    保证不安装额外内核也照样能用。
    """

    weather_ready = pyqtSignal(dict)
    weather_error = pyqtSignal(str)
    # 一批城市全部拉取完成（含失败），用于解除 busy 锁
    weather_batch_done = pyqtSignal()
    # 平台 key + 条目列表：异步返回时校验平台，避免切换来源后旧结果覆盖新内容
    news_ready = pyqtSignal(str, list)
    # 待机内容高度变化（新闻加载完成）：主窗口据此再自适应一次窗口大小
    content_updated = pyqtSignal()
    # 待机页内置浏览器打开（True）/ 返回待机（False）：主窗口据此放大 / 收回窗口
    browser_open_changed = pyqtSignal(bool)

    _TIPS = (
        "后台任务与监控持续运行中，随时点左侧图标返回编辑区",
        "发送进度与运行日志一直在下方实时刷新",
        "数据表更新后可直接回到「数据发送」重新执行",
        "定时任务与轮询监控在后台默默值守",
    )
    _WEATHER_ICONS = (
        ("雷", "⛈"), ("雪", "❄"), ("雾", "🌫"), ("霾", "🌫"),
        ("雨", "🌧"), ("阴", "☁"), ("多云", "⛅"), ("晴", "☀"),
    )
    # 多城市轮询间隔：切换过快要一直盯着看，放宽到 20 秒
    _CITY_ROTATE_MS = 20000
    # 各新闻源的首页（内置浏览器「🏠」按钮与「🌐 打开新闻页」都指向这里）
    _NEWS_HOME = {
        "zhihu": "https://www.zhihu.com/hot",
        "toutiao": "https://www.toutiao.com/",
        "bilibili": "https://www.bilibili.com/v/popular/all",
        "weibo": "https://s.weibo.com/top/summary",
    }

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("StandbyView")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, False)
        self._phase = 0.0
        self._cities: List[str] = []
        self._city_index = 0
        self._weather: Dict = {}
        self._weather_cache: Dict[str, Dict] = {}
        self._news_items: List[Dict] = []
        self._news_platform = news_fetcher.load_standby_platform()
        self._refresh_minutes = weather_fetcher.load_standby_refresh_minutes()
        self._weather_busy = False
        self._news_busy = False
        # 上次真实取数时间：进待机时只在数据过期时才后台刷新，
        # 避免每次切到待机画面都重新请求天气/热点
        self._weather_updated_at = 0.0
        self._news_updated_at = 0.0
        # 内置浏览器内嵌面板（懒创建、复用同一个实例；返回待机也不销毁）
        self._inline_browser: Optional[StandbyBrowser] = None
        self._browser_anim: Optional[QPropertyAnimation] = None
        self._browser_open = False
        # 滑入动画结束后再加载的页面（首次创建 Chromium 视图较慢，放到动画之后）
        self._pending_browser_load: Optional[Tuple[str, str]] = None
        # 手动刷新 / 后台定时刷新时是否忽略天气模块 10 分钟内存缓存
        self._force_refresh = False
        # 天气文字淡入淡出：切换城市 / 数据到达时不再“硬跳”
        self._weather_opacity = 1.0
        self._weather_fade: Optional[QVariantAnimation] = None

        self._phase_anim = QVariantAnimation(self)
        self._phase_anim.setStartValue(0.0)
        self._phase_anim.setEndValue(1.0)
        self._phase_anim.setDuration(18000)
        self._phase_anim.setLoopCount(-1)
        self._phase_anim.setEasingCurve(QEasingCurve.Type.Linear)
        self._phase_anim.valueChanged.connect(self._on_phase)

        self._tick = QTimer(self)
        self._tick.setInterval(1000)
        self._tick.timeout.connect(self._update_text)

        # 多城市轮询：每 20 秒切下一个城市（只切显示，不重复请求）；
        # 后台天气真实刷新走独立定时器（默认 2 小时，可在待机页修改）
        self._rotate_timer = QTimer(self)
        self._rotate_timer.setInterval(self._CITY_ROTATE_MS)
        self._rotate_timer.timeout.connect(self._on_rotate_tick)
        self._refresh_timer = QTimer(self)
        self._refresh_timer.setInterval(self._refresh_minutes * 60 * 1000)
        self._refresh_timer.timeout.connect(self._on_refresh_tick)

        self.weather_ready.connect(self._apply_weather)
        self.weather_error.connect(self._apply_weather_error)
        self.weather_batch_done.connect(self._on_weather_batch_done)
        self.news_ready.connect(self._apply_news)

        # 待机内容放进滚动区：窗口被缩得很小时也能滚动查看，而不是被裁掉
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        scroll = QScrollArea(self)
        scroll.setObjectName("StandbyScroll")
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        scroll.viewport().setAutoFillBackground(False)
        outer.addWidget(scroll)
        self._scroll_widget = scroll

        content = QWidget()
        content.setObjectName("StandbyContent")
        scroll.setWidget(content)
        self._content = content
        layout = QVBoxLayout(content)
        layout.setContentsMargins(20, 14, 20, 14)
        layout.setSpacing(4)
        layout.addStretch(1)

        self.icon_label = QLabel("🌤", content)
        self.icon_label.setObjectName("StandbyIcon")
        self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.icon_label)

        self.clock_label = QLabel("--:--", content)
        self.clock_label.setObjectName("StandbyClock")
        self.clock_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.clock_label)

        self.date_label = QLabel("", content)
        self.date_label.setObjectName("StandbyDate")
        self.date_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.date_label)

        self.weather_main_label = QLabel("🌤 天气加载中…", content)
        self.weather_main_label.setObjectName("StandbyWeather")
        self.weather_main_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.weather_main_label.setWordWrap(True)
        layout.addWidget(self.weather_main_label)

        self.weather_detail_label = QLabel("", content)
        self.weather_detail_label.setObjectName("StandbyWeatherSub")
        self.weather_detail_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.weather_detail_label.setWordWrap(True)
        layout.addWidget(self.weather_detail_label)

        # 淡入淡出效果：切换城市时先淡出旧城市，再淡入新城市，避免文字硬跳
        self._weather_effect_main = QGraphicsOpacityEffect(self.weather_main_label)
        self._weather_effect_main.setOpacity(1.0)
        self.weather_main_label.setGraphicsEffect(self._weather_effect_main)
        self._weather_effect_detail = QGraphicsOpacityEffect(self.weather_detail_label)
        self._weather_effect_detail.setOpacity(1.0)
        self.weather_detail_label.setGraphicsEffect(self._weather_effect_detail)
        self._weather_fade = QVariantAnimation(self)
        self._weather_fade.setDuration(130)
        self._weather_fade.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._weather_fade.valueChanged.connect(self._on_weather_opacity)

        self.news_title_label = QLabel(
            f"📰 今日{news_fetcher.platform_label(self._news_platform)}"
            f" · {self._open_hint()}", content)
        self.news_title_label.setObjectName("StandbySection")
        self.news_title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.news_title_label)

        self.news_label = QLabel("热点加载中…", content)
        self.news_label.setObjectName("StandbyNews")
        self.news_label.setTextFormat(Qt.TextFormat.RichText)
        self.news_label.setOpenExternalLinks(False)  # 交给内置浏览器 / Edge 处理
        self.news_label.linkActivated.connect(self._open_link)
        self.news_label.setWordWrap(True)
        self.news_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.news_label)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)
        btn_row.addStretch(1)
        self.next_city_btn = self._action_btn("⏭ 下一城市", "切换到下一个城市")
        self.refresh_btn = self._action_btn("↻ 刷新", "立即刷新天气与热点")
        self.city_btn = self._action_btn("📍 城市", "设置待机轮询显示的城市（1~8 个）")
        self.news_btn = self._action_btn("📰 来源", "切换新闻来源 / 立即刷新热点")
        self.interval_btn = self._action_btn(
            self._interval_text(self._refresh_minutes),
            "设置后台自动更新天气的间隔（默认 2 小时）")
        for btn in (self.next_city_btn, self.refresh_btn,
                    self.city_btn, self.interval_btn, self.news_btn):
            btn_row.addWidget(btn)
        btn_row.addStretch(1)
        layout.addLayout(btn_row)
        self.next_city_btn.clicked.connect(self._rotate_to_next)
        self.refresh_btn.clicked.connect(self._refresh_all)
        self.city_btn.clicked.connect(self._edit_cities)
        self._build_interval_menu()
        self._build_news_menu()

        self.tip_label = QLabel(self._TIPS[0], content)
        self.tip_label.setObjectName("StandbyTip")
        self.tip_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.tip_label.setWordWrap(True)
        layout.addWidget(self.tip_label)

        layout.addStretch(1)
        self._update_text()
        self._sync_city_ui()

    def _action_btn(self, text: str, tip: str) -> QPushButton:
        btn = QPushButton(text)
        btn.setObjectName("StandbyAction")
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.setToolTip(tip)
        btn.setMinimumHeight(24)
        return btn

    # ---- 尺寸提示（主窗口进入待机时按内容自适应窗口大小）----
    def content_widget(self) -> QWidget:
        """滚动区里真正承载待机内容的控件。"""
        return self._content

    def scroll_area(self) -> QScrollArea:
        return self._scroll_widget

    def preferred_height(self, width: int) -> int:
        """在给定内容宽度下，待机画面不被裁切所需的高度（含内边距）。"""
        w = max(320, int(width))
        layout = self._content.layout()
        if layout is not None and layout.hasHeightForWidth():
            h = int(layout.heightForWidth(w))
            if h > 0:
                return h
        return int(self._content.sizeHint().height())

    # ---- 待机页设置菜单：新闻来源 / 后台更新间隔 ----
    @staticmethod
    def _interval_text(minutes: int) -> str:
        if minutes >= 60 and minutes % 60 == 0:
            return f"⏱ {minutes // 60}小时"
        return f"⏱ {minutes}分钟"

    @staticmethod
    def _interval_plain(minutes: int) -> str:
        if minutes >= 60 and minutes % 60 == 0:
            return f"{minutes // 60} 小时"
        return f"{minutes} 分钟"

    def _build_interval_menu(self) -> None:
        """后台天气刷新间隔菜单：30 分钟 / 1 小时 / 2 小时 / 3 小时 / 6 小时。"""
        menu = QMenu(self.interval_btn)
        group = QActionGroup(menu)
        group.setExclusive(True)
        for minutes in weather_fetcher.STANDBY_REFRESH_OPTIONS:
            act = menu.addAction(self._interval_text(minutes).replace("⏱ ", ""))
            act.setCheckable(True)
            act.setChecked(minutes == self._refresh_minutes)
            act.triggered.connect(
                lambda _checked=False, m=minutes: self._set_refresh_minutes(m))
            group.addAction(act)
        self.interval_btn.setMenu(menu)

    def _set_refresh_minutes(self, minutes: int) -> None:
        try:
            self._refresh_minutes = weather_fetcher.save_standby_refresh_minutes(minutes)
        except Exception:
            self._refresh_minutes = minutes
        self._refresh_timer.setInterval(self._refresh_minutes * 60 * 1000)
        if self.isVisible():
            self._refresh_timer.start()
        self.interval_btn.setText(self._interval_text(self._refresh_minutes))
        self.interval_btn.setToolTip(
            f"后台每 {self._refresh_minutes} 分钟自动刷新天气；切换城市不会触发请求")
        self._render_weather(animated=False)

    def _build_news_menu(self) -> None:
        """新闻来源菜单：切换平台 + 立即刷新热点。"""
        menu = QMenu(self.news_btn)
        group = QActionGroup(menu)
        group.setExclusive(True)
        self._news_actions: Dict[str, QAction] = {}
        for key in ("zhihu", "toutiao", "bilibili", "weibo"):
            act = menu.addAction(news_fetcher.platform_label(key))
            act.setCheckable(True)
            act.setChecked(key == self._news_platform)
            act.triggered.connect(
                lambda _checked=False, k=key: self._set_news_platform(k))
            group.addAction(act)
            self._news_actions[key] = act
        menu.addSeparator()
        browse_act = menu.addAction("🌐 打开新闻页")
        browse_act.triggered.connect(self._open_news_page)
        refresh_act = menu.addAction("↻ 立即刷新热点")
        refresh_act.triggered.connect(self._refresh_news)
        self.news_btn.setMenu(menu)
        self.news_btn.setToolTip(
            f"当前新闻来源：{news_fetcher.platform_label(self._news_platform)}"
            "（点击可切换知乎 / 头条 / B站 / 微博）")

    def _set_news_platform(self, platform: str) -> None:
        platform = news_fetcher.save_standby_platform(platform)
        self._news_platform = platform
        if getattr(self, "_news_actions", None):
            act = self._news_actions.get(platform)
            if act is not None:
                act.setChecked(True)
        label = news_fetcher.platform_label(platform)
        self.news_title_label.setText(f"📰 今日{label} · {self._open_hint()}")
        self.news_btn.setToolTip(
            f"当前新闻来源：{label}（点击可切换知乎 / 头条 / B站 / 微博）")
        self.news_label.setText(f"{label}加载中…")
        self._fetch_news_async(force=True)

    # ---- 生命周期 ----
    def showEvent(self, event):
        super().showEvent(event)
        self._update_text()
        self._tick.start()
        self._phase_anim.start()
        self._rotate_timer.start()
        self._refresh_timer.start()
        self.refresh_now()

    def hideEvent(self, event):
        self._tick.stop()
        self._phase_anim.stop()
        self._rotate_timer.stop()
        self._refresh_timer.stop()
        if self._weather_fade is not None:
            self._weather_fade.stop()
        self._apply_weather_opacity(1.0)
        super().hideEvent(event)

    def _on_phase(self, value) -> None:
        self._phase = float(value)
        self.update()

    def _update_text(self) -> None:
        now = datetime.datetime.now()
        weekdays = "一二三四五六日"
        self.clock_label.setText(now.strftime("%H:%M:%S"))
        self.date_label.setText(
            f"{now.year} 年 {now.month} 月 {now.day} 日　星期{weekdays[now.weekday()]}")
        self.tip_label.setText(self._greeting(now.hour) + "。" + self._TIPS[now.minute % len(self._TIPS)])

    @staticmethod
    def _greeting(hour: int) -> str:
        if hour < 5:
            return "夜深了，程序还在替你值守"
        if hour < 9:
            return "早上好，新的一天从整理数据开始"
        if hour < 12:
            return "上午好，发送任务已经就绪"
        if hour < 14:
            return "中午好，记得稍作休息"
        if hour < 18:
            return "下午好，表格与消息都在有序流转"
        if hour < 23:
            return "晚上好，今天的任务正在收尾"
        return "夜深了，程序还在替你值守"

    # ---- 城市列表 / 手动操作 ----
    def _current_city(self) -> str:
        if not self._cities:
            return ""
        index = max(0, min(self._city_index, len(self._cities) - 1))
        return self._cities[index]

    def _sync_city_ui(self) -> None:
        city = self._current_city()
        if len(self._cities) > 1:
            self.city_btn.setText(
                f"📍 {city} {self._city_index + 1}/{len(self._cities)}")
        elif city:
            self.city_btn.setText(f"📍 {city}")
        else:
            self.city_btn.setText("📍 城市")
        self.city_btn.setToolTip(
            "当前轮询城市：" + ("、".join(self._cities) if self._cities else "未设置")
            + "\n点击可修改（逗号或换行分隔，最多 8 个）")
        self.next_city_btn.setEnabled(len(self._cities) > 1)

    def _reload_cities(self) -> None:
        self._cities = weather_fetcher.load_standby_cities()
        if self._cities:
            self._city_index %= len(self._cities)
        else:
            self._city_index = 0
        self._sync_city_ui()

    def _show_city(self, index: int) -> None:
        """切换到指定城市：优先用本地缓存，无缓存才补拉这一个城市。"""
        if not self._cities:
            return
        self._city_index = index % len(self._cities)
        self._sync_city_ui()
        city = self._current_city()
        cached = self._weather_cache.get(city)
        if cached:
            self._weather = cached
            self._render_weather(animated=True)
            return
        self._fetch_weather_async(city=city)

    def _rotate_to_next(self) -> None:
        if not self._cities:
            self._edit_cities()
            return
        self._show_city(self._city_index + 1)

    def _on_rotate_tick(self) -> None:
        # 只切换显示的城市，不发起网络请求（请求由后台刷新定时器负责）
        if len(self._cities) > 1:
            self._show_city(self._city_index + 1)

    def _edit_cities(self) -> None:
        current = "，".join(self._cities)
        text, ok = QInputDialog.getText(
            self, "待机多城市天气",
            "输入要轮询显示的城市（逗号或换行分隔，最多 8 个）：",
            text=current)
        if not ok:
            return
        parts = [p.strip() for p in re.split(r"[，,、;；\s]+", text or "") if p.strip()]
        try:
            self._cities = weather_fetcher.save_standby_cities(parts)
        except Exception:
            self._cities = weather_fetcher.load_standby_cities()
        self._city_index = 0
        self._weather_cache.clear()
        self._sync_city_ui()
        self._fetch_weather_async(prefetch_all=True)

    def _refresh_all(self, force: bool = True) -> None:
        self._reload_cities()
        self._fetch_weather_async(prefetch_all=True, force=force)
        self._fetch_news_async(force=True)

    def _on_refresh_tick(self) -> None:
        """后台定时刷新：一次性更新所有城市缓存与新闻，不打扰当前画面。"""
        self._refresh_all(force=True)

    def _refresh_news(self) -> None:
        self._fetch_news_async(force=True)

    # ---- 后台拉取（不阻塞 UI）----
    @staticmethod
    def _net_allowed() -> bool:
        if os.environ.get("QT_QPA_PLATFORM", "").lower() == "offscreen":
            return False
        return os.environ.get("WXUI_NO_NETWORK", "") != "1"

    def _fetch_weather_async(self, city: str = "", force: bool = False,
                             prefetch_all: bool = False) -> None:
        """后台拉取天气；prefetch_all 时把所有轮询城市一次性拉完。

        说明：城市轮换只切显示，不请求网络；只有首次无缓存、手动刷新
        和后台定时刷新（默认 2 小时）才会真正发起请求。
        """
        city = city or self._current_city()
        if not city:
            self._animate_weather_text(
                "🌤 未设置待机城市",
                "点下方「📍 城市」添加 1~8 个城市，即可自动轮询显示天气预报")
            return
        cfg = weather_fetcher.load_weather_config()
        api_key = str(cfg.get("api_key") or "").strip()
        base_url = str(cfg.get("base_url") or "")
        if not api_key:
            self._animate_weather_text(
                f"🌤 {city}　天气未启用",
                "和风天气 API Key 未配置：在「定时发送 → 天气设置」里填写后即可显示")
            return
        if not self._net_allowed():
            self._animate_weather_text(f"🌤 {city}", "离线环境：天气请求已跳过")
            return
        if self._weather_busy:
            return
        self._weather_busy = True
        cities = list(self._cities) if (prefetch_all and self._cities) else [city]
        if not prefetch_all:
            self._animate_weather_text(
                f"🌤 {city}　天气加载中…", "正在获取实时天气与今日预报…")
        threading.Thread(target=self._weather_worker,
                         args=(cities, api_key, base_url, force),
                         daemon=True).start()

    def _weather_worker(self, cities: List[str], api_key: str,
                        base_url: str, force: bool) -> None:
        try:
            for city in cities:
                try:
                    data = weather_fetcher.fetch_weather(
                        city, base_url, api_key, force=force)
                except Exception:
                    data = None
                if data:
                    self.weather_ready.emit(data)
                else:
                    self.weather_error.emit(city)
        finally:
            self.weather_batch_done.emit()

    def _on_weather_batch_done(self) -> None:
        self._weather_busy = False

    def _apply_weather(self, data) -> None:
        data = dict(data or {})
        city = str(data.get("city") or "")
        if city:
            self._weather_cache[city] = data
        self._weather_updated_at = time.time()
        if city != self._current_city():
            return  # 后台预取的其它城市：只入缓存，等轮换到它再显示
        self._weather = data
        self._render_weather(animated=True)

    def _apply_weather_error(self, city: str) -> None:
        if city != self._current_city():
            return
        self._animate_weather_text(
            f"🌤 {city}　天气获取失败",
            "请检查网络或和风天气 Key；点「↻ 刷新」可重试")

    # ---- 天气文字：淡入淡出 + 内容拼装 ----
    def _on_weather_opacity(self, value) -> None:
        self._apply_weather_opacity(float(value))

    def _apply_weather_opacity(self, opacity: float) -> None:
        self._weather_opacity = max(0.0, min(1.0, float(opacity)))
        self._weather_effect_main.setOpacity(self._weather_opacity)
        self._weather_effect_detail.setOpacity(self._weather_opacity)

    def _set_weather_texts(self, head: str, detail: str) -> None:
        self.weather_main_label.setText(head)
        self.weather_detail_label.setText(detail)

    def _fade_weather_to(self, target: float, duration: int,
                         on_finished=None) -> None:
        anim = self._weather_fade
        if anim is None:
            self._apply_weather_opacity(target)
            if on_finished is not None:
                on_finished()
            return
        anim.stop()
        try:
            anim.finished.disconnect()
        except (TypeError, RuntimeError):
            pass
        anim.setDuration(int(duration))
        anim.setStartValue(self._weather_opacity)
        anim.setEndValue(float(target))
        if on_finished is not None:
            anim.finished.connect(on_finished)
        anim.start()

    def _animate_weather_text(self, head: str, detail: str) -> None:
        """旧文字淡出 → 替换文字 → 新文字淡入（不可见时直接替换）。"""
        if not self.isVisible():
            self._set_weather_texts(head, detail)
            self._apply_weather_opacity(1.0)
            return

        def _swap() -> None:
            self._set_weather_texts(head, detail)
            self._fade_weather_to(1.0, 240)

        self._fade_weather_to(0.0, 140, _swap)

    def _render_weather(self, animated: bool = True) -> None:
        data = self._weather
        if not data:
            return
        head, detail = self._format_weather(data)
        if animated:
            self._animate_weather_text(head, detail)
        else:
            self._set_weather_texts(head, detail)
            self._apply_weather_opacity(1.0)

    def _format_weather(self, data: Dict) -> Tuple[str, str]:
        """把天气数据拼成「头部一行 + 详细多行」。"""
        city = str(data.get("city") or self._current_city())
        text = str(data.get("text") or "")
        temp = str(data.get("temp") or "")
        feels = str(data.get("feels_like") or "")
        icon = "🌤"
        for key, emoji in self._WEATHER_ICONS:
            if key in text:
                icon = emoji
                break
        head = f"{icon} {city}　{text}".strip()
        if temp:
            head += f"　{temp}°C"
        if feels:
            head += f"（体感 {feels}°C）"

        lines: List[str] = []
        max_t = str(data.get("max_temp") or "")
        min_t = str(data.get("min_temp") or "")
        day_t = str(data.get("day_text") or "")
        night_t = str(data.get("night_text") or "")
        if max_t or min_t:
            rng = f"今日 {min_t}~{max_t}°C"
            if day_t or night_t:
                rng += f" · 白天{day_t or '—'} / 夜间{night_t or '—'}"
            lines.append(rng)
        extras = []
        if data.get("wind"):
            extras.append(str(data.get("wind")))
        if data.get("humidity"):
            extras.append(f"湿度 {data.get('humidity')}%")
        if data.get("uv_index"):
            extras.append(f"紫外线 {data.get('uv_index')}")
        if extras:
            lines.append(" · ".join(extras))
        sun = []
        if data.get("sunrise"):
            sun.append(f"日出 {self._hm(data.get('sunrise'))}")
        if data.get("sunset"):
            sun.append(f"日落 {self._hm(data.get('sunset'))}")
        if sun:
            lines.append(" · ".join(sun))
        advice = str(data.get("advice") or "").strip()
        if advice:
            first = next((ln.strip("· ").strip() for ln in advice.splitlines()
                          if ln.strip()), "")
            if first:
                if len(first) > 34:
                    first = first[:34] + "…"
                lines.append(f"💡 {first}")
        updated = self._hm(data.get("update_time"))
        tail = f"更新 {updated}" if updated else ""
        meta = []
        if len(self._cities) > 1:
            meta.append(f"城市 {self._city_index + 1}/{len(self._cities)}")
        meta.append(f"后台每 {self._interval_plain(self._refresh_minutes)}刷新")
        if meta:
            tail += ("　·　" if tail else "") + "　·　".join(meta)
        if tail:
            lines.append(tail)
        return head, "\n".join(lines)

    @staticmethod
    def _hm(value) -> str:
        s = str(value or "")
        if "T" in s and len(s) >= 16:
            return s[11:16]
        return s

    def _fetch_news_async(self, force: bool = False) -> None:
        if not self._net_allowed() or self._news_busy:
            return
        self._news_busy = True
        # 已有内容时后台刷新不显示“加载中”，避免每次进待机都闪一下
        if not self._news_items:
            self.news_label.setText("热点加载中…")
        threading.Thread(target=self._news_worker,
                         args=(self._news_platform,), daemon=True).start()

    def _news_worker(self, platform: str) -> None:
        try:
            items = news_fetcher.fetch_top(platform, 6)
        except Exception:
            items = []
        self.news_ready.emit(platform, items or [])

    def _apply_news(self, platform: str, items) -> None:
        self._news_busy = False
        if platform != self._news_platform:
            return  # 切换来源后旧平台迟到的结果，丢弃
        self._news_items = list(items or [])[:6]
        self._news_updated_at = time.time()
        self._render_news()
        self.content_updated.emit()

    def _render_news(self) -> None:
        c = _colors()
        if not self._news_items:
            self.news_label.setText(
                f'<span style="color:{c["muted"]};">热点暂不可用，'
                '点「📰 来源」→「立即刷新热点」重试</span>')
            return
        rows: List[str] = []
        for item in self._news_items:
            title = html.escape(str(item.get("title") or ""))
            url = str(item.get("url") or "").strip()
            rank = item.get("rank") or 0
            if url:
                rows.append(
                    f'<div>{rank}. <a href="{html.escape(url, quote=True)}" '
                    f'style="color:{c["accent"]};text-decoration:none;">{title}</a></div>')
            else:
                rows.append(f"<div>{rank}. {title}</div>")
        self.news_label.setText("".join(rows))

    def _on_news_link(self, url: str) -> None:
        """兼容旧调用点：等价于 _open_link。"""
        self._open_link(url)

    # ---- 内置浏览器 ----
    @staticmethod
    def _open_hint() -> str:
        """标题提示：装了 WebEngine 就提示在待机页内打开，否则提示用 Edge。"""
        return ("点击标题在右侧打开" if webengine_installed()
                else "点击标题用 Edge 打开")

    def _news_home_url(self) -> str:
        return self._NEWS_HOME.get(self._news_platform, "")

    # ---- 内置浏览器（嵌在待机画面里滑入 / 滑出，不弹独立窗口）----
    def is_browser_open(self) -> bool:
        return bool(getattr(self, "_browser_open", False))

    def _browser_rect(self) -> QRect:
        """浏览器面板占用的区域：与待机滚动区完全重合。"""
        rect = self._scroll_widget.geometry()
        if rect.width() <= 0 or rect.height() <= 0:
            rect = self.rect()
        return rect

    def _ensure_inline_browser(self) -> StandbyBrowser:
        if self._inline_browser is None:
            self._inline_browser = StandbyBrowser(self)
            self._inline_browser.back_requested.connect(self.close_browser)
            self._inline_browser.hide()
        return self._inline_browser

    def _show_browser(self, url: str = "", home_url: str = "") -> None:
        """在待机画面右侧打开新闻页；没有 WebEngine 时回退到系统 Edge。"""
        home_url = home_url or self._news_home_url()
        if not webengine_installed():
            QDesktopServices.openUrl(QUrl(url or home_url))
            return
        panel = self._ensure_inline_browser()
        if self._browser_open:
            # 浏览器已经打开：只切换页面，不重复播放滑入动画
            panel.raise_()
            panel.setFocus()
            self._load_in_browser(panel, url, home_url)
            return
        # 先滑入再创建 Chromium 视图：首次打开要加载内核，放在动画之后不会卡住过渡
        self._pending_browser_load = (url, home_url)
        self._slide_browser(show=True)

    def _load_in_browser(self, panel: "StandbyBrowser",
                         url: str, home_url: str) -> None:
        """加载页面；内核不可用 / 加载异常时收起面板并回退到系统 Edge。"""
        if not self._browser_open:
            return
        try:
            if panel.open_url(url=url, home_url=home_url):
                return
        except Exception:
            pass
        self._pending_browser_load = None
        self.close_browser(animate=False)
        QDesktopServices.openUrl(QUrl(url or home_url))

    def close_browser(self, animate: bool = True) -> None:
        """收起内置浏览器，回到待机画面（Esc / 「← 待机」都会走到这里）。"""
        panel = self._inline_browser
        if panel is None or not self._browser_open:
            return
        self._pending_browser_load = None
        self._stop_browser_anim()
        if not animate:
            self._browser_open = False
            panel.hide()
            panel.stop_page()
            self.browser_open_changed.emit(False)
            return
        self._slide_browser(show=False)

    def _slide_browser(self, show: bool) -> None:
        """滑入 / 滑出过渡：面板从右侧边界滑进来，返回时再滑出去。"""
        panel = self._inline_browser
        if panel is None:
            return
        rect = self._browser_rect()
        panel.setGeometry(rect)
        if show:
            self._browser_open = True
            start = QPoint(rect.x() + rect.width(), rect.y())
            end = QPoint(rect.x(), rect.y())
        else:
            self._browser_open = False
            start = panel.pos()
            end = QPoint(rect.x() + rect.width(), rect.y())
        anim = QPropertyAnimation(panel, b"pos", panel)
        anim.setDuration(240)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.setStartValue(start)
        anim.setEndValue(end)
        anim.finished.connect(self._on_browser_slide_finished)
        self._browser_anim = anim
        panel.move(start)
        panel.show()
        panel.raise_()
        anim.start()

    def _stop_browser_anim(self) -> None:
        anim = self._browser_anim
        if anim is None:
            return
        self._browser_anim = None
        try:
            anim.stop()
        except Exception:
            pass
        anim.deleteLater()

    def _on_browser_slide_finished(self) -> None:
        panel = self._inline_browser
        self._browser_anim = None
        if panel is None:
            return
        if self._browser_open:
            # 滑入结束：贴合容器，再加载页面（主窗口随后放大，下一次 resize 再同步）
            panel.setGeometry(self._browser_rect())
            panel.setFocus()
            pending = self._pending_browser_load
            self._pending_browser_load = None
            if pending is not None:
                self._load_in_browser(panel, pending[0], pending[1])
                if not self._browser_open:
                    return
            self.browser_open_changed.emit(True)
            return
        panel.hide()
        panel.stop_page()
        self.browser_open_changed.emit(False)

    def _sync_browser_geometry(self) -> None:
        """窗口尺寸变化时让面板贴合容器（滑动动画进行中先不打断）。"""
        panel = self._inline_browser
        if panel is None or not self._browser_open:
            return
        anim = self._browser_anim
        if anim is not None and anim.state() == QAbstractAnimation.State.Running:
            return
        if panel.isVisible():
            panel.setGeometry(self._browser_rect())

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._sync_browser_geometry()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key.Key_Escape and self._browser_open:
            self.close_browser()
            event.accept()
            return
        super().keyPressEvent(event)

    def _open_link(self, url: str) -> None:
        """点击新闻条目的链接。"""
        url = str(url or "").strip()
        if not url:
            return
        self._show_browser(url=url)

    def _open_news_page(self) -> None:
        """「🌐 打开新闻页」：直接打开当前来源的热榜首页。"""
        self._show_browser(home_url=self._news_home_url())

    # ---- 绘制 ----
    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        paint_glass(painter, rect, 16.0, strong=True)

        # 缓慢漂移的柔光球：待机时画面不呆板，也不抢时钟的视觉重心
        c = _colors()
        accent = ui_theme.qcolor(c["accent"])
        diameter = min(rect.width(), rect.height())
        painter.setPen(Qt.PenStyle.NoPen)
        for alpha, scale, phase in ((26, 0.34, 0.0), (18, 0.26, 0.34),
                                    (14, 0.18, 0.67)):
            t = (self._phase + phase) % 1.0
            angle = 2.0 * math.pi * t
            cx = rect.center().x() + rect.width() * 0.30 * math.cos(angle)
            cy = rect.center().y() + rect.height() * 0.26 * math.sin(angle)
            glow = QColor(accent)
            glow.setAlpha(alpha)
            painter.setBrush(glow)
            radius = diameter * scale * 0.5
            painter.drawEllipse(QPointF(cx, cy), radius, radius)

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == event.Type.PaletteChange:
            self.update()
            self._render_news()
            self._render_weather(animated=False)

    def refresh_now(self) -> None:
        """进入待机：先立刻显示缓存，只有数据过期时才后台更新。

        以前每次进入待机都会重新请求天气与热点，反复进出会看到画面
        跟着刷新；现在按「后台更新间隔」判断数据年龄，间隔内直接复用
        缓存，手动「↻ 刷新」与后台定时器仍会强制更新。
        """
        self._update_text()
        self._refresh_minutes = weather_fetcher.load_standby_refresh_minutes()
        self._refresh_timer.setInterval(self._refresh_minutes * 60 * 1000)
        self.interval_btn.setText(self._interval_text(self._refresh_minutes))
        self._reload_cities()
        now = time.time()
        stale_after = max(600.0, self._refresh_minutes * 60.0)
        cached = self._weather_cache.get(self._current_city())
        if cached:
            self._weather = cached
            self._render_weather(animated=False)
        if not cached or (now - self._weather_updated_at) >= stale_after:
            self._fetch_weather_async(prefetch_all=True)
        if not self._news_items or (now - self._news_updated_at) >= stale_after:
            self._fetch_news_async()
        self.update()


# ---------------------------------------------------------------------------
# 顶部玻璃标题栏
# ---------------------------------------------------------------------------
class GlassHeaderBar(QFrame):
    """应用内顶部标题栏（玻璃质感）：品牌、版本、当前页、快捷操作、窗口按钮。

    主窗口改为无边框后，最小化 / 最大化 / 关闭都收在这条自绘标题栏里；
    按住空白处可直接拖动窗口，双击空白处可最大化 / 还原。
    """

    theme_toggled = pyqtSignal()
    density_toggled = pyqtSignal()
    hide_requested = pyqtSignal()
    minimize_requested = pyqtSignal()
    maximize_requested = pyqtSignal()
    close_requested = pyqtSignal()

    def __init__(self, app_title: str, version: str,
                 parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("GlassHeader")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, False)
        self.setFixedHeight(52)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

        # 拖动窗口（无边框窗口没有系统标题栏，拖动由这里接管）
        self._drag_active = False
        self._drag_maximized = False
        self._drag_ratio = 0.0
        self._drag_rel_y = 0
        self._drag_origin = QPointF()

        layout = QHBoxLayout(self)
        layout.setContentsMargins(14, 6, 6, 6)
        layout.setSpacing(10)

        self.icon_label = QLabel("📊", self)
        self.icon_label.setObjectName("HeaderIcon")
        layout.addWidget(self.icon_label)

        self.title_label = QLabel(app_title, self)
        self.title_label.setObjectName("HeaderTitle")
        layout.addWidget(self.title_label)

        self.version_label = QLabel(f"v{version}", self)
        self.version_label.setObjectName("HeaderPill")
        layout.addWidget(self.version_label)

        self.page_label = QLabel("数据发送", self)
        self.page_label.setObjectName("HeaderStatus")
        layout.addWidget(self.page_label)

        layout.addStretch(1)

        self.density_btn = QPushButton("🌙 待机模式", self)
        self.density_btn.setObjectName("HeaderBtn")
        self.density_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.density_btn.setToolTip(
            "进入待机：收起导航，右侧只保留时钟画面（后台任务不受影响）")
        self.density_btn.clicked.connect(self.density_toggled.emit)
        layout.addWidget(self.density_btn)

        self.theme_btn = QPushButton("🌙 夜间模式", self)
        self.theme_btn.setObjectName("HeaderBtn")
        self.theme_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.theme_btn.setToolTip("切换日间 / 夜间主题（会记住选择）")
        self.theme_btn.clicked.connect(self.theme_toggled.emit)
        layout.addWidget(self.theme_btn)

        # 说明：原来这里还有一个「🗕 隐藏到托盘」按钮，现已并入最右侧的 ✕
        # （本程序关闭窗口本身就是隐藏到托盘、继续后台运行），避免标题栏放不下。

        # ---- 窗口控制按钮（无边框窗口自带的最小化/最大化/关闭）----
        layout.addSpacing(4)
        self.min_btn = self._win_btn("—", "最小化到任务栏")
        self.max_btn = self._win_btn("□", "最大化 / 还原窗口")
        self.close_btn = self._win_btn(
            "✕", "关闭窗口（有托盘时改为隐藏到托盘继续运行）", close=True)
        layout.addWidget(self.min_btn)
        layout.addWidget(self.max_btn)
        layout.addWidget(self.close_btn)
        self.min_btn.clicked.connect(self.minimize_requested.emit)
        self.max_btn.clicked.connect(self.maximize_requested.emit)
        self.close_btn.clicked.connect(self.close_requested.emit)

    def _win_btn(self, text: str, tip: str, close: bool = False) -> QPushButton:
        """标题栏窗口按钮（无边框、悬停变色；关闭按钮悬停为红）。"""
        btn = QPushButton(text, self)
        btn.setObjectName("WinBtnClose" if close else "WinBtn")
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.setToolTip(tip)
        btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn.setFixedSize(34, 24)
        return btn

    # ---- 拖动窗口 / 双击最大化 ----
    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            win = self.window()
            self._drag_active = True
            self._drag_maximized = win.isMaximized()
            self._drag_origin = event.globalPosition()
            self._drag_ratio = self._drag_origin.x() / max(1, win.width())
            self._drag_rel_y = int(self._drag_origin.y()) - win.frameGeometry().top()
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if not self._drag_active or not (
                event.buttons() & Qt.MouseButton.LeftButton):
            super().mouseMoveEvent(event)
            return
        win = self.window()
        pos = event.globalPosition()
        if self._drag_maximized:
            # 最大化时拖动：先还原，再让光标保持在新窗口标题栏的相对位置
            win.showNormal()
            self._drag_maximized = False
            new_x = int(pos.x()) - int(win.width() * self._drag_ratio)
            new_y = int(pos.y()) - self._drag_rel_y
            win.move(new_x, new_y)
            self._drag_origin = QPointF(pos)
        else:
            delta = pos - self._drag_origin
            win.move(int(win.x() + delta.x()), int(win.y() + delta.y()))
            self._drag_origin = QPointF(pos)
        event.accept()

    def mouseReleaseEvent(self, event):
        self._drag_active = False
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_active = False
            self.maximize_requested.emit()
            event.accept()
            return
        super().mouseDoubleClickEvent(event)

    def set_maximized(self, maximized: bool) -> None:
        """最大化按钮回显：最大化时显示“还原”图标。"""
        self.max_btn.setText("❐" if maximized else "□")
        self.max_btn.setToolTip("还原窗口" if maximized else "最大化窗口")

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        paint_glass(painter, rect, 14.0)

    def set_page_name(self, name: str) -> None:
        self.page_label.setText(name)

    def set_theme_mode(self, mode: str) -> None:
        """标题栏主题按钮回显：显示当前模式，提示下一次点击的切换结果。"""
        if mode == ui_theme.AUTO:
            self.theme_btn.setText("🌓 跟随系统")
            self.theme_btn.setToolTip("当前跟随系统深浅色（点击切到日间模式）")
        elif mode == ui_theme.DARK:
            self.theme_btn.setText("🌙 夜间模式")
            self.theme_btn.setToolTip("当前夜间模式（点击改为跟随系统）")
        else:
            self.theme_btn.setText("☀ 日间模式")
            self.theme_btn.setToolTip("当前日间模式（点击切到夜间模式）")

    def set_density(self, standby: bool) -> None:
        """待机按钮回显：standby=True 表示当前处于待机画面。"""
        if standby:
            self.density_btn.setText("📋 返回编辑")
            self.density_btn.setToolTip("退出待机，返回当前编辑页")
        else:
            self.density_btn.setText("🌙 待机模式")
            self.density_btn.setToolTip(
                "进入待机：收起导航，右侧只保留时钟画面（后台任务不受影响）")


# ---------------------------------------------------------------------------
# 无边框窗口的边缘缩放热区
# ---------------------------------------------------------------------------
class WindowEdgeHandle(QWidget):
    """无边框主窗口的边缘拖拽缩放条（透明，仅 6px，盖在外层留白上）。

    主窗口去掉系统标题栏后，Windows 不再提供边缘缩放，这里在窗口四周铺
    8 条不可见的“把手”：压住它拖动即可像原生窗口一样调整大小。
    放在主窗口外层 10px 留白内，不遮挡任何业务控件。
    """

    def __init__(self, parent: QWidget, edges: Qt.Edge,
                 shape: Qt.CursorShape):
        super().__init__(parent)
        self.setObjectName("WindowEdgeHandle")
        self.setAttribute(Qt.WidgetAttribute.WA_NoSystemBackground, True)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setCursor(shape)
        self._edges = edges
        self._active = False
        self._geo0 = QRect()
        self._pos0 = QPoint()

    def mousePressEvent(self, event):
        win = self.window()
        if (event.button() != Qt.MouseButton.LeftButton
                or win.isMaximized() or win.isFullScreen()):
            event.ignore()
            return
        self._active = True
        self._geo0 = win.geometry()
        self._pos0 = event.globalPosition().toPoint()
        event.accept()

    def mouseMoveEvent(self, event):
        if not self._active:
            event.ignore()
            return
        delta = event.globalPosition().toPoint() - self._pos0
        geo = QRect(self._geo0)
        min_w = max(320, self.window().minimumWidth())
        min_h = max(240, self.window().minimumHeight())
        if self._edges & Qt.Edge.LeftEdge:
            geo.setLeft(min(geo.right() - min_w + 1, geo.left() + delta.x()))
        if self._edges & Qt.Edge.RightEdge:
            geo.setRight(max(geo.left() + min_w - 1, geo.right() + delta.x()))
        if self._edges & Qt.Edge.TopEdge:
            geo.setTop(min(geo.bottom() - min_h + 1, geo.top() + delta.y()))
        if self._edges & Qt.Edge.BottomEdge:
            geo.setBottom(max(geo.top() + min_h - 1, geo.bottom() + delta.y()))
        self.window().setGeometry(geo)
        event.accept()

    def mouseReleaseEvent(self, event):
        self._active = False
        event.accept()


# ---------------------------------------------------------------------------
# 底部常驻日志坞
# ---------------------------------------------------------------------------
class BottomDock(QFrame):
    """软件底部常驻区域：发送进度 + 全局日志（不随页面切换隐藏）。"""

    _GLOW_KEYS = ((0.0, 0.0), (0.16, 1.0), (0.42, 0.3), (0.68, 0.9), (1.0, 0.0))

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("BottomDock")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, False)
        self.setMinimumHeight(176)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)

        self._glow = 0.0
        self._glow_anim = QVariantAnimation(self)
        self._glow_anim.setDuration(1500)
        self._glow_anim.setEasingCurve(QEasingCurve.Type.InOutSine)
        for at, value in self._GLOW_KEYS:
            self._glow_anim.setKeyValueAt(at, value)
        self._glow_anim.valueChanged.connect(self._on_glow)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 8, 14, 12)
        layout.setSpacing(6)

        # ---- 进度行 ----
        progress_row = QHBoxLayout()
        progress_row.setSpacing(8)
        self.progress_title = QLabel("📈 发送进度", self)
        self.progress_title.setObjectName("DockTitle")
        progress_row.addWidget(self.progress_title)

        self.progress_bar = GlassProgressBar(self)
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        progress_row.addWidget(self.progress_bar, 1)

        self.progress_label = QLabel("等待发送…", self)
        self.progress_label.setObjectName("DockStatus")
        # 不预留固定宽度：标签按文字自适应，进度条才能一直伸展到文字开头
        self.progress_label.setSizePolicy(
            QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Preferred)
        self.progress_label.setAlignment(
            Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        progress_row.addWidget(self.progress_label)
        layout.addLayout(progress_row)

        # ---- 日志标题行 ----
        log_row = QHBoxLayout()
        log_row.setSpacing(8)
        self.log_title = QLabel("📝 运行日志（手动 / 定时 / 轮询）", self)
        self.log_title.setObjectName("DockTitle")
        log_row.addWidget(self.log_title)
        log_row.addStretch(1)

        self.follow_check = QCheckBox("自动跟随", self)
        self.follow_check.setChecked(True)
        self.follow_check.setToolTip(
            "勾选后新日志自动滚动到底部；取消勾选可停在当前位置回看旧日志")
        log_row.addWidget(self.follow_check)

        self.clear_btn = QPushButton("🧹 清空日志", self)
        self.clear_btn.setObjectName("DockBtn")
        self.clear_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.clear_btn.clicked.connect(lambda: self.log_text.clear_log())
        log_row.addWidget(self.clear_btn)
        layout.addLayout(log_row)

        # ---- 日志本体 ----
        self.log_text = GlobalLogView(self)
        layout.addWidget(self.log_text, 1)

    # ---- 绘制 ----
    def _get_glow(self) -> float:
        return self._glow

    def _set_glow(self, value: float) -> None:
        self._glow = float(value)
        self.update()

    glow = pyqtProperty(float, fget=_get_glow, fset=_set_glow)

    def _on_glow(self, value) -> None:
        self._glow = float(value)
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        paint_glass(painter, rect, 14.0, strong=True)
        if self._glow > 0.02:
            c = _colors()
            glow_color = QColor(ui_theme.qcolor(c["accent"]))
            glow_color.setAlpha(int(min(1.0, self._glow) * 220))
            pen = QPen(glow_color)
            pen.setWidthF(2.2)
            painter.setPen(pen)
            painter.drawPath(squircle_path(
                rect.adjusted(0.6, 0.6, -0.6, -0.6), 14.0))

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == event.Type.PaletteChange:
            self.update()

    def flash_attention(self) -> None:
        """有失败时让底部日志坞“呼吸”高亮两下，提示用户看日志。"""
        self._glow_anim.stop()
        self._glow_anim.start()

    def refresh_theme(self) -> None:
        self.update()
