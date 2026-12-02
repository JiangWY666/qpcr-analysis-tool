"""PySide6 图形界面：导入下机 Excel、勾选内参与对照组、计算并导出宽表。

界面动作都拆成了不依赖对话框的公开方法（``load_file`` / ``run_analysis`` /
``copy_to_clipboard`` / ``export_to``），按钮槽函数只负责弹对话框取参数，
这样自动化测试可以直接驱动窗口。
"""

from __future__ import annotations

import os
import sys
import tempfile
import traceback
from typing import Callable

from PySide6.QtCore import QRectF, QSize, QTimer, QUrl, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QDesktopServices,
    QDragEnterEvent,
    QDropEvent,
    QFont,
    QFontMetrics,
    QIcon,
    QImage,
    QPainter,
    QPainterPath,
    QPalette,
    QPen,
    QPixmap,
    QResizeEvent,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QAbstractScrollArea,
    QAbstractSpinBox,
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSizePolicy,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from . import APP_NAME, __version__
from .analysis import (
    MISSING_REFERENCE_PREFIX,
    SPLIT_DROPOUT_PREFIX,
    AnalysisError,
    AnalysisResult,
    analyze,
)
from .exporter import ExportError, WideTable, build_wide_table, export_excel
from .grouping import SampleGroup, auto_group, move_group, sample_to_group_map
from .reader import PlateData, ReaderError, WellRecord, read_plate
from .replicates import (
    NO_SPLIT_NEEDED,
    PairingPreview,
    SplitReport,
    build_pairing_preview,
    group_by_original_sample,
    restore_original_samples,
    split_biological_replicates,
)

WINDOW_TITLE = f"{APP_NAME} v{__version__}"
STALE_RESULT_MESSAGE = "参数已修改，上次计算结果已作废，请重新点「开始计算」"
EXCEL_SUFFIXES = (".xlsx", ".xlsm", ".xls")
EXCEL_FILTER = "Excel 文件 (*.xlsx *.xlsm *.xls)"

# 常见管家基因，加载文件后据此预勾选内参（大小写与符号都会归一化后比较）
HOUSEKEEPING_GENES = (
    "gapdh", "actb", "bactin", "betaactin", "18s", "28s", "tubb", "tuba",
    "hprt", "hprt1", "b2m", "rpl13a", "rps18", "u6", "ubc", "ywhaz",
    "pgk1", "sdha", "tbp",
)

# 猜测对照组用的关键词，越靠前优先级越高
CONTROL_KEYWORDS = (
    "对照", "control", "ctrl", "ct", "nc", "sham", "wt", "pbs",
    "vehicle", "veh", "normal", "untreated", "blank",
)

COLOR_INVALID = QColor("#F5F6F8")         # Cq 无效孔背景
COLOR_INVALID_INK = QColor("#A1A1AA")     # Cq 无效孔弱化文字
COLOR_FLAGGED = QColor("#FFF8EB")         # 复孔离散度偏高
COLOR_CONTROL = QColor("#F2FAF8")         # 对照组所在列数据底色
COLOR_CONTROL_HEADER = QColor("#E4F4F0")  # 对照组表头底色
COLOR_WIDE_HEADER = QColor("#F8F9FB")     # 宽表基因行 / 分组行底色
COLOR_SECTION = QColor("#F6F7F9")         # 配对预览里的样本小节标题
COLOR_SECTION_INK = QColor("#18181B")     # 配对预览小节标题文字
COLOR_AMBIGUOUS = QColor("#FEF2D6")       # 配对预览里方向有歧义的样本
COLOR_AMBIGUOUS_INK = QColor("#92400E")   # 配对预览歧义提示文字
COLOR_ACCENT = QColor("#0F766E")          # 克制的实验室深青强调色

# 界面字体：Windows 用微软雅黑，macOS 回退到苹方
UI_FONT_FAMILIES = (
    "Microsoft YaHei UI",
    "PingFang SC",
    "Noto Sans CJK SC",
    "Source Han Sans SC",
)

WELL_COLUMNS = ("参与计算", "孔位", "基因", "样本", "重复", "所属分组", "Cq", "备注")
GROUP_COLUMNS = ("对照组", "组名", "包含样本")
SUMMARY_COLUMNS = ("基因", "分组", "n", "均值", "标准差")

# 填板方向下拉框：界面文案 -> split_biological_replicates 的 fill_direction 取值
FILL_DIRECTION_OPTIONS = (
    ("自动识别", "auto"),
    ("横向优先", "row"),
    ("纵向优先", "column"),
)

SPLIT_TOOLTIP = (
    "勾选（推荐）：同一个样本名下每个基因的第 N 个孔视为同一个生物学重复，\n"
    "每个目标基因孔与同一个生物学重复自己的内参孔 1:1 配对，个体间的上样量差异\n"
    "才能被真正校正掉。下机表里 CT 会被临时拆成 CT-1 / CT-2 / CT-3，\n"
    "但分组、导出仍按原始样本名 CT 进行。\n\n"
    "取消勾选：同名复孔的内参先取平均，再作为该样本所有目标基因孔的基线。\n"
    "适用于一管 cDNA 分成多孔上样的技术复孔。"
)

DIRECTION_TOOLTIP = (
    "决定同一个基因的多个孔按什么顺序编号成 1、2、3 号生物学重复。\n"
    "自动识别：同一行的孔按列号排，同一列的孔按行号排；\n"
    "　　　　　排成方块无法判断时退回先横后竖并给出警告。\n"
    "横向优先：先横着走完一行再换下一行（排序键为 行、列）。\n"
    "纵向优先：先竖着走完一列再换下一列（排序键为 列、行）。"
)

MERGE_TOOLTIP = (
    "只有剥掉编号后确实能与别的样本合并时才生效，"
    "「LPS BALF CIT013」这种自带数字后缀的名字会原样保留。"
)

APP_QSS = """
QMainWindow, QDialog, QWidget#centralHost {
    background-color: #FFFFFF;
    color: #18181B;
}
QLabel, QCheckBox, QRadioButton {
    background: transparent;
}
QWidget#tabPage, QWidget#leftPanel, QWidget#exportCluster, QWidget#emptyHost {
    background: transparent;
    border: none;
}
QScrollArea#leftScroll, QScrollArea#leftScroll > QWidget > QWidget,
QScrollArea#resultScroll, QScrollArea#resultScroll > QWidget > QWidget {
    background: transparent;
    border: none;
}

/* ---- 顶栏命令条 ---- */
QFrame#commandBar {
    background-color: #FFFFFF;
    border: none;
    border-bottom: 1px solid #EAECEF;
}
QPushButton#filePill {
    background-color: #F4F5F7;
    border: 1px solid #EAECEF;
    border-radius: 8px;
    padding: 5px 12px;
    min-height: 22px;
    color: #18181B;
    text-align: left;
}
QPushButton#filePill:hover {
    background-color: #ECEEF2;
    border-color: #DCDFE5;
}
QPushButton#filePill:pressed {
    background-color: #E4E6EC;
}
QLabel#kpiStrip {
    color: #71717A;
    padding: 0 4px;
}

/* ---- 左侧无框检查器 + 右侧纯白主画布 ---- */
QFrame#inspectorPane {
    background-color: #F7F8FA;
    border: none;
    border-right: 1px solid #EAECEF;
}
QFrame#inspectorFooter {
    background-color: #F7F8FA;
    border: none;
    border-top: 1px solid #EAECEF;
}
QFrame#canvasPane {
    background-color: #FFFFFF;
    border: none;
}
QFrame#hDivider {
    background-color: #E8EAEE;
    border: none;
    min-height: 1px;
    max-height: 1px;
}
QFrame#vDivider {
    background-color: #E5E7EB;
    border: none;
    min-width: 1px;
    max-width: 1px;
}
QFrame#tableShell {
    background-color: #FFFFFF;
    border: 1px solid #E6E8EC;
    border-radius: 8px;
}
QFrame#dropZone {
    background-color: #FAFAFB;
    border: 1.5px dashed #D4D4D8;
    border-radius: 16px;
}

/* ---- 排版角色 ---- */
QLabel#sectionTitle {
    color: #18181B;
    padding: 0;
    margin: 0;
}
QLabel#fieldLabel {
    color: #52525B;
}
QLabel#hintLabel {
    color: #8C919B;
    padding: 0;
}
QLabel#metaBadge {
    color: #0F766E;
    background-color: #E8F6F3;
    border-radius: 9px;
    padding: 2px 9px;
}
QLabel#metaBadgeMuted {
    color: #92400E;
    background-color: #FEF3C7;
    border-radius: 9px;
    padding: 2px 9px;
}
QLabel#metaPillNeutral {
    color: #71717A;
    background-color: #F3F4F6;
    border-radius: 9px;
    padding: 2px 9px;
}
QLabel#healthyStatus {
    color: #0F766E;
    padding: 4px 0;
}
QLabel#helpBadge {
    background-color: transparent;
    border: 1px solid #D4D4D8;
    border-radius: 9px;
    color: #71717A;
    min-width: 18px;
    max-width: 18px;
    min-height: 18px;
    max-height: 18px;
    padding: 0;
}
QLabel#helpBadge:hover {
    border-color: #A1A1AA;
    color: #18181B;
}
QLabel#alertBanner {
    background-color: #FFFBEB;
    border: none;
    border-bottom: 1px solid #F3D9A4;
    border-left: 3px solid #D97706;
    color: #92400E;
    padding: 8px 18px;
}

/* ---- 输入与下拉 ---- */
QLineEdit, QComboBox, QAbstractSpinBox {
    background-color: #FFFFFF;
    border: 1px solid #E2E4E9;
    border-radius: 7px;
    padding: 4px 10px;
    min-height: 22px;
    color: #18181B;
    selection-background-color: #18181B;
    selection-color: #FFFFFF;
}
QComboBox:hover, QAbstractSpinBox:hover {
    border-color: #C4C8D0;
}
QLineEdit:focus, QComboBox:focus, QAbstractSpinBox:focus {
    border: 1px solid #18181B;
}
QComboBox:disabled, QAbstractSpinBox:disabled {
    background-color: #F4F5F7;
    color: #A1A1AA;
    border-color: #EAECEF;
}
QComboBox QAbstractItemView {
    background-color: #FFFFFF;
    border: 1px solid #E2E4E9;
    border-radius: 7px;
    padding: 4px;
    outline: none;
    selection-background-color: #F4F5F7;
    selection-color: #18181B;
}

/* ---- 按钮体系（黑曜石主色 / 轮廓 / 幽灵 / 图标） ---- */
QPushButton {
    background-color: #FFFFFF;
    border: 1px solid #E2E4E9;
    border-radius: 7px;
    padding: 5px 13px;
    min-height: 20px;
    color: #18181B;
}
QPushButton:hover {
    background-color: #F7F8FA;
    border-color: #C4C8D0;
}
QPushButton:pressed {
    background-color: #ECEEF2;
}
QPushButton:disabled {
    background-color: #FAFAFB;
    color: #B4B8C2;
    border-color: #F0F1F4;
}
QPushButton#ghostButton {
    background-color: transparent;
    border: 1px solid transparent;
    border-radius: 7px;
    padding: 5px 10px;
    min-height: 20px;
    color: #52525B;
}
QPushButton#ghostButton:hover {
    background-color: #F3F4F6;
    color: #18181B;
}
QPushButton#ghostButton:pressed {
    background-color: #E8EAEE;
}
QPushButton#ghostButton:disabled {
    background-color: transparent;
    color: #C4C8D0;
}
QPushButton#subtleButton {
    background-color: #F4F5F7;
    border: 1px solid transparent;
    border-radius: 7px;
    padding: 5px 11px;
    min-height: 20px;
    color: #27272A;
}
QPushButton#subtleButton:hover {
    background-color: #E8EAEE;
    color: #18181B;
}
QPushButton#subtleButton:pressed {
    background-color: #DFE2E8;
}
QPushButton#subtleButton:disabled {
    background-color: #F8F9FB;
    color: #C4C8D0;
}
QPushButton#iconButton {
    background-color: transparent;
    border: 1px solid transparent;
    border-radius: 6px;
    min-width: 26px;
    max-width: 26px;
    min-height: 26px;
    max-height: 26px;
    padding: 0;
    color: #52525B;
}
QPushButton#iconButton:hover {
    background-color: #EAECEF;
    color: #18181B;
}
QPushButton#iconButton:pressed {
    background-color: #DFE2E8;
}
QPushButton#iconButton:disabled {
    background-color: transparent;
    color: #C8CCD4;
}
QPushButton#primaryButton {
    background-color: #18181B;
    border: 1px solid #18181B;
    border-radius: 8px;
    color: #FFFFFF;
    padding: 8px 20px;
    min-height: 24px;
}
QPushButton#primaryButton:hover {
    background-color: #27272A;
    border-color: #27272A;
}
QPushButton#primaryButton:pressed {
    background-color: #09090B;
}
QPushButton#primaryButton:disabled {
    background-color: #E4E4E7;
    border-color: #E4E4E7;
    color: #A1A1AA;
}
QPushButton#primaryButtonStale {
    background-color: #0F766E;
    border: 1px solid #0F766E;
    border-radius: 8px;
    color: #FFFFFF;
    padding: 8px 20px;
    min-height: 24px;
}
QPushButton#primaryButtonStale:hover {
    background-color: #0D645D;
    border-color: #0D645D;
}
QPushButton#primaryButtonStale:pressed {
    background-color: #094C47;
}

/* ---- 列表与表格（纯白极简风） ---- */
QAbstractItemView {
    background-color: #FFFFFF;
    outline: none;
    border: none;
    padding: 0;
}
QListWidget#inspectorList {
    background-color: transparent;
    border: none;
    padding: 0;
}
QListWidget#inspectorList::item {
    padding: 6px 8px;
    border-radius: 6px;
    color: #27272A;
}
QListWidget#inspectorList::item:hover {
    background-color: #ECEEF2;
}
QListWidget#inspectorList::item:selected {
    background-color: #E8F6F3;
    color: #0F766E;
}
QTableWidget {
    background-color: #FFFFFF;
    border: none;
    padding: 0;
    gridline-color: #EFF0F3;
    selection-background-color: #EEF7F5;
    selection-color: #18181B;
}
QTableWidget#cleanTable::item {
    padding: 6px 10px;
    border-bottom: 1px solid #F2F3F6;
}
QTableWidget#matrixTable {
    border: 1px solid #ECEEF2;
}
QTableWidget#matrixTable::item {
    padding: 6px 12px;
}
QTableWidget::item:selected {
    background-color: #EEF7F5;
    color: #18181B;
}
QHeaderView {
    background-color: #FAFAFB;
    border: none;
}
QHeaderView::section {
    background-color: #FAFAFB;
    color: #71717A;
    border: none;
    border-bottom: 1px solid #EAECEF;
    padding: 8px 10px;
}
QTableCornerButton::section {
    background-color: #FAFAFB;
    border: none;
}
QTextEdit#warningView {
    background-color: #FFFBEB;
    border: 1px solid #F3D9A4;
    border-radius: 8px;
    padding: 10px 14px;
    color: #92400E;
}

/* ---- 画布顶栏与苹果风格胶囊分段控件 ---- */
QFrame#canvasHeader {
    background-color: #FFFFFF;
    border: none;
    border-bottom: 1px solid #EAECEF;
}
QFrame#segmentedTrack {
    background-color: #F2F3F6;
    border: none;
    border-radius: 9px;
}
QPushButton#segTab {
    background-color: transparent;
    border: 1px solid transparent;
    border-radius: 7px;
    padding: 5px 15px;
    min-height: 20px;
    color: #71717A;
}
QPushButton#segTab:hover:!checked {
    color: #18181B;
}
QPushButton#segTab:checked {
    background-color: #FFFFFF;
    border: 1px solid #E5E7EB;
    color: #18181B;
}
QTabWidget#studioTabs::pane {
    border: none;
    background-color: #FFFFFF;
    margin: 0;
    padding: 0;
}

QCheckBox, QRadioButton {
    spacing: 7px;
    color: #27272A;
}
QCheckBox:disabled, QRadioButton:disabled {
    color: #A1A1AA;
}
QCheckBox#toggleSwitch {
    spacing: 0px;
}

/* ---- 极细隐形滚动条 ---- */
QScrollBar:vertical {
    background: transparent;
    width: 6px;
    margin: 2px 0;
}
QScrollBar::handle:vertical {
    background: #D4D4D8;
    border-radius: 3px;
    min-height: 28px;
}
QScrollBar::handle:vertical:hover {
    background: #A1A1AA;
}
QScrollBar:horizontal {
    background: transparent;
    height: 6px;
    margin: 0 2px;
}
QScrollBar::handle:horizontal {
    background: #D4D4D8;
    border-radius: 3px;
    min-width: 28px;
}
QScrollBar::handle:horizontal:hover {
    background: #A1A1AA;
}
QScrollBar::add-line, QScrollBar::sub-line,
QScrollBar::add-page, QScrollBar::sub-page {
    background: transparent;
    width: 0;
    height: 0;
}
QSplitter::handle {
    background: transparent;
}
QSplitter::handle:horizontal {
    width: 1px;
}
QStatusBar {
    background-color: #FAFAFB;
    color: #8C919B;
    border-top: 1px solid #EAECEF;
    padding: 2px 16px;
}
QStatusBar::item {
    border: none;
}
"""


def _norm(name: str) -> str:
    """基因/分组名归一化：转小写、β 当 b、去掉空白与常见符号。"""
    text = name.strip().lower().replace("β", "b").replace("Β", "b")
    return "".join(ch for ch in text if ch.isalnum())


def _tokens(name: str) -> set[str]:
    """按非字母数字切词，用于短关键词（ct / wt / nc）的整词匹配。"""
    token = ""
    result: set[str] = set()
    for ch in name.strip().lower().replace("β", "b"):
        if ch.isalnum():
            token += ch
        elif token:
            result.add(token)
            token = ""
    if token:
        result.add(token)
    return result


def is_housekeeping(target: str) -> bool:
    """判断一个基因名是否像管家基因。"""
    norm = _norm(target)
    if not norm:
        return False
    for alias in HOUSEKEEPING_GENES:
        if norm == alias or (len(alias) >= 3 and norm.startswith(alias)):
            return True
    return False


def guess_control_index(names: list[str]) -> int:
    """在分组名里挑一个最像对照组的，挑不出来就返回 0。

    匹配强度依次为「整名相同 > 整词命中 > 名字里包含」，同强度时按关键词优先级。
    """
    best: tuple[int, int, int] | None = None
    for index, name in enumerate(names):
        norm = _norm(name)
        tokens = _tokens(name)
        for rank, keyword in enumerate(CONTROL_KEYWORDS):
            if norm == keyword:
                score = (0, rank, index)
            elif keyword in tokens:
                score = (1, rank, index)
            elif len(keyword) > 2 and keyword in norm:
                score = (2, rank, index)
            else:
                continue
            if best is None or score < best:
                best = score
            break
    return best[2] if best else 0


def _ui_font(point_size: float, weight: QFont.Weight = QFont.Weight.Normal) -> QFont:
    """界面字体：优先微软雅黑，macOS 回退到苹方。"""
    font = QFont()
    font.setFamilies(list(UI_FONT_FAMILIES))
    font.setPointSizeF(point_size)
    font.setWeight(weight)
    return font


def _light_palette() -> QPalette:
    """Fusion 在系统暗色模式下会把未覆盖的区域画成黑块，这里锁死浅色底。"""
    palette = QPalette()
    ink = QColor("#18181B")
    mute = QColor("#71717A")
    paper = QColor("#FFFFFF")
    bench = QColor("#F7F8FA")
    stripe = QColor("#FAFAFB")
    accent = QColor("#0F766E")
    palette.setColor(QPalette.ColorRole.Window, paper)
    palette.setColor(QPalette.ColorRole.WindowText, ink)
    palette.setColor(QPalette.ColorRole.Base, paper)
    palette.setColor(QPalette.ColorRole.AlternateBase, stripe)
    palette.setColor(QPalette.ColorRole.Text, ink)
    palette.setColor(QPalette.ColorRole.Button, paper)
    palette.setColor(QPalette.ColorRole.ButtonText, ink)
    palette.setColor(QPalette.ColorRole.BrightText, paper)
    palette.setColor(QPalette.ColorRole.Highlight, accent)
    palette.setColor(QPalette.ColorRole.HighlightedText, paper)
    palette.setColor(QPalette.ColorRole.ToolTipBase, paper)
    palette.setColor(QPalette.ColorRole.ToolTipText, ink)
    palette.setColor(QPalette.ColorRole.PlaceholderText, mute)
    palette.setColor(QPalette.ColorRole.Light, paper)
    palette.setColor(QPalette.ColorRole.Midlight, bench)
    palette.setColor(QPalette.ColorRole.Mid, QColor("#E6E8EC"))
    palette.setColor(QPalette.ColorRole.Dark, mute)
    palette.setColor(QPalette.ColorRole.Shadow, QColor("#D4D4D8"))
    return palette


def _ui_icon_dir() -> str:
    folder = os.path.join(tempfile.gettempdir(), "qpcr-analysis-tool-ui-v4")
    os.makedirs(folder, exist_ok=True)
    return folder


def _paint_chevron(path: str, direction: str) -> None:
    """2x 抗锯齿细箭头，避免 Fusion 原生箭头缺失或锯齿。"""
    image = QImage(32, 32, QImage.Format.Format_ARGB32)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    pen = QPen(QColor("#71717A"))
    pen.setWidthF(2.6)
    pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    painter.setPen(pen)
    if direction == "down":
        painter.drawLine(8, 12, 16, 20)
        painter.drawLine(16, 20, 24, 12)
    else:
        painter.drawLine(8, 20, 16, 12)
        painter.drawLine(16, 12, 24, 20)
    painter.end()
    image.save(path)


def _paint_checkbox(path: str, checked: bool, *, disabled: bool = False) -> None:
    """2x 自绘圆角勾选框，覆盖普通与禁用状态，统一所有控件和表格。"""
    image = QImage(32, 32, QImage.Format.Format_ARGB32)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    box = QRectF(3.5, 3.5, 25.0, 25.0)
    if checked:
        fill = QColor("#B4CECB") if disabled else QColor("#0F766E")
        painter.setBrush(fill)
        painter.setPen(QPen(fill, 1.4))
        painter.drawRoundedRect(box, 6.5, 6.5)
        pen = QPen(QColor("#FFFFFF"))
        pen.setWidthF(2.8)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)
        painter.drawLine(9, 16, 14, 21)
        painter.drawLine(14, 21, 23, 11)
    else:
        fill = QColor("#F4F5F7") if disabled else QColor("#FFFFFF")
        stroke = QColor("#D4D4D8") if disabled else QColor("#C4C8D0")
        painter.setBrush(fill)
        painter.setPen(QPen(stroke, 2.0))
        painter.drawRoundedRect(box, 6.5, 6.5)
    painter.end()
    image.save(path)


def _paint_toggle(path: str, checked: bool, *, disabled: bool = False) -> None:
    """2x 自绘胶囊拨动开关（Toggle Switch）。"""
    image = QImage(72, 40, QImage.Format.Format_ARGB32)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    if checked:
        track = QColor("#B4CECB") if disabled else QColor("#0F766E")
    else:
        track = QColor("#E4E4E7") if disabled else QColor("#D4D4D8")
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(track)
    painter.drawRoundedRect(QRectF(2.0, 2.0, 68.0, 36.0), 18.0, 18.0)

    knob_x = 37.0 if checked else 5.0
    painter.setBrush(QColor(0, 0, 0, 22))
    painter.drawEllipse(QRectF(knob_x, 6.0, 30.0, 30.0))
    painter.setBrush(QColor("#FFFFFF"))
    painter.drawEllipse(QRectF(knob_x, 5.0, 30.0, 30.0))
    painter.end()
    image.save(path)


def _paint_brand_mark(path: str) -> None:
    """2x 极简品牌图标：黑曜石圆角方底 + qPCR 扩增 S 曲线。"""
    image = QImage(56, 56, QImage.Format.Format_ARGB32)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor("#18181B"))
    painter.drawRoundedRect(QRectF(2.0, 2.0, 52.0, 52.0), 13.0, 13.0)

    # 极简基线
    base_pen = QPen(QColor(255, 255, 255, 45))
    base_pen.setWidthF(2.0)
    painter.setPen(base_pen)
    painter.drawLine(12, 40, 44, 40)

    # S 型扩增曲线（青白双轨）
    curve = QPainterPath()
    curve.moveTo(12.0, 39.0)
    curve.cubicTo(24.0, 39.0, 25.0, 16.0, 44.0, 16.0)
    pen = QPen(QColor("#2DD4BF"))
    pen.setWidthF(4.0)
    pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    painter.setPen(pen)
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.drawPath(curve)

    # Ct 拐点微光圆点
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor("#FFFFFF"))
    painter.drawEllipse(QRectF(24.0, 24.5, 7.0, 7.0))
    painter.end()
    image.save(path)


def _paint_file_icon(path: str) -> None:
    """2x 极简文档线框图标。"""
    image = QImage(32, 32, QImage.Format.Format_ARGB32)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    pen = QPen(QColor("#52525B"))
    pen.setWidthF(2.2)
    pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    painter.setPen(pen)
    doc = QPainterPath()
    doc.moveTo(8.0, 5.0)
    doc.lineTo(19.0, 5.0)
    doc.lineTo(25.0, 11.0)
    doc.lineTo(25.0, 27.0)
    doc.lineTo(8.0, 27.0)
    doc.closeSubpath()
    painter.drawPath(doc)
    painter.drawLine(19, 5, 19, 11)
    painter.drawLine(19, 11, 25, 11)
    painter.end()
    image.save(path)


def _paint_drop_plate(path: str) -> None:
    """2x 极简 96 孔板几何插画，用于未导入文件时的空白引导页。"""
    image = QImage(128, 96, QImage.Format.Format_ARGB32)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setBrush(QColor("#FFFFFF"))
    painter.setPen(QPen(QColor("#D4D4D8"), 2.4))
    painter.drawRoundedRect(QRectF(6.0, 6.0, 116.0, 84.0), 14.0, 14.0)

    highlights = {(0, 1), (1, 2), (1, 3), (2, 1)}
    for r in range(3):
        for c in range(5):
            cx = 22.0 + c * 21.0
            cy = 24.0 + r * 24.0
            if (r, c) in highlights:
                painter.setBrush(QColor("#0F766E"))
                painter.setPen(Qt.PenStyle.NoPen)
            else:
                painter.setBrush(QColor("#F4F5F7"))
                painter.setPen(QPen(QColor("#E4E4E7"), 1.6))
            painter.drawEllipse(QRectF(cx - 6.5, cy - 6.5, 13.0, 13.0))
    painter.end()
    image.save(path)


def _paint_dot(path: str, fill_hex: str, border_hex: str) -> None:
    """2x 极简圆点图例图标。"""
    image = QImage(20, 20, QImage.Format.Format_ARGB32)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setBrush(QColor(fill_hex))
    painter.setPen(QPen(QColor(border_hex), 2.0))
    painter.drawEllipse(QRectF(3.0, 3.0, 14.0, 14.0))
    painter.end()
    image.save(path)


def _paint_arrow_icon(path: str, direction: str) -> None:
    """2x 极简上下移动微图标（Lucide 细线风格）。"""
    image = QImage(32, 32, QImage.Format.Format_ARGB32)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    pen = QPen(QColor("#52525B"))
    pen.setWidthF(2.4)
    pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    painter.setPen(pen)
    painter.drawLine(16, 8, 16, 24)
    if direction == "up":
        painter.drawLine(10, 14, 16, 8)
        painter.drawLine(16, 8, 22, 14)
    else:
        painter.drawLine(10, 18, 16, 24)
        painter.drawLine(16, 24, 22, 18)
    painter.end()
    image.save(path)


def _paint_reset_icon(path: str) -> None:
    """2x 极简环形重置微图标（Lucide RotateCcw 风格）。"""
    image = QImage(32, 32, QImage.Format.Format_ARGB32)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    pen = QPen(QColor("#52525B"))
    pen.setWidthF(2.4)
    pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    painter.setPen(pen)
    # 顺时针缺口在左上角：从 145° 逆时针画 295° 到 80°
    painter.drawArc(QRectF(7.0, 7.0, 18.0, 18.0), 145 * 16, -295 * 16)
    # 左上角 L 形箭头
    painter.drawLine(8.0, 7.0, 8.0, 13.0)
    painter.drawLine(8.0, 13.0, 14.0, 13.0)
    painter.end()
    image.save(path)


def _ensure_ui_icons() -> dict[str, str]:
    folder = _ui_icon_dir()
    icons = {
        "up": (os.path.join(folder, "chevron-up.png"), lambda p: _paint_chevron(p, "up")),
        "down": (os.path.join(folder, "chevron-down.png"), lambda p: _paint_chevron(p, "down")),
        "check_off": (os.path.join(folder, "check-off.png"), lambda p: _paint_checkbox(p, False)),
        "check_on": (os.path.join(folder, "check-on.png"), lambda p: _paint_checkbox(p, True)),
        "check_off_dis": (
            os.path.join(folder, "check-off-dis.png"),
            lambda p: _paint_checkbox(p, False, disabled=True),
        ),
        "check_on_dis": (
            os.path.join(folder, "check-on-dis.png"),
            lambda p: _paint_checkbox(p, True, disabled=True),
        ),
        "toggle_off": (os.path.join(folder, "toggle-off.png"), lambda p: _paint_toggle(p, False)),
        "toggle_on": (os.path.join(folder, "toggle-on.png"), lambda p: _paint_toggle(p, True)),
        "toggle_off_dis": (
            os.path.join(folder, "toggle-off-dis.png"),
            lambda p: _paint_toggle(p, False, disabled=True),
        ),
        "toggle_on_dis": (
            os.path.join(folder, "toggle-on-dis.png"),
            lambda p: _paint_toggle(p, True, disabled=True),
        ),
        "brand": (os.path.join(folder, "brand-mark.png"), _paint_brand_mark),
        "file": (os.path.join(folder, "file-icon.png"), _paint_file_icon),
        "drop_plate": (os.path.join(folder, "drop-plate.png"), _paint_drop_plate),
        "arrow_up": (os.path.join(folder, "arrow-up.png"), lambda p: _paint_arrow_icon(p, "up")),
        "arrow_down": (
            os.path.join(folder, "arrow-down.png"),
            lambda p: _paint_arrow_icon(p, "down"),
        ),
        "reset": (os.path.join(folder, "reset.png"), _paint_reset_icon),
        "dot_invalid": (
            os.path.join(folder, "dot-invalid.png"),
            lambda p: _paint_dot(p, "#E4E4E7", "#D4D4D8"),
        ),
        "dot_flagged": (
            os.path.join(folder, "dot-flagged.png"),
            lambda p: _paint_dot(p, "#FDE68A", "#F59E0B"),
        ),
        "dot_ok": (
            os.path.join(folder, "dot-ok.png"),
            lambda p: _paint_dot(p, "#0F766E", "#0F766E"),
        ),
    }
    paths: dict[str, str] = {}
    for key, (path, painter) in icons.items():
        if not os.path.isfile(path):
            painter(path)
        paths[key] = path
    return paths


def _qss_url(path: str) -> str:
    return path.replace("\\", "/")


def build_stylesheet() -> str:
    """主题样式 + 自绘控件资源。图标按绝对路径写入，打包后也能找到。"""
    icons = _ensure_ui_icons()
    up_url = _qss_url(icons["up"])
    down_url = _qss_url(icons["down"])
    off_url = _qss_url(icons["check_off"])
    on_url = _qss_url(icons["check_on"])
    off_dis_url = _qss_url(icons["check_off_dis"])
    on_dis_url = _qss_url(icons["check_on_dis"])
    t_off_url = _qss_url(icons["toggle_off"])
    t_on_url = _qss_url(icons["toggle_on"])
    t_off_dis_url = _qss_url(icons["toggle_off_dis"])
    t_on_dis_url = _qss_url(icons["toggle_on_dis"])
    return APP_QSS + f"""
QComboBox::drop-down {{
    subcontrol-origin: border;
    subcontrol-position: top right;
    width: 24px;
    border: none;
    background: transparent;
}}
QComboBox::down-arrow {{
    image: url({down_url});
    width: 10px;
    height: 10px;
}}
QAbstractSpinBox::up-button, QAbstractSpinBox::down-button {{
    width: 20px;
    border: none;
    border-left: 1px solid #EFF0F3;
    background-color: transparent;
}}
QAbstractSpinBox::up-button:hover, QAbstractSpinBox::down-button:hover {{
    background-color: #F4F5F7;
}}
QAbstractSpinBox::up-arrow {{
    image: url({up_url});
    width: 9px;
    height: 9px;
}}
QAbstractSpinBox::down-arrow {{
    image: url({down_url});
    width: 9px;
    height: 9px;
}}
QCheckBox::indicator, QListWidget::indicator, QListView::indicator,
QTableWidget::indicator, QTableView::indicator {{
    width: 16px;
    height: 16px;
}}
QCheckBox::indicator:unchecked, QListWidget::indicator:unchecked, QListView::indicator:unchecked,
QTableWidget::indicator:unchecked, QTableView::indicator:unchecked {{
    image: url({off_url});
}}
QCheckBox::indicator:checked, QListWidget::indicator:checked, QListView::indicator:checked,
QTableWidget::indicator:checked, QTableView::indicator:checked {{
    image: url({on_url});
}}
QCheckBox::indicator:unchecked:disabled, QListWidget::indicator:unchecked:disabled, QListView::indicator:unchecked:disabled,
QTableWidget::indicator:unchecked:disabled, QTableView::indicator:unchecked:disabled {{
    image: url({off_dis_url});
}}
QCheckBox::indicator:checked:disabled, QListWidget::indicator:checked:disabled, QListView::indicator:checked:disabled,
QTableWidget::indicator:checked:disabled, QTableView::indicator:checked:disabled {{
    image: url({on_dis_url});
}}
QCheckBox#toggleSwitch::indicator {{
    width: 36px;
    height: 20px;
}}
QCheckBox#toggleSwitch::indicator:unchecked {{
    image: url({t_off_url});
}}
QCheckBox#toggleSwitch::indicator:checked {{
    image: url({t_on_url});
}}
QCheckBox#toggleSwitch::indicator:unchecked:disabled {{
    image: url({t_off_dis_url});
}}
QCheckBox#toggleSwitch::indicator:checked:disabled {{
    image: url({t_on_dis_url});
}}
"""


def apply_theme(app: QApplication) -> None:
    """给整个应用套上浅色主题与中文字体。"""
    app.setStyle("Fusion")
    app.setPalette(_light_palette())
    app.setFont(_ui_font(10.0))
    app.setStyleSheet(build_stylesheet())


def tune_table(
    table: QTableWidget,
    *,
    stretch_last: bool = True,
    show_grid: bool = False,
) -> None:
    """统一极简表格风格：纯白底、仅留极浅横向分隔线，突出数据本身。"""
    table.setObjectName("matrixTable" if show_grid else "cleanTable")
    table.setAutoFillBackground(True)
    table.setAlternatingRowColors(False)
    table.setFrameShape(QFrame.Shape.NoFrame)
    table.setShowGrid(show_grid)
    table.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
    table.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
    table.setSizeAdjustPolicy(QAbstractScrollArea.SizeAdjustPolicy.AdjustIgnored)
    table.viewport().setAutoFillBackground(True)
    table.viewport().setStyleSheet("background-color: #FFFFFF; border: none;")
    header = table.horizontalHeader()
    header.setAutoFillBackground(True)
    header.setHighlightSections(False)
    header.setMinimumSectionSize(44)
    header.setStretchLastSection(stretch_last)
    table.verticalHeader().setDefaultSectionSize(34)
    table.setProperty("stretchLast", stretch_last)


def install_exception_hook() -> None:
    """兜底钩子：未捕获异常弹窗提示，而不是让窗口静默消失。"""
    previous = sys.excepthook

    def hook(exc_type: type[BaseException], exc: BaseException, tb) -> None:
        previous(exc_type, exc, tb)
        if QApplication.instance() is None:
            return
        detail = "".join(traceback.format_exception(exc_type, exc, tb))
        box = QMessageBox()
        box.setIcon(QMessageBox.Icon.Critical)
        box.setWindowTitle("程序出现未处理的错误")
        box.setText(f"{exc_type.__name__}：{exc}")
        box.setInformativeText("程序仍在运行，建议保存当前结果后重启。")
        box.setDetailedText(detail)
        box.exec()

    sys.excepthook = hook


class RunInfoDialog(QDialog):
    """展示下机文件的 Run Information 键值对。"""

    def __init__(self, info: list[tuple[str, str]], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("运行信息")
        self.resize(620, 480)

        table = QTableWidget(len(info), 2, self)
        table.setHorizontalHeaderLabels(("项目", "内容"))
        table.verticalHeader().setVisible(False)
        table.setAlternatingRowColors(True)
        table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        for row, (key, value) in enumerate(info):
            table.setItem(row, 0, QTableWidgetItem(key))
            table.setItem(row, 1, QTableWidgetItem(value))
        table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        tune_table(table)

        close_btn = QPushButton("关闭", self)
        close_btn.clicked.connect(self.accept)
        bottom = QHBoxLayout()
        bottom.addStretch(1)
        bottom.addWidget(close_btn)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 14)
        layout.setSpacing(12)
        layout.addWidget(table)
        layout.addLayout(bottom)


class MainWindow(QMainWindow):
    """主窗口。左侧配置内参与分组，右侧看孔位数据与分析结果。"""

    WIDE_HEADER_ROWS = 2  # 宽表预览里「基因行 + 分组行」占用的行数

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.plate: PlateData | None = None
        self.groups: list[SampleGroup] = []
        self.result: AnalysisResult | None = None
        self.wide: WideTable | None = None
        self.split_report: SplitReport | None = None
        self.previews: list[PairingPreview] = []
        # 算结果时用的那份拆分报告，只在结果仍有效时用于导出
        self._result_report: SplitReport | None = None
        self._results_stale = False

        self._control_index = 0
        self._control_buttons: QButtonGroup | None = None
        self._qc_flags: dict[tuple[str, str], float] = {}
        self._undetected_mode = "max_cycle"
        self._font_point_size = 10.0
        self._updating = False

        self.setWindowTitle(WINDOW_TITLE)
        self.resize(1320, 920)
        self.setMinimumSize(1120, 740)
        self.setAcceptDrops(True)
        self.setFont(_ui_font(10.0))
        self.setPalette(_light_palette())
        self.setStyleSheet(build_stylesheet())

        self._icons = _ensure_ui_icons()
        self._build_ui()
        self._apply_type_roles()
        self._update_actions()
        self.statusBar().setSizeGripEnabled(False)
        self.statusBar().showMessage("")

    # ------------------------------------------------------------------ 界面搭建

    def _make_divider(self, parent: QWidget) -> QFrame:
        line = QFrame(parent)
        line.setObjectName("hDivider")
        line.setFrameShape(QFrame.Shape.NoFrame)
        return line

    def _make_inspector_section(
        self,
        title: str,
        parent: QWidget,
        *,
        header_widgets: list[QWidget] | None = None,
    ) -> QVBoxLayout:
        """左侧检查器无框分节：极简标题 + 可选右侧胶囊或微图标按钮。"""
        section = QVBoxLayout()
        section.setContentsMargins(0, 0, 0, 0)
        section.setSpacing(10)

        header = QHBoxLayout()
        header.setContentsMargins(0, 0, 0, 0)
        header.setSpacing(4)
        heading = QLabel(title, parent)
        heading.setObjectName("sectionTitle")
        header.addWidget(heading)
        header.addStretch(1)
        for widget in header_widgets or ():
            header.addWidget(widget)
        section.addLayout(header)
        return section

    def _make_legend_item(self, icon_key: str, text: str, parent: QWidget) -> QWidget:
        wrap = QWidget(parent)
        row = QHBoxLayout(wrap)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(5)
        dot = QLabel(wrap)
        dot.setPixmap(
            QPixmap(self._icons[icon_key]).scaled(
                9, 9, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
        )
        dot.setFixedSize(10, 10)
        label = QLabel(text, wrap)
        label.setObjectName("hintLabel")
        row.addWidget(dot)
        row.addWidget(label)
        return wrap

    def _field_label(self, text: str, parent: QWidget) -> QLabel:
        label = QLabel(text, parent)
        label.setObjectName("fieldLabel")
        return label

    @staticmethod
    def _align_table_headers(
        table: QTableWidget, alignments: tuple[Qt.AlignmentFlag, ...]
    ) -> None:
        """让表头与各自数据列对齐方式一致，避免文本列头飘在中间。"""
        for col, align in enumerate(alignments):
            item = table.horizontalHeaderItem(col)
            if item is not None:
                item.setTextAlignment(align | Qt.AlignmentFlag.AlignVCenter)

    def _table_row_height(self) -> int:
        metrics = QFontMetrics(_ui_font(self._font_point_size))
        return max(34, metrics.height() + 16)

    def _section_row_height(self) -> int:
        metrics = QFontMetrics(_ui_font(self._font_point_size, QFont.Weight.DemiBold))
        return max(36, metrics.height() + 18)

    def _update_spinbox_widths(self) -> None:
        """按当前字号动态计算数字框宽度，确保 18.0 pt / 100.0 永不裁切。"""
        metrics = QFontMetrics(_ui_font(self._font_point_size))
        if hasattr(self, "font_size_spin"):
            hint_w = self.font_size_spin.sizeHint().width()
            width = max(106, hint_w + 4, metrics.horizontalAdvance("18.0 pt") + 50)
            self.font_size_spin.setMinimumWidth(width)
            self.font_size_spin.setMaximumWidth(width + 16)
        if hasattr(self, "max_cycle_spin"):
            hint_w = self.max_cycle_spin.sizeHint().width()
            width = max(94, hint_w + 4, metrics.horizontalAdvance("100.0") + 48)
            self.max_cycle_spin.setMinimumWidth(width)

    def _update_list_heights(self) -> None:
        """按当前字号和基因数严格贴合内参列表高度，消除无意义空白且不半裁。"""
        if not hasattr(self, "target_list"):
            return
        count = self.target_list.count()
        if count == 0:
            self.target_list.setVisible(False)
            return
        self.target_list.setVisible(True)
        metrics = QFontMetrics(_ui_font(self._font_point_size))
        item_h = max(29, metrics.height() + 14)
        shown = min(5, count)
        height = item_h * shown + 4
        self.target_list.setFixedHeight(height)

    def _sync_table_item_fonts(self) -> None:
        """同步表格单元格中手动设置过的字体，避免缩放字号时局部停留旧字号。"""
        body_bold = _ui_font(self._font_point_size, QFont.Weight.DemiBold)
        body_medium = _ui_font(self._font_point_size, QFont.Weight.Medium)
        row_h = self._table_row_height()
        sec_h = self._section_row_height()

        for table in self.findChildren(QTableWidget):
            table.verticalHeader().setDefaultSectionSize(row_h)

        if hasattr(self, "wide_view") and self.wide_view.rowCount() >= self.WIDE_HEADER_ROWS:
            for col in range(self.wide_view.columnCount()):
                gene_item = self.wide_view.item(0, col)
                if gene_item is not None and gene_item.text():
                    gene_item.setFont(body_bold)
                group_item = self.wide_view.item(1, col)
                if group_item is not None:
                    group_item.setFont(body_medium)

        if hasattr(self, "pairing_table"):
            for row in range(self.pairing_table.rowCount()):
                item = self.pairing_table.item(row, 0)
                if item is not None and item.data(Qt.ItemDataRole.UserRole) == "section":
                    item.setFont(body_bold)
                    self.pairing_table.setRowHeight(row, sec_h)
                else:
                    self.pairing_table.setRowHeight(row, row_h)

        if hasattr(self, "group_table"):
            for row in range(self.group_table.rowCount()):
                self.group_table.setRowHeight(row, row_h)
                marker = self.group_table.item(row, 0)
                if marker is not None and marker.text():
                    marker.setFont(body_bold)

    def _apply_type_roles(self) -> None:
        """严格 3 档字号体系（标题 base+1 / 正文与控件 base / 表头与微标签 base-1）。"""
        base_pt = self._font_point_size
        title_font = _ui_font(base_pt + 1.0, QFont.Weight.DemiBold)
        body_font = _ui_font(base_pt, QFont.Weight.Normal)
        body_medium = _ui_font(base_pt, QFont.Weight.Medium)
        body_bold = _ui_font(base_pt, QFont.Weight.DemiBold)
        caption_font = _ui_font(max(8.5, base_pt - 1.0), QFont.Weight.Normal)
        caption_medium = _ui_font(max(8.5, base_pt - 1.0), QFont.Weight.Medium)

        app = QApplication.instance()
        if app is not None:
            app.setFont(body_font)
        self.setFont(body_font)

        roles = {
            "sectionTitle": title_font,
            "primaryButton": body_bold,
            "primaryButtonStale": body_bold,
            "filePill": body_medium,
            "segTab": body_medium,
            "alertBanner": body_medium,
            "kpiStrip": caption_font,
            "hintLabel": caption_font,
            "metaBadge": caption_medium,
            "metaBadgeMuted": caption_medium,
            "metaPillNeutral": caption_medium,
            "healthyStatus": caption_medium,
            "helpBadge": caption_medium,
        }
        for widget in self.findChildren(QWidget):
            if isinstance(widget, QHeaderView):
                widget.setFont(caption_medium)
            elif widget is self.statusBar():
                widget.setFont(caption_font)
            elif hasattr(self, "tabs") and widget is self.tabs.tabBar():
                widget.setFont(body_medium)
            else:
                widget.setFont(roles.get(widget.objectName(), body_font))
            widget.updateGeometry()

        self._update_spinbox_widths()
        self._update_list_heights()
        self._sync_table_item_fonts()

    def _build_ui(self) -> None:
        central = QWidget(self)
        central.setObjectName("centralHost")
        layout = QVBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        layout.addWidget(self._build_command_bar())

        # 顶栏下方的纤细告警条（仅在结果作废/配对歧义/重复出局时浮现）
        self.alert_banner = QLabel("", central)
        self.alert_banner.setObjectName("alertBanner")
        self.alert_banner.setWordWrap(True)
        self.alert_banner.setVisible(False)
        layout.addWidget(self.alert_banner)

        self.splitter = QSplitter(Qt.Orientation.Horizontal, central)
        self.splitter.setChildrenCollapsible(False)
        left_panel = self._build_inspector_pane()
        right_panel = self._build_canvas_pane()
        left_panel.setMinimumWidth(308)
        right_panel.setMinimumWidth(560)
        self.splitter.addWidget(left_panel)
        self.splitter.addWidget(right_panel)
        self.splitter.setStretchFactor(0, 0)
        self.splitter.setStretchFactor(1, 1)
        self.splitter.setSizes([336, 984])
        self.splitter.splitterMoved.connect(lambda *_: self._refit_tables())
        layout.addWidget(self.splitter, 1)

        self.setCentralWidget(central)

    def _build_command_bar(self) -> QWidget:
        bar = QFrame(self)
        bar.setObjectName("commandBar")
        bar.setFrameShape(QFrame.Shape.NoFrame)
        row = QHBoxLayout(bar)
        row.setContentsMargins(18, 10, 18, 10)
        row.setSpacing(10)

        brand = QLabel(bar)
        brand.setPixmap(
            QPixmap(self._icons["brand"]).scaled(
                26, 26, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
        )
        brand.setFixedSize(26, 26)
        brand.setToolTip(WINDOW_TITLE)
        row.addWidget(brand)

        # 保留 path_edit 隐藏属性兼容外部读取完整路径，界面上只呈现清爽的文件名胶囊
        self.path_edit = QLineEdit(bar)
        self.path_edit.setReadOnly(True)
        self.path_edit.hide()

        self.browse_btn = QPushButton("打开数据文件…", bar)
        self.browse_btn.setObjectName("filePill")
        self.browse_btn.setIcon(QIcon(self._icons["file"]))
        self.browse_btn.setIconSize(QSize(15, 15))
        self.browse_btn.setToolTip("选择或更换 qPCR 下机 Excel 文件（也可直接拖入窗口）")
        self.browse_btn.clicked.connect(self._on_browse)
        row.addWidget(self.browse_btn)

        self.summary_label = QLabel("", bar)
        self.summary_label.setObjectName("kpiStrip")
        self.summary_label.setVisible(False)
        row.addWidget(self.summary_label)

        row.addStretch(1)

        self.run_info_btn = QPushButton("运行信息", bar)
        self.run_info_btn.setObjectName("ghostButton")
        self.run_info_btn.clicked.connect(self._on_show_run_info)
        row.addWidget(self.run_info_btn)

        divider = QFrame(bar)
        divider.setObjectName("vDivider")
        divider.setFixedHeight(18)
        row.addWidget(divider)

        row.addWidget(self._field_label("字号", bar))
        self.font_size_spin = QDoubleSpinBox(bar)
        self.font_size_spin.setRange(8.0, 18.0)
        self.font_size_spin.setDecimals(1)
        self.font_size_spin.setSingleStep(0.5)
        self.font_size_spin.setValue(self._font_point_size)
        self.font_size_spin.setSuffix(" pt")
        self.font_size_spin.setButtonSymbols(QAbstractSpinBox.ButtonSymbols.UpDownArrows)
        self.font_size_spin.setToolTip("调整界面全局字号")
        self.font_size_spin.valueChanged.connect(self._on_font_size_changed)
        row.addWidget(self.font_size_spin)

        self.auto_resize_check = QCheckBox("扩窗", bar)
        self.auto_resize_check.setChecked(True)
        self.auto_resize_check.setToolTip(
            "字体变大时自动按比例扩大窗口，避免文字和控件被遮挡"
        )
        row.addWidget(self.auto_resize_check)
        return bar

    def _on_font_size_changed(self, value: float) -> None:
        """更新全局字体，并在屏幕范围内按比例扩大窗口。"""
        previous = self._font_point_size
        self._font_point_size = float(value)
        self._apply_type_roles()
        self._refit_tables()
        QTimer.singleShot(0, self._refit_tables)

        if not self.auto_resize_check.isChecked() or self._font_point_size <= previous:
            return

        # 只按字号比例扩大，避免 sizeHint 把整个主窗口一次性撑到屏幕之外。
        ratio = self._font_point_size / max(previous, 1.0)
        screen = self.screen() or QApplication.primaryScreen()
        if screen is None:
            return
        available = screen.availableGeometry()
        max_width = max(self.minimumWidth(), int(available.width() * 0.95))
        max_height = max(self.minimumHeight(), int(available.height() * 0.95))
        target_width = min(max_width, max(self.width(), int(self.width() * ratio)))
        target_height = min(max_height, max(self.height(), int(self.height() * ratio)))
        self.resize(target_width, target_height)

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        QTimer.singleShot(0, self._refit_tables)

    def _refit_tables(self) -> None:
        """统一校准各表格列宽和结果表高度，避免留白失衡或滚动条压行。"""
        self._fit_group_table_columns()
        self._fit_well_table_columns()
        self._fit_pairing_table_columns()
        self._fit_summary_table_columns()
        self._fit_result_tables()

    def _build_inspector_pane(self) -> QWidget:
        """左侧一体化无框检查器：顶部滚动参数区 + 底部固定计算主按钮。"""
        pane = QFrame(self)
        pane.setObjectName("inspectorPane")
        pane.setFrameShape(QFrame.Shape.NoFrame)
        outer = QVBoxLayout(pane)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        panel = QWidget(pane)
        panel.setObjectName("leftPanel")
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(18, 18, 16, 16)
        layout.setSpacing(16)

        layout.addLayout(self._build_reference_section(panel))
        layout.addWidget(self._make_divider(panel))
        layout.addLayout(self._build_replicate_section(panel))
        layout.addWidget(self._make_divider(panel))
        layout.addLayout(self._build_group_section(panel), 1)

        area = QScrollArea(pane)
        area.setObjectName("leftScroll")
        area.setWidget(panel)
        area.setWidgetResizable(True)
        area.setFrameShape(QFrame.Shape.NoFrame)
        area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        outer.addWidget(area, 1)

        # 底部固定锚定主操作按钮
        footer = QFrame(pane)
        footer.setObjectName("inspectorFooter")
        footer.setFrameShape(QFrame.Shape.NoFrame)
        foot_layout = QVBoxLayout(footer)
        foot_layout.setContentsMargins(18, 14, 18, 14)
        self.calc_btn = QPushButton("开始计算", footer)
        self.calc_btn.setObjectName("primaryButton")
        self.calc_btn.setMinimumHeight(40)
        self.calc_btn.clicked.connect(self._on_calculate)
        foot_layout.addWidget(self.calc_btn)
        outer.addWidget(footer)
        return pane

    def _build_reference_section(self, parent: QWidget) -> QVBoxLayout:
        self.reference_hint = QLabel("未导入", parent)
        self.reference_hint.setObjectName("metaPillNeutral")
        self.reference_hint.setToolTip("勾选 1 个管家基因，多选时自动按几何平均计算")
        layout = self._make_inspector_section(
            "内参", parent, header_widgets=[self.reference_hint]
        )

        self.target_list = QListWidget(parent)
        self.target_list.setObjectName("inspectorList")
        self.target_list.setFrameShape(QFrame.Shape.NoFrame)
        self.target_list.itemChanged.connect(self._on_reference_changed)
        layout.addWidget(self.target_list)
        return layout

    def _build_replicate_section(self, parent: QWidget) -> QVBoxLayout:
        help_badge = QLabel("?", parent)
        help_badge.setObjectName("helpBadge")
        help_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        help_badge.setToolTip(SPLIT_TOOLTIP)
        layout = self._make_inspector_section("复孔", parent, header_widgets=[help_badge])

        form = QGridLayout()
        form.setContentsMargins(0, 0, 0, 0)
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(10)
        form.setColumnStretch(0, 0)
        form.setColumnStretch(1, 1)

        split_lbl = self._field_label("生物学重复", parent)
        split_lbl.setToolTip(SPLIT_TOOLTIP)
        self.split_check = QCheckBox("", parent)
        self.split_check.setObjectName("toggleSwitch")
        self.split_check.setChecked(True)
        self.split_check.setToolTip(SPLIT_TOOLTIP)
        self.split_check.toggled.connect(self._on_split_toggled)
        split_wrap = QHBoxLayout()
        split_wrap.setContentsMargins(0, 0, 0, 0)
        split_wrap.addStretch(1)
        split_wrap.addWidget(self.split_check)
        form.addWidget(split_lbl, 0, 0)
        form.addLayout(split_wrap, 0, 1)

        direction_label = self._field_label("排列方向", parent)
        direction_label.setToolTip(DIRECTION_TOOLTIP)
        self.direction_combo = QComboBox(parent)
        self.direction_combo.addItems([label for label, _ in FILL_DIRECTION_OPTIONS])
        self.direction_combo.setToolTip(DIRECTION_TOOLTIP)
        self.direction_combo.currentIndexChanged.connect(self._on_direction_changed)
        form.addWidget(direction_label, 1, 0)
        form.addWidget(self.direction_combo, 1, 1)

        form.addWidget(self._field_label("未检出孔", parent), 2, 0)
        self.undetected_combo = QComboBox(parent)
        self.undetected_combo.addItem("按最大循环数", "max_cycle")
        self.undetected_combo.addItem("剔除不参与", "exclude")
        self.undetected_combo.setToolTip(
            "Cq 为空、NA 或 Undetermined 的孔默认按最大循环数参与，也可设为剔除。"
        )
        self.undetected_combo.currentIndexChanged.connect(self._on_undetected_policy_changed)
        form.addWidget(self.undetected_combo, 2, 1)

        form.addWidget(self._field_label("最大循环", parent), 3, 0)
        self.max_cycle_spin = QDoubleSpinBox(parent)
        self.max_cycle_spin.setRange(1.0, 100.0)
        self.max_cycle_spin.setDecimals(1)
        self.max_cycle_spin.setValue(40.0)
        self.max_cycle_spin.setButtonSymbols(QAbstractSpinBox.ButtonSymbols.UpDownArrows)
        self.max_cycle_spin.setToolTip("实验 protocol 的最大循环数，可编辑")
        self.max_cycle_spin.valueChanged.connect(self._on_max_cycle_changed)
        form.addWidget(self.max_cycle_spin, 3, 1)
        layout.addLayout(form)

        self.split_hint = QLabel("", parent)
        self.split_hint.setObjectName("hintLabel")
        self.split_hint.setWordWrap(True)
        self.split_hint.setVisible(False)
        layout.addWidget(self.split_hint)
        return layout

    def _build_group_section(self, parent: QWidget) -> QVBoxLayout:
        self.move_up_btn = QPushButton("", parent)
        self.move_up_btn.setObjectName("iconButton")
        self.move_up_btn.setIcon(QIcon(self._icons["arrow_up"]))
        self.move_up_btn.setIconSize(QSize(14, 14))
        self.move_up_btn.setToolTip("上移选中分组（顺序即导出列序）")
        self.move_up_btn.clicked.connect(lambda: self._move_selected_group(-1))

        self.move_down_btn = QPushButton("", parent)
        self.move_down_btn.setObjectName("iconButton")
        self.move_down_btn.setIcon(QIcon(self._icons["arrow_down"]))
        self.move_down_btn.setIconSize(QSize(14, 14))
        self.move_down_btn.setToolTip("下移选中分组（顺序即导出列序）")
        self.move_down_btn.clicked.connect(lambda: self._move_selected_group(1))

        self.regroup_btn = QPushButton("", parent)
        self.regroup_btn.setObjectName("iconButton")
        self.regroup_btn.setIcon(QIcon(self._icons["reset"]))
        self.regroup_btn.setIconSize(QSize(14, 14))
        self.regroup_btn.setToolTip("重新识别实验分组")
        self.regroup_btn.clicked.connect(self._rebuild_groups)

        layout = self._make_inspector_section(
            "分组",
            parent,
            header_widgets=[self.move_up_btn, self.move_down_btn, self.regroup_btn],
        )

        merge_row = QHBoxLayout()
        merge_row.setContentsMargins(0, 0, 0, 0)
        merge_lbl = self._field_label("合并末尾编号", parent)
        merge_lbl.setToolTip(MERGE_TOOLTIP)
        self.merge_check = QCheckBox("", parent)
        self.merge_check.setObjectName("toggleSwitch")
        self.merge_check.setToolTip(MERGE_TOOLTIP)
        self.merge_check.toggled.connect(self._on_merge_toggled)
        merge_row.addWidget(merge_lbl)
        merge_row.addStretch(1)
        merge_row.addWidget(self.merge_check)
        layout.addLayout(merge_row)

        table_shell = QFrame(parent)
        table_shell.setObjectName("tableShell")
        shell_layout = QVBoxLayout(table_shell)
        shell_layout.setContentsMargins(1, 1, 1, 1)
        shell_layout.setSpacing(0)

        self.group_table = QTableWidget(0, len(GROUP_COLUMNS), table_shell)
        self.group_table.setHorizontalHeaderLabels(("对照", "组名", "样本"))
        self._align_table_headers(
            self.group_table,
            (
                Qt.AlignmentFlag.AlignCenter,
                Qt.AlignmentFlag.AlignLeft,
                Qt.AlignmentFlag.AlignLeft,
            ),
        )
        self.group_table.verticalHeader().setVisible(False)
        self.group_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.group_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.group_table.setEditTriggers(QAbstractItemView.EditTrigger.EditKeyPressed)
        self.group_table.cellDoubleClicked.connect(self._on_group_double_clicked)
        self.group_table.itemChanged.connect(self._on_group_item_changed)
        header = self.group_table.horizontalHeader()
        for index in range(self.group_table.columnCount()):
            header.setSectionResizeMode(index, QHeaderView.ResizeMode.Interactive)
        tune_table(self.group_table)
        self.group_table.setMinimumHeight(140)
        shell_layout.addWidget(self.group_table)
        layout.addWidget(table_shell, 1)

        hint = QLabel("双击设对照 · F2 改组名", parent)
        hint.setObjectName("hintLabel")
        layout.addWidget(hint)
        return layout

    def _build_canvas_pane(self) -> QWidget:
        pane = QFrame(self)
        pane.setObjectName("canvasPane")
        pane.setFrameShape(QFrame.Shape.NoFrame)
        layout = QVBoxLayout(pane)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        # ---- 独立画布顶栏：左侧苹果风胶囊分段控件 + 右侧导出动作组（完全垂直居中不裁切） ----
        header = QFrame(pane)
        header.setObjectName("canvasHeader")
        header.setFrameShape(QFrame.Shape.NoFrame)
        h_row = QHBoxLayout(header)
        h_row.setContentsMargins(24, 10, 24, 10)
        h_row.setSpacing(12)

        track = QFrame(header)
        track.setObjectName("segmentedTrack")
        track.setFrameShape(QFrame.Shape.NoFrame)
        t_row = QHBoxLayout(track)
        t_row.setContentsMargins(3, 3, 3, 3)
        t_row.setSpacing(2)

        self._tab_button_group = QButtonGroup(self)
        self._tab_button_group.setExclusive(True)
        self._tab_buttons: list[QPushButton] = []
        for idx, title in enumerate(("孔位数据", "配对预览", "分析结果")):
            btn = QPushButton(title, track)
            btn.setObjectName("segTab")
            btn.setCheckable(True)
            btn.setChecked(idx == 0)
            btn.clicked.connect(lambda _checked, i=idx: self.tabs.setCurrentIndex(i))
            self._tab_button_group.addButton(btn, idx)
            self._tab_buttons.append(btn)
            t_row.addWidget(btn)
        h_row.addWidget(track)
        h_row.addStretch(1)

        self.copy_all_btn = QPushButton("复制宽表", header)
        self.copy_all_btn.setObjectName("subtleButton")
        self.copy_all_btn.setToolTip("复制含基因与分组表头的宽表，可直接粘贴进 GraphPad Prism")
        self.copy_all_btn.clicked.connect(lambda: self._guard(lambda: self.copy_to_clipboard(True)))

        self.copy_values_btn = QPushButton("仅数值", header)
        self.copy_values_btn.setObjectName("ghostButton")
        self.copy_values_btn.setToolTip("仅复制宽表 RQ 数值（不含表头）")
        self.copy_values_btn.clicked.connect(lambda: self._guard(lambda: self.copy_to_clipboard(False)))

        self.export_btn = QPushButton("导出 Excel", header)
        self.export_btn.setToolTip("导出包含宽表、分组汇总与 QC 明细的 Excel 文件")
        self.export_btn.clicked.connect(self._on_export)

        h_row.addWidget(self.copy_all_btn)
        h_row.addWidget(self.copy_values_btn)
        h_row.addWidget(self.export_btn)
        layout.addWidget(header)

        self.tabs = QTabWidget(pane)
        self.tabs.setObjectName("studioTabs")
        self.tabs.setDocumentMode(True)
        self.tabs.tabBar().hide()
        self.tabs.addTab(self._build_well_tab(), "孔位数据")
        self.tabs.addTab(self._build_pairing_tab(), "配对预览")
        self._result_page = self._build_result_tab()
        self.tabs.addTab(self._result_page, "分析结果")
        self.tabs.currentChanged.connect(self._on_tab_changed)
        layout.addWidget(self.tabs, 1)
        return pane

    def _on_tab_changed(self, index: int) -> None:
        if 0 <= index < len(self._tab_buttons):
            self._tab_buttons[index].setChecked(True)
        QTimer.singleShot(0, self._refit_tables)

    def _build_empty_drop_state(self, parent: QWidget) -> QWidget:
        """未导入数据时的极简引导页，替代空荡荡的 8 列表格。"""
        host = QWidget(parent)
        host.setObjectName("emptyHost")
        outer = QVBoxLayout(host)
        outer.setAlignment(Qt.AlignmentFlag.AlignCenter)

        card = QFrame(host)
        card.setObjectName("dropZone")
        card.setFixedSize(400, 240)
        box = QVBoxLayout(card)
        box.setContentsMargins(32, 32, 32, 32)
        box.setSpacing(10)
        box.setAlignment(Qt.AlignmentFlag.AlignCenter)

        art = QLabel(card)
        art.setPixmap(
            QPixmap(self._icons["drop_plate"]).scaled(
                64, 48, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
        )
        art.setAlignment(Qt.AlignmentFlag.AlignCenter)
        box.addWidget(art)
        box.addSpacing(4)

        title = QLabel("拖入 qPCR 下机文件", card)
        title.setObjectName("sectionTitle")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        box.addWidget(title)

        sub = QLabel(".xlsx / .xls", card)
        sub.setObjectName("hintLabel")
        sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        box.addWidget(sub)
        box.addSpacing(6)

        pick_btn = QPushButton("选择文件", card)
        pick_btn.setObjectName("primaryButton")
        pick_btn.clicked.connect(self._on_browse)
        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        btn_row.addWidget(pick_btn)
        btn_row.addStretch(1)
        box.addLayout(btn_row)

        outer.addWidget(card)
        return host

    def _build_simple_empty_state(self, message: str, parent: QWidget) -> QWidget:
        host = QWidget(parent)
        host.setObjectName("emptyHost")
        layout = QVBoxLayout(host)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        label = QLabel(message, host)
        label.setObjectName("hintLabel")
        label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(label)
        return host

    def _build_pairing_tab(self) -> QWidget:
        """配对预览：干净呈现各样本的生物学重复孔位配对。"""
        self._pairing_stack = QStackedWidget(self)
        self._pairing_stack.addWidget(
            self._build_simple_empty_state("导入数据后查看孔位配对", self._pairing_stack)
        )

        page = QWidget(self._pairing_stack)
        page.setObjectName("tabPage")
        layout = QVBoxLayout(page)
        layout.setContentsMargins(24, 18, 24, 18)
        layout.setSpacing(12)

        self.pairing_hint = QLabel("", page)
        self.pairing_hint.setObjectName("alertBanner")
        self.pairing_hint.setWordWrap(True)
        self.pairing_hint.setVisible(False)
        layout.addWidget(self.pairing_hint)

        self.pairing_table = QTableWidget(0, 1, page)
        self.pairing_table.setHorizontalHeaderLabels(("重复",))
        self.pairing_table.verticalHeader().setVisible(False)
        self.pairing_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.pairing_table.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows
        )
        pairing_header = self.pairing_table.horizontalHeader()
        pairing_header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        tune_table(self.pairing_table, stretch_last=False)
        layout.addWidget(self.pairing_table, 1)

        self._pairing_stack.addWidget(page)
        return self._pairing_stack

    def _build_well_tab(self) -> QWidget:
        self._well_stack = QStackedWidget(self)
        self._well_stack.addWidget(self._build_empty_drop_state(self._well_stack))

        page = QWidget(self._well_stack)
        page.setObjectName("tabPage")
        layout = QVBoxLayout(page)
        layout.setContentsMargins(24, 16, 24, 16)
        layout.setSpacing(12)

        toolbar = QHBoxLayout()
        toolbar.setSpacing(6)
        self.check_all_btn = QPushButton("全选", page)
        self.check_all_btn.setObjectName("ghostButton")
        self.check_all_btn.clicked.connect(lambda: self._set_all_included(True))
        self.check_none_btn = QPushButton("全不选", page)
        self.check_none_btn.setObjectName("ghostButton")
        self.check_none_btn.clicked.connect(lambda: self._set_all_included(False))
        self.check_valid_btn = QPushButton("仅有效孔", page)
        self.check_valid_btn.setObjectName("ghostButton")
        self.check_valid_btn.clicked.connect(self._keep_valid_only)

        self.sort_combo = QComboBox(page)
        self.sort_combo.addItems(("按孔位排序", "按基因排序"))
        self.sort_combo.currentIndexChanged.connect(lambda _: self._populate_well_table())

        toolbar.addWidget(self.check_all_btn)
        toolbar.addWidget(self.check_none_btn)
        toolbar.addWidget(self.check_valid_btn)
        toolbar.addStretch(1)
        toolbar.addWidget(self._make_legend_item("dot_invalid", "无效", page))
        toolbar.addSpacing(8)
        toolbar.addWidget(self._make_legend_item("dot_flagged", "离散偏高", page))
        toolbar.addSpacing(12)
        toolbar.addWidget(self.sort_combo)
        layout.addLayout(toolbar)

        self.well_table = QTableWidget(0, len(WELL_COLUMNS), page)
        self.well_table.setHorizontalHeaderLabels(WELL_COLUMNS)
        self._align_table_headers(
            self.well_table,
            (
                Qt.AlignmentFlag.AlignLeft,
                Qt.AlignmentFlag.AlignCenter,
                Qt.AlignmentFlag.AlignLeft,
                Qt.AlignmentFlag.AlignLeft,
                Qt.AlignmentFlag.AlignCenter,
                Qt.AlignmentFlag.AlignLeft,
                Qt.AlignmentFlag.AlignCenter,
                Qt.AlignmentFlag.AlignLeft,
            ),
        )
        self.well_table.verticalHeader().setVisible(False)
        self.well_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.well_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.well_table.itemChanged.connect(self._on_well_item_changed)
        header = self.well_table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        tune_table(self.well_table)
        layout.addWidget(self.well_table, 1)

        self._well_stack.addWidget(page)
        return self._well_stack

    def _build_result_tab(self) -> QWidget:
        self._result_stack = QStackedWidget(self)
        self._result_stack.addWidget(
            self._build_simple_empty_state("点击左下角「开始计算」生成结果", self._result_stack)
        )

        page = QWidget(self._result_stack)
        page.setObjectName("tabPage")
        layout = QVBoxLayout(page)
        layout.setContentsMargins(24, 20, 26, 24)
        layout.setSpacing(26)

        # ---- 宽表预览 ----
        wide_sec = QVBoxLayout()
        wide_sec.setSpacing(10)
        wide_hdr = QHBoxLayout()
        wide_hdr.setSpacing(8)
        wide_title = QLabel("宽表预览", page)
        wide_title.setObjectName("sectionTitle")
        prism_badge = QLabel("Prism", page)
        prism_badge.setObjectName("metaPillNeutral")
        prism_badge.setToolTip("可直接复制粘贴进 GraphPad Prism Grouped 表格")
        self.wide_hint = QLabel("", page)
        self.wide_hint.setObjectName("hintLabel")
        wide_hdr.addWidget(wide_title)
        wide_hdr.addWidget(prism_badge)
        wide_hdr.addStretch(1)
        wide_hdr.addWidget(self.wide_hint)
        wide_sec.addLayout(wide_hdr)

        self.wide_view = QTableWidget(0, 0, page)
        self.wide_view.horizontalHeader().setVisible(False)
        self.wide_view.verticalHeader().setVisible(False)
        self.wide_view.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.wide_view.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.wide_view.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.wide_view.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.wide_view.setMinimumHeight(84)
        self.wide_view.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed
        )
        tune_table(self.wide_view, stretch_last=False, show_grid=True)
        wide_sec.addWidget(self.wide_view)
        layout.addLayout(wide_sec)

        # ---- 分组汇总 ----
        sum_sec = QVBoxLayout()
        sum_sec.setSpacing(10)
        sum_title = QLabel("分组汇总", page)
        sum_title.setObjectName("sectionTitle")
        sum_sec.addWidget(sum_title)

        self.summary_table = QTableWidget(0, len(SUMMARY_COLUMNS), page)
        self.summary_table.setHorizontalHeaderLabels(SUMMARY_COLUMNS)
        self._align_table_headers(
            self.summary_table,
            (
                Qt.AlignmentFlag.AlignLeft,
                Qt.AlignmentFlag.AlignLeft,
                Qt.AlignmentFlag.AlignCenter,
                Qt.AlignmentFlag.AlignCenter,
                Qt.AlignmentFlag.AlignCenter,
            ),
        )
        self.summary_table.verticalHeader().setVisible(False)
        self.summary_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        summary_header = self.summary_table.horizontalHeader()
        summary_header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.summary_table.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.summary_table.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.summary_table.setMinimumHeight(84)
        self.summary_table.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed
        )
        tune_table(self.summary_table, stretch_last=False)
        sum_sec.addWidget(self.summary_table)
        layout.addLayout(sum_sec)

        # ---- 异常提示（无异常时仅显一行极简绿点状态，有异常时展开琥珀色提示框） ----
        self._healthy_row = QWidget(page)
        h_layout = QHBoxLayout(self._healthy_row)
        h_layout.setContentsMargins(0, 0, 0, 0)
        h_layout.setSpacing(6)
        ok_dot = QLabel(self._healthy_row)
        ok_dot.setPixmap(
            QPixmap(self._icons["dot_ok"]).scaled(
                8, 8, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
        )
        ok_dot.setFixedSize(9, 9)
        ok_txt = QLabel("无异常", self._healthy_row)
        ok_txt.setObjectName("healthyStatus")
        h_layout.addWidget(ok_dot)
        h_layout.addWidget(ok_txt)
        h_layout.addStretch(1)
        layout.addWidget(self._healthy_row)

        self._warning_box = QWidget(page)
        warn_layout = QVBoxLayout(self._warning_box)
        warn_layout.setContentsMargins(0, 0, 0, 0)
        warn_layout.setSpacing(8)
        warn_title = QLabel("异常提示", self._warning_box)
        warn_title.setObjectName("sectionTitle")
        warn_layout.addWidget(warn_title)
        self.warning_view = QTextEdit(self._warning_box)
        self.warning_view.setObjectName("warningView")
        self.warning_view.setReadOnly(True)
        self.warning_view.setFrameShape(QFrame.Shape.NoFrame)
        self.warning_view.setAutoFillBackground(True)
        self.warning_view.viewport().setAutoFillBackground(True)
        self.warning_view.setMinimumHeight(54)
        self.warning_view.setMaximumHeight(120)
        self.warning_view.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Maximum
        )
        warn_layout.addWidget(self.warning_view)
        layout.addWidget(self._warning_box)
        layout.addStretch(1)

        area = QScrollArea(self._result_stack)
        area.setObjectName("resultScroll")
        area.setWidget(page)
        area.setWidgetResizable(True)
        area.setFrameShape(QFrame.Shape.NoFrame)
        area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        area.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self._result_stack.addWidget(area)
        self._show_warnings()
        return self._result_stack

    # ------------------------------------------------------------------ 公开动作

    def load_file(self, path: str) -> PlateData:
        """读取下机文件并刷新界面。解析失败时抛 ReaderError。"""
        plate = read_plate(path)
        self.plate = plate
        self._apply_undetected_policy()
        self.result = None
        self.wide = None
        self._result_report = None
        self._qc_flags = {}

        abs_path = os.path.abspath(path)
        self.path_edit.setText(abs_path)
        self.browse_btn.setText(os.path.basename(abs_path))
        self.browse_btn.setToolTip(f"{abs_path}\n点击更换数据文件")

        valid_count = len(plate.wells) - len(plate.invalid_wells)
        kpi = f"{len(plate.targets)} 基因  ·  {len(plate.samples)} 样本  ·  {valid_count} 有效孔"
        if plate.invalid_wells:
            kpi += f"  ·  {len(plate.invalid_wells)} 无效"
        self.summary_label.setText(kpi)
        self.summary_label.setVisible(True)

        self._populate_target_list()
        self._apply_replicate_split()
        self._rebuild_groups()
        self._populate_pairing_table()
        self._update_split_hint()
        self._clear_results()
        self._update_alerts()
        self._update_actions()
        self._well_stack.setCurrentIndex(1)
        self._pairing_stack.setCurrentIndex(1)
        self.tabs.setCurrentIndex(0)
        self._update_list_heights()
        QTimer.singleShot(0, self._refit_tables)
        self.statusBar().showMessage(f"已加载 {os.path.basename(path)}", 5000)
        return plate

    def run_analysis(self) -> AnalysisResult:
        """按当前界面配置执行 2^-ΔΔCt 计算。参数不足时抛 AnalysisError。"""
        if self.plate is None:
            raise AnalysisError("请先导入 qPCR 下机 Excel 文件。")
        result = analyze(
            self.plate.wells,
            self.groups,
            self.reference_targets(),
            self.control_group_name(),
            self._undetected_policy(),
            float(self.max_cycle_spin.value()),
        )
        self.result = result
        self.wide = build_wide_table(result)
        self._result_report = self.split_report
        self._results_stale = False
        # QC 按原始样本名分桶，这里的键也必须是原始样本名，否则孔位表标不上黄
        self._qc_flags = {
            (item.target, item.sample): item.cq_sd
            for item in result.qc
            if item.flagged and item.cq_sd is not None
        }

        self._populate_well_table()
        self._populate_wide_view()
        self._populate_summary_table()
        self._show_warnings()
        self._update_alerts()
        self._update_actions()
        self._result_stack.setCurrentIndex(1)
        self.tabs.setCurrentIndex(self.tabs.indexOf(self._result_page))
        QTimer.singleShot(0, self._refit_tables)
        self.statusBar().showMessage(
            f"计算完成 · {len(result.targets)} 基因 × {len(result.groups)} 分组（对照 {result.control_group}）",
            6000,
        )
        return result

    def copy_to_clipboard(self, with_header: bool = True) -> tuple[int, int]:
        """把宽表制表符文本写进剪贴板，返回 (列数, 数据行数)。"""
        if self.wide is None:
            raise AnalysisError("还没有结果可复制，请先点「开始计算」。")
        if self._results_stale:
            raise AnalysisError(STALE_RESULT_MESSAGE)
        QApplication.clipboard().setText(self.wide.to_tsv(include_header=with_header))
        columns, rows = len(self.wide.columns), len(self.wide.rows)
        suffix = "含表头" if with_header else "仅数值"
        self.statusBar().showMessage(
            f"已复制 {columns} 列 × {rows} 行（{suffix}），可直接粘进 Prism", 8000
        )
        return columns, rows

    def export_to(self, path: str) -> str:
        """导出 Excel 结果文件，返回实际写入路径。失败时抛 ExportError。"""
        if self.result is None or self.plate is None:
            raise AnalysisError("还没有结果可导出，请先点「开始计算」。")
        if self._results_stale:
            raise AnalysisError(STALE_RESULT_MESSAGE)
        export_excel(self.result, self.plate, path, self._result_report)
        self.statusBar().showMessage(f"已导出到 {path}", 8000)
        return path

    def fill_direction(self) -> str:
        """下拉框选中的填板方向，取值为 auto / row / column。"""
        index = max(0, self.direction_combo.currentIndex())
        return FILL_DIRECTION_OPTIONS[index][1]

    def set_fill_direction(self, direction: str) -> None:
        """按 auto / row / column 选中填板方向，未知取值抛 ValueError。"""
        for index, (_, value) in enumerate(FILL_DIRECTION_OPTIONS):
            if value == direction:
                self.direction_combo.setCurrentIndex(index)
                return
        raise ValueError(f"未知的孔位排列方向：{direction!r}。")

    def set_split_enabled(self, enabled: bool) -> None:
        """开关生物学重复配对。等价于用户点那个复选框，但不依赖界面事件。"""
        if self.split_check.isChecked() == enabled:
            self._refresh_replicates()
            return
        self.split_check.setChecked(enabled)

    def default_export_path(self) -> str:
        """默认导出路径：源文件同目录、同名加「_分析结果」后缀。"""
        if self.plate is None:
            return "分析结果.xlsx"
        stem, _ = os.path.splitext(self.plate.file_path)
        return f"{stem}_分析结果.xlsx"

    def reference_targets(self) -> list[str]:
        """当前勾选的内参基因，顺序与列表一致。"""
        return [
            self.target_list.item(row).text()
            for row in range(self.target_list.count())
            if self.target_list.item(row).checkState() == Qt.CheckState.Checked
        ]

    def set_reference_targets(self, targets: list[str]) -> None:
        """按名字勾选内参（大小写不敏感），未列出的一律取消勾选。"""
        wanted = {name.strip().lower() for name in targets}
        self._updating = True
        try:
            for row in range(self.target_list.count()):
                item = self.target_list.item(row)
                state = (
                    Qt.CheckState.Checked
                    if item.text().strip().lower() in wanted
                    else Qt.CheckState.Unchecked
                )
                item.setCheckState(state)
        finally:
            self._updating = False
        self._update_reference_hint()
        self._mark_dirty()

    def control_group_name(self) -> str:
        """当前对照组名，没有分组时返回空串。"""
        if 0 <= self._control_index < len(self.groups):
            return self.groups[self._control_index].name
        return ""

    def set_control_group(self, name: str) -> None:
        """按组名选中对照组，找不到时抛 ValueError。"""
        for index, group in enumerate(self.groups):
            if group.name == name:
                self._select_control_row(index)
                self._mark_dirty()
                return
        raise ValueError(f"当前分组里没有「{name}」。")

    # ------------------------------------------------------------------ 生物学重复

    def _undetected_policy(self) -> str:
        return str(self.undetected_combo.currentData() or "max_cycle")

    def _apply_undetected_policy(self) -> None:
        """按当前策略处理原始 Cq 为空的未检出孔，不改变孔位和原始文本。"""
        if self.plate is None:
            return
        use_max = self._undetected_policy() == "max_cycle"
        max_cycle = float(self.max_cycle_spin.value())
        for well in self.plate.wells:
            if not well.undetected:
                continue
            well.cq = max_cycle if use_max else None
            well.included = use_max
        self._undetected_mode = self._undetected_policy()

    def _on_undetected_policy_changed(self, _index: int) -> None:
        self._update_actions()
        if self.plate is None:
            return
        self._apply_undetected_policy()
        self._populate_well_table()
        self._update_alerts()
        self._mark_dirty()

    def _on_max_cycle_changed(self, _value: float) -> None:
        if self.plate is None or self._undetected_policy() != "max_cycle":
            return
        self._apply_undetected_policy()
        self._populate_well_table()
        self._mark_dirty()

    def _apply_replicate_split(self) -> None:
        """按当前开关与方向重做拆分。关掉时把样本名还原成下机表里的原名。

        每次都先还原再拆：换填板方向时要从干净状态重新编号，否则残留的旧编号会让
        「改方向」看起来没生效。
        """
        if self.plate is None:
            self.split_report = None
            return
        restore_original_samples(self.plate)
        if self.split_check.isChecked():
            self.split_report = split_biological_replicates(
                self.plate, self.fill_direction()
            )
        else:
            self.split_report = None

    def _refresh_replicates(self) -> None:
        """开关或方向变化后重做拆分并刷新三张表；按既有约定不自动重算结果。"""
        if self.plate is None:
            self._update_actions()
            return
        self._apply_replicate_split()
        self._rebuild_groups()
        self._populate_pairing_table()
        self._update_split_hint()
        self._update_alerts()
        self._update_actions()

    def _on_split_toggled(self, _checked: bool) -> None:
        self._refresh_replicates()

    def _on_direction_changed(self, _index: int) -> None:
        if self.split_check.isChecked():
            self._refresh_replicates()

    def _update_split_hint(self) -> None:
        """仅展示极简数字摘要，详细拆分放进悬停提示。"""
        detail = ""
        if self.plate is None:
            self.split_hint.setVisible(False)
            self.split_hint.clear()
            return
        if not self.split_check.isChecked():
            text = "按技术复孔取均值"
        elif self.split_report is None or not self.split_report.enabled:
            text = "无同名复孔可拆"
        else:
            report = self.split_report
            total = sum(report.replicate_counts[n] for n in report.split_samples)
            text = f"{len(report.split_samples)} 样本 → {total} 重复"
            if report.skipped:
                text += f"（{len(report.skipped)} 个未拆）"
            detail = "、".join(
                f"{name}×{report.replicate_counts[name]}" for name in report.split_samples
            )
        self.split_hint.setText(text)
        self.split_hint.setToolTip(detail)
        self.split_hint.setVisible(True)

    def _populate_pairing_table(self) -> None:
        """每个原始样本一个小节：标题行写样本名与方向，下面每行是一个生物学重复。"""
        table = self.pairing_table
        self.previews = build_pairing_preview(self.plate) if self.plate else []
        targets: list[str] = []
        for preview in self.previews:
            for target in preview.targets:
                if target not in targets:
                    targets.append(target)
        columns = ["重复", *targets]
        ambiguous = set(self.split_report.ambiguous) if self.split_report else set()

        table.clearSpans()
        table.clear()
        table.setColumnCount(len(columns))
        table.setHorizontalHeaderLabels(columns)
        table.setRowCount(sum(1 + len(p.rows) for p in self.previews))

        bold = _ui_font(self._font_point_size, QFont.Weight.DemiBold)
        row_h = self._table_row_height()
        sec_h = self._section_row_height()
        row = 0
        flagged_samples: list[str] = []
        for preview in self.previews:
            risky = preview.sample in ambiguous or "不一致" in preview.orientation_note
            if risky:
                flagged_samples.append(preview.sample)
            title = QTableWidgetItem(f"{preview.sample}  ·  {preview.orientation_note}")
            title.setData(Qt.ItemDataRole.UserRole, "section")
            title.setFont(bold)
            title.setForeground(QBrush(COLOR_AMBIGUOUS_INK if risky else COLOR_SECTION_INK))
            title.setBackground(QBrush(COLOR_AMBIGUOUS if risky else COLOR_SECTION))
            table.setItem(row, 0, title)
            table.setRowHeight(row, sec_h)
            if len(columns) > 1:
                table.setSpan(row, 0, 1, len(columns))
            row += 1
            for index, cells in preview.rows:
                label = f"重复 {index}" if index else "全部孔（未配对）"
                texts = [label, *(cells.get(target, "-") for target in targets)]
                for column, text in enumerate(texts):
                    item = QTableWidgetItem(text)
                    item.setTextAlignment(
                        Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignVCenter
                    )
                    if risky:
                        item.setBackground(QBrush(COLOR_FLAGGED))
                    table.setItem(row, column, item)
                table.setRowHeight(row, row_h)
                row += 1

        self._fit_pairing_table_columns()
        QTimer.singleShot(0, self._fit_pairing_table_columns)
        hint_text = self._pairing_hint_text(flagged_samples)
        self.pairing_hint.setText(hint_text)
        self.pairing_hint.setVisible(bool(hint_text))

    def _fit_pairing_table_columns(self) -> None:
        if not hasattr(self, "pairing_table"):
            return
        table = self.pairing_table
        cols = table.columnCount()
        if cols <= 0:
            return
        table.resizeColumnsToContents()
        metrics = QFontMetrics(_ui_font(self._font_point_size, QFont.Weight.Medium))
        col0_min = max(84, metrics.horizontalAdvance("重复 10") + 28, table.columnWidth(0) + 16)
        col0_w = min(col0_min, 160)
        if cols == 1:
            table.setColumnWidth(0, max(col0_w, table.viewport().width() - 2))
            return

        gene_count = cols - 1
        natural = [
            max(76, table.columnWidth(c) + 22) for c in range(1, cols)
        ]
        viewport_w = table.viewport().width()
        avail = max(0, viewport_w - col0_w - 2)
        table.setColumnWidth(0, col0_w)
        if avail > 0 and sum(natural) <= avail:
            base = avail // gene_count
            remainder = avail - base * gene_count
            for idx in range(gene_count):
                w = max(natural[idx], base + (1 if idx < remainder else 0))
                table.setColumnWidth(idx + 1, w)
        else:
            for idx, w in enumerate(natural):
                table.setColumnWidth(idx + 1, w)

    def _pairing_hint_text(self, flagged: list[str]) -> str:
        if self.plate is None:
            return ""
        if flagged:
            return (
                f"{'、'.join(flagged)} 排列方向存在歧义，已高亮标出；"
                "可在左侧手动指定排列方向。"
            )
        return ""

    # ------------------------------------------------------------------ 内参列表

    def _populate_target_list(self) -> None:
        """列出所有基因并预勾选常见管家基因。"""
        self._updating = True
        try:
            self.target_list.clear()
            for target in self.plate.targets if self.plate else []:
                item = QListWidgetItem(target, self.target_list)
                item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                item.setCheckState(
                    Qt.CheckState.Checked if is_housekeeping(target) else Qt.CheckState.Unchecked
                )
        finally:
            self._updating = False
        self._update_reference_hint()
        self._update_list_heights()

    def _on_reference_changed(self, _item: QListWidgetItem) -> None:
        if self._updating:
            return
        self._update_reference_hint()
        self._mark_dirty()

    def _update_reference_hint(self) -> None:
        selected = self.reference_targets()
        if self.plate is None:
            target_name = "metaPillNeutral"
            self.reference_hint.setText("未导入")
            self.reference_hint.setToolTip("勾选 1 个管家基因；多选时按几何平均计算")
        elif not selected:
            target_name = "metaBadgeMuted"
            self.reference_hint.setText("请选择")
            self.reference_hint.setToolTip("计算前请至少勾选 1 个内参基因")
        elif len(selected) == 1:
            target_name = "metaBadge"
            self.reference_hint.setText(selected[0])
            self.reference_hint.setToolTip(f"当前内参：{selected[0]}")
        else:
            target_name = "metaBadge"
            self.reference_hint.setText(f"{len(selected)} 个 · 几何平均")
            self.reference_hint.setToolTip(f"已选内参：{'、'.join(selected)}（按几何平均）")

        if self.reference_hint.objectName() != target_name:
            self.reference_hint.setObjectName(target_name)
            self.reference_hint.style().unpolish(self.reference_hint)
            self.reference_hint.style().polish(self.reference_hint)

    # ------------------------------------------------------------------ 分组表格

    def _on_merge_toggled(self, _checked: bool) -> None:
        if self.plate is not None:
            self._rebuild_groups()

    def _rebuild_groups(self) -> None:
        """重新自动聚类分组，并猜一个对照组。

        开启生物学重复配对时按原始样本名成组，CT-1/CT-2/CT-3 自动回到 CT 组；
        关闭时才走样本名聚类那套。两种情况下「合并末尾编号」都照样生效，因为
        PBS1/PBS2 这种「不同名的生物学重复」和「同名多孔」会同时出现在一块板上。
        """
        if self.plate is None:
            return
        merge = self.merge_check.isChecked()
        if self.split_check.isChecked():
            self.groups = group_by_original_sample(self.plate, merge)
        else:
            self.groups = auto_group(self.plate.samples, merge)
        self._control_index = guess_control_index([g.name for g in self.groups])
        self._populate_group_table()
        self._populate_well_table()
        self._mark_dirty()

    def _populate_group_table(self) -> None:
        table = self.group_table
        self._updating = True
        try:
            if self._control_buttons is not None:
                self._control_buttons.deleteLater()
            self._control_buttons = QButtonGroup(self)
            self._control_buttons.setExclusive(True)
            self._control_buttons.idToggled.connect(self._on_control_toggled)

            # 先清零行数，确保上一批单选按钮连同所在单元格控件一起被销毁
            table.setRowCount(0)
            table.setRowCount(len(self.groups))
            row_h = self._table_row_height()
            accent_bold = _ui_font(self._font_point_size, QFont.Weight.DemiBold)
            for row, group in enumerate(self.groups):
                is_ctrl = row == self._control_index
                marker = QTableWidgetItem("●" if is_ctrl else "")
                marker.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if is_ctrl:
                    marker.setFont(accent_bold)
                    marker.setForeground(QBrush(COLOR_ACCENT))
                marker.setToolTip("双击该行设置为对照组")
                marker.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
                table.setItem(row, 0, marker)

                name_item = QTableWidgetItem(group.name)
                name_item.setToolTip("双击该行设对照；选中后按 F2 可修改组名")
                table.setItem(row, 1, name_item)

                samples_item = QTableWidgetItem("、".join(group.samples))
                samples_item.setFlags(
                    Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
                )
                samples_item.setToolTip(samples_item.text())
                table.setItem(row, 2, samples_item)
                table.setRowHeight(row, row_h)
        finally:
            self._updating = False
        self._fit_group_table_columns()

    def _fit_group_table_columns(self) -> None:
        if not hasattr(self, "group_table"):
            return
        table = self.group_table
        metrics = QFontMetrics(_ui_font(max(8.5, self._font_point_size - 1.0), QFont.Weight.Medium))
        col0_w = max(46, metrics.horizontalAdvance("对照") + 18)
        table.resizeColumnToContents(1)
        col1_w = max(78, min(132, table.columnWidth(1) + 16))
        table.setColumnWidth(0, col0_w)
        table.setColumnWidth(1, col1_w)

    def _on_group_double_clicked(self, row: int, _column: int) -> None:
        """双击整行设置对照；单击只负责选择行。"""
        if 0 <= row < len(self.groups):
            self._select_control_row(row)
            self.group_table.selectRow(row)
            self.statusBar().showMessage(f"已将「{self.groups[row].name}」设为对照组", 5000)

    def _on_control_toggled(self, index: int, checked: bool) -> None:
        if checked and not self._updating:
            self._control_index = index
            self._mark_dirty()

    def _select_control_row(self, index: int) -> None:
        if not 0 <= index < len(self.groups):
            return
        self._control_index = index
        self._populate_group_table()
        self._populate_well_table()
        self._mark_dirty()

    def _on_group_item_changed(self, item: QTableWidgetItem) -> None:
        """把用户改过的组名同步回 SampleGroup，并刷新孔位表的分组列。"""
        if self._updating or item.column() != 1:
            return
        row = item.row()
        if not 0 <= row < len(self.groups):
            return
        new_name = item.text().strip()
        taken = {g.name for i, g in enumerate(self.groups) if i != row}
        if not new_name or new_name in taken:
            reason = "组名不能为空" if not new_name else f"组名「{new_name}」已被占用"
            self.statusBar().showMessage(f"{reason}，已还原", 6000)
            self._updating = True
            try:
                item.setText(self.groups[row].name)
            finally:
                self._updating = False
            return
        self.groups[row].name = new_name
        self._populate_well_table()
        self._mark_dirty()

    def _move_selected_group(self, delta: int) -> None:
        row = self.group_table.currentRow()
        if not 0 <= row < len(self.groups):
            self.statusBar().showMessage("请先在分组表里选中一行", 5000)
            return
        control_name = self.control_group_name()
        new_row = move_group(self.groups, row, delta)
        if new_row == row:
            return
        self._control_index = next(
            (i for i, g in enumerate(self.groups) if g.name == control_name), 0
        )
        self._populate_group_table()
        self.group_table.setCurrentCell(new_row, 1)
        self._mark_dirty()

    # ------------------------------------------------------------------ 孔位表格

    def _sorted_wells(self) -> list[tuple[int, WellRecord]]:
        """返回 (在 plate.wells 里的下标, 孔记录)，下标用于写回 included。"""
        if self.plate is None:
            return []
        items = list(enumerate(self.plate.wells))
        if self.sort_combo.currentIndex() == 1:
            items.sort(key=lambda pair: (pair[1].target, pair[1].sample, pair[1].well))
        return items

    def _qc_key(self, well: WellRecord) -> tuple[str, str]:
        """QC 是按原始样本名分桶的，孔位表要用同一把钥匙去查。"""
        return well.target, well.original_sample or well.sample

    def _note_for(self, well: WellRecord) -> str:
        if well.undetected:
            if well.valid:
                return f"原始 Cq 未检出，按 {well.cq:.1f} 参与"
            return "原始 Cq 未检出，未参与"
        if not well.valid:
            return f"Cq 无效：{well.cq_text or '空'}"
        sd = self._qc_flags.get(self._qc_key(well))
        if sd is not None and well.included:
            return f"复孔离散度偏高 (SD={sd:.2f})"
        return ""

    def _populate_well_table(self) -> None:
        table = self.well_table
        group_of = sample_to_group_map(self.groups)
        self._updating = True
        try:
            rows = self._sorted_wells()
            table.clearContents()
            table.setRowCount(len(rows))
            row_h = self._table_row_height()
            for row, (index, well) in enumerate(rows):
                check = QTableWidgetItem()
                check.setData(Qt.ItemDataRole.UserRole, index)
                check.setCheckState(
                    Qt.CheckState.Checked if well.included else Qt.CheckState.Unchecked
                )
                if well.valid:
                    check.setFlags(
                        Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled
                    )
                else:
                    check.setFlags(Qt.ItemFlag.ItemIsUserCheckable)
                table.setItem(row, 0, check)

                texts = (
                    well.well,
                    well.target,
                    well.sample,
                    str(well.replicate_index) if well.replicate_index >= 1 else "-",
                    group_of.get(well.sample, "(未分组)"),
                    f"{well.cq:.2f}" if well.valid else (well.cq_text or "-"),
                    self._note_for(well),
                )
                for offset, text in enumerate(texts, start=1):
                    cell = QTableWidgetItem(text)
                    if offset in (1, 4, 6):
                        cell.setTextAlignment(
                            Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignVCenter
                        )
                    table.setItem(row, offset, cell)
                self._paint_well_row(row, well)
                table.setRowHeight(row, row_h)
        finally:
            self._updating = False
        self._fit_well_table_columns()

    def _fit_well_table_columns(self) -> None:
        """按内容和字号分配孔位表列宽，避免常规窗口下 Cq 被挤出视口。"""
        if not hasattr(self, "well_table"):
            return
        table = self.well_table
        if table.columnCount() < len(WELL_COLUMNS):
            return
        table.resizeColumnsToContents()
        metrics = QFontMetrics(_ui_font(self._font_point_size, QFont.Weight.Medium))
        min_widths = (
            max(64, metrics.horizontalAdvance("参与计算") + 16),
            max(50, metrics.horizontalAdvance("孔位") + 16),
            max(64, metrics.horizontalAdvance("基因") + 20),
            max(86, metrics.horizontalAdvance("样本") + 20),
            max(46, metrics.horizontalAdvance("重复") + 14),
            max(72, metrics.horizontalAdvance("所属分组") + 18),
            max(62, metrics.horizontalAdvance("25.00") + 20),
        )
        for col, min_w in enumerate(min_widths):
            table.setColumnWidth(col, max(min_w, table.columnWidth(col) + 10))

    def _paint_well_row(self, row: int, well: WellRecord) -> None:
        """无效孔浅灰弱化、复孔离散度偏高淡黄。"""
        fg_brush: QBrush | None = None
        if not well.valid:
            color = COLOR_INVALID
            fg_brush = QBrush(COLOR_INVALID_INK)
        elif well.included and self._qc_key(well) in self._qc_flags:
            color = COLOR_FLAGGED
        else:
            return
        brush = QBrush(color)
        for column in range(self.well_table.columnCount()):
            item = self.well_table.item(row, column)
            if item is not None:
                item.setBackground(brush)
                if fg_brush is not None:
                    item.setForeground(fg_brush)

    def _on_well_item_changed(self, item: QTableWidgetItem) -> None:
        if self._updating or item.column() != 0 or self.plate is None:
            return
        index = item.data(Qt.ItemDataRole.UserRole)
        if index is None:
            return
        well = self.plate.wells[int(index)]
        well.included = item.checkState() == Qt.CheckState.Checked
        self._mark_dirty()

    def _set_all_included(self, included: bool) -> None:
        if self.plate is None:
            return
        for well in self.plate.wells:
            well.included = included and well.valid
        self._populate_well_table()
        self._mark_dirty()

    def _keep_valid_only(self) -> None:
        """恢复成「所有有效孔参与、无效孔剔除」的初始状态。"""
        if self.plate is None:
            return
        for well in self.plate.wells:
            well.included = well.valid
        self._populate_well_table()
        self._mark_dirty()

    # ------------------------------------------------------------------ 结果展示

    def _clear_results(self) -> None:
        self._results_stale = False
        self.wide_view.clearSpans()
        self.wide_view.clear()
        self.wide_view.setRowCount(0)
        self.wide_view.setColumnCount(0)
        self.wide_view.setMinimumHeight(80)
        self.wide_view.setMaximumHeight(16777215)
        self.summary_table.clearContents()
        self.summary_table.setRowCount(0)
        self.summary_table.setMinimumHeight(80)
        self.summary_table.setMaximumHeight(16777215)
        if hasattr(self, "_result_stack"):
            self._result_stack.setCurrentIndex(0)
        self._show_warnings()

    def _populate_wide_view(self) -> None:
        """第 1 行基因（合并居中加粗）、第 2 行组名，其下是各复孔 RQ。"""
        wide = self.wide
        view = self.wide_view
        if wide is None:
            return
        view.clearSpans()
        view.clear()
        view.setColumnCount(len(wide.columns))
        view.setRowCount(self.WIDE_HEADER_ROWS + len(wide.rows))

        control = self.result.control_group if self.result else ""
        control_columns = {
            index for index, (_, group) in enumerate(wide.columns) if group == control
        }
        gene_font = _ui_font(self._font_point_size, QFont.Weight.DemiBold)
        group_font = _ui_font(self._font_point_size, QFont.Weight.Medium)
        header_bg = QBrush(COLOR_WIDE_HEADER)
        ctrl_header_bg = QBrush(COLOR_CONTROL_HEADER)
        ctrl_bg = QBrush(COLOR_CONTROL)
        ctrl_ink = QBrush(COLOR_ACCENT)

        for column in range(len(wide.columns)):
            blank = QTableWidgetItem("")
            blank.setBackground(header_bg)
            view.setItem(0, column, blank)
        for start, end, gene in wide.merge_spans():
            span = end - start + 1
            if span > 1:
                view.setSpan(0, start, 1, span)
            item = QTableWidgetItem(gene)
            item.setFont(gene_font)
            item.setBackground(header_bg)
            item.setTextAlignment(
                Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignVCenter
            )
            view.setItem(0, start, item)

        for column, group in enumerate(wide.group_header):
            item = QTableWidgetItem(group)
            item.setFont(group_font)
            item.setTextAlignment(
                Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignVCenter
            )
            if column in control_columns:
                item.setBackground(ctrl_header_bg)
                item.setForeground(ctrl_ink)
            else:
                item.setBackground(header_bg)
            view.setItem(1, column, item)

        for offset, values in enumerate(wide.rows):
            row = self.WIDE_HEADER_ROWS + offset
            for column, value in enumerate(values):
                item = QTableWidgetItem("" if value is None else f"{value:.4f}")
                item.setTextAlignment(
                    Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
                )
                if column in control_columns:
                    item.setBackground(ctrl_bg)
                view.setItem(row, column, item)

        self._fit_wide_table_columns()
        self._fit_result_tables()
        QTimer.singleShot(0, self._refit_tables)
        self.wide_hint.setText(
            f"{len(wide.columns)} 列 × {len(wide.rows)} 行  ·  对照 {control}"
        )

    def _fit_wide_table_columns(self) -> None:
        if not hasattr(self, "wide_view") or self.wide_view.columnCount() == 0:
            return
        view = self.wide_view
        view.resizeColumnsToContents()
        for col in range(view.columnCount()):
            view.setColumnWidth(col, max(84, view.columnWidth(col) + 22))

    def _fit_table_to_rows(self, table: QTableWidget, *, empty_height: int = 84) -> None:
        """按行数撑开表格并预留横向滚动条高度，杜绝滚动条压到最后一行数字。"""
        rows = table.rowCount()
        if rows == 0:
            table.setMinimumHeight(empty_height)
            table.setMaximumHeight(16777215)
            return
        row_height = self._table_row_height()
        for row in range(rows):
            table.setRowHeight(row, row_height)
        extra = 4
        header = table.horizontalHeader()
        if header is not None and header.isVisible():
            extra += max(header.height(), header.sizeHint().height())
        bar = table.horizontalScrollBar()
        total_col_w = sum(table.columnWidth(c) for c in range(table.columnCount()))
        viewport_w = table.viewport().width()
        needs_hbar = (bar is not None and bar.isVisible()) or (
            viewport_w > 0 and total_col_w > viewport_w
        )
        if needs_hbar:
            bar_h = bar.sizeHint().height() if bar is not None else 10
            extra += max(14, bar_h + 6)
        height = row_height * rows + extra
        table.setMinimumHeight(height)
        table.setMaximumHeight(height)
        table.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

    def _fit_result_tables(self) -> None:
        if hasattr(self, "wide_view"):
            self._fit_wide_table_columns()
            self._fit_table_to_rows(self.wide_view)
        if hasattr(self, "summary_table"):
            self._fit_table_to_rows(self.summary_table)

    def _fit_summary_table_columns(self) -> None:
        """按比例均匀分配分组汇总列宽，避免末列标准差占据半张表。"""
        if not hasattr(self, "summary_table"):
            return
        table = self.summary_table
        cols = table.columnCount()
        if cols != len(SUMMARY_COLUMNS):
            return
        table.resizeColumnsToContents()
        natural = [max(56, table.columnWidth(c) + 22) for c in range(cols)]
        avail = table.viewport().width() - 2
        if avail <= 0 or sum(natural) >= avail:
            for c, w in enumerate(natural):
                table.setColumnWidth(c, w)
            return
        weights = (0.22, 0.28, 0.10, 0.20, 0.20)
        widths = [max(natural[i], int(avail * weights[i])) for i in range(cols)]
        diff = avail - sum(widths)
        if diff > 0:
            widths[1] += diff
        for c, w in enumerate(widths):
            table.setColumnWidth(c, w)

    def _populate_summary_table(self) -> None:
        result = self.result
        table = self.summary_table
        table.clearContents()
        if result is None:
            table.setRowCount(0)
            return
        pairs = [(target, group) for target in result.targets for group in result.groups]
        table.setRowCount(len(pairs))
        for row, (target, group) in enumerate(pairs):
            stat = result.stat(target, group)
            texts = (
                target,
                group,
                str(stat.n) if stat else "0",
                f"{stat.mean:.4f}" if stat and stat.mean is not None else "-",
                f"{stat.sd:.4f}" if stat and stat.sd is not None else "-",
            )
            for column, text in enumerate(texts):
                item = QTableWidgetItem(text)
                if column >= 2:
                    item.setTextAlignment(
                        Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignVCenter
                    )
                table.setItem(row, column, item)
        self._fit_summary_table_columns()
        self._fit_result_tables()
        QTimer.singleShot(0, self._refit_tables)

    def _show_warnings(self) -> None:
        messages: list[str] = []
        if self.plate is not None:
            messages.extend(self.plate.warnings)
        if self.result is not None:
            messages.extend(self.result.warnings)
        has_warnings = bool(messages)
        if has_warnings:
            self.warning_view.setPlainText("\n".join(f"· {text}" for text in messages))
        else:
            self.warning_view.setPlainText("无异常")
        if hasattr(self, "_warning_box"):
            self._warning_box.setVisible(has_warnings)
        if hasattr(self, "_healthy_row"):
            self._healthy_row.setVisible(not has_warnings)

    def collect_alerts(self) -> list[str]:
        """需要顶到摘要行旁边的高危提示：结果作废、拆分歧义、方向不一致、降级、整个生物学重复出局。

        普通说明（如「没有发现需要拆分的生物学重复」）不算，免得警告条天天亮着。
        """
        alerts: list[str] = []
        if self._results_stale:
            alerts.append(STALE_RESULT_MESSAGE)
        if self.split_report is not None:
            alerts.extend(
                text for text in self.split_report.warnings if text != NO_SPLIT_NEEDED
            )
        if self.result is not None:
            alerts.extend(
                text for text in self.result.warnings
                if text.startswith((MISSING_REFERENCE_PREFIX, SPLIT_DROPOUT_PREFIX))
            )
        return alerts

    def _update_alerts(self) -> None:
        alerts = self.collect_alerts()
        self.alert_banner.setVisible(bool(alerts))
        if alerts:
            if len(alerts) == 1:
                self.alert_banner.setText(alerts[0])
            else:
                self.alert_banner.setText(
                    f"需要注意（{len(alerts)} 条）  ·  " + "  /  ".join(alerts)
                )
        else:
            self.alert_banner.clear()

    def _mark_dirty(self) -> None:
        """配置变了但没重算时作废旧结果；不自动触发计算，避免中间态报错。"""
        if self.result is None:
            return
        self._results_stale = True
        self._update_alerts()
        self._update_actions()
        self.statusBar().showMessage(STALE_RESULT_MESSAGE, 6000)

    def _update_actions(self) -> None:
        loaded = self.plate is not None
        computed = self.wide is not None and not self._results_stale
        split_on = self.split_check.isChecked()
        use_max_cycle = self._undetected_policy() == "max_cycle"
        self.run_info_btn.setEnabled(loaded and bool(self.plate.run_info))
        self.calc_btn.setEnabled(loaded)
        self.calc_btn.setText("重新计算" if self._results_stale else "开始计算")
        btn_style = "primaryButtonStale" if self._results_stale else "primaryButton"
        if self.calc_btn.objectName() != btn_style:
            self.calc_btn.setObjectName(btn_style)
            self.calc_btn.style().unpolish(self.calc_btn)
            self.calc_btn.style().polish(self.calc_btn)
        for widget in (
            self.split_check, self.move_up_btn, self.move_down_btn, self.regroup_btn,
            self.check_all_btn, self.check_none_btn, self.check_valid_btn, self.sort_combo,
        ):
            widget.setEnabled(loaded)
        self.direction_combo.setEnabled(loaded and split_on)
        self.max_cycle_spin.setEnabled(use_max_cycle)
        self.merge_check.setEnabled(loaded)
        for widget in (self.copy_all_btn, self.copy_values_btn, self.export_btn):
            widget.setEnabled(computed)

    # ------------------------------------------------------------------ 槽与异常

    def _guard(self, action: Callable[[], object]) -> bool:
        """统一异常出口：业务异常用 warning，未预期异常用 critical，都不让程序崩。"""
        try:
            action()
            return True
        except (ReaderError, AnalysisError, ExportError) as exc:
            QMessageBox.warning(self, "无法继续", str(exc))
        except Exception as exc:  # noqa: BLE001 - 兜底，保证窗口不被异常带走
            QMessageBox.critical(
                self, "出现未预期的错误", f"{type(exc).__name__}：{exc}"
            )
        return False

    def _on_browse(self) -> None:
        start_dir = os.path.dirname(self.plate.file_path) if self.plate else ""
        path, _ = QFileDialog.getOpenFileName(
            self, "选择 qPCR 下机 Excel 文件", start_dir, EXCEL_FILTER
        )
        if path:
            self._guard(lambda: self.load_file(path))

    def _on_show_run_info(self) -> None:
        if self.plate is None or not self.plate.run_info:
            return
        RunInfoDialog(self.plate.run_info, self).exec()

    def _on_calculate(self) -> None:
        self._guard(self.run_analysis)

    def _on_export(self) -> None:
        if self.result is None:
            QMessageBox.warning(self, "无法继续", "还没有结果可导出，请先点「开始计算」。")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "导出分析结果", self.default_export_path(), "Excel 文件 (*.xlsx)"
        )
        if not path:
            return
        if not self._guard(lambda: self.export_to(path)):
            return
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Information)
        box.setWindowTitle("导出成功")
        box.setText(f"结果已导出到：\n{path}")
        open_btn = box.addButton("打开所在文件夹", QMessageBox.ButtonRole.ActionRole)
        box.addButton("关闭", QMessageBox.ButtonRole.AcceptRole)
        box.exec()
        if box.clickedButton() is open_btn:
            QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(os.path.abspath(path))))

    # ------------------------------------------------------------------ 拖放支持

    @staticmethod
    def _excel_path_from(event: QDropEvent | QDragEnterEvent) -> str | None:
        mime = event.mimeData()
        if not mime.hasUrls():
            return None
        for url in mime.urls():
            path = url.toLocalFile()
            if path and path.lower().endswith(EXCEL_SUFFIXES):
                return path
        return None

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if self._excel_path_from(event) is not None:
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:
        path = self._excel_path_from(event)
        if path is None:
            event.ignore()
            return
        event.acceptProposedAction()
        self._guard(lambda: self.load_file(path))
