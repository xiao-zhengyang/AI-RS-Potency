import json
from pathlib import Path

from PySide6 import QtWidgets as W
from PySide6.QtCore import Qt
from PySide6.QtGui import QPixmap

from . import data

STYLE = """
QWidget {color:#233a51;font-family:"Microsoft YaHei UI","Microsoft YaHei","Noto Sans CJK SC","Noto Sans CJK JP";font-size:13px;}
QMainWindow, QDialog {background:#f4f7fb;}
QFrame#panel, QScrollArea, QGroupBox, QTabWidget::pane {background:white;border:1px solid #dce5ed;border-radius:9px;}
QGroupBox {padding:16px 6px 7px;margin-top:13px;font-weight:600;}
QGroupBox::title {subcontrol-origin:margin;left:11px;color:#164671;background:white;padding:1px 5px;}
QLabel#title {font-size:22px;font-weight:bold;color:#183854;}
QLabel#context {font-size:14px;color:#4b6077;padding-left:12px;}
QLabel#scope {font-size:13px;background:#eef6fb;color:#17527d;border-radius:6px;padding:10px 14px;font-weight:600;}
QLabel#notice {color:#875521;background:#fff7e9;padding:8px 10px;border-radius:5px;}
QLabel#metrics {color:#314e66;font-size:13px;}
QLabel#section {font-size:16px;font-weight:bold;color:#163e65;}
QLabel#note {color:#546d84;line-height:150%;}
QLabel#tag {color:#1364b2;background:#e8f2ff;border-radius:5px;padding:5px 8px;font-weight:600;}
QPushButton {border:1px solid #cbd8e6;padding:6px 10px;background:white;border-radius:6px;font-weight:500;}
QPushButton:hover {background:#eff6ff;border-color:#73a6de;}
QPushButton:pressed {background:#cfe4fd;}
QPushButton#primary {background:#1566b7;border:1px solid #1566b7;color:white;font-weight:600;padding:8px 15px;}
QPushButton#primary:hover {background:#0956a2;}
QPushButton:disabled {color:#91a4b6;}
QLineEdit, QComboBox, QPlainTextEdit, QTextBrowser,QListWidget,QTableWidget,QDoubleSpinBox {background:white;border:1px solid #cddae7;border-radius:5px;padding:5px;selection-color:white;selection-background-color:#286dba;}
QLineEdit:focus,QPlainTextEdit:focus,QComboBox:focus {border-color:#2b77c8;}
QTableWidget {gridline-color:#e3eaf2;alternate-background-color:#f5f8fc;padding:0;}
QHeaderView::section {background:#e7eff7;border:none;border-right:1px solid white;border-bottom:1px solid white;padding:6px;font-weight:bold;}
QTabBar::tab {background:#e6eef6;color:#465f7a;border:1px solid #dce6f1;padding:9px 8px;border-top-left-radius:6px;border-top-right-radius:6px;margin-right:2px;}
QTabBar::tab:selected {background:white;color:#105da9;border-bottom:3px solid #2476c5;font-weight:bold;}
QTabBar::tab:hover {background:#f3f9ff;}
QSplitter::handle {background:transparent;}
QCheckBox, QRadioButton {spacing:6px;padding:2px;}
QCheckBox::indicator {width:16px;height:16px;}
QToolTip {background:#163956;color:white;padding:5px;}
QListWidget::item {padding:4px 5px;}
QListWidget::item:selected {background:#dceefe;color:#124577;border-radius:3px;}
QTextBrowser#details {border:1px solid #dce7f0;background:#f8fbfe;padding:8px;color:#314b64;}
QTextBrowser#paper {padding:4px 12px;border:1px solid #dce5ed;}
QTabBar::tab {min-width:63px;}
QScrollBar:vertical {width:11px;background:#f5f7fb;margin:0px;}
QScrollBar::handle:vertical {min-height:25px;background:#ccd8e2;border-radius:4px;margin:1px;}
QScrollBar::add-line:vertical,QScrollBar::sub-line:vertical {height:0;}
QScrollArea {border:0px;}
QComboBox {padding:6px 8px;}
QCheckBox:disabled {color:#788aa1;}
"""


def label(s, role="note"):
    l = W.QLabel(s)
    l.setObjectName(role)
    l.setWordWrap(True)
    l.setTextFormat(Qt.PlainText)
    l.setTextInteractionFlags(Qt.TextSelectableByMouse)
    return l


def button(s, cb, primary=False):
    b = W.QPushButton(s)
    b.setCursor(Qt.PointingHandCursor)
    if primary:
        b.setObjectName("primary")
    b.clicked.connect(lambda checked=False: cb())
    return b


def combo(seq=()):
    w = W.QComboBox()
    w.addItems(seq)
    w.setSizeAdjustPolicy(W.QComboBox.AdjustToMinimumContentsLengthWithIcon)
    w.setMinimumContentsLength(6)
    return w


def line(hint=""):
    w = W.QLineEdit()
    w.setPlaceholderText(hint)
    return w


def bar(*items):
    w = W.QWidget()
    l = W.QHBoxLayout(w)
    l.setContentsMargins(0, 0, 0, 0)
    for item in items:
        if item is None:
            l.addStretch()
        else:
            l.addWidget(item)
    return w


def group(parent, title):
    box = W.QGroupBox(title)
    parent.addWidget(box)
    l = W.QVBoxLayout(box)
    l.setSpacing(9)
    return l


class Mapping(W.QDialog):
    def __init__(self, source, headers, parent):
        super().__init__(parent)
        self.resize(620, 580)
        self.setWindowTitle("核对列对应关系")
        l = W.QVBoxLayout(self)
        l.addWidget(label(source, "section"))
        l.addWidget(
            label(
                "每行对应一块板。必填 Project、RS Lot、AMP、Date、RS EC50。可将多列映射为 AC EC50。选择“自定义因子”保留额外批号列。"
            )
        )
        self.headers = headers
        self.opts = ["忽略", "自定义因子"] + data.CORE + data.META
        self.boxes = []
        grid = W.QTableWidget(len(headers), 2)
        grid.setHorizontalHeaderLabels(["底表列名", "标准字段"])
        grid.horizontalHeader().setSectionResizeMode(W.QHeaderView.Stretch)
        for i, h in enumerate(headers):
            grid.setItem(i, 0, W.QTableWidgetItem(h))
            b = combo(self.opts)
            b.setCurrentText(("自定义因子" if h.startswith("Factor:") else data.field(h)) or "忽略")
            self.boxes.append(b)
            grid.setCellWidget(i, 1, b)
            grid.setRowHeight(i, 36)
        grid.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        l.addWidget(grid)
        l.addWidget(
            label(
                "可选 AI 辅助只复制列名与标准字段。将提示词发给获准的 AI，再粘贴 JSON 字段列表。请先核对列名中是否含敏感信息。"
            )
        )
        l.addWidget(
            bar(
                button("复制表头提示词", self.prompt),
                button("粘贴 AI 映射", self.apply),
                None,
                button("取消", self.reject),
                button("确认", self.accept, True),
            )
        )

    def prompt(self):
        p = (
            "请按原顺序将下面每一个 Excel 表头映射到候选字段之一。额外试剂批号用自定义因子，不确定用忽略。只输出同长度 JSON 字符串数组。候选字段 "
            + json.dumps(self.opts, ensure_ascii=False)
            + "。表头 "
            + json.dumps(self.headers, ensure_ascii=False)
        )
        W.QApplication.clipboard().setText(p)

    def apply(self):
        try:
            raw = (
                W.QApplication.clipboard().text().strip().removeprefix("```json").removesuffix("```")
            )
            vals = json.loads(raw)
            if (
                not isinstance(vals, list)
                or len(vals) != len(self.boxes)
                or any(v not in self.opts for v in vals)
            ):
                raise ValueError()
            for b, v in zip(self.boxes, vals):
                b.setCurrentText(v)
        except ValueError:
            W.QMessageBox.warning(
                self, "映射错误", "请复制仅含候选字段、数量与列数相同的 JSON 数组。"
            )

    def columns(self):
        return [
            (
                "Factor:" + h.removeprefix("Factor:")
                if b.currentIndex() == 1
                else b.currentText()
                if b.currentIndex() > 1
                else ""
            )
            for b, h in zip(self.boxes, self.headers)
        ]


class Viewer(W.QScrollArea):
    def __init__(self):
        super().__init__()
        self.img = W.QLabel()
        self.setWidget(self.img)
        self.setAlignment(Qt.AlignCenter)
        self.pic = QPixmap()
        self.scale = None
        self.start = None
        self.viewport().setCursor(Qt.OpenHandCursor)

    def load(self, b):
        self.pic = QPixmap()
        self.pic.loadFromData(b)
        self.zoom()

    def zoom(self, v=None):
        self.scale = v
        if not self.pic.isNull():
            size = self.pic.size() * v if v else self.viewport().size()
            pm = self.pic.scaled(size, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self.img.setPixmap(pm)
            self.img.resize(pm.size())

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if self.scale is None:
            self.zoom()

    def wheelEvent(self, e):
        if not self.pic.isNull():
            self.zoom(
                max(
                    0.1,
                    min(
                        5,
                        self.img.width()
                        / self.pic.width()
                        * (1.14 if e.angleDelta().y() > 0 else 1 / 1.14),
                    ),
                )
            )

    def mousePressEvent(self, e):
        self.start = e.position()
        self.viewport().setCursor(Qt.ClosedHandCursor)

    def mouseMoveEvent(self, e):
        if self.start is None:
            return
        diff = self.start - e.position()
        self.start = e.position()
        for v, scroll in zip(
            [diff.x(), diff.y()], [self.horizontalScrollBar(), self.verticalScrollBar()]
        ):
            scroll.setValue(scroll.value() + int(v))

    def mouseReleaseEvent(self, e):
        self.start = None
        self.viewport().setCursor(Qt.OpenHandCursor)

    def mouseDoubleClickEvent(self, e):
        self.zoom(1 if self.scale is None else None)

    def save(self):
        if self.pic.isNull():
            return
        path = W.QFileDialog.getSaveFileName(self, "图片另存为", "Figure.png", "PNG (*.png)")[0]
        if path:
            Path(path).write_bytes(self.raw)
