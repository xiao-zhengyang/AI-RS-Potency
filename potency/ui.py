import json
import re
import sys
from datetime import datetime
from pathlib import Path

from PySide6 import QtWidgets as W
from PySide6.QtCore import QStandardPaths, Qt
from PySide6.QtGui import QColor

from . import VERSION, analysis, data, plots, report
from .widgets import STYLE, Mapping, Viewer, bar, button, combo, group, label, line


def checked(b):
    return b.checkState() == Qt.Checked


def rowname(key):
    return "   /   ".join(v for v in key[2:] if v)


def ident(key):
    return json.dumps(key, ensure_ascii=False)


def multi(hint, h=88):
    w = W.QPlainTextEdit()
    w.setPlaceholderText(hint)
    w.setFixedHeight(h)
    return w


def form(parent):
    f = W.QFormLayout()
    f.setVerticalSpacing(7)
    f.setFieldGrowthPolicy(W.QFormLayout.AllNonFixedFieldsGrow)
    parent.addLayout(f)
    return f


class Window(W.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("AI-RS-Potency")
        self.resize(1370, 865)
        self.setMinimumSize(1040, 680)
        self.db = (
            Path(QStandardPaths.writableLocation(QStandardPaths.AppLocalDataLocation))
            / "projects.sqlite3"
        )
        self.rows = []
        self.init_rows = []
        self.cfg = {}
        self.results = {}
        self.cache = {}
        self.reviews = {}
        self.key = None
        self.groups = {}
        self.busy = False
        self.dirty = False
        self.setAcceptDrops(True)
        root = W.QWidget()
        self.setCentralWidget(root)
        l = W.QVBoxLayout(root)
        l.setContentsMargins(14, 12, 14, 4)
        l.setSpacing(12)
        frame = W.QFrame()
        frame.setObjectName("panel")
        head = W.QHBoxLayout(frame)
        head.setContentsMargins(16, 10, 16, 10)
        title = label("AI-RS-Potency", "title")
        title.setWordWrap(False)
        head.addWidget(title)
        head.addWidget(label("活性 RS 再评估", "tag"))
        head.addStretch()
        for t, f in [
            ("新建", self.reset),
            ("打开项目", self.open),
            ("保存项目", self.save),
            ("历史底表", self.history),
        ]:
            head.addWidget(button(t, f))
        l.addWidget(frame)
        self.split = W.QSplitter()
        self.split.setHandleWidth(12)
        self.split.setChildrenCollapsible(False)
        l.addWidget(self.split, 1)
        self.tabs = W.QTabWidget()
        self.tabs.setMinimumWidth(462)
        self.split.addWidget(self.tabs)
        self.right = W.QStackedWidget()
        self.split.addWidget(self.right)
        self.split.setSizes([490, 820])
        self.make_input()
        self.make_config()
        self.make_options()
        self.make_analysis()
        self.make_report()
        self.make_views()
        self.tabs.currentChanged.connect(self.switch)
        self.variant.hide()
        self.table.itemChanged.connect(self.edit)
        self.project.currentIndexChanged.connect(self.select_lot)
        self.lot.currentIndexChanged.connect(self.select_target)
        self.target.currentIndexChanged.connect(self.target_changed)
        for w in [self.origin, self.end, self.prev, self.unit]:
            w.textEdited.connect(self.invalidate)
        self.platform.currentIndexChanged.connect(self.invalidate)
        self.statusBar().addPermanentWidget(label("离线计算    v" + VERSION))
        self.refresh()

    def page(self, t):
        scroll = W.QScrollArea()
        scroll.setFrameShape(W.QFrame.NoFrame)
        scroll.setWidgetResizable(True)
        w = W.QWidget()
        w.setStyleSheet("QWidget#sheet{background:white;}")
        w.setObjectName("sheet")
        layout = W.QVBoxLayout(w)
        layout.setContentsMargins(14, 13, 14, 14)
        layout.setSpacing(10)
        scroll.setWidget(w)
        self.tabs.addTab(scroll, t)
        return layout

    def pane(self):
        w = W.QFrame()
        w.setObjectName("panel")
        l = W.QVBoxLayout(w)
        l.setContentsMargins(14, 12, 14, 14)
        l.setSpacing(10)
        self.right.addWidget(w)
        return l

    def make_input(self):
        l = self.page("1  导入")
        l.addWidget(label("标准底表", "section"))
        l.addWidget(
            label(
                "从整理好的 Excel 开始。拖入一个或多个文件，或直接粘贴带表头的区域。每行对应一块独立分析板。"
            )
        )
        g = group(l, "导入与追加")
        g.addWidget(
            bar(
                button("选择 Excel / CSV", self.import_files, True),
                button("下载空白模板", lambda: self.export_xlsx(True)),
            )
        )
        self.paste = multi("粘贴 Excel 数据（首行为字段名）", 130)
        g.addWidget(self.paste)
        g.addWidget(
            bar(button("识别粘贴数据", self.from_paste), button("清空输入", self.paste.clear))
        )
        self.mapalways = W.QCheckBox("每次确认列映射，可用 AI 辅助整理表头")
        g.addWidget(self.mapalways)
        g = group(l, "底表管理")
        g.addWidget(
            label(
                "在右侧双击修改单元格。记录需排除时，在 Exclude 列填写原因。疑似重复记录以浅橙色显示。"
            )
        )
        g.addWidget(
            bar(
                button("标记排除", self.exclude),
                button("导出底表", self.export_xlsx),
                button("加载演示", self.demo),
            )
        )
        self.validate_label = label("")
        g.addWidget(self.validate_label)
        l.addStretch()
        l.addWidget(button("校验底表并选择项目", self.accept_data, True))

    def make_config(self):
        l = self.page("2  项目")
        g = group(l, "选择项目")
        self.project = combo()
        self.lot = combo()
        f = form(g)
        f.addRow("项目编号", self.project)
        f.addRow("RS 批号", self.lot)
        self.info = label("")
        g.addWidget(self.info)
        g = group(l, "评估周期与方法")
        f = form(g)
        self.origin = line("YYYY-MM-DD")
        self.prev = line("留空表示初次评估")
        self.end = line("默认最后检测日")
        self.unit = line()
        self.unit.setText("ng/mL")
        self.assay = line()
        self.assay.setText("ELISA Binding")
        self.platform = combo(["项目专属方案", "平台通用方案"])
        for title, w in [
            ("分装日期", self.origin),
            ("上次评估日（含）", self.prev),
            ("本次评估日（含）", self.end),
            ("EC50 单位", self.unit),
            ("活性方法", self.assay),
            ("方案类型", self.platform),
        ]:
            f.addRow(title, w)
        g.addWidget(
            label(
                "生产日期与分装日期按同一基准处理。上次评估日之后为新增数据，之前及当日为历史数据。"
            )
        )
        g = group(l, "Word 背景信息")
        self.protocol = line("输入方案编号")
        self.zh = line("中文方案名称")
        self.en = line("英文方案名称")
        for w in [self.protocol, self.zh, self.en]:
            g.addWidget(w)
        l.addStretch()
        l.addWidget(button("确认项目，设置各靶点", lambda: self.tabs.setCurrentIndex(2), True))

    def make_options(self):
        l = self.page("3  确认")
        self.target = combo()
        l.addWidget(label("按 AMP 与靶点设置", "section"))
        l.addWidget(self.target)
        self.counts = label("")
        l.addWidget(self.counts)
        g = group(l, "候选因子")
        self.factors = W.QListWidget()
        self.factors.setFixedHeight(144)
        g.addWidget(self.factors)
        self.factors.itemChanged.connect(self.invalidate)
        self.child = combo()
        self.parent_factor = combo()
        g.addWidget(bar(self.child, label("嵌套于"), self.parent_factor))
        self.backward = W.QCheckBox("另算反向筛选模型（保留 Days）")
        g.addWidget(self.backward)
        g = group(l, "统计参数")
        self.mode = combo(data.MODES)
        self.newmode = combo(data.MODES)
        self.axis = combo(["Days from Aliquot Date", "Days from Manufacturing Date", "Test Date"])
        self.dist = combo(["正态分布", "对数正态分布"])
        self.confidence = W.QDoubleSpinBox()
        self.coverage = W.QDoubleSpinBox()
        for w in [self.confidence, self.coverage]:
            w.setRange(1, 99.99)
            w.setSuffix(" %")
        self.runs = line("可留空，优先使用 Run ID")
        self.reason = line("手动修订次数时请填写依据")
        f = form(g)
        for name, w in [
            ("全期控制图", self.mode),
            ("新增控制图", self.newmode),
            ("控制图横轴", self.axis),
            ("历史容忍区间", self.dist),
            ("置信度 / 覆盖率", bar(self.confidence, self.coverage)),
            ("检测次数修订", self.runs),
            ("修订说明", self.reason),
        ]:
            f.addRow(name, w)
        for w in [self.child, self.parent_factor, self.mode, self.newmode, self.axis, self.dist]:
            w.currentIndexChanged.connect(self.invalidate)
        self.backward.toggled.connect(self.invalidate)
        for w in [self.confidence, self.coverage]:
            w.valueChanged.connect(self.invalidate)
        for w in [self.runs, self.reason]:
            w.textEdited.connect(self.invalidate)
        l.addWidget(button("一键分析本批号全部靶点", self.analyze, True))
        l.addStretch()

    def make_analysis(self):
        l = self.page("4  分析")
        self.which = combo()
        self.which.currentIndexChanged.connect(self.show_result)
        l.addWidget(bar(self.which, button("重新计算", self.analyze)))
        self.reco = label("请先完成数据确认。", "tag")
        l.addWidget(self.reco)
        g = group(l, "模型比较   /   Days")
        self.model = combo()
        g.addWidget(self.model)
        self.model.currentIndexChanged.connect(self.change_model)
        self.metrics = label("")
        g.addWidget(self.metrics)
        g = group(l, "点选预览，勾选纳入报告")
        self.selection = W.QListWidget()
        self.selection.setMinimumHeight(188)
        self.selection.currentRowChanged.connect(self.show_pic)
        self.selection.itemChanged.connect(self.update_review)
        g.addWidget(self.selection)
        g.addWidget(
            bar(
                button("按建议勾选", self.apply_rec),
                button("选择全部", lambda: self.check_all(True)),
                button("取消全选", lambda: self.check_all(False)),
            )
        )
        self.notes = label("")
        l.addWidget(self.notes)
        self.discussion = multi("可填写本靶点的选择依据和中英文解释")
        self.discussion.textChanged.connect(self.update_review)
        l.addWidget(self.discussion)
        l.addWidget(button("进入报告审核", lambda: self.tabs.setCurrentIndex(4), True))
        l.addStretch()

    def make_report(self):
        l = self.page("5  报告")
        g = group(l, "独立中英文 Word")
        self.base = []
        for i, t in enumerate(report.BASE):
            b = W.QCheckBox(t)
            b.setChecked(True)
            self.base.append(b)
            if i % 2:
                g.addWidget(bar(self.base[i - 1], b))
        self.included = label("")
        g.addWidget(self.included)
        g = group(l, "分析员结论")
        g.addWidget(
            label(
                "手动填写，或选择以下语句逐条插入并修改。请核对各靶点适用性，程序不会判断标准品能否继续使用。"
            )
        )
        self.template = combo([t[0] for t in report.TEMPLATES])
        g.addWidget(bar(self.template, button("追加中英文", self.add_phrase)))
        self.conclusion = multi("请输入人工审核后的结论。", 150)
        g.addWidget(self.conclusion)
        self.approved = W.QCheckBox("已核对数据、统计方案、图表及结论")
        l.addWidget(self.approved)
        self.approved.setEnabled(False)
        l.addWidget(
            bar(button("更新预览", self.preview), button("生成 Word", self.export_word, True))
        )
        l.addWidget(button("保存图表与分析记录", self.export_bundle))
        l.addStretch()
        for b in self.base:
            b.toggled.connect(self.unapprove)
        self.conclusion.textChanged.connect(self.unapprove)
        for w in [self.assay, self.protocol, self.zh, self.en]:
            w.textChanged.connect(self.unapprove)

    def make_views(self):
        l = self.pane()
        self.data_title = label("数据预览", "section")
        l.addWidget(self.data_title)
        self.grid_stack = W.QStackedWidget()
        l.addWidget(self.grid_stack)
        empty = W.QFrame()
        v = W.QVBoxLayout(empty)
        v.setContentsMargins(35, 30, 35, 30)
        v.addStretch()
        for t, role in [
            ("从一份底表开始", "title"),
            ("支持 XLSX、CSV 和 Excel 区域粘贴", "note"),
            ("必填字段", "section"),
            ("Project      RS Lot      AMP      Date      RS EC50", "tag"),
            ("AC 可用斜杠分隔或拆成多列。试剂批次请优先用文本格式。", "note"),
        ]:
            q = label(t, role)
            q.setAlignment(Qt.AlignCenter)
            v.addWidget(q)
        v.addSpacing(16)
        v.addWidget(bar(None, button("体验双靶点示例", self.demo, True), None))
        v.addStretch()
        self.grid_stack.addWidget(empty)
        self.table = W.QTableWidget()
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(W.QAbstractItemView.SelectItems)
        self.grid_stack.addWidget(self.table)
        l = self.pane()
        self.pic_name = label("图表预览", "section")
        self.variant = combo()
        self.variant.currentIndexChanged.connect(self.change_image)
        l.addWidget(bar(self.pic_name, None, self.variant))
        self.viewer = Viewer()
        l.addWidget(self.viewer, 1)
        l.addWidget(
            bar(
                button("适应窗口", self.viewer.zoom),
                button("100%", lambda: self.viewer.zoom(1)),
                button("复制图片", lambda: W.QApplication.clipboard().setPixmap(self.viewer.pic)),
                button("另存为", self.viewer.save),
                None,
                button("保存全部", self.export_bundle),
            )
        )
        self.details = W.QTextBrowser()
        self.details.setMaximumHeight(165)
        l.addWidget(self.details)
        l = self.pane()
        l.addWidget(label("报告内容预览    /    分页以 Word 为准", "section"))
        self.html = W.QTextBrowser()
        self.html.setOpenLinks(False)
        l.addWidget(self.html)

    def warning(self, e):
        W.QMessageBox.warning(self, "请检查", str(e))

    def unapprove(self, *_):
        self.approved.setChecked(False)
        self.approved.setEnabled(False)
        self.html.clear()
        self.dirty = True
        if self.tabs.currentIndex() == 4:
            self.included.setText("内容已变更，请点击“更新预览”后审核。")

    def invalidate(self, *_):
        if self.busy:
            return
        self.results.clear()
        self.cache.clear()
        self.reviews.clear()
        self.unapprove()
        self.busy = True
        self.which.clear()
        self.selection.clear()
        self.model.clear()
        self.variant.clear()
        self.variant.hide()
        self.busy = False
        self.pic_name.setText("图表预览")
        self.conclusion.clear()
        self.viewer.img.clear()
        self.viewer.pic = self.viewer.pic.__class__()
        self.discussion.clear()
        self.notes.clear()
        self.metrics.clear()
        self.details.clear()
        self.reco.setText("请在第 3 步确认参数后重新计算。")
        self.dirty = True

    def switch(self, i):
        self.right.setCurrentIndex(0 if i < 3 else i - 2)
        self.table.setEditTriggers(
            W.QAbstractItemView.DoubleClicked | W.QAbstractItemView.EditKeyPressed
            if i == 0
            else W.QAbstractItemView.NoEditTriggers
        )
        self.filter_grid()
        if i == 4:
            self.preview()

    def filter_grid(self):
        page = self.tabs.currentIndex()
        if page >= 3:
            return
        n = 0
        for j, r in enumerate(self.rows):
            k = (r.get("Project"), r.get("RS Lot"), r.get("AMP"), r.get("Target", ""))
            show = page == 0 or (
                not r.get("Exclude") and (k == self.key if page == 2 else k[:2] == self.pair())
            )
            self.table.setRowHidden(j, not show)
            n += show
        self.data_title.setText(f"底表预览     {n} 行" + ("    只读" if page else ""))

    def refresh(self):
        self.busy = True
        self.table.setUpdatesEnabled(False)
        self.cols = data.headers(self.rows)
        self.table.clear()
        self.table.setColumnCount(len(self.cols))
        self.table.setHorizontalHeaderLabels(self.cols)
        self.table.setRowCount(len(self.rows))
        dups = set(data.duplicate_indices(self.rows))
        for i, r in enumerate(self.rows):
            for j, k in enumerate(self.cols):
                item = W.QTableWidgetItem(r.get(k, ""))
                if k == "Source":
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                if r.get("Exclude"):
                    item.setForeground(QColor("#8a97a2"))
                elif i in dups:
                    item.setBackground(QColor("#ffedcb"))
                self.table.setItem(i, j, item)
        self.table.resizeColumnsToContents()
        self.table.setUpdatesEnabled(True)
        self.busy = False
        self.grid_stack.setCurrentIndex(int(bool(self.rows)))
        self.validate_label.setText(
            f"共 {len(self.rows)} 行，排除 {sum(bool(r.get('Exclude')) for r in self.rows)} 行，疑似重复 {len(dups)} 行。"
        )
        self.filter_grid()

    def edit(self, item):
        if self.busy:
            return
        self.rows[item.row()][self.cols[item.column()]] = item.text().strip()
        self.clear_groups()
        self.validate_label.setText("底表已修改，请重新校验。")

    def exclude(self):
        indexes = {i.row() for i in self.table.selectedIndexes()}
        if not indexes:
            return
        text, ok = W.QInputDialog.getText(self, "排除记录", "排除原因（留空恢复选中行）")
        if ok:
            for i in indexes:
                self.rows[i]["Exclude"] = text.strip()
            self.clear_groups()
            self.refresh()

    def clear_groups(self):
        self.invalidate()
        self.groups = {}
        self.key = None
        self.cfg = {}
        self.info.clear()
        self.counts.clear()
        self.busy = True
        self.project.clear()
        self.lot.clear()
        self.target.clear()
        self.factors.clear()
        self.child.clear()
        self.parent_factor.clear()
        self.busy = False

    def import_table(self, tables):
        records = []
        for src, table in tables.items():
            if not table:
                continue
            h = table[0]
            cols = [data.field(v) for v in h]
            if (
                self.mapalways.isChecked()
                or not set(data.REQUIRED) <= set(cols)
                or any(v and not k for v, k in zip(h, cols))
            ):
                dlg = Mapping(src, h, self)
                if not dlg.exec():
                    return
                cols = dlg.columns()
            records += data.parse(table, src, cols)
        if not records:
            raise ValueError("没有数据行")
        self.rows.extend(records)
        self.init_rows.extend([r.copy() for r in records])
        self.clear_groups()
        self.refresh()
        self.tabs.setCurrentIndex(0)

    def from_paste(self):
        try:
            self.import_table({"Paste": data.read_text(self.paste.toPlainText())})
        except Exception as e:
            self.warning(e)

    def import_files(self, files=None):
        files = (
            files
            or W.QFileDialog.getOpenFileNames(self, "导入标准底表", "", "底表 (*.xlsx *.csv *.tsv)")[
                0
            ]
        )
        if not files:
            return
        try:
            tabs = {}
            for i, f in enumerate(files):
                sheets = data.sheets(f)
                if len(sheets) > 1:
                    s, ok = W.QInputDialog.getItem(
                        self, "选择工作表", "导入其中一个工作表", list(sheets), 0, False
                    )
                    if not ok:
                        return
                    sheets = {s: sheets[s]}
                for name, t in sheets.items():
                    tabs[f"{i + 1} / {name}"] = t
            self.import_table(tabs)
        except Exception as e:
            self.warning(e)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        self.import_files([u.toLocalFile() for u in e.mimeData().urls() if u.isLocalFile()])

    def export_xlsx(self, blank=False):
        path = W.QFileDialog.getSaveFileName(
            self, "导出", "RS-template.xlsx" if blank else "RS-data.xlsx", "Excel (*.xlsx)"
        )[0]
        if path:
            try:
                data.workbook(path, [] if blank else self.rows)
            except Exception as e:
                self.warning(e)

    def accept_data(self, saved=None):
        try:
            data.validate(self.rows)
            dup = data.duplicate_indices(self.rows)
            if dup and not saved:
                self.refresh()
                if (
                    W.QMessageBox.question(
                        self, "重复记录", f"有 {len(dup)} 行疑似重复，是否确认保留并参与分析？"
                    )
                    != W.QMessageBox.Yes
                ):
                    return
            self.groups = data.group(self.rows)
            if not self.groups:
                raise ValueError("无有效记录")
            self.invalidate()
            self.refresh()
            self.busy = True
            self.project.clear()
            self.project.addItems(sorted({k[0] for k in self.groups}))
            if saved:
                self.project.setCurrentText(saved["project"])
            self.busy = False
            self.select_lot(saved=saved)
            self.tabs.setCurrentIndex(1)
        except Exception as e:
            self.busy = False
            self.warning(e)

    def pair(self):
        return self.project.currentText(), self.lot.currentText()

    def keys(self):
        return [k for k in self.groups if k[:2] == self.pair()]

    def select_lot(self, *_, saved=None):
        if self.busy:
            return
        self.busy = True
        self.lot.clear()
        self.lot.addItems(sorted({k[1] for k in self.groups if k[0] == self.project.currentText()}))
        if saved:
            self.lot.setCurrentText(saved["lot"])
        self.busy = False
        self.select_target()

    def select_target(self, *_):
        if self.busy:
            return
        self.invalidate()
        self.busy = True
        self.target.clear()
        self.key = None
        rows = []
        for k in self.keys():
            self.target.addItem(rowname(k), k)
            rows.extend(self.groups[k])
        self.info.setText(f"{len(self.keys())} 个方法 / 靶点   {len(rows)} 块板")
        org = set(r["Aliquot Date"] for r in rows if r.get("Aliquot Date"))
        self.origin.setText(org.pop() if len(org) == 1 else "")
        self.prev.clear()
        self.end.setText(max((r["Date"] for r in rows), default=""))
        for w in [self.protocol, self.zh, self.en, self.conclusion]:
            w.clear()
        self.busy = False
        self.target_changed()

    def store_opt(self):
        if self.key is None:
            return
        factors = [
            self.factors.item(i).data(Qt.UserRole)
            for i in range(self.factors.count())
            if checked(self.factors.item(i))
        ]
        nest = (
            [self.child.currentText(), self.parent_factor.currentText()]
            if self.child.currentIndex() > 0
            else None
        )
        self.cfg[ident(self.key)] = dict(
            factors=factors,
            nest=nest,
            mode=self.mode.currentIndex(),
            newmode=self.newmode.currentIndex(),
            log=self.dist.currentIndex() == 1,
            axis=self.axis.currentIndex(),
            confidence=self.confidence.value() / 100,
            coverage=self.coverage.value() / 100,
            backward=self.backward.isChecked(),
            runs=self.runs.text().strip(),
            reason=self.reason.text().strip(),
        )

    def target_changed(self, *_):
        if self.busy:
            return
        self.store_opt()
        self.key = tuple(self.target.currentData() or ()) or None
        if not self.key:
            return
        self.busy = True
        rows = self.groups[self.key]
        o = self.cfg.get(ident(self.key), {})
        c = data.counts(rows)
        self.counts.setText(
            f"底表全期共 {c['n']} 个值，{c['plates']} 块板，{c['runs']} 次检测（{c['by']}），{c['days']} 个检测日期。"
        )
        self.factors.clear()
        for w in [self.child, self.parent_factor]:
            w.clear()
            w.addItem("不指定")
        for k, levels in analysis.factors(rows).items():
            if not levels:
                continue
            item = W.QListWidgetItem(f"{k}   ·   {len(levels)} 个水平")
            item.setData(Qt.UserRole, k)
            item.setToolTip(" / ".join(levels))
            item.setCheckState(
                Qt.Checked if len(levels) > 1 and k in o.get("factors", [k]) else Qt.Unchecked
            )
            if len(levels) < 2:
                item.setFlags(Qt.NoItemFlags)
            else:
                for w in [self.child, self.parent_factor]:
                    w.addItem(k)
            self.factors.addItem(item)
        if o.get("nest"):
            self.child.setCurrentText(o["nest"][0])
            self.parent_factor.setCurrentText(o["nest"][1])
        self.mode.setCurrentIndex(o.get("mode", 0))
        self.newmode.setCurrentIndex(o.get("newmode", 2))
        self.axis.setCurrentIndex(o.get("axis", 0))
        self.dist.setCurrentIndex(int(o.get("log", False)))
        self.backward.setChecked(o.get("backward", False))
        self.confidence.setValue(100 * o.get("confidence", 0.95))
        self.coverage.setValue(100 * o.get("coverage", 0.99))
        self.runs.setText(o.get("runs", ""))
        self.reason.setText(o.get("reason", ""))
        self.busy = False
        self.filter_grid()

    def meta(self):
        return dict(
            project=self.pair()[0],
            lot=self.pair()[1],
            **{
                name: getattr(self, name).text().strip()
                for name in ["origin", "prev", "end", "unit", "assay", "protocol", "zh", "en"]
            },
            platform=self.platform.currentIndex() == 1,
        )

    def analyze(self, stored=None):
        if not self.keys():
            self.warning("请先在第 1 步校验底表。")
            return
        self.store_opt()
        m = self.meta()
        results = {}
        reviews = {}
        if stored is None:
            stored = {ident(k): v for k, v in self.reviews.items()}
        try:
            if not m["unit"]:
                raise ValueError("请填写 EC50 单位")
            for key in self.keys():
                opt = dict(m, **self.cfg.get(ident(key), {}))
                if opt.get("runs"):
                    if not opt["runs"].isdecimal() or int(opt["runs"]) < 1 or not opt["reason"]:
                        raise ValueError("请填写检测次数（正整数）以及修订说明")
                opt["date_axis"] = opt.get("axis") == 2
                opt["xlabel"] = (
                    "Days from Manufacturing Date"
                    if opt.get("axis") == 1
                    else "Days from Aliquot Date"
                )
                a = analysis.Result(self.groups[key], opt)
                if not a.available:
                    raise ValueError("有效数据不足，请核实纳入范围和控制图模式")
                results[key] = a
                reviews[key] = dict(model=a.model, selected=[], discussion="")
                if stored and ident(key) in stored:
                    old = stored[ident(key)]
                    if old.get("model") == a.model or old.get("model") in a.models:
                        reviews[key] = dict(
                            model=old["model"],
                            selected=[k for k in old["selected"] if k in a.available],
                            discussion=old["discussion"],
                        )
            self.results = results
            self.reviews = reviews
            self.cache = {}
            self.unapprove()
            self.busy = True
            self.which.clear()
            for key in results:
                self.which.addItem(rowname(key), key)
            self.busy = False
            self.show_result()
            self.tabs.setCurrentIndex(3)
            self.statusBar().showMessage("已完成各靶点计算，请逐一审核并选择报告内容。")
        except Exception as e:
            self.busy = False
            self.warning(f"{rowname(key) if 'key' in locals() else ''}  {e}")

    def active(self):
        return tuple(self.which.currentData() or ())

    def show_result(self, *_):
        k = self.active()
        if self.busy or k not in self.results:
            return
        self.busy = True
        a = self.results[k]
        r = self.reviews[k]
        self.model.clear()
        self.model.addItems(list(a.models) or ["无可用校正模型"])
        self.model.setCurrentText(r["model"])
        self.selection.clear()
        for s in a.available:
            item = W.QListWidgetItem(analysis.CHARTS[s])
            item.setData(Qt.UserRole, s)
            item.setCheckState(Qt.Checked if s in r["selected"] else Qt.Unchecked)
            self.selection.addItem(item)
        self.discussion.setPlainText(r["discussion"])
        self.busy = False
        self.summary()
        self.selection.setCurrentRow(0)

    def summary(self):
        k = self.active()
        a = self.results[k]
        model = self.reviews[k]["model"]
        sel, msg = a.recommend(model)
        self.reco.setText(
            msg + "\n建议模块  " + "、".join(analysis.CHARTS[s] for s in sel if s in a.available)
        )
        lines = []
        for name, m in [("线性回归", a.reg), *a.models.items()]:
            if m:
                lines.append(
                    f"{name}    {report.prob(m['p'])}    R² {m['r2']:.1%}    调整 {m['adj']:.1%}"
                )
        if model and any(
            r[0] == "Lack-of-Fit" and r[-1] is not None and r[-1] < 0.05
            for r in a.models[model]["table"]
        ):
            lines.append("所选模型失拟检验显著，请核查分组、非线性与板内重复。")
        self.metrics.setText("\n".join(lines) or "可查看控制图")
        self.notes.setText("\n".join(a.notes))
        self.notes.setVisible(bool(a.notes))
        c = a.count
        info = [
            f"EC50 数量 {c['n']}　板数 {c['plates']}　检测 {a.opt.get('runs') or c['runs']} 次　日期 {c['days']} 天"
        ]
        for name, t in a.charts.items():
            info.append(
                f"{analysis.CHARTS[name]}   N={t['n']}   Mean={t['mean']:.3f}   SD={t['sd']:.3f}"
            )
            for typ, title in [
                ("outside", "超限"),
                ("rising", "六点上升终点"),
                ("falling", "六点下降终点"),
            ]:
                if t[typ]:
                    info.append(
                        title
                        + "   "
                        + "、".join(f"#{j + 1} ({a.rows[t['idx'][j]]['Source']})" for j in t[typ])
                    )
            if t["n"] < 6:
                info.append("不足 6 点，无法评价连续趋势")
        if a.ti:
            info.append(report.describe(a, "ti", model)[0])
            for i, idx in enumerate(a.index):
                if idx >= a.cut and not a.ti["lo"] <= a.y[i] <= a.ti["hi"]:
                    info.append(f"TI 区间外 #{i + 1}   {a.y[i]:g}   {a.rows[idx]['Source']}")
        self.details.setPlainText("\n".join(info))

    def update_review(self, *_):
        k = self.active()
        if self.busy or k not in self.reviews:
            return
        items = [self.selection.item(i) for i in range(self.selection.count())]
        self.reviews[k].update(
            selected=[it.data(Qt.UserRole) for it in items if checked(it)],
            discussion=self.discussion.toPlainText().strip(),
        )
        self.unapprove()

    def change_model(self, *_):
        k = self.active()
        if self.busy or k not in self.results:
            return
        self.reviews[k]["model"] = self.model.currentText()
        self.unapprove()
        self.summary()
        self.show_pic()

    def check_all(self, flag):
        for i in range(self.selection.count()):
            it = self.selection.item(i)
            it.setCheckState(
                Qt.Checked
                if flag is True or (flag and it.data(Qt.UserRole) in flag)
                else Qt.Unchecked
            )

    def apply_rec(self):
        k = self.active()
        if k in self.results:
            self.check_all(self.results[k].recommend(self.reviews[k]["model"])[0])

    def images(self, k, s):
        model = self.reviews[k]["model"]
        key = (k, s, model if s == "glm" else "")
        if key not in self.cache:
            self.cache[key] = plots.render(self.results[k], s, model)
        return self.cache[key]

    def show_pic(self, *_):
        k = self.active()
        it = self.selection.currentItem()
        if self.busy or not it or k not in self.results:
            return
        s = it.data(Qt.UserRole)
        self.pic_name.setText(analysis.CHARTS[s])
        self.variant.blockSignals(True)
        self.variant.clear()
        self.variant.addItems(list(self.results[k].single) if s == "one" else ["预览"])
        self.variant.setVisible(s == "one")
        self.variant.blockSignals(False)
        self.change_image()

    def change_image(self, *_):
        it = self.selection.currentItem()
        k = self.active()
        if not it or k not in self.results:
            return
        try:
            self.viewer.raw = self.images(k, it.data(Qt.UserRole))[self.variant.currentIndex()]
            self.viewer.load(self.viewer.raw)
        except Exception as e:
            self.warning(e)

    def add_phrase(self):
        _, cn, en = report.TEMPLATES[self.template.currentIndex()]
        self.conclusion.appendPlainText(cn + "\n" + en)

    def content(self):
        items = [
            dict(a=a, **self.reviews[k], images=lambda s, key=k: self.images(key, s))
            for k, a in self.results.items()
        ]
        return report.blocks(
            self.meta(),
            items,
            [i for i, b in enumerate(self.base) if b.isChecked()],
            self.conclusion.toPlainText(),
        )

    def preview(self):
        if not self.results:
            self.included.setText("请先计算并审核结果。")
            self.html.clear()
            return
        self.included.setText(
            "\n".join(
                f"{rowname(k)}   已选 {len(r['selected'])} 项"
                + ("   ·   请核对分析页提示" if self.results[k].notes else "")
                for k, r in self.reviews.items()
            )
        )
        W.QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            self.html.setHtml(report.preview(self.content()))
            self.approved.setEnabled(True)
            if not self.approved.isChecked():
                self.statusBar().showMessage("请审核预览和已选图表，确认后可导出 Word。")
        except Exception as e:
            self.warning(e)
        finally:
            W.QApplication.restoreOverrideCursor()

    def export_word(self):
        if not self.results or any(not r["selected"] for r in self.reviews.values()):
            return self.warning("请在分析页逐一切换靶点，为每个靶点选择图表。")
        if self.base[1].isChecked() and not self.protocol.text().strip():
            return self.warning("请填写方案编号或取消方案模块。")
        if self.base[5].isChecked() and not self.conclusion.toPlainText().strip():
            return self.warning("请填写审核结论或取消结论模块。")
        if not self.approved.isEnabled() or not self.approved.isChecked():
            return self.warning("请更新预览，核对内容并勾选审核确认。")
        p = W.QFileDialog.getSaveFileName(self, "独立报告", "RS-Potency.docx", "Word (*.docx)")[0]
        if p:
            try:
                report.document(self.content()).save(p)
                self.statusBar().showMessage("已保存 " + p)
            except Exception as e:
                self.warning(e)

    def state(self):
        self.store_opt()
        return dict(
            version=VERSION,
            rows=self.rows,
            original=self.init_rows,
            config=self.cfg,
            reviews={ident(k): r for k, r in self.reviews.items()},
            conclusion=self.conclusion.toPlainText(),
            base=[b.isChecked() for b in self.base],
            **self.meta(),
        )

    def export_bundle(self):
        if not self.results:
            return self.warning("请先分析")
        p = W.QFileDialog.getExistingDirectory(self, "选择保存目录")
        if not p:
            return
        W.QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            dest = Path(p) / datetime.now().strftime("RS-%Y%m%d-%H%M%S-%f")
            dest.mkdir()
            data.workbook(dest / "Input.xlsx", self.rows)
            (dest / "Project.json").write_text(
                json.dumps(self.state(), ensure_ascii=False, indent=2), "utf-8"
            )
            for i, (k, a) in enumerate(self.results.items(), 1):
                folder = dest / (str(i) + "_" + re.sub(r"[^\w-]", "_", rowname(k))[:70])
                folder.mkdir()
                for s in a.available:
                    for j, b in enumerate(self.images(k, s), 1):
                        (folder / f"{s}-{j}.png").write_bytes(b)
                record = dict(
                    count=a.count,
                    recent=a.recent,
                    fresh=a.fresh,
                    options=a.opt,
                    models=a.models,
                    notes=a.notes,
                    charts=a.charts,
                    reg=a.reg,
                    single=a.single,
                    ti=a.ti,
                )
                (folder / "Statistics.json").write_text(
                    json.dumps(
                        record,
                        default=lambda v: v.tolist(),
                        ensure_ascii=False,
                        indent=2,
                        allow_nan=False,
                    ),
                    "utf-8",
                )
            self.statusBar().showMessage("已保存 " + str(dest))
        except Exception as e:
            self.warning(e)
        finally:
            W.QApplication.restoreOverrideCursor()

    def save(self):
        if not self.rows:
            return self.warning("请先导入数据")
        p = W.QFileDialog.getSaveFileName(
            self, "保存并写入本机历史", "Project.json", "项目 (*.json)"
        )[0]
        if p:
            try:
                state = self.state()
                Path(p).write_text(json.dumps(state, ensure_ascii=False, indent=2), "utf-8")
                data.save_history(self.db, state)
                self.dirty = False
                self.statusBar().showMessage("已保存项目及历史快照")
            except Exception as e:
                self.warning(e)

    def open(self):
        p = W.QFileDialog.getOpenFileName(self, "打开项目", "", "项目 (*.json)")[0]
        if p:
            try:
                self.restore(json.loads(Path(p).read_text("utf-8")))
            except Exception as e:
                self.warning(e)

    def history(self):
        try:
            items = data.history(self.db)
            if not items:
                return self.warning("保存项目后将在本机保留历史底表。")
            opts = {f"{i}    {s}": i for i, s in items}
            v, ok = W.QInputDialog.getItem(
                self, "历史底表", "恢复历史项目，然后可追加新数据", list(opts), 0, False
            )
            if ok:
                self.restore(data.history(self.db, opts[v]))
        except Exception as e:
            self.warning(e)

    def reset(self):
        if (
            self.rows
            and W.QMessageBox.question(
                self, "切换项目", "将替换当前工作区，未保存的更改会丢失。继续吗？"
            )
            != W.QMessageBox.Yes
        ):
            return False
        self.clear_groups()
        self.rows = []
        self.init_rows = []
        self.refresh()
        self.tabs.setCurrentIndex(0)
        for w in [
            self.protocol,
            self.zh,
            self.en,
            self.conclusion,
            self.origin,
            self.end,
            self.prev,
            self.paste,
            self.runs,
            self.reason,
        ]:
            w.clear()
        self.unit.setText("ng/mL")
        self.assay.setText("ELISA Binding")
        self.platform.setCurrentIndex(0)
        self.info.clear()
        self.counts.clear()
        for b in self.base:
            b.setChecked(True)
        return True

    def restore(self, state):
        if state.get("version") != VERSION or not isinstance(state.get("rows"), list):
            raise ValueError("无法识别项目版本或底表")
        if (
            not isinstance(state.get("config"), dict)
            or not isinstance(state.get("reviews"), dict)
            or not all(
                k in state
                for k in (
                    "project",
                    "lot",
                    "origin",
                    "prev",
                    "end",
                    "unit",
                    "assay",
                    "protocol",
                    "zh",
                    "en",
                    "platform",
                    "conclusion",
                    "base",
                    "original",
                )
            )
        ):
            raise ValueError("项目缺少必要设置")
        if not all(
            isinstance(row, dict)
            and set(data.CORE) <= set(row)
            and all(isinstance(v, str) for v in row.values())
            for row in state["rows"]
        ):
            raise ValueError("底表项目格式无效")
        if not self.reset():
            return
        self.rows = state["rows"]
        self.init_rows = state["original"]
        self.cfg = state["config"]
        self.refresh()
        self.accept_data(state)
        for k in ["origin", "prev", "end", "unit", "assay", "protocol", "zh", "en"]:
            getattr(self, k).setText(state[k])
        self.platform.setCurrentIndex(int(state["platform"]))
        self.conclusion.setPlainText(state["conclusion"])
        for b, v in zip(self.base, state["base"]):
            b.setChecked(v)
        if state["reviews"] and self.groups:
            self.analyze(state["reviews"])
        self.dirty = False

    def demo(self):
        if not self.reset():
            return
        self.rows = data.sample()
        self.init_rows = data.sample()
        self.accept_data()
        self.prev.setText("2025-06-30")
        self.protocol.setText("DEMO-PRT")
        self.zh.setText("演示方案")
        self.en.setText("Demonstration protocol")
        self.statusBar().showMessage("合成演示数据，包含两个方法。进入确认页后可一键计算。")

    def closeEvent(self, event):
        if (
            self.rows
            and self.dirty
            and W.QMessageBox.question(self, "退出", "当前更改可能尚未保存。确认退出？")
            != W.QMessageBox.Yes
        ):
            event.ignore()
        else:
            event.accept()


def run():
    app = W.QApplication(sys.argv)
    app.setApplicationName("AI-RS-Potency")
    app.setStyle("Fusion")
    app.setStyleSheet(STYLE)
    window = Window()
    window.show()
    return app.exec()
