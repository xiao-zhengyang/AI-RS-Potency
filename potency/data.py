"""Standard workbook contract: one row per assay plate, one RS and zero or more AC."""

import csv
import io
import json
import math
import re
import sqlite3
import unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

NAMES = {
    "Project": "项目编号|项目|Project No|项目号",
    "RS Lot": "标准品批号|RS批号|RS批次|RS Lot No|Lot No",
    "AMP": "方法编号|AMP编号|AMP号|AMP No",
    "Target": "靶点|靶点名称",
    "Date": "日期|检测日期|实验日期|Test Date|Testing Date|Experimental Date",
    "Aliquot Date": "分装日期|生产日期|Manufacturing Date|Manufactured Date|Aliquote Date",
    "Run ID": "实验编号|检测编号|Run",
    "Plate ID": "板号|分析板编号",
    "Analyst": "分析员|检测人|实验员",
    "Site": "基地|检测基地",
    "Test Purpose": "检测目的|Purpose",
    "RS EC50": "RS|EC50 value of RS|EC50 of RS|RS EC50值",
    "AC EC50": "AC|EC50 value of AC|EC50 of AC|AC EC50值",
    "Antigen Lot": "抗原批次|抗原批号",
    "Detecting Ab Lot": "检测抗体批次|检测抗体批号|Detecting Antibody Lot",
    "Coating Plate Lot": "包被板批次|包被板子批次|包被板批号",
}
REQUIRED = ["Project", "RS Lot", "AMP", "Date", "RS EC50"]
FACTORS = ["Analyst", "Site", "Antigen Lot", "Detecting Ab Lot", "Coating Plate Lot"]
CORE = list(NAMES)
META = ["Source", "Exclude"]
MODES = ["每板全部数值平均", "每板 RS 与 AC 均值等权", "全部数值展开"]


def clean(v):
    if v is None:
        return ""
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def key(s):
    s = unicodedata.normalize("NFKC", clean(s)).lower()
    return re.sub(r"[\s_.:/()-]|ng/ml", "", s)


ALIASES = {key(v): k for k, n in NAMES.items() for v in [k, *n.split("|")]}


def field(s):
    if s in META:
        return s
    if s.startswith("Factor:"):
        return s
    if re.fullmatch(r"ac(?:ec50)?\d+", key(s)):
        return "AC EC50"
    return ALIASES.get(key(s), "")


def iso(s):
    try:
        return datetime.strptime(clean(s).replace("/", "-"), "%Y-%m-%d").date()
    except ValueError:
        raise ValueError(f"日期错误「{s}」，请使用 YYYY-MM-DD") from None


def numbers(v):
    vals = []
    for part in re.split(r"[/;；,，\s、]+", clean(v)):
        if not part:
            continue
        try:
            x = float(part)
        except ValueError:
            raise ValueError(f"无效 EC50「{part}」") from None
        if not math.isfinite(x) or x <= 0:
            raise ValueError(f"EC50 需为正的有限值「{part}」")
        vals.append(x)
    if clean(v) and not vals:
        raise ValueError("EC50 单元格只含分隔符，请核对原始值")
    return vals


def values(row):
    rs = numbers(row["RS EC50"])
    if len(rs) != 1:
        raise ValueError("每板需要且只能有一个 RS EC50")
    return rs + numbers(row.get("AC EC50"))


def headers(rows):
    return CORE + sorted({k for r in rows for k in r if k.startswith("Factor:")}) + META


def validate(rows):
    if not rows:
        raise ValueError("没有可用记录")
    errors = []
    boards = {}
    for i, r in enumerate(rows, 1):
        try:
            if r.get("Exclude"):
                continue
            for k in REQUIRED:
                if not r.get(k):
                    raise ValueError(f"缺少 {k}")
            r["Date"] = iso(r["Date"]).isoformat()
            if r.get("Aliquot Date"):
                r["Aliquot Date"] = iso(r["Aliquot Date"]).isoformat()
            values(r)
            if r.get("Plate ID") and r.get("Run ID"):
                code = tuple(
                    r.get(k, "") for k in ("Project", "RS Lot", "AMP", "Target", "Run ID", "Plate ID")
                )
                earlier = boards.setdefault(code, r)
                if any(
                    r.get(k, "") != earlier.get(k, "") for k in set(r) | set(earlier) if k not in META
                ):
                    raise ValueError(
                        f"与 {earlier.get('Source', '前一行')} 的 Run ID 和 Plate ID 相同，但记录内容不同，请核查或标记排除"
                    )
        except ValueError as e:
            errors.append(f"{r.get('Source') or i} · {e}")
    if errors:
        raise ValueError("\n".join(errors[:12]) + f"\n共 {len(errors)} 条记录待修正")
    return rows


def read_text(raw):
    delim = "\t" if "\t" in raw.split("\n")[0] else ","
    return [
        [clean(v) for v in row]
        for row in csv.reader(io.StringIO(raw.lstrip("\ufeff")), delimiter=delim)
    ]


def sheets(path):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".tsv"):
        try:
            raw = path.read_text("utf-8-sig")
        except UnicodeDecodeError:
            raw = path.read_text("gb18030")
        return {path.name: read_text(raw)}
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        output = {}
        for ws in book:
            if ws.sheet_state != "visible":
                continue
            table = []
            for row in ws.iter_rows():
                items = []
                for c in row:
                    if c.data_type == "f":
                        raise ValueError(f"{ws.title} {c.coordinate} 含公式，请先粘贴为值")
                    v = c.value
                    if isinstance(v, int) and re.fullmatch("0+", c.number_format or ""):
                        v = str(v).zfill(len(c.number_format))
                    items.append(clean(v))
                table.append(items)
            if any(any(r) for r in table):
                output[f"{path.name} · {ws.title}"] = table
        return output
    finally:
        book.close()


def parse(table, source, mapping=None):
    if not table or not any(table[0]):
        raise ValueError("缺少表头")
    mapping = mapping or [field(h) for h in table[0]]
    for k in REQUIRED:
        if k not in mapping:
            raise ValueError(f"请指定 {k} 列")
    for k, n in Counter(mapping).items():
        if k and k != "AC EC50" and n > 1:
            raise ValueError(f"重复的列 {k}")
    out = []
    for i, row in enumerate(table[1:], 2):
        if not any(row):
            continue
        if any(row[len(mapping) :]):
            raise ValueError(f"第 {i} 行数据超出表头范围")
        if any(value and not title and not col for value, title, col in zip(row, table[0], mapping)):
            raise ValueError(f"第 {i} 行有数据列缺少表头，请补充列名后重新导入")
        r = {k: "" for k in CORE}
        for k, v in zip(mapping, row):
            if not k or not v:
                continue
            r[k] = r[k] + "/" + v if r.get(k) and k == "AC EC50" else v
        r["Source"] = r.get("Source") or f"{source} · {i}"
        r.setdefault("Exclude", "")
        out.append(r)
    return out


def sample():
    import random

    rnd = random.Random(13)
    out = []
    for target in ["Alpha", "Beta"]:
        for i in range(16):
            for j in range(2):
                a = (i + j) % 3
                base = 35 + 7 * (i >= 8) + a if target == "Alpha" else 24
                draw = lambda: f"{base + rnd.gauss(0, 1.2):.3f}"
                out.append(
                    dict(
                        zip(
                            CORE + META,
                            [
                                "DEMO",
                                "DEMO-001",
                                "M-" + target,
                                target,
                                (date(2025, 1, 1) + timedelta(days=i * 24)).isoformat(),
                                "2024-12-01",
                                f"R{i + 1:02}-{j + 1}",
                                f"P{i + 1:02}-{j + 1}",
                                "ABC"[a],
                                "Site 1",
                                "Critical Reagent Qualification"
                                if i == 8
                                else ("Release" if i == 0 else "Stability"),
                                draw(),
                                "/".join(draw() for _ in range(3 if i == 8 else 1)),
                                "A01",
                                "D02" if i >= 8 else "D01",
                                "00001",
                                f"Demo {target} · {2 * i + j + 1}",
                                "",
                            ],
                        )
                    )
                )
    return out


def workbook(path, rows):
    book = Workbook()
    ws = book.active
    ws.title = "Potency"
    cols = headers(rows) if rows else CORE
    for i, row in enumerate([dict(zip(cols, cols)), *rows], 1):
        for j, k in enumerate(cols, 1):
            c = ws.cell(i, j, clean(row.get(k)))
            c.data_type = "s"
            c.number_format = "@"
            if i == 1:
                c.font = Font(color="FFFFFF", bold=True)
                c.fill = PatternFill("solid", fgColor="1565A9" if k in REQUIRED else "244665")
                ws.column_dimensions[get_column_letter(j)].width = (
                    32 if k in ["Source", "AC EC50", "Test Purpose"] else max(16, len(k) + 5)
                )
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = ws.dimensions
    book.save(path)


def group(rows):
    result = defaultdict(list)
    for r in rows:
        if not r.get("Exclude"):
            result[tuple(r[k] for k in ["Project", "RS Lot", "AMP", "Target"])].append(r)
    return {k: sorted(v, key=lambda r: r["Date"]) for k, v in result.items()}


def duplicate_indices(rows):
    seen = set()
    dups = []
    for i, r in enumerate(rows):
        if r.get("Exclude"):
            continue
        ident = tuple((k, r[k]) for k in sorted(r) if k not in META and r[k])
        if ident in seen:
            dups.append(i)
        seen.add(ident)
    return dups


def run_conflicts(rows):
    dates = defaultdict(set)
    for r in rows:
        if r.get("Run ID"):
            dates[r["Run ID"]].add(r["Date"])
    return sorted(k for k, v in dates.items() if len(v) > 1)


def counts(rows):
    ids = [r.get("Run ID") for r in rows]
    plates = [(r.get("Run ID"), r.get("Plate ID")) for r in rows]
    if all(ids) and ids:
        n, by = len(set(ids)), "Run ID"
    elif all(p for _, p in plates) and rows:
        n, by = len(set(plates)), "Plate ID 估算"
    else:
        n, by = len(rows), "行数估算"
    return dict(
        n=sum(len(values(r)) for r in rows),
        plates=len(rows),
        runs=n,
        by=by,
        days=len({r["Date"] for r in rows}),
    )


def save_history(path, state):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(path)
    try:
        db.execute(
            "CREATE TABLE IF NOT EXISTS versions(id INTEGER PRIMARY KEY, label TEXT, body TEXT)"
        )
        label = (
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            + "   "
            + state["project"]
            + "   "
            + state["lot"]
            + f"   ({len(state['rows'])})"
        )
        db.execute(
            "INSERT INTO versions(label,body) VALUES (?,?)",
            (label, json.dumps(state, ensure_ascii=False)),
        )
        db.commit()
    finally:
        db.close()


def history(path, idx=None):
    if not Path(path).exists():
        return []
    db = sqlite3.connect(path)
    try:
        if idx is None:
            return db.execute("SELECT id,label FROM versions ORDER BY id DESC").fetchall()
        return json.loads(db.execute("SELECT body FROM versions WHERE id=?", (idx,)).fetchone()[0])
    finally:
        db.close()
