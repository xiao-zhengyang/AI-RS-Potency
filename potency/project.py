"""Project validation, scoped snapshots and safe file replacement."""

import os
import tempfile
from contextlib import contextmanager
from pathlib import Path

from . import VERSION, analysis, data, report


@contextmanager
def atomic_file(path):
    dest = Path(path)
    fd, name = tempfile.mkstemp(dir=dest.parent, suffix=dest.suffix)
    os.close(fd)
    file = Path(name)
    try:
        yield file
        os.replace(file, dest)
    finally:
        file.unlink(missing_ok=True)


def validate_snapshot(state):
    if not isinstance(state, dict) or state.get("version") not in ("0.1.0", "0.2.0", VERSION):
        raise ValueError("无法识别项目版本")
    if (
        not isinstance(state.get("letterhead", True), bool)
        or not isinstance(state.get("section", "1.1"), str)
        or any(
            type(state.get(n, 1)) is not int or not 1 <= state.get(n, 1) <= 9999
            for n in ("first_table", "first_figure")
        )
    ):
        raise ValueError("报告版式设置无效")
    names = (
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
        "conclusion",
    )
    if (
        not all(isinstance(state.get(k), str) for k in names)
        or not isinstance(state.get("platform"), bool)
        or not isinstance(state.get("base"), list)
        or len(state["base"]) != len(report.BASE)
        or not all(isinstance(x, bool) for x in state["base"])
    ):
        raise ValueError("项目字段或报告设置无效")
    for field in ("rows", "original"):
        rows = state.get(field)
        if (
            not isinstance(rows, list)
            or not rows
            or not all(
                isinstance(row, dict)
                and set(data.CORE) <= row.keys()
                and all(isinstance(v, str) for v in row.values())
                for row in rows
            )
        ):
            raise ValueError("项目底表结构无效")
        for idx, row in enumerate(rows, 1):
            row.setdefault("Source", f"Project · {idx}")
            row.setdefault("Exclude", "")
    if len(state["rows"]) != len(state["original"]):
        raise ValueError("原始与当前底表行数不一致")
    if not all(isinstance(state.get(k), dict) for k in ("config", "reviews")):
        raise ValueError("项目设置无效")
    for cfg in state["config"].values():
        if not isinstance(cfg, dict) or set(cfg) - {
            "mode",
            "newmode",
            "axis",
            "log",
            "backward",
            "runs",
            "reason",
            "nest",
            "factors",
            "confidence",
            "coverage",
        }:
            raise ValueError("靶点设置无效")
        for k in ("mode", "newmode", "axis"):
            if type(cfg.get(k, 0)) != int or cfg.get(k, 0) not in (0, 1, 2):
                raise ValueError("未知的控制图设置")
        for k in ("confidence", "coverage"):
            if (
                type(cfg.get(k, 0.95)) not in (float, int)
                or not 1 <= cfg.get(k, 0.95) * 100 <= 99.99 + 1e-10
            ):
                raise ValueError("容忍区间参数无效")
        for k in ("log", "backward"):
            if not isinstance(cfg.get(k, False), bool):
                raise ValueError("模型设置无效")
        for k in ("runs", "reason"):
            if not isinstance(cfg.get(k, ""), str):
                raise ValueError("检测次数信息无效")
        nest = cfg.get("nest")
        if nest is not None and (
            not isinstance(nest, list) or len(nest) != 2 or not all(isinstance(s, str) for s in nest)
        ):
            raise ValueError("嵌套设置无效")
        if not isinstance(cfg.get("factors", []), list) or not all(
            isinstance(v, str) for v in cfg.get("factors", [])
        ):
            raise ValueError("分类因子设置无效")
    for item in state["reviews"].values():
        if (
            not isinstance(item, dict)
            or not isinstance(item.get("model"), str)
            or not isinstance(item.get("discussion"), str)
            or not isinstance(item.get("selected"), list)
            or not all(isinstance(s, str) and s in analysis.CHARTS for s in item["selected"])
        ):
            raise ValueError("报告选择无效")
    if state["project"] or state["lot"] or state["reviews"]:
        data.validate(state["rows"])
        if not any(
            not r.get("Exclude") and r["Project"] == state["project"] and r["RS Lot"] == state["lot"]
            for r in state["rows"]
        ):
            raise ValueError("找不到保存的项目与批号")
