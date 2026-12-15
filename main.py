"""Desktop entry point. The two non-interactive modes only use synthetic fixtures."""

import sys
from pathlib import Path


def smoke_test():
    import os
    import tempfile
    from io import BytesIO

    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication

    from potency import data, report
    from potency.ui import Window

    app = QApplication.instance() or QApplication([])
    window = Window()
    errors = []
    window.warning = errors.append
    window.demo()
    window.analyze()
    if len(window.results) != 2 or errors:
        raise RuntimeError(str(errors))
    for i in range(2):
        window.which.setCurrentIndex(i)
        window.apply_rec()
    app.processEvents()
    with tempfile.TemporaryDirectory() as folder:
        p = Path(folder) / "example.xlsx"
        data.workbook(p, window.rows)
        if len(next(iter(data.sheets(p).values()))) != 65:
            raise RuntimeError("Workbook")
    buffer = BytesIO()
    report.document(window.content()).save(buffer)
    if errors or buffer.tell() < 10000:
        raise RuntimeError("Document")
    return 0


def main():
    if sys.argv[1:] == ["--smoke-test"]:
        return smoke_test()
    if sys.argv[1:2] == ["--examples"]:
        from potency import data

        path = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("examples")
        path.mkdir(parents=True, exist_ok=True)
        data.workbook(path / "RS-template.xlsx", [])
        data.workbook(path / "RS-demo.xlsx", data.sample())
        return 0
    from potency.ui import run

    return run()


if __name__ == "__main__":
    import multiprocessing

    multiprocessing.freeze_support()
    raise SystemExit(main())
