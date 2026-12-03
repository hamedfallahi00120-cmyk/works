"""P3-03 desktop UI/RTL evidence probe.

Run this on the real Windows target (or with an offscreen Qt platform) to
produce the ``desktop_ui_rtl`` evidence for the acceptance register:

    python scripts/p3_03_ui_probe.py --output data/processed/p3_03_ui.json

The probe opens the real MainWindow, records the layout direction, font,
widget count, window geometry and a screenshot digest, then exits.  It never
writes a report and never changes user data.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import platform
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))


def _digest(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _image_stddev(path: Path) -> float | None:
    try:
        from PIL import Image, ImageStat
    except ImportError:
        return None
    try:
        with Image.open(path) as image:
            return round(float(ImageStat.Stat(image.convert("L")).stddev[0]), 4)
    except Exception:  # noqa: BLE001 - the screenshot is optional evidence; boundary: optional-fallback
        return None


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="P3-03 UI/RTL evidence probe")
    parser.add_argument("--output", default="data/processed/p3_03_ui.json")
    parser.add_argument("--root", help="project root (default: this package)")
    parser.add_argument("--screenshot", help="screenshot path (default: next to the JSON)")
    parser.add_argument("--width", type=int, default=1366)
    parser.add_argument("--height", type=int, default=768)
    args = parser.parse_args(argv)

    if os.name != "nt" and not os.environ.get("DISPLAY") and not os.environ.get("QT_QPA_PLATFORM"):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"

    output = Path(args.output).expanduser().resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    screenshot = (
        Path(args.screenshot).expanduser().resolve()
        if args.screenshot
        else output.with_name("p3_03_ui.png")
    )
    payload: dict[str, object] = {
        "platform": platform.platform(),
        "system": platform.system(),
        "python": sys.version.split()[0],
        "qt_available": False,
        "layout_direction": "",
        "widget_count": 0,
        "font_family": "",
        "window_size": [0, 0],
        "screenshot": "",
        "screenshot_sha256": "",
        "screenshot_stddev": None,
        "error": "",
    }
    try:
        from PySide6.QtCore import Qt
        from PySide6.QtWidgets import QApplication, QWidget

        from local_office_ai.core.settings import load_settings
        from local_office_ai.ui.desktop.app import _prepare_application
        from local_office_ai.ui.desktop.main_window import MainWindow
        from local_office_ai.ui.desktop.ui_settings import load_ui_settings
    except Exception as exc:  # noqa: BLE001 - an absent Qt runtime is reported, not hidden; boundary: external-service
        payload["error"] = f"{type(exc).__name__}: {exc}"
        output.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"Qt در دسترس نیست؛ شاهد با وضعیت تأییدنشده نوشته شد: {output}")
        return 2

    settings = load_settings(args.root)
    ui_settings = load_ui_settings(settings.project_root)
    application = QApplication.instance() or QApplication([sys.argv[0]])
    application.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    application.setStyle("Fusion")
    _prepare_application(application, ui_settings)
    window = MainWindow(settings, ui_settings)
    window.resize(args.width, args.height)
    window.show()
    application.processEvents()
    direction = window.layoutDirection()
    widgets = window.findChildren(QWidget)
    family = application.font().family()
    payload.update(
        {
            "qt_available": True,
            "layout_direction": "RightToLeft"
            if direction == Qt.LayoutDirection.RightToLeft
            else "LeftToRight",
            "widget_count": len(widgets),
            "font_family": family,
            "window_size": [window.width(), window.height()],
        }
    )
    try:
        window.grab().save(str(screenshot))
        payload["screenshot"] = str(screenshot)
        payload["screenshot_sha256"] = _digest(screenshot)
        payload["screenshot_stddev"] = _image_stddev(screenshot)
    except Exception as exc:  # noqa: BLE001 - a failed grab is reported; boundary: ui-boundary
        payload["error"] = f"screenshot: {type(exc).__name__}: {exc}"
    window.close()
    application.processEvents()
    output.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"شاهد رابط نوشته شد: {output}")
    return 0 if payload["qt_available"] else 2


if __name__ == "__main__":
    raise SystemExit(main())
