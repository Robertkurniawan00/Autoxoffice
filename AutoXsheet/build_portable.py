"""
Builds a self-contained Portable AutoXsheet folder using PyInstaller.
Usage: python build_portable.py
Output: dist/AutoXsheet_Portable/AutoXsheet_Portable.exe
"""

from __future__ import annotations
import os
import shutil
import subprocess
import sys
from typing import Optional


def _generate_native_ico(out_ico: str) -> Optional[str]:
    try:
        import io
        from PIL import Image
        from PySide6.QtCore import QBuffer, QIODevice, Qt
        from PySide6.QtGui import QGuiApplication, QPainter, QPixmap
        from gui.excel_icons import _draw_brand_logo

        _app = QGuiApplication.instance() or QGuiApplication([])
        frames = []
        for sz in (256, 128, 64, 48, 32, 16):
            pm = QPixmap(sz, sz)
            pm.fill(Qt.GlobalColor.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            p.scale(sz / 24.0, sz / 24.0)
            _draw_brand_logo(p)
            p.end()
            buf = QBuffer()
            buf.open(QIODevice.OpenModeFlag.WriteOnly)
            pm.save(buf, "PNG")
            frames.append(Image.open(io.BytesIO(bytes(buf.data()))).convert("RGBA"))

        os.makedirs(os.path.dirname(out_ico), exist_ok=True)
        frames[0].save(out_ico, format="ICO", append_images=frames[1:])
        return out_ico
    except Exception:
        return None


def main() -> int:
    root = os.path.dirname(os.path.abspath(__file__))
    dist_dir = os.path.join(root, "dist")
    build_dir = os.path.join(root, "build")
    ico_path = _generate_native_ico(os.path.join(build_dir, "AutoXsheet.ico"))

    out_folder = os.path.join(dist_dir, "AutoXsheet_Portable")
    if os.path.isdir(out_folder):
        shutil.rmtree(out_folder, ignore_errors=True)
    legacy_folder = os.path.join(dist_dir, "AutoExcel_Portable")
    if os.path.isdir(legacy_folder):
        shutil.rmtree(legacy_folder, ignore_errors=True)

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--windowed",
        "--onedir",
        "--name",
        "AutoXsheet_Portable",
        "--paths",
        root,
        "--exclude-module",
        "PyQt6",
        "--exclude-module",
        "PyQt5",
        "--hidden-import",
        "openpyxl",
        "--hidden-import",
        "PySide6",
        "--hidden-import",
        "PySide6.QtSvg",
    ]
    if ico_path and os.path.exists(ico_path):
        cmd.extend(["--icon", ico_path])
    cmd.append(os.path.join(root, "main.py"))
    print("Building Portable AutoXsheet:", " ".join(cmd))
    res = subprocess.run(cmd, cwd=root)
    if res.returncode != 0:
        return res.returncode

    if os.path.isdir(out_folder):
        for fname in ("README.md", "THIRD_PARTY_NOTICES.txt"):
            src_f = os.path.join(root, fname)
            if os.path.exists(src_f):
                shutil.copy2(src_f, os.path.join(out_folder, fname))
        # Ensure zero personal developer config is shipped
        for dev_cfg in ("portable_config.json", "autoxsheet_recipes.json"):
            dst_cfg = os.path.join(out_folder, dev_cfg)
            if os.path.exists(dst_cfg):
                os.remove(dst_cfg)

    # Strict LGPLv3 check: PySide6 must be present and PyQt6 must NOT exist
    internal_dir = os.path.join(out_folder, "_internal")
    if os.path.exists(os.path.join(internal_dir, "PyQt6")):
        print("ERROR: PyQt6 leaked into build! Aborting.", file=sys.stderr)
        return 2
    if not os.path.exists(os.path.join(internal_dir, "PySide6")):
        print("ERROR: PySide6 missing from _internal!", file=sys.stderr)
        return 3

    if os.path.isdir(build_dir):
        shutil.rmtree(build_dir, ignore_errors=True)
    spec_file = os.path.join(root, "AutoXsheet_Portable.spec")
    if os.path.exists(spec_file):
        os.remove(spec_file)

    zip_base = os.path.join(dist_dir, "AutoXsheet_v1.0.0_Windows_Portable")
    zip_path = shutil.make_archive(zip_base, "zip", root_dir=dist_dir, base_dir="AutoXsheet_Portable")
    print(f"Portable build ready at: {out_folder}")
    print(f"Gumroad ZIP archive ready at: {zip_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
