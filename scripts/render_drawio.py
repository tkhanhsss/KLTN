"""Render all `.drawio` source files in `docs/figures/source/` into crisp 300-DPI PNGs
in `docs/figures/` using draw.io's official viewer (`viewer.diagrams.net`) via headless MS Edge.

Usage:
    python scripts/render_drawio.py
"""

from __future__ import annotations

import json
import subprocess
import tempfile
from pathlib import Path
from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = ROOT / "docs" / "figures" / "source"
OUT_DIR = ROOT / "docs" / "figures"

EDGE_CANDIDATES = [
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
]


def find_edge() -> Path:
    for p in EDGE_CANDIDATES:
        if p.exists():
            return p
    raise FileNotFoundError("Microsoft Edge not found for headless draw.io rendering.")


def render_drawio_to_png(drawio_path: Path, png_out: Path, win_w: int = 1400, win_h: int = 850, scale: int = 3) -> None:
    edge = find_edge()
    xml_text = drawio_path.read_text(encoding="utf-8")
    cfg = json.dumps({"highlight": "#0000ff", "nav": False, "resize": True, "xml": xml_text})
    safe_cfg = cfg.replace("&", "&amp;").replace("'", "&#39;").replace("<", "&lt;").replace(">", "&gt;")

    html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8"/>
<style>
  html, body {{ margin: 0; padding: 24px; background: #ffffff; }}
  .mxgraph {{ max-width: none !important; }}
</style>
</head>
<body>
<div class="mxgraph" data-mxgraph='{safe_cfg}'></div>
<script src="https://viewer.diagrams.net/js/viewer-static.min.js"></script>
</body>
</html>
"""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        html_path = tmp / f"{drawio_path.stem}.html"
        raw_png = tmp / f"{drawio_path.stem}_raw.png"
        html_path.write_text(html, encoding="utf-8")

        cmd = [
            str(edge),
            "--headless=new",
            "--disable-gpu",
            "--hide-scrollbars",
            f"--force-device-scale-factor={scale}",
            f"--window-size={win_w},{win_h}",
            "--virtual-time-budget=9000",
            f"--screenshot={raw_png}",
            html_path.as_uri(),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=45)
        if res.returncode != 0 or not raw_png.exists():
            raise RuntimeError(f"Edge render failed for {drawio_path.name}: {res.stderr}")

        im = Image.open(raw_png).convert("RGB")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        diff = ImageChops.difference(im, bg)
        bbox = diff.getbbox()
        if not bbox:
            raise RuntimeError(f"Rendered image is blank for {drawio_path.name}")

        pad = 36
        left = max(0, bbox[0] - pad)
        top = max(0, bbox[1] - pad)
        right = min(im.width, bbox[2] + pad)
        bottom = min(im.height, bbox[3] + pad)
        cropped = im.crop((left, top, right, bottom))
        cropped.save(png_out, dpi=(300, 300))
        print(f"OK: {drawio_path.name} -> {png_out.name} ({cropped.width}x{cropped.height}px @ 300 DPI)")


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    drawio_files = sorted(SRC_DIR.glob("*.drawio"))
    assert drawio_files, f"No .drawio files found in {SRC_DIR}"
    for f in drawio_files:
        render_drawio_to_png(f, OUT_DIR / f"{f.stem}.png")


if __name__ == "__main__":
    main()
