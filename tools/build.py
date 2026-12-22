#!/usr/bin/env python3
"""Собирает index.html (автономный просмотр) из project/ и assets/."""
import json, re
from pathlib import Path

root = Path(__file__).resolve().parent.parent
deck = json.loads((root / "project/deck.json").read_text("utf-8"))
css = (root / "project/deck.css").read_text("utf-8")
assets = {p.stem: f"assets/{p.name}" for p in (root / "assets").iterdir()}

slides = []
for name in deck["order"]:
    html = (root / f"project/slides/{name}.html").read_text("utf-8")
    html = re.sub(r"/_blob/([0-9a-f]{32})", lambda m: assets[m[1]], html)
    slides.append(f'<div class="slide-frame">{html}</div>')

fonts = "\n".join(
    f'<link rel="stylesheet" href="{f["href"].replace("&", "&amp;")}">'
    for f in deck["faces"].values())
page = f"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{deck["title"]}</title>
{fonts}
<style>
{css}
</style>
<style>
@page {{ size: 1920px 1080px; margin: 0; }}
html, body {{ margin: 0; background: #22303b; }}
.slide-frame {{ width: 1920px; height: 1080px; position: relative; overflow: hidden; margin: 0 auto 24px; zoom: var(--z, 1); }}
.slide-frame > section {{ position: relative; width: 1920px; height: 1080px; overflow: hidden; }}
.slide-frame aside {{ display: none; }}
#cover > div {{ margin-left: -3px; padding-right: 3px; }} /* шов у края фото в PDF */
@media print {{
  .slide-frame {{ margin: 0; zoom: 1; break-after: page; }}
  .slide-frame:last-of-type {{ break-after: auto; }}
  * {{ print-color-adjust: exact; -webkit-print-color-adjust: exact; animation: none !important; }}
}}
</style></head><body>
{chr(10).join(slides)}
<script>
const fit = () => document.documentElement.style.setProperty('--z', Math.min(1, document.documentElement.clientWidth / 1920));
addEventListener('resize', fit); fit();
</script>
</body></html>
"""
(root / "index.html").write_text(page, "utf-8")
print(f"index.html: {len(slides)} слайдов")
