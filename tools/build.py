#!/usr/bin/env python3
"""Build a single self-contained HTML file (works offline, by double-click)
from src/: inlines CSS, JS, fonts and images as data URIs.

    python3 tools/build.py   ->  dist/index.html

The official PNU font is licensed to the university and is not kept in the
repository. If its files are placed in src/fonts/pnu/ (PNU-Light/Regular/
Medium/Bold.ttf), a second file, dist/index-pnu.html, is also written with
the font embedded, for internal use only.
"""
import base64, mimetypes, pathlib, re

ROOT = pathlib.Path(__file__).resolve().parent.parent
SRC = ROOT / "src"
OUT = ROOT / "dist" / "index.html"
MIME = {".ttf": "font/ttf", ".png": "image/png", ".jpg": "image/jpeg", ".woff2": "font/woff2", ".svg": "image/svg+xml"}
ASSET_RE = re.compile(r"(?:assets|fonts)/[\w./-]+\.(?:png|jpg|woff2|svg)")
cache = {}


def data_uri(rel):
    if rel not in cache:
        p = SRC / rel
        cache[rel] = "data:%s;base64,%s" % (MIME[p.suffix], base64.b64encode(p.read_bytes()).decode())
    return cache[rel]


def inline_assets(text):
    return ASSET_RE.sub(lambda m: data_uri(m.group(0)), text)


html = (SRC / "index.html").read_text(encoding="utf-8")
css = inline_assets((SRC / "styles.css").read_text(encoding="utf-8"))
html = html.replace('<link rel="stylesheet" href="styles.css">', "<style>\n" + css + "\n</style>")


def script(m):
    js = (SRC / m.group(1)).read_text(encoding="utf-8")
    if m.group(1) == "app.js":
        js = inline_assets(js)
    js = js.replace("</script", "<\\/script")
    return "<script>\n" + js + "\n</script>"


html = re.sub(r'<script src="([^"]+)"></script>', script, html)
html = inline_assets(html)
OUT.parent.mkdir(exist_ok=True)


def write(path, text):
    path.write_text(text, encoding="utf-8")
    print("wrote", path.relative_to(ROOT), "%.1f KB" % (path.stat().st_size / 1024))


write(OUT, html)

PNU = SRC / "fonts" / "pnu"
weights = {"Light": 300, "Regular": 400, "Medium": 500, "Bold": 700}
if all((PNU / ("PNU-%s.ttf" % w)).exists() for w in weights):
    # declared last, so these faces win over the fallback for every character they cover
    faces = "".join(
        '@font-face { font-family: "Brand"; font-weight: %d; font-display: block; src: url("%s") format("truetype"); }\n'
        % (wt, data_uri("fonts/pnu/PNU-%s.ttf" % name)) for name, wt in weights.items())
    write(OUT.with_name("index-pnu.html"), html.replace("<style>\n", "<style>\n", 1).replace("</style>", faces + "</style>", 1))
