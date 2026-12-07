"""index.html の app.js・app.css に中身のハッシュを付ける（?v=...）。

PC のアプリ（WebView2）は、Cache-Control: no-cache でも古い app.js を使い回すことがあった（2026-12-08）。
画面を直したら、デプロイの前に `python vps-app/web/stamp_assets.py` を流してからコミットする。
"""
import hashlib
import re
from pathlib import Path

APP = Path(__file__).resolve().parent / "static" / "app"


def main() -> None:
    index = APP / "index.html"
    html = index.read_text(encoding="utf-8")
    for name in ("app.js", "app.css"):
        v = hashlib.sha256((APP / name).read_bytes()).hexdigest()[:10]
        html, n = re.subn(r'/app/' + re.escape(name) + r'(\?v=[0-9a-f]+)?"', f'/app/{name}?v={v}"', html)
        assert n == 1, name
    index.write_text(html, encoding="utf-8", newline="\n")
    print(re.findall(r'/app/app\.(?:js|css)\?v=[0-9a-f]+', html))


if __name__ == "__main__":
    main()
