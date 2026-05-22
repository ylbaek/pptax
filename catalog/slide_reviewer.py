"""
slide_reviewer.py  —  PPT 빌드 후 슬라이드 PNG 캡처 & 빈 콘텐츠 검사
사용: python slide_reviewer.py <pptx_path> [output_dir]
"""
import sys
import os
import time
import shutil
from pathlib import Path


def export_slides_to_png(pptx_path: str, out_dir: str) -> list[str]:
    """PowerPoint COM을 이용해 모든 슬라이드를 PNG로 저장한다."""
    import win32com.client
    import pythoncom

    pptx_abs = str(Path(pptx_path).resolve())
    out_abs   = str(Path(out_dir).resolve())
    Path(out_abs).mkdir(parents=True, exist_ok=True)

    pythoncom.CoInitialize()
    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = True

    prs = app.Presentations.Open(pptx_abs, ReadOnly=True, WithWindow=False)
    time.sleep(1)

    paths = []
    for i, slide in enumerate(prs.Slides, start=1):
        png_path = str(Path(out_abs) / f"slide_{i:02d}.png")
        # COM Export requires absolute path with backslashes
        slide.Export(png_path.replace("/", "\\"), "PNG", 1280, 720)
        paths.append(png_path)
        print(f"  [slide {i}] → {png_path}")

    prs.Close()
    app.Quit()
    pythoncom.CoUninitialize()
    return paths


def build_html_viewer(png_paths: list[str], out_dir: str, deck: dict) -> str:
    """슬라이드 PNG를 보여주는 HTML 뷰어 파일을 생성한다."""
    slides = deck.get("slides", [])
    cards = []
    for i, png in enumerate(png_paths, start=1):
        rel = Path(png).name
        info = slides[i - 1] if i - 1 < len(slides) else {}
        cat   = info.get("category", "")
        title = info.get("title", "")
        n_items = len(info.get("items") or [])
        has_values = any(item.get("values") for item in (info.get("items") or []))
        warn = ""
        if cat not in ("COVER",) and n_items > 0 and not has_values:
            warn = '<div class="warn">⚠ values 없음</div>'
        elif cat not in ("COVER",) and n_items == 0:
            warn = '<div class="warn">⚠ items 없음</div>'

        cards.append(f"""
        <div class="card">
          <div class="num">슬라이드 {i} &nbsp;·&nbsp; {cat}</div>
          <div class="title">{title}</div>
          {warn}
          <img src="{rel}" alt="slide {i}">
        </div>""")

    html = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8">
<title>슬라이드 리뷰</title>
<style>
body {{ font-family: sans-serif; background:#f0f0f0; padding:20px; }}
.card {{ background:#fff; border-radius:12px; padding:16px; margin-bottom:24px;
         box-shadow:0 2px 8px rgba(0,0,0,.12); }}
.num  {{ font-size:12px; color:#888; margin-bottom:4px; }}
.title {{ font-size:16px; font-weight:600; margin-bottom:8px; }}
.warn {{ background:#fff3cd; color:#856404; padding:6px 10px; border-radius:6px;
          font-size:13px; margin-bottom:8px; }}
img   {{ width:100%; border-radius:6px; border:1px solid #e0e0e0; }}
</style></head><body>
<h2>슬라이드 리뷰 — {deck.get('deck_title', '')}</h2>
{''.join(cards)}
</body></html>"""

    html_path = str(Path(out_dir) / "review.html")
    Path(html_path).write_text(html, encoding="utf-8")
    return html_path


def check_empty_slides(deck: dict) -> list[dict]:
    """값이 없는 슬라이드 목록을 반환한다."""
    empty = []
    for slide in deck.get("slides", []):
        if slide.get("category") == "COVER":
            continue
        items = slide.get("items") or []
        if not items:
            empty.append({"index": slide["index"], "reason": "items 없음", "slide": slide})
        elif not any(item.get("values") for item in items):
            empty.append({"index": slide["index"], "reason": "values 없음", "slide": slide})
    return empty


if __name__ == "__main__":
    import json
    if len(sys.argv) < 2:
        print("Usage: python slide_reviewer.py <pptx> [deck_json] [out_dir]")
        sys.exit(1)

    pptx_path  = sys.argv[1]
    deck_path  = sys.argv[2] if len(sys.argv) > 2 else None
    out_dir    = sys.argv[3] if len(sys.argv) > 3 else str(Path(pptx_path).parent / "review")

    deck = {}
    if deck_path and Path(deck_path).exists():
        deck = json.loads(Path(deck_path).read_text(encoding="utf-8"))

    print("슬라이드 PNG 내보내는 중...")
    png_paths = export_slides_to_png(pptx_path, out_dir)

    print("HTML 뷰어 생성 중...")
    html_path = build_html_viewer(png_paths, out_dir, deck)
    print(f"뷰어: {html_path}")

    empty = check_empty_slides(deck)
    if empty:
        print(f"\n⚠ 빈 슬라이드 {len(empty)}개:")
        for e in empty:
            print(f"  슬라이드 {e['index']}: {e['reason']}")
    else:
        print("\n✅ 모든 슬라이드에 내용 있음")

    import webbrowser
    webbrowser.open(f"file:///{html_path.replace(chr(92), '/')}")
