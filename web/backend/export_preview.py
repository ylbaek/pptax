"""PowerPoint COM으로 슬라이드를 PNG로 내보내는 독립 스크립트.
subprocess로 호출 — COM 아파트먼트 격리를 위해 별도 프로세스로 실행.

사용법: python export_preview.py <pptx_path> <out_dir>
출력:   JSON {"cover": "...", "content": "...", "content_slide_num": N,
              "theme_colors": [{"hex": "#FC1C49", "name": "분홍빨간"}, ...]}
"""
import sys
import json
import base64
import os
from pathlib import Path


# ── 색상 이름 변환 ─────────────────────────────────────────────────────────────

def _hsl(r: int, g: int, b: int) -> tuple[float, float, float]:
    r_, g_, b_ = r / 255, g / 255, b / 255
    mx, mn = max(r_, g_, b_), min(r_, g_, b_)
    l = (mx + mn) / 2
    if mx == mn:
        return 0.0, 0.0, l
    d = mx - mn
    s = d / (1 - abs(2 * l - 1))
    if mx == r_:
        h = ((g_ - b_) / d) % 6
    elif mx == g_:
        h = (b_ - r_) / d + 2
    else:
        h = (r_ - g_) / d + 4
    return h * 60, s, l


def _hue_name(h: float) -> str:
    if h < 15 or h >= 345:  return "빨간"
    if h < 40:               return "주황"
    if h < 70:               return "노란"
    if h < 150:              return "초록"
    if h < 185:              return "청록"
    if h < 255:              return "파란"
    if h < 285:              return "남색"
    if h < 330:              return "보라"
    return "분홍빨간"


def color_name_ko(hex_color: str) -> str:
    """#RRGGBB → 한국어 색상 이름"""
    r = int(hex_color[1:3], 16)
    g = int(hex_color[3:5], 16)
    b = int(hex_color[5:7], 16)
    h, s, l = _hsl(r, g, b)

    if s < 0.12:
        if l > 0.88: return "흰색"
        if l < 0.18: return "검정"
        if l > 0.65: return "밝은 회색"
        if l < 0.40: return "어두운 회색"
        return "회색"

    base = _hue_name(h)
    if l > 0.78: return f"연한 {base}"
    if l < 0.22: return f"어두운 {base}"
    return base


# ── 지배색 추출 ────────────────────────────────────────────────────────────────

def extract_theme_colors(img_path: str, n: int = 5) -> list[dict]:
    """커버 PNG에서 주요 색상 n개를 추출해 [{"hex": ..., "name": ...}] 반환."""
    try:
        from PIL import Image
        import numpy as np
    except ImportError:
        return []

    img = Image.open(img_path).convert("RGB").resize((200, 112), Image.LANCZOS)

    # 20색으로 양자화 후 빈도 계산
    quantized = img.quantize(colors=20, method=2)  # MEDIANCUT
    palette = quantized.getpalette()
    q_arr = np.array(quantized)

    entries = []
    for i in range(20):
        cnt = int((q_arr == i).sum())
        r, g, b = palette[i * 3], palette[i * 3 + 1], palette[i * 3 + 2]
        entries.append((cnt, r, g, b))
    entries.sort(reverse=True)

    # 채도 있는 색 우선, 부족하면 중립색으로 보충
    colorful, neutral = [], []
    for cnt, r, g, b in entries:
        mx, mn = max(r, g, b), min(r, g, b)
        sat = (mx - mn) / mx if mx else 0
        brightness = (r + g + b) / 3
        if sat > 0.18 and 25 < brightness < 235:
            colorful.append((r, g, b))
        else:
            neutral.append((r, g, b))

    picked = (colorful + neutral)[:n]
    result = []
    seen_names: set[str] = set()
    for r, g, b in picked:
        hex_val = f"#{r:02X}{g:02X}{b:02X}"
        name = color_name_ko(hex_val)
        # 같은 이름이 이미 있으면 hex 끝 2자리로 구분
        if name in seen_names:
            name = f"{name} ({hex_val[-2:]})"
        seen_names.add(name)
        result.append({"hex": hex_val, "name": name})

    return result


# ── 시각 비교 유틸 ─────────────────────────────────────────────────────────────

def _image_sig(path: str):
    from PIL import Image
    import numpy as np
    img = Image.open(path).convert("RGB").resize((16, 9), Image.LANCZOS)
    return np.array(img, dtype=float)


def _visual_distance(sig1, sig2) -> float:
    import numpy as np
    return float(np.mean(np.abs(sig1 - sig2)))


_GUIDE_KEYWORDS = ["가이드", "guide", "color", "컬러", "폰트", "font",
                   "icon", "아이콘", "index", "chart", "그래프"]


def _is_guide_slide(prs_com, slide_num: int) -> bool:
    try:
        name = prs_com.Slides(slide_num).Layout.Name.lower()
        return any(k in name for k in _GUIDE_KEYWORDS)
    except Exception:
        return False


def find_content_slide_num(prs_com, out_dir: Path, total: int) -> int:
    """슬라이드 2~6을 썸네일 비교해 가장 많은 디자인의 첫 번째 슬라이드 번호 반환."""
    try:
        import numpy as np  # noqa: F401
        from PIL import Image  # noqa: F401
    except ImportError:
        return min(2, total)

    check = [n for n in range(2, min(7, total + 1))
             if not _is_guide_slide(prs_com, n)]
    if not check:
        return min(2, total)

    thumb_paths: dict[int, str] = {}
    for n in check:
        p = str(out_dir / f"_thumb_{n}.png")
        prs_com.Slides(n).Export(p, "PNG", 320, 180)
        thumb_paths[n] = p

    sigs = {n: _image_sig(p) for n, p in thumb_paths.items()}

    THRESHOLD = 25.0
    groups: list[list[int]] = []
    for n in check:
        placed = False
        for g in groups:
            if _visual_distance(sigs[n], sigs[g[0]]) < THRESHOLD:
                g.append(n)
                placed = True
                break
        if not placed:
            groups.append([n])

    best_group = max(groups, key=len)
    best_slide = min(best_group)

    for p in thumb_paths.values():
        try:
            os.remove(p)
        except OSError:
            pass

    return best_slide


def make_blank_slide_pptx(template_path: Path, content_slide_num: int, out_path: Path) -> int:
    """선택된 슬라이드 레이아웃으로 빈 슬라이드를 만들고,
    TITLE(idx=0) + 가장 큰 제목 placeholder 1개만 남기고 나머지 body 박스는 제거.
    마스터 배경(로고·선·그라디언트)은 별도 파트이므로 영향 없음.
    """
    from pptx import Presentation
    prs = Presentation(str(template_path))
    layout = prs.slides[content_slide_num - 1].slide_layout
    new_slide = prs.slides.add_slide(layout)

    PML = "http://schemas.openxmlformats.org/presentationml/2006/main"

    # 레이아웃에서 각 placeholder의 면적 계산 (가장 큰 제목 선택용)
    layout_area: dict[int, int] = {}
    for lph in layout.placeholders:
        idx = lph.placeholder_format.idx
        try:
            layout_area[idx] = int(lph.width or 0) * int(lph.height or 0)
        except Exception:
            layout_area[idx] = 0

    # 슬라이드 XML에서 placeholder 요소 수집
    sp_tree = new_slide.shapes._spTree
    ph_items: list[tuple[int, object]] = []  # (idx, sp_element)
    for sp in list(sp_tree):
        if sp.tag.endswith("}sp"):
            ph_el = sp.find(f".//{{{PML}}}ph")
            if ph_el is not None:
                idx = int(ph_el.get("idx", "0"))
                ph_items.append((idx, sp))

    # 유지할 idx 결정
    # - idx=0: TITLE 헤더 (항상 유지)
    # - 나머지 중 면적이 가장 큰 것 1개: 메인 제목 영역 (유지)
    keep_idx: set[int] = {0}
    others = [(idx, sp) for idx, sp in ph_items if idx != 0]
    if others:
        largest_idx = max(others, key=lambda x: layout_area.get(x[0], 0))[0]
        keep_idx.add(largest_idx)

    # 유지 대상 외 placeholder 모두 제거
    for idx, sp in ph_items:
        if idx not in keep_idx:
            sp_tree.remove(sp)

    blank_num = len(prs.slides)
    prs.save(str(out_path))
    return blank_num


# ── 메인 ──────────────────────────────────────────────────────────────────────

def main():
    pptx_path = Path(sys.argv[1]).resolve()
    out_dir = Path(sys.argv[2]).resolve()

    import win32com.client

    # Step 1: 표지 내보내기 + 슬라이드 2~6 비교
    ppt = win32com.client.Dispatch("PowerPoint.Application")
    ppt.Visible = True
    prs = ppt.Presentations.Open(str(pptx_path), ReadOnly=True, WithWindow=False)

    total = prs.Slides.Count
    content_slide_num = find_content_slide_num(prs, out_dir, total)

    cover_path = str(out_dir / "preview_cover.png")
    prs.Slides(1).Export(cover_path, "PNG", 960, 540)

    prs.Close()
    ppt.Quit()

    # Step 2: 선택된 레이아웃으로 빈 슬라이드 생성
    temp_pptx = out_dir / "_blank_preview.pptx"
    try:
        blank_num = make_blank_slide_pptx(pptx_path, content_slide_num, temp_pptx)
    except Exception:
        temp_pptx = None
        blank_num = content_slide_num

    # Step 3: 빈 내지 슬라이드 내보내기
    export_source = str(temp_pptx) if temp_pptx else str(pptx_path)
    content_path = str(out_dir / "preview_content.png")

    ppt2 = win32com.client.Dispatch("PowerPoint.Application")
    ppt2.Visible = True
    prs2 = ppt2.Presentations.Open(export_source, ReadOnly=True, WithWindow=False)
    prs2.Slides(blank_num).Export(content_path, "PNG", 960, 540)
    prs2.Close()
    ppt2.Quit()

    if temp_pptx and temp_pptx.exists():
        try:
            temp_pptx.unlink()
        except OSError:
            pass

    # Step 4: 표지 이미지에서 테마 컬러 추출
    theme_colors = extract_theme_colors(cover_path)

    # 결과 반환
    result: dict = {
        "content_slide_num": content_slide_num,
        "theme_colors": theme_colors,
    }
    for key, path in [("cover", cover_path), ("content", content_path)]:
        if Path(path).exists():
            with open(path, "rb") as f:
                result[key] = "data:image/png;base64," + base64.b64encode(f.read()).decode()

    print(json.dumps(result))


if __name__ == "__main__":
    main()
