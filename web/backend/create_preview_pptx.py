"""템플릿에서 실제 표지/내지 슬라이드 번호를 찾아 JSON으로 출력하는 스크립트.
Anaconda python으로 실행됨.

사용법: python create_preview_pptx.py <template.pptx> <mapping.json>
출력:   JSON {"cover": 1, "content": 3}  (1-indexed slide numbers)
"""
import sys
import json
from pathlib import Path


def get_layout_seq_id(prs, layout) -> int:
    count = 0
    for master in prs.slide_masters:
        for lay in master.slide_layouts:
            count += 1
            if lay == layout:
                return count
    return -1


def main():
    template_path = Path(sys.argv[1]).resolve()
    mapping_path = Path(sys.argv[2]).resolve()

    from pptx import Presentation

    prs = Presentation(str(template_path))
    mapping = json.loads(mapping_path.read_text(encoding="utf-8-sig"))

    # 매핑 분류
    cover_layout_ids = set()      # COVER (use:true)
    content_layout_ids = set()    # LIST/COMPARE 등 실제 콘텐츠 레이아웃 (use:true)

    for lay in mapping["layouts"]:
        cat = lay.get("category") or ""
        if lay.get("use"):
            if cat == "COVER":
                cover_layout_ids.add(lay["layout_id"])
            elif not cat.startswith("EXCLUDED"):
                content_layout_ids.add(lay["layout_id"])

    # 슬라이드별 layout_id
    slide_layout_ids = []
    for slide in prs.slides:
        lid = get_layout_seq_id(prs, slide.slide_layout)
        slide_layout_ids.append(lid)

    # 레이아웃 이름·placeholder 수 맵
    layout_names = {}
    layout_ph = {}
    count = 0
    for master in prs.slide_masters:
        for lay in master.slide_layouts:
            count += 1
            layout_names[count] = lay.name.lower()
            layout_ph[count] = sum(1 for _ in lay.placeholders)

    section_keywords = ["섹션", "section", "파트", "part", "장", "목차", "contents",
                        "divider", "구분", "chapter", "클립"]
    # 가이드/참고용 슬라이드 제외 키워드
    guide_keywords = ["가이드", "guide", "color", "컬러", "폰트", "font", "icon",
                      "아이콘", "그래프", "chart", "index"]

    # 표지: 항상 슬라이드 1
    cover_num = 1 if len(prs.slides) > 0 else None

    # 내지: 콘텐츠 레이아웃(LIST/COMPARE 등)·가이드 슬라이드는 제외, 섹션/단순 슬라이드 우선
    content_num = None

    # 내지 후보에서 제외: 슬라이드 1, use:true 콘텐츠 레이아웃, 가이드 레이아웃
    excluded_slides = {1}
    for i, lid in enumerate(slide_layout_ids):
        if lid in content_layout_ids:
            excluded_slides.add(i + 1)
        name = layout_names.get(lid, "")
        if any(k in name for k in guide_keywords):
            excluded_slides.add(i + 1)

    # 1순위: 섹션 구분 키워드가 있는 레이아웃의 슬라이드
    for i, lid in enumerate(slide_layout_ids):
        slide_num = i + 1
        if slide_num in excluded_slides:
            continue
        name = layout_names.get(lid, "")
        if any(k in name for k in section_keywords):
            content_num = slide_num
            break

    # 2순위: placeholder가 1~3개인 단순 슬라이드 (섹션/타이틀 스타일)
    if content_num is None:
        for i, lid in enumerate(slide_layout_ids):
            slide_num = i + 1
            if slide_num in excluded_slides:
                continue
            if lid in cover_layout_ids:
                continue
            ph = layout_ph.get(lid, 99)
            if 1 <= ph <= 3:
                content_num = slide_num
                break

    # 3순위: 제외 목록에 없는 첫 번째 슬라이드
    if content_num is None:
        for i in range(len(slide_layout_ids)):
            slide_num = i + 1
            if slide_num not in excluded_slides:
                content_num = slide_num
                break

    # 4순위: 모든 슬라이드가 제외됐을 경우 — placeholder 수가 가장 적은 슬라이드(표지 제외)
    if content_num is None and len(slide_layout_ids) > 1:
        best_slide = None
        best_ph = 999
        for i, lid in enumerate(slide_layout_ids):
            slide_num = i + 1
            if slide_num == 1:
                continue
            ph = layout_ph.get(lid, 99)
            if ph < best_ph:
                best_ph = ph
                best_slide = slide_num
        content_num = best_slide

    # 내지는 실제 슬라이드 내용 없이 레이아웃 디자인만 보여주기 위해
    # 해당 레이아웃으로 빈 슬라이드를 추가한 preview_template.pptx를 생성
    preview_pptx_path = template_path.parent / "preview_template.pptx"
    content_preview_num = content_num

    if content_num is not None:
        content_layout = prs.slides[content_num - 1].slide_layout
        prs.slides.add_slide(content_layout)
        content_preview_num = len(prs.slides)
        prs.save(str(preview_pptx_path))
    else:
        import shutil
        shutil.copy(str(template_path), str(preview_pptx_path))

    result = {}
    if cover_num:
        result["cover"] = cover_num
    if content_preview_num:
        result["content"] = content_preview_num

    print(json.dumps(result))


if __name__ == "__main__":
    main()
