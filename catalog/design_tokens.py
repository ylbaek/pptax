"""
PPT 템플릿에서 디자인 토큰(색상·폰트·판형)을 자동 추출
사용법: python design_tokens.py <template.pptx> <output_tokens.json>
"""
import sys
import json
import zipfile
from pathlib import Path
from typing import Optional
from xml.etree import ElementTree as ET

from pptx import Presentation


def _local(tag: str) -> str:
    return tag.split('}')[-1] if '}' in tag else tag


def _find_child(elem, *names):
    """로컬 태그명으로 중첩 자식 요소 탐색"""
    current = elem
    for name in names:
        found = next((c for c in current if _local(c.tag) == name), None)
        if found is None:
            return None
        current = found
    return current


def _extract_color(clr_elem) -> Optional[str]:
    """srgbClr 또는 sysClr 요소에서 #RRGGBB 문자열 반환"""
    for child in clr_elem:
        tag = _local(child.tag)
        if tag == 'srgbClr':
            return '#' + child.get('val', '000000').upper()
        if tag == 'sysClr':
            return '#' + child.get('lastClr', '000000').upper()
    return None


COLOR_KEYS = ['dk1', 'dk2', 'lt1', 'lt2',
              'accent1', 'accent2', 'accent3',
              'accent4', 'accent5', 'accent6']


def extract_tokens(template_path: str) -> dict:
    path = Path(template_path)
    prs = Presentation(template_path)

    tokens = {
        "template_id": path.stem.replace(' ', '_'),
        "colors": {},
        "fonts": {"major": None, "minor": None},
        "min_body_pt": 14,
        "slide": {
            "width_emu": int(prs.slide_width),
            "height_emu": int(prs.slide_height),
        },
    }

    with zipfile.ZipFile(template_path, 'r') as zf:
        theme_names = [n for n in zf.namelist()
                       if n.startswith('ppt/theme/') and n.endswith('.xml')]
        if not theme_names:
            return tokens

        root = ET.fromstring(zf.read(theme_names[0]))

        # 색상 추출
        clr_scheme = _find_child(root, 'themeElements', 'clrScheme')
        if clr_scheme is not None:
            for key in COLOR_KEYS:
                elem = _find_child(clr_scheme, key)
                if elem is not None:
                    color = _extract_color(elem)
                    if color:
                        tokens["colors"][key] = color

        # 폰트 추출
        font_scheme = _find_child(root, 'themeElements', 'fontScheme')
        if font_scheme is not None:
            major_latin = _find_child(font_scheme, 'majorFont', 'latin')
            if major_latin is not None:
                tokens["fonts"]["major"] = major_latin.get('typeface')
            minor_latin = _find_child(font_scheme, 'minorFont', 'latin')
            if minor_latin is not None:
                tokens["fonts"]["minor"] = minor_latin.get('typeface')

    return tokens


def main():
    if len(sys.argv) != 3:
        print("사용법: python design_tokens.py <template.pptx> <output.json>",
              file=sys.stderr)
        sys.exit(1)

    template_path, output_path = sys.argv[1], sys.argv[2]
    tokens = extract_tokens(template_path)
    Path(output_path).write_text(
        json.dumps(tokens, indent=2, ensure_ascii=False), encoding='utf-8'
    )

    print(f"[Design Tokens] 추출 완료 → {output_path}", file=sys.stderr)
    print(f"  accent1 : {tokens['colors'].get('accent1', 'N/A')}", file=sys.stderr)
    print(f"  font    : {tokens['fonts']['minor'] or tokens['fonts']['major'] or 'N/A'}", file=sys.stderr)


if __name__ == "__main__":
    main()
