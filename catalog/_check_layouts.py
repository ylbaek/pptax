from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
import json
from pathlib import Path
from build_engine import get_layout_for_category, get_layout_for_category_fallback

SESSION = r'C:\Users\JEONGBAEK\Desktop\PPT\web\backend\tmp\bf06306c-e873-4fb5-9dcf-ac6e7a50f2e6'
mapping = json.loads(Path(SESSION + r'\mapping.json').read_text(encoding='utf-8-sig'))
prs = Presentation(SESSION + r'\template.pptx')

for cat in ['COVER', 'LIST_3', 'LIST_4', 'ROADMAP', 'COMPARE_2']:
    exact = get_layout_for_category(prs, cat, mapping)
    if exact:
        ph_info = [(p.placeholder_format.idx, str(p.placeholder_format.type).split('.')[-1]) for p in sorted(exact.placeholders, key=lambda x: x.placeholder_format.idx)]
        print(f'{cat}: EXACT ph={ph_info}')
    else:
        fb = get_layout_for_category_fallback(prs, cat, mapping)
        if fb:
            ph_info = [(p.placeholder_format.idx, str(p.placeholder_format.type).split('.')[-1]) for p in sorted(fb.placeholders, key=lambda x: x.placeholder_format.idx)]
            print(f'{cat}: FALLBACK ph={ph_info}')
        else:
            print(f'{cat}: NO LAYOUT')
