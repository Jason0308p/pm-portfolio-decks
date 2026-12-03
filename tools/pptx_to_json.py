"""
Export PPTX slide content to JSON for web rendering.
No PNG files needed - viewer renders HTML directly from JSON.
"""
import json, os, sys
from pptx import Presentation

SRC = 'C:/Users/syf/Desktop/code/vs_code/n8n_project/_outapp'
DST = 'C:/Users/syf/Desktop/code/vs_code/pm-portfolio-decks/decks'

DECK_MAP = [
    ('01_GA4_GSC',        '01-ga4-gsc'),
    ('02_台股輿情',        '02-taiwan-stock'),
    ('03_Schooling',      '03-schooling'),
    ('04_Shopify',        '04-shopify'),
    ('05_LINE_AI',        '05-line-ai'),
    ('06_Portfolio_Demo', '06-portfolio-demo'),
]

def pptx_to_json(pptx_path):
    prs = Presentation(pptx_path)
    slides = []
    for slide in prs.slides:
        shapes_text = []
        title = ''
        bullets = []
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for i, para in enumerate(shape.text_frame.paragraphs):
                text = para.text.strip()
                if not text:
                    continue
                level = para.level
                # Detect title: first non-empty para at level 0, or placeholder idx 0
                is_title = False
                try:
                    if shape.placeholder_format and shape.placeholder_format.idx == 0:
                        is_title = True
                except:
                    pass
                if is_title or (not title and level == 0 and len(text) < 120):
                    if not title:
                        title = text
                        continue
                bullets.append({'text': text, 'level': level})
        slides.append({'title': title, 'bullets': bullets})
    return slides

for src_folder, dst_folder in DECK_MAP:
    for lang, fname in [('en', 'deck.pptx'), ('zh', 'deck_zh.pptx')]:
        src = f'{SRC}/{src_folder}/{fname}'
        dst_dir = f'{DST}/{dst_folder}'
        dst_file = f'{dst_dir}/slides_{lang}.json'
        if not os.path.exists(src):
            print(f'SKIP: {src}')
            continue
        print(f'Converting {src_folder} [{lang}]...')
        slides = pptx_to_json(src)
        os.makedirs(dst_dir, exist_ok=True)
        with open(dst_file, 'w', encoding='utf-8') as f:
            json.dump(slides, f, ensure_ascii=False, indent=2)
        print(f'  {len(slides)} slides → {dst_file}')

print('\nDone.')
