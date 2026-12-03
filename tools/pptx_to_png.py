"""
PPTX → PNG converter — only converts missing slides (safe to re-run)
"""
import comtypes.client
import os
import time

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

def convert(pptx_path, out_dir, width=1920):
    pptx_abs = os.path.abspath(pptx_path).replace('/', '\\')
    out_abs   = os.path.abspath(out_dir).replace('/', '\\')
    os.makedirs(out_abs, exist_ok=True)

    app = comtypes.client.CreateObject('PowerPoint.Application')
    app.Visible = True
    time.sleep(1)
    prs = app.Presentations.Open(pptx_abs, ReadOnly=True, Untitled=False, WithWindow=True)
    total = prs.Slides.Count
    h = int(width * 9 / 16)

    converted = 0
    for i in range(1, total + 1):
        out_file = os.path.join(out_abs, f'slide-{i:02d}.png')
        if os.path.exists(out_file):
            print(f'  skip {i}/{total}')
            continue
        prs.Slides(i).Export(out_file, 'PNG', width, h)
        print(f'  [{i}/{total}] {out_file}')
        converted += 1

    prs.Close()
    app.Quit()
    time.sleep(1)
    return total, converted

for src_folder, dst_folder in DECK_MAP:
    for lang, fname in [('en', 'deck.pptx'), ('zh', 'deck_zh.pptx')]:
        src = f'{SRC}/{src_folder}/{fname}'
        dst = f'{DST}/{dst_folder}/{lang}'
        existing = len([f for f in os.listdir(dst) if f.endswith('.png')]) if os.path.exists(dst) else 0
        if not os.path.exists(src):
            print(f'SKIP (no file): {src}')
            continue
        print(f'\n=== {src_folder} [{lang}] (existing={existing}) ===')
        try:
            total, done = convert(src, dst)
            print(f'  Done: {done} new, {total} total')
        except Exception as e:
            print(f'  ERROR: {e}')
