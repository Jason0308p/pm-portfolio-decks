"""
Convert all 12 PPTX (30-slide versions) to PNG for the web viewer.
Runs one file at a time to avoid COM crashes.
"""
import comtypes.client
import os, time, subprocess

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

def kill_ppt():
    subprocess.run(['taskkill', '/F', '/IM', 'POWERPNT.EXE'], capture_output=True)
    time.sleep(3)

def convert_one(pptx_path, out_dir, width=1920):
    kill_ppt()
    abs_pptx = os.path.abspath(pptx_path).replace('/', '\\')
    abs_out   = os.path.abspath(out_dir).replace('/', '\\')
    os.makedirs(abs_out, exist_ok=True)

    # Clear old PNGs (rebuilding 30-page version)
    for f in os.listdir(abs_out):
        if f.endswith('.png'):
            os.remove(os.path.join(abs_out, f))

    app = comtypes.client.CreateObject('PowerPoint.Application')
    app.Visible = True
    time.sleep(2)
    prs = app.Presentations.Open(abs_pptx, ReadOnly=True, Untitled=False, WithWindow=True)
    time.sleep(1)
    total = prs.Slides.Count
    h = int(width * 9 / 16)
    for i in range(1, total + 1):
        out_file = os.path.join(abs_out, f'slide-{i:02d}.png')
        prs.Slides(i).Export(out_file, 'PNG', width, h)
        print(f'  [{i}/{total}] done')
    prs.Close()
    app.Quit()
    time.sleep(3)
    kill_ppt()
    return total

results = {}
for src_folder, dst_folder in DECK_MAP:
    for lang, fname in [('en', 'deck.pptx'), ('zh', 'deck_zh.pptx')]:
        key = f'{dst_folder}/{lang}'
        src = f'{SRC}/{src_folder}/{fname}'
        dst = f'{DST}/{dst_folder}/{lang}'
        if not os.path.exists(src):
            print(f'SKIP (missing): {src}')
            continue
        print(f'\n=== {src_folder} [{lang}] ===')
        try:
            n = convert_one(src, dst)
            results[key] = n
            print(f'OK: {n} slides')
        except Exception as e:
            print(f'ERROR: {e}')
            results[key] = 0

print('\n=== SUMMARY ===')
for k, v in results.items():
    print(f'  {k}: {v} slides')
