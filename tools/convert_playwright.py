"""
PPTX → PNG via python-pptx text extraction + Playwright screenshot.
No Office/LibreOffice required. Fully headless.
"""
import asyncio, os, re
from pathlib import Path
from pptx import Presentation
from pptx.util import Pt
from playwright.async_api import async_playwright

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

W, H = 1920, 1080

def get_slide_content(slide):
    """Extract title and body text from a slide."""
    title = ''
    bodies = []
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text.strip()
        if not text:
            continue
        # Heuristic: title is usually first/largest shape or placeholder type 13/15
        try:
            ph = shape.placeholder_format
            if ph and ph.idx in (0, 1):  # title / body
                if ph.idx == 0:
                    title = text
                else:
                    bodies.append(text)
                continue
        except Exception:
            pass
        if not title:
            title = text
        else:
            bodies.append(text)
    return title, bodies

def slide_to_html(title, bodies, slide_num, total):
    """Render slide content as an HTML page."""
    # Escape HTML
    def esc(s):
        return s.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')

    title_h = esc(title)
    # Split each body by newlines, render as bullets
    bullet_html = ''
    for body in bodies:
        lines = [l.strip() for l in body.split('\n') if l.strip()]
        for line in lines:
            bullet_html += f'<li>{esc(line)}</li>\n'

    body_section = f'<ul>{bullet_html}</ul>' if bullet_html else ''

    return f'''<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
  * {{ margin:0; padding:0; box-sizing:border-box; }}
  body {{
    width:{W}px; height:{H}px; overflow:hidden;
    background:#1a2744;
    font-family:-apple-system,BlinkMacSystemFont,'Segoe UI','Noto Sans TC',sans-serif;
    color:#e6edf3;
    display:flex; flex-direction:column; justify-content:center;
    padding:80px 100px;
  }}
  .slide-num {{
    position:absolute; bottom:32px; right:48px;
    font-size:18px; color:#8b949e;
  }}
  .accent {{ width:80px; height:5px; background:#00b4d8; border-radius:3px; margin-bottom:36px; }}
  h1 {{
    font-size:52px; font-weight:700; line-height:1.2;
    color:#ffffff; margin-bottom:40px;
    text-shadow: 0 2px 8px rgba(0,0,0,0.3);
  }}
  ul {{
    list-style:none; padding:0;
  }}
  ul li {{
    font-size:28px; line-height:1.6; padding:10px 0 10px 36px;
    position:relative; color:#e6edf3;
    border-bottom:1px solid rgba(255,255,255,0.08);
  }}
  ul li:last-child {{ border-bottom:none; }}
  ul li::before {{
    content:'▸'; position:absolute; left:0;
    color:#00b4d8; font-size:22px; top:12px;
  }}
</style>
</head>
<body>
  <div class="accent"></div>
  <h1>{title_h}</h1>
  {body_section}
  <div class="slide-num">{slide_num} / {total}</div>
</body>
</html>'''

async def screenshot_slides(pptx_path, out_dir):
    prs = Presentation(pptx_path)
    total = len(prs.slides)
    os.makedirs(out_dir, exist_ok=True)
    # Clear old PNGs
    for f in Path(out_dir).glob('*.png'):
        f.unlink()

    async with async_playwright() as p:
        browser = await p.chromium.launch()
        page = await browser.new_page(viewport={'width': W, 'height': H})
        for i, slide in enumerate(prs.slides, 1):
            title, bodies = get_slide_content(slide)
            if not title:
                title = f'Slide {i}'
            html = slide_to_html(title, bodies, i, total)
            await page.set_content(html, wait_until='networkidle')
            out = os.path.join(out_dir, f'slide-{i:02d}.png')
            await page.screenshot(path=out, full_page=False)
            print(f'  [{i}/{total}] {title[:50]}')
        await browser.close()
    return total

async def main():
    results = {}
    for src_folder, dst_folder in DECK_MAP:
        for lang, fname in [('en', 'deck.pptx'), ('zh', 'deck_zh.pptx')]:
            key = f'{dst_folder}/{lang}'
            src = f'{SRC}/{src_folder}/{fname}'
            dst = f'{DST}/{dst_folder}/{lang}'
            if not os.path.exists(src):
                print(f'SKIP: {src}')
                continue
            print(f'\n=== {src_folder} [{lang}] ===')
            try:
                n = await screenshot_slides(src, dst)
                results[key] = n
            except Exception as e:
                print(f'  ERROR: {e}')
                results[key] = 0

    print('\n=== SUMMARY ===')
    for k, v in results.items():
        status = '✅' if v >= 28 else ('⚠️' if v > 0 else '❌')
        print(f'  {status} {k}: {v} slides')

asyncio.run(main())
