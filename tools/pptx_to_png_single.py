"""
Convert a single PPTX to PNG. Run separately for each file to avoid COM crash.
Usage: python pptx_to_png_single.py <pptx_path> <out_dir>
"""
import comtypes.client
import os, sys, time, subprocess

def kill_ppt():
    subprocess.run(['taskkill', '/F', '/IM', 'POWERPNT.EXE'], capture_output=True)
    time.sleep(2)

def convert(pptx_path, out_dir, width=1920):
    kill_ppt()
    pptx_abs = os.path.abspath(pptx_path).replace('/', '\\')
    out_abs   = os.path.abspath(out_dir).replace('/', '\\')
    os.makedirs(out_abs, exist_ok=True)

    app = comtypes.client.CreateObject('PowerPoint.Application')
    app.Visible = True
    time.sleep(2)
    prs = app.Presentations.Open(pptx_abs, ReadOnly=True, Untitled=False, WithWindow=True)
    time.sleep(1)
    total = prs.Slides.Count
    h = int(width * 9 / 16)
    done = 0
    for i in range(1, total + 1):
        f = os.path.join(out_abs, f'slide-{i:02d}.png')
        if os.path.exists(f):
            print(f'  skip {i}/{total}'); continue
        prs.Slides(i).Export(f, 'PNG', width, h)
        print(f'  [{i}/{total}] OK'); done += 1
    prs.Close()
    app.Quit()
    time.sleep(2)
    kill_ppt()
    print(f'Done: {done} new / {total} total')
    return total

if __name__ == '__main__':
    convert(sys.argv[1], sys.argv[2])
