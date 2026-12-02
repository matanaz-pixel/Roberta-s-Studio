#!/usr/bin/env python3
"""Roberta's Studio - command line. Runs the same index.html/app.js in headless Chrome and saves a PDF,
so the web tool and the command line always give the same result.

  python3 python/build_pdf.py INPUT.xlsx OUT.pdf                    # default sheets (skips "לא רלוונטי")
  python3 python/build_pdf.py INPUT.xlsx OUT.pdf --sheets all
  python3 python/build_pdf.py INPUT.xlsx OUT.pdf --sheets "טאבון|פס קר"
  python3 python/build_pdf.py INPUT.xlsx OUT.pdf --boxes "שם גיליון|שם גיליון"   # writing cells only in these sheets
  python3 python/build_pdf.py INPUT.xlsx OUT.pdf --boxes none
  python3 python/build_pdf.py INPUT.xlsx OUT.pdf --sub "עמדות הכנה"
  python3 python/build_pdf.py --closing OUT.pdf                      # fixed kitchen-closing form
  python3 python/build_pdf.py --recipes OUT.pdf                      # recipe book, read live from the sheet's web app
  python3 python/build_pdf.py --recipes OUT.pdf --csv recipes.csv    # ... or from a CSV export of the recipes tab
  python3 python/build_pdf.py --recipes OUT.pdf --cats "פס קר|טאבון"  # only these categories
  python3 python/build_pdf.py --studio DOC.json OUT.pdf              # free studio: a design file (json), Word (docx) or CSV
Needs google-chrome or chromium. No python packages.
"""
import argparse, os, shutil, subprocess, sys, urllib.parse

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def chrome():
    for c in ('google-chrome', 'google-chrome-stable', 'chromium', 'chromium-browser'):
        if shutil.which(c):
            return shutil.which(c)
    sys.exit('google-chrome / chromium not found')


def run(url, out=None, dump=False):
    args = [chrome(), '--headless=new', '--no-sandbox', '--allow-file-access-from-files',
            '--no-pdf-header-footer', '--virtual-time-budget=30000']
    args += ['--dump-dom'] if dump else ['--print-to-pdf=' + out]
    r = subprocess.run(args + [url], capture_output=True, text=True)
    return r.stdout


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('input', nargs='?')
    ap.add_argument('output', nargs='?')
    ap.add_argument('--closing', metavar='OUT_PDF')
    ap.add_argument('--recipes', metavar='OUT_PDF')
    ap.add_argument('--studio', metavar='SRC')
    ap.add_argument('--csv')
    ap.add_argument('--cats')
    ap.add_argument('--sheets')
    ap.add_argument('--boxes')
    ap.add_argument('--sub')
    a = ap.parse_args()
    index = 'file://' + os.path.join(ROOT, 'index.html')
    if a.closing:
        run(index + '?form=closing', os.path.abspath(a.closing))
        print('wrote', a.closing)
        return
    if a.studio:
        if not a.input:
            ap.error('--studio SRC OUT.pdf')
        ext = os.path.splitext(a.studio)[1].lower()
        if ext not in ('.json', '.docx', '.csv'):
            sys.exit('studio supports .json, .docx, .csv')
        tmp = os.path.join(ROOT, '.input' + ext)
        shutil.copyfile(a.studio, tmp)
        url = index + '?' + urllib.parse.urlencode({'form': 'studio', 'src': '.input' + ext})
        try:
            dom = run(url, dump=True)
            msg = dom.split('id="msg">', 1)[1].split('<', 1)[0] if 'id="msg">' in dom else ''
            if 'לא הצלחתי' in msg or 'לא תקין' in msg or 'נכשלה' in msg:
                sys.exit('failed: ' + msg)
            run(url, os.path.abspath(a.input))
            print('wrote', a.input, '|', msg)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)
        return
    if a.recipes:
        q = {'form': 'recipes'}
        tmp = None
        if a.csv:
            tmp = os.path.join(ROOT, '.input.csv')
            shutil.copyfile(a.csv, tmp)
            q['src'] = '.input.csv'
        if a.cats:
            q['cats'] = a.cats
        url = index + '?' + urllib.parse.urlencode(q)
        try:
            dom = run(url, dump=True)
            msg = dom.split('id="msg">', 1)[1].split('<', 1)[0] if 'id="msg">' in dom else ''
            if 'לא הצלחתי' in msg or 'לא נמצאו' in msg or 'נכשלה' in msg:
                sys.exit('failed: ' + msg)
            run(url, os.path.abspath(a.recipes))
            print('wrote', a.recipes, '|', msg)
        finally:
            if tmp and os.path.exists(tmp):
                os.remove(tmp)
        return
    if not (a.input and a.output):
        ap.error('INPUT.xlsx OUT.pdf required')
    tmp = os.path.join(ROOT, '.input.xlsx')
    shutil.copyfile(a.input, tmp)
    q = {'src': '.input.xlsx'}
    for k in ('sheets', 'boxes', 'sub'):
        if getattr(a, k) is not None:
            q[k] = getattr(a, k)
    url = index + '?' + urllib.parse.urlencode(q)
    try:
        dom = run(url, dump=True)
        msg = dom.split('id="msg">', 1)[1].split('<', 1)[0] if 'id="msg">' in dom else ''
        if 'נכשל' in msg or 'לא הצלחתי' in msg:
            sys.exit('failed: ' + msg)
        run(url, os.path.abspath(a.output))
        print('wrote', a.output, '|', msg)
    finally:
        os.remove(tmp)


if __name__ == '__main__':
    main()
