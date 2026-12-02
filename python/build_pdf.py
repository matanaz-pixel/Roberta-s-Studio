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
    ap.add_argument('--sheets')
    ap.add_argument('--boxes')
    ap.add_argument('--sub')
    a = ap.parse_args()
    index = 'file://' + os.path.join(ROOT, 'index.html')
    if a.closing:
        run(index + '?form=closing', os.path.abspath(a.closing))
        print('wrote', a.closing)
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
