#!/usr/bin/env python3
"""Recalculate an Excel workbook headless with LibreOffice and list formula errors.

openpyxl writes formulas without results. This opens the file in LibreOffice (forced to
recalculate every formula on load), saves a copy with the computed values, and scans it for
errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, #NULL!, Err:5xx).

Usage: python recalc.py model.xlsx [--out recalculated.xlsx] [--inplace]
Exit code 1 if any formula error is found.
"""
import argparse
import glob
import os
import shutil
import subprocess
import sys
import tempfile

ERRORS = ('#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#NULL!', 'Err:', '#ERR')

_XCU = '''<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
'''


def soffice():
    """Path to the LibreOffice binary, or None."""
    for c in (os.environ.get('SOFFICE'), shutil.which('soffice'), shutil.which('libreoffice'),
              '/Applications/LibreOffice.app/Contents/MacOS/soffice', '/usr/bin/soffice', '/usr/lib/libreoffice/program/soffice'):
        if c and os.path.exists(c):
            return c
    return None


def recalc(path, out=None, timeout=180, passes=2):
    """Recalculate `path` in LibreOffice. Returns the path of the recalculated copy.

    Two passes by default: with iterative calculation on (the debt schedule's circularity switch),
    LibreOffice can leave a few cells on the loop one step behind after the first pass. The second
    pass starts from the first pass's values and settles them. Excel does not need this."""
    src = path
    for i in range(passes):
        src = _recalc_once(src, out if i == passes - 1 else None, timeout)
    return src


def _recalc_once(path, out=None, timeout=180):
    exe = soffice()
    if exe is None:
        raise RuntimeError('LibreOffice not found. Install it (brew install --cask libreoffice, or '
                           'apt-get install libreoffice-calc) or set SOFFICE to its path.')
    path = os.path.abspath(path)
    work = tempfile.mkdtemp(prefix='recalc_')
    profile = os.path.join(work, 'profile')
    os.makedirs(os.path.join(profile, 'user'))
    with open(os.path.join(profile, 'user', 'registrymodifications.xcu'), 'w') as f:
        f.write(_XCU)
    outdir = os.path.join(work, 'out')
    cmd = [exe, f'-env:UserInstallation=file://{profile}', '--headless', '--norestore', '--calc',
           '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', outdir, path]
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    made = glob.glob(os.path.join(outdir, '*.xlsx'))
    if not made:
        raise RuntimeError(f'LibreOffice did not write a file.\n{r.stdout}\n{r.stderr}')
    out = os.path.abspath(out) if out else os.path.join(work, os.path.basename(path))
    shutil.move(made[0], out)
    shutil.rmtree(profile, ignore_errors=True)
    return out


def formula_errors(path):
    """[(sheet, cell, value)] for every cell whose computed value is an error. Needs cached values."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    bad = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith(ERRORS):
                    bad.append((ws.title, c.coordinate, c.value))
    return bad


def empty_formulas(original, recalculated):
    """Formula cells that came back with no value at all (a sign LibreOffice did not calculate)."""
    import openpyxl
    f = openpyxl.load_workbook(original)
    v = openpyxl.load_workbook(recalculated, data_only=True)
    miss = []
    for ws in f.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('=') and v[ws.title][c.coordinate].value is None:
                    miss.append((ws.title, c.coordinate))
    return miss


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('workbook')
    ap.add_argument('--out')
    ap.add_argument('--inplace', action='store_true', help='replace the file with the recalculated copy')
    a = ap.parse_args()
    out = recalc(a.workbook, a.workbook if a.inplace else a.out)
    errs = formula_errors(out)
    print(f'Recalculated: {out}')
    if errs:
        print(f'{len(errs)} formula error(s):')
        for s, c, v in errs[:50]:
            print(f'  {s}!{c}: {v}')
        sys.exit(1)
    print('0 formula errors.')


if __name__ == '__main__':
    main()
