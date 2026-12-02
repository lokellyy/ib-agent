#!/usr/bin/env python3
"""Make previews match PowerPoint for Garamond templates. Run once per session before rendering.

Installs the bundled EB Garamond (open-source, OFL) and tells fontconfig to use it wherever a
deck asks for "Garamond", so LibreOffice previews wrap text the way PowerPoint will, instead
of falling back to a much wider serif. Arial already previews exactly (Liberation Sans).
"""
import os, shutil, subprocess, glob
here = os.path.dirname(os.path.abspath(__file__))
src = os.path.join(here, '..', 'assets', 'fonts')
dst = os.path.expanduser('~/.local/share/fonts/sibc')
os.makedirs(dst, exist_ok=True)
for f in glob.glob(os.path.join(src, '*.otf')):
    shutil.copy(f, dst)
conf_dir = os.path.expanduser('~/.config/fontconfig')
os.makedirs(conf_dir, exist_ok=True)
conf = os.path.join(conf_dir, 'fonts.conf')
alias = """<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "fonts.dtd">
<fontconfig>
  <dir>~/.local/share/fonts</dir>
  <match target="pattern">
    <test qual="any" name="family"><string>Garamond</string></test>
    <edit name="family" mode="assign" binding="strong"><string>EB Garamond</string></edit>
  </match>
</fontconfig>
"""
open(conf, 'w').write(alias)
subprocess.run(['fc-cache', '-f'], check=False, capture_output=True)
res = subprocess.run(['fc-match', 'Garamond'], capture_output=True, text=True).stdout.strip()
print('Garamond now previews as:', res)
