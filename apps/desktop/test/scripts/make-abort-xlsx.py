"""Writes test/fixtures/no-cellstyles.xlsx: Portfolio.xlsx with <cellStyles> removed
from xl/styles.xml. IronCalc 0.9.1 panics on it (styles.rs index out of bounds) and
the panic aborts the process (SIGABRT), which the app must survive."""
import os, re, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, '../fixtures/Portfolio.xlsx')
OUT = os.path.join(HERE, '../fixtures/no-cellstyles.xlsx')
with zipfile.ZipFile(SRC) as z:
    files = {n: z.read(n) for n in z.namelist()}
styles = files['xl/styles.xml'].decode()
files['xl/styles.xml'] = re.sub(r'<cellStyles[^>]*>.*?</cellStyles>', '', styles, flags=re.S).encode()
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for n, data in files.items():
        z.writestr(n, data)
print('wrote', os.path.normpath(OUT))
