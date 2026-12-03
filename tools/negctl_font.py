# -*- coding: utf-8 -*-
# Negative control for AC4: shrink one run to 8pt (sz 16). check_card.py must then fail.
import sys

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def set_sz(run_el, half_points):
    rpr = run_el.find(qn('w:rPr'))
    if rpr is None:
        rpr = OxmlElement('w:rPr')
        run_el.insert(0, rpr)
    sz = rpr.find(qn('w:sz'))
    if sz is None:
        sz = OxmlElement('w:sz')
        rpr.append(sz)
    sz.set(qn('w:val'), str(half_points))


def main():
    src, dst = sys.argv[1], sys.argv[2]
    needle = sys.argv[3] if len(sys.argv) > 3 else '在籍会员企业数'
    doc = Document(src)
    for r in doc.element.body.iter(qn('w:r')):
        text = ''.join(t.text or '' for t in r.iter(qn('w:t')))
        if text.strip() and needle in text:
            set_sz(r, 16)
            print('patched run to sz=16 (8.0pt): %s' % text[:20])
            doc.save(dst)
            print('saved negative-control docx: %s' % dst)
            return 0
    print('ERROR no run matched: %s' % needle)
    return 2


if __name__ == '__main__':
    sys.exit(main())