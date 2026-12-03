# -*- coding: utf-8 -*-
# Render every PDF page to PNG for a human layout check.
import os
import sys

try:
    import pymupdf
except ImportError:
    import fitz as pymupdf


def main():
    pdf = sys.argv[1]
    outdir = sys.argv[2] if len(sys.argv) > 2 else 'evidence'
    dpi = int(sys.argv[3]) if len(sys.argv) > 3 else 150
    os.makedirs(outdir, exist_ok=True)
    doc = pymupdf.open(pdf)
    for index, page in enumerate(doc, start=1):
        pix = page.get_pixmap(dpi=dpi)
        target = os.path.join(outdir, 'page-%d.png' % index)
        pix.save(target)
        print('page=%d png=%s size=%dx%d dpi=%d' % (index, target, pix.width, pix.height, dpi))
    print('pages=%d' % doc.page_count)
    return 0


if __name__ == '__main__':
    sys.exit(main())