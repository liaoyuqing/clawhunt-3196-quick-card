# -*- coding: utf-8 -*-
# AC4 page-geometry audit: the exported PDF must be exactly 2 A4 pages.
import argparse
import json
import sys

from pypdf import PdfReader

A4_W = 595.276
A4_H = 841.890
TOL = 2.0


def main():
    ap = argparse.ArgumentParser(description='audit PDF page count and page size')
    ap.add_argument('pdf')
    ap.add_argument('--expect-pages', type=int, default=2)
    ap.add_argument('--json-out', default=None)
    args = ap.parse_args()
    try:
        reader = PdfReader(args.pdf)
    except Exception as exc:
        print('ERROR cannot read %s: %s' % (args.pdf, exc))
        return 2
    pages = len(reader.pages)
    box = reader.pages[0].mediabox
    width = float(box.width)
    height = float(box.height)
    size_ok = abs(width - A4_W) <= TOL and abs(height - A4_H) <= TOL
    pages_ok = pages == args.expect_pages
    print('pdf=%s' % args.pdf)
    print('pages=%d expect=%d' % (pages, args.expect_pages))
    print('page1_size=%.1fx%.1fpt a4=%.1fx%.1fpt size_ok=%s'
          % (width, height, A4_W, A4_H, size_ok))
    status = 'PASS' if (pages_ok and size_ok) else 'FAIL'
    print('RESULT: %s' % status)
    if args.json_out:
        with open(args.json_out, 'w', encoding='utf-8') as fh:
            json.dump({'pdf': args.pdf, 'pages': pages, 'expect_pages': args.expect_pages,
                       'width_pt': round(width, 2), 'height_pt': round(height, 2),
                       'size_ok': size_ok, 'status': status},
                      fh, ensure_ascii=False, indent=1)
    return 0 if status == 'PASS' else 1


if __name__ == '__main__':
    sys.exit(main())