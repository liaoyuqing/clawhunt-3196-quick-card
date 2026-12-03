# -*- coding: utf-8 -*-
# Negative control for AC1: wipe one metric definition cell. check_content.py must then fail.
import sys

from docx import Document


def main():
    src, dst = sys.argv[1], sys.argv[2]
    metric = sys.argv[3] if len(sys.argv) > 3 else '出租率'
    doc = Document(src)
    hits = 0
    for table in doc.tables:
        for row in table.rows:
            if len(row.cells) >= 4 and row.cells[0].text.strip() == metric:
                for p in row.cells[1].paragraphs:
                    for r in p.runs:
                        r.text = ''
                hits += 1
    if hits != 1:
        print('ERROR expected exactly 1 row for %s, found %d' % (metric, hits))
        return 2
    doc.save(dst)
    print('cleared definition cell of %s, saved: %s' % (metric, dst))
    return 0


if __name__ == '__main__':
    sys.exit(main())