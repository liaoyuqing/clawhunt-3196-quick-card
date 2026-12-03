# -*- coding: utf-8 -*-
# AC4 source-file audit: every body run with text must carry sz >= 18 half-points (9pt).
# Parses word/document.xml directly (no rendering involved) and resolves style fallbacks.
import argparse
import json
import sys
import zipfile
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MIN_SZ = 18  # half-points: 18 == 9.0pt


def tag(name):
    return W + name


def run_text(el):
    return ''.join(t.text or '' for t in el.iter(tag('t')))


def load_style_sizes(z):
    sizes = {}
    default = 20
    try:
        root = ET.fromstring(z.read('word/styles.xml'))
    except KeyError:
        return sizes, default
    dd = root.find(tag('docDefaults'))
    if dd is not None:
        node = dd.find(tag('rPrDefault') + '/' + tag('rPr') + '/' + tag('sz'))
        if node is not None:
            default = int(node.get(tag('val')))
    for st in root.iter(tag('style')):
        node = st.find(tag('rPr') + '/' + tag('sz'))
        sid = st.get(tag('styleId'))
        if node is not None and sid:
            sizes[sid] = int(node.get(tag('val')))
    return sizes, default


def audit(path):
    z = zipfile.ZipFile(path)
    root = ET.fromstring(z.read('word/document.xml'))
    style_sizes, default_sz = load_style_sizes(z)
    runs = []
    for p in root.iter(tag('p')):
        pstyle = 'Normal'
        node = p.find(tag('pPr') + '/' + tag('pStyle'))
        if node is not None and node.get(tag('val')):
            pstyle = node.get(tag('val'))
        for r in p.findall(tag('r')):
            text = run_text(r)
            if not text.strip():
                continue
            sz_node = r.find(tag('rPr') + '/' + tag('sz'))
            if sz_node is not None:
                sz = int(sz_node.get(tag('val')))
                origin = 'explicit'
            else:
                sz = style_sizes.get(pstyle, default_sz)
                origin = 'style'
            runs.append({'sz': sz, 'origin': origin, 'text': text})
    bad = [r for r in runs if r['sz'] < MIN_SZ]
    return runs, bad


def main():
    ap = argparse.ArgumentParser(description='audit DOCX run font sizes')
    ap.add_argument('docx')
    ap.add_argument('--json-out', default=None)
    args = ap.parse_args()
    try:
        runs, bad = audit(args.docx)
    except Exception as exc:
        print('ERROR cannot audit %s: %s' % (args.docx, exc))
        return 2
    total = len(runs)
    explicit = len([r for r in runs if r['origin'] == 'explicit'])
    min_sz = min([r['sz'] for r in runs]) if runs else 0
    print('docx=%s' % args.docx)
    print('runs_with_text=%d' % total)
    print('explicit_sz_runs=%d style_inherited_runs=%d' % (explicit, total - explicit))
    print('min_sz=%d (%.1fpt) threshold=%d (9.0pt)' % (min_sz, min_sz / 2.0, MIN_SZ))
    print('violations=%d' % len(bad))
    for r in bad[:10]:
        snippet = r['text'].replace('\n', ' ')[:24]
        print('  VIOLATION sz=%d (%.1fpt) text=%s' % (r['sz'], r['sz'] / 2.0, snippet))
    status = 'PASS' if not bad else 'FAIL'
    print('RESULT: %s' % status)
    if args.json_out:
        with open(args.json_out, 'w', encoding='utf-8') as fh:
            json.dump({'docx': args.docx, 'runs': total, 'explicit': explicit,
                       'min_sz': min_sz, 'threshold': MIN_SZ,
                       'violations': len(bad),
                       'violating_text': [b['text'][:24] for b in bad[:10]],
                       'status': status}, fh, ensure_ascii=False, indent=1)
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(main())