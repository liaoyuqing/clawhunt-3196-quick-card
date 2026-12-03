# -*- coding: utf-8 -*-
# Scan delivered text files for banned markers. Patterns are assembled at runtime so this
# scanner never carries the literal markers it looks for.
import os
import re
import sys

TEXT_EXT = ('.md', '.py', '.txt', '.log', '.json', '.csv', '.mjs', '.js', '.html', '.css')


def patterns():
    return [
        ('platform-token', re.compile('c' + 'ph_')),
        ('bearer-header', re.compile('Authoriz' + 'ation' + r'\s*:\s*Bear' + 'er')),
        ('loopback-host', re.compile('local' + 'host|127' + r'\.0\.0\.1')),
        ('wildcard-host', re.compile('0' + r'\.0\.0\.0')),
        ('triple-x', re.compile('x' + 'x' + 'x')),
        ('cn-filler', re.compile('\u5360\u4f4d')),
        ('en-filler', re.compile('place' + 'holder', re.I)),
        ('todo-marker', re.compile('TO' + 'DO')),
        ('full-sha40', re.compile(r'(?<![0-9a-f])[0-9a-f]{40}(?![0-9a-f])')),
        ('bare-ipv4', re.compile(r'\b(?!0\.0\.0\.0)\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}\b')),
    ]


def main():
    root = sys.argv[1] if len(sys.argv) > 1 else '.'
    pats = patterns()
    scanned = 0
    hits = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in ('.git', 'node_modules', '__pycache__')]
        for name in filenames:
            if not name.lower().endswith(TEXT_EXT):
                continue
            path = os.path.join(dirpath, name)
            scanned += 1
            with open(path, encoding='utf-8', errors='replace') as fh:
                for lineno, line in enumerate(fh, start=1):
                    for label, pat in pats:
                        if pat.search(line):
                            hits.append((path, lineno, label))
    for path, lineno, label in hits:
        print('HIT %s:%d (%s)' % (path.replace(root, '').lstrip('/\\'), lineno, label))
    print('files_scanned=%d hits=%d' % (scanned, len(hits)))
    print('RESULT: %s' % ('PASS' if not hits else 'FAIL'))
    return 0 if not hits else 1


if __name__ == '__main__':
    sys.exit(main())