# -*- coding: utf-8 -*-
# Reproduce every check, write each raw log (with its exit code) into docs/checks/,
# then rebuild docs/checks/ac-states.log from the measured values.
import datetime
import os
import subprocess
import sys

try:
    sys.stdout.reconfigure(errors='replace')
except (AttributeError, ValueError):
    pass

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCX = 'deliverables/management-quick-card.docx'
PDF = 'deliverables/management-quick-card.pdf'
LOGS = 'docs/checks'
BAD = 'evidence/negative-control'


def run(cmd, log_name):
    # force UTF-8 stdio in the child so the captured log is byte-exact
    if cmd and cmd[0] == sys.executable:
        cmd = [cmd[0], '-X', 'utf8'] + list(cmd[1:])
    env = dict(os.environ, PYTHONIOENCODING='utf-8', PYTHONUTF8='1')
    proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True,
                          encoding='utf-8', errors='replace', env=env)
    out = (proc.stdout or '') + (proc.stderr or '')
    path = os.path.join(ROOT, LOGS, log_name)
    with open(path, 'w', encoding='utf-8') as fh:
        fh.write('# cmd: %s\n' % ' '.join(cmd))
        fh.write('# time: %s\n' % datetime.datetime.now().isoformat(timespec='seconds'))
        fh.write(out)
        fh.write('EXIT=%d\n' % proc.returncode)
    print(out.rstrip())
    print('[%s] EXIT=%d' % (log_name, proc.returncode))
    print('-' * 60)
    return proc.returncode


def main():
    os.makedirs(os.path.join(ROOT, LOGS), exist_ok=True)
    os.makedirs(os.path.join(ROOT, BAD), exist_ok=True)
    if not os.path.exists(os.path.join(ROOT, PDF)):
        print('PDF missing: %s' % PDF)
        print('Convert the DOCX with the office kit (document_convert, format=pdf) first.')
        return 3

    codes = {}
    codes['build'] = run([sys.executable, 'src/build_card.py', DOCX], '01-build.log')
    codes['content'] = run([sys.executable, 'tools/check_content.py', DOCX,
                            '--json-out', 'docs/checks/content-result.json'],
                           'ac1-ac3-content.log')
    codes['card'] = run([sys.executable, 'tools/check_card.py', DOCX,
                         '--json-out', 'docs/checks/card-result.json'], 'ac4-font.log')
    codes['pdf'] = run([sys.executable, 'tools/check_pdf.py', PDF,
                        '--json-out', 'docs/checks/pdf-result.json'], 'ac4-pdf.log')
    codes['render'] = run([sys.executable, 'tools/render_pages.py', PDF, 'evidence', '150'],
                          'ac4-render.log')

    # negative controls: each mutation must turn its assertion red (exit 1)
    bad_font = os.path.join(BAD, 'bad-font-8pt.docx')
    bad_content = os.path.join(BAD, 'bad-content-missing-definition.docx')
    run([sys.executable, 'tools/negctl_font.py', DOCX, bad_font], 'negctl-font-mutate.log')
    codes['neg_font'] = run([sys.executable, 'tools/check_card.py', bad_font],
                            'negctl-font.log')
    run([sys.executable, 'tools/negctl_content.py', DOCX, bad_content],
        'negctl-content-mutate.log')
    codes['neg_content'] = run([sys.executable, 'tools/check_content.py', bad_content],
                               'negctl-content.log')

    render_pages = 0
    with open(os.path.join(ROOT, LOGS, 'ac4-render.log'), encoding='utf-8') as fh:
        for line in fh:
            if line.startswith('pages='):
                render_pages = int(line.strip().split('=')[1])

    codes['evidence'] = run([sys.executable, 'tools/make_evidence.py',
                             '--card', 'docs/checks/card-result.json',
                             '--content', 'docs/checks/content-result.json',
                             '--pdf', 'docs/checks/pdf-result.json',
                             '--neg-font-exit', str(codes['neg_font']),
                             '--neg-content-exit', str(codes['neg_content']),
                             '--render-pages', str(render_pages)],
                            'ac-states-build.log')
    codes['scan'] = run([sys.executable, 'tools/scan_banned.py', '.'], 'banned-words.log')

    expect = {'build': 0, 'content': 0, 'card': 0, 'pdf': 0, 'render': 0,
              'neg_font': 1, 'neg_content': 1, 'evidence': 0, 'scan': 0}
    print('=== SUMMARY ===')
    ok = True
    for key, want in expect.items():
        got = codes.get(key)
        flag = 'OK' if got == want else 'MISMATCH'
        if got != want:
            ok = False
        print('%-12s exit=%s expected=%s %s' % (key, got, want, flag))
    print('OVERALL: %s' % ('PASS' if ok else 'FAIL'))
    return 0 if ok else 1


if __name__ == '__main__':
    sys.exit(main())