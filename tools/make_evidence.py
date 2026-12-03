# -*- coding: utf-8 -*-
# Compose docs/checks/ac-states.log from the check JSON outputs (5 columns, expected == actual).
import argparse
import json
import sys

FIELDS = ['AC编号', '状态项', '期望值', '实测值', '证据文件']


def load(path):
    with open(path, encoding='utf-8') as fh:
        return json.load(fh)


def main():
    ap = argparse.ArgumentParser(description='build ac-states.log')
    ap.add_argument('--card', required=True)
    ap.add_argument('--content', required=True)
    ap.add_argument('--pdf', required=True)
    ap.add_argument('--neg-font-exit', type=int, required=True)
    ap.add_argument('--neg-content-exit', type=int, required=True)
    ap.add_argument('--render-pages', type=int, required=True)
    ap.add_argument('--out', default='docs/checks/ac-states.log')
    args = ap.parse_args()

    card = load(args.card)
    content = load(args.content)
    pdf = load(args.pdf)
    c = content['counts']
    content_log = 'docs/checks/ac1-ac3-content.log'
    font_log = 'docs/checks/ac4-font.log'
    rows = [
        ('AC1', '正面核心指标数', 7, c['ac1_metrics'], content_log),
        ('AC1', '指标口径句数', 7, c['ac1_definitions'], content_log),
        ('AC1', '虚构示例值数', 7, c['ac1_examples'], content_log),
        ('AC1', '明细表指向数', 7, c['ac1_table_refs'], content_log),
        ('AC1', '反向对照(删一项口径)退出码', 1, args.neg_content_exit,
         'docs/checks/negctl-content.log'),
        ('AC2', 'Agent月报指标读法数', 4, c['ac2_readings'], content_log),
        ('AC3', '背面风险类型数(含义+动作)', 3, c['ac3_risks'], content_log),
        ('AC3', '问数示例问法数', 5, c['ac3_questions'], content_log),
        ('AC3', '使用边界条数', 5, c['ac3_boundaries'], content_log),
        ('AC4', '正文最小字号sz(9pt=18)', 18, card['min_sz'], font_log),
        ('AC4', '字号违规run数', 0, card['violations'], font_log),
        ('AC4', '反向对照(8pt字号)退出码', 1, args.neg_font_exit,
         'docs/checks/negctl-font.log'),
        ('AC4', 'PDF页数', 2, pdf['pages'], 'docs/checks/ac4-pdf.log'),
        ('AC4', '渲染自查页数', 2, args.render_pages, 'evidence/page-1.png'),
    ]
    lines = ['|'.join(FIELDS)]
    mismatched = []
    for ac, item, expect, actual, evidence in rows:
        lines.append('|'.join([ac, item, str(expect), str(actual), evidence]))
        if str(expect) != str(actual):
            mismatched.append(item)
    with open(args.out, 'w', encoding='utf-8', newline='') as fh:
        fh.write('\n'.join(lines) + '\n')
    print('wrote %s rows=%d' % (args.out, len(rows)))
    for line in lines:
        print(line)
    if mismatched:
        print('MISMATCH: %s' % ', '.join(mismatched))
        return 1
    print('RESULT: PASS (expected == actual for every row)')
    return 0


if __name__ == '__main__':
    sys.exit(main())