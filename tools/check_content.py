# -*- coding: utf-8 -*-
# Content audit: front 7 metrics (definition + fictional example + drill-down table),
# back 3 risks, 4 agent-quality metrics with reading notes, 5 sample questions, 5 boundaries.
import argparse
import json
import re
import sys

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

FRONT_METRICS = ['在籍会员企业数', '出租率', '续约率', '活动场次与到场率',
                 '新增商机数', '商机转化率', '新人独立上岗天数']
AGENT_METRICS = ['采纳率', '复核退回率', '转人工率', '差错数']
RISK_TYPES = ['会员流失', '商机停滞', '投诉升级']
BOUNDARY_KEYS = {1: '只读', 2: '口径固定', 3: '不计算金额', 4: '复核队列', 5: '不得直接对外发送'}
ALLOWED_TABLES = ['会员明细表', '合同房源明细表', '合同到期明细表', '活动签到明细表',
                  '商机漏斗表', '新人带教记录表']

CHECKS = []


def rec(ac, item, expect, actual, ok, detail=''):
    CHECKS.append({'ac': ac, 'item': item, 'expect': expect, 'actual': actual,
                   'ok': bool(ok), 'detail': detail})
    print('%s|%s|%s|%s|%s' % (ac, item, expect, actual, 'PASS' if ok else 'FAIL'))


def body_items(doc):
    page = 1
    items = []
    for child in doc.element.body.iterchildren():
        if child.tag == qn('w:p'):
            items.append((page, 'p', Paragraph(child, doc)))
        elif child.tag == qn('w:tbl'):
            items.append((page, 'tbl', Table(child, doc)))
        else:
            continue
        for br in child.iter(qn('w:br')):
            if br.get(qn('w:type')) == 'page':
                page += 1
    return items


def pick_table(items, page, first_header):
    hits = [obj for pg, kind, obj in items
            if kind == 'tbl' and pg == page and obj.rows
            and obj.rows[0].cells[0].text.strip() == first_header]
    return hits[0] if len(hits) == 1 else None


def main():
    ap = argparse.ArgumentParser(description='audit quick-card content coverage')
    ap.add_argument('docx')
    ap.add_argument('--json-out', default=None)
    args = ap.parse_args()
    doc = Document(args.docx)
    items = body_items(doc)

    # ---- AC1: front page, 7 metrics x (definition, fictional example, drill-down table)
    front = pick_table(items, 1, '指标名称')
    rec('AC1', 'front_metrics_table_on_page1', 1, 1 if front is not None else 0, front is not None)
    if front is not None:
        rows = front.rows[1:]
        names = [r.cells[0].text.strip() for r in rows]
        rec('AC1', 'metric_count', len(FRONT_METRICS), len(rows), len(rows) == len(FRONT_METRICS))
        rec('AC1', 'metric_names_complete', len(FRONT_METRICS),
            len([n for n in FRONT_METRICS if n in names]),
            sorted(names) == sorted(FRONT_METRICS), ';'.join(names))
        kou, example, table_ref = 0, 0, 0
        bad = []
        for row in rows:
            cell = [c.text.strip() for c in row.cells]
            name, definition, sample, hint = cell[0], cell[1], cell[2], cell[3]
            ok_k = definition.startswith('口径：') and len(definition) >= 40
            ok_e = ('虚构示例' in sample) and bool(re.search(r'\d', sample))
            ok_t = any(name in hint for name in ALLOWED_TABLES)
            kou += 1 if ok_k else 0
            example += 1 if ok_e else 0
            table_ref += 1 if ok_t else 0
            if not (ok_k and ok_e and ok_t):
                bad.append(name)
        rec('AC1', 'definition_sentences', len(FRONT_METRICS), kou, kou == len(FRONT_METRICS), ','.join(bad))
        rec('AC1', 'fictional_example_values', len(FRONT_METRICS), example, example == len(FRONT_METRICS))
        rec('AC1', 'drilldown_table_pointers', len(FRONT_METRICS), table_ref, table_ref == len(FRONT_METRICS))

    # ---- AC2: back page, 4 agent-quality metrics each with a reading note
    agent = pick_table(items, 2, '指标')
    rec('AC2', 'agent_table_on_page2', 1, 1 if agent is not None else 0, agent is not None)
    if agent is not None:
        rows = agent.rows[1:]
        names = [r.cells[0].text.strip() for r in rows]
        rec('AC2', 'agent_metric_count', len(AGENT_METRICS), len(rows), len(rows) == len(AGENT_METRICS))
        rec('AC2', 'agent_metric_names', len(AGENT_METRICS),
            len([n for n in AGENT_METRICS if n in names]),
            sorted(names) == sorted(AGENT_METRICS), ';'.join(names))
        read_ok = 0
        for row in rows:
            note = row.cells[1].text.strip()
            if note.startswith('读法：') and len(note) >= 40:
                read_ok += 1
        rec('AC2', 'reading_notes', len(AGENT_METRICS), read_ok, read_ok == len(AGENT_METRICS))

    # ---- AC3a: back page, 3 risk types with meaning + suggested action
    risk = pick_table(items, 2, '风险类型')
    rec('AC3', 'risk_table_on_page2', 1, 1 if risk is not None else 0, risk is not None)
    if risk is not None:
        rows = risk.rows[1:]
        names = [r.cells[0].text.strip() for r in rows]
        rec('AC3', 'risk_type_count', len(RISK_TYPES), len(rows), len(rows) == len(RISK_TYPES))
        rec('AC3', 'risk_type_names', len(RISK_TYPES),
            len([n for n in RISK_TYPES if n in names]), sorted(names) == sorted(RISK_TYPES))
        mean_ok, act_ok = 0, 0
        for row in rows:
            mean = row.cells[1].text.strip()
            act = row.cells[2].text.strip()
            if mean.startswith('含义：') and len(mean) >= 30:
                mean_ok += 1
            if act.startswith('建议动作：') and len(act) >= 30:
                act_ok += 1
        rec('AC3', 'risk_meaning', len(RISK_TYPES), mean_ok, mean_ok == len(RISK_TYPES))
        rec('AC3', 'risk_suggested_action', len(RISK_TYPES), act_ok, act_ok == len(RISK_TYPES))

    # ---- AC3b: 5 sample questions on the back page
    questions = []
    for page, kind, obj in items:
        if kind != 'p' or page != 2:
            continue
        text = obj.text.strip()
        m = re.match(r'^问法([1-5])｜(.+)$', text)
        if m:
            questions.append((int(m.group(1)), m.group(2)))
    rec('AC3', 'sample_question_count', 5, len(questions), len(questions) == 5)
    rec('AC3', 'sample_question_numbering', 5,
        len(set(n for n, _ in questions)),
        sorted(n for n, _ in questions) == [1, 2, 3, 4, 5])
    rec('AC3', 'sample_question_form', 5,
        len([1 for _, body in questions if body.endswith('？')]),
        all(body.endswith('？') for _, body in questions))
    rec('AC3', 'sample_question_on_renewal', 1,
        len([1 for _, body in questions if '续约率' in body]),
        any('续约率' in body for _, body in questions))

    # ---- AC3c: 5 usage boundaries
    boundaries = {}
    for page, kind, obj in items:
        if kind != 'p' or page != 2:
            continue
        text = obj.text.strip()
        m = re.match(r'^边界([1-5])｜(.+)$', text)
        if m:
            boundaries[int(m.group(1))] = m.group(2)
    rec('AC3', 'usage_boundary_count', 5, len(boundaries), len(boundaries) == 5)
    keyed = sum(1 for i, key in BOUNDARY_KEYS.items()
                if i in boundaries and key in boundaries[i])
    rec('AC3', 'usage_boundary_keywords', 5, keyed, keyed == 5)

    failed = [c for c in CHECKS if not c['ok']]
    status = 'PASS' if not failed else 'FAIL'
    print('checks_total=%d failed=%d' % (len(CHECKS), len(failed)))
    print('RESULT: %s' % status)
    if args.json_out:
        def count(item):
            for c in CHECKS:
                if c['item'] == item:
                    return c['actual']
            return -1
        payload = {
            'docx': args.docx,
            'checks': CHECKS,
            'counts': {
                'ac1_metrics': count('metric_count'),
                'ac1_definitions': count('definition_sentences'),
                'ac1_examples': count('fictional_example_values'),
                'ac1_table_refs': count('drilldown_table_pointers'),
                'ac2_metrics': count('agent_metric_count'),
                'ac2_readings': count('reading_notes'),
                'ac3_risks': count('risk_type_count'),
                'ac3_questions': count('sample_question_count'),
                'ac3_boundaries': count('usage_boundary_count'),
            },
            'status': status,
        }
        with open(args.json_out, 'w', encoding='utf-8') as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=1)
    return 0 if status == 'PASS' else 1


if __name__ == '__main__':
    sys.exit(main())