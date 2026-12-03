# -*- coding: utf-8 -*-
# Build the A4 two-page management quick-reference card (DOCX source file).
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = 'Microsoft YaHei'
NAVY = '1F3A5F'
BLUE = '2E5C8A'
INK = '1F2A37'
MUTED = '5B6B7C'
BAND = 'EAF0F6'
ZEBRA = 'F7FAFC'
RULE = 'C9D6E3'
THEAD = 'DCE6F0'


def force_font(rpr):
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rpr.insert(0, rf)
    for attr in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rf.set(qn(attr), FONT)
    return rf


def set_run(run, size, bold=False, color=INK):
    # Every run carries an explicit sz so the size audit is a source-file fact.
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)
    run.font.name = FONT
    force_font(run._element.get_or_add_rPr())


def add_para(doc, text='', size=9, bold=False, color=INK, before=0, after=0,
             line=12.0, align=None, indent=0.0, keep=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = Pt(line)
    pf.keep_with_next = keep
    if indent:
        pf.left_indent = Cm(indent)
    if align is not None:
        p.alignment = align
    if text:
        set_run(p.add_run(text), size, bold, color)
    return p


def cell_text(cell, text, size, bold=False, color=INK, line=12.0, align=None):
    p = cell.paragraphs[0]
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(line)
    if align is not None:
        p.alignment = align
    set_run(p.add_run(text), size, bold, color)
    return p


def shade_cell(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    tcPr.insert_element_before(shd, 'w:noWrap', 'w:tcMar', 'w:textDirection',
                               'w:tcFitText', 'w:vAlign', 'w:hideMark')


def shade_para(p, fill, left_bar=None):
    pPr = p._p.get_or_add_pPr()
    if left_bar:
        pbdr = OxmlElement('w:pBdr')
        edge = OxmlElement('w:left')
        edge.set(qn('w:val'), 'single')
        edge.set(qn('w:sz'), '18')
        edge.set(qn('w:space'), '4')
        edge.set(qn('w:color'), left_bar)
        pbdr.append(edge)
        pPr.insert_element_before(pbdr, 'w:shd', 'w:tabs', 'w:spacing', 'w:ind',
                                   'w:jc', 'w:rPr', 'w:sectPr')
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    pPr.insert_element_before(shd, 'w:tabs', 'w:spacing', 'w:ind', 'w:jc',
                               'w:rPr', 'w:sectPr')


def table_borders(table, color=RULE, sz=4):
    tblPr = table._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:val'), 'single')
        e.set(qn('w:sz'), str(sz))
        e.set(qn('w:space'), '0')
        e.set(qn('w:color'), color)
        borders.append(e)
    tblPr.insert_element_before(borders, 'w:shd', 'w:tblLayout', 'w:tblCellMar',
                                'w:tblLook', 'w:tblCaption')


def table_cell_margins(table, top=40, bottom=40, left=70, right=70):
    tblPr = table._tbl.tblPr
    mar = OxmlElement('w:tblCellMar')
    for name, val in (('top', top), ('left', left), ('bottom', bottom), ('right', right)):
        e = OxmlElement('w:' + name)
        e.set(qn('w:w'), str(val))
        e.set(qn('w:type'), 'dxa')
        mar.append(e)
    tblPr.insert_element_before(mar, 'w:tblLook', 'w:tblCaption')


def fix_table(table, widths):
    table.autofit = False
    tblPr = table._tbl.tblPr
    for i, w in enumerate(widths):
        table.columns[i].width = Cm(w)
    for row in table.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
    return table


def header_row(row, height=None):
    trPr = row._tr.get_or_add_trPr()
    h = OxmlElement('w:tblHeader')
    h.set(qn('w:val'), 'true')
    trPr.append(h)
    if height:
        rh = OxmlElement('w:trHeight')
        rh.set(qn('w:val'), str(int(height * 567)))
        rh.set(qn('w:hRule'), 'atLeast')
        trPr.insert_element_before(rh, 'w:tblHeader', 'w:tblCellSpacing', 'w:jc')


def min_height(row, cm):
    trPr = row._tr.get_or_add_trPr()
    rh = OxmlElement('w:trHeight')
    rh.set(qn('w:val'), str(int(cm * 567)))
    rh.set(qn('w:hRule'), 'atLeast')
    trPr.insert_element_before(rh, 'w:tblHeader', 'w:tblCellSpacing', 'w:jc')


def section(doc, text, before=7, after=3):
    p = add_para(doc, text, size=11, bold=True, color=NAVY,
                 before=before, after=after, line=14)
    shade_para(p, BAND, left_bar=NAVY)
    return p


FRONT = [
    ('在籍会员企业数',
     '口径：统计时点状态为「在籍」且未被软删除的会员企业主体数，按企业去重；不含已退租、已到期未续约与仅参观未签约企业。',
     '虚构示例：96 家（2026 年 11 月末）',
     '会员明细表｜按企业状态与到期日筛选'),
    ('出租率',
     '口径：已出租可租面积 ÷ 可租总面积 × 100%，按月末日快照取值；公摊面积与自用面积不计入分子和分母。',
     '虚构示例：87.4%（2026 年 11 月末）',
     '合同房源明细表｜逐间核对出租状态与面积'),
    ('续约率',
     '口径：本季到期合同中已续签合同数 ÷ 本季到期合同总数 × 100%；到期前 30 天内签约才算续签，跨季续签计入实际签约季。',
     '虚构示例：78.6%（2026 年第三季度）',
     '合同到期明细表｜按到期日与续签状态'),
    ('活动场次与到场率',
     '口径：场次为本季已结束的活动场数；到场率 = 实际签到人数 ÷ 报名人数 × 100%，签到以现场扫码为准，已取消报名不计入分母。',
     '虚构示例：42 场；到场率 73.5%（2026 年第三季度）',
     '活动签到明细表｜按场次导出签到名单'),
    ('新增商机数',
     '口径：本季新建、来源为会员推荐 / 资源对接 / 招商活动登记的商机条数；测试商机与内部演示商机不计入。',
     '虚构示例：318 条（2026 年第三季度）',
     '商机漏斗表｜按来源与建单日期'),
    ('商机转化率',
     '口径：本季成交商机数 ÷ 本季进入「已对接」及以后阶段的商机数 × 100%；同一商机多次流转只计一次，成交以合同生效为准。',
     '虚构示例：23.9%（2026 年第三季度）',
     '商机漏斗表｜看阶段停留天数与流失节点'),
    ('新人独立上岗天数',
     '口径：新人入职日到首次独立完成「会员接待 + 商机登记」双签核的日历天数，取当期入职批次的中位数。',
     '虚构示例：24 天（2026 年第二季度入职批次）',
     '新人带教记录表｜按批次与签核节点'),
]

RISKS = [
    ('会员流失',
     '含义：在籍企业数连续两个月净减，或本季到期未续合同占比超过 25%；识别信号是到访频次下降、服务工单长期无响应、续约沟通记录中断。',
     '建议动作：48 小时内由客户成功逐户回访并登记原因；高价值企业启动联合拜访；原因归入流失原因字典，月度复盘只看前三位根因。'),
    ('商机停滞',
     '含义：商机停留在「已对接」阶段超过 21 天且无新跟进记录，或同一商机被重复指派两次以上；表现为漏斗前段堆积、转化率虚高。',
     '建议动作：每周一导出停滞清单按负责人分派并设 7 天跟进期限；逾期自动回到公共池；连续两周停滞的商机由业务负责人一对一过单。'),
    ('投诉升级',
     '含义：同一会员 7 天内就同一事项投诉两次以上，或投诉 24 小时内未分级受理，或涉及安全、费用争议、对外承诺三类敏感事项。',
     '建议动作：立即升级为一级工单，2 小时内电话回访并书面确认处理人；费用争议同步财务复核、对外承诺同步法务；3 个工作日内书面回复并归档。'),
]

AGENT = [
    ('采纳率',
     '读法：员工采纳 AI 建议的次数 / 有效建议总次数。低于 60% 先查问题理解偏差或数据口径错位，不要直接归因于员工不用；单月 5 个百分点内的波动属正常，连续两月下降才立案。'),
    ('复核退回率',
     '读法：进入复核队列后被退回修改的条数 / 送审总条数。这是质量闸门指标：退回率上升说明送审前自检不足；稳定在 15% 到 25% 说明闸门有效，长期接近 0 反而要查复核是否走过场。'),
    ('转人工率',
     '读法：由 AI 转交人工处理的会话数 / 总会话数。必须按问题类型分层看：政策口径类应偏低，个案争议类应偏高；整体骤降先确认该转的有没有转出去。'),
    ('差错数',
     '读法：复核与抽检中确认的事实、口径、引用错误条数，是绝对数、不折算比例。差错数为 0 不等于没问题，必须同时看抽检覆盖率；每条差错挂到具体会话与环节，月度只追前三位根因。'),
]

QUESTIONS = [
    '问法1｜本季度续约率比上季度变化多少？',
    '问法2｜本月出租率低于 85% 的房源有哪些？',
    '问法3｜本季度新增商机里，会员推荐来源占比多少？',
    '问法4｜最近三个月到场率最低的三场活动是哪些？',
    '问法5｜本季度新人独立上岗天数的中位数是多少天？',
]

BOUNDARIES = [
    '边界1｜只读：只做查询与汇总，不提供写入、修改、删除入口，任何回答都不改变系统数据。',
    '边界2｜口径固定：只用看板已发布的口径版本，不得现场改口径；口径变更须先发布新版本再看数。',
    '边界3｜AI 不计算金额：金额一律回合同与财务系统按分取值，AI 只给字段指向，不给金额结论。',
    '边界4｜引用到对外材料前须进复核队列：写入汇报、对外材料或客户沟通前，先提交复核队列并由责任人签核。',
    '边界5｜不得直接对外发送：AI 输出不得直接转发给会员企业或外部合作方，对外口径由品牌与业务负责人统一出口。',
]


def build(path):
    doc = Document()
    st = doc.styles['Normal']
    st.font.name = FONT
    st.font.size = Pt(9)
    force_font(st.element.get_or_add_rPr())

    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.3)
    sec.bottom_margin = Cm(1.2)
    sec.left_margin = Cm(1.5)
    sec.right_margin = Cm(1.5)
    sec.header_distance = Cm(0.8)
    sec.footer_distance = Cm(0.8)

    # ---------- page 1: front ----------
    add_para(doc, '会员空间平台 · 管理层速查卡', size=17, bold=True, color=NAVY, line=21)
    add_para(doc, '正面｜管理驾驶舱 7 个核心指标：口径 · 虚构示例值 · 异常时先看哪张明细表',
             size=10, bold=True, color=BLUE, before=1, after=1, line=13)
    add_para(doc, '卡片版本 v1.0｜内部培训材料｜所有数值均为虚构示例，不代表任何真实经营数据',
             size=9, color=MUTED, after=6, line=12)

    section(doc, '一、7 个核心指标：一句话口径 · 虚构示例值 · 异常时先看哪张明细表', before=2)
    widths = [3.0, 6.6, 4.4, 3.8]
    tbl = doc.add_table(rows=1, cols=4)
    table_borders(tbl)
    table_cell_margins(tbl, 50, 50, 80, 80)
    head = ['指标名称', '一句话口径', '虚构示例值', '指标异常时先看']
    for i, h in enumerate(head):
        c = tbl.rows[0].cells[i]
        cell_text(c, h, 10, bold=True, color=NAVY, line=13)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        shade_cell(c, THEAD)
    header_row(tbl.rows[0], 0.95)
    for idx, (name, kou, example, table_hint) in enumerate(FRONT):
        row = tbl.add_row()
        min_height(row, 2.25)
        fill = ZEBRA if idx % 2 == 1 else 'FFFFFF'
        values = [name, kou, example, table_hint]
        for i, v in enumerate(values):
            c = row.cells[i]
            cell_text(c, v, 10.5, bold=(i == 0), color=(NAVY if i == 0 else INK), line=14)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if fill != 'FFFFFF':
                shade_cell(c, fill)
    fix_table(tbl, widths)

    p = add_para(doc, '示例值读法：表中数字只说明「一个正常值长什么样」，用于培训与演练；对外引用一律以系统当日取数为准。',
                 size=9, color=MUTED, before=6, after=0, line=12.5)
    shade_para(p, ZEBRA)

    section(doc, '二、三个动作，把指标用起来', before=8)
    add_para(doc, '① 看异常：先判断当期指标是否偏离上期与近四季区间，只看偏离，不追单点波动。',
             size=10, before=3, line=15)
    add_para(doc, '② 下钻明细：按每行末列指向的明细表逐条核对，先确认数据质量，再谈经营结论。',
             size=10, before=2, line=15)
    add_para(doc, '③ 转处置：需要动作的异常，进背面「三类风险」按对应建议动作分派责任人并设期限。',
             size=10, before=2, line=15)

    p = add_para(doc, '翻到背面 →　会员流失 / 商机停滞 / 投诉升级的处置动作 · Agent 质量月报 4 个指标怎么读 · 5 个问数示例与使用边界',
                 size=9.5, bold=True, color=BLUE, before=14, line=13)
    shade_para(p, BAND, left_bar=BLUE)

    brk = doc.add_paragraph()
    brk.paragraph_format.space_before = Pt(0)
    brk.paragraph_format.space_after = Pt(0)
    brk.add_run().add_break(WD_BREAK.PAGE)

    # ---------- page 2: back ----------
    add_para(doc, '会员空间平台 · 管理层速查卡', size=17, bold=True, color=NAVY, line=21)
    add_para(doc, '背面｜风险页处置 · Agent 质量月报读法 · 员工 AI 助手问数示例与使用边界',
             size=10, bold=True, color=BLUE, before=1, after=1, line=13)
    add_para(doc, '卡片版本 v1.0｜内部培训材料｜示例与阈值仅用于培训判读，不作为考核口径',
             size=9, color=MUTED, after=4, line=12)

    section(doc, '一、三类风险：含义与建议动作', before=2, after=2)
    t2 = doc.add_table(rows=1, cols=3)
    table_borders(t2)
    table_cell_margins(t2, 35, 35, 70, 70)
    for i, h in enumerate(['风险类型', '含义与识别信号', '建议动作']):
        c = t2.rows[0].cells[i]
        cell_text(c, h, 9.5, bold=True, color=NAVY, line=12.2)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        shade_cell(c, THEAD)
    header_row(t2.rows[0], 0.62)
    for idx, (name, mean, action) in enumerate(RISKS):
        row = t2.add_row()
        min_height(row, 1.32)
        vals = [name, mean, action]
        for i, v in enumerate(vals):
            c = row.cells[i]
            cell_text(c, v, 9.5, bold=(i == 0), color=(NAVY if i == 0 else INK), line=12.2)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if idx % 2 == 1:
                shade_cell(c, ZEBRA)
    fix_table(t2, [2.8, 7.5, 7.5])

    section(doc, '二、Agent 质量月报 4 个指标怎么读', before=8, after=2)
    t3 = doc.add_table(rows=1, cols=2)
    table_borders(t3)
    table_cell_margins(t3, 35, 35, 70, 70)
    for i, h in enumerate(['指标', '读法与判读要点']):
        c = t3.rows[0].cells[i]
        cell_text(c, h, 9.5, bold=True, color=NAVY, line=12.2)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        shade_cell(c, THEAD)
    header_row(t3.rows[0], 0.62)
    for idx, (name, how) in enumerate(AGENT):
        row = t3.add_row()
        min_height(row, 1.08)
        for i, v in enumerate([name, how]):
            c = row.cells[i]
            cell_text(c, v, 9.5, bold=(i == 0), color=(NAVY if i == 0 else INK), line=12.2)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if idx % 2 == 1:
                shade_cell(c, ZEBRA)
    fix_table(t3, [2.9, 14.9])

    section(doc, '三、员工 AI 助手：5 个问数示例问法', before=8, after=2)
    for q in QUESTIONS:
        add_para(doc, q, size=10, before=2, line=13.5)

    section(doc, '四、使用边界：5 条硬约束，任何一条都不能破', before=7, after=2)
    for b in BOUNDARIES:
        add_para(doc, b, size=9.5, before=2, line=12.8)

    section(doc, '五、口径版本与维护约定', before=8, after=2)
    add_para(doc, '① 口径随管理驾驶舱一同发布，卡片与看板保持同一版本号；口径调整须经数据中台组评审后发布新版本。',
             size=9.5, before=2, line=12.8)
    add_para(doc, '② 本卡片每季度随 Agent 质量月报更新一次；培训时若版本不一致，一律以看板当前版本为准。',
             size=9.5, before=2, line=12.8)
    add_para(doc, '③ 卡片只用于内部判读与培训，不作为对外披露材料，也不作为个人考核依据。',
             size=9.5, before=2, line=12.8)

    p = add_para(doc, '本卡片为内部培训材料；示例值、阈值与话术均为虚构示例，禁止作为对外口径引用。',
                 size=9, color=MUTED, before=10, line=12)
    shade_para(p, ZEBRA)

    doc.save(path)
    print('BUILT ' + path)


if __name__ == '__main__':
    build(sys.argv[1] if len(sys.argv) > 1 else 'deliverables/management-quick-card.docx')