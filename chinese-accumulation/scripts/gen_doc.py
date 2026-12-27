# -*- coding: utf-8 -*-
"""
语文积累文档生成脚本
用法:
  python gen_doc.py --mode accumulation --output <路径>   # 成品：5 成语 + 1 古诗 + 2 文学常识 + 1 时事 + 3 名言
  python gen_doc.py --mode library --output <路径>        # 素材库：条数按用户指定，下方为示例值

排版：A4，边距 2.5cm，固定行距 24pt（EXACTLY），一页 29 行，一格一行，不画横线格。
说明: 脚本内数据仅为示例；选词、诗词、名言、时事生成前须按 SKILL.md 核实清单复核。
      时事条目正式生成时必须联网替换为近期真实报道并附来源，禁止编造。
"""
import argparse
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ============================================================
# 排版常量（对齐作业纸横线格）
# ============================================================
PAGE_W, PAGE_H = 21.0, 29.7          # A4
MARGIN = 2.5                         # cm
LINE_PT = 24.0                       # 固定行距，一页 29 行
BODY_PT = 12.0
TABLE_PT = 10.5
LIB_TABLE_PT = 9.0
HEAD_PT = 14.0

# ============================================================
# 通用工具
# ============================================================

def set_style_font(st, cn, size, bold=False):
    st.font.name = 'Times New Roman'
    st.font.size = Pt(size)
    st.font.bold = bold
    st.font.color.rgb = RGBColor(0, 0, 0)
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.append(rf)
    rf.set(qn('w:ascii'), 'Times New Roman'); rf.set(qn('w:hAnsi'), 'Times New Roman')
    rf.set(qn('w:eastAsia'), cn)
    for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]


def run_font(run, cn='宋体', size=BODY_PT, bold=False):
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.append(rf)
    rf.set(qn('w:ascii'), 'Times New Roman'); rf.set(qn('w:hAnsi'), 'Times New Roman')
    rf.set(qn('w:eastAsia'), cn)
    for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]


def fixed_line(pf, pt=LINE_PT):
    """固定行距，一格一行；段前后间距清零。"""
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(pt)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def shade_cell(cell, fill):
    """底纹必须插在 vAlign 之前。"""
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), fill)
    v = tcpr.find(qn('w:vAlign'))
    if v is not None:
        v.addprevious(shd)
    else:
        tcpr.append(shd)


def fill_cell(cell, text, size=TABLE_PT, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    pf = p.paragraph_format
    fixed_line(pf, pt=size + 5.5)
    pf.first_line_indent = Pt(0)
    r = p.add_run(text); run_font(r, size=size, bold=bold)


def make_table(doc, headers, rows, widths, aligns, font_size=TABLE_PT):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for j, h in enumerate(headers):
        c = t.rows[0].cells[j]; c.width = widths[j]
        fill_cell(c, h, size=font_size, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        shade_cell(c, 'D9D9D9')
    trpr = t.rows[0]._tr.get_or_add_trPr()
    trpr.append(OxmlElement('w:tblHeader')); trpr.append(OxmlElement('w:cantSplit'))
    for rd in rows:
        tr = t.add_row()
        tr._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
        for j, v in enumerate(rd):
            c = tr.cells[j]; c.width = widths[j]
            fill_cell(c, v, size=font_size, align=aligns[j])
    return t


def add_p(doc, text, bold_prefix=None, bold=False, size=BODY_PT,
          align=WD_ALIGN_PARAGRAPH.LEFT, line=LINE_PT, indent=False):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    fixed_line(pf, pt=line)
    if indent:
        ppr = p._p.get_or_add_pPr()
        ind = ppr.find(qn('w:ind'))
        if ind is None:
            ind = OxmlElement('w:ind'); ppr.append(ind)
        ind.set(qn('w:firstLineChars'), '200'); ind.set(qn('w:firstLine'), '423')
    if bold_prefix:
        r1 = p.add_run(bold_prefix); run_font(r1, size=size, bold=True)
    r2 = p.add_run(text); run_font(r2, size=size, bold=bold)
    return p


def add_h1(doc, text):
    p = doc.add_paragraph(style='Heading 1')
    fixed_line(p.paragraph_format)
    r = p.add_run(text); run_font(r, cn='黑体', size=HEAD_PT, bold=True)
    return p


def add_page_number(doc):
    sec = doc.sections[0]
    fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = fp.add_run(); run_font(fr, size=9)
    f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin')
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = 'PAGE'
    f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'end')
    fr._r.append(f1); fr._r.append(it); fr._r.append(f2)


def setup_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(PAGE_W), Cm(PAGE_H)
    sec.top_margin = sec.bottom_margin = Cm(MARGIN)
    sec.left_margin = sec.right_margin = Cm(MARGIN)

    normal = doc.styles['Normal']
    set_style_font(normal, '宋体', BODY_PT)
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    normal.paragraph_format.line_spacing = Pt(LINE_PT)

    title_st = doc.styles['Title']
    set_style_font(title_st, '黑体', 16, bold=True)
    title_st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_st.paragraph_format.space_before = Pt(0)
    title_st.paragraph_format.space_after = Pt(0)

    h1 = doc.styles['Heading 1']
    set_style_font(h1, '黑体', HEAD_PT, bold=True)
    h1.paragraph_format.space_before = Pt(0)
    h1.paragraph_format.space_after = Pt(0)
    h1.paragraph_format.keep_with_next = True
    return doc


# ============================================================
# 示例数据（成品）
# ============================================================

IDIOMS = [
    ('循序渐进', '按步骤逐渐深入或提高。', '作谓语、状语', '学习要循序渐进，不能急于求成。'),
    ('缘木求鱼', '方向方法不对，徒劳无功。', '作谓语、宾语', '死记硬背却想提高写作，无异于缘木求鱼。'),
    ('安之若素', '困境反常中安然处之。', '作谓语、定语', '面对流言，他安之若素，专心治学。'),
    ('望洋兴叹', '因力不胜任而无可奈何。', '作谓语', '对手太强，他只能望洋兴叹。'),
    ('改弦更张', '改革制度或变更做法。', '作谓语', '新上任后，他对管理制度改弦更张。'),
]

# (标题, 作者·朝代·体裁, [行], 问, 答)
POEMS = [
    ('虞美人', '南唐·李煜（词）',
     ['春花秋月何时了，往事知多少。', '小楼昨夜又东风，故国不堪回首月明中。',
      '雕栏玉砌应犹在，只是朱颜改。', '问君能有几多愁？恰似一江春水向东流。'],
     '“雕栏玉砌应犹在，只是朱颜改”蕴含哪些意蕴？',
     '以对比写物是人非：栏杆石阶依旧，容颜却已衰老，既指词人自身年华老去，也暗指国破家亡、江山易主；在景物对照中抒发亡国之痛与故国之思。'),
]

# 文学常识：(条目, 释义)
LITERARY = [
    ('楚辞', '战国屈原开创，我国浪漫主义诗歌源头，骚体诗；代表作《离骚》《九歌》。'),
    ('建安文学', '汉末建安年间，“三曹”曹操、曹丕、曹植；风格慷慨悲凉，称“建安风骨”；代表作《短歌行》《白马篇》。'),
]

# 时事：标题 / 新闻（时间+主体+事实，附来源）/ 评论。
# 正式生成时联网填入近期、贴近生活且有讨论空间的真实报道；找不到就保持空列表，
# build_accumulation 会自动跳过本板块，不写占位、不编新闻。
# 评论就事论事给具体角度，不写“双刃剑”“要理性看待”这类万能空话。
# 格式示例（不参与渲染）：
# ('标题', '新闻：……（时间、主体、事实，来源链接）', '评论：……')
CURRENT = []

# 名言：名句 / 出处 / 主题 / 释义
QUOTES = [
    ('不驰于空想，不骛于虚声。', '李大钊（1924 年《史学要论》）', '实干·务实', '不能只想不做、不追虚名，凡事脚踏实地以求真的态度下功夫。'),
    ('艰难困苦，玉汝于成。', '化用北宋张载《西铭》', '磨砺·逆境', '艰苦磨难像琢玉一样打磨人，使人终有所成。'),
    ('志不强者智不达。', '《墨子·修身》（战国·墨子）', '立志', '志向不坚定，智慧就难以充分发挥。'),
]

# ============================================================
# 素材库示例数据
# ============================================================

IDIOMS_LIBRARY = [
    ('筚路蓝缕', '形容创业的艰苦。', '作谓语、定语', '一代代建设者筚路蓝缕，才有了今天的发展。'),
    ('披荆斩棘', '清除障碍，克服困难。', '作谓语、状语', '改革者披荆斩棘，闯出一条新路。'),
    ('呕心沥血', '费尽心思和精力。', '作谓语、定语', '老师呕心沥血，培育了一批批学生。'),
    ('孜孜不倦', '勤奋努力，不知疲倦。', '作谓语、状语', '他孜孜不倦地钻研学问。'),
    ('锲而不舍', '坚持不懈，有恒心。', '作谓语、定语、状语', '只要锲而不舍，铁杵也能磨成针。'),
    ('精益求精', '好了还求更好。', '作谓语、定语', '工匠们精益求精，把每件作品打磨到极致。'),
    ('居安思危', '安定时想到危险。', '作谓语、定语', '我们要居安思危，增强忧患意识。'),
    ('相得益彰', '互相配合，长处更显现。', '作谓语', '山水与亭台相得益彰。'),
    ('独树一帜', '自成一家，风格独特。', '作谓语、定语', '他的画风独树一帜。'),
    ('浮光掠影', '观察不细，印象不深。', '作宾语、定语、状语', '读书不能浮光掠影、囫囵吞枣。'),
]

POEMS_LIBRARY = [
    ('山居秋暝', '唐·王维（五律）',
     ['空山新雨后，天气晚来秋。', '明月松间照，清泉石上流。',
      '竹喧归浣女，莲动下渔舟。', '随意春芳歇，王孙自可留。'],
     '颔联“明月松间照，清泉石上流”运用了什么手法？有何作用？',
     '动静结合、以动衬静，以泉声之动反衬山林之静，视听结合，描绘出清新明净的雨后秋山图，表达诗人对归隐生活的向往。'),
    ('行路难（其一）', '唐·李白（乐府）',
     ['金樽清酒斗十千，玉盘珍羞直万钱。', '停杯投箸不能食，拔剑四顾心茫然。',
      '欲渡黄河冰塞川，将登太行雪满山。', '闲来垂钓碧溪上，忽复乘舟梦日边。',
      '行路难，行路难，多歧路，今安在？', '长风破浪会有时，直挂云帆济沧海。'],
     '“闲来垂钓碧溪上，忽复乘舟梦日边”用了什么典故？表达了什么情感？',
     '化用姜太公垂钓、伊尹梦日的典故，含蓄表明诗人相信自己终会得到重用，在愁苦中不失希望与自信，展现乐观豪迈的人生态度。'),
]

LITERARY_LIBRARY = [
    ('《诗经》', '我国第一部诗歌总集，收录西周至春秋诗歌 305 篇；分风、雅、颂，手法为赋、比、兴。'),
    ('唐诗', '李白，诗仙，浪漫主义；杜甫，诗圣，现实主义，作品称“诗史”；白居易倡导新乐府运动。'),
    ('宋词', '豪放派苏轼、辛弃疾；婉约派柳永、李清照。'),
    ('唐宋八大家', '韩愈、柳宗元、欧阳修、苏洵、苏轼、苏辙、王安石、曾巩。'),
]

QUOTES_LIBRARY = [
    ('路漫漫其修远兮，吾将上下而求索。', '屈原《离骚》', '探索·理想', '道路漫长遥远，仍将不懈追寻心中的理想。'),
    ('先天下之忧而忧，后天下之乐而乐。', '范仲淹《岳阳楼记》', '家国担当', '忧在天下人之前，乐在天下人之后。'),
    ('博学之，审问之，慎思之，明辨之，笃行之。', '《礼记·中庸》', '为学', '广泛学习、详细追问、谨慎思考、明晰辨别、切实践行。'),
    ('纸上得来终觉浅，绝知此事要躬行。', '陆游《冬夜读书示子聿》', '实践', '书本得来的体会终究浅薄，要真正明白还须亲身实践。'),
    ('黑发不知勤学早，白首方悔读书迟。', '颜真卿《劝学》', '惜时·向学', '年少不知勤学，到老后悔读书已晚。'),
]


# ============================================================
# 渲染：各板块
# ============================================================

def render_idioms(doc, rows, font_size):
    add_h1(doc, '一、成语积累')
    make_table(doc, ['成语', '释义', '用法', '造句'], rows,
               [Cm(2.2), Cm(4.6), Cm(2.4), Cm(6.8)],
               [WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT,
                WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
               font_size=font_size)


def render_poems(doc, poems, font_size):
    add_h1(doc, '二、古诗鉴赏')
    for title, author, lines, q, a in poems:
        p = doc.add_paragraph(); fixed_line(p.paragraph_format)
        r = p.add_run(title); run_font(r, size=BODY_PT, bold=True)
        add_p(doc, author, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        for ln in lines:
            add_p(doc, ln, size=BODY_PT, align=WD_ALIGN_PARAGRAPH.CENTER)
        add_p(doc, q, bold_prefix='问：', size=BODY_PT)
        add_p(doc, a, bold_prefix='答：', size=BODY_PT)


def render_literary(doc, rows, font_size):
    add_h1(doc, '三、文学常识')
    make_table(doc, ['条目', '内容'], rows,
               [Cm(3.0), Cm(13.0)],
               [WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
               font_size=font_size)


def render_current(doc, items):
    add_h1(doc, '四、时事评论')
    for title, news, comment in items:
        p = doc.add_paragraph(); fixed_line(p.paragraph_format)
        r = p.add_run(title); run_font(r, size=BODY_PT, bold=True)
        add_p(doc, news, bold_prefix='新闻：', size=BODY_PT)
        add_p(doc, comment, bold_prefix='评论：', size=BODY_PT)


def render_quotes(doc, rows, font_size):
    add_h1(doc, '五、名人名言')
    make_table(doc, ['名句', '出处', '主题', '释义'], rows,
               [Cm(4.2), Cm(3.6), Cm(2.2), Cm(6.0)],
               [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT,
                WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
               font_size=font_size)


# ============================================================
# 模式一：成品积累笔记
# ============================================================

def build_accumulation(output):
    doc = setup_doc()
    add_page_number(doc)

    tp = doc.add_paragraph(style='Title')
    fixed_line(tp.paragraph_format)
    tr = tp.add_run('语文积累'); run_font(tr, cn='黑体', size=16, bold=True)
    sp = doc.add_paragraph(); sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fixed_line(sp.paragraph_format)
    sr = sp.add_run('日期：____年__月__日'); run_font(sr, size=10.5)

    render_idioms(doc, IDIOMS, TABLE_PT)
    render_poems(doc, POEMS, TABLE_PT)
    render_literary(doc, LITERARY, TABLE_PT)
    if CURRENT:
        render_current(doc, CURRENT)
    render_quotes(doc, QUOTES, TABLE_PT)

    doc.save(output)
    print('SAVED:', output)


# ============================================================
# 模式二：素材库打印版
# ============================================================

def build_library(output):
    doc = setup_doc()
    add_page_number(doc)

    tp = doc.add_paragraph(style='Title')
    fixed_line(tp.paragraph_format)
    tr = tp.add_run('语文素材库'); run_font(tr, cn='黑体', size=16, bold=True)
    sp = doc.add_paragraph(); sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fixed_line(sp.paragraph_format)
    sr = sp.add_run('高一语文 · 必修上册'); run_font(sr, size=9)

    render_idioms(doc, IDIOMS_LIBRARY, LIB_TABLE_PT)
    render_poems(doc, POEMS_LIBRARY, LIB_TABLE_PT)
    render_literary(doc, LITERARY_LIBRARY, LIB_TABLE_PT)
    render_quotes(doc, QUOTES_LIBRARY, LIB_TABLE_PT)

    doc.save(output)
    print('SAVED:', output)


def main():
    parser = argparse.ArgumentParser(description='语文积累文档生成')
    parser.add_argument('--mode', choices=['accumulation', 'library'], required=True)
    parser.add_argument('--output', required=True)
    args = parser.parse_args()
    if args.mode == 'accumulation':
        build_accumulation(args.output)
    else:
        build_library(args.output)


if __name__ == '__main__':
    main()
