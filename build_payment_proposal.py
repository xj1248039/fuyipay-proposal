from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_BREAK
from pathlib import Path

OUT = Path(r"C:\Users\xj487\Documents\富易付\商业地产聚合收款与分账解决方案.docx")

NAVY = "123552"
BLUE = "1976A3"
TEAL = "159A9C"
SKY = "EAF4F8"
MINT = "EAF6F3"
GOLD = "D99A2B"
LIGHT = "F4F6F8"
MID = "D9E1E8"
INK = "20303C"
GRAY = "65727D"
WHITE = "FFFFFF"
RED = "A94442"

doc = Document()
sec = doc.sections[0]
sec.page_width = Inches(8.5)
sec.page_height = Inches(11)
sec.top_margin = Inches(0.78)
sec.bottom_margin = Inches(0.72)
sec.left_margin = Inches(0.82)
sec.right_margin = Inches(0.82)
sec.header_distance = Inches(0.35)
sec.footer_distance = Inches(0.35)

def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd')
        tcPr.append(shd)
    shd.set(qn('w:fill'), fill)

def set_cell_margins(cell, top=100, start=140, bottom=100, end=140):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = tcPr.first_child_found_in('w:tcMar')
    if tcMar is None:
        tcMar = OxmlElement('w:tcMar')
        tcPr.append(tcMar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tcMar.find(qn(f'w:{m}'))
        if node is None:
            node = OxmlElement(f'w:{m}')
            tcMar.append(node)
        node.set(qn('w:w'), str(v))
        node.set(qn('w:type'), 'dxa')

def set_cell_border(cell, **kwargs):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.first_child_found_in('w:tcBorders')
    if tcBorders is None:
        tcBorders = OxmlElement('w:tcBorders')
        tcPr.append(tcBorders)
    for edge in ('top','start','bottom','end','insideH','insideV'):
        if edge in kwargs:
            tag = f'w:{edge}'
            elem = tcBorders.find(qn(tag))
            if elem is None:
                elem = OxmlElement(tag)
                tcBorders.append(elem)
            for key, val in kwargs[edge].items():
                elem.set(qn(f'w:{key}'), str(val))

def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'), 'true')
    trPr.append(tblHeader)

def set_table_geometry(table, widths_dxa, indent=120):
    table.autofit = False
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW'); tblPr.append(tblW)
    tblW.set(qn('w:w'), str(sum(widths_dxa))); tblW.set(qn('w:type'), 'dxa')
    tblInd = tblPr.find(qn('w:tblInd'))
    if tblInd is None:
        tblInd = OxmlElement('w:tblInd'); tblPr.append(tblInd)
    tblInd.set(qn('w:w'), str(indent)); tblInd.set(qn('w:type'), 'dxa')
    grid = table._tbl.tblGrid
    for child in list(grid): grid.remove(child)
    for width in widths_dxa:
        gc = OxmlElement('w:gridCol'); gc.set(qn('w:w'), str(width)); grid.append(gc)
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn('w:tcW'))
            if tcW is None:
                tcW = OxmlElement('w:tcW'); tcPr.append(tcW)
            tcW.set(qn('w:w'), str(widths_dxa[i])); tcW.set(qn('w:type'), 'dxa')
            cell.width = Inches(widths_dxa[i] / 1440)

def font(run, size=10.5, bold=False, color=INK, name='Microsoft YaHei', italic=False):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn('w:ascii'), name)
    run._element.get_or_add_rPr().rFonts.set(qn('w:hAnsi'), name)
    run._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor.from_string(color)
    return run

styles = doc.styles
normal = styles['Normal']
normal.font.name = 'Microsoft YaHei'
normal._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
normal.font.size = Pt(10.5)
normal.font.color.rgb = RGBColor.from_string(INK)
normal.paragraph_format.space_after = Pt(8)
normal.paragraph_format.line_spacing = 1.32

for style_name, size, before, after, color in [
    ('Title', 28, 0, 8, NAVY), ('Subtitle', 13, 0, 10, GRAY),
    ('Heading 1', 17, 16, 9, NAVY), ('Heading 2', 13, 11, 6, BLUE), ('Heading 3', 11.5, 8, 4, TEAL)]:
    s = styles[style_name]
    s.font.name = 'Microsoft YaHei'; s._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    s.font.size = Pt(size); s.font.bold = style_name != 'Subtitle'; s.font.color.rgb = RGBColor.from_string(color)
    s.paragraph_format.space_before = Pt(before); s.paragraph_format.space_after = Pt(after)
    s.paragraph_format.keep_with_next = True

def add_num_def(num_id, bullet=False):
    numbering = doc.part.numbering_part.element
    abstract_id = 20 + num_id
    abstract = OxmlElement('w:abstractNum'); abstract.set(qn('w:abstractNumId'), str(abstract_id))
    nsid = OxmlElement('w:nsid'); nsid.set(qn('w:val'), f'{abstract_id:08X}'); abstract.append(nsid)
    multi = OxmlElement('w:multiLevelType'); multi.set(qn('w:val'), 'singleLevel'); abstract.append(multi)
    lvl = OxmlElement('w:lvl'); lvl.set(qn('w:ilvl'), '0'); abstract.append(lvl)
    start = OxmlElement('w:start'); start.set(qn('w:val'), '1'); lvl.append(start)
    fmt = OxmlElement('w:numFmt'); fmt.set(qn('w:val'), 'bullet' if bullet else 'decimal'); lvl.append(fmt)
    text = OxmlElement('w:lvlText'); text.set(qn('w:val'), '•' if bullet else '%1.'); lvl.append(text)
    jc = OxmlElement('w:lvlJc'); jc.set(qn('w:val'), 'left'); lvl.append(jc)
    pPr = OxmlElement('w:pPr'); lvl.append(pPr)
    tabs = OxmlElement('w:tabs'); tab = OxmlElement('w:tab'); tab.set(qn('w:val'),'num'); tab.set(qn('w:pos'),'540'); tabs.append(tab); pPr.append(tabs)
    ind = OxmlElement('w:ind'); ind.set(qn('w:left'),'540'); ind.set(qn('w:hanging'),'270'); pPr.append(ind)
    rPr = OxmlElement('w:rPr'); lvl.append(rPr)
    rfonts = OxmlElement('w:rFonts'); rfonts.set(qn('w:ascii'),'Microsoft YaHei'); rfonts.set(qn('w:eastAsia'),'Microsoft YaHei'); rPr.append(rfonts)
    numbering.append(abstract)
    num = OxmlElement('w:num'); num.set(qn('w:numId'), str(num_id))
    aid = OxmlElement('w:abstractNumId'); aid.set(qn('w:val'), str(abstract_id)); num.append(aid)
    numbering.append(num)

add_num_def(20, bullet=True)
add_num_def(21, bullet=False)

def add_list_item(text, numbered=False, bold_prefix=None, after=4):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.375)
    p.paragraph_format.first_line_indent = Inches(-0.1875)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.22
    pPr = p._p.get_or_add_pPr(); numPr = OxmlElement('w:numPr')
    ilvl = OxmlElement('w:ilvl'); ilvl.set(qn('w:val'),'0'); numPr.append(ilvl)
    numId = OxmlElement('w:numId'); numId.set(qn('w:val'),'21' if numbered else '20'); numPr.append(numId); pPr.append(numPr)
    if bold_prefix and text.startswith(bold_prefix):
        font(p.add_run(bold_prefix), bold=True)
        font(p.add_run(text[len(bold_prefix):]))
    else: font(p.add_run(text))
    return p

def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    font(paragraph.add_run('  ·  第 '), size=8.5, color=GRAY)
    run = paragraph.add_run()
    font(run, size=8.5, color=GRAY)
    fld_begin = OxmlElement('w:fldChar'); fld_begin.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' PAGE '
    fld_sep = OxmlElement('w:fldChar'); fld_sep.set(qn('w:fldCharType'), 'separate')
    cached = OxmlElement('w:t'); cached.text = '1'
    fld_end = OxmlElement('w:fldChar'); fld_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fld_begin); run._r.append(instr); run._r.append(fld_sep); run._r.append(cached); run._r.append(fld_end)
    font(paragraph.add_run(' 页'), size=8.5, color=GRAY)

header = sec.header
hp = header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
font(hp.add_run('富易付 · 商业地产支付解决方案'), size=8.5, color=GRAY)
footer = sec.footer
fp = footer.paragraphs[0]
font(fp.add_run('商务方案｜内部口径以正式合同为准'), size=8.2, color=GRAY)
add_page_number(fp)

def add_rule(color=MID, size='8'):
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(10)
    pPr = p._p.get_or_add_pPr(); pbdr = OxmlElement('w:pBdr'); bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'),'single'); bottom.set(qn('w:sz'),size); bottom.set(qn('w:space'),'1'); bottom.set(qn('w:color'),color)
    pbdr.append(bottom); pPr.append(pbdr); return p

def add_callout(label, text, fill=SKY, accent=BLUE):
    t = doc.add_table(rows=1, cols=1); t.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_geometry(t, [9360], 120)
    c = t.cell(0,0); set_cell_shading(c, fill); set_cell_margins(c, 130, 180, 130, 180)
    set_cell_border(c, start={'val':'single','sz':'18','color':accent}, top={'val':'nil'}, bottom={'val':'nil'}, end={'val':'nil'})
    p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(2)
    font(p.add_run(label + '  '), bold=True, color=accent)
    font(p.add_run(text), color=INK)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)

def add_table(headers, rows, widths, header_fill=NAVY, font_size=9.2, first_col_bold=False):
    t = doc.add_table(rows=1, cols=len(headers)); t.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_geometry(t, widths, 120)
    set_repeat_table_header(t.rows[0])
    for j,h in enumerate(headers):
        c=t.rows[0].cells[j]; set_cell_shading(c, header_fill); set_cell_margins(c,110,140,110,140); c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p=c.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(0); font(p.add_run(h),size=9.3,bold=True,color=WHITE)
    for i,row in enumerate(rows):
        cells=t.add_row().cells
        for j,val in enumerate(row):
            c=cells[j]; set_cell_margins(c,105,140,105,140); c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if i%2==1: set_cell_shading(c,'F8FAFB')
            p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.15
            if j>0 and len(str(val))<18: p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            font(p.add_run(str(val)),size=font_size,bold=(first_col_bold and j==0),color=INK)
    border={'val':'single','sz':'4','color':MID}
    for row in t.rows:
        for c in row.cells: set_cell_border(c, top=border,start=border,bottom=border,end=border,insideH=border,insideV=border)
    doc.add_paragraph().paragraph_format.space_after=Pt(0)
    return t

def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

# Cover
for _ in range(3): doc.add_paragraph().paragraph_format.space_after = Pt(12)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(12)
font(p.add_run('商业地产聚合收款与分账'),size=29,bold=True,color=NAVY)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(26)
font(p.add_run('解决方案书'),size=25,bold=True,color=BLUE)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(18)
font(p.add_run('扫码王采购方案  ×  支付宝“碰一碰”合约方案'),size=13,bold=True,color=TEAL)
add_rule(TEAL,'16')
for _ in range(3): doc.add_paragraph().paragraph_format.space_after=Pt(10)
meta=doc.add_table(rows=4,cols=2); set_table_geometry(meta,[2200,7160],120); meta.alignment=WD_TABLE_ALIGNMENT.LEFT
for i,(k,v) in enumerate([('项目对象','商业地产运营方及入驻商户'),('应用范围','乐刷支付通道、线上/线下收款、规则分账、经营数据后台'),('编制单位','富易付'),('方案日期','2026年7月29日')]):
    set_cell_shading(meta.cell(i,0),LIGHT); set_cell_margins(meta.cell(i,0),120,170,120,170); set_cell_margins(meta.cell(i,1),120,170,120,170)
    font(meta.cell(i,0).paragraphs[0].add_run(k),size=10,bold=True,color=NAVY)
    font(meta.cell(i,1).paragraphs[0].add_run(v),size=10,color=INK)
    for c in meta.rows[i].cells:
        set_cell_border(c,bottom={'val':'single','sz':'5','color':MID},top={'val':'nil'},start={'val':'nil'},end={'val':'nil'})
page_break()
doc.add_heading('一、项目理解与建设目标',level=1)
doc.add_heading('1.1 业务背景',level=2)
p=doc.add_paragraph('客户作为商业地产运营方，需要对社区/项目内入驻商户的收款和资金分配进行统一管理。现阶段已落地项目约有 16 家商户，预计未来一年仍有多个项目陆续建设，方案应兼顾当前快速上线与后续批量复制。')
p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
doc.add_heading('1.2 核心需求',level=2)
for text in [
    '线上：客户可通过小程序等入口完成支付，交易归集至统一支付体系。',
    '线下：商户通过扫码或“碰一碰”完成收款，减少收银操作并提升支付体验。',
    '分账：后台按照运营方设定的规则，将交易资金在运营方与商户之间进行分配。',
    '数据：按项目、门店、设备、时间和交易类型查询明细，并支持对账及经营分析。',
    '扩展：系统可从单项目 16 家商户起步，后续按项目和商户批量新增。']:
    add_list_item(text)
doc.add_heading('1.3 建设目标',level=2)
add_table(['目标','交付结果','价值'],[
    ('统一收款','线上、线下交易统一接入','降低多渠道对账复杂度'),
    ('规则分账','后台配置分账比例/金额及结算对象','满足运营方商业规则'),
    ('透明对账','交易、退款、分账、结算数据可追溯','提升财务核对效率'),
    ('快速复制','项目—商户—设备分层管理','支撑后续新项目扩容')],[1800,3600,3960],first_col_bold=True)
add_callout('商务费用', '分账功能开户费：3,000 元。暂按一次性开户费用列示，具体计费主体、项目范围及是否含后续服务，以正式合同为准。', MINT, TEAL)
add_callout('关键前提', '支付通道采用乐刷。实际分账能力、结算周期、退款处理及资金流向，需依据乐刷进件审核、账户类型与正式协议最终确认。', 'FFF7E8', GOLD)

doc.add_heading('二、总体解决方案',level=1)
doc.add_heading('2.1 业务闭环',level=2)
add_table(['环节','客户/商户动作','系统处理'],[
    ('1. 账户进件','运营方及商户提交主体、结算账户等资料','提交乐刷审核并建立项目、商户档案'),
    ('2. 支付受理','消费者在线上小程序支付，或在线下扫码/碰一下','统一生成交易订单并记录渠道、门店、设备'),
    ('3. 规则计算','运营方确认分账对象与规则','按合同约定计算应分金额及手续费'),
    ('4. 分账结算','系统发起分账，资金进入对应结算账户','记录分账状态、失败原因与重试结果'),
    ('5. 对账运营','财务及运营人员查看报表','按项目/商户/日期导出交易与结算数据')],[1500,3360,4500],first_col_bold=True)
doc.add_heading('2.2 后台建议功能',level=2)
for text in [
    '项目与商户管理：项目档案、商户状态、设备绑定、门店归属。',
    '交易管理：支付订单、退款、撤销、渠道及设备维度检索。',
    '分账管理：分账规则、分账明细、执行状态、异常处理。',
    '结算与对账：结算金额、手续费、分账金额、导出及日/月汇总。',
    '权限与审计：运营、财务、项目经理分级授权，并保留关键操作日志。']:
    add_list_item(text)
doc.add_heading('2.3 建议管理口径',level=2)
add_table(['管理维度','建议编码/字段','用途'],[
    ('项目','项目编号、项目名称、运营主体','区分不同商业地产项目'),
    ('商户','商户号、门店、联系人、结算账户','进件、交易、分账及对账'),
    ('设备','设备编号、类型、绑定门店、启用状态','设备盘点与交易归属'),
    ('规则','分账对象、比例/金额、生效时间','确保规则可追溯'),
    ('交易','订单号、渠道、金额、手续费、状态','全链路核对')],[1500,3860,4000],first_col_bold=True)

doc.add_heading('三、方案一：扫码王采购模式',level=1)
add_callout('商务口径', '扫码王设备采购价：170 元/台。首期按 16 家商户“一店一台”测算，设备投入为 2,720 元。', MINT, TEAL)
doc.add_heading('3.1 方案内容',level=2)
for text in [
    '每家商户配置扫码王设备，用于线下扫码收款和订单语音/状态提示（具体功能以设备型号为准）。',
    '设备与商户、门店及项目绑定，交易数据进入统一后台。',
    '线上小程序支付可接入同一订单与对账体系，实现线上线下统一查看。',
    '支付通道采用乐刷；分账按运营方确认的业务规则执行，具体能力和费率以审核及合同为准。']:
    add_list_item(text)
doc.add_heading('3.2 首期预算测算',level=2)
add_table(['项目','数量','单价','小计','说明'],[
    ('扫码王设备','16 台','170 元/台','2,720 元','按当前 16 家商户、一店一台'),
    ('分账功能开户','1 项','3,000 元','3,000 元','一次性；计费主体/项目范围待合同确认'),
    ('新增设备','按实际','170 元/台','按量计算','后续新商户或项目扩容'),
    ('乐刷支付/分账服务','待确认','待确认','待确认','以乐刷审核、合同及最终报价为准')],[2200,1200,1600,1600,2760],first_col_bold=True)
add_callout('首期已知投入', '按 16 台扫码王测算：设备 2,720 元 + 分账功能开户费 3,000 元 = 5,720 元；支付通道及其他服务费用另按合同执行。', SKY, BLUE)
doc.add_heading('3.3 适用场景与特点',level=2)
add_table(['维度','说明'],[
    ('适合场景','希望快速部署、设备直接采购、无需完成设备返还任务的商户。'),
    ('投入特点','一次性设备采购投入清晰；设备数量可随项目扩展。'),
    ('运营要求','无“碰一碰”笔数和动销天数考核，但仍需完成商户进件及设备绑定。'),
    ('待确认项','扫码王具体型号、售后质保、通道费率、结算周期、分账能力及退款规则。')],[2200,7160],first_col_bold=True)

doc.add_heading('四、方案二：支付宝“碰一碰”合约模式',level=1)
add_callout('核心商务条件', '支付通道采用乐刷。满足合约条件可实现设备 0 元；支付结算费率按 0.28% 表述，含分账手续费；另收分账功能开户费 3,000 元。最终以乐刷审核结果及双方正式合同为准。', SKY, BLUE)
doc.add_heading('4.1 模式 A：0 元先享后付',level=2)
p=doc.add_paragraph('商户芝麻信用分满足 ≥550 分，可提前获取设备，并与服务商签署任务合约。任务共 6 个周期，每期根据达标情况判断是否扣款。')
add_table(['规则项','合约条件'],[
    ('周期目标','设备“碰一下”笔数 ≥130 笔，且有效动销天数 ≥10 天。'),
    ('任务周期','共 6 个周期，由服务商启动任务。'),
    ('每期天数','动态 30 天。'),
    ('达标处理','完成当期任务，不扣款。'),
    ('未达标处理','扣除商户当期考核款 41.5 元。'),
    ('退出/取消','决定权在服务商；商户需联系服务商办理，任务取消必须解绑设备。')],[2200,7160],first_col_bold=True)
doc.add_heading('4.2 解约扣款口径',level=2)
for text in [
    '若解约当期任务未完成：扣除当期考核款 41.5 元，随后任务终止。',
    '若解约当期任务已完成：任务终止，当期不扣款。',
    '历史周期已发生的扣款或达标结果按原记录执行。']:
    add_list_item(text)
add_callout('示例', '第 75 天处于第三期：如第三期未完成，则扣第三期 41.5 元后终止；如第三期已完成，则当期扣款为 0 元并终止。', 'FFF7E8', GOLD)

doc.add_heading('五、支付宝“碰一碰”押金模式及方案比较',level=1)
doc.add_heading('5.1 模式 B：先采后返（押金）',level=2)
p=doc.add_paragraph('商户先向服务商支付 249 元，并签署 6 个周期任务合约。每期达标返还 41.5 元；6 期全部达标，累计返还 249 元。')
add_table(['规则项','合约条件'],[
    ('首付金额','249 元/台，支付至服务商账户。'),
    ('周期目标','每周期“碰一下”笔数 ≥130 笔，且有效动销天数 ≥10 天。'),
    ('周期设置','共 6 个周期，每期动态 30 天。'),
    ('达标返还','每期达标返还 41.5 元。'),
    ('全部达标','6 期累计返还 249 元。'),
    ('退出/取消','由服务商操作，必须解绑设备；剩余款项及设备归属按服务商规则和正式合同执行。')],[2200,7160],first_col_bold=True)
page_break()
doc.add_heading('5.2 两种设备方案对比',level=2)
add_table(['比较项','扫码王采购','支付宝“碰一碰”'],[
    ('设备投入','170 元/台，一次性采购','满足条件可 0 元；或先付 249 元后按期返还'),
    ('交易体验','扫码支付','手机碰一下完成支付'),
    ('运营考核','无合约任务考核','6 期任务；每期 ≥130 笔且动销 ≥10 天'),
    ('未达标影响','无设备任务扣款','先享后付每期未达标扣 41.5 元；押金模式当期不返 41.5 元'),
    ('支付通道','乐刷','乐刷'),
    ('支付费率','待商务确认','0.28%，含分账手续费（以合同为准）'),
    ('分账开户费','3,000 元','3,000 元'),
    ('适用商户','交易量不稳定、希望设备直接采购','客流和交易频次稳定、可持续完成任务'),
    ('管理要点','设备采购、质保及通道能力','信用条件、设备绑定、任务跟踪、解约处理')],[1520,3620,4220],font_size=8.8,first_col_bold=True)

doc.add_heading('六、推荐策略与实施计划',level=1)
doc.add_heading('6.1 推荐策略',level=2)
add_callout('建议', '采用“商户分层 + 小范围试点”方式：交易稳定且能持续完成任务的商户优先选择支付宝“碰一碰”；交易量波动较大或不愿承担任务考核的商户选择扫码王。后台与分账规则保持统一。', MINT, TEAL)
for text in [
    '首期从 16 家商户中筛选 3–5 家高频门店开展“碰一碰”试点，其余门店可按需配置扫码王。',
    '试点重点验证交易成功率、动销天数、每期笔数、退款处理、分账准确率和对账效率。',
    '试点稳定后，以“项目模板 + 商户批量进件 + 设备批量绑定”方式复制到后续项目。']:
    add_list_item(text)
doc.add_heading('6.2 实施阶段',level=2)
add_table(['阶段','主要工作','客户配合','建议周期'],[
    ('1. 方案确认','确认主体、支付场景、资金流及分账规则','提供业务流程与合同规则','2–3 个工作日'),
    ('2. 商户进件','收集主体及结算资料，提交通道审核','配合商户资料收集和授权','以审核进度为准'),
    ('3. 系统配置','创建项目/商户、配置权限与分账规则','确认测试规则及账号','3–5 个工作日'),
    ('4. 设备部署','设备绑定、门店安装、操作培训','确认门店和负责人','2–3 个工作日'),
    ('5. 联调试运行','完成支付、退款、分账与对账验证','参与验收并反馈异常','5–10 个工作日'),
    ('6. 批量上线','复盘试点并复制到其他商户/项目','确认上线清单','按项目排期')],[1300,3200,3100,1760],font_size=8.7,first_col_bold=True)
doc.add_heading('6.3 验收建议',level=2)
for text in [
    '支付：线上、扫码、碰一碰交易可正常完成，订单状态准确。',
    '分账：按约定规则准确计算并执行，异常状态可查询。',
    '退款：退款后交易、手续费及分账数据处理符合合同口径。',
    '对账：项目、商户、设备和日期维度可查询、汇总及导出。',
    '权限：不同角色仅查看和操作授权范围内的数据。']:
    add_list_item(text)

doc.add_heading('七、商务边界与签约确认清单',level=1)
doc.add_heading('7.1 签约前需确认',level=2)
add_table(['类别','确认事项'],[
    ('合同主体','运营方、服务商、商户及支付机构之间的签约关系。'),
    ('通道资质','支付通道为乐刷；核对持牌主体名称、许可证业务范围及有效状态。'),
    ('资金路径','消费者付款后资金进入何种账户，以及分账和结算路径。'),
    ('费率口径','0.28% 是否适用于全部支付场景、是否含税、退款是否退手续费；扫码王通道费率。'),
    ('开户费口径','分账功能开户费 3,000 元的计费主体、覆盖项目/账户范围及后续服务内容。'),
    ('结算规则','结算周期、节假日安排、最低结算金额、异常冻结与调账规则。'),
    ('分账规则','支持比例/固定金额、分账时点、最大接收方数量、失败重试和撤销。'),
    ('设备权属','采购设备或合约设备的所有权、质保、损坏/丢失及解绑规则。'),
    ('任务认定','有效笔数、有效动销天数、剔除交易、周期起止及数据异议处理。'),
    ('退出机制','解约申请、服务商审批、扣/退款、剩余款项和设备处置。')],[2200,7160],font_size=9.1,first_col_bold=True)
doc.add_heading('7.2 重要说明',level=2)
for text in [
    '本方案为商务沟通版本，不构成支付机构审核承诺或最终合同。',
    '支付通道采用乐刷。根据乐刷支付科技有限公司官方公开信息，其持有中国人民银行颁发的支付业务许可证；具体业务范围及有效状态以监管机构最新公示为准。',
    '“0 元”以商户信用条件、通道政策、任务合约及服务商审核通过为前提。',
    '文中“0.28%（含分账手续费）”系根据当前提供口径整理；如正式报价或合同约定不同，以签署文件为准。',
    '分账功能开户费按 3,000 元列示；具体收费次数、覆盖范围及退费条件以正式合同为准。',
    '涉及资金清算、分账、结算及商户入网的具体规则，应符合支付机构和监管要求。',
    '押金模式下剩余款项及设备归属应在合同中明确，避免后续争议。']:
    add_list_item(text)
add_callout('下一步', '确认首期试点商户清单、选择设备模式、明确资金路径与分账规则后，可进入进件资料准备和联调排期。', SKY, BLUE)

# Ensure table rows do not split awkwardly and paragraphs in cells have keep properties disabled.
for table in doc.tables:
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cantSplit = OxmlElement('w:cantSplit'); trPr.append(cantSplit)

# Document properties
doc.core_properties.title = '商业地产聚合收款与分账解决方案'
doc.core_properties.subject = '扫码王采购与支付宝碰一碰合约方案'
doc.core_properties.author = '富易付'
doc.core_properties.keywords = '商业地产, 聚合收款, 分账, 扫码王, 支付宝碰一碰'
doc.core_properties.comments = '客户商务沟通方案'

doc.save(OUT)
print(OUT)
