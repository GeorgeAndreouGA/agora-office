"""
Fixtures with a spread of Office features, used by tests/office_e2e.py. Built with openpyxl.

  python3 tests/make_feature_fixtures.py
"""
import os
from openpyxl import Workbook
from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn, Filters

HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, 'fixtures')
os.makedirs(FIX, exist_ok=True)


def filters_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Cities'
    rows = [
        ('City', 'Qty', 'Region'),
        ('Athens', 12, 'Attica'),
        ('Sparta', 3, 'Laconia'),
        ('Thebes', 7, 'Boeotia'),
        ('Corinth', 9, 'Corinthia'),
        ('Argos', 1, 'Argolis'),
        ('Delphi', 15, 'Phocis'),
    ]
    for r in rows:
        ws.append(r)
    # Value filter on City (Athens, Sparta, Delphi) AND custom filter Qty > 2.
    ws.auto_filter.ref = 'A1:C7'
    ws.auto_filter.filterColumn.append(FilterColumn(colId=0, filters=Filters(filter=['Athens', 'Sparta', 'Delphi'])))
    ws.auto_filter.filterColumn.append(FilterColumn(colId=1, customFilters=CustomFilters(customFilter=[CustomFilter(operator='greaterThan', val='2')])))
    # As Excel saves it: the rows the filter hides are hidden.
    for r in (4, 5, 6):  # Thebes, Corinth, Argos
        ws.row_dimensions[r].hidden = True
    # A row hidden by hand, outside the filter range: must stay hidden.
    ws['A10'] = 'hidden by hand'
    ws.row_dimensions[10].hidden = True

    # A sheet to sort, with no filter.
    s = wb.create_sheet('Sort')
    s.append(('Name', 'Score'))
    for name, score in [('Kappa', 30), ('Alpha', 10), ('Omega', 20), ('Beta', 40)]:
        s.append((name, score))

    # A filter whose criteria column lies outside its own range (malformed by hand edits): ignored, file still opens.
    e = wb.create_sheet('Odd')
    e.append(('x', 'y'))
    e.append((1, 2))
    e.auto_filter.ref = 'A1:B2'
    e.auto_filter.filterColumn.append(FilterColumn(colId=7, filters=Filters(filter=['nope'])))
    wb.save(os.path.join(FIX, 'features_filter.xlsx'))


def cf_dv_workbook():
    from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule, Rule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.styles.differential import DifferentialStyle
    from openpyxl.worksheet.datavalidation import DataValidation
    import datetime

    wb = Workbook()
    ws = wb.active
    ws.title = 'Rules'
    ws.append(('Score', 'Scale', 'Bar', 'Icon', 'Text', 'Dup', 'Formula'))
    for a, t, d in [(5, 'apple pie', 'x'), (55, 'banana', 'y'), (95, 'cherry', 'x'), (35, 'apple', 'z'), (75, 'date', 'y')]:
        ws.append((a, a, a, a, t, d, a))
    red = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    green_font = Font(color='006100', bold=True)
    # 1. cellIs greaterThan a number, with a fill.
    ws.conditional_formatting.add('A2:A6', CellIsRule(operator='greaterThan', formula=['50'], fill=red))
    # 2. cellIs between, font only.
    ws.conditional_formatting.add('A2:A6', CellIsRule(operator='between', formula=['30', '60'], font=green_font))
    # 3. 3-colour scale.
    ws.conditional_formatting.add('B2:B6', ColorScaleRule(start_type='min', start_color='F8696B', mid_type='percentile', mid_value=50, mid_color='FFEB84', end_type='max', end_color='63BE7B'))
    # 4. data bar.
    ws.conditional_formatting.add('C2:C6', DataBarRule(start_type='min', end_type='max', color='638EC6', showValue=True))
    # 5. icon set 3 arrows, percent thresholds.
    ws.conditional_formatting.add('D2:D6', IconSetRule('3Arrows', 'percent', [0, 33, 67]))
    # 6. text contains.
    ws.conditional_formatting.add('E2:E6', Rule(type='containsText', operator='containsText', text='apple', dxf=DifferentialStyle(fill=red), formula=['NOT(ISERROR(SEARCH("apple",E2)))']))
    # 7. duplicates.
    ws.conditional_formatting.add('F2:F6', Rule(type='duplicateValues', dxf=DifferentialStyle(font=Font(italic=True))))
    # 8. expression.
    ws.conditional_formatting.add('G2:G6', FormulaRule(formula=['MOD(G2,2)=1'], font=Font(strike=True)))
    # 9. stdDev rule: not editable in Abakion, must be kept verbatim.
    ws.conditional_formatting.add('A2:A6', Rule(type='aboveAverage', aboveAverage=True, stdDev=1, dxf=DifferentialStyle(font=Font(color='9C0006'))))

    v = wb.create_sheet('Inputs')
    v.append(('Fruit', 'Qty', 'Ratio', 'When', 'Code', 'Ref', 'Free', 'Time'))
    v.append(('Fig', 3, 0.5, datetime.date(2024, 5, 1), 'AB', 'x', 'y', 0.5))
    v['J1'] = 'From'; v['J2'] = 'red'; v['J3'] = 'green'; v['J4'] = 'blue'
    dv = DataValidation(type='list', formula1='"Fig,Olive,Grape"', allow_blank=True, showErrorMessage=True, errorTitle='Bad fruit', error='Pick from the list', promptTitle='Fruit', prompt='Choose one', showInputMessage=True)
    dv.add('A2:A100'); v.add_data_validation(dv)
    dv = DataValidation(type='whole', operator='between', formula1='1', formula2='10', errorStyle='warning', showErrorMessage=True)
    dv.add('B2:B100'); v.add_data_validation(dv)
    dv = DataValidation(type='decimal', operator='lessThan', formula1='1')
    dv.add('C2:C100'); v.add_data_validation(dv)
    dv = DataValidation(type='date', operator='greaterThanOrEqual', formula1='45292')  # 2024-01-01
    dv.add('D2:D100'); v.add_data_validation(dv)
    dv = DataValidation(type='textLength', operator='equal', formula1='2', showErrorMessage=True, error='Two letters only')
    dv.add('E2:E100'); v.add_data_validation(dv)
    dv = DataValidation(type='list', formula1='$J$2:$J$4', showDropDown=True)  # showDropDown=1 hides the arrow
    dv.add('F2:F10'); dv.add('F20:F30'); v.add_data_validation(dv)
    dv = DataValidation(type='custom', formula1='ISNUMBER(SEARCH("y",G2))')
    dv.add('G2:G10'); v.add_data_validation(dv)
    dv = DataValidation(type='time', operator='between', formula1='0.25', formula2='0.75')  # kept verbatim
    dv.add('H2:H10'); v.add_data_validation(dv)
    dv = DataValidation(type='whole', operator='greaterThan', formula1='Qty_Min')  # a defined name, not a number
    dv.add('B200'); v.add_data_validation(dv)
    wb.save(os.path.join(FIX, 'features_cf_dv.xlsx'))


def links_notes_workbook():
    from openpyxl.comments import Comment
    from openpyxl.worksheet.hyperlink import Hyperlink
    wb = Workbook()
    ws = wb.active
    ws.title = 'Links'
    ws['A1'] = 'Example site'
    ws['A1'].hyperlink = 'https://example.com/path?q=1&r=2'
    ws['A2'] = 'Mail us'
    ws['A2'].hyperlink = 'mailto:info@example.com'
    ws['A3'] = 'Go to totals'
    ws['A3'].hyperlink = Hyperlink(ref='A3', location="'Other sheet'!B3", display='Go to totals')
    ws['A4'] = 'Name link'
    ws['A4'].hyperlink = Hyperlink(ref='A4', location='SomeName')
    ws['B1'] = 42
    ws['B1'].comment = Comment('Checked by the treasurer', 'Kleon')
    ws['C5'].comment = Comment('Empty cell with a note\nsecond line', 'Kleon')
    o = wb.create_sheet('Other sheet')
    o['B3'] = 'Totals here'
    wb.save(os.path.join(FIX, 'features_links_notes.xlsx'))


def word_find_document():
    """Text for Find & Replace and Word Count: case variants, a word inside a longer word, a table."""
    from docx import Document
    d = Document()
    d.add_paragraph('The Agora was the heart of Athens. The agora held markets.')
    d.add_paragraph('AGORA in capitals, and agoraphobia is a longer word.')
    d.add_paragraph('')
    t = d.add_table(rows=1, cols=2)
    t.cell(0, 0).text = 'agora'
    t.cell(0, 1).text = 'Stoa'
    d.add_paragraph('Price: 5$ (five dollars) and [brackets].')
    d.save(os.path.join(FIX, 'features_word.docx'))


def pinax_arrange_deck():
    """Shapes to align, rotate and group, a table that cannot be, and a group saved by PowerPoint."""
    from pptx import Presentation
    from pptx.util import Inches
    from pptx.enum.shapes import MSO_SHAPE
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6])  # Blank
    for name, x, y, w, h in [('Alpha', 1, 1, 1, 1), ('Beta', 3, 2, 2, 0.5), ('Gamma', 8, 4, 1, 1)]:
        sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.name = name
        sh.text_frame.text = name
    t = s.shapes.add_table(2, 2, Inches(1), Inches(5.5), Inches(3), Inches(1)).table
    t.cell(0, 0).text = 'Cell'
    g = s.shapes.add_group_shape()
    g.name = 'Saved group'
    for name, x in [('Delta', 10), ('Epsilon', 11.5)]:
        sh = g.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(1), Inches(1), Inches(1))
        sh.name = name
        sh.text_frame.text = name
    prs.save(os.path.join(FIX, 'features_arrange.pptx'))


def pinax_tables_deck():
    """A plain 2x3 table with a header row, and one with a vertical merge."""
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    t = s.shapes.add_table(2, 3, Inches(0.5), Inches(0.5), Inches(6), Inches(1)).table
    for c, v in enumerate(['Head A', 'Head B', 'Head C']):
        t.cell(0, c).text = v
    for c, v in enumerate(['1', '2', '3']):
        t.cell(1, c).text = v
    m = s.shapes.add_table(3, 2, Inches(7), Inches(0.5), Inches(4), Inches(1.5)).table
    m.cell(0, 0).merge(m.cell(1, 0))
    m.cell(0, 0).text = 'Merged'
    m.cell(0, 1).text = 'r0'
    m.cell(1, 1).text = 'r1'
    m.cell(2, 0).text = 'x'
    m.cell(2, 1).text = 'y'
    prs.save(os.path.join(FIX, 'features_tables.pptx'))


def pinax_find_deck():
    """Text to find on slides, across runs, in notes, a table and a group."""
    from pptx import Presentation
    from pptx.util import Inches
    from pptx.enum.shapes import MSO_SHAPE
    prs = Presentation()
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = 'The Agora'
    p = s1.placeholders[1].text_frame.paragraphs[0]
    r1 = p.add_run()
    r1.text = 'The ag'
    r1.font.bold = True
    r2 = p.add_run()
    r2.text = 'ora of Athens'
    s1.notes_slide.notes_text_frame.text = 'Mention the agora.'
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    t = s2.shapes.add_table(1, 2, Inches(0.5), Inches(0.5), Inches(4), Inches(0.5)).table
    t.cell(0, 0).text = 'agora'
    t.cell(0, 1).text = 'market'
    g = s2.shapes.add_group_shape()
    sh = g.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(3), Inches(4), Inches(1))
    sh.text_frame.text = 'agora agoraphobia'
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    sh = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(3), Inches(1))
    sh.text_frame.text = 'AGORA'
    prs.save(os.path.join(FIX, 'features_find.pptx'))


def pinax_design_deck():
    """Three slides; the third has a PowerPoint 2010 transition (Vortex) Pinax cannot edit."""
    from pptx import Presentation
    from pptx.util import Inches
    from lxml import etree
    prs = Presentation()
    for i in range(3):
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = f'Slide {i + 1}'
    vortex = (
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        '<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">'
        '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="slow" p14:dur="3000"><p14:vortex dir="r"/></p:transition>'
        '</mc:Choice><mc:Fallback><p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="slow"><p:fade/></p:transition></mc:Fallback>'
        '</mc:AlternateContent>'
    )
    root = prs.slides[2]._element
    clr = root.find('{http://schemas.openxmlformats.org/presentationml/2006/main}clrMapOvr')
    clr.addnext(etree.fromstring(vortex))
    prs.save(os.path.join(FIX, 'features_design.pptx'))


def pinax_charts_deck():
    """Charts as PowerPoint makes them: a column chart with a coloured series, a pie, a line with
    data labels, an XY scatter, and a radar chart Pinax shows but cannot edit."""
    from pptx import Presentation
    from pptx.util import Inches
    from pptx.chart.data import CategoryChartData, XyChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.dml.color import RGBColor
    prs = Presentation()
    box = (Inches(1), Inches(1.5), Inches(8), Inches(5))

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = 'Sales'
    cd = CategoryChartData()
    cd.categories = ['North', 'South', 'East']
    cd.add_series('2023', (10, 20, 30))
    cd.add_series('2024', (15, 25, 35))
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *box, cd).chart
    ch.has_title = True
    ch.chart_title.text_frame.text = 'Sales by region'
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False
    fill = ch.plots[0].series[1].format.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0x2E, 0x8B, 0x57)

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = 'Share'
    cd = CategoryChartData()
    cd.categories = ['Rent', 'Food', 'Other']
    cd.add_series('Budget', (50, 30, 20))
    ch = s.shapes.add_chart(XL_CHART_TYPE.PIE, *box, cd).chart
    ch.has_legend = True

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = 'Trend'
    cd = CategoryChartData()
    cd.categories = ['Jan', 'Feb', 'Mar', 'Apr']
    cd.add_series('Visitors', (100, None, 140, 90))
    ch = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, *box, cd).chart
    ch.plots[0].has_data_labels = True

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = 'Spread'
    xy = XyChartData()
    sr = xy.add_series('Points')
    for x, y in ((1, 2), (2, 4.5), (3, 3), (5, 8)):
        sr.add_data_point(x, y)
    s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, *box, xy)

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = 'Radar'
    cd = CategoryChartData()
    cd.categories = ['A', 'B', 'C', 'D']
    cd.add_series('Skill', (3, 4, 2, 5))
    s.shapes.add_chart(XL_CHART_TYPE.RADAR, *box, cd)
    prs.save(os.path.join(FIX, 'features_charts.pptx'))


PPT_TIMING_HEAD = ('<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tnLst><p:par>'
                   '<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
                   '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>')
PPT_TIMING_TAIL = ('</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
                   '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
                   '</p:childTnLst></p:cTn></p:par></p:tnLst>')


def _fx(n, spid, preset, cls, sub, node, inner, dur=500):
    """One effect as PowerPoint writes it; n is a running id counter (a list of one int)."""
    def i():
        n[0] += 1
        return n[0]
    tgt = f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
    head = f'<p:par><p:cTn id="{i()}" presetID="{preset}" presetClass="{cls}" presetSubtype="{sub}" fill="hold" grpId="0" nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
    vis = (f'<p:set><p:cBhvr><p:cTn id="{i()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>{tgt}'
           '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>')
    body = ''
    for kind in inner:
        if kind == 'vis':
            body += vis
        elif kind.startswith('filter:'):
            body += f'<p:animEffect transition="in" filter="{kind[7:]}"><p:cBhvr><p:cTn id="{i()}" dur="{dur}"/>{tgt}</p:cBhvr></p:animEffect>'
        elif kind.startswith('fly:'):
            for attr_, frm, to in (('ppt_x', kind[4:], '#ppt_x'), ('ppt_y', '#ppt_y', '#ppt_y')):
                body += (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{i()}" dur="{dur}" fill="hold"/>{tgt}'
                         f'<p:attrNameLst><p:attrName>{attr_}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="{frm}"/></p:val></p:tav>'
                         f'<p:tav tm="100000"><p:val><p:strVal val="{to}"/></p:val></p:tav></p:tavLst></p:anim>')
        elif kind == 'pulse':
            body += (f'<p:animScale><p:cBhvr><p:cTn id="{i()}" dur="250" autoRev="1" fill="hold"/>{tgt}</p:cBhvr>'
                     '<p:by x="105000" y="105000"/></p:animScale>')
    return head + body + '</p:childTnLst></p:cTn></p:par>'


def _group(n, subs, auto=False):
    """A click group: subs is a list of (delay ms, [effect xml])."""
    n[0] += 1
    cid = n[0]
    out = ''
    for delay, fx in subs:
        n[0] += 1
        out += f'<p:par><p:cTn id="{n[0]}" fill="hold"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{"".join(fx)}</p:childTnLst></p:cTn></p:par>'
    begin = '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' if auto else ''
    return f'<p:par><p:cTn id="{cid}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>{begin}</p:stCondLst><p:childTnLst>{out}</p:childTnLst></p:cTn></p:par>'


def pinax_animations_deck():
    """Slide 1: Fade on click, then Fly In from the left after it, then Wipe from the top on the next
    click. Slide 2: an emphasis effect (Pulse) Pinax keeps but cannot edit, and a Fade. Slide 3: no
    animations."""
    from pptx import Presentation
    from pptx.util import Inches
    from pptx.enum.shapes import MSO_SHAPE
    from lxml import etree
    prs = Presentation()

    def boxes(slide, names):
        out = []
        for k, name in enumerate(names):
            sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5 + 3 * k), Inches(3), Inches(2.5), Inches(1.5))
            sh.text_frame.text = name
            out.append(sh.shape_id)
        return out

    def put(slide, xml):
        slide._element.append(etree.fromstring(xml))

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = 'Animated'
    a, b, c = boxes(s, ['Alpha', 'Beta', 'Gamma'])
    n = [2]
    g1 = _group(n, [(0, [_fx(n, a, 10, 'entr', 0, 'clickEffect', ['vis', 'filter:fade'])]),
                    (500, [_fx(n, b, 2, 'entr', 8, 'afterEffect', ['vis', 'fly:0-#ppt_w/2'])])])
    g2 = _group(n, [(0, [_fx(n, c, 22, 'entr', 1, 'clickEffect', ['vis', 'filter:wipe(down)'])])])
    put(s, PPT_TIMING_HEAD + g1 + g2 + PPT_TIMING_TAIL +
        f'<p:bldLst><p:bldP spid="{a}" grpId="0" animBg="1"/><p:bldP spid="{b}" grpId="0" animBg="1"/><p:bldP spid="{c}" grpId="0" animBg="1"/></p:bldLst></p:timing>')

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = 'Kept'
    d, e = boxes(s, ['Pulse', 'Fades'])
    n = [2]
    g1 = _group(n, [(0, [_fx(n, d, 26, 'emph', 0, 'clickEffect', ['pulse'])])])
    g2 = _group(n, [(0, [_fx(n, e, 10, 'entr', 0, 'clickEffect', ['vis', 'filter:fade'])])])
    put(s, PPT_TIMING_HEAD + g1 + g2 + PPT_TIMING_TAIL +
        f'<p:bldLst><p:bldP spid="{d}" grpId="0" animBg="1"/><p:bldP spid="{e}" grpId="0" animBg="1"/></p:bldLst></p:timing>')

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = 'Plain'
    boxes(s, ['One', 'Two'])
    prs.save(os.path.join(FIX, 'features_animations.pptx'))


if __name__ == '__main__':
    filters_workbook()
    cf_dv_workbook()
    links_notes_workbook()
    word_find_document()
    pinax_arrange_deck()
    pinax_tables_deck()
    pinax_find_deck()
    pinax_design_deck()
    pinax_charts_deck()
    pinax_animations_deck()
    print('feature fixtures written to', FIX)
