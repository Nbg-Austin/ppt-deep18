#!/usr/bin/env python3
# PPT深挖第十七轮：抽卡定风格+记忆顺序+配图清单
# 主题：细胞治疗/跨境电商/保险规划/企业文化/碳中和，各9页16:9
# 本轮新增（来自第65-69篇学习）：
#   汇报级参数：标题32起/正文18/1个主色/每页一重点，改3处去AI味
#   工作流>工具：参考图→HTML→转可编辑PPTX，先定格式再选工具
#   个人风格靠长期反馈沉淀设计系统，不靠一次提示词
#   内容甄别：只讲痛点引流私信的帖跳过
# 上轮（第60-64篇）：
#   记忆顺序排版：观点按听众记忆顺序排，页面消失后结论还在才算排对（第3页四拍）
#   全流程交付：文案→资料核实→排版→配图→演讲稿同步生成（检查表+备注）
#   图片转可编辑：生图定稿→OCR识别→重建元素，复杂页先试一页验准确率（检查表）
#   提示词不是方法：结构/素材/风格锚点齐了提示词才有效
#   麦肯锡风边界：咨询汇报可高密度逻辑图，演讲大屏降密度放大字
# 延续系统：12栏栅格、结论标题、每页≤3行、镂空位、原生图表纵轴从0、
#   落到人、第8页检查表、备注含口径/未知/示例标注
import os, copy
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK

OUT = os.path.dirname(os.path.abspath(__file__))
WHITE = RGBColor(0xFF,0xFF,0xFF)
FONT = "Noto Sans CJK SC"; MONO = "DejaVu Sans Mono"
def C(h): return RGBColor.from_string(h)

MARGIN, GUTTER, COLS = 0.7, 0.24, 12
COL_W = (13.333 - 2*MARGIN - (COLS-1)*GUTTER) / COLS
def col_x(i):  return MARGIN + i*(COL_W+GUTTER)
def span_w(n): return n*COL_W + (n-1)*GUTTER
T_TITLE, T_SUB, T_BODY = 40, 24, 20

def font(run, size, bold=False, color=None, name=FONT):
    f = run.font; f.name = name; f.size = Pt(size); f.bold = bold
    if color is not None: f.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea","a:cs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = rPr.makeelement(qn(tag), {}); rPr.append(e)
        e.set("typeface", name)

def tb(s,x,y,w,h,text,size=T_BODY,bold=False,color=None,align=PP_ALIGN.LEFT,leading=1.3,name=FONT):
    box = s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
    tf = box.text_frame; tf.word_wrap = True
    for i,ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment = align; p.line_spacing = leading; p.space_after = Pt(2)
        r = p.add_run(); r.text = ln; font(r,size,bold,color,name)
    return box

def rect(s,x,y,w,h,fill):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = fill; sh.line.fill.background(); sh.shadow.inherit=False
    return sh

def hairline(s,deck,x,y,w): return rect(s,x,y,w,0.014,deck["gray"])
def notes(s,t): s.notes_slide.notes_text_frame.text = t + " 口径与未知项见本页标注，示例数据正式使用前换真。"

def apply_master(prs, deck):
    master = prs.slide_masters[0]
    master.background.fill.solid(); master.background.fill.fore_color.rgb = deck["bg"]
    tmp = prs.slides.add_slide(prs.slide_layouts[6])
    for i in range(COLS):
        rect(tmp, col_x(i), 0.16, COL_W, 0.035, deck["accent"] if i == 0 else deck["gray"])
    rect(tmp, 0, 7.42, 13.333, 0.08, deck["accent"])
    tb(tmp, col_x(0), 7.08, span_w(10), 0.3, deck["footer"], 10.5, False, deck["gray"], name=deck.get("mono",FONT))
    spTree = master.shapes._spTree
    for shp in list(tmp.shapes):
        spTree.append(copy.deepcopy(shp._element))
    sldId = prs.slides._sldIdLst[-1]
    prs.part.drop_rel(sldId.rId); del prs.slides._sldIdLst[-1]

def blank(prs): return prs.slides.add_slide(prs.slide_layouts[6])

def header(s, deck, title, page):
    tb(s, col_x(0), 0.34, span_w(9), 0.35, deck["kicker"], 12, True, deck["gray"], name=deck.get("mono",FONT))
    tb(s, col_x(0), 0.78, span_w(12), 0.95, title, T_TITLE, True, deck["ink"], leading=1.15)
    tb(s, col_x(10), 7.08, span_w(2), 0.3, f"{page:02d} / 09", 10.5, False, deck["gray"], PP_ALIGN.RIGHT)

def slot(s, deck, col, y, ncols, h, label, hint):
    x, w = col_x(col), span_w(ncols)
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.background()
    sh.line.color.rgb = deck["accent"]; sh.line.width = Pt(2)
    sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH; sh.shadow.inherit = False
    for (x1,y1,x2,y2) in [(x,y,x+w,y+h),(x+w,y,x,y+h)]:
        ln = s.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        ln.line.color.rgb = deck["gray"]; ln.line.width = Pt(0.75); ln.shadow.inherit = False
    tb(s, x+0.3, y+h/2-0.55, w-0.6, 0.55, label, T_SUB, True, deck["accent"], PP_ALIGN.CENTER)
    tb(s, x+0.3, y+h/2+0.1, w-0.6, 0.7, hint, 13, False, deck["gray"], PP_ALIGN.CENTER)
    return sh

def cover(prs, deck):
    s = blank(prs); a = deck["accent"]; big = deck.get("cover_size", T_TITLE)
    if deck.get("dark"): rect(s, 0, 0, 13.333, 0.14, a)
    tb(s, col_x(0), 0.95, span_w(8), 0.4, deck["kicker"], 14, True, a, name=deck.get("mono",FONT))
    tb(s, col_x(0), 1.55, span_w(8), 2.2, deck["title"], big, True, deck["ink"], leading=1.18)
    tb(s, col_x(0), 3.95, span_w(8), 0.6, deck["subtitle"], T_BODY, False, deck["gray"])
    hairline(s, deck, col_x(0), 5.3, span_w(8))
    tb(s, col_x(0), 5.55, span_w(8), 0.4, deck["meta"], 13, False, deck["gray"], name=deck.get("mono",FONT))
    slot(s, deck, 8, 0.95, 4, 5.45, deck["cover_slot_label"], deck["cover_slot"])
    tb(s, col_x(10), 7.08, span_w(2), 0.3, "01 / 09", 10.5, False, deck["gray"], PP_ALIGN.RIGHT)
    notes(s, deck["cover_note"] + f" 本轮方法：{deck['grade']}。版式12栏8+4，配色≤3。")

def conclusion(prs, deck, page=2):
    spec = deck["conclusion"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["items"]) == 3
    for i,(label,desc) in enumerate(spec["items"]):
        y = 2.25 + i*1.5
        tb(s, col_x(0), y, span_w(1), 0.6, f"0{i+1}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(1), y-0.04, span_w(6), 0.55, label, T_SUB, True, deck["ink"])
        tb(s, col_x(1), y+0.58, span_w(6), 0.5, desc, T_BODY, False, deck["gray"])
        if i < 2: hairline(s, deck, col_x(0), y+1.24, span_w(7))
    slot(s, deck, 7, 2.25, 5, 4.3, spec["slot_label"], spec["slot"])
    notes(s, spec["note"])

def story(prs, deck, page=3):
    spec = deck["story"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["beats"]) == 4
    hairline(s, deck, col_x(0), 3.1, span_w(12))
    for i,(label,desc) in enumerate(spec["beats"]):
        x = col_x(i*3)
        sh = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(2.8), Inches(0.62), Inches(0.62))
        sh.fill.solid(); sh.fill.fore_color.rgb = deck["accent"]; sh.line.fill.background(); sh.shadow.inherit=False
        tb(s, x, 2.94, 0.62, 0.35, str(i+1), 18, True, deck["on_accent"], PP_ALIGN.CENTER)
        if i < 3: tb(s, col_x(i*3+2)+COL_W-0.1, 2.9, 0.6, 0.4, "›", T_SUB, True, deck["gray"], PP_ALIGN.CENTER)
        tb(s, x, 3.75, span_w(3), 0.55, label, T_SUB, True, deck["ink"])
        tb(s, x, 4.4, span_w(3), 1.1, desc, T_BODY, False, deck["gray"])
    tb(s, col_x(0), 6.05, span_w(12), 0.5, spec["line"], T_BODY, True, deck["accent"])
    notes(s, spec["note"])

def chart_page(prs, deck, page=4):
    spec = deck["chart"]; s = blank(prs); header(s, deck, spec["title"], page)
    slot(s, deck, 0, 2.15, 7, 4.25, spec["slot_label"], spec["slot"])
    tb(s, col_x(0), 6.52, span_w(7), 0.3, spec["unit"], 11, False, deck["gray"])
    cd = CategoryChartData(); cd.categories = spec["cats"]
    for name, vals in spec["series"]: cd.add_series(name, vals)
    gf = s.shapes.add_chart(spec["type"], Inches(col_x(7)), Inches(2.15), Inches(span_w(5)), Inches(3.0), cd)
    ch = gf.chart; ch.has_title = False; ch.has_legend = False
    va = ch.value_axis; va.minimum_scale = 0
    va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = deck["gray"]
    va.tick_labels.font.size = Pt(11); va.tick_labels.font.name = FONT
    va.tick_labels.font.color.rgb = deck["ink"]
    va.major_tick_mark = XL_TICK_MARK.OUTSIDE
    ca = ch.category_axis; ca.tick_labels.font.size = Pt(12); ca.tick_labels.font.name = FONT
    ca.tick_labels.font.color.rgb = deck["ink"]
    for ser in ch.series:
        try:
            fill = ser.format.fill; fill.solid(); fill.fore_color.rgb = deck["accent"]
        except Exception: pass
        try:
            ser.format.line.color.rgb = deck["accent"]; ser.format.line.width = Pt(2.75)
        except Exception: pass
        ser.has_data_labels = True; dl = ser.data_labels; dl.show_value = True
        dl.position = XL_LABEL_POSITION.OUTSIDE_END; dl.font.size = Pt(11); dl.font.name = FONT
        dl.font.color.rgb = deck["ink"]; dl.number_format = '0'
    tb(s, col_x(7), 5.3, span_w(5), 0.35, "原生占位图 · 双击改数", 12, True, deck["gray"])
    tb(s, col_x(7), 5.72, span_w(5), 0.95, spec["read"], T_BODY, True, deck["ink"])
    notes(s, spec["note"] + " 镂空图表位贴外部图，右侧原生图保留可编辑口径；纵轴从0起，数字页不用生图。")

def photo_page(prs, deck, page=5):
    spec = deck["photo"]; s = blank(prs); header(s, deck, spec["title"], page)
    slot(s, deck, 0, 2.15, 8, 4.4, spec["slot_label"], spec["slot"])
    tb(s, col_x(0), 6.65, span_w(8), 0.3, spec["caption"], 11, False, deck["gray"])
    for i, row in enumerate(spec["rows"]):
        y = 2.5 + i*1.55
        tb(s, col_x(8), y, span_w(1), 0.55, f"0{i+1}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(9), y+0.02, span_w(3), 1.15, row, T_BODY, True, deck["ink"])
        if i < 2: hairline(s, deck, col_x(8), y+1.22, span_w(4))
    notes(s, spec["note"] + " 照片替换后检查：不拉伸、不遮脸、图注写明时间地点来源。")

def compare(prs, deck, page=6):
    spec = deck["compare"]; s = blank(prs); header(s, deck, spec["title"], page)
    hairline(s, deck, col_x(0), 2.35, span_w(6))
    tb(s, col_x(0), 2.52, span_w(6), 0.35, spec.get("left_tag","避开"), 13, True, deck["gray"])
    tb(s, col_x(0), 2.98, span_w(6), 0.85, spec["left"], T_SUB, True, deck["gray"], leading=1.2)
    rect(s, col_x(6), 2.35, span_w(6), 1.55, deck["accent"])
    tb(s, col_x(6)+0.3, 2.52, span_w(6)-0.6, 0.35, spec.get("right_tag","选它"), 13, True, deck["on_accent"])
    tb(s, col_x(6)+0.3, 2.98, span_w(6)-0.6, 0.85, spec["right"], T_SUB, True, deck["on_accent"], leading=1.2)
    for i, row in enumerate(spec["rows"]):
        y = 4.45 + i*1.18
        tb(s, col_x(0), y, span_w(1), 0.55, f"0{i+2}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(1), y-0.04, span_w(11), 0.8, row, T_SUB, True, deck["ink"], leading=1.2)
        if i == 0: hairline(s, deck, col_x(0), y+0.92, span_w(12))
    notes(s, spec["note"])

def next_page(prs, deck, page=7):
    rows, note = deck["next"]; s = blank(prs); header(s, deck, "落到人：下一步谁做、何时交", page)
    tb(s, col_x(1), 2.0, span_w(6), 0.35, "下一步", 12, True, deck["gray"])
    tb(s, col_x(7), 2.0, span_w(2), 0.35, "责任人", 12, True, deck["gray"])
    tb(s, col_x(9), 2.0, span_w(3), 0.35, "期限", 12, True, deck["gray"], PP_ALIGN.RIGHT)
    for i,(act,owner,when) in enumerate(rows):
        y = 2.6 + i*1.35
        tb(s, col_x(0), y, span_w(1), 0.55, f"0{i+1}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(1), y-0.04, span_w(6), 0.85, act, T_SUB, True, deck["ink"], leading=1.2)
        tb(s, col_x(7), y, span_w(2), 0.6, owner, T_BODY, True, deck["accent"])
        tb(s, col_x(9), y, span_w(3), 0.6, when, T_BODY, False, deck["gray"], PP_ALIGN.RIGHT)
        if i < 2: hairline(s, deck, col_x(0), y+1.05, span_w(12))
    notes(s, note)

def checklist8(prs, deck, page=8):
    s = blank(prs); header(s, deck, deck["check_title"], page)
    tb(s, col_x(9), 0.34, span_w(3), 0.35, "导出前必查", 12, True, deck["accent"], PP_ALIGN.RIGHT)
    assert len(deck["check"]) == 6
    for i, item in enumerate(deck["check"]):
        col, row = (0 if i % 2 == 0 else 6), i // 2
        x, y = col_x(col), 2.55 + row*1.42
        sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y+0.05), Inches(0.34), Inches(0.34))
        sh.fill.background(); sh.line.color.rgb = deck["accent"]; sh.line.width = Pt(2.25); sh.shadow.inherit=False
        tb(s, x+0.62, y-0.04, span_w(6)-0.62, 0.7, item, T_SUB, True, deck["ink"])
        if row < 2 and col == 0: hairline(s, deck, col_x(0), y+1.1, span_w(12))
    notes(s, deck["check_note"])

def closing(prs, deck, page=9):
    spec = deck["closing"]; s = blank(prs); a = deck["accent"]
    rect(s, 0, 0, 0.28, 7.42, a)
    tb(s, col_x(0), 1.2, span_w(11), 0.4, deck["kicker"], 14, True, a, name=deck.get("mono",FONT))
    tb(s, col_x(0), 1.95, span_w(11), 1.9, spec["title"], deck.get("cover_size",T_TITLE), True, deck["ink"], leading=1.2)
    tb(s, col_x(0), 4.2, span_w(11), 0.6, spec["line"], T_BODY, False, deck["gray"])
    hairline(s, deck, col_x(0), 5.35, span_w(11))
    tb(s, col_x(0), 5.62, span_w(11), 0.45, spec["cta"], 16, True, a)
    tb(s, col_x(10), 7.08, span_w(2), 0.3, "09 / 09", 10.5, False, deck["gray"], PP_ALIGN.RIGHT)
    notes(s, spec["note"])


# ---- 第十五轮新增三页型（来自第55-59篇学习）----
def style_pick(prs, deck, page=2):
    spec = deck["style"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["samples"]) == 4
    for i,(name,desc) in enumerate(spec["samples"]):
        x = col_x(i*3); chosen = (i == spec["chosen"])
        sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(2.15), Inches(span_w(3)), Inches(3.1))
        if chosen:
            sh.fill.solid(); sh.fill.fore_color.rgb = deck["accent"]; sh.line.fill.background()
        else:
            sh.fill.background(); sh.line.color.rgb = deck["gray"]; sh.line.width = Pt(1.5)
            sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        sh.shadow.inherit = False
        fg = deck["on_accent"] if chosen else deck["ink"]
        sub = deck["on_accent"] if chosen else deck["gray"]
        tb(s, x+0.25, 2.4, span_w(3)-0.5, 0.5, chr(65+i), T_SUB, True, fg)
        tb(s, x+0.25, 3.05, span_w(3)-0.5, 0.9, name, T_SUB, True, fg, leading=1.2)
        tb(s, x+0.25, 4.05, span_w(3)-0.5, 0.9, desc, 14, False, sub, leading=1.25)
        tb(s, x+0.25, 4.78, span_w(3)-0.5, 0.35, "★ 定版锚点" if chosen else "落选留档", 13, True, fg)
    tb(s, col_x(0), 5.6, span_w(12), 0.55, spec["line"], T_BODY, True, deck["accent"])
    tb(s, col_x(0), 6.25, span_w(12), 0.4, "抽卡定风格：先出4张样张挑1张作锚点，再延伸整套，不用形容词定风格。", 13, False, deck["gray"])
    notes(s, spec["note"] + " 方法：4张样张同内容不同风格，挑1张定版，落选留档可回退；整套以锚点延伸保一致。")

def quote_sort(prs, deck, page=3):
    spec = deck["quote"]; s = blank(prs); header(s, deck, spec["title"], page)
    tb(s, col_x(0), 1.95, span_w(6), 0.35, "口述原话（不编新词）", 12, True, deck["gray"])
    tb(s, col_x(7), 1.95, span_w(5), 0.35, "归类后的标题（从原话挑）", 12, True, deck["accent"])
    assert len(spec["rows"]) == 3
    for i,(raw,title) in enumerate(spec["rows"]):
        y = 2.55 + i*1.35
        tb(s, col_x(0), y, span_w(6), 0.95, "“" + raw + "”", T_BODY, False, deck["ink"], leading=1.25)
        tb(s, col_x(6), y+0.05, span_w(1), 0.5, "→", T_SUB, True, deck["accent"], PP_ALIGN.CENTER)
        tb(s, col_x(7), y-0.02, span_w(5), 0.95, title, T_SUB, True, deck["accent"], leading=1.2)
        if i < 2: hairline(s, deck, col_x(0), y+1.08, span_w(12))
    tb(s, col_x(0), 6.7, span_w(12), 0.35, "只归类、挑标题、排序——内容是自己的话，就不像AI写的。", 13, False, deck["gray"])
    notes(s, spec["note"] + " 方法：口述原话喂入，要求不编新词、只归类挑标题排序；设计系统挂载一次全套复用，小改自己动手。")

def image_list(prs, deck, page=4):
    spec = deck["imglist"]; s = blank(prs); header(s, deck, spec["title"], page)
    heads = [(0,1,"页"),(1,5,"每页标题"),(6,4,"配哪张图"),(10,2,"状态")]
    for col,n,label in heads:
        tb(s, col_x(col), 1.95, span_w(n), 0.35, label, 12, True, deck["gray"],
           PP_ALIGN.RIGHT if col==10 else PP_ALIGN.LEFT)
    hairline(s, deck, col_x(0), 2.38, span_w(12))
    assert len(spec["rows"]) == 4
    for i,(pg,title,img,st) in enumerate(spec["rows"]):
        y = 2.65 + i*0.98
        tb(s, col_x(0), y, span_w(1), 0.5, pg, T_BODY, True, deck["accent"])
        tb(s, col_x(1), y-0.03, span_w(5), 0.7, title, T_SUB, True, deck["ink"], leading=1.15)
        tb(s, col_x(6), y, span_w(4), 0.7, img, T_BODY, False, deck["gray"], leading=1.2)
        tb(s, col_x(10), y, span_w(2), 0.5, st, T_BODY, True, deck["accent"], PP_ALIGN.RIGHT)
        if i < 3: hairline(s, deck, col_x(0), y+0.78, span_w(12))
    tb(s, col_x(0), 6.75, span_w(12), 0.35, "先列清单确认再生成，图不对题当场拦；原文图提取不重画，不要底部小字提前说。", 13, False, deck["gray"])
    notes(s, spec["note"] + " 方法：生成前列每页标题+配图清单并确认；论文/研报原图定位引用不让AI重画图表。")

def deck_base(**kw):
    d = dict(bg=WHITE, ink=C("141414"), gray=C("6B7280"), on_accent=WHITE)
    d.update(kw); return d

def build(deck):
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    apply_master(prs, deck)
    cover(prs, deck); style_pick(prs, deck); story(prs, deck); image_list(prs, deck)
    chart_page(prs, deck, page=5); compare(prs, deck, page=6); next_page(prs, deck, page=7)
    checklist8(prs, deck, page=8); closing(prs, deck, page=9)
    assert len(prs.slides._sldIdLst) == 9
    path = os.path.join(OUT, deck["file"]); prs.save(path); print("saved", path)

DECKS = [
 deck_base(file="01-单抗生产.pptx", accent=C("0F766E"),
  grade="抽卡定风格+记忆顺序+配图清单；单抗生产先讲质量一致性再讲产能",
  kicker="单抗生产 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲质量\n再讲产能", subtitle="细胞株、培养、纯化、放行，一页讲清",
  meta="产品：＿＿＿　｜　批次：＿＿＿　｜　数据为示例",
  cover_slot_label="车间图位", cover_slot="替换为生物反应器照\n竖版裁切 · 标注来源",
  cover_note="证据：数据为示例结构，正式汇报换批记录与放行数据；不构成诊疗建议，质量结论以GMP记录为准。",
  style=dict(title="抽卡定风格：学术克制版胜出", chosen=1,
   samples=[("深色震撼","大面积深底\n发布会感强"),("学术克制","白底细线\n图表优先"),("杂志编辑","大标题留白\n故事感强"),("商务蓝图","色块分区\n汇报感强")],
   line="选B：质量评审场合，风格退后一步。",
   note="样张同内容四风格；单抗生产选克制版。汇报级参数：标题32起、正文18、1个主色。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("产量多少","滴度先行\n批间一致性"),("纯度多高","聚体与杂质\n关键质量属性"),("放行过没过","无菌与内毒素\n逐项判定"),("偏差怎么管","OOS调查\n纠正预防")],
   line="页面消失后，质量一致性还在——这才算排对。",
   note="记忆顺序示例：产量→纯度→放行→偏差；演讲稿同步，口径放备注。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","滴度逐批稳定","批记录原图","已确认"),("P6","产能不越质量","放行判定原表","待补数"),
         ("封面","先讲质量再讲产能","反应器照片","已确认"),("附录","工艺可追溯","流程图原图","已确认")],
   note="配图清单示例；原文图提取不重画，缺图待补不编造。"),
  chart=dict(title="看清产量：滴度逐批呈现", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["批1","批2","批3","批4"], series=[("滴度 g/L（示例）",(3.2,3.6,3.8,3.9))],
   slot_label="批记录图位（镂空）", slot="贴入批记录原图\n标注培养天数",
   unit="镂空位 · 滴度 g/L（示例，口径见备注）", read="滴度3.9g/L\n批间差异见备注",
   note="证据（示例）：培养条件、收获天数、检测方法放备注；示例不可引用。"),
  compare=dict(title="砍掉产能崇拜：换成质量一致", left="产能大就报喜", right="一致性先过关",
   rows=["放量不等于合格","一致性对应可放行"],
   note="证据（示例）：关键质量属性与放行标准放备注。"),
  next=([("偏差闭环：OOS调查","质量负责人","本月内"),("工艺验证：三批连跑","生产负责人","下季度"),("演讲稿同步：逐页对齐","项目支持","本月内")],
   "证据：偏差清单与验证方案放备注；未闭环不宣称达产。"),
  check_title="第8页检查表：单抗篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","原文图未重画","演讲稿已同步","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、原文图、演讲稿、换真六项；工作流选型：参考图→HTML→转可编辑，先定格式再选工具。",
  closing=dict(title="质量先行\n产能后置", line="风格已定版，配图清单在备注，缺项不编造。",
   cta="下一步：闭偏差 → 跑验证 → 对齐演讲稿",
   note="结尾：重申质量一致性边界，不新增承诺。")),
 deck_base(file="02-内容电商.pptx", accent=C("DB2777"),
  grade="抽卡定风格+记忆顺序+配图清单；内容电商先讲转化再讲播放",
  kicker="内容电商 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲转化\n再讲播放", subtitle="选题、完播、点击、复购，一页讲清",
  meta="账号：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot_label="直播图位", cover_slot="替换为直播间现场照\n竖版裁切 · 人物授权",
  cover_note="证据：数据为示例结构，正式复盘换后台真实数据并注明周期；不承诺销量与收益。",
  style=dict(title="抽卡定风格：杂志编辑版胜出", chosen=2,
   samples=[("深色震撼","大字压场\n夜店感强"),("学术克制","白底细线\n太素"),("杂志编辑","大标题留白\n故事感强"),("商务蓝图","色块分区\n决策感强")],
   line="选C：内容复盘要故事感，数据页克制。",
   note="样张同内容四风格；内容电商选杂志版，图表页保可读。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("谁在看","人群画像\n价格带先行"),("看完没有","完播率\n前3秒钩子"),("买了没有","点击转化\n客单与退货"),("回来没有","复购率\n私域承接")],
   line="页面消失后，转化与复购还在——这才算排对。",
   note="记忆顺序示例：人群→完播→转化→复购；演讲稿同步。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","转化率逐周爬升","后台数据原图","已确认"),("P6","播放不等于成交","漏斗原图","已确认"),
         ("封面","先讲转化再讲播放","直播间照片","已授权"),("附录","爆款可复盘","选题清单截图","待更新")],
   note="配图清单示例；后台截图脱敏，缺图待补。"),
  chart=dict(title="看清转化：转化率逐周爬升", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["第1周","第2周","第3周","第4周"], series=[("转化率%（示例）",(1.2,1.8,2.4,3.1))],
   slot_label="后台图位（镂空）", slot="贴入后台原图\n注明统计口径",
   unit="镂空位 · 转化率 %（示例，口径见备注）", read="转化3.1%\n选题改版后爬升",
   note="证据（示例）：口径、改版节点、退货率放备注；示例不可引用。"),
  compare=dict(title="砍掉播放崇拜：换成转化复购", left="播放高就报喜", right="转化复购一起看",
   rows=["流量大不等于赚钱","复购对应能否长跑"],
   note="证据（示例）：转化定义与复购口径放备注。"),
  next=([("选题复盘：爆款拆解","内容负责人","每周"),("承接优化：私域路径","运营支持","下周"),("退货归因：逐单分类","客服支持","本月内")],
   "证据：选题清单与退货台账放备注。"),
  check_title="第8页检查表：内容篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","后台截图已脱敏","演讲稿已同步","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、脱敏、演讲稿、换真六项；只讲痛点引流的帖跳过。",
  closing=dict(title="转化先行\n播放后置", line="漏斗口径在备注，播放不报喜。",
   cta="下一步：拆选题 → 优承接 → 归退货",
   note="结尾：重申转化复购双底线，不承诺收益。")),
 deck_base(file="03-税务筹划.pptx", accent=C("1E3A5F"),
  grade="抽卡定风格+记忆顺序+配图清单；税务筹划先讲合规再讲节税",
  kicker="税务筹划 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲合规\n再讲节税", subtitle="主体、业务、发票、申报，一页讲清",
  meta="主体：＿＿＿　｜　期间：＿＿＿　｜　数据为示例",
  cover_slot_label="办公图位", cover_slot="替换为财务办公照\n竖版裁切 · 人物授权",
  cover_note="证据：数据为示例结构，不构成税务建议；正式方案以现行法规与主管税务机关口径为准。",
  style=dict(title="抽卡定风格：商务蓝图版胜出", chosen=3,
   samples=[("深色震撼","大字压场\n不合场合"),("学术克制","白底细线\n太素"),("杂志编辑","大标题留白\n偏故事"),("商务蓝图","色块分区\n决策感强")],
   line="选D：合规与测算要分区清楚，决策感优先。",
   note="样张同内容四风格；税务筹划选蓝图版，测算页克制。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("业务真实吗","四流一致\n合同先行"),("政策适用吗","优惠条件\n逐项核对"),("节税多少","测算口径\n假设写明"),("风险多大","稽查应对\n留痕备查")],
   line="页面消失后，合规底线还在——这才算排对。",
   note="记忆顺序示例：真实→适用→测算→风险；演讲稿同步。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","税负率逐季呈现","申报表原图","已确认"),("P6","节税不越合规","政策依据原表","待核对"),
         ("封面","先讲合规再讲节税","办公照片","已授权"),("附录","依据可查","法规条文截图","已确认")],
   note="配图清单示例；申报数据脱敏，政策依据逐条核对。"),
  chart=dict(title="看清税负：综合税负率逐季呈现", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["Q1","Q2","Q3","Q4"], series=[("税负率%（示例）",(8.5,7.9,7.2,6.8))],
   slot_label="申报图位（镂空）", slot="贴入申报表原图\n注明税种口径",
   unit="镂空位 · 税负率 %（示例，口径见备注）", read="税负率6.8%\n口径与假设见备注",
   note="证据（示例）：税种构成、测算假设、政策文号放备注；示例不可引用，不构成税务建议。"),
  compare=dict(title="砍掉节税崇拜：换成合规优先", left="节税多就报喜", right="合规过关再测算",
   rows=["少缴不等于筹划","合规对应能否落地"],
   note="证据（示例）：政策适用条件与风险清单放备注。"),
  next=([("政策核对：逐条对文号","财务负责人","本月内"),("四流自查：合同发票","业务支持","下周"),("留痕归档：备查清单","财务支持","每季")],
   "证据：政策依据与自查清单放备注。"),
  check_title="第8页检查表：税务篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","申报数据已脱敏","演讲稿已同步","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、脱敏、演讲稿、换真六项；个人风格靠长期反馈沉淀。",
  closing=dict(title="合规先行\n节税后置", line="政策依据在备注，测算不报喜。",
   cta="下一步：核政策 → 查四流 → 留痕归档",
   note="结尾：重申合规底线，不承诺节税金额。")),
 deck_base(file="04-绩效管理.pptx", accent=C("7C3AED"),
  grade="抽卡定风格+记忆顺序+配图清单；绩效管理先讲目标对齐再讲考核",
  kicker="绩效管理 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲对齐\n再讲考核", subtitle="目标、过程、反馈、激励，一页讲清",
  meta="部门：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot_label="团队图位", cover_slot="替换为团队协作照\n竖版裁切 · 人物授权",
  cover_note="证据：数据为示例结构，正式汇报换真实数据并脱敏到团队层级；不点名个人排名。",
  style=dict(title="抽卡定风格：商务蓝图版胜出", chosen=3,
   samples=[("深色震撼","大字压场\n压迫感强"),("学术克制","白底细线\n太素"),("杂志编辑","大标题留白\n偏故事"),("商务蓝图","色块分区\n决策感强")],
   line="选D：目标与考核分区清楚，决策感优先。",
   note="样张同内容四风格；绩效管理选蓝图版，个人数据脱敏。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("目标对齐吗","公司到个人\n逐级拆解"),("过程跟了吗","周度反馈\n不等季末"),("评价公平吗","校准会\n证据说话"),("激励到位吗","奖金晋升\n与结果挂钩")],
   line="页面消失后，目标对齐还在——这才算排对。",
   note="记忆顺序示例：对齐→过程→公平→激励；演讲稿同步。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","目标达成率逐季","系统报表原图","已确认"),("P6","考核不等于管理","反馈频次原表","已确认"),
         ("封面","先讲对齐再讲考核","团队照片","已授权"),("附录","规则可查","制度文件截图","待更新")],
   note="配图清单示例；个人数据脱敏到团队层级。"),
  chart=dict(title="看清达成：目标达成率逐季呈现", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["Q1","Q2","Q3","Q4"], series=[("达成率%（示例）",(72,78,85,90))],
   slot_label="报表图位（镂空）", slot="贴入系统报表原图\n注明统计口径",
   unit="镂空位 · 达成率 %（示例，口径见备注）", read="达成90%\n口径与样本见备注",
   note="证据（示例）：目标定义、样本范围、校准规则放备注；示例不可引用。"),
  compare=dict(title="砍掉考核崇拜：换成目标对齐", left="打分严就报喜", right="对齐反馈一起看",
   rows=["分数高不等于产出","对齐对应能否长跑"],
   note="证据（示例）：目标拆解与校准规则放备注。"),
  next=([("目标校准：逐级对齐","部门负责人","本月内"),("反馈节奏：周度一对一","各级主管","每周"),("激励复盘：挂钩检查","人力支持","每季")],
   "证据：目标清单与反馈记录放备注，个人脱敏。"),
  check_title="第8页检查表：绩效篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","个人数据已脱敏","演讲稿已同步","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、脱敏、演讲稿、换真六项。",
  closing=dict(title="对齐先行\n考核后置", line="校准规则在备注，分数不报喜。",
   cta="下一步：校目标 → 勤反馈 → 查激励",
   note="结尾：重申对齐与公平双底线。")),
 deck_base(file="05-智慧城市.pptx", accent=C("0369A1"),
  grade="抽卡定风格+记忆顺序+配图清单；智慧城市先讲民生实效再讲平台",
  kicker="智慧城市 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲实效\n再讲平台", subtitle="交通、政务、安全、运营，一页讲清",
  meta="城市：＿＿＿　｜　阶段：＿＿＿　｜　数据为示例",
  cover_slot_label="城市图位", cover_slot="替换为城市航拍图\n竖版裁切 · 标注来源",
  cover_note="证据：数据为示例结构，正式汇报换运营真实数据并注明来源；未核查成效不宣称。",
  style=dict(title="抽卡定风格：深色震撼版胜出", chosen=0,
   samples=[("深色震撼","大面积深底\n城市感强"),("学术克制","白底细线\n太素"),("杂志编辑","大标题留白\n偏故事"),("商务蓝图","色块分区\n汇报感强")],
   line="选A：城市展示场合，深色压场，数据页克制。",
   note="样张同内容四风格；智慧城市选震撼版，成效数据页保可读。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("堵不堵了","通行效率\n市民体感"),("办事快了吗","一网通办\n办结时长"),("安全稳吗","事件响应\n闭环率"),("运营活吗","数据更新\n持续迭代")],
   line="页面消失后，民生实效还在——这才算排对。",
   note="记忆顺序示例：交通→政务→安全→运营；演讲稿同步。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","办结时长逐季下降","运营报表原图","已确认"),("P6","平台不等于实效","市民反馈原表","待核查"),
         ("封面","先讲实效再讲平台","城市航拍","已授权"),("附录","系统可查","架构图原图","已确认")],
   note="配图清单示例；成效数据注明来源，未核查不宣称。"),
  chart=dict(title="看清实效：平均办结时长逐季下降", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["Q1","Q2","Q3","Q4"], series=[("办结时长 天（示例）",(5.2,4.1,3.3,2.6))],
   slot_label="运营图位（镂空）", slot="贴入运营报表原图\n注明事项口径",
   unit="镂空位 · 办结时长 天（示例，口径见备注）", read="办结2.6天\n口径与样本见备注",
   note="证据（示例）：事项范围、样本量、统计方法放备注；示例不可引用。"),
  compare=dict(title="砍掉平台崇拜：换成民生实效", left="系统多就报喜", right="实效体感一起看",
   rows=["上线不等于好用","实效对应能否长跑"],
   note="证据（示例）：成效指标定义与市民反馈放备注。"),
  next=([("成效核查：逐项对来源","运营负责人","本月内"),("市民反馈：闭环处理","政务支持","每周"),("数据更新：保鲜机制","技术支持","每日")],
   "证据：成效清单与反馈台账放备注。"),
  check_title="第8页检查表：城市篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","成效来源已注明","演讲稿已同步","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、来源、演讲稿、换真六项。",
  closing=dict(title="实效先行\n平台后置", line="成效来源在备注，系统不报喜。",
   cta="下一步：核成效 → 闭反馈 → 保数据",
   note="结尾：重申民生实效底线，未核查不宣称。")),
]

if __name__ == "__main__":
    for d in DECKS: build(d)
