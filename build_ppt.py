# -*- coding: utf-8 -*-
"""风险地图 · 总精算师早会分享 PPT 生成脚本（水墨诗意风，与网站一致）"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.oxml.ns import qn
import copy

# ---------- 配色（与网站一致） ----------
PAPER   = RGBColor(0xF5,0xF1,0xE6)
PAPER2  = RGBColor(0xED,0xE7,0xD6)
INK     = RGBColor(0x2B,0x2A,0x26)
INK3    = RGBColor(0x6B,0x68,0x62)
CINN    = RGBColor(0xB5,0x3D,0x2E)
AMBER   = RGBColor(0xBB,0x8A,0x1F)
TEAL    = RGBColor(0x2F,0x6B,0x5A)
WHITE   = RGBColor(0xFF,0xFF,0xFF)
FONT    = "SimSun"        # 宋体（与网站 Noto Serif SC / 宋体一致）
FONT_HI = "SimHei"        # 黑体（标题强调）

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

# ---------- 工具函数 ----------
def set_cjk(run, font=FONT):
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    for tag in ('a:ea','a:cs'):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set('typeface', font)

def set_cjk_font(font_obj, name=FONT):
    """为图表字体（Font 对象）设置东亚字体，避免中文显示为默认字体。"""
    xpr = getattr(font_obj, '_xPr', None) or getattr(font_obj, '_rPr', None)
    if xpr is None:
        return
    for tag in ('a:ea','a:cs'):
        el = xpr.find(qn(tag))
        if el is None:
            el = xpr.makeelement(qn(tag), {})
            xpr.append(el)
        el.set('typeface', name)

def bg(slide, color=PAPER):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color

def txt(slide, l,t,w,h, text, size=14, color=INK, bold=False, align=PP_ALIGN.LEFT,
        font=FONT, anchor=MSO_ANCHOR.TOP, line_spacing=1.15, italic=False):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0; tf.margin_right = 0; tf.margin_top = 0; tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    r = p.add_run(); r.text = text
    r.font.size = Pt(size); r.font.bold = bold; r.font.italic = italic
    r.font.color.rgb = color
    set_cjk(r, font)
    return tb

def rich(slide, l,t,w,h, runs_spec, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.15):
    """runs_spec: list of (text, size, color, bold, font, italic) per paragraph;
       paragraph separated by '\n' inside a tuple? We use list of paragraphs; each paragraph is list of runs."""
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0; tf.margin_right = 0; tf.margin_top = 0; tf.margin_bottom = 0
    for i, para in enumerate(runs_spec):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        for (t_, s_, c_, b_, f_, it_) in para:
            r = p.add_run(); r.text = t_
            r.font.size = Pt(s_); r.font.bold = b_; r.font.italic = it_
            r.font.color.rgb = c_
            set_cjk(r, f_)
    return tb

def seal(slide, x=12.45, y=0.32, size=0.62, char="安"):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(size), Inches(size))
    sh.fill.solid(); sh.fill.fore_color.rgb = CINN
    sh.line.fill.background()
    tf = sh.text_frame; tf.word_wrap = False
    tf.margin_left=0; tf.margin_right=0; tf.margin_top=0; tf.margin_bottom=0
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    r = p.add_run(); r.text = char
    r.font.size = Pt(22); r.font.bold = True; r.font.color.rgb = PAPER
    set_cjk(r, FONT_HI)
    return sh

def section_tag(slide, num, title, subtitle=None):
    """顶部章节标题块"""
    txt(slide, 0.7, 0.45, 1.4, 0.7, num, size=34, color=CINN, bold=True, font=FONT_HI)
    txt(slide, 1.5, 0.5, 9.0, 0.6, title, size=26, color=INK, bold=True, font=FONT_HI,
        anchor=MSO_ANCHOR.MIDDLE)
    if subtitle:
        txt(slide, 1.5, 1.12, 11.0, 0.4, subtitle, size=13, color=INK3, anchor=MSO_ANCHOR.MIDDLE)
    # 分隔细线
    ln = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(1.55), Inches(11.9), Pt(1.4))
    ln.fill.solid(); ln.fill.fore_color.rgb = RGBColor(0xD4,0xCC,0xBA); ln.line.fill.background()

def footer(slide, text="风险地图 · 无处不在的风险"):
    txt(slide, 0.7, 7.05, 9.0, 0.35, text, size=9, color=INK3, anchor=MSO_ANCHOR.MIDDLE)
    txt(slide, 9.5, 7.05, 3.1, 0.35, "总精算师 · 早会分享", size=9, color=INK3,
        align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

# ============================================================
# 第 1 页 · 封面
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s)
# 左侧朱砂竖条
bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(0.28), Inches(7.5))
bar.fill.solid(); bar.fill.fore_color.rgb = CINN; bar.line.fill.background()
# 居中“安”圆印
seal(s, x=6.05, y=0.7, size=1.0, char="安")
txt(s, 0, 2.05, 13.333, 1.0, "敬畏风险　守护所爱", size=46, color=INK, bold=True,
    align=PP_ALIGN.CENTER, font=FONT_HI, line_spacing=1.1)
txt(s, 0, 3.15, 13.333, 0.5, "风险地图 · 总精算师早会分享", size=18, color=AMBER,
    align=PP_ALIGN.CENTER, bold=True)
txt(s, 0, 3.95, 13.333, 0.5, "识别风险敞口，为家人与自己及早配置保障", size=15, color=INK3,
    align=PP_ALIGN.CENTER)
# 诗句
txt(s, 0, 5.15, 13.333, 0.5, "行到水穷处，坐看云起时", size=17, color=AMBER,
    align=PP_ALIGN.CENTER, italic=True, font=FONT)
txt(s, 0, 5.7, 13.333, 0.4, "生活安好 · 出行安好 · 岁月静好", size=12, color=INK3,
    align=PP_ALIGN.CENTER)
# 落款
txt(s, 0, 6.55, 13.333, 0.4, "公司大早会　·　2026 年 8 月　·　总精算师", size=12, color=INK3,
    align=PP_ALIGN.CENTER)

# ============================================================
# 第 2 页 · 为什么今天讲风险
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s); seal(s); footer(s)
section_tag(s, "01", "为什么今天讲风险", "不谈产品，谈责任——我们卖保险，先要自己看得懂风险")
# 左：三点题
left = [
    [("风险不挑人，但准备分高低。", 16, INK, True, FONT_HI, False)],
    [("一次意外或一场大病，可能把十几年攒下的钱一夜清空。", 13, INK3, False, FONT, False)],
    [("保险不是消费，是给家人的“责任备份”。", 16, INK, True, FONT_HI, False)],
    [("买得越早，杠杆越高、门槛越低、选择越多。", 13, INK3, False, FONT, False)],
    [("今天，请为自己和家人算一次缺口。", 16, CINN, True, FONT_HI, False)],
]
rich(s, 0.7, 1.95, 5.7, 4.6, left, line_spacing=1.25)
# 右：四个数据钩子
hooks = [
    ("5.7 万", "人/年　溺水死亡（1–14 岁儿童伤害致死首位）"),
    ("每 9 分钟", "1 人　在交通事故中离去"),
    ("3–4 分钟", "火灾从冒烟到轰燃，逃生窗口极短"),
    ("≈100%", "狂犬病发病后致死率，几乎无药可救"),
]
hy = 1.95
for big, small in hooks:
    box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.7), Inches(hy), Inches(5.9), Inches(1.0))
    box.fill.solid(); box.fill.fore_color.rgb = PAPER2; box.line.color.rgb = RGBColor(0xD4,0xCC,0xBA); box.line.width=Pt(1)
    box.text_frame.word_wrap=True; box.text_frame.margin_left=Inches(0.2); box.text_frame.margin_top=Inches(0.08)
    box.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=box.text_frame.paragraphs[0]; p.alignment=PP_ALIGN.LEFT
    r=p.add_run(); r.text=big+"   "; r.font.size=Pt(22); r.font.bold=True; r.font.color.rgb=CINN; set_cjk(r,FONT_HI)
    r2=p.add_run(); r2.text=small; r2.font.size=Pt(12); r2.font.color.rgb=INK3; set_cjk(r2,FONT)
    hy += 1.12
# 结论条
cb = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(6.2), Inches(11.9), Inches(0.7))
cb.fill.solid(); cb.fill.fore_color.rgb = RGBColor(0x2F,0x6B,0x5A); cb.line.fill.background()
cb.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE; cb.text_frame.margin_left=Inches(0.25)
p=cb.text_frame.paragraphs[0]; r=p.add_run(); r.text="结论：风险无处不在。敬畏它，才能管理它；管理它，才能守护所爱。"
r.font.size=Pt(14); r.font.bold=True; r.font.color.rgb=WHITE; set_cjk(r,FONT_HI)

# ============================================================
# 第 3 页 · 风险六大类
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s); seal(s); footer(s)
section_tag(s, "02", "风险，无处不在", "从厨房里的猫抓狗咬，到旷野上的雷电山洪——都在每一个“应该不会吧”里")
cats = [
    ("🏠","生活日常","猫狗咬·狂犬病·跌倒·烫伤·燃气"),
    ("🌊","水域溺水","野泳·洪涝·不明水域·儿童戏水"),
    ("🚗","交通出行","车祸·航空·电梯·骑行·疲劳驾驶"),
    ("🔥","自然灾害","火灾·雷击·地震·台风·高温"),
    ("⛰️","户外运动","中暑·失温·坠落·野泳·迷路"),
    ("👥","社会人身","诈骗·踩踏·坠物·暴力·公共安全"),
]
gx, gy = 0.7, 1.85
cw, ch = 3.95, 1.55
for i,(ic,nm,desc) in enumerate(cats):
    r_, c_ = divmod(i,3)
    x = gx + c_*4.08
    y = gy + r_*1.72
    card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(cw), Inches(ch))
    card.fill.solid(); card.fill.fore_color.rgb = PAPER2
    card.line.color.rgb = RGBColor(0xD4,0xCC,0xBA); card.line.width=Pt(1)
    card.text_frame.word_wrap=True; card.text_frame.margin_left=Inches(0.2); card.text_frame.margin_top=Inches(0.15)
    card.text_frame.vertical_anchor=MSO_ANCHOR.TOP
    p=card.text_frame.paragraphs[0]; r=p.add_run(); r.text=ic+"  "+nm
    r.font.size=Pt(17); r.font.bold=True; r.font.color.rgb=CINN; set_cjk(r,FONT_HI)
    p2=card.text_frame.add_paragraph(); r2=p2.add_run(); r2.text=desc
    r2.font.size=Pt(11.5); r2.font.color.rgb=INK3; set_cjk(r2,FONT)
# 底部注
txt(s, 0.7, 6.45, 11.9, 0.5, "每一类都含：它是什么 → 高发人群 → 发生过程 → 概率锚定 → 黄金救援 → 自救口诀。",
    size=12.5, color=INK3, anchor=MSO_ANCHOR.MIDDLE)

# ============================================================
# 第 4 页 · 风险警示① 意外身故率（折线图）
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s); seal(s); footer(s)
section_tag(s, "03", "风险警示 ①｜意外身故率随年龄攀升", "数据：《中国保险业意外伤害经验发生率表（2021）》CA1 · 男性每 10 万人年")
# 折线图
cd = CategoryChartData()
cd.categories = ['20','30','40','45','50','60','70','80']
cd.add_series('男性意外身故率', (19.5,24.2,35.7,46.4,57.0,90.6,158.2,299.4))
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.7), Inches(1.8), Inches(7.6), Inches(4.9), cd)
ch = gf.chart
ch.has_legend=False
ch.has_title=True; ch.chart_title.text_frame.text="男性意外身故率（每 10 万人年）"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size=Pt(13)
ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb=INK
set_cjk(ch.chart_title.text_frame.paragraphs[0].runs[0],FONT_HI)
ch.font.size=Pt(11); ch.font.color.rgb=INK3; set_cjk_font(ch.font,FONT)
pl=ch.plots[0]; pl.has_data_labels=True
pl.data_labels.number_format='0.0'; pl.data_labels.number_format_is_linked=False
pl.data_labels.font.size=Pt(9); pl.data_labels.font.color.rgb=CINN; set_cjk_font(pl.data_labels.font,FONT)
ser=pl.series[0]
ser.format.line.color.rgb=CINN; ser.format.line.width=Pt(2.5)
ser.marker.style=2; ser.marker.size=8
ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb=CINN
ser.marker.format.line.color.rgb=PAPER; ser.marker.format.line.width=Pt(1)
ch.value_axis.has_major_gridlines=True; ch.value_axis.major_gridlines.format.line.color.rgb=RGBColor(0xD4,0xCC,0xBA)
ch.value_axis.tick_labels.font.size=Pt(9); ch.value_axis.has_title=True
ch.value_axis.axis_title.text_frame.text="每 10 万人年"; ch.value_axis.axis_title.text_frame.paragraphs[0].runs[0].font.size=Pt(10)
ch.category_axis.tick_labels.font.size=Pt(10); ch.category_axis.axis_title.text_frame.text="年龄"
ch.category_axis.axis_title.text_frame.paragraphs[0].runs[0].font.size=Pt(10)
# 右侧注解
txt(s, 8.6, 1.95, 4.0, 0.5, "看这条曲线", size=18, color=CINN, bold=True, font=FONT_HI)
rich(s, 8.6, 2.55, 4.0, 3.0, [
    [("45 岁男性：", 14, INK, True, FONT_HI, False),("≈ 46 / 10 万", 14, CINN, True, FONT_HI, False)],
    [("80 岁男性：", 14, INK, True, FONT_HI, False),("≈ 300 / 10 万", 14, CINN, True, FONT_HI, False)],
    [("60 岁后翻倍攀升，风险随年龄累积。", 13, INK3, False, FONT, False)],
    [("", 6, INK3, False, FONT, False)],
    [("越早规划，同样的保费用在更长的保障期上，", 13, INK, False, FONT, False)],
    [("杠杆最高。", 13, INK, False, FONT, False)],
], line_spacing=1.3)
# 底部洞见条
ib = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(6.25), Inches(11.9), Inches(0.62))
ib.fill.solid(); ib.fill.fore_color.rgb=PAPER2; ib.line.color.rgb=CINN; ib.line.width=Pt(1.2)
ib.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE; ib.text_frame.margin_left=Inches(0.25)
p=ib.text_frame.paragraphs[0]; r=p.add_run(); r.text="洞见：风险不会因为你“没想到”就绕开你。承认它，才有资格管理它。"
r.font.size=Pt(13.5); r.font.bold=True; r.font.color.rgb=INK; set_cjk(r,FONT_HI)

# ============================================================
# 第 5 页 · 风险警示② 疾病死因（饼图）
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s); seal(s); footer(s)
section_tag(s, "04", "风险警示 ②｜疾病，是更大概率的威胁", "数据：国家卫健委 / 国家心血管病中心 · 占全部死亡构成")
cd = CategoryChartData()
cd.categories = ['心脑血管','恶性肿瘤','慢性呼吸','损伤与中毒','内分泌代谢','其他']
cd.add_series('占比', (46.6,25.5,10.0,5.0,3.4,9.5))
gf = s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(0.7), Inches(1.8), Inches(6.6), Inches(4.9), cd)
ch = gf.chart
ch.has_title=True; ch.chart_title.text_frame.text="全部死亡原因构成（%）"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size=Pt(13)
ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb=INK; set_cjk(ch.chart_title.text_frame.paragraphs[0].runs[0],FONT_HI)
ch.has_legend=True; ch.legend.position=XL_LEGEND_POSITION.RIGHT; ch.legend.include_in_layout=False
ch.legend.font.size=Pt(10); ch.legend.font.color.rgb=INK3; set_cjk_font(ch.legend.font,FONT)
ch.font.size=Pt(10); ch.font.color.rgb=INK3
pl=ch.plots[0]; pl.has_data_labels=True
pl.data_labels.show_percentage=True; pl.data_labels.number_format='0.0%'; pl.data_labels.number_format_is_linked=False
pl.data_labels.font.size=Pt(10); pl.data_labels.font.bold=True; pl.data_labels.font.color.rgb=WHITE; set_cjk_font(pl.data_labels.font,FONT)
pal=[CINN, AMBER, TEAL, RGBColor(0x8A,0x6D,0x3B), RGBColor(0x6B,0x9A,0x8E), INK3]
for i,pt in enumerate(ch.series[0].points):
    pt.format.fill.solid(); pt.format.fill.fore_color.rgb=pal[i]
# 右侧
txt(s, 7.6, 1.95, 5.0, 0.5, "比意外更常见的，是病", size=18, color=CINN, bold=True, font=FONT_HI)
rich(s, 7.6, 2.55, 5.0, 3.2, [
    [("心脑血管 + 恶性肿瘤", 14, INK, True, FONT_HI, False)],
    [("合计占死亡 72%。", 13, INK3, False, FONT, False)],
    [("", 6, INK3, False, FONT, False)],
    [("45 岁男性，28 病重疾经验发生率", 13.5, INK, False, FONT, False)],
    [("≈ 3.78‰ / 年（约 0.38%）。", 13.5, CINN, True, FONT_HI, False)],
    [("一旦罹患，治疗 + 康复 + 收入中断，", 13, INK3, False, FONT, False)],
    [("花费远超十几年保费。", 13, INK3, False, FONT, False)],
], line_spacing=1.3)
ib = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(6.25), Inches(11.9), Inches(0.62))
ib.fill.solid(); ib.fill.fore_color.rgb=PAPER2; ib.line.color.rgb=CINN; ib.line.width=Pt(1.2)
ib.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE; ib.text_frame.margin_left=Inches(0.25)
p=ib.text_frame.paragraphs[0]; r=p.add_run(); r.text="洞见：比起“万一”，更该防的是“大概率”——重疾与慢病，才是家庭财务的头号威胁。"
r.font.size=Pt(13.5); r.font.bold=True; r.font.color.rgb=INK; set_cjk(r,FONT_HI)

# ============================================================
# 第 6 页 · 案例 45 岁男性风险敞口（柱状图）
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s); seal(s); footer(s)
section_tag(s, "05", "案例｜45 岁男性的风险敞口", "假设：45 岁 · 男性 · 年收入 10 万 · 有房贷 / 子女在读 / 双方父母需赡养")
cd = CategoryChartData()
cd.categories = ['房贷余额','子女教育','父母赡养','家庭10年开支']
cd.add_series('责任(万元)', (60,30,20,80))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.7), Inches(1.8), Inches(7.0), Inches(4.9), cd)
ch = gf.chart
ch.has_legend=False
ch.has_title=True; ch.chart_title.text_frame.text="家庭责任构成（万元）"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size=Pt(13); ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb=INK; set_cjk(ch.chart_title.text_frame.paragraphs[0].runs[0],FONT_HI)
ch.font.size=Pt(11); ch.font.color.rgb=INK3; set_cjk_font(ch.font,FONT)
pl=ch.plots[0]; pl.has_data_labels=True; pl.data_labels.number_format='0'; pl.data_labels.number_format_is_linked=False
pl.data_labels.font.size=Pt(11); pl.data_labels.font.bold=True; pl.data_labels.font.color.rgb=INK; set_cjk_font(pl.data_labels.font,FONT)
pl.data_labels.position=XL_LABEL_POSITION.OUTSIDE_END
ser=pl.series[0]; ser.format.fill.solid(); ser.format.fill.fore_color.rgb=CINN
ch.value_axis.has_major_gridlines=True; ch.value_axis.major_gridlines.format.line.color.rgb=RGBColor(0xD4,0xCC,0xBA)
ch.value_axis.tick_labels.font.size=Pt(9); ch.value_axis.has_title=False
ch.category_axis.tick_labels.font.size=Pt(10)
# 右侧 缺口强调
box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.0), Inches(1.95), Inches(4.6), Inches(2.0))
box.fill.solid(); box.fill.fore_color.rgb=CINN; box.line.fill.background()
box.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE; box.text_frame.margin_left=Inches(0.25)
p=box.text_frame.paragraphs[0]; p.alignment=PP_ALIGN.CENTER
r=p.add_run(); r.text="寿险保障缺口 ≈ 160 万元"; r.font.size=Pt(20); r.font.bold=True; r.font.color.rgb=WHITE; set_cjk(r,FONT_HI)
p2=box.text_frame.add_paragraph(); p2.alignment=PP_ALIGN.CENTER
r2=p2.add_run(); r2.text="(责任 190 万 − 已有 30 万)"; r2.font.size=Pt(12); r2.font.color.rgb=PAPER; set_cjk(r2,FONT)
# 假设清单
rich(s, 8.0, 4.2, 4.6, 2.4, [
    [("责任小计：", 12.5, INK, True, FONT_HI, False),("房贷 60 + 子女 30 + 父母 20 + 10 年开支 80 = 190 万", 12.5, INK3, False, FONT, False)],
    [("减已有储蓄 / 保单：", 12.5, INK, True, FONT_HI, False),("30 万", 12.5, INK3, False, FONT, False)],
    [("这就是“风险敞口”——", 12.5, CINN, True, FONT_HI, False)],
    [("万一发生，家庭要自己扛的数字。", 12.5, CINN, True, FONT_HI, False)],
], line_spacing=1.25)
ib = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(6.25), Inches(11.9), Inches(0.62))
ib.fill.solid(); ib.fill.fore_color.rgb=PAPER2; ib.line.color.rgb=CINN; ib.line.width=Pt(1.2)
ib.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE; ib.text_frame.margin_left=Inches(0.25)
p=ib.text_frame.paragraphs[0]; r=p.add_run(); r.text="注：缺口按“保险需求计算器”逻辑测算，数字为示意假设，实际以家庭情况为准。"
r.font.size=Pt(12.5); r.font.color.rgb=INK3; set_cjk(r,FONT)

# ============================================================
# 第 7 页 · 四类保障建议（表格）
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s); seal(s); footer(s)
section_tag(s, "06", "怎么补｜四类保障建议", "对象：45 岁男性 · 年收入 10 万 · 寿险缺口约 160 万")
rows = [
    ("险种","建议保额","解决什么","示意年缴"),
    ("定期寿险","160 万（保至 60–65 岁）","身故 / 全残，替你继续养家还贷","约 4,000–5,000 元"),
    ("重疾险","50 万（保至 70 岁 / 终身）","确诊即赔，补治疗+康复+收入中断","约 10,000–13,000 元"),
    ("意外险","100 万","高杠杆，覆盖意外身故 / 伤残","约 300–500 元"),
    ("百万医疗","数百万（年报销型）","大额医疗费报销，防因病致贫","约 1,000–1,500 元"),
]
tbl = s.shapes.add_table(len(rows), 4, Inches(0.7), Inches(1.85), Inches(11.9), Inches(3.6)).table
tbl.columns[0].width=Inches(2.0); tbl.columns[1].width=Inches(3.4); tbl.columns[2].width=Inches(4.3); tbl.columns[3].width=Inches(2.2)
for ri, row in enumerate(rows):
    for ci, val in enumerate(row):
        cell = tbl.cell(ri, ci)
        cell.margin_left=Inches(0.12); cell.margin_right=Inches(0.08); cell.margin_top=Inches(0.04); cell.margin_bottom=Inches(0.04)
        cell.vertical_anchor=MSO_ANCHOR.MIDDLE
        tf=cell.text_frame; tf.word_wrap=True; p=tf.paragraphs[0]
        r=p.add_run(); r.text=val; r.font.size=Pt(12.5 if ri>0 else 13)
        if ri==0:
            cell.fill.solid(); cell.fill.fore_color.rgb=CINN
            r.font.color.rgb=WHITE; r.font.bold=True; set_cjk(r,FONT_HI)
        else:
            cell.fill.solid(); cell.fill.fore_color.rgb= PAPER2 if ri%2 else PAPER
            r.font.color.rgb= INK if ci==0 else INK3
            r.font.bold = (ci==0); set_cjk(r, FONT if ci else FONT_HI)
# 预算条
bb = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(5.7), Inches(11.9), Inches(1.05))
bb.fill.solid(); bb.fill.fore_color.rgb=RGBColor(0x2F,0x6B,0x5A); bb.line.fill.background()
bb.text_frame.word_wrap=True; bb.text_frame.margin_left=Inches(0.25); bb.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE
p=bb.text_frame.paragraphs[0]
r=p.add_run(); r.text="保费参考线：年缴 ≈ 收入的 3%–8%（10 万年收入即 3,000–8,000 元）。"
r.font.size=Pt(13.5); r.font.bold=True; r.font.color.rgb=WHITE; set_cjk(r,FONT_HI)
p2=bb.text_frame.add_paragraph()
r2=p2.add_run(); r2.text="45 岁起步的实际组合约 1.5–2 万 / 年（占收入 15%–20%）——这正是“晚买”的代价。"
r2.font.size=Pt(12.5); r2.font.color.rgb=PAPER; set_cjk(r2,FONT)

# ============================================================
# 第 8 页 · 早日买（年龄-保费柱状图）
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s); seal(s); footer(s)
section_tag(s, "07", "核心论点｜早日买，省的是钱更是门槛", "同 50 万重疾保额 · 年缴保费随投保年龄变化（行业典型费率，示意）")
cd = CategoryChartData()
cd.categories = ['30 岁','40 岁','45 岁','50 岁','55 岁']
cd.add_series('年缴保费(元)', (5000,8500,12000,17000,24000))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.7), Inches(1.8), Inches(7.6), Inches(4.9), cd)
ch = gf.chart
ch.has_legend=False
ch.has_title=True; ch.chart_title.text_frame.text="同 50 万重疾 · 年缴保费（元，示意）"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size=Pt(13); ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb=INK; set_cjk(ch.chart_title.text_frame.paragraphs[0].runs[0],FONT_HI)
ch.font.size=Pt(11); ch.font.color.rgb=INK3; set_cjk_font(ch.font,FONT)
pl=ch.plots[0]; pl.has_data_labels=True; pl.data_labels.number_format='#,##0'; pl.data_labels.number_format_is_linked=False
pl.data_labels.font.size=Pt(11); pl.data_labels.font.bold=True; pl.data_labels.font.color.rgb=INK; set_cjk_font(pl.data_labels.font,FONT)
pl.data_labels.position=XL_LABEL_POSITION.OUTSIDE_END
ser=pl.series[0]; ser.format.fill.solid(); ser.format.fill.fore_color.rgb=CINN
ch.value_axis.has_major_gridlines=True; ch.value_axis.major_gridlines.format.line.color.rgb=RGBColor(0xD4,0xCC,0xBA)
ch.value_axis.tick_labels.font.size=Pt(9); ch.value_axis.has_title=False
ch.category_axis.tick_labels.font.size=Pt(10.5)
# 右侧注解
txt(s, 8.6, 1.95, 4.0, 0.5, "两笔账", size=18, color=CINN, bold=True, font=FONT_HI)
rich(s, 8.6, 2.55, 4.0, 3.2, [
    [("45 岁买，比 30 岁贵", 14, INK, True, FONT_HI, False),("约 2.4 倍", 14, CINN, True, FONT_HI, False)],
    [("55 岁买，可能加费甚至拒保——", 13.5, INK3, False, FONT, False)],
    [("不是钱的问题，是资格的问题。", 13.5, CINN, True, FONT_HI, False)],
    [("", 6, INK3, False, FONT, False)],
    [("保险 = 年轻时用低成本，", 13, INK, False, FONT, False)],
    [("锁定终身保障资格。", 13, INK, False, FONT, False)],
], line_spacing=1.3)
ib = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(6.25), Inches(11.9), Inches(0.62))
ib.fill.solid(); ib.fill.fore_color.rgb=PAPER2; ib.line.color.rgb=CINN; ib.line.width=Pt(1.2)
ib.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE; ib.text_frame.margin_left=Inches(0.25)
p=ib.text_frame.paragraphs[0]; r=p.add_run(); r.text="洞见：今天买，是为明天的自己留一张“入场券”。拖一年，就贵一截、险一分。"
r.font.size=Pt(13.5); r.font.bold=True; r.font.color.rgb=INK; set_cjk(r,FONT_HI)

# ============================================================
# 第 9 页 · 保险中心 工具
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s); seal(s); footer(s)
section_tag(s, "08", "保险中心｜把模糊变可度量", "风险地图网站的“保险中心”，三件套帮你从“感觉”到“算清”")
tools = [
    ("🧮","保险需求计算器","输入年龄 / 收入 / 房贷 / 家庭结构，精算逻辑算保障缺口，给出寿险·重疾·意外·医疗建议保额。"),
    ("📋","家庭风险审计","五维度 25 项逐项勾选，红黄绿灯评级 + 总分 + 最该补的三件事。"),
    ("🗂️","个人风险档案","读取全站模块成绩，生成你的专属风险画像与完整度。"),
]
gx=0.7; gy=1.95; cw=3.93; chh=3.2
for i,(ic,nm,desc) in enumerate(tools):
    x=gx+i*4.08
    card=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(gy), Inches(cw), Inches(chh))
    card.fill.solid(); card.fill.fore_color.rgb=PAPER2
    card.line.color.rgb=RGBColor(0xD4,0xCC,0xBA); card.line.width=Pt(1)
    card.text_frame.word_wrap=True; card.text_frame.margin_left=Inches(0.22); card.text_frame.margin_top=Inches(0.25)
    card.text_frame.vertical_anchor=MSO_ANCHOR.TOP
    p=card.text_frame.paragraphs[0]; r=p.add_run(); r.text=ic+"  "+nm
    r.font.size=Pt(17); r.font.bold=True; r.font.color.rgb=TEAL; set_cjk(r,FONT_HI)
    p2=card.text_frame.add_paragraph(); r2=p2.add_run(); r2.text=desc
    r2.font.size=Pt(12.5); r2.font.color.rgb=INK3; set_cjk(r2,FONT)
# CTA
cb = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(5.5), Inches(11.9), Inches(0.95))
cb.fill.solid(); cb.fill.fore_color.rgb=CINN; cb.line.fill.background()
cb.text_frame.word_wrap=True; cb.text_frame.margin_left=Inches(0.25); cb.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE
p=cb.text_frame.paragraphs[0]; r=p.add_run(); r.text="号召：今天下班前，花 10 分钟，算一次自己的保障缺口。"
r.font.size=Pt(15); r.font.bold=True; r.font.color.rgb=WHITE; set_cjk(r,FONT_HI)
# 网址条
txt(s, 0.7, 6.55, 11.9, 0.4, "风险地图（在线版）：a705eb18481845a0ac0aea7c2db651fb.gz2.agentos-app.net",
    size=12, color=INK3, anchor=MSO_ANCHOR.MIDDLE)

# ============================================================
# 第 10 页 · 结尾号召
# ============================================================
s = prs.slides.add_slide(BLANK); bg(s)
bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(0.28), Inches(7.5))
bar.fill.solid(); bar.fill.fore_color.rgb=CINN; bar.line.fill.background()
seal(s, x=6.05, y=0.6, size=0.95, char="安")
txt(s, 0, 1.85, 13.333, 0.8, "三步走", size=40, color=INK, bold=True, align=PP_ALIGN.CENTER, font=FONT_HI)
txt(s, 0, 2.75, 13.333, 0.5, "看懂风险　→　算清缺口　→　及早配置", size=18, color=AMBER,
    align=PP_ALIGN.CENTER, bold=True)
# 三步骤
steps=[("① 看懂","风险不玄学，数据看得见。"),("② 算清","缺口有公式，保障有依据。"),("③ 及早","今天买，是给未来的自己留余地。")]
sx=1.4
for i,(t_,d_) in enumerate(steps):
    x=sx+i*3.85
    card=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(3.6), Inches(3.4), Inches(1.7))
    card.fill.solid(); card.fill.fore_color.rgb=PAPER2; card.line.color.rgb=RGBColor(0xD4,0xCC,0xBA); card.line.width=Pt(1)
    card.text_frame.word_wrap=True; card.text_frame.margin_left=Inches(0.2); card.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=card.text_frame.paragraphs[0]; p.alignment=PP_ALIGN.CENTER
    r=p.add_run(); r.text=t_; r.font.size=Pt(20); r.font.bold=True; r.font.color.rgb=CINN; set_cjk(r,FONT_HI)
    p2=card.text_frame.add_paragraph(); p2.alignment=PP_ALIGN.CENTER
    r2=p2.add_run(); r2.text=d_; r2.font.size=Pt(13); r2.font.color.rgb=INK3; set_cjk(r2,FONT)
# 诗句 + 落款
txt(s, 0, 5.7, 13.333, 0.5, "行到水穷处，坐看云起时", size=17, color=AMBER, align=PP_ALIGN.CENTER, italic=True, font=FONT)
txt(s, 0, 6.25, 13.333, 0.4, "生活安好 · 出行安好 · 岁月静好", size=12, color=INK3, align=PP_ALIGN.CENTER)
txt(s, 0, 6.85, 13.333, 0.4, "风险地图 · 总精算师早会分享", size=12, color=INK3, align=PP_ALIGN.CENTER)

# ---------- 保存 ----------
out = r"C:\Users\liule\WorkBuddy\2026-08-10-12-51-52\risk-map\早会分享-敬畏风险守护所爱.pptx"
prs.save(out)
print("SAVED:", out, "slides:", len(prs.slides._sldIdLst))
