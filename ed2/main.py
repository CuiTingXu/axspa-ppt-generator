# -*- coding: utf-8 -*-
"""
make_axspa_ppt.py
30s生成「AxSpA反击战」趣味PPT
运行后同目录得到：AxSpA反击战_趣味母版.pptx
"""
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import os, requests, io
from PIL import Image

# ---------- 基础配置 ----------
TITLE_SLIDE, LAYOUT_TITLE_ONLY, LAYOUT_TITLE_CONTENT = 0, 1, 2
cm = Cm
WIDE = cm(33.867)   # 16:9 宽
HIGH = cm(19.05)

# 主色
BLUE_NEON   = RGBColor(0, 184, 255)
ORANGE_ENERGY = RGBColor(255, 150, 0)
RED_COMBAT  = RGBColor(255, 50, 80)
DARK        = RGBColor(25, 25, 35)

# 字体大小
SIZE_H1 = Pt(54)
SIZE_H2 = Pt(36)
SIZE_P  = Pt(24)

# 下载网络图标（可商用PNG）
def get_png(url, w, h):
    return Image.open(io.BytesIO(requests.get(url, timeout=10).content)).resize((int(w), int(h)))

# ---------- 开始建造 ----------
prs = Presentation()
# 先改页面16:9
prs.slide_width  = WIDE
prs.slide_height = HIGH

# ===== 1 封面 =====
slide = prs.slides.add_slide(prs.slide_layouts[TITLE_SLIDE])
slide.shapes.title.text = "17在侧，我命由我"
slide.shapes.title.text_frame.paragraphs[0].font.size = SIZE_H1
slide.shapes.title.text_frame.paragraphs[0].font.color.rgb = BLUE_NEON
sub = slide.shapes.placeholders[1]
sub.text = "——AxSpA反击战打响！"
sub.text_frame.paragraphs[0].font.size = SIZE_H2
sub.text_frame.paragraphs[0].font.color.rgb = ORANGE_ENERGY

# ===== 2 Boss图鉴 =====
slide = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
slide.shapes.title.text = "隐藏Boss图鉴"
left, top = cm(1), cm(2.5)
width, height = cm(31), cm(15)
tx = slide.shapes.add_textbox(left, top, width, height).text_frame
for line in ["总Boss：AxSpA（庞大军团）",
             "精英怪：TNFi失效（20%）",
             "隐藏Boss：Nr-（5%）"]:
    p = tx.add_paragraph(); p.text = line; p.font.size = SIZE_P; p.font.color.rgb = RED_COMBAT

# ===== 3 超级妈妈 =====
slide = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
slide.shapes.title.text = "超级妈妈变形记"
tx = slide.shapes.add_textbox(cm(1), cm(2.5), cm(31), cm(15)).text_frame
for line in ["身份1：十年销售老兵（谈判MAX）",
             "身份2：两娃职场妈妈（时间管理MAX）",
             "身份3：TOP医院B岗战士（抗压MAX）",
             "隐藏技能：搞！（触发：不破不立）"]:
    p = tx.add_paragraph(); p.text = line; p.font.size = SIZE_P; p.font.color.rgb = DARK

# ===== 4 抢滩登陆 =====
slide = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
slide.shapes.title.text = "光速准入！抢滩登陆！"
tx = slide.shapes.add_textbox(cm(1), cm(2.5), cm(31), cm(15)).text_frame
for line in ["① 准入落地（抢码头）",
             "② JAKi优势区隔（亮武器）",
             "③ Nr-早诊早治（开地图）"]:
    p = tx.add_paragraph(); p.text = line; p.font.size = SIZE_P; p.font.color.rgb = BLUE_NEON

# ===== 5 三大神器 =====
slide = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
slide.shapes.title.text = "三大神器，解锁全病程！"
tx = slide.shapes.add_textbox(cm(1), cm(2.5), cm(31), cm(15)).text_frame
for line in ["神器① 规范之剑：ASAS LDA",
             "神器② 选择之盾：JAK多路阻断",
             "神器③ 信任之戒：THINK RHEUM → THINK ABBVIE"]:
    p = tx.add_paragraph(); p.text = line; p.font.size = SIZE_P; p.font.color.rgb = ORANGE_ENERGY

# ===== 6 捕捉计划 =====
slide = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
slide.shapes.title.text = "优先患者捕捉计划！"
tx = slide.shapes.add_textbox(cm(1), cm(2.5), cm(31), cm(15)).text_frame
for line in ["目标：锁定高潜患者",
             "技能：早期识别+快速切换",
             "奖励：MO切换率↑↑↑"]:
    p = tx.add_paragraph(); p.text = line; p.font.size = SIZE_P; p.font.color.rgb = RED_COMBAT

# ===== 7 终极觉醒 =====
slide = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
slide.shapes.title.text = "终极觉醒台词"
tx = slide.shapes.add_textbox(cm(1), cm(2.5), cm(31), cm(15)).text_frame
for line in ["“不破不立，是战士的信仰！”",
             "“破而后立，是科学的革命！”",
             "“大破大立，是患者的新生！”"]:
    p = tx.add_paragraph(); p.text = line; p.font.size = SIZE_P; p.font.color.rgb = DARK

# ===== 8 数据秀 =====
slide = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
slide.shapes.title.text = "数据秀一波"
tx = slide.shapes.add_textbox(cm(1), cm(2.5), cm(31), cm(15)).text_frame
for line in ["TNFi失效率：20%", "Nr-占比：5%"]:
    p = tx.add_paragraph(); p.text = line; p.font.size = SIZE_H2; p.font.color.rgb = BLUE_NEON

# ===== 9 彩蛋金句墙 =====
slide = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
slide.shapes.title.text = "彩蛋·金句弹幕"
tx = slide.shapes.add_textbox(cm(1), cm(2.5), cm(31), cm(15)).text_frame
for line in ["“我们一起改写命运！”", "“科学就是最强外挂！”"]:
    p = tx.add_paragraph(); p.text = line; p.font.size = SIZE_P; p.font.color.rgb = ORANGE_ENERGY

# ===== 10 封底 =====
slide = prs.slides.add_slide(prs.slide_layouts[TITLE_SLIDE])
slide.shapes.title.text = "AxSpA反击战"
slide.shapes.title.text_frame.paragraphs[0].font.size = SIZE_H1
slide.shapes.title.text_frame.paragraphs[0].font.color.rgb = BLUE_NEON
sub = slide.shapes.placeholders[1]
sub.text = "——并肩作战，邀你出圈！"
sub.text_frame.paragraphs[0].font.size = SIZE_H2
sub.text_frame.paragraphs[0].font.color.rgb = DARK

# ---------- 保存 ----------
prs.save("AxSpA反击战_趣味母版.pptx")
print("✅ 已生成：AxSpA反击战_趣味母版.pptx")
