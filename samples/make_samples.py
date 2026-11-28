# -*- coding: utf-8 -*-
"""生成 2 个虚构样例 PPTX（覆盖全部解析分支）。内容全虚构，无真实信息。

sample_onboarding.pptx：标题页+正文+表格+备注齐全 → 验证 heading/paragraph/table/notes
sample_no_title.pptx  ：无标题页（标题元素为空）+空白标题页 → 验证「第 N 页」兜底与阅读顺序
"""
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

HERE = Path(__file__).parent


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def make_onboarding():
    prs = Presentation()

    # 页1：标题+副标题（副标题是 BODY 内容元素 → paragraph）
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "星桥会员空间使用指南"
    s.placeholders[1].text = "第一期 · 知识库入门"
    add_notes(s, "本页对应培训第 1 节，预计 5 分钟。")

    # 页2：标题+两个文本框（故意 XML 顺序与视觉顺序相反，验证排序）
    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "三步完成资源对接"
    tb2 = s.shapes.add_textbox(Inches(4.2), Inches(2.0), Inches(4.5), Inches(1.5))
    tb2.text_frame.text = "第二步：在商机池里认领线索"
    tb1 = s.shapes.add_textbox(Inches(0.6), Inches(2.0), Inches(3.2), Inches(1.5))
    tb1.text_frame.text = "第一步：登录会员工作台"
    tb3 = s.shapes.add_textbox(Inches(0.6), Inches(4.1), Inches(8.0), Inches(1.2))
    tb3.text_frame.text = "第三步：提交对接记录并等待复核"
    add_notes(s, "演示账号 demo01 已在测试环境就绪。")

    # 页3：标题+表格
    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "服务时段一览"
    gfx = s.shapes.add_table(2, 3, Inches(0.8), Inches(2.2), Inches(8.0), Inches(1.5))
    table = gfx.table
    heads = ["时段", "开放服务", "值班角色"]
    vals = ["工作日 9:00-18:00", "资源对接 / 咨询", "客户经理"]
    for i, h in enumerate(heads):
        table.cell(0, i).text = h
    for i, v in enumerate(vals):
        table.cell(1, i).text = v

    path = HERE / "sample_onboarding.pptx"
    prs.save(path)
    return path


def make_no_title():
    prs = Presentation()

    # 页1：版式有标题元素但留空 → 「第 1 页」
    s = prs.slides.add_slide(prs.slide_layouts[5])
    body = s.shapes.add_textbox(Inches(0.8), Inches(2.2), Inches(7.0), Inches(1.0))
    body.text_frame.text = "本页面未设置标题，解析器应回退为页码标题。"

    # 页2：版式完全没有标题元素 → 「第 2 页」
    s = prs.slides.add_slide(prs.slide_layouts[6])
    a = s.shapes.add_textbox(Inches(5.0), Inches(1.0), Inches(3.0), Inches(0.8))
    a.text_frame.text = "同一横向带内按左右排序：右侧框"
    b = s.shapes.add_textbox(Inches(0.5), Inches(1.1), Inches(3.5), Inches(0.8))
    b.text_frame.text = "同一横向带内按左右排序：左侧框"
    add_notes(s, "无标题页用于自动目录兜底测试。")

    path = HERE / "sample_no_title.pptx"
    prs.save(path)
    return path


if __name__ == "__main__":
    for p in (make_onboarding(), make_no_title()):
        print("built:", p)
