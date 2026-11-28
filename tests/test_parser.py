# -*- coding: utf-8 -*-
"""验收对应工单三条标准 + 关键分支回归。运行：pytest tests/ -v"""
import json
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))

import pptx_parser  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.util import Inches  # noqa: E402

SAMPLES = ROOT / "samples"
SNAPS = ROOT / "snapshots"


def _build_samples_once():
    for name in ("sample_onboarding.pptx", "sample_no_title.pptx"):
        if not (SAMPLES / name).exists():
            subprocess.run([sys.executable, str(SAMPLES / "make_samples.py")], check=True)


def _blocks(result):
    return result["blocks"]


class TestAC1PageNumber:
    """AC1：样例中每个 block 的 page 等于所在幻灯片序号（测试）"""

    def test_every_block_page_matches_slide_index(self):
        _build_samples_once()
        for name in ("sample_onboarding.pptx", "sample_no_title.pptx"):
            res = pptx_parser.parse_pptx(SAMPLES / name, include_notes=True)
            # 按 heading 切段重建「幻灯片边界」：每个 heading 开启新页
            seen_order = [b["page"] for b in _blocks(res)]
            assert seen_order == sorted(seen_order), name
            # 结构式核验：页 k 的 block 数 >0 且 page 恰为 1..slides
            pages = set(seen_order)
            assert pages == set(range(1, res["slides"] + 1)), name
            headings = [b for b in _blocks(res) if b["type"] == "heading"]
            assert [h["page"] for h in headings] == list(range(1, res["slides"] + 1)), name


class TestAC2IncludeNotes:
    """AC2：include_notes 开关打开前后输出不同，备注块带 meta.source=notes（测试）"""

    def test_outputs_differ_and_notes_tagged(self):
        _build_samples_once()
        for name in ("sample_onboarding.pptx", "sample_no_title.pptx"):
            off = pptx_parser.parse_pptx(SAMPLES / name, include_notes=False)
            on = pptx_parser.parse_pptx(SAMPLES / name, include_notes=True)
            assert off["blocks"] != on["blocks"], name
            notes_blocks = [
                b for b in on["blocks"] if b.get("meta", {}).get("source") == "notes"
            ]
            assert notes_blocks, name
            assert all(b["type"] == "paragraph" for b in notes_blocks), name
            # 关开关时不存在任何 notes 源 block
            assert not [
                b for b in off["blocks"] if b.get("meta", {}).get("source") == "notes"
            ], name


class TestAC3NoTitleFallback:
    """AC3：无标题页的 heading 为「第 N 页」（测试）"""

    def test_no_title_slides_fallback_heading(self):
        _build_samples_once()
        res = pptx_parser.parse_pptx(SAMPLES / "sample_no_title.pptx")
        headings = {b["page"]: b["text"] for b in _blocks(res) if b["type"] == "heading"}
        assert headings[1] == "第 1 页"
        assert headings[2] == "第 2 页"


class TestCoreBehavior:
    """核心分支回归：heading/table/阅读顺序/备注位置"""

    def setup_method(self):
        _build_samples_once()
        self.res = pptx_parser.parse_pptx(SAMPLES / "sample_onboarding.pptx")

    def test_heading_level1_and_title_text(self):
        h1 = _blocks(self.res)[0]
        assert h1 == {"type": "heading", "level": 1, "text": "星桥会员空间使用指南", "page": 1}

    def test_reading_order_on_page2(self):
        # XML 里第二步先加、第一步后加；解析必须按视觉顺序 第一步→第二步→第三步
        page2_paras = [b["text"] for b in _blocks(self.res) if b["page"] == 2 and b["type"] == "paragraph"]
        assert page2_paras == [
            "第一步：登录会员工作台",
            "第二步：在商机池里认领线索",
            "第三步：提交对接记录并等待复核",
        ]

    def test_table_block_on_page3(self):
        tables = [b for b in _blocks(self.res) if b["type"] == "table"]
        assert len(tables) == 1
        assert tables[0]["page"] == 3
        assert tables[0]["rows"] == [
            ["时段", "开放服务", "值班角色"],
            ["工作日 9:00-18:00", "资源对接 / 咨询", "客户经理"],
        ]

    def test_notes_excluded_by_default(self):
        assert not [b for b in _blocks(self.res) if b.get("meta", {}).get("source") == "notes"]

    def test_same_band_left_to_right(self):
        res = pptx_parser.parse_pptx(SAMPLES / "sample_no_title.pptx")
        page2_paras = [b["text"] for b in _blocks(res) if b["page"] == 2 and b["type"] == "paragraph"]
        assert page2_paras == [
            "同一横向带内按左右排序：左侧框",
            "同一横向带内按左右排序：右侧框",
        ]


class TestSlidingGroupAcrossBandBoundary:
    """回归：两个框的 top 跨越带宽格点（228600 的整数倍）时仍须同组按左排。

    量化实现会把 top=200000 与 top=250000 拆进相邻两行导致顺序错误；
    滑动分组（差值判定）正确归同组。
    """

    def test_grouping_survides_band_boundary(self):
        from pptx import Presentation
        from pptx.util import Emu

        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        r = slide.shapes.add_textbox(Emu(5000000), Emu(250000), Emu(3000000), Emu(300000))
        r.text_frame.text = "右侧框（top 较大）"
        l = slide.shapes.add_textbox(Emu(500000), Emu(200000), Emu(3000000), Emu(300000))
        l.text_frame.text = "左侧框（top 较小）"
        blocks = pptx_parser.parse_slide(slide, 1, include_notes=False)
        paras = [b["text"] for b in blocks if b["type"] == "paragraph"]
        assert paras == ["左侧框（top 较小）", "右侧框（top 较大）"]

    def test_far_apart_boxes_stay_separate_rows(self):
        from pptx import Presentation
        from pptx.util import Emu

        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        b2 = slide.shapes.add_textbox(Emu(500000), Emu(900000), Emu(3000000), Emu(300000))
        b2.text_frame.text = "下行框"
        b1 = slide.shapes.add_textbox(Emu(5000000), Emu(100000), Emu(3000000), Emu(300000))
        b1.text_frame.text = "上行右侧框"
        blocks = pptx_parser.parse_slide(slide, 1, include_notes=False)
        paras = [b["text"] for b in blocks if b["type"] == "paragraph"]
        assert paras == ["上行右侧框", "下行框"]


class TestSnapshots:
    """交付物要求：期望输出快照与实时解析结果一致"""

    def test_snapshots_match(self):
        _build_samples_once()
        cases = [
            ("sample_onboarding.pptx", True, "sample_onboarding.notes_on.json"),
            ("sample_onboarding.pptx", False, "sample_onboarding.notes_off.json"),
            ("sample_no_title.pptx", True, "sample_no_title.notes_on.json"),
            ("sample_no_title.pptx", False, "sample_no_title.notes_off.json"),
        ]
        for src, notes, snap in cases:
            actual = pptx_parser.parse_pptx(SAMPLES / src, include_notes=notes)
            expected = json.loads((SNAPS / snap).read_text(encoding="utf-8"))
            assert actual == expected, snap


class TestGoldenHandWritten:
    """独立期望值：逐块对照 samples/make_samples.py 手写的期望输出。

    TestSnapshots 是拿解析器自己的输出固化成快照，解析器错则快照同错、测试照绿；
    这一份是人工核过的字面期望，才能发现「实现和规格一起跑偏」。
    """

    def test_onboarding_notes_off_exact(self):
        _build_samples_once()
        assert pptx_parser.parse_pptx(SAMPLES / "sample_onboarding.pptx") == {
            "source": "sample_onboarding.pptx",
            "slides": 3,
            "include_notes": False,
            "blocks": [
                {"type": "heading", "level": 1, "text": "星桥会员空间使用指南", "page": 1},
                {"type": "paragraph", "text": "第一期 · 知识库入门", "page": 1,
                 "meta": {"source": "SUBTITLE (4)"}},
                {"type": "heading", "level": 1, "text": "三步完成资源对接", "page": 2},
                {"type": "paragraph", "text": "第一步：登录会员工作台", "page": 2,
                 "meta": {"source": "text_box"}},
                {"type": "paragraph", "text": "第二步：在商机池里认领线索", "page": 2,
                 "meta": {"source": "text_box"}},
                {"type": "paragraph", "text": "第三步：提交对接记录并等待复核", "page": 2,
                 "meta": {"source": "text_box"}},
                {"type": "heading", "level": 1, "text": "服务时段一览", "page": 3},
                {"type": "table", "rows": [["时段", "开放服务", "值班角色"],
                                          ["工作日 9:00-18:00", "资源对接 / 咨询", "客户经理"]],
                 "page": 3},
            ],
        }


def _blank_slide():
    prs = Presentation()
    return prs, prs.slides.add_slide(prs.slide_layouts[6])


def _texts(blocks):
    return [b["text"] for b in blocks if b["type"] == "paragraph"]


class TestGroupShapes:
    """组合形状：组内文本框不能丢，且顺序按幻灯片坐标而不是组内坐标"""

    def test_group_text_kept(self):
        prs, s = _blank_slide()
        a = s.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(2), Inches(0.6))
        a.text_frame.text = "组内A"
        b = s.shapes.add_textbox(Inches(3.0), Inches(1.0), Inches(2), Inches(0.6))
        b.text_frame.text = "组内B"
        s.shapes.add_group_shape([a, b])
        assert _texts(pptx_parser.parse_slide(s, 1, False)) == ["组内A", "组内B"]

    def test_nested_group_text_kept(self):
        prs, s = _blank_slide()
        a = s.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(2), Inches(0.6))
        a.text_frame.text = "内层A"
        b = s.shapes.add_textbox(Inches(3.0), Inches(1.0), Inches(2), Inches(0.6))
        b.text_frame.text = "内层B"
        inner = s.shapes.add_group_shape([a, b])
        c = s.shapes.add_textbox(Inches(0.5), Inches(3.0), Inches(2), Inches(0.6))
        c.text_frame.text = "外层C"
        s.shapes.add_group_shape([inner, c])
        assert set(_texts(pptx_parser.parse_slide(s, 1, False))) == {"内层A", "内层B", "外层C"}

    def test_scaled_offset_group_uses_slide_coords(self):
        """组被移位放大后，子形状坐标是组内坐标系，必须换算回幻灯片再排序。

        组内 A/B 原始 left=0.5/3.0；把组移到 5 英寸、拉成 2 倍后视觉位置是 5.0/10.0，
        页面 4 英寸处另有一个独立框。正确顺序：4 → 5 → 10；
        若直接用组内坐标（0.5/3.0）排序，独立框会被排到最后。
        """
        prs, s = _blank_slide()
        a = s.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(2), Inches(0.6))
        a.text_frame.text = "组内A"
        b = s.shapes.add_textbox(Inches(3.0), Inches(1.0), Inches(2), Inches(0.6))
        b.text_frame.text = "组内B"
        g = s.shapes.add_group_shape([a, b])

        xfrm = g._element.grpSpPr.xfrm
        xfrm.off.x, xfrm.off.y = int(Inches(5.0)), int(Inches(1.0))
        xfrm.ext.cx, xfrm.ext.cy = int(Inches(9.0)), int(Inches(0.6))

        mid = s.shapes.add_textbox(Inches(4.0), Inches(1.0), Inches(0.8), Inches(0.6))
        mid.text_frame.text = "中间独立框"
        assert _texts(pptx_parser.parse_slide(s, 1, False)) == ["中间独立框", "组内A", "组内B"]


class TestTableInReadingOrder:
    """表格必须落在页内阅读顺序里，不能恒排页末"""

    def test_table_between_text_boxes(self):
        prs, s = _blank_slide()
        top = s.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(6), Inches(0.6))
        top.text_frame.text = "表格上方说明"
        s.shapes.add_table(2, 2, Inches(0.5), Inches(2.5), Inches(6), Inches(1.2))
        bottom = s.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(6), Inches(0.6))
        bottom.text_frame.text = "表格下方备注"
        kinds = [b["type"] for b in pptx_parser.parse_slide(s, 1, False)]
        assert kinds == ["heading", "paragraph", "table", "paragraph"]

    def test_table_above_text(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = "混合版式"
        s.shapes.add_table(2, 2, Inches(0.5), Inches(1.5), Inches(6), Inches(1.2))
        s.shapes.add_textbox(Inches(0.5), Inches(3.2), Inches(6), Inches(0.6)).text_frame.text = "表下说明"
        kinds = [b["type"] for b in pptx_parser.parse_slide(s, 1, False)]
        assert kinds == ["heading", "table", "paragraph"]


class TestTextFidelity:
    """段落内软换行（Shift+Enter，<a:br/>）不能被吞掉"""

    def test_soft_line_break_kept(self):
        prs, s = _blank_slide()
        box = s.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(6), Inches(1.0))
        p = box.text_frame.paragraphs[0]
        p.text = "第一行"
        p.add_line_break()
        p.add_run().text = "第二行"
        assert _texts(pptx_parser.parse_slide(s, 1, False)) == ["第一行\n第二行"]

    def test_notes_paragraphs_split(self):
        prs, s = _blank_slide()
        s.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(4), Inches(0.6)).text_frame.text = "正文"
        ntf = s.notes_slide.notes_text_frame
        ntf.text = "备注第一段"
        ntf.add_paragraph().text = "备注第二段"
        notes = [b["text"] for b in pptx_parser.parse_slide(s, 1, True)
                 if b.get("meta", {}).get("source") == "notes"]
        assert notes == ["备注第一段", "备注第二段"]


class TestReadingOrderHardCases:
    """阅读序条：上下叠放不能被当成同一行；整栏高面板不能吞并整页"""

    def test_vertical_stack_not_merged_into_row(self):
        prs, s = _blank_slide()
        up = s.shapes.add_textbox(Inches(4.5), Inches(1.00), Inches(2), Inches(0.3))
        up.text_frame.text = "上一行右侧"
        lo = s.shapes.add_textbox(Inches(0.5), Inches(1.20), Inches(2), Inches(0.3))
        lo.text_frame.text = "下一行左侧"
        assert _texts(pptx_parser.parse_slide(s, 1, False)) == ["上一行右侧", "下一行左侧"]

    def test_tall_panel_does_not_swallow_page(self):
        prs, s = _blank_slide()
        s.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(6), Inches(5.0)).text_frame.text = "左侧高面板"
        for i, t in enumerate(["右行一", "右行二", "右行三"]):
            s.shapes.add_textbox(Inches(6.8), Inches(1.2 + i), Inches(2), Inches(0.4)).text_frame.text = t
        assert _texts(pptx_parser.parse_slide(s, 1, False)) == ["左侧高面板", "右行一", "右行二", "右行三"]
