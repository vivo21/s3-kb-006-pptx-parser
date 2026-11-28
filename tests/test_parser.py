# -*- coding: utf-8 -*-
"""验收对应工单三条标准 + 关键分支回归。运行：pytest tests/ -v"""
import json
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))

import pptx_parser  # noqa: E402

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
