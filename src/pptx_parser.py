# -*- coding: utf-8 -*-
"""PPTX 解析器（S3-KB-006）。

逐页读取 PPTX，输出结构化 block 列表：
- heading   : 每页的标题元素 → level 1；无标题（缺标题元素或文本为空）时用「第 N 页」
- paragraph : 其余文本框按阅读顺序（上→下、左→右，同一行内再按左排）；
              include_notes=True 时演讲者备注也输出为 paragraph，meta.source=notes
- table     : 表格 → rows 二维文本矩阵
每个 block 带 page = 幻灯片序号（1 起）。图片中的文字不在本单范围，直接跳过。
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Iterator

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

# 标题类元素：TITLE / CENTER_TITLE 作为 heading，其余内容元素（BODY/OBJECT 等）走正文路径
_TITLE_PLACEHOLDERS = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)

_NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}


def _iter_shapes(shapes) -> Iterator[Any]:
    """递归展开组合形状。

    slide.shapes 只给顶层，组合形状里的文本框拿不到——真实稿件大量用「图标+文字」成组，
    不递归就等于把这些文字整段丢掉。
    """
    for shape in shapes:
        if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(shape.shapes)
        else:
            yield shape


def _rect_in_slide(shape) -> tuple[int, int, int, int]:
    """返回形状在幻灯片坐标系下的 (top, left, bottom, right)，单位 EMU。

    组合形状的子形状坐标是组内坐标系（chOff/chExt），直接和页面上的框比大小会排出
    错误的阅读顺序，所以要沿祖先链把每个组的 off/ext 缩放叠回去。
    """
    left, top = int(shape.left or 0), int(shape.top or 0)
    width, height = int(shape.width or 0), int(shape.height or 0)
    el = shape._element
    while True:
        parent = el.getparent()
        if parent is None or parent.tag != f"{{{_NS['p']}}}grpSp":
            break
        xfrm = parent.find("p:grpSpPr/a:xfrm", _NS)
        if xfrm is None:
            break
        off = xfrm.find("a:off", _NS)
        ext = xfrm.find("a:ext", _NS)
        ch_off = xfrm.find("a:chOff", _NS)
        ch_ext = xfrm.find("a:chExt", _NS)
        if off is None or ext is None or ch_off is None or ch_ext is None:
            break
        gx, gy = int(off.get("x")), int(off.get("y"))
        gw, gh = int(ext.get("cx")), int(ext.get("cy"))
        cx, cy = int(ch_off.get("x")), int(ch_off.get("y"))
        cw, ch = int(ch_ext.get("cx")), int(ch_ext.get("cy"))
        sx = gw / cw if cw else 1.0
        sy = gh / ch if ch else 1.0
        left = gx + round((left - cx) * sx)
        top = gy + round((top - cy) * sy)
        width = round(width * sx)
        height = round(height * sy)
        el = parent
    return top, left, top + height, left + width


def _reading_order(items: list[tuple[int, int, int, int, Any]]) -> list[Any]:
    """把 (top, left, bottom, right, payload) 按阅读顺序排好，返回 payload 列表。

    先按 top 排，再滑动分组：与组首框的**垂直中心**相差不到较矮者高度的一半，
    才算同一行，行内按 left 排。

    为什么不用「top 差值 < 固定带高」：固定带会把上下叠放（top 差 0.2 英寸）误当
    同一行，把位置更低的框排到前面，正好违背「从上到下」。为什么不用「垂直重叠
    比例」：整栏面板（top 1in 到 6in）与页面上任何框都重叠，会把整页吞成一行。
    中心差 + 较矮者高度，既避开吞并，也随 top 单调（同高时 top 越靠后中心越靠后），
    因此一旦判定不同行就可以安全收束当前行。
    """
    ordered = sorted(items, key=lambda it: (it[0], it[1]))
    out: list[Any] = []
    i = 0
    while i < len(ordered):
        ref = ordered[i]
        ref_mid = (ref[0] + ref[2]) // 2
        ref_h = ref[2] - ref[0]
        row = [ref]
        j = i + 1
        while j < len(ordered):
            cand = ordered[j]
            cand_mid = (cand[0] + cand[2]) // 2
            cand_h = cand[2] - cand[0]
            if abs(cand_mid - ref_mid) * 2 < min(ref_h, cand_h):
                row.append(cand)
                j += 1
            else:
                break
        row.sort(key=lambda it: it[1])  # 同组按左→右；left 相等时保持 top 序（stable）
        out.extend(it[4] for it in row)
        i = j
    return out


def _placeholder_kind(shape) -> str:
    """返回标题/内容元素类型名，普通文本框返回 'text_box'。"""
    if not shape.is_placeholder:
        return "text_box"
    try:
        return str(shape.placeholder_format.type)
    except (AttributeError, ValueError):
        return "unknown"


def _paragraph_texts(text_frame) -> list[str]:
    """一个文本框内每个段落一段文本，保留段落内换行（<a:br/>）。

    用 para.text 而不是拼接 para.runs：软换行（Shift+Enter）不是 run，只见 runs 的
    实现会把「第一行⏎第二行」粘成「第一行第二行」，正文内容被改写。
    """
    out = []
    for para in text_frame.paragraphs:
        text = para.text.replace("\v", "\n").strip()
        if text:
            out.append(text)
    return out


def parse_slide(slide, page: int, include_notes: bool) -> list[dict[str, Any]]:
    blocks: list[dict[str, Any]] = []

    # 1) heading：标题元素，缺失或为空 → 「第 N 页」
    heading_text = None
    for shape in _iter_shapes(slide.shapes):
        if shape.is_placeholder and shape.placeholder_format.type in _TITLE_PLACEHOLDERS:
            text = shape.text_frame.text.strip() if shape.has_text_frame else ""
            if text:
                heading_text = text
            break
    if heading_text is None:
        heading_text = f"第 {page} 页"
    blocks.append({"type": "heading", "level": 1, "text": heading_text, "page": page})

    # 2) 正文与表格：同属一个阅读序流。表格曾经单独一轮遍历、恒排页末，
    #    导致「说明→表格→备注」这类版式的 block 顺序与视觉顺序不一致。
    items: list[tuple[int, int, int, int, Any]] = []
    for shape in _iter_shapes(slide.shapes):
        if shape.is_placeholder and shape.placeholder_format.type in _TITLE_PLACEHOLDERS:
            continue  # 标题单独走 heading
        top, left, bottom, right = _rect_in_slide(shape)
        if shape.has_table:
            items.append((top, left, bottom, right, ("table", shape)))
        elif shape.has_text_frame:
            # 同一框的多个段落共用一个矩形：排序稳定，段落内相对顺序不会被打乱
            for text in _paragraph_texts(shape.text_frame):
                items.append((top, left, bottom, right, ("paragraph", text, _placeholder_kind(shape))))

    for kind, *payload in _reading_order(items):
        if kind == "table":
            shape = payload[0]
            rows = [
                [cell.text.replace("\v", "\n").strip() for cell in row.cells]
                for row in shape.table.rows
            ]
            blocks.append({"type": "table", "rows": rows, "page": page})
        else:
            text, source = payload
            blocks.append({
                "type": "paragraph",
                "text": text,
                "page": page,
                "meta": {"source": source},
            })

    # 3) 备注：默认不收录；include_notes=True 时逐段作为 paragraph，meta.source=notes
    if include_notes and slide.has_notes_slide:
        for text in _paragraph_texts(slide.notes_slide.notes_text_frame):
            blocks.append({
                "type": "paragraph",
                "text": text,
                "page": page,
                "meta": {"source": "notes"},
            })

    return blocks


def parse_pptx(path: str | Path, include_notes: bool = False) -> dict[str, Any]:
    """解析整个演示文稿，返回 {"source": 文件名, "slides": 页数, "blocks": [...]}。"""
    prs = Presentation(str(path))
    blocks: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        blocks.extend(parse_slide(slide, idx, include_notes))
    return {
        "source": Path(path).name,
        "slides": len(prs.slides),
        "include_notes": include_notes,
        "blocks": blocks,
    }


def parse_to_json(path: str | Path, include_notes: bool = False, indent: int = 2) -> str:
    return json.dumps(parse_pptx(path, include_notes=include_notes), ensure_ascii=False, indent=indent)


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="解析 PPTX 为结构化 block JSON")
    ap.add_argument("pptx", help="PPTX 文件路径")
    ap.add_argument("--include-notes", action="store_true", help="收录演讲者备注")
    args = ap.parse_args()
    print(parse_to_json(args.pptx, include_notes=args.include_notes))
