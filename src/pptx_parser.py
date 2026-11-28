# -*- coding: utf-8 -*-
"""PPTX 解析器（S3-KB-006）。

逐页读取 PPTX，输出结构化 block 列表：
- heading   : 每页的标题元素 → level 1；无标题（缺标题元素或文本为空）时用「第 N 页」
- paragraph : 其余文本框按阅读顺序（上→下、左→右，同一横向带内再按左排）；
              include_notes=True 时演讲者备注也输出为 paragraph，meta.source=notes
- table     : 表格 → rows 二维文本矩阵
每个 block 带 page = 幻灯片序号（1 起）。图片中的文字不在本单范围，直接跳过。
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

# 标题类元素：TITLE / CENTER_TITLE 作为 heading，其余内容元素（BODY/OBJECT 等）走正文路径
_TITLE_PLACEHOLDERS = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)

# 阅读顺序排序的“横向带”高度（EMU）：垂直距离小于该值的文本框视为同一行，
# 按左→右排；跨带则按上→下排。0.25 英寸，容忍同一文本带的行高抖动。
_BAND_EMU = 228600


def _placeholder_kind(shape) -> str:
    """返回标题/内容元素类型名，普通文本框返回 'text_box'。"""
    if not shape.is_placeholder:
        return "text_box"
    try:
        return str(shape.placeholder_format.type)
    except (AttributeError, ValueError):
        return "unknown"


def _sorted_text_shapes(slide):
    """文本框（含非标题元素）按阅读顺序：滑动分组，组间按上→下，组内按左→右。

    组以当前最上的框为锚，top 与锚点差 < _BAND_EMU 的归入同组（滑动判定，
    不是把 top 量化到格点——量化会把跨格点的两个框错拆成两行）。
    """
    boxes = []
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        if shape.is_placeholder and shape.placeholder_format.type in _TITLE_PLACEHOLDERS:
            continue  # 标题单独走 heading
        top = int(shape.top or 0)
        left = int(shape.left or 0)
        boxes.append((top, left, shape))
    boxes.sort(key=lambda x: (x[0], x[1]))  # 先按 top，构造分组输入

    ordered = []
    i = 0
    while i < len(boxes):
        anchor_top = boxes[i][0]
        j = i
        while j < len(boxes) and boxes[j][0] - anchor_top < _BAND_EMU:
            j += 1
        group = boxes[i:j]
        group.sort(key=lambda x: (x[1], x[0]))  # 同组按左→右；left 相等保持 top 序（stable）
        ordered.extend(group)
        i = j
    return [b[2] for b in ordered]


def _paragraph_texts(text_frame) -> list[str]:
    """一个文本框内每个段落一段 paragraph，不做合并——保留原始分段结构。"""
    out = []
    for para in text_frame.paragraphs:
        text = "".join(run.text for run in para.runs) or para.text
        if text.strip():
            out.append(text.strip())
    return out


def parse_slide(slide, page: int, include_notes: bool) -> list[dict[str, Any]]:
    blocks: list[dict[str, Any]] = []

    # 1) heading：标题元素，缺失或为空 → 「第 N 页」
    heading_text = None
    for shape in slide.shapes:
        if shape.is_placeholder and shape.placeholder_format.type in _TITLE_PLACEHOLDERS:
            text = shape.text_frame.text.strip()
            if text:
                heading_text = text
            break
    if heading_text is None:
        heading_text = f"第 {page} 页"
    blocks.append({"type": "heading", "level": 1, "text": heading_text, "page": page})

    # 2) 正文：文本框与非标题元素按阅读顺序
    for shape in _sorted_text_shapes(slide):
        for text in _paragraph_texts(shape.text_frame):
            blocks.append({
                "type": "paragraph",
                "text": text,
                "page": page,
                "meta": {"source": _placeholder_kind(shape)},
            })

    # 3) 表格：按形状顺序输出（已含在 shapes 迭代序中）
    for shape in slide.shapes:
        if shape.has_table:
            rows = [[cell.text.strip() for cell in row.cells] for row in shape.table.rows]
            blocks.append({"type": "table", "rows": rows, "page": page})

    # 4) 备注：默认不收录；include_notes=True 时作为 paragraph，meta.source=notes
    if include_notes and slide.has_notes_slide:
        notes = slide.notes_slide.notes_text_frame.text.strip()
        if notes:
            blocks.append({
                "type": "paragraph",
                "text": notes,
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
        "slides": len(prs.slides._sldIdLst),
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
