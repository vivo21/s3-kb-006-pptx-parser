# -*- coding: utf-8 -*-
"""重新生成期望输出快照（样例变更后运行本脚本再跑测试）。"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "src"))
import pptx_parser  # noqa: E402

for name in ("sample_onboarding", "sample_no_title"):
    for notes in (True, False):
        out = pptx_parser.parse_pptx(ROOT / "samples" / f"{name}.pptx", include_notes=notes)
        tag = "on" if notes else "off"
        fn = ROOT / "snapshots" / f"{name}.notes_{tag}.json"
        fn.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
        print(fn.name, len(out["blocks"]), "blocks")
