# PPTX 解析器（S3-KB-006）

将 PPTX 演示文稿逐页解析为结构化 block 列表，供知识库与带出处问答模块消费。

## 解析规则

| 输入 | 输出 block |
|---|---|
| 标题占位符（TITLE / CENTER_TITLE） | `{"type":"heading","level":1,"text":...,"page":N}`；占位符缺失或为空 → 文本为「第 N 页」 |
| 文本框与非标题占位符 | `{"type":"paragraph","text":...,"page":N,"meta":{"source":...}}`，按阅读顺序：先上→下（0.25 英寸横向带），带内左→右 |
| 表格 | `{"type":"table","rows":[[..],..],"page":N}` |
| 演讲者备注 | 默认不收录；`include_notes=True` 时输出 paragraph，`meta.source="notes"` |
| 图片 | 不在本单范围（图片内文字不提取），直接跳过 |

`page` 恒等于所在幻灯片序号（1 起）。文本框内每个非空段落单独成一条 paragraph。

## 运行

要求：Python 3.11+（实测 3.13）、`python-pptx==1.0.2`。

```bash
pip install python-pptx
python src/pptx_parser.py samples/sample_onboarding.pptx --include-notes
```

命令行输出整份解析 JSON。库用法：

```python
from src.pptx_parser import parse_pptx
result = parse_pptx("samples/sample_onboarding.pptx", include_notes=True)
# result = {"source":..., "slides":N, "include_notes":bool, "blocks":[...]}
```

## 测试与样例

```bash
python samples/make_samples.py   # 重新生成 2 个虚构样例 PPTX
python make_snapshots.py         # 重新生成期望输出快照
python -m pytest tests/ -v       # 9 项测试
```

- `samples/sample_onboarding.pptx`：标题页/正文顺序（XML 序与视觉序相反，验证排序）/表格/备注齐全
- `samples/sample_no_title.pptx`：空标题占位符与无占位符版式 → 「第 N 页」兜底；同带左右排序
- `snapshots/`：两个样例在 `include_notes` 开/关下的期望输出快照（4 份），测试逐字段比对
- 测试直接覆盖三条验收标准（`TestAC1PageNumber` / `TestAC2IncludeNotes` / `TestAC3NoTitleFallback`）

实测结果：`9 passed in 0.49s`（Python 3.13.14 / pytest 9.2.0 / python-pptx 1.0.2，Windows）。

## 对接点（README 义务）

本单无外部依赖、无接口桩：解析器是纯函数库，知识库摄取管道按
`parse_pptx(path, include_notes=False) -> {"blocks":[...]}` 调用即可。
`meta.source` 取值：`text_box`、占位符类型名（如 `BODY (2)`）、`notes`，
供问答侧做出处标注。

## 保密

样例内容全部虚构，不含任何真实个人/企业信息。
