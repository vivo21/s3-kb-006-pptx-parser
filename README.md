# PPTX 解析器（S3-KB-006）

将 PPTX 演示文稿逐页解析为结构化 block 列表，供知识库与带出处问答模块消费。

## 解析规则

| 输入 | 输出 block |
|---|---|
| 标题元素（TITLE / CENTER_TITLE） | `{"type":"heading","level":1,"text":...,"page":N}`；标题元素缺失或为空 → 文本为「第 N 页」 |
| 文本框与非标题元素（含组合形状内的） | `{"type":"paragraph","text":...,"page":N,"meta":{"source":...}}`，按阅读顺序输出 |
| 表格 | `{"type":"table","rows":[[..],..],"page":N}`，与正文同处一个阅读序流 |
| 演讲者备注 | 默认不收录；`include_notes=True` 时逐段输出 paragraph，`meta.source="notes"` |
| 图片 | 不在本单范围（图片内文字不提取），直接跳过 |

`page` 恒等于所在幻灯片序号（1 起）。文本框内每个非空段落单独成一条 paragraph，
段落内的软换行（Shift+Enter）保留为 `\n`，不粘连。

**阅读顺序的判定**：先按 top 排序，再按「垂直中心差 < 较矮框高度的一半」归为同一行，
行内按 left 排。不用固定带高——固定带会把上下叠放的两行误当一行；也不用垂直重叠比例
——整栏高面板与页面上任何框都重叠，会把整页吞成一行。
组合形状的子形状坐标属于组内坐标系，先按 `chOff/chExt → off/ext` 换算回幻灯片坐标再参与排序，
否则移位/缩放过的组会排错序。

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
python -m pytest tests/ -v
```

- `samples/sample_onboarding.pptx`：标题页/正文顺序（XML 序与视觉序相反，验证排序）/表格/备注齐全
- `samples/sample_no_title.pptx`：空标题元素与无标题元素版式 → 「第 N 页」兜底；同带左右排序
- `snapshots/`：两个样例在 `include_notes` 开/关下的期望输出快照（4 份），测试逐字段比对
- `TestGoldenHandWritten`：对照 `samples/make_samples.py` 人工核过的字面期望值。快照是解析器自己
  输出的固化（实现错则快照同错），这一份才是独立期望值
- 测试直接覆盖三条验收标准（`TestAC1PageNumber` / `TestAC2IncludeNotes` / `TestAC3NoTitleFallback`）
- 边界回归：`TestGroupShapes`（组/嵌套组/缩放移位组的坐标换算）、`TestTableInReadingOrder`
  （表格落在页内阅读序而非页末）、`TestTextFidelity`（软换行保留、备注逐段）、
  `TestReadingOrderHardCases`（上下叠放不并成一行、整栏高面板不吞并整页）

实测结果：`21 passed in 0.43s`（Python 3.13.14 / pytest 9.2.0 / python-pptx 1.0.2，Windows）。

### 外部语料交叉校验（不随包分发）

除自带样例，另用 Apache POI 公开测试集 `test-data/slideshow` 的 95 份真实 PPTX 做「文本守恒」
交叉校验：以 python-pptx 递归枚举每页所有文本框段落作为独立 oracle，与 `parse_pptx` 输出逐条比对。
83 份有效样本 0 差异（另 12 份是 POI 的 fuzzer 损坏包，`zipfile` 都无法打开，与解析逻辑无关）。
该语料不纳入本仓库，校验脚本与结论仅作说明，不涉及任何第三方内容再分发。


## 对接点（README 义务）

本单无外部依赖、无接口桩：解析器是纯函数库，知识库摄取管道按
`parse_pptx(path, include_notes=False) -> {"blocks":[...]}` 调用即可。
`meta.source` 取值：`text_box`、元素类型名（如 `BODY (2)`）、`notes`，
供问答侧做出处标注。

## 保密

样例内容全部虚构，不含任何真实个人/企业信息。
