---
name: academic-slide-build-edit
description: >
  Generate an academic presentation from research materials, or apply
  object-level local edits to an existing PPTX deck (compress, change
  audience, replace chart data, multi-round revision), while preserving
  terminology, numerical precision, figure numbers and units, keeping
  per-slide notes and citations in sync, and verifying changes with
  object-level and per-page render diffs. Delivers a native editable PPTX,
  per-slide evidence mapping, speaker notes, version log, and PDF/PNG
  previews. Use for tasks that ask to make/adapt academic slides from a
  paper, data table, or an existing deck with a fixed audience, duration and
  page limit.
---

# 学术 PPT 生成与编辑（07-slide-edit）

本 Skill 处理两条路径，二者共用同一套对象级校验与证据映射：

- **生成路径**：从论文/材料组织出每页叙事角色，按真实模板母版与版式生成原生可编辑 PPTX。
- **编辑路径**：读取已有起始稿，先盘点各页角色、形状 ID、图表数据、备注与引用，再按编辑指令在**允许范围**内做局部修改（压缩、换受众、换图表数据、多轮修订），联动更新备注与引用。

核心保证：任何修改都按 `slide_index + shape_id` 定位；不重写母版、不动其他页；术语/数值/图号/单位从原文引用而非凭印象取整；输出原稿副本，保留版本、理由与回滚方法。

## 适用与不适用

- 适用：学术组会/开题/答辩/评审的页面生成；给定起始 PPTX 的局部改写；图表数据替换（保持图表类型与样式）；多轮改稿与版本回退。
- 不适用：本 Skill 不做论文精读与文献综述，不做科研绘图数据可视化算法本身，不润色学术写作，也不开发 PPT 软件。图是位图且无法取数时，只引用原图并在备注/证据里标注，不凭空生成曲线。

## 输入发现（运行时务必先做）

1. 读 `/input/case.json`（`case_id`、`output_contract`、`input`、`template`、`starting_deck` 等字段）与 `/input/task.md`。
2. 按扩展名盘点 `/input` 下的实际文件：`.pptx/.potx`（模板母版或起始稿）、`.pdf/.txt/.md`（论文或任务材料）、`.csv/.xlsx`（数据表）、`.png/.jpg`（图）。**不要依据文件名或领域标签臆测内容**，PDF 用 pdftotext 或 pymupdf 读原文。
3. 逐个解析 `output_contract` 的约束：目标格式、听众、时长、页数上限、模板、是否需编辑起始稿、是否需备注/预览/版本记录、图号与单位规范、禁止改动项。
4. 把「必要原始材料 / 允许编辑范围 / 禁止改动项 / 目标格式」写成检查表，后续每步对照。

## 执行顺序

### A. 盘点（生成与编辑都做）

对起始稿运行：

```bash
python -m src.runner inventory --deck <deck.pptx> --out inventory.json
```

`inventory.json` 含每页 `layout`、`shapes[]`（`shape_id`、`shape_name`、`shape_type`、几何、文本、`chart`、`picture_sha256`）、`notes`、以及页级 `fingerprints`。人工/Agent 从任务与材料中确定：

- 每页叙事角色（标题页/研究问题/方法/结果/讨论/限制/致谢…）；
- 每条主张对应的论文图、表、章节或数据行列（引用出处：页内引用文字、图注、参考文献编号也从 `inventory.json` 的文本与材料原文提取，写入 `plan.json`/`edits.json` 的 `evidence`，最终落到 `evidence_map.json`）；
- 哪页可压缩、哪页需要换受众、哪张图必须换数据、哪些图只能引用原图。

### B. 生成路径

写 `plan.json`：

```json
{
  "title": "…", "audience": "…", "duration_min": 0, "page_limit": 8,
  "slides": [
    {
      "layout": "Title Slide",
      "title": "研究问题：…",
      "body": [{"text": "…", "level": 0}],
      "notes": "演讲备注…",
      "evidence": [{"source": "paper.pdf §3.2", "location": "p.5 表2 第3行", "claim": "…"}],
      "figures": [{"path": "fig3.png", "left_emu": 0, "top_emu": 0, "width_emu": 6000000}]
    }
  ]
}
```

生成：

```bash
python -m src.runner build --template <模板.pptx> --plan plan.json --out out.pptx
```

`build` 使用模板的真实 master/slide_layouts，内容写入版式占位符（标题=idx0、正文=idx1、图片按坐标），不把整页压成图。找不到指定版式时回退到第 0 个版式并在 `build_report.json` 的 `warnings` 记录。

### C. 编辑路径

先确认编辑范围，再写 `edits.json`（数组，逐条记录 `reason`）：

```json
[
  {"action": "set_text", "target": {"slide_index": 1, "shape_id": 4}, "text": "压缩后的一句话…", "reason": "按8页上限压缩"},
  {"action": "replace_chart_data", "target": {"slide_index": 2, "shape_id": 8},
   "chart_data": {"categories": ["A","B"], "series": [{"name": "处理组", "values": [1.25, 2.40]}]},
   "reason": "按听众替换为论文表2数值"},
  {"action": "set_notes", "target": {"slide_index": 2}, "text": "…", "reason": "联动更新备注"}
]
```

应用：

```bash
python -m src.runner edit --deck <原稿.pptx> --edits edits.json --out out.pptx
```

规则：

- `target` 必须含 `slide_index`，优先用 `shape_id` 精确定位；歧义时报错要求补 `shape_id`，绝不猜测。
- 数值、单位、图号从 `inventory.json` 或原文复制；不确定的数值不填，标在 `uncertainty`。
- `replace_chart_data` 用 `chart.replace_data` 只换内嵌缓存数据，保留图表类型与配色；**新旧类别数与系列数必须一致**，不一致时脚本报错。
- 联动：改正文后同时加一条 `set_notes`（和必要时改引用文字），保证备注/引用与页面同步。
- 输入原稿永不被覆盖；`edit` 先复制快照到 `versions/`，再输出新文件。

多轮修订：每轮在上一轮产物上继续 `edit`，或从 `versions/` 任意快照重新开始；`versions/changelog.jsonl` 记录每条的 before/after 与 reason。回滚 = 把某快照复制回工作文件（快照保留完整可打开的 PPTX）。

### D. 图表数据（编辑路径常用）

图表数据可用 `inventory.json` 里的 `chart` 字段核对。替换数据写 `replace_chart_data` 动作即可（见上）。位图图表无法取数时不要重绘曲线，只引用原图并在证据里写 `raster-no-data`。

### E. 渲染与预览

```bash
python -m src.runner render --deck out.pptx --outdir previews
```

产出 `previews/slide_01.png …` 与 `previews/preview.pdf`。本渲染器为**结构矢量预览**（位置/尺寸/文本/图片/图表占位），用于自检与差异检查；若运行环境有 LibreOffice，优先 `soffice --headless --convert-to pdf` 得到像素级 PDF，并在 result 里写明用哪种渲染器。**任何情况都不把整页压成一张图片冒充可编辑稿。**

### F. 差异检查（必须做）

```bash
python -m src.runner diff --before <原稿> --after <改后> --allowed edits.json
```

输出 `diff_report.json`：

- `slides[]` 每页的 `object_level`（removed/added/changed 形状）、`notes_changed`、`render_changed`（逐页渲染平均哈希）。
- `unintended[]`：不在 `allowed`（edits.json 目标）内的变化，含页号与形状 ID。
- `verdict`：`ok` 或 `unintended-changes-detected`。

发现非预期改动就回滚并缩小允许范围；直到 `verdict=ok` 才交付。这证明「改一页不影响其余页」。

### G. 一次跑通（评测固定目录）

当编辑计划或生成计划已由 Agent 准备好：

```bash
python -m src.runner run --input /input --work /app/work --output /app/output \
  [--plan /app/work/plan.json] [--edits /app/work/edits.json]
```

`run` 自动：读 case/task → 定位模板与起始稿 → 盘点 → 应用 build 或 edit → 渲染预览与 PDF → diff 校验 → 写 `/app/output/result.json`（保留 `case_id` 与 `output_contract` 全字段）与产物。

## 输出清单（放 /app/output）

- `<case_id>_slides.pptx`：原生可编辑稿。
- `previews/slide_*.png` 与 `<case_id>_preview.pdf`：逐页预览。
- `result.json`：必须保留 `case_id`、原始 `output_contract` 全部字段，并含 `status`、`mode`、`sources`、`artifacts`、`diff`/`verification`、`uncertainty`、`changes`、`limitations`、`edits`/`build`。
- `inventory.json`、`evidence_map.json`（build 路径记录每页证据定位，edit 路径记录每页版式/备注与改动目标）、`diff_report.json`、`versions/changelog.jsonl`：复核证据。

`status` 取值：`complete` / `needs-review`（检测到非预期改动）/ `incomplete`（缺材料无法成稿）。缺材料、无法判定、执行失败要分别写进 `uncertainty` 或 `limitations`，**不编造分数、增益或数据**。

## 失败分支

- 缺模板或起始稿 → `status=incomplete`，写明缺什么，不硬造。
- 图是位图无数据 → 引用原图，证据标 `raster-no-data`。
- 版式槽位不足 / 字体缺失 / 文本溢出 → 用 `render` 检查 PNG，记录到 `limitations`，必要时换版式或减字。
- 页数超限 → 依据检查表压缩，再跑 diff 确认只动允许页。
- 图表维度不一致 / 目标歧义 → 脚本报错并停止该条编辑，其余条继续，结果记录 `failed` 与原因。
- 两次同策略失败 → 停止重复，报告卡点，保留已落盘部分产物。

## 版本与依赖

- 依赖见 `requirements.txt`：`python-pptx>=1.0`、`Pillow>=10`、`numpy>=1.24`、`pymupdf`（可选）。安装：`python -m pip install -r requirements.txt`。
- 脚本包在 `<skill目录>/src/`，入口 `python -m src.runner`（或 `python -m src`）。从 Skill 根目录运行，或先 `export PYTHONPATH=<skill目录>`；全部脚本用显式相对/绝对参数，不依赖本机路径。
- 合成自测在 `checks/`，正式案例产物不提交、不预制答案。

## 最小调用示例（合成数据，仅为示意）

`edits.json`：

```json
[
  {"action": "set_text", "target": {"slide_index": 0, "shape_id": 4},
   "text": "压缩后：关键数值仍为 A=1.25", "reason": "按页数上限压缩"},
  {"action": "set_notes", "target": {"slide_index": 0},
   "text": "同步更新第1页备注", "reason": "联动备注"}
]
```

命令与示意输出（`status`/数字仅为示例，不代表正式得分）：

```bash
python -m src.runner edit --deck deck.pptx --edits edits.json --out out.pptx
# {"applied": 2, "failed": 0}

python -m src.runner diff --before deck.pptx --after out.pptx --allowed edits.json
# {"verdict": "ok", "unintended": 0}

python -m src.runner render --deck out.pptx --outdir previews
# {"pngs": ["previews/slide_01.png", ...], "pdf": "previews/preview.pdf"}
```

## 复核办法（自查）

1. `python-pptx` 重新打开 `<case_id>_slides.pptx`，核对页数、每页 `layout`、文本与备注。
2. 对每页主张逐条核对 `evidence_map.json` 与原文定位；抽查关键数字是否与原文一致。
3. 看 `previews/slide_*.png`，检查溢出、裁切、重叠、字体替换。
4. 读 `diff_report.json`，确认 `verdict=ok`、无非预期改动。
5. 读 `result.json`，确认 `output_contract` 全字段原样保留、`case_id` 正确、状态/局限/变更如实。
