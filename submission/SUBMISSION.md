# 学术 PPT 生成与编辑：组织页面，也保留证据映射（07-slide-edit）

## 好任务

科研人员反复把同一份研究材料“翻译”成不同场合的幻灯片（组会、开题、答辩、评审、基金申请）。真正的难点不是把段落塞进页面，而是取舍与重排：哪条结果值得单独占页、方法压到几条、图 3 与图 4 谁先出现、一页放几个要点听众才跟得上。

现有工具在此场景的典型失败很集中：把摘要/段落整段塞进文本框导致页面压满；关键数字按印象取整、图注与图上标注对不上；图表放占位图或凭空生成曲线；覆盖模板字体配色页脚；改一页顺手改坏母版和其余页；导出后字体被替换、文字溢出、图片被裁；多轮迭代后回不到上一版，也说不清哪版是交付版。

本作品只解决一个明确问题：**在既定母版与页数/听众约束下，把科研材料组织成可编辑、证据可追溯的学术演示稿，并支持对已有稿件的对象级局部编辑与可回退的多轮修订。** 不做论文精读与综述、不做数据可视化算法本身、不做文字润色、不开发 PPT 软件。

## 好作品

一个可被 Agent 调用的本地 Skill（根目录 `SKILL.md` + `src/` 脚本包）。两条路径共用同一套对象级校验与证据映射：

1. **生成路径**：`inventory` 盘点原稿（每页 layout、shape_id、图表数据、备注、引用）→ 写 `plan.json`（每页叙事角色、主张、证据定位、备注、图）→ `build` 用真实模板母版/版式填充占位符生成原生可编辑 PPTX。
2. **编辑路径**：`inventory` → 按指令确定允许改动范围 → `edit` 按 `slide_index + shape_id` 做局部修改（压缩、换受众、`replace_chart_data` 换图表数据、`set_notes` 联动备注）→ `diff` 做对象级 + 逐页渲染差异检查 → 发现非预期改动即回滚。

关键方法：

- **稳定对象身份**：改动只作用于 `slide_index + shape_id`，不重写母版、不跨页改动；输入原稿永不被覆盖，每步先落快照。
- **图表数据绑定**：`replace_chart_data` 用 `chart.replace_data` 只换内嵌缓存数据，保留图表类型与配色；维度不一致时报错而非静默出错。
- **证据映射**：每页 `evidence` 指向论文图/表/章节/数据行列；位图图表无法取数时只引用原图并标 `raster-no-data`。
- **双通道差异**：`diff` 同时做形状级（removed/added/changed）与逐页渲染平均哈希比较，把非允许改动单独列出。
- **版本与回滚**：`versions/changelog.jsonl` 记录每条的 before/after 与 reason；快照是可打开的完整 PPTX，回滚即复制快照。

输入：`/input/case.json`（`case_id`、`output_contract`）、`task.md`、实际材料（论文 PDF、数据表、模板/起始稿 PPTX）。输出：`/app/output/<case_id>_slides.pptx`（原生可编辑）、`previews/slide_*.png` + `preview.pdf`（真实渲染预览）、`inventory.json`、`evidence_map.json`、`diff_report.json`、`versions/`、`result.json`（保留 `case_id` 与 `output_contract` 全字段，并记录来源、状态、局限、变更）。

最小调用（自测合成数据，非正式案例）：

```bash
python -m pip install -r requirements.txt
python -m src.runner inventory --deck deck.pptx --out inventory.json
python -m src.runner build --template template.pptx --plan plan.json --out out.pptx
python -m src.runner edit --deck deck.pptx --edits edits.json --out out.pptx
python -m src.runner diff --before deck.pptx --after out.pptx --allowed edits.json
python -m src.runner render --deck out.pptx --outdir previews
python -m src.runner run --input /input --work /app/work --output /app/output \
  --plan /app/work/plan.json --edits /app/work/edits.json
```

示意输出（示例，标明）：

```json
{"applied": 2, "failed": 0}
{"verdict": "ok", "unintended": 0}
{"status": "complete", "case_id": "example-07"}
```

## 好效果

在合成自测（`checks/run_checks.py`）上跑通三条路径并全部通过：

- **正常路径**：3 页模板生成 → 重新打开核对页数 → 渲染 3 张 PNG + PDF。
- **变更路径**：只改第 1 页正文与备注 → 第 3 页标题保持不变 → `diff` 判定 `ok`、无非预期改动（证明改一页不影响其余页）。
- **异常路径**：目标歧义、图表维度不匹配均被识别并记录错误，不静默改坏；维度匹配时图表数据成功替换且类型/样式保留。

**如实说明**：本题没有组织方正式案例与白板，本作品不编造对比得分或提速数据。质量增益、效率增益需平台在 3 个固定案例上以基础 Agent 与加载本 Skill 的 Agent 对照评估；本包只提供可独立复跑的通用解法与合成自测证据。

已知局限：

- 逐页 PNG/PDF 预览是结构矢量近似（位置/尺寸/文本/图片/图表占位）；若运行环境有 LibreOffice，优先 `soffice --headless --convert-to pdf` 得到像素级渲染，`result.json` 会记录所用渲染器。
- `replace_chart_data` 当前要求新旧类别数与系列数一致，结构变化需先重建图表；本包优先保证“换数据不换图样式”这一高频且易出错的操作。
- 页面内容取舍（哪些结果单独占页、方法压到几条）由调用 Agent 结合材料判断；本包用占位符与证据映射保证可核验，不替代研究判断。
