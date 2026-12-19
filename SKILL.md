---
name: paper-to-academic-slides
description: Convert a research paper into an editable, evidence-bound academic presentation that follows the provided template. Extract the paper's own main narrative (question, gap, method, decisive evidence, conclusion, limitation) instead of copying section order; put one verbatim-sourced claim per page with figure/table citations and numbers copied exactly; write non-repetitive speaker notes with anticipated Q&A; fill only the template's real placeholders (never overwrite master/layout/theme); and emit an editable PPTX, page-level evidence map, render check, and an honest result.json. Use when asked to turn a paper or research material into an academic slide deck, organize slides for a fixed audience/time/page budget, or edit/adapt an existing deck while preserving evidence. Not for literature surveys, writing the paper itself, or creating scientific figures.
---

# 论文转学术 PPT：先定主线，一页一主张，一页一证据

把论文变成「主线成立、页序可讲、可核验、可编辑、能套模板」的学术汇报。你的核心工作是
**读材料 → 定主线 → 写 deck-model.json**；脚本负责校验、建 PPTX、回读、导出证据、出结果。
不要把段落切成页，不要照论文目录搬运，不要补造材料里没有的关系、数值或图。

运行位置：`/input/case.json` 与 `task.md` 是实际输入；工作目录 `/app/work`；最终产物在
`/app/output`。平台把本 Skill 安装到 `/skills/weekly-skill`。单案例预算 64 requests / 900 s /
16384 tokens。尽早写保底 `result.json`；不要放预制答案或正式案例内容进资源。

```bash
export SKILL=/skills/weekly-skill PYTHONUTF8=1
mkdir -p /app/work /app/output
find /input -maxdepth 3 -type f -print
```

## 硬规则（违反即失分）

1. **先定主线，再分页**：研究问题 → 缺口 → 方法 → 决定性证据（逐条）→ 结论 → 局限。
   主线与论文自身贡献一致，不与段落顺序一致。核心角色 `title/problem/method/results/conclusion`
   必须齐全，局限可独立页或写进 `notes.limits`。
2. **一页一个主张**：每页唯一 `claim` + `evidence_strength`(strong/moderate/weak) +
   `claim_evidence`（`quote`/`locator`/`source` 三件齐全、逐字）。弱证据不得写成强结论。
3. **图表编号对得上**：页面引用的 Fig N / Table N 必须存在于论文图注列表；示意图标
   `kind:"schematic"` 并注明非实验数据，绝不冒充实验数据。
4. **数值逐字**：数字、单位、图注从解析出的 `paper.json` 原样复制；定量主张用 `display`
   保留源精度，`display` 必须能在 `quote` 里逐字命中，不重打、不取整、不换算。
5. **只填模板占位符**：不改母版/版式/配色/页脚。每页 `template_layout` 用真实版式名
   （由 inspect_template 给出）。槽位不足时脚本加普通文本框并记为 limitation。
6. **备注与页面分离**：备注写过渡/强调/补充证据/预判问答（`transition`/`emphasis`/
   `backup`/`limits`），不复述页面标题/主张/要点。
7. **诚实**：缺图、字体缺失、页数超限、导出失败写进 `status`/`uncertainty`/`change_records`；
   `uncertainty` 按 `material_missing` / `cannot_judge` / `run_failed` 三类分别说明，不写扁平字符串。
   不伪造 PDF、不编造数据、不假装成功。

## 工作流

### Step 0 — 发现输入（不要假设文件名）

读 `task.md`、`/input/case.json` 和 `environment/resources.yaml`（若有）。确认三类对象：
源论文/研究材料（事实唯一来源）、模板 pptx（母版/版式/主题）、起始 deck（若要求 edit/adapt）。
多个 PPTX 同时存在时按任务说明与实际内容辨别角色，不从文件名猜。

```bash
python "$SKILL/scripts/init_result.py" --case /input/case.json --work /app/work --output /app/output
python "$SKILL/scripts/parse_paper.py" <实际论文路径> -o /app/work/paper.json \
  --extract-images-dir /app/work/embedded_images
python "$SKILL/scripts/inspect_template.py" <实际模板.pptx> --out /app/work/template-inventory.json
```

先跑 `init_result.py` 写保底结果。`paper.json` 给出章节、图/表编号+页码+图注、逐字数字、
公式；此后所有引文/数值从这里原样复制。`template-inventory.json` 给出真实版式名与占位符，
供 `template_layout` 使用。参考 `references/main_narrative.md`、`references/evidence_mapping.md`、
`references/layout_and_render.md`。

### Step 1 — 写页面模型（你的核心工作）

```bash
cp "$SKILL/assets/outline-template.json" /app/work/deck-model.json
```

在骨架上逐项填实：`title`、`paper_citation`、`goal`、`audience`、`narrative_arc`、
`duration_minutes`、`slides[]`。每页填 `role`/`title`/`claim`/`evidence_id`/
`evidence_strength`/`claim_evidence`/`claims[]`（定量项含 `label`/`display`/`value`/`unit`/
`evidence`）/`assets[]`/`qa[]`/`notes`。`assets[].path` 用真实抽取的 PNG/JPEG，逐页
`evidence` 写清来源页与图号。参考 `assets/deck-model.schema.json` 与
`references/contract_and_result.md`。

### Step 2 — 校验模型

```bash
python "$SKILL/scripts/check_model.py" /app/work/deck-model.json \
  --out /app/work/model-check.json --paper /app/work/paper.json
```

先修掉 `page_claim_missing`、`primary_number_not_in_source`、`numeric_not_verbatim`、
`figure_ref_not_found`、`asset_not_cited`、`notes_repeat_slide`、`core_role_missing` 等错误再构建。
pass 只表示输入契约通过，不等于论文提取已科学复核——你仍要抽查引文命中。

### Step 3 — 一条命令出完整产物

```bash
python "$SKILL/scripts/run_deck.py" --model /app/work/deck-model.json \
  --case /input/case.json --paper /app/work/paper.json \
  --template <实际模板.pptx> --out /app/output --work /app/work
```

`run_deck.py` 依次完成 check → build → verify → evidence → render → result，任一步失败都降级为
诚实 partial 并保证写出 `result.json`。产物在 `/app/output`：

- `presentation.pptx` — 可编辑演示（真实模板母版/版式/主题继承；占位符无硬编码 xfrm）
- `slide_manifest.json` — 逐页金标准（每页实际文本/证据/布局）
- `evidence-map.json` / `evidence-map.md` — 页级证据映射
- `speaker-notes.md` — 讲稿备注
- `verification.json` — 回读校验
- `render_report.json` + `rendered/` — 渲染报告与 PDF/PNG（有 soffice 时）
- `result.json` — 结构化结果（case_id + 全部 output_contract 字段 + 三类 uncertainty + 变更记录）

构建引擎 `scripts/pptx_lib.py` **仅用 Python 标准库**：复制模板母版/版式/主题逐字节保留，
slide 只写 `<p:ph type/idx>`、空 `<p:spPr/>` 让几何与字号继承版式，自行注册 slide/
notesSlide/media part、rels、Content_Types、sldIdLst。无外部模板时回退到内嵌标准骨架
（`assets/base_template/`），仍保持真实版式继承。已用 PowerPoint 16.0 打开验证。

编辑/适配已有 deck：把起始 deck 作为 `--template` 传入（模型描述要改/保留的页），或在模型里
改页后重跑；不做不可复核的手工修改，所有改动记入 `change_records`。

### Step 4 — 复核并修正

```bash
python -c "import json;d=json.load(open('/app/output/result.json',encoding='utf-8'));print(d['status'],len(d['presentation']['pages']))"
```

- `status=partial` 时看 `uncertainty`/`limitations` 补缺口后重跑 Step 3。
- 抽查至少 3 页：主张引文在 `paper.json` 命中、Fig/Table 编号正确、备注不复述页面。
- `verification.json` 若 `status=fail`，按失败 check 名改模型重跑。

## 依赖

- 必需：Python 3.8+ 标准库（解析、校验、PPTX 构建、回读全在此范围，无需 pip）。
- 可选：`pdftotext`/`mutool` 提升 PDF 文本抽取；无则用内置保守抽取，读不到如实记
  `material_missing`。可选 `soffice`/`pdftoppm` 出 PDF/PNG；缺则 `status=partial`，不伪造。

## 失败处理

| 情况 | 处置 |
|-|-|
| 材料非 PDF / PDF 加密 / 抽取失败 | `parse_paper.py` 按 md/txt 读取；读不到标 null + `material_missing` |
| 找不到模板 | 用内嵌标准骨架，记 limitation |
| 无 soffice | 记 limitation、`status=partial`，仍交付可编辑 PPTX |
| 页数超限/元素过密 | 删非决定性支撑页，不缩到不可读 |
| 数值无来源 / Fig 引用不存在 | 回源补引文或改页，绝不编造 |

## 最小调用示例

`examples/` 下是**明确标注的合成接口夹具**（非真实论文、非正式案例）。三命令复现：

```bash
python "$SKILL/scripts/check_model.py" "$SKILL/examples/synthetic_deck_model.json" --out /app/work/example-check.json
python "$SKILL/scripts/build_deck.py" "$SKILL/examples/synthetic_deck_model.json" -o /app/work/example.pptx \
  --manifest /app/work/example-manifest.json --work "$SKILL/examples"
python "$SKILL/scripts/verify_deck.py" "$SKILL/examples/synthetic_deck_model.json" /app/work/example.pptx \
  --out /app/work/example-verify.json
```
