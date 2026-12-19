# 页级证据映射：让每页内容可回溯到论文

评分看三件事之一：「每一页的内容能否回溯到论文中的图、表、章节或数据」。证据映射就是这条链。

## 证据对象（evidence）

每处证据写成 `{quote, locator, source}`：

- `quote`：从 `paper.json` 或材料里**逐字**复制的原文片段（≥8 字符）。
- `locator`：章节号 / Fig N / Table N / 页码，如 `§3.2`、`Fig 3`、`Table 1`、`p.7`。
- `source`：材料标识（文件名或引文），如 `smith2024.pdf`、`paper.txt`。

`check_model.py` 会校验三件齐全；缺任一即报错。

## 每页的证据绑定

- 主主张：`claim` + `evidence_id` + `claim_evidence`（唯一主证据）。
- 支撑要点：`claims[]` 每项带自己的 `eid` + `kind` + `evidence`。
- 图片：`assets[]` 每项带 `id`、`kind`、`path`（真实 PNG/JPEG）、`evidence`；并至少被同页
  某条 claim 的 `asset_refs` 引用，否则报 `asset_not_cited`。
- 表格：`table.rows[]` 每行带 `eid` + `evidence`，单元格里的数字须在该行 quote 里逐字出现。

## 数字与单位不改写

- 定量主张用 `kind:"quantitative"`，填 `label`/`display`/`value`/`unit`。
- `display` 是保留源精度的字符串（如 `"12"`、`"0.037"`），`value` 是数值；两者必须一致。
- `display` 必须能在该证据 `quote` 里逐字命中，否则报 `numeric_not_verbatim`。
- 定性要点里不要塞数字（会报 `unstructured_number`）——把数字升级成定量主张以便核对。
- 数值找不到来源就写「not found in source」，绝不凭记忆估算。

## 图表编号与类型

- 页面提到 Fig N / Table N 时，`check_model.py --paper paper.json` 会与论文图注列表交叉核对；
  引用不存在的编号报 `figure_ref_not_found` / `table_ref_not_found`。
- 示意图（作者画的机制图、流程示意）标 `kind:"schematic"`，并在备注/页脚注明「示意图·非实验数据」。
  绝不把示意图当实验数据，也不把他人结果当本文结果（`attribution` 字段写清归属）。

## 复核清单（第三方可按此复跑）

1. `result.json` 的 `sources` 与实际读取文件一致。
2. `presentation.pages[i].claim_evidence` 都能在 `paper.json` 命中。
3. 每页数字都是 `paper.json["numbers"]` 里的逐字串。
4. `slide_manifest.json` 的逐页文本与 `evidence-map.md`、`speaker-notes.md` 一致。
5. `verification.json` 全 pass；有渲染时 PDF 页数等于幻灯片数。
6. `change_records` 解释每次编辑与删页。
