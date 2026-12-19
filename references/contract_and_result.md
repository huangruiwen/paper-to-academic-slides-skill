# 输出契约与 result.json

## 契约来源

运行时 `/input/case.json` 携带 case id 和 `output_contract`（键名也可能是 `outputContract`、
`output`、`output_schema`、`outputSchema`）。`result.json` 必须包含 `case_id` 加契约点名的**每个字段**。

- `init_result.py` 在 Step 0 先写保底结果：镜像契约字段（值为 null）、真实 case_id、三类 uncertainty。
- `write_result.py` 在 Step 3 覆盖为完整结果：把能映射的契约字段填成计算出的产物路径/对象，
  未映射字段保持 null 并写进 `null_reasons` 与 `cannot_judge` uncertainty。

## 标准字段

- `case_id` — case.json 里的标识（也认 `case` 对象内的字段）。
- `status` — `complete`（deck+PDF+预览齐全、无阻断限制）/ `partial`（有产物但有明确限制）/
  `failed`（无可编辑 deck）。
- `sources` — 实际读取的每个输入文件及角色。
- `uncertainty` — 逐条具体说明，按三类：
  - `material_missing`：源材料缺失或不可读；
  - `cannot_judge`：无法判断（如无契约、无图注、字段未映射）；
  - `run_failed`：运行失败（构建/校验/渲染失败）。
- `change_records` — 版本/编辑日志：改了什么、哪页、前后、为什么。
- `deliverables` — 可编辑 deck、渲染 PDF、逐页预览、证据映射、deck model、校验报告、模型检查、
  渲染报告的路径与计数。
- `presentation` — 标题、目标、听众、时长、叙事弧、问答附录、`pages`（页级证据映射）。
- `limitations` — 构建/渲染限制（模板未套、渲染警告等）。

## 诚实规则（不要静默「修好」）

- 来源里找不到的数字报「not found in source」，不凭记忆估算。
- 无法忠实展示的图 `omit` 并写理由，绝不用编造的图替代。
- 模板没套上要记进 `limitations`，不声称模板合规。
- 导出失败保留 `.pptx` 并标 `partial`/`failed`，写真实错误，不伪造 PDF。
- 每次 replot、每次删页/删主张都记进 `change_records` 并写理由。
- 提交文件与 `SUBMISSION.md` 中不得写入账号凭证或 API Key。
