# 合成接口夹具（示例，非真实案例）

本目录的文件是**明确标注的合成接口夹具**：

- `synthetic_case.json` — 演示 case.json 的字段形状（case_id / task / output_contract / constraints）。
- `synthetic_deck_model.json` — 演示 deck-model.json 的完整结构（主线、逐页主张、证据、定量项、
  表格、问答、备注）。其中的"论文"内容纯属虚构，仅用于说明接口，**不是任何真实论文，也不是
  组织方正式案例的结果**。

用途：让他人无需真实论文即可复现 `check → build → verify` 三条命令，验证接口与运行环境。

这些文件不得被当作正式答案提交，也不代表平台固定案例的内容。真正运行时必须读取
`/input/case.json` 与实际论文/模板，按真实材料填模型。
