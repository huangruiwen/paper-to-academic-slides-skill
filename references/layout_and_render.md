# 模板约束与导出渲染

## 为什么必须真套模板

评分明确检查「成品能否在指定模板与软件版本中正常打开、播放、编辑」以及模板标题/页脚/配色
是否被覆盖。把内容写进自造的空白版式（忽略给定模板）会丢模板合规分。

本 Skill 的 `pptx_lib.py` 用纯标准库实现真继承：

- 逐字节复制模板的母版（slideMaster）、版式（slideLayouts）、主题（theme）、媒体。
- 每个 slide 的标题/正文形状只写 `<p:ph type="..."/>`（可带 `idx`），`<p:spPr/>` 留空——
  几何位置、字号、项目符号层級从版式继承，不在 slide 上硬编码 `xfrm`。
- 需要显式几何的元素（来源页脚、表格、图片）才写 `xfrm`，按幻灯片尺寸比例放置。
- 自行注册 slide / notesSlide / media part、各自 `.rels`、`[Content_Types].xml`、
  `<p:sldIdLst>`，并保证 `sldIdLst` 位于 schema 要求的顺序位置（否则 PowerPoint 忽略全部页）。
- 讲稿写入真实 notesSlide，连到 notesMaster。

引擎已用 PowerPoint 16.0 COM 打开验证：页数、文本、备注页均正确。

## 选择版式

- 先跑 `inspect_template.py`，得到真实版式名与占位符类型。
- 每页 `template_layout` 用返回的确切版式名（如 `标题和内容`、`Title and Content`）。
- 不填时按 `role` 启发式选择：title→标题版式，results/evidence→含内容/图片版式。
- 槽位不足时脚本用普通文本框补位并记 limitation，不改动母版。

## 版面适配

- 标题 ≤ 2 行，主张短句化；正文要点 ≤ 4 条，每条 ≤ 170 字符。
- 大表格优先拆页或只放决定性行；单元格数字须逐字来自源。
- 图片按容器等比缩放，保留图注编号；不拉伸变形。
- 字号/配色继承模板主题；不要手写主题色覆盖。

## 导出渲染

- `render_check.py` 用真实 `soffice`/`pdftoppm` 出 PDF + 逐页 PNG；缺则记 limitation、
  `status=partial`，**不伪造 PDF**。
- 可编辑 PPTX 是权威产物；渲染预览只用于检查溢出、字体替换、项目符号崩坏。
- 换机打开的一致性来自「模板部件逐字节保留 + 占位符继承」，而非在 slide 上固化字体。

## reproducibility

zip 条目时间戳固定（2000-01-01）、部件按文件名排序写入，因此同样输入得到同样字节的
PPTX，满足「他人按记录复跑出同一版式」。
