---
name: pptx-template-figure
description: Draw an editable, grouped tree-and-node diagram with curves as native shapes on a Huawei light PPT template body slide, with exact size, uniform integer font sizes, QA and a Keynote preview. Use when the user asks to draw a 可编辑 PPT 示意图, 树形图, 节点连接图, 路径选择图 or similar figure on the template, or to modify one built earlier. Do not use for full decks, text-only slides or image-based figures.
---

# PPT 模板示意图绘制

用 python-pptx 在模板正文页上画**原生形状**（可逐个编辑），最后合并成一个可整体移动的组合。不要用截图或嵌入图片代替。

## 文件

- `assets/template.pptx`：华为浅色模板（5 页）。正文页是第 3 页（索引 2），保留页脚和页码，不要放标题。
- `scripts/figlib.py`：绘图库。`open_body_slide()` 打开模板并只保留正文页；`Fig` 提供节点、连线、方框、说明文字和 `group_fit()`。
- `scripts/build_example.py`：完整示例（需求 → 多维技术决策 → 多个方案的树形图）。新图从复制它开始。
- `scripts/qa_export.sh`：版式校验 + Keynote 导出 + 裁剪预览图。

依赖：`python3`（python-pptx 1.0、Pillow、lxml）、Keynote、office-plugin-mac 的 pptx 脚本。

## 流程

1. 读 `assets/template.pptx`，`open_body_slide(template, keep=2)`。
2. `F = Fig(slide, ox=0.9, oy=1.3, fs=7)`。此后所有坐标都是“布局英寸”，相对图内原点，按舒适的大小画，不用管最终尺寸。
3. 用 `F.CURVE` / `F.PILL` / `F.O` / `F.SOL` / `F.card` / `F.BOX` / `F.TB` / `F.CAP` 画图。
4. `F.group_fit(宽cm, 高cm, fs_out=5, fs_big=7)`，再 `prs.save(out)`。
5. 运行 `scripts/qa_export.sh <deck.pptx> <工作目录>`，然后**单独**读取生成的 `prev.png` 检查。
6. 把 pptx 和预览图复制到工作区，用中文简要汇报改动、自己决定的事项和遗留问题。

## 画法约定

**连线**
- `F.CURVE(p0, p3, color, w, xch=通道x)` 是两端水平相切的三次贝塞尔 S 形曲线。
- 从文字节点引出的线一律带 `xch`：先水平直线走到所有节点右侧的空闲通道，再转弯，这样线不会压到别的节点。通道取 `节点x + 最宽节点宽 + 0.05`。
- 转弯区放在两个虚线框之间，留约 0.95 的宽度。
- 交叉数取决于“来源行 → 目标行”是否倒序。让各方案连接的技术点行号保持从上到下单调（方案A 的点最靠上，方案E 最靠下），可把交叉降到最少。

**节点和方案**
- 技术点用 `F.PILL`（文字在节点内部）；决策点也是 PILL，加 `bold=True`。
- 方案用 `F.SOL(节点, 文字, 颜色, dash=是否虚线)`：锚点圆 + 右侧白色方框。
- 正确路径绿色（`GREENL`），返工路径红色（`RED`），连线颜色跟随其来源技术点。树的主干用黑色。

**文字**
- 最终字号只由 `group_fit` 决定：普通文字 `fs_out`，说明文字 `fs_big`，都是整数磅值、微软雅黑。
- 阶段名、区域说明、时间轴说明用 `F.CAP(区域左, 区域右, y, 文字)`：文字在指定区域内水平居中，文字框贴合文字，不留空白框。

**区域不留空**
- 虚线框的上下边贴住内容（底边取最后一行底 + 约 0.1）。
- 右侧的方框延伸到虚线框右边缘内约 0.08，不要留空白条。
- 多个方案在可用行内均匀分布，使最后一个元素落在最后一行。
- 不要让不连线的方框横跨转弯区，它会挡住连接线。

## 踩过的坑

- `CURVE` 的外框宽度必须覆盖整条路径（`x0..x1`）。只按转弯段算宽度会让路径被横向压缩，线尾到不了锚点。
- 组合缩放的坐标计算里英寸和 EMU 不能混用；`Inches()` 与 `Length` 相加减会得到错误位置。
- `group_fit` 结束时显式设置组合的宽高，否则收紧文字框后整体尺寸会略小于目标。
- 缩放时不要按比例取整字号，会得到不一致的小数；缩放后统一赋整数字号。
- 说明文字居中的区域如果包含节点，文字会压到节点上；把区域边界收到节点之外。
- 导出预览后再读图：导出命令和读图放在同一批并行执行会读到旧图。
- 构建失败时后续校验仍可能输出“无问题”，先确认日志里有 `saved` 再相信校验结果。
- Keynote 导出需要关闭命令沙箱；导出后不保存直接关闭。
- 本机可能没有安装微软雅黑，预览图会用替代字体，汇报时要说明。

## 验收

- 组合尺寸等于要求（示例为 13.55 × 6.29 cm），整图是一个组合，可以整体移动。
- 每条曲线到达锚点；没有线压住文字节点；没有节点未连接。
- 所有文字的字号为指定的整数磅值，中文字体均为 Microsoft YaHei。
- 虚线框内部没有大块空白；说明文字在各自区域居中。
- `fix_pptx.py` 和 `validate_layout.py` 均无问题，并且已查看过预览图。
