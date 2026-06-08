---
name: video-content-teardown
description: >-
  通过"真实抽帧查看"对短视频/信息流广告/混剪素材做内容拆解，产出内容公式、创意元素拆解、双维度分类(模版套路×产品线)、跑量公式与共性，并生成 HTML 报告 + 优化版 Excel 拆解表(7-8 sheets，含跑量公式速查卡/双产线秒级框架/彩色模版标注) + 可复用模版手册(docx)。
  Use when the user wants to analyze, tear down, or extract templates from a FOLDER of short videos / mixed-cut (混剪) / performance ad creatives — e.g. "分析这些视频/混剪/跑量视频", "视频内容拆解", "内容公式", "创意元素拆解", "抽帧/关键帧分析", "提炼模版批量生产", "短视频广告拆解", "video ad teardown", "extract a content formula / reusable template from these clips".
  Triggers whenever real video files must be viewed (not just titles/transcripts) and turned into a structured content/formula/template analysis.
license: Proprietary.
---

# 视频内容拆解 · 内容公式 · 模版提炼 (Video Content Teardown)

## 这个技能做什么

把一个文件夹里的短视频，通过**逐帧真实查看**（而非只看标题/字幕/ASR），拆解成结构化结论：

1. **逐条**：视频特点、素材内容拆解（镜头/字幕序列）、**内容公式**（品牌信息+使用感受+特点描述+适用场景+行动号召+服务优惠，彩色标注）、**创意元素拆解**（在什么场景拍/用什么形式呈现/宣传什么卖点6维）。
2. **分类与提炼**：按**模版套路 × 产品线**双维度分类；提炼**跑量公式**与**共性规律**。
3. **可复用模版**：每类套路给出秒级分镜脚本框架 + 可替换要素库（话术/卖点/镜头/背景/音乐），支持批量套用产出。
4. **交付**：HTML 报告 + 优化版 Excel 拆解表（7-8 sheets：分析概览/逐条拆解/创意元素拆解/四大模版套路/双维度-产品线/可替换要素库/跑量公式速查卡/双产线秒级框架，华为红配色，T1-T4 彩色模版标注）+（可选）混剪模版手册 docx。
   - 可选：若已有 HTML 报告且需要将富化结论回填到 Excel，使用 `scripts/enrich_excel_from_html.py` 从 HTML 提取结构化结论并生成优化版 Excel。

## 核心原则（务必遵守）

- **必须真实看画面**。标题、字幕文件、ASR 经常缺失或错误（纯音乐片的 ASR 往往是乱码/版权串）。结论必须基于抽帧后逐帧查看到的画面、屏幕文案、镜头、产品、场景。
- **抽帧要多帧**。每条至少 9–12 帧（混剪/转场多的取 12），拼成带时间戳的 contact sheet 再看，才能看清镜头序列与屏幕文字。
- **场景判断以画面为准**，不要默认"无场景"——多数广告都有精心美术设计的场景（电影感/棚拍/节日/工艺微距/动效海报等）。
- **没有数据就只做内容与分类**；若提供了投放数据(传播/互动/GPM/销售)，再把表现与内容打法关联。

## 工作流（按步骤执行）

### 0. 先问清楚（除非已明确）
用 AskUserQuestion 确认：交付物（HTML报告 / Excel / 模版手册docx，要哪些）、拆解粒度（逐条全部 / 分组代表）、分类维度（模版套路 / 产品线 / 两者）、是否含投放数据。

### 1. 盘点与抽帧
- 用 `ffprobe` 读每条视频时长/分辨率/帧率，识别是否存在多条"同模版变体"或不同产线（如不同分辨率）。
- 运行 `scripts/extract_keyframes.sh "<视频文件夹>"`，为每条生成 `mix_frames/NN.jpg`（9–12 帧带时间戳拼图）。脚本要点：用 `mktemp -d` 做每条独立临时目录（避免并发/残帧串扰）；大批量分批跑（沙箱单次命令约 45s 超时，每批 ≤6–8 条）。

### 2. 逐帧查看（最关键）
- 用 Read 逐张查看 `mix_frames/NN.jpg`，记录：镜头序列(时间戳→画面→屏幕字幕)、产品/人物/场景、节奏、钩子、CTA、背景风格。
- 识别"同字幕脚本 + 不同 b-roll"的变体组（混剪批量生产的标志）。

### 3. 结构化拆解
- 按 `references/framework.md` 的**内容公式元素与配色**、**创意元素6维**、**模版套路**、**跑量公式**、**共性**、**要素库**框架，对每条与整体做拆解。
- 把结论填进一个 `spec.py`（结构见 `references/spec_schema.md`，可复制 `assets/spec_template.py` 起步）。

### 4. 生成交付物
- 先准备网页内嵌图：把 `mix_frames/*.jpg` 压成 `mix_web/*.jpg`（宽~660、quality~72）。
- 运行 `scripts/build_deliverables.py <spec.py路径> <输出目录> <mix_web目录>`，产出 HTML + 优化版 Excel（7-8 sheets）+（若 spec 里含 TEMPLATES 等）模版手册 docx。该脚本是**参考实现**：可按本次需求增删区块。
- 校验：Excel 用 xlsx 技能的 `recalc.py`（零公式错误）；docx 用 docx 技能的 `validate.py`（All validations PASSED）。HTML 检查卡片数/图片数/无残留 `{占位}`。
- 用 present_files 交付，正文给"最关键发现 + 分类/公式/模版"的简洁总结。

### 4b. （可选）HTML → Excel 回填
当 HTML 报告已经生成且结论经过手动富化后（如补充了背景/风格描述、结构化时间线等），可将 HTML 中的增强结论同步回 Excel：
- 运行 `scripts/enrich_excel_from_html.py <html报告路径> <原始xlsx路径> <输出xlsx路径>`。
- 脚本会解析 HTML 中的视频卡片（背景/风格、内容公式、镜头序列、创意元素等），提取结构化数据，生成与 4 中同结构的优化版 Excel（含跑量公式速查卡、双产线秒级框架等新 sheet）。
- 此步骤适合"先出 HTML 预览 → 人工补充结论 → 回填 Excel 归档"的迭代工作流。

## 参考文件（progressive disclosure）
- `references/framework.md` — 分析框架：内容公式7元素+配色图例、创意元素6维(智投星格式)、四大模版套路、跑量公式(秒级)、共性清单、可替换要素库分类。**做拆解前先读。**
- `references/spec_schema.md` — `spec.py` 数据结构说明（VIDEOS / TEMPLATES / PRODUCT_LINES / COMMONALITIES / RUNNING_FORMULA / LIBRARIES / CATEGORIES 等字段）。
- `references/output_blueprint.md` — HTML/Excel/docx 各自的区块与列结构蓝图（保证多次产出风格一致）。
- `scripts/extract_keyframes.sh` — 批量抽帧+打时间戳+拼图。
- `scripts/build_deliverables.py` — 由 spec 生成 HTML+Excel+docx 的参考生成器（Excel 已升级为优化版 7-8 sheets）。
- `scripts/enrich_excel_from_html.py` — (可选) 从已富化的 HTML 报告回填生成优化版 Excel，适合"先出 HTML → 人工补充 → 回填 Excel"的迭代工作流。
- `assets/spec_template.py` — 可直接填写的 spec 模板（含一条示例）。

## 适用 / 不适用
- 适用：手机/3C/快消等品牌的短视频广告、信息流素材、混剪/TVC 切条；做内容拆解、内容公式、创意拆解、模版提炼、批量生产指导。
- 不适用：只给标题/链接而拿不到视频文件（应先下载或要素材）；需要真实投放数据归因但用户未提供数据时，只做内容侧。
