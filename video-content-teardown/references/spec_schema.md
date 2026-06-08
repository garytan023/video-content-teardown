# spec.py 数据结构

`build_deliverables.py` 会 import 一个 `spec.py`（路径由命令行传入），读取以下模块级变量。
**只有 VIDEOS 必填**；其余区块缺省即在交付物里跳过。复制 `assets/spec_template.py` 起步。

## 顶层字段

| 变量 | 类型 | 说明 |
|------|------|------|
| `TITLE` | str | 报告主标题 |
| `SUBTITLE` | str | 副标题/一句话说明 |
| `METHOD` | str | 方法说明（抽帧+逐帧查看…） |
| `VIDEOS` | list[dict] | **必填**，逐条数据，见下 |
| `COMMONALITIES` | list[str] | 共性规律 / 关键发现（可选） |
| `RUNNING_FORMULA` | dict | 跑量公式：`core`(str)、`chips`([(type,text)])、`sec15`([(时间,环节,内容,节奏)])、`sec6`([(位置,环节,内容)])（可选） |
| `TEMPLATES` | list[dict] | 模版套路（可选，有则生成 docx 手册的套路章 & HTML 套路卡） |
| `PRODUCT_LINES` | list[dict] | 产品线打法（可选） |
| `LIBRARIES` | dict[str,list[str]] | 可替换要素库（可选） |
| `CATEGORIES` | list[dict] | 类别总结（可选，用于"内容公式"型分类总结，如商务/产品展示/节日） |

## VIDEOS 每条 dict（字段按需，存在才渲染）

必备：`no`(int)、`name`(str，视频名/产品)、`formula`([(type,text)]，type 见 framework.md 配色表)。
可选：
- `prod` / `line`：产品 / 产品线；`dur`、`res`：时长、分辨率
- `tpl`：模版套路 id（如 "T1"，需在 TPL 里有名）；`sibling`：同脚本变体说明（"与#3同脚本"/"独立"）
- `feat`：视频特点一句话；`bg`：背景/风格
- `shots`：`[(标签, 子标签, 文案), ...]` 或 `[(标签, 文案)]` —— 镜头/字幕序列（秒级）
- `creative`：dict，6维拆解 `{在什么场景拍, 用什么形式呈现, 产品功效, 适用人群, 适用场景, 用户痛点, 优惠活动, 产品卖点}`
- `points` / `price` / `cta`：核心卖点 / 价格利益 / 行动号召（一行式）
- `metrics`：dict（如 `{互动量, 传播指数, GPM, 销售额}`）；`perf`：表现评级 —— 有投放数据时才填
- `insight`：看点结论

> 渲染逻辑：有 `shots` 渲染镜头序列表；有 `creative` 渲染6维创意拆解表；有 `metrics` 渲染数据徽章；有 `points/price/cta` 渲染一行 KV。两种任务（逐条内容公式 / 混剪模版）都用这一套，差异只在填哪些可选字段。

## TPL（套路 id→名）与 TPL_COLOR（id→#hex）
可在 spec 顶部定义 `TPL={"T1":"利益前置·促销导购型",...}`、`TPL_COLOR={"T1":"#e65100",...}`；缺省用内置 4 套路。

## TEMPLATES 每条 dict
`id, name, color(#hex), videos, count, when(适用场景), feature(特征), formula([(type,text)]), sec([(时间/位置, 拍什么+写什么字幕)]), swap(批量替换产出方法)`

## PRODUCT_LINES 每条 dict
`line, videos, model(定位), points(卖点), price(价格利益), tpl(常用模版), note(打法要点)`

## CATEGORIES 每条 dict（"内容公式"型分类总结用）
`name, color(#hex), videos, count, best(最佳表现), formula_std(str), formula_chips([(type,text)]), creative(dict), data(数据结论), gap(缺口/建议)`

## 图片
逐条关键帧拼图放在传给脚本的 `<mix_web目录>`，命名 `NN.jpg`（NN=视频 no 两位，如 `01.jpg`）。脚本自动 base64 内嵌进 HTML。
