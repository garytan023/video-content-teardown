# video-content-teardown · 视频内容拆解 · 内容公式 · 模版提炼

> 一个用于 **短视频 / 信息流广告 / 混剪素材** 内容拆解的 Claude / Cowork **Skill**：
> 通过"真实抽帧逐帧查看"（而非只看标题/字幕/ASR），把一个文件夹的视频拆成结构化结论——
> **内容公式、创意元素拆解、双维度分类（模版套路 × 产品线）、跑量公式与共性**，
> 并一键生成 **HTML 报告 + Excel 拆解表 + 可复用模版手册(docx)**。

[![skill](https://img.shields.io/badge/Claude-Skill-c00000)](#) [![license](https://img.shields.io/badge/license-MIT-blue)](LICENSE)

---

## 它解决什么问题

做短视频投放/混剪时，常见痛点是：素材只看标题和字幕、ASR 又经常缺失或乱码（纯音乐片尤甚），导致拆解失真、"无场景"误判、看不出跑量规律。本 skill 把一套**经过实战验证**的方法固化下来：

1. **逐条**：视频特点、素材内容拆解（镜头/字幕秒级序列）、**内容公式**（品牌信息+使用感受+特点描述+适用场景+行动号召+服务优惠，彩色标注）、**创意元素拆解**（在什么场景拍 / 用什么形式呈现 / 宣传什么卖点 6 维）。
2. **分类与提炼**：按 **模版套路 × 产品线** 双维度分类；提炼 **跑量公式** 与 **共性规律**。
3. **可复用模版**：每类套路给出**秒级分镜脚本框架** + **可替换要素库**（话术/卖点/镜头/背景/音乐），支持批量套用产出。
4. **交付**：自包含 HTML 报告 + Excel 拆解表 +（可选）混剪模版手册 docx。

## 核心原则

- **必须真实看画面**：抽帧后逐帧查看画面/屏幕文案/镜头/产品/场景，不依赖标题或 ASR。
- **多帧抽样**：每条 9–12 帧拼成带时间戳的 contact sheet。
- **场景以画面为准**：不默认"无场景"。
- **无数据只做内容与分类**；有投放数据再做表现关联。

## 安装

**方式一：一键安装（推荐）**
下载 [`dist/video-content-teardown.skill`](dist/video-content-teardown.skill) → 在 Claude 桌面端 / Cowork 里打开，点 **Save skill**；或放进 设置 → Capabilities 的 skills 目录。

**方式二：手动**
把 `video-content-teardown/` 整个目录放到你的 skills 目录（含 `SKILL.md`）即可。

## 用法

安装后，在对话里说类似：
> "分析这个文件夹里的混剪视频，做内容拆解和跑量公式" ／ "帮我把这些素材拆成内容公式和创意元素，提炼可批量生产的模版"

skill 会自动触发并按内置工作流执行：

```
盘点&抽帧 → 逐帧查看 → 结构化拆解(填 spec.py) → 一键生成 HTML/Excel/docx → 交付
```

也可直接跑脚本：

```bash
# 1) 批量抽帧 + 时间戳 + 拼图（分批防超时）
bash video-content-teardown/scripts/extract_keyframes.sh "<视频文件夹>" mix_frames 1 8

# 2) 复制并填写 spec（结构见 references/spec_schema.md）
cp video-content-teardown/assets/spec_template.py my_spec.py

# 3) 由 spec 一键生成 HTML + Excel + (有 TEMPLATES 则)模版手册 docx
python3 video-content-teardown/scripts/build_deliverables.py my_spec.py ./out ./mix_web
```

## 仓库结构

```
video-content-teardown/
├── SKILL.md                      # 技能主文件（触发描述 + 工作流）
├── references/
│   ├── framework.md              # 分析框架：内容公式7元素+配色、创意6维、四大套路、跑量公式、共性、要素库
│   ├── spec_schema.md            # spec.py 数据结构说明
│   └── output_blueprint.md       # HTML/Excel/docx 区块与列结构蓝图
├── scripts/
│   ├── extract_keyframes.sh      # 批量抽帧+时间戳+拼图
│   └── build_deliverables.py     # 由 spec 生成 HTML+Excel+docx 的参考实现
└── assets/
    └── spec_template.py          # 可直接填写的 spec 模板（含两种填法示例）
dist/video-content-teardown.skill # 预打包的可安装产物
```

## 四大模版套路（内置）

| 套路 | 名称 | 适用 |
|------|------|------|
| T1 | 利益前置·促销导购型 | 大促/分期/国补，直播间导流 |
| T2 | 工艺美学·旗舰种草型 | 旗舰/新品质感种草 |
| T3 | 情感场景·生活共鸣型 | 情感节点、女性/家庭人群 |
| T4 | 图文海报·极简大促型 | 大促铺量、全产品线低成本覆盖 |

## 依赖

- `ffmpeg` / `ffprobe`、ImageMagick（`montage`/`convert`）— 抽帧拼图
- Python：`openpyxl`（Excel）、`python-docx`（docx）
- Claude 端建议配合 `xlsx` 技能的 `recalc.py`、`docx` 技能的 `validate.py` 做交付物校验

## License

[MIT](LICENSE) · 方法论与脚本可自由使用与修改。示例话术/卖点仅为演示。
