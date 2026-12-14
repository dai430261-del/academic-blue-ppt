# Academic Blue-White PPT (`academic-blue-ppt`)

面向文献汇报、组会科研进展与学术答辩的 **蓝白学术风可编辑 PPT Agent Skill**（兼容 Antigravity / Codex / Claude Code 等支持 `SKILL.md` 的智能体）。

An Agent Skill (`SKILL.md` + `python-pptx` engine + automated overflow audit + visual preview) for generating clean, publication-grade 16:9 blue-white academic presentations.

---

## 核心视觉规范 · Design Highlights

- **全局进度导航条**：顶部 `#EBF1FA` 通栏导航 + 当前章节深蓝圆角胶囊（`#163B70`）+ 右下角深蓝页码徽章 + 左下角轻量文献 DOI 来源。
- **结论型动作标题（Assertion-Evidence）**：每页标题前带蓝色同心靶点图标（`#1E5CC6`），直接陈述科学问题或核心结论。
- **图表主导 & 原比例适配**：科学配图占画布 50%–65%，通过 `PIL.Image` 读取真实宽高比缩放居中，杜绝图像拉伸变形。
- **蓝色加粗定量高亮**：支持 `==数值/核心结论==` 自动渲染为 `#1E5CC6` 加粗字体，`**关键词**` 渲染为 `#0F274A` 加粗，配套浅蓝强调横幅（`#E3EEFC`）。
- **8 种内建科研版式**：`cover`、`toc`、`top_summary_hero_figure`、`left_figure_right_cards`、`left_figure_right_accent_list`、`dual_figure_compare`、`three_col_takeaways`、`data_table_and_figure`。

---

## 预览效果 · Preview Gallery

| 目录页 (`toc`) | 顶三栏+全景图 (`top_summary_hero_figure`) |
| :---: | :---: |
| ![TOC](examples/preview/slide_02.png) | ![Top Summary Hero](examples/preview/slide_03.png) |

| 左图右卡片 (`left_figure_right_cards`) | 双图对照 (`dual_figure_compare`) |
| :---: | :---: |
| ![Left Fig Right Cards](examples/preview/slide_04.png) | ![Dual Compare](examples/preview/slide_07.png) |

---

## 快速安装 · Install for AI Agents

将本仓库克隆到你所在项目或全局的 `.agents/skills/`（或 `.claude/skills/`）目录下即可被智能体自动发现：

```bash
# 1. 克隆到本地工作区 skills 目录
git clone https://github.com/dai430261-del/academic-blue-ppt.git .agents/skills/academic-blue-ppt

# 2. 安装 Python 依赖
pip install -r .agents/skills/academic-blue-ppt/requirements.txt
```

---

## 工作流命令 · CLI Usage

```bash
# 1) 从论文 PDF 裁剪高分辨率插图（300 DPI）
python scripts/extract_pdf_figures.py paper.pdf assets/ --pages 2,3 --dpi 300
python scripts/extract_pdf_figures.py paper.pdf assets/ --crop 3:0.08,0.12,0.92,0.55:fig_1e.png --dpi 300

# 2) 根据 deck_spec.json 生成可编辑 16:9 .pptx（附演讲者备注）
python scripts/build_ppt.py deck_spec.json output.pptx

# 3) 自动化结构与文本溢出审计
python scripts/audit_ppt.py output.pptx

# 4) 导出逐页高清 PNG 预览用于视觉验收（Windows 自动调用 PowerPoint COM，无 COM 环境自动回退 Pillow 渲染）
python scripts/render_preview.py output.pptx preview/
```

---

## 目录结构 · Structure

```text
academic-blue-ppt/
├── SKILL.md                  # Agent 触发规则与 5 步工作流说明
├── requirements.txt          # Python 依赖清单
├── references/
│   ├── design-system.md      # 完整色板、字号、坐标网格与视觉红线
│   └── deck-schema.md        # 8 种版式的 JSON 数据结构规范
├── scripts/
│   ├── build_ppt.py          # 核心 python-pptx 构建引擎
│   ├── extract_pdf_figures.py# PDF 高清页面/区域切图工具
│   ├── audit_ppt.py          # 越界/缺图/文本溢出/备注审计脚本
│   └── render_preview.py     # PowerPoint COM / Pillow 双引擎 PNG 预览器
└── examples/
    ├── generate_demo_figures.py
    ├── tonic_spacecat_spec.json
    ├── TONIC_SpaceCat_Replica.pptx
    ├── assets/
    └── preview/
```
