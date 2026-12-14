# Deck JSON Schema (`deck_spec.json`)

Every deck is defined as a single JSON object with top-level metadata and an ordered `slides` array.

## Top-Level Structure

```json
{
  "title": "Deck Title",
  "sections": ["研究背景和意义", "研究方法和内容", "研究结果", "总结和讨论"],
  "asset_base": "assets",
  "slides": [ ... ]
}
```

- `sections` (array of strings, 3–6 items): Defines the persistent top navigation tabs across all content slides and should match the TOC items.
- `asset_base` (string, optional): Relative directory (resolved relative to the JSON file's directory) for resolving image paths in slides.

## Inline Rich Text Markup

Any text field rendered via `add_rich_paragraph` supports:
- `==blue bold==` -> `#1E5CC6` bold (`Microsoft YaHei`) for quantitative metrics, percentages, sample sizes, and key takeaways.
- `**navy bold**` -> `#0F274A` bold for term lead-ins.

---

## Slide Layouts (8 Types)

Common optional fields on every slide:
- `page_num` (int): Explicit page badge number (defaults to 1-based slide index).
- `source` (string): Subtle bottom-left citation/DOI line (`9.5 pt` muted) on content slides.
- `notes` (string): Speaker notes embedded into PowerPoint's Notes pane.

### 1. `cover`
```json
{
  "layout": "cover",
  "badge": "文献汇报 · JOURNAL CLUB",
  "logo": "optional_logo.png",
  "title": "主标题（可含换行）",
  "subtitle": "副标题 / 论文英文原标题或期刊年份",
  "meta": [
    {"label": "汇报人", "value": "汇报人姓名"},
    {"label": "指导教师", "value": "指导教师姓名"},
    {"label": "来源期刊", "value": "Nature Cancer (2025)"}
  ],
  "notes": "..."
}
```

### 2. `toc`
```json
{
  "layout": "toc",
  "cn_title": "目录",
  "en_title": "CONTENTS",
  "items": [
    {"num": "01", "title": "研究背景和意义", "page": "03"},
    {"num": "02", "title": "研究方法和内容", "page": "04"}
  ],
  "notes": "..."
}
```

### 3. `top_summary_hero_figure`
```json
{
  "layout": "top_summary_hero_figure",
  "active_section": "研究背景和意义",
  "title": "原发灶的免疫特征能预测转移灶的治疗应答吗？",
  "columns": [
    {"text": "转移灶的应答标志物仍不明确。\n患者的纵向配对样本也较少。"},
    {"text": "既往研究发现，原发灶的细胞分布不同。\n==免疫细胞与肿瘤细胞的混合程度可区分种类。=="},
    {"text": "研究者追踪了原发灶和转移灶。\n==免疫治疗前后，哪些空间特征与应答有关？=="}
  ],
  "figure": {
    "path": "fig_1e_regions.png",
    "tag": "图 1e",
    "caption_title": "同一组织切片的不同区域",
    "caption_text": "癌巢和间质各自分为核心与边缘。"
  },
  "notes": "..."
}
```

### 4. `left_figure_right_cards`
```json
{
  "layout": "left_figure_right_cards",
  "active_section": "研究方法和内容",
  "title": "TONIC 试验：在四个时间点追踪肿瘤微环境",
  "figure": {"path": "fig_1ac_tonic.png"},
  "cards": [
    {
      "tag": "图 1a",
      "items": [
        {"text": "==103 名转移性三阴性乳腺癌患者==", "is_stat": true},
        {"text": "接受抗 PD-1 抗体纳武利尤单抗治疗。\n治疗中活检取自用药三周期后。"},
        {"text": "==101 人提供 270 份多重成像样本==", "is_stat": true}
      ]
    },
    {
      "tag": "图 1c",
      "items": [
        {"text": "**原发灶 59 份，转移灶基线 79 份；**\n**诱导后、用药前 70 份，用药中 62 份。**"},
        {"text": "应答组：最佳总体疗效为完全缓解\n或部分缓解，按 RECIST 和 iRECIST 评估。"}
      ]
    }
  ],
  "notes": "..."
}
```

### 5. `left_figure_right_accent_list`
```json
{
  "layout": "left_figure_right_accent_list",
  "active_section": "研究方法和内容",
  "title": "SpaceCat 从多重成像中提取 903 项微环境特征",
  "figure": {"path": "fig_2a_spacecat.png"},
  "panel": {
    "top_figure": "optional_secondary_fig.png",
    "top_figure_h": 1.85,
    "top_figure_caption": "可选顶部辅图说明",
    "tag": "图 2a",
    "heading": "多重离子束成像 (MIBI)",
    "subtitle": "记录细胞类型、位置和功能状态。",
    "items": [
      {"title": "全图与分区分别计算", "body": "覆盖核心和边缘、间质边缘和核心，\n同一项特征可在不同区域间比较。"},
      {"title": "细胞密度与功能状态", "body": "比较不同区域的免疫细胞构成，\n并区分细胞中的表型差异。"},
      {"title": "邻域多样性", "body": "比较每个细胞周围的细胞类型，\n评估局部邻域的多样性。"}
    ]
  },
  "notes": "..."
}
```

### 6. `dual_figure_compare`
```json
{
  "layout": "dual_figure_compare",
  "active_section": "研究结果",
  "title": "主要细胞构成相近，间质边缘 T 细胞与癌细胞之比升高",
  "split_ratio": [0.47, 0.53],
  "left": {
    "figure": "fig_ext2e_counts.png",
    "tags": ["扩展图 2e"],
    "heading": "主要细胞谱系的构成相近",
    "paragraphs": [
      "转移灶基线 79 份，治疗中 62 份。\n细分为 22 类细胞，结果仍相近。"
    ]
  },
  "right": {
    "figure": "fig_ext5bd_ratios.png",
    "tags": ["扩展图 5b-d"],
    "heading": "间质边缘的 T 细胞与癌细胞之比升高",
    "callout": "与基线相比，治疗中的比值显著升高，这一变化不限于应答者。",
    "paragraphs": [
      "**CD45RO 阳性比例和巨噬细胞邻域多样性**\n在两个时间点间没有明显分离。"
    ]
  },
  "notes": "..."
}
```

### 7. `three_col_takeaways`
```json
{
  "layout": "three_col_takeaways",
  "active_section": "总结和讨论",
  "title": "空间分区特征与治疗中动态监测显著提升疗效预测力",
  "cards": [
    {"num": "01", "title": "核心结论一", "bullets": ["要点 A", "要点 B"]},
    {"num": "02", "title": "核心结论二", "bullets": ["要点 A", "要点 B"]},
    {"num": "03", "title": "核心结论三", "bullets": ["要点 A", "要点 B"]}
  ],
  "banner": {
    "tag": "方法学启示",
    "text": "高亮总结文字，支持 ==蓝色加粗==。"
  },
  "notes": "..."
}
```

### 8. `data_table_and_figure`
```json
{
  "layout": "data_table_and_figure",
  "active_section": "研究结果",
  "title": "量化对比标题",
  "table": {
    "tag": "表 1",
    "headers": ["指标", "原发灶", "治疗中转移灶"],
    "rows": [["AUC", "0.58", "0.90"]],
    "highlight_row": 0
  },
  "right": {
    "figure": "fig.png",
    "tag": "图 X",
    "heading": "右侧解读标题",
    "paragraphs": ["简洁文字，支持 ==高亮==。"]
  },
  "notes": "..."
}
```
