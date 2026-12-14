---
name: academic-blue-ppt
description: >-
  Use this skill whenever the user asks to create, design, format, or convert
  academic literature-review, group-meeting, thesis-defense, or research-progress
  PowerPoint (.pptx) presentations in the blue-white academic standard (deep navy
  navigation chrome, assertion-evidence action titles, figure-first layouts,
  blue bold quantitative callouts, and bottom-right page badges).
---

# Academic Blue-White PPT (`academic-blue-ppt`)

Build editable, publication-grade 16:9 PowerPoint decks (`.pptx`) modeled on the clean blue-white academic journal-club standard: persistent top section navigation bar, assertion-evidence action titles with a blue target node, aspect-ratio-safe scientific figures, restrained text density, inline blue-bold numeric highlights, and automated layout auditing + visual preview.

## Core Design Principles

1. **Assertion-Evidence Titles (结论型标题)**: Every content slide title is a single-line declarative takeaway or core research question (e.g., `原发灶的免疫特征能预测转移灶的治疗应答吗？`), never a vague label like `实验结果`.
2. **Figure-First Evidence (图表主导、先图后文)**: Scientific figures occupy 50%–65% of the canvas area. Every figure is framed cleanly with a pill tag (`图 1e`, `扩展图 2e`, `Fig. 3a`) and placed at its natural aspect ratio without stretching.
3. **Inline Quantitative Highlights (蓝色加粗高亮)**: Use `==text==` in JSON strings to render key metrics, sample sizes, and decisive conclusions in `#1E5CC6` bold (`Microsoft YaHei`). Use `**text**` for dark navy (`#0F274A`) bold lead-ins.
4. **Restrained Density (克制信息密度)**: Keep 2–4 concise points per card or column, avoid full-paragraph walls of text, and move detailed oral narration into `notes` (PowerPoint Speaker Notes).
5. **Persistent Spatial Orientation (导航与页码锚点)**: Every content slide shares the `#EBF1FA` top navigation strip with a `#163B70` rounded active pill and a `#163B70` bottom-right page number badge.

See [references/design-system.md](./references/design-system.md) for exact hex tokens, coordinates, and typography, and [references/deck-schema.md](./references/deck-schema.md) for the full JSON schema.

## 5-Step Workflow

### Step 1: Extract & Prepare High-DPI Figures
If the source is a paper PDF, render pages or crop normalized figure boxes (`x0, y0, x1, y1` in `[0, 1]`) at 300 DPI:
```bash
python scripts/extract_pdf_figures.py paper.pdf output_assets/ --pages 2,3,5 --dpi 300
# Or crop a specific region on page 3 (1-indexed):
python scripts/extract_pdf_figures.py paper.pdf output_assets/ --crop 3:0.08,0.12,0.92,0.55:fig_1e.png --dpi 300
```

### Step 2: Author `deck_spec.json`
Create a JSON specification following [references/deck-schema.md](./references/deck-schema.md). Pick layouts from the table below so adjacent slides maintain visual variety:

| Layout Name | When to Use |
| :--- | :--- |
| `cover` | Title slide with category pill, main title, subtitle, and presenter/advisor/date metadata |
| `toc` | Section overview with left `#163B70` vertical `目录 / CONTENTS` band and numbered `01`–`0N` rows |
| `top_summary_hero_figure` | Research question or motivation slide: 3 concise top columns above one wide panoramic figure + bottom caption strip |
| `left_figure_right_cards` | Cohort/workflow/method slide: large left figure + 2–3 stacked right white cards with tag pills and blue-bold key numbers |
| `left_figure_right_accent_list` | Pipeline/mechanism breakdown: large left figure + right panel with tag, lead heading, and vertical-blue-bar items |
| `dual_figure_compare` | Two-panel result comparison: side-by-side figures (custom `split_ratio`), figure tag pills, bold subheadings, optional `#E3EEFC` callout box |
| `three_col_takeaways` | Synthesis/conclusion/outlook: 3 numbered (`01`/`02`/`03`) cards + full-width `#E3EEFC` bottom takeaway banner |
| `data_table_and_figure` | Quantitative ablation or parameter comparison: left native editable PowerPoint table + right figure or takeaway card |

### Step 3: Build Editable `.pptx`
```bash
python scripts/build_ppt.py deck_spec.json output_deck.pptx
```

### Step 4: Structural & Overflow Audit
Run the automated checker to catch out-of-bounds shapes, missing images, empty textboxes, potential text overflow, or missing speaker notes:
```bash
python scripts/audit_ppt.py output_deck.pptx
```
Fix any warnings or errors in `deck_spec.json` and rebuild before rendering previews.

### Step 5: Render & Visually Inspect Every Slide
Export slides to PNG via PowerPoint/WPS COM + PyMuPDF and inspect every PNG with `read_file`:
```bash
python scripts/render_preview.py output_deck.pptx preview_dir/
```
Verify:
- Zero text clipping or overlapping shapes;
- Active navigation pill aligns cleanly over the current section;
- Figures remain crisp and unstretched;
- Bottom-right page badge matches the slide number.

## Hard Quality Guardrails
- **Title budget**: Max ~26 Chinese characters (single line at `21.5 pt`).
- **Card/column bullet budget**: Keep each paragraph concise (`<= 45` Chinese characters per line block) so line wrapping never overflows card height.
- **No stretched images**: Always let `place_image_fit` preserve aspect ratio via `PIL.Image`.
- **Speaker notes required**: Populate `notes` on every content slide for rehearsal and defense readiness.
