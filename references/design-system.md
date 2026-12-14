# Academic Blue-White Design System

Exact visual specification reverse-engineered from the reference academic presentation video.

## 1. Canvas & Grid
- **Aspect Ratio**: 16:9 widescreen (`13.333 in × 7.500 in`)
- **Outer Margin (Left / Right)**: `0.50 in` (usable content width `12.333 in`)
- **Top Nav Strip**: `y = 0.00 .. 0.58 in` (full width `13.333 in`)
- **Title Row**: `y = 0.72 .. 1.24 in`
- **Main Content Zone**: `y = 1.38 .. 6.86 in`
- **Footer Zone**: `y = 6.96 .. 7.36 in`

## 2. Color Palette

| Token | Hex | RGB | Role |
| :--- | :--- | :--- | :--- |
| `CANVAS_BG` | `#F5F8FC` | `(245, 248, 252)` | Content slide background |
| `TOC_BG` | `#FFFFFF` | `(255, 255, 255)` | TOC right panel & card fill |
| `NAVY_PRIMARY` | `#163B70` | `(22, 59, 112)` | TOC left band, active nav pill, `01`–`04` badges, footer page badge |
| `NAVY_DARK` | `#0F274A` | `(15, 39, 74)` | Action titles, bold card subheadings, `**bold**` text |
| `BLUE_ACCENT` | `#1E5CC6` | `(30, 92, 198)` | Title circular target node, vertical `|` accent bars, `==highlight==` text, key stat headlines |
| `NAV_STRIP_BG` | `#EBF1FA` | `(235, 241, 250)` | Top navigation strip fill |
| `NAV_TEXT_MUTED` | `#3B4D6B` | `(59, 77, 107)` | Inactive top nav tab labels |
| `CALLOUT_BG` | `#E3EEFC` | `(227, 238, 252)` | Highlighted insight callout banner |
| `TAG_BG` | `#E8EFFA` | `(232, 239, 250)` | Figure tag pill background (`图 1e`, `扩展图 2e`, etc.) |
| `CARD_BORDER` | `#DCE5F2` | `(220, 229, 242)` | Card and figure frame `0.75 pt` border |
| `DIVIDER` | `#D2DCEB` | `(210, 220, 235)` | Hairline dividers (nav bottom, TOC rows, column separators) |
| `TEXT_BODY` | `#2B3445` | `(43, 52, 69)` | Standard body copy |
| `TEXT_MUTED` | `#5E6E85` | `(94, 110, 133)` | Captions, metadata, TOC page numbers |
| `WHITE` | `#FFFFFF` | `(255, 255, 255)` | Text on navy pills, inner node dot, card fill |

## 3. Typography (`Microsoft YaHei`)

| Element | Size | Weight | Color |
| :--- | :--- | :--- | :--- |
| Cover main title | `32 pt` | Bold | `#0F274A` |
| Cover subtitle | `16 pt` | Regular | `#3B4D6B` |
| TOC vertical `目录` | `42 pt` | Bold | `#FFFFFF` |
| TOC `CONTENTS` | `13 pt` | Regular | `#B8CBE8` |
| TOC section item | `20 pt` | Bold | `#0F274A` |
| Top nav tab (active / inactive) | `13 pt` | Bold / Regular | `#FFFFFF` / `#3B4D6B` |
| Action title | `21.5 pt` | Bold | `#0F274A` |
| Card / column subheading | `14 pt` | Bold | `#0F274A` |
| Key numeric headline (`is_stat`) | `15 pt` | Bold | `#1E5CC6` |
| Standard body / bullet | `12 pt`–`13 pt` | Regular (inline bold/blue) | `#2B3445` |
| Tag pill (`图 1e`) | `10.5 pt` | Bold | `#163B70` |
| Bottom caption / footnote | `11 pt` | Regular | `#5E6E85` |
| Footer page badge | `11 pt` | Bold | `#FFFFFF` |

## 4. Chrome Geometry Details
- **Top Navigation Bar**:
  - Background rectangle `(0, 0, 13.333, 0.58)` filled with `NAV_STRIP_BG` (`#EBF1FA`).
  - Bottom hairline `(0, 0.57, 13.333, 0.012)` filled with `DIVIDER` (`#D2DCEB`).
  - `N` equal tabs spanning `x = 0.50 .. 12.833` (`tab_w = 12.333 / N`).
  - Active tab renders a centered rounded rectangle (`w = min(tab_w - 0.16, max(2.15, text_est_w))`, `h = 0.40 in`, `y = 0.09 in`, `adjustments[0] = 0.5`) in `NAVY_PRIMARY` (`#163B70`) with bold white `13 pt` text.
- **Action Title Node**:
  - Outer circle: `x = 0.50 in`, `y = 0.85 in`, diameter `0.22 in`, filled `BLUE_ACCENT` (`#1E5CC6`), no line.
  - Inner dot: centered inside outer circle, diameter `0.085 in`, filled `WHITE` (`#FFFFFF`), no line.
  - Title textbox: `x = 0.82 in`, `y = 0.72 in`, `w = 12.01 in`, `h = 0.48 in`, vertically centered.
- **Footer Page Badge**:
  - Rounded rectangle at `x = 12.46 in`, `y = 7.03 in`, `w = 0.42 in`, `h = 0.30 in`, `adjustments[0] = 0.25`, filled `NAVY_PRIMARY` (`#163B70`), centered bold white `11 pt` integer page number.

## 5. Visual Anti-Patterns to Avoid
- Never stretch or crop a scientific figure blindly via fixed `width` and `height`—always scale proportionally inside its container.
- Never place dark text directly on a dark blue fill or low-contrast tinted box.
- Never stack more than 3 cards vertically in the right column (`left_figure_right_cards`) or exceed 3 short lines per card item.
- Never leave a content slide without a `notes` entry.
