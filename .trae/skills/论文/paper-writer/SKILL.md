---
name: "paper-writer"
description: "Provides specialized guidance on Chinese business academic paper formatting and analysis image generation. Unique features include detailed Chinese paper formatting standards (FangSong font, margins) and academic image creation specifications."
---

# Business Paper Writer

This skill retains two unique components not covered by other paper skills:

## 1. Chinese Academic Paper Formatting Standards (中文论文格式规范)

### Page Setup
- **Paper Size**: A4 (210mm × 297mm)
- **Margins**:
  - Top/Bottom: 2.24 cm
  - Left: 2.67 cm
  - Right: 2.57 cm

### Fonts
- **Chinese Text**: 仿宋 (FangSong) for ALL text (body and headings)
- **English/Numbers**: 仿宋 (FangSong)
- **Font Sizes**:
  - Paper Title: 22pt 仿宋 bold centered
  - All Headings (all levels): 小四 (12pt) 仿宋
  - Body Text: 小四 (12pt) 仿宋

### Heading Bold Rules
- **Major section headings** (一、二、三、四...): **bold**
- **Sub-section headings** （一）（二）（三）...: **not bold**
- **Sub-sub-section headings** 1、2、3...: **not bold**

### Paragraph Formatting
- **Line Spacing**: 1.5x for ALL text
- **Indentation**: Body text first line indent 2 characters
- **Alignment**: Paper title center, body justify, headings left

### Page Numbers
- Arabic numerals from first page of main body
- Cover/declaration: no numbers
- Abstract/TOC: Roman numerals
- Main body: Arabic numerals

### Quick Reference

| Element | Specification |
|---------|--------------|
| Chinese Font | 仿宋 (all text) |
| English/Numbers | 仿宋 |
| Body Size | 小四 (12pt) |
| Paper Title | 22pt bold centered |
| Major Headings | 小四 bold |
| Sub-Headings | 小四 regular |
| Line Spacing | 1.5x |
| Body Indent | 2 characters |
| Margins | T/B: 2.24cm, L: 2.67cm, R: 2.57cm |

---

## 2. Analysis Image Generation Standards (分析图片制作规范)

### Image Naming
- Filename MUST equal image title
- Format: `[图片名字].png`
- Example: `用户增长趋势.png`

### Image Text Rules
- **Forbidden**: Do NOT embed image title inside the image
- **Allowed**: Axis labels, legends, data annotations, units

### Image Dimensions

| Property | Rule |
|-----------|------|
| Aspect Ratio | 1:1 (square) |
| Recommended | 1200 × 1200 pixels |
| Minimum | 800 × 800 pixels |
| DPI | ≥ 300 |

### Data Annotations

| Property | Rule |
|-----------|------|
| Scope | Every data point must be annotated |
| Content | Raw values (add % if needed) |
| Position | Above/inside/beside points (auto-avoid) |
| Format | Integers as integers, decimals to 2 places |

**Examples**:
- Bar chart: Show `42` at bar top
- Line chart: Show `15.3%` beside each point
- Pie chart: Show `25%` inside/outside each sector

### Image Style

| Property | Rule |
|-----------|------|
| Style | Professional, academic, clean |
| Colors | Low-saturation business palette |
| Fonts | Sans-serif (Arial/Microsoft YaHei/Helvetica) |
| Background | White or transparent |
| Grid | Light gray (#E0E0E0), optional |
| Border | None or very thin |

### Supported Chart Types

**Basic Types**:
- Line chart (time series, trends)
- Bar chart (category comparison)
- Pie chart (proportions)
- Scatter plot (correlation)
- Heatmap (density)

**Academic Types**:
- Box plot (outlier detection)
- Error bar chart (experimental comparison)
- CDF (cumulative distribution)
