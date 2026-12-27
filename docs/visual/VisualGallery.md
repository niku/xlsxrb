# Visual Examples Gallery

This gallery showcases `xlsxrb` DSL usage side-by-side with the visual rendering in LibreOffice Calc.

> [!TIP]
> **Interactive WebAssembly Playground**: Experiment with `xlsxrb` directly in your browser. Open the [WebAssembly Live Playground](../preview.html) to run Ruby code and preview spreadsheets rendered in LibreOffice Calc without local installation.

[◄ Back to README](../../README.md)

## Capability Overview

<div id="galleryFilterBar" class="gallery-filter-bar"></div>

### Fundamentals & Data Types

<div class="gallery-grid" data-category="Fundamentals &amp; Data Types">
<div class="gallery-card" data-name="basic_data" data-title="Basic Data" data-category="Fundamentals &amp; Data Types" data-desc="Demonstrates simple tabular data writing with basic Ruby types (Strings, Numbers, Dates, Booleans).">
<a class="gallery-card-thumb" href="#basic-data"><img src="../../test/visual/baselines/basic_data/page-1.png" alt="Basic Data" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#basic-data">Basic Data</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#basic-data">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=basic_data">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_numbers" data-title="Cell Numbers" data-category="Fundamentals &amp; Data Types" data-desc="Demonstrates custom formatting for integers, floating point numbers, currencies, and percentages.">
<a class="gallery-card-thumb" href="#cell-numbers"><img src="../../test/visual/baselines/cell_numbers/page-1.png" alt="Cell Numbers" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-numbers">Cell Numbers</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-numbers">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_numbers">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_dates" data-title="Cell Dates" data-category="Fundamentals &amp; Data Types" data-desc="Demonstrates dates serialized natively and formatted with standard or custom format strings.">
<a class="gallery-card-thumb" href="#cell-dates"><img src="../../test/visual/baselines/cell_dates/page-1.png" alt="Cell Dates" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-dates">Cell Dates</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-dates">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_dates">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_times" data-title="Cell Times" data-category="Fundamentals &amp; Data Types" data-desc="Demonstrates timestamp values serialized natively and formatted showing hours, minutes, and seconds.">
<a class="gallery-card-thumb" href="#cell-times"><img src="../../test/visual/baselines/cell_times/page-1.png" alt="Cell Times" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-times">Cell Times</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-times">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_times">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_booleans" data-title="Cell Booleans" data-category="Fundamentals &amp; Data Types" data-desc="Demonstrates boolean values serialized and rendered.">
<a class="gallery-card-thumb" href="#cell-booleans"><img src="../../test/visual/baselines/cell_booleans/page-1.png" alt="Cell Booleans" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-booleans">Cell Booleans</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-booleans">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_booleans">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_rich_text" data-title="Cell Rich Text" data-category="Fundamentals &amp; Data Types" data-desc="Demonstrates Rich Text cells with multiple font weights, styles, and colors in a single cell.">
<a class="gallery-card-thumb" href="#cell-rich-text"><img src="../../test/visual/baselines/cell_rich_text/page-1.png" alt="Cell Rich Text" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-rich-text">Cell Rich Text</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-rich-text">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_rich_text">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_formulas" data-title="Cell Formulas" data-category="Fundamentals &amp; Data Types" data-desc="Demonstrates standard spreadsheet calculations and formulas (SUM, AVERAGE).">
<a class="gallery-card-thumb" href="#cell-formulas"><img src="../../test/visual/baselines/cell_formulas/page-1.png" alt="Cell Formulas" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-formulas">Cell Formulas</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-formulas">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_formulas">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="japanese_text" data-title="Japanese Text" data-category="Fundamentals &amp; Data Types" data-desc="Demonstrates writing multi-byte Japanese text and setting appropriate Japanese font names (e.g., Noto Sans CJK JP).">
<a class="gallery-card-thumb" href="#japanese-text"><img src="../../test/visual/baselines/japanese_text/page-1.png" alt="Japanese Text" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#japanese-text">Japanese Text</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#japanese-text">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=japanese_text">Live Playground</a>
</div>
</div>
</div>
</div>

### Styles & Formatting

<div class="gallery-grid" data-category="Styles &amp; Formatting">
<div class="gallery-card" data-name="styles_fonts_fills" data-title="Styles Fonts Fills" data-category="Styles &amp; Formatting" data-desc="Demonstrates cell formatting, including custom font sizing, bold/italic text, custom text colors, and background fill colors.">
<a class="gallery-card-thumb" href="#styles-fonts-fills"><img src="../../test/visual/baselines/styles_fonts_fills/page-1.png" alt="Styles Fonts Fills" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#styles-fonts-fills">Styles Fonts Fills</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#styles-fonts-fills">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=styles_fonts_fills">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="styles_named_cell_styles" data-title="Styles Named Cell Styles" data-category="Styles &amp; Formatting" data-desc="Demonstrates workbook-level named cell styles (&lt;cellStyles&gt; / &lt;cellStyleXfs&gt;) defined with WorkbookBuilder#cell_style and StreamWriter#cell_style.">
<a class="gallery-card-thumb" href="#styles-named-cell-styles"><img src="../../test/visual/baselines/styles_named_cell_styles/page-1.png" alt="Styles Named Cell Styles" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#styles-named-cell-styles">Styles Named Cell Styles</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#styles-named-cell-styles">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=styles_named_cell_styles">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="styles_font_decorations" data-title="Styles Font Decorations" data-category="Styles &amp; Formatting" data-desc="Demonstrates extended font decorations (outline, shadow, condense, extend) configured on StyleBuilder.">
<a class="gallery-card-thumb" href="#styles-font-decorations"><img src="../../test/visual/baselines/styles_font_decorations/page-1.png" alt="Styles Font Decorations" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#styles-font-decorations">Styles Font Decorations</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#styles-font-decorations">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=styles_font_decorations">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="column_styles" data-title="Column Styles" data-category="Styles &amp; Formatting" data-desc="Demonstrates setting default cell styles and number formats at the column level so data rows automatically inherit them without per-cell style mapping.">
<a class="gallery-card-thumb" href="#column-styles"><img src="../../test/visual/baselines/column_styles/page-1.png" alt="Column Styles" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#column-styles">Column Styles</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#column-styles">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=column_styles">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="fonts" data-title="Fonts" data-category="Styles &amp; Formatting" data-desc="Demonstrates cell fonts properties (Arial, Georgia, Courier New, Times New Roman, Tahoma, sizes 10pt/16pt/24pt, red/green/blue colors, bold/italic/underline/double underline/strike-through styles, superscript/subscript).">
<a class="gallery-card-thumb" href="#fonts"><img src="../../test/visual/baselines/fonts/page-1.png" alt="Fonts" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#fonts">Fonts</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#fonts">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=fonts">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="borders" data-title="Borders" data-category="Styles &amp; Formatting" data-desc="Demonstrates border styles (thin, medium, thick, hair, dashed, medium dashed, dotted, double, dash-dot, medium dash-dot, dash-dot-dot, slanted, and diagonal cross borders) applied to cell ranges.">
<a class="gallery-card-thumb" href="#borders"><img src="../../test/visual/baselines/borders/page-1.png" alt="Borders" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#borders">Borders</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#borders">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=borders">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="fill_solid_colors" data-title="Fill Solid Colors" data-category="Styles &amp; Formatting" data-desc="Demonstrates solid cell background fill colors.">
<a class="gallery-card-thumb" href="#fill-solid-colors"><img src="../../test/visual/baselines/fill_solid_colors/page-1.png" alt="Fill Solid Colors" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#fill-solid-colors">Fill Solid Colors</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#fill-solid-colors">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=fill_solid_colors">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="fill_patterns" data-title="Fill Patterns" data-category="Styles &amp; Formatting" data-desc="Demonstrates standard pattern fills (darkGray, darkGrid) in cell backgrounds.">
<a class="gallery-card-thumb" href="#fill-patterns"><img src="../../test/visual/baselines/fill_patterns/page-1.png" alt="Fill Patterns" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#fill-patterns">Fill Patterns</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#fill-patterns">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=fill_patterns">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="fill_gradients" data-title="Fill Gradients" data-category="Styles &amp; Formatting" data-desc="Demonstrates linear gradients inside cell backgrounds.">
<a class="gallery-card-thumb" href="#fill-gradients"><img src="../../test/visual/baselines/fill_gradients/page-1.png" alt="Fill Gradients" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#fill-gradients">Fill Gradients</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#fill-gradients">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=fill_gradients">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="sheet_tab_colors" data-title="Sheet Tab Colors" data-category="Styles &amp; Formatting" data-desc="Demonstrates customizing tab colors of individual worksheets.">
<a class="gallery-card-thumb" href="#sheet-tab-colors"><img src="../../test/visual/baselines/sheet_tab_colors/page-1.png" alt="Sheet Tab Colors" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#sheet-tab-colors">Sheet Tab Colors</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#sheet-tab-colors">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=sheet_tab_colors">Live Playground</a>
</div>
</div>
</div>
</div>

### Alignment & Layout

<div class="gallery-grid" data-category="Alignment &amp; Layout">
<div class="gallery-card" data-name="align_horizontal" data-title="Align Horizontal" data-category="Alignment &amp; Layout" data-desc="Demonstrates horizontal text alignment (left, center, right).">
<a class="gallery-card-thumb" href="#align-horizontal"><img src="../../test/visual/baselines/align_horizontal/page-1.png" alt="Align Horizontal" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#align-horizontal">Align Horizontal</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#align-horizontal">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=align_horizontal">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="align_horizontal_fill" data-title="Align Horizontal Fill" data-category="Alignment &amp; Layout" data-desc="Demonstrates horizontal fill alignment (repeats value to fill cell width).">
<a class="gallery-card-thumb" href="#align-horizontal-fill"><img src="../../test/visual/baselines/align_horizontal_fill/page-1.png" alt="Align Horizontal Fill" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#align-horizontal-fill">Align Horizontal Fill</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#align-horizontal-fill">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=align_horizontal_fill">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="align_horizontal_justify" data-title="Align Horizontal Justify" data-category="Alignment &amp; Layout" data-desc="Demonstrates horizontal justify text alignment.">
<a class="gallery-card-thumb" href="#align-horizontal-justify"><img src="../../test/visual/baselines/align_horizontal_justify/page-1.png" alt="Align Horizontal Justify" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#align-horizontal-justify">Align Horizontal Justify</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#align-horizontal-justify">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=align_horizontal_justify">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="align_vertical" data-title="Align Vertical" data-category="Alignment &amp; Layout" data-desc="Demonstrates vertical text alignment (top, center, bottom).">
<a class="gallery-card-thumb" href="#align-vertical"><img src="../../test/visual/baselines/align_vertical/page-1.png" alt="Align Vertical" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#align-vertical">Align Vertical</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#align-vertical">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=align_vertical">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="align_text_wrap" data-title="Align Text Wrap" data-category="Alignment &amp; Layout" data-desc="Demonstrates auto-wrapping multi-line text inside narrow cells.">
<a class="gallery-card-thumb" href="#align-text-wrap"><img src="../../test/visual/baselines/align_text_wrap/page-1.png" alt="Align Text Wrap" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#align-text-wrap">Align Text Wrap</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#align-text-wrap">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=align_text_wrap">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="align_text_rotation" data-title="Align Text Rotation" data-category="Alignment &amp; Layout" data-desc="Demonstrates text rotated by specific angles (45, 90 degrees).">
<a class="gallery-card-thumb" href="#align-text-rotation"><img src="../../test/visual/baselines/align_text_rotation/page-1.png" alt="Align Text Rotation" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#align-text-rotation">Align Text Rotation</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#align-text-rotation">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=align_text_rotation">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="align_indent" data-title="Align Indent" data-category="Alignment &amp; Layout" data-desc="Demonstrates text indentation inside cells.">
<a class="gallery-card-thumb" href="#align-indent"><img src="../../test/visual/baselines/align_indent/page-1.png" alt="Align Indent" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#align-indent">Align Indent</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#align-indent">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=align_indent">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="col_widths" data-title="Col Widths" data-category="Alignment &amp; Layout" data-desc="Demonstrates setting custom column widths.">
<a class="gallery-card-thumb" href="#col-widths"><img src="../../test/visual/baselines/col_widths/page-1.png" alt="Col Widths" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#col-widths">Col Widths</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#col-widths">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=col_widths">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="col_width_tall" data-title="Col Width Tall" data-category="Alignment &amp; Layout" data-desc="Demonstrates setting very wide column widths.">
<a class="gallery-card-thumb" href="#col-width-tall"><img src="../../test/visual/baselines/col_width_tall/page-1.png" alt="Col Width Tall" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#col-width-tall">Col Width Tall</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#col-width-tall">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=col_width_tall">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="row_heights" data-title="Row Heights" data-category="Alignment &amp; Layout" data-desc="Demonstrates setting custom row heights.">
<a class="gallery-card-thumb" href="#row-heights"><img src="../../test/visual/baselines/row_heights/page-1.png" alt="Row Heights" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#row-heights">Row Heights</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#row-heights">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=row_heights">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="row_height_tall" data-title="Row Height Tall" data-category="Alignment &amp; Layout" data-desc="Demonstrates setting very tall row heights.">
<a class="gallery-card-thumb" href="#row-height-tall"><img src="../../test/visual/baselines/row_height_tall/page-1.png" alt="Row Height Tall" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#row-height-tall">Row Height Tall</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#row-height-tall">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=row_height_tall">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="merge_freeze" data-title="Merge Freeze" data-category="Alignment &amp; Layout" data-desc="Demonstrates merging a cell range into a single cell, and freezing the top rows of a sheet.">
<a class="gallery-card-thumb" href="#merge-freeze"><img src="../../test/visual/baselines/merge_freeze/page-1.png" alt="Merge Freeze" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#merge-freeze">Merge Freeze</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#merge-freeze">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=merge_freeze">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="col_grouping" data-title="Col Grouping" data-category="Alignment &amp; Layout" data-desc="Demonstrates outline grouping for columns.">
<a class="gallery-card-thumb" href="#col-grouping"><img src="../../test/visual/baselines/col_grouping/page-1.png" alt="Col Grouping" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#col-grouping">Col Grouping</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#col-grouping">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=col_grouping">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="row_grouping" data-title="Row Grouping" data-category="Alignment &amp; Layout" data-desc="Demonstrates outline grouping for rows.">
<a class="gallery-card-thumb" href="#row-grouping"><img src="../../test/visual/baselines/row_grouping/page-1.png" alt="Row Grouping" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#row-grouping">Row Grouping</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#row-grouping">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=row_grouping">Live Playground</a>
</div>
</div>
</div>
</div>

### Number Formats & Currencies

<div class="gallery-grid" data-category="Number Formats &amp; Currencies">
<div class="gallery-card" data-name="cell_num_currency_jpy" data-title="Cell Num Currency Jpy" data-category="Number Formats &amp; Currencies" data-desc="Demonstrates Yen Currency format code formatting.">
<a class="gallery-card-thumb" href="#cell-num-currency-jpy"><img src="../../test/visual/baselines/cell_num_currency_jpy/page-1.png" alt="Cell Num Currency Jpy" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-num-currency-jpy">Cell Num Currency Jpy</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-num-currency-jpy">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_num_currency_jpy">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_num_percent_decimals" data-title="Cell Num Percent Decimals" data-category="Number Formats &amp; Currencies" data-desc="Demonstrates percentages with two decimal places (0.00%).">
<a class="gallery-card-thumb" href="#cell-num-percent-decimals"><img src="../../test/visual/baselines/cell_num_percent_decimals/page-1.png" alt="Cell Num Percent Decimals" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-num-percent-decimals">Cell Num Percent Decimals</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-num-percent-decimals">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_num_percent_decimals">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_num_scientific" data-title="Cell Num Scientific" data-category="Number Formats &amp; Currencies" data-desc="Demonstrates scientific number formats (0.00E+00).">
<a class="gallery-card-thumb" href="#cell-num-scientific"><img src="../../test/visual/baselines/cell_num_scientific/page-1.png" alt="Cell Num Scientific" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-num-scientific">Cell Num Scientific</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-num-scientific">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_num_scientific">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_num_fractions" data-title="Cell Num Fractions" data-category="Number Formats &amp; Currencies" data-desc="Demonstrates fraction number formats (# ?/?).">
<a class="gallery-card-thumb" href="#cell-num-fractions"><img src="../../test/visual/baselines/cell_num_fractions/page-1.png" alt="Cell Num Fractions" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-num-fractions">Cell Num Fractions</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-num-fractions">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_num_fractions">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cell_num_custom_colors" data-title="Cell Num Custom Colors" data-category="Number Formats &amp; Currencies" data-desc="Demonstrates custom colored formats for positive and negative numbers.">
<a class="gallery-card-thumb" href="#cell-num-custom-colors"><img src="../../test/visual/baselines/cell_num_custom_colors/page-1.png" alt="Cell Num Custom Colors" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cell-num-custom-colors">Cell Num Custom Colors</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cell-num-custom-colors">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cell_num_custom_colors">Live Playground</a>
</div>
</div>
</div>
</div>

### Conditional Formatting

<div class="gallery-grid" data-category="Conditional Formatting">
<div class="gallery-card" data-name="conditional_formatting" data-title="Conditional Formatting" data-category="Conditional Formatting" data-desc="Demonstrates adding conditional formatting rules that style cells automatically based on value ranges.">
<a class="gallery-card-thumb" href="#conditional-formatting"><img src="../../test/visual/baselines/conditional_formatting/page-1.png" alt="Conditional Formatting" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#conditional-formatting">Conditional Formatting</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#conditional-formatting">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=conditional_formatting">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_color_scale" data-title="Cf Color Scale" data-category="Conditional Formatting" data-desc="Demonstrates color scale/heatmap conditional formatting.">
<a class="gallery-card-thumb" href="#cf-color-scale"><img src="../../test/visual/baselines/cf_color_scale/page-1.png" alt="Cf Color Scale" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-color-scale">Cf Color Scale</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-color-scale">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_color_scale">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_data_bar" data-title="Cf Data Bar" data-category="Conditional Formatting" data-desc="Demonstrates data bar visual conditional formatting indicators.">
<a class="gallery-card-thumb" href="#cf-data-bar"><img src="../../test/visual/baselines/cf_data_bar/page-1.png" alt="Cf Data Bar" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-data-bar">Cf Data Bar</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-data-bar">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_data_bar">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_icon_set" data-title="Cf Icon Set" data-category="Conditional Formatting" data-desc="Demonstrates icon set indicators (red/yellow/green arrows).">
<a class="gallery-card-thumb" href="#cf-icon-set"><img src="../../test/visual/baselines/cf_icon_set/page-1.png" alt="Cf Icon Set" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-icon-set">Cf Icon Set</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-icon-set">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_icon_set">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_cell_greater_than" data-title="Cf Cell Greater Than" data-category="Conditional Formatting" data-desc="Demonstrates conditional formatting highlighting cells greater than a threshold.">
<a class="gallery-card-thumb" href="#cf-cell-greater-than"><img src="../../test/visual/baselines/cf_cell_greater_than/page-1.png" alt="Cf Cell Greater Than" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-cell-greater-than">Cf Cell Greater Than</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-cell-greater-than">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_cell_greater_than">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_cell_less_than" data-title="Cf Cell Less Than" data-category="Conditional Formatting" data-desc="Demonstrates conditional formatting highlighting cells less than a threshold.">
<a class="gallery-card-thumb" href="#cf-cell-less-than"><img src="../../test/visual/baselines/cf_cell_less_than/page-1.png" alt="Cf Cell Less Than" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-cell-less-than">Cf Cell Less Than</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-cell-less-than">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_cell_less_than">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_cell_equal_to" data-title="Cf Cell Equal To" data-category="Conditional Formatting" data-desc="Demonstrates conditional formatting highlighting cells equal to a target value.">
<a class="gallery-card-thumb" href="#cf-cell-equal-to"><img src="../../test/visual/baselines/cf_cell_equal_to/page-1.png" alt="Cf Cell Equal To" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-cell-equal-to">Cf Cell Equal To</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-cell-equal-to">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_cell_equal_to">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_cell_between" data-title="Cf Cell Between" data-category="Conditional Formatting" data-desc="Demonstrates conditional formatting highlighting cells within a range.">
<a class="gallery-card-thumb" href="#cf-cell-between"><img src="../../test/visual/baselines/cf_cell_between/page-1.png" alt="Cf Cell Between" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-cell-between">Cf Cell Between</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-cell-between">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_cell_between">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_cell_greater_equal" data-title="Cf Cell Greater Equal" data-category="Conditional Formatting" data-desc="Demonstrates conditional formatting highlighting cells greater than or equal to a threshold.">
<a class="gallery-card-thumb" href="#cf-cell-greater-equal"><img src="../../test/visual/baselines/cf_cell_greater_equal/page-1.png" alt="Cf Cell Greater Equal" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-cell-greater-equal">Cf Cell Greater Equal</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-cell-greater-equal">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_cell_greater_equal">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_contains_text" data-title="Cf Contains Text" data-category="Conditional Formatting" data-desc="Demonstrates conditional formatting highlighting cells containing specific text.">
<a class="gallery-card-thumb" href="#cf-contains-text"><img src="../../test/visual/baselines/cf_contains_text/page-1.png" alt="Cf Contains Text" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-contains-text">Cf Contains Text</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-contains-text">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_contains_text">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_begins_with" data-title="Cf Begins With" data-category="Conditional Formatting" data-desc="Demonstrates conditional formatting highlighting cells starting with specific text.">
<a class="gallery-card-thumb" href="#cf-begins-with"><img src="../../test/visual/baselines/cf_begins_with/page-1.png" alt="Cf Begins With" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-begins-with">Cf Begins With</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-begins-with">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_begins_with">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_ends_with" data-title="Cf Ends With" data-category="Conditional Formatting" data-desc="Demonstrates conditional formatting highlighting cells ending with specific text.">
<a class="gallery-card-thumb" href="#cf-ends-with"><img src="../../test/visual/baselines/cf_ends_with/page-1.png" alt="Cf Ends With" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-ends-with">Cf Ends With</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-ends-with">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_ends_with">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="cf_expression_formula" data-title="Cf Expression Formula" data-category="Conditional Formatting" data-desc="Demonstrates conditional formatting using a custom formula expression.">
<a class="gallery-card-thumb" href="#cf-expression-formula"><img src="../../test/visual/baselines/cf_expression_formula/page-1.png" alt="Cf Expression Formula" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#cf-expression-formula">Cf Expression Formula</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#cf-expression-formula">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=cf_expression_formula">Live Playground</a>
</div>
</div>
</div>
</div>

### Charts & Sparklines

<div class="gallery-grid" data-category="Charts &amp; Sparklines">
<div class="gallery-card" data-name="chart_bar" data-title="Chart Bar" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a standard 2D Bar Chart referencing worksheet cell ranges.">
<a class="gallery-card-thumb" href="#chart-bar"><img src="../../test/visual/baselines/chart_bar/page-1.png" alt="Chart Bar" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-bar">Chart Bar</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-bar">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_bar">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_bar_stacked" data-title="Chart Bar Stacked" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a stacked 2D Bar Chart.">
<a class="gallery-card-thumb" href="#chart-bar-stacked"><img src="../../test/visual/baselines/chart_bar_stacked/page-1.png" alt="Chart Bar Stacked" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-bar-stacked">Chart Bar Stacked</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-bar-stacked">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_bar_stacked">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_bar_percent_stacked" data-title="Chart Bar Percent Stacked" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a 100% stacked 2D Bar Chart.">
<a class="gallery-card-thumb" href="#chart-bar-percent-stacked"><img src="../../test/visual/baselines/chart_bar_percent_stacked/page-1.png" alt="Chart Bar Percent Stacked" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-bar-percent-stacked">Chart Bar Percent Stacked</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-bar-percent-stacked">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_bar_percent_stacked">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_data_table" data-title="Chart Data Table" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a chart data table (&lt;c:dTable&gt;) beneath a clustered column chart along with custom bar gap width using ChartBuilder.">
<a class="gallery-card-thumb" href="#chart-data-table"><img src="../../test/visual/baselines/chart_data_table/page-1.png" alt="Chart Data Table" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-data-table">Chart Data Table</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-data-table">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_data_table">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_line" data-title="Chart Line" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a standard 2D Line Chart.">
<a class="gallery-card-thumb" href="#chart-line"><img src="../../test/visual/baselines/chart_line/page-1.png" alt="Chart Line" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-line">Chart Line</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-line">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_line">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_line_stacked" data-title="Chart Line Stacked" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a stacked 2D Line Chart.">
<a class="gallery-card-thumb" href="#chart-line-stacked"><img src="../../test/visual/baselines/chart_line_stacked/page-1.png" alt="Chart Line Stacked" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-line-stacked">Chart Line Stacked</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-line-stacked">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_line_stacked">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_area" data-title="Chart Area" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a standard 2D Area Chart.">
<a class="gallery-card-thumb" href="#chart-area"><img src="../../test/visual/baselines/chart_area/page-1.png" alt="Chart Area" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-area">Chart Area</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-area">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_area">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_area_stacked" data-title="Chart Area Stacked" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a stacked 2D Area Chart.">
<a class="gallery-card-thumb" href="#chart-area-stacked"><img src="../../test/visual/baselines/chart_area_stacked/page-1.png" alt="Chart Area Stacked" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-area-stacked">Chart Area Stacked</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-area-stacked">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_area_stacked">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_pie" data-title="Chart Pie" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a standard 2D Pie Chart.">
<a class="gallery-card-thumb" href="#chart-pie"><img src="../../test/visual/baselines/chart_pie/page-1.png" alt="Chart Pie" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-pie">Chart Pie</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-pie">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_pie">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_doughnut" data-title="Chart Doughnut" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a standard 2D Doughnut Chart.">
<a class="gallery-card-thumb" href="#chart-doughnut"><img src="../../test/visual/baselines/chart_doughnut/page-1.png" alt="Chart Doughnut" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-doughnut">Chart Doughnut</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-doughnut">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_doughnut">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_doughnut_options" data-title="Chart Doughnut Options" data-category="Charts &amp; Sparklines" data-desc="Demonstrates configuring doughnut chart hole size (70%) and first slice starting angle (90 degrees) via ChartBuilder.">
<a class="gallery-card-thumb" href="#chart-doughnut-options"><img src="../../test/visual/baselines/chart_doughnut_options/page-1.png" alt="Chart Doughnut Options" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-doughnut-options">Chart Doughnut Options</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-doughnut-options">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_doughnut_options">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_scatter" data-title="Chart Scatter" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a standard 2D Scatter Plot.">
<a class="gallery-card-thumb" href="#chart-scatter"><img src="../../test/visual/baselines/chart_scatter/page-1.png" alt="Chart Scatter" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-scatter">Chart Scatter</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-scatter">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_scatter">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="chart_radar" data-title="Chart Radar" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedding a standard 2D Radar Chart.">
<a class="gallery-card-thumb" href="#chart-radar"><img src="../../test/visual/baselines/chart_radar/page-1.png" alt="Chart Radar" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#chart-radar">Chart Radar</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#chart-radar">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=chart_radar">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="sparkline_line" data-title="Sparkline Line" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedded line sparklines in cell ranges.">
<a class="gallery-card-thumb" href="#sparkline-line"><img src="../../test/visual/baselines/sparkline_line/page-1.png" alt="Sparkline Line" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#sparkline-line">Sparkline Line</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#sparkline-line">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=sparkline_line">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="sparkline_column" data-title="Sparkline Column" data-category="Charts &amp; Sparklines" data-desc="Demonstrates embedded column sparklines in cell ranges.">
<a class="gallery-card-thumb" href="#sparkline-column"><img src="../../test/visual/baselines/sparkline_column/page-1.png" alt="Sparkline Column" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#sparkline-column">Sparkline Column</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#sparkline-column">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=sparkline_column">Live Playground</a>
</div>
</div>
</div>
</div>

### Tables, Shapes & Pivot

<div class="gallery-grid" data-category="Tables, Shapes &amp; Pivot">
<div class="gallery-card" data-name="table_styles" data-title="Table Styles" data-category="Tables, Shapes &amp; Pivot" data-desc="Demonstrates creating native Excel formatted tables (ListObjects) with named table styles, headers, and column definitions.">
<a class="gallery-card-thumb" href="#table-styles"><img src="../../test/visual/baselines/table_styles/page-1.png" alt="Table Styles" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#table-styles">Table Styles</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#table-styles">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=table_styles">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="table_header_and_totals" data-title="Table Header And Totals" data-category="Tables, Shapes &amp; Pivot" data-desc="Demonstrates TableBuilder configuration for visible totals rows with SUBTOTAL formulas and headerless tables with header_row_count = 0.">
<a class="gallery-card-thumb" href="#table-header-and-totals"><img src="../../test/visual/baselines/table_header_and_totals/page-1.png" alt="Table Header And Totals" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#table-header-and-totals">Table Header And Totals</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#table-header-and-totals">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=table_header_and_totals">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="pivot_table" data-title="Pivot Table" data-category="Tables, Shapes &amp; Pivot" data-desc="Demonstrates embedding native Excel Pivot Tables summarizing regional data across quarters with sum aggregation.">
<a class="gallery-card-thumb" href="#pivot-table"><img src="../../test/visual/baselines/pivot_table/page-1.png" alt="Pivot Table" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#pivot-table">Pivot Table</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#pivot-table">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=pivot_table">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="drawing_shapes" data-title="Drawing Shapes" data-category="Tables, Shapes &amp; Pivot" data-desc="Demonstrates embedding vector shapes (rectangles, rounded rectangles, block arrows) with labels in worksheet drawings.">
<a class="gallery-card-thumb" href="#drawing-shapes"><img src="../../test/visual/baselines/drawing_shapes/page-1.png" alt="Drawing Shapes" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#drawing-shapes">Drawing Shapes</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#drawing-shapes">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=drawing_shapes">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="embedded_images" data-title="Embedded Images" data-category="Tables, Shapes &amp; Pivot" data-desc="Demonstrates embedding raster PNG images in cell ranges.">
<a class="gallery-card-thumb" href="#embedded-images"><img src="../../test/visual/baselines/embedded_images/page-1.png" alt="Embedded Images" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#embedded-images">Embedded Images</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#embedded-images">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=embedded_images">Live Playground</a>
</div>
</div>
</div>
</div>

### Page Setup & Printing

<div class="gallery-grid" data-category="Page Setup &amp; Printing">
<div class="gallery-card" data-name="page_orientation_landscape" data-title="Page Orientation Landscape" data-category="Page Setup &amp; Printing" data-desc="Demonstrates landscape page setup for printing.">
<a class="gallery-card-thumb gallery-card-thumb--page" href="#page-orientation-landscape"><img src="../../test/visual/baselines/page_orientation_landscape/page-1.png" alt="Page Orientation Landscape" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#page-orientation-landscape">Page Orientation Landscape</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#page-orientation-landscape">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=page_orientation_landscape">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="page_paper_size_a3" data-title="Page Paper Size A3" data-category="Page Setup &amp; Printing" data-desc="Demonstrates setting paper size to A3 (paper size 8).">
<a class="gallery-card-thumb gallery-card-thumb--page" href="#page-paper-size-a3"><img src="../../test/visual/baselines/page_paper_size_a3/page-1.png" alt="Page Paper Size A3" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#page-paper-size-a3">Page Paper Size A3</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#page-paper-size-a3">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=page_paper_size_a3">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="page_margins_narrow" data-title="Page Margins Narrow" data-category="Page Setup &amp; Printing" data-desc="Demonstrates setting narrow page margins.">
<a class="gallery-card-thumb gallery-card-thumb--page" href="#page-margins-narrow"><img src="../../test/visual/baselines/page_margins_narrow/page-1.png" alt="Page Margins Narrow" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#page-margins-narrow">Page Margins Narrow</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#page-margins-narrow">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=page_margins_narrow">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="page_margins_wide" data-title="Page Margins Wide" data-category="Page Setup &amp; Printing" data-desc="Demonstrates setting wide page margins.">
<a class="gallery-card-thumb gallery-card-thumb--page" href="#page-margins-wide"><img src="../../test/visual/baselines/page_margins_wide/page-1.png" alt="Page Margins Wide" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#page-margins-wide">Page Margins Wide</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#page-margins-wide">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=page_margins_wide">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="page_header_footer" data-title="Page Header Footer" data-category="Page Setup &amp; Printing" data-desc="Demonstrates setting odd page headers and footers.">
<a class="gallery-card-thumb gallery-card-thumb--page" href="#page-header-footer"><img src="../../test/visual/baselines/page_header_footer/page-1.png" alt="Page Header Footer" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#page-header-footer">Page Header Footer</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#page-header-footer">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=page_header_footer">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="page_grid_lines_print" data-title="Page Grid Lines Print" data-category="Page Setup &amp; Printing" data-desc="Demonstrates enabling printing of grid lines.">
<a class="gallery-card-thumb" href="#page-grid-lines-print"><img src="../../test/visual/baselines/page_grid_lines_print/page-1.png" alt="Page Grid Lines Print" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#page-grid-lines-print">Page Grid Lines Print</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#page-grid-lines-print">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=page_grid_lines_print">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="page_headings_print" data-title="Page Headings Print" data-category="Page Setup &amp; Printing" data-desc="Demonstrates enabling printing of row and column headings.">
<a class="gallery-card-thumb" href="#page-headings-print"><img src="../../test/visual/baselines/page_headings_print/page-1.png" alt="Page Headings Print" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#page-headings-print">Page Headings Print</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#page-headings-print">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=page_headings_print">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="page_repeat_rows" data-title="Page Repeat Rows" data-category="Page Setup &amp; Printing" data-desc="Demonstrates repeating table header rows at the top of every printed page for multipage print layouts.">
<a class="gallery-card-thumb gallery-card-thumb--page" href="#page-repeat-rows"><img src="../../test/visual/baselines/page_repeat_rows/page-1.png" alt="Page Repeat Rows" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#page-repeat-rows">Page Repeat Rows</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#page-repeat-rows">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=page_repeat_rows">Live Playground</a>
</div>
</div>
</div>
</div>

### Interactive & Sheet Features

<div class="gallery-grid" data-category="Interactive &amp; Sheet Features">
<div class="gallery-card" data-name="hyperlinks" data-title="Hyperlinks" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates cell hyperlinks to external web URLs with custom tooltips, and internal workbook links jumping to specific sheets.">
<a class="gallery-card-thumb" href="#hyperlinks"><img src="../../test/visual/baselines/hyperlinks/page-1.png" alt="Hyperlinks" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#hyperlinks">Hyperlinks</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#hyperlinks">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=hyperlinks">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="sheet_protection" data-title="Sheet Protection" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates locking and password-protecting worksheets against modifications while configuring user interaction permissions.">
<a class="gallery-card-thumb" href="#sheet-protection"><img src="../../test/visual/baselines/sheet_protection/page-1.png" alt="Sheet Protection" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#sheet-protection">Sheet Protection</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#sheet-protection">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=sheet_protection">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="sheet_properties" data-title="Sheet Properties" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates advanced worksheet and workbook properties, including tab colors, active tab, fit to page, code names, calculation options, error check suppression, phonetic properties, and background images.">
<a class="gallery-card-thumb" href="#sheet-properties"><img src="../../test/visual/baselines/sheet_properties/page-1.png" alt="Sheet Properties" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#sheet-properties">Sheet Properties</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#sheet-properties">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=sheet_properties">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="interactive_autofilter" data-title="Interactive Autofilter" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates enabling auto-filter sorting headers on tables. Download the sheet to interactively filter and sort columns.">
<a class="gallery-card-thumb" href="#interactive-autofilter"><img src="../../test/visual/baselines/interactive_autofilter/page-1.png" alt="Interactive Autofilter" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#interactive-autofilter">Interactive Autofilter</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#interactive-autofilter">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=interactive_autofilter">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="interactive_comments" data-title="Interactive Comments" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates cell pop-up comments. Open the sheet in Excel and hover your mouse over the cell with the red triangle to view the comment.">
<a class="gallery-card-thumb" href="#interactive-comments"><img src="../../test/visual/baselines/interactive_comments/page-1.png" alt="Interactive Comments" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#interactive-comments">Interactive Comments</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#interactive-comments">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=interactive_comments">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="interactive_comment_anchor" data-title="Interactive Comment Anchor" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates placing an always-visible cell comment box at explicit VML anchor coordinates ([left_col, dx1, top_row, dy1, right_col, dx2, bottom_row, dy2]).">
<a class="gallery-card-thumb" href="#interactive-comment-anchor"><img src="../../test/visual/baselines/interactive_comment_anchor/page-1.png" alt="Interactive Comment Anchor" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#interactive-comment-anchor">Interactive Comment Anchor</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#interactive-comment-anchor">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=interactive_comment_anchor">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="interactive_validation_list" data-title="Interactive Validation List" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates dropdown list data validations. Open the sheet in Excel and select cell A1/A2 to see the dropdown list in action.">
<a class="gallery-card-thumb" href="#interactive-validation-list"><img src="../../test/visual/baselines/interactive_validation_list/page-1.png" alt="Interactive Validation List" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#interactive-validation-list">Interactive Validation List</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#interactive-validation-list">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=interactive_validation_list">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="interactive_validation_range" data-title="Interactive Validation Range" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates range constraints for whole number validations. Open the sheet in Excel and try entering a value outside 10-100 to trigger the warning.">
<a class="gallery-card-thumb" href="#interactive-validation-range"><img src="../../test/visual/baselines/interactive_validation_range/page-1.png" alt="Interactive Validation Range" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#interactive-validation-range">Interactive Validation Range</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#interactive-validation-range">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=interactive_validation_range">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="interactive_validation_date" data-title="Interactive Validation Date" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates interactive date range constraints validation rules.">
<a class="gallery-card-thumb" href="#interactive-validation-date"><img src="../../test/visual/baselines/interactive_validation_date/page-1.png" alt="Interactive Validation Date" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#interactive-validation-date">Interactive Validation Date</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#interactive-validation-date">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=interactive_validation_date">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="interactive_validation_time" data-title="Interactive Validation Time" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates interactive time validation rules.">
<a class="gallery-card-thumb" href="#interactive-validation-time"><img src="../../test/visual/baselines/interactive_validation_time/page-1.png" alt="Interactive Validation Time" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#interactive-validation-time">Interactive Validation Time</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#interactive-validation-time">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=interactive_validation_time">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="interactive_validation_text_length" data-title="Interactive Validation Text Length" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates interactive text length validation rules.">
<a class="gallery-card-thumb" href="#interactive-validation-text-length"><img src="../../test/visual/baselines/interactive_validation_text_length/page-1.png" alt="Interactive Validation Text Length" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#interactive-validation-text-length">Interactive Validation Text Length</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#interactive-validation-text-length">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=interactive_validation_text_length">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="interactive_validation_custom" data-title="Interactive Validation Custom" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates interactive custom formula validation rules.">
<a class="gallery-card-thumb" href="#interactive-validation-custom"><img src="../../test/visual/baselines/interactive_validation_custom/page-1.png" alt="Interactive Validation Custom" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#interactive-validation-custom">Interactive Validation Custom</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#interactive-validation-custom">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=interactive_validation_custom">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="view_show_grid_lines" data-title="View Show Grid Lines" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates disabling visible grid lines in spreadsheet view.">
<a class="gallery-card-thumb" href="#view-show-grid-lines"><img src="../../test/visual/baselines/view_show_grid_lines/page-1.png" alt="View Show Grid Lines" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#view-show-grid-lines">View Show Grid Lines</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#view-show-grid-lines">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=view_show_grid_lines">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="view_zoom_scale" data-title="View Zoom Scale" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates setting custom zoom scale in sheet view (e.g. 150%).">
<a class="gallery-card-thumb" href="#view-zoom-scale"><img src="../../test/visual/baselines/view_zoom_scale/page-1.png" alt="View Zoom Scale" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#view-zoom-scale">View Zoom Scale</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#view-zoom-scale">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=view_zoom_scale">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="workbook_three_sheets" data-title="Workbook Three Sheets" data-category="Interactive &amp; Sheet Features" data-desc="Demonstrates creating workbooks with multiple worksheets.">
<a class="gallery-card-thumb" href="#workbook-three-sheets"><img src="../../test/visual/baselines/workbook_three_sheets/page-1.png" alt="Workbook Three Sheets" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#workbook-three-sheets">Workbook Three Sheets</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#workbook-three-sheets">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=workbook_three_sheets">Live Playground</a>
</div>
</div>
</div>
</div>

### Compound Business Reports

<div class="gallery-grid" data-category="Compound Business Reports">
<div class="gallery-card" data-name="report_invoice" data-title="Report Invoice" data-category="Compound Business Reports" data-desc="Demonstrates a compound Japanese business invoice combining merged title banners, borders, fills, JPY number formats, formulas, column widths, row heights, and portrait A4 page setup.">
<a class="gallery-card-thumb gallery-card-thumb--page" href="#report-invoice"><img src="../../test/visual/baselines/report_invoice/page-1.png" alt="Report Invoice" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#report-invoice">Report Invoice</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#report-invoice">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=report_invoice">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="report_sales_dashboard" data-title="Report Sales Dashboard" data-category="Compound Business Reports" data-desc="Demonstrates a compound quarterly regional sales dashboard combining native Excel tables, formulas, currency/percentage formats, conditional formatting color scales, freeze panes, and an embedded bar chart.">
<a class="gallery-card-thumb" href="#report-sales-dashboard"><img src="../../test/visual/baselines/report_sales_dashboard/page-1.png" alt="Report Sales Dashboard" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#report-sales-dashboard">Report Sales Dashboard</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#report-sales-dashboard">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=report_sales_dashboard">Live Playground</a>
</div>
</div>
</div>
<div class="gallery-card" data-name="report_multipage_ja" data-title="Report Multipage Ja" data-category="Compound Business Reports" data-desc="Demonstrates a multi-page Japanese report with wrapped multi-line text, thin borders, custom row heights, repeating header rows, print area, and page headers/footers.">
<a class="gallery-card-thumb gallery-card-thumb--page" href="#report-multipage-ja"><img src="../../test/visual/baselines/report_multipage_ja/page-1.png" alt="Report Multipage Ja" loading="lazy"/></a>
<div class="gallery-card-body">
<div class="gallery-card-title"><a href="#report-multipage-ja">Report Multipage Ja</a></div>
<div class="gallery-card-actions">
<a class="gallery-action-code" href="#report-multipage-ja">View Code</a>
<a class="gallery-action-playground" href="../preview.html?example=report_multipage_ja">Live Playground</a>
</div>
</div>
</div>
</div>

---

## Basic Data

Demonstrates simple tabular data writing with basic Ruby types (Strings, Numbers, Dates, Booleans).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/basic_data/page-1.png" alt="Basic Data preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=basic_data)

```ruby
require "xlsxrb"

Xlsxrb.write("basic_data.xlsx") do |wb|
  wb.style("currency") { |style| style.number_format = "$#,##0.00" }
  wb.style("date") { |style| style.number_format = "yyyy-mm-dd" }
  wb.sheet("Basic Data") do |sheet|
    sheet.sheet_properties(fit_to_page: true)
    sheet.page_setup(fit_to_width: 1, fit_to_height: 1)
    sheet.column(0, width: 12)
    sheet.column(1, width: 8)
    sheet.column(2, width: 11)
    sheet.column(3, width: 13)
    sheet.column(4, width: 9)
    sheet.row(%w[Product Qty Price Date Active])
    sheet.row(["Gadget A", 10, 99.99, Date.new(2026, 1, 15), true], cell_styles: { 2 => "currency", 3 => "date" })
    sheet.row(["Widget B", 5, 49.50, Date.new(2026, 2, 20), false], cell_styles: { 2 => "currency", 3 => "date" })
  end
end
```

<hr/>

## Cell Numbers

Demonstrates custom formatting for integers, floating point numbers, currencies, and percentages.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_numbers/page-1.png" alt="Cell Numbers preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_numbers)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_numbers.xlsx") do |wb|
  wb.style("currency") { |s| s.number_format = "$#,##0.00" }
  wb.style("percent") { |s| s.number_format = "0.0%" }
  wb.sheet("Numbers") do |s|
    s.column(0, width: 14)
    s.column(1, width: 14)
    s.row(%w[Format Value])
    s.row(["Integer", 12_345])
    s.row(["Float", 123.456])
    s.row(["Currency", 1234.5], cell_styles: { 1 => "currency" })
    s.row(["Percentage", 0.85], cell_styles: { 1 => "percent" })
  end
end
```

<hr/>

## Cell Dates

Demonstrates dates serialized natively and formatted with standard or custom format strings.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_dates/page-1.png" alt="Cell Dates preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_dates)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_dates.xlsx") do |wb|
  wb.style("custom_date") { |s| s.number_format = "yyyy-mm-dd" }
  wb.sheet("Dates") do |s|
    s.column(0, width: 16)
    s.column(1, width: 14)
    s.row(["Format", "Date Value"])
    s.row(["Default Date", Date.new(2026, 7, 1)])
    s.row(["Formatted Date", Date.new(2026, 12, 25)], cell_styles: { 1 => "custom_date" })
  end
end
```

<hr/>

## Cell Times

Demonstrates timestamp values serialized natively and formatted showing hours, minutes, and seconds.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_times/page-1.png" alt="Cell Times preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_times)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_times.xlsx") do |wb|
  wb.style("time_fmt") { |s| s.number_format = "hh:mm:ss" }
  wb.sheet("Times") do |s|
    s.column(0, width: 13)
    s.column(1, width: 20)
    s.row(["Format", "Time Value"])
    s.row(["DateTime", Time.new(2026, 7, 1, 12, 34, 56)])
    s.row(["Time Only", Time.new(2026, 7, 1, 9, 15, 0)], cell_styles: { 1 => "time_fmt" })
  end
end
```

<hr/>

## Cell Booleans

Demonstrates boolean values serialized and rendered.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_booleans/page-1.png" alt="Cell Booleans preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_booleans)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_booleans.xlsx") do |wb|
  wb.sheet("Booleans") do |s|
    s.column(0, width: 13)
    s.column(1, width: 15)
    s.row(["Label", "Boolean Value"])
    s.row(["Is Active", true])
    s.row(["Is Pending", false])
  end
end
```

<hr/>

## Cell Rich Text

Demonstrates Rich Text cells with multiple font weights, styles, and colors in a single cell.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_rich_text/page-1.png" alt="Cell Rich Text preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_rich_text)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_rich_text.xlsx") do |wb|
  rt = Xlsxrb.rich_text(
    { text: "Normal " },
    { text: "BOLD RED ", font: { bold: true, color: "FFC00000", size: 16 } },
    { text: "ITALIC BLUE", font: { italic: true, color: :blue, size: 20 } }
  )
  wb.sheet("Rich Text") do |s|
    s.column(0, width: 16)
    s.column(1, width: 36)
    s.row(%w[Format Value])
    s.row(["Rich Text Cell", rt])
  end
end
```

<hr/>

## Cell Formulas

Demonstrates standard spreadsheet calculations and formulas (SUM, AVERAGE).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_formulas/page-1.png" alt="Cell Formulas preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_formulas)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_formulas.xlsx") do |wb|
  wb.sheet("Formulas") do |s|
    s.column(0, width: 11)
    s.column(1, width: 10)
    s.row(%w[Item Value])
    s.row(["A", 10])
    s.row(["B", 20])
    s.row(["SUM", Xlsxrb.formula("SUM(B2:B3)", cached_value: 30)])
    s.row(["AVERAGE", Xlsxrb.formula("AVERAGE(B2:B3)", cached_value: 15)])
  end
end
```

<hr/>

## Japanese Text

Demonstrates writing multi-byte Japanese text and setting appropriate Japanese font names (e.g., Noto Sans CJK JP).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/japanese_text/page-1.png" alt="Japanese Text preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=japanese_text)

```ruby
require "xlsxrb"

Xlsxrb.write("japanese_text.xlsx") do |wb|
  wb.style("ja_font") do |style|
    style.font_name = "Noto Sans CJK JP"
    style.font_size = 12
  end

  wb.sheet("Japanese") do |s|
    s.column(0, width: 16)
    s.column(1, width: 12)
    s.row(%w[日本語ラベル 値], cell_styles: { 0 => "ja_font", 1 => "ja_font" })
    s.row(["売上", 12_500], cell_styles: { 0 => "ja_font" })
  end
end
```

<hr/>

## Styles Fonts Fills

Demonstrates cell formatting, including custom font sizing, bold/italic text, custom text colors, and background fill colors.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/styles_fonts_fills/page-1.png" alt="Styles Fonts Fills preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=styles_fonts_fills)

```ruby
require "xlsxrb"

Xlsxrb.write("styles_fonts_fills.xlsx") do |wb|
  wb.style("header") do |style|
    style.bold = true
    style.font_size = 14
    style.font_color = "FFFFFFFF"
    style.fill_color = "FF4F81BD"
  end

  wb.style("highlight") do |style|
    style.italic = true
    style.font_color = "FFC00000"
    style.fill_color = "FFFFFF00"
  end

  wb.sheet("Styles") do |sheet|
    sheet.column(0, width: 14)
    sheet.column(1, width: 18)
    sheet.row(["Header 1", "Header 2"], cell_styles: "header")
    sheet.row(["Normal Text", "Highlighted Text"], cell_styles: [nil, "highlight"])
  end
end
```

<hr/>

## Styles Named Cell Styles

Demonstrates workbook-level named cell styles (<cellStyles> / <cellStyleXfs>) defined with WorkbookBuilder#cell_style and StreamWriter#cell_style.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/styles_named_cell_styles/page-1.png" alt="Styles Named Cell Styles preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=styles_named_cell_styles)

```ruby
require "xlsxrb"

Xlsxrb.write("styles_named_cell_styles.xlsx") do |wb|
  wb.cell_style("Heading 1", builtin_id: 16, bold: true, font_size: 16, font_color: "1F4E79",
                             border_bottom: { style: :medium, color: "4F81BD" })
  wb.cell_style("Accent Banner", bold: true, font_color: "1F4E79", fill_color: "D9E1F2", align_horizontal: :center)
  wb.cell_style("Good Metric", bold: true, font_color: "006100", fill_color: "C6EFCE", number_format: "$#,##0")
  wb.cell_style("Muted Note", italic: true, font_color: "64748B")

  wb.sheet("Cell Styles") do |s|
    s.column(0, width: 28)
    s.column(1, width: 18)

    s.row(["Q4 Executive Overview", nil], cell_styles: ["Heading 1", "Heading 1"], height: 26)
    s.row(%w[Metric Value], cell_styles: "Accent Banner")
    s.row(["Net Revenue", 482_500], cell_styles: [nil, "Good Metric"])
    s.row(["Styled via workbook-level cell_style (<cellStyles>).", nil], cell_styles: ["Muted Note", nil])
  end
end
```

<hr/>

## Styles Font Decorations

Demonstrates extended font decorations (outline, shadow, condense, extend) configured on StyleBuilder.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/styles_font_decorations/page-1.png" alt="Styles Font Decorations preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=styles_font_decorations)

```ruby
require "xlsxrb"

Xlsxrb.write("styles_font_decorations.xlsx") do |wb|
  wb.style(:hdr, bold: true, font_color: "FFFFFF", fill_color: "1E293B")
  wb.style(:outline_f, font: { name: "Arial", size: 16, bold: true, outline: true, color: "1E40AF" })
  wb.style(:shadow_f, font: { name: "Arial", size: 16, bold: true, shadow: true, color: "0F766E" })
  wb.style(:condense_f, font: { name: "Arial", size: 14, condense: true })
  wb.style(:extend_f, font: { name: "Arial", size: 14, extend: true })

  wb.sheet("Font Decorations") do |s|
    s.column(0, width: 22)
    s.column(1, width: 32)

    s.row(%w[Decoration Preview], cell_styles: :hdr)
    s.row(["Outline", "Outlined Text"], cell_styles: [nil, :outline_f], height: 26)
    s.row(["Shadow", "Shadowed Text"], cell_styles: [nil, :shadow_f], height: 26)
    s.row(["Condense", "Condensed Text"], cell_styles: [nil, :condense_f], height: 24)
    s.row(["Extend", "Extended Text"], cell_styles: [nil, :extend_f], height: 24)
  end
end
```

<hr/>

## Column Styles

Demonstrates setting default cell styles and number formats at the column level so data rows automatically inherit them without per-cell style mapping.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/column_styles/page-1.png" alt="Column Styles preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=column_styles)

```ruby
require "xlsxrb"

Xlsxrb.write("column_styles.xlsx") do |wb|
  wb.style(:header, bold: true, fill_color: "D9E1F2", align_horizontal: :center)
  wb.style(:currency, number_format: "$#,##0.00", align_horizontal: :right)
  wb.style(:date, number_format: "yyyy-mm-dd", align_horizontal: :center)
  wb.style(:percent, number_format: "0.0%", align_horizontal: :right)

  wb.sheet("Column Styles") do |s|
    # Configure default styles per column so data rows do not need per-cell style mapping
    s.column(0, width: 20)
    s.column(1, width: 16, column_style: :date)
    s.column(2, width: 16, column_style: :currency)
    s.column(3, width: 14, column_style: :percent)

    s.row(%w[Item Date Price Margin], cell_styles: :header)
    s.row(["Widget A", Date.new(2026, 4, 1), 1250.0, 0.25])
    s.row(["Gadget B", Date.new(2026, 5, 15), 340.5, 0.18])
    s.row(["Tool C", Date.new(2026, 6, 20), 89.99, 0.42])
  end
end
```

<hr/>

## Fonts

Demonstrates cell fonts properties (Arial, Georgia, Courier New, Times New Roman, Tahoma, sizes 10pt/16pt/24pt, red/green/blue colors, bold/italic/underline/double underline/strike-through styles, superscript/subscript).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/fonts/page-1.png" alt="Fonts preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=fonts)

```ruby
require "xlsxrb"

Xlsxrb.write("fonts.xlsx") do |wb|
  # Font Families (using nested hash options)
  wb.style("f_arial", font: { name: "Arial" })
  wb.style("f_times", font: { name: "Times New Roman" })
  wb.style("f_courier", font: { name: "Courier New" })
  wb.style("f_georgia", font: { name: "Georgia" })
  wb.style("f_tahoma", font: { name: "Tahoma" })

  # Font Sizes
  wb.style("sz_10", font: { size: 10 })
  wb.style("sz_16", font: { size: 16 })
  wb.style("sz_24", font: { size: 24 })

  # Font Colors
  wb.style("c_red", font: { color: "FFC00000" })
  wb.style("c_green", font: { color: "FF008000" })
  wb.style("c_blue", font: { color: :blue })

  # Font Styles
  wb.style("bold", font: { bold: true })
  wb.style("italic", font: { italic: true })
  wb.style("underline", font: { underline: true })
  wb.style("double_underline", font: { underline: :double })
  wb.style("strike", font: { strike: true })

  # Vertical Alignment (Subscript / Superscript)
  wb.style("superscript", font: { vertical_align: :superscript })
  wb.style("subscript", font: { vertical_align: :subscript })

  wb.style("header", font: { bold: true, color: :white }, fill: { foreground_color: "FF4F81BD" })
  wb.style("bg_light", fill: { foreground_color: "FFDCE6F1" })

  wb.sheet("Fonts") do |s|
    s.column(0, width: 23)
    s.column(1, width: 32)

    s.row(["Font Feature", "Text Preview"], cell_styles: "header")

    s.row(["Family: Arial", "Arial Text"], cell_styles: %w[bg_light f_arial])
    s.row(["Family: Times New Roman", "Times New Roman"], cell_styles: [nil, "f_times"])
    s.row(["Family: Courier New", "Courier New Text"], cell_styles: %w[bg_light f_courier])
    s.row(["Family: Georgia", "Georgia Text"], cell_styles: [nil, "f_georgia"])
    s.row(["Family: Tahoma", "Tahoma Text"], cell_styles: %w[bg_light f_tahoma])

    s.row(["Size: 10pt", "10pt Font Size"], cell_styles: [nil, "sz_10"])
    s.row(["Size: 16pt", "16pt Font Size"], cell_styles: %w[bg_light sz_16])
    s.row(["Size: 24pt", "24pt Font Size"], cell_styles: [nil, "sz_24"])

    s.row(["Color: Red", "Red Text"], cell_styles: %w[bg_light c_red])
    s.row(["Color: Green", "Green Text"], cell_styles: [nil, "c_green"])
    s.row(["Color: Blue", "Blue Text"], cell_styles: %w[bg_light c_blue])

    s.row(["Style: Bold", "Bold Text"], cell_styles: [nil, "bold"])
    s.row(["Style: Italic", "Italic Text"], cell_styles: %w[bg_light italic])
    s.row(["Style: Underline", "Underline Text"], cell_styles: [nil, "underline"])
    s.row(["Style: Double Underline", "Double Underline"], cell_styles: %w[bg_light double_underline])
    s.row(["Style: Strike-through", "Strike-through Text"], cell_styles: [nil, "strike"])

    s.row(["Align: Superscript", "x2 (2 is super)"], cell_styles: %w[bg_light superscript])
    s.row(["Align: Subscript", "H2O (2 is sub)"], cell_styles: [nil, "subscript"])
  end
end
```

<hr/>

## Borders

Demonstrates border styles (thin, medium, thick, hair, dashed, medium dashed, dotted, double, dash-dot, medium dash-dot, dash-dot-dot, slanted, and diagonal cross borders) applied to cell ranges.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/borders/page-1.png" alt="Borders preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=borders)

```ruby
require "xlsxrb"

Xlsxrb.write("borders.xlsx") do |wb|
  wb.style("thin") { |s| s.border_all = { style: :thin, color: "FF000000" } }
  wb.style("medium") { |s| s.border_all = { style: :medium, color: "FF000000" } }
  wb.style("thick") { |s| s.border_all = { style: :thick, color: "FF000000" } }
  wb.style("hair") { |s| s.border_all = { style: :hair, color: "FF000000" } }
  wb.style("dashed") { |s| s.border_all = { style: :dashed, color: "FF000000" } }
  wb.style("medium_dashed") { |s| s.border_all = { style: :medium_dashed, color: "FF000000" } }
  wb.style("dotted") { |s| s.border_all = { style: :dotted, color: "FF000000" } }
  wb.style("double") { |s| s.border_all = { style: :double, color: "FF000000" } }
  wb.style("dash_dot") { |s| s.border_all = { style: :dash_dot, color: "FF000000" } }
  wb.style("medium_dash_dot") { |s| s.border_all = { style: :medium_dash_dot, color: "FF000000" } }
  wb.style("dash_dot_dot") { |s| s.border_all = { style: :dash_dot_dot, color: "FF000000" } }
  wb.style("slanted") { |s| s.border_all = { style: :slant_dash_dot, color: "FF000000" } }
  wb.style("diagonal") { |s| s.border_diagonal = { style: :thin, color: "FF000000", up: true, down: true } }

  wb.sheet("Borders") do |s|
    s.column(0, width: 18)
    s.column(1, width: 18)
    s.print_options(grid_lines: true)

    s.row(["Border Style", "Cell Preview"])
    s.row(["Thin", "Thin Border"], cell_styles: { 1 => "thin" })
    s.row(["Medium", "Medium Border"], cell_styles: { 1 => "medium" })
    s.row(["Thick", "Thick Border"], cell_styles: { 1 => "thick" })
    s.row(["Hair", "Hair Border"], cell_styles: { 1 => "hair" })
    s.row(["Dashed", "Dashed Border"], cell_styles: { 1 => "dashed" })
    s.row(["Medium Dashed", "Medium Dashed"], cell_styles: { 1 => "medium_dashed" })
    s.row(["Dotted", "Dotted Border"], cell_styles: { 1 => "dotted" })
    s.row(["Double", "Double Border"], cell_styles: { 1 => "double" })
    s.row(["Dash-Dot", "Dash-Dot Border"], cell_styles: { 1 => "dash_dot" })
    s.row(["Medium Dash-Dot", "Medium Dash-Dot"], cell_styles: { 1 => "medium_dash_dot" })
    s.row(%w[Dash-Dot-Dot Dash-Dot-Dot], cell_styles: { 1 => "dash_dot_dot" })
    s.row(["Slanted Dash-Dot", "Slanted Border"], cell_styles: { 1 => "slanted" })
    s.row(["Diagonal (Cross)", "Diagonal Border"], cell_styles: { 1 => "diagonal" })
  end
end

# Read check
```

<hr/>

## Fill Solid Colors

Demonstrates solid cell background fill colors.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/fill_solid_colors/page-1.png" alt="Fill Solid Colors preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=fill_solid_colors)

```ruby
require "xlsxrb"

Xlsxrb.write("fill_solid_colors.xlsx") do |wb|
  wb.style("red_fill") { |s| s.fill_color = "FFFFC7CE" }
  wb.style("green_fill") { |s| s.fill_color = "FFC6EFCE" }
  wb.sheet("Fills") do |s|
    s.column(0, width: 11)
    s.column(1, width: 13)
    s.row(%w[Color Preview])
    s.row(["Red", "Red Fill"], cell_styles: { 1 => "red_fill" })
    s.row(["Green", "Green Fill"], cell_styles: { 1 => "green_fill" })
  end
end
```

<hr/>

## Fill Patterns

Demonstrates standard pattern fills (darkGray, darkGrid) in cell backgrounds.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/fill_patterns/page-1.png" alt="Fill Patterns preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=fill_patterns)

```ruby
require "xlsxrb"

Xlsxrb.write("fill_patterns.xlsx") do |wb|
  wb.style("dark_gray") { |s| s.fill(pattern_type: :dark_gray, foreground_color: "FFC0C0C0", background_color: "FFFFFFFF") }
  wb.style("grid_fill") { |s| s.fill(pattern_type: :dark_grid, foreground_color: "FFC0C0C0", background_color: "FFFFFFFF") }
  wb.sheet("Patterns") do |s|
    s.column(0, width: 13)
    s.column(1, width: 14)
    s.row(%w[Pattern Preview])
    s.row(["Dark Gray", "Pattern Fill"], cell_styles: { 1 => "dark_gray" })
    s.row(["Dark Grid", "Grid Fill"], cell_styles: { 1 => "grid_fill" })
  end
end
```

<hr/>

## Fill Gradients

Demonstrates linear gradients inside cell backgrounds.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/fill_gradients/page-1.png" alt="Fill Gradients preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=fill_gradients)

```ruby
require "xlsxrb"

Xlsxrb.write("fill_gradients.xlsx") do |wb|
  wb.style("gradient") do |style|
    style.fill_gradient(type: :linear, degree: 45, stops: [
                          { position: 0, color: "FFFFFFFF" },
                          { position: 1, color: "FF4F81BD" }
                        ])
  end
  wb.sheet("Gradients") do |s|
    s.column(0, width: 14)
    s.column(1, width: 15)
    s.row(["Normal Cell", "Gradient Cell"], cell_styles: { 1 => "gradient" })
  end
end
```

<hr/>

## Sheet Tab Colors

Demonstrates customizing tab colors of individual worksheets.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/sheet_tab_colors/page-1.png" alt="Sheet Tab Colors preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/baselines/sheet_tab_colors/page-2.png" alt="Sheet Tab Colors preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/sheet_tab_colors_page-2.png" alt="Sheet Tab Colors preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=sheet_tab_colors)

```ruby
require "xlsxrb"

Xlsxrb.write("sheet_tab_colors.xlsx") do |wb|
  wb.sheet("Red Tab") do |s|
    s.column(0, width: 18)
    s.sheet_properties(tab_color: :red)
    s.row(["Red tab sheet"])
  end
  wb.sheet("Green Tab") do |s|
    s.sheet_properties(tab_color: :green)
    s.row(["Green tab sheet"])
  end
end
```

<hr/>

## Align Horizontal

Demonstrates horizontal text alignment (left, center, right).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/align_horizontal/page-1.png" alt="Align Horizontal preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=align_horizontal)

```ruby
require "xlsxrb"

Xlsxrb.write("align_horizontal.xlsx") do |wb|
  wb.style("left") { |s| s.align_horizontal = :left }
  wb.style("center") { |s| s.align_horizontal = :center }
  wb.style("right") { |s| s.align_horizontal = :right }
  wb.sheet("Alignment") do |s|
    s.print_options(grid_lines: true)
    s.column(0, width: 20)
    s.column(1, width: 20)
    s.column(2, width: 20)
    s.row(%w[Left Center Right], cell_styles: { 0 => "left", 1 => "center", 2 => "right" })
  end
end
```

<hr/>

## Align Horizontal Fill

Demonstrates horizontal fill alignment (repeats value to fill cell width).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/align_horizontal_fill/page-1.png" alt="Align Horizontal Fill preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=align_horizontal_fill)

```ruby
require "xlsxrb"

Xlsxrb.write("align_horizontal_fill.xlsx") do |wb|
  wb.style("fill_align") { |s| s.align_horizontal = :fill }
  wb.sheet("Alignment") do |s|
    s.column(0, width: 30)
    s.row(["X "], cell_styles: { 0 => "fill_align" })
  end
end
```

<hr/>

## Align Horizontal Justify

Demonstrates horizontal justify text alignment.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/align_horizontal_justify/page-1.png" alt="Align Horizontal Justify preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=align_horizontal_justify)

```ruby
require "xlsxrb"

Xlsxrb.write("align_horizontal_justify.xlsx") do |wb|
  wb.style("justify_align") do |s|
    s.align_horizontal = :justify
    s.wrap_text = true
  end
  wb.sheet("Alignment") do |s|
    s.column(0, width: 25)
    s.row(["Justified alignment wraps and distributes text evenly."], cell_styles: { 0 => "justify_align" })
  end
end
```

<hr/>

## Align Vertical

Demonstrates vertical text alignment (top, center, bottom).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/align_vertical/page-1.png" alt="Align Vertical preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=align_vertical)

```ruby
require "xlsxrb"

Xlsxrb.write("align_vertical.xlsx") do |wb|
  wb.style("top") { |s| s.align_vertical = :top }
  wb.style("center") { |s| s.align_vertical = :center }
  wb.style("bottom") { |s| s.align_vertical = :bottom }
  wb.sheet("Vertical Alignment") do |s|
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.column(2, width: 10)
    s.print_options(grid_lines: true)
    s.row(%w[Top Center Bottom], cell_styles: { 0 => "top", 1 => "center", 2 => "bottom" }, height: 40)
  end
end
```

<hr/>

## Align Text Wrap

Demonstrates auto-wrapping multi-line text inside narrow cells.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/align_text_wrap/page-1.png" alt="Align Text Wrap preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=align_text_wrap)

```ruby
require "xlsxrb"

Xlsxrb.write("align_text_wrap.xlsx") do |wb|
  wb.style("wrap") { |s| s.wrap_text = true }
  wb.sheet("Text Wrap") do |s|
    s.print_options(grid_lines: true)
    s.column(0, width: 15)
    s.row(["This is a long sentence that wraps inside the cell."], cell_styles: { 0 => "wrap" })
  end
end
```

<hr/>

## Align Text Rotation

Demonstrates text rotated by specific angles (45, 90 degrees).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/align_text_rotation/page-1.png" alt="Align Text Rotation preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=align_text_rotation)

```ruby
require "xlsxrb"

Xlsxrb.write("align_text_rotation.xlsx") do |wb|
  wb.style("rot_45") { |s| s.text_rotation = 45 }
  wb.style("rot_90") { |s| s.text_rotation = 90 }
  wb.sheet("Rotation") do |s|
    s.column(0, width: 14)
    s.column(1, width: 10)
    s.print_options(grid_lines: true)
    s.row(["Rotated 45", "Rotated 90"], cell_styles: { 0 => "rot_45", 1 => "rot_90" }, height: 50)
  end
end
```

<hr/>

## Align Indent

Demonstrates text indentation inside cells.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/align_indent/page-1.png" alt="Align Indent preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=align_indent)

```ruby
require "xlsxrb"

Xlsxrb.write("align_indent.xlsx") do |wb|
  wb.style("indent_1") do |s|
    s.align_horizontal = :left
    s.indent = 1
  end
  wb.style("indent_3") do |s|
    s.align_horizontal = :left
    s.indent = 3
  end
  wb.sheet("Indent") do |s|
    s.column(0, width: 16)
    s.print_options(grid_lines: true)
    s.row(["No Indent"])
    s.row(["Indent 1"], cell_styles: { 0 => "indent_1" })
    s.row(["Indent 3"], cell_styles: { 0 => "indent_3" })
  end
end
```

<hr/>

## Col Widths

Demonstrates setting custom column widths.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/col_widths/page-1.png" alt="Col Widths preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=col_widths)

```ruby
require "xlsxrb"

Xlsxrb.write("col_widths.xlsx") do |wb|
  wb.style("border") { |style| style.border_all = { style: :thin, color: "FF000000" } }
  wb.sheet("Widths") do |s|
    s.column(0, width: 30)
    s.column(1, width: 10)
    s.row(["Wide Column A", "Narrow B"], cell_styles: %w[border border])
  end
end
```

<hr/>

## Col Width Tall

Demonstrates setting very wide column widths.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/col_width_tall/page-1.png" alt="Col Width Tall preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=col_width_tall)

```ruby
require "xlsxrb"

Xlsxrb.write("col_width_tall.xlsx") do |wb|
  wb.style("border") { |style| style.border_all = { style: :thin, color: "FF000000" } }
  wb.sheet("Col Width") do |s|
    s.column(0, width: 50)
    s.column(1, width: 10)
    s.row(["Very Wide Column (Width 50)", "Normal (10)"], cell_styles: %w[border border])
  end
end
```

<hr/>

## Row Heights

Demonstrates setting custom row heights.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/row_heights/page-1.png" alt="Row Heights preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=row_heights)

```ruby
require "xlsxrb"

Xlsxrb.write("row_heights.xlsx") do |wb|
  wb.style("border") { |style| style.border_all = { style: :thin, color: "FF000000" } }
  wb.sheet("Heights") do |s|
    s.column(0, width: 14)
    s.column(1, width: 8)
    s.row(["Normal Row", ""], cell_styles: %w[border border])
    s.row(["Tall Row", ""], height: 40, cell_styles: %w[border border])
  end
end
```

<hr/>

## Row Height Tall

Demonstrates setting very tall row heights.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/row_height_tall/page-1.png" alt="Row Height Tall preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=row_height_tall)

```ruby
require "xlsxrb"

Xlsxrb.write("row_height_tall.xlsx") do |wb|
  wb.style("border") { |style| style.border_all = { style: :thin, color: "FF000000" } }
  wb.sheet("Row Height") do |s|
    s.column(0, width: 26)
    s.column(1, width: 8)
    s.row(["Very Tall Row (Height 60)", ""], height: 60, cell_styles: %w[border border])
    s.row(["Normal Row", ""], cell_styles: %w[border border])
  end
end
```

<hr/>

## Merge Freeze

Demonstrates merging a cell range into a single cell, and freezing the top rows of a sheet.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/merge_freeze/page-1.png" alt="Merge Freeze preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=merge_freeze)

```ruby
require "xlsxrb"

Xlsxrb.write("merge_freeze.xlsx") do |wb|
  wb.style("title") do |style|
    style.border_all = { style: :thin, color: "FF000000" }
    style.align_horizontal = :center
  end
  wb.style("border") { |style| style.border_all = { style: :thin, color: "FF000000" } }
  wb.sheet("Merge & Freeze") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 14)
    s.column(1, width: 14)
    s.column(2, width: 14)
    s.freeze_pane(row: 2, column: 0)
    s.row(["Merged Title Row", nil, nil], cell_styles: %w[title title title])
    s.row(["Header A", "Header B", "Header C"], cell_styles: %w[border border border])
    s.row(["Row 1 Col A", "Row 1 Col B", "Row 1 Col C"], cell_styles: %w[border border border])
    s.row(["Row 2 Col A", "Row 2 Col B", "Row 2 Col C"], cell_styles: %w[border border border])

    s.merge("A1:C1")
  end
end
```

<hr/>

## Col Grouping

Demonstrates outline grouping for columns.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/col_grouping/page-1.png" alt="Col Grouping preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=col_grouping)

```ruby
require "xlsxrb"

Xlsxrb.write("col_grouping.xlsx") do |wb|
  wb.style("border") { |style| style.border_all = { style: :thin, color: "FF000000" } }
  wb.sheet("Col Grouping") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10, outline_level: 0)
    s.column(1, width: 17, outline_level: 1)
    s.column(2, width: 17, outline_level: 1)
    s.row(["Col A", "Col B (Grouped)", "Col C (Grouped)"], cell_styles: %w[border border border])
  end
end
```

<hr/>

## Row Grouping

Demonstrates outline grouping for rows.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/row_grouping/page-1.png" alt="Row Grouping preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=row_grouping)

```ruby
require "xlsxrb"

Xlsxrb.write("row_grouping.xlsx") do |wb|
  wb.style("parent") do |style|
    style.border_all = { style: :thin, color: "FF000000" }
    style.bold = true
  end
  wb.style("child") do |style|
    style.border_all = { style: :thin, color: "FF000000" }
    style.align_horizontal = :left
    style.indent = 2
  end
  wb.sheet("Row Grouping") do |s|
    s.column(0, width: 16)
    s.column(1, width: 8)
    s.row(["Parent Row 1", ""], cell_styles: %w[parent parent])
    s.row(["Child Row 1.1", ""], outline_level: 1, cell_styles: %w[child child])
    s.row(["Child Row 1.2", ""], outline_level: 1, cell_styles: %w[child child])
  end
end
```

<hr/>

## Cell Num Currency Jpy

Demonstrates Yen Currency format code formatting.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_num_currency_jpy/page-1.png" alt="Cell Num Currency Jpy preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_num_currency_jpy)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_num_currency_jpy.xlsx") do |wb|
  wb.style("jpy") { |s| s.number_format = "¥#,##0;[Red]¥-#,##0" }
  wb.sheet("JPY Currency") do |s|
    s.column(0, width: 15)
    s.column(1, width: 13)
    s.row(%w[Format Value])
    s.row(["Positive Yen", 12_500], cell_styles: { 1 => "jpy" })
    s.row(["Negative Yen", -8000], cell_styles: { 1 => "jpy" })
  end
end
```

<hr/>

## Cell Num Percent Decimals

Demonstrates percentages with two decimal places (0.00%).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_num_percent_decimals/page-1.png" alt="Cell Num Percent Decimals preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_num_percent_decimals)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_num_percent_decimals.xlsx") do |wb|
  wb.style("pct2") { |s| s.number_format = "0.00%" }
  wb.sheet("Percents") do |s|
    s.column(0, width: 24)
    s.column(1, width: 12)
    s.row(%w[Format Value])
    s.row(["Percent with 2 Decimals", 0.12345], cell_styles: { 1 => "pct2" })
  end
end
```

<hr/>

## Cell Num Scientific

Demonstrates scientific number formats (0.00E+00).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_num_scientific/page-1.png" alt="Cell Num Scientific preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_num_scientific)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_num_scientific.xlsx") do |wb|
  wb.style("sci") { |s| s.number_format = "0.00E+00" }
  wb.sheet("Scientific") do |s|
    s.column(0, width: 18)
    s.column(1, width: 14)
    s.row(%w[Format Value])
    s.row(["Scientific", 123_456_789.0], cell_styles: { 1 => "sci" })
    s.row(["Small Scientific", 0.00001234], cell_styles: { 1 => "sci" })
  end
end
```

<hr/>

## Cell Num Fractions

Demonstrates fraction number formats (# ?/?).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_num_fractions/page-1.png" alt="Cell Num Fractions preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_num_fractions)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_num_fractions.xlsx") do |wb|
  wb.style("frac") { |s| s.number_format = "# ?/?" }
  wb.sheet("Fractions") do |s|
    s.column(0, width: 11)
    s.column(1, width: 10)
    s.row(%w[Format Value])
    s.row(["Half", 0.5], cell_styles: { 1 => "frac" })
    s.row(["Third", 0.3333], cell_styles: { 1 => "frac" })
    s.row(["Quarter", 0.75], cell_styles: { 1 => "frac" })
  end
end
```

<hr/>

## Cell Num Custom Colors

Demonstrates custom colored formats for positive and negative numbers.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cell_num_custom_colors/page-1.png" alt="Cell Num Custom Colors preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cell_num_custom_colors)

```ruby
require "xlsxrb"

Xlsxrb.write("cell_num_custom_colors.xlsx") do |wb|
  wb.style("custom_color") { |s| s.number_format = "[Green]#,##0;[Red]-#,##0" }
  wb.sheet("Custom Colors") do |s|
    s.column(0, width: 18)
    s.column(1, width: 13)
    s.row(%w[Format Value])
    s.row(["Positive (Green)", 5000], cell_styles: { 1 => "custom_color" })
    s.row(["Negative (Red)", -2500], cell_styles: { 1 => "custom_color" })
  end
end
```

<hr/>

## Conditional Formatting

Demonstrates adding conditional formatting rules that style cells automatically based on value ranges.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/conditional_formatting/page-1.png" alt="Conditional Formatting preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=conditional_formatting)

```ruby
require "xlsxrb"

Xlsxrb.write("conditional_formatting.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("Scores") do |s|
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.column(2, width: 10)
    s.column(3, width: 10)
    s.row([90, 45, 72, 88], cell_styles: %w[center center center center])

    s.conditional_format("A1:D1",
                         type: :cell_is, operator: :greater_than,
                         formulas: "80", priority: 1,
                         fill_color: "FFFFC7CE")
  end
end
```

<hr/>

## Cf Color Scale

Demonstrates color scale/heatmap conditional formatting.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_color_scale/page-1.png" alt="Cf Color Scale preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_color_scale)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_color_scale.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("Colors") do |s|
    s.column(0, width: 12)
    s.row([10], cell_styles: "center")
    s.row([50], cell_styles: "center")
    s.row([90], cell_styles: "center")
    s.conditional_format("A1:A3", type: :color_scale, priority: 1)
  end
end
```

<hr/>

## Cf Data Bar

Demonstrates data bar visual conditional formatting indicators.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_data_bar/page-1.png" alt="Cf Data Bar preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_data_bar)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_data_bar.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("Data Bars") do |s|
    s.column(0, width: 14)
    s.row([20], cell_styles: "center")
    s.row([60], cell_styles: "center")
    s.row([100], cell_styles: "center")
    s.conditional_format("A1:A3", type: :data_bar, priority: 1, data_bar: { color: "FF0070C0" })
  end
end
```

<hr/>

## Cf Icon Set

Demonstrates icon set indicators (red/yellow/green arrows).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_icon_set/page-1.png" alt="Cf Icon Set preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_icon_set)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_icon_set.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("Icons") do |s|
    s.column(0, width: 14)
    s.row([25], cell_styles: "center")
    s.row([50], cell_styles: "center")
    s.row([75], cell_styles: "center")
    s.conditional_format("A1:A3", type: :icon_set, icon_set: { icon_style: :three_arrows }, priority: 1)
  end
end
```

<hr/>

## Cf Cell Greater Than

Demonstrates conditional formatting highlighting cells greater than a threshold.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_cell_greater_than/page-1.png" alt="Cf Cell Greater Than preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_cell_greater_than)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_cell_greater_than.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("CF Greater") do |s|
    s.column(0, width: 12)
    s.row(["Values"])
    s.row([25], cell_styles: "center")
    s.row([75], cell_styles: "center")
    s.row([10], cell_styles: "center")
    s.conditional_format("A2:A4", type: :cell_is, operator: :greater_than, formulas: "50", fill_color: "FFFFC7CE")
  end
end
```

<hr/>

## Cf Cell Less Than

Demonstrates conditional formatting highlighting cells less than a threshold.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_cell_less_than/page-1.png" alt="Cf Cell Less Than preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_cell_less_than)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_cell_less_than.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("CF Less") do |s|
    s.column(0, width: 12)
    s.row(["Values"])
    s.row([25], cell_styles: "center")
    s.row([75], cell_styles: "center")
    s.row([10], cell_styles: "center")
    s.conditional_format("A2:A4", type: :cell_is, operator: :less_than, formulas: "20", fill_color: "FFFFC7CE")
  end
end
```

<hr/>

## Cf Cell Equal To

Demonstrates conditional formatting highlighting cells equal to a target value.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_cell_equal_to/page-1.png" alt="Cf Cell Equal To preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_cell_equal_to)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_cell_equal_to.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("CF Equal") do |s|
    s.column(0, width: 12)
    s.row(["Values"])
    s.row([10], cell_styles: "center")
    s.row([20], cell_styles: "center")
    s.row([10], cell_styles: "center")
    s.conditional_format("A2:A4", type: :cell_is, operator: :equal, formulas: "10", fill_color: "FFFFC7CE")
  end
end
```

<hr/>

## Cf Cell Between

Demonstrates conditional formatting highlighting cells within a range.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_cell_between/page-1.png" alt="Cf Cell Between preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_cell_between)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_cell_between.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("CF Between") do |s|
    s.column(0, width: 12)
    s.row(["Values"])
    s.row([15], cell_styles: "center")
    s.row([25], cell_styles: "center")
    s.row([5], cell_styles: "center")
    s.conditional_format("A2:A4", type: :cell_is, operator: :between, formulas: %w[10 20], fill_color: :green)
  end
end
```

<hr/>

## Cf Cell Greater Equal

Demonstrates conditional formatting highlighting cells greater than or equal to a threshold.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_cell_greater_equal/page-1.png" alt="Cf Cell Greater Equal preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_cell_greater_equal)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_cell_greater_equal.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("CF Greater Equal") do |s|
    s.column(0, width: 12)
    s.row(["Values"])
    s.row([10], cell_styles: "center")
    s.row([50], cell_styles: "center")
    s.row([100], cell_styles: "center")
    s.conditional_format("A2:A4", type: :cell_is, operator: :greater_than_or_equal, formulas: "50", fill_color: "FFFFC7CE")
  end
end
```

<hr/>

## Cf Contains Text

Demonstrates conditional formatting highlighting cells containing specific text.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_contains_text/page-1.png" alt="Cf Contains Text preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_contains_text)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_contains_text.xlsx") do |wb|
  wb.sheet("CF Contains") do |s|
    s.column(0, width: 12)
    s.row(["Status"])
    s.row(["Error"])
    s.row(["Success"])
    s.row(["Pending"])
    s.conditional_format("A2:A4", type: :contains_text, operator: :contains_text, text: "Error", formulas: 'NOT(ISERROR(SEARCH("Error",A2)))', fill_color: :red)
  end
end
```

<hr/>

## Cf Begins With

Demonstrates conditional formatting highlighting cells starting with specific text.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_begins_with/page-1.png" alt="Cf Begins With preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_begins_with)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_begins_with.xlsx") do |wb|
  wb.sheet("CF Begins") do |s|
    s.column(0, width: 12)
    s.row(["Code"])
    s.row(["A-100"])
    s.row(["B-200"])
    s.row(["A-300"])
    s.conditional_format("A2:A4", type: :begins_with, operator: :begins_with, text: "A", formulas: 'LEFT(A2,1)="A"', fill_color: "FFFFC7CE")
  end
end
```

<hr/>

## Cf Ends With

Demonstrates conditional formatting highlighting cells ending with specific text.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_ends_with/page-1.png" alt="Cf Ends With preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_ends_with)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_ends_with.xlsx") do |wb|
  wb.sheet("CF Ends") do |s|
    s.column(0, width: 12)
    s.row(["Code"])
    s.row(["100-Z"])
    s.row(["200-Y"])
    s.row(["300-Z"])
    s.conditional_format("A2:A4", type: :ends_with, operator: :ends_with, text: "Z", formulas: 'RIGHT(A2,1)="Z"', fill_color: "FFFFC7CE")
  end
end
```

<hr/>

## Cf Expression Formula

Demonstrates conditional formatting using a custom formula expression.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/cf_expression_formula/page-1.png" alt="Cf Expression Formula preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=cf_expression_formula)

```ruby
require "xlsxrb"

Xlsxrb.write("cf_expression_formula.xlsx") do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("CF Expression") do |s|
    s.column(0, width: 12)
    s.row(["Values"])
    s.row([10], cell_styles: "center")
    s.row([20], cell_styles: "center")
    s.row([30], cell_styles: "center")
    s.row([100], cell_styles: "center") # Average is 40. 100 is above average.
    s.conditional_format("A2:A5", type: :expression, formulas: "A2>AVERAGE($A$2:$A$5)", fill_color: "FFFFC7CE")
  end
end
```

<hr/>

## Chart Bar

Demonstrates embedding a standard 2D Bar Chart referencing worksheet cell ranges.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_bar/page-1.png" alt="Chart Bar preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_bar)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_bar.xlsx") do |wb|
  wb.sheet("Sales Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[Month Value])
    s.row(["Jan", 100])
    s.row(["Feb", 200])

    s.chart(
      type: :column,
      title: "Monthly Sales",
      from_column: 2,
      from_row: 0,
      to_column: 7,
      to_row: 12,
      series: [
        { categories: "'Sales Data'!$A$2:$A$3", values: "'Sales Data'!$B$2:$B$3", fill: { color: "4F81BD" } }
      ]
    )
  end
end
```

<hr/>

## Chart Bar Stacked

Demonstrates embedding a stacked 2D Bar Chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_bar_stacked/page-1.png" alt="Chart Bar Stacked preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_bar_stacked)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_bar_stacked.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.column(0, width: 10)
    s.column(1, width: 11)
    s.column(2, width: 11)
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.row(["Year", "Sales A", "Sales B"])
    s.row([2024, 100, 150])
    s.row([2025, 120, 180])
    s.row([2026, 140, 210])
    s.chart(
      type: :column,
      grouping: :stacked,
      title: "Stacked Bar Chart",
      from_column: 0, from_row: 5, to_column: 7, to_row: 17,
      series: [
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$B$2:$B$4", name: "'Data'!$B$1", fill: { color: "4F81BD" } },
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$C$2:$C$4", name: "'Data'!$C$1", fill: { color: "C0504D" } }
      ]
    )
  end
end
```

<hr/>

## Chart Bar Percent Stacked

Demonstrates embedding a 100% stacked 2D Bar Chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_bar_percent_stacked/page-1.png" alt="Chart Bar Percent Stacked preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_bar_percent_stacked)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_bar_percent_stacked.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.column(0, width: 10)
    s.column(1, width: 11)
    s.column(2, width: 11)
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.row(["Year", "Sales A", "Sales B"])
    s.row([2024, 100, 150])
    s.row([2025, 120, 180])
    s.row([2026, 140, 210])
    s.chart(
      type: :column,
      grouping: :percent_stacked,
      title: "100% Stacked Bar Chart",
      from_column: 0, from_row: 5, to_column: 7, to_row: 17,
      series: [
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$B$2:$B$4", name: "'Data'!$B$1", fill: { color: "4F81BD" } },
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$C$2:$C$4", name: "'Data'!$C$1", fill: { color: "C0504D" } }
      ]
    )
  end
end
```

<hr/>

## Chart Data Table

Demonstrates embedding a chart data table (<c:dTable>) beneath a clustered column chart along with custom bar gap width using ChartBuilder.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_data_table/page-1.png" alt="Chart Data Table preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_data_table)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_data_table.xlsx") do |wb|
  wb.sheet("Sales") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 14)
    s.column(1, width: 12)
    s.column(2, width: 12)

    s.row(%w[Quarter North South])
    s.row(["Q1", 120, 95])
    s.row(["Q2", 150, 110])
    s.row(["Q3", 180, 145])
    s.row(["Q4", 210, 175])

    s.chart(:column, title: "Quarterly Sales with Data Table", from_column: 0, from_row: 6, to_column: 8, to_row: 22) do |c|
      c.series(name: "Sales!$B$1", categories: "Sales!$A$2:$A$5", values: "Sales!$B$2:$B$5", fill: { color: "2563EB" })
      c.series(name: "Sales!$C$1", categories: "Sales!$A$2:$A$5", values: "Sales!$C$2:$C$5", fill: { color: "F59E0B" })
      c.gap_width = 65
      c.data_table(show_horizontal_border: true, show_vertical_border: true, show_outline: true, show_keys: true)
    end
  end
end
```

<hr/>

## Chart Line

Demonstrates embedding a standard 2D Line Chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_line/page-1.png" alt="Chart Line preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_line)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_line.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[Day Value])
    s.row(["Mon", 10])
    s.row(["Tue", 15])
    s.row(["Wed", 12])
    s.chart(
      type: :line,
      title: "Daily Value",
      from_column: 2, from_row: 0, to_column: 7, to_row: 12,
      series: [{ categories: "Data!$A$2:$A$4", values: "Data!$B$2:$B$4", line: { color: "4F81BD", width: 2.0 } }]
    )
  end
end
```

<hr/>

## Chart Line Stacked

Demonstrates embedding a stacked 2D Line Chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_line_stacked/page-1.png" alt="Chart Line Stacked preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_line_stacked)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_line_stacked.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.column(0, width: 10)
    s.column(1, width: 11)
    s.column(2, width: 11)
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.row(["Year", "Sales A", "Sales B"])
    s.row([2024, 100, 150])
    s.row([2025, 120, 180])
    s.row([2026, 140, 210])
    s.chart(
      type: :line,
      grouping: :stacked,
      title: "Stacked Line Chart",
      from_column: 0, from_row: 5, to_column: 7, to_row: 17,
      series: [
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$B$2:$B$4", name: "'Data'!$B$1", line: { color: "4F81BD", width: 2.0 } },
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$C$2:$C$4", name: "'Data'!$C$1", line: { color: "C0504D", width: 2.0 } }
      ]
    )
  end
end
```

<hr/>

## Chart Area

Demonstrates embedding a standard 2D Area Chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_area/page-1.png" alt="Chart Area preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_area)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_area.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[Day Value])
    s.row(["Mon", 10])
    s.row(["Tue", 15])
    s.chart(
      type: :area,
      title: "Daily Area",
      from_column: 2, from_row: 0, to_column: 7, to_row: 12,
      series: [{ categories: "Data!$A$2:$A$3", values: "Data!$B$2:$B$3", fill: { color: "4F81BD" } }]
    )
  end
end
```

<hr/>

## Chart Area Stacked

Demonstrates embedding a stacked 2D Area Chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_area_stacked/page-1.png" alt="Chart Area Stacked preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_area_stacked)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_area_stacked.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.column(0, width: 10)
    s.column(1, width: 11)
    s.column(2, width: 11)
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.row(["Year", "Sales A", "Sales B"])
    s.row([2024, 100, 150])
    s.row([2025, 120, 180])
    s.row([2026, 140, 210])
    s.chart(
      type: :area,
      grouping: :stacked,
      title: "Stacked Area Chart",
      from_column: 0, from_row: 5, to_column: 7, to_row: 17,
      series: [
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$B$2:$B$4", name: "'Data'!$B$1", fill: { color: "4F81BD" } },
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$C$2:$C$4", name: "'Data'!$C$1", fill: { color: "C0504D" } }
      ]
    )
  end
end
```

<hr/>

## Chart Pie

Demonstrates embedding a standard 2D Pie Chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_pie/page-1.png" alt="Chart Pie preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_pie)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_pie.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[Label Percent])
    s.row(["Yes", 70])
    s.row(["No", 30])
    s.chart(
      type: :pie,
      title: "Responses",
      from_column: 2, from_row: 0, to_column: 7, to_row: 12,
      series: [{
        categories: "Data!$A$2:$A$3",
        values: "Data!$B$2:$B$3",
        data_points: [
          { index: 0, fill: { color: "4F81BD" } },
          { index: 1, fill: { color: "C0504D" } }
        ]
      }]
    )
  end
end
```

<hr/>

## Chart Doughnut

Demonstrates embedding a standard 2D Doughnut Chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_doughnut/page-1.png" alt="Chart Doughnut preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_doughnut)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_doughnut.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[Label Percent])
    s.row(["A", 40])
    s.row(["B", 60])
    s.chart(
      type: :doughnut,
      title: "Ratio",
      from_column: 2, from_row: 0, to_column: 7, to_row: 12,
      series: [{
        categories: "Data!$A$2:$A$3",
        values: "Data!$B$2:$B$3",
        data_points: [
          { index: 0, fill: { color: "4F81BD" } },
          { index: 1, fill: { color: "C0504D" } }
        ]
      }]
    )
  end
end
```

<hr/>

## Chart Doughnut Options

Demonstrates configuring doughnut chart hole size (70%) and first slice starting angle (90 degrees) via ChartBuilder.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_doughnut_options/page-1.png" alt="Chart Doughnut Options preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_doughnut_options)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_doughnut_options.xlsx") do |wb|
  wb.sheet("Share") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 16)
    s.column(1, width: 12)

    s.row(%w[Segment Share])
    s.row(["Enterprise", 45])
    s.row(["Mid-Market", 30])
    s.row(["SMB", 25])

    s.chart(:doughnut, title: "Market Share (Hole 70%, 90 deg)", from_column: 3, from_row: 0, to_column: 10, to_row: 14) do |c|
      c.hole_size = 70
      c.first_slice_angle = 90
      c.legend(position: :right)
      c.series(
        name: "Share!$B$1",
        categories: "Share!$A$2:$A$4",
        values: "Share!$B$2:$B$4",
        data_points: [
          { index: 0, fill: { color: "1E40AF" } },
          { index: 1, fill: { color: "3B82F6" } },
          { index: 2, fill: { color: "93C5FD" } }
        ]
      )
    end
  end
end
```

<hr/>

## Chart Scatter

Demonstrates embedding a standard 2D Scatter Plot.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_scatter/page-1.png" alt="Chart Scatter preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_scatter)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_scatter.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[X Y])
    s.row([1, 10])
    s.row([2, 15])
    s.chart(
      type: :scatter,
      title: "Scatter Plot",
      from_column: 2, from_row: 0, to_column: 7, to_row: 12,
      series: [{ categories: "Data!$A$2:$A$3", values: "Data!$B$2:$B$3", line: { color: "4F81BD", width: 2.0 } }]
    )
  end
end
```

<hr/>

## Chart Radar

Demonstrates embedding a standard 2D Radar Chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/chart_radar/page-1.png" alt="Chart Radar preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=chart_radar)

```ruby
require "xlsxrb"

Xlsxrb.write("chart_radar.xlsx") do |wb|
  wb.sheet("Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[Stat Value])
    s.row(["Atk", 80])
    s.row(["Def", 60])
    s.chart(
      type: :radar,
      title: "Stats",
      from_column: 2, from_row: 0, to_column: 7, to_row: 12,
      series: [{ categories: "Data!$A$2:$A$3", values: "Data!$B$2:$B$3", line: { color: "4F81BD", width: 2.0 } }]
    )
  end
end
```

<hr/>

## Sparkline Line

Demonstrates embedded line sparklines in cell ranges.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/sparkline_line/page-1.png" alt="Sparkline Line preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/sparkline_line_page-2.png" alt="Sparkline Line preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=sparkline_line)

```ruby
require "xlsxrb"

Xlsxrb.write("sparkline_line.xlsx") do |wb|
  wb.sheet("Sparkline") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 8)
    s.column(1, width: 8)
    s.column(2, width: 8)
    s.column(3, width: 8)
    s.column(4, width: 14)
    s.row([10, 20, 15, 30, nil])
    s.sparkline_group(
      type: :line,
      markers: true,
      color_series: "FF000000",
      color_markers: :red,
      sparklines: [{ location_ref: "E1", data_ref: "Sparkline!A1:D1" }]
    )
  end
end
```

<hr/>

## Sparkline Column

Demonstrates embedded column sparklines in cell ranges.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/sparkline_column/page-1.png" alt="Sparkline Column preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=sparkline_column)

```ruby
require "xlsxrb"

Xlsxrb.write("sparkline_column.xlsx") do |wb|
  wb.sheet("Sparkline") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 8)
    s.column(1, width: 8)
    s.column(2, width: 8)
    s.column(3, width: 8)
    s.column(4, width: 14)
    s.row([5, 12, 8, 15, nil])
    s.sparkline_group(
      type: :column,
      sparklines: [{ location_ref: "E1", data_ref: "Sparkline!A1:D1" }]
    )
  end
end
```

<hr/>

## Table Styles

Demonstrates creating native Excel formatted tables (ListObjects) with named table styles, headers, and column definitions.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/table_styles/page-1.png" alt="Table Styles preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=table_styles)

```ruby
require "xlsxrb"

Xlsxrb.write("table_styles.xlsx") do |wb|
  wb.sheet("Table Example") do |sheet|
    sheet.column(0, width: 8)
    sheet.column(1, width: 16)
    sheet.column(2, width: 16)
    sheet.column(3, width: 14)
    sheet.row(%w[ID Name Department Salary])
    sheet.row([101, "Alice Smith", "Engineering", 120_000])
    sheet.row([102, "Bob Jones", "Marketing", 95_000])
    sheet.row([103, "Carol White", "Sales", 110_000])
    sheet.row([104, "David Brown", "Engineering", 130_000])

    sheet.table("A1:D5", columns: %w[ID Name Department Salary], name: "EmployeeTable", style_info: "TableStyleMedium9", totals_row_count: 0)
  end
end
```

<hr/>

## Table Header And Totals

Demonstrates TableBuilder configuration for visible totals rows with SUBTOTAL formulas and headerless tables with header_row_count = 0.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/table_header_and_totals/page-1.png" alt="Table Header And Totals preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=table_header_and_totals)

```ruby
require "xlsxrb"

Xlsxrb.write("table_header_and_totals.xlsx") do |wb|
  wb.style(:currency, number_format: "$#,##0")

  wb.sheet("Tables") do |s|
    s.column(0, width: 18)
    s.column(1, width: 12)
    s.column(2, width: 14)

    s.row(%w[Product Units Revenue])
    s.row(["Laptop", 12, 18_000], cell_styles: [nil, nil, :currency])
    s.row(["Monitor", 25, 10_000], cell_styles: [nil, nil, :currency])
    s.row(
      ["Total", Xlsxrb.formula("SUBTOTAL(109,B2:B3)", cached_value: 37), Xlsxrb.formula("SUBTOTAL(109,C2:C3)", cached_value: 28_000)],
      cell_styles: [nil, nil, :currency]
    )

    s.table("A1:C4", name: "SalesWithTotals", style_info: "TableStyleMedium2") do |t|
      t.column("Product", totals_row_label: "Total")
      t.column("Units", totals_row_function: :sum)
      t.column("Revenue", totals_row_function: :sum)
      t.totals_row_count = 1
      t.totals_row_shown = true
    end

    s.skip_rows(1)
    s.row(["Region East", 42, 51_000], cell_styles: [nil, nil, :currency])
    s.row(["Region West", 31, 39_000], cell_styles: [nil, nil, :currency])

    s.table("A6:C7", name: "HeaderlessTbl", style_info: "TableStyleLight9", columns: %w[Region Units Revenue]) do |t|
      t.header_row_count = 0
      t.totals_row_shown = false
    end
  end
end
```

<hr/>

## Pivot Table

Demonstrates embedding native Excel Pivot Tables summarizing regional data across quarters with sum aggregation.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/pivot_table/page-1.png" alt="Pivot Table preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=pivot_table)

```ruby
require "xlsxrb"

Xlsxrb.write("pivot_table.xlsx") do |wb|
  wb.sheet("SalesData") do |sheet|
    sheet.column(0..3, width: 14)
    sheet.row(%w[Region Quarter Sales Rep])
    sheet.row(["East", "Q1", 1000, "Alice"])
    sheet.row(["West", "Q1", 1500, "Bob"])
    sheet.row(["East", "Q2", 1200, "Alice"])
    sheet.row(["West", "Q2", 1800, "Bob"])
    sheet.row(["North", "Q1", 800, "Charlie"])
    sheet.row(["North", "Q2", 950, "Charlie"])

    sheet.row([])
    sheet.row([])
    # Pre-populate summary cells in the pivot table target region (A10:D15) for headless renderers
    sheet.row(["Sum of Sales", "Quarter", nil, nil])
    sheet.row(["Region", "Q1", "Q2", "Grand Total"])
    sheet.row(["East", 1000, 1200, 2200])
    sheet.row(["North", 800, 950, 1750])
    sheet.row(["West", 1500, 1800, 3300])
    sheet.row(["Grand Total", 3300, 3950, 7250])

    sheet.pivot_table(
      "SalesData!A1:D7",
      field_names: %w[Region Quarter Sales Rep],
      row_fields: ["Region"],
      data_fields: [{ field: "Sales", name: "Sum of Sales", subtotal: :sum }],
      column_fields: ["Quarter"],
      destination: "A10",
      name: "RegionalSalesSummary"
    )
  end
end
```

<hr/>

## Drawing Shapes

Demonstrates embedding vector shapes (rectangles, rounded rectangles, block arrows) with labels in worksheet drawings.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/drawing_shapes/page-1.png" alt="Drawing Shapes preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=drawing_shapes)

```ruby
require "xlsxrb"

Xlsxrb.write("drawing_shapes.xlsx") do |wb|
  wb.sheet("Shapes") do |sheet|
    sheet.column(0..4, width: 12)
    sheet.row(["Diagram with shapes and annotations"])
    sheet.row([])
    sheet.shape(preset: :rect, text: "Start", from_column: 0, from_row: 2, to_column: 1, to_row: 4)
    sheet.shape(preset: :right_arrow, text: "Next", from_column: 1, from_row: 3, to_column: 2, to_row: 4)
    sheet.shape(preset: :round_rect, text: "Processing", from_column: 2, from_row: 2, to_column: 4, to_row: 4)
  end
end
```

<hr/>

## Embedded Images

Demonstrates embedding raster PNG images in cell ranges.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/embedded_images/page-1.png" alt="Embedded Images preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=embedded_images)

```ruby
require "xlsxrb"
require "zlib"

def make_png(width, height, red, green, blue)
  png = "\x89PNG\r\n\x1a\n".dup.force_encoding("BINARY")
  ihdr_data = [width, height, 8, 2, 0, 0, 0].pack("N2C5")
  ihdr_chunk = "IHDR".dup.force_encoding("BINARY") + ihdr_data
  ihdr_crc = Zlib.crc32(ihdr_chunk)
  png << [ihdr_data.bytesize].pack("N") << ihdr_chunk << [ihdr_crc].pack("N")
  raw_data = Array.new(height) { "\x00".dup.force_encoding("BINARY") + ([red, green, blue].pack("C3") * width) }.join
  compressed = Zlib.deflate(raw_data)
  idat_chunk = "IDAT".dup.force_encoding("BINARY") + compressed
  idat_crc = Zlib.crc32(idat_chunk)
  png << [compressed.bytesize].pack("N") << idat_chunk << [idat_crc].pack("N")
  iend_chunk = "IEND".dup.force_encoding("BINARY")
  iend_crc = Zlib.crc32(iend_chunk)
  png << [0].pack("N") << iend_chunk << [iend_crc].pack("N")
  png
end

dummy_png = make_png(100, 100, 255, 0, 0)

Xlsxrb.write("embedded_images.xlsx") do |wb|
  wb.style("center") { |st| st.align_horizontal = :center }
  wb.sheet("Images") do |s|
    s.column(0, width: 20)
    s.column(1, width: 15)
    s.column(2, width: 15)
    s.column(3, width: 15)
    s.row(["Logo Target cell:", "", "", "Boundary"], cell_styles: [nil, "center", "center", "center"])
    s.row(["", "", "", ""])
    s.row(["", "", "", ""])
    s.row(["", "", "", ""])
    s.row(["", "", "", "Boundary End"], cell_styles: [nil, "center", "center", "center"])
    s.image(dummy_png, extension: "png", from_column: 1, from_row: 1, to_column: 3, to_row: 5)
  end
end
```

<hr/>

## Page Orientation Landscape

Demonstrates landscape page setup for printing.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview gallery-preview--page"><img src="../../test/visual/baselines/page_orientation_landscape/page-1.png" alt="Page Orientation Landscape preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=page_orientation_landscape)

```ruby
require "xlsxrb"

Xlsxrb.write("page_orientation_landscape.xlsx") do |wb|
  wb.sheet("Landscape") do |s|
    s.column(0, width: 25)
    s.column(1, width: 25)
    s.page_setup(orientation: :landscape)
    s.row(["Landscape Orientation sheet"])
  end
end
```

<hr/>

## Page Paper Size A3

Demonstrates setting paper size to A3 (paper size 8).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview gallery-preview--page"><img src="../../test/visual/baselines/page_paper_size_a3/page-1.png" alt="Page Paper Size A3 preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=page_paper_size_a3)

```ruby
require "xlsxrb"

Xlsxrb.write("page_paper_size_a3.xlsx") do |wb|
  wb.sheet("A3 Sheet") do |s|
    s.column(0, width: 25)
    s.column(1, width: 25)
    s.page_setup(paper_size: 8) # ISO A3 is paperSize="8"
    s.row(["ISO A3 Paper Size sheet"])
  end
end
```

<hr/>

## Page Margins Narrow

Demonstrates setting narrow page margins.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview gallery-preview--page"><img src="../../test/visual/baselines/page_margins_narrow/page-1.png" alt="Page Margins Narrow preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=page_margins_narrow)

```ruby
require "xlsxrb"

Xlsxrb.write("page_margins_narrow.xlsx") do |wb|
  wb.sheet("Narrow Margins") do |s|
    s.column(0, width: 25)
    s.column(1, width: 25)
    s.page_margins(top: 0.25, bottom: 0.25, left: 0.25, right: 0.25, header: 0.1, footer: 0.1)
    s.row(["Narrow Margins sheet"])
  end
end
```

<hr/>

## Page Margins Wide

Demonstrates setting wide page margins.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview gallery-preview--page"><img src="../../test/visual/baselines/page_margins_wide/page-1.png" alt="Page Margins Wide preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=page_margins_wide)

```ruby
require "xlsxrb"

Xlsxrb.write("page_margins_wide.xlsx") do |wb|
  wb.sheet("Wide Margins") do |s|
    s.column(0, width: 25)
    s.column(1, width: 25)
    s.page_margins(top: 1.0, bottom: 1.0, left: 1.0, right: 1.0, header: 0.5, footer: 0.5)
    s.row(["Wide Margins sheet"])
  end
end
```

<hr/>

## Page Header Footer

Demonstrates setting odd page headers and footers.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview gallery-preview--page"><img src="../../test/visual/baselines/page_header_footer/page-1.png" alt="Page Header Footer preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=page_header_footer)

```ruby
require "xlsxrb"

Xlsxrb.write("page_header_footer.xlsx") do |wb|
  wb.sheet("Header Footer") do |s|
    s.column(0, width: 25)
    s.column(1, width: 25)
    s.header_footer(odd_header: "&LMy Company&RPage &P", odd_footer: "&CConfidential")
    s.row(["Header Footer sheet"])
  end
end
```

<hr/>

## Page Grid Lines Print

Demonstrates enabling printing of grid lines.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/page_grid_lines_print/page-1.png" alt="Page Grid Lines Print preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=page_grid_lines_print)

```ruby
require "xlsxrb"

Xlsxrb.write("page_grid_lines_print.xlsx") do |wb|
  wb.sheet("Print Grid Lines") do |s|
    s.column(0, width: 24)
    s.print_options(grid_lines: true)
    s.row(["Grid Lines Printed sheet"])
  end
end
```

<hr/>

## Page Headings Print

Demonstrates enabling printing of row and column headings.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/page_headings_print/page-1.png" alt="Page Headings Print preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=page_headings_print)

```ruby
require "xlsxrb"

Xlsxrb.write("page_headings_print.xlsx") do |wb|
  wb.sheet("Print Headings") do |s|
    s.column(0, width: 30)
    s.print_options(headings: true)
    s.row(["Row/Col Headings Printed sheet"])
  end
end
```

<hr/>

## Page Repeat Rows

Demonstrates repeating table header rows at the top of every printed page for multipage print layouts.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview gallery-preview--page"><img src="../../test/visual/baselines/page_repeat_rows/page-1.png" alt="Page Repeat Rows preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=page_repeat_rows)

```ruby
require "xlsxrb"

Xlsxrb.write("page_repeat_rows.xlsx") do |wb|
  wb.style(:header, bold: true, fill_color: "4F81BD", font_color: "FFFFFF", align_horizontal: :center)
  wb.style(:border, border_all: { style: :thin, color: "D9D9D9" })

  wb.sheet("Repeat Rows") do |s|
    s.column(0, width: 12)
    s.column(1, width: 30)
    s.column(2, width: 20)

    s.row(%w[ID Description Status], cell_styles: :header)
    40.times do |i|
      s.row([i + 1, "Report item #{i + 1}", i.even? ? "Completed" : "Pending"], cell_styles: :border)
    end

    # Repeat top header row on every printed page
    s.print_titles(rows: "1:1")
    s.page_setup(orientation: :portrait, paper_size: 9)
  end
end
```

<hr/>

## Hyperlinks

Demonstrates cell hyperlinks to external web URLs with custom tooltips, and internal workbook links jumping to specific sheets.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/hyperlinks/page-1.png" alt="Hyperlinks preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/baselines/hyperlinks/page-2.png" alt="Hyperlinks preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=hyperlinks)

```ruby
require "xlsxrb"

Xlsxrb.write("hyperlinks.xlsx") do |wb|
  wb.style(:header, bold: true, fill_color: "4F81BD", font_color: "FFFFFF", align_horizontal: :center)
  wb.style(:link, font_color: "0000FF", underline: true)
  wb.style(:border, border_all: { style: :thin, color: "D9D9D9" })

  wb.sheet("Links") do |s|
    s.column(0, width: 22)
    s.column(1, width: 35)

    s.row(%w[Link_Type Target_Description], cell_styles: :header)
    s.row(["External Web URL", "Visit Ruby-Lang"], cell_styles: %i[border link])
    s.row(["Internal Sheet", "Jump to Details Sheet"], cell_styles: %i[border link])

    s.hyperlink("B2", "https://www.ruby-lang.org", display: "Visit Ruby-Lang", tooltip: "Official Ruby Website")
    s.hyperlink("B3", location: "Details!A1", tooltip: "Go to Details sheet")
  end

  wb.sheet("Details") do |s|
    s.column(0, width: 30)
    s.row(["Target destination sheet (A1)"])
  end
end
```

<hr/>

## Sheet Protection

Demonstrates locking and password-protecting worksheets against modifications while configuring user interaction permissions.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/sheet_protection/page-1.png" alt="Sheet Protection preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=sheet_protection)

```ruby
require "xlsxrb"

Xlsxrb.write("sheet_protection.xlsx") do |wb|
  wb.style(:header, bold: true, fill_color: "4F81BD", font_color: "FFFFFF")
  wb.style(:cell, border_all: { style: :thin, color: "D9D9D9" })

  wb.sheet("Protected Sheet") do |s|
    s.column(0, width: 20)
    s.column(1, width: 30)

    s.row(%w[Setting Status], cell_styles: :header)
    s.row(["Protection", "Enabled with password"], cell_styles: :cell)
    s.row(["Select Locked", "Allowed"], cell_styles: :cell)
    s.row(["Select Unlocked", "Allowed"], cell_styles: :cell)

    # Protect worksheet against unauthorized edits
    s.sheet_protection(password: "secret", allow_select_locked_cells: true, allow_select_unlocked_cells: true)
  end
end
```

<hr/>

## Sheet Properties

Demonstrates advanced worksheet and workbook properties, including tab colors, active tab, fit to page, code names, calculation options, error check suppression, phonetic properties, and background images.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/sheet_properties/page-1.png" alt="Sheet Properties preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/baselines/sheet_properties/page-2.png" alt="Sheet Properties preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=sheet_properties)

```ruby
require "xlsxrb"

# 1x1 subtle neutral pixel as background image
subtle_bg = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8/5+hHgAHggJ/PchI7wAAAABJRU5ErkJggg==".unpack1("m")

Xlsxrb.write("sheet_properties.xlsx") do |wb|
  wb.tab_ratio = 600
  wb.active_sheet = "Active Summary"

  wb.style(:header, font: { bold: true, color: "FFFFFF" }, fill_color: "1E3A8A", align_horizontal: :center)
  wb.style(:meta_hdr, font: { bold: true, color: "FFFFFF" }, fill_color: "047857", align_horizontal: :center)
  wb.style(:border_cell, border_all: { style: :thin, color: "CBD5E1" })

  # Sheet 1: Active Summary with tab color, fit to page, code name, and ignored errors
  wb.sheet("Active Summary", tab_color: { rgb: "FF2563EB" }, fit_to_page: true, code_name: "SheetSummary") do |s|
    s.column(0, width: 16)
    s.column(1, width: 28)
    s.column(2, width: 16)

    s.phonetic_properties = { font_id: 0, type: :no_conversion, alignment: :left }
    s.ignored_error("A2:A4", number_stored_as_text: true)

    s.row(["Code", "Product Description", "Inventory"], cell_styles: :header)
    s.row(["00101", "Compact Mechanical Keyboard", 42], cell_styles: :border_cell)
    s.row(["00102", "Ergonomic Vertical Mouse", 78], cell_styles: :border_cell)
    s.row(["00103", "Ultra-wide Monitor Stand", 15], cell_styles: :border_cell)
  end

  # Sheet 2: Secondary sheet with green tab, sheet calculation pr, and background image
  wb.sheet("Calculations & Notes", tab_color: { rgb: "FF10B981" }) do |s|
    s.column(0, width: 22)
    s.column(1, width: 20)

    s.sheet_calculation_properties = { full_calculation_on_load: true }
    s.background_image = subtle_bg

    s.row(%w[Metric Calculation], cell_styles: :meta_hdr)
    s.row(["Total Units", Xlsxrb.formula("SUM('Active Summary'!C2:C4)")], cell_styles: :border_cell)
    s.row(["Average Stock", Xlsxrb.formula("AVERAGE('Active Summary'!C2:C4)")], cell_styles: :border_cell)
  end

  # Sheet 3: Hidden configuration sheet
  wb.sheet("Internal Config", state: :hidden) do |s|
    s.column(0, width: 20)
    s.column(1, width: 20)
    s.row(["Config Key", "Value"])
    s.row(%w[environment production])
    s.row(%w[telemetry_enabled true])
  end
end
```

<hr/>

## Interactive Autofilter

> [!TIP]
> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](../preview.html?example=interactive_autofilter) to interact with it or download the generated file.

Demonstrates enabling auto-filter sorting headers on tables. Download the sheet to interactively filter and sort columns.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/interactive_autofilter/page-1.png" alt="Interactive Autofilter preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/interactive_autofilter_page-2.png" alt="Interactive Autofilter preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=interactive_autofilter)

```ruby
require "xlsxrb"

Xlsxrb.write("interactive_autofilter.xlsx") do |wb|
  wb.sheet("Filter") do |s|
    s.column(0, width: 12)
    s.column(1, width: 14)
    s.row(%w[Name Department])
    s.row(%w[Alice HR])
    s.row(%w[Bob Eng])
    s.auto_filter = "A1:B3"
  end
  wb.defined_name("_xlnm._FilterDatabase", "Filter!$A$1:$B$3", sheet: "Filter", hidden: true)
end
```

<hr/>

## Interactive Comments

> [!TIP]
> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](../preview.html?example=interactive_comments) to interact with it or download the generated file.

Demonstrates cell pop-up comments. Open the sheet in Excel and hover your mouse over the cell with the red triangle to view the comment.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/interactive_comments/page-1.png" alt="Interactive Comments preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/interactive_comments_page-2.png" alt="Interactive Comments preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=interactive_comments)

```ruby
require "xlsxrb"

Xlsxrb.write("interactive_comments.xlsx") do |wb|
  wb.sheet("Comments") do |s|
    s.column(0, width: 12)
    s.column(1, width: 12)
    s.row(["Item A", "Item B"])
    s.comment("A1", "This is an important comment.", author: "System")
  end
end
```

<hr/>

## Interactive Comment Anchor

> [!TIP]
> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](../preview.html?example=interactive_comment_anchor) to interact with it or download the generated file.

Demonstrates placing an always-visible cell comment box at explicit VML anchor coordinates ([left_col, dx1, top_row, dy1, right_col, dx2, bottom_row, dy2]).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/interactive_comment_anchor/page-1.png" alt="Interactive Comment Anchor preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=interactive_comment_anchor)

```ruby
require "xlsxrb"

Xlsxrb.write("interactive_comment_anchor.xlsx") do |wb|
  wb.sheet("Comment Anchor") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(orientation: :landscape, fit_to_width: 1, fit_to_height: 1)
    (0..2).each { |col| s.column(col, width: 11) }
    (3..5).each { |col| s.column(col, width: 12) }

    s.row(%w[Metric Value Status])
    s.row(["Revenue", 125_000, "Reviewed"])
    s.comment(
      "B2",
      "Verified against Q4 ledger.\nAnchored at columns D..F.",
      author: "Auditor",
      visible: true,
      from_column: 3,
      from_column_offset: 15,
      from_row: 0,
      from_row_offset: 10,
      to_column: 5,
      to_column_offset: 15,
      to_row: 4,
      to_row_offset: 4
    )
  end
end
```

<hr/>

## Interactive Validation List

> [!TIP]
> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](../preview.html?example=interactive_validation_list) to interact with it or download the generated file.

Demonstrates dropdown list data validations. Open the sheet in Excel and select cell A1/A2 to see the dropdown list in action.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/interactive_validation_list/page-1.png" alt="Interactive Validation List preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/interactive_validation_list_page-2.png" alt="Interactive Validation List preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=interactive_validation_list)

```ruby
require "xlsxrb"

Xlsxrb.write("interactive_validation_list.xlsx") do |wb|
  wb.sheet("List Validation") do |s|
    s.column(0, width: 14)
    s.column(1, width: 12)
    s.row(["Department", "Select:"])
    s.data_validation("B2", list: %w[HR Sales Engineering])
  end
end
```

<hr/>

## Interactive Validation Range

> [!TIP]
> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](../preview.html?example=interactive_validation_range) to interact with it or download the generated file.

Demonstrates range constraints for whole number validations. Open the sheet in Excel and try entering a value outside 10-100 to trigger the warning.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/interactive_validation_range/page-1.png" alt="Interactive Validation Range preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/interactive_validation_range_page-2.png" alt="Interactive Validation Range preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=interactive_validation_range)

```ruby
require "xlsxrb"

Xlsxrb.write("interactive_validation_range.xlsx") do |wb|
  wb.sheet("Range Validation") do |s|
    s.column(0, width: 10)
    s.column(1, width: 18)
    s.row(["Age", "Enter (18-99):"])
    s.data_validation("B2", type: :whole, operator: :between, formula1: "18", formula2: "99", show_error_message: true, error_title: "Invalid Age", error: "Age must be between 18 and 99!")
  end
end
```

<hr/>

## Interactive Validation Date

> [!TIP]
> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](../preview.html?example=interactive_validation_date) to interact with it or download the generated file.

Demonstrates interactive date range constraints validation rules.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/interactive_validation_date/page-1.png" alt="Interactive Validation Date preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/interactive_validation_date_page-2.png" alt="Interactive Validation Date preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=interactive_validation_date)

```ruby
require "xlsxrb"

Xlsxrb.write("interactive_validation_date.xlsx") do |wb|
  wb.sheet("Date Validation") do |s|
    s.column(0, width: 13)
    s.column(1, width: 20)
    s.row(["Date Range", "Enter Date (2026):"])
    s.data_validation("B2", type: :date, operator: :between, formula1: "Date(2026,1,1)", formula2: "Date(2026,12,31)", show_error_message: true, error_title: "Invalid Date", error: "Must be a date in 2026")
  end
end
```

<hr/>

## Interactive Validation Time

> [!TIP]
> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](../preview.html?example=interactive_validation_time) to interact with it or download the generated file.

Demonstrates interactive time validation rules.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/interactive_validation_time/page-1.png" alt="Interactive Validation Time preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/interactive_validation_time_page-2.png" alt="Interactive Validation Time preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=interactive_validation_time)

```ruby
require "xlsxrb"

Xlsxrb.write("interactive_validation_time.xlsx") do |wb|
  wb.sheet("Time Validation") do |s|
    s.column(0, width: 12)
    s.column(1, width: 25)
    s.row(["Schedule", "Enter Time (after 08:00):"])
    s.data_validation("B2", type: :time, operator: :greater_than, formula1: "0.33333", show_error_message: true, error_title: "Too Early", error: "Time must be after 08:00 AM")
  end
end
```

<hr/>

## Interactive Validation Text Length

> [!TIP]
> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](../preview.html?example=interactive_validation_text_length) to interact with it or download the generated file.

Demonstrates interactive text length validation rules.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/interactive_validation_text_length/page-1.png" alt="Interactive Validation Text Length preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/interactive_validation_text_length_page-2.png" alt="Interactive Validation Text Length preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=interactive_validation_text_length)

```ruby
require "xlsxrb"

Xlsxrb.write("interactive_validation_text_length.xlsx") do |wb|
  wb.sheet("Text Length") do |s|
    s.column(0, width: 13)
    s.column(1, width: 21)
    s.row(["Username", "Enter (< 10 chars):"])
    s.data_validation("B2", type: :text_length, operator: :less_than, formula1: "10", show_error_message: true, error_title: "Too Long", error: "Username must be under 10 characters")
  end
end
```

<hr/>

## Interactive Validation Custom

> [!TIP]
> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](../preview.html?example=interactive_validation_custom) to interact with it or download the generated file.

Demonstrates interactive custom formula validation rules.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/interactive_validation_custom/page-1.png" alt="Interactive Validation Custom preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/support/illustrations/interactive_validation_custom_page-2.png" alt="Interactive Validation Custom preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=interactive_validation_custom)

```ruby
require "xlsxrb"

Xlsxrb.write("interactive_validation_custom.xlsx") do |wb|
  wb.sheet("Custom Rule") do |s|
    s.column(0, width: 12)
    s.column(1, width: 28)
    s.row(["Number A", "Number B (Must be larger A)"])
    s.row([10, ""])
    s.data_validation("B2", type: :custom, formula1: "B2>A2", show_error_message: true, error_title: "Validation Error", error: "Number B must be greater than Number A")
  end
end
```

<hr/>

## View Show Grid Lines

Demonstrates disabling visible grid lines in spreadsheet view.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/view_show_grid_lines/page-1.png" alt="View Show Grid Lines preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=view_show_grid_lines)

```ruby
require "xlsxrb"

Xlsxrb.write("view_show_grid_lines.xlsx") do |wb|
  wb.sheet("Hide Grid Lines") do |s|
    s.column(0, width: 24)
    s.sheet_view(show_grid_lines: false)
    s.row(["No Grid Lines displayed"])
  end
end
```

<hr/>

## View Zoom Scale

Demonstrates setting custom zoom scale in sheet view (e.g. 150%).

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/view_zoom_scale/page-1.png" alt="View Zoom Scale preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=view_zoom_scale)

```ruby
require "xlsxrb"

Xlsxrb.write("view_zoom_scale.xlsx") do |wb|
  wb.sheet("Zoom 150") do |s|
    s.column(0, width: 26)
    s.sheet_view(zoom_scale: 150)
    s.row(["Zoom scale is set to 150%"])
  end
end
```

<hr/>

## Workbook Three Sheets

Demonstrates creating workbooks with multiple worksheets.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/workbook_three_sheets/page-1.png" alt="Workbook Three Sheets preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/baselines/workbook_three_sheets/page-2.png" alt="Workbook Three Sheets preview" loading="lazy"/></div>

<div class="gallery-preview"><img src="../../test/visual/baselines/workbook_three_sheets/page-3.png" alt="Workbook Three Sheets preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=workbook_three_sheets)

```ruby
require "xlsxrb"

Xlsxrb.write("workbook_three_sheets.xlsx") do |wb|
  wb.sheet("First Sheet") { |s| s.row(["First Sheet Data"]) }
  wb.sheet("Second Sheet") { |s| s.row(["Second Sheet Data"]) }
  wb.sheet("Third Sheet") { |s| s.row(["Third Sheet Data"]) }
end
```

<hr/>

## Report Invoice

Demonstrates a compound Japanese business invoice combining merged title banners, borders, fills, JPY number formats, formulas, column widths, row heights, and portrait A4 page setup.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview gallery-preview--page"><img src="../../test/visual/baselines/report_invoice/page-1.png" alt="Report Invoice preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=report_invoice)

```ruby
require "xlsxrb"

Xlsxrb.write("report_invoice.xlsx") do |wb|
  wb.style(:title, font: { name: "Noto Sans CJK JP", size: 16, bold: true, color: "FFFFFFFF" },
                   fill: { pattern_type: :solid, foreground_color: "FF1E3A8A" },
                   alignment: { horizontal: :center, vertical: :center })
  wb.style(:section_label, font: { name: "Noto Sans CJK JP", size: 10, bold: true, color: "FF1E3A8A" },
                           border: { bottom: { style: :medium, color: "FF1E3A8A" } })
  wb.style(:meta, font: { name: "Noto Sans CJK JP", size: 10 })
  wb.style(:header, font: { name: "Noto Sans CJK JP", size: 10, bold: true, color: "FFFFFFFF" },
                    fill: { pattern_type: :solid, foreground_color: "FF334155" },
                    border_all: { style: :thin, color: "FF94A3B8" },
                    alignment: { horizontal: :center, vertical: :center })
  wb.style(:cell, font: { name: "Noto Sans CJK JP", size: 10 },
                  border_all: { style: :thin, color: "FFCBD5E1" },
                  alignment: { vertical: :center })
  wb.style(:qty, font: { name: "Noto Sans CJK JP", size: 10 },
                 number_format: "#,##0",
                 border_all: { style: :thin, color: "FFCBD5E1" },
                 alignment: { horizontal: :right, vertical: :center })
  wb.style(:jpy, font: { name: "Noto Sans CJK JP", size: 10 },
                 number_format: "¥#,##0",
                 border_all: { style: :thin, color: "FFCBD5E1" },
                 alignment: { horizontal: :right, vertical: :center })
  wb.style(:total_label, font: { name: "Noto Sans CJK JP", size: 10, bold: true },
                         fill: { pattern_type: :solid, foreground_color: "FFF1F5F9" },
                         border_all: { style: :thin, color: "FF94A3B8" },
                         alignment: { horizontal: :right, vertical: :center })
  wb.style(:total_jpy, font: { name: "Noto Sans CJK JP", size: 11, bold: true, color: "FF0F172A" },
                       fill: { pattern_type: :solid, foreground_color: "FFE2E8F0" },
                       number_format: "¥#,##0",
                       border_all: { style: :thin, color: "FF94A3B8" },
                       alignment: { horizontal: :right, vertical: :center })

  wb.sheet("請求書") do |s|
    s.page_setup(orientation: :portrait, paper_size: 9, fit_to_width: 1, fit_to_height: 1)
    s.sheet_properties(fit_to_page: true)
    s.header_footer(odd_header: "&C御請求書", odd_footer: "&L株式会社サンプル&RPage &P")
    s.print_options(grid_lines: false)

    s.column(0, width: 28)
    s.column(1, width: 10)
    s.column(2, width: 14)
    s.column(3, width: 16)

    s.merge("A1:D1")
    s.row(["御 請 求 書", nil, nil, nil], cell_styles: :title, height: 32)
    s.row([])
    s.row(["請求先: サンプル商事株式会社 御中", nil, "発行日:", "2026-05-01"], cell_styles: %i[section_label section_label meta meta])
    s.row(["件名: 2026年4月度システム利用料", nil, "請求番号:", "INV-2026-0401"], cell_styles: :meta)
    s.row([])

    s.row(%w[品目 数量 単価 金額], cell_styles: :header, height: 22)
    s.row(["クラウド基盤基本利用料", 1, 120_000, Xlsxrb.formula("B7*C7", cached_value: 120_000)], cell_styles: %i[cell qty jpy jpy], height: 20)
    s.row(["帳票出力エンジン追加ノード", 3, 25_000, Xlsxrb.formula("B8*C8", cached_value: 75_000)], cell_styles: %i[cell qty jpy jpy], height: 20)
    s.row(["導入・運用サポート", 2, 15_000, Xlsxrb.formula("B9*C9", cached_value: 30_000)], cell_styles: %i[cell qty jpy jpy], height: 20)

    s.row([nil, nil, "小計", Xlsxrb.formula("SUM(D7:D9)", cached_value: 225_000)], cell_styles: [nil, nil, :total_label, :total_jpy], height: 22)
    s.row([nil, nil, "消費税 (10%)", Xlsxrb.formula("ROUND(D10*0.1,0)", cached_value: 22_500)], cell_styles: [nil, nil, :total_label, :total_jpy], height: 22)
    s.row([nil, nil, "合計金額", Xlsxrb.formula("D10+D11", cached_value: 247_500)], cell_styles: [nil, nil, :total_label, :total_jpy], height: 24)
  end
end
```

<hr/>

## Report Sales Dashboard

Demonstrates a compound quarterly regional sales dashboard combining native Excel tables, formulas, currency/percentage formats, conditional formatting color scales, freeze panes, and an embedded bar chart.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview"><img src="../../test/visual/baselines/report_sales_dashboard/page-1.png" alt="Report Sales Dashboard preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=report_sales_dashboard)

```ruby
require "xlsxrb"

Xlsxrb.write("report_sales_dashboard.xlsx") do |wb|
  wb.style(:banner, font: { size: 14, bold: true, color: "FFFFFFFF" },
                    fill: { pattern_type: :solid, foreground_color: "FF0F172A" },
                    alignment: { horizontal: :center, vertical: :center })
  wb.style(:header, font: { bold: true, color: "FFFFFFFF" },
                    fill: { pattern_type: :solid, foreground_color: "FF1D4ED8" },
                    alignment: { horizontal: :center })
  wb.style(:currency, number_format: "$#,##0", border_all: { style: :thin, color: "FFE2E8F0" })
  wb.style(:pct, number_format: "0.0%", border_all: { style: :thin, color: "FFE2E8F0" })
  wb.style(:label, border_all: { style: :thin, color: "FFE2E8F0" })
  wb.style(:total_row, font: { bold: true },
                       fill: { pattern_type: :solid, foreground_color: "FFF1F5F9" },
                       number_format: "$#,##0",
                       border_all: { style: :thin, color: "FF94A3B8" })

  wb.sheet("Sales Dashboard", tab_color: "FF1D4ED8") do |s|
    s.freeze_pane(row: 2, column: 0)
    s.sheet_properties(fit_to_page: true)
    s.page_setup(orientation: :landscape, paper_size: 9, fit_to_width: 1, fit_to_height: 1)

    s.column(0, width: 16)
    s.column(1..3, width: 14)
    s.column(4, width: 12)

    s.merge("A1:E1")
    s.row(["Regional Sales Dashboard (H1 2026)", nil, nil, nil, nil], cell_styles: :banner, height: 26)
    s.row(%w[Region Q1 Q2 Total Share], cell_styles: :header, height: 20)

    s.row(["East", 120_000, 145_000, Xlsxrb.formula("SUM(B3:C3)", cached_value: 265_000), Xlsxrb.formula("D3/$D$7", cached_value: 265_000.0 / 633_000.0)],
          cell_styles: %i[label currency currency currency pct])
    s.row(["West", 98_000, 112_000, Xlsxrb.formula("SUM(B4:C4)", cached_value: 210_000), Xlsxrb.formula("D4/$D$7", cached_value: 210_000.0 / 633_000.0)],
          cell_styles: %i[label currency currency currency pct])
    s.row(["North", 72_000, 86_000, Xlsxrb.formula("SUM(B5:C5)", cached_value: 158_000), Xlsxrb.formula("D5/$D$7", cached_value: 158_000.0 / 633_000.0)],
          cell_styles: %i[label currency currency currency pct])
    s.row(["South", 64_000, 74_000, Xlsxrb.formula("SUM(B6:C6)", cached_value: 138_000), Xlsxrb.formula("D6/$D$7", cached_value: 138_000.0 / 633_000.0)],
          cell_styles: %i[label currency currency currency pct])

    s.table("A2:E6", columns: %w[Region Q1 Q2 Total Share], name: "DashboardSales", style_info: "TableStyleMedium2")
    s.conditional_format("D3:D6", type: :color_scale, priority: 1)

    s.row([
            "Grand Total",
            Xlsxrb.formula("SUM(B3:B6)", cached_value: 354_000),
            Xlsxrb.formula("SUM(C3:C6)", cached_value: 417_000),
            Xlsxrb.formula("SUM(D3:D6)", cached_value: 771_000),
            1.0
          ], cell_styles: %i[total_row total_row total_row total_row pct])

    s.chart(
      type: :column,
      title: "Q1 vs Q2 Regional Sales",
      from_column: 0,
      from_row: 8,
      to_column: 5,
      to_row: 20,
      series: [
        { name: "Q1", categories: "'Sales Dashboard'!$A$3:$A$6", values: "'Sales Dashboard'!$B$3:$B$6", fill: { color: "2563EB" } },
        { name: "Q2", categories: "'Sales Dashboard'!$A$3:$A$6", values: "'Sales Dashboard'!$C$3:$C$6", fill: { color: "10B981" } }
      ]
    )
  end
end
```

<hr/>

## Report Multipage Ja

Demonstrates a multi-page Japanese report with wrapped multi-line text, thin borders, custom row heights, repeating header rows, print area, and page headers/footers.

### Rendered Output (LibreOffice Calc)

<div class="gallery-preview gallery-preview--page"><img src="../../test/visual/baselines/report_multipage_ja/page-1.png" alt="Report Multipage Ja preview" loading="lazy"/></div>

<div class="gallery-preview gallery-preview--page"><img src="../../test/visual/baselines/report_multipage_ja/page-2.png" alt="Report Multipage Ja preview" loading="lazy"/></div>

### DSL Code

[👉 Run and edit in Live Playground](../preview.html?example=report_multipage_ja)

```ruby
require "xlsxrb"

Xlsxrb.write("report_multipage_ja.xlsx") do |wb|
  wb.style(:header, font: { name: "Noto Sans CJK JP", size: 10, bold: true, color: "FFFFFFFF" },
                    fill: { pattern_type: :solid, foreground_color: "FF1E40AF" },
                    border_all: { style: :thin, color: "FF94A3B8" },
                    alignment: { horizontal: :center, vertical: :center })
  wb.style(:id_col, font: { name: "Noto Sans CJK JP", size: 10 },
                    border_all: { style: :thin, color: "FFCBD5E1" },
                    alignment: { horizontal: :center, vertical: :top })
  wb.style(:wrap_col, font: { name: "Noto Sans CJK JP", size: 10 },
                      border_all: { style: :thin, color: "FFCBD5E1" },
                      alignment: { wrap_text: true, vertical: :top })
  wb.style(:amount_col, font: { name: "Noto Sans CJK JP", size: 10 },
                        number_format: "¥#,##0",
                        border_all: { style: :thin, color: "FFCBD5E1" },
                        alignment: { horizontal: :right, vertical: :top })

  wb.sheet("監査明細") do |s|
    s.print_titles(rows: "1:1")
    s.print_area = "A1:C37"
    s.page_setup(orientation: :portrait, paper_size: 9)
    s.page_margins(left: 0.5, right: 0.5, top: 0.6, bottom: 0.6)
    s.header_footer(odd_header: "&C月次監査詳細レポート", odd_footer: "&L機密&RPage &P / &N")

    s.column(0, width: 10)
    s.column(1, width: 34)
    s.column(2, width: 16)

    s.row(%w[項目ID 詳細内容 予算金額], cell_styles: :header, height: 22)
    36.times do |i|
      idx = i + 1
      note = "第#{idx}件目: 日本語複数行折り返し表示およびページ見出し繰返し印刷の検証用レコード"
      s.row([idx, note, 10_000 + (idx * 500)], cell_styles: %i[id_col wrap_col amount_col], height: 34)
    end
  end
end
```

<hr/>

