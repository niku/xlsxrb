# ADR 0041: Names Spell Out the Words That OOXML Shortens, Before `_id` Too

* Status: Superseded by [ADR 0054](0054-names-spell-out-shortened-words-and-say-what-a-part-holds.md)
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0039](0039-names-spell-out-the-words-that-ooxml-shortens.md)
* Relevant Components: [`Xlsxrb::Elements`](../../lib/xlsxrb/elements/metadata.rb), [`Xlsxrb::Elements::Styles`](../../lib/xlsxrb/elements/styles.rb), [`Xlsxrb::DslHelpers`](../../lib/xlsxrb/dsl_helpers.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb), [`Xlsxrb::ChartBuilder`](../../lib/xlsxrb/chart_builder.rb)

---

## Context

[ADR 0039](0039-names-spell-out-the-words-that-ooxml-shortens.md) decided that a keyword or an attribute name is made of whole English words, and that a word which ECMA-376 shortens is written in full. Its rule 4 kept "`id` and the names that end in `_id`" as they were, together with `ref`, `rgb`, `min`, and `max`.

That exception was written for `id` itself, which nobody misreads. It also covered every name whose last part is `_id`, and several of those carry a shortened word in front of it: `num_fmt_id`, `xf_id`, `dxf_id`, `header_row_dxf_id`. So the same word had two spellings again, which is what ADR 0039 set out to end. The styles of a workbook list their `cell_formats`, `cell_style_formats`, `differential_formats`, and `number_format`, while the attributes that point into those lists were `xf_id`, `dxf_id`, and `num_fmt_id`. A caller who reads `conditional_format.dxf_id` has to know that `dxf` is a differential format before `styles.differential_format(id)` can be found.

The names of ECMA-376 are no guide here. `xf` stands for Format, `cellXfs` for Cell Formats, `cellStyleXfs` for Cell Style Formats, `dxf` for Differential Formatting, and `numFmt` for Number Format. `xfId` appears on two elements and in both it is an index into `cellStyleXfs`.

## Options Considered

### Option A: Keep every name that ends in `_id`

Rejected. This is rule 4 of ADR 0039 as it stood. It leaves `dxf`, `xf`, and `num_fmt` in the API after every other name has dropped them, and the reader that returns an index has a different spelling from the reader that takes it.

### Option B: Spell out `id` as well

Rejected for the reason ADR 0039 gave against expanding `ref` and `id`: they are the usual names of the things they stand for, and writing `identifier` would change names that nobody misreads.

### Option C: Spell out the words before `_id`, and keep `id`

Selected. The exception of rule 4 is for the terms that are names in their own right, not for the words that stand next to them. A name that ends in `_id` is treated like any other name: each part between underscores is a whole word, and `id` is one of the parts that stay.

### Option D: Name an index after the element that holds it (`format_id` for both `xf_id` and `dxf_id`)

Rejected. `format_id` was already accepted for the differential format of a conditional format, while `xf_id` is an index into the cell style formats, so one name would point into two lists. An index is named after the list it points into: `cell_style_format_id`, `differential_format_id`, `number_format_id`.

## Principles and Rules

Rules 1 to 3 and 5 to 8 are those of ADR 0039. Rule 4 is rewritten, and rule 6 names the ADR that now decides enumeration values.

1. Whole words: a keyword or an attribute name is made of whole English words. A word that an ECMA-376 name shortens is written in full: `number_format`, `tick_label_position`, `show_value`, `display_units`, `rotation_x`, `column_fields`.
2. One word at a time: the rule is applied to each part of a name between underscores, and a shortened word has the same full form in every name. `lbl` is `label`, `cat` is `category`, `val` is `value`, `ser` is `series`, `pos` is `position`, `disp` is `display`, `fmt` is `format`, `num` in `num_fmt` is `number`, `horz` and `vert` are `horizontal` and `vertical`, `col` is `column`, `calc` is `calculation`, `dxf` is `differential_format`, and `mru` is `recent`. `xf` is `format`, in `cell_formats` and in `cell_style_formats`.
3. An existing name wins: where the API already has a name for the same thing, that name is used, even if rule 2 would give a different one. The number format of a chart axis is `number_format`, as on a style, and the place a pivot table is written to is `destination`.
4. Names in their own right stay, and only they: `ref`, `sqref`, `id`, `rgb`, `min`, `max`, and `rtl` are not expanded. In a name that ends in `_id`, `id` stays and every part before it follows rules 1 to 3: `number_format_id`, `differential_format_id`, `header_row_differential_format_id`. An index is named after the list it points into, so the `xf_id` of a cell format and of a named cell style is `cell_style_format_id`. A name whose parts before `_id` are whole words already is unchanged: `font_id`, `fill_id`, `border_id`, `builtin_id`, `icon_id`.
5. Spelling only: this rule changes how a name is spelled, never what a value means. A flag such as `no_fill` or `delete` keeps its name and its polarity; whether such a flag is named for the positive intent is decided by [ADR 0029](0029-positive-intent-naming-for-inverted-ooxml-flags.md).
6. Enumeration values are not names: the Symbols a keyword takes as values follow [ADR 0040](0040-enumeration-values-spell-out-the-words-that-ooxml-shortens.md) and are not changed by this rule.
7. The same name on both sides: an option is read under the name it is written under ([ADR 0026](0026-indexing-conventions-and-sheet-reference-naming.md)), so the full spelling applies to builder keywords, to builder readers, to the classes of value objects, and to what a built or loaded workbook returns.
8. A name that does not follow the rule yet is behind, not exempt. It is renamed under the deprecation policy: the new name is accepted and the old one warns before the old one is rejected.

## Consequences

* The reader that returns an index and the reader that takes it share their words: `conditional_format.differential_format_id` is given to `styles.differential_format(id)`, and `cell_format.cell_style_format_id` to `styles.cell_style_format(id)`.
* Names get longer: `header_row_border_differential_format_id` replaces `header_row_border_dxf_id`.
* A name can no longer be derived from the schema by rule alone. The element a keyword writes is found in the documentation of the keyword, not in its spelling.
* While an old name is still accepted, a keyword given under both of its names raises `ArgumentError`, because the two values could differ.
* A misspelled keyword is answered with the full spelling of the nearest name.
