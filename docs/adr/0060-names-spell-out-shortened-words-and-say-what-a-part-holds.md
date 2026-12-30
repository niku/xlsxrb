# ADR 0060: Names Spell Out Shortened Words and Say What a Part Holds

* Status: Accepted
* Date: 2026-12-30
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0054](0054-names-spell-out-shortened-words-and-say-what-a-part-holds.md)
* Relevant Components: [`Xlsxrb::Elements`](../../lib/xlsxrb/elements/metadata.rb), [`Xlsxrb::DslHelpers`](../../lib/xlsxrb/dsl_helpers.rb), [`Xlsxrb::WorkbookBuilder`](../../lib/xlsxrb/workbook_builder.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb), [`Xlsxrb::ChartBuilder`](../../lib/xlsxrb/chart_builder.rb)

---

## Context

[ADR 0041](0041-names-spell-out-the-words-that-ooxml-shortens-before-id-too.md) decided that every part of a name is a whole English word, and its rule 2 lists the full form of each word that ECMA-376 shortens. A comparison of all public names with that list found names it did not reach.

* Two shortened words were not in the list: `doc`, in `doc_security`, `shared_doc`, and `scale_with_doc`, and `eval`, in `eval_error`.
* Some names of the schema are not shortened words at all. `cfvo` stands for "conditional format value object". Spelled out it would be `conditional_format_value_object`, which says what the schema calls the element and not what it is for. The item of a pivot field has an `x` and a `t`, which are the letters of the attributes. The rule to write a word in full gives no name for these.

[ADR 0054](0054-names-spell-out-shortened-words-and-say-what-a-part-holds.md) decided this. A comparison of its rule 4 with the public names found four short words that the rule does not list and that no release has spelled out: `rect` in `source_rect`, `emu` in `width_emu`, `iso` in `value_iso` of a dynamic filter, and `info` in `style_info`. This ADR restates the rules of ADR 0054 and adds these words to rule 4. To expand them was weighed and not chosen: `emu` and `iso` are names of a unit and of a standard that nobody spells out, and `rect` and `info` are in common use outside the schema. A renaming would break calls and make none easier to read.

## Options Considered

### Option A: Add `cfvo` to the names that stay as they are

Rejected. ADR 0041 keeps `ref`, `sqref`, and `rgb` because users of Excel files meet them outside the schema. `cfvo` is met only by a reader of the schema, so `cfvo: [{ type: :percent, val: 33 }]` cannot be read without it.

### Option B: Expand the acronym

Rejected. `conditional_format_value_objects:` is made of whole words, but "value object" describes the schema type. A caller of `icon_set:` is looking for the values at which the icon changes.

### Option C: Use a general word such as `values:`

Rejected. `values: [{ value: 33 }]` has one word for two things, and it does not say that the values are limits.

### Option D: Name the part after what it holds, and give the schema name in the documentation

Selected. `thresholds: [{ type: :percent, value: 33, greater_than_or_equal: false }]` can be read without the schema. The word is the one that the messages of the library already use for these values. The cost is that `thresholds` cannot be guessed from `cfvo`, so the documentation of the keyword names the element.

## Principles and Rules

These are the rules of ADR 0054. Rule 4 has four more words.

1. Whole words: a keyword or an attribute name is made of whole English words. A word that an ECMA-376 name shortens is written in full: `number_format`, `tick_label_position`, `show_value`, `display_units`, `rotation_x`, `column_fields`.
2. One word at a time: the rule is applied to each part of a name between underscores, and a shortened word has the same full form in every name. `lbl` is `label`, `cat` is `category`, `val` is `value`, `ser` is `series`, `pos` is `position`, `disp` is `display`, `fmt` is `format`, `num` in `num_fmt` is `number`, `horz` and `vert` are `horizontal` and `vertical`, `col` is `column`, `calc` is `calculation`, `dxf` is `differential_format`, `mru` is `recent`, `doc` is `document`, and `eval` is `evaluation`. `xf` is `format`, in `cell_formats` and in `cell_style_formats`.
3. An existing name wins: where the API already has a name for the same thing, that name is used, even if rule 2 would give a different one. The number format of a chart axis is `number_format`, as on a style, and the place a pivot table is written to is `destination`.
4. Names in their own right stay, and only they: `ref`, `sqref`, `id`, `rgb`, `min`, `max`, `rtl`, `rect`, `emu`, `iso`, and `info` are not expanded. In a name that ends in `_id`, `id` stays and every part before it follows rules 1 to 3: `number_format_id`, `differential_format_id`, `header_row_differential_format_id`. An index is named after the list it points into, so the `xf_id` of a cell format and of a named cell style is `cell_style_format_id`. A name whose parts before `_id` are whole words already is unchanged: `font_id`, `fill_id`, `border_id`, `builtin_id`, `icon_id`.
5. A name that is no word is not expanded letter by letter. Where the schema names a part by an acronym or by letters, such as `cfvo` or the `x` and `t` of a pivot item, the part is named after what it holds: the values at which a color scale, a data bar, or an icon set changes are its `thresholds`, and a pivot item has an `index` and a `type`. The documentation of the keyword gives the name of the schema.
6. Spelling only: this rule changes how a name is spelled, never what a value means. A flag such as `no_fill` or `delete` keeps its name and its polarity; whether such a flag is named for the positive intent is decided by [ADR 0029](0029-positive-intent-naming-for-inverted-ooxml-flags.md).
7. Enumeration values are not names: the Symbols a keyword takes as values follow [ADR 0040](0040-enumeration-values-spell-out-the-words-that-ooxml-shortens.md) and are not changed by this rule.
8. The same name on both sides: an option is read under the name it is written under ([ADR 0026](0026-indexing-conventions-and-sheet-reference-naming.md)), so the full spelling applies to builder keywords, to builder readers, to the classes of value objects, and to what a built or loaded workbook returns.
9. A name that does not follow the rule yet is behind, not exempt. It is renamed under the deprecation policy: the new name is accepted and the old one warns before the old one is rejected.

## Consequences

* The reader that returns an index and the reader that takes it share their words: `conditional_format.differential_format_id` is given to `styles.differential_format(id)`, and `cell_format.cell_style_format_id` to `styles.cell_style_format(id)`.
* Names get longer: `scale_with_document` replaces `scale_with_doc`, and `greater_than_or_equal` replaces `gte`.
* A name can no longer be derived from the schema by rule alone, least of all under rule 5. The element a keyword writes is found in the documentation of the keyword, not in its spelling.
* While an old name is still accepted, a keyword given under both of its names raises `ArgumentError`, because the two values could differ.
* A misspelled keyword is answered with the full spelling of the nearest name.
