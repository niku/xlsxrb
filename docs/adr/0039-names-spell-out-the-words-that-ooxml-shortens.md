# ADR 0039: Names Spell Out the Words That OOXML Shortens

* Status: Superseded by [ADR 0041](0041-names-spell-out-the-words-that-ooxml-shortens-before-id-too.md)
* Date: 2026-12-26
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::ChartBuilder`](../../lib/xlsxrb/chart_builder.rb), [`Xlsxrb::DslHelpers`](../../lib/xlsxrb/dsl_helpers.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb), [`Xlsxrb::Elements`](../../lib/xlsxrb/elements/metadata.rb)

---

## Context

ECMA-376 shortens the words in many element and attribute names: `numFmt`, `tickLblPos`, `showVal`, `dispUnits`, `rotX`, `colFields`. The keywords for charts and pivot tables were taken from these names in snake case, so they kept the shortenings: `num_fmt:`, `tick_lbl_pos:`, `show_val:`, `disp_units:`, `rot_x:`, `col_fields:`.

Other parts of the API spell the same words out. A cell and a style take `number_format:`. [ADR 0004](0004-zero-based-indexing-and-builder-reader-symmetry.md) settled on `column` in place of `col`. A pivot table element reads `column_grand_totals`, and a chart builder has `first_slice_angle` and `display_blanks_as`.

The result is one word with two spellings in one API. A number format is `number_format:` on a style and `num_fmt:` on a chart axis. A caller who knows one name cannot guess the other, and a caller who has not read the schema cannot tell what `lbl_algn`, `r_ang_ax`, or `disp_r_sqr` stand for.

## Options Considered

### Option A: Keep the names that follow the schema

A name could be derived from the schema without a table, as the values of enumerations are ([ADR 0024](0024-canonical-snake-case-symbols-for-ooxml-enums.md)).

Rejected. The derivation helps only a caller who reads the schema, and the API did not follow it consistently: where it had already chosen a full word, the schema spelling and the full spelling stood side by side. An enumeration value is copied from a list of allowed values, while a keyword is typed from memory many times, so the cost of an opaque spelling is higher for keywords.

### Option B: Accept both spellings for good

Rejected. Every option would have two names, in documentation, in completion lists, and in what a workbook returns when it is read. The API has one canonical name for each capability ([ADR 0027](0027-single-canonical-api-and-facade-only-value-object-constructors.md)).

### Option C: Spell out every shortened term, including `ref` and `id`

Rejected. `ref`, `sqref`, `id`, `rgb`, `min`, and `max` are the usual names of the things they stand for, in spreadsheets and in programming, and they are used across the whole API (`Cell#ref`, `source_ref`). Writing `reference` or `identifier` would change names that nobody misreads.

### Option D: Spell out the shortened words, one word at a time, and keep the terms that are names in their own right

Selected. A shortened word has one full form, which is used in every name that contains it. A caller who has seen `label` for `lbl` once can read and write every other name with that word.

## Principles and Rules

1. Whole words: a keyword or an attribute name is made of whole English words. A word that an ECMA-376 name shortens is written in full: `number_format`, `tick_label_position`, `show_value`, `display_units`, `rotation_x`, `column_fields`.
2. One word at a time: the rule is applied to each part of a name between underscores, and a shortened word has the same full form in every name. `lbl` is `label`, `cat` is `category`, `val` is `value`, `ser` is `series`, `pos` is `position`, `disp` is `display`, `fmt` is `format`, `num` in `num_fmt` is `number`, `horz` and `vert` are `horizontal` and `vertical`, and `col` is `column`.
3. An existing name wins: where the API already has a name for the same thing, that name is used, even if rule 2 would give a different one. The number format of a chart axis is `number_format`, as on a style, and the place a pivot table is written to is `destination`.
4. Names in their own right stay: `ref`, `sqref`, `id` and the names that end in `_id`, `rgb`, `min`, `max`, and `rtl` are not expanded.
5. Spelling only: this rule changes how a name is spelled, never what a value means. A flag such as `no_fill` or `delete` keeps its name and its polarity; whether such a flag is named for the positive intent is decided by [ADR 0029](0029-positive-intent-naming-for-inverted-ooxml-flags.md).
6. Enumeration values are not names: the Symbols a keyword takes as values follow [ADR 0024](0024-canonical-snake-case-symbols-for-ooxml-enums.md) and are not changed by this rule.
7. The same name on both sides: an option is read under the name it is written under ([ADR 0004](0004-zero-based-indexing-and-builder-reader-symmetry.md)), so the full spelling applies to builder keywords, to builder readers, and to what a built or loaded workbook returns.
8. A name that does not follow the rule yet is behind, not exempt. It is renamed under the deprecation policy: the new name is accepted and the old one warns before the old one is rejected.

## Consequences

* A caller writes `category_axis: { number_format: "0.0", tick_label_position: :low }` and can guess `number_format` from styles and `label` from any other name that contains it.
* Names get longer: `show_horizontal_border` replaces `show_horz_border`.
* A name can no longer be derived from the schema by rule alone. The element a keyword writes is found in the documentation of the keyword, not in its spelling.
* While an old name is still accepted, a keyword given under both of its names raises `ArgumentError`, because the two values could differ.
* A misspelled keyword is answered with the full spelling of the nearest name.
