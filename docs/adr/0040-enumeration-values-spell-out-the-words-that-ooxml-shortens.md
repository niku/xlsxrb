# ADR 0040: Enumeration Values Spell Out the Words That OOXML Shortens

* Status: Accepted
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0024](0024-canonical-snake-case-symbols-for-ooxml-enums.md)
* Relevant Components: [`Xlsxrb::Elements::Enums`](../../lib/xlsxrb/elements/enums.rb), [`Xlsxrb::DslHelpers`](../../lib/xlsxrb/dsl_helpers.rb), [`Xlsxrb::ChartBuilder`](../../lib/xlsxrb/chart_builder.rb), [`Xlsxrb::Ooxml::Writer`](../../lib/xlsxrb/ooxml/writer/drawing_xml.rb)

---

## Context

[ADR 0024](0024-canonical-snake-case-symbols-for-ooxml-enums.md) made every known value of a closed OOXML enumeration a `Symbol` in `snake_case`, derived mechanically from the OOXML token: `"greaterThanOrEqual"` is `:greater_than_or_equal`. It listed four groups of exceptions, one of which expands the one-to-three-letter codes of chart positions and directions (`"r"` is `:right`, `"ctr"` is `:center`).

[ADR 0039](0039-names-spell-out-the-words-that-ooxml-shortens.md) then decided that keywords and attribute names are made of whole words (`number_format`, not `num_fmt`), and left enumeration values to ADR 0024.

Two things brought the values back up.

1. The line options of shapes and charts (`line_cap`, `line_dash`, `line_compound`, `line_align`, and the type and sizes of a line end) had no enumeration at all. The value given was written into the file as it was. The DrawingML tokens are shortened (`rnd`, `sq`, `sng`, `dbl`, `sysDash`, `lgDashDot`), so a caller who wrote `line_cap: :round` or `line_dash: :sys_dash` got `cap="round"` or `val="sys_dash"`, which the schema does not allow. Excel does not open such a file without repairing it (checked with Excel for Mac on 2026-12-27). These options need an enumeration, and the enumeration needs a spelling.
2. A mechanical spelling of these tokens gives `:rnd`, `:sq`, `:sng`, `:lg_dash`, `:sys_dash_dot`, and for the pattern fills and color transforms that come next, `:lt_dn_diag`, `:dk_horz`, `:lum_mod`, `:sat_off`. These sit in the same call as keywords that ADR 0039 spells in full. Of the 618 values registered under ADR 0024, 17 already contain a shortened word (`:std_dev`, `:cust`, `:exp`, `:poly`, `:moving_avg`), next to keywords such as `standard_deviation`.

## Options Considered

### Option A: Keep the mechanical rule, and expand only one-to-three-letter codes

`"sysDash"` is `:sys_dash`, `"lgDash"` is `:lg_dash`, `"ltDnDiag"` is `:lt_dn_diag`; `"rnd"`, `"sq"`, `"sng"`, `"dbl"`, and `"ctr"` become `:round`, `:square`, `:single`, `:double`, and `:center` under the fourth exception group of ADR 0024.

Not selected. No existing value changes, and a value can be derived from the schema by rule. But the caller who has not read the schema cannot tell what `:lt_dn_diag` or `:lum_mod` stand for, which is the reason ADR 0039 gave for spelling names in full, and one call then mixes `tick_label_position:` with `:lg_dash_dot`.

### Option B: Spell out the new values only

The values of the line, pattern, and color transform enumerations are spelled in full, and the 17 existing values stay.

Not selected. It adds no renames, but it leaves `:std_dev` next to `:system_dash`, two spellings of the same kind of thing with no rule a caller could learn.

### Option C: Spell out shortened words in every enumeration value

Selected. A value is derived as before, and then each shortened word in it is written in full, with the same full form that ADR 0039 gives the word in names. The existing values that contain a shortened word are to be renamed under the deprecation policy. The preset names of shapes are left as they are: they are the names of 187 shapes, taken as a set from the schema, and a caller looks a shape up by the name the schema and Excel's documentation give it.

## Principles and Rules

1. Known values of closed ECMA-376 OOXML enumerations are canonical `Symbol` values in `snake_case`. A value is derived from the OOXML token by the camelCase-to-snake_case conversion (keeping trailing digits, as in `:bar3d`, `:last7_days`, and `:accent_border_callout1`), and then each word that the token shortens is written in full: `"sysDash"` is `:system_dash`, `"lgDashDot"` is `:large_dash_dot`, `"rnd"` is `:round`, `"sng"` is `:single`, `"dbl"` is `:double`.
2. A shortened word has one full form, the one it has in keyword and attribute names under [ADR 0039](0039-names-spell-out-the-words-that-ooxml-shortens.md): `horz` is `horizontal`, `pos` is `position`, `num` is `number`. A word that ADR 0039 keeps (`min`, `max`, `rgb`) is kept in values too.
3. Four groups are not derived by rule 1, as before:
   - icon set names spell the leading digit (`"3Arrows"` is `:three_arrows`);
   - chart types omit the `Chart` suffix (`"barChart"` is `:bar`, `"line3DChart"` is `:line3d`);
   - header and footer image positions are descriptive (`"LH"` is `:left_header`);
   - the one-to-three-letter codes of DrawingML positions, directions, alignments, and sizes are readable words (`"r"` is `:right`, `"tr"` is `:top_right`, `"col"` is `:column`, `"ctr"` is `:center`, `"in"` is `:inset`, `"med"` is `:medium`).
4. The preset names of shapes (`ST_ShapeType`) are converted to `snake_case` and not spelled out: `"rtTriangle"` is `:rt_triangle`.
5. A workbook built in memory and a workbook loaded from a file hold the same canonical `Symbol` for a known value. A value that xlsxrb does not know, read from a file, stays a `String` and is written back as it was read; no `Symbol` is made from the contents of a file. The line options are behind this rule on the loaded side: a loaded workbook holds their OOXML tokens as `String` values (`"sysDash"`), as it did before they had an enumeration, and a workbook built in memory holds the value its call gave. The writer writes the token of a canonical `Symbol` and writes a token as it is, so a loaded workbook is written again without a change. For these options a value that is neither is not written: the writer raises `ArgumentError`, whichever way the value reached it.
6. Builders accept the canonical `Symbol` only (besides `nil`, `true` and `false` for the font underline, and the Integers `0..13` for a border style). A `String`, a camelCase `Symbol`, or another spelling raises `ArgumentError`, and the message names the canonical `Symbol` when one is close. Rule 8 names what is still accepted for a time.
7. Literal Excel error strings and open-ended style names remain `String`.
8. A value that does not follow rule 1 yet is behind, not exempt: `:std_dev`, `:cust`, and `:moving_avg` are such values. It is renamed under the deprecation policy: the new value is accepted and the old one warns before the old one is rejected. The same holds for an option that had no enumeration and passed its value through to the file, as the line options did: until the release that rejects them, the values that gave a valid file are still accepted and warn. These are the tokens of the schema, as a `String` or as a `Symbol` (`"sysDash"`, `:rnd`), and a value that the option left out of the file. A `Symbol` that is its own token (`:dash`, `:triangle`) is the canonical value and does not warn.

## Consequences

* `line_cap: :round`, `line_dash: :system_dash`, and `line_compound: :double` write `cap="rnd"`, `val="sysDash"`, and `cmpd="dbl"`.
* A value can no longer be derived from the schema by the conversion alone. An unknown value is answered with the canonical values of the option and the nearest one.
* Values get longer: `:large_dash_dot_dot` stands for `"lgDashDotDot"`, and `:standard_deviation` is to replace `:std_dev`.
* The existing values that contain a shortened word are to be renamed, each with a warning first. Until then they are the values the builders accept.
* A call that gave a line option a value outside the schema raises `ArgumentError` where it wrote a file that Excel repairs.
* A line option of a loaded workbook is a `String` where the same option of a built workbook is a `Symbol`, until the loaded side follows rule 5.
