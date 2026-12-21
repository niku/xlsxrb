# ADR 0033: Names Compare as Excel Compares Them

* Status: Accepted
* Date: 2026-12-22
* Deciders: xlsxrb maintainers

---

## Context

Excel requires defined names (within one scope), table names and display names, sheet names, and the column names of one table to be unique. xlsxrb checks this when a workbook is built or streamed and in `Elements::Workbook#errors`, and it compared names with `String#downcase` (sheet-scope lookups used `String#casecmp?`).

Excel does not have one comparison. It depends on the product and on its language settings, and the documentation does not describe it: Microsoft states that names are not case-sensitive and that sheet names are "case-insensitive unique in any locale" ([MS-OI29500, note d on §18.2.19 sheet](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ebf12ea5-2bb4-4af5-ab26-563f22d3f895)), without mentioning width, kana, or compatibility characters. The following was measured.

### Excel for Mac 16.118, Japanese language and region

6,152 pairs of sheet names, tried through the AppleScript interface. A smaller set of defined names, table names, and table column headers gave the same answers. These are the same name:

* letters that differ only in case, including under full case folding (`ß`, `ẞ`, and `SS`; `ς` and `Σ`; `ſ` and `S`);
* full-width and half-width forms (`Ａ` and `A`; `ｱ` and `ア`), hiragana and katakana (`あ` and `ア`), and small and ordinary kana (`ぁ` and `あ`);
* a prolonged sound mark or an iteration mark and the kana it stands for (`かー` and `かあ`; `かゝ` and `かか`);
* canonically equivalent sequences (`é` and `e` followed by U+0301);
* most characters and their compatibility decomposition (`①` and `1`; `²` and `2`; `Ⅲ` and `III`; `㌔` and `キロ`; `™` and `TM`);
* decimal digits of different scripts, and names that differ only in invisible format characters.

These are distinct: accents (`é` and `e`), dakuten and handakuten (`ガ` and `カ`), the dotless `ı`, the dotted `İ`, `æ` and `ae`, and the compatibility characters that contain Han (`㈱` and `(株)`; `㍻` and `平成`; `㊤` and `上`), squared words with a prolonged sound mark (`㍍` and `メートル`), and spacing accents (`´`).

The result equals ICU's Japanese collation at secondary strength applied to case-folded names, for every pair in the set. It does not show that Excel uses ICU.

A file that holds two such names is damaged for this Excel:

* Sheet names: a workbook with `ア` and `あ`, `ア` and `ｱ`, `あ` and `ぁ`, `①` and `1`, or `ß` and `ss` opens only through the repair prompt, as one with `A` and `a` does. The repair renamed the later sheets.
* Defined names: a workbook with `売上ア` and `売上あ` opens without a prompt, only the second name remains, and a formula that used the first returns the second's value.

### Other environments

* Excel for Mac with English language and the United States region, 46 pairs of sheet names: 26 pairs that are distinct in the Japanese settings are the same, all of them a character that decomposes to one Han character (`⼀` and `一`; `㊀` and `一`). `㈱` and `㍻` remain distinct from their decomposition.
* Excel for the web with an English interface, 4 pairs of sheet names: `A` and `a` are the same, but `ア`, `あ`, `ｱ`, and `ぁ` coexist in one workbook. Excel for Mac reports that workbook as damaged.
* Excel for Windows, and Excel for the web with a Japanese region, have not been tested. Published reports about desktop Excel agree that width is ignored and disagree about hiragana and katakana.

## Options Considered

### Option A: Compare letter case only

`String#downcase`, or `String#casecmp?` for full case folding. This is what the other libraries examined do (openpyxl, XlsxWriter, rust_xlsxwriter, ExcelJS, Apache POI, ClosedXML, EPPlus, excelize), and it accepts what Excel for the web accepts.

Rejected. It writes workbooks that Excel for Mac repairs, or whose formulas silently change their value.

### Option B: Case folding, width, kana type, and canonical decomposition (NFD)

Rejected. It reports no name that Excel for Mac accepts, but misses 4,533 of the measured pairs, including `①` and `1`.

NFC and NFD define the same equality, so choosing between them changes nothing that can be observed. NFD is convenient because kana can then be folded apart from their dakuten.

### Option C: Compatibility decomposition (NFKD) without exceptions

Rejected. It misses 1,478 pairs and reports 530 that Excel for Mac keeps distinct, such as `㈱` and `(株)`.

### Option D: Compatibility decomposition with Excel's exceptions (Chosen)

Case folding and compatibility decomposition, leaving out the characters Excel keeps distinct, followed by folding of kana, digits, and invisible characters. It reports none of the measured pairs that Excel for Mac keeps distinct and misses 561, all of them rare characters (Rule 4). The exceptions follow from what a character decomposes to, so they are stated as rules rather than as a list of measured characters. It uses only the Unicode tables of Ruby's standard library.

### Option E: Option D, also joining the characters that only the English settings join

Rejected. It would report 275 pairs that Excel for Mac accepts in the Japanese settings, on the evidence of 46 pairs measured in the English settings.

### Option F: A collation library (ICU), or a collation table generated from Unicode data

Rejected. ICU is a native dependency, which conflicts with running in Ruby Wasm and with keeping the dependency surface minimal. A generated table would have to be distributed with its license notice and regenerated for each Unicode version, to cover characters that are rare in names.

## Principles and Rules

1. Do not write a workbook that Excel damages:
   Two names are duplicates when Excel for Mac in its Japanese settings, the strictest environment measured at scale, treats them as one name. This holds although another Excel accepts both, because a workbook is passed between environments and the damage can be silent.
2. One comparison for every kind of name:
   Defined names (within a scope), table names, table display names, the collision check between table names and defined names, sheet names, and the column names of one table are compared in the same way.
3. Where it applies:
   Build and stream mode raise `ArgumentError` on such duplicates as they did for case-only duplicates, and `Elements::Workbook#errors` reports them.
4. Known differences from Excel for Mac:
   * Not reported although Excel joins them: digits that are not decimal digits (such as `⓫`), combining marks that Excel ignores (mostly Hebrew, Arabic, and Vedic), Arabic presentation forms with a tatweel, and a few Han radicals.
   * Not reported although Excel joins them in the English settings: characters that decompose to one Han character (`㊤` and `上`).
   * Reported although Excel keeps them distinct: the half-width prolonged sound mark. Excel treats `アー` as the same name as both `アｰ` and `アア`, but `アｰ` and `アア` as distinct, which no key can express; and it separates `データ` from `ﾃﾞｰﾀ`. xlsxrb treats the half-width mark as the full-width one. A prolonged sound mark after a squared word (`㌔ー` and `キロオ`) or after a vowel with dakuten is also expanded.

## Consequences

* Names that Excel for Mac would repair, refuse, renumber, or silently drop are rejected when built or streamed and reported by `Elements::Workbook#errors`.
* Code that relied on such names being accepted now gets `ArgumentError`, also when its workbooks are only opened in Excel for the web, which accepts some of them. Sheets named `ア` and `あ` cannot be written together.
* A pair of names found to compare differently from Excel for Mac in its Japanese settings is a bug in the comparison: it is fixed with a test and a changelog entry, without a new ADR. A new ADR is needed only to change which Excel the comparison follows, for example if Excel for Windows is found to compare differently and is chosen instead.
