# ADR 0050: A Setting Is Given Once, and an Assignment Replaces It

* Status: Accepted
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::WorkbookBuilder`](../../lib/xlsxrb/workbook_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb)

---

## Context

A sheet has one page setup, one protection, and one set of margins, and a workbook has one set of core properties. `Xlsxrb.build` and a stream give each of these settings a method with keywords (`s.page_setup(orientation: :landscape)`) and an assignment (`s.page_setup = { orientation: :landscape }`).

What a second call of the method did depended on the setting. For the page setup, the sheet view, the header and footer, and most others it added its options to the ones given before. For the protection of a sheet or a workbook, the panes, and the page margins it replaced them all, without a message: `s.sheet_protection(password: "x")` followed by `s.sheet_protection(sheet: true, allow_sort: true)` wrote a sheet without a password. A caller could learn which of the two a setting does only by trying it.

The assignments had the same split. All of them replaced the setting except `print_titles=` and `outline_properties=`, which added to it.

## Options Considered

### Option A: A second call adds its options

Every setting could behave as the page setup does.

Rejected. A protection put together from calls in two places has options that no one wrote down as a whole, and adding does not say what happens to an option that both calls give. For a pane it has no useful meaning: a sheet frozen at a row and then at a column is not one that was asked for.

### Option B: A second call replaces the setting

Every setting could behave as the protection does.

Rejected. It loses what the first call gave without a message, which for a protection is a password. A method with keywords reads like one that configures, and gives no sign that it discards.

### Option C: Keep the difference and document it

Rejected. The caller would have to remember a list.

### Option D: A second call raises, and an assignment replaces (Selected)

The method gives a setting that has not been given. Replacing one is written with `=`, which means that in Ruby.

## Principles and Rules

1. This ADR is about the settings a sheet or a workbook has one of:
   Methods that add a part, such as `comment`, `column`, `style`, `defined_name`, and `conditional_format`, are called once for each part.
2. The method of a setting gives it once:
   A call for a setting that is already given, by the method or by an assignment, raises `ArgumentError`. Every option goes into one call.
3. An assignment replaces the whole setting:
   It can be used at any time, also after the method, and keeps nothing that was given before. This holds for every setting.
4. An assignment of `nil` clears the setting:
   The method can give it again after that.
5. A selection belongs to a pane:
   A sheet has one selection for each pane, so `selection` with another pane adds one, and a second one for the same pane raises.
6. Reading is not giving:
   The method without arguments returns the setting, as often as it is called.
7. `Xlsxrb.build` and a stream follow the same rules, and each sheet has settings of its own.
8. Until version 0.4.0 a second call does what it did, with a deprecation warning. `print_titles=` and `outline_properties=` add to the setting until then, and warn when they keep an option they do not give.
