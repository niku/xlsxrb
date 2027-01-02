# Xlsxrb

A Ruby library for reading and writing XLSX files with streaming support.

Drop-in compatibility adapters for peer Ruby XLSX libraries are available at [xlsxrb-adapters](https://github.com/niku/xlsxrb-adapters).

## Motivation

The Ruby ecosystem has several XLSX libraries designed for specific tradeoffs:

| Library | Read | Write | Streaming | In-Memory |
| :--- | :---: | :---: | :---: | :---: |
| [roo](https://rubygems.org/gems/roo) | Yes | - | - | Yes |
| [creek](https://rubygems.org/gems/creek) | Yes | - | Yes | - |
| [xsv](https://rubygems.org/gems/xsv) | Yes | - | Yes | - |
| [simple_xlsx_reader](https://rubygems.org/gems/simple_xlsx_reader) | Yes | - | Yes | - |
| [caxlsx / axlsx](https://rubygems.org/gems/caxlsx) | - | Yes | - | Yes |
| [write_xlsx](https://rubygems.org/gems/write_xlsx) | - | Yes | - | Yes |
| [xlsxtream](https://rubygems.org/gems/xlsxtream) | - | Yes | Yes | - |
| [fast_excel](https://rubygems.org/gems/fast_excel) | - | Yes | Yes | - |
| [rubyXL](https://rubygems.org/gems/rubyXL) | Yes | Yes | - | Yes |
| [xlsxrb](https://github.com/niku/xlsxrb) | Yes | Yes | Yes | Yes |


These libraries make different architectural tradeoffs:
* Streaming Model: Writes or reads rows sequentially on-the-fly to maintain a low-memory footprint regardless of dataset size.
* In-Memory Model: Builds a complete document object model, offering flexible random access, cell updates, and document templates at the cost of memory usage on large spreadsheets.

Maintaining a gem that supports both reading and writing across streaming and in-memory models, alongside OOXML features and specification compatibility, involves significant ongoing maintenance overhead.

`xlsxrb` addresses this through automated workflows: AI coding agents handle routine maintenance tasks such as end-to-end testing, visual regression testing, schema compliance checks, and documentation synchronization, enabling sustainable maintenance of both streaming and in-memory architectures.

### Design Principles

- Zero Runtime Dependencies: Built strictly on the Ruby standard library and bundled gems (`zlib`, `rexml`, etc.) with zero third-party runtime dependencies.
- Streaming Support: Low-memory row streaming for reading and writing spreadsheets (reads hold one row and the shared strings; writes hold one row and a bounded part of the shared strings).
- OpenXML Interoperability: Compliant with ISO/IEC 29500 (ECMA-376) and validated against the Microsoft [Open XML SDK](https://github.com/dotnet/Open-XML-SDK).
- AI-Assisted Maintenance: Uses AI coding agents for automated quality assurance and verification workflows. Operational guidelines are defined in [AGENTS.md](AGENTS.md).
- Ruby 3.4+: Requires Ruby 3.4 or higher.

### Autonomous Quality Assurance

To maintain its multi-layered QA suite (Steep static typing, 100% mutation kill rate across 82 subjects, ECMA-376 XSD validation, and $O(1)$ streaming memory) without high manual maintenance overhead, xlsxrb defines remediation workflows for AI coding agents ([AGENTS.md](AGENTS.md), [docs/QA_AGENTS.md](docs/QA_AGENTS.md)).

## Installation

```bash
bundle add xlsxrb
# Or without Bundler: gem install xlsxrb
```

Upgrading from 0.1.x: see [docs/UPGRADING-0.2.md](docs/UPGRADING-0.2.md) for removed APIs, their replacements, and changed defaults.
Upgrading from 0.2.x: see [docs/UPGRADING-0.3.md](docs/UPGRADING-0.3.md) for the calls that 0.3.0 removes or changes, their replacements, and the changes that 0.2.x could not warn about.
Upgrading from 0.3.x: see [docs/UPGRADING-0.4.md](docs/UPGRADING-0.4.md) for the names that 0.4.0 removes, their replacements, and the changed results and units that 0.3.x could not warn about.
Upgrading from 0.4.x: see [docs/UPGRADING-0.5.md](docs/UPGRADING-0.5.md) for the calls that 0.5.0 rejects, the names that it removes, and the results that it changes.

## Interactive Playground (WebAssembly)

Try `xlsxrb` directly in your browser without installing anything!

[Try the Live Demo / Interactive Playground](https://niku.github.io/xlsxrb/preview.html)

<p align="center">
  <img src="docs/assets/playground_preview.png" width="100%" alt="Interactive WebAssembly Playground with Live LibreOffice Preview"/>
</p>

You can also browse 80+ rendered visual examples across all features in the [Visual Examples Gallery](docs/visual/VisualGallery.md).

## Usage

### I/O Architecture Matrix

xlsxrb provides four canonical entry points organized along two axes:

| Axis | Streaming ($O(1)$ Memory) | In-Memory (Full Random Access) |
| :--- | :--- | :--- |
| Read / Input | `Xlsxrb.read(source) { \|sheet\| ... }` | `Xlsxrb.load(source) -> Elements::Workbook` |
| Write / Output | `Xlsxrb.write(dest) { \|writer\| ... }` | `Xlsxrb.build { \|builder\| ... } -> Elements::Workbook` |

---

### Streaming Read ($O(1)$ Memory)

Iterates rows sequentially without loading the full document into memory. Closes the underlying archive automatically upon block completion:

```ruby
require "xlsxrb"

Xlsxrb.read("large_file.xlsx") do |sheet|
  sheet.each_row do |row|
    row.each_cell do |cell|
      puts "#{cell.ref}: #{cell.value}"
    end
  end
end
```

### Reading from a File or from Memory

`Xlsxrb.read` and `Xlsxrb.load` take the workbook from a file path or from a stream:

| Source | Pass | Example |
| :--- | :--- | :--- |
| A file | Its path, as a String | `Xlsxrb.load("workbook.xlsx")` |
| xlsx data in memory, such as an upload | A stream (an IO) | `Xlsxrb.load(StringIO.new(data))` |
| An open file | The IO | `File.open("workbook.xlsx", "rb") { \|file\| Xlsxrb.load(file) }` |

```ruby
require "xlsxrb"
require "stringio"

# In a web application: read the uploaded workbook, not a file named by the upload.
workbook = Xlsxrb.load(StringIO.new(params[:file].read))
```

A String is always a file path ([ADR 0012](docs/adr/0012-the-argument-fixes-what-a-string-means.md)). xlsx data passed as a String raises `ArgumentError`; if xlsxrb told the two apart by the content of the String, data that someone else supplied could be made to name a file on the machine instead. A path that comes from someone you do not trust opens whatever it names; check it before passing it, as with `File.open`.

### Streaming Write (Low Memory)

Pipes row and cell XML directly to the archive without buffering rows in memory:

```ruby
require "xlsxrb"

Xlsxrb.write("large_output.xlsx") do |writer|
  writer.sheet("Sales Data") do |sheet|
    sheet.column(0, width: 15.5)
    sheet.row(["Date", "Amount", "Status"])
    sheet.row([Date.today, 100, true])
  end
end
```

A sheet, or the shared strings, of 1 MiB or more of XML is compressed by threads while the rows are written. `compression_threads:` is how many of them a write may make next to the thread of the caller. It changes the speed of a write and not the file, which has the same bytes for every number ([ADR 0073](docs/adr/0073-a-large-part-is-compressed-in-pieces.md)). The default, `Xlsxrb::DEFAULT_COMPRESSION_THREADS`, is as many as there are processors that the process may use besides the caller's:

```ruby
Xlsxrb.write("one_thread.xlsx", compression_threads: 0) do |writer|
  writer.sheet("Sales Data") { |sheet| sheet.row(["Date", "Amount"]) }
end
```

- Threads are made as the data needs them. More cores do not make a write faster without end: it levels off where compression keeps up with the one thread that makes the XML, which takes one or two threads at the default level 1, and about four at level 6.
- The block and the target are only used by the thread of the caller, and no thread is left when `Xlsxrb.write` returns or raises. Where no thread can be made, as in WebAssembly, the thread of the caller compresses.
- A write takes 10 to 50 MB more memory than with 0, however many rows it has. Each further thread at work takes about 6 MB; level 9 uses as many as it may.
- A limit on the CPU time of a container counts as the processors whose time it is, rounded down. A limit that is not visible inside the container does not count, and neither does a Kubernetes request without a limit: pass a number there.
- Other work of the process and the machine goes on, as these are ordinary threads that exist only while data waits to be compressed.

See [ADR 0074](docs/adr/0074-a-file-is-compressed-in-threads-next-to-the-callers.md).

### In-Memory Load (Full Random Access)

Parses the workbook into an immutable document model (`Elements::Workbook`) and immediately closes the underlying file:

```ruby
require "xlsxrb"

wb = Xlsxrb.load("workbook.xlsx")
sheet = wb["Sheet1"]

puts sheet["A1"].value
puts sheet.page_setup.orientation
puts sheet.hyperlink("B2").url
```

`Xlsxrb.write(workbook)` writes a new file from this model. A part of the loaded file that the model does not hold is not in the new file, and there is no warning for it: macros (`vbaProject.bin`), chart sheets, charts of the types that Excel 2016 added, data connections, slicers, controls and embedded objects, custom XML, custom views, pictures in cells and linked data types (cells have their text), furigana, printer settings, the alternative text of tables, the date axis of sparklines, and the parts of conditional formats and data validations that Excel keeps outside the ones of the first file format, such as icon sets of three stars and rules that refer to another sheet. The theme, with its colors and fonts, the calculation and window settings, and the links that formulas have to other workbooks are kept. An image, a shape, a chart, and a pivot table that are not changed are written as they were read, with what the model does not hold of them, and so are an image, a shape, and a chart that `with` has only moved or resized; one that `with` has changed otherwise is written from its attributes, and the rest of it is lost ([ADR 0071](docs/adr/0071-a-picture-of-a-loaded-workbook-keeps-the-name-of-its-part.md)). Such a call of `with` raises `ArgumentError` and names what would be lost, such as the theme style of a shape, unless `discard_unsupported: true` says that it may be ([ADR 0065](docs/adr/0065-with-that-loses-a-format-of-the-file-says-so.md)). Keep the original file when it may hold any of these parts.

A sheet that is renamed with `sheet.with(name: "Sales")` leaves the formulas, defined names, data validations, conditional formats, charts, and pivot tables that refer to it at its old name, without a warning. `rename_sheet` of the workbook gives the sheet the new name in all of them ([ADR 0064](docs/adr/0064-rename-sheet-changes-the-references-to-the-sheet.md)):

```ruby
wb = Xlsxrb.load("workbook.xlsx")
wb = wb.rename_sheet("Sheet1", "Sales 2026")
wb.sheet_names # => ["Sales 2026"]
```

It does not change a text that a formula makes a reference of, as in `INDIRECT("Sheet1!A1")`.

Excel opens a file in which something refers to a sheet that is not there, and shows `#REF!` or nothing in its place. `errors` of the workbook reports each such reference ([ADR 0066](docs/adr/0066-errors-reports-a-reference-to-a-sheet-that-is-not-there.md)):

```ruby
wb = Xlsxrb.build do |w|
  w.sheet("Data") { |s| s.row([1]) }
  w.sheet("Report") { |s| s.row([Xlsxrb.formula("Data!A1")]) }
end
wb.with(sheets: [wb["Report"]]).errors.map(&:to_s)
# => ["Sheet \"Report\" (index 0): row 0, column 0: the formula refers to the sheet \"Data\", which the workbook does not have"]
```

### In-Memory Build (Document Creation)

Constructs an in-memory `Elements::Workbook` using the declarative builder DSL:

```ruby
require "xlsxrb"

wb = Xlsxrb.build do |b|
  b.sheet("Report") do |s|
    s.row(["Metric", "Value"])
    s.row(["Users", 1000])
  end
end

# Save to file or get binary string for Rails send_data
Xlsxrb.write("report.xlsx", wb)
binary_data = Xlsxrb.write(wb)
```

---

### Editing a Workbook

`Xlsxrb.load` returns the workbook with its styles, formulas, and drawings. Workbooks, sheets, rows, and cells do not change; `with` returns a copy with other values:

```ruby
require "xlsxrb"

workbook = Xlsxrb.load("report.xlsx")
report = workbook.sheet("Report")

# Change the value of B2
rows = report.rows.map do |row|
  row.with(cells: row.cells.map { |cell| cell.ref == "B2" ? cell.with(value: 1200) : cell })
end
report = report.with(rows: rows)

# Write the changed sheet and a copy of it
sheets = [report, report.with(name: "Report (copy)")]
Xlsxrb.write("report_edited.xlsx", workbook.with(sheets: sheets))
```

Excel calculates the formulas that use B2 when it opens the file. Until then the file, and so `Xlsxrb.load`, has their old results. A chart or a formula names the sheet of its cells, so that those of "Report (copy)" still show the cells of "Report".

`sheets:` replaces all sheets of the workbook, so include the ones to keep. Parts of the file that the workbook does not hold, such as macros, are not written.

---

### Constant-Memory Streaming Transformation

To transform or filter data from an existing spreadsheet, stream rows from reader to writer in $O(1)$ memory:

```ruby
require "xlsxrb"

Xlsxrb.write("output.xlsx") do |out_wb|
  out_wb.sheet("Processed") do |out_sheet|
    Xlsxrb.read("input.xlsx") do |in_sheet|
      in_sheet.each_row do |row|
        # type_cast: true turns date-formatted cells into Date/Time (so they are not
        # scaled as numbers) and keeps empty cells as nil in their column.
        out_sheet.row(row.values(type_cast: true).map { |v| v.is_a?(Numeric) ? v * 1.1 : v })
      end
    end
  end
end
```

This copies cell values only. Styles, number formats other than dates, formulas, merged cells, and column widths are not carried over; set them on the writer if the output needs them.

---

### Template Migration & AI Code Generation

> [!NOTE]
> `Xlsxrb.modify` was removed in 0.2.0 in favor of `Xlsxrb.read` -> `Xlsxrb.write` and `Xlsxrb.load`. Runtime data transformations are handled with streaming pipelines (`Xlsxrb.read` -> `Xlsxrb.write`), while template-based report generation is performed by converting templates into declarative `Xlsxrb.write` DSL scripts.

To migrate an existing Excel template (`template.xlsx`) into reproducible Ruby code, inspect the template structure with `Xlsxrb.load` and provide it to an AI coding assistant:

```ruby
require "xlsxrb"

wb = Xlsxrb.load("template.xlsx")
sheet = wb.sheets.first

# Inspect layout, formulas, and column widths
puts "Columns: #{sheet.columns.map { |c| [c.index, c.width] }}"
puts "Merged: #{sheet.merged_cells}"
puts "Formulas: #{sheet.rows.flat_map(&:cells).select(&:formula?).map { |c| [c.ref, c.formula] }}"
```

**Recommended AI Prompt for Template Migration:**
> "Convert this Excel template into an `Xlsxrb.write` builder script using xlsxrb DSL methods (`row`, `column`, `merge`, `style`, `formula`). Ensure cell styles, column widths, number formats, and formulas match the inspected template layout."

### Password Protection & Encryption ([MS-OFFCRYPTO])

Reads files encrypted with Standard or Agile encryption and writes encrypted files, without external C extensions:

```ruby
require "xlsxrb"

# Write password-protected file
Xlsxrb.write("confidential.xlsx", password: "SecretPassword123", encryption_mode: :agile) do |writer|
  writer.sheet("Financials") { |sheet| sheet.row(["Assets", 5_000_000]) }
end

# Read password-protected file
Xlsxrb.read("confidential.xlsx", password: "SecretPassword123") do |sheet|
  sheet.each_row { |row| puts row.values.join(",") }
end
```

A password always writes Agile encryption: AES-256 with a check that the file is unchanged, which Excel 2010 and later open. `encryption_mode: :agile` names that scheme and can be left out; `encryption_mode: :standard` (AES-128, no such check) raises `ArgumentError` ([ADR 0013](docs/adr/0013-write-agile-encryption-read-both.md)). Files with either scheme are read.

### Date and Time Handling

Excel stores dates and times as serial numbers (days since 1900, with the time of day as the fraction) and marks them as dates only through the cell's number format. `cell.value` returns that serial number as an Integer or Float, in a workbook from `Xlsxrb.build` as in one that was read. To get dates back:

```ruby
Xlsxrb.read("input.xlsx") do |sheet|
  sheet.each_row do |row|
    row.values(type_cast: true) # => ["Due", #<Date: 2026-01-02>, 2026-01-02 03:04:05 UTC]

    row.cells.each do |cell|
      next unless cell.date_format?

      cell.to_date # => Date
      cell.to_time # => Time in UTC
    end
  end
end
```

When writing, `Date`, `Time`, and `DateTime` values get a date or date-time number format automatically, also when the cell has a style without its own `number_format`.

Serial numbers carry no timezone, so `to_time` returns the wall-clock time as UTC. To interpret it in an application timezone (such as JST or America/New_York), build a local time from its components:

```ruby
t = cell.to_time

# With ActiveSupport / Rails:
local_time = Time.zone.local(t.year, t.month, t.day, t.hour, t.min, t.sec)

# With Ruby standard library:
local_time = Time.local(t.year, t.month, t.day, t.hour, t.min, t.sec)
```

### IDE Autocompletion & Ruby LSP Support

Includes a native Ruby LSP Add-on and full RBS signatures for zero-configuration method autocompletion and hover documentation in VS Code and other editors:

<p align="center">
  <img src="docs/assets/lsp_autocompletion.png" width="100%" alt="Ruby LSP Autocompletion & Type Signature Hints in VS Code"/>
</p>

## Feature Support & ECMA-376 Compliance

`xlsxrb` supports standard spreadsheet features:
* Layout & Structure: Formulas, Hyperlinks, Merge Cells, Freeze/Split Panes, Page Setup, Auto Filters, Data Validations, Sheet/Workbook Protection.
* Styling & Media: Rich Text, Cell Styles & Fills, Conditional Formatting (color scales, data bars), Embedded Images, Charts (Line, Bar, Pie, Radar, Scatter).

For full details, see [docs/SPEC_SOURCES.md](docs/SPEC_SOURCES.md).

## Benchmarks

Benchmark processing 1,000,000 cells (100,000 rows × 10 cols) across popular Ruby gems, with YJIT enabled for every library (Rails 7.2 and later enable YJIT by default):

<p align="center">
  <img src="docs/assets/benchmark_results.svg" width="100%" alt="Ruby XLSX Performance Benchmarks"/>
</p>

For detailed metrics (peak memory, GC count, fastest and slowest runs) and architectural tradeoffs (SST vs. Inline Strings), see [docs/PEER_LIBRARIES.md](docs/PEER_LIBRARIES.md).

To reproduce locally: `RUBY_YJIT_ENABLE=1 ruby benchmark.rb 100000 10`

## Quality Assurance & Testing

Verified by a multi-layered QA architecture:
* Microsoft Open XML SDK Validation: Validates generated OOXML structures against Microsoft's official SDK.
* Visual Regression Testing (VRT): Headless LibreOffice Calc pixel-by-pixel rendering checks.
* Contract & Round-Trip Tests: Verifies parity between Streaming and In-Memory APIs and round-trip read/write accuracy.
* Mutation Testing (Mutant): 100% mutant kill rate (7,303/7,303 mutations across 82 subjects) on pure algorithms, predicates, and coordinates ([docs/MUTATION_TESTING.md](docs/MUTATION_TESTING.md)).
* Security & DoS Protection: Formula injection mitigation and ZIP bomb protection.

For full architectural details, see [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) and [docs/QUALITY_ASSURANCE.md](docs/QUALITY_ASSURANCE.md).

## Development & Contributing

See [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md) for local setup (Dev Container support), testing workflows, and contribution guidelines.

## License

The gem is available as open source under the terms of the [MIT License](https://opensource.org/licenses/MIT).

