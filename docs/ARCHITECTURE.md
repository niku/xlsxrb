# Xlsxrb Architecture

Xlsxrb uses a multi-layered architecture to separate low-level OpenXML specification details from an idiomatic Ruby API. This separation of concerns handles OpenXML details while providing an accessible interface for Ruby developers.

## Dependency Constraints

Xlsxrb uses only the Ruby standard library and bundled gems:

| Library | Purpose |
| :--- | :--- |
| `rexml` (bundled gem) | SAX2-based XML parsing and DOM-based XML generation |
| `zlib` (stdlib) | ZIP deflate/inflate compression |
| `stringio` (stdlib) | In-memory IO for streaming |
| `date` (stdlib) | Excel serial-number ↔ `Date` / `Time` conversion |
| `openssl`, `securerandom` (stdlib) | Password hashing for sheet/workbook protection |

No third-party gems (e.g. Nokogiri, rubyzip) are permitted as runtime dependencies.

---

## Coding Policies

### 🚫 The `method_missing` Policy
All user-facing API methods and internal delegations must be explicitly defined in the code without dynamic method definitions using `method_missing`. This ensures:
1. Type Safety & Static Analysis: RBS and Steep can completely validate arguments and structures.
2. Developer Experience: IDE autocompletion, jump-to-definition, and YARD documentation work cleanly.
3. Traceability: If a method exists, you can `grep` for it.

Even in cases where proxy patterns (e.g. `WorksheetProxy`) or OOXML builder mappings (e.g. `ChartBuilder`, `SeriesBuilder`) would traditionally benefit from dynamic delegation to avoid boilerplate, we explicitly generate and write out those delegations in the source code.

### 1. `Xlsxrb` Module Entrypoint
   The `Xlsxrb` module provides four canonical entry points in a 2x2 matrix:
   * Streaming: `Xlsxrb.read` (streaming read, $O(1)$ memory) and `Xlsxrb.write` (streaming write).
   * In-Memory: `Xlsxrb.load` (in-memory parsing into `Elements::Workbook` with immediate file close) and `Xlsxrb.build` (declarative document creation).

   `Xlsxrb.modify`, `Workbook#update_sheet`, and `Worksheet#update_cell` were removed in 0.2.0 in favor of `Xlsxrb.read` -> `Xlsxrb.write` streaming pipelines and `Xlsxrb.load` for in-memory inspection. Users should not instantiate low-level internal classes (such as `Xlsxrb::Ooxml::WorkbookWriter`) directly.

2. The `@api public` Contract and Deprecation Policy:
   Any module, class, or method tagged with `# @api public` in its YARD documentation follows Semantic Versioning, with these rules for when and how it may break.
   - Patch releases (0.2.0 -> 0.2.1) do not break these APIs. They may fix behavior that contradicts the documentation, which can change output, and they may add deprecation warnings.
   - Before 1.0.0, a breaking change is made only in the next minor release (0.2.x -> 0.3.0). A release in the current minor series first warns, through `Xlsxrb::Deprecation`, on every call the change affects, naming the version and what to use instead. A change that cannot be detected at runtime, such as a different return value, is announced in the `Deprecated` section of `CHANGELOG.md` instead.
   - A minor release that breaks these APIs comes with an upgrade guide (`docs/UPGRADING-0.y.md`).
   - From 1.0.0, breaking changes are made only in major releases (1.x -> 2.0.0), after the same warnings in the preceding minor series.
- A security fix keeps to the rules above, so that the version number keeps telling whether an upgrade is compatible. A fix that would change the result for valid input, meaning a file that Excel opens or a call that the documentation describes, is made in the next minor release, after a warning where one can be given. A patch release carries the security fixes that leave valid input as it was: they may reject input that is not valid, such as a row number beyond Excel's last row, and may report it with the error class the documentation names.
- The one exception is severe harm, for example behavior through which input from someone the caller does not trust can read or write a file the caller did not name, or run code. Whether harm is severe is left to the maintainers' judgment. Such behavior may be changed or removed in any release, a patch release included, without a warning first. The `Security` section of `CHANGELOG.md` then says what changed, what to use instead, and what the behavior allowed, and an ADR records why the change could not wait.

- What the rules cover from 1.0.0 on ([ADR 0072](adr/0072-a-written-workbook-is-completed-once.md) has the options and the reasons):

  | | Within 1.x |
  | :--- | :--- |
  | Names, arguments, types of return values, default values, classes of exceptions, and meaning of what is `@api public` | Stay. A minor release may add to them |
  | The text of exceptions and warnings; the bytes of a written file; numbers for speed and memory; what is `@api private`; everything under `Xlsxrb::Ooxml` | Not promised. A written file opens in Excel without a repair. A workbook made with `Xlsxrb.build` or a stream, and one that was loaded from a file that Excel opens and not changed, load equal to what was written. One that was changed with `with`, assembled from `new`, or loaded from a file that Excel does not open, such as one that lacks a required attribute, is completed when it is written, such as with the values that a chart holds of its cells, the selected sheet, the raw value and the date system of cells, and the attribute that the file lacks. What is loaded from that file is the completed form, and writing and loading it again gives an equal workbook every time. This is about a workbook whose written file Excel opens, and not about one that `errors` reports as wrong, such as one with every sheet hidden |
  | Input with which Excel does not open the file | May be rejected in a minor release, after a warning in the minor release before |
  | Input that Excel opens | Newly rejected only in a major release |
  | `errors` | May report more in a minor release |
  | A String from a reader of an enumeration | Stands for a word that xlsxrb does not know. A minor release may return a Symbol for it |
  | An element that xlsxrb learns to read | May add attributes and keys of `to_h`, and leave `unmapped_data`, in a minor release. Those that exist do not change |
  | A Ruby version whose maintenance has ended | May be dropped in a minor release, not in a patch release |

3. Block-Yielded Objects are Public APIs:
   All builder objects yielded into blocks (e.g., `writer` in `Xlsxrb.write { |writer| }`, `sheet` in `writer.sheet { |sheet| }`, `chart` in `sheet.chart { |chart| }`) are explicitly marked as `@api public`. Their exposed methods constitute the DSL and are covered by the SemVer contract.

4. Internal Entry Points That Stay Callable:
   Ruby cannot hide a method from callers and show it to another class of the library, so some methods tagged `@api private` are public to Ruby. They are not promised, and can change in any release. These stay callable on purpose. The first group is called for each row or cell, where a check of the caller would cost time. The second is used by libraries that build on xlsxrb, such as adapters to other APIs; a change to it is worth a note in `CHANGELOG.md`.
   - For each row or cell: `Elements::Cell.fast_create`, `.validate`, `.normalize_formula`, `.coerce_typed_value`, `.calculate_column_index`, `.calculate_column_letter`, `._column_index`, and `._serial`; `Elements::Cell#_given_date` and `#_foreign_date?`; `Elements::Row.validate`; `StreamRow.fast_create`.
   - For libraries that build on xlsxrb: `Elements::Cell.fast_create`, `Elements::Workbook#shared_strings`, `StreamSheet.new`, `StreamWriter.new` and `#close`, `DslHelpers.normalize_data_validation` and `.normalize_conditional_format`, `Ooxml::WorksheetParser.parse_hyperlinks`, and the other classes under `Xlsxrb::Ooxml`.

---

## Directory Structure

```
lib/
  xlsxrb.rb                          # Facade: Xlsxrb.read / .write / .load / .build
  xlsxrb/
    version.rb                       # Xlsxrb::VERSION
    dsl_helpers.rb                   # DSL normalization and validation helpers
    excel_input.rb                   # Finds input with which Excel does not open a file (ADR 0051)
    number_formatter.rb              # Custom number format parsing and formatting
    colors.rb                        # Standard and theme color utilities
    chart_builder.rb                 # DSL context for building charts
    style_builder.rb                 # DSL context for cell styling
    workbook_builder.rb              # DSL context for in-memory workbooks
    worksheet_builder.rb             # DSL context for in-memory worksheets
    stream_writer.rb                 # Constant O(1) memory streaming spreadsheet writer
    stream_sheet.rb                  # Streaming sheet reader and enumerator
    stream_row.rb                    # Lazy/streaming row and cell reader (O(1) memory)
    elements.rb                      # Requires for Elements layer
    elements/                        # Layer 2 – Domain model
      types.rb                       #   ValueObject, Formula, RichText, CellError, Hyperlink, ValidationError
      enums.rb                       #   Enumeration values of the file and their Symbols
      workbook.rb                    #   Workbook
      metadata.rb                    #   MetadataRecord, document and workbook properties, DefinedName
      worksheet.rb                   #   Worksheet
      sheet_settings.rb              #   Panes, selection, view, protection, and other settings of a sheet
      page_setup.rb                  #   PageSetup, margins, header and footer, print options, page breaks
      coordinate_access.rb           #   CoordinateAccess
      row.rb                         #   Row
      column.rb                      #   Column
      cell.rb                        #   Cell
      styles.rb                      #   Styles
      formats.rb                     #   Font, Fill, Border, Alignment, CellFormat, Color, and others of a style
      conditional_format.rb          #   ConditionalFormat with ColorScale, DataBar, IconSet
      data_validation.rb             #   DataValidation
      filters.rb                     #   AutoFilter, FilterColumn and its criteria, SortState
      table.rb                       #   Table, TableColumn, TableStyleInfo
      pivot_table.rb                 #   PivotTable with its fields and its PivotCache
      sparklines.rb                  #   SparklineGroup, Sparkline
      comments.rb                    #   Comment, ThreadedComment
      drawing.rb                     #   Line, fill, effects, font, and text of a drawing or a chart (Drawing...)
      image.rb                       #   Image
      shape.rb                       #   Shape
      chart.rb                       #   Chart and its parts (ChartSeries, ChartAxis, ...)
    ooxml.rb                         # Requires for Ooxml layer
    ooxml/                           # Layer 1 – Low-level OOXML
      reader.rb                      #   Xlsxrb::Ooxml::Reader (core reading logic)
      writer.rb                      #   Xlsxrb::Ooxml::Writer (core writing logic)
      reader/                        #   SAX2 listener implementations
      writer/                        #   Sub-writers (drawing, features, styles)
      cfb.rb                         #   Compound File Binary (CFB) format parser
      formula_names.rb               #   Function names of a file and those that Excel shows (ADR 0049)
      formula_template.rb            #   Formulas of the cells of a shared formula
      sheet_references.rb            #   Names of sheets in formulas and in the elements of a workbook (ADR 0064)
      kept_parts.rb                  #   Source of unchanged drawings, charts, and pivot tables (ADR 0071)
      lost_formats.rb                #   Names what a changed drawing, chart, or pivot table loses of its source (ADR 0065)
      plain_markup.rb                #   Brings the markup of a sheet to the spelling that the scanners read
      zlib_stream.rb                 #   Deflate and inflate in a process that receives signals
      chunked_deflate.rb             #   Deflate of a part in chunks, by threads if there are any (ADR 0073, 0074)
      crypto.rb                      #   Password encryption and agile/standard crypto
      zip_generator.rb               #   Pure ZIP binary generation
      utils.rb                       #   Xlsxrb::Ooxml::Utils (date/time/hash helpers)
      zip_reader.rb                  #   Xlsxrb::Ooxml::ZipReader (with ZIP64 support)
      zip_writer.rb                  #   Xlsxrb::Ooxml::ZipWriter
      xml_parser.rb                  #   Xlsxrb::Ooxml::XmlParser
      xml_builder.rb                 #   Xlsxrb::Ooxml::XmlBuilder
      shared_strings_parser.rb       #   Streaming SST reader
      shared_strings_writer.rb       #   SST writer of a stream, with a fixed memory limit (ADR 0055)
      styles_parser.rb               #   styles.xml reader
      worksheet_parser.rb            #   Streaming sheetN.xml reader
      worksheet_writer.rb            #   Streaming sheetN.xml writer
      workbook_parser.rb             #   workbook.xml reader
      workbook_writer.rb             #   workbook.xml / styles / SST writer
```

---

## Core Architecture

The library is structured into three distinct layers:

### 1. Low-Level Infrastructure (The "OOXML" Layer)

Namespace: `Xlsxrb::Ooxml`

Responsibility:
This layer directly handles ZIP extraction, XML parsing (via SAX), and XML generation. It follows the ECMA-376 OpenXML specification.

* `Xlsxrb::Ooxml::ZipReader`: Reads a `.xlsx` ZIP archive entry-by-entry. Accepts a file path or `IO` object. Yields `(entry_name, io)` pairs without loading the entire archive into memory.
* `Xlsxrb::Ooxml::ZipWriter`: Streams ZIP local-file-headers and a central directory to a file path or `IO`. Each entry is compressed with `Zlib::Deflate` in a single pass.
* `Xlsxrb::Ooxml::XmlParser`: Thin wrapper around `REXML::Parsers::SAX2Parser`. Converts SAX2 events into a Hash/Array tree. Unknown elements are collected as opaque `{ tag:, attrs:, children: }` hashes (see *unmapped_data* below).
* `Xlsxrb::Ooxml::XmlBuilder`: Emits well-formed XML strings via `<<` to a writable IO, supporting streaming generation without building a DOM.
* Part-specific parsers/writers: `WorksheetParser`, `SharedStringsParser`, `StylesParser`, `WorkbookParser`, etc., each encapsulating the SAX event handling for one OpenXML part.

### 2. High-Level Domain Model (The "Elements" Layer) & Streaming Row Layer

Namespace: `Xlsxrb::Elements` and `Xlsxrb::StreamRow`

Responsibility:
This layer provides immutable, frozen Ruby objects representing Excel concepts. All domain models are encapsulated here to keep the top-level namespace clean.

Core objects:
* `Xlsxrb::Elements::Workbook`: Represents the entire file structure (frozen class). Contains `sheets` (Array of Worksheet), shared styles metadata, and `unmapped_data`.
* `Xlsxrb::Elements::Worksheet`: Represents a single sheet (frozen class). Contains `name`, `rows` (Array of Row), `columns` (Array of Column), and sheet-level properties.
* `Xlsxrb::Elements::Row`: Represents one in-memory row (frozen class). Contains `index` (0-based), `cells` (Array of Cell), and row-level attributes.
* `Xlsxrb::StreamRow`: Represents a streaming row with lazy cell parsing. Provides `row.each_cell` / `row.each` for $O(1)$ constant memory streaming, caching cells on-demand if indexed or converted to an array.
* `Xlsxrb::Elements::Column`: Represents column formatting (frozen class). Contains `index` (0-based), `width`, and column-level attributes.
* `Xlsxrb::Elements::Cell`: Represents a single cell (frozen class). Contains `row_index`, `column_index` (both 0-based), `value` (Ruby native type), `formula`, `style_index`, and `unmapped_data`.
* The settings and the parts of a sheet, such as `Xlsxrb::Elements::AutoFilter`, `ConditionalFormat`, `Table`, `PivotTable`, `Shape`, and `Chart`: value objects, whose own parts are value objects too ([ADR 0037](adr/0037-structured-attributes-of-elements-are-value-objects.md)). `to_h` returns the keywords of the method that makes such an object, with nested Hashes ([ADR 0061](adr/0061-to-h-of-a-value-object-is-taken-by-the-method-that-makes-it.md)).

Design principles:
* Zero-based indexing: To maintain consistency with Ruby's core language (Arrays/Enumerable), all indices (rows, columns, and worksheets) are 0-based. For Excel-style coordination, use string references like `cell("A1")`.
* Fail-safe design (lazy validation): Exceptions are not raised during XML parsing. The core structural classes (`Workbook`, `Worksheet`, `Row`, `Column`, `Cell`) each have an `errors` property (Array of `Elements::ValidationError`) and a `valid?` method that returns `errors.empty?`.
* Forward compatibility: The core structural classes have an `unmapped_data` property (Hash), which retains elements and attributes that the library does not know. See "`unmapped_data` & Forward-Compatibility" below for what is written back, also of drawings, charts, and pivot tables.

### 3. The Facade / Entrypoint Layer

Namespace: `Xlsxrb`

Responsibility:
Acts as the primary bridge, offering symmetric In-Memory and Streaming APIs.

| Method | Type | Description |
| :--- | :--- | :--- |
| `Xlsxrb.read(source, &block)` | Streaming | Streams sheets (`StreamSheet`) and rows (`StreamRow`) with $O(1)$ constant memory. |
| `Xlsxrb.write(target, &block)` | Streaming | Streams rows directly to file/IO with minimal memory. |
| `Xlsxrb.write(target, wb)` / `Xlsxrb.write(wb)` | In-Memory | Saves `Workbook` to file/IO, or returns raw binary string (single argument). |
| `Xlsxrb.load(source, **opts)` | In-Memory | Loads from a file path or an IO into an immutable `Workbook`. A `String` is always a path. |
| `Xlsxrb.build(**opts, &block)` | In-Memory | Builds an immutable `Workbook` using DSL. |

### Facade Expansion Policy

The long-term API goal is that all spreadsheet features implemented in the low-level `Ooxml::Writer` layer should be available through the high-level Facade DSL as well.

This applies to both:

* In-Memory DSL (`Xlsxrb.build` -> `WorkbookBuilder` / `WorksheetBuilder`)
* Streaming DSL (`Xlsxrb.write` -> `StreamWriter`)

The Facade should not expose only a hand-picked subset forever. If a feature is stable and supported in the low-level writer, the default expectation is that it should eventually gain a high-level entry point.

### What a Change to the Public API Is Judged By

A change to the name, the arguments, the return value, the default, or the meaning of an `@api public` call is weighed against six criteria. The first three are about what a call does, the last three about how a call is written. The numbers are there to cite a criterion; they are not a ranking, and a criterion that is added later goes at the end. Where two criteria pull apart, the ADR for the decision says which one gave way and why.

1. Naive use is not dangerous.
   The shortest call does not read or write a file the caller did not name, does not write what a reader of the file would run or follow without being told, and does not spend memory or time without a bound on a hostile file. The limits are on by default, and a caller raises them by naming them.

2. Excel shows what the caller meant.
   A file that xlsxrb writes opens in Excel without a repair. A name, a comparison, a default, and a unit follow what Excel shows to its user, not what the schema stores: a sheet name is compared as Excel compares it, a formula is written with the function name Excel displays, and an angle is in degrees.

3. A mistake is reported where it is made.
   A value that is given is written, or it is rejected with an `ArgumentError` by the call that received it. It is not dropped, clamped, or replaced silently. The message names the value and says what to write instead.

4. It reads like Ruby.
   A caller who knows Ruby and its standard library can guess the call and what it returns: keyword arguments for options, `?` on a reader of a Boolean, a Symbol for a value of a closed set, a Range for a span, and `to_h`, `==`, and pattern matching on what is returned.

5. A name in the specification and a name in xlsxrb can be guessed from each other.
   The specification is ECMA-376 and the supplements that `docs/SPEC_SOURCES.md` lists. A name is the name of the element or the attribute there, with its shortened words spelled out (`val` is `value`, `fmt` is `format`). Where that name is not a word (`cfvo`), the name says what the part holds (`thresholds`), and the documentation of the call names the element. The ADRs call these names "OOXML names".

6. The library is consistent in itself.
   The same thing has the same name, the same unit, and the same type wherever it appears: in the builder and in the stream writer, in a sheet, a chart, and a shape, and in what is written and what is read. A workbook that was built equals the same workbook after it was written and loaded.

### Facade DSL Conventions

When adding a new high-level feature, follow these API rules unless there is a clear technical reason not to.

#### 1. Support both a concise options form and a block form

Each DSL feature should prefer the same dual entry style now used by chart and style configuration:

* Options form for short, common cases
* Block form for larger or nested configuration

Examples:

```ruby
s.style("header", bold: true, font_size: 14, font_color: "FFFF0000")

s.style("header") do |style|
  style.bold = true
  style.font_size = 14
  style.font_color = "FFFF0000"
end

s.chart(type: :column, title: "Sales", series: [{ categories: "A1:A3", values: "B1:B3" }])

s.chart do |chart|
  chart.type = :column
  chart.title = "Sales"
  chart.series(categories: "A1:A3", values: "B1:B3")
end
```

The options form should stay compact. The block form should become the preferred place for nested or verbose configuration.

#### 2. Keep naming consistent

Use naming by intent:

* a method that gives an object or a setting has its name, without `add_` or `set_` (`chart`, `table`, `page_setup`)
* `name=` replaces a setting, and a second call of its method raises ([ADR 0050](adr/0050-a-setting-is-given-once-and-an-assignment-replaces-it.md))
* builder methods inside a block should use the domain name directly where possible (`title`, `series`, `bold`, `fill_color`, etc.)

Do not introduce one-off verbs for similar concepts unless the low-level feature truly behaves differently.

#### 3. Preserve scope boundaries

Each feature should appear in the builder scope that matches its OOXML ownership:

* Workbook scope: workbook-wide metadata, protection, named ranges, shared resources
* Worksheet scope: tables, charts, panes, filters, print settings, validations, comments, shapes
* Row / Cell / Range scope: formatting or behavior tied to a specific row, cell, or range

If a low-level feature is workbook-scoped, do not force it into a worksheet-only API just because it is convenient.

#### 4. Prefer one canonical high-level shape

For each feature, choose a single primary Facade shape and reuse it across modes:

* `Xlsxrb.build` and `Xlsxrb.write` should feel structurally similar
* streaming and in-memory APIs may differ internally, but the surface API should remain as close as possible
* differences are acceptable only when memory or ordering constraints make them unavoidable

#### 5. Keep an escape hatch for advanced cases

The high-level DSL should cover common and intermediate use cases directly. But it does not need to mirror every obscure OOXML knob one-for-one on day one.

When a feature has a long tail of advanced attributes:

* support the common attributes first in the builder DSL
* allow advanced options to pass through as keyword arguments or nested hashes
* avoid blocking implementation progress until every low-level flag has a bespoke DSL method

#### 6. Never break existing call sites to add symmetry

High-level API growth must be backward compatible:

* adding a block form must not remove the options form
* adding an options form must not remove the block form
* existing examples and tests should continue to pass unchanged

Symmetry is valuable, but compatibility is mandatory. A change for symmetry that breaks existing call sites follows the deprecation policy in "The `@api public` Contract and Deprecation Policy": it warns in the current minor series and lands in the next one.

#### 7. Follow Ruby's established conventions

This is criterion 4 of [What a Change to the Public API Is Judged By](#what-a-change-to-the-public-api-is-judged-by). Where Ruby's core classes and standard library agree, follow them: `<<` appends and returns the receiver, `name=` assigns, `name?` answers yes or no, and a method that makes or reads a value returns it. Where Ruby itself is not consistent, such as what a named command returns, do not present a choice as Ruby's convention; decide it in an ADR. [ADR 0058](adr/0058-one-dsl-for-built-and-streamed-workbooks.md) decides return values.

### Facade Rollout Strategy

When promoting a low-level feature into the high-level DSL, use this order of operations:

1. Identify the owning scope (`WorkbookBuilder`, `WorksheetBuilder`, `StreamWriter`, or a nested builder)
2. Add the options form
3. Add the block form if the shape becomes nested or verbose
4. Ensure the streaming and in-memory APIs expose the same concept with the same names whenever possible
5. Document the shortest example and the richer builder example together

This keeps the public API coherent as coverage grows.

---

## Data-Flow & Lifecycle

### `Xlsxrb.load(source)` — In-Memory Read

```
source (path / IO)
  │
  ▼
Ooxml::ZipReader          ── extracts ZIP entries ──►  raw bytes per part
  │
  ▼
Ooxml::SharedStringsParser ── SAX parse xl/sharedStrings.xml ──► string table (Array)
Ooxml::StylesParser        ── SAX parse xl/styles.xml        ──► styles hash
Ooxml::WorkbookParser      ── SAX parse xl/workbook.xml      ──► sheet list
  │
  ▼  (for each sheet)
Ooxml::WorksheetParser     ── SAX parse xl/worksheets/sheetN.xml ──►
  │                           yields (row_index, cells_array, row_attrs, unmapped)
  ▼
Elements::Cell / Row / Column / Worksheet
  │
  ▼
Elements::Workbook          ◄── assembled from all worksheets
```

`Ooxml::KeptParts` keeps the source of the drawings, the charts, and the pivot tables that were read, next to the objects.

### `Xlsxrb.write(target, workbook)` — In-Memory Write

```
Elements::Workbook
  │
  ▼  (for each worksheet)
Ooxml::WorksheetWriter     ── converts Row/Cell → XML fragments ──►
  │                           streams into Ooxml::ZipWriter entry
  ▼
Ooxml::WorkbookWriter      ── writes workbook.xml, styles.xml, sharedStrings.xml,
  │                           [Content_Types].xml, .rels
  ▼
Ooxml::ZipWriter           ── writes ZIP output ──► target (path / IO)
```

### `Xlsxrb.read(source, &block)` — Streaming Read

```
source (path / IO)
  │
  ▼
Ooxml::ZipReader           ── locates xl/sharedStrings.xml, xl/worksheets/sheetN.xml
  │
  ▼  (SAX parse SST first — kept in memory as a flat Array of strings)
  │
  ▼  (then SAX stream worksheet with StreamRow lazy cell scanner)
Ooxml::WorksheetParser     ── yields StreamRow to caller's block
  │
  ▼
caller's block receives StreamRow, streams cells via each_cell with O(1) memory
```

Key memory invariant: only one Row / Cell (plus the shared-string table) is parsed at any time.

### `Xlsxrb.write(target, &block)` — Streaming Write

```
caller's block
  │
  ▼  block receives a StreamWriter context object
  │  s.row([val1, val2, ...])
  │
  ▼
Ooxml::WorksheetWriter     ── converts array → <row><c>…</c></row> XML
  │                           writes directly to ZipWriter entry stream
  ▼
Ooxml::ZipWriter           ── compresses & writes to target
```

Key memory invariant: rows are written and flushed immediately; no row Array accumulates. `Ooxml::SharedStringsWriter` compresses the shared strings as they arrive and holds a bounded part of them in memory ([ADR 0055](adr/0055-streamed-shared-strings-are-held-in-bounded-memory.md)).

---

## Streaming Internals

### Unified Event-Based Streaming (`Ooxml::Event`)

To unify parsing across both streaming and in-memory paths, the OOXML layer utilizes a unified event-based parsing model. Individual parsers (such as `WorksheetParser` and `SharedStringsParser`) implement a streaming `each_event` method that emits a sequence of `Xlsxrb::Ooxml::Event` objects.

An event contains:
- `type`: a Symbol representing the event type (e.g., `:row_start`, `:cell`, `:row_end`, `:column`, `:hyperlink`, `:sst_item`).
- `args`: an Array containing the event data arguments.
- `source`: a Hash providing context for error reporting (e.g., `{ part: "xl/worksheets/sheet1.xml", row: 0, cell: "A1" }`).

#### Event Vocabulary:
1. Worksheet events:
   - `:row_start` - `args: [row_index, attrs]`
   - `:cell` - `args: [ref, type, style_index, value, formula]`
   - `:row_end` - `args: []`
   - `:column` - `args: [min, max, width, hidden, custom_width, outline_level]`
   - `:hyperlink` - `args: [ref, rid, display, tooltip, location]`
2. Shared strings (SST) events:
   - `:sst_item` - `args: [string_value]`

The streaming parser `each_row` (or `parse`) consumes the event stream and folds it into raw row hashes, maintaining a minimal state machine and constant memory footprint.

### ZIP Streaming

`Ooxml::ZipReader` finds the entries of an archive through its central directory, and scans the local file headers when the archive has no readable one. A source that cannot go back, such as a pipe or an HTTP stream, is written to a temporary file first. Entries are decompressed with `Zlib::Inflate` as they are read.

`Ooxml::ZipWriter` writes local file headers immediately, accumulates a central directory index in memory (entry names + offsets only), and writes the central directory + EOCD at `#close`.

---

## `unmapped_data` & Forward-Compatibility

When the Ooxml layer encounters an XML element or attribute not in its recognized set:

1. Capture: The element is stored as a Hash `{ tag: String, attrs: Hash, children: Array, text: String? }`.
2. Attach: The Hash is pushed onto the nearest recognized parent's `unmapped_children` array.
3. Surface: The Elements layer receives these as the `unmapped_data` field — a Hash keyed by parent-context (e.g. `{ row: [...], cell: [...], worksheet: [...] }`).
4. Restore: During write-back (`Ooxml::WorksheetWriter`), worksheet and cell `unmapped_data` entries are re-serialized to XML in their original order using `XmlBuilder`, preserving unrecognized worksheet/row/cell markup across round-trips. (Unknown XML inside auxiliary parts such as workbook-level extension lists is not guaranteed to round-trip.)

Note: `unmapped_data` is reserved for unknown XML preservation; internal `:facade` build state is no longer stored there ([docs/UPGRADING-0.3.md](UPGRADING-0.3.md)).

The images, shapes, charts, and pivot tables of a loaded workbook have no `unmapped_data` for what their classes do not hold. `Ooxml::KeptParts` keeps their source next to the attributes, and `Ooxml::WorkbookWriter` writes it for those that are not changed. An image or a shape that is only moved keeps the content of its anchor in a new one ([ADR 0071](adr/0071-a-picture-of-a-loaded-workbook-keeps-the-name-of-its-part.md)). The source is no attribute: `==`, `to_h`, and `inspect` do not show it. `Ooxml::LostFormats` compares it with what the writer makes of the attributes when `with` changes the object, and names the formats that are lost ([ADR 0065](adr/0065-with-that-loses-a-format-of-the-file-says-so.md)). A class that learns to hold one of them needs its entry there and in `test/xlsxrb/ooxml/lost_formats_test.rb` taken out.

---

## Error Handling & Validation Boundaries

### Ooxml Layer (parse-time)

* Never raises on unexpected XML content. Unrecognized elements → `unmapped_data`. Malformed attribute values → stored as-is (raw strings).
* Raises only on structural corruption that prevents further parsing (e.g., truncated ZIP, invalid UTF-8, ZIP local header CRC mismatch).

### Elements Layer (model-time)

* `Workbook`, `Worksheet`, `Row`, `Column`, and `Cell` expose `errors` (frozen Array of `Elements::ValidationError`) and `valid?` (`errors.empty?`). An error has the `message` and, from `Workbook#errors`, the `sheet_index`, `sheet_name`, `row_index`, and `column_index` it was found at; `to_s` gives both as text ([ADR 0034](adr/0034-validation-errors-carry-their-location.md)).
* Structural validation rules:
  - `Cell`: value type check, column/row index range, UTF-16 text length limit (`<= 32,767`)
  - `Row`: index >= 0 and `< 1,048,576`, cells array consistency
  - `Column`: index >= 0 and `< 16,384`
  - `Worksheet`: name present and valid, unique row indices
  - `Workbook`: computed on demand across sheets, rows, columns, and cells (at least one sheet and one visible sheet, sheet state values, case-insensitive unique sheet names, `active_sheet_index`/`first_sheet_index` bounds, merge-range format, column widths, row heights, child cell rules, and references to sheets that the workbook does not have, [ADR 0066](adr/0066-errors-reports-a-reference-to-a-sheet-that-is-not-there.md)) unless an explicit `errors:` list was provided at construction
* Invalid objects are still created — the caller decides how to handle `valid? == false`.
* What `Elements::*.new` and `with` reject, and what they leave to `errors`:
  - A keyword that the class does not have, a value of another type than the attribute has, and a Symbol that is no value of the enumeration raise `ArgumentError`. No file can hold them as they are given.
  - A number outside the range of the file format or of Excel, and a combination that Excel does not open, make an object, and `errors` names them. A file that is read can have them.
  - A Symbol given for a text in the caller's words is held as a String, by the builders and by the value objects ([ADR 0069](adr/0069-a-symbol-given-for-a-text-is-held-as-a-string.md)). A text whose words Excel or the specification fixes, such as a number format or a language, takes no Symbol; its type in the tables of `DslHelpers` is `:word`.
  - A String that a file has where the library knows no Symbol for it is kept, so that the file is written as it was read.
  - The word that a file has for a value, such as `"landscape"`, raises too: the attributes take the Symbol. `DslHelpers.check_given_values` compares what a caller gives with the types that the builders check. It does not run for the calls of the library, so that a file is read as it is. The attributes that take another value are listed with their reasons in `GIVEN_EXCEPTIONS` in `test/contract/removed_names_test.rb`.

### Facade Layer

* `Xlsxrb.read` / `.load`: propagate Ooxml-layer structural exceptions. Content-level issues appear via `errors` on returned objects.
* `Xlsxrb.write`: builder/streaming block writes enforce `strict_excel_mode` (default `true`) during construction and validate `target`; `Xlsxrb.write(workbook)` serializes the `Elements::Workbook` as provided without rejecting Excel limit violations and rejects build-only options (`strict_excel_mode:`, `default_font:`) with `ArgumentError`.

### Exception Hierarchy

* `ArgumentError`: raised for caller argument errors — invalid argument types, conflicting argument combinations, missing required blocks, unknown keywords, out-of-range coordinates or indices, and Excel limit violations during strict building.
* `Xlsxrb::Error` (and its subclasses `ParseError`, `ZipError`, `ResourceLimitError`, `ZipBombError`, `EncryptedFileError`, `InvalidPasswordError`, `DecryptionError`): raised for runtime state violations (writing to a closed or inactive sheet, streaming order violations, missing image binary data), resource-limit exhaustion (`max_cells`, `max_uncompressed_size`, `max_total_uncompressed_size`), and archive/XML/encryption format errors.

---

## Benefits of this Approach

* Rubyish interface: The entry points (`Xlsxrb.build`, `Xlsxrb.write`, `Xlsxrb.load`, `Xlsxrb.read`) follow Ruby's standard library conventions: `Xlsxrb.read` and `Xlsxrb.write` take a path or an IO and a block, as `CSV.foreach` and `File.open` do.
* Clean namespace: Users only interact with the `Xlsxrb` module. Internal models are safely isolated within `Elements`.
* Safety and LSP support: Frozen value objects provide clear property definitions for editor autocomplete.
* Constant memory streaming: Both read and write paths support row-at-a-time processing suitable for millions of rows.
* Future-proofing: The `unmapped_data` mechanism and layered design accommodate future features without rewriting the underlying XML logic.

---

## Facade Quality Gates

Every new high-level DSL feature must satisfy the following quality rules before it is considered complete.

### 1. Both API paths must be covered

If a feature is intended to exist in both writing modes, tests must cover:

* `Xlsxrb.build` / `Xlsxrb.write`
* `Xlsxrb.write`

If a feature can only exist in one mode for a technical reason, that restriction must be documented explicitly in code comments and user-facing docs.

### 2. Both entry forms must be covered when both are supported

If a feature exposes both:

* an options form
* a block form

then Facade tests should exercise both forms at least once.

### 3. Facade tests are mandatory

Add or extend tests in `test/facade_features_test.rb` so the feature is validated at the public API level.

These tests should verify:

* the feature can be declared through the high-level DSL
* the generated file can be read back
* the semantic result is present in the parsed workbook or reader output

### 4. Contract tests are preferred when structure parity matters

If the feature should produce equivalent OOXML across streaming and in-memory modes, add or extend `test/contract/contract_test.rb`.

This is especially important for:

* shared workbook/worksheet structures
* range-based features
* settings that should serialize identically regardless of API path

### 5. E2E coverage is required for new structural output

If a feature introduces new XML elements, attributes, relationships, or package parts, add an interoperability or E2E test.

At minimum, verify one of:

* Open XML SDK validation passes
* the generated XML parts contain the expected structure and are accepted by the reader

### 6. Documentation must ship with the feature

Every new high-level feature should update user-facing docs with:

* one short example
* one richer example if the feature has a block form or nested configuration
* any important streaming vs in-memory limitation

### 7. Keep surface area smaller than implementation detail

Do not promote every low-level flag into a top-level public method immediately.

Prefer this order:

1. common user-facing options
2. nested builder methods for grouped concepts
3. advanced keyword passthrough for rare flags

This keeps the DSL readable while still allowing high feature coverage.

### 8. Backward compatibility is a release gate

A feature is not complete if it improves symmetry but breaks older call sites, examples, or tests.

Backward compatibility must be verified before merging any Facade DSL expansion.

---

## Testing Strategy

Tests are organized into four layers:

1. Unit tests (`test/xlsxrb/`):
   - Focus on isolated components (such as parsers and writers) without external system dependencies.
   - Includes round-trip testing to verify that generated XML can be successfully parsed back by the reader.
   - Run via: `bundle exec rake test:unit`

2. Contract tests (`test/contract/`):
   - Ensures semantic parity between the Streaming and In-Memory API paths.
   - Operates by executing identical data scenarios on both APIs and asserting that they serialize to equivalent structures.
   - Run via: `bundle exec rake test:contract`

3. Interop (E2E) tests (`test/e2e/`):
   - Exercises real-world interoperability by validating generated files using the official .NET-based Open XML SDK validator, and reading spreadsheets dynamically created by the SDK.
   - Run via: `bundle exec rake test:e2e`

4. Visual examples and VRT (`test/visual/`):
   - Living documentation: Compiles visual DSL scripts under `examples/visual/` into the [Visual Examples Gallery](visual/VisualGallery.md).
   - Visual regression testing: Renders the generated spreadsheets into PNG files using headless LibreOffice Calc, and calculates pixel differences against reference baselines using ImageMagick.
   - Run via: `bundle exec rake test:visual`
