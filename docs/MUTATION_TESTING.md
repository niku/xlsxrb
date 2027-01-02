# Mutation Testing in xlsxrb

To verify test assertion strength and avoid tests that execute code without asserting behavior, `xlsxrb` adopts mutation testing via [`mbj/mutant`](https://github.com/mbj/mutant) with `test-unit` integration.

As of the current release, the test suite achieves 100.00% kill rate (7,303 / 7,303 mutations killed, 0 alive) across all 82 pure functional subjects.

## Motivation & Strategy

Standard code coverage measures whether lines of code were executed during tests. However, it cannot guarantee that the tests will fail if the code's behavior is altered or corrupted. Mutation testing systematically modifies source code (introducing "mutants" such as flipping conditionals, substituting constants, or removing statements) and checks whether existing tests catch the mutation ("kill" the mutant).

### Targeted Scope: Functional Core, Pure Predicates & Byte Encoding

Running mutation testing across the entire codebase (which includes heavy file I/O, ZIP streaming, and large XML parsing) is computationally expensive and prone to creating brittle tests for streaming writers. Therefore, `xlsxrb` follows the functional core / imperative shell architecture, focusing mutation testing on pure functions, boundary predicates, coordinate conversions, and binary encoders:

1. Coordinates & Cell Conversions (`Xlsxrb::Elements::Cell`, `CoordinateAccess`):
   - Column letters to 0-based indices (`"A"` ↔ `0`, `"Z"` ↔ `25`, `"AA"` ↔ `26`, up to `"XFD"` ↔ `16383`).
   - Pure predicate checks (`Cell.valid_coordinates?`, `Cell.valid_value?`, `Cell#valid?`).
   - String, integer, and float conversions (`Cell#to_s`, `Cell#to_i`, `Cell#to_f`, `Cell#content`, `Cell#ref`).
   - Coordinate access references and cell sorting (`CoordinateAccess#cells`, `CoordinateAccess#[]`).
2. Worksheet, Column, Row & Workbook Invariants (`Xlsxrb::Elements::*`, `Xlsxrb::StreamRow`):
   - Worksheet name validation (`Worksheet.valid_name?` with 1..31 characters and forbidden character rules `\ / ? * [ ]`).
   - Column and row bounds (`Column.valid_index?`, `Column.validate`, `Column#valid?`, `Row.valid_index?`, `Row#valid?`).
   - Workbook structure validation (`Workbook#valid?`).
   - Streaming row data integrity (`StreamRow#valid?`, `StreamRow#unmapped_data`, `StreamRow#errors`, `StreamRow#values`).
3. Serial Value & DateTime Conversions (`Xlsxrb::Ooxml::Utils`):
   - Julian Day ↔ 1900-based serial number conversions (`date_to_serial`, `serial_to_date`).
   - Time fractions and fractional days arithmetic (`datetime_to_serial`, `serial_to_datetime`).
   - Excel 1900 leap year bug handling.
4. Binary Parsing & Bitfield Packings (`Xlsxrb::Ooxml::ZipGenerator`, `Xlsxrb::Ooxml::Cfb`):
   - Little-endian 16/32-bit byte serialization (`ZipGenerator.le16`, `ZipGenerator.le32`).
   - MS-DOS packed datetime calculation with arithmetic bitfield combinations (`ZipGenerator.dos_datetime`).
   - Compound File Binary (CFB) magic header recognition (`Cfb::Reader.cfb?`) and directory entry predicates (`DirEntry#stream?`, `#root?`, `#storage?`).
5. XML Character Escaping (`Xlsxrb::Ooxml::XmlBuilder`):
   - Pure escaping and unescaping of XML characters (`XmlBuilder.escape`, `XmlBuilder.unescape`) and the ST_Xstring encoding of cell text (`XmlBuilder.encode_xstring`), with object identity preservation for clean strings.
6. DSL Normalization (`Xlsxrb::DslHelpers`):
   - Column indices, range, and alphabet normalization (`DslHelpers.normalize_column_indices`).
   - Range string absolute coordinate formatting (`DslHelpers.absolute_range`).
   - Row values and styles normalization (`DslHelpers.normalize_row_values`, `DslHelpers.normalize_row_styles`).
   - Strict row bounds validation (`DslHelpers.validate_row_bounds!`).
   - Coordinate compression, intervals, complement runs, and area references (`compress_runs`, `complement_runs`, `area_ref`, `chunked_sqrefs`).
   - Defined names, sheet quoting, and absolute coordinates (`quote_sheet_name`, `format_absolute_reference`, `normalize_defined_name_value`).
   - Sheet name sanitization and forbidden characters truncation (`sanitize_sheet_name`).
   - Cell text limits counted in UTF-16 code units (`check_cell_text_length!`, `truncate_cell_text`).

### Excluded Scope (Non-Targets)

- Streaming XML Writers & Parsers: Validated via Microsoft Open XML SDK schema checks and round-trip parsing tests rather than mutant to avoid brittle assertions.
- Visual Regression Testing (VRT): Headless rendering with LibreOffice Calc is validated via image diffs in CI.
- Cryptographic Key Stretching: Password hashing with 100,000 spin iterations is validated by specific contract tests to avoid slow feedback cycles.

## The Gate and the Advisory Run

- `rake mutant:pure` is the gate. It mutates the 82 subjects that `subject_groups` in the `Rakefile` names, and every mutation has to be killed. CI runs all of them on every push and pull request, and a survivor fails the run. `bin/pre-push --all` runs those that belong to the changed files.
- `rake mutant:diff` mutates every method changed since a base commit, whether or not the gate names it. Outside the named subjects its survivors are advisory: they show where a test may be missing, and a change can land with them. The task itself exits nonzero when a mutation survives. In CI it runs on branches and pull requests, not on `main`, and the job reports survivors as a warning and passes; it fails only when the run does not complete. A survivor in a named subject still fails CI, through `mutant:pure`.

On a push, the CI job starts from the last commit of the branch for which it passed, that is, for which its run completed. A survivor outside the gate is therefore reported by the run that first covers the change, and not again by later pushes.

## Running Mutation Testing

```bash
# Run the full mutation testing suite (82 subjects)
bundle exec rake mutant:pure

# Run one of the shards that CI runs as parallel jobs
MUTANT_SHARD=2/5 bundle exec rake mutant:pure

# Mutate the methods changed since origin/main, or since MUTANT_BASE (advisory)
bundle exec rake mutant:diff

# Or run mutant against a specific class or method using .mutant.yml configuration
bundle exec mutant run -- 'Xlsxrb::Elements::Cell.valid_value?'
```

## Which Tests a Mutation Runs

For each mutation, mutant runs the tests of the test classes that cover the mutated method, one after another, until a test fails. A test class that names the method (`cover "Xlsxrb::DslHelpers.area_ref"`) is chosen before a class that covers the whole module (`cover Xlsxrb::DslHelpers`), and then only the tests of that class run.

Keep the tests of a gated method in a test class of their own that names the method. A mutation then runs those few tests instead of every test of the module, which includes tests that build whole workbooks. Measured on one machine, the 1,478 mutations of the 18 `DslHelpers` subjects spent 1,082 seconds in tests while one class covered the module, and 10 seconds after each method had its class. A method that is tested only through another one is named by the class of that other method, as `check_column_style!` is by the tests of `normalize_row_styles`.

## Shards in CI

One process starts every mutation, so the time of a run grows with the number of mutations whatever the tests cost. CI therefore divides the subject groups into shards and runs each as a job of its own (`MUTANT_SHARD=2/5`). Each group in `subject_groups` of the `Rakefile` names its shard, and a new group needs one. The task fails when the count after the slash is not the number of shards the groups name, so a shard that no job runs is noticed in every job. `Xlsxrb::Ooxml::Cfb::Writer#build` holds about a fifth of all mutations and is a shard of its own.
