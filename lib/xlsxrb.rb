# frozen_string_literal: true

# rbs_inline: enabled

require "date"
require "time"
require "openssl"
require "securerandom"
require "tempfile"
require "fileutils"
begin
  require "bigdecimal"
rescue LoadError
  # simplecov:disable
  # Define a dummy class for environments without bigdecimal (e.g., ruby.wasm).
  # This serves only as a fallback to prevent NameError in `case` statements (`when BigDecimal`).
  # Impossible to cover in standard test environment because bigdecimal is present.
  Object.const_set(:BigDecimal, Class.new)
  # simplecov:enable
end
require_relative "xlsxrb/version"
require_relative "xlsxrb/ooxml/formula_template"
require_relative "xlsxrb/ooxml/zip_generator"
require_relative "xlsxrb/ooxml/writer"
require_relative "xlsxrb/ooxml/reader"
require_relative "xlsxrb/ooxml/crypto"
require_relative "xlsxrb/ooxml"
require_relative "xlsxrb/elements"
require_relative "xlsxrb/stream_row"
require_relative "xlsxrb/stream_sheet"
require_relative "xlsxrb/colors"
require_relative "xlsxrb/style_builder"
require_relative "xlsxrb/chart_builder"
require_relative "xlsxrb/dsl_helpers"
require_relative "xlsxrb/excel_input"
require_relative "xlsxrb/worksheet_builder"
require_relative "xlsxrb/workbook_builder"
require_relative "xlsxrb/number_formatter"
require_relative "xlsxrb/stream_writer"

# Modern, streaming-capable, low-memory XLSX reading and writing library for Ruby.
#
# Provides high-level facade methods ({Xlsxrb.read}, {Xlsxrb.write}, {Xlsxrb.build}, {Xlsxrb.load})
# with full ECMA-376 OpenXML compliance, MS-OFFCRYPTO password protection, and zero core dependencies.
#
# @api public
module Xlsxrb
  # Maximum number of rows supported by Excel / OpenXML.
  MAX_ROW = 1_048_576

  # Maximum number of columns supported by Excel / OpenXML.
  MAX_COLUMN = 16_384

  # Maximum number of individual cell/range references allowed in a single data validation element by Excel.
  MAX_REFS_PER_VALIDATION = 32_767

  # @rbs!
  #   interface _Writable
  #     def write: (String) -> untyped
  #   end
  #
  #   interface _Readable
  #     def read: (*untyped) -> String?
  #   end
  #
  #   interface _TimeLike
  #     def year: () -> Integer
  #     def month: () -> Integer
  #     def day: () -> Integer
  #     def hour: () -> Integer
  #     def min: () -> Integer
  #     def sec: () -> Numeric
  #     def utc_offset: () -> (Integer | Numeric | nil)
  #   end

  EMPTY_RELS = { entries: [].freeze, targets: {}.freeze, types: {}.freeze }.freeze
  private_constant :EMPTY_RELS

  SHEET_DATA_DELIMS = [62, 32, 9, 10, 13, 47].freeze # >, space, \t, \n, \r, /
  private_constant :SHEET_DATA_DELIMS

  PRINT_PAGE_TAG_RE = /[<:](?:pageSetup|pageMargins|headerFooter|printOptions|rowBreaks|colBreaks)\b/
  private_constant :PRINT_PAGE_TAG_RE

  KNOWN_RAW_IMAGE_KEYS = %i[
    embed_rid link_rid id name from_column from_col from_colOff from_col_off from_row from_rowOff from_row_off
    to_column to_col to_colOff to_col_off to_row to_rowOff to_row_off cx cy
    description title hidden macro no_change_aspect no_crop line_color line_width rotation
    src_rect alpha_mod_fix edit_as locks_with_sheet prints_with_sheet published
  ].freeze
  private_constant :KNOWN_RAW_IMAGE_KEYS

  IMAGE_WRITE_OPTION_KEYS = %i[
    description title hidden macro no_change_aspect no_crop line_color line_width rotation
    src_rect alpha_mod_fix edit_as locks_with_sheet prints_with_sheet published
  ].freeze
  private_constant :IMAGE_WRITE_OPTION_KEYS

  # ZIP deflate level used when no compression_level is given.
  # See docs/adr/0009-default-zip-compression-level.md.
  DEFAULT_COMPRESSION_LEVEL = 1

  # Base class for all exceptions raised by Xlsxrb.
  #
  # @api public
  class Error < StandardError; end

  # @api private
  module Deprecation
    LIB_DIR = File.expand_path(__dir__).freeze
    private_constant :LIB_DIR

    # Warns that a feature is deprecated, at the location +uplevel+ frames above the caller,
    # or, with +uplevel: nil+, at the first caller outside this library, for methods that
    # are reached both directly and through another xlsxrb method.
    #: (String message, ?uplevel: Integer?) -> nil
    def self.warn(message, uplevel: 1)
      uplevel ||= caller_locations(1)&.index { |location| !library_location?(location) } || 0
      Kernel.warn("[Xlsxrb DEPRECATION] #{message}", uplevel: uplevel + 1)
    end

    # Tells whether the method that asks was called from this library, for a public method
    # that warns only when it is called from outside. A method that several modules define and that
    # reaches this one through super gives its name as +through+.
    #: (?through: String?) -> bool
    def self.called_from_library?(through: nil)
      location = through ? caller_locations(2, 8)&.find { |caller| caller.base_label != through } : caller_locations(2, 1)&.first
      location ? library_location?(location) : false
    end

    # Code evaluated from a String has no absolute path, so its path is the one it was evaluated with.
    #: (Thread::Backtrace::Location location) -> bool
    def self.library_location?(location)
      (location.absolute_path || location.path).to_s.start_with?(LIB_DIR)
    end
    private_class_method :library_location?
  end

  # Raised when parsing malformed or invalid XML structures.
  #
  # @api public
  class ParseError < Error; end

  OMITTED_TARGET = Object.new.freeze
  OMITTED_OPTION = Object.new.freeze
  DEFAULT_MAX_CELLS = 10_000_000 # The default of max_cells: in Xlsxrb.load (ADR 0018)
  VALID_SHEET_STATES = %i[visible hidden very_hidden].freeze
  OFFICE_DOC_REL_TYPES = [
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument"
  ].freeze
  # The settings of a What-If Analysis and of a consolidation, which Worksheet#unmapped_data keeps, with the
  # element that holds them and what reads it.
  WHAT_IF_LISTENERS = {
    scenarios: ["scenarios", Ooxml::Reader::ScenariosListener].freeze, data_consolidate: ["dataConsolidate", Ooxml::Reader::DataConsolidateListener].freeze
  }.freeze
  NON_WORKSHEET_REL_SUFFIXES = %w[
    /chartsheet
    /dialogsheet
    /xlMacrosheet
    /xlIntlMacrosheet
    /macrosheet
  ].freeze
  NON_WORKSHEET_TARGET_PREFIXES = %w[
    chartsheets/
    dialogsheets/
    macrosheets/
    xl/chartsheets/
    xl/dialogsheets/
    xl/macrosheets/
  ].freeze
  private_constant :OMITTED_TARGET, :OMITTED_OPTION, :VALID_SHEET_STATES, :OFFICE_DOC_REL_TYPES, :WHAT_IF_LISTENERS, :NON_WORKSHEET_REL_SUFFIXES, :NON_WORKSHEET_TARGET_PREFIXES

  # Raised when ZIP decompression or entry resolution fails.
  #
  # @api public
  class ZipError < Error; end

  # Raised when a resource limit (such as `max_uncompressed_size`, `max_total_uncompressed_size`, or `max_cells`) is exceeded.
  #
  # @api public
  class ResourceLimitError < Error; end

  # Raised when ZIP decompression exceeds size bounds (ZIP bomb defense).
  #
  # @api public
  class ZipBombError < ResourceLimitError; end

  # Base exception for encrypted or password-protected XLSX documents.
  #
  # @api public
  class EncryptedFileError < Error; end

  # Raised when the password for an encrypted XLSX file is wrong. One that is missing raises EncryptedFileError.
  #
  # @api public
  class InvalidPasswordError < EncryptedFileError; end

  # Raised when encrypted package stream decryption fails.
  #
  # @api public
  class DecryptionError < EncryptedFileError; end

  # Helper to construct {Elements::RichText} objects with formatted text runs.
  #
  # @example Create multi-run rich text with hashes
  #   rt = Xlsxrb.rich_text({ text: "Total: ", font: { bold: true } }, { text: "$100" })
  #
  # @example Create rich text with text/font pairs
  #   rt = Xlsxrb.rich_text("Normal text, ", ["bold text, ", { bold: true }], ["red text", { color: "FF0000" }])
  #
  # @example Create rich text with format objects implementing to_font_hash
  #   rt = Xlsxrb.rich_text("Normal text, ", bold_format, "bold text")
  #
  # @example Create simple styled text
  #   rt = Xlsxrb.rich_text(text: "Important Notice", bold: true, color: "FF0000")
  #
  # A font is given as a Hash of the keywords of {Elements::Font} (+bold+, +italic+, +strike+, +underline+,
  # +size+, +name+, +color+, +family+, +charset+, +scheme+, +vertical_align+, +outline+, +shadow+, +condense+, +extend+).
  # +superscript: true+ and +subscript: true+ are also taken, as +style+ takes them, and set +vertical_align+.
  #
  # @param runs [Array<Hash, String, Array, Elements::RichTextRun, Elements::RichText, Object>] The runs, or one Array of them.
  # @param text [String, nil] Plain text string (convenience parameter).
  # @param base_font [Hash, Object, nil] Base font properties to merge into all runs.
  # @param font_props [Hash] Inline font styling options (e.g. bold: true, color: "FF0000").
  # @return [Elements::RichText] The compiled rich text element.
  # @raise [ArgumentError] If a font has a key that is not one of these, a run given as a Hash has a
  #   key other than +:text+ and +:font+ or a String key, or font options are given without +text:+
  #   or a single String.
  # @api public
  #: (*(Hash[Symbol, untyped] | Elements::RichTextRun | String | Array[untyped] | untyped) runs, ?text: String?, ?base_font: untyped, **untyped font_props) -> Elements::RichText
  def self.rich_text(*runs, text: nil, base_font: nil, **font_props)
    base = if base_font.respond_to?(:to_font_hash)
             base_font.to_font_hash
           elsif base_font.respond_to?(:to_h)
             DslHelpers.validate_font_fill_enums!(base_font.to_h)
           else
             base_font.is_a?(Hash) ? DslHelpers.validate_font_fill_enums!(base_font) : base_font
           end
    DslHelpers.validate_font_fill_enums!(font_props) unless font_props.empty?
    if text
      f = font_props.empty? ? nil : font_props
      f = base.merge(f || {}) if base.is_a?(Hash)
      runs = [rich_text_run(text, f)]
    elsif runs.size == 1 && runs.first.is_a?(String) && !font_props.empty?
      f = base.is_a?(Hash) ? base.merge(font_props) : font_props
      runs = [rich_text_run(runs.first, f)]
    else
      unless font_props.empty?
        raise ArgumentError, "font options #{font_props.keys.map(&:inspect).join(", ")} need text: or a single String; " \
                             "give each run its font, or the font of every run as base_font:"
      end

      normalized_runs = []
      pending_font = nil

      runs.flat_map { |item| rich_text_items(item) }.each do |item|
        if item.respond_to?(:to_font_hash)
          pending_font = item.to_font_hash
        elsif item.is_a?(Hash) && !item.key?(:text)
          # The font of the next run. With String keys it is a run that was written wrongly.
          other = item.keys.find { |key| !key.is_a?(Symbol) }
          raise ArgumentError, "rich text keys must be Symbols (got #{other.inspect}); a run is { text: ..., font: { ... } }" unless other.nil?

          pending_font = DslHelpers.validate_font_fill_enums!(item)
        elsif item.is_a?(Elements::RichTextRun)
          normalized_runs << item
          pending_font = nil
        elsif item.is_a?(Hash)
          Elements::RichTextRun.check_keys!(item)
          f = item[:font] || pending_font
          if f.respond_to?(:to_font_hash)
            f = f.to_font_hash
          elsif f.is_a?(Hash)
            DslHelpers.validate_font_fill_enums!(f)
          end
          normalized_runs << rich_text_run(item[:text].to_s, f)
          pending_font = nil
        elsif item.is_a?(Array)
          t = item[0].to_s
          given = item[1]
          DslHelpers.warn_value("rich_text run", "a text, and a font as the second entry of an Array", item) unless item.size <= 2 && (given.nil? || given.respond_to?(:to_font_hash) || given.respond_to?(:to_h))
          f = given || pending_font
          f = f.to_font_hash if f.respond_to?(:to_font_hash)
          f = f.to_h if f.respond_to?(:to_h) && !f.is_a?(Hash)
          DslHelpers.validate_font_fill_enums!(f) if f.is_a?(Hash)
          normalized_runs << rich_text_run(t, f.is_a?(Hash) ? f : nil)
          pending_font = nil
        elsif pending_font
          normalized_runs << rich_text_run(item.to_s, pending_font)
          pending_font = nil
        else
          normalized_runs << Elements::RichTextRun.new(text: item.to_s)
        end
      end
      DslHelpers.warn_unwritten_value("The font #{pending_font.inspect} of a rich text has no text after it and is not written") if pending_font
      if base.is_a?(Hash) && !base.empty?
        normalized_runs = normalized_runs.map do |run|
          rich_text_run(run.text, run.font ? base.merge(run.font.to_h) : base)
        end
      end
      runs = normalized_runs
    end
    Elements::RichText.new(runs: runs)
  end

  # Returns the items of rich_text that an argument stands for: the runs of an Array of runs or of
  # another rich text. An Array that starts with a text is one run, with its font.
  #: (untyped item) -> Array[untyped]
  def self.rich_text_items(item)
    return item.runs if item.is_a?(Elements::RichText)
    return [item] unless item.is_a?(Array)

    case item.first
    when Hash, Array, Elements::RichTextRun then item
    else item.empty? ? item : [item]
    end
  end
  private_class_method :rich_text_items

  # Creates an {Elements::Formula} object for use in cell values.
  #
  # @example Create a formula without precalculated value
  #   formula = Xlsxrb.formula("SUM(A1:A10)")
  #
  # @example Create a formula with precomputed cached value
  #   formula = Xlsxrb.formula("A1+B1", cached_value: 42)
  #
  # @example Create a formula that spills its results
  #   formula = Xlsxrb.formula("UNIQUE(A1:A10)", dynamic: true)
  #
  # @param expression [String] The formula expression without leading '=' (e.g. "SUM(A1:A10)").
  # @param cached_value [Object, nil] Optional precomputed value for readers that do not evaluate formulas.
  # @param type [Symbol, nil] Formula type (:shared, :array, etc.).
  # @param ref [String, nil] Target cell or range reference (e.g. "A1:C1").
  # @param shared_index [Integer, nil] Shared formula group index (0-based).
  # @param dynamic [Boolean, nil] Whether the results spill into as many cells as they need, as those of UNIQUE,
  #   SORT, and FILTER do when they are entered in Excel. Excel shows only the first result of such a formula without it.
  # @return [Elements::Formula]
  # @raise [ArgumentError] If +expression+ is not a String, or is empty in a formula that is not shared.
  # @api public
  #: (String expression, ?cached_value: (String | Numeric | bool | Date | Time | _TimeLike | Elements::CellError | nil), ?type: Symbol?, ?ref: (String | Symbol)?, ?shared_index: Integer?, ?dynamic: bool?) -> Elements::Formula
  def self.formula(expression, cached_value: nil, type: nil, ref: nil, shared_index: nil, dynamic: nil)
    normalized_type = Elements::Enums.normalize_input!(:formula_type, type, name: :type) || (shared_index ? :shared : nil)
    expression = check_formula_expression!(expression, "formula", allow_empty: normalized_type == :shared)
    ref = DslHelpers.canonical_range(ref) || ref
    Elements::Formula.new(
      expression: expression,
      cached_value: cached_value,
      type: normalized_type,
      ref: ref,
      shared_index: shared_index,
      calculate_always: cached_value.nil? || nil,
      dynamic: dynamic
    )
  end

  # Creates a shared formula {Elements::Formula} object for master or follower cell.
  #
  # @example Create a shared formula master
  #   formula = Xlsxrb.shared_formula("A2*2", shared_index: 0, ref: "B2:B10")
  #
  # @example Create a shared formula follower
  #   formula = Xlsxrb.shared_formula(shared_index: 0)
  #
  # @param expression [String, nil] The formula expression (nil for follower cells).
  # @param shared_index [Integer, nil] Shared formula group index (0-based).
  # @param ref [String, nil] Target range for master cell (e.g. "B2:B10").
  # @param cached_value [Object, nil] Optional precomputed value.
  # @return [Elements::Formula]
  # @api public
  #: (?String? expression, ?shared_index: Integer?, ?ref: (String | Symbol)?, ?cached_value: (String | Numeric | bool | Date | Time | _TimeLike | Elements::CellError | nil)) -> Elements::Formula
  def self.shared_formula(expression = nil, shared_index: nil, ref: nil, cached_value: nil)
    raise ArgumentError, "shared_index is required for shared formula" if shared_index.nil?

    expression = check_formula_expression!(expression, "shared_formula", allow_empty: true) unless expression.nil?
    ref = DslHelpers.range_ref!(ref, context: "shared_formula") unless ref.nil?
    Elements::Formula.new(
      expression: expression || "",
      cached_value: cached_value,
      type: :shared,
      ref: ref,
      shared_index: shared_index,
      calculate_always: cached_value.nil? || nil
    )
  end

  # Creates an array or dynamic array {Elements::Formula} object.
  #
  # @example Create a multi-cell array formula
  #   formula = Xlsxrb.array_formula("SUM(B1:B10*C1:C10)", ref: "A1:C1", cached_value: 0)
  #
  # @example Create a dynamic array formula
  #   formula = Xlsxrb.array_formula("SORT(UNIQUE(A1:A10))", ref: "D1")
  #
  # @param expression [String] The formula expression without leading '='.
  # @param ref [String, nil] Target cell or range reference (keyword).
  # @param cached_value [Object, nil] Optional precomputed value.
  # @return [Elements::Formula]
  # @api public
  #: (String expression, ?ref: (String | Symbol)?, ?cached_value: (String | Numeric | bool | Date | Time | _TimeLike | Elements::CellError | nil), **untyped attrs) -> Elements::Formula
  def self.array_formula(expression, ref: nil, cached_value: nil, **attrs)
    expression = check_formula_expression!(expression, "array_formula", allow_empty: false)
    ref = DslHelpers.range_ref!(ref, context: "array_formula") unless ref.nil?
    Elements::Formula.new(
      expression: expression,
      cached_value: cached_value,
      type: :array,
      ref: ref,
      calculate_always: cached_value.nil? || nil,
      **attrs
    )
  end

  # Creates an {Elements::Hyperlink} object for use in cell hyperlinks.
  #
  # @example Create an external hyperlink with a ScreenTip tooltip
  #   link = Xlsxrb.hyperlink("https://example.com", tooltip: "Visit Example")
  #
  # @example Create an internal worksheet link
  #   link = Xlsxrb.hyperlink(location: "Sheet2!A1", tooltip: "Go to Sheet 2")
  #
  # @param url [String, nil] External hyperlink URL.
  # @param display [String, nil] Optional display label.
  # @param tooltip [String, nil] Optional hover ScreenTip text.
  # @param location [String, nil] Optional internal sheet coordinate.
  # @return [Elements::Hyperlink]
  # @api public
  #: (?String? url, ?display: String?, ?tooltip: String?, ?location: String?) -> Elements::Hyperlink
  def self.hyperlink(url = nil, display: nil, tooltip: nil, location: nil)
    Elements::Hyperlink.new(url: url, display: display, tooltip: tooltip, location: location)
  end

  # Creates an {Elements::Comment} object for use in cell comments.
  #
  # @example Create a cell comment
  #   comment = Xlsxrb.comment("Review this value", author: "Auditor")
  #
  # @param text [String, nil] Comment body text.
  # @param author [String] Comment author.
  # @param visible [Boolean] Whether comment is visible by default.
  # @param ref [String, nil] Cell coordinate (e.g. "A1").
  # @return [Elements::Comment]
  # @api public
  #: (?String? text, ?author: String, ?visible: bool, ?ref: String?, **untyped extra) -> Elements::Comment
  def self.comment(text = nil, author: "Author", visible: false, ref: nil, **extra)
    Elements::Comment.new(text: text, author: author, visible: visible, ref: ref, **extra)
  end

  # Creates or returns an {Elements::CellError} object.
  #
  # @example
  #   err = Xlsxrb.cell_error("#VALUE!")
  #   err = Xlsxrb.cell_error(:value)
  #
  # @param code [String, Symbol, Elements::CellError] Error code or symbol.
  # @return [Elements::CellError]
  # @api public
  #: (String | Symbol | Elements::CellError code) -> Elements::CellError
  def self.cell_error(code)
    return code if code.is_a?(Elements::CellError)

    code_str = code.to_s
    error_map = {
      null: "#NULL!",
      div0: "#DIV/0!",
      value: "#VALUE!",
      ref: "#REF!",
      name: "#NAME?",
      num: "#NUM!",
      na: "#N/A",
      getting_data: "#GETTING_DATA"
    }
    resolved_code = error_map[code_str.to_sym] || code_str
    Elements::CellError.new(code: resolved_code)
  end

  # Formats a cell value according to an Excel format code string.
  #
  # @param value [Object, nil] Value to format.
  # @param format_code [String, Integer, nil] Excel format code string, or the number of a built-in format as in a style.
  # @param date1904 [Boolean] Whether the 1904 date system is active.
  # @return [String] Formatted string representation.
  # @api public
  #: (untyped value, ?(String | Integer)? format_code, ?date1904: bool) -> String
  def self.format_value(value, format_code = nil, date1904: false)
    NumberFormatter.format(value, format_code, date1904: date1904)
  end

  # Converts a Date to an Excel integer serial number (1900 or 1904 system).
  #
  # @example
  #   Xlsxrb.date_to_serial(Date.new(2026, 1, 1)) #=> 46023
  #
  # @param date [Date] Date instance (not Time or DateTime).
  # @param date1904 [Boolean] Whether to use the 1904 date system.
  # @return [Integer] Integer serial number.
  # @raise [ArgumentError] If +date+ is not a plain +Date+ or is outside the supported Excel range.
  # @api public
  #: (Date date, ?date1904: bool) -> Integer
  def self.date_to_serial(date, date1904: false)
    raise ArgumentError, "date_to_serial expects a Date, got #{date.class}; use Xlsxrb.time_to_serial for Time/DateTime" unless date.is_a?(Date) && !date.is_a?(DateTime)

    Ooxml::Utils.date_to_serial(date, date1904: date1904)
  end

  # Checks whether a number is a date serial within the range Excel supports.
  # A Date or Time is not a serial; convert it with {date_to_serial} or {time_to_serial} first.
  #
  # @example
  #   Xlsxrb.valid_serial?(46023) #=> true
  #   Xlsxrb.valid_serial?(-1)    #=> false
  #
  # @param serial [Object] Serial number candidate.
  # @param date1904 [Boolean] Whether to use the 1904 date system.
  # @return [Boolean]
  # @api public
  #: (untyped serial, ?date1904: bool) -> bool
  def self.valid_serial?(serial, date1904: false)
    Ooxml::Utils.valid_excel_date?(serial, date1904: date1904)
  end

  # Checks whether a number is a date serial within the range Excel supports.
  #
  # @deprecated Use {Xlsxrb.valid_serial?} instead. Removed in 0.4.0.
  # @param serial [Object] Serial number candidate.
  # @param date1904 [Boolean] Whether to use the 1904 date system.
  # @return [Boolean]
  # @api public
  #: (untyped serial, ?date1904: bool) -> bool
  def self.valid_excel_date?(serial, date1904: false)
    Deprecation.warn("Xlsxrb.valid_excel_date? is deprecated and will be removed in 0.4.0; use Xlsxrb.valid_serial? instead.")
    valid_serial?(serial, date1904: date1904)
  end

  # Converts an Excel serial number to a Date.
  #
  # @example
  #   Xlsxrb.serial_to_date(46023) #=> #<Date: 2026-01-01>
  #
  # @param serial [Numeric] Excel serial number.
  # @param date1904 [Boolean] Whether to use the 1904 date system.
  # @return [Date]
  # @raise [ArgumentError] If +serial+ is not a real number or is outside the supported Excel range.
  # @api public
  #: (Numeric serial, ?date1904: bool) -> Date
  def self.serial_to_date(serial, date1904: false)
    raise ArgumentError, "serial_to_date expects a real number, got #{serial.class}" unless serial.is_a?(Numeric) && serial.real?

    Ooxml::Utils.serial_to_date(serial, date1904: date1904)
  end

  # Converts a Time or DateTime (or Time-like object) to a fractional Excel serial number.
  #
  # @example
  #   Xlsxrb.time_to_serial(Time.utc(2026, 1, 1, 12, 0, 0)) #=> 46023.5
  #
  # @param time [Time, DateTime] Time, DateTime, or Time-like instance (not plain Date).
  # @param date1904 [Boolean] Whether to use the 1904 date system.
  # @return [Float] Fractional serial number.
  # @raise [ArgumentError] If +time+ is a plain +Date+ or not a Time/DateTime, or is outside the supported Excel range.
  # @api public
  #: (Time | Ooxml::Utils::_DateTime time, ?date1904: bool) -> Float
  def self.time_to_serial(time, date1904: false)
    t = if time.is_a?(DateTime) || time.instance_of?(Time)
          time
        elsif time.is_a?(Time)
          Ooxml::WorksheetWriter::TimeLike.to_time(time)
        elsif time.is_a?(Date)
          raise ArgumentError, "time_to_serial expects a Time or DateTime, got Date; use Xlsxrb.date_to_serial for Date"
        else
          raise ArgumentError, "time_to_serial expects a Time or DateTime, got #{time.class}"
        end

    Ooxml::Utils.datetime_to_serial(t, date1904: date1904)
  end

  # Converts an Excel serial number to a Time (UTC).
  #
  # @example
  #   Xlsxrb.serial_to_time(46023.5) #=> 2026-01-01 12:00:00 UTC
  #
  # @param serial [Numeric] Excel serial number.
  # @param date1904 [Boolean] Whether to use the 1904 date system.
  # @return [Time]
  # @raise [ArgumentError] If +serial+ is not a real number, is not finite, or is outside the supported Excel range.
  # @api public
  #: (Numeric serial, ?date1904: bool) -> Time
  def self.serial_to_time(serial, date1904: false)
    raise ArgumentError, "serial_to_time expects a real number, got #{serial.class}" unless serial.is_a?(Numeric) && serial.real?

    Ooxml::Utils.serial_to_datetime(serial, date1904: date1904)
  end

  # Converts a cell reference (e.g. "A1", "BC100") to 0-based [row, col] coordinates.
  # The markers of an absolute reference are ignored: "$A$1" is the cell that "A1" is.
  # Coordinates outside a worksheet (rows 1 to 1,048,576, columns A to XFD) warn, and raise ArgumentError from 0.4.0.
  #
  # @example
  #   Xlsxrb.parse_ref("A1")    #=> [0, 0]
  #   Xlsxrb.parse_ref("BC100") #=> [99, 54]
  #   Xlsxrb.parse_ref("$A$1")  #=> [0, 0]
  #   Xlsxrb.parse_ref(:A1)     #=> [0, 0]
  #
  # @param ref [String, Symbol] Excel cell reference.
  # @return [Array(Integer, Integer)] 0-based [row, col] tuple.
  # @raise [ArgumentError] If +ref+ is not a valid cell reference.
  # @api public
  #: (String | Symbol ref) -> [Integer, Integer]
  def self.parse_ref(ref)
    result = Elements::Cell._parse_ref(DslHelpers.relative_reference(ref))
    raise ArgumentError, "invalid cell reference: #{ref.inspect}" unless result

    DslHelpers.warn_outside_worksheet("parse_ref", ref) unless Elements::Cell.valid_coordinates?(*result)
    result
  end

  # Converts 0-based [row, col] coordinates to an A1-style reference string.
  # Coordinates outside a worksheet (rows 1 to 1,048,576, columns A to XFD) warn, and raise ArgumentError from 0.4.0.
  #
  # @example
  #   Xlsxrb.cell_to_ref(0, 0)   #=> "A1"
  #   Xlsxrb.cell_to_ref(99, 54) #=> "BC100"
  #
  # @param row [Integer] 0-based row index.
  # @param column [Integer] 0-based column index.
  # @return [String] A1-style reference string.
  # @raise [ArgumentError] If +row+ is not an Integer or +column+ is not a non-negative Integer.
  # @api public
  #: (Integer row, Integer column) -> String
  def self.cell_to_ref(row, column)
    ref = coordinates_to_ref(row, column)
    DslHelpers.warn_outside_worksheet("cell_to_ref", ref) unless Elements::Cell.valid_coordinates?(row, column)
    ref
  end

  # Returns the A1-style reference of 0-based coordinates, which may lie outside a worksheet.
  #: (Integer row, Integer column) -> String
  def self.coordinates_to_ref(row, column)
    raise ArgumentError, "Row index must be an Integer, got #{row.inspect}" unless row.is_a?(Integer)

    "#{Elements::Cell._column_letter(column)}#{row + 1}"
  end
  private_class_method :coordinates_to_ref

  # Converts a column letter (e.g. "A", :AA) to a 0-based column index.
  # The marker of an absolute reference is ignored: "$A" is the column that "A" is.
  #
  # @example
  #   Xlsxrb.column_index("A")   #=> 0
  #   Xlsxrb.column_index(:AA)   #=> 26
  #   Xlsxrb.column_index("XFD") #=> 16383
  #   Xlsxrb.column_index("$A")  #=> 0
  #
  # @param col [String, Symbol, Integer] Column letters "A".."XFD", or an index in 0..16383, which is returned as given.
  # @return [Integer] 0-based column index.
  # @raise [ArgumentError] If +col+ is not column letters or an Integer, is a String of digits, or names a column beyond XFD.
  # @api public
  #: (String | Symbol | Integer col) -> Integer
  def self.column_index(col)
    raise ArgumentError, "Invalid column letter: #{col.inspect}; pass an Integer for a column index" if col.is_a?(String) && col.match?(/\A\d+\z/)

    idx = Elements::Cell._column_index(DslHelpers.relative_column(col))
    raise ArgumentError, "Column #{col.inspect} is beyond the last column, XFD (index 16383)" if idx >= 16_384

    idx
  end

  # Converts a 0-based column index to an Excel letter (0 -> "A", 25 -> "Z", 26 -> "AA").
  # An index beyond the last column, XFD (16383), warns, and raises ArgumentError from 0.4.0.
  #
  # @example
  #   Xlsxrb.column_letter(0)  #=> "A"
  #   Xlsxrb.column_letter(26) #=> "AA"
  #
  # @param index [Integer] 0-based column index.
  # @return [String] Excel column letter.
  # @raise [ArgumentError] If +index+ is not a non-negative Integer.
  # @api public
  #: (Integer index) -> String
  def self.column_letter(index)
    letter = Elements::Cell._column_letter(index)
    DslHelpers.warn_outside_worksheet("column_letter", letter) unless Elements::Cell.valid_coordinates?(0, index)
    letter
  end

  # Converts a cell range reference (e.g. "A1:C10", "A1") to 0-based [[top_row, left_col], [bottom_row, right_col]].
  # The markers of an absolute reference are ignored, as {parse_ref} ignores them.
  # Coordinates outside a worksheet (rows 1 to 1,048,576, columns A to XFD) warn, and raise ArgumentError from 0.4.0.
  #
  # @example
  #   Xlsxrb.parse_range("A1:C10")     #=> [[0, 0], [9, 2]]
  #   Xlsxrb.parse_range("$A$1:$C$10") #=> [[0, 0], [9, 2]]
  #
  # @param range_ref [String, Symbol] Excel cell or range reference.
  # @return [Array([Integer, Integer], [Integer, Integer])]
  # @raise [ArgumentError] If +range_ref+ is not a valid cell or range reference.
  # @api public
  #: (String | Symbol range_ref) -> [[Integer, Integer], [Integer, Integer]]
  def self.parse_range(range_ref)
    text = range_ref.to_s if range_ref.is_a?(String) || range_ref.is_a?(Symbol)
    raise ArgumentError, "invalid cell range: #{range_ref.inspect}" if text.nil? || text.empty?

    parts = text.split(":", 2)
    first = Elements::Cell._parse_ref(DslHelpers.relative_reference(parts[0]))
    raise ArgumentError, "invalid cell range: #{range_ref.inspect}" unless first

    second = parts[1] ? Elements::Cell._parse_ref(DslHelpers.relative_reference(parts[1])) : first
    raise ArgumentError, "invalid cell range: #{range_ref.inspect}" unless second

    inside = Elements::Cell.valid_coordinates?(*first) && Elements::Cell.valid_coordinates?(*second)
    DslHelpers.warn_outside_worksheet("parse_range", range_ref) unless inside
    top_row = [first[0], second[0]].min
    bottom_row = [first[0], second[0]].max
    left_col = [first[1], second[1]].min
    right_col = [first[1], second[1]].max
    [[top_row, left_col], [bottom_row, right_col]]
  end

  # Converts 0-based bounding coordinates to an A1-style range reference string.
  # Accepts either 4 flat integers (top_row, left_column, bottom_row, right_column)
  # or a nested pair ([[top_row, left_column], [bottom_row, right_column]]) as returned by parse_range.
  # Coordinates outside a worksheet (rows 1 to 1,048,576, columns A to XFD) warn, and raise ArgumentError from 0.4.0.
  #
  # @example 4 flat integers
  #   Xlsxrb.range_to_ref(0, 0, 9, 2) #=> "A1:C10"
  #
  # @example Nested pair from parse_range
  #   Xlsxrb.range_to_ref([[0, 0], [9, 2]]) #=> "A1:C10"
  #
  # @param top_row_or_bounds [Integer, Array] 0-based start row index or nested bounding coordinates.
  # @param left_column [Integer, nil] 0-based start column index.
  # @param bottom_row [Integer, nil] 0-based end row index.
  # @param right_column [Integer, nil] 0-based end column index.
  # @return [String] A1-style range reference string.
  # @raise [ArgumentError] If the bounds are not a pair of pairs, a row index is not an Integer,
  #   or a column index is not a non-negative Integer.
  # @api public
  #: (Integer | [[Integer, Integer], [Integer, Integer]] top_row_or_bounds, ?Integer? left_column, ?Integer? bottom_row, ?Integer? right_column) -> String
  def self.range_to_ref(top_row_or_bounds, left_column = nil, bottom_row = nil, right_column = nil)
    if top_row_or_bounds.is_a?(Array)
      first, second = top_row_or_bounds
      pair = first.is_a?(Array) && second.is_a?(Array)
      raise ArgumentError, "Invalid range bounds: #{top_row_or_bounds.inspect} (expected [[top_row, left_column], [bottom_row, right_column]])" unless pair

      top_row = first[0]
      left_col = first[1]
      bot_row = second[0]
      rgt_col = second[1]
    else
      top_row = top_row_or_bounds
      left_col = left_column || 0
      bot_row = bottom_row || top_row
      rgt_col = right_column || left_col
    end
    ref = coordinates_to_ref(top_row, left_col)
    ref = "#{ref}:#{coordinates_to_ref(bot_row, rgt_col)}" unless top_row == bot_row && left_col == rgt_col
    inside = Elements::Cell.valid_coordinates?(top_row, left_col) && Elements::Cell.valid_coordinates?(bot_row, rgt_col)
    DslHelpers.warn_outside_worksheet("range_to_ref", ref) unless inside
    ref
  end

  # Expands a formula by shifting relative references from a master cell to a target cell or by offset amounts,
  # as Excel reads a formula that cells share. References to whole columns and rows, such as A:A and 1:3, move
  # too. A reference that leaves the worksheet comes back in on the other side: the column after XFD is A.
  # Text, sheet names, and the columns of a table, such as Table1[A1], stay as they are.
  #
  # @example Shift formula down one row
  #   Xlsxrb.expand_formula("A2*2", row_delta: 1, column_delta: 0) #=> "A3*2"
  #   Xlsxrb.expand_formula("A2*2", from_ref: "B2", to_ref: "B3") #=> "A3*2"
  #
  # @example Shift formula with absolute references
  #   Xlsxrb.expand_formula("$A$1+A2", row_delta: 2, column_delta: 0) #=> "$A$1+A4"
  #
  # @param formula [String] Formula expression to expand.
  # @param from_ref [String, Symbol, nil] Master cell reference (e.g. "B2").
  # @param to_ref [String, Symbol, nil] Target cell reference (e.g. "B3").
  # @param row_delta [Integer, nil] Row shift amount (positive = down, negative = up).
  # @param column_delta [Integer, nil] Column shift amount (positive = right, negative = left).
  # @return [String] Expanded formula expression.
  # @raise [ArgumentError] If +formula+ is not a String, if +from_ref+/+to_ref+ are invalid, or if a delta is not an Integer.
  # @api public
  #: (String formula, ?from_ref: (String | Symbol)?, ?to_ref: (String | Symbol)?, ?row_delta: Integer?, ?column_delta: Integer?) -> String
  def self.expand_formula(formula, from_ref: nil, to_ref: nil, row_delta: nil, column_delta: nil)
    raise ArgumentError, "formula must be a String, got #{formula.class}" unless formula.is_a?(String)
    return formula if formula.empty?

    if !from_ref.nil? || !to_ref.nil?
      f_coords, t_coords = [from_ref, to_ref].map { |ref| Elements::Cell._parse_ref(DslHelpers.relative_reference(ref)) }
      raise ArgumentError, "invalid from_ref/to_ref: #{from_ref.inspect}, #{to_ref.inspect}" unless f_coords && t_coords

      rd = t_coords[0] - f_coords[0]
      cd = t_coords[1] - f_coords[1]
    else
      rd = row_delta || 0
      cd = column_delta || 0
      raise ArgumentError, "row_delta and column_delta must be Integers (got #{rd.inspect}, #{cd.inspect})" unless rd.is_a?(Integer) && cd.is_a?(Integer)
    end

    return formula if rd.zero? && cd.zero?

    Ooxml::FormulaTemplate.new(formula).shift(rd, cd)
  end

  # Sanitizes a worksheet name to ensure it conforms to Excel constraints within 31 characters.
  # Replaces forbidden characters (\ / ? * [ ] : and control characters),
  # replaces leading/trailing apostrophes, and replaces reserved 'History' with 'History_'.
  #
  # @example
  #   Xlsxrb.sanitize_sheet_name("Sales: 2026") #=> "Sales_ 2026"
  #   Xlsxrb.sanitize_sheet_name("'Report'")    #=> "_Report_"
  #
  # @param name [Object] Desired worksheet name.
  # @param replace_char [String] Replacement for invalid characters: one character (one UTF-16 code unit)
  #   that is not forbidden in a sheet name, not an apostrophe, and not whitespace; or "" to drop them.
  # @return [String] Excel-compliant worksheet name.
  # @raise [ArgumentError] if replace_char is anything else.
  # @api public
  #: (untyped name, ?replace_char: String) -> String
  def self.sanitize_sheet_name(name, replace_char: "_")
    DslHelpers.sanitize_sheet_name(name, replace_char: replace_char)
  end

  # Cuts text to what a cell holds: 32,767 characters counted in UTF-16 code units, as
  # Excel counts them, so a character outside the Basic Multilingual Plane, such as an emoji,
  # counts as two. A character is never split. Writing longer text raises ArgumentError
  # with +strict_excel_mode+ (the default); call this first to keep the start of the text
  # instead.
  #
  # Text of 32,767 bytes or fewer always fits, so it is returned as is after its byte size
  # is checked, without counting its characters. Longer text is returned as a new UTF-8
  # String, even if it fits.
  #
  # @example
  #   Xlsxrb.truncate_cell_text("x" * 40_000).length #=> 32767
  #   Xlsxrb.truncate_cell_text("😀" * 20_000).length #=> 16383
  #
  # @param text [String]
  # @return [String]
  # @api public
  #: (String text) -> String
  def self.truncate_cell_text(text)
    DslHelpers.truncate_cell_text(text)
  end

  # Reads an XLSX file (streaming and lazy-loaded by default) from a file path or an IO stream.
  # A String is always a file path; xlsx data held in memory is passed as a stream, as in +StringIO.new(data)+.
  #
  # Sheets and rows are streamed lazily with O(1) constant memory. Yields each {StreamSheet}
  # sequentially to the block, which is required: the archive is open only while the block runs,
  # and a sheet is not to be used after it. Call {StreamSheet#load} to convert a sheet to
  # an in-memory representation for coordinate random access (`sheet["A1"]`), or use {Xlsxrb.load}
  # for the whole workbook.
  #
  # @example Streaming read across sheets and rows (O(1) constant memory)
  #   Xlsxrb.read("large.xlsx") do |sheet|
  #     puts "Sheet: #{sheet.name}"
  #     sheet.each_row do |row|
  #       row.each_cell { |cell| puts "#{cell.ref}: #{cell.value}" }
  #     end
  #   end
  #
  # @param source [String, Pathname, IO, StringIO, Enumerable<String>] Path to the .xlsx file, readable IO-like stream, or chunk-yielding enumerable.
  # @param password [String, nil] Password for decrypting password-protected (ECMA-376 Standard/Agile) workbooks.
  # @param trim_empty_rows [Boolean] Deprecated and removed in 0.4.0; pass it to {StreamSheet#each_row}, {StreamSheet#each_cell}, or {StreamSheet#each_row_values}.
  # @param pad_empty_rows [Boolean] Deprecated and removed in 0.4.0; pass it to the same methods.
  # @param pad_empty_cells [Boolean] Deprecated and removed in 0.4.0; pass it to the same methods.
  # @param max_uncompressed_size [Integer, nil] Maximum allowed uncompressed size in bytes per entry (ZIP bomb defense).
  # @param max_total_uncompressed_size [Integer, nil] Maximum cumulative uncompressed size in bytes across the archive entries
  #   that are read, counting an entry again each time it is read. Defaults to 1 GiB; +nil+ turns the limit off.
  # @param max_cells [Integer, nil] Maximum total parsed cell count across all worksheets in the workbook.
  #   Defaults to +nil+, no limit, because rows are not kept while they are iterated.
  # @param type_cast [Boolean] Deprecated and removed in 0.4.0; call {Elements::Cell#typed_value}, or pass +type_cast: true+ to {StreamRow#values} or {StreamSheet#each_row_values}.
  # @yield [sheet]
  # @yieldparam sheet [StreamSheet] The streaming worksheet object.
  # @return [void]
  # @raise [ArgumentError] If no block is given, or if a String source holds xlsx data instead of a file path.
  # @raise [ZipBombError] If an uncompressed entry exceeds max_uncompressed_size, or the entries read exceed max_total_uncompressed_size.
  # @raise [ResourceLimitError] If max_cells is given and the cells read exceed it.
  # @raise [EncryptedFileError] If the file is encrypted and no password was supplied.
  # @raise [InvalidPasswordError] If the supplied password is incorrect.
  # @raise [ParseError] If the spreadsheet XML structure is invalid.
  # @api public
  #: (String | Pathname | IO | StringIO | _Readable | _Each[String] source, ?password: String?, ?trim_empty_rows: bool, ?pad_empty_rows: bool, ?pad_empty_cells: bool, ?max_uncompressed_size: Integer?, ?max_total_uncompressed_size: Integer?, ?max_cells: Integer?, ?type_cast: bool) { (StreamSheet) -> void } -> void
  def self.read(source, password: nil, trim_empty_rows: OMITTED_OPTION, pad_empty_rows: OMITTED_OPTION, pad_empty_cells: OMITTED_OPTION, max_uncompressed_size: nil, max_total_uncompressed_size: Ooxml::ZipReader::DEFAULT_MAX_TOTAL_UNCOMPRESSED_SIZE, max_cells: nil, type_cast: OMITTED_OPTION, &)
    # The archive is open only while the block runs (ADR 0016), so there is nothing to return without one.
    raise ArgumentError, "Xlsxrb.read requires a block; pass a block, or use Xlsxrb.load to get the whole workbook" unless block_given?

    max_uncompressed_size = entry_size_limit(max_uncompressed_size)
    validate_positive_limit!(max_total_uncompressed_size, "max_total_uncompressed_size")
    validate_positive_limit!(max_cells, "max_cells")
    prepared_source = prepare_source_io(source, password)
    trim_empty_rows, pad_empty_rows, pad_empty_cells = row_iteration_options("Xlsxrb.read", trim_empty_rows, pad_empty_rows, pad_empty_cells)
    warn_for_type_cast("Xlsxrb.read", type_cast)
    type_cast = false if type_cast.equal?(OMITTED_OPTION)
    zip_options = { max_total_uncompressed_size: max_total_uncompressed_size } #: Hash[Symbol, Integer?]
    zip_options[:max_uncompressed_size] = max_uncompressed_size if max_uncompressed_size
    zip_reader = Ooxml::ZipReader.open(prepared_source, **zip_options)
    cell_counter = max_cells ? [0] : nil

    begin
      workbook_path = resolve_workbook_entry(zip_reader)
      wb_dir = File.dirname(workbook_path)
      wb_rels_name = wb_dir == "." ? "_rels/#{File.basename(workbook_path)}.rels" : "#{wb_dir}/_rels/#{File.basename(workbook_path)}.rels"
      rels_xml = zip_reader.read_entry(wb_rels_name)
      rels, rel_types = parse_workbook_relationships(rels_xml)

      sst_entry = resolve_part_entry(zip_reader, rels, "sharedStrings", "sharedStrings.xml", wb_dir)
      shared_strings_xml = sst_entry ? zip_reader.read_entry(sst_entry) : nil
      shared_strings = shared_strings_xml ? Ooxml::SharedStringsParser.parse(shared_strings_xml) : []

      styles_entry = resolve_part_entry(zip_reader, rels, "styles", "styles.xml", wb_dir)
      styles_xml = styles_entry ? zip_reader.read_entry(styles_entry) : nil
      styles = styles_xml ? Ooxml::StylesParser.parse(styles_xml) : {}

      workbook_xml = zip_reader.read_entry(workbook_path)
      wb_parsed = Ooxml::WorkbookParser.parse_with_properties(workbook_xml)
      is_date1904 = wb_parsed[:date1904]

      worksheets, = find_worksheets(zip_reader, wb_parsed[:sheets], rels, rel_types, wb_dir)
      wb_parsed = number_worksheets(wb_parsed, worksheets)
      worksheets.each_with_index do |(sheet_info, sheet_path), current_sheet_idx|
        chunk_supplier = ->(&blk) { zip_reader.each_entry_chunk(sheet_path, &blk) }

        stream_sheet = StreamSheet.new(
          sheet_info[:name].freeze,
          chunk_supplier,
          shared_strings,
          styles,
          zip_reader: zip_reader,
          entry_name: sheet_path,
          state: sheet_info[:state] || :visible,
          date1904: is_date1904,
          trim_empty_rows: trim_empty_rows,
          pad_empty_rows: pad_empty_rows,
          pad_empty_cells: pad_empty_cells,
          defined_names: wb_parsed[:defined_names] || [],
          sheet_index: current_sheet_idx,
          type_cast: type_cast,
          max_cells: max_cells,
          cell_counter: cell_counter
        )
        yield stream_sheet
      end
      nil
    ensure
      zip_reader&.close
      prepared_source.close if prepared_source.is_a?(File) && !prepared_source.equal?(source)
    end
  end

  # Loads all sheets into memory, returning an {Elements::Workbook} where every
  # worksheet is a fully-parsed {Elements::Worksheet} supporting coordinate random access.
  # The underlying zip resources are closed immediately.
  # A String is always a file path; xlsx data held in memory is passed as a stream, as in +StringIO.new(data)+.
  #
  # The workbook does not hold every part of the file: macros, chart sheets,
  # data connections, slicers, controls and embedded objects, custom XML, and printer settings are
  # left out without a warning, and are not in a file that {Xlsxrb.write} makes from the workbook.
  # The theme, the settings of the workbook that have no attribute here, and the links that formulas have to
  # other workbooks are kept, in {Elements::Workbook#unmapped_data}.
  #
  # @example
  #   wb = Xlsxrb.load("report.xlsx")
  #   puts wb["Sheet1"]["A1"].value
  #
  # @param source [String, Pathname, IO, StringIO, Enumerable<String>] Path to the .xlsx file, readable IO-like stream, or chunk-yielding enumerable.
  # @param password [String, nil] Password for decrypting password-protected (ECMA-376 Standard/Agile) workbooks.
  # @param trim_empty_rows [Boolean] Deprecated and removed in 0.4.0; pass it to {Elements::Worksheet#each_row}, {Elements::Worksheet#each_cell}, or {Elements::Worksheet#each_row_values}.
  # @param pad_empty_rows [Boolean] Deprecated and removed in 0.4.0; pass it to the same methods.
  # @param pad_empty_cells [Boolean] Deprecated and removed in 0.4.0; pass it to the same methods.
  # @param max_uncompressed_size [Integer, nil] Maximum uncompressed file size threshold in bytes for zip bomb protection.
  # @param max_total_uncompressed_size [Integer, nil] Maximum cumulative uncompressed size in bytes across all archive entries,
  #   with the text that shared formulas get in their cells. Defaults to 1 GiB; +nil+ turns the limit off.
  # @param max_cells [Integer, nil] Maximum total parsed cell count across all worksheets in the workbook.
  #   A row without cells counts as one cell.
  #   Defaults to {DEFAULT_MAX_CELLS} (10,000,000); +nil+ turns the limit off.
  # @param type_cast [Boolean] Deprecated and removed in 0.4.0; call {Elements::Cell#typed_value}, or pass +type_cast: true+ to {Elements::Row#values} or {Elements::Worksheet#each_row_values}.
  # @return [Elements::Workbook] The fully loaded in-memory workbook.
  # @raise [ArgumentError] If a String source holds xlsx data instead of a file path.
  # @raise [ZipBombError] If an uncompressed entry exceeds max_uncompressed_size, or the entries together exceed max_total_uncompressed_size.
  # @raise [ResourceLimitError] If the workbook holds more cells than max_cells.
  # @api public
  #: (String | Pathname | IO | StringIO | _Readable | _Each[String] source, ?password: String?, ?trim_empty_rows: bool, ?pad_empty_rows: bool, ?pad_empty_cells: bool, ?max_uncompressed_size: Integer?, ?max_total_uncompressed_size: Integer?, ?max_cells: Integer?, ?type_cast: bool) -> Elements::Workbook
  def self.load(source, password: nil, trim_empty_rows: OMITTED_OPTION, pad_empty_rows: OMITTED_OPTION, pad_empty_cells: OMITTED_OPTION, max_uncompressed_size: nil, max_total_uncompressed_size: Ooxml::ZipReader::DEFAULT_MAX_TOTAL_UNCOMPRESSED_SIZE, max_cells: DEFAULT_MAX_CELLS, type_cast: OMITTED_OPTION)
    DslHelpers.warn_unused_block("Xlsxrb.load", "it returns the workbook, and Xlsxrb.read yields the sheets to a block") if block_given?
    max_uncompressed_size = entry_size_limit(max_uncompressed_size)
    validate_positive_limit!(max_total_uncompressed_size, "max_total_uncompressed_size")
    validate_positive_limit!(max_cells, "max_cells")
    trim_empty_rows, pad_empty_rows, pad_empty_cells = row_iteration_options("Xlsxrb.load", trim_empty_rows, pad_empty_rows, pad_empty_cells)
    warn_for_type_cast("Xlsxrb.load", type_cast)
    type_cast = false if type_cast.equal?(OMITTED_OPTION)
    prepared_source = prepare_source_io(source, password)
    zip_options = { max_total_uncompressed_size: max_total_uncompressed_size } #: Hash[Symbol, Integer?]
    zip_options[:max_uncompressed_size] = max_uncompressed_size if max_uncompressed_size
    zip_reader = Ooxml::ZipReader.open(prepared_source, **zip_options)
    cell_counter = max_cells ? [0] : nil

    begin
      workbook_path = resolve_workbook_entry(zip_reader)
      wb_dir = File.dirname(workbook_path)
      wb_rels_name = wb_dir == "." ? "_rels/#{File.basename(workbook_path)}.rels" : "#{wb_dir}/_rels/#{File.basename(workbook_path)}.rels"
      rels_xml = zip_reader.read_entry(wb_rels_name)
      wb_rels = rels_xml && !rels_xml.empty? ? Ooxml::RelationshipsParser.parse_all(rels_xml) : EMPTY_RELS
      rels = wb_rels[:targets]
      rel_types = wb_rels[:types]

      sst_entry = resolve_part_entry(zip_reader, rels, "sharedStrings", "sharedStrings.xml", wb_dir)
      shared_strings_xml = sst_entry ? zip_reader.read_entry(sst_entry) : nil
      shared_strings = shared_strings_xml ? Ooxml::SharedStringsParser.parse(shared_strings_xml) : []

      styles_entry = resolve_part_entry(zip_reader, rels, "styles", "styles.xml", wb_dir)
      styles_xml = styles_entry ? zip_reader.read_entry(styles_entry) : nil
      styles = styles_xml ? Ooxml::StylesParser.parse(styles_xml) : {}

      workbook_xml = zip_reader.read_entry(workbook_path)
      wb_parsed = Ooxml::WorkbookParser.parse_with_properties(workbook_xml)
      worksheets, non_worksheet_sheets = find_worksheets(zip_reader, wb_parsed[:sheets], rels, rel_types, wb_dir)
      wb_parsed = number_worksheets(wb_parsed, worksheets)
      is_date1904 = wb_parsed[:date1904]
      defined_names = wb_parsed[:defined_names]
      print_areas, print_titles = %w[_xlnm.Print_Area _xlnm.Print_Titles].map { |name| print_name_places(defined_names, name) }

      persons_loaded = false
      persons_map_cache = nil
      persons_resolver = lambda do
        unless persons_loaded
          persons_loaded = true
          persons_map_cache = resolve_persons_map(zip_reader: zip_reader, workbook_rels: wb_rels[:entries])
        end
        persons_map_cache
      end

      sheets = worksheets.each_with_index.map do |(sheet_info, sheet_path), current_sheet_idx|
        sheet_xml = zip_reader.read_entry(sheet_path)
        sheet_name = sheet_info[:name]
        pa = extract_sheet_print_area(print_areas, sheet_name, current_sheet_idx)
        pt = extract_sheet_print_titles(print_titles, sheet_name, current_sheet_idx)

        build_worksheet(
          sheet_name,
          sheet_xml,
          shared_strings,
          styles,
          state: sheet_info[:state] || :visible,
          zip_reader: zip_reader,
          entry_name: sheet_path,
          date1904: is_date1904,
          trim_empty_rows: trim_empty_rows,
          pad_empty_rows: pad_empty_rows,
          pad_empty_cells: pad_empty_cells,
          print_area: pa,
          print_titles: pt,
          persons_resolver: persons_resolver,
          type_cast: type_cast,
          max_cells: max_cells,
          cell_counter: cell_counter
        )
      end

      wb_unmapped = {}
      wb_unmapped[:non_worksheet_sheets] = non_worksheet_sheets unless non_worksheet_sheets.empty?
      external_links = read_external_links(zip_reader, rels, wb_parsed[:external_references], wb_dir)
      wb_unmapped[:external_links] = external_links unless external_links.empty?
      theme = read_theme(zip_reader, wb_rels[:entries], wb_dir)
      wb_unmapped[:theme] = theme if theme
      kept_attributes = wb_parsed[:kept_attributes].reject { |_, attributes| attributes.empty? }
      wb_unmapped[:workbook_attributes] = kept_attributes unless kept_attributes.empty?

      wb_props = {}
      # The date system is reported when the file states it, false as well as true.
      wb_props[:date1904] = is_date1904 if wb_parsed[:date1904_given]
      wb_props[:code_name] = wb_parsed[:code_name] if wb_parsed[:code_name]
      wb_props[:filter_privacy] = wb_parsed[:filter_privacy] unless wb_parsed[:filter_privacy].nil?
      wb_props[:default_theme_version] = wb_parsed[:default_theme_version] unless wb_parsed[:default_theme_version].nil?
      wb_props[:refresh_all_connections] = wb_parsed[:refresh_all_connections] unless wb_parsed[:refresh_all_connections].nil?
      wb_props[:update_links] = wb_parsed[:update_links] if wb_parsed[:update_links]

      wb_view = {}
      wb_view[:active_sheet_index] = wb_parsed[:active_tab] unless wb_parsed[:active_tab].nil?
      wb_view[:first_sheet_index] = wb_parsed[:first_sheet] unless wb_parsed[:first_sheet].nil?
      wb_view[:show_sheet_tabs] = wb_parsed[:show_sheet_tabs] unless wb_parsed[:show_sheet_tabs].nil?
      wb_view[:tab_ratio] = wb_parsed[:tab_ratio] unless wb_parsed[:tab_ratio].nil?

      calc_props = {}
      calc_props[:full_calc_on_load] = wb_parsed[:full_calc_on_load] unless wb_parsed[:full_calc_on_load].nil?

      wb_prot = wb_parsed[:workbook_protection]

      root_rels = zip_reader.read_entry("_rels/.rels")
      root_entries = root_rels ? Ooxml::RelationshipsParser.parse_entries(root_rels) : []
      core_props = read_properties(zip_reader, root_entries, "core", Ooxml::Reader::CorePropertiesListener.new)
      app_props = read_properties(zip_reader, root_entries, "extended", Ooxml::Reader::AppPropertiesListener.new)
      custom_props = read_properties(zip_reader, root_entries, "custom", Ooxml::Reader::CustomPropertiesListener.new)

      Elements::Workbook.new(
        sheets: sheets,
        shared_strings: shared_strings,
        styles: styles,
        unmapped_data: wb_unmapped,
        defined_names: defined_names,
        workbook_properties: wb_props,
        workbook_view: wb_view,
        calc_properties: calc_props,
        workbook_protection: wb_prot,
        core_properties: core_props,
        app_properties: app_props,
        custom_properties: custom_props
      )
    ensure
      zip_reader&.close
      prepared_source.close if prepared_source.is_a?(File) && !prepared_source.equal?(source)
    end
  end

  # Writes an XLSX file or IO stream (streaming or in-memory), or returns a binary string.
  #
  # @overload write(?target, password: nil, encryption_mode: nil, strict_excel_mode: true, &block)
  #   Streaming write: yields a {StreamWriter} context for high-speed, zero-allocation XLSX generation.
  #   If target is omitted, returns the generated XLSX as an in-memory binary String.
  #   @param target [String, Pathname, IO, StringIO, nil] Optional destination file path or writable IO object.
  #   @param password [String, nil] Optional password to encrypt the generated XLSX file.
  #   @param encryption_mode [Symbol, nil] Encryption scheme used with a password. Only `:agile` (AES-256, with an
  #     HMAC check that the file is unchanged) is supported, and it is the default when omitted. Passing
  #     `encryption_mode:` without `password:`, or passing `:standard`, non-`Symbol`, or unknown values, raises
  #     `ArgumentError`. See docs/adr/0013-write-agile-encryption-read-both.md.
  #   @param strict_excel_mode [Boolean] Whether to reject input over the limits of Excel, and to warn
  #     about other input that Excel does not open a file with, which version 0.4.0 rejects too.
  #   @yield [stream_writer]
  #   @yieldparam stream_writer [Xlsxrb::StreamWriter]
  #   @return [String, Integer] Binary data if target is omitted, or the size in bytes of the file written to target.
  #
  # @overload write(workbook, password: nil, encryption_mode: nil)
  #   In-memory write: exports the workbook to an in-memory binary String.
  #   Serializes the workbook as provided; build-only options (`strict_excel_mode:`, `default_font:`)
  #   raise `ArgumentError`. Validate manually constructed or edited workbooks beforehand via
  #   {Elements::Workbook#valid?} / {Elements::Workbook#errors}.
  #   Parts of a loaded file that the workbook does not hold, such as macros, are not written; see {Xlsxrb.load}.
  #   @param workbook [Elements::Workbook] The workbook to write.
  #   @param password [String, nil] Optional password to encrypt the binary string.
  #   @param encryption_mode [Symbol, nil] Encryption scheme used with a password. Only `:agile` (AES-256, with an
  #     HMAC check that the file is unchanged) is supported, and it is the default when omitted. Passing
  #     `encryption_mode:` without `password:`, or passing `:standard`, non-`Symbol`, or unknown values, raises
  #     `ArgumentError`. See docs/adr/0013-write-agile-encryption-read-both.md.
  #   @return [String] Binary data representing the XLSX file.
  #
  # @overload write(target, workbook, password: nil, encryption_mode: nil)
  #   In-memory write: writes the workbook to a file path or IO stream.
  #   Serializes the workbook as provided; build-only options (`strict_excel_mode:`, `default_font:`)
  #   raise `ArgumentError`. Validate manually constructed or edited workbooks beforehand via
  #   {Elements::Workbook#valid?} / {Elements::Workbook#errors}.
  #   Parts of a loaded file that the workbook does not hold, such as macros, are not written; see {Xlsxrb.load}.
  #   A path is replaced by a new file, so an object that has the old file open, such as a Tempfile, does not
  #   see what is written. Pass the object itself, or open the path again.
  #   @param target [String, Pathname, IO, StringIO] Destination file path or writable IO object.
  #   @param workbook [Elements::Workbook] The workbook to write.
  #   @param password [String, nil] Optional password to encrypt the output file.
  #   @param encryption_mode [Symbol, nil] Encryption scheme used with a password. Only `:agile` (AES-256, with an
  #     HMAC check that the file is unchanged) is supported, and it is the default when omitted. Passing
  #     `encryption_mode:` without `password:`, or passing `:standard`, non-`Symbol`, or unknown values, raises
  #     `ArgumentError`. See docs/adr/0013-write-agile-encryption-read-both.md.
  #   @return [Integer] The size in bytes of the file written to target, as `File.write` returns: the size of
  #     the encrypted file when a password is given.
  #
  # @example Streaming write to file
  #   Xlsxrb.write("output.xlsx") do |writer|
  #     writer.sheet("Sheet1") { |s| s.row(["Hello", "World"]) }
  #   end
  #
  # @example Streaming write to in-memory binary string (target omitted)
  #   binary_data = Xlsxrb.write do |writer|
  #     writer.sheet("Sheet1") { |s| s.row(["Hello", "World"]) }
  #   end
  #
  # @example The body of a web response, or another Enumerator
  #   Enumerator.new { |body| Xlsxrb.write(body, workbook) }
  #
  # @example The size of the file written to a target
  #   size = Xlsxrb.write("output.xlsx", workbook)
  #   size == File.size("output.xlsx") # => true
  #
  # @example Password-protected streaming write
  #   Xlsxrb.write("protected.xlsx", password: "SecretPassword123") do |writer|
  #     writer.sheet("Confidential") { |s| s.row(["Private Data", 100]) }
  #   end
  #
  # @example In-memory export to binary string (for Rails send_data & mailers)
  #   binary_data = Xlsxrb.write(workbook)
  #
  # @api public
  # @param shared_strings [Boolean] Whether to intern strings in a shared strings table (`xl/sharedStrings.xml`).
  #   With a block the memory it takes has a fixed limit, whatever the number of strings; large tables go to a
  #   temporary file unless the target is in memory or a password is given. When set to `false`, strings are
  #   emitted directly as inline strings (`<c t="inlineStr">`), which take longer to read.
  #   See docs/adr/0055-streamed-shared-strings-are-held-in-bounded-memory.md.
  # @param compression_level [Integer, nil] ZIP deflate compression level (0..9, or Zlib::DEFAULT_COMPRESSION
  #   for zlib's level 6). Defaults to {DEFAULT_COMPRESSION_LEVEL}. Higher levels write smaller files more slowly;
  #   level 0 stores entries without compression. See docs/adr/0009-default-zip-compression-level.md.
  #: (?password: String?, ?encryption_mode: Symbol?, ?strict_excel_mode: bool, ?default_font: (String | Hash[Symbol, untyped] | Elements::Font)?, ?shared_strings: bool, ?compression_level: Integer?) { (StreamWriter) -> void } -> String
  #: (String | Pathname | IO | StringIO | _Writable | Enumerator::Yielder target, ?password: String?, ?encryption_mode: Symbol?, ?strict_excel_mode: bool, ?default_font: (String | Hash[Symbol, untyped] | Elements::Font)?, ?shared_strings: bool, ?compression_level: Integer?) { (StreamWriter) -> void } -> Integer
  #: (Elements::Workbook workbook, ?password: String?, ?encryption_mode: Symbol?, ?shared_strings: bool, ?compression_level: Integer?) -> String
  #: (String | Pathname | IO | StringIO | _Writable | Enumerator::Yielder target, Elements::Workbook workbook, ?password: String?, ?encryption_mode: Symbol?, ?shared_strings: bool, ?compression_level: Integer?) -> Integer
  def self.write(target_or_workbook = OMITTED_TARGET, workbook_or_nil = nil, password: nil, encryption_mode: nil, strict_excel_mode: OMITTED_OPTION, default_font: OMITTED_OPTION, shared_strings: true, compression_level: DEFAULT_COMPRESSION_LEVEL, &)
    raise ArgumentError, "password must be a non-empty String" if !password.nil? && !(password.is_a?(String) && !password.empty?)

    unless encryption_mode.nil?
      raise ArgumentError, "encryption_mode requires password:" if password.nil?
      raise ArgumentError, "unsupported encryption_mode: #{encryption_mode.inspect}; only :agile is supported" unless encryption_mode == :agile
    end

    if block_given?
      raise ArgumentError, "cannot pass both a workbook and a block to Xlsxrb.write" if !workbook_or_nil.nil? || target_or_workbook.is_a?(Elements::Workbook)

      strict = strict_excel_mode.equal?(OMITTED_OPTION) || strict_excel_mode
      font = default_font.equal?(OMITTED_OPTION) ? nil : default_font

      if target_or_workbook.equal?(OMITTED_TARGET)
        io = StringIO.new
        io.binmode
        write(io, password: password, encryption_mode: encryption_mode, strict_excel_mode: strict, default_font: font, shared_strings: shared_strings, compression_level: compression_level, &)
        return io.string.b
      end

      target = normalize_write_target(target_or_workbook)

      if password
        buf = StringIO.new
        buf.binmode
        stream_writer = StreamWriter.new(buf, strict_excel_mode: strict, default_font: font, shared_strings: shared_strings, compression_level: compression_level)
        begin
          yield stream_writer
          stream_writer.close
          plain_bytes = buf.string.b
          encrypted_bytes = Ooxml::Crypto.encrypt(plain_bytes, password, mode: write_encryption_mode(encryption_mode))
          if target.is_a?(String)
            with_atomic_file_target(target) { |tmp| File.binwrite(tmp, encrypted_bytes) }
          elsif target.respond_to?(:write)
            target.write(encrypted_bytes)
          end
          return encrypted_bytes.bytesize
        ensure
          stream_writer.cleanup!
        end
      elsif target.is_a?(String)
        return with_atomic_file_target(target) do |tmp|
          stream_writer = StreamWriter.new(tmp, strict_excel_mode: strict, default_font: font, shared_strings: shared_strings, compression_level: compression_level)
          begin
            yield stream_writer
            stream_writer.close
            stream_writer.__send__(:bytes_written)
          ensure
            stream_writer.cleanup!
          end
        end
      else
        stream_writer = StreamWriter.new(target, strict_excel_mode: strict, default_font: font, shared_strings: shared_strings, compression_level: compression_level)
        begin
          yield stream_writer
          stream_writer.close
          return stream_writer.__send__(:bytes_written)
        ensure
          stream_writer.cleanup!
        end
      end
    end

    unless strict_excel_mode.equal?(OMITTED_OPTION)
      msg = "strict_excel_mode: is only supported when building or streaming with a block; validate an Elements::Workbook with workbook.valid? / workbook.errors before calling Xlsxrb.write"
      raise ArgumentError, msg
    end
    raise ArgumentError, "default_font: is only supported when building or streaming with a block" unless default_font.equal?(OMITTED_OPTION)

    if workbook_or_nil.nil?
      raise ArgumentError, "workbook must be an Elements::Workbook" if target_or_workbook.equal?(OMITTED_TARGET)

      wb = target_or_workbook
      unless wb.is_a?(Elements::Workbook)
        raise ArgumentError, "Xlsxrb.write takes a workbook next to its target, or a block that writes one" if wb.is_a?(String) || wb.respond_to?(:write) || wb.respond_to?(:to_path)

        raise ArgumentError, "workbook must be an Elements::Workbook"
      end

      io = StringIO.new
      io.binmode
      write(io, wb, password: password, encryption_mode: encryption_mode, shared_strings: shared_strings, compression_level: compression_level)
      return io.string.b
    end

    target = normalize_write_target(target_or_workbook)
    workbook = workbook_or_nil
    raise ArgumentError, "workbook must be an Elements::Workbook" unless workbook.is_a?(Elements::Workbook)

    workbook = with_date_formats(workbook)
    DslHelpers.warn_flag("shared_strings", shared_strings)
    if shared_strings
      sst = []
      sst_index = {}

      if workbook.shared_strings && !workbook.shared_strings.empty?
        workbook.shared_strings.each do |val|
          if (val.is_a?(String) || val.is_a?(Elements::RichText)) && !sst_index.key?(val)
            sst << val
            sst_index[val] = sst.size - 1
          end
        end
      end
    else
      sst = nil
      sst_index = nil
    end

    # The text of the cells is added to the shared strings as the rows are written.
    sheet_data = workbook.sheets.map do |raw_ws|
      ws = raw_ws.respond_to?(:load) ? raw_ws.load : raw_ws
      columns = ws.columns.map do |col|
        # simplecov:disable
        # Edge case / untested delegation block
        style_idx = (col.respond_to?(:style_index) && col.style_index) || col.unmapped_data&.[](:style_index) || col.unmapped_data&.[](:style)
        min = col.unmapped_data&.[](:min) || (col.index + 1)
        end_idx = col.respond_to?(:end_index) ? col.end_index : nil
        max = col.unmapped_data&.[](:max) || ((end_idx || col.index) + 1)
        { index: col.index, width: col.width, hidden: col.hidden?, custom_width: col.custom_width?, best_fit: col.best_fit?, collapsed: col.collapsed?, outline_level: col.outline_level, style_index: style_idx, min: min, max: max }
        # simplecov:enable
      end
      sd = { name: ws.name, rows: ws.rows, columns: columns }
      sd[:charts] = ws.charts unless ws.charts.empty?
      sd[:conditional_formats] = ws.conditional_formats unless ws.conditional_formats.empty?
      sd[:data_validations] = ws.data_validations unless ws.data_validations.empty?

      sd[:state] = ws.state if ws.respond_to?(:state) && ws.state && ws.state != :visible
      sd[:comments] = ws.comments if ws.respond_to?(:comments) && !ws.comments.empty?
      if ws.respond_to?(:hyperlinks) && !ws.hyperlinks.empty?
        sd[:hyperlinks] = if ws.hyperlinks.is_a?(Hash)
                            ws.hyperlinks.map do |cell_ref, link|
                              entry = if link.is_a?(Hash)
                                        link.dup
                                      else
                                        (link.respond_to?(:to_h) ? link.to_h.dup : { url: link })
                                      end
                              entry[:ref] ||= cell_ref
                              entry
                            end
                          else
                            ws.hyperlinks
                          end
      end
      sd[:sparkline_groups] = ws.sparkline_groups if ws.respond_to?(:sparkline_groups) && !ws.sparkline_groups.empty?
      sd[:sheet_properties] = ws.sheet_properties if ws.respond_to?(:sheet_properties) && ws.sheet_properties && !ws.sheet_properties.empty?
      sd[:sheet_format] = ws.sheet_format if ws.respond_to?(:sheet_format) && ws.sheet_format && !ws.sheet_format.empty?
      sd[:protected_ranges] = ws.protected_ranges.map { |r| r.respond_to?(:to_h) ? r.to_h : r } if ws.respond_to?(:protected_ranges) && !ws.protected_ranges.empty?
      sd[:cell_watches] = ws.cell_watches.map { |w| w.respond_to?(:to_h) ? w.to_h : w } if ws.respond_to?(:cell_watches) && !ws.cell_watches.empty?
      sd[:ignored_errors] = ws.ignored_errors if ws.respond_to?(:ignored_errors) && !ws.ignored_errors.empty?
      sd[:phonetic_properties] = ws.phonetic_properties.respond_to?(:to_h) ? ws.phonetic_properties.to_h : ws.phonetic_properties if ws.respond_to?(:phonetic_properties) && ws.phonetic_properties
      sd[:sheet_calc_pr] = ws.sheet_calculation_properties.respond_to?(:to_h) ? ws.sheet_calculation_properties.to_h : ws.sheet_calculation_properties if ws.respond_to?(:sheet_calculation_properties) && ws.sheet_calculation_properties
      sd[:freeze_pane] = ws.freeze_pane.respond_to?(:to_h) ? ws.freeze_pane.to_h : ws.freeze_pane if ws.respond_to?(:freeze_pane) && ws.freeze_pane
      sd[:split_pane] = ws.split_pane.respond_to?(:to_h) ? ws.split_pane.to_h : ws.split_pane if ws.respond_to?(:split_pane) && ws.split_pane
      sd[:sheet_view] = ws.sheet_view.respond_to?(:to_h) ? ws.sheet_view.to_h : ws.sheet_view if ws.respond_to?(:sheet_view) && ws.sheet_view && !ws.sheet_view.empty?
      sd[:selection] = ws.selections.map(&:to_h) if ws.respond_to?(:selections) && !ws.selections.empty?
      sd[:selection] ||= ws.sheet_view[:selection] if ws.respond_to?(:sheet_view) && ws.sheet_view.is_a?(Hash) && ws.sheet_view[:selection]
      sd[:page_setup] = ws.page_setup.respond_to?(:to_h) ? ws.page_setup.to_h : ws.page_setup if ws.respond_to?(:page_setup) && ws.page_setup && !ws.page_setup.empty?
      sd[:page_margins] = ws.page_margins.respond_to?(:to_h) ? ws.page_margins.to_h : ws.page_margins if ws.respond_to?(:page_margins) && ws.page_margins && !ws.page_margins.empty?
      sd[:header_footer] = ws.header_footer.respond_to?(:to_h) ? ws.header_footer.to_h : ws.header_footer if ws.respond_to?(:header_footer) && ws.header_footer && !ws.header_footer.empty?
      sd[:print_options] = ws.print_options.respond_to?(:to_h) ? ws.print_options.to_h : ws.print_options if ws.respond_to?(:print_options) && ws.print_options && !ws.print_options.empty?
      sd[:sheet_protection] = ws.sheet_protection.respond_to?(:to_h) ? ws.sheet_protection.to_h : ws.sheet_protection if ws.respond_to?(:sheet_protection) && ws.sheet_protection && !ws.sheet_protection.empty?
      sd[:tables] = ws.tables.map { |t| t.respond_to?(:to_h) ? t.to_h : t } if ws.respond_to?(:tables) && ws.tables && !ws.tables.empty?
      sd[:merge_cells] = ws.merged_cells if ws.respond_to?(:merged_cells) && ws.merged_cells && !ws.merged_cells.empty?
      sd[:auto_filter] = ws.auto_filter if ws.respond_to?(:auto_filter) && ws.auto_filter
      sd[:filter_columns] = ws.filter_columns.transform_values { |fc| fc.respond_to?(:to_spec) ? fc.to_spec : fc } if ws.respond_to?(:filter_columns) && ws.filter_columns && !ws.filter_columns.empty?
      sd[:sort_state] = ws.sort_state.respond_to?(:to_h) ? ws.sort_state.to_h : ws.sort_state if ws.respond_to?(:sort_state) && ws.sort_state
      sd[:pivot_tables] = ws.pivot_tables.map { |pt| pt.respond_to?(:to_h) ? pt.to_h : pt } if ws.respond_to?(:pivot_tables) && ws.pivot_tables && !ws.pivot_tables.empty?
      sd[:shapes] = ws.shapes.map { |s| s.respond_to?(:to_h) ? s.to_h : s } if ws.respond_to?(:shapes) && ws.shapes && !ws.shapes.empty?
      sd[:threaded_comments] = ws.threaded_comments if ws.respond_to?(:threaded_comments) && ws.threaded_comments && !ws.threaded_comments.empty?
      sd[:header_footer_images] = ws.header_footer_images if ws.respond_to?(:header_footer_images) && ws.header_footer_images && !ws.header_footer_images.empty?
      if ws.respond_to?(:row_breaks) && ws.row_breaks && !ws.row_breaks.empty?
        sd[:row_breaks] = ws.row_breaks.map { |r| r.respond_to?(:to_h) ? r.to_h : r }
      end
      if ws.respond_to?(:column_breaks) && ws.column_breaks && !ws.column_breaks.empty?
        sd[:column_breaks] = ws.column_breaks.map { |c| c.respond_to?(:to_h) ? c.to_h : c }
      end
      what_if = ws.unmapped_data.slice(*WHAT_IF_LISTENERS.keys) if ws.respond_to?(:unmapped_data)
      sd[:what_if] = what_if if what_if&.any?
      sd[:background_image] = ws.background_image if ws.respond_to?(:background_image) && ws.background_image
      if ws.respond_to?(:images) && ws.images && !ws.images.empty?
        sd[:images] = ws.images.map do |img|
          if img.is_a?(Elements::Image)
            ext = img.filename ? File.extname(img.filename).delete_prefix(".").downcase : "png"
            opts = img.unmapped_data && !img.unmapped_data.empty? ? img.unmapped_data.dup : {}
            img_hash = img.to_h
            IMAGE_WRITE_OPTION_KEYS.each do |key|
              val = img_hash[key]
              opts[key] = val unless val.nil?
            end
            opts[:from_col_off] = img.from_column_offset if img.from_column_offset
            opts[:from_row_off] = img.from_row_offset if img.from_row_offset
            opts[:to_col_off] = img.to_column_offset if img.to_column_offset
            opts[:to_row_off] = img.to_row_offset if img.to_row_offset
            opts[:name] ||= img.name
            opts[:file_data] = img.data
            opts[:ext] = ext
            opts[:from_column] = img.from_column
            opts[:from_row] = img.from_row
            opts[:to_column] = img.to_column
            opts[:to_row] = img.to_row
            opts[:width_emu] ||= img.width_emu if img.width_emu
            opts[:height_emu] ||= img.height_emu if img.height_emu
            opts
          else
            img
          end
        end
      end
      sd
    end

    # Extract workbook-level metadata from first-class accessors (with top-level unmapped_data fallback for legacy manually built workbooks)
    wb_properties = (workbook.unmapped_data[:workbook_properties] || {}).merge(
      workbook.respond_to?(:workbook_properties) && workbook.workbook_properties ? workbook.workbook_properties.to_h : {}
    )
    wb_view = (workbook.unmapped_data[:workbook_view] || {}).merge(
      workbook.respond_to?(:workbook_view) && workbook.workbook_view ? workbook.workbook_view.to_h : {}
    )
    wb_calc = (workbook.unmapped_data[:calc_properties] || {}).merge(
      workbook.respond_to?(:calculation_properties) && workbook.calculation_properties ? workbook.calculation_properties.to_h : {}
    )
    wb_core = workbook.core_properties if workbook.respond_to?(:core_properties)
    wb_app = workbook.app_properties if workbook.respond_to?(:app_properties)
    wb_custom = workbook.custom_properties if workbook.respond_to?(:custom_properties)
    wb_prot = workbook.workbook_protection if workbook.respond_to?(:workbook_protection)
    raw_dns = workbook.respond_to?(:defined_names) && !workbook.defined_names.empty? ? workbook.defined_names : nil
    defined_names = if raw_dns
                      raw_dns.map { |dn| dn.is_a?(Elements::MetadataRecord) ? dn.to_h : dn.dup }
                    else
                      []
                    end

    # Auto-generate _xlnm.Print_Area and _xlnm.Print_Titles from worksheet definitions if not already present
    given = defined_names.to_set { |dn| [dn[:name], dn[:local_sheet_id] || dn[:local_sheet_name]] }
    workbook.sheets.each_with_index do |ws, idx|
      sheet_name = ws.name || "Sheet#{idx + 1}"
      defined_names << { name: "_xlnm.Print_Area", value: DslHelpers.print_area_formula(sheet_name, ws.print_area), local_sheet_id: idx } if ws.respond_to?(:print_area) && ws.print_area && !given.include?(["_xlnm.Print_Area", idx]) && !given.include?(["_xlnm.Print_Area", sheet_name])
      next unless ws.respond_to?(:print_titles) && ws.print_titles && !given.include?(["_xlnm.Print_Titles", idx]) && !given.include?(["_xlnm.Print_Titles", sheet_name])

      pt = ws.print_titles
      pt = pt.to_h if pt.is_a?(Elements::MetadataRecord)
      formula = DslHelpers.print_titles_formula(sheet_name, pt[:rows], pt[:columns])
      defined_names << { name: "_xlnm.Print_Titles", value: formula, local_sheet_id: idx } unless formula.empty?
    end
    defined_names = nil if defined_names.empty?
    external_links = workbook.unmapped_data[:external_links]
    theme = workbook.unmapped_data[:theme]
    workbook_attributes = workbook.unmapped_data[:workbook_attributes]

    if password
      buf = StringIO.new
      buf.binmode
      Ooxml::WorkbookWriter.write(
        buf,
        sheets: sheet_data,
        shared_strings: sst,
        shared_strings_index: sst_index,
        styles: workbook.styles,
        defined_names: defined_names,
        core_properties: wb_core,
        app_properties: wb_app,
        custom_properties: wb_custom,
        workbook_protection: wb_prot,
        workbook_properties: wb_properties,
        workbook_view: wb_view,
        calc_properties: wb_calc,
        external_links: external_links,
        theme: theme,
        workbook_attributes: workbook_attributes,
        compression_level: compression_level
      )
      encrypted_bytes = Ooxml::Crypto.encrypt(buf.string.b, password, mode: write_encryption_mode(encryption_mode))
      if target.is_a?(String)
        with_atomic_file_target(target) { |tmp| File.binwrite(tmp, encrypted_bytes) }
      elsif target.respond_to?(:write)
        target.write(encrypted_bytes)
      end
      encrypted_bytes.bytesize
    elsif target.is_a?(String)
      with_atomic_file_target(target) do |tmp|
        Ooxml::WorkbookWriter.write(
          tmp,
          sheets: sheet_data,
          shared_strings: sst,
          shared_strings_index: sst_index,
          styles: workbook.styles,
          defined_names: defined_names,
          core_properties: wb_core,
          app_properties: wb_app,
          custom_properties: wb_custom,
          workbook_protection: wb_prot,
          workbook_properties: wb_properties,
          workbook_view: wb_view,
          calc_properties: wb_calc,
          external_links: external_links,
          theme: theme,
          workbook_attributes: workbook_attributes,
          compression_level: compression_level
        )
      end
    else
      Ooxml::WorkbookWriter.write(
        target,
        sheets: sheet_data,
        shared_strings: sst,
        shared_strings_index: sst_index,
        styles: workbook.styles,
        defined_names: defined_names,
        core_properties: wb_core,
        app_properties: wb_app,
        custom_properties: wb_custom,
        workbook_protection: wb_prot,
        workbook_properties: wb_properties,
        workbook_view: wb_view,
        calc_properties: wb_calc,
        external_links: external_links,
        theme: theme,
        workbook_attributes: workbook_attributes,
        compression_level: compression_level
      )
    end
  end

  # Builds an in-memory {Elements::Workbook} using a declarative DSL.
  #
  # The built cells hold what cells loaded from the written file hold. A Date or a Time
  # is its serial number in the date system of the workbook, also as the cached value of
  # a formula, and a formula without a cached value has 0; Cell#typed_value and
  # values(type_cast: true) return the Date or the Time. Cell#number_format is the number
  # format of the cell's resolved style. A cell styled :default or :none has style index
  # 0, and a style index given in cell_styles is kept only in Cell#style_index.
  #
  # @example Build an in-memory workbook
  #   workbook = Xlsxrb.build do |builder|
  #     builder.sheet("Overview") do |sheet|
  #       sheet.row(["Title", "Date"])
  #       sheet.row(["Report", Date.today])
  #     end
  #   end
  #
  # @param strict_excel_mode [Boolean] Whether to reject input over the limits of Excel, and to warn
  #   about other input that Excel does not open a file with, which version 0.4.0 rejects too.
  # @param default_font [Hash, nil] Optional default font options.
  # @yield [builder]
  # @yieldparam builder [Xlsxrb::WorkbookBuilder]
  # @return [Elements::Workbook] The compiled in-memory workbook.
  # @raise [ArgumentError] If a Date or a Time has no serial number in the date system
  #   of the workbook.
  # @api public
  #: (?strict_excel_mode: bool, ?default_font: (String | Hash[Symbol, untyped] | Elements::Font)?) ?{ (WorkbookBuilder) -> void } -> Elements::Workbook
  def self.build(strict_excel_mode: true, default_font: nil)
    raise ArgumentError, "block is required" unless block_given?

    builder = WorkbookBuilder.new(strict_excel_mode: strict_excel_mode, default_font: default_font)
    yield builder
    builder.__send__(:finish)
  end

  class << self
    private

    # Returns +expression+ in UTF-8, or raises ArgumentError unless it is a String with something after an optional
    # leading "=". A cell that follows a shared formula has no expression of its own, so an
    # empty one is allowed there.
    #: (untyped expression, String context, allow_empty: bool) -> String
    def check_formula_expression!(expression, context, allow_empty:)
      raise ArgumentError, "#{context} expression must be a String (got #{expression.inspect})" unless expression.is_a?(String)

      expression = Ooxml::XmlBuilder.valid_text!(Ooxml::Utils.utf8_text(expression))
      return expression if allow_empty || !expression.delete_prefix("=").strip.empty?

      raise ArgumentError, "#{context} expression must not be empty (got #{expression.inspect})"
    end

    # Warns when a row iteration option was given to an entry point, where it is deprecated (ADR 0035),
    # and returns the three options as true or false.
    #: (String entry_point, *untyped options) -> Array[bool]
    def row_iteration_options(entry_point, *options)
      unless options.all? { |option| option.equal?(OMITTED_OPTION) }
        Deprecation.warn(
          "Passing trim_empty_rows:, pad_empty_rows:, or pad_empty_cells: to #{entry_point} is deprecated and will raise ArgumentError in 0.4.0; " \
          "pass them to each, each_row, each_cell, or each_row_values of a sheet.",
          uplevel: nil
        )
      end
      options.map { |option| !option.equal?(OMITTED_OPTION) && option ? true : false }
    end

    # Makes a run of Xlsxrb.rich_text, whose font options are those of DslHelpers.run_font_options.
    #: (String text, untyped font) -> Elements::RichTextRun
    def rich_text_run(text, font)
      if font.is_a?(Hash)
        font = DslHelpers.run_font_options(font)
        DslHelpers.check_option_types(:rich_text, font)
      end
      Elements::RichTextRun.new(text: text, font: font)
    end

    # Warns when type_cast: was given to an entry point, where it is deprecated (ADR 0036).
    #: (String entry_point, untyped option) -> void
    def warn_for_type_cast(entry_point, option)
      return if option.equal?(OMITTED_OPTION)

      Deprecation.warn(
        "Passing type_cast: to #{entry_point} is deprecated and will raise ArgumentError in 0.4.0; " \
        "call typed_value on a cell, or pass type_cast: true to values or each_row_values.",
        uplevel: nil
      )
    end

    # Returns the limit of the size of one entry, or nil for the default. false has been the default
    # as well; it warns, since it reads as no limit.
    #: (untyped limit) -> Integer?
    def entry_size_limit(limit)
      return validate_positive_limit!(limit, "max_uncompressed_size") unless false.equal?(limit)

      DslHelpers.warn_value("max_uncompressed_size", "a positive Integer", limit)
      nil
    end

    #: (untyped limit, String name) -> Integer?
    def validate_positive_limit!(limit, name)
      return nil if limit.nil?
      raise ArgumentError, "#{name} must be a positive Integer" unless limit.is_a?(Integer) && limit.positive?

      limit
    end

    # Gives the block variable of an Enumerator, such as the body of a web response, the method that a
    # workbook is written with. Each part is a String of its own, since the writer uses its buffer again.
    class YielderTarget # :nodoc:
      #: (Enumerator::Yielder yielder) -> void
      def initialize(yielder)
        @yielder = yielder
      end

      #: (String bytes) -> Integer
      def write(bytes)
        @yielder << bytes.dup
        bytes.bytesize
      end
    end
    private_constant :YielderTarget

    #: (untyped target) -> untyped
    def normalize_write_target(target)
      raise ArgumentError, "target is required" if target.nil?

      normalized = defined?(Pathname) && target.is_a?(Pathname) ? target.to_s : target
      return YielderTarget.new(normalized) if normalized.is_a?(Enumerator::Yielder)
      raise ArgumentError, "target must be a file path or writable IO" unless normalized.is_a?(String) || normalized.respond_to?(:write)

      normalized
    end

    #: (String path) -> String
    def resolve_symlink_target(path)
      current = path
      40.times do
        return current unless File.symlink?(current)

        link = File.readlink(current)
        current = File.expand_path(link, File.dirname(current))
      end
      raise Errno::ELOOP, path
    rescue NotImplementedError
      current || path
    end

    # Yields the path of a temporary file beside +path+, renames the file to +path+ when the block
    # returns, and returns what the block returned.
    #: [T] (String path) { (String) -> T } -> T
    def with_atomic_file_target(path)
      resolved = resolve_symlink_target(path)
      return yield resolved if File.exist?(resolved) && !File.file?(resolved)

      existing_mode = begin
        File.stat(resolved).mode & 0o7777
      rescue Errno::ENOENT, NotImplementedError
        nil
      end

      tmp_path = nil
      begin
        # The name of the file is not a part of this one, which would be longer than a name can be for a long one.
        File.open(File.join(File.dirname(resolved), ".xlsxrb-#{Process.pid}-#{SecureRandom.hex(6)}.tmp"), File::WRONLY | File::CREAT | File::EXCL | File::BINARY, 0o600) do |f|
          tmp_path = f.path
        end
      rescue Errno::EEXIST
        raise
      rescue SystemCallError => e
        # The message names the file that was asked for, and not the temporary one.
        raise e.class, path
      end
      result = yield tmp_path
      begin
        target_mode = existing_mode || (0o666 & ~File.umask)
        File.chmod(target_mode, tmp_path)
      rescue NotImplementedError, Errno::ENOSYS # Ruby Wasm has no chmod and raises ENOSYS.
        nil
      end
      File.rename(tmp_path, resolved)
      tmp_path = nil
      result
    ensure
      File.unlink(tmp_path) if tmp_path && File.exist?(tmp_path)
    end

    def resolve_workbook_entry(zip_reader)
      rels_xml = zip_reader.read_entry("_rels/.rels")
      if rels_xml
        entries = Ooxml::RelationshipsParser.parse_entries(rels_xml)
        doc_rel = entries.find { |e| OFFICE_DOC_REL_TYPES.include?(e[:type]) }
        if doc_rel
          clean = doc_rel[:target].delete_prefix("/")
          return clean if zip_reader.entry?(clean)
        end
      end
      return "xl/workbook.xml" if zip_reader.entry?("xl/workbook.xml")
      return "workbook.xml" if zip_reader.entry?("workbook.xml")

      # A ZIP archive without a workbook part, such as an OpenDocument spreadsheet (.ods) renamed to .xlsx.
      raise ParseError, "not an XLSX workbook: the ZIP archive has no workbook part (xl/workbook.xml)"
    end

    # The name that Excel gives the part of each kind of document properties.
    PROPERTY_PARTS = { "core" => "docProps/core.xml", "extended" => "docProps/app.xml", "custom" => "docProps/custom.xml" }.freeze
    private_constant :PROPERTY_PARTS

    # Returns the document properties of a kind. The relationships of the package name their part, which some
    # programs give another name than Excel does.
    #: (Ooxml::ZipReader zip_reader, Array[Hash[Symbol, untyped]] entries, String kind, untyped listener) -> untyped
    def read_properties(zip_reader, entries, kind, listener)
      # The type ends with "core-properties", or in a Strict file with "extendedProperties".
      # Excel reads the core properties from the part with the type of the packages, and a file may name another.
      named = entries.select { |entry| entry[:type].to_s.match?(%r{/#{kind}-?properties\z}i) }
      named = named.find { |entry| entry[:type].to_s.include?("/package/") } || named.first
      xml = [named && named[:target].to_s.delete_prefix("/"), PROPERTY_PARTS.fetch(kind)].compact.lazy.map { |name| zip_reader.read_entry(name) }.find { |text| text && !text.empty? }
      Ooxml::XmlParser.parse(xml, listener) if xml
      listener.properties
    end

    def parse_workbook_relationships(rels_xml)
      return [{}, {}] if rels_xml.nil? || rels_xml.empty?

      parsed = Ooxml::RelationshipsParser.parse_all(rels_xml)
      [parsed[:targets], parsed[:types]]
    end

    def non_worksheet_relationship?(rel_type, target_path)
      return true if rel_type && NON_WORKSHEET_REL_SUFFIXES.any? { |suffix| rel_type.end_with?(suffix) }

      if target_path
        clean_target = target_path.delete_prefix("/")
        return true if NON_WORKSHEET_TARGET_PREFIXES.any? { |prefix| clean_target.start_with?(prefix) }
      end

      false
    end

    # Returns the worksheets of a workbook, each with the path of its part and its position among all the
    # sheets of the file, and the sheets of other kinds, such as chart sheets.
    #: (Ooxml::ZipReader zip_reader, Array[Hash[Symbol, untyped]] sheets, Hash[String, String] rels, Hash[String, String] rel_types, String wb_dir) -> [Array[Array[untyped]], Array[Hash[Symbol, untyped]]]
    def find_worksheets(zip_reader, sheets, rels, rel_types, wb_dir)
      others, worksheets = sheets.each_with_index.partition { |sheet, _| non_worksheet_relationship?(rel_types[sheet[:r_id]], rels[sheet[:r_id]]) }
      named = worksheets.filter_map { |sheet, _| resolve_part_path(zip_reader, rels[sheet[:r_id]], wb_dir) }
      found = worksheets.each_with_index.map do |(sheet, position), index|
        target = rels[sheet[:r_id]]
        # A sheet that no relationship names has the part with its number, unless that is the part of another sheet.
        path = target ? resolve_part_path(zip_reader, target, wb_dir) : numbered_sheet_part(zip_reader, wb_dir, index)
        raise ParseError, "The file has no part for the sheet #{sheet[:name].inspect}" if path.nil? || (target.nil? && named.include?(path))

        [sheet, path, position]
      end
      [found, others.map { |sheet, _| sheet.merge(target: rels[sheet[:r_id]], type: rel_types[sheet[:r_id]]) }]
    end

    # Returns the properties of a workbook with the numbers of sheets that count the worksheets only. A file
    # counts its sheets of every kind, so a chart sheet moves the numbers of the worksheets after it. A name
    # that is local to a sheet that is not read is left out, and so is an active sheet that is not read or
    # is hidden, which Excel opens but {Xlsxrb.write} rejects.
    #: (Hash[Symbol, untyped] parsed, Array[Array[untyped]] worksheets) -> Hash[Symbol, untyped]
    def number_worksheets(parsed, worksheets)
      active = parsed[:active_tab]
      active = nil if parsed[:sheets].at(active || 0)&.fetch(:state, nil).then { |state| state && state != :visible }
      positions = worksheets.map(&:last)
      return parsed.merge(active_tab: active) if positions.size == parsed[:sheets].size

      names = parsed[:defined_names].filter_map do |name|
        position = name[:local_sheet_id]
        index = positions.index(position)
        next name if position.nil?

        name.merge(local_sheet_id: index) if index
      end
      first = parsed[:first_sheet]
      first = positions.count { |position| position < first }.clamp(0, [positions.size - 1, 0].max) if first
      parsed.merge(defined_names: names, active_tab: positions.index(active), first_sheet: first)
    end

    def resolve_part_path(zip_reader, target_path, wb_dir)
      return nil unless target_path

      clean = target_path.delete_prefix("/")
      candidates = [
        wb_dir == "." ? clean : "#{wb_dir}/#{clean}",
        clean,
        "xl/#{clean}"
      ]
      candidates.find { |c| zip_reader.entry?(c) }
    end

    # The namespaces of a Strict file in a part that is kept as it is, and the ones that a file of this library has.
    LINK_NAMESPACES = {
      "http://purl.oclc.org/ooxml/spreadsheetml/main" => "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "http://purl.oclc.org/ooxml/officeDocument/relationships" => "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "http://purl.oclc.org/ooxml/drawingml/main" => "http://schemas.openxmlformats.org/drawingml/2006/main"
    }.freeze
    STRICT_NAMESPACE = Regexp.union(LINK_NAMESPACES.keys)
    private_constant :LINK_NAMESPACES, :STRICT_NAMESPACE

    # Returns the links to other workbooks, in the order in which formulas number them (+[1]Sheet1!A1+):
    # the bytes of each part and its relationships. As a missing one would give the others another
    # number, there are none when a part is not in the file.
    #: (Ooxml::ZipReader zip_reader, Hash[String, String] rels, Array[String?] ids, String wb_dir) -> Array[Hash[Symbol, untyped]]
    def read_external_links(zip_reader, rels, ids, wb_dir)
      ids.map do |id|
        path = resolve_part_path(zip_reader, rels[id], wb_dir) or return []
        relationships = Ooxml::RelationshipsParser.parse_entries(zip_reader.read_entry("#{File.dirname(path)}/_rels/#{File.basename(path)}.rels"))
        {
          xml: zip_reader.read_entry(path).b.gsub(STRICT_NAMESPACE, LINK_NAMESPACES),
          relationships: relationships.map { |entry| { **entry, type: entry[:type].to_s.gsub(STRICT_NAMESPACE, LINK_NAMESPACES) } }
        }
      end
    end

    # Returns the theme of a workbook, which the numbers of its theme colors and the fonts of its theme refer to:
    # the bytes of the part, and the pictures it fills with, each with the id of its relationship. Returns nil for
    # a workbook without one.
    #: (Ooxml::ZipReader zip_reader, Array[Hash[Symbol, untyped]] entries, String wb_dir) -> Hash[Symbol, untyped]?
    def read_theme(zip_reader, entries, wb_dir)
      entry = entries.find { |item| item[:type].to_s.end_with?("/theme") } or return
      path = resolve_part_path(zip_reader, entry[:target], wb_dir) or return
      dir = File.dirname(path)
      images = Ooxml::RelationshipsParser.parse_entries(zip_reader.read_entry("#{dir}/_rels/#{File.basename(path)}.rels")).filter_map do |item|
        next unless item[:type].to_s.end_with?("/image")

        target = resolve_relative_path(dir, item[:target].to_s)
        extension = File.extname(target).delete_prefix(".").downcase
        { id: item[:id], extension: extension, data: zip_reader.read_entry(target).b } if extension.match?(/\A[a-z0-9]+\z/) && zip_reader.entry?(target)
      end
      { xml: zip_reader.read_entry(path).b.gsub(STRICT_NAMESPACE, LINK_NAMESPACES), images: images }
    end

    #: (Ooxml::ZipReader zip_reader, String wb_dir, Integer index) -> String?
    def numbered_sheet_part(zip_reader, wb_dir, index)
      fallbacks = [
        wb_dir == "." ? "worksheets/sheet#{index + 1}.xml" : "#{wb_dir}/worksheets/sheet#{index + 1}.xml",
        wb_dir == "." ? "sheet#{index + 1}.xml" : "#{wb_dir}/sheet#{index + 1}.xml",
        "xl/worksheets/sheet#{index + 1}.xml",
        "xl/sheet#{index + 1}.xml",
        "worksheets/sheet#{index + 1}.xml",
        "sheet#{index + 1}.xml"
      ]
      fallbacks.find { |f| zip_reader.entry?(f) }
    end

    def resolve_part_entry(zip_reader, rels, rel_type_sub, fallback_name, wb_dir)
      target = rels.find { |_id, t| t.include?(rel_type_sub) }&.last
      resolved = resolve_part_path(zip_reader, target, wb_dir)
      return resolved if resolved

      fallbacks = [
        wb_dir == "." ? fallback_name : "#{wb_dir}/#{fallback_name}",
        "xl/#{fallback_name}",
        fallback_name
      ]
      fallbacks.find { |f| zip_reader.entry?(f) }
    end

    # Returns +workbook+ with a style that shows a date for each Date or Time in a cell whose style has
    # no number format, as a built workbook has it. A file holds the serial number of a date, which only
    # the number format tells from another number.
    #: (Elements::Workbook workbook) -> Elements::Workbook
    def with_date_formats(workbook)
      plain = Hash.new { |styles, index| styles[index] = [nil, "General"].include?(workbook.styles.number_format(index)) }
      undated = ->(cell) { (Date === cell.value || Time === cell.value) && plain[cell.style_index || 0] } # rubocop:disable Style/CaseEquality
      return workbook unless workbook.sheets.any? { |sheet| sheet.rows.any? { |row| row.cells.any? { |cell| (value = cell.value) && !value.is_a?(String) && !value.is_a?(Numeric) && undated.call(cell) } } }

      codes = workbook.styles.number_formats.dup
      formats = workbook.styles.cell_formats.dup
      formats << Elements::CellFormat.new if formats.empty?
      dated = Hash.new do |styles, (index, code)|
        id = codes.key(code) || ([163, *codes.keys].max + 1)
        codes[id] = code
        formats << (formats.at(index) || formats.fetch(0)).with(num_fmt_id: id, apply_number_format: true)
        styles[[index, code]] = formats.size - 1
      end
      sheets = workbook.sheets.map do |sheet|
        rows = sheet.rows.map do |row|
          next row unless row.cells.any?(&undated)

          row.with(cells: row.cells.map do |cell|
            next cell unless undated.call(cell)

            code = Date === cell.value && !cell.value.is_a?(DateTime) ? DslHelpers::DATE_NUMBER_FORMAT : DslHelpers::TIME_NUMBER_FORMAT # rubocop:disable Style/CaseEquality
            cell.with(style_index: dated[[cell.style_index || 0, code]], number_format: code)
          end)
        end
        sheet.with(rows: rows)
      end
      workbook.with(sheets: sheets, styles: workbook.styles.with(num_fmts: codes, cell_xfs: formats))
    end

    #: (Elements::Formula? formula) -> Integer
    def expanded_formula_size(formula)
      formula && formula.type == :shared && formula.ref.nil? ? formula.expression.bytesize : 0
    end

    #: (String name, String? sheet_xml, Array[String | Elements::RichText] shared_strings, untyped styles, ?state: Symbol, ?zip_reader: Ooxml::ZipReader?, ?entry_name: String?, ?hyperlinks: Hash[String, untyped]?, ?comments: Array[Hash[Symbol, untyped]]?, ?images: Array[Elements::Image]?, ?date1904: bool, ?dimension: String?, ?trim_empty_rows: bool, ?pad_empty_rows: bool, ?pad_empty_cells: bool, ?merged_cells: Array[String]?, ?auto_filter: String?, ?tables: Array[Hash[Symbol, untyped]]?, ?shapes: Array[Hash[Symbol, untyped]]?, ?freeze_pane: Hash[Symbol, untyped]?, ?page_setup: Hash[Symbol, untyped]?, ?page_margins: Hash[Symbol, untyped]?, ?header_footer: Hash[Symbol, untyped]?, ?print_options: Hash[Symbol, untyped]?, ?sheet_protection: Hash[Symbol, untyped]?, ?sheet_view: Hash[Symbol, untyped]?, ?sheet_properties: Hash[Symbol, untyped]?, ?sheet_format: Hash[Symbol, untyped]?, ?row_breaks: Array[untyped]?, ?column_breaks: Array[untyped]?, ?protected_ranges: Array[Hash[Symbol, untyped]]?, ?cell_watches: Array[String]?, ?ignored_errors: Array[Hash[Symbol, untyped]]?, ?phonetic_properties: Hash[Symbol, untyped]?, ?selections: (Hash[Symbol, untyped] | Array[Hash[Symbol, untyped]])?, ?sheet_calc_properties: Hash[Symbol, untyped]?, ?background_image: Hash[Symbol, untyped]?, ?threaded_comments: Array[Hash[Symbol, untyped]]?, ?columns: Array[Elements::Column]?, ?pivot_tables: Array[Hash[Symbol, untyped]]?, ?split_pane: Hash[Symbol, untyped]?, ?filter_columns: Hash[Integer, Hash[Symbol, untyped]]?, ?sort_state: Hash[Symbol, untyped]?, ?header_footer_images: (Array[Elements::HeaderFooterImage] | Array[Hash[Symbol, untyped]])?, ?charts: (Array[Elements::Chart] | Array[Hash[Symbol, untyped]])?, ?sparkline_groups: (Array[Elements::SparklineGroup] | Array[Hash[Symbol, untyped]])?, ?print_area: String?, ?print_titles: (Elements::PrintTitles | Hash[Symbol, untyped])?, ?persons_resolver: untyped?, ?type_cast: bool, ?max_cells: Integer?, ?cell_counter: untyped) -> Elements::Worksheet
    def build_worksheet(name, sheet_xml, shared_strings, styles, state: :visible, zip_reader: nil, entry_name: nil, hyperlinks: nil, comments: nil, images: nil, date1904: false, dimension: nil, trim_empty_rows: false, pad_empty_rows: false, pad_empty_cells: false, merged_cells: nil, auto_filter: nil, tables: nil, shapes: nil, freeze_pane: nil, page_setup: nil, page_margins: nil, header_footer: nil, print_options: nil, sheet_protection: nil, sheet_view: nil, sheet_properties: nil, sheet_format: nil, row_breaks: nil, column_breaks: nil, protected_ranges: nil, cell_watches: nil, ignored_errors: nil, phonetic_properties: nil, selections: nil, sheet_calc_properties: nil, background_image: nil, threaded_comments: nil, columns: nil, pivot_tables: nil, split_pane: nil, filter_columns: nil, sort_state: nil, header_footer_images: nil, charts: nil, sparkline_groups: nil, print_area: nil, print_titles: nil, persons_resolver: nil, type_cast: false, max_cells: nil, cell_counter: nil)
      sheet_dimension = dimension || sheet_xml&.slice(/<(?:[a-zA-Z0-9_.-]+:)?dimension\b[^>]*\bref=["']([^"']+)["']/, 1)
      if sheet_xml.nil?
        return Elements::Worksheet.new(
          name: name, state: state, styles: styles, images: images || [], date1904: date1904,
          dimension: sheet_dimension, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells,
          columns: columns || [],
          charts: charts || [],
          sparkline_groups: sparkline_groups || [],
          print_area: print_area,
          print_titles: print_titles,
          merged_cells: merged_cells || [], auto_filter: auto_filter,
          tables: tables || [], shapes: shapes || [], freeze_pane: freeze_pane,
          split_pane: split_pane, pivot_tables: pivot_tables || [],
          filter_columns: filter_columns || {}, sort_state: sort_state,
          header_footer_images: header_footer_images || [],
          page_setup: page_setup || {}, page_margins: page_margins, header_footer: header_footer || {},
          print_options: print_options || {}, sheet_protection: sheet_protection, sheet_view: sheet_view || {},
          sheet_properties: sheet_properties || {}, sheet_format: sheet_format || {}, row_breaks: row_breaks || [], column_breaks: column_breaks || [],
          protected_ranges: protected_ranges || [], cell_watches: cell_watches || [], ignored_errors: ignored_errors || [],
          phonetic_properties: phonetic_properties, selections: selections, sheet_calc_properties: sheet_calc_properties,
          background_image: background_image,
          threaded_comments: threaded_comments || []
        )
      end

      metadata_xml = strip_sheet_data(sheet_xml)
      sheet_rels_loaded = false
      sheet_rels_data = EMPTY_RELS
      load_sheet_rels = lambda do
        unless sheet_rels_loaded
          sheet_rels_loaded = true
          sheet_rels_data = read_relationships(zip_reader, entry_name) if zip_reader && entry_name
        end
        sheet_rels_data
      end

      sheet_hyperlinks = hyperlinks || resolve_hyperlinks(metadata_xml, zip_reader: zip_reader, entry_name: entry_name, relationships_targets: -> { load_sheet_rels.call[:targets] })
      sheet_comments = comments || resolve_comments(zip_reader: zip_reader, entry_name: entry_name, relationships: load_sheet_rels.call[:entries])
      sheet_threaded_comments = threaded_comments || resolve_threaded_comments(
        zip_reader: zip_reader, entry_name: entry_name,
        relationships: load_sheet_rels.call[:entries], persons_resolver: persons_resolver
      )

      drawing_bundle = if images.nil? || shapes.nil? || charts.nil?
                         resolve_sheet_drawings(
                           zip_reader, entry_name, load_sheet_rels.call[:entries],
                           need_images: images.nil?, need_shapes: shapes.nil?, need_charts: charts.nil?
                         )
                       else
                         { images: [], shapes: [], charts: [] }
                       end
      sheet_images = images || drawing_bundle[:images]
      sheet_shapes = shapes || drawing_bundle[:shapes]
      sheet_charts = charts || drawing_bundle[:charts]

      # The text of a shared formula is in the file once and in the workbook once for each of its cells.
      shared_formulas = zip_reader && sheet_xml.to_s.include?("shared")
      raw_rows = if max_cells || shared_formulas
                   counter = cell_counter || [0]
                   rows_acc = []
                   Ooxml::WorksheetParser.each_row(sheet_xml, shared_strings: shared_strings, styles: styles, date1904: date1904) do |rr|
                     # A row takes memory without cells too.
                     counter[0] += [rr.cells.size, 1].max
                     raise Xlsxrb::ResourceLimitError, "Resource limit exceeded: cell count exceeds max_cells (#{max_cells})" if max_cells && counter[0] > max_cells

                     zip_reader.count_expanded(rr.cells.sum { |cell| expanded_formula_size(cell.formula) }) if shared_formulas
                     rows_acc << rr
                   end
                   rows_acc
                 else
                   Ooxml::WorksheetParser.parse(sheet_xml, shared_strings: shared_strings, styles: styles, date1904: date1904)
                 end
      meta = parse_worksheet_metadata(
        metadata_xml,
        columns: columns,
        merged_cells: merged_cells,
        auto_filter: auto_filter,
        filter_columns: filter_columns,
        sort_state: sort_state,
        freeze_pane: freeze_pane,
        split_pane: split_pane,
        sheet_view: sheet_view,
        selections: selections,
        sheet_protection: sheet_protection,
        sheet_properties: sheet_properties,
        sheet_format: sheet_format,
        page_setup: page_setup,
        page_margins: page_margins,
        header_footer: header_footer,
        print_options: print_options,
        row_breaks: row_breaks,
        column_breaks: column_breaks,
        protected_ranges: protected_ranges,
        cell_watches: cell_watches,
        ignored_errors: ignored_errors,
        phonetic_properties: phonetic_properties,
        sheet_calc_properties: sheet_calc_properties,
        sparkline_groups: sparkline_groups
      )

      rows = build_rows_from_raw(raw_rows, sheet_hyperlinks, sheet_comments, sheet_threaded_comments, styles, date1904: date1904, type_cast: type_cast)
      sheet_tables = tables || resolve_tables(zip_reader: zip_reader, entry_name: entry_name, relationships: load_sheet_rels.call[:entries])
      sheet_pivot_tables = pivot_tables || resolve_pivot_tables(zip_reader: zip_reader, entry_name: entry_name, relationships: load_sheet_rels.call[:entries])
      sheet_hf_images = header_footer_images || if metadata_xml.include?("legacyDrawingHF")
                                                  resolve_header_footer_images(metadata_xml, zip_reader: zip_reader, entry_name: entry_name, relationships: load_sheet_rels.call[:entries])
                                                else
                                                  []
                                                end
      sheet_bg_image = background_image || (resolve_background_image(metadata_xml, zip_reader: zip_reader, entry_name: entry_name, relationships: load_sheet_rels.call[:entries]) if Ooxml::Utils.element?(metadata_xml, "picture"))

      Elements::Worksheet.new(
        name: name,
        rows: rows,
        columns: meta[:columns],
        charts: sheet_charts,
        sparkline_groups: meta[:sparkline_groups],
        print_area: print_area,
        print_titles: print_titles,
        conditional_formats: meta[:cfs],
        data_validations: meta[:dvs],
        state: state,
        hyperlinks: sheet_hyperlinks,
        comments: sheet_comments,
        images: sheet_images,
        styles: styles,
        date1904: date1904,
        dimension: sheet_dimension,
        trim_empty_rows: trim_empty_rows,
        pad_empty_rows: pad_empty_rows,
        pad_empty_cells: pad_empty_cells,
        merged_cells: meta[:merged_cells],
        auto_filter: meta[:auto_filter],
        unmapped_data: meta[:unmapped_data],
        tables: sheet_tables,
        pivot_tables: sheet_pivot_tables,
        shapes: sheet_shapes,
        freeze_pane: meta[:freeze_pane],
        split_pane: meta[:split_pane],
        filter_columns: meta[:filter_columns],
        sort_state: meta[:sort_state],
        header_footer_images: sheet_hf_images,
        page_setup: meta[:page_setup],
        page_margins: meta[:page_margins],
        header_footer: meta[:header_footer],
        print_options: meta[:print_options],
        sheet_protection: meta[:sheet_protection],
        sheet_view: meta[:sheet_view],
        sheet_properties: meta[:sheet_properties],
        sheet_format: meta[:sheet_format],
        row_breaks: meta[:row_breaks],
        column_breaks: meta[:column_breaks],
        protected_ranges: meta[:protected_ranges],
        cell_watches: meta[:cell_watches],
        ignored_errors: meta[:ignored_errors],
        phonetic_properties: meta[:phonetic_properties],
        selections: meta[:selections],
        sheet_calc_properties: meta[:sheet_calc_properties],
        background_image: sheet_bg_image,
        threaded_comments: sheet_threaded_comments
      )
    end

    #: (String xml_src) -> String
    def strip_sheet_data(xml_src)
      xml = xml_src.b
      pos = 0
      while (sd_term = xml.index("sheetData".b, pos))
        sd_start = xml.rindex("<".b, sd_term)
        unless sd_start
          pos = sd_term + 9
          next
        end

        prefix = xml.byteslice(sd_start + 1, sd_term - (sd_start + 1))
        delim = xml.getbyte(sd_term + 9)
        unless (prefix.empty? || prefix.match?(/\A[a-zA-Z0-9_.-]+:\z/)) && SHEET_DATA_DELIMS.include?(delim)
          pos = sd_term + 9
          next
        end

        sd_open_end = xml.index(">".b, sd_term + 9)
        return xml_src unless sd_open_end
        return xml_src if xml.getbyte(sd_open_end - 1) == 47 # already <sheetData/>

        sd_end_tag = "</#{prefix}sheetData>".b
        sd_end = xml.index(sd_end_tag, sd_open_end + 1)
        return xml_src unless sd_end

        nested = xml.index("<#{prefix}sheetData".b, sd_open_end + 1)
        return xml_src if nested && nested < sd_end

        before = xml.byteslice(0, sd_start)
        after_start = sd_end + sd_end_tag.bytesize
        after = xml.byteslice(after_start, xml.bytesize - after_start)
        out = String.new(encoding: Encoding::BINARY)
        out << before << "<" << prefix << "sheetData/>" << after
        return out.force_encoding(xml_src.encoding)
      end
      xml_src
    end

    #: (String metadata_xml, columns: Array[Elements::Column]?, merged_cells: Array[String]?, auto_filter: String?, filter_columns: Hash[Integer, Hash[Symbol, untyped]]?, sort_state: Hash[Symbol, untyped]?, freeze_pane: Hash[Symbol, untyped]?, split_pane: Hash[Symbol, untyped]?, sheet_view: Hash[Symbol, untyped]?, selections: untyped?, sheet_protection: Hash[Symbol, untyped]?, sheet_properties: Hash[Symbol, untyped]?, sheet_format: Hash[Symbol, untyped]?, page_setup: Hash[Symbol, untyped]?, page_margins: Hash[Symbol, untyped]?, header_footer: Hash[Symbol, untyped]?, print_options: Hash[Symbol, untyped]?, row_breaks: Array[untyped]?, column_breaks: Array[untyped]?, protected_ranges: Array[Hash[Symbol, untyped]]?, cell_watches: Array[String]?, ignored_errors: Array[Hash[Symbol, untyped]]?, phonetic_properties: Hash[Symbol, untyped]?, sheet_calc_properties: Hash[Symbol, untyped]?, sparkline_groups: untyped?) -> Hash[Symbol, untyped]
    def parse_worksheet_metadata(metadata_xml, columns:, merged_cells:, auto_filter:, filter_columns:, sort_state:, freeze_pane:, split_pane:, sheet_view:, selections:, sheet_protection:, sheet_properties:, sheet_format:, page_setup:, page_margins:, header_footer:, print_options:, row_breaks:, column_breaks:, protected_ranges:, cell_watches:, ignored_errors:, phonetic_properties:, sheet_calc_properties:, sparkline_groups:)
      listeners = []

      col_listener = if columns.nil? && Ooxml::Utils.element?(metadata_xml, "cols")
                       l = Ooxml::WorksheetParser::ColumnsListener.new
                       listeners << l
                       l
                     end
      cf_listener = if Ooxml::Utils.element?(metadata_xml, "conditionalFormatting")
                      l = Ooxml::Reader::ConditionalFormattingListener.new
                      listeners << l
                      l
                    end
      dv_listener = if Ooxml::Utils.element?(metadata_xml, "dataValidation")
                      l = Ooxml::Reader::DataValidationsListener.new
                      listeners << l
                      l
                    end
      merge_listener = if merged_cells.nil? && Ooxml::Utils.element?(metadata_xml, "mergeCell")
                         l = Ooxml::Reader::MergeCellsListener.new
                         listeners << l
                         l
                       end
      af_listener = if auto_filter.nil? && Ooxml::Utils.element?(metadata_xml, "autoFilter")
                      l = Ooxml::Reader::AutoFilterListener.new
                      listeners << l
                      l
                    end
      ss_listener = if sort_state.nil? && Ooxml::Utils.element?(metadata_xml, "sortState")
                      l = Ooxml::Reader::SortStateListener.new
                      listeners << l
                      l
                    end
      need_sv = freeze_pane.nil? || split_pane.nil? || sheet_view.nil? || selections.nil?
      sv_listener = if need_sv && Ooxml::Utils.element?(metadata_xml, "sheetView")
                      l = Ooxml::Reader::SheetViewListener.new
                      listeners << l
                      l
                    end
      prot_listener = if sheet_protection.nil? && Ooxml::Utils.element?(metadata_xml, "sheetProtection")
                        l = Ooxml::Reader::SheetProtectionListener.new
                        listeners << l
                        l
                      end
      need_pr = (sheet_properties.nil? && Ooxml::Utils.element?(metadata_xml, "sheetPr")) ||
                (sheet_calc_properties.nil? && Ooxml::Utils.element?(metadata_xml, "sheetCalcPr"))
      pr_listener = if need_pr
                      l = Ooxml::Reader::SheetPropertiesListener.new
                      listeners << l
                      l
                    end
      fmt_listener = if sheet_format.nil? && Ooxml::Utils.element?(metadata_xml, "sheetFormatPr")
                       l = Ooxml::Reader::SheetFormatListener.new
                       listeners << l
                       l
                     end
      need_print = page_setup.nil? || page_margins.nil? || header_footer.nil? || print_options.nil? || row_breaks.nil? || column_breaks.nil?
      pg_listener = if need_print && metadata_xml.match?(PRINT_PAGE_TAG_RE)
                      l = Ooxml::Reader::PrintPageListener.new
                      listeners << l
                      l
                    end
      pr_ranges_listener = if protected_ranges.nil? && Ooxml::Utils.element?(metadata_xml, "protectedRanges")
                             l = Ooxml::Reader::ProtectedRangesListener.new
                             listeners << l
                             l
                           end
      cw_listener = if cell_watches.nil? && Ooxml::Utils.element?(metadata_xml, "cellWatches")
                      l = Ooxml::Reader::CellWatchesListener.new
                      listeners << l
                      l
                    end
      ie_listener = if ignored_errors.nil? && Ooxml::Utils.element?(metadata_xml, "ignoredErrors")
                      l = Ooxml::Reader::IgnoredErrorsListener.new
                      listeners << l
                      l
                    end
      pp_listener = if phonetic_properties.nil? && Ooxml::Utils.element?(metadata_xml, "phoneticPr")
                      l = Ooxml::Reader::PhoneticPrListener.new
                      listeners << l
                      l
                    end
      sg_listener = if sparkline_groups.nil? && metadata_xml.include?("sparklineGroup")
                      l = Ooxml::Reader::SparklineGroupsListener.new
                      listeners << l
                      l
                    end

      what_if = WHAT_IF_LISTENERS.filter_map do |key, (element, listener)|
        [key, listener.new] if Ooxml::Utils.element?(metadata_xml, element)
      end
      listeners.concat(what_if.map(&:last))

      Ooxml::XmlParser.parse_listeners(metadata_xml, listeners)

      sheet_columns = columns || (col_listener ? col_listener.columns : []).map do |rc|
        # Columns from OOXML are 1-based min/max ranges; convert to 0-based
        start_idx = (rc[:min] || 1) - 1
        end_idx = rc[:max] ? rc[:max] - 1 : nil
        Elements::Column.new(
          index: start_idx,
          width: rc[:width],
          hidden: rc[:hidden] || false,
          custom_width: rc[:custom_width] || false,
          best_fit: rc[:best_fit] || false,
          collapsed: rc[:collapsed] || false,
          outline_level: rc[:outline_level],
          style_index: rc[:style_index],
          end_index: (end_idx && end_idx != start_idx ? end_idx : nil),
          unmapped_data: Elements::EMPTY_HASH
        )
      end

      sheet_view_data = if !need_sv
                          { view: sheet_view, pane: freeze_pane || split_pane, selections: selections }
                        elsif sv_listener
                          { view: sv_listener.view, pane: sv_listener.pane, selections: sv_listener.selections }
                        else
                          { view: {}, pane: nil, selections: [] }
                        end

      resolved_sparklines = sparkline_groups || (sg_listener ? sg_listener.groups : []).map do |grp|
        grp.is_a?(Elements::SparklineGroup) ? grp : Elements::SparklineGroup.new(**grp)
      end

      {
        unmapped_data: Elements.frozen_value(what_if.to_h { |key, listener| [key, listener.result] }.compact),
        columns: sheet_columns,
        cfs: cf_listener ? cf_listener.rules : [],
        dvs: dv_listener ? dv_listener.validations : [],
        merged_cells: merged_cells || (merge_listener ? merge_listener.ranges : []),
        auto_filter: auto_filter.nil? ? af_listener&.ref : auto_filter,
        filter_columns: filter_columns || af_listener&.filter_columns || {},
        sort_state: sort_state || ss_listener&.sort_state,
        freeze_pane: freeze_pane || (sheet_view_data[:pane] if sheet_view_data[:pane] && sheet_view_data[:pane][:state] != :split),
        split_pane: split_pane || (sheet_view_data[:pane] if sheet_view_data[:pane] && sheet_view_data[:pane][:state] == :split),
        sheet_view: sheet_view || sheet_view_data[:view] || {},
        selections: selections || sheet_view_data[:selections],
        sheet_protection: sheet_protection || prot_listener&.protection,
        sheet_properties: sheet_properties || pr_listener&.properties || {},
        sheet_format: sheet_format || fmt_listener&.properties || {},
        page_setup: page_setup || pg_listener&.page_setup || {},
        page_margins: page_margins || pg_listener&.page_margins,
        header_footer: header_footer || pg_listener&.header_footer || {},
        print_options: print_options || pg_listener&.print_options || {},
        row_breaks: row_breaks || pg_listener&.row_breaks || [],
        column_breaks: column_breaks || pg_listener&.column_breaks || [],
        protected_ranges: protected_ranges || (pr_ranges_listener ? pr_ranges_listener.ranges : []),
        cell_watches: cell_watches || (cw_listener ? cw_listener.watches : []),
        ignored_errors: ignored_errors || (ie_listener ? ie_listener.errors : []),
        phonetic_properties: phonetic_properties || pp_listener&.phonetic_pr,
        sheet_calc_properties: sheet_calc_properties || pr_listener&.sheet_calc_properties,
        sparkline_groups: resolved_sparklines
      }
    end

    #: (Ooxml::ZipReader zip_reader, String entry_name) -> Hash[Symbol, untyped]
    def read_relationships(zip_reader, entry_name)
      rels_path = entry_name.sub(%r{([^/]+)$}, '_rels/\1.rels')
      rels_xml = zip_reader.read_entry(rels_path)
      return EMPTY_RELS if rels_xml.nil? || rels_xml.empty?

      Ooxml::RelationshipsParser.parse_all(rels_xml)
    end

    #: (String? sheet_xml, ?zip_reader: Ooxml::ZipReader?, ?entry_name: String?, ?rels_xml: String?, ?relationships_targets: untyped?) -> Hash[String, Hash[Symbol, untyped]]
    def resolve_hyperlinks(sheet_xml, zip_reader: nil, entry_name: nil, rels_xml: nil, relationships_targets: nil)
      return {} if sheet_xml.nil? || !sheet_xml.include?("hyperlink")

      links = Ooxml::WorksheetParser.parse_hyperlinks(sheet_xml)
      return {} if links.empty?

      rid_to_url = {}
      if rels_xml && !rels_xml.empty?
        rid_to_url = Ooxml::RelationshipsParser.parse(rels_xml)
      elsif relationships_targets && links.any? { |link| link[:rid] }
        rid_to_url = relationships_targets.respond_to?(:call) ? relationships_targets.call : relationships_targets
      elsif zip_reader && entry_name
        rid_to_url = read_relationships(zip_reader, entry_name)[:targets]
      end

      result = {}
      links.each do |link|
        entry = {}
        if link[:rid]
          url = rid_to_url[link[:rid]]
          entry[:url] = url if url
        end
        entry[:display] = link[:display] if link[:display]
        entry[:tooltip] = link[:tooltip] if link[:tooltip]
        entry[:location] = link[:location] if link[:location]
        next if entry.empty?

        result[link[:ref]] = Elements::Hyperlink.new(
          url: entry[:url],
          location: entry[:location],
          tooltip: entry[:tooltip],
          display: entry[:display],
          ref: link[:ref]
        )
      end
      result
    end

    #: (String base_dir, String target) -> String
    def resolve_relative_path(base_dir, target)
      if target.start_with?("/")
        target.delete_prefix("/")
      elsif target.start_with?("..")
        parts = base_dir.split("/") + target.split("/")
        resolved = []
        parts.each { |p| p == ".." ? resolved.pop : resolved << p }
        resolved.join("/")
      else
        "#{base_dir}/#{target}"
      end
    end

    #: (?zip_reader: Ooxml::ZipReader?, ?entry_name: String?, ?relationships: Array[Hash[Symbol, untyped]]?) -> Array[Hash[Symbol, untyped]]
    def resolve_comments(zip_reader: nil, entry_name: nil, relationships: nil)
      return [] unless zip_reader && entry_name

      rels = relationships || read_relationships(zip_reader, entry_name)[:entries]
      rel = rels.find { |r| r[:type]&.end_with?("/comments") }
      return [] unless rel

      base_dir = File.dirname(entry_name)
      comments_path = resolve_relative_path(base_dir, rel[:target])

      xml = zip_reader.read_entry(comments_path)
      return [] if xml.nil? || xml.empty?

      c_parser = Ooxml::XmlParser.sax2_parser(xml)
      c_listener = Ooxml::Reader::CommentsListener.new
      c_parser.listen(c_listener)
      c_parser.parse
      comments = without_thread_comments(c_listener.comments, zip_reader, rels, base_dir)
      notes = vml_notes(zip_reader, rels, base_dir)
      unless notes.empty?
        comments.each do |c|
          note = notes[c[:ref].to_s.upcase]
          next unless note

          c[:visible] = true if note[:visible]
          if (anc = note[:anchor])
            c[:from_column], c[:from_column_offset], c[:from_row], c[:from_row_offset],
              c[:to_column], c[:to_column_offset], c[:to_row], c[:to_row_offset] = anc
          end
        end
      end
      # Elements::Comment has no attributes for these. Excel writes a shapeId to every comment.
      comments.map { |comment| comment.except(:shape_id, :guid, :comment_pr) }
    end

    # Returns the comments without the ones that stand for a thread, which the writer adds to a thread:
    # Worksheet#threaded_comments has these threads.
    #: (Array[Hash[Symbol, untyped]] comments, Ooxml::ZipReader zip_reader, Array[Hash[Symbol, untyped]] relationships, String base_dir) -> Array[Hash[Symbol, untyped]]
    def without_thread_comments(comments, zip_reader, relationships, base_dir)
      return comments unless comments.any? { |comment| comment[:author].to_s.start_with?("tc=") }

      rel = relationships.find { |entry| entry[:type]&.end_with?("/threadedComment") }
      threads = rel && zip_reader.read_entry(resolve_relative_path(base_dir, rel[:target]))
      ids = threads.to_s.scan(/\sid="([^"]*)"/).to_h { |(id)| ["tc=#{id}".upcase, true] }
      comments.reject { |comment| ids[comment[:author].to_s.upcase] }
    end

    # Reads the comment notes of the sheet's legacy VML drawing, keyed by cell reference:
    # whether each is shown permanently (<x:Visible/>) and its <x:Anchor> box position.
    #: (Ooxml::ZipReader zip_reader, Array[Hash[Symbol, untyped]] relationships, String base_dir) -> Hash[String, Hash[Symbol, untyped]]
    def vml_notes(zip_reader, relationships, base_dir)
      rel = relationships.find { |r| r[:type]&.end_with?("/vmlDrawing") }
      vml = rel && zip_reader.read_entry(resolve_relative_path(base_dir, rel[:target]))
      return {} if vml.nil?

      vml.split("</v:shape>").each_with_object({}) do |shape, notes|
        next unless shape.include?('ObjectType="Note"')

        row = shape[%r{<x:Row>\s*(\d+)\s*</x:Row>}, 1]
        col = shape[%r{<x:Column>\s*(\d+)\s*</x:Column>}, 1]
        next unless row && col

        anchor = shape[%r{<x:Anchor>([\d,\s]+)</x:Anchor>}, 1]&.split(",")&.map(&:to_i)
        # The writer's default box reads back as no anchor, as it was built.
        anchor = nil if anchor&.size != 8 || anchor == Elements::Comment.default_anchor(col.to_i, row.to_i)
        notes["#{Elements::Cell._column_letter(col.to_i)}#{row.to_i + 1}"] = {
          visible: shape.include?("<x:Visible"),
          anchor: anchor
        }
      end
    end

    #: (?zip_reader: Ooxml::ZipReader?, ?entry_name: String?, ?relationships: Array[Hash[Symbol, untyped]]?, ?persons_resolver: untyped?) -> Array[Hash[Symbol, untyped]]
    def resolve_threaded_comments(zip_reader: nil, entry_name: nil, relationships: nil, persons_resolver: nil)
      return [] unless zip_reader && entry_name

      rels = relationships || read_relationships(zip_reader, entry_name)[:entries]
      rel = rels.find { |r| r[:type]&.end_with?("/threadedComment") }
      return [] unless rel

      base_dir = File.dirname(entry_name)
      tc_path = resolve_relative_path(base_dir, rel[:target])

      xml = zip_reader.read_entry(tc_path)
      return [] if xml.nil? || xml.empty?

      tc_parser = Ooxml::XmlParser.sax2_parser(xml)
      tc_listener = Ooxml::Reader::ThreadedCommentsListener.new
      tc_parser.listen(tc_listener)
      tc_parser.parse

      persons_map = persons_resolver ? persons_resolver.call : resolve_persons_map(zip_reader: zip_reader)
      tc_listener.threaded_comments.map do |tc|
        person = persons_map[tc[:person_id]]
        if person
          tc[:author] = person[:display_name] if person[:display_name] && !tc[:author]
          tc[:author_id] = person[:user_id] if person[:user_id]
          tc[:provider_id] = person[:provider_id] if person[:provider_id]
        end
        tc
      end
    end

    #: (?zip_reader: Ooxml::ZipReader?, ?workbook_rels: Array[Hash[Symbol, untyped]]?) -> Hash[String, Hash[Symbol, String]]
    def resolve_persons_map(zip_reader: nil, workbook_rels: nil)
      return {} unless zip_reader

      xml = zip_reader.read_entry("xl/persons/person.xml")
      if xml.nil? || xml.empty?
        wb_entries = workbook_rels
        if wb_entries.nil?
          wb_rels_xml = zip_reader.read_entry("xl/_rels/workbook.xml.rels")
          wb_entries = wb_rels_xml && !wb_rels_xml.empty? ? Ooxml::RelationshipsParser.parse_all(wb_rels_xml)[:entries] : []
        end
        p_rel = wb_entries.find { |r| r[:type]&.end_with?("/person") }
        if p_rel
          p_path = resolve_relative_path("xl", p_rel[:target])
          xml = zip_reader.read_entry(p_path)
        end
      end
      return {} if xml.nil? || xml.empty?

      p_parser = Ooxml::XmlParser.sax2_parser(xml)
      p_listener = Ooxml::Reader::PersonListListener.new
      p_parser.listen(p_listener)
      p_parser.parse
      p_listener.persons.to_h { |p| [p[:id], p] }
    end

    #: (Ooxml::ZipReader? zip_reader, String? entry_name, Array[Hash[Symbol, untyped]] relationships, need_images: bool, need_shapes: bool, need_charts: bool) -> Hash[Symbol, untyped]
    def resolve_sheet_drawings(zip_reader, entry_name, relationships, need_images:, need_shapes:, need_charts:)
      empty = { images: [], shapes: [], charts: [] }
      return empty unless zip_reader && entry_name

      drawing_rel = relationships.find { |r| r[:type]&.end_with?("/drawing") }
      return empty unless drawing_rel

      base_dir = File.dirname(entry_name)
      drawing_path = resolve_relative_path(base_dir, drawing_rel[:target])
      drawing_xml = zip_reader.read_entry(drawing_path)
      return empty if drawing_xml.nil? || drawing_xml.empty?

      # Which version of an object is read depends on the objects of every kind.
      versions = drawing_xml.include?("AlternateContent")
      img_listener = Ooxml::Reader::DrawingImagesListener.new if need_images || versions
      shape_listener = Ooxml::Reader::DrawingShapesListener.new if need_shapes || versions
      chart_listener = Ooxml::Reader::DrawingChartsListener.new if need_charts || versions
      if versions
        Ooxml::XmlParser.parse(drawing_xml, Ooxml::Reader::DrawingListener.new(images: img_listener, charts: chart_listener, shapes: shape_listener))
      else
        Ooxml::XmlParser.parse_listeners(drawing_xml, [img_listener, shape_listener, chart_listener].compact)
      end
      img_listener = nil unless need_images
      shape_listener = nil unless need_shapes
      chart_listener = nil unless need_charts

      need_drawing_rels = (img_listener && !img_listener.images.empty?) || (chart_listener && !chart_listener.charts.empty?)
      drawing_rels = need_drawing_rels ? read_relationships(zip_reader, drawing_path)[:targets] : {}
      drawing_dir = File.dirname(drawing_path)

      {
        images: img_listener ? build_image_elements(zip_reader, drawing_dir, drawing_rels, img_listener.images) : [],
        shapes: shape_listener ? shape_listener.shapes.map { |s| normalize_drawing_anchor_keys(s) } : [],
        charts: chart_listener ? build_chart_elements(zip_reader, drawing_dir, drawing_rels, chart_listener.charts) : []
      }
    end

    #: (Hash[Symbol, untyped] raw) -> Hash[Symbol, untyped]
    def normalize_drawing_anchor_keys(raw)
      h = raw.dup
      from_col = h.delete(:from_col)
      to_col = h.delete(:to_col)
      from_col_off = h.delete(:from_colOff)
      from_col_off = h.delete(:from_col_off) if h.key?(:from_col_off) && from_col_off.nil?
      h.delete(:from_col_off)
      from_row_off = h.delete(:from_rowOff)
      from_row_off = h.delete(:from_row_off) if h.key?(:from_row_off) && from_row_off.nil?
      h.delete(:from_row_off)
      to_col_off = h.delete(:to_colOff)
      to_col_off = h.delete(:to_col_off) if h.key?(:to_col_off) && to_col_off.nil?
      h.delete(:to_col_off)
      to_row_off = h.delete(:to_rowOff)
      to_row_off = h.delete(:to_row_off) if h.key?(:to_row_off) && to_row_off.nil?
      h.delete(:to_row_off)
      h[:from_column] ||= from_col unless from_col.nil?
      h[:to_column] ||= to_col unless to_col.nil?
      h[:from_column_offset] ||= from_col_off unless from_col_off.nil?
      h[:from_row_offset] ||= from_row_off unless from_row_off.nil?
      h[:to_column_offset] ||= to_col_off unless to_col_off.nil?
      h[:to_row_offset] ||= to_row_off unless to_row_off.nil?
      h
    end

    #: (?zip_reader: Ooxml::ZipReader?, ?entry_name: String?) -> Array[Elements::Image]
    def resolve_images(zip_reader: nil, entry_name: nil)
      return [] unless zip_reader && entry_name

      resolve_sheet_drawings(
        zip_reader, entry_name, read_relationships(zip_reader, entry_name)[:entries],
        need_images: true, need_shapes: false, need_charts: false
      )[:images]
    end

    #: (Ooxml::ZipReader zip_reader, String drawing_dir, Hash[String, String] drawing_rels, Array[Hash[Symbol, untyped]] raw_images) -> Array[Elements::Image]
    def build_image_elements(zip_reader, drawing_dir, drawing_rels, raw_images)
      raw_images.map do |raw_img|
        rid = raw_img[:embed_rid]
        media_target = drawing_rels[rid]
        img_data = nil
        filename = nil
        if media_target
          media_path = resolve_relative_path(drawing_dir, media_target)
          filename = File.basename(media_path)
          img_data = zip_reader.read_shared_entry(media_path)
        end

        from_col = raw_img[:from_column] || raw_img[:from_col] || 0
        from_row = raw_img[:from_row] || 0
        to_col = raw_img[:to_column] || raw_img[:to_col]
        to_row = raw_img[:to_row]
        cx = raw_img[:cx]
        cy = raw_img[:cy]
        name = raw_img[:name]

        remaining = raw_img.except(*KNOWN_RAW_IMAGE_KEYS)
        # A picture that is linked to its file, or to an address, names it with or without a copy of the picture.
        link = drawing_rels[raw_img[:link_rid]]
        remaining[:link] = link if link
        Elements::Image.new(
          filename: filename || "image.png",
          name: name,
          data: img_data,
          from_column: from_col,
          from_row: from_row,
          to_column: to_col,
          to_row: to_row,
          width_emu: cx,
          height_emu: cy,
          from_column_offset: raw_img[:from_col_off] || raw_img[:from_colOff],
          from_row_offset: raw_img[:from_row_off] || raw_img[:from_rowOff],
          to_column_offset: raw_img[:to_col_off] || raw_img[:to_colOff],
          to_row_offset: raw_img[:to_row_off] || raw_img[:to_rowOff],
          description: raw_img[:description],
          title: raw_img[:title],
          hidden: raw_img[:hidden],
          macro: raw_img[:macro],
          no_change_aspect: raw_img[:no_change_aspect],
          no_crop: raw_img[:no_crop],
          line_color: raw_img[:line_color],
          line_width: raw_img[:line_width],
          rotation: raw_img[:rotation],
          src_rect: raw_img[:src_rect],
          alpha_mod_fix: raw_img[:alpha_mod_fix],
          # An anchor with two cells and no editAs moves and sizes with them. An image without edit_as is
          # written as one that only moves, which is what the builders give an image.
          edit_as: raw_img[:edit_as] || (:two_cell if to_col && to_row),
          locks_with_sheet: raw_img[:locks_with_sheet],
          prints_with_sheet: raw_img[:prints_with_sheet],
          published: raw_img[:published],
          unmapped_data: remaining.empty? ? Elements::EMPTY_HASH : remaining
        )
      end
    end

    #: (String? sheet_xml, ?zip_reader: Ooxml::ZipReader?, ?entry_name: String?, ?relationships: Array[Hash[Symbol, untyped]]?) -> Hash[Symbol, untyped]?
    def resolve_background_image(sheet_xml, zip_reader: nil, entry_name: nil, relationships: nil)
      return nil unless sheet_xml && zip_reader && entry_name
      return nil unless Ooxml::Utils.element?(sheet_xml, "picture")

      m = sheet_xml.match(/<(?:[a-zA-Z0-9_.-]+:)?picture\b[^>]*\br:id=["']([^"']+)["']/)
      return nil unless m

      picture_rid = m[1]
      rels = relationships || read_relationships(zip_reader, entry_name)[:entries]
      pic_rel = rels.find { |r| r[:id] == picture_rid }
      return nil unless pic_rel

      base_dir = File.dirname(entry_name)
      target_path = resolve_relative_path(base_dir, pic_rel[:target])
      data = zip_reader.read_entry(target_path)
      return nil unless data

      ext = File.extname(target_path).delete_prefix(".").downcase
      mime = Elements::Image::MIME_TYPES.fetch(ext, "application/octet-stream")

      {
        path: target_path,
        extension: ext,
        data: data.b,
        content_type: mime
      }.freeze
    end

    #: (?zip_reader: Ooxml::ZipReader?, ?entry_name: String?, ?relationships: Array[Hash[Symbol, untyped]]?) -> Array[Hash[Symbol, untyped]]
    def resolve_tables(zip_reader: nil, entry_name: nil, relationships: nil)
      return [] unless zip_reader && entry_name

      rels = relationships || read_relationships(zip_reader, entry_name)[:entries]
      table_rels = rels.select { |r| r[:type]&.end_with?("/table") }
      return [] if table_rels.empty?

      base_dir = File.dirname(entry_name)
      table_rels.filter_map do |rel|
        tbl_path = resolve_relative_path(base_dir, rel[:target])
        tbl_xml = zip_reader.read_entry(tbl_path)
        next if tbl_xml.nil? || tbl_xml.empty?

        t_parser = Ooxml::XmlParser.sax2_parser(tbl_xml)
        t_listener = Ooxml::Reader::TableListener.new
        filter_listener = Ooxml::Reader::AutoFilterListener.new
        sort_listener = Ooxml::Reader::SortStateListener.new
        [t_listener, filter_listener, sort_listener].each { |listener| t_parser.listen(listener) }
        t_parser.parse
        table = t_listener.table or next
        {
          **table.transform_keys { |key| key.name.sub(/_dxf_id\z/, "_differential_format_id").to_sym },
          filter_columns: filter_listener.filter_columns, sort_state: sort_listener.sort_state
        }
      end
    end

    #: (?zip_reader: Ooxml::ZipReader?, ?entry_name: String?) -> Array[Hash[Symbol, untyped]]
    def resolve_shapes(zip_reader: nil, entry_name: nil)
      return [] unless zip_reader && entry_name

      resolve_sheet_drawings(
        zip_reader, entry_name, read_relationships(zip_reader, entry_name)[:entries],
        need_images: false, need_shapes: true, need_charts: false
      )[:shapes]
    end

    #: (?zip_reader: Ooxml::ZipReader?, ?entry_name: String?, ?relationships: Array[Hash[Symbol, untyped]]?) -> Array[Hash[Symbol, untyped]]
    def resolve_pivot_tables(zip_reader: nil, entry_name: nil, relationships: nil)
      return [] unless zip_reader && entry_name

      rels = relationships || read_relationships(zip_reader, entry_name)[:entries]
      pivot_rels = rels.select { |r| r[:type]&.end_with?("/pivotTable") }
      return [] if pivot_rels.empty?

      base_dir = File.dirname(entry_name)
      pivot_rels.filter_map do |rel|
        pt_path = resolve_relative_path(base_dir, rel[:target])
        pt_xml = zip_reader.read_entry(pt_path)
        next if pt_xml.nil? || pt_xml.empty?

        p_parser = Ooxml::XmlParser.sax2_parser(pt_xml)
        p_listener = Ooxml::Reader::PivotTableListener.new
        p_parser.listen(p_listener)
        p_parser.parse
        pt = p_listener.pivot_table
        next unless pt

        pt_rels_path = pt_path.sub(%r{([^/]+)$}, '_rels/\1.rels')
        pt_rels_xml = zip_reader.read_entry(pt_rels_path)
        if pt_rels_xml && !pt_rels_xml.empty?
          c_parser = Ooxml::XmlParser.sax2_parser(pt_rels_xml)
          c_listener = Ooxml::Reader::RelsListener.new
          c_parser.listen(c_listener)
          c_parser.parse
          cache_rel = c_listener.relationships.find { |r| r[:type]&.end_with?("/pivotCacheDefinition") }
          if cache_rel
            c_path = resolve_relative_path(File.dirname(pt_path), cache_rel[:target])
            c_xml = zip_reader.read_entry(c_path)
            if c_xml && !c_xml.empty?
              cd_parser = Ooxml::XmlParser.sax2_parser(c_xml)
              cd_listener = Ooxml::Reader::PivotCacheDefinitionListener.new
              cd_parser.listen(cd_listener)
              cd_parser.parse
              cache_info = cd_listener.cache_definition
              if cache_info
                cd_rels_path = c_path.sub(%r{([^/]+)$}, '_rels/\1.rels')
                cd_rels_xml = zip_reader.read_entry(cd_rels_path)
                if cd_rels_xml && !cd_rels_xml.empty?
                  rec_parser = Ooxml::XmlParser.sax2_parser(cd_rels_xml)
                  rec_rels_listener = Ooxml::Reader::RelsListener.new
                  rec_parser.listen(rec_rels_listener)
                  rec_parser.parse
                  rec_rel = rec_rels_listener.relationships.find { |r| r[:type]&.end_with?("/pivotCacheRecords") }
                  if rec_rel
                    rec_path = resolve_relative_path(File.dirname(c_path), rec_rel[:target])
                    rec_xml = zip_reader.read_entry(rec_path)
                    if rec_xml && !rec_xml.empty?
                      r_parser = Ooxml::XmlParser.sax2_parser(rec_xml)
                      r_listener = Ooxml::Reader::PivotCacheRecordsListener.new
                      r_parser.listen(r_listener)
                      r_parser.parse
                      cache_info[:records] = r_listener.records unless r_listener.records.empty?
                    end
                  end
                end
                pt[:cache] = cache_info
              end
            end
          end
        end
        pt
      end
    end

    #: (?zip_reader: Ooxml::ZipReader?, ?entry_name: String?) -> Array[Elements::Chart]
    def resolve_charts(zip_reader: nil, entry_name: nil)
      return [] unless zip_reader && entry_name

      resolve_sheet_drawings(
        zip_reader, entry_name, read_relationships(zip_reader, entry_name)[:entries],
        need_images: false, need_shapes: false, need_charts: true
      )[:charts]
    end

    #: (Ooxml::ZipReader zip_reader, String drawing_dir, Hash[String, String] drawing_rels, Array[Hash[Symbol, untyped]] raw_charts) -> Array[Elements::Chart]
    def build_chart_elements(zip_reader, drawing_dir, drawing_rels, raw_charts)
      raw_charts.map do |raw_chart|
        chart = raw_chart.dup
        target = drawing_rels[chart.delete(:rid)]
        if target
          chart_path = resolve_relative_path(drawing_dir, target)
          chart_xml = zip_reader.read_entry(chart_path)
          if chart_xml && !chart_xml.empty?
            cp = Ooxml::XmlParser.sax2_parser(chart_xml)
            cl = Ooxml::Reader::ChartTypeListener.new
            cp.listen(cl)
            cp.parse
            chart[:chart_type] = cl.chart_type
            chart[:type] = cl.chart_type
            chart[:title] = cl.title
            chart[:title_overlay] = cl.title_overlay unless cl.title_overlay.nil?
            chart[:title_font] = cl.title_font if cl.title_font
            chart[:title_fill_color] = cl.title_fill_color if cl.title_fill_color
            chart[:title_no_fill] = cl.title_no_fill if cl.title_no_fill
            chart[:title_line_color] = cl.title_line_color if cl.title_line_color
            chart[:title_line_width] = cl.title_line_width if cl.title_line_width
            chart[:title_line_dash] = cl.title_line_dash if cl.title_line_dash
            chart[:title_no_line] = cl.title_no_line if cl.title_no_line
            chart[:series] = cl.series unless cl.series.empty?
            chart[:legend] = cl.legend || false
            chart[:legend][:font] = cl.legend_font if cl.legend && cl.legend_font
            chart[:data_labels] = cl.data_labels unless cl.data_labels.empty?
            chart[:cat_axis_title] = cl.cat_axis_title if cl.cat_axis_title
            chart[:val_axis_title] = cl.val_axis_title if cl.val_axis_title
            chart[:cat_axis_title_font] = cl.cat_axis_title_font if cl.cat_axis_title_font
            chart[:val_axis_title_font] = cl.val_axis_title_font if cl.val_axis_title_font
            chart[:cat_axis_title_fill] = cl.cat_axis_title_fill if cl.cat_axis_title_fill
            chart[:cat_axis_title_no_fill] = cl.cat_axis_title_no_fill if cl.cat_axis_title_no_fill
            chart[:cat_axis_title_line_color] = cl.cat_axis_title_line_color if cl.cat_axis_title_line_color
            chart[:cat_axis_title_line_width] = cl.cat_axis_title_line_width if cl.cat_axis_title_line_width
            chart[:cat_axis_title_line_dash] = cl.cat_axis_title_line_dash if cl.cat_axis_title_line_dash
            chart[:cat_axis_title_no_line] = cl.cat_axis_title_no_line if cl.cat_axis_title_no_line
            chart[:val_axis_title_fill] = cl.val_axis_title_fill if cl.val_axis_title_fill
            chart[:val_axis_title_no_fill] = cl.val_axis_title_no_fill if cl.val_axis_title_no_fill
            chart[:val_axis_title_line_color] = cl.val_axis_title_line_color if cl.val_axis_title_line_color
            chart[:val_axis_title_line_width] = cl.val_axis_title_line_width if cl.val_axis_title_line_width
            chart[:val_axis_title_line_dash] = cl.val_axis_title_line_dash if cl.val_axis_title_line_dash
            chart[:val_axis_title_no_line] = cl.val_axis_title_no_line if cl.val_axis_title_no_line
            chart[:title_layout] = cl.title_layout if cl.title_layout
            chart[:cat_axis_title_layout] = cl.cat_axis_title_layout if cl.cat_axis_title_layout
            chart[:val_axis_title_layout] = cl.val_axis_title_layout if cl.val_axis_title_layout
            chart[:title_rotation] = cl.title_rotation if cl.title_rotation
            chart[:cat_axis_title_rotation] = cl.cat_axis_title_rotation if cl.cat_axis_title_rotation
            chart[:val_axis_title_rotation] = cl.val_axis_title_rotation if cl.val_axis_title_rotation
            chart[:grouping] = cl.grouping if cl.grouping
            chart[:bar_dir] = cl.bar_dir if cl.bar_dir
            chart[:vary_colors] = cl.vary_colors unless cl.vary_colors.nil?
            chart[:plot_vis_only] = cl.plot_vis_only unless cl.plot_vis_only.nil?
            chart[:disp_blanks_as] = cl.disp_blanks_as if cl.disp_blanks_as
            chart[:style] = cl.style if cl.style
            chart[:auto_title_deleted] = cl.auto_title_deleted unless cl.auto_title_deleted.nil?
            chart[:rounded_corners] = cl.rounded_corners unless cl.rounded_corners.nil?
            chart[:cat_axis_tick_lbl_pos] = cl.cat_axis_tick_lbl_pos if cl.cat_axis_tick_lbl_pos
            chart[:val_axis_tick_lbl_pos] = cl.val_axis_tick_lbl_pos if cl.val_axis_tick_lbl_pos
            chart[:cat_axis_major_gridlines] = cl.cat_axis_major_gridlines if cl.cat_axis_major_gridlines
            chart[:val_axis_major_gridlines] = cl.val_axis_major_gridlines if cl.val_axis_major_gridlines
            chart[:cat_axis_minor_gridlines] = cl.cat_axis_minor_gridlines if cl.cat_axis_minor_gridlines
            chart[:val_axis_minor_gridlines] = cl.val_axis_minor_gridlines if cl.val_axis_minor_gridlines
            chart[:show_d_lbls_over_max] = cl.show_d_lbls_over_max unless cl.show_d_lbls_over_max.nil?
            chart[:cat_axis_delete] = cl.cat_axis_delete unless cl.cat_axis_delete.nil?
            chart[:val_axis_delete] = cl.val_axis_delete unless cl.val_axis_delete.nil?
            chart[:cat_axis_orientation] = cl.cat_axis_orientation if cl.cat_axis_orientation
            chart[:val_axis_orientation] = cl.val_axis_orientation if cl.val_axis_orientation
            chart[:ser_axis_orientation] = cl.ser_axis_orientation if cl.ser_axis_orientation
            chart[:ser_axis_delete] = cl.ser_axis_delete unless cl.ser_axis_delete.nil?
            chart[:ser_axis_pos] = cl.ser_axis_pos if cl.ser_axis_pos
            chart[:ser_axis_tick_lbl_pos] = cl.ser_axis_tick_lbl_pos if cl.ser_axis_tick_lbl_pos
            chart[:ser_axis_major_tick_mark] = cl.ser_axis_major_tick_mark if cl.ser_axis_major_tick_mark
            chart[:ser_axis_minor_tick_mark] = cl.ser_axis_minor_tick_mark if cl.ser_axis_minor_tick_mark
            chart[:ser_axis_tick_lbl_skip] = cl.ser_axis_tick_lbl_skip if cl.ser_axis_tick_lbl_skip
            chart[:ser_axis_tick_mark_skip] = cl.ser_axis_tick_mark_skip if cl.ser_axis_tick_mark_skip
            chart[:gap_width] = cl.gap_width if cl.gap_width
            chart[:overlap] = cl.overlap if cl.overlap
            chart[:gap_depth] = cl.gap_depth if cl.gap_depth
            chart[:bar_shape] = cl.bar_shape if cl.bar_shape
            chart[:bubble_3d] = cl.bubble_3d unless cl.bubble_3d.nil?
            chart[:bubble_scale] = cl.bubble_scale if cl.bubble_scale
            chart[:show_neg_bubbles] = cl.show_neg_bubbles unless cl.show_neg_bubbles.nil?
            chart[:size_represents] = cl.size_represents if cl.size_represents
            chart[:view_3d] = cl.view_3d if cl.view_3d
            chart[:cat_axis_num_fmt] = cl.cat_axis_num_fmt if cl.cat_axis_num_fmt
            chart[:val_axis_num_fmt] = cl.val_axis_num_fmt if cl.val_axis_num_fmt
            chart[:cat_axis_major_tick_mark] = cl.cat_axis_major_tick_mark if cl.cat_axis_major_tick_mark
            chart[:cat_axis_minor_tick_mark] = cl.cat_axis_minor_tick_mark if cl.cat_axis_minor_tick_mark
            chart[:val_axis_major_tick_mark] = cl.val_axis_major_tick_mark if cl.val_axis_major_tick_mark
            chart[:val_axis_minor_tick_mark] = cl.val_axis_minor_tick_mark if cl.val_axis_minor_tick_mark
            chart[:cat_axis_crosses] = cl.cat_axis_crosses if cl.cat_axis_crosses
            chart[:val_axis_crosses] = cl.val_axis_crosses if cl.val_axis_crosses
            chart[:cat_axis_crosses_at] = cl.cat_axis_crosses_at if cl.cat_axis_crosses_at
            chart[:val_axis_crosses_at] = cl.val_axis_crosses_at if cl.val_axis_crosses_at
            chart[:cat_axis_tick_lbl_skip] = cl.cat_axis_tick_lbl_skip if cl.cat_axis_tick_lbl_skip
            chart[:cat_axis_tick_mark_skip] = cl.cat_axis_tick_mark_skip if cl.cat_axis_tick_mark_skip
            chart[:cat_axis_lbl_offset] = cl.cat_axis_lbl_offset if cl.cat_axis_lbl_offset
            chart[:cat_axis_auto] = cl.cat_axis_auto unless cl.cat_axis_auto.nil?
            chart[:cat_axis_lbl_algn] = cl.cat_axis_lbl_algn if cl.cat_axis_lbl_algn
            chart[:cat_axis_no_multi_lvl_lbl] = cl.cat_axis_no_multi_lvl_lbl unless cl.cat_axis_no_multi_lvl_lbl.nil?
            chart[:val_axis_cross_between] = cl.val_axis_cross_between if cl.val_axis_cross_between
            chart[:val_axis_major_unit] = cl.val_axis_major_unit if cl.val_axis_major_unit
            chart[:val_axis_minor_unit] = cl.val_axis_minor_unit if cl.val_axis_minor_unit
            chart[:val_axis_disp_units] = cl.val_axis_disp_units if cl.val_axis_disp_units
            chart[:cat_axis_scaling_max] = cl.cat_axis_scaling_max if cl.cat_axis_scaling_max
            chart[:cat_axis_scaling_min] = cl.cat_axis_scaling_min if cl.cat_axis_scaling_min
            chart[:val_axis_scaling_max] = cl.val_axis_scaling_max if cl.val_axis_scaling_max
            chart[:val_axis_scaling_min] = cl.val_axis_scaling_min if cl.val_axis_scaling_min
            chart[:cat_axis_log_base] = cl.cat_axis_log_base if cl.cat_axis_log_base
            chart[:val_axis_log_base] = cl.val_axis_log_base if cl.val_axis_log_base
            chart[:first_slice_ang] = cl.first_slice_ang if cl.first_slice_ang
            chart[:hole_size] = cl.hole_size if cl.hole_size
            chart[:smooth] = cl.smooth unless cl.smooth.nil?
            chart[:marker] = cl.marker unless cl.marker.nil?
            chart[:drop_lines] = cl.drop_lines unless cl.drop_lines.nil?
            chart[:hi_low_lines] = cl.hi_low_lines unless cl.hi_low_lines.nil?
            chart[:ser_lines] = cl.ser_lines unless cl.ser_lines.nil?
            chart[:up_down_bars] = cl.up_down_bars if cl.up_down_bars
            chart[:pivot_fmts] = cl.pivot_fmts unless cl.pivot_fmts.empty?
            chart[:scatter_style] = cl.scatter_style if cl.scatter_style
            chart[:radar_style] = cl.radar_style if cl.radar_style
            chart[:cat_axis_pos] = cl.cat_axis_pos if cl.cat_axis_pos
            chart[:val_axis_pos] = cl.val_axis_pos if cl.val_axis_pos
            chart[:wireframe] = cl.wireframe unless cl.wireframe.nil?
            chart[:band_fmts] = cl.band_fmts if cl.band_fmts
            chart[:of_pie_type] = cl.of_pie_type if cl.of_pie_type
            chart[:split_type] = cl.split_type if cl.split_type
            chart[:split_pos] = cl.split_pos if cl.split_pos
            chart[:cust_split] = cl.cust_split if cl.cust_split&.any?
            chart[:second_pie_size] = cl.second_pie_size if cl.second_pie_size
            chart[:data_table] = cl.data_table if cl.data_table
            chart[:plot_area_fill] = cl.plot_area_fill if cl.plot_area_fill
            chart[:plot_area_line_color] = cl.plot_area_line_color if cl.plot_area_line_color
            chart[:plot_area_line_width] = cl.plot_area_line_width if cl.plot_area_line_width
            chart[:plot_area_line_dash] = cl.plot_area_line_dash if cl.plot_area_line_dash
            chart[:plot_area_no_line] = cl.plot_area_no_line if cl.plot_area_no_line
            chart[:plot_area_no_fill] = cl.plot_area_no_fill if cl.plot_area_no_fill
            chart[:plot_area_layout] = cl.plot_area_layout if cl.plot_area_layout
            chart[:cat_axis_label_rotation] = cl.cat_axis_label_rotation if cl.cat_axis_label_rotation
            chart[:val_axis_label_rotation] = cl.val_axis_label_rotation if cl.val_axis_label_rotation
            chart[:cat_axis_font] = cl.cat_axis_font if cl.cat_axis_font
            chart[:val_axis_font] = cl.val_axis_font if cl.val_axis_font
            chart[:cat_axis_fill] = cl.cat_axis_fill if cl.cat_axis_fill
            chart[:cat_axis_no_fill] = cl.cat_axis_no_fill if cl.cat_axis_no_fill
            chart[:val_axis_fill] = cl.val_axis_fill if cl.val_axis_fill
            chart[:val_axis_no_fill] = cl.val_axis_no_fill if cl.val_axis_no_fill
            chart[:cat_axis_line_color] = cl.cat_axis_line_color if cl.cat_axis_line_color
            chart[:cat_axis_line_width] = cl.cat_axis_line_width if cl.cat_axis_line_width
            chart[:cat_axis_line_dash] = cl.cat_axis_line_dash if cl.cat_axis_line_dash
            chart[:cat_axis_no_line] = cl.cat_axis_no_line if cl.cat_axis_no_line
            chart[:val_axis_line_color] = cl.val_axis_line_color if cl.val_axis_line_color
            chart[:val_axis_line_width] = cl.val_axis_line_width if cl.val_axis_line_width
            chart[:val_axis_line_dash] = cl.val_axis_line_dash if cl.val_axis_line_dash
            chart[:val_axis_no_line] = cl.val_axis_no_line if cl.val_axis_no_line
            chart[:floor] = cl.floor if cl.floor
            chart[:side_wall] = cl.side_wall if cl.side_wall
            chart[:back_wall] = cl.back_wall if cl.back_wall
            chart[:cat_axis_type] = cl.cat_axis_type if cl.cat_axis_type
            chart[:cat_axis_base_time_unit] = cl.cat_axis_base_time_unit if cl.cat_axis_base_time_unit
            chart[:cat_axis_major_time_unit] = cl.cat_axis_major_time_unit if cl.cat_axis_major_time_unit
            chart[:cat_axis_minor_time_unit] = cl.cat_axis_minor_time_unit if cl.cat_axis_minor_time_unit
            chart[:cat_axis_major_unit] = cl.cat_axis_major_unit if cl.cat_axis_major_unit
            chart[:cat_axis_minor_unit] = cl.cat_axis_minor_unit if cl.cat_axis_minor_unit
            chart[:cat_axis_cross_between] = cl.cat_axis_cross_between if cl.cat_axis_cross_between
            chart[:cat_axis_disp_units] = cl.cat_axis_disp_units if cl.cat_axis_disp_units
            chart[:chart_fill] = cl.chart_fill if cl.chart_fill
            chart[:chart_no_fill] = cl.chart_no_fill if cl.chart_no_fill
            chart[:chart_line_color] = cl.chart_line_color if cl.chart_line_color
            chart[:chart_line_width] = cl.chart_line_width if cl.chart_line_width
            chart[:chart_line_dash] = cl.chart_line_dash if cl.chart_line_dash
            chart[:chart_no_line] = cl.chart_no_line if cl.chart_no_line
            chart[:protection] = cl.protection if cl.protection
            chart[:print_settings] = cl.print_settings if cl.print_settings
            chart[:chart_font] = cl.chart_font if cl.chart_font
            ca = {
              title: cl.cat_axis_title,
              major_gridlines: cl.cat_axis_major_gridlines,
              minor_gridlines: cl.cat_axis_minor_gridlines,
              num_fmt: cl.cat_axis_num_fmt,
              position: cl.cat_axis_pos,
              max: cl.cat_axis_scaling_max,
              min: cl.cat_axis_scaling_min,
              major_unit: cl.cat_axis_major_unit,
              minor_unit: cl.cat_axis_minor_unit,
              delete: cl.cat_axis_delete
            }.compact
            chart[:category_axis] = ca unless ca.empty?

            va = {
              title: cl.val_axis_title,
              major_gridlines: cl.val_axis_major_gridlines,
              minor_gridlines: cl.val_axis_minor_gridlines,
              num_fmt: cl.val_axis_num_fmt,
              position: cl.val_axis_pos,
              max: cl.val_axis_scaling_max,
              min: cl.val_axis_scaling_min,
              major_unit: cl.val_axis_major_unit,
              minor_unit: cl.val_axis_minor_unit,
              delete: cl.val_axis_delete
            }.compact
            chart[:value_axis] = va unless va.empty?

            chart.merge!(cl.secondary_value_axis_settings)
            if cl.sec_val_axis_title || cl.sec_val_axis_major_gridlines || cl.sec_val_axis_scaling_max ||
               cl.sec_val_axis_scaling_min || cl.sec_val_axis_num_fmt || cl.sec_val_axis_pos
              sva = {
                title: cl.sec_val_axis_title,
                major_gridlines: cl.sec_val_axis_major_gridlines,
                minor_gridlines: cl.sec_val_axis_minor_gridlines,
                num_fmt: cl.sec_val_axis_num_fmt,
                position: cl.sec_val_axis_pos,
                max: cl.sec_val_axis_scaling_max,
                min: cl.sec_val_axis_scaling_min,
                major_unit: cl.sec_val_axis_major_unit,
                minor_unit: cl.sec_val_axis_minor_unit,
                delete: cl.sec_val_axis_delete
              }.compact
              chart[:secondary_value_axis] = sva unless sva.empty?
            end
          end
        end
        chart = normalize_drawing_anchor_keys(chart)
        chart.delete(:rid)
        ctype = chart.delete(:chart_type)
        chart[:type] ||= ctype if ctype
        Elements::Chart.new(**chart)
      end
    end

    #: (String? sheet_xml) -> Array[Elements::SparklineGroup]
    def resolve_sparkline_groups(sheet_xml)
      return [] if sheet_xml.nil? || !sheet_xml.include?("sparklineGroup")

      listener = Ooxml::Reader::SparklineGroupsListener.new
      parser = Ooxml::XmlParser.sax2_parser(sheet_xml)
      parser.listen(listener)
      parser.parse
      listener.groups.map do |grp|
        grp.is_a?(Elements::SparklineGroup) ? grp : Elements::SparklineGroup.new(**grp)
      end
    end

    #: (String? sheet_xml, ?zip_reader: Ooxml::ZipReader?, ?entry_name: String?, ?relationships: Array[Hash[Symbol, untyped]]?) -> Array[Elements::HeaderFooterImage]
    def resolve_header_footer_images(sheet_xml, zip_reader: nil, entry_name: nil, relationships: nil)
      return [] unless sheet_xml && zip_reader && entry_name
      return [] unless sheet_xml.include?("legacyDrawingHF")

      m = sheet_xml.match(/<(?:[a-zA-Z0-9_.-]+:)?legacyDrawingHF\b[^>]*\br:id=["']([^"']+)["']/)
      return [] unless m

      hf_rid = m[1]
      rels = relationships || read_relationships(zip_reader, entry_name)[:entries]
      vml_rel = rels.find { |r| r[:id] == hf_rid }
      return [] unless vml_rel

      base_dir = File.dirname(entry_name)
      vml_path = resolve_relative_path(base_dir, vml_rel[:target])
      vml_xml = zip_reader.read_entry(vml_path)
      return [] if vml_xml.nil? || vml_xml.empty?

      vml_rels_path = vml_path.sub(%r{([^/]+)$}, '_rels/\1.rels')
      vml_rels_xml = zip_reader.read_entry(vml_rels_path)
      vml_rels = {}
      if vml_rels_xml && !vml_rels_xml.empty?
        vr_parser = Ooxml::XmlParser.sax2_parser(vml_rels_xml)
        vr_listener = Ooxml::Reader::RelsListener.new
        vr_parser.listen(vr_listener)
        vr_parser.parse
        vr_listener.relationships.each do |r|
          vml_rels[r[:id]] = r[:target]
        end
      end

      vml_parser = Ooxml::XmlParser.sax2_parser(vml_xml)
      hf_listener = Ooxml::Reader::VmlHeaderFooterListener.new
      vml_parser.listen(hf_listener)
      vml_parser.parse

      vml_dir = File.dirname(vml_path)
      hf_listener.shapes.filter_map do |shape|
        rel_id = shape[:rel_id]
        media_target = vml_rels[rel_id]
        next unless media_target

        media_path = resolve_relative_path(vml_dir, media_target)
        img_data = zip_reader.read_shared_entry(media_path)
        next unless img_data

        img_data = img_data.b
        ext = File.extname(media_path).delete_prefix(".").downcase
        content_type = Elements::Image::MIME_TYPES.fetch(ext, "application/octet-stream")

        Elements::HeaderFooterImage.new(
          position: shape[:id],
          path: media_path,
          extension: ext,
          data: img_data,
          content_type: content_type,
          width: shape[:width],
          height: shape[:height]
        )
      end
    end

    #: (Hash[untyped, [Integer, String?]] places, String? sheet_name, Integer? sheet_index) -> String?
    def extract_sheet_print_area(places, sheet_name, sheet_index)
      val = names_of_sheet(places, sheet_name, sheet_index)
      return nil unless val && !val.empty?

      DslHelpers.print_area_text(val)
    end

    #: (Hash[untyped, [Integer, String?]] places, String? sheet_name, Integer? sheet_index) -> Elements::PrintTitles?
    def extract_sheet_print_titles(places, sheet_name, sheet_index)
      val = names_of_sheet(places, sheet_name, sheet_index)
      return nil unless val && !val.empty?

      rows = nil
      cols = nil
      DslHelpers.reference_areas(val).each do |part|
        if part =~ /\A\d+(?::\d+)?\z/
          rows = part
        elsif part =~ /\A[A-Za-z]+(?::[A-Za-z]+)?\z/
          cols = part
        end
      end

      return nil if rows.nil? && cols.nil?

      Elements::PrintTitles.new(rows: rows, columns: cols)
    end

    # Returns the text of the first name in +places+, as {print_name_places} returned them, that belongs to a sheet.
    #: (Hash[untyped, [Integer, String?]] places, String? sheet_name, Integer? sheet_index) -> String?
    def names_of_sheet(places, sheet_name, sheet_index)
      places.values_at(sheet_index, sheet_name).compact.min_by(&:first)&.last
    end

    # Returns the places and the texts of the defined names +name+ by the index and by the name of the sheet that
    # each belongs to. Names without an index belong to the sheet that their text refers to.
    #: (Array[untyped]? defined_names, String name) -> Hash[untyped, [Integer, String?]]
    def print_name_places(defined_names, name)
      places = {} #: Hash[untyped, [Integer, String?]]
      defined_names&.each_with_index do |entry, place|
        entry = entry.to_h
        next unless entry[:name] == name

        text = entry[:value]
        index = entry[:local_sheet_id]&.to_i
        keys = [index, entry[:local_sheet_name]]
        keys << (text[/\A'(.+?)'!/m, 1] || text[/\A([^'!][^!]*)!/m, 1]) if index.nil? && text
        keys.compact.each { |key| places[key] ||= [place, text] }
      end
      places
    end

    # Builds the rows of a sheet, and attaches the hyperlinks and the comments to their cells.
    #: (Array[untyped] raw_rows, Hash[String, untyped]? hyperlinks, (Array[untyped] | Hash[String, untyped]) comments, (Array[untyped] | Hash[String, untyped]) threaded_comments, untyped styles, date1904: bool, type_cast: bool) -> Array[Elements::Row]
    def build_rows_from_raw(raw_rows, hyperlinks, comments, threaded_comments, styles, date1904:, type_cast:)
      attachments = [hyperlinks_by_cell(hyperlinks), comments_by_cell(comments), threaded_comments_by_cell(threaded_comments)]
      attachment_rows = attachments.flat_map(&:keys).to_h { |ref| [Elements::Cell._parse_ref(ref)&.first, true] }

      raw_rows.map do |raw_row|
        # The cells that a StreamRow reads are complete but for what is attached to them.
        if raw_row.is_a?(StreamRow) && !type_cast && raw_row.date1904? == date1904 && !attachment_rows.key?(raw_row.index)
          Elements::Row.new(**raw_row.attributes, cells: raw_row.cells)
        else
          build_row_from_raw(raw_row, *attachments, styles, date1904: date1904, type_cast: type_cast)
        end
      end
    end

    #: (Hash[String, untyped]? hyperlinks) -> Hash[String, Elements::Hyperlink]
    def hyperlinks_by_cell(hyperlinks)
      (hyperlinks || {}).to_h { |ref, link| [ref.to_s.upcase, link.is_a?(Elements::Hyperlink) ? link : Elements::Hyperlink.new(**link)] }
    end

    #: ((Array[untyped] | Hash[String, untyped]) comments) -> Hash[String, Elements::Comment]
    def comments_by_cell(comments)
      if comments.is_a?(Hash)
        comments.to_h { |ref, comment| [ref.to_s.upcase, comment.is_a?(Elements::Comment) ? comment : Elements::Comment.new(**comment)] }
      else
        comments.each_with_object({}) do |comment, map|
          comment = Elements::Comment.new(**comment) unless comment.is_a?(Elements::Comment)
          map[comment.ref.to_s.upcase] = comment if comment.ref
        end
      end
    end

    #: ((Array[untyped] | Hash[String, untyped]) threaded_comments) -> Hash[String, Array[Elements::ThreadedComment]]
    def threaded_comments_by_cell(threaded_comments)
      to_comment = ->(comment) { comment.is_a?(Elements::ThreadedComment) ? comment : Elements::ThreadedComment.new(**comment) }
      return threaded_comments.to_h { |ref, comments| [ref.to_s.upcase, Array(comments).map(&to_comment)] } if threaded_comments.is_a?(Hash)

      threaded_comments.map(&to_comment).select(&:ref).group_by { |comment| comment.ref.to_s.upcase }
    end

    #: (untyped raw_row, ?Hash[String, Elements::Hyperlink] hyperlinks_map, ?Hash[String, Elements::Comment] comments_map, ?Hash[String, Array[Elements::ThreadedComment]] threaded_comments_map, ?untyped styles, ?date1904: bool, ?type_cast: bool) -> Elements::Row
    def build_row_from_raw(raw_row, hyperlinks_map = {}, comments_map = {}, threaded_comments_map = {}, styles = nil, date1904: false, type_cast: false)
      return raw_row if raw_row.is_a?(Elements::Row)

      raw_cells = raw_row.respond_to?(:cells) ? raw_row.cells : raw_row[:cells]
      cells = raw_cells.map do |rc|
        if rc.is_a?(Elements::Cell)
          hl = hyperlinks_map[rc.ref]
          cm = comments_map[rc.ref]
          tcs = threaded_comments_map[rc.ref]
          fmt = rc.number_format || (NumberFormatter._format_code_for(rc.style_index, styles) if styles && rc.style_index)
          cast_val = type_cast ? Elements::Cell.coerce_typed_value(rc.value, fmt, date1904: date1904 || rc.date1904?) : rc.value
          if hl || cm || tcs || (fmt && rc.number_format != fmt) || (date1904 && !rc.date1904?) || !cast_val.equal?(rc.value)
            rc.with(
              value: cast_val,
              hyperlink: hl || rc.hyperlink,
              comment: cm || rc.comment,
              number_format: fmt || rc.number_format,
              date1904: date1904 || rc.date1904?,
              threaded_comments: (tcs ? (rc.threaded_comments + tcs) : rc.threaded_comments)
            )
          else
            rc
          end
        else
          parsed = Elements::Cell._parse_ref(rc[:ref]) if rc[:ref]
          row_idx = if parsed
                      parsed[0]
                    else
                      (raw_row.respond_to?(:index) ? raw_row.index : raw_row[:index])
                    end
          col_idx = parsed ? parsed[1] : 0
          ref = rc[:ref] || "#{Elements::Cell._column_letter(col_idx)}#{row_idx + 1}"
          ref_key = ref.upcase
          hl = hyperlinks_map[ref_key]
          cm = comments_map[ref_key]
          tcs = threaded_comments_map[ref_key]
          fmt = rc[:format_code] || (NumberFormatter._format_code_for(rc[:style_index], styles) if styles && rc[:style_index])

          raw_val = rc[:raw_value] || rc[:value]&.to_s
          val = type_cast ? Elements::Cell.coerce_typed_value(rc[:value], fmt, date1904: date1904) : rc[:value]
          cell_errors = Elements::Cell.validate(row_idx, col_idx, val)
          if !cell_errors.empty? && rc[:source]
            cell_errors = cell_errors.map do |err|
              err.with(message: "#{err.message} (at #{rc[:source][:part]} row #{rc[:source][:row] + 1} cell #{rc[:ref] || "unknown"})")
            end
          end

          Elements::Cell.new(
            row_index: row_idx,
            column_index: col_idx,
            value: val,
            formula: rc[:formula],
            style_index: rc[:style_index],
            hyperlink: hl,
            comment: cm,
            raw_value: raw_val,
            number_format: fmt,
            errors: cell_errors,
            date1904: date1904,
            threaded_comments: tcs
          )
        end
      end
      attrs = raw_row.respond_to?(:attributes) ? raw_row.attributes : (raw_row[:attrs] || {})
      row_idx = raw_row.respond_to?(:index) ? raw_row.index : raw_row[:index]
      row_source = if raw_row.respond_to?(:source)
                     raw_row.source
                   else
                     (raw_row.is_a?(Hash) ? raw_row[:source] : nil)
                   end
      row_errors = Elements::Row.validate(row_idx, cells)
      if !row_errors.empty? && row_source
        # simplecov:disable
        # Edge case / untested delegation block
        row_errors = row_errors.map do |err|
          err.with(message: "#{err.message} (at #{row_source[:part]} row #{row_source[:row] + 1})")
          # simplecov:enable
        end
      end
      Elements::Row.new(
        index: row_idx,
        cells: cells,
        height: attrs[:height],
        hidden: attrs[:hidden] || false,
        custom_height: attrs[:custom_height] || false,
        collapsed: attrs[:collapsed] || false,
        outline_level: attrs[:outline_level],
        style_index: attrs[:style_index],
        unmapped_data: Elements::EMPTY_HASH,
        errors: row_errors
      )
    end

    # The scheme to encrypt with. Only Agile is supported when writing (ADR 0013).
    #: (Symbol? encryption_mode) -> Symbol
    def write_encryption_mode(encryption_mode)
      raise ArgumentError, "unsupported encryption_mode: #{encryption_mode.inspect}; only :agile is supported" unless encryption_mode.nil? || encryption_mode == :agile

      :agile
    end

    # Returns whether a stream can go back to a place in it. A pipe has the methods to do so, which fail.
    #: (untyped source) -> bool
    def seekable?(source)
      source.seek(source.pos)
      true
    rescue SystemCallError
      false
    end

    STRING_SOURCE_AS_DATA_MESSAGE = "A String given to Xlsxrb.load and Xlsxrb.read is a file path, and this one holds xlsx data; " \
                                    "pass the data as a stream, as in StringIO.new(data)."
    private_constant :STRING_SOURCE_AS_DATA_MESSAGE

    #: (untyped source, String? password) -> untyped
    def prepare_source_io(source, password)
      DslHelpers.warn_value("password", "a String", password) unless password.nil? || password.is_a?(String)
      source = source.to_s if defined?(Pathname) && source.is_a?(Pathname)
      if source.is_a?(String)
        # A String is a path (ADR 0012). Its content only chooses the error for a String that
        # names no file: a path cannot hold a NUL byte, and xlsx data always does.
        bin_source = source.encoding == Encoding::BINARY ? source : source.b
        raise ArgumentError, STRING_SOURCE_AS_DATA_MESSAGE if bin_source.include?("\x00".b)

        if File.file?(source)
          first_bytes = begin
            File.binread(source, 8)
          rescue StandardError
            nil
          end
          if Ooxml::Cfb::Reader.cfb?(first_bytes)
            encrypted_data = File.binread(source)
            decrypted_zip = Ooxml::Crypto.decrypt(encrypted_data, password)
            StringIO.new(decrypted_zip)
          else
            source
          end
        else
          # Not an existing file: report the path, as File.open does.
          raise Errno::EISDIR, source if File.directory?(source)

          shown = source.length > 200 || source.include?("\n") ? "#{source[0, 60].inspect}... (#{source.bytesize} bytes)" : source
          raise Errno::ENOENT, shown
        end
      elsif source.respond_to?(:read) && source.respond_to?(:pos) && source.respond_to?(:seek) && seekable?(source)
        start = source.pos
        first_bytes = source.read(8)
        source.seek(start)
        return source unless Ooxml::Cfb::Reader.cfb?(first_bytes)

        StringIO.new(Ooxml::Crypto.decrypt(source.read, password))
      elsif source.respond_to?(:read) || (source.respond_to?(:each) && !source.is_a?(Hash))
        # The entries of an archive are read from their places in it, so a stream that is read once,
        # such as a pipe, is written to a temporary file without a name first.
        file = Tempfile.create(anonymous: true).binmode
        if source.is_a?(IO) then IO.copy_stream(source, file)
        elsif source.respond_to?(:read) then file.write(source.read)
        else source.each { |chunk| file.write(chunk) }
        end
        file.rewind
        prepare_source_io(file, password)
      else
        raise ArgumentError, "source must be a file path, IO, or chunk Enumerable (got #{source.class})"
      end
    end
  end
end
