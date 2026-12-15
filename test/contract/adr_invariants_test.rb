# frozen_string_literal: true

require "test_helper"
require "rbs"
require "stringio"
require_relative "../support/kitchen_sink_workbook"

class AdrInvariantsTest < Test::Unit::TestCase
  SIG_DIR = File.expand_path("../../sig/generated", __dir__)
  ADR_DIR = File.expand_path("../../docs/adr", __dir__)

  STRUCTURAL_ELEMENTS = %i[Cell Styles Worksheet].freeze
  CORE_VALUE_ELEMENTS = %i[CellError Column Formula Hyperlink Image RichText RichTextRun Row Workbook].freeze
  REMOVED_HASH_COMPAT_METHODS = %i[[] key? dig fetch merge].freeze

  def test_adr_0019_elements_are_frozen_non_data_classes
    element_classes = Xlsxrb::Elements.constants.each_with_object({}) do |const_name, acc|
      val = Xlsxrb::Elements.const_get(const_name)
      acc[const_name] = val if val.is_a?(Class)
    end

    data_subclasses = element_classes.filter_map { |name, klass| name if klass < Data }
    assert_empty(data_subclasses, "ADR 0019 violation: Elements classes must not inherit from Data: #{data_subclasses.inspect}")

    value_classes = element_classes.except(*STRUCTURAL_ELEMENTS)
    missing_value_object = value_classes.filter_map do |name, klass|
      name unless klass.include?(Xlsxrb::Elements::ValueObject)
    end
    assert_empty(missing_value_object, "ADR 0019 violation: Elements value classes must include ValueObject: #{missing_value_object.inspect}")

    missing_metadata_record = value_classes.filter_map do |name, klass|
      name unless klass.include?(Xlsxrb::Elements::MetadataRecord) || CORE_VALUE_ELEMENTS.include?(name)
    end
    assert_empty(missing_metadata_record, "ADR 0019 violation: Metadata value classes must include MetadataRecord: #{missing_metadata_record.inspect}")

    value_classes.each do |name, klass|
      assert_false(klass.respond_to?(:members), "ADR 0019 violation: #{name} must not expose .members")
      instance_methods = klass.public_instance_methods(true)
      assert_not_include(instance_methods, :members, "ADR 0019 violation: #{name} must not expose #members")
      %i[== eql? hash deconstruct_keys with inspect].each do |meth|
        assert_include(instance_methods, meth, "ADR 0019: #{name} must define ##{meth}")
      end

      next unless klass.include?(Xlsxrb::Elements::MetadataRecord)

      assert_not_include(instance_methods, :deconstruct, "ADR 0019 violation: metadata class #{name} must not expose #deconstruct")
      leaked_hash_methods = REMOVED_HASH_COMPAT_METHODS & instance_methods
      assert_empty(leaked_hash_methods, "ADR 0019 violation: #{name} must not expose removed 0.1.x hash methods: #{leaked_hash_methods.inspect}")
      %i[to_h to_hash empty?].each do |meth|
        assert_include(instance_methods, meth, "ADR 0019: #{name} must define ##{meth}")
      end
    end

    elements_files = Dir.glob(File.expand_path("../../lib/xlsxrb/elements/**/*.rb", __dir__))
    elements_files << File.expand_path("../../lib/xlsxrb/elements.rb", __dir__)
    data_define_uses = elements_files.select { |path| File.read(path, encoding: Encoding::UTF_8).include?("Data.define") }
    assert_empty(data_define_uses, "ADR 0019 violation: Data.define must not be used in lib/xlsxrb/elements: #{data_define_uses.inspect}")
  end

  def test_adr_0020_row_rejects_implicit_hash_and_array_cell_values
    assert_false(Xlsxrb::Elements::Cell.valid_value?({ formula: "1+1" }))
    assert_false(Xlsxrb::Elements::Cell.valid_value?({ arbitrary: 1 }))
    assert_false(Xlsxrb::Elements::Cell.valid_value?([{ text: "hi" }]))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(Xlsxrb.formula("1+1")))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(Xlsxrb.rich_text("hi")))

    formula_err = assert_raises(ArgumentError) { Xlsxrb.build { |wb| wb.sheet("S1") { |s| s.row([{ formula: "1+1", value: 2 }]) } } }
    assert_includes(formula_err.message, "Xlsxrb.formula")
    rich_err = assert_raises(ArgumentError) { Xlsxrb.build { |wb| wb.sheet("S1") { |s| s.row([[{ text: "hi", bold: true }]]) } } }
    assert_includes(rich_err.message, "Xlsxrb.rich_text")

    [nil, :styled].each do |cell_style|
      Xlsxrb.write do |wb|
        wb.style(:styled, bold: true) if cell_style
        wb.sheet("S1") do |s|
          assert_raises(ArgumentError) { s.row([{ formula: "1+1", value: 2 }], cell_styles: cell_style) }
          assert_raises(ArgumentError) { s.row([{ random: "x" }], cell_styles: cell_style) }
          assert_raises(ArgumentError) { s.row([[{ text: "hi" }]], cell_styles: cell_style) }
        end
      end
    end

    # Column-keyed row hashes remain supported when cell values themselves are explicit
    built = Xlsxrb.build do |wb|
      wb.sheet("S1") do |s|
        s.row({ "A" => Xlsxrb.formula("1+1", cached_value: 2), "C" => Xlsxrb.rich_text("Hello", { bold: true }, "!") })
      end
    end
    assert_equal("1+1", built["S1"]["A1"].formula&.expression)
    assert_equal("Hello!", built["S1"]["C1"].value.to_s)
  end

  def test_adr_0023_workbook_write_rejects_build_options_and_validates_on_demand
    wb = Xlsxrb.build(strict_excel_mode: false) do |b|
      b.sheet("S1") { |s| s.row(["x" * 32_768]) }
    end

    unless defined?(RBS::Test)
      [
        -> { Xlsxrb.write(wb, strict_excel_mode: true) },
        -> { Xlsxrb.write(wb, strict_excel_mode: false) },
        -> { Xlsxrb.write(StringIO.new, wb, strict_excel_mode: true) },
        -> { Xlsxrb.write(StringIO.new, wb, strict_excel_mode: false) }
      ].each do |call|
        err = assert_raises(ArgumentError, &call)
        assert_includes(err.message, "valid?")
      end

      [
        -> { Xlsxrb.write(wb, default_font: "Arial") },
        -> { Xlsxrb.write(StringIO.new, wb, default_font: nil) }
      ].each do |call|
        err = assert_raises(ArgumentError, &call)
        assert_includes(err.message, "default_font:")
      end
    end

    # Xlsxrb.write(workbook) remains a pure serializer for non-strict / round-tripped workbooks
    bytes = Xlsxrb.write(wb)
    loaded = Xlsxrb.load(StringIO.new(bytes))
    assert_false(loaded.valid?)
    assert_true(loaded.errors.any? { |e| e.include?("32,767") })

    # Updating a valid workbook via #with recomputes validation on demand
    valid_wb = Xlsxrb.build { |b| b.sheet("S1") { |s| s.row(["ok"]) } }
    assert_true(valid_wb.valid?)
    invalid_wb = valid_wb.with(sheets: [])
    assert_false(invalid_wb.valid?)
    assert_include(invalid_wb.errors, "workbook must have at least one sheet")
  end

  def test_adr_0005_and_0010_dsl_commands_return_nil_in_both_modes
    verify_sheet = lambda do |wb|
      wb.sheet("S1") do |sheet|
        sheet.freeze_pane(row: 1, column: 0).tap { |ret| assert_nil(ret, "#freeze_pane must return nil") }
        sheet.sheet_view(show_grid_lines: true).tap { |ret| assert_nil(ret, "#sheet_view must return nil") }
        sheet.sheet_format(default_row_height: 18).tap { |ret| assert_nil(ret, "#sheet_format must return nil") }
        sheet.sheet_properties(fit_to_page: true).tap { |ret| assert_nil(ret, "#sheet_properties must return nil") }
        sheet.outline_properties(summary_below: true).tap { |ret| assert_nil(ret, "#outline_properties must return nil") }
        sheet.column(0, width: 12).tap { |ret| assert_nil(ret, "#column must return nil") }

        sheet.row([1, 2, 3, 4]).tap { |ret| assert_nil(ret, "#row must return nil") }
        sheet.row([5, 6, 7, 8]).tap { |ret| assert_nil(ret, "#row must return nil") }
        assert_same(sheet, sheet << [9, 10], "#<< must return self")

        sheet.merge("A1:B1").tap { |ret| assert_nil(ret, "#merge must return nil") }
        sheet.hyperlink("A1", "https://example.com").tap { |ret| assert_nil(ret, "#hyperlink must return nil") }
        sheet.comment("A2", "note", author: "QA").tap { |ret| assert_nil(ret, "#comment must return nil") }
        sheet.threaded_comment("B2", "thread", author: "QA").tap { |ret| assert_nil(ret, "#threaded_comment must return nil") }
        sheet.image(KitchenSinkWorkbook::MINIMAL_PNG, ext: "png", from_column: 5, from_row: 0, to_column: 6, to_row: 2).tap { |ret| assert_nil(ret, "#image must return nil") }
        sheet.table("A1:B2", name: "T1", columns: %w[C1 C2]).tap { |ret| assert_nil(ret, "#table must return nil") }
        sheet.chart(type: :bar, from_column: 5, from_row: 3, to_column: 8, to_row: 10, series: [{ categories: "S1!$A$1:$A$2", values: "S1!$B$1:$B$2" }]).tap { |ret| assert_nil(ret, "#chart must return nil") }
        sheet.shape(preset: "rect", text: "ok", from_column: 5, from_row: 11, to_column: 7, to_row: 12).tap { |ret| assert_nil(ret, "#shape must return nil") }
        sheet.data_validation("C1:C2", list: %w[A B]).tap { |ret| assert_nil(ret, "#data_validation must return nil") }
        sheet.conditional_format("D1:D2", type: :cell_is, operator: :greaterThan, formula: "0", priority: 1, fill_color: "FFDBEAFE").tap { |ret| assert_nil(ret, "#conditional_format must return nil") }
        sheet.row_break(1).tap { |ret| assert_nil(ret, "#row_break must return nil") }
        sheet.column_break(1).tap { |ret| assert_nil(ret, "#column_break must return nil") }
        sheet.page_setup(orientation: :landscape).tap { |ret| assert_nil(ret, "#page_setup must return nil") }
        sheet.page_margins(left: 0.5).tap { |ret| assert_nil(ret, "#page_margins must return nil") }
        sheet.header_footer(odd_header: "H").tap { |ret| assert_nil(ret, "#header_footer must return nil") }
        sheet.print_options(grid_lines: true).tap { |ret| assert_nil(ret, "#print_options must return nil") }
        sheet.sheet_protection(sheet: true).tap { |ret| assert_nil(ret, "#sheet_protection must return nil") }
      end

      wb.sheet("S2") do |sheet|
        sheet.split_pane(x_split: 100, y_split: 100).tap { |ret| assert_nil(ret, "#split_pane must return nil") }
      end
    end

    Xlsxrb.build(&verify_sheet)
    Xlsxrb.write(StringIO.new, &verify_sheet)
  end

  def test_adr_0009_and_0011_constants_and_utf16_limits
    assert_equal(1, Xlsxrb::DEFAULT_COMPRESSION_LEVEL, "ADR 0009: DEFAULT_COMPRESSION_LEVEL must be 1 (Zlib::BEST_SPEED)")
    assert_equal(31, Xlsxrb::DslHelpers::MAX_SHEET_NAME_LENGTH, "ADR 0011: MAX_SHEET_NAME_LENGTH must be 31 UTF-16 code units")
    assert_equal(32_767, Xlsxrb::DslHelpers::MAX_CELL_TEXT_LENGTH, "ADR 0011: MAX_CELL_TEXT_LENGTH must be 32,767 UTF-16 code units")

    emoji = "\u{1F600}"
    sanitized = Xlsxrb.sanitize_sheet_name(emoji * 20)
    assert_equal(15, sanitized.length)
    assert_operator(Xlsxrb::Ooxml::Utils.utf16_length(sanitized), :<=, 31)

    truncated = Xlsxrb::DslHelpers.truncate_cell_text(emoji * 20_000)
    assert_operator(Xlsxrb::Ooxml::Utils.utf16_length(truncated), :<=, 32_767)
    assert_true(truncated.valid_encoding?)
  end

  def test_all_api_public_declarations_have_yard_descriptions
    missing = []
    Dir.glob(File.join(SIG_DIR, "**", "*.rbs")).each do |path|
      _, _, decls = RBS::Parser.parse_signature(File.read(path, encoding: Encoding::UTF_8))
      walk_rbs_decls(decls, []) do |label, comment_str|
        next unless comment_str.include?("@api public")

        prose_lines = comment_str.lines.map(&:strip).reject { |line| line.empty? || line.start_with?("@", ":") }
        missing << "#{label} (#{File.basename(path)})" if prose_lines.empty?
      end
    end

    assert_empty(missing, "@api public declarations missing YARD prose description: #{missing.inspect}")
  end

  def test_adr_documents_have_valid_status_headers
    adr_files = Dir.glob(File.join(ADR_DIR, "[0-9][0-9][0-9][0-9]-*.md"))
    refute_empty(adr_files)

    adr_files.each do |path|
      header = File.read(path, encoding: Encoding::UTF_8).lines.first(10).join
      assert_match(/^(?:\*|-) Status:\s+(Accepted|Proposed|Superseded by .+)\s*$/, header, "Invalid ADR status header in #{File.basename(path)}")
    end
  end

  private

  def walk_rbs_decls(decls, namespace, &block)
    decls.each do |decl|
      next unless decl.is_a?(RBS::AST::Declarations::Class) || decl.is_a?(RBS::AST::Declarations::Module)

      full = (namespace + [decl.name.name.to_s]).join("::")
      block.call(full, decl.comment&.string.to_s)
      decl.members.each do |member|
        if member.is_a?(RBS::AST::Declarations::Class) || member.is_a?(RBS::AST::Declarations::Module)
          walk_rbs_decls([member], namespace + [decl.name.name.to_s], &block)
        elsif member.respond_to?(:name) && member.respond_to?(:comment)
          sep = member.respond_to?(:kind) && member.kind == :singleton ? "." : "#"
          block.call("#{full}#{sep}#{member.name}", member.comment&.string.to_s)
        end
      end
    end
  end
end
