# frozen_string_literal: true

require "test_helper"
require "date"
require "prism"
require "stringio"
require "tmpdir"

# Extracts and validates Ruby code examples from README.md, docs/*.md, and YARD @example tags in lib/.
class DoctestTest < Test::Unit::TestCase
  ROOT = File.expand_path("../..", __dir__)
  MARKDOWN_FILES = ([File.join(ROOT, "README.md")] + Dir.glob(File.join(ROOT, "docs", "*.md"))).freeze
  LIB_FILES = Dir.glob(File.join(ROOT, "lib", "**", "*.rb")).freeze

  # Minimal explicit skip list for illustrative YARD snippets that cannot execute standalone.
  # Keep empty unless an example is strictly pseudocode; stale entries fail the test.
  YARD_SKIP_IDS = [].freeze

  test "all Markdown and YARD Ruby examples have valid Ruby syntax" do
    md_blocks = extract_markdown_ruby_blocks
    yard_blocks = extract_yard_examples

    assert_operator md_blocks.size, :>=, 10
    assert_operator yard_blocks.size, :>=, 100

    (md_blocks + yard_blocks).each do |ex|
      parsed = Prism.parse(ex[:code])
      assert_empty(
        parsed.errors,
        "Syntax error in #{ex[:id]}:\n#{parsed.errors.map(&:message).join("\n")}\n---\n#{ex[:code]}"
      )
    end
  end

  test "all README and docs Markdown Ruby examples execute without errors" do
    md_blocks = extract_markdown_ruby_blocks
    Dir.mktmpdir("xlsxrb_doctest_md") do |dir|
      seed_sample_workbooks(dir)

      md_blocks.each do |ex|
        run_markdown_example(ex, dir)
      end
    end
  end

  test "all YARD @example blocks execute cleanly in a harness" do
    yard_blocks = extract_yard_examples
    ids = yard_blocks.map { |ex| ex[:id] }
    stale_skips = YARD_SKIP_IDS - ids
    assert_empty stale_skips, "Stale entries in YARD_SKIP_IDS: #{stale_skips.inspect}"

    Dir.mktmpdir("xlsxrb_doctest_yard") do |dir|
      seed_sample_workbooks(dir)

      yard_blocks.each do |ex|
        next if YARD_SKIP_IDS.include?(ex[:id])

        run_yard_example(ex, dir)
      end
    end
  end

  private

  def extract_markdown_ruby_blocks
    blocks = []
    MARKDOWN_FILES.each do |path|
      rel = path.delete_prefix("#{ROOT}/")
      content = File.read(path, encoding: Encoding::UTF_8)
      idx = 0
      content.scan(/^```ruby\r?\n(.*?)^```/m) do |match|
        idx += 1
        blocks << { id: "#{rel}##{idx}", path: rel, code: match.first }
      end
    end
    blocks
  end

  def extract_yard_examples
    examples = []
    LIB_FILES.each do |path|
      rel = path.delete_prefix("#{ROOT}/")
      lines = File.readlines(path, encoding: Encoding::UTF_8)
      i = 0
      while i < lines.size
        if lines[i] =~ /^\s*#\s*@example(.*)$/
          title = Regexp.last_match(1).strip
          indent_base = nil
          code_lines = []
          j = i + 1
          while j < lines.size && lines[j] =~ /^\s*#(.*)$/
            content = Regexp.last_match(1)
            break if content =~ /^\s*@\w+/

            if content.strip.empty?
              code_lines << "" unless code_lines.empty?
            else
              leading = content[/\A\s*/].length
              indent_base ||= leading
              break if leading < indent_base && !code_lines.empty?

              code_lines << content[indent_base..]
            end
            j += 1
          end
          code = code_lines.join("\n").strip
          examples << { id: "#{rel}:#{i + 1}", path: rel, line: i + 1, title: title, code: code } unless code.empty?
          i = j
        else
          i += 1
        end
      end
    end
    examples
  end

  def seed_sample_workbooks(dir)
    sample_bytes = build_sample_workbook_bytes
    %w[large_file.xlsx workbook.xlsx input.xlsx template.xlsx report.xlsx large.xlsx large_data.xlsx data.xlsx].each do |name|
      File.binwrite(File.join(dir, name), sample_bytes)
    end
  end

  def build_sample_workbook_bytes
    png_1x1 = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D,
      0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53, 0xDE, 0x00, 0x00, 0x00,
      0x0C, 0x49, 0x44, 0x41, 0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC, 0x33, 0x00, 0x00, 0x00,
      0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*")

    wb = Xlsxrb.build do |b|
      b.defined_name("SalesTotal", "Sheet1!$B$2:$B$3")
      b.style(:bold, bold: true)
      b.style(:highlight, fill_color: "FFFFFF00")
      b.sheet("Sheet1") do |s|
        s.column(0, width: 15.0)
        s.page_setup(orientation: :landscape)
        s.merge("A4:B4")
        s.hyperlink("B2", "https://example.com", display: "Example")
        s.image(png_1x1, extension: "png", from_column: 3, from_row: 0, to_column: 4, to_row: 2)
        s.row(%w[Label Amount Due])
        s.row(["Due", 100, Date.new(2026, 1, 2)])
        s.row(["Total", Xlsxrb.formula("B2*2", cached_value: 200), Time.utc(2026, 1, 2, 3, 4, 5)])
      end
    end
    Xlsxrb.write(wb)
  end

  def localize_xlsx_paths(code, dir)
    code.gsub(/"([a-z0-9_]+\.xlsx)"/) { File.join(dir, Regexp.last_match(1)).inspect }
  end

  def install_output_silencers(sandbox)
    sandbox.define_singleton_method(:puts) { |*_args| nil }
    sandbox.define_singleton_method(:print) { |*_args| nil }
    sandbox.define_singleton_method(:p) { |*args| args.size <= 1 ? args.first : args }
  end

  def run_markdown_example(example, dir)
    code = localize_xlsx_paths(example[:code], dir)
    sandbox = Object.new
    install_output_silencers(sandbox)
    if example[:id] == "docs/ARCHITECTURE.md#1"
      wb = Xlsxrb.build do |b|
        b.sheet("Sales") do |s|
          s.row(%w[Category Value])
          s.row(["A", 10])
          s.row(["B", 20])
          sandbox.define_singleton_method(:s) { s }
          sandbox.instance_eval(code, example[:id], 1)
        end
      end
      assert_kind_of Xlsxrb::Elements::Workbook, wb
      return
    end

    if code.include?("params[:file]")
      bytes = File.binread(File.join(dir, "workbook.xlsx"))
      params_hash = { file: StringIO.new(bytes) }
      sandbox.define_singleton_method(:params) { params_hash }
    end

    if code.include?("cell.to_time")
      sample_cell = Xlsxrb::Elements::Cell.new(
        row_index: 0,
        column_index: 0,
        value: Xlsxrb::Ooxml::Utils.datetime_to_serial(Time.utc(2026, 1, 2, 3, 4, 5)),
        number_format: "yyyy-mm-dd hh:mm:ss"
      )
      sandbox.define_singleton_method(:cell) { sample_cell }
      fake_zone = Struct.new(:offset) do
        def local(year, month, day, hour, min, sec)
          Time.new(year, month, day, hour, min, sec, offset)
        end
      end.new("+09:00")
      Time.define_singleton_method(:zone) { fake_zone } unless Time.respond_to?(:zone)
      defined_zone = true
    end

    sandbox.instance_eval(code, example[:id], 1)
  ensure
    Time.singleton_class.remove_method(:zone) if defined?(defined_zone) && defined_zone && Time.respond_to?(:zone)
  end

  def run_yard_example(example, dir)
    code = localize_xlsx_paths(example[:code], dir)

    if example[:path].include?("stream_sheet") || example[:path].include?("stream_row")
      Xlsxrb.read(File.join(dir, "report.xlsx")) do |stream_sheet|
        stream_row = stream_sheet.each_row.first
        sandbox_mod = Module.new
        sandbox_mod.include(Xlsxrb)
        sandbox = Object.new
        sandbox.extend(sandbox_mod)
        install_output_silencers(sandbox)
        sandbox.define_singleton_method(:sheet) { stream_sheet }
        sandbox.define_singleton_method(:row) { stream_row }
        sandbox.instance_eval(code, example[:path], example[:line])
        break
      end
      return
    end

    if example[:path] == "lib/xlsxrb/stream_writer.rb"
      sandbox_mod = Module.new
      sandbox_mod.include(Xlsxrb)
      sandbox = Object.new
      sandbox.extend(sandbox_mod)
      install_output_silencers(sandbox)

      Xlsxrb.write(StringIO.new) do |sw|
        sw.style(:header, bold: true) unless code.include?("style(:header")
        sw.style(:bold, bold: true)
        sw.style(:highlight, fill_color: "FFFFFF00")
        sw.sheet("Sheet1") do |proxy|
          proxy.data_validation("B2:B100") do |dv_builder|
            sandbox.define_singleton_method(:writer) { sw }
            sandbox.define_singleton_method(:stream) { sw }
            sandbox.define_singleton_method(:w) { sw }
            sandbox.define_singleton_method(:s) { proxy }
            sandbox.define_singleton_method(:sheet) { proxy }
            sandbox.define_singleton_method(:b) { dv_builder }
            sandbox.instance_eval(code, example[:path], example[:line])
          end
        end
      end
      return
    end

    loaded_wb = Xlsxrb.load(File.join(dir, "report.xlsx"))
    loaded_sheet = loaded_wb.sheet(0)
    loaded_row = loaded_sheet.row_at(0)
    loaded_cell = loaded_sheet["A1"]
    bold_fmt = Struct.new(:to_font_hash).new({ bold: true })

    sandbox_mod = Module.new
    sandbox_mod.include(Xlsxrb)
    sandbox = Object.new
    sandbox.extend(sandbox_mod)
    install_output_silencers(sandbox)

    Xlsxrb.build do |wb_builder|
      wb_builder.style(:header, bold: true) unless code.include?("style(:header")
      wb_builder.style(:bold, bold: true)
      wb_builder.style(:highlight, fill_color: "FFFFFF00")
      wb_builder.sheet("Sheet1") do |ws_builder|
        ws_builder.data_validation("B2:B100") do |dv_builder|
          sandbox.define_singleton_method(:bold_format) { bold_fmt }
          sandbox.define_singleton_method(:b) { dv_builder }
          sandbox.define_singleton_method(:wb) { example[:path].include?("elements/") ? loaded_wb : wb_builder }
          sandbox.define_singleton_method(:workbook) { example[:path].include?("workbook_builder") ? wb_builder : loaded_wb }
          sandbox.define_singleton_method(:writer) { wb_builder }
          sandbox.define_singleton_method(:stream) { wb_builder }
          sandbox.define_singleton_method(:w) { ws_builder }
          sandbox.define_singleton_method(:s) { ws_builder }
          sandbox.define_singleton_method(:sheet) { example[:path].include?("elements/") ? loaded_sheet : ws_builder }
          sandbox.define_singleton_method(:row) { loaded_row }
          sandbox.define_singleton_method(:cell) { loaded_cell }

          sandbox.instance_eval(code, example[:path], example[:line])
        end
      end
    end
  rescue StandardError => e
    flunk "YARD doctest failed for #{example[:id]} (#{example[:title]}): #{e.class}: #{e.message}\n---\n#{example[:code]}"
  end
end
