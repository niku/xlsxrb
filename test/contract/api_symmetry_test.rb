# frozen_string_literal: true

require "test_helper"
require_relative "../support/kitchen_sink_workbook"
require "ruby_lsp/xlsxrb/completion_listener"

class ApiSymmetryTest < Test::Unit::TestCase
  # Non-authoring or builder-lifecycle methods that are intentionally specific to WorksheetBuilder
  BUILDER_ONLY_METHODS = %i[
    close
    defined_names
    name_pivot_fields
    row_values
    snapshot
    styles
  ].freeze

  # Workbook-level delegators or stream-lifecycle methods intentionally on WorksheetProxy
  PROXY_ONLY_METHODS = [].freeze

  def test_worksheet_builder_and_proxy_method_symmetry
    wb_methods = Xlsxrb::WorksheetBuilder.public_instance_methods(false).reject { |m| m.to_s.include?("__RBS_TEST_") }
    proxy_methods = Xlsxrb::StreamWriter::WorksheetProxy.public_instance_methods(false).reject { |m| m.to_s.include?("__RBS_TEST_") }

    # 1. Ensure all authoring methods in WorksheetBuilder exist in WorksheetProxy
    missing_in_proxy = (wb_methods - BUILDER_ONLY_METHODS) - proxy_methods
    assert_empty missing_in_proxy,
                 "Methods in WorksheetBuilder missing from StreamWriter::WorksheetProxy: #{missing_in_proxy.inspect}"

    # 2. Ensure all sheet authoring methods in WorksheetProxy exist in WorksheetBuilder
    missing_in_builder = (proxy_methods - PROXY_ONLY_METHODS) - wb_methods
    assert_empty missing_in_builder,
                 "Methods in StreamWriter::WorksheetProxy missing from WorksheetBuilder: #{missing_in_builder.inspect}"
  end

  def test_worksheet_builder_and_stream_writer_parameter_symmetry
    normalize_sig = lambda do |sig|
      sig.map do |type, name|
        if %i[req opt].include?(type)
          name.to_s.start_with?("__") ? [type, :arg] : [type, name]
        else
          [type, name]
        end
      end
    end

    # Compare method signatures between WorksheetBuilder and StreamWriter for common authoring methods
    common_methods = (Xlsxrb::WorksheetBuilder.public_instance_methods(false).reject { |m| m.to_s.include?("__RBS_TEST_") } &
                      Xlsxrb::StreamWriter.public_instance_methods(false).reject { |m| m.to_s.include?("__RBS_TEST_") })

    # Methods that accept an optional :sheet keyword on StreamWriter because it operates at workbook scope
    workbook_scoped_methods = %i[
      defined_name
    ]

    common_methods.each do |method_name|
      builder_params = Xlsxrb::WorksheetBuilder.instance_method(method_name).parameters
      stream_params = Xlsxrb::StreamWriter.instance_method(method_name).parameters

      if workbook_scoped_methods.include?(method_name)
        # Ensure all keyword parameters supported by WorksheetBuilder are also supported by StreamWriter
        builder_keys = builder_params.filter_map { |type, name| name if %i[key keyreq].include?(type) }
        stream_keys = stream_params.filter_map { |type, name| name if %i[key keyreq].include?(type) }
        missing_keys = builder_keys - stream_keys
        assert_empty missing_keys,
                     "Keyword parameters on WorksheetBuilder##{method_name} missing from StreamWriter##{method_name}: #{missing_keys.inspect}"
        next
      end

      # Ensure required, optional, and keyword parameters match
      builder_sig = builder_params.select { |param| %i[req opt key keyreq].include?(param.first) }
      stream_sig = stream_params.select { |param| %i[req opt key keyreq].include?(param.first) }

      assert_equal normalize_sig.call(builder_sig), normalize_sig.call(stream_sig),
                   "Parameter signature mismatch for method :#{method_name} (Builder: #{builder_sig.inspect}, Stream: #{stream_sig.inspect})"
    end

    # Ensure WorksheetProxy methods that define explicit parameters match WorksheetBuilder
    common_proxy_methods = (Xlsxrb::WorksheetBuilder.public_instance_methods(false).reject { |m| m.to_s.include?("__RBS_TEST_") } &
                            Xlsxrb::StreamWriter::WorksheetProxy.public_instance_methods(false).reject { |m| m.to_s.include?("__RBS_TEST_") })
    common_proxy_methods.each do |method_name|
      proxy_params = Xlsxrb::StreamWriter::WorksheetProxy.instance_method(method_name).parameters
      # Skip generic `...` delegators ([[:rest, :*], [:keyrest, :**], [:block, :&]])
      next if proxy_params.any? { |type, _| type == :rest }

      builder_params = Xlsxrb::WorksheetBuilder.instance_method(method_name).parameters
      builder_sig = builder_params.select { |param| %i[req opt key keyreq].include?(param.first) }
      proxy_sig = proxy_params.select { |param| %i[req opt key keyreq].include?(param.first) }

      assert_equal normalize_sig.call(builder_sig), normalize_sig.call(proxy_sig),
                   "WorksheetProxy##{method_name} signature mismatch with WorksheetBuilder##{method_name}"
    end
  end

  def test_workbook_builder_and_stream_writer_symmetry
    wb_lifecycle_methods = %i[sheets]
    # StreamWriter has no sheet-level methods of its own: a sheet is written through its WorksheetProxy.
    sw_exempt = %i[
      cleanup!
      close
      compression_level
      current_sheet
      internal_sheet_setup
      shared_strings?
      start_sheet_entry
    ]

    wb_methods = Xlsxrb::WorkbookBuilder.public_instance_methods(false).reject { |m| m.to_s.include?("__RBS_TEST_") } - wb_lifecycle_methods
    sw_methods = Xlsxrb::StreamWriter.public_instance_methods(false).reject { |m| m.to_s.include?("__RBS_TEST_") }

    missing_in_stream = wb_methods - sw_methods
    assert_empty missing_in_stream,
                 "Workbook-level methods in WorkbookBuilder missing from StreamWriter: #{missing_in_stream.inspect}"

    missing_in_builder = (sw_methods - sw_exempt) - wb_methods
    assert_empty missing_in_builder,
                 "Workbook-level methods in StreamWriter missing from WorkbookBuilder: #{missing_in_builder.inspect}"

    wb_methods.each do |method_name|
      wb_params = Xlsxrb::WorkbookBuilder.instance_method(method_name).parameters
      sw_params = Xlsxrb::StreamWriter.instance_method(method_name).parameters

      wb_req_count = wb_params.count { |type, _| type == :req }
      sw_req_count = sw_params.count { |type, _| type == :req }
      assert_equal wb_req_count, sw_req_count,
                   "Required parameter count mismatch on WorkbookBuilder##{method_name} vs StreamWriter##{method_name}"

      wb_keys = wb_params.filter_map { |type, name| name if %i[key keyreq].include?(type) }.sort
      sw_keys = sw_params.filter_map { |type, name| name if %i[key keyreq].include?(type) }.sort
      assert_equal wb_keys, sw_keys,
                   "Keyword parameter mismatch on WorkbookBuilder##{method_name} vs StreamWriter##{method_name}"
    end
  end

  def test_defined_name_inmemory_and_streaming_xml_parity
    author_defined_names = lambda do |w|
      w.sheet("Master's Data") do |s|
        s.row(["Category"])
        s.row(["Alpha"])
        s.defined_name("GLOBAL_RANGE", range: "A2:A10")
        s.defined_name("COORDS_RANGE", columns: 0, rows: 2..5)
        s.defined_name("LOCAL_RANGE", "A2:A10", scope: "Master's Data")
      end
      # Workbook-level defined name after sheet block must remain global (no localSheetId leak)
      w.defined_name("WORKBOOK_CONST", "0.08")
    end

    mem_doc = Xlsxrb.build(&author_defined_names)
    mem_bytes = Xlsxrb.write(mem_doc)

    stream_io = StringIO.new
    Xlsxrb.write(stream_io, &author_defined_names)
    stream_bytes = stream_io.string.b

    mem_wb_xml = Xlsxrb::Ooxml::Reader.new(mem_bytes).raw_entry("xl/workbook.xml")
    stream_wb_xml = Xlsxrb::Ooxml::Reader.new(stream_bytes).raw_entry("xl/workbook.xml")

    mem_dn = mem_wb_xml[%r{<definedNames>.*</definedNames>}m]
    stream_dn = stream_wb_xml[%r{<definedNames>.*</definedNames>}m]

    assert_not_nil mem_dn
    assert_equal mem_dn, stream_dn,
                 "In-memory and streaming definedNames XML must be identical"
  end

  def test_sheet_reader_query_interface_symmetry
    # Expected common query methods on both in-memory Elements::Worksheet and StreamSheet
    expected_query_methods = %i[
      each
      name
      state
      hidden?
      visible?
      very_hidden?
      tab_color
      ignored_errors
      phonetic_properties
      code_name
      fit_to_page?
      full_calculation_on_load?
      sheet_calculation_properties
      background_image
    ]

    elem_methods = Xlsxrb::Elements::Worksheet.public_instance_methods(true)
    stream_methods = Xlsxrb::StreamSheet.public_instance_methods(true)

    expected_query_methods.each do |m|
      assert_include elem_methods, m, "Elements::Worksheet must implement #{m}"
      assert_include stream_methods, m, "StreamSheet must implement #{m}"
    end

    # Architectural invariant: StreamSheet intentionally does not support []
    # to avoid misleading users about O(1) random coordinate access on streaming sheets.
    # Users must explicitly call #load to get an Elements::Worksheet for [] indexing.
    assert_include elem_methods, :[], "Elements::Worksheet provides random coordinate access with []"
    assert_not_include stream_methods, :[], "StreamSheet intentionally does not define [] without explicit #load"
  end

  def test_roundtrip_lossless_contract_inmemory_and_streaming
    Tempfile.create(["contract_symmetry", ".xlsx"]) do |f|
      test_data = [
        ["Product", "Quantity", "Price", "Available"],
        ["Espresso Machine", 12, 599.95, true],
        ["Coffee Beans", 150, 18.50, false]
      ]

      # 1. Write via streaming
      Xlsxrb.write(f.path) do |w|
        w.sheet("Inventory") do |s|
          test_data.each { |r| s.row(r) }
        end
      end

      # 2. Read via in-memory
      wb_mem = Xlsxrb.load(f.path)
      ws_mem = wb_mem.sheet(0)
      mem_rows = ws_mem.rows.map { |r| r.cells.map(&:value) }
      assert_equal test_data, mem_rows

      # 3. Read via streaming
      stream_rows = []
      Xlsxrb.read(f.path) do |sheet|
        sheet.each { |r| stream_rows << r.values }
      end
      assert_equal test_data, stream_rows
    end
  end

  def test_sheet_builder_explicit_keyword_arguments_symmetry
    # 1. In-memory build
    mem_wb = Xlsxrb.build do |b|
      b.sheet("Sheet1", state: :visible, tab_color: "FF0000", code_name: "Code1") do |s|
        s.row([1, 2])
      end
      b.sheet("Sheet2", state: :hidden, tab_color: "00FF00", code_name: "Code2") do |s|
        s.row([3, 4])
      end
    end
    assert_equal :visible, mem_wb.sheet(0).state
    assert_equal :hidden, mem_wb.sheet(1).state

    # 2. Streaming write
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("Sheet1", state: :visible, tab_color: "FF0000", code_name: "Code1") do |s|
        s.row([1, 2])
      end
      w.sheet("Sheet2", state: :hidden, tab_color: "00FF00", code_name: "Code2") do |s|
        s.row([3, 4])
      end
    end
    stream_wb = Xlsxrb.load(StringIO.new(io.string))
    assert_equal :visible, stream_wb.sheet(0).state
    assert_equal :hidden, stream_wb.sheet(1).state
  end

  # ADR 0058: commands that add rows return nothing in both modes; only << returns the receiver.
  def test_row_commands_return_nil_in_both_modes
    results = {}
    collect = lambda do |mode, s|
      results[mode] = {
        row: s.row([1]),
        skip_rows: s.skip_rows,
        group_rows_block: s.group_rows { s.row([2]) },
        append: (s << [3]).equal?(s)
      }
    end
    Xlsxrb.build { |w| w.sheet("S") { |s| collect.call(:build, s) } }
    Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| collect.call(:stream, s) } }

    expected = { row: nil, skip_rows: nil, group_rows_block: nil, append: true }
    assert_equal({ build: expected, stream: expected }, results)
  end

  # ADR 0058: a write the stream cannot make in order is an error. Rows that are written cannot be grouped.
  def test_group_rows_by_index_groups_built_rows_and_raises_in_a_stream
    built = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        assert_nil(s.group_rows(0..0))
      end
    end
    assert_equal(1, built.sheet(0).rows[0].outline_level)

    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("S") do |s|
        s.row([1])
        # The signature of group_rows on a stream sheet requires the block, so RBS runtime checks reject these calls first.
        unless defined?(RBS::Test)
          error = assert_raises(ArgumentError) { s.group_rows(0..0) }
          assert_match(/\Agroup_rows needs a block on a stream writer/, error.message)
          assert_raises(ArgumentError) { s.group_rows(outline_level: 1) }
        end
        s.group_rows(outline_level: 1) { s.row([2]) }
      end
    end
    assert_equal([nil, 1], Xlsxrb.load(StringIO.new(io.string)).sheet(0).rows.map(&:outline_level))
  end

  def test_sheet_properties_unknown_keywords_raise_in_both_modes
    run_both = lambda do |&blk|
      mem_err = assert_raise(ArgumentError) { Xlsxrb.build(&blk) }
      stream_err = assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new, &blk) }
      [mem_err, stream_err]
    end

    errs = run_both.call { |w| w.sheet("Summary", sheet_calculation_properties: { full_calculation_on_load: true }) }
    errs.each { |e| assert_match(/unknown keyword: :sheet_calculation_properties for Xlsxrb::Elements::SheetProperties/, e.message) }

    errs2 = run_both.call do |w|
      w.sheet("Summary") { |s| s.sheet_properties(unknown_option: true) }
    end
    errs2.each { |e| assert_match(/unknown keyword: :unknown_option for Xlsxrb::Elements::SheetProperties/, e.message) }

    # Invalid setter assignment fails without clobbering previously valid sheet_properties.
    wb = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.sheet_properties(tab_color: "FF112233")
        assert_raise(ArgumentError) { s.sheet_properties = { unknown_option: true } }
      end
    end
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FF112233"), wb.sheet("S").sheet_properties.tab_color

    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("S") do |s|
        s.sheet_properties(tab_color: "FF112233")
        assert_raise(ArgumentError) { s.sheet_properties = { unknown_option: true } }
      end
    end
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FF112233"), Xlsxrb.load(StringIO.new(io.string)).sheet("S").sheet_properties.tab_color
  end

  # DSL methods that intentionally pass through open/escape-hatch options or delegate via **opts.
  OPEN_KWARGS_DSL_ALLOWLIST = %i[
    array_formula
    cell_error
    cell_style
    formula
    rich_text
    shared_formula
    sheet
    style
  ].freeze

  def test_metadata_dsl_unknown_keywords_raise_in_both_modes
    omit "Passes unknown keywords rejected by RBS::Test runtime hooks before method validation" if defined?(RBS::Test)

    run_both = lambda do |&blk|
      mem_err = assert_raise(ArgumentError) { Xlsxrb.build(&blk) }
      stream_err = assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new, &blk) }
      [mem_err, stream_err]
    end

    workbook_calls = {
      core_properties: ->(w) { w.core_properties(__unknown_option__: true) },
      app_properties: ->(w) { w.app_properties(__unknown_option__: true) },
      workbook_properties: ->(w) { w.workbook_properties(__unknown_option__: true) },
      workbook_view: ->(w) { w.workbook_view(__unknown_option__: true) },
      calculation_properties: ->(w) { w.calculation_properties(__unknown_option__: true) },
      workbook_protection: ->(w) { w.workbook_protection(__unknown_option__: true) },
      default_font: ->(w) { w.default_font(__unknown_option__: true) }
    }

    workbook_calls.each do |name, fn|
      errs = run_both.call do |w|
        fn.call(w)
        w.sheet("S") { |s| s.row([1]) }
      end
      errs.each do |err|
        assert_match(/unknown keyword: :__unknown_option__/, err.message, "Workbook DSL ##{name} must reject unknown keywords")
      end
    end

    worksheet_calls = {
      sheet_view: ->(s) { s.sheet_view(__unknown_option__: true) },
      sheet_format: ->(s) { s.sheet_format(__unknown_option__: true) },
      sheet_calculation_properties: ->(s) { s.sheet_calculation_properties(__unknown_option__: true) },
      sheet_protection: ->(s) { s.sheet_protection(__unknown_option__: true) },
      page_setup: ->(s) { s.page_setup(__unknown_option__: true) },
      header_footer: ->(s) { s.header_footer(__unknown_option__: true) },
      print_options: ->(s) { s.print_options(__unknown_option__: true) },
      outline_properties: ->(s) { s.outline_properties(__unknown_option__: true) },
      data_validation: ->(s) { s.data_validation("A1:A2", __unknown_option__: true) },
      ignored_error: ->(s) { s.ignored_error("A1", __unknown_option__: true) },
      protected_range: ->(s) { s.protected_range("R", "A1:B2", __unknown_option__: true) },
      sparkline_group: ->(s) { s.sparkline_group(sparklines: [{ formula: "A1:B1", sqref: "C1" }], __unknown_option__: true) },
      sort_state: ->(s) { s.sort_state("A1:B2", [], __unknown_option__: true) },
      chart: ->(s) { s.chart(:bar, __unknown_option__: true) },
      conditional_format: ->(s) { s.conditional_format("A1:A2", type: :cell_is, __unknown_option__: true) },
      table: ->(s) { s.table("A1:B2", columns: %w[A B], __unknown_option__: true) },
      pivot_table: ->(s) { s.pivot_table("Data!A1:B2", row_fields: [0], data_fields: [{ field: 1 }], __unknown_option__: true) },
      image: ->(s) { s.image(KitchenSinkWorkbook::MINIMAL_PNG, __unknown_option__: true) },
      shape: ->(s) { s.shape(preset: :rect, __unknown_option__: true) }
    }

    worksheet_calls.each do |name, fn|
      run_both.call { |w| w.sheet("S") { |s| fn.call(s) } }.each do |err|
        assert_match(/unknown keyword: :__unknown_option__/, err.message, "Worksheet DSL ##{name} must reject unknown keywords")
      end
    end

    # Setters must validate before mutating, preserving earlier valid settings.
    setter_checks = [
      [:core_properties=, { creator: "Alice" }, ->(w) { w.core_properties.creator }, "Alice"],
      [:app_properties=, { company: "Acme" }, ->(w) { w.app_properties.company }, "Acme"],
      [:workbook_properties=, { code_name: "WB1" }, ->(w) { w.workbook_properties.code_name }, "WB1"],
      [:workbook_view=, { tab_ratio: 700 }, lambda(&:tab_ratio), 700],
      [:calculation_properties=, { full_calculation_on_load: true }, lambda(&:full_calculation_on_load?), true],
      [:workbook_protection=, { lock_structure: true }, ->(w) { w.workbook_protection.lock_structure? }, true]
    ]
    setter_checks.each do |setter, valid_opts, reader_fn, expected|
      mem_wb = Xlsxrb.build do |b|
        b.public_send(setter, valid_opts)
        assert_raise(ArgumentError) { b.public_send(setter, { __unknown_option__: true }) }
        b.sheet("S") { |s| s.row([1]) }
      end
      assert_equal expected, reader_fn.call(mem_wb)

      io = StringIO.new
      Xlsxrb.write(io) do |w|
        w.public_send(setter, valid_opts)
        assert_raise(ArgumentError) { w.public_send(setter, { __unknown_option__: true }) }
        w.sheet("S") { |s| s.row([1]) }
      end
      assert_equal expected, reader_fn.call(Xlsxrb.load(StringIO.new(io.string)))
    end

    sheet_setter_checks = [
      [:sheet_view=, { show_grid_lines: false }, ->(s) { s.sheet_view.show_grid_lines? }, false],
      [:sheet_format=, { default_row_height: 24.0 }, ->(s) { s.sheet_format.default_row_height }, 24.0],
      [:sheet_calculation_properties=, { full_calculation_on_load: true }, lambda(&:full_calculation_on_load?), true],
      [:sheet_protection=, { sheet: true }, ->(s) { s.sheet_protection.sheet? }, true],
      [:page_setup=, { orientation: :landscape }, ->(s) { s.page_setup.orientation }, :landscape],
      [:header_footer=, { odd_header: "&CTitle" }, ->(s) { s.header_footer.odd_header }, "&CTitle"],
      [:print_options=, { grid_lines: true }, ->(s) { s.print_options.grid_lines? }, true],
      [:outline_properties=, { summary_below: false }, ->(s) { s.outline_properties.summary_below? }, false],
      [:sort_state=, { ref: "A1:B2", conditions: [] }, ->(s) { s.sort_state.ref }, "A1:B2"]
    ]
    sheet_setter_checks.each do |setter, valid_opts, reader_fn, expected|
      mem_wb = Xlsxrb.build do |b|
        b.sheet("S") do |s|
          s.auto_filter = "A1:B2" if setter == :sort_state=
          s.public_send(setter, valid_opts)
          assert_raise(ArgumentError) { s.public_send(setter, { __unknown_option__: true }) }
          s.row([1])
        end
      end
      assert_equal expected, reader_fn.call(mem_wb.sheet("S"))

      io = StringIO.new
      Xlsxrb.write(io) do |w|
        w.sheet("S") do |s|
          s.auto_filter = "A1:B2" if setter == :sort_state=
          s.public_send(setter, valid_opts)
          assert_raise(ArgumentError) { s.public_send(setter, { __unknown_option__: true }) }
          s.row([1])
        end
      end
      assert_equal expected, reader_fn.call(Xlsxrb.load(StringIO.new(io.string)).sheet("S"))
    end

    # Guard against introducing new **opts builder methods without strict validation or allowlisting.
    verified_strict = workbook_calls.keys + worksheet_calls.keys + %i[sheet_properties]
    [Xlsxrb::WorkbookBuilder, Xlsxrb::WorksheetBuilder, Xlsxrb::StreamWriter].each do |klass|
      keyrest_methods = klass.public_instance_methods(false).select do |m|
        next false if m.to_s.include?("__RBS_TEST_")

        params = klass.instance_method(m).parameters
        params.any? { |t, _| t == :keyrest } && params.none? { |t, _| t == :rest }
      end
      unclassified = keyrest_methods - verified_strict - OPEN_KWARGS_DSL_ALLOWLIST
      assert_empty unclassified, "#{klass} has **opts methods not covered by strict validation or OPEN_KWARGS_DSL_ALLOWLIST: #{unclassified.inspect}"
    end

    assert_empty(
      Xlsxrb::Elements::SparklineGroup.const_get(:VALUE_ATTRIBUTES, false) - Xlsxrb::DslHelpers::SPARKLINE_GROUP_KEYS,
      "DslHelpers::SPARKLINE_GROUP_KEYS must cover all Elements::SparklineGroup value attributes"
    )
  end

  def test_ruby_lsp_completions_match_public_api
    listener = RubyLsp::Xlsxrb::CompletionListener
    assert_equal listener::CLASS_NAMES.keys.sort, listener::ITEMS_BY_TYPE.keys.sort

    listener::ITEMS_BY_TYPE.each do |type, items|
      klass = Object.const_get(listener::CLASS_NAMES.fetch(type))
      public_methods = klass.public_instance_methods(true).map(&:to_s)
      labels = items.map { |item| item[:label] }

      assert_equal labels.uniq, labels, "Duplicate completion labels in #{type}"
      stale = labels - public_methods
      assert_empty stale, "Stale completion labels in #{type} (#{klass}): #{stale.inspect}"
    end

    chart_internal = %w[options]
    chart_actual = Xlsxrb::ChartBuilder.public_instance_methods(false).map(&:to_s)
                                       .reject { |m| m.include?("__with__RBS_TEST_") || m.include?("__without__RBS_TEST_") } - chart_internal
    chart_listed = listener::CHART_BUILDER_ITEMS.map { |i| i[:label] }
    assert_empty chart_actual - chart_listed, "ChartBuilder methods missing from Ruby LSP completions: #{(chart_actual - chart_listed).inspect}"

    style_internal = %w[
      alignment= border= border_props fill= fill_pattern= fill_props
      font= font_props name protection= register_with same_format? with_number_format
    ]
    style_actual = Xlsxrb::StyleBuilder.public_instance_methods(false).map(&:to_s)
                                       .reject { |m| m.include?("__with__RBS_TEST_") || m.include?("__without__RBS_TEST_") } - style_internal
    style_listed = listener::STYLE_BUILDER_ITEMS.map { |i| i[:label] }
    assert_empty style_actual - style_listed, "StyleBuilder methods missing from Ruby LSP completions: #{(style_actual - style_listed).inspect}"

    [
      [Xlsxrb::TableBuilder, listener::TABLE_BUILDER_ITEMS, %w[to_h]],
      [Xlsxrb::DataValidationBuilder, listener::DATA_VALIDATION_BUILDER_ITEMS, %w[to_h]],
      [Xlsxrb::ConditionalFormatBuilder, listener::CONDITIONAL_FORMAT_BUILDER_ITEMS, %w[to_h]]
    ].each do |klass, items, internal|
      actual = klass.public_instance_methods(false).map(&:to_s)
                    .reject { |m| m.include?("__with__RBS_TEST_") || m.include?("__without__RBS_TEST_") } - internal
      listed = items.map { |i| i[:label] }
      assert_empty actual - listed, "#{klass} methods missing from Ruby LSP completions: #{(actual - listed).inspect}"
    end
  end

  def test_void_typed_worksheet_dsl_commands_return_nil_in_both_modes
    png = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*").freeze

    exercise = lambda do |sheet|
      assert_nil(sheet.row([1, 2, 3, 4]))
      sheet.row([5, 6, 7, 8])
      assert_nil(sheet.merge("A1:B1"))
      assert_nil(sheet.hyperlink("A1", "https://example.com"))
      assert_nil(sheet.image(png, extension: "png", from_column: 5, from_row: 0, to_column: 6, to_row: 2))
      assert_nil(sheet.header_footer_image(png, position: :left_header, extension: "png"))
      assert_nil(sheet.table("A3:B4", name: "VoidTbl", columns: %w[C1 C2], header_row_count: 0))
      assert_nil(sheet.shape(preset: :rect, text: "ok", from_column: 5, from_row: 3, to_column: 6, to_row: 4))
      assert_nil(sheet.data_validation("C1:C2", list: %w[A B]))
      assert_nil(sheet.conditional_format("D1:D2", type: :cell_is, operator: :greater_than, formulas: "0", priority: 1, fill_color: "FFDBEAFE"))
      assert_nil(sheet.row_break(1))
      assert_nil(sheet.column_break(1))
      assert_nil(sheet.sparkline_group(sparklines: [{ sqref: "E1", formula: "S!A1:B1" }]))
      assert_nil(sheet.ignored_error("A1", number_stored_as_text: true))
      assert_nil(sheet.protected_range("R1", "A1:B1"))
      assert_nil(sheet.cell_watch("A1"))
      assert_nil(sheet.pivot_table("Data!A1:B3", row_fields: ["k"], data_fields: ["v"], destination: "H1"))
      assert_nil(sheet.defined_name("local_name", "S!$A$1"))
    end
    whole = lambda do |workbook|
      assert_nil(workbook.default_font("Arial", 12, bold: true))
      assert_nil(workbook.defined_name("workbook_name", "S!$A$1"))
      assert_nil(workbook.custom_property("key", "value"))
      workbook.sheet("Data") { |sheet| [%w[k v], ["a", 1], ["b", 2]].each { |values| sheet.row(values) } }
      workbook.sheet("S", &exercise)
    end

    # A row that fills the buffer of a stream, which is then written.
    long = ->(workbook) { workbook.sheet("Long") { |sheet| 3.times { assert_nil(sheet.row(["x" * 30_000] * 2)) } } }

    [whole, long].each do |fill|
      Xlsxrb.build(&fill)
      Xlsxrb.write(StringIO.new, &fill)
    end
  end

  test "a first sheet that the workbook does not have is rejected by a stream and when a built workbook is written" do
    define = ->(index) { ->(w) { w.sheet("S") && w.workbook_view(first_sheet_index: index) } }
    built = nil
    capture_warnings { built = Xlsxrb.build(&define.call(5)) }
    [-> { Xlsxrb.write(&define.call(5)) }, -> { Xlsxrb.write(built) }].each do |mode|
      assert_equal("First sheet index 5 out of bounds", assert_raise(ArgumentError, &mode).message)
    end
    assert_nothing_raised { [Xlsxrb.write(&define.call(0)), Xlsxrb.write(Xlsxrb.build(&define.call(0)))] }
  end
end
