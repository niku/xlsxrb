# frozen_string_literal: true

require "test_helper"
require "xlsxrb"
require "stringio"

# A Symbol given for a text in the caller's words is held as a String, and one given for a word that Excel or the
# specification fixes is not taken for it (ADR 0069).
class SymbolsTest < Test::Unit::TestCase
  E = Xlsxrb::Elements
  PNG = "\x89PNG\r\n\x1A\n".b.freeze
  HASH = ["a" * 64].pack("m0").freeze
  LEAST = {
    Cell: { row_index: 0, column_index: 0 }, Formula: { expression: "A1" }, Image: { filename: "a.png" },
    DimensionBounds: { min_row: 0, max_row: 0, min_column: 0, max_column: 0 }, Worksheet: { name: "S" }, Column: { index: 0 }
  }.freeze
  SERIES = [{ values: "S!$B$2:$B$3" }].freeze
  PIVOT = { source_ref: "S!A1:C3", destination: "F5", row_fields: [2], data_fields: [{ field: 1 }], field_names: %w[h1 h2 h3] }.freeze

  sheet = {} #: Hash[String, untyped]
  sheet["row"] = ["text", ->(s, v) { s.row([1, v, "x"]) }]
  sheet["row with a style"] = ["text", ->(s, v) { s.row([1, v], row_style: { bold: true }) }]
  { formula: {}, array_formula: { ref: "A4:A4" }, shared_formula: { ref: "A4:A4", shared_index: 0 } }.each do |method, options|
    sheet[method] = ["A2", ->(s, v) { s.row([Xlsxrb.public_send(method, v, **options)]) }]
  end
  sheet["cached_value"] = ["text", ->(s, v) { s.row([Xlsxrb.formula("A2", cached_value: v)]) }]
  %i[author author_id].each do |key|
    sheet["threaded_comment #{key}"] = ["me", ->(s, v) { s.threaded_comment("A1", "t", id: "{11111111-2222-3333-4444-555555555555}", created: Time.utc(2027), key => v) }]
  end
  sheet["dynamic filter"] = ["2027-01-01T00:00:00", ->(s, v) { (s.auto_filter = "A1:C3") && s.filter_column(1, { dynamic_filter: { type: :today, value_iso: v } }) }]
  sheet["sort_state"] = ["x,y", ->(s, v) { s.sort_state("A1:C3", [{ ref: "A2:A3", custom_list: v }]) }]
  sheet["security_descriptor"] = ["O:WDG:WDD:(A;;CC;;;WD)", ->(s, v) { s.protected_range("r", "A1:A2", security_descriptor: v) }]
  %i[hash_value salt_value].each do |key|
    sheet["protected_range #{key}"] = [HASH, ->(s, v) { s.protected_range("r", "A1:A2", algorithm_name: "SHA-512", hash_value: HASH, salt_value: HASH, spin_count: 9, key => v) }]
    sheet["sheet_protection #{key}"] = [HASH, ->(s, v) { s.sheet_protection(algorithm_name: "SHA-512", hash_value: HASH, salt_value: HASH, spin_count: 9, key => v) }]
  end
  sheet["sheet_protection legacy_password_hash"] = ["ABCD", ->(s, v) { s.sheet_protection(legacy_password_hash: v) }]
  %i[odd_header odd_footer even_header even_footer first_header first_footer].each do |key|
    sheet["header_footer #{key}"] = ["text", ->(s, v) { s.header_footer(different_first: true, different_odd_even: true, key => v) }]
  end
  sheet["page_setup"] = ["297mm", ->(s, v) { s.page_setup(paper_height: v, paper_width: v) }]
  sheet["print_titles columns"] = ["A:B", ->(s, v) { s.print_titles(columns: v) }]
  sheet["print_titles column"] = ["B", ->(s, v) { s.print_titles(columns: v) }]
  sheet["conditional_format"] = ["Arial", ->(s, v) { s.conditional_format("A1:A3", type: :expression, formulas: ["A1>1"], font_name: v) }]
  sheet["image filename"] = ["a.png", ->(s, v) { s.image(PNG, filename: v) }]
  sheet["background_image filename"] = ["a.png", ->(s, v) { s.background_image = { data: PNG, filename: v } }]
  %i[name title description macro].each do |key|
    sheet["image #{key}"] = ["text", ->(s, v) { s.image(PNG, key => v) }]
    sheet["shape #{key}"] = ["text", ->(s, v) { s.shape(text: "t", key => v) }]
  end
  %i[name frame_title description frame_macro].each { |key| sheet["chart #{key}"] = ["text", ->(s, v) { s.chart(type: :line, series: SERIES, key => v) }] }
  %i[categories_cache name_cache].each do |key|
    sheet["chart #{key}"] = ["text", ->(s, v) { s.chart(type: :line, series: [{ values: "Gone!$B$2:$B$3", categories: "Gone!$A$2:$A$3", name: "Gone!$B$1", key => [v] }]) }]
  end
  %i[name caption].each { |key| sheet["pivot_table page_fields #{key}"] = ["text", ->(s, v) { s.pivot_table(**PIVOT, page_fields: [{ field: 0, key => v }]) }] }
  sheet["pivot_table field_attrs"] = ["text", ->(s, v) { s.pivot_table(**PIVOT, field_attrs: { 0 => { name: v } }) }]
  sheet["shape text_link"] = ["$A$1", ->(s, v) { s.shape(text: "t", text_link: v) }]
  %i[name east_asian_font complex_script_font symbol_font bookmark].each { |key| sheet["shape font #{key}"] = ["Arial", ->(s, v) { s.shape(text: "t", font: { key => v }) }] }
  sheet["shape paragraphs"] = ["text", ->(s, v) { s.shape(paragraphs: [{ text: v }, { runs: [{ text: v }] }]) }]
  sheet["shape bullet"] = ["Arial", ->(s, v) { s.shape(text: "t", paragraph_properties: { bullet: { type: :character, character: v, font_name: v } }) }]
  sheet["shape adjust_values"] = ["val 5000", ->(s, v) { s.shape(text: "t", adjust_values: [{ name: "adj", formula: v }]) }]
  IN_A_SHEET = sheet.freeze

  book = {} #: Hash[String, untyped]
  book["workbook_properties"] = ["code", ->(w, v) { w.workbook_properties(code_name: v) }]
  %i[title subject creator keywords description last_modified_by category content_status revision].each { |key| book["core_properties #{key}"] = ["7", ->(w, v) { w.core_properties(key => v) }] }
  %i[app_name manager company hyperlink_base app_version].each { |key| book["app_properties #{key}"] = ["16.0300", ->(w, v) { w.app_properties(key => v) }] }
  book["custom_property"] = ["link", ->(w, v) { w.custom_property("p", "x", link_target: v) }]
  %i[legacy_password_hash legacy_revisions_password_hash].each { |key| book["workbook_protection #{key}"] = ["ABCD", ->(w, v) { w.workbook_protection(lock_structure: true, key => v) }] }
  book["style font_name"] = ["Arial", ->(w, v) { w.style("s", font_name: v) }]
  book["style font"] = ["Arial", ->(w, v) { w.style("s", font: { name: v }) }]
  book["sheet_properties"] = ["code", lambda { |w, v|
    w.sheet("T") do |s|
      s.sheet_properties(code_name: v)
      s.row([1])
    end
  }]
  IN_A_WORKBOOK = book.freeze

  # A call with a word that Excel or the specification fixes.
  FIXED = {
    "number format" => ["0.0", ->(w, v) { w.style("s", number_format: v) }],
    "color" => ["FF0000", ->(w, v) { w.style("s", font_color: v) }],
    "language" => ["en-US", ->(w, v) { w.core_properties(language: v) }],
    "hash algorithm" => ["SHA-512", ->(w, v) { w.workbook_protection(lock_structure: true, algorithm_name: v, hash_value: HASH, salt_value: HASH, spin_count: 9) }],
    "character set" => ["windows-1252", ->(w, v) { w.workbook_protection(lock_structure: true, legacy_password_hash: "ABCD", workbook_password_character_set: v) }],
    "scope" => ["S", ->(w, v) { w.sheet("S") && w.defined_name("n", "S!$A$1", scope: v) }],
    "pivot style" => ["PivotStyleLight16", ->(w, v) { w.sheet("S") { |s| ROWS.call(s) && s.pivot_table(**PIVOT, style_info: v) } }],
    "content type" => ["image/png", ->(w, v) { w.sheet("S") { |s| s.image(PNG, content_type: v) } }],
    "provider" => ["AD", ->(w, v) { w.sheet("S") { |s| s.threaded_comment("A1", "t", author: "a", provider_id: v) } }],
    "adjust value" => ["adj", ->(w, v) { w.sheet("S") { |s| s.shape(text: "t", adjust_values: [{ name: v, formula: "val 5000" }]) } }],
    "language of a font" => ["en-US", ->(w, v) { w.sheet("S") { |s| s.shape(text: "t", font: { language: v }) } }],
    "number format of an axis" => ["0.0", ->(w, v) { w.sheet("S") { |s| ROWS.call(s) && s.chart(type: :line, series: SERIES, value_axis: { number_format: v }) } }]
  }.freeze
  ROWS = ->(s) { [%w[h1 h2 h3], ["a", 1, 2], ["b", 3, 4]].each { |row| s.row(row) } }

  setup { omit("the signatures of the constructors take a String") if defined?(RBS::Test) }

  # The workbooks that +define+ makes in a build and in a stream, as they are loaded.
  def made(&)
    built = Xlsxrb.build(&)
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(Xlsxrb.write(&)))]
  end

  calls = IN_A_SHEET.transform_values { |text, call| [text, ->(w, v) { w.sheet("S") { |s| ROWS.call(s) && call.call(s, v) } }] }
  calls.merge!(IN_A_WORKBOOK.transform_values do |text, call|
    [text, lambda { |w, v|
      call.call(w, v)
      w.sheet("S") { |s| ROWS.call(s) }
    }]
  end)
  calls.each do |name, (text, call)|
    test "#{name} holds a Symbol as a String" do
      expected = made { |w| call.call(w, text) }
      given = made { |w| call.call(w, text.to_sym) }
      assert_equal(expected, given)
      assert_equal(given[0], given[1])
    end
  end

  test "new and with of a value object hold a Symbol as a String" do
    checked = 0
    Xlsxrb::DslHelpers.const_get(:GIVEN_TYPES).each do |klass, types|
      least = LEAST.fetch(klass.name.split("::").last.to_sym, {})
      types.each do |name, (_category, kinds)|
        next if !kinds.include?(:string) || (klass == E::ConditionalFormat && name == :font_name)

        held = ->(object) { object.respond_to?(name) ? object.public_send(name) : object.to_h[name] }
        assert_equal("ABCD", held.call(klass.new(**least, name => :ABCD)), "#{klass}.new(#{name}:)")
        assert_equal("ABCD", held.call(klass.new(**least).with(name => :ABCD)), "#{klass}#with(#{name}:)")
        checked += 1
      end
    end
    assert_operator(checked, :>, 65)
  end

  test "the parts of a chart, a cell, and a formula hold a Symbol as a String" do
    assert_equal("note", E::Chart.new(type: :line, name: :note).name)
    assert_equal(["a", nil, 1], E::ChartSeries.new(categories_cache: [:a, nil, 1]).categories_cache)
    assert_equal("a", E::Cell.new(row_index: 0, column_index: 0, value: :a).value)
    assert_equal("a", E::Cell.new(row_index: 0, column_index: 0).with(value: :a).value)
    assert_equal("a", E::Formula.new(expression: "A1", cached_value: :a).cached_value)
    assert_equal("a", E::ValidationError.new(message: :a).message)
    assert_equal("image/jpeg", E::Image.new(filename: "a.png").with(filename: :"a.jpg").content_type)
    assert_equal("a", E::HeaderFooter.new(odd_header: :a).odd_header)
  end

  test "a part that is given as a Hash holds a Symbol as a String" do
    workbook = E::Workbook.new(sheets: [E::Worksheet.new(name: "S", header_footer: { odd_header: :title })], core_properties: { title: :note })
    assert_equal(%w[title note], [workbook.sheets[0].header_footer.odd_header, workbook.core_properties.title])
  end

  FIXED.each do |name, (text, call)|
    test "a Symbol is rejected for the #{name}" do
      [Xlsxrb.method(:build), Xlsxrb.method(:write)].each do |mode|
        assert_raise(ArgumentError) { mode.call { |w| call.call(w, text.to_sym) } }
        assert_nothing_raised do
          mode.call do |w|
            call.call(w, text)
            w.sheet("T")
          end
        end
      end
    end
  end

  test "a Symbol is rejected for a word of a value object that Excel or the specification fixes" do
    fixed = 0
    Xlsxrb::DslHelpers.const_get(:GIVEN_TYPES).each do |klass, types|
      types.each do |name, (_category, kinds)|
        next unless kinds.include?(:word)

        assert_raise(ArgumentError, "#{klass} #{name}") { klass.new(**LEAST.fetch(klass.name.split("::").last.to_sym, {}), name => :zzz) }
        fixed += 1
      end
    end
    assert_operator(fixed, :>, 20)
    assert_raise(ArgumentError) { E::CellError.new(code: :"#N/A") }
  end

  test "a Symbol names a field of a pivot table whose names are given as Symbols" do
    source = { source_ref: "S!A1:C3", destination: "F5" }
    names = %i[h1 h2 h3]
    {
      { field_names: names, row_fields: [:h1], data_fields: [{ field: :h2, base_field: :h3 }] } => [[0], [], [1]],
      { field_names: names, row_fields: ["h1"], column_fields: [:h3], data_fields: ["h2"] } => [[0], [2], [1]],
      { field_names: %w[h1 h2 h3], row_fields: [:h1], data_fields: [:h2] } => [[0], [], [1]],
      { cache: { fields: names.map { |name| { name: name } } }, field_names: names, row_fields: [:h1], data_fields: [:h2] } => [[0], [], [1]]
    }.each do |given, expected|
      made { |w| w.sheet("S") { |s| [%w[h1 h2 h3], ["a", 1, 2], ["b", 3, 4]].each { |row| s.row(row) } && s.pivot_table(**source, **given) } }.each do |workbook|
        pivot = workbook.sheets[0].pivot_tables[0]
        assert_equal(%w[h1 h2 h3], pivot.field_names)
        assert_equal(expected, [pivot.row_fields, pivot.column_fields, pivot.data_fields.map(&:field)])
        assert_equal(["Sum of h2"], pivot.data_fields.map(&:name))
      end
    end
  end

  test "a Symbol in a row is held for what reads the row again" do
    define = lambda do |w|
      w.sheet("S") do |s|
        s.chart(type: :bar, series: [{ values: "S!$B$2:$B$3", categories: "S!$A$2:$A$3", name: "S!$B$1" }])
        s.row(%i[h1 h2 h3])
        s.row([:a, 1, 2])
        s.row(["b", 3, 4])
        s.table("A1:C3", columns: %i[h1 h2 h3])
        s.pivot_table(source_ref: "S!A1:C3", destination: "F5", row_fields: ["h1"], data_fields: ["h2"])
      end
    end
    made(&define).each do |workbook|
      sheet = workbook.sheets[0]
      assert_equal(%w[h1 h2 h3], sheet.rows[0].values)
      assert_equal(%w[h1 h2 h3], sheet.tables[0].columns.map(&:name))
      assert_equal(%w[h1 h2 h3], sheet.pivot_tables[0].field_names)
    end
    texts = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/charts/chart1.xml").scan(%r{<c:pt idx="\d">\s*<c:v>([^<]*)</c:v>}).flatten } }
    [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].each { |bytes| assert_equal(%w[h2 a b 1 3], texts.call(bytes)) }
  end
end
