# frozen_string_literal: true

require "test_helper"

# What 0.5.x warns about, because 0.6.0 changes it. Each warning names the line of the caller.
class DeprecationsTest < Test::Unit::TestCase
  E = Xlsxrb::Elements
  PNG = "\x89PNG\r\n\x1A\n".b.freeze
  REJECTED = "It will raise ArgumentError in version 0.6.0."

  setup { omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test) }

  def assert_quiet
    result = nil
    assert_equal("", capture_warnings { result = yield })
    result
  end

  test "false for the code name of a sheet in a build" do
    assert_deprecated("sheet code_name: takes a String or a Symbol, got false. #{REJECTED}") { Xlsxrb.build { |workbook| workbook.sheet("S", code_name: false) } }
    assert_quiet { [nil, "Code", :Code].each { |name| Xlsxrb.build { |workbook| workbook.sheet("S", code_name: name) } } }
  end

  test "a content type of a background image that is not the one of its data" do
    message = "keyword :content_type for background_image is not written to the file; the data gives \"image/png\". #{REJECTED}"
    [->(block) { Xlsxrb.build { |workbook| workbook.sheet("S", &block) } }, ->(block) { Xlsxrb.write { |workbook| workbook.sheet("S", &block) } }].each do |mode|
      assert_deprecated(message) { mode.call(->(sheet) { sheet.background_image = { data: PNG, content_type: "zzz9" } }) }
      assert_quiet do
        [PNG, { data: PNG }, { data: PNG, content_type: "image/png" }, E::BackgroundImage.new(data: PNG, content_type: "image/jpeg")].each do |image|
          mode.call(->(sheet) { sheet.background_image = image })
        end
      end
    end
  end

  test "a first sheet that a built workbook does not have" do
    define = ->(index) { ->(w) { w.sheet("S") && w.workbook_view(first_sheet_index: index) } }
    [true, false].each do |strict|
      book = assert_deprecated("First sheet index 5 out of bounds. #{REJECTED}") { Xlsxrb.build(strict_excel_mode: strict, &define.call(5)) }
      assert_equal(5, book.workbook_view.first_sheet_index)
      assert_quiet { [0, nil].each { |index| Xlsxrb.build(strict_excel_mode: strict, &define.call(index)) } }
    end
  end

  test "paragraph: of a shape and of its paragraphs warns, and is paragraph_properties:" do
    given = { alignment: :center }
    message = ->(context) { "paragraph: of #{context} is named paragraph_properties:. The old name will raise ArgumentError in version 0.6.0." }
    shape = assert_quiet { E::Shape.new(text: "a", paragraph_properties: given) }
    text = assert_quiet { E::DrawingTextParagraph.new(text: "a", paragraph_properties: given) }
    assert_equal(shape, assert_deprecated(message.call("Elements::Shape")) { E::Shape.new(text: "a", paragraph: given) })
    assert_equal(shape, assert_deprecated(message.call("Elements::Shape")) { E::Shape.new(text: "a").with(paragraph: E::DrawingParagraph.new(**given)) })
    assert_equal(shape, assert_deprecated(message.call("Elements::Shape paragraphs:")) { E::Shape.new(paragraphs: [{ text: "a", paragraph: given }]) })
    assert_equal(text, assert_deprecated(message.call("Elements::DrawingTextParagraph")) { E::DrawingTextParagraph.new(text: "a", paragraph: given) })
    assert_equal(text, assert_deprecated(message.call("Elements::DrawingTextParagraph")) { E::DrawingTextParagraph.new(text: "a").with(paragraph: given) })
    [Xlsxrb.method(:build), ->(&define) { Xlsxrb.load(StringIO.new(Xlsxrb.write(&define))) }].each do |mode|
      shape = ->(&define) { mode.call { |w| w.sheet("S", &define) }.sheets[0].shapes }
      held = assert_quiet { shape.call { |s| s.shape(text: "a", paragraph_properties: given) } }
      assert_equal(:center, held[0].paragraph_properties.alignment)
      assert_equal(held, assert_deprecated(message.call("shape")) { shape.call { |s| s.shape(text: "a", paragraph: given) } })
      assert_equal(held, assert_deprecated(message.call("shape paragraphs:")) { shape.call { |s| s.shape(paragraphs: [{ text: "a", paragraph: given }]) } })
      assert_raise(ArgumentError.new("shape takes paragraph_properties: or paragraph:, its name before 0.5.1, not both")) { shape.call { |s| s.shape(text: "a", paragraph: given, paragraph_properties: given) } }
    end
  end

  test "the String paragraph as a key of a shape and of its paragraphs" do
    given = { "alignment" => :center }
    message = ->(context) { "paragraph: of #{context} is named paragraph_properties:. The old name will raise ArgumentError in version 0.6.0." }
    shape = E::Shape.new(text: "a", paragraph_properties: { alignment: :center })
    entry = { "text" => "a", "paragraph" => given }
    assert_equal(shape, assert_deprecated(message.call("Elements::Shape paragraphs:")) { E::Shape.new(paragraphs: [entry]) })
    assert_equal(shape, assert_deprecated(message.call("Elements::Shape paragraphs:")) { E::Shape.new.with(paragraphs: [entry]) })
    assert_equal(shape, assert_quiet { E::Shape.new(paragraphs: [{ "text" => "a", "paragraph_properties" => given }]) })
    [Xlsxrb.method(:build), ->(&define) { Xlsxrb.load(StringIO.new(Xlsxrb.write(&define))) }].each do |mode|
      held = ->(&define) { mode.call { |w| w.sheet("S", &define) }.sheets[0].shapes[0].paragraph_properties.to_h }
      assert_equal({ alignment: :center }, assert_deprecated(message.call("shape")) { held.call { |s| s.shape(text: "a", "paragraph" => given) } })
      assert_equal({ alignment: :center }, assert_deprecated(message.call("shape paragraphs:")) { held.call { |s| s.shape(paragraphs: [entry]) } })
      assert_equal({ alignment: :center }, assert_quiet { held.call { |s| s.shape(text: "a", "paragraph_properties" => given) } })
    end
  end

  test "the reader paragraph warns, and to_h and a pattern keep the old name in 0.5" do
    shape = E::Shape.new(text: "a", paragraph_properties: { alignment: :center })
    { shape => "Elements::Shape", shape.paragraphs[0] => "Elements::DrawingTextParagraph" }.each do |object, name|
      assert_same(object.paragraph_properties, assert_deprecated("#{name}#paragraph will be removed in version 0.6.0. Use paragraph_properties.") { object.paragraph })
      assert_equal({ text: "a", paragraph: { alignment: :center } }, object.to_h)
      assert_true(object.to_h.frozen?)
      assert_equal(object, assert_quiet { object.class.new(**object.to_h) })
      assert_equal(object, assert_quiet { object.class.new.with(**object.to_h) })
      assert_equal(object.paragraph_properties, object.deconstruct_keys(nil)[:paragraph])
      assert_equal(%i[text paragraph_properties], object.deconstruct_keys(%i[text paragraph_properties]).keys)
      assert_equal({ paragraph: object.paragraph_properties }, object.deconstruct_keys(%i[paragraph]))
    end
    # What to_h and deconstruct_keys give is taken, and gives way to what a caller gives beside it.
    [shape, shape.paragraphs[0], E::Shape.new(text: "a"), E::DrawingTextParagraph.new(text: "a")].each do |object|
      pattern = object.deconstruct_keys(nil).compact.except(:paragraphs)
      assert_equal(object, assert_quiet { object.class.new(**pattern) })
      assert_equal(object, assert_quiet { object.class.new(**object.deconstruct_keys(nil).except(:paragraphs)) })
      assert_equal(object, assert_quiet { object.with(**pattern) })
      right = { alignment: :right }
      changed = assert_quiet { object.with(paragraph_properties: right) }
      [pattern, object.to_h].each { |given| assert_equal(changed, assert_quiet { object.class.new(**given, paragraph_properties: right) }) }
      name = object.class.name.delete_prefix("Xlsxrb::")
      message = "paragraph: of #{name} is named paragraph_properties:. The old name will raise ArgumentError in version 0.6.0."
      assert_equal(changed, assert_deprecated(message) { object.class.new(**pattern, paragraph: right) })
      assert_nil(assert_quiet { object.class.new(**object.to_h, paragraph_properties: nil) }.paragraph_properties)
      # A frozen Hash and a changed copy are the caller's.
      assert_equal(changed, assert_deprecated(message) { object.class.new(text: "a", paragraph: right.freeze) })
    end
    assert_deprecated("paragraph: of Elements::Shape is named paragraph_properties:. The old name will raise ArgumentError in version 0.6.0.") { E::Shape.new(text: "a", paragraph: shape.to_h[:paragraph].merge(level: 1)) }
    several = E::Shape.new(paragraphs: [{ text: "a", paragraph_properties: { level: 1 } }, { runs: [{ text: "b" }, { text: "c" }] }])
    assert_equal(several, assert_quiet { E::Shape.new(**several.to_h) })
    workbook = assert_quiet { Xlsxrb.build { |w| w.sheet("S") { |s| [shape, several].each { |held| s.shape(**held.to_h) } } } }
    assert_equal([1, 2], workbook.sheets[0].shapes.map { |held| held.paragraphs.size })
  end

  # What the value objects that need something are made with.
  LEAST = {
    Cell: { row_index: 0, column_index: 0 }, DimensionBounds: { min_row: 0, max_row: 0, min_column: 0, max_column: 0 }, Formula: { expression: "A1" }, RichTextRun: { text: "a" },
    Row: { index: 0 }, ValidationError: { message: "m" }, Worksheet: { name: "Data" }
  }.freeze

  # The attributes that hold a Symbol as it is in 0.5.
  HOLDING = {
    AutoFilter: %i[ref], Cell: %i[raw_value], CellStyle: %i[name], Comment: %i[author ref], ConditionalFormat: %i[sqref text], CustomProperty: %i[name],
    DataValidation: %i[error error_title formula1 formula2 prompt prompt_title sqref], DefinedName: %i[comment local_sheet_name name value],
    DrawingFont: %i[name], DrawingTextParagraph: %i[text], DrawingTextRun: %i[text], Font: %i[name], Formula: %i[data_table_ref1 data_table_ref2 expression ref],
    FreezePane: %i[column top_left_cell], Hyperlink: %i[display location ref tooltip url], IgnoredError: %i[sqref], PivotCache: %i[refreshed_by], PivotDataField: %i[name],
    PivotTable: %i[data_caption destination error_caption grand_total_caption missing_caption name tag], PrintTitles: %i[columns rows],
    ProtectedRange: %i[name sqref], RichTextRun: %i[text], Selection: %i[active_cell sqref], SheetProperties: %i[code_name sync_ref], SheetView: %i[top_left_cell],
    SortCondition: %i[ref], SortState: %i[ref], Sparkline: %i[formula sqref], SplitPane: %i[top_left_cell],
    Table: %i[comment data_cell_style display_name header_row_cell_style ref totals_row_cell_style],
    TableColumn: %i[calculated_column_formula data_cell_style header_row_cell_style name totals_row_cell_style totals_row_formula totals_row_label unique_name],
    ThreadedComment: %i[ref text], ValidationError: %i[sheet_name], Worksheet: %i[dimension name print_area]
  }.freeze

  # Makes an object of the class +name+ with +given+, and another with Elements::*#with, and expects +message+ of each.
  def assert_given(message, name, given)
    klass = E.const_get(name)
    least = LEAST.fetch(name, {})
    assert_deprecated(message) { klass.new(**least, **given) }
    plain = klass.new(**least)
    assert_deprecated(message) { plain.with(**given) }
  end

  def holds(place, symbol)
    "#{place}: holds the Symbol #{symbol.inspect}. It will hold the String #{symbol.name.inspect} in version 0.6.0. Give the String for the same result in both."
  end

  test "a Symbol that a value object holds as it is" do
    HOLDING.each do |name, attributes|
      attributes.each do |attribute|
        assert_given(holds("Elements::#{name} #{attribute}", :zz), name, { attribute => :zz })
        least = LEAST.fetch(name, {})
        assert_equal(:zz, capture_warnings { @held = E.const_get(name).new(**least, attribute => :zz) } && @held.public_send(attribute), "#{name}##{attribute}")
        assert_quiet { E.const_get(name).new(**least, attribute => "zz") }
      end
    end
    assert_given(holds("Elements::Workbook shared_strings", :zz), :Workbook, { shared_strings: ["a", :zz] })
  end

  test "a Symbol for a word that Excel or the specification fixes" do
    { PivotTableStyleInfo: %i[name], TableStyle: %i[name], TableStyleInfo: %i[name], TableStyles: %i[default_table_style default_pivot_style], DrawingColor: %i[rgb] }.each do |name, attributes|
      attributes.each { |attribute| assert_given("Elements::#{name} #{attribute}: takes a String, got :zz. #{REJECTED}", name, { attribute => :zz }) }
    end
    assert_deprecated("Elements::ColorPalette indexed: takes an Array of String, got :FF000000 in it. #{REJECTED}") { E::ColorPalette.new(indexed: [:FF000000]) }
    assert_deprecated("cell_error: takes a String, got :\"#N/A\". #{REJECTED}") { Xlsxrb.cell_error(:"#N/A") }
    assert_quiet { [:na, :div0, "#N/A", "na"].each { |code| Xlsxrb.cell_error(code) } }
  end

  test "a value of another type that a value object takes today" do
    {
      PivotTable: %i[name data_caption tag], PivotDataField: %i[name], PivotCache: %i[refreshed_by], Cell: %i[raw_value], Worksheet: %i[dimension]
    }.each do |name, attributes|
      attributes.product([5, true, [1]]).each { |attribute, value| assert_given("Elements::#{name} #{attribute}: takes a String, got #{value.inspect}. #{REJECTED}", name, { attribute => value }) }
    end
    {
      [:Row, { cells: [5] }] => "Elements::Row cells: takes an Array of Elements::Cell, got 5 in it",
      [:Row, { unmapped_data: [5] }] => "Elements::Row unmapped_data: takes a Hash, got [5]",
      [:Worksheet, { rows: [5] }] => "Elements::Worksheet rows: takes an Array of Elements::Row, got 5 in it",
      [:Worksheet, { charts: [nil] }] => "Elements::Worksheet charts: takes an Array of Elements::Chart or Hash, got nil in it",
      [:Workbook, { sheets: ["S"] }] => "Elements::Workbook sheets: takes an Array of Elements::Worksheet, got \"S\" in it",
      [:Table, { style_info: "X" }] => "Elements::Table style_info: takes an Elements::TableStyleInfo or false or a Hash, got \"X\""
    }.each { |(name, given), message| assert_given("#{message}. #{REJECTED}", name, given) }
  end

  test "a String that spells the Symbol of an enumeration" do
    {
      [:SortCondition, { sort_by: "cell_color" }] => "Elements::SortCondition sort_by: takes :cell_color, got \"cell_color\"",
      [:ChartLegend, { position: "left" }] => "Elements::ChartLegend position: takes :left, got \"left\"",
      [:DataValidation, { type: "text_length" }] => "Elements::DataValidation type: takes :text_length, got \"text_length\""
    }.each { |(name, given), message| assert_given("#{message}. #{REJECTED}", name, given) }
    # A word that the library does not know can come from a file.
    assert_quiet { assert_equal("zzz", E::SortCondition.new(sort_by: "zzz").sort_by) }
  end

  test "nil for an attribute that an object needs" do
    assert_given("Elements::Worksheet name: takes a String, got nil. #{REJECTED}", :Worksheet, { name: nil })
    assert_given("Elements::Formula expression: takes a String, got nil. #{REJECTED}", :Formula, { expression: nil })
    %i[min_row max_row min_column max_column].each { |name| assert_given("Elements::DimensionBounds #{name}: takes an Integer, got nil. #{REJECTED}", :DimensionBounds, { name => nil }) }
  end

  test "what Cell.new is given and a workbook does not write" do
    cell = { row_index: 0, column_index: 0, value: 1 }
    { hyperlink: [E::Hyperlink.new(ref: "A1", url: "https://example.com"), :hyperlinks], comment: [E::Comment.new(ref: "A1", text: "a"), :comments],
      threaded_comments: [[E::ThreadedComment.new(ref: "A1", text: "a")], :threaded_comments] }.each do |name, (value, held)|
      message = "The #{name} given to Elements::Cell.new is not written; give it to the worksheet with Elements::Worksheet#with(#{held}:). #{REJECTED}"
      assert_deprecated(message) { E::Cell.new(**cell, name => value) }
      assert_quiet { E::Cell.new(**cell, name => name == :threaded_comments ? [] : nil) }
    end
    message = "The number_format given to Elements::Cell.new is not written; give style_index: the index of a style of the workbook that has the number format. #{REJECTED}"
    assert_deprecated(message) { E::Cell.new(**cell, number_format: "0.00") }
    assert_quiet { E::Cell.new(**cell, number_format: "0.00", style_index: 1) }
    # A cell with one of these is written as it is given.
    %w[General yyyy-mm-dd].each do |format|
      held = assert_quiet { E::Cell.new(**cell, number_format: format) }
      workbook = E::Workbook.new(sheets: [E::Worksheet.new(name: "S", rows: [E::Row.new(index: 0, cells: [held])])])
      assert_equal([1, format], Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook))).sheets[0].rows[0].cells[0].then { |read| [read.value, read.number_format || "General"] })
    end
  end

  test "a value that Elements::*.new took without a use for it" do
    {
      Workbook: {}, Worksheet: { name: "S" }, Row: { index: 0 }, Column: { index: 0 }, Cell: { row_index: 0, column_index: 0 }
    }.each do |name, least|
      klass = E.const_get(name)
      messages = capture_warnings { assert_equal([], klass.new(**least, errors: {}).errors.to_a) }
      assert_match(/\A[^\n]*Elements::#{name} errors: takes an Array[^\n]*, got \{\}\. #{REJECTED}\n\z/, messages)
      assert_match(/Elements::#{name} errors: takes an Array/, capture_warnings { klass.new(**least).with(errors: {}) })
    end
    [E::BackgroundImage, E::HeaderFooterImage].each do |klass|
      least = { data: PNG, **(klass == E::HeaderFooterImage ? { position: :left_header } : {}) }
      message = "#{klass.name.delete_prefix("Xlsxrb::")} filename: takes a String, got false. #{REJECTED}"
      assert_equal(klass.new(**least), assert_deprecated(message) { klass.new(**least, filename: false) })
      assert_equal(klass.new(**least), assert_deprecated(message) { klass.new(**least).with(filename: false) })
    end
    message = "custom_properties must hold Elements::CustomProperty or Hash values (got :a). #{REJECTED}"
    assert_equal({ "a" => :a }, assert_deprecated(message) { E::Workbook.new(custom_properties: [:a]) }.custom_properties)
  end

  test "an extension of an image that is none of an image" do
    listed = "png, jpg, jpeg, gif, svg, tif, tiff, bmp, webp, emf, wmf"
    unlisted = ->(name, klass, &block) { assert_deprecated("The image extension #{name.inspect} given to #{klass.name.delete_prefix("Xlsxrb::")} is not one of #{listed}. #{REJECTED}", &block) }
    image = E::Image.new(data: PNG, filename: "a.png")
    assert_equal("application/octet-stream", unlisted.call("xml", E::Image) { E::Image.new(data: PNG, filename: "a.xml") }.content_type)
    assert_equal("a.FOO", unlisted.call("FOO", E::Image) { image.with(filename: "a.FOO") }.filename)
    unlisted.call("xml", E::Image) { E::Worksheet.new(name: "S", images: [{ data: PNG, filename: "a.xml" }]) }
    assert_quiet { [*listed.split(", ").map { |extension| "a.#{extension}" }, "a.PNG", "a", "a.", ".xml", :"a.gif"].each { |name| [E::Image.new(data: PNG, filename: name), image.with(filename: name)] } }

    [E::BackgroundImage, E::HeaderFooterImage].each do |klass|
      held = klass.new(data: PNG, filename: "a.png", extension: "png")
      unlisted.call("xml", klass) { klass.new(data: PNG, filename: "a.xml") }
      unlisted.call("xml", klass) { klass.new(data: PNG, filename: "a.png", extension: ".xml") }
      unlisted.call("", klass) { klass.new(data: PNG, extension: "") }
      assert_equal("foo", unlisted.call("foo", klass) { held.with(filename: "a.foo") }.extension)
      assert_equal("foo", unlisted.call("foo", klass) { held.with(extension: "foo") }.extension)
      # The extension that is given is the one that is written.
      assert_quiet do
        [{ filename: "a.xml", extension: "png" }, { filename: "a" }, { extension: ".PNG" }, { filename: nil }].each { |given| [klass.new(data: PNG, **given), held.with(**given)] }
      end
    end
  end

  test "the name that an image of a loaded file has" do
    book = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.image(PNG)
        s.background_image = PNG
      end
    end
    # A file with pictures of another extension, as an application may write them.
    sheet = book[0].with(images: [loaded_with(book[0].images[0], filename: "a.foo")], background_image: loaded_with(book[0].background_image, extension: "foo"))
    loaded = assert_quiet { Xlsxrb.load(StringIO.new(Xlsxrb.write(book.with(sheets: [sheet])))) }
    image, background = loaded[0].images[0], loaded[0].background_image # rubocop:disable Style/ParallelAssignment
    assert_equal(%w[.foo .foo], [image, background].map { |object| File.extname(object.filename) })
    assert_quiet do
      [image.with(filename: image.filename, name: "x"), image.with(data: "#{PNG}1"), background.with(filename: background.filename), background.with(extension: "foo", data: "#{PNG}1")]
      assert_equal(loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded))))
    end
  end

  test "the library gives no warning about what it reads, and none about to_h of what it read" do
    source = Xlsxrb.write do |w|
      w.app_properties(company: "a")
      w.sheet("S") do |s|
        s.row(["a", "b", "c", nil, "x", "y"], row_style: { bold: true })
        s.row([Date.new(2027, 1, 1), Time.utc(2027, 1, 1, 2), 1.5], cell_styles: [nil, nil, { number_format: "0.00" }])
        s.table("E1:F2", columns: %w[x y], style_info: "TableStyleLight1")
        s.chart(type: :line, series: [{ values: "S!$C$2:$C$2" }], legend: { position: :left }, value_axis: { number_format: "0.0" })
        s.pivot_table("S!A1:C2", destination: "H1", row_fields: ["a"], data_fields: ["c"])
        s.print_titles = { rows: 0..0 }
        s.data_validation("A9", type: :list, formula1: "\"a,b\"")
        s.conditional_format("C1:C2", type: :cell_is, operator: :greater_than, formulas: [1], fill: { foreground_color: "FF0000" })
        s.sparkline_group(sparklines: [{ sqref: "D1", formula: "S!A1:C1" }])
        s.hyperlink("A1", "https://example.com")
        s.comment("B1", "note")
        s.threaded_comment("C1", "thread", author: "a")
      end
    end
    workbook = assert_quiet { Xlsxrb.load(StringIO.new(source)) }
    assert_equal(workbook, assert_quiet { E::Workbook.new(**workbook.to_h) })
    sheet = workbook.sheets[0]
    parts = [sheet, sheet.rows, sheet.rows.flat_map(&:cells), sheet.tables, sheet.tables[0].columns, sheet.charts, sheet.pivot_tables, sheet.data_validations, sheet.conditional_formats]
    parts.flatten.each { |part| assert_equal(part, assert_quiet { part.class.new(**part.to_h) }) }
    cells = sheet.rows.flat_map(&:cells)
    %i[hyperlink comment number_format].each { |name| assert_true(cells.any?(&name), name.name) }
    threaded = cells.find { |cell| cell.threaded_comments.any? }
    # The same value that a caller takes from a reader is given by the caller.
    assert_match(/The threaded_comments given to Elements::Cell.new is not written/, capture_warnings { E::Cell.new(row_index: 0, column_index: 0, threaded_comments: threaded.threaded_comments) })
  end

  # Expects +message+, or no warning for nil, where a sheet of a built workbook and one of a stream are given to the block.
  def assert_sheets(message, &define)
    sheet = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[h1 h2 h3])
        s.row(["a", 1, 2])
        define.call(s)
      end
    end
    expected = message ? "#{define.source_location.first(2).join(":")}: warning: [Xlsxrb DEPRECATION] #{message}\n" : ""
    [Xlsxrb.method(:build), Xlsxrb.method(:write)].each { |mode| assert_equal(expected, capture_warnings { mode.call(&sheet) }) }
  end

  PIVOT = { source_ref: "S!A1:C2", destination: "F1", row_fields: [0], data_fields: [{ field: 1 }], field_names: %w[h1 h2 h3] }.freeze

  test "a Symbol that a method of a sheet holds as it is" do
    columns = ->(given) { [{ name: "h1", **given }, "h2", "h3"] }
    %i[comment header_row_cell_style data_cell_style totals_row_cell_style].each do |name|
      assert_sheets(holds("table #{name}", :zz)) { |s| s.table("A1:C2", columns: %w[h1 h2 h3], name => :zz) }
    end
    %i[unique_name totals_row_label data_cell_style totals_row_cell_style].each do |name|
      assert_sheets(holds("table column #{name}", :zz)) { |s| s.table("A1:C2", columns: columns.call({ name => :zz })) }
    end
    texts = %i[name data_caption error_caption grand_total_caption missing_caption tag source_name].to_h { |name| ["pivot_table #{name}", ->(value) { { name => value } }] }
    texts["pivot_table data_fields name"] = ->(value) { { data_fields: [{ field: 1, name: value }] } }
    texts["pivot_table cache refreshed_by"] = ->(value) { { cache: { refreshed_by: value } } }
    texts.each do |place, given|
      assert_sheets(holds(place, :zz)) { |s| s.pivot_table(**PIVOT, **given.call(:zz)) }
      [5, [1]].each do |value|
        assert_sheets("#{place}: takes a String or a Symbol, got #{value.inspect}. #{REJECTED}") { |s| s.pivot_table(**PIVOT, **given.call(value)) }
      end
      assert_sheets(nil) { |s| s.pivot_table(**PIVOT, **given.call("zz")) }
    end
    assert_deprecated(holds("rich_text name", :Arial)) { Xlsxrb.rich_text({ text: "a", font: { name: :Arial } }) }
  end

  test "a Symbol for the name of a table style, and for a number format of a chart" do
    table = ->(given) { ->(s) { s.table("A1:C2", columns: %w[h1 h2 h3], **given) } }
    format = { number_format: { format_code: :zz } }
    {
      "table style_info" => table.call({ style_info: :zz }), "table style_info name" => table.call({ style_info: { name: :zz } }),
      "pivot_table style_info name" => ->(s) { s.pivot_table(**PIVOT, style_info: { name: :zz }) },
      "chart value_axis number_format format_code" => ->(s) { s.chart(type: :line, series: [{ values: "S!$B$2" }], value_axis: format) },
      "chart series data_labels number_format format_code" => ->(s) { s.chart(type: :line, series: [{ values: "S!$B$2", data_labels: format }]) }
    }.each do |place, define|
      assert_sheets("#{place}: takes a String, got :zz. #{REJECTED}", &define)
    end
  end

  test "the lists of the properties of the application" do
    set = ->(given) { [Xlsxrb.method(:build), Xlsxrb.method(:write)].map { |mode| -> { mode.call { |w| [w.app_properties(**given), w.sheet("S") { |s| s.row([1]) }] } } } }
    set.call({ titles_of_parts: ["a", :zz] }).each { |mode| assert_deprecated(holds("app_properties titles_of_parts", :zz), &mode) }
    set.call({ heading_pairs: [[:zz, 1]] }).each { |mode| assert_deprecated(holds("app_properties heading_pairs", :zz), &mode) }
    message = "app_properties heading_pairs: takes an Array of the name and the number of each kind of parts, got {\"a\" => 1}. #{REJECTED}"
    set.call({ heading_pairs: { "a" => 1 } }).each { |mode| assert_deprecated(message, &mode) }
    set.call({ heading_pairs: [["a", 1]], titles_of_parts: ["a"] }).each { |mode| assert_quiet(&mode) }
  end

  test "a method that only the library uses" do
    image = E::Image.new(filename: "a.png", data: PNG)
    run = E::DrawingTextParagraph.new(text: "a")
    style = Xlsxrb::StyleBuilder.new
    message = ->(name) { "#{name} is not part of the public API, and will not be public in version 0.6.0." }
    {
      "Elements::Color.normalize_rgb" => [-> { E::Color.normalize_rgb("FF0000") }, "FFFF0000"],
      "Elements::Color.valid_index?" => [-> { E::Color.valid_index?(-1) }, false],
      "Elements::Column.validate" => [-> { E::Column.validate(0) }, []],
      "Elements::Comment.check_integer!" => [-> { E::Comment.check_integer!(:from_row, 1) }, nil],
      "Elements::Comment.offset!" => [-> { E::Comment.offset!(:from_row_offset, 1) }, 1.0],
      "Elements::CustomProperty.infer_type" => [-> { E::CustomProperty.infer_type(1) }, :integer],
      "Elements::CustomProperty.normalize_type!" => [-> { E::CustomProperty.normalize_type!(nil, 1) }, :integer],
      "Elements::CustomProperty.normalize_value" => [-> { E::CustomProperty.normalize_value(1, :string) }, "1"],
      "Elements::DrawingColor.transform_from_ooxml" => [-> { E::DrawingColor.transform_from_ooxml({ type: "hue" }) }, { type: :hue, value: nil }],
      "Elements::Image.parts_from_ooxml" => [-> { E::Image.parts_from_ooxml({}) }, { line: nil, source_rect: nil, alpha_modulation: nil }],
      "Elements::Image#ooxml_parts" => [-> { image.ooxml_parts }, {}],
      "Elements::Image#holding" => [-> { image.holding({}) }, image],
      "Elements::Shape.paragraph" => [-> { E::Shape.paragraph(run) }, run],
      "Elements::Workbook.validate" => [-> { E::Workbook.validate([E::Worksheet.new(name: "S")]) }, []],
      "Elements::Worksheet.element" => [-> { E::Worksheet.element(E::PageSetup, nil) }, E::PageSetup.new],
      "Elements::Worksheet.hyperlinks_of" => [-> { E::Worksheet.hyperlinks_of(nil) }, []],
      "Elements::Worksheet.list" => [-> { E::Worksheet.list(:tables, nil) }, []],
      "Elements::Worksheet.with_elements" => [-> { E::Worksheet.with_elements(:images, E::Image, nil) }, []],
      "StyleBuilder.border_style!" => [-> { Xlsxrb::StyleBuilder.border_style!(1) }, :thin],
      "StyleBuilder.normalize_border_style" => [-> { Xlsxrb::StyleBuilder.normalize_border_style(1) }, :thin],
      "StyleBuilder#font_props" => [-> { style.font_props }, {}], "StyleBuilder#fill_props" => [-> { style.fill_props }, {}], "StyleBuilder#border_props" => [-> { style.border_props }, {}]
    }.each { |name, (call, result)| result.nil? ? assert_nil(assert_deprecated(message.call(name), &call)) : assert_equal(result, assert_deprecated(message.call(name), &call), name) }
    Xlsxrb.build do |w|
      assert_equal({}, assert_deprecated(message.call("WorkbookBuilder#styles")) { w.styles })
      w.sheet("S") { |s| assert_equal([], assert_deprecated(message.call("WorksheetBuilder#defined_names")) { s.defined_names }) }
    end
    bytes = Xlsxrb.write do |w|
      assert_equal({}, assert_deprecated(message.call("StreamWriter#styles")) { w.styles })
      assert_deprecated(message.call("StreamWriter#internal_sheet_setup")) { w.internal_sheet_setup("S") }
      assert_deprecated(message.call("StreamWriter#start_sheet_entry")) { w.start_sheet_entry }
    end
    Xlsxrb.read(StringIO.new(bytes)) { |sheet| assert_nil(assert_deprecated(message.call("StreamSheet#close")) { sheet.close }) }
  end
end
