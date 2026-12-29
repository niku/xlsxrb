# frozen_string_literal: true

require "test_helper"

class StreamRowTest < Test::Unit::TestCase
  cover Xlsxrb::StreamRow

  test "to_h returns the same Hash as the row in memory" do
    xml = %(<c r="A1"><v>42</v></c>).b
    attributes = { index: 3, height: 22.5, outline_level: 1, style_index: 2 }
    flags = %i[hidden custom_height collapsed]
    [[true, false, false], [false, true, false], [false, false, true]].each do |values|
      row = Xlsxrb::StreamRow.new(xml_bytes: xml, from: 0, to: xml.bytesize, shared_strings: [], **attributes, **flags.zip(values).to_h)
      expected = { **attributes, **flags.zip(values).to_h, cells: row.cells }
      assert_equal(expected, row.to_h)
      assert_equal([42], row.to_h[:cells].map(&:value))
      assert_equal(Xlsxrb::Elements::Row.new(**expected).to_h.slice(*expected.keys), row.to_h)
    end
  end

  test "StreamRow does not define pad_empty_cells? while internal pad_empty_cells still pads cells" do
    xml = %(<c r="B1"><v>1</v></c>).b
    rows = [true, false].map do |flag|
      Xlsxrb::StreamRow.new(index: 0, xml_bytes: xml, from: 0, to: xml.bytesize, shared_strings: [], pad_empty_cells: flag)
    end
    rows.each { |row| assert_false(row.respond_to?(:pad_empty_cells?)) }
    assert_equal([[nil, 1], [1]], rows.map { |row| row.cells.map(&:value) })
    streamed = []
    rows.first.each_cell { |cell| streamed << cell.value }
    assert_equal([nil, 1], streamed)
  end

  test "fast_create sets what new sets" do
    state = ->(row) { row.instance_variables.to_h { |name| [name, row.instance_variable_get(name)] } }
    options = {
      prefix: "x:", height: 22.5, hidden: true, custom_height: false, outline_level: 1, style_index: 2, styles: { 2 => {} },
      date1904: true, collapsed: true, pad_empty_cells: true, shared_formulas: { 0 => {} }
    }
    others = { hidden: false, custom_height: true, collapsed: false }
    ["\u3042".b, "\u3042"].each do |xml|
      required = { index: 7, xml_bytes: xml, from: 1, to: 2, shared_strings: ["s"] }
      [{}, options, { **options, **others }].each do |given|
        # fast_create turns any value of these two into true or false.
        loose = given.merge(given.slice(:date1904, :pad_empty_cells).transform_values { 1 })
        created = state.call(Xlsxrb::StreamRow.fast_create(*required.values, *loose.values))
        assert_equal(state.call(Xlsxrb::StreamRow.new(**required, **given)), created)
        assert_equal(Encoding::BINARY, created[:@xml].encoding)
        assert_equal(xml.encoding == Encoding::BINARY, xml.equal?(created[:@xml]))
      end
    end
  end

  test "stream_row parses sparse cells and fills array with nil" do
    xml = %(<c r="A1"><v>42</v></c><c r="D1" t="s"><v>0</v></c>).b
    row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: xml,
      from: 0,
      to: xml.bytesize,
      shared_strings: ["world"],
      height: 22.5,
      hidden: true,
      custom_height: true,
      outline_level: 1
    )

    # Basic attributes
    assert_equal(0, row.index)
    assert_equal(22.5, row.height)
    assert_equal(true, row.hidden?)
    assert_equal(true, row.custom_height?)
    assert_equal(false, row.collapsed?)
    assert_equal(1, row.outline_level)
    assert_equal(true, row.valid?)
    assert_equal([], row.errors)
    assert_equal({}, row.unmapped_data)
    assert_match(/index=0/, row.inspect)

    # Attributes hash
    assert_equal({ index: 0, height: 22.5, hidden: true, custom_height: true, collapsed: false, outline_level: 1 }, row.attributes)
    assert(row.attributes.frozen?)

    # Integer bracket access by column index, column letter, symbol, and range
    assert_equal(42, row[0].value)
    assert_nil(row[1])
    assert_nil(row[2])
    assert_equal("world", row[3].value)
    assert_equal(42, row["A"].value)
    assert_equal(42, row[:A].value)
    assert_equal("world", row["D"].value)
    assert_equal([42, nil, nil, "world"], row[0..3].map { |cell| cell&.value })

    # cell_at 0-based col index
    assert_equal(42, row.cell_at(0).value)
    assert_nil(row.cell_at(1))
    assert_nil(row.cell_at(2))
    assert_equal("world", row.cell_at(3).value)

    # values sparse array
    assert_equal([42, nil, nil, "world"], row.values)

    # Enumerable each and each_cell
    assert_equal(2, row.count)
    cells_collected = []
    row.each_cell { |c| cells_collected << c.value }
    assert_equal([42, "world"], cells_collected)
  end

  test "stream_row with empty cells returns empty array" do
    empty_xml = "".b
    row = Xlsxrb::StreamRow.fast_create(5, empty_xml, 0, 0, [])

    assert_equal(5, row.index)
    assert_equal([], row.cells)
    assert_equal([], row.to_a)
    assert_equal([], row.values)
    assert_nil(row.cell_at(0))
  end

  test "raw_cell_count counts only the cell elements inside the row's byte slice" do
    inside = %(<c r="A2"><v>1</v></c><c r="B2"/><c r="C2" t="s"><v>0</v></c>)
    xml = %(<c r="A1"><v>9</v></c>#{inside}<c r="A3"><v>9</v></c>).b
    from = xml.index("<c r=\"A2\"")
    row = Xlsxrb::StreamRow.fast_create(1, xml, from, from + inside.bytesize, ["s"])
    assert_equal(3, row.raw_cell_count)
    assert_equal(0, Xlsxrb::StreamRow.fast_create(1, xml, from, from, ["s"]).raw_cell_count)
  end

  test "stream_row unmapped_data returns EMPTY_HASH" do
    row_without_style = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: "".b,
      from: 0,
      to: 0,
      shared_strings: [],
      style_index: nil
    )
    assert_same(Xlsxrb::Elements::EMPTY_HASH, row_without_style.unmapped_data)
    assert_equal({}, row_without_style.unmapped_data)

    row_with_style = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: "".b,
      from: 0,
      to: 0,
      shared_strings: [],
      style_index: 3
    )
    assert_same(Xlsxrb::Elements::EMPTY_HASH, row_with_style.unmapped_data)
    assert_equal(3, row_with_style.style_index)
    assert_equal({ index: 0, height: nil, hidden: false, custom_height: false, collapsed: false, outline_level: nil, style_index: 3 }, row_with_style.attributes)
    assert(row_with_style.attributes.frozen?)
  end

  test "stream_row collapsed row attributes and fast_create" do
    row = Xlsxrb::StreamRow.fast_create(
      3, "".b, 0, 0, [], "", 18.0, false, true, 2, 5, nil, false, true
    )
    assert_equal(3, row.index)
    assert_equal(18.0, row.height)
    assert_equal(false, row.hidden?)
    assert_equal(true, row.custom_height?)
    assert_equal(true, row.collapsed?)
    assert_equal(2, row.outline_level)
    assert_equal(5, row.style_index)
    expected_attrs = {
      index: 3,
      height: 18.0,
      hidden: false,
      custom_height: true,
      collapsed: true,
      outline_level: 2,
      style_index: 5
    }
    assert_equal(expected_attrs, row.attributes)
  end

  test "stream_row parses shared formula cells and retains values" do
    xml = %(<c r="A1" s="2"><f t="shared" ref="A1:A5" si="0">B1+C1</f><v>10</v></c><c r="B1" s="2"><f t="shared" si="0"/><v>20</v></c><c r="C1" s="2"><f t="shared" si="0" /><v>30</v></c>).b
    row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: xml,
      from: 0,
      to: xml.bytesize,
      shared_strings: []
    )

    assert_equal(3, row.cells.size)
    assert_equal("A1", row.cells[0].ref)
    assert_equal(10, row.cells[0].value)
    assert_equal("B1+C1", row.cells[0].formula_expression)

    assert_equal("B1", row.cells[1].ref)
    assert_equal(20, row.cells[1].value)
    assert_nil(row.cells[1].formula_expression)

    assert_equal("C1", row.cells[2].ref)
    assert_equal(30, row.cells[2].value)
    assert_nil(row.cells[2].formula_expression)

    assert_equal([10, 20, 30], row.values)
  end

  test "stream_row date1904? reflects date1904 flag" do
    row1900 = Xlsxrb::StreamRow.fast_create(0, "".b, 0, 0, [], "", nil, false, false, nil, nil, nil, false)
    assert_equal(false, row1900.date1904?)

    row1904 = Xlsxrb::StreamRow.fast_create(0, "".b, 0, 0, [], "", nil, false, false, nil, nil, nil, true)
    assert_equal(true, row1904.date1904?)
  end

  test "stream_row values parses XML directly without creating Cell objects when cells is nil" do
    xml = %(<c r="A1"><v>42</v></c><c r="B1" t="s"><v>0</v></c><c r="D1"><v>100</v></c>).b
    row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: xml,
      from: 0,
      to: xml.bytesize,
      shared_strings: ["test"]
    )
    assert_nil(row.instance_variable_get(:@cells))
    assert_equal([42, "test", nil, 100], row.values)
    assert_nil(row.instance_variable_get(:@cells))
  end

  test "stream_row values uses cached cells when @cells is present" do
    row = Xlsxrb::StreamRow.fast_create(0, "".b, 0, 0, [])
    cell = Xlsxrb::Elements::Cell.fast_create(0, 0, "from_cached_cells", nil, nil, nil, nil, false)
    row.instance_variable_set(:@cells, [cell])
    assert_equal(["from_cached_cells"], row.values)
  end

  test "stream_row values default type_cast is false and leaves date serial as numeric" do
    xml = %(<c r="A1" s="1"><v>44927</v></c>).b
    styles = Xlsxrb::Elements::Styles.new({
                                            cell_formats: [{ number_format_id: 0 }, { number_format_id: 14 }]
                                          })
    row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: xml,
      from: 0,
      to: xml.bytesize,
      shared_strings: [],
      styles: styles
    )
    assert_equal([44_927], row.values)
    assert_equal([44_927], row.values(type_cast: false))
    assert_equal([Date.new(2023, 1, 1)], row.values(type_cast: true))
  end

  test "stream_row values cached cells supports type_cast true and false with date1904" do
    xml = %(<c r="A1" s="1"><v>44927</v></c><c r="B1" s="2"><v>44927.5</v></c><c r="C1" s="3"><v>0.5</v></c><c r="D1" s="1" t="str"><v>not_num</v></c>).b
    styles = Xlsxrb::Elements::Styles.new({
                                            cell_formats: [
                                              { number_format_id: 0 },
                                              { number_format_id: 14 },
                                              { number_format_id: 22 },
                                              { number_format_id: 20 }
                                            ]
                                          })
    row1900 = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: xml,
      from: 0,
      to: xml.bytesize,
      shared_strings: [],
      styles: styles,
      date1904: false
    )
    assert_equal(4, row1900.cells.size)
    assert_not_nil(row1900.instance_variable_get(:@cells))

    assert_equal([44_927, 44_927.5, 0.5, "not_num"], row1900.values(type_cast: false))
    values1900 = row1900.values(type_cast: true)
    assert_equal(Date.new(2023, 1, 1), values1900[0])
    assert_equal(Time.utc(2023, 1, 1, 12, 0, 0), values1900[1])
    assert_equal(Time.utc(1899, 12, 31, 12, 0, 0), values1900[2])
    assert_equal("not_num", values1900[3])

    xml1904 = %(<c r="A1" s="1"><v>43465</v></c>).b
    row1904 = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: xml1904,
      from: 0,
      to: xml1904.bytesize,
      shared_strings: [],
      styles: styles,
      date1904: true
    )
    assert_equal([Date.new(2023, 1, 1)], row1904.values(type_cast: true))
  end

  test "stream_row empty? accurately detects empty cells, empty strings, and values" do
    empty_row = Xlsxrb::StreamRow.fast_create(0, "".b, 0, 0, [])
    assert_true(empty_row.empty?)

    self_closing_xml = %(<c r="A1"/>).b
    self_closing_cell_row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: self_closing_xml,
      from: 0,
      to: self_closing_xml.bytesize,
      shared_strings: []
    )
    assert_true(self_closing_cell_row.empty?)

    empty_str_xml = %(<c r="A1" t="s"><v>0</v></c>).b
    empty_str_row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: empty_str_xml,
      from: 0,
      to: empty_str_xml.bytesize,
      shared_strings: [""]
    )
    assert_true(empty_str_row.empty?)

    zero_xml = %(<c r="A1"><v>0</v></c>).b
    zero_row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: zero_xml,
      from: 0,
      to: zero_xml.bytesize,
      shared_strings: []
    )
    assert_false(zero_row.empty?)

    false_xml = %(<c r="A1" t="b"><v>0</v></c>).b
    false_row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: false_xml,
      from: 0,
      to: false_xml.bytesize,
      shared_strings: []
    )
    assert_false(false_row.empty?)

    val_xml = %(<c r="C1"><v>42</v></c>).b
    val_row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: val_xml,
      from: 0,
      to: val_xml.bytesize,
      shared_strings: []
    )
    assert_false(val_row.empty?)
  end

  test "stream_row handles multibyte UTF-8 input strings without byte offset drift" do
    # Multi-byte UTF-8 encoded XML string passed directly
    utf8_xml = %(<c r="A1" t="inlineStr"><is><t>日本語と絵文字🎉</t></is></c><c r="B1"><v>100</v></c>)
    assert_equal(Encoding::UTF_8, utf8_xml.encoding)

    row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: utf8_xml,
      from: 0,
      to: utf8_xml.bytesize,
      shared_strings: []
    )

    assert_equal("日本語と絵文字🎉", row[0].value)
    assert_equal(100, row[1].value)

    # fast_create path
    fast_row = Xlsxrb::StreamRow.fast_create(0, utf8_xml, 0, utf8_xml.bytesize, [])
    assert_equal("日本語と絵文字🎉", fast_row[0].value)
    assert_equal(100, fast_row[1].value)
  end

  test "stream_row pattern matching deconstruct and deconstruct_keys" do
    xml = %(<c r="A1"><v>42</v></c><c r="B1" t="s"><v>0</v></c>).b
    row = Xlsxrb::StreamRow.new(
      index: 2,
      xml_bytes: xml,
      from: 0,
      to: xml.bytesize,
      shared_strings: ["test"],
      height: 28.5,
      custom_height: true,
      outline_level: 1
    )

    # Array pattern match via deconstruct
    case row
    in [42, "test"]
      assert_true(true)
    else
      flunk("StreamRow array pattern match failed")
    end

    # Hash pattern match via deconstruct_keys
    case row
    in { index: 2, values: [42, "test"], custom_height: true, outline_level: 1 }
      assert_true(true)
    else
      flunk("StreamRow hash pattern match failed")
    end

    keys = row.deconstruct_keys(nil)
    assert_equal(
      {
        index: 2,
        cells: row.cells,
        values: [42, "test"],
        height: 28.5,
        hidden: false,
        custom_height: true,
        collapsed: false,
        outline_level: 1,
        style_index: nil
      },
      keys
    )

    styled_row = Xlsxrb::StreamRow.new(
      index: 0,
      xml_bytes: xml,
      from: 0,
      to: xml.bytesize,
      shared_strings: ["test"],
      style_index: 4
    )
    case styled_row
    in { index: 0, style_index: 4, values: [42, "test"] }
      assert_true(true)
    else
      flunk("StreamRow hash pattern match with style_index failed")
    end
  end

  test "stream_row [] supports column letter/symbol ranges, keeps the positions of a sparse row, and counts a negative index from the end" do
    dense_xml = %(<c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c>).b
    dense_row = Xlsxrb::StreamRow.new(index: 0, xml_bytes: dense_xml, from: 0, to: dense_xml.bytesize, shared_strings: [])
    no_warn = capture_warnings do
      assert_equal([1, 2, 3], dense_row["A".."C"].map(&:value))
      assert_equal([1, 2], dense_row["A"..."C"].map(&:value))
      assert_equal([1, 2, 3], dense_row[:A..:C].map(&:value))
    end
    assert_equal("", no_warn)

    sparse_xml = %(<c r="A1"><v>1</v></c><c r="D1"><v>4</v></c>).b
    sparse_row = Xlsxrb::StreamRow.new(index: 0, xml_bytes: sparse_xml, from: 0, to: sparse_xml.bytesize, shared_strings: [])
    sparse_warn = capture_warnings do
      assert_equal([1, nil, nil, 4], sparse_row["A".."D"].map { |cell| cell&.value })
      assert_equal([nil, nil, 4], sparse_row[1..].map { |cell| cell&.value })
      assert_equal([1, nil], sparse_row[..1].map { |cell| cell&.value })
      assert_true(sparse_row[0..1].frozen?)
    end
    assert_equal("", sparse_warn)

    assert_equal(1, sparse_row[0].value)
    assert_nil(sparse_row[1])
    # A negative index is relative to one past the column index of the last cell: columns 0 and 3 here.
    assert_equal([4, nil, nil, 1, nil, nil], [-1, -2, -3, -4, -5, -16_384].map { |index| sparse_row[index]&.value })
    assert_equal([3, 2, 1, nil], [-1, -2, -3, -4].map { |index| dense_row[index]&.value })
    assert_nil(Xlsxrb::StreamRow.new(index: 0, xml_bytes: "".b, from: 0, to: 0, shared_strings: [])[-1])
    { (-2..) => [nil, 4], (0..-1) => [1, nil, nil, 4], (..-4) => [1], (-1..2) => [], (-9..0) => [1] }.each do |range, values|
      assert_equal(values, sparse_row[range].map { |cell| cell&.value }, range.inspect)
    end
  end

  test "stream_row rejects type_cast: on new and converts only when values(type_cast: true) is called" do
    xml = %(<c r="A1" s="1"><v>44927</v></c><c r="B1" s="2"><v>44927.5</v></c><c r="C1"><v>99</v></c>).b
    styles = Xlsxrb::Elements::Styles.new({
                                            cell_formats: [
                                              { number_format_id: 0 },
                                              { number_format_id: 14 },
                                              { number_format_id: 22 }
                                            ]
                                          })
    unless defined?(RBS::Test)
      assert_raise(ArgumentError) do
        Xlsxrb::StreamRow.new(index: 0, xml_bytes: xml, from: 0, to: xml.bytesize, shared_strings: [], styles: styles, type_cast: true)
      end
    end

    row = Xlsxrb::StreamRow.new(index: 0, xml_bytes: xml, from: 0, to: xml.bytesize, shared_strings: [], styles: styles)
    serials = [44_927, 44_927.5, 99]
    typed = [Date.new(2023, 1, 1), Time.utc(2023, 1, 1, 12, 0, 0), 99]

    # Before cells are materialized
    assert_equal(serials, row.values)
    assert_equal(serials, row.values(type_cast: false))
    assert_equal(typed, row.values(type_cast: true))

    streamed_vals = []
    row.each_cell { |c| streamed_vals << c.value }
    assert_equal(serials, streamed_vals)

    # After cells are materialized
    assert_equal(44_927, row[0].value)
    assert_equal(Date.new(2023, 1, 1), row[0].typed_value)
    assert_equal(serials, row.values)
    assert_equal(serials, row.values(type_cast: false))
    assert_equal(typed, row.values(type_cast: true))
  end

  test "stream_row returns frozen collections of frozen values and stays unfrozen itself" do
    xml = %(<c r="B1" s="1"><f>A1</f><v>46024</v></c><c r="C1" t="inlineStr"><is><t>text</t></is></c>).b
    styles = Xlsxrb::Elements::Styles.new(cell_formats: [{}, { number_format_id: 14 }])
    build = -> { Xlsxrb::StreamRow.new(index: 0, xml_bytes: xml, from: 0, to: xml.bytesize, shared_strings: [], styles: styles) }
    scanned = build.call
    assert_equal([[nil, 46_024, "text"], [nil, Date.new(2026, 1, 2), "text"]], [scanned.values, scanned.values(type_cast: true)])
    [scanned.values, scanned.values(type_cast: true), scanned.deconstruct].each { |value| assert_true(Ractor.shareable?(value), value.inspect) }

    row = build.call
    assert_true(Ractor.shareable?(row.cells))
    assert_equal(
      [[nil, 46_024, "text"], [nil, Date.new(2026, 1, 2), "text"], [nil, "46024", "text"], [nil, "01-02-26", "text"], [nil, "A1", nil]],
      [row.values, row.values(type_cast: true), row.raw_values, row.formatted_values, row.formula_expressions]
    )
    [row.values, row.values(type_cast: true), row.raw_values, row.formatted_values, row.formula_expressions, row.to_h, row.deconstruct_keys(nil)].each do |value|
      assert_true(Ractor.shareable?(value), value.inspect)
    end
    assert_false(row.frozen?)

    empty = -> { Xlsxrb::StreamRow.new(index: 0, xml_bytes: "".b, from: 0, to: 0, shared_strings: []) }
    cached = empty.call.tap(&:cells)
    [empty.call.values, cached.values, cached.raw_values, cached.formatted_values, cached.formula_expressions].each { |value| assert_equal([[], true], [value, value.frozen?]) }
  end

  test "stream_row keeps the cells it reads for its raw values, formatted values, and formula expressions" do
    xml = %(<c r="B1"><f>A1</f><v>1</v></c>).b
    %i[raw_values formatted_values formula_expressions].each do |reader|
      row = Xlsxrb::StreamRow.new(index: 0, xml_bytes: xml, from: 0, to: xml.bytesize, shared_strings: [])
      row.public_send(reader)
      yielded = row.each_cell.to_a
      assert_equal([true], yielded.zip(row.cells).map { |from_each, kept| from_each.equal?(kept) }, reader.to_s)
    end
  end
end
