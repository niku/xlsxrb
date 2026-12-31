# frozen_string_literal: true

require "test_helper"

# What a pivot table and its parts hold, and what follows from the attributes that are given.
class PivotTableTest < Test::Unit::TestCase
  cover "Xlsxrb::Elements::PivotParts*"
  cover "Xlsxrb::Elements::PivotTable"
  cover "Xlsxrb::Elements::PivotCache"
  cover "Xlsxrb::Elements::PivotCacheField"
  cover "Xlsxrb::Elements::PivotField"
  cover "Xlsxrb::Elements::PivotItem"
  cover "Xlsxrb::Elements::PivotPageField"
  cover "Xlsxrb::Elements::PivotDataField"
  cover "Xlsxrb::DslHelpers.held_pivot_table"
  cover "Xlsxrb::DslHelpers.check_pivot_parts"
  cover "Xlsxrb::DslHelpers.pivot_part_list"
  cover "Xlsxrb::DslHelpers.plain_pivot_part"
  cover "Xlsxrb::DslHelpers.pivot_source"
  cover "Xlsxrb::DslHelpers.same_pivot_source?"
  cover "Xlsxrb::DslHelpers.pivot_table_names"
  cover "Xlsxrb::DslHelpers.pivot_field_entry"
  cover "Xlsxrb::DslHelpers.resolve_pivot_page_field"

  E = Xlsxrb::Elements
  PARTS = E.const_get(:PivotParts)
  HELPERS = Xlsxrb::DslHelpers
  NAMES = %w[Region Quarter Sales Rep].freeze
  FLAGS_ON = %i[row_grand_totals column_grand_totals compact compact_data show_headers show_missing show_multiple_label show_data_drop_down show_drill show_data_tips
                show_member_property_tips visual_totals enable_drill multiple_field_filters preserve_formatting].freeze
  FLAGS_OFF = %i[data_on_rows outline outline_data show_error published edit_data disable_field_list print_drill item_print_titles field_print_titles page_over_then_down
                 apply_number_formats apply_border_formats apply_font_formats apply_pattern_formats apply_alignment_formats apply_width_height_formats].freeze

  # Returns a pivot table of four fields with what its file holds of it.
  def pivot(source_ref: "Data!A1:D4", field_names: NAMES, row_fields: [0], data_fields: [2], **given)
    PARTS.completed(E::PivotTable.new(source_ref: source_ref, field_names: field_names, row_fields: row_fields, data_fields: data_fields, **given))
  end

  test "a pivot table holds what its file has besides what is given" do
    table = PARTS.completed(E::PivotTable.new(source_ref: "A1:C4", row_fields: [0], data_fields: [2, { field: 1, subtotal: :max }], items: { 0 => %w[N S] }), sheet: "Data", number: 3)
    assert_equal(
      {
        name: "PivotTable3", destination: "E1",
        cache: {
          source_type: :worksheet, source_sheet: "Data", source_ref: "A1:C4",
          fields: [{ name: "Field1", number_format_id: 0, shared_items: %w[N S] }, { name: "Max of Field2", number_format_id: 0 }, { name: "Sum of Field3", number_format_id: 0 }],
          records: [["N", 0, 0], ["S", 0, 0]]
        },
        fields: [{ axis: :row, show_all: false, items: [{ index: 0 }, { index: 1 }, { type: :default }] }, { data_field: true, show_all: false }, { data_field: true, show_all: false }],
        row_fields: [0], column_fields: [-2], page_fields: [], data_fields: [{ name: "Sum of Field3", field: 2, subtotal: :sum }, { name: "Max of Field2", field: 1, subtotal: :max }],
        data_caption: "Sum of Field3", first_header_row: 1, first_data_row: 1, first_data_column: 1
      }, table.to_h
    )
    assert_same(table, PARTS.completed(table))
    assert_same(table, PARTS.completed(table, sheet: "Other", number: 9))
  end

  test "a pivot table without data fields, without a source, and without a number is completed too" do
    table = PARTS.completed(E::PivotTable.new)
    assert_equal({ destination: "E1", cache: { source_type: :worksheet, fields: [{ name: "Field1", number_format_id: 0 }] }, fields: [{ show_all: false }], row_fields: [], column_fields: [],
                   page_fields: [], data_fields: [],
                   data_caption: "Values", first_header_row: 1, first_data_row: 1, first_data_column: 1 }, table.to_h)
  end

  test "what is given stays when a pivot table is completed" do
    given = { name: "P", destination: "B9", data_caption: "D", first_header_row: 0, first_data_row: 2, first_data_column: 3, row_page_count: 5, column_page_count: 6 }
    assert_equal(given, PARTS.completed(E::PivotTable.new(**given), number: 1).to_h.slice(*given.keys))
    cache = { source_type: :external, source_sheet: "S", source_ref: "A1:B2", fields: [{ name: "a" }, { name: "b" }], records: [[1, 2]] }
    assert_equal(E::PivotCache.new(**cache), PARTS.completed(E::PivotTable.new(cache: cache), sheet: "T").cache)
    # Records that have not a value for each field are left out, as Excel does not open a file with them.
    assert_nil(PARTS.completed(E::PivotTable.new(cache: { **cache, records: [[1, 2], [1]] })).cache.records)
  end

  test "a field of the cache without a name has the one of its first data field, or its number" do
    table = E::PivotTable.new(source_ref: "A1:C4", data_fields: [{ field: 0, name: "x" }, { field: 0, name: "y" }])
    assert_equal(%w[x Field2 Field3], PARTS.completed(table).field_names)
    assert_equal("Sum of Field1", PARTS.completed(E::PivotTable.new(data_fields: [{}])).data_caption)
  end

  test "a name stands for the sheet and the range of a source" do
    cache = pivot(source_name: "Sales").cache
    assert_equal([nil, nil, "Sales"], [cache.source_sheet, cache.source_ref, cache.source_name])
    assert_nil(PARTS.completed(E::PivotTable.new(source_name: "Sales", source_ref: "A1:B2"), sheet: "S").cache.source_sheet)
    # A source that is no range has no sheet of its own.
    assert_nil(PARTS.completed(E::PivotTable.new(source_ref: "Sales"), sheet: "S").cache.source_sheet)
    assert_nil(PARTS.completed(E::PivotTable.new, sheet: "S").cache.source_sheet)
  end

  test "source_ref has the sheet and the range of the cache" do
    ref = ->(**cache) { E::PivotTable.new(cache: cache).source_ref }
    assert_nil(E::PivotTable.new.source_ref)
    assert_equal([nil, nil, "A1:B2"], [ref.call, ref.call(source_sheet: "S"), ref.call(source_ref: "A1:B2")])
    { "S" => "S", "売上" => "売上", "_a1" => "_a1", "S 1" => "'S 1'", "It's" => "'It''s'", "1S" => "'1S'", "A1" => "'A1'", "a.b" => "'a.b'", "S\n" => "'S\n'", "\nS" => "'\nS'" }.each do |sheet, shown|
      given = ref.call(source_sheet: sheet, source_ref: "A1:B2")
      assert_equal("#{shown}!A1:B2", given)
      assert_true(given.frozen?)
      assert_equal([sheet, "A1:B2"], E::PivotTable.new(source_ref: given).cache.then { |cache| [cache.source_sheet, cache.source_ref] })
    end
  end

  test "the source, the names, and the values that are given stand for parts of the cache and the fields" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    base = E::PivotCache.new(source_sheet: "S", source_ref: "A1:B2", source_name: "N", fields: [{ name: "a", caption: "A" }, { name: "b" }], refreshed_by: "R")
    make = ->(**given) { E::PivotTable.new(cache: base, **given).cache }
    assert_same(base, make.call)
    assert_equal(base.with(source_sheet: "T", source_ref: "C1:D2", source_name: nil), make.call(source_ref: "T!C1:D2"))
    assert_equal(base.with(source_sheet: nil, source_ref: "C1:D2", source_name: nil), make.call(source_ref: :"C1:D2"))
    assert_equal(base.with(source_name: "M"), make.call(source_name: "M"))
    assert_equal(base.with(fields: [{ name: "x", caption: "A" }, { name: "y" }, { name: "z" }]), make.call(field_names: %w[x y z]))
    assert_equal([nil, "x"], E::PivotTable.new(field_names: [nil, :x]).cache.fields.map(&:name))
    assert_equal(E::PivotCache.new(source_ref: "A1"), E::PivotTable.new(source_ref: "A1").cache)
    assert_equal(E::PivotCache.new(source_name: "T"), E::PivotTable.new(source_name: "T").cache)
    assert_nil(E::PivotTable.new.cache)
  end

  test "field_names are the names in the cache if all are known" do
    assert_true([pivot.field_names, pivot.source_ref].all?(&:frozen?))
    names = ->(*given) { E::PivotTable.new(cache: { fields: given.map { |name| { name: name } } }).field_names }
    assert_equal([%w[a b], nil, nil, nil], [names.call("a", "b"), names.call("a", nil), names.call, E::PivotTable.new.field_names])
  end

  test "items: gives values, items, and records" do
    table = E::PivotTable.new(cache: { source_ref: "A1:C9", fields: [{ caption: "A" }, {}, {}] }, row_fields: [0], items: { 0 => %w[x y z], 2 => [1], 1 => nil })
    assert_equal([{ caption: "A", shared_items: %w[x y z] }, {}, { shared_items: [1] }], table.cache.fields.map { |field| field.to_h.except(:number_format_id) })
    assert_equal([["x", 0, 1], ["y", 0, 1], ["z", 0, 1]], table.cache.records)
    assert_equal([[0, 1, 2, nil], [], [0, nil]], table.fields.map { |field| field.items.map(&:index) })
    assert_equal(%i[default default], [table.fields[0].items.last.type, table.fields[2].items.last.type])
    assert_nil(E::PivotTable.new(source_ref: "A1:B2", items: { 0 => [] }).cache.records)
    held = E::PivotTable.new(cache: { source_ref: "A1:B2", fields: [{}, { shared_items: %w[p q] }] }, items: { 0 => [1] })
    assert_equal([[[1], %w[p q]], [[1, "p"], [1, "q"]]], [held.cache.fields.map(&:shared_items), held.cache.records])
    assert_equal([[], []], E::PivotTable.new(source_ref: "A1:B2", items: {}).fields.map(&:items))
    # The number of fields is that of the names, of the source, or of the fields that are used.
    counts = [{ field_names: %w[a b], source_ref: "A1:C9" }, { source_ref: "A1:C9" }, { row_fields: [4] }, { column_fields: [3] }, { page_fields: [5] }, { data_fields: [6] }, { row_fields: [-2, 1] }, { page_fields: [{}], row_fields: [0] }]
    assert_equal([2, 3, 5, 4, 6, 7, 2, 1], counts.map { |given| E::PivotTable.new(items: {}, **given).fields.size })
  end

  test "field_attrs: gives attributes of the fields and of the cache" do
    records = [[1, 2]]
    given = { cache: { source_ref: "A1:B9", records: records }, fields: [{ name: "n" }, { name: "m" }] }
    table = E::PivotTable.new(**given, field_attrs: { 0 => { sort_type: :ascending, cache_number_format_id: 4, cache_caption: "C", cache_formula: "1" }, 1 => nil })
    assert_equal([{ name: "n", show_all: false, sort_type: :ascending }, { name: "m", show_all: false }], table.fields.map(&:to_h))
    assert_equal([{ number_format_id: 4, caption: "C", formula: "1" }, { number_format_id: 0 }], table.cache.fields.map(&:to_h))
    assert_equal(records, table.cache.records)
    assert_equal([nil, :descending], E::PivotTable.new(source_ref: "A1:B9", field_attrs: [nil, { sort_type: :descending }]).fields.map(&:sort_type))
    none = E::PivotTable.new(source_ref: "A1:B9", field_attrs: { 0 => { default_subtotal: false } }, items: { 0 => %w[a b] })
    assert_equal([{ index: 0 }, { index: 1 }], none.to_h[:fields][0][:items])
  end

  test "the axis of a field follows from the lists of the pivot table" do
    axes = ->(**given) { E::PivotTable.new(fields: [{ axis: :row, data_field: true }, { axis: :values }, {}, { axis: :page }], **given).fields.map { |field| [field.axis, field.data_field?] } }
    assert_equal([[nil, false], [:values, false], [nil, false], [nil, false]], axes.call)
    assert_equal([[:page, false], [:row, true], [:column, false], [nil, true]], axes.call(row_fields: [1], column_fields: [2, -2], page_fields: [0], data_fields: [1, 3]))
    # The first of the lists that has a field counts.
    assert_equal(%i[row column], axes.call(row_fields: [0], column_fields: [0, 1], page_fields: [0, 1]).first(2).map(&:first))
    fields = [E::PivotField.new(axis: :row, name: "n"), E::PivotField.new(data_field: true)]
    E::PivotTable.new(fields: fields, row_fields: [0], data_fields: [1]).fields.zip(fields) { |held, given| assert_same(given, held) }
  end

  test "a field on an axis has items, and another one has none" do
    fields = pivot(column_fields: [1], page_fields: [3], fields: [{ items: [{ index: 4 }] }, { default_subtotal: false }, { axis: :values }]).fields
    assert_equal([[{ index: 4 }], [], [], [{ type: :default }]], fields.map { |field| field.items.map(&:to_h) })
    assert_equal([[{ index: 0 }, { index: 1 }, { type: :default }]], pivot(cache: { fields: [{ shared_items: [1, 2] }] }).fields.first(1).map { |field| field.items.map(&:to_h) })
  end

  test "the page fields give the rows and the columns that they take, and the default place below them" do
    counts = lambda do |fields, **given|
      table = PARTS.completed(E::PivotTable.new(page_fields: fields.times.to_a, **given))
      [table.row_page_count, table.column_page_count, table.destination]
    end
    assert_equal([nil, nil, "E1"], counts.call(0))
    assert_equal([4, nil, "E1"], counts.call(0, row_page_count: 4))
    assert_equal([[1, 1, "E3"], [3, 1, "E5"], [3, 1, "E5"]], [counts.call(1), counts.call(3), counts.call(3, page_wrap: 0)])
    assert_equal([[2, 2, "E4"], [3, 1, "E5"], [2, 1, "E4"]], [counts.call(3, page_wrap: 2), counts.call(3, page_wrap: 4), counts.call(2, page_wrap: 2)])
    assert_equal([[1, 3, "E3"], [2, 2, "E4"], [1, 3, "E3"]], [counts.call(3, page_over_then_down: true), counts.call(3, page_wrap: 2, page_over_then_down: true), counts.call(3, page_wrap: 4, page_over_then_down: true)])
    assert_equal([7, 8, "E9"], counts.call(3, row_page_count: 7, column_page_count: 8))
    assert_equal([3, 1, "E5"], counts.call(3, row_page_count: 7))
    assert_equal([3, 1, "B9"], counts.call(3, destination: "B9"))
  end

  test "with brings what follows from a change up to date" do
    table = pivot(items: { 0 => %w[N S] })
    assert_same(table, table.with)
    moved = table.with(row_fields: ["Quarter"], column_fields: ["Region"])
    assert_equal([[1], [0], %i[column row] + [nil, nil]], [moved.row_fields, moved.column_fields, moved.fields.map(&:axis)])
    assert_equal([[0, 1, nil], [nil], [], []], moved.fields.map { |field| field.items.map(&:index) })
    # A field that leaves its axis keeps its values, and loses a default subtotal that stands alone.
    assert_equal([[0, 1, nil], [], [], []], moved.with(row_fields: []).fields.map { |field| field.items.map(&:index) })
    assert_equal(table, moved.with(row_fields: [0], column_fields: []))
    assert_equal("Max of Sales", table.with(data_fields: [{ field: "Sales", subtotal: :max }]).data_caption)
    assert_equal("C", table.with(data_caption: "C").with(data_fields: [1]).data_caption)
    assert_equal(["C", "Sum of Sales"], [table.with(data_caption: "C"), table].map(&:data_caption))
    assert_equal([[nil, nil], [2, 1], [1, 2], [2, 1]], [table, table.with(page_fields: [1, 3]), table.with(page_fields: [1, 3], page_over_then_down: true), table.with(page_fields: [1, 3], row_page_count: 9)].map { |held| [held.row_page_count, held.column_page_count] })
    paged = table.with(page_fields: [1, 3])
    assert_equal([[1, 2], [nil, nil], [2, 1]], [paged.with(page_wrap: 1), paged.with(page_fields: []), paged.with(tag: "t")].map { |held| [held.row_page_count, held.column_page_count] })
    assert_equal("t", table.with(tag: "t").tag)
    assert_equal(NAMES.first(3) + ["New"], table.with(field_names: %w[Region Quarter Sales New]).field_names)
  end

  test "with keeps what a change has no effect on" do
    fields = [{ sort_type: :descending, items: [{ type: :default }] }, { name: "Q", items: [{ index: 0 }] }, {}, { items: [{ type: :default }] }]
    table = pivot(row_fields: [-2, 0], data_fields: [2, 2], fields: fields, page_fields: [3], row_page_count: 7, column_page_count: 8)
    assert_equal(E::PivotTable.new(**table.to_h, tag: "t"), table.with(tag: "t"))
    assert_equal([[-2, 0]] * 3, [table.with(tag: "t"), table.with(data_fields: [1, 2]), table.with(data_fields: [1, 2, 3])].map(&:row_fields))
    assert_equal([[0]] * 3, [table.with(data_fields: [1]), table.with(data_fields: []), table.with(data_fields: nil)].map(&:row_fields))
    assert_equal([[0], [3, -2]], table.with(column_fields: [3, -2]).then { |held| [held.row_fields, held.column_fields] })
    assert_equal([[-2, 0], [3]], table.with(column_fields: [3]).then { |held| [held.row_fields, held.column_fields] })
    # So does a field on an axis whose items a file does not list.
    unlisted = E::PivotTable.new(cache: { source_ref: "A1:A2", fields: [{ name: "a", shared_items: [1] }] }, row_fields: [0], fields: [{ items: [{ type: :default }] }])
    assert_equal([{ type: :default }], unlisted.with(tag: "t").fields[0].items.map(&:to_h))
    moved = table.with(row_fields: [1], page_fields: [])
    assert_equal([:descending, [], []], [moved.fields[0].sort_type, moved.fields[0].items, moved.fields[3].items])
    assert_equal([{ index: 0 }], moved.fields[1].items.map(&:to_h))
    assert_equal([[7, 8], [1, 1], [1, 1], [1, 1]], [{ tag: "t" }, { page_wrap: 2 }, { page_over_then_down: true }, { page_fields: [1] }].map { |change| table.with(**change).then { |held| [held.row_page_count, held.column_page_count] } })
  end

  test "with moves the values of several data fields" do
    table = pivot(row_fields: [0], data_fields: [1, 2])
    axes = ->(held) { [held.row_fields, held.column_fields] }
    assert_equal([[0], [-2]], axes.call(table))
    assert_equal([[0, -2], []], axes.call(table.with(data_on_rows: true)))
    assert_equal([[0], [-2]], axes.call(table.with(data_on_rows: true).with(data_on_rows: false)))
    assert_equal([[0], []], axes.call(table.with(data_fields: [1])))
    assert_equal([[0], []], axes.call(table.with(data_fields: [])))
    assert_equal([[0], [-2]], axes.call(table.with(data_fields: [1, 2, 3])))
    assert_equal([[0, -2], []], axes.call(table.with(row_fields: [0, -2])))
    assert_equal([[0], [3, -2]], axes.call(table.with(column_fields: [3])))
    assert_equal([[0], [3, -2]], axes.call(table.with(data_on_rows: true).with(column_fields: [3, -2])))
    assert_equal([[-2, 0], []], axes.call(table.with(row_fields: [-2, 0])))
  end

  test "with completes only a pivot table that has its fields" do
    bare = E::PivotTable.new(source_ref: "A1:B2", row_fields: [0])
    assert_equal(E::PivotTable.new(source_ref: "A1:B2", row_fields: [1]), bare.with(row_fields: [1]))
    loaded = E::PivotTable.new(source_ref: "S!A1:B2", field_names: %w[a b], fields: [{}, {}], row_fields: [0])
    # The name, the place, and the style leave a loaded pivot table as it is otherwise.
    assert_equal(E::PivotTable.new(**loaded.to_h, name: "N", destination: "B2", style_info: "S"), loaded.with(name: "N", destination: "B2", style_info: "S"))
    assert_equal([{ type: :default }], loaded.with(tag: "t").fields[0].items.map(&:to_h))
    assert_nil(loaded.with(tag: "t").name)
  end

  test "a pivot table takes its fields by index, by name, and as their parts" do
    table = E::PivotTable.new(field_names: NAMES, row_fields: ["Region", :Rep], column_fields: [1], page_fields: ["Rep", 2, { field: "Quarter", item: 1 }, E::PivotPageField.new(field: 0)],
                              data_fields: ["Sales", 3, { field: "Rep", base_field: "Region", subtotal: :count }, E::PivotDataField.new(field: 1)])
    assert_equal([[0, 3], [1]], [table.row_fields, table.column_fields])
    assert_equal([{ field: 3 }, { field: 2 }, { field: 1, item: 1 }, { field: 0 }], table.page_fields.map(&:to_h))
    given = E::PivotDataField.new(field: 1, base_field: 0)
    assert_same(given, E::PivotTable.new(data_fields: [given]).data_fields[0])
    list = Class.new(Array)
    assert_equal([1], E::PivotTable.new(page_fields: list[1]).page_fields.map(&:field))
    assert_equal([[1, 2]], E::PivotCache.new(records: list[list[1, 2]]).records)
    assert_equal([{ field: 2 }, { field: 3 }, { field: 3, subtotal: :count, base_field: 0 }, { field: 1 }], table.data_fields.map(&:to_h))
    assert_equal('pivot table field "x" is not in field_names ["Region", "Quarter", "Sales", "Rep"]', rejection { table.with(row_fields: ["x"]) })
    assert_equal('pivot table field "x" is a name; pass field_names: to resolve it', rejection { E::PivotTable.new(page_fields: ["x"]) })
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_equal("page_fields must be an Array or nil (got 5)", rejection { E::PivotTable.new(page_fields: 5) })
    assert_equal("page_fields must hold Elements::PivotPageField or Hash values (got [1])", rejection { E::PivotTable.new(page_fields: [[1]]) })
    assert_equal("shared_items must be an Array or nil (got \"x\")", rejection { E::PivotCacheField.new(shared_items: "x") })
    assert_equal("records must be an Array or nil (got \"x\")", rejection { E::PivotCache.new(records: "x") })
    assert_equal("record must be an Array or nil (got 5)", rejection { E::PivotCache.new(records: [5]) })
  end

  test "a flag that is as the default is not held" do
    FLAGS_ON.each do |flag|
      assert_equal([true, true, false], [nil, true, false].map { |value| E::PivotTable.new(flag => value).public_send(:"#{flag}?") }, flag)
      assert_equal([nil, nil, false], [nil, true, false].map { |value| E::PivotTable.new(flag => value).to_h[flag] }, flag)
    end
    FLAGS_OFF.each do |flag|
      assert_equal([false, true, false], [nil, true, false].map { |value| E::PivotTable.new(flag => value).public_send(:"#{flag}?") }, flag)
      # A file says of outline that it is off, too.
      assert_equal([nil, true, (false if flag == :outline)], [nil, true, false].map { |value| E::PivotTable.new(flag => value).to_h[flag] }, flag)
    end
    held = lambda do |klass, flags, default|
      flags.each do |flag, off|
        assert_equal([default, true, false], [nil, true, false].map { |value| klass.new(flag => value).public_send(:"#{flag}?") }, flag)
        assert_equal(off, [nil, true, false].map { |value| klass.new(flag => value).to_h[flag] }, flag)
      end
    end
    held.call(E::PivotCache, { save_data: [nil, nil, false], enable_refresh: [nil, nil, false] }, true)
    held.call(E::PivotCache, { optimize_memory: [nil, true, nil] }, false)
    held.call(E::PivotField, { compact: [nil, true, false], outline: [nil, true, false], subtotal_top: [nil, true, false], default_subtotal: [nil, nil, false] }, true)
    held.call(E::PivotField, { show_all: [false, true, false], data_field: [nil, true, nil], insert_blank_row: [nil, true, nil], insert_page_break: [nil, true, nil], include_new_items_in_filter: [nil, true, nil] }, false)
  end

  test "the attributes that only a file gives are held, and every part is frozen" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    cache = { refreshed_by: "A", refreshed_version: 6, created_version: 5, record_count: 9 }
    page = { field: 1, hierarchy: -1, caption: "C" }
    parts = [E::PivotCache.new(**cache), E::PivotPageField.new(**page), E::PivotField.new(number_format_id: 3), E::PivotItem.new(index: 2), E::PivotCacheField.new(name: "a"), E::PivotTable.new]
    assert_equal([{ **cache, fields: [] }, page, { number_format_id: 3, show_all: false }, { index: 2 }, { name: "a", number_format_id: 0 }], parts.first(5).map(&:to_h))
    assert_equal([true] * 6, parts.map(&:frozen?))
    { E::PivotCache => :fields, E::PivotField => :items, E::PivotTable => :cache }.each { |klass, key| assert_match(/\A#{key}\b/, rejection { klass.new(key => 5) }) }
    assert_match(/\Afields\b/, rejection { E::PivotTable.new(fields: 5) })
  end

  test "the values of the file format become Symbols, and an unknown one stays" do
    { axis: { "axisRow" => :row, "axisCol" => :column, "axisPage" => :page, "axisValues" => :values }, sort_type: { "manual" => :manual, "ascending" => :ascending, "descending" => :descending } }.each do |name, values|
      { **values, "new" => "new", nil => nil }.each { |given, held| assert_equal(held, loaded_object(E::PivotField, name => given).public_send(name)) }
    end
    { "data" => :data, "default" => :default, "sum" => :sum, "countA" => :count_a, "avg" => :average, "max" => :max, "min" => :min, "product" => :product, "count" => :count, "stdDev" => :standard_deviation,
      "stdDevP" => :standard_deviation_p, "var" => :variance, "varP" => :variance_p, "grand" => :grand, "blank" => :blank, "new" => "new" }.each { |given, held| assert_equal(held, loaded_object(E::PivotItem, type: given).type) }
    { "worksheet" => :worksheet, "external" => :external, "consolidation" => :consolidation, "scenario" => :scenario, "new" => "new" }.each { |given, held| assert_equal(held, loaded_object(E::PivotCache, source_type: given).source_type) }
  end

  test "a value of the cache is a text, a number, a flag, a date, or none" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    time = Time.utc(2024, 1, 2, 3, 4, 5)
    given = ["a", :b, 1, 1.5, 3r, true, false, nil, Date.new(2024, 1, 2), DateTime.new(2024, 1, 2, 3, 4, 5), time, Time.new(2024, 1, 2, 0, 0, 0, "+09:00"), time + 0.5]
    values = E::PivotCacheField.new(shared_items: given).shared_items
    assert_equal(["a", "b", 1, 1.5, 3.0, true, false, nil, Date.new(2024, 1, 2), time, time, Date.new(2024, 1, 2), time], values)
    assert_equal([Integer, Float, Date, Time, Time, Date], values.values_at(2, 4, 8, 9, 10, 11).map(&:class))
    assert_equal([values], E::PivotCache.new(records: [given]).records)
    assert_true(Ractor.shareable?(values))
    assert_equal([[[], nil], [[]]], [[E::PivotCacheField.new(shared_items: []).shared_items, E::PivotCache.new(records: []).records], E::PivotCache.new(records: [nil]).records])
  end

  test "the pivot table of a sheet is made of its keywords, or is a loaded one" do
    held = HELPERS.held_pivot_table({ source_ref: "A1:B2", cache_id: 4, sheet: "S" }, "Data", 2)
    assert_equal(["PivotTable2", "Data!A1:B2"], [held.name, held.source_ref])
    assert_same(held, HELPERS.held_pivot_table(held, "Other", 3))
    assert_equal("PivotTable3", HELPERS.held_pivot_table(Class.new(Hash)[source_ref: "A1:B2"], nil, 3).name)
  end

  test "the parts of a pivot table go with its other keywords" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    entry = { source_ref: "A1:B2", row_fields: [0], data_fields: [{ field: 1 }], cache_id: 1, sheet: "S" }
    records = [[1, 2], [3, 4]]
    good = [{}, { fields: nil }, { fields: [] }, { fields: [{}, {}] }, { fields: [{ axis: :row, data_field: false }, { axis: nil, data_field: true }] }, { cache: {} }, { cache: { records: [] } }, { cache: { records: records } }]
    good.each { |given| assert_nothing_raised { HELPERS.check_pivot_parts({ **entry, **given }) } }
    assert_nothing_raised { HELPERS.check_pivot_parts({ unknown: 1 }) }
    said = "which is not what row_fields:, column_fields:, page_fields:, and data_fields: say"
    { { fields: [{}] } => "pivot_table fields: takes a Hash for each of the 2 fields of the source, got [{}]",
      { fields: [{}, { axis: :page, name: "x" }] } => "pivot_table fields: the field 1 has {axis: :page}, #{said}",
      { fields: [{ data_field: true }, {}] } => "pivot_table fields: the field 0 has {data_field: true}, #{said}",
      { fields: [{ axis: :row }, { data_field: false }] } => "pivot_table fields: the field 1 has {data_field: false}, #{said}",
      { cache: { records: [[1, 2], [1]] } } => "pivot_table cache records: takes an Array of 2 values for each record, got [1]",
      { cache: { records: [5] } } => "record must be an Array or nil (got 5)" }.each do |given, message|
      assert_equal(message, rejection { HELPERS.check_pivot_parts({ **entry, **given }) })
    end
  end

  test "a list of parts is of Hashes with the keys and the values of the part" do
    assert_equal([{ axis: :row, items: [{ type: :sum }] }, {}], HELPERS.pivot_part_list(:fields, [{ "axis" => :row, items: [{ "type" => :sum }] }, {}], "c"))
    assert_equal([{ name: "a" }], HELPERS.pivot_part_list(:cache_fields, [{ "name" => "a" }], "c"))
    assert_equal([{ index: 1 }], HELPERS.pivot_part_list(:items, Class.new(Array)[{ index: 1 }], "c"))
    assert_equal([{ items: nil }], HELPERS.pivot_part_list(:fields, [{ items: nil }], "c"))
    { [:fields, 5] => "c: takes an Array of Hashes, got 5", [:fields, [{}, 5]] => "c: takes an Array of Hashes, got [{}, 5]",
      [:fields, [{ axis: :bogus }]] => /axis.*:bogus/, [:fields, [{ items: [{ type: :bogus }] }]] => /type.*:bogus/, [:fields, [{ items: 5 }]] => "c items: takes an Array of Hashes, got 5",
      [:items, [{ items: [] }]] => "unknown keyword: :items for c", [:cache_fields, [{ axis: :row }]] => "unknown keyword: :axis for c",
      [:fields, [{ show_all: 5 }]] => /\Ac show_all: takes .*, got 5\z/, [:items, [{ index: -1 }]] => /\Ac index: takes .*, got -1\z/ }.each do |(kind, parts), message|
      raised = rejection { HELPERS.pivot_part_list(kind, parts, "c") }
      message.is_a?(Regexp) ? assert_match(message, raised) : assert_equal(message, raised)
    end
  end

  test "the parts of a pivot table become Hashes, and other values stay" do
    item = E::PivotItem.new(index: 1)
    assert_equal({ index: 1 }, HELPERS.plain_pivot_part(item))
    assert_equal({ a: [{ index: 1 }, 5], b: { c: { index: 1 } }, d: "x" }, HELPERS.plain_pivot_part({ a: [item, 5], b: { c: item }, d: "x" }))
    assert_equal([{ items: [{ index: 1 }] }], HELPERS.plain_pivot_part([E::PivotField.new(items: [item])]).map { |field| field.slice(:items) })
  end

  test "the source range of a pivot table is given in one place, or in places that agree" do
    source = HELPERS.method(:pivot_source)
    assert_equal("S!A1:B2", source.call("S!A1:B2", nil, {}, nil))
    assert_equal("S!A1:B2", source.call(nil, :"S!A1:B2", {}, nil))
    assert_equal("S!A1:B2", source.call(nil, nil, { source_sheet: "S", source_ref: "A1:B2", fields: 5 }, nil))
    assert_equal("'S'!A1:B2", source.call("'S'!A1:B2", "S!A1:B2", { source_sheet: "S", source_ref: "A1:B2" }, "N"))
    assert_nil(source.call(nil, nil, {}, "N"))
    assert_equal("Invalid pivot_table source_ref: nil", rejection { source.call(nil, nil, {}, nil) })
    assert_equal("Invalid pivot_table source_ref: \"!A1\"", rejection { source.call("!A1", nil, {}, nil) })
    assert_equal("pivot_table is given the range S!A1:B2 and the range S!A1:B3; give one of them", rejection { source.call("S!A1:B2", "S!A1:B2", { source_sheet: "S", source_ref: "A1:B3" }, nil) })
    assert_equal("pivot_table is given the range S!A1:B2 and the range T!A1:B2; give one of them", rejection { source.call(nil, "S!A1:B2", { source_sheet: "T", source_ref: "A1:B2" }, nil) })
    assert_true(HELPERS.same_pivot_source?("'It''s'!A1", "It's!A1"))
    assert_true(HELPERS.same_pivot_source?("It's!A1", "'It''s'!A1"))
    assert_false(HELPERS.same_pivot_source?("A1", "S!A1"))
    assert_false(HELPERS.same_pivot_source?("S!A1", "S!A2"))
  end

  test "the names of the fields are given in one place, or in places that agree" do
    names = HELPERS.method(:pivot_table_names)
    cache = { fields: [{ name: "a" }, { name: "b" }] }
    assert_equal([%w[x], nil, %w[x], %w[x]], [{}, {}, { fields: [] }, { fields: [{ name: "a" }, {}] }].zip([%w[x], nil, %w[x], %w[x]]).map { |held, given| names.call(given, held) })
    assert_equal([%w[a b]] * 2, [names.call(nil, cache), names.call(%w[a b], cache)])
    assert_equal('pivot_table is given the field_names: ["a"] and the names ["a", "b"] in cache:; give one of them', rejection { names.call(%w[a], cache) })
  end

  test "a page field is given by its name, its index, or a Hash" do
    page = ->(field) { HELPERS.resolve_pivot_page_field(field, %w[a b]) }
    assert_equal([{ field: 1 }] * 4, ["b", :b, 1, { "field" => "b", item: nil }].map(&page))
    assert_equal({ field: 0, item: 2, name: "n" }, page.call(E::PivotPageField.new(field: 0, item: 2, name: "n")))
    assert_equal("pivot table page field {item: 1} needs field:", rejection { page.call({ item: 1 }) })
    assert_equal("unknown keyword: :bogus for pivot_table page_fields", rejection { page.call({ field: 1, bogus: 1 }) })
    assert_equal('pivot table field "c" is not in field_names ["a", "b"]', rejection { page.call("c") })
    assert_same(NAMES, HELPERS.pivot_field_entry(NAMES))
  end

  test "the numbers and the dates of a file" do
    assert_equal([1, -12, 1.5, 1.0, 1000.0, 10], %w[1 -12 1.5 1.0 1E3 010].map { |text| PARTS.number(text) })
    assert_equal([Integer, Integer, Float, Float, Float, Float], ["1", "-12", "1.5", "1.0", "1E3", "1\n2"].map { |text| PARTS.number(text).class })
    assert_equal([Date.new(2024, 2, 29), Date.new(2024, 1, 2), Time.utc(2024, 2, 1, 3, 4, 5), Time.utc(2024, 2, 1, 23, 59, 59), Time.utc(2024, 2, 1, 0, 0, 1), Time.utc(2024, 2, 1, 0, 1), Time.utc(2024, 2, 1, 1)],
                 %w[2024-02-29T00:00:00 2024-01-02 2024-02-01T03:04:05Z 2024-02-01T23:59:59 2024-02-01T00:00:01 2024-02-01T00:01:00 2024-02-01T01:00:00].map { |text| PARTS.date(text) })
    assert_true(PARTS.date("2024-02-01T03:04:05").frozen?)
    ["2023-02-29T00:00:00", "2024-02-01T24:00:00", "2024-02-01T00:60:00", "2024-02-01T00:00:60", "x", "", "x2024-01-02", "\n2024-01-02"].each { |text| assert_equal(text, PARTS.date(text)) }
  end
end

# The pivot tables of the files that a build and a stream write, and of files of other programs. A
# built, a streamed, and a loaded one are equal, and +to_h+ gives what +pivot_table+ of a sheet takes.
class PivotTableFilesTest < Test::Unit::TestCase
  E = Xlsxrb::Elements
  ROWS = [%w[Region Quarter Sales Rep], ["N", "Q1", 10, "a"], ["S", "Q2", 20, "b"], ["N", "Q2", 5.5, "c"]].freeze
  FLAGS_ON = PivotTableTest::FLAGS_ON
  FLAGS_OFF = PivotTableTest::FLAGS_OFF
  # Pivot tables that have every member of every part between them.
  GIVEN = {
    plain: {},
    named: { name: "P", destination: "F20", field_names: ROWS.first },
    column: { column_fields: ["Quarter"], style_info: "PivotStyleMedium9" },
    values: { data_fields: ["Sales", { field: "Sales", subtotal: :count_numbers }], data_caption: "Values" },
    values_on_rows: { data_fields: ["Sales", { field: "Sales", subtotal: :average, name: "Mean" }], data_on_rows: true },
    items: { column_fields: [1], items: { 0 => %w[N S], 1 => ["Q1", 1, 2.5, nil, true, false, Date.new(2024, 1, 2), Time.utc(2024, 1, 2, 3, 4, 5)] } },
    numbers: { items: { 0 => [1, 2.0] } },
    pages: { page_fields: ["Quarter", { field: "Rep", item: 1 }], items: { 1 => %w[Q1 Q2], 3 => %w[a b c] }, page_wrap: 1, page_over_then_down: true },
    olap_page: { page_fields: [{ field: 1, hierarchy: -1, name: "[Q]", caption: "Quarter" }], destination: "B9" },
    data_field: { data_fields: [{ field: 2, name: "Share", subtotal: :sum, show_data_as: :percent_of_total, base_field: 0, base_item: 0, number_format_id: 10 }] },
    fields: {
      fields: [
        { axis: :row, name: "Area", show_all: true, compact: false, outline: false, subtotal_top: false, number_format_id: 3, sort_type: :descending, default_subtotal: false,
          insert_blank_row: true, insert_page_break: true, include_new_items_in_filter: true, items: [{ index: 1 }, { index: 0 }, { type: :sum }, { type: :count_a }] },
        { compact: true, outline: true, subtotal_top: true, sort_type: :manual }, { data_field: true }, {}
      ]
    },
    cache: {
      cache: {
        source_type: :worksheet, save_data: false, enable_refresh: false, refreshed_by: "A & B", refreshed_version: 6, created_version: 5, record_count: 3, optimize_memory: true,
        records: [["N", "Q1", 10, "a"], ["S", nil, 20, "b"]],
        fields: [{ name: "Region", number_format_id: 4, caption: "Area", formula: "1+1", shared_items: %w[N S] }, { name: "Quarter" }, { name: "Sales" }, { name: "Rep" }]
      }
    },
    texts: { grand_total_caption: "Total", error_caption: "#", missing_caption: "-", tag: "t\n<", indent: 2, first_header_row: 0, first_data_row: 2, first_data_column: 3,
             created_version: 6, updated_version: 7, min_refreshable_version: 3 },
    style: { style_info: { name: "S", show_row_headers: true, show_column_headers: false, show_row_stripes: true, show_column_stripes: false, show_last_column: true } },
    flags: { **FLAGS_ON.to_h { |flag| [flag, false] }, **FLAGS_OFF.to_h { |flag| [flag, true] } },
    default_flags: { **FLAGS_ON.to_h { |flag| [flag, true] }, **FLAGS_OFF.to_h { |flag| [flag, false] } }
  }.freeze

  # Returns the pivot table that is built, and the ones of the files that a build and a stream write.
  def pivots(source = "Data!A1:D4", **given)
    define = lambda do |w|
      w.sheet("Data") { |s| ROWS.each { |row| s.row(row) } }
      w.sheet("Report") { |s| s.pivot_table(source, row_fields: ["Region"], data_fields: ["Sales"], **given) }
    end
    of = ->(workbook) { workbook["Report"].pivot_tables.first }
    built = Xlsxrb.build(&define)
    [of.call(built), *[Xlsxrb.write(built), Xlsxrb.write(&define)].map { |bytes| of.call(Xlsxrb.load(StringIO.new(bytes))) }]
  end

  # Returns the pivot tables of sheets that are given the keywords +given+ with nothing else, in a build and in a stream.
  def handed(given, strict: true)
    define = lambda do |w|
      w.sheet("Data") { |s| ROWS.each { |row| s.row(row) } }
      w.sheet("Report") { |s| s.pivot_table(**given) }
    end
    [Xlsxrb.build(strict_excel_mode: strict, &define), Xlsxrb.load(StringIO.new(Xlsxrb.write(strict_excel_mode: strict, &define)))].map { |workbook| workbook["Report"].pivot_tables.first }
  end

  def parts(pivot)
    [pivot, pivot.cache, pivot.style_info, *pivot.cache.fields, *pivot.fields, *pivot.fields.flat_map { |field| field.items || [] }, *pivot.page_fields, *pivot.data_fields].compact
  end

  test "a built, a streamed, and a loaded pivot table are equal" do
    GIVEN.each do |name, given|
      built, *read = pivots(**given)
      read.each { |pivot| assert_equal(built.to_h, pivot.to_h, name) }
      assert_equal([built, built], read, name)
      assert_equal([built.hash] * 2, read.map(&:hash), name)
    end
  end

  test "every member of a pivot table and of its parts is given a value by one of the pivot tables above" do
    unset = Hash.new { |hash, klass| hash[klass] = klass.const_get(:VALUE_ATTRIBUTES).dup }
    GIVEN.each_value { |given| parts(pivots(**given).first).each { |part| unset[part.class] -= part.to_h.keys } }
    assert_equal(8, unset.size)
    # A name stands in place of the sheet and the range of the source; the test of it is below.
    assert_equal({ E::PivotCache => [:source_name] }, unset.reject { |_, members| members.empty? })
  end

  test "to_h gives what new takes, and what pivot_table takes in a build and in a stream" do
    GIVEN.each do |name, given|
      built, read, = pivots(**given)
      parts(read).each do |part|
        assert_equal(part, part.class.new(**part.to_h), name)
        assert_no_value_objects(part.to_h)
      end
      assert_equal([built] * 2, handed(read.to_h), name)
      # The Hash that new takes can have the parts as they are.
      assert_equal(read, E::PivotTable.new(**read.deconstruct_keys(nil)), name)
      assert_equal([built] * 2, handed(read.deconstruct_keys(nil).compact), name) unless defined?(RBS::Test)
    end
  end

  def assert_no_value_objects(value)
    case value
    when Hash then value.each_value { |part| assert_no_value_objects(part) }
    when Array then value.each { |part| assert_no_value_objects(part) }
    else assert_not_kind_of(E::ValueObject, value)
    end
  end

  test "a pivot table and its parts are frozen and can be shared between Ractors" do
    GIVEN.each do |name, given|
      pivots(**given).each { |pivot| assert_true(Ractor.shareable?(pivot), name) }
    end
  end

  test "the source of a pivot table is a range or a name" do
    built, read, streamed = pivots
    assert_equal(["Data!A1:D4", "Data", "A1:D4", nil], [built.source_ref, built.cache.source_sheet, built.cache.source_ref, built.cache.source_name])
    assert_equal([built, built], [read, streamed])
    named = pivots(nil, source_name: "Sales", field_names: ROWS.first)
    named.each { |pivot| assert_equal([nil, nil, nil, "Sales", ROWS.first], [pivot.source_ref, pivot.cache.source_sheet, pivot.cache.source_ref, pivot.cache.source_name, pivot.field_names]) }
    assert_equal([named.first] * 2, named.last(2))
    assert_equal([named.first] * 2, handed(named.last.to_h))
    # A name takes the place of the range, as Excel does not open a file with both.
    assert_equal(named.first, pivots(source_name: "Sales", field_names: ROWS.first).first)
  end

  test "the pivot tables of files that other programs wrote can be given to pivot_table" do
    files = %w[
      fixtures/reader_generated/reader_pivot_deep_generated_by_sdk.xlsx fixtures/reader_generated/reader_pivot_table_generated_by_sdk.xlsx
      ../vendor/docs/ECMA-376-Part1/OfficeOpenXML-SpreadsheetMLStyles/PivotTableFormats.xlsx
    ].map { |path| File.expand_path("../#{path}", __dir__) }.select { |path| File.exist?(path) }
    given = files.flat_map do |path|
      workbook = Xlsxrb.load(path)
      workbook.sheets.flat_map { |sheet| sheet.pivot_tables.map { |pivot| [workbook, sheet, pivot] } }
    end
    assert_operator(given.size, :>=, 22)
    # The tables of one file differ in their style, so a few of them are enough for the time this takes.
    given.each_slice(5).map(&:first).each do |workbook, sheet, pivot|
      define = lambda do |w|
        workbook.sheets.each do |source|
          next unless [sheet.name, pivot.cache.source_sheet].include?(source.name)

          w.sheet(source.name) do |s|
            (0..source.rows.map(&:index).max.to_i).each { |index| s.row(source.row_at(index)&.values || []) }
            s.pivot_table(**pivot.to_h) if source.equal?(sheet)
          end
        end
      end
      # A file can lack what every pivot table that is written has: the items of a field on an axis, and the caption of the values.
      expected = pivot.with(data_caption: pivot.data_caption || pivot.data_fields.first.name)
      assert_equal([expected] * 2, [Xlsxrb.build(&define), Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))].map { |again| again[sheet.name].pivot_tables.first }, sheet.name)
    end
  end
end
