# frozen_string_literal: true

require_relative "test_helper"
require_relative "support/excel_rules"
require "zip"

class WorkbookViewAndCalcPropertiesTest < Test::Unit::TestCase
  def write_and_read(workbook_properties: {}, workbook_view: {}, calculation_properties: {})
    workbook = Xlsxrb::Elements::Workbook.new(
      sheets: [Xlsxrb::Elements::Worksheet.new(name: "A"), Xlsxrb::Elements::Worksheet.new(name: "B")],
      workbook_properties: workbook_properties,
      workbook_view: workbook_view,
      calculation_properties: calculation_properties
    )
    Tempfile.create(["workbook_view", ".xlsx"]) do |f|
      f.binmode
      f.write(Xlsxrb.write(workbook))
      f.close
      yield Xlsxrb::Ooxml::Reader.new(f.path)
    end
  end

  test "write emits the active tab and full calculation on load from workbook view and calc properties" do
    write_and_read(
      workbook_properties: { update_links: :never },
      workbook_view: { active_sheet_index: 1 },
      calculation_properties: { full_calculation_on_load: true }
    ) do |reader|
      assert_equal(1, reader.workbook_views[:active_tab])
      assert_equal(true, reader.calculation_properties[:full_calculation_on_load])
    end
  end

  test "write omits book views and calc properties unless they are requested" do
    write_and_read(workbook_properties: { update_links: :never }) do |reader|
      assert_nil(reader.workbook_views[:active_tab])
      assert_nil(reader.calculation_properties[:full_calculation_on_load])
    end
  end

  test "WorkbookBuilder supports active_sheet, first_sheet, show_sheet_tabs, and tab_ratio" do
    Tempfile.create(["wb_views", ".xlsx"]) do |f|
      wb = Xlsxrb.build do |b|
        b.sheet("First") { |s| s.row([1]) }
        b.sheet("Second", active: true) { |s| s.row([2]) }
        b.sheet("Third") { |s| s.row([3]) }
        b.first_sheet = "Second"
        b.show_sheet_tabs = false
        b.tab_ratio = 750
      end
      f.binmode
      f.write(Xlsxrb.write(wb))
      f.close

      read_wb = Xlsxrb.load(f.path)
      assert_equal(1, read_wb.active_sheet_index)
      assert_equal("Second", read_wb.active_sheet&.name)
      assert_equal(1, read_wb.first_sheet_index)
      assert_equal("Second", read_wb.first_sheet&.name)
      assert_equal(false, read_wb.show_sheet_tabs?)
      assert_equal(750, read_wb.tab_ratio)

      # Verify sheet XML tabSelected uniqueness in zip
      Zip::File.open(f.path) do |zip|
        s1 = zip.read("xl/worksheets/sheet1.xml")
        s2 = zip.read("xl/worksheets/sheet2.xml")
        s3 = zip.read("xl/worksheets/sheet3.xml")

        assert_not_include(s1, 'tabSelected="1"')
        assert_include(s2, 'tabSelected="1"')
        assert_not_include(s3, 'tabSelected="1"')
      end
    end
  end

  test "StreamWriter supports active sheet, first_sheet, show_sheet_tabs, and tab_ratio" do
    Tempfile.create(["stream_views", ".xlsx"]) do |f|
      Xlsxrb.write(f.path) do |w|
        w.show_sheet_tabs = false
        w.tab_ratio = 600
        w.sheet("S1") { |s| s.row(["A"]) }
        w.sheet("S2", active: true) { |s| s.row(["B"]) }
        w.sheet("S3") { |s| s.row(["C"]) }
        w.first_sheet = "S2"
      end

      read_wb = Xlsxrb.load(f.path)
      assert_equal(1, read_wb.active_sheet_index)
      assert_equal("S2", read_wb.active_sheet&.name)
      assert_equal(1, read_wb.first_sheet_index)
      assert_equal("S2", read_wb.first_sheet&.name)
      assert_equal(false, read_wb.show_sheet_tabs?)
      assert_equal(600, read_wb.tab_ratio)
    end
  end

  test "WorkbookBuilder and StreamWriter support workbook_view and calculation_properties and sync with top-level view accessors" do
    wb = Xlsxrb.build do |b|
      b.workbook_view(active_sheet_index: 1, first_sheet_index: 2, show_sheet_tabs: false, tab_ratio: 420)
      assert_equal(1, b.active_sheet)
      assert_equal(2, b.first_sheet)
      assert_equal(false, b.show_sheet_tabs?)
      assert_equal(420, b.tab_ratio)
      assert_equal(1, b.workbook_view.active_sheet_index)

      b.calculation_properties(full_calculation_on_load: true)
      assert_true(b.calculation_properties.full_calculation_on_load?)

      b.active_sheet = "Second"
      assert_nil(b.workbook_view.active_sheet_index)
      b.first_sheet = "First"
      assert_nil(b.workbook_view.first_sheet_index)

      b.sheet("First") { |s| s.row([1]) }
      b.sheet("Second") { |s| s.row([2]) }
      b.sheet("Third") { |s| s.row([3]) }
      b.workbook_view = { active_sheet_index: 2, first_sheet_index: 1, show_sheet_tabs: true, tab_ratio: 650 }
      b.calculation_properties = { full_calculation_on_load: false }
    end

    assert_equal(2, wb.active_sheet_index)
    assert_equal("Third", wb.active_sheet&.name)
    assert_equal(1, wb.first_sheet_index)
    assert_equal("Second", wb.first_sheet&.name)
    assert_true(wb.show_sheet_tabs?)
    assert_equal(650, wb.tab_ratio)
    assert_false(wb.full_calculation_on_load?)

    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.workbook_view(active_sheet_index: 1, first_sheet_index: 2, show_sheet_tabs: false, tab_ratio: 420)
      assert_equal(1, w.active_sheet)
      assert_equal(2, w.first_sheet)
      assert_equal(false, w.show_sheet_tabs?)
      assert_equal(420, w.tab_ratio)

      w.calculation_properties(full_calculation_on_load: true)
      assert_true(w.calculation_properties.full_calculation_on_load?)

      w.sheet("First") { |s| s.row([1]) }
      w.sheet("Second") { |s| s.row([2]) }
      w.sheet("Third") { |s| s.row([3]) }
    end

    loaded = Xlsxrb.load(StringIO.new(io.string))
    assert_equal(1, loaded.active_sheet_index)
    assert_equal("Second", loaded.active_sheet&.name)
    assert_equal(2, loaded.first_sheet_index)
    assert_equal("Third", loaded.first_sheet&.name)
    assert_false(loaded.show_sheet_tabs?)
    assert_equal(420, loaded.tab_ratio)
    assert_true(loaded.full_calculation_on_load?)
  end

  test "raises ArgumentError when setting hidden sheet as active sheet" do
    assert_raise(ArgumentError) do
      Xlsxrb.build do |b|
        b.sheet("Visible") { |s| s.row([1]) }
        b.sheet("Hidden", state: :hidden, active: true) { |s| s.row([2]) }
      end
    end

    assert_raise(ArgumentError) do
      Xlsxrb.build do |b|
        b.sheet("Visible") { |s| s.row([1]) }
        b.sheet("Hidden", state: :hidden) { |s| s.row([2]) }
        b.active_sheet = "Hidden"
      end
    end
  end

  test "automatically selects first visible sheet as active tab when first sheet is hidden" do
    Tempfile.create(["hidden_first", ".xlsx"]) do |f|
      wb = Xlsxrb.build do |b|
        b.sheet("HiddenSheet", state: :hidden) { |s| s.row([1]) }
        b.sheet("VisibleSheet") { |s| s.row([2]) }
      end
      f.binmode
      f.write(Xlsxrb.write(wb))
      f.close

      read_wb = Xlsxrb.load(f.path)
      assert_equal(1, read_wb.active_sheet_index)
      assert_equal("VisibleSheet", read_wb.active_sheet&.name)

      Zip::File.open(f.path) do |zip|
        s1 = zip.read("xl/worksheets/sheet1.xml")
        s2 = zip.read("xl/worksheets/sheet2.xml")

        assert_not_include(s1, 'tabSelected="1"')
        assert_include(s2, 'tabSelected="1"')
      end
    end
  end

  test "WorkbookProperties round-trips all workbookPr attributes through build and stream" do
    props = {
      date1904: true,
      code_name: "ThisWorkbook",
      filter_privacy: true,
      default_theme_version: 166_925,
      refresh_all_connections: true,
      update_links: :user_set
    }

    wb = Xlsxrb.build do |b|
      assert_raises(ArgumentError) { b.workbook_properties(refresh_all: true) }
      b.workbook_properties(**props)
      b.sheet("S") { |s| s.row([1]) }
    end

    mem_bytes = Xlsxrb.write(wb)
    stream_io = StringIO.new
    Xlsxrb.write(stream_io) do |w|
      assert_raises(ArgumentError) { w.workbook_properties(refresh_all: true) }
      w.workbook_properties(**props)
      w.sheet("S") { |s| s.row([1]) }
    end
    stream_bytes = stream_io.string

    [mem_bytes, stream_bytes].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))

      loaded = Xlsxrb.load(StringIO.new(bytes))
      loaded_props = loaded.workbook_properties
      assert_true(loaded_props.date1904?)
      assert_equal("ThisWorkbook", loaded_props.code_name)
      assert_true(loaded_props.filter_privacy?)
      assert_equal(166_925, loaded_props.default_theme_version)
      assert_true(loaded_props.refresh_all_connections?)
      assert_equal(:user_set, loaded_props.update_links)
    end
  end
end
