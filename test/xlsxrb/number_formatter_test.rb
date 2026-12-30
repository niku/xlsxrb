# frozen_string_literal: true

require "test_helper"

class NumberFormatterTest < Test::Unit::TestCase
  cover Xlsxrb::NumberFormatter

  test "general and default formatting" do
    assert_equal("", Xlsxrb::NumberFormatter.formatted(nil))
    assert_equal("1042", Xlsxrb::NumberFormatter.formatted(1042, "General"))
    assert_equal("1042", Xlsxrb::NumberFormatter.formatted(1042, "GENERAL"))
    assert_equal("1042", Xlsxrb::NumberFormatter.formatted(1042.0, "General"))
    assert_equal("1042.5", Xlsxrb::NumberFormatter.formatted(1042.5, "General"))
    assert_equal("-1042", Xlsxrb::NumberFormatter.formatted(-1042, "General"))
    assert_equal("Hello", Xlsxrb::NumberFormatter.formatted("Hello", "General"))
    assert_equal("1042", Xlsxrb.format_value(1042))
    assert_equal("NaN", Xlsxrb::NumberFormatter.formatted(Float::NAN))
    assert_equal("NaN", Xlsxrb::NumberFormatter.formatted(Float::NAN, "General"))
    assert_equal("Infinity", Xlsxrb::NumberFormatter.formatted(Float::INFINITY, "General"))
    assert_equal("-Infinity", Xlsxrb::NumberFormatter.formatted(-Float::INFINITY, "0.#{"0" * 2000}"))
    assert_equal(Encoding::UTF_8, Xlsxrb::NumberFormatter.formatted("Hello", "@").encoding)
    assert_equal(Encoding::UTF_8, Xlsxrb::NumberFormatter.formatted("", "@").encoding)
  end

  test "boolean formatting" do
    assert_equal("TRUE", Xlsxrb::NumberFormatter.formatted(true))
    assert_equal("FALSE", Xlsxrb::NumberFormatter.formatted(false))
  end

  test "cell error formatting" do
    assert_equal("#DIV/0!", Xlsxrb::NumberFormatter.formatted(Xlsxrb::Elements::CellError::DIV0))
    assert_equal("#N/A", Xlsxrb::NumberFormatter.formatted("#N/A"))
    assert_equal("#VALUE!", Xlsxrb::NumberFormatter.formatted("#VALUE!"))
  end

  test "integer and zero padding" do
    assert_equal("1042", Xlsxrb::NumberFormatter.formatted(1042, "0"))
    assert_equal("001042", Xlsxrb::NumberFormatter.formatted(1042, "000000"))
    assert_equal("-001042", Xlsxrb::NumberFormatter.formatted(-1042, "000000"))
    assert_equal("05010", Xlsxrb::NumberFormatter.formatted(5010, "00000"))
  end

  test "fixed-point decimals and thousand separators" do
    assert_equal("1042.00", Xlsxrb::NumberFormatter.formatted(1042, "0.00"))
    assert_equal("1042.0000", Xlsxrb::NumberFormatter.formatted(1042, "0.0000"))
    assert_equal("1042.000000000", Xlsxrb::NumberFormatter.formatted(1042, "0.000000000"))
    assert_equal("1,042", Xlsxrb::NumberFormatter.formatted(1042, "#,##0"))
    assert_equal("1,042.00", Xlsxrb::NumberFormatter.formatted(1042, "#,##0.00"))
    assert_equal("1,042.000", Xlsxrb::NumberFormatter.formatted(1042, "#,##0.000"))
    assert_equal("-1,042.50", Xlsxrb::NumberFormatter.formatted(-1042.5, "#,##0.00"))
  end

  test "percentages" do
    assert_equal("104200%", Xlsxrb::NumberFormatter.formatted(1042, "0%"))
    assert_equal("57%", Xlsxrb::NumberFormatter.formatted(0.569999999995, "0%"))
    assert_equal("12.50%", Xlsxrb::NumberFormatter.formatted(0.125, "0.00%"))
    assert_equal("104200.00%", Xlsxrb::NumberFormatter.formatted(1042, "0.00%"))
  end

  test "scientific notation" do
    assert_equal("1.04E+03", Xlsxrb::NumberFormatter.formatted(1042, "0.00E+00"))
    assert_equal("1.0E+3", Xlsxrb::NumberFormatter.formatted(1042, "##0.0E+0"))
  end

  test "negative patterns with sections" do
    assert_equal("1,042", Xlsxrb::NumberFormatter.formatted(1042, "#,##0 ;(#,##0)"))
    assert_equal("(1,042)", Xlsxrb::NumberFormatter.formatted(-1042, "#,##0 ;(#,##0)"))

    assert_equal("1,042", Xlsxrb::NumberFormatter.formatted(1042, "#,##0 ;[Red](#,##0)"))
    assert_equal("(1,042)", Xlsxrb::NumberFormatter.formatted(-1042, "#,##0 ;[Red](#,##0)"))

    assert_equal("1,042.00", Xlsxrb::NumberFormatter.formatted(1042, "#,##0.00;(#,##0.00)"))
    assert_equal("(1,042.00)", Xlsxrb::NumberFormatter.formatted(-1042, "#,##0.00;(#,##0.00)"))

    assert_equal("1,042.00", Xlsxrb::NumberFormatter.formatted(1042, "#,##0.00;[Red](#,##0.00)"))
    assert_equal("(1,042.00)", Xlsxrb::NumberFormatter.formatted(-1042, "#,##0.00;[Red](#,##0.00)"))

    acct = "_-* #,##0.00\\ _€_-;\\-* #,##0.00\\ _€_-;_-* \"-\"??\\ _€_-;_-@_-"
    assert_equal("1,042.00", Xlsxrb::NumberFormatter.formatted(1042, acct))
    assert_equal("-1,042.00", Xlsxrb::NumberFormatter.formatted(-1042, acct))
  end

  test "currencies" do
    assert_equal("$20.51", Xlsxrb::NumberFormatter.formatted(20.51, "\"$\"#,##0.00"))
    assert_equal("$20.51", Xlsxrb::NumberFormatter.formatted(20.51, "$#,##0.00"))
    assert_equal("$20.51", Xlsxrb::NumberFormatter.formatted(20.51, "[$$-409]#,##0.00"))
    assert_equal("€ 20.51", Xlsxrb::NumberFormatter.formatted(20.51, "[$€-2] #,##0.00"))
    assert_equal("£20.51", Xlsxrb::NumberFormatter.formatted(20.51, "[$£-809]#,##0.00"))
    assert_equal("¥1,042", Xlsxrb::NumberFormatter.formatted(1042, "[$¥-411]#,##0"))
    assert_equal("¥1,042", Xlsxrb::NumberFormatter.formatted(1042, "¥#,##0"))
  end

  test "text formats" do
    assert_equal("1042", Xlsxrb::NumberFormatter.formatted(1042, "@"))
    assert_equal("Sample", Xlsxrb::NumberFormatter.formatted("Sample", "@"))
    assert_equal("Value: Sample", Xlsxrb::NumberFormatter.formatted("Sample", "Value: @"))
  end

  test "date and datetime formats" do
    dt = DateTime.new(2015, 1, 25, 8, 15, 0)
    assert_equal("01-25-15", Xlsxrb::NumberFormatter.formatted(dt, "mm-dd-yy"))
    assert_equal("25-Jan-15", Xlsxrb::NumberFormatter.formatted(dt, "d-mmm-yy"))
    assert_equal("25-Jan", Xlsxrb::NumberFormatter.formatted(dt, "d-mmm"))
    assert_equal("Jan-15", Xlsxrb::NumberFormatter.formatted(dt, "mmm-yy"))
    assert_equal("1/25/15 8:15", Xlsxrb::NumberFormatter.formatted(dt, "m/d/yy h:mm"))
    assert_equal("8:15", Xlsxrb::NumberFormatter.formatted(dt, "h:mm"))
    assert_equal("8:15:00", Xlsxrb::NumberFormatter.formatted(dt, "h:mm:ss"))
    assert_equal("8:15 AM", Xlsxrb::NumberFormatter.formatted(dt, "h:mm AM/PM"))
    assert_equal("2015/01/25 08:15:00", Xlsxrb::NumberFormatter.formatted(dt, "yyyy/mm/dd hh:mm:ss"))
    assert_equal("2015-01-25", Xlsxrb::NumberFormatter.formatted(dt, "yyyy-mm-dd"))

    d = Date.new(2014, 6, 1)
    assert_equal("06-01-14", Xlsxrb::NumberFormatter.formatted(d, "mm-dd-yy"))
    assert_equal("2014-06-01", Xlsxrb::NumberFormatter.formatted(d, "yyyy-mm-dd"))
  end

  test "numeric serial date conversions" do
    assert_equal("06-01-14", Xlsxrb::NumberFormatter.formatted(41_791, "mm-dd-yy"))
    assert_equal("2014-06-01", Xlsxrb::NumberFormatter.formatted(41_791, "yyyy-mm-dd"))
    assert_equal("06-02-18", Xlsxrb::NumberFormatter.formatted(41_791, "mm-dd-yy", date1904: true))

    # Time serial 0.0751 (1:48:09)
    assert_equal("1:48", Xlsxrb::NumberFormatter.formatted(0.0751, "h:mm"))
    assert_equal("1:48:09", Xlsxrb::NumberFormatter.formatted(0.0751, "h:mm:ss"))
    assert_equal("48:09", Xlsxrb::NumberFormatter.formatted(0.0751, "mm:ss"))
    assert_equal("1:48:09", Xlsxrb::NumberFormatter.formatted(0.0751, "[h]:mm:ss"))
  end

  test "the format code of a style index is resolved from a parsed styles Hash" do
    styles = {
      cell_formats: [
        { number_format_id: 0 },
        { number_format_id: 14 },
        { number_format_id: 165 },
        { number_format_id: 0, cell_style_format_id: 0 }
      ],
      cell_style_formats: [
        { number_format_id: 9 }
      ],
      number_formats: {
        165 => "$#,##0.00"
      }
    }

    assert_equal("General", Xlsxrb::NumberFormatter._format_code_for(0, styles))
    assert_equal("mm-dd-yy", Xlsxrb::NumberFormatter._format_code_for(1, styles))
    assert_equal("$#,##0.00", Xlsxrb::NumberFormatter._format_code_for(2, styles))
    assert_equal("0%", Xlsxrb::NumberFormatter._format_code_for(3, styles))
    assert_nil(Xlsxrb::NumberFormatter._format_code_for(nil, styles))
    assert_nil(Xlsxrb::NumberFormatter._format_code_for(10, styles))
    assert_nil(Xlsxrb::NumberFormatter._format_code_for(0, nil))
  end

  test "format_type classification and boolean predicates" do
    assert_nil(Xlsxrb::NumberFormatter.format_type(nil))
    assert_equal(:general, Xlsxrb::NumberFormatter.format_type(""))
    assert_equal(:general, Xlsxrb::NumberFormatter.format_type("General"))
    assert_equal(:text, Xlsxrb::NumberFormatter.format_type("@"))

    # Dates
    %w[mm-dd-yy d-mmm-yy d-mmm mmm-yy yyyy-mm-dd yyyy\\-mm\\-dd m/d/yyyy [$-409]dd-mmm-yyyy].each do |code|
      assert_equal(:date, Xlsxrb::NumberFormatter.format_type(code), "Expected :date for #{code}")
      assert_true(Xlsxrb::NumberFormatter.date_format?(code))
      assert_true(Xlsxrb::NumberFormatter.date_only_format?(code))
      assert_false(Xlsxrb::NumberFormatter.datetime_format?(code))
      assert_false(Xlsxrb::NumberFormatter.time_format?(code))
    end

    # Datetimes
    ["m/d/yy h:mm", "yyyy-mm-dd hh:mm:ss", "yyyy\\-mm\\-dd\\ hh:mm:ss"].each do |code|
      assert_equal(:datetime, Xlsxrb::NumberFormatter.format_type(code), "Expected :datetime for #{code}")
      assert_true(Xlsxrb::NumberFormatter.date_format?(code))
      assert_false(Xlsxrb::NumberFormatter.date_only_format?(code))
      assert_true(Xlsxrb::NumberFormatter.datetime_format?(code))
      assert_false(Xlsxrb::NumberFormatter.time_format?(code))
    end

    # Times
    ["h:mm AM/PM", "h:mm:ss AM/PM", "h:mm", "h:mm:ss", "mm:ss", "[h]:mm:ss", "mmss.0"].each do |code|
      assert_equal(:time, Xlsxrb::NumberFormatter.format_type(code), "Expected :time for #{code}")
      assert_true(Xlsxrb::NumberFormatter.date_format?(code))
      assert_false(Xlsxrb::NumberFormatter.date_only_format?(code))
      assert_false(Xlsxrb::NumberFormatter.datetime_format?(code))
      assert_true(Xlsxrb::NumberFormatter.time_format?(code))
    end

    # Numbers
    ["0", "0.00", "#,##0.00", "0%", "0.00E+00", "$#,##0.00", "[Red]#,##0"].each do |code|
      assert_equal(:number, Xlsxrb::NumberFormatter.format_type(code), "Expected :number for #{code}")
      assert_false(Xlsxrb::NumberFormatter.date_format?(code))
      assert_false(Xlsxrb::NumberFormatter.datetime_format?(code))
      assert_false(Xlsxrb::NumberFormatter.time_format?(code))
    end
  end

  test "Elements::Styles precomputed number format classifications" do
    raw_styles = {
      cell_formats: [
        { number_format_id: 0 },
        { number_format_id: 14 },
        { number_format_id: 20 },
        { number_format_id: 22 },
        { number_format_id: 165 },
        { number_format_id: 166 },
        { number_format_id: 0, cell_style_format_id: 0 }
      ],
      cell_style_formats: [
        { number_format_id: 15 }
      ],
      number_formats: {
        165 => "yyyy\\-mm\\-dd",
        166 => "[h]:mm:ss"
      }
    }

    styles = Xlsxrb::Elements::Styles.new(raw_styles)
    assert_instance_of(Xlsxrb::Elements::Styles, styles)
    assert_equal(raw_styles, styles.to_h)
    assert_equal(7, styles.cell_formats.size)

    # Style 0: General
    assert_equal("General", styles.number_format(0))
    assert_equal(:general, styles.format_type(0))
    assert_false(styles.date_format?(0))

    # Style 1: Builtin 14 (mm-dd-yy)
    assert_equal("mm-dd-yy", styles.number_format(1))
    assert_equal(:date, styles.format_type(1))
    assert_true(styles.date_format?(1))
    assert_true(styles.date_only_format?(1))
    assert_false(styles.datetime_format?(1))
    assert_false(styles.time_format?(1))

    # Style 2: Builtin 20 (h:mm)
    assert_equal("h:mm", styles.number_format(2))
    assert_equal(:time, styles.format_type(2))
    assert_true(styles.date_format?(2))
    assert_false(styles.date_only_format?(2))
    assert_false(styles.datetime_format?(2))
    assert_true(styles.time_format?(2))

    # Style 3: Builtin 22 (m/d/yy h:mm)
    assert_equal("m/d/yy h:mm", styles.number_format(3))
    assert_equal(:datetime, styles.format_type(3))
    assert_true(styles.date_format?(3))
    assert_false(styles.date_only_format?(3))
    assert_true(styles.datetime_format?(3))
    assert_false(styles.time_format?(3))

    # Style 4: Custom Date (yyyy-mm-dd)
    assert_equal("yyyy\\-mm\\-dd", styles.number_format(4))
    assert_equal(:date, styles.format_type(4))
    assert_true(styles.date_format?(4))
    assert_true(styles.date_only_format?(4))

    # Style 5: Custom Time ([h]:mm:ss)
    assert_equal("[h]:mm:ss", styles.number_format(5))
    assert_equal(:time, styles.format_type(5))
    assert_true(styles.date_format?(5))
    assert_true(styles.time_format?(5))

    # Style 6: Inherited from cell_style_formats (Builtin 15 = d-mmm-yy)
    assert_equal("d-mmm-yy", styles.number_format(6))
    assert_equal(:date, styles.format_type(6))
    assert_true(styles.date_format?(6))

    # Out-of-bounds & invalid style indices
    assert_nil(styles.number_format(999))
    assert_nil(styles.format_type(999))
    assert_false(styles.date_format?(999))
    assert_false(styles.datetime_format?(999))
    assert_false(styles.time_format?(999))
    assert_nil(styles.number_format(nil))
    assert_false(styles.date_format?(nil))
    assert_nil(styles.number_format(-1))
    assert_false(styles.date_format?(-1))

    # The lookups the readers use ask an Elements::Styles for the answer.
    assert_equal("mm-dd-yy", Xlsxrb::NumberFormatter._format_code_for(1, styles))
    assert_equal(:date, Xlsxrb::NumberFormatter._format_type_for(1, styles))
  end

  test "Ooxml::StylesParser.parse returns Elements::Styles with precomputed classifications" do
    xml = <<~XML
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <numFmts count="1">
          <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
        </numFmts>
        <cellXfs count="2">
          <xf numFmtId="0"/>
          <xf numFmtId="164"/>
        </cellXfs>
      </styleSheet>
    XML

    parsed = Xlsxrb::Ooxml::StylesParser.parse(xml)
    assert_instance_of(Xlsxrb::Elements::Styles, parsed)
    assert_equal(2, parsed.cell_formats.size)
    assert_false(parsed.date_format?(0))
    assert_true(parsed.date_format?(1))
    assert_equal("yyyy-mm-dd", parsed.number_format(1))
    assert_equal(:date, parsed.format_type(1))

    # Empty XML returns empty Elements::Styles
    empty_parsed = Xlsxrb::Ooxml::StylesParser.parse("")
    assert_instance_of(Xlsxrb::Elements::Styles, empty_parsed)
    assert_nil(empty_parsed.number_format(0))
  end

  test "NumberFormatter checkers accept optional number_format_id" do
    assert_true(Xlsxrb::NumberFormatter.date_format?(nil, 14))
    assert_true(Xlsxrb::NumberFormatter.date_only_format?(nil, 14))
    assert_false(Xlsxrb::NumberFormatter.time_format?(nil, 14))
    assert_false(Xlsxrb::NumberFormatter.datetime_format?(nil, 14))

    assert_true(Xlsxrb::NumberFormatter.date_format?(nil, 20))
    assert_true(Xlsxrb::NumberFormatter.time_format?(nil, 20))
    assert_false(Xlsxrb::NumberFormatter.date_only_format?(nil, 20))

    assert_true(Xlsxrb::NumberFormatter.date_format?(nil, 22))
    assert_true(Xlsxrb::NumberFormatter.datetime_format?(nil, 22))

    assert_false(Xlsxrb::NumberFormatter.date_format?(nil, 1))
    assert_false(Xlsxrb::NumberFormatter.time_format?(nil, 1))
  end

  test "Elements::Cell format classification methods" do
    date_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 44_927, number_format: "yyyy-mm-dd")
    assert_equal(:date, date_cell.format_type)
    assert_true(date_cell.date_format?)
    assert_false(date_cell.time_format?)

    time_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 0.5, number_format: "hh:mm:ss")
    assert_equal(:time, time_cell.format_type)
    assert_true(time_cell.date_format?)
    assert_true(time_cell.time_format?)

    num_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, value: 123, number_format: "#,##0.00")
    assert_equal(:number, num_cell.format_type)
    assert_false(num_cell.date_format?)
    assert_false(num_cell.time_format?)

    plain_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 3, value: "hello")
    assert_nil(plain_cell.format_type)
    assert_false(plain_cell.date_format?)
    assert_false(plain_cell.time_format?)
  end

  test "NumberFormatter.format_type ignores backslash-escaped literal characters" do
    ["0\\y0", "#,##0\\d", "0.0\\m", "0\\h\\s"].each do |code|
      assert_equal(:number, Xlsxrb::NumberFormatter.format_type(code), "Expected :number for #{code.inspect}")
      assert_false(Xlsxrb::NumberFormatter.date_format?(code))
    end

    assert_equal(:date, Xlsxrb::NumberFormatter.format_type("0\\\\y"))
  end

  test "quoted literals, backslash escapes, and locale brackets in date formats" do
    assert_equal("2024年1月15日", Xlsxrb::NumberFormatter.formatted(45_306, "yyyy\"年\"m\"月\"d\"日\""))
    assert_equal("2024年01月15日", Xlsxrb::NumberFormatter.formatted(Date.new(2024, 1, 15), "yyyy\"年\"mm\"月\"dd\"日\""))
    assert_equal("2024-01-15 at 08:05", Xlsxrb::NumberFormatter.formatted(DateTime.new(2024, 1, 15, 8, 5, 0), 'yyyy-mm-dd" at "hh:mm'))
    assert_equal("2024年1月15日 8時5分", Xlsxrb::NumberFormatter.formatted(DateTime.new(2024, 1, 15, 8, 5, 0), 'yyyy"年"m"月"d"日" h"時"m"分"'))
    assert_equal("8時05分09秒", Xlsxrb::NumberFormatter.formatted(DateTime.new(2024, 1, 15, 8, 5, 9), 'h"時"mm"分"ss"秒"'))
    assert_equal("2024m01d15", Xlsxrb::NumberFormatter.formatted(Date.new(2024, 1, 15), 'yyyy\mmm\ddd'))
    assert_equal("2024 %999999d", Xlsxrb::NumberFormatter.formatted(Date.new(2024, 1, 15), 'yyyy" %999999d"'))
    assert_equal("15-Jan-2024", Xlsxrb::NumberFormatter.formatted(Date.new(2024, 1, 15), "[$-409]dd-mmm-yyyy"))
    assert_equal("2024年1月15日", Xlsxrb::NumberFormatter.formatted(45_306, '[$-411]yyyy"年"m"月"d"日"'))
  end

  test "elapsed time duration formats compute cumulative hours, minutes, and seconds" do
    assert_equal("0:00:00", Xlsxrb::NumberFormatter.formatted(0, "[h]:mm:ss"))
    assert_equal("01:48:09", Xlsxrb::NumberFormatter.formatted(0.0751, "[hh]:mm:ss"))
    assert_equal("108:09", Xlsxrb::NumberFormatter.formatted(0.0751, "[m]:ss"))
    assert_equal("6489", Xlsxrb::NumberFormatter.formatted(0.0751, "[s]"))
    assert_equal("36:00:00", Xlsxrb::NumberFormatter.formatted(1.5, "[h]:mm:ss"))
    assert_equal("36時間00分", Xlsxrb::NumberFormatter.formatted(1.5, '[h]"時間"mm"分"'))
    assert_equal("36:00:00.50", Xlsxrb::NumberFormatter.formatted(1.5 + (0.5 / 86_400.0), "[h]:mm:ss.00"))
    assert_equal("1087344:00:00", Xlsxrb::NumberFormatter.formatted(45_306, "[h]:mm:ss"))
    assert_equal("1087346:57:47", Xlsxrb::NumberFormatter.formatted(45_306.123456789, "[h]:mm:ss"))
    assert_equal("24:00:00", Xlsxrb::NumberFormatter.formatted(Date.new(1900, 1, 1), "[h]:mm:ss"))
    assert_equal("-1", Xlsxrb::NumberFormatter.formatted(-1, "[h]:mm:ss"))
  end

  test "the format category of a style index is resolved from a parsed styles Hash or from an object that answers format_type" do
    styles = {
      cell_formats: [
        { number_format_id: 14 },
        { number_format_id: 22 },
        { number_format_id: 20 },
        { number_format_id: 164 },
        { number_format_id: 2 }
      ],
      number_formats: { 164 => "yyyy-mm-dd" }
    }

    assert_equal(:date, Xlsxrb::NumberFormatter._format_type_for(0, styles))
    assert_equal(:datetime, Xlsxrb::NumberFormatter._format_type_for(1, styles))
    assert_equal(:time, Xlsxrb::NumberFormatter._format_type_for(2, styles))
    assert_equal(:date, Xlsxrb::NumberFormatter._format_type_for(3, styles))
    assert_equal(:number, Xlsxrb::NumberFormatter._format_type_for(4, styles))
    assert_nil(Xlsxrb::NumberFormatter._format_type_for(nil, styles))
    assert_nil(Xlsxrb::NumberFormatter._format_type_for(0, nil))

    duck = Struct.new(:type_map) do
      def format_type(idx) = type_map[idx]
    end.new({ 0 => :date, 1 => :number })

    assert_equal(:date, Xlsxrb::NumberFormatter._format_type_for(0, duck))
    assert_equal(:number, Xlsxrb::NumberFormatter._format_type_for(1, duck))
  end

  # Each row is a value, a format code, and the text that Excel shows for them, without the spaces at its ends.
  def assert_shown(*rows)
    rows.each { |value, code, shown| assert_equal(shown, Xlsxrb::NumberFormatter.formatted(value, code), "#{value.inspect} with #{code.inspect}") }
  end

  test "sections, their conditions, and the sign are shown as in Excel" do
    assert_shown(
      [-5, '[>100]"big";0', "-5"], [-5, '[<0]"neg "0;0', "neg 5"], [-5, "[<=0]0.0;0", "-5.0"], [-5, "[>=0]0.0;0", "5"], [-5, "[>0]0.0;0", "5"], [-5, "[=1]0.0;0", "-5"],
      [-5, "[<100]0.0;0", "-5.0"], [-5, "[>10]0;[>5]0.0;0.00", "-5.00"], [-5, "[>10]0;[<-1]0.0;0.00", "5.0"], [-5, "[=0]0;[<0]0.0;0.00", "5.0"],
      [7, "[=0]0;[<0]0.0;0.00", "7.00"], [-5, "[<-10]0;0.0", "5.0"], [-5, "[<>0]0.0;0", "-5.0"], [0, '[<>0]0.0;0"z"', "0z"], [5, "[<0]0;0.0", "5.0"],
      [5, "0;[<3]0.0;0.00", "5"], [-5, "0;[<3]0.0;0.00", "-5.0"], [0, "0;[<3]0.0;0.00", "0.0"], [-0.001, "0.00;-0.00", "-0.00"], [-0.001, "0.00;(0.00)", "(0.00)"],
      [-0.4, "#,##0;[Red](#,##0)", "(0)"], [-0.4, '0;-0;"zero"', "-0"], [0.4, '0;-0;"zero"', "0"], [-5, "0;", ""], [-5, "0;;", ""], [-5, '0;;"z"', ""], [0, "0;-0;", ""],
      [0, "0;-0", "0"], [-5, "0;-0;;", "-5"], [5, ";;;", ""], ["abc", ";;;", ""], ["abc", "0;-0", "abc"], ["abc", "0;@", "abc"], [-5, "0;@", "-5"], [0, "0;-0;@", "0"],
      ["abc", "0;-0;@", "abc"], ["abc", '0;-0;0;"txt"', "txt"], ["abc", '"<"@">"', "<abc>"], [5, '"<"@">"', "5"], [-5, "@", "-5"], ["a b ", "@@", "a b a b "],
      [45_292.5, "h:mm;@", "12:00"], [45_292.5, "[<1]h:mm;yyyy/m/d", "2024/1/1"], [0.5, "[<1]h:mm;yyyy/m/d", "12:00"], [45_292.5201, "m/d(aaa);@", "1/1(月)"],
      [45_292.5, 'yyyy/m/d;;"none"', "2024/1/1"], [0, 'yyyy/m/d;;"none"', "none"], [-5, '[=0]"z";0', "-5"], [5, '[=0]"z";0', "5"], [-5, "[<-10]0;0", "5"],
      [5, "[<-10]0;0", "5"], [-20, "[<-10]0;0", "20"], [-5, '[>0]0;[=0]"z";0.0', "-5.0"], [-5, "[=5]0;0", "-5"], [-5, "[=-3]0;0", "-5"], [-5, "[>-3]0;0", "5"],
      [-2, "[>-3]0;0", "-2"], [-5, "[>1]0;0", "-5"], [-5, "0;[<3]0.0", "-5.0"], [2, "0;[<3]0.0", "2"], [0, "0;[<3]0.0", "0.0"], [70, "[>100]0;[<50]0.0;", ""],
      [-5, "[>=0]0;[<-3]0.0;0.00", "5.0"], [-1, "[>=0]0;[<-3]0.0;0.00", "-1.00"], [-5, "[<=-3]0;0", "5"], [-5, "[>5]0;[>=-10]0.0;0.00", "-5.0"],
      [-5, '[<5]"a"0;"b"0', "-a5"], [1.5, '[>1.25]"a"0.0;"b"0.0', "a1.5"], [-5, '[<100]"small";"big"', "-small"], [-5, '[>100]"big";"small"', "-small"],
      [-5, "[=-5]0.0;0", "5.0"], [-5, '[=-5]"a"0;0', "a5"], [-0.4, "[>100]0;0", "0"], [-0.0, '0;-0;"z"', "z"], [5, "0.0;;", "5.0"],
      [1_000_000, "#,##0;(#,##0)", "1,000,000"], [-1_000_000.5, "#,##0.0;(#,##0.0)", "(1,000,000.5)"], [1_234_567.5, "[$¥-411]#,##0;[Red]-[$¥-411]#,##0", "¥1,234,568"],
      [-1_234_567.5, "[$¥-411]#,##0;[Red]-[$¥-411]#,##0", "-¥1,234,568"], [-1_234_567.5, '"¥"#,##0;"¥"-#,##0', "¥-1,234,568"],
      [1_234_567.5, '#,##0_ ;[Red]\-#,##0\ ', "1,234,568"], [-1_234_567.5, '#,##0_ ;[Red]\-#,##0\ ', "-1,234,568"], [-1_234_567.5, "#,##0;△#,##0", "△1,234,568"],
      [0.05, "0.0%;-0.0%;-", "5.0%"], [0, "0.0%;-0.0%;-", "-"], [-5, "#,##0;[Red]-#,##0", "-5"], [-1234.5, "#,##0.00;[Red]-#,##0.00", "-1,234.50"],
      [-1234.5, "#,##0.00_);[Red](#,##0.00)", "(1,234.50)"], [-1234, "#,##0_);(#,##0)", "(1,234)"], [1234, "#,##0_);(#,##0)", "1,234"], [0, '0;-0;"-"', "-"],
      [0, '0;-0;"zero"', "zero"], [0, '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-', "-"], [0, '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', "-"],
      [0, "#,##0;-#,##0;", ""], [0, "0;-0;;@", ""], ["abc", '0;-0;0;"<"@">"', "<abc>"], [5, '[>100]"big";"small"', "small"], [500, '[>100]"big";"small"', "big"],
      [95, '[>=80]"A";[>=50]"B";"C"', "A"], [45_292.5, "[$-409]m/d/yy h:mm AM/PM;@", "1/1/24 12:00 PM"], [-5, "0;0", "5"], [5, '"a;b"0', "a;b5"], [5, '0\;', "5;"],
      [1, '"on";;"off"', "on"], [-1234, '#,##0;"▲"#,##0', "▲1,234"], [-1234, "#,##0;▲ #,##0", "▲ 1,234"]
    )
  end

  test "the places of digits, separators, scale, and text are shown as in Excel" do
    assert_shown(
      [20.51, "[$€-2] #,##0.00", "€ 20.51"], [-20.51, '"$"#,##0.00', "-$20.51"], [-20.51, "[$$-409]#,##0.00", "-$20.51"], [-5, '0"%"', "-5%"], [-0.125, "0.0%", "-12.5%"],
      [0.5, "0.0 %", "50.0 %"], [0.5, "%0", "%50"], [1_234_567, "0,", "1235"], [1_234_567, "0,.0", "1234.6"], [1_234_567, "0.0,", "1234.6"],
      [1_234_567, "#,##0.00,,", "1.23"], [1_234_567, "0,000", "1,234,567"], [1_234_567, "#,#", "1,234,567"], [12, "0,000", "0,012"], [12, "#,###", "12"],
      [12, "?,???", "12"], [1_234_567, "##,##0", "1,234,567"], [1_234_567, '#","##0', "1234,567"], [1234.5, "0 000", "1 235"], [1_234_567, "0 000", "1234 567"],
      [12, "00-00", "00-12"], [12, "##-##", "-12"], [12, "??-??", "-12"], [1234, "##-##", "12-34"], [1.5, "0.0-0", "1.5-0"], [1.23456, "0.00 00", "1.23 46"],
      [1.5, "0.0?", "1.5"], [1.5, "?0.0??", "1.5"], [5, "???", "5"], [0, "???", ""], [0, "?", ""], [0, "#.#", "."], [0, "0.#", "0."], [0, ".0", ".0"], [0.05, ".0", ".1"],
      [1.96, "0.0", "2.0"], [9.995, "0.00", "10.00"], [999.995, "#,##0.00", "1,000.00"], [99_999.5, "#,##0", "100,000"], [-0.5, "0", "-1"], [0.5, "0", "1"],
      [1.5, "0", "2"], [5, "* 0", "5"], [5, '"$"* 0', "$5"], [5, '"$"_(0', "$ 5"], [5, "(* 0_)", "(5"], [5, "-0", "-5"], [-5, "-0", "--5"], [5, "+0", "+5"],
      [-5, "+0", "-+5"], [5, "0.", "5."], [5, '0".0"', "5.0"], [0.30000000000000004, "0.00000000000000000000", "0.30000000000000000000"], [5, '"a""b"0', "ab5"],
      [5, '0\y', "5y"], [5, '0"y"', "5y"], [10_000_000_000.0, "#,##0", "10,000,000,000"], [1.0e+20, "#,##0", "100,000,000,000,000,000,000"], [1.0e-20, "0.00", "0.00"],
      [-0.001, '"x"', "-x"], [-5, '"x"', "-x"], [1234.5, "0,000.0", "1,234.5"], [1.5, ".0", "1.5"], [12.5, ".00", "12.50"], [0.5, "#,##0.0#", "0.5"],
      [1.1, "0.0##", "1.1"], [1.123, "0.0##", "1.123"], [1.1, "0.#0", "1.10"], [100, "0.0#%", "10000.0%"], [1.5, '0 "a" 0', "0 a 2"], [12, "0-0-0", "0-1-2"],
      [0.05, "0.0%", "5.0%"], [3, '"第"0"回"', "第3回"], [5, '0"\"', "5\\"], [5, '\"0', "\"5"], [3, '0"個"', "3個"], [12, '0"%"', "12%"], [1234, '#,##0"円"', "1,234円"],
      [1234, '#,##0 "USD"', "1,234 USD"], [5, '0.0"kg"', "5.0kg"], [5, '0\ "kg"', "5 kg"], [1234, '"¥"#,##0', "¥1,234"], [1234, "[$¥-411]#,##0", "¥1,234"],
      [1234.5, "[$€-407]#,##0.00", "€1,234.50"], [1234.5, '#,##0.00\ [$€-407]', "1,234.50 €"], ["abc", '@"様"', "abc様"], [1_234_567, '0.0,,"M"', "1.2M"],
      [1_234_567, "#,##0,", "1,235"], [1_234_567, '#,##0,"K"', "1,235K"], [1_234_567_890, "(000) 000-0000", "(123) 456-7890"],
      [9_012_345_678, "000-0000-0000", "090-1234-5678"], [1_234_567, "000-0000", "123-4567"], [7, '"No."000', "No.007"], [1.005, "0.00", "1.01"], [0.285, "0.00", "0.29"],
      [2.5, "0", "3"], [-0.001, "0.00", "0.00"], [-0.4, "0", "0"], [0.1234, "0.00%", "12.34%"], [1.5, "0.###", "1.5"], [1, "0.###", "1."], [1, "#.##", "1."], [0, "#", ""],
      [0, "#,###", ""], [0.5, "#.0#", ".5"], [5, "00000", "00005"], [-5, "0", "-5"], [1234.567, "#,##0.0?", "1,234.57"], [-3, "▲#,##0", "-▲3"],
      [1234, '\$#,##0.00', "$1,234.00"], [1234, "$#,##0.00", "$1,234.00"]
    )
  end

  test "exponents are shown as in Excel" do
    assert_shown(
      [12_345, "0.0E+0", "1.2E+4"], [12_345, "0E+0", "1E+4"], [12_345, "0.00E-00", "1.23E04"], [0.00012345, "0.00E-00", "1.23E-04"], [0.00012345, "0.00E+00", "1.23E-04"],
      [0, "0.00E+00", "0.00E+00"], [0, "##0.0E+0", "000.0E+0"], [-12_345, "0.00E+00", "-1.23E+04"], [12_345, "00.0E+0", "01.2E+4"], [12_345, "#0.0E+0", "1.2E+4"],
      [0.00012345, "##0.0E+0", "123.5E-6"], [999.96, "##0.0E+0", "1.0E+3"], [999_960, "##0.0E+0", "1.0E+6"], [9.996, "0.00E+00", "1.00E+01"],
      [1.5e+120, "0.00E+00", "1.50E+120"], [12_345, '0.00E+00"x"', "1.23E+04x"], [12_345, "0.###E+0", "1.235E+4"], [12_345, "#.##E+0", "1.23E+4"],
      [123_456, "000.0E+0", "123.5E+3"], [1_234_567, "#,##0.0E+0", "123.5E+4"], [0, "#.##E+0", "0.E+0"], [0, "00E+00", "00E+00"], [12_345, ".00E+0", ".12E+5"],
      [12_345, "0.00E+00", "1.23E+04"], [12_345, "##0.0E+0", "12.3E+3"]
    )
  end

  test "fractions are shown as in Excel" do
    assert_shown(
      [0.3, "# ?/?", "2/7"], [0.3, "# ??/??", "3/10"], [3.14159265358979, "# ?/?", "3 1/7"], [3.14159265358979, "# ??/??", "3  1/7"],
      [3.14159265358979, "# ???/???", "3  16/113"], [3.14159265358979, "?/?", "22/7"], [1.25, "# ?/2", "1 1/2"], [1.25, "# ?/4", "1 1/4"], [1.25, "# ?/8", "1 2/8"],
      [1.25, "# ??/16", "1  4/16"], [1.25, "# ?/10", "1 3/10"], [1.25, "# ??/100", "1 25/100"], [1, "# ?/?", "1"], [0, "# ?/?", "0"], [0, "?/?", "0/1"],
      [0.99, "# ?/?", "1"], [0.01, "# ?/?", "0"], [-1.25, "# ?/?", "-1 1/4"], [-0.25, "# ?/?", "- 1/4"], [12.5, "# ?/?", "12 1/2"], [1.5, "0 0/0", "1 1/2"],
      [1.25, "0 00/00", "1 01/04"], [1.25, "# ???/???", "1   1/4"], [1234.5, "#,##0 ?/?", "1,234 1/2"], [1.25, '#" and "?/?', "1 and 1/4"], [0.25, "0 ?/?", "0 1/4"],
      [0.6180339887, "# ??/??", "55/89"], [0.6180339887, "# ?/?", "5/8"], [2.71828182845905, "# ??/??", "2 51/71"], [0.0625, "# ?/?", "0"], [0.45, "# ?/?", "4/9"],
      [0.36, "# ?/?", "1/3"], [0.123, "# ??/??", "8/65"], [0.8765, "# ??/??", "71/81"], [0.5555555555555556, "# ?/?", "5/9"], [1.25, "# #/#", "1 1/4"],
      [1.25, "# ##/##", "1 1/4"], [0.3333333333333333, '# ?/3" x"', "1/3 x"], [1.5, "?/2", "3/2"], [0.001, "# ??/??", "0"], [0.997, "# ??/??", "1"], [0.1, "# ?/?", "0"],
      [0.7, "# ?/?", "2/3"], [0.9, "# ?/?", "8/9"], [0.01, "# ??/??", "0"], [0.03, "# ??/??", "2/67"], [0.37, "# ??/??", "10/27"], [0.17, "# ?/?", "1/6"],
      [0.13, "# ?/?", "1/8"], [0.8, "# ?/?", "4/5"], [0.95, "# ?/?", "1"], [0.94, "# ?/?", "1"], [0.27, "# ?/?", "1/4"], [0.41, "# ?/?", "2/5"], [0.77, "# ?/?", "7/9"],
      [0.29, "# ??/??", "20/69"], [0.61, "# ??/??", "36/59"], [0.07, "# ??/??", "4/57"], [0.99, "# ??/??", "98/99"], [1.01, "# ?/8", "1"], [1.99, "# ?/8", "2"],
      [0.123456789, "# ???/???", "10/81"], [0.123456789, "# ????/????", "10/81"], [1234.5678, "?/?", "8642/7"], [0.5, '# ?/?"x"', "1/2x"], [1, '# ?/?"x"', "1    x"],
      [2, "?/?", "2/1"], [2, "?/8", "16/8"], [1234, '0/0"x"', "1234/1x"], [0.5, '0 "of" # ?/?', "0 of  1/2"], [1.5, "# ?/?;(# ?/?)", "1 1/2"],
      [-1.5, "# ?/?;(# ?/?)", "(1 1/2)"], [0.5, "# ?/?", "1/2"], [1.25, "# ??/??", "1  1/4"]
    )
  end

  test "dates and times are shown as in Excel" do
    assert_shown(
      [0.9999999, "h:mm:ss", "0:00:00"], [45_292.9999999, "yyyy/m/d h:mm:ss", "2024/1/2 0:00:00"], [0.5006932870370371, "h:mm", "12:01"],
      [0.5006932870370371, "h:mm:ss", "12:01:00"], [0.5006875, "h:mm:ss", "12:00:59"], [0.5006939814814815, "h:mm:ss.0", "12:01:00.0"],
      [0.50069375, "h:mm:ss.0", "12:00:59.9"], [0.5006944398148148, "h:mm:ss.00", "12:01:00.00"], [45_292.75, "h:mm A/P", "6:00 P"], [45_292.25, "hh AM/PM", "06 AM"],
      [45_292, "h AM/PM", "12 AM"], [45_292, "mmmmm", "J"], [45_292, "mmmm", "January"], [45_292, "yyy", "2024"], [45_292, "y", "24"], [45_292, "dddd", "Monday"],
      [45_292, "d", "1"], [45_292, "e", "6"], [45_292, "gge", "令6"], [45_292, "ee", "06"], [43_585, 'ggge"年"m"月"d"日"', "平成31年4月30日"],
      [43_586, 'ggge"年"m"月"d"日"', "令和1年5月1日"], [32_515, "gge.m.d", "昭64.1.7"], [32_516, "gee.m.d", "H01.1.8"], [9855, "ge.m.d", "T15.12.24"],
      [9856, "ggge.m.d", "昭和1.12.25"], [4595, "ge.m.d", "T1.7.30"], [4594, "ge.m.d", "M45.7.29"], [1000, "ge.m.d", "M35.9.26"], [45_292.5, "m/d h:m", "1/1 12:0"],
      [45_292.5, "mm:ss", "00:00"], [45_292.5, 'mm"分"ss"秒"', "00分00秒"], [45_292.52, 'h"h"m"m"', "12h28m"], [45_292.52, "hhmm", "1228"], [45_292.5201, "hhmmss", "122857"],
      [45_292.52, "hh-mm-ss", "12-28-48"], [45_292.52, "yyyymmdd", "20240101"], [45_292.52, "yyyymmddhhmm", "202401011228"], [45_292.52, "d/m h", "1/1 12"],
      [45_292.52, "h d m", "12 1 28"], [45_292.52, "s m", "48 28"], [1.5, '[h]"時間"mm"分"', "36時間00分"], [1.5, "[mmm]", "2160"], [1.51234, "[h]:mm:ss.000", "36:17:46.176"],
      [1.51234, "[ss].00", "130666.18"], [1.51234, "[mm]", "2177"], [1.51234, "[hh]", "36"], [0.9999999, "[h]:mm:ss", "24:00:00"], [0.5006932870370371, "[h]:mm", "12:01"],
      [1.5, "d h:mm", "1 12:00"], [0, "h:mm", "0:00"], [59, "yyyy/m/d", "1900/2/28"], [61, "yyyy/m/d", "1900/3/1"], [45_292, "[$-409]mmm", "Jan"],
      [45_292, "[$-ja-JP]aaa", "月"], [5, '0.0 "h"', "5.0 h"], [45_292, "aaaa", "月曜日"], [45_292, '"("aaa")"', "(月)"],
      [45_292.5, 'yyyy\-mm\-dd\Thh:mm:ss', "2024-01-01T12:00:00"], [45_292.5201, "hh:mm:ss mm/dd/yyyy", "12:28:57 01/01/2024"],
      [45_292.5201, "h:mm m/d/yy", "12:28 1/1/24"], [45_292.5201, "h d m", "12 1 28"], [45_292.5201, "h yyyy m", "12 2024 28"], [45_292.5201, "s d m", "57 1 28"],
      [45_292.5201, "hh:mm:ss m", "12:28:57 1"], [45_292.5201, "h:mm:ss yyyy-mm-dd", "12:28:57 2024-01-01"], [45_292.5201, "hh mmm", "12 Jan"],
      [45_292.5201, "m:ss m", "28:57 1"], [45_292.5201, "yyyy/mm/dd hh:mm", "2024/01/01 12:28"], [45_292.5201, "mm/dd/yyyy ss", "01/01/2024 57"],
      [45_292.5201, "m d s", "1 1 57"], [45_292.5201, "h AM/PM m", "12 PM 28"], [45_292.9999999, "yyyy/m/d", "2024/1/2"],
      [45_292.9999999, "yyyy/m/d h:mm", "2024/1/2 0:00"], [45_292.5201, 'm/d/yy "0"', "1/1/24 0"], [45_292.5201, "yyyy-mm-dd,hh:mm", "2024-01-01,12:28"],
      [45_292.5201, '"Q"yyyy', "Q2024"], [45_292.5201, "d. mmmm yyyy", "1. January 2024"], [45_292.5201, "yyyyy", "2024"], [45_292.5201, "mmmmmm", "January"],
      [45_292.5201, "ddddd", "Monday"], [45_292.5201, "hhh", "12"], [45_292.5201, "AM/PM h", "PM 12"], [45_292.5201, "am/pm h", "pm 12"], ["abc", "yyyy/m/d", "abc"],
      ["abc", '"x"0', "abc"], [45_292.5201, "yyyy.m.d h.mm", "2024.1.1 12.28"], [45_292.5201, "h:mm:ss.0 AM/PM", "12:28:56.6 PM"], [45_292.5201, "ss.000", "56.640"],
      [45_292.02, "h:mm AM/PM", "12:28 AM"], [45_292.5201, "h時mm分ss秒", "12時28分57秒"], [45_292.5201, "yyyy/m/d (aaa) h:mm", "2024/1/1 (月) 12:28"],
      [45_292.5201, "mmm d, yyyy", "Jan 1, 2024"], [45_292.5201, "dddd, mmmm d, yyyy", "Monday, January 1, 2024"], [45_292.5201, "yy-mm", "24-01"],
      [45_292.5201, 'yyyy-mm-dd"T"hh:mm:ss"Z"', "2024-01-01T12:28:57Z"], [45_292.5, "ge/m/d", "R6/1/1"], [45_292.5, "h:mm:ss AM/PM", "12:00:00 PM"],
      [45_292.0, "h:mm:ss AM/PM", "12:00:00 AM"], [45_292.0000001, "h:mm:ss", "0:00:00"], [45_657, "yyyy/m/d(aaaa)", "2024/12/31(火曜日)"],
      [45_351, "d-mmm-yyyy", "29-Feb-2024"], [45_292, "yyyy/m/d(aaa)", "2024/1/1(月)"], [45_292, 'yyyy"年"m"月"d"日"', "2024年1月1日"],
      [45_292, 'yyyy"年"m"月"d"日" aaaa', "2024年1月1日 月曜日"], [45_292, "ge.m.d", "R6.1.1"], [45_292, 'ggge"年"m"月"d"日"', "令和6年1月1日"], [45_292.25, 'h"時"mm"分"', "6時00分"],
      [1.25, "[mm]:ss", "1800:00"], [1.5, "[h]:mm:ss", "36:00:00"], [45_292.123456, "hh:mm:ss.000", "02:57:46.598"], [45_292, "mmm-yy", "Jan-24"], [45_292, "ddd", "Mon"]
    )
  end

  test "the General format are shown as in Excel" do
    assert_shown(
      [-1234.5, "General", "-1234.5"], [1234.5, 'General"kg"', "1234.5kg"], [-1234.5, "[Red]General", "-1234.5"], [-1234.5, "General;[Red]-General", "-1234.5"],
      [-1234.5, '"x"General;"y"General', "y1234.5"], [0, 'General;General;"-"', "-"], [1.23e-05, "General", "0.0000123"], [1_234_567.891, "General", "1234567.891"],
      [0.99999999999, "General", "1"], [1.0000001e-05, "General", "1E-05"], [12_345_678_901, "General", "12345678901"], [1_234_567_890.123, "General", "1234567890"],
      [12_345.6789012345, "General", "12345.6789"], [0.000123456789, "General", "0.000123457"], [1.23456789e-05, "General", "1.23457E-05"],
      [1.0e-09, "General", "0.000000001"], [1.0e-10, "General", "1E-10"], [1.5e-10, "General", "1.5E-10"], [100_000_000_000.5, "General", "1E+11"],
      [99_999_999_999.5, "General", "1E+11"], [1.0e+21, "General", "1E+21"], [-0.3333333333333333, "General", "-0.333333333"],
      [0.6666666666666666, "General", "0.666666667"], [1.0e+100, "General", "1E+100"], [0.1, "General", "0.1"], [0.0001, "General", "0.0001"],
      [0.000123, "General", "0.000123"], [123_456.7891234, "General", "123456.7891"], [9.9999999999, "General", "10"], [-1.0e-05, "General", "-0.00001"],
      [-12_345.6789012345, "General", "-12345.6789"], [0.30000000000000004, "General", "0.3"], [0.3333333333333333, "General", "0.333333333"],
      [1.0e-05, "General", "0.00001"]
    )
  end

  test "the padding of text, a number that no section is for, and the decimals of seconds are shown" do
    assert_shown(
      ["abc", "_-@_-", "abc"], ["abc", ' "x"@_-', " xabc"], [1.25, "@", "1.25"], [5.25, "[>100]0", "5.25"], [500.25, "[>100]0", "500"], [-5, "[<0]0.0", "5.0"], [-5, "[<=0]0.0", "-5.0"],
      [45_292.5201, "0 ss.00", "0 56.64"], [45_292.12345678, "ss.0000", "46.6660"], [45_292.5201, 'ss.0"x"0', "56.6x0"], [45_292 + (0.05 / 86_400), "ss.00", "00.05"],
      [38_500, "yy", "05"], [45_292.5201, "sss", "57"], [45_292.0001, "sss", "09"], [45_292.47, "h AM/PM", "11 AM"], [45_292.5, "m [h]", "1 1087020"], [1234.5, '0.0"a"?', "1234.5a"],
      [1.5, '"a",0.0', "a1.5"], [1500, '0,"x"0', "1,50x0"], [1500, '0"x",0', "1,50x0"], [2_500_000, '0.0,"x"', "2500.0x"]
    )
  end

  test "the letters of a format code are read in either case" do
    assert_shown(
      [45_292.5201, "YYYY/MM/DD HH:MM:SS", "2024/01/01 12:28:57"], [45_292.5201, "MM:SS", "28:57"], [1.5, "[H]:MM", "36:00"], [1.5, "[M]", "2160"], [45_292, "GGGE.M.D", "令和6.1.1"],
      [45_292.75, "H AM/PM", "6 PM"], [45_292, "MMMMM MMM DDDD AAA", "J Jan Monday 月"], [45_292, "gggge", "令和6"], [12_345, "0.0e+0", "1.2e+4"]
    )
  end

  test "the places of a number are kept next to text, at powers of ten, and in quotes" do
    assert_shown(
      [1.5, '0.0?"x"', "1.5 x"], [1.5, '0.0#"x"', "1.5x"], [1.25, '# ??/??"x"', "1  1/4 x"], [1.25, '0 0/00"x"', "1 1/04x"], [0.5, '"x"?/?', "x1/2"], [-0.5, "?/?", "-1/2"], [-0.01, "?/?", "0/1"],
      [1234, "#,##0 ?/?", "1,234"], [1234.5, "#,##0 ?/8", "1,234 4/8"], [12_345.5, '"a"?,?/?', "a24691/2"],
      [100, "0E+0", "1E+2"], [1000, "0.0E+0", "1.0E+3"], [0.001, "0.0E+0", "1.0E-3"], [0.5, "0.0E+0", "5.0E-1"], [1.25, "0.0E+0", "1.3E+0"], [9.96, "0.00E+0", "9.96E+0"],
      [1234.56, "#,##0.0E+0", "1,234.6E+0"], [12_345, "0.0E+000", "1.2E+004"], [10, ".0E+0", ".1E+2"], [0.96, ".0E+0", ".1E+1"], [99.96, "##0.0E+0", "100.0E+0"], [5, '"x"0"y"E+0', "x5yE+0"],
      [45_292.5, 'h:mm:ss.0"0"', "12:00:00.00"], [45_292.5, 'h:mm:ss."0"', "12:00:00.0"], [45_292.5, "ss.0000", "00.0000"], [1234, ",0", "1234"], [99_999_999_999.2, "General", "99999999999"],
      [-5, "[<1]0.0;0", "-5.0"], [-0.5, "[<=-0.5]0.0;0", "0.5"]
    )
  end

  test "a date or a time is shown like its serial number, whatever kind of format code it has" do
    time = Time.utc(2024, 1, 1, 23, 59, 59.75r)
    assert_shown(
      [time, "yyyy-mm-dd hh:mm:ss", "2024-01-02 00:00:00"], [time, "h:mm:ss.0", "23:59:59.8"], [time, "[h]:mm:ss", "1087032:00:00"], [time, "[h]:mm:ss.00", "1087031:59:59.75"],
      [DateTime.new(2024, 1, 1, 1, 2, 3.4567r), "ss.000", "03.457"], [DateTime.new(2024, 1, 1, 12), "0.00", "45292.50"], [Date.new(2024, 1, 1), "0.00", "45292.00"],
      [Date.new(2024, 1, 1), "h:mm", "0:00"], [Date.new(2024, 1, 1), "[<1]h:mm;yyyy", "2024"], [Date.new(2024, 1, 1), "[<1]h:mm;[<2]yyyy", "2024-01-01"],
      [Date.new(1850, 3, 4), "yyyy-mm-dd", "1850-03-04"], [Date.new(1850, 3, 4), "0.00", "1850-03-04"], [Date.new(1850, 3, 4), "[h]", "0"], [Date.new(1850, 3, 4), "g", "M"],
      [3_000_000, "yyyy", "3000000"], [-0.5, "h:mm", "-0.5"]
    )
    assert_equal("1/2/28", Xlsxrb::NumberFormatter.formatted(45_292, "m/d/yy", date1904: true))
    assert_equal("45292.00", Xlsxrb::NumberFormatter.formatted(Date.new(2028, 1, 2), "0.00", date1904: true))
    assert_equal("45292.50", Xlsxrb::NumberFormatter.formatted(Time.utc(2028, 1, 2, 12), "0.00", date1904: true))
  end

  test "numbers of other classes, numbers with more digits than Excel keeps, and incomplete format codes are shown" do
    assert_shown(
      [1r / 3, "0.00", "0.33"], [1r / 3, "General", "0.333333333"], [123_456_789_012_345_678, "#,##0", "123,456,789,012,345,678"], [12_345_678_901_234_567_890, "General", "12345678901234567890"],
      [123_456_789_012.0, "General", "123456789012"], [9e15, "General", "9000000000000000"], [1e16, "General", "1E+16"], [-0.0, "0.0", "0.0"],
      [5, "[", "["], [5, "[X", "[X"], [5, '"abc', "abc"], [5, "0\\", "5\\"], [5, "0;0;0;0;0", "5"], ["x", '0;0;0;"d "@;"e"', "d x"], [70, "[>100]0;[<50]0", "70"],
      [5, "0 kg", "5 kg"], [5, "0 e", "5 e"], [45_292, "e-m", "6-1"], [5, "0/", "5/"], [5, "/0", "/5"], [5, "0*", "5"], [5, "0_", "5"]
    )
    assert_equal(Encoding::UTF_8, Xlsxrb::NumberFormatter.formatted(5, "0").encoding)
    assert_equal(Encoding::UTF_8, Xlsxrb::NumberFormatter.formatted(5, "yyyy").encoding)
  end

  test "a fiber keeps the format codes it has parsed, up to a limit" do
    Fiber.new do
      parsed = ->(code) { Xlsxrb::NumberFormatter.send(:parsed_code, code) }
      first = parsed.call("0.0")
      assert_same(first, parsed.call(+"0.0"))
      99.times { |i| parsed.call("0\"#{i}\"") }
      assert_same(first, parsed.call("0.0"))
      parsed.call("0.00")
      assert_not_same(first, parsed.call("0.0"))
      assert_equal(2, Thread.current[:xlsxrb_parsed_format_codes].size)
    end.resume
  end

  test "eras and names are shown in a Ractor" do
    omit "RBS::Test runtime hooks are incompatible with Ractor isolation" if defined?(RBS::Test)
    omit "Ractor#value is new in Ruby 4.0" unless Ractor.method_defined?(:value)

    shown = Ractor.new { Xlsxrb::NumberFormatter.formatted(45_292, 'ggge"年"m"月"d"日"(aaa) mmm ddd') }.value
    assert_equal("令和6年1月1日(月) Jan Mon", shown)
  end

  test "the style-index helpers of NumberFormatter are removed, and Elements::Styles answers for a style index" do
    %i[format_code_for format_type_for date_format_for? datetime_format_for? time_format_for? date_only_format_for?].each do |name|
      assert_not_respond_to(Xlsxrb::NumberFormatter, name)
    end

    styles = Xlsxrb::Elements::Styles.new({ cell_formats: [{ number_format_id: 14 }, { number_format_id: 22 }, { number_format_id: 20 }] })
    assert_equal(["mm-dd-yy", :date, true, true], [styles.number_format(0), styles.format_type(0), styles.date_format?(0), styles.date_only_format?(0)])
    assert_equal([true, true], [styles.datetime_format?(1), styles.time_format?(2)])
  end

  test "the format is a code, a Symbol of one, or the number of a built-in format" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    formats = { "0%" => "50%", "0%": "50%", 10 => "50.00%", 0 => "0.5", nil => "0.5" }
    assert_equal(formats.values, formats.keys.map { |code| Xlsxrb.format_value(0.5, code) })
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 0.5)
    assert_equal("50.00%", cell.formatted_value(10))
    [23, ["0%"]].each do |code|
      assert_equal("The format of a value: takes a format code or the number of a built-in format, got #{code.inspect}", rejection { Xlsxrb.format_value(0.5, code) })
    end
  end
end
