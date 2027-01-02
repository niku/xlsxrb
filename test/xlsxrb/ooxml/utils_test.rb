# frozen_string_literal: true

require "test_helper"

class UtilsTest < Test::Unit::TestCase
  test "the distance of a split keeps its digits between points and the twentieths of a file" do
    utils = Xlsxrb::Ooxml::Utils
    { "666" => 33.3, "1.4" => 0.07, "2000" => 100.0, "0.2" => 0.01, "123456.789" => 6172.83945, "31681" => 1584.05 }.each do |text, points|
      assert_equal([points, text], [utils.split_points(text), utils.split_twips(points)])
      assert_instance_of(Float, utils.split_points(text))
    end
    assert_equal(%w[2000 25], [100, 5r / 4].map { |points| utils.split_twips(points) })
    [nil, "", "x", "1e999"].each { |text| assert_equal(0.0, utils.split_points(text)) }
  end

  cover Xlsxrb::Ooxml::Utils

  # --- date_to_serial and serial_to_date ---

  test "utf16_length counts UTF-16 code units, as Excel counts its text limits" do
    emoji = [0x1F600].pack("U")
    kanji_ext_b = [0x20BB7].pack("U")
    assert_equal(0, Xlsxrb::Ooxml::Utils.utf16_length(""))
    assert_equal(5, Xlsxrb::Ooxml::Utils.utf16_length("Sheet"))
    assert_equal(3, Xlsxrb::Ooxml::Utils.utf16_length([0x3042].pack("U") * 3))
    assert_equal(2, Xlsxrb::Ooxml::Utils.utf16_length(emoji))
    assert_equal(2, Xlsxrb::Ooxml::Utils.utf16_length(kanji_ext_b))
    assert_equal(7, Xlsxrb::Ooxml::Utils.utf16_length("a#{emoji}b#{kanji_ext_b}c"))
    assert_equal(32_768, Xlsxrb::Ooxml::Utils.utf16_length(emoji * 16_384))
    # Code points U+FFFF and U+10000 are the last of one and first of two units.
    assert_equal(1, Xlsxrb::Ooxml::Utils.utf16_length([0xFFFF].pack("U")))
    assert_equal(2, Xlsxrb::Ooxml::Utils.utf16_length([0x10000].pack("U")))
    assert_equal(2, Xlsxrb::Ooxml::Utils.utf16_length([0x10FFFF].pack("U")))
    %w[x é あ 😀 􏿿].each do |char|
      text = char * 3
      assert_equal(text.encode("UTF-16LE").bytesize / 2, Xlsxrb::Ooxml::Utils.utf16_length(text))
    end
  end

  test "converts date before, around, and after 1900 leap day bug" do
    # Serial 1 = Jan 1, 1900
    d1 = Date.new(1900, 1, 1)
    assert_equal(1, Xlsxrb::Ooxml::Utils.date_to_serial(d1))
    assert_equal(d1, Xlsxrb::Ooxml::Utils.serial_to_date(1))

    # Serial 59 = Feb 28, 1900 (last day before Lotus 1-2-3 fictitious Feb 29)
    d59 = Date.new(1900, 2, 28)
    assert_equal(59, Xlsxrb::Ooxml::Utils.date_to_serial(d59))
    assert_equal(d59, Xlsxrb::Ooxml::Utils.serial_to_date(59))

    # Serial 61 = Mar 1, 1900 (Lotus 1-2-3 skips 60, raw serial 60 becomes 61)
    d61 = Date.new(1900, 3, 1)
    assert_equal(61, Xlsxrb::Ooxml::Utils.date_to_serial(d61))
    assert_equal(d61, Xlsxrb::Ooxml::Utils.serial_to_date(61))

    # Serial 60 = Feb 29, 1900 (fictitious leap day in Lotus 1-2-3 / Excel)
    # Since 1900 is not a leap year in Gregorian calendar, EPOCH_1900 + 60 equals 1900-03-01.
    assert_equal(Date.new(1900, 3, 1), Xlsxrb::Ooxml::Utils.serial_to_date(60))
    # NOTE: serial_to_date(59) is 1900-02-28, serial_to_date(60) is 1900-03-01, serial_to_date(61) is 1900-03-01
    refute_equal(Xlsxrb::Ooxml::Utils.serial_to_date(59), Xlsxrb::Ooxml::Utils.serial_to_date(60))

    # Modern date round-trip
    d_modern = Date.new(2026, 9, 2)
    serial_modern = Xlsxrb::Ooxml::Utils.date_to_serial(d_modern)
    assert_instance_of(Integer, serial_modern)
    assert_instance_of(Integer, Xlsxrb::Ooxml::Utils.date_to_serial(d1))
    assert_instance_of(Integer, Xlsxrb::Ooxml::Utils.date_to_serial(d59))
    assert_instance_of(Integer, Xlsxrb::Ooxml::Utils.date_to_serial(d61))
    assert_equal(d_modern, Xlsxrb::Ooxml::Utils.serial_to_date(serial_modern))
  end

  test "a day has the same Julian day number as the Date" do
    utils = Xlsxrb::Ooxml::Utils
    assert_equal(2_451_545, utils.julian_day(2000, 1, 1))
    assert_equal([2_415_079, 2_415_080], [utils.julian_day(1900, 2, 28), utils.julian_day(1900, 3, 1)])
    # Every day of years with and without a leap day, the last of 400 years among them, and one day of every year.
    days = [1899, 1900, 1904, 2000, 2026, 2100, 9999, 10_000].flat_map { |year| (Date.new(year, 1, 1)..Date.new(year, 12, 31)).to_a }
    days.concat((1899..10_000).map { |year| Date.new(year, (year % 12) + 1, (year % 28) + 1) })
    days.each { |day| assert_equal(day.jd, utils.julian_day(day.year, day.month, day.day), day.to_s) }
  end

  test "a Julian day number outside of the date system is rejected" do
    utils = Xlsxrb::Ooxml::Utils
    assert_equal([0, 1, 59, 61, 2_958_465], [2_415_020, 2_415_021, 2_415_079, 2_415_080, 5_373_484].map { |day| utils.julian_day_to_serial(day, false) })
    assert_equal([0, 1, 60, 2_957_003], [2_416_481, 2_416_482, 2_416_541, 5_373_484].map { |day| utils.julian_day_to_serial(day, true) })
    {
      [2_415_019, false] => "Date is before the 1900 date system epoch (1899-12-31)", [2_416_480, true] => "Date is before the 1904 date system epoch (1904-01-01)",
      [5_373_485, false] => "Date exceeds the maximum supported date (9999-12-31)", [5_373_485, true] => "Date exceeds the maximum supported date (9999-12-31)"
    }.each do |arguments, message|
      assert_raise(ArgumentError.new(message)) { utils.julian_day_to_serial(*arguments) }
    end
  end

  # --- datetime_to_serial and serial_to_datetime ---

  test "converts time to fractional serial and round-trips" do
    # Midnight (fraction = 0.0)
    t_midnight = Time.utc(2026, 1, 1, 0, 0, 0)
    serial_midnight = Xlsxrb::Ooxml::Utils.datetime_to_serial(t_midnight)
    assert_equal(0.0, serial_midnight % 1.0)
    assert_equal(t_midnight, Xlsxrb::Ooxml::Utils.serial_to_datetime(serial_midnight))

    # Noon (fraction = 0.5)
    t_noon = Time.utc(2026, 1, 1, 12, 0, 0)
    serial_noon = Xlsxrb::Ooxml::Utils.datetime_to_serial(t_noon)
    assert_in_delta(0.5, serial_noon % 1.0, 1e-6)
    assert_equal(t_noon, Xlsxrb::Ooxml::Utils.serial_to_datetime(serial_noon))

    # 06:00:00 (fraction = 0.25)
    t_morning = Time.utc(2026, 1, 1, 6, 0, 0)
    serial_morning = Xlsxrb::Ooxml::Utils.datetime_to_serial(t_morning)
    assert_in_delta(0.25, serial_morning % 1.0, 1e-6)
    assert_equal(t_morning, Xlsxrb::Ooxml::Utils.serial_to_datetime(serial_morning))

    # Arbitrary time with seconds
    t_detail = Time.utc(2026, 5, 20, 14, 35, 42)
    serial_detail = Xlsxrb::Ooxml::Utils.datetime_to_serial(t_detail)
    assert_equal(t_detail, Xlsxrb::Ooxml::Utils.serial_to_datetime(serial_detail))

    [Float::NAN, Float::INFINITY, -Float::INFINITY].each do |non_finite|
      err = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_datetime(non_finite) }
      assert_equal("Excel serial date must be finite", err.message)
    end
  end

  test "a time keeps the fraction of its second to the millisecond" do
    utils = Xlsxrb::Ooxml::Utils
    { 1.123 => "1.123", 1.0004 => "1", 1.0005r => "1.001", 59.9996r => "60", 0.999r => "0.999" }.each do |seconds, kept|
      expected = Time.utc(2026, 1, 2, 23, 59) + Rational(kept)
      [Time.utc(2026, 1, 2, 23, 59, seconds), DateTime.new(2026, 1, 2, 23, 59, 0) + Rational(seconds, 86_400)].each do |time|
        [false, true].each { |date1904| assert_equal(expected, utils.serial_to_datetime(utils.datetime_to_serial(time, date1904: date1904), date1904: date1904), [time.class, seconds].inspect) }
      end
    end
    assert_equal([500, 250, 750, 0], [Time.utc(2026, 1, 2, 3, 4, 5.5r), DateTime.new(2026, 1, 2, 3, 4, 5.25r), Struct.new(:subsec).new(0.75r), Struct.new(:sec).new(5)].map { |time| utils.second_milliseconds(time) })
    # A part of a nanosecond does not change the millisecond.
    { 499_999.9r => 0, 500_000 => 1, 1_499_999.9r => 1, 1_500_000 => 2, 999_499_999.9r => 999, 999_500_000 => 1000 }.each do |nanoseconds, milliseconds|
      assert_equal(milliseconds, utils.second_milliseconds(Time.at(0, nanoseconds, :nsec)))
    end
    # The number of a whole second is the one that it was without a fraction.
    [Time.utc(2026, 5, 20, 14, 35, 42), DateTime.new(2026, 5, 20, 14, 35, 42)].each { |time| assert_equal(46_162 + (52_542 / 86_400.0), utils.datetime_to_serial(time)) }
    assert_equal([5, 0], utils.serial_to_datetime(46_162 + (5 / 86_400.0)).then { |time| [time.sec, time.subsec] })
    assert_equal(Time.utc(2026, 5, 21), utils.serial_to_datetime(46_162.999999999))
    # The last day of the calendar, where a serial number has the most digits before its point.
    last = Time.utc(9999, 12, 31, 23, 59, 59.999r)
    assert_equal(last, utils.serial_to_datetime(utils.datetime_to_serial(last)))
  end

  test "converts date in 1904 date system" do
    # Serial 0 = Jan 1, 1904
    d0 = Date.new(1904, 1, 1)
    assert_equal(0, Xlsxrb::Ooxml::Utils.date_to_serial(d0, date1904: true))
    assert_equal(d0, Xlsxrb::Ooxml::Utils.serial_to_date(0, date1904: true))

    # Serial 1 = Jan 2, 1904
    d1 = Date.new(1904, 1, 2)
    assert_equal(1, Xlsxrb::Ooxml::Utils.date_to_serial(d1, date1904: true))
    assert_equal(d1, Xlsxrb::Ooxml::Utils.serial_to_date(1, date1904: true))

    # Serial 59 = Feb 29, 1904 (1904 is a real leap year)
    d59 = Date.new(1904, 2, 29)
    assert_equal(59, Xlsxrb::Ooxml::Utils.date_to_serial(d59, date1904: true))
    assert_equal(d59, Xlsxrb::Ooxml::Utils.serial_to_date(59, date1904: true))

    # Serial 60 = Mar 1, 1904 (no skipped serial in 1904 system)
    d60 = Date.new(1904, 3, 1)
    assert_equal(60, Xlsxrb::Ooxml::Utils.date_to_serial(d60, date1904: true))
    assert_equal(d60, Xlsxrb::Ooxml::Utils.serial_to_date(60, date1904: true))

    # Serial 61 = Mar 2, 1904
    d61 = Date.new(1904, 3, 2)
    assert_equal(61, Xlsxrb::Ooxml::Utils.date_to_serial(d61, date1904: true))
    assert_equal(d61, Xlsxrb::Ooxml::Utils.serial_to_date(61, date1904: true))

    # Difference between 1900 and 1904 system is exactly 1,462 days
    d_modern = Date.new(2026, 9, 27)
    s1900 = Xlsxrb::Ooxml::Utils.date_to_serial(d_modern, date1904: false)
    s1900_default = Xlsxrb::Ooxml::Utils.date_to_serial(d_modern)
    s1904 = Xlsxrb::Ooxml::Utils.date_to_serial(d_modern, date1904: true)
    assert_equal(s1900_default, s1900)
    assert_equal(1462, s1900 - s1904)
    assert_equal(d_modern, Xlsxrb::Ooxml::Utils.serial_to_date(s1904, date1904: true))
    assert_equal(d_modern, Xlsxrb::Ooxml::Utils.serial_to_date(s1900, date1904: false))
    assert_equal(d_modern, Xlsxrb::Ooxml::Utils.serial_to_date(s1900))

    # Pre-1904 boundary
    d_pre = Date.new(1903, 12, 31)
    err1 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.date_to_serial(d_pre, date1904: true) }
    assert_equal("Date is before the 1904 date system epoch (1904-01-01)", err1.message)
    err2 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(-1, date1904: true) }
    assert_equal("Excel serial date must be non-negative", err2.message)
  end

  test "converts datetime in 1904 date system" do
    # Midnight Jan 1, 1904
    t0 = Time.utc(1904, 1, 1, 0, 0, 0)
    assert_equal(0.0, Xlsxrb::Ooxml::Utils.datetime_to_serial(t0, date1904: true))
    assert_equal(t0, Xlsxrb::Ooxml::Utils.serial_to_datetime(0.0, date1904: true))

    # Noon Jan 1, 1904
    t_noon = Time.utc(1904, 1, 1, 12, 0, 0)
    s_noon = Xlsxrb::Ooxml::Utils.datetime_to_serial(t_noon, date1904: true)
    assert_in_delta(0.5, s_noon, 1e-6)
    assert_equal(t_noon, Xlsxrb::Ooxml::Utils.serial_to_datetime(s_noon, date1904: true))

    # Modern datetime round-trip and 1,462-day offset
    t_modern = Time.utc(2026, 9, 27, 14, 30, 45)
    s1904 = Xlsxrb::Ooxml::Utils.datetime_to_serial(t_modern, date1904: true)
    s1900 = Xlsxrb::Ooxml::Utils.datetime_to_serial(t_modern, date1904: false)
    s1900_default = Xlsxrb::Ooxml::Utils.datetime_to_serial(t_modern)
    assert_equal(s1900_default, s1900)
    assert_in_delta(1462.0, s1900 - s1904, 1e-6)
    assert_equal(t_modern, Xlsxrb::Ooxml::Utils.serial_to_datetime(s1904, date1904: true))
    assert_equal(t_modern, Xlsxrb::Ooxml::Utils.serial_to_datetime(s1900, date1904: false))
    assert_equal(t_modern, Xlsxrb::Ooxml::Utils.serial_to_datetime(s1900))
  end

  # --- hash_password ---

  test "hash_password generates ECMA-376 compliant password hash structure" do
    result = Xlsxrb::Ooxml::Utils.hash_password("secret", spin_count: 10)
    assert_equal("SHA-512", result[:algorithm_name])
    assert_equal(10, result[:spin_count])
    assert_not_nil(result[:hash_value])
    assert_not_nil(result[:salt_value])

    # Default parameters
    default_res = Xlsxrb::Ooxml::Utils.hash_password("secret")
    assert_equal("SHA-512", default_res[:algorithm_name])
    assert_equal(100_000, default_res[:spin_count])
    assert_equal(24, default_res[:salt_value].size) # 16 bytes in Base64 is 24 chars

    # Deterministic with custom salt
    salt = "1234567890123456"
    res1 = Xlsxrb::Ooxml::Utils.hash_password("pass", algorithm: "SHA-256", salt: salt, spin_count: 5)
    res2 = Xlsxrb::Ooxml::Utils.hash_password("pass", algorithm: "SHA-256", salt: salt, spin_count: 5)
    assert_equal(res1[:hash_value], res2[:hash_value])
    assert_equal("SHA-256", res1[:algorithm_name])
    assert_equal(5, res1[:spin_count])

    # Validation errors
    assert_raises(ArgumentError) { Xlsxrb::Ooxml::Utils.hash_password(123) }
    assert_raises(ArgumentError) { Xlsxrb::Ooxml::Utils.hash_password("pass", spin_count: 0) }
    assert_raises(ArgumentError) { Xlsxrb::Ooxml::Utils.hash_password("pass", spin_count: -1) }
    assert_raises(ArgumentError) { Xlsxrb::Ooxml::Utils.hash_password("pass", spin_count: "invalid") }
  end

  # --- Constants and Format Definitions ---

  test "format constants and builtin tables are complete and frozen" do
    assert_equal([*14..22, *27..36, *50..58], Xlsxrb::Ooxml::Utils::BUILTIN_DATE_FMT_IDS)
    assert(Xlsxrb::Ooxml::Utils::BUILTIN_DATE_FMT_IDS.frozen?)

    assert_equal("yyyy\\-mm\\-dd", Xlsxrb::Ooxml::Utils::DEFAULT_DATE_FORMAT)
    assert_equal("yyyy\\-mm\\-dd\\ hh:mm:ss", Xlsxrb::Ooxml::Utils::DEFAULT_DATETIME_FORMAT)

    assert_equal("General", Xlsxrb::Ooxml::Utils::BUILTIN_NUM_FMT_CODES[0])
    assert_equal("mm-dd-yy", Xlsxrb::Ooxml::Utils::BUILTIN_NUM_FMT_CODES[14])
    assert_equal("@", Xlsxrb::Ooxml::Utils::BUILTIN_NUM_FMT_CODES[49])
    assert(Xlsxrb::Ooxml::Utils::BUILTIN_NUM_FMT_CODES.frozen?)
  end

  # --- booleanize ---

  test "booleanize converts booleans to 1 or 0 and passes other values through" do
    assert_equal("1", Xlsxrb::Ooxml::Utils.booleanize(true))
    assert_equal("0", Xlsxrb::Ooxml::Utils.booleanize(false))
    assert_nil(Xlsxrb::Ooxml::Utils.booleanize(nil))
    assert_equal("custom", Xlsxrb::Ooxml::Utils.booleanize("custom"))
    assert_equal(123, Xlsxrb::Ooxml::Utils.booleanize(123))
  end

  # --- camelize ---

  test "camelize converts snake_case to lowerCamelCase and PascalCase" do
    assert_equal("tabSelected", Xlsxrb::Ooxml::Utils.camelize(:tab_selected))
    assert_equal("fitToWidth", Xlsxrb::Ooxml::Utils.camelize("fit_to_width"))
    assert_equal("fullCalcOnLoad", Xlsxrb::Ooxml::Utils.camelize("full_calc_on_load"))

    # capitalize_first: true (PascalCase)
    assert_equal("TabSelected", Xlsxrb::Ooxml::Utils.camelize(:tab_selected, capitalize_first: true))
    assert_equal("FitToWidth", Xlsxrb::Ooxml::Utils.camelize("fit_to_width", capitalize_first: true))

    # Single word / already camelCase
    assert_equal("locked", Xlsxrb::Ooxml::Utils.camelize(:locked))
    assert_equal("Locked", Xlsxrb::Ooxml::Utils.camelize(:locked, capitalize_first: true))
    assert_equal("tabSelected", Xlsxrb::Ooxml::Utils.camelize("TabSelected", capitalize_first: false))
    assert_equal("TabSelected", Xlsxrb::Ooxml::Utils.camelize("tabSelected", capitalize_first: true))

    # Edge cases
    assert_equal("", Xlsxrb::Ooxml::Utils.camelize(""))
    assert_equal("", Xlsxrb::Ooxml::Utils.camelize(:""))
  end

  # --- boundary guards and valid_excel_date? ---

  test "date_to_serial and serial_to_date enforce 1900 date system bounds" do
    # Day 0: 1899-12-31 is serial 0
    d0 = Date.new(1899, 12, 31)
    assert_equal(0, Xlsxrb::Ooxml::Utils.date_to_serial(d0))
    assert_equal(d0, Xlsxrb::Ooxml::Utils.serial_to_date(0))

    # Pre-epoch dates (< 1899-12-31) raise ArgumentError
    err1 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.date_to_serial(Date.new(1899, 12, 30)) }
    assert_equal("Date is before the 1900 date system epoch (1899-12-31)", err1.message)
    err2 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.date_to_serial(Date.new(1800, 1, 1)) }
    assert_equal("Date is before the 1900 date system epoch (1899-12-31)", err2.message)

    # Negative serials and NaN raise ArgumentError
    err_nan = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(Float::NAN) }
    assert_equal("Excel serial date cannot be NaN", err_nan.message)
    err3 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(-1) }
    assert_equal("Excel serial date must be non-negative", err3.message)
    err4 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(-0.01) }
    assert_equal("Excel serial date must be non-negative", err4.message)

    # Maximum date: 9999-12-31 is serial 2,958,465
    d_max = Date.new(9999, 12, 31)
    assert_equal(2_958_465, Xlsxrb::Ooxml::Utils.date_to_serial(d_max))
    assert_equal(d_max, Xlsxrb::Ooxml::Utils.serial_to_date(2_958_465))

    # Exceeding maximum date raises ArgumentError
    err5 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.date_to_serial(Date.new(10_000, 1, 1)) }
    assert_equal("Date exceeds the maximum supported date (9999-12-31)", err5.message)
    err5b = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.date_to_serial(Date.new(10_001, 1, 1)) }
    assert_equal("Date exceeds the maximum supported date (9999-12-31)", err5b.message)
    err6 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(2_958_466) }
    assert_equal("Excel serial date exceeds maximum supported date (9999-12-31)", err6.message)
    err6b = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(2_958_467) }
    assert_equal("Excel serial date exceeds maximum supported date (9999-12-31)", err6b.message)
    err6c = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(3_000_000) }
    assert_equal("Excel serial date exceeds maximum supported date (9999-12-31)", err6c.message)
  end

  test "date_to_serial and serial_to_date enforce 1904 date system bounds" do
    # Day 0: 1904-01-01 is serial 0
    d0 = Date.new(1904, 1, 1)
    assert_equal(0, Xlsxrb::Ooxml::Utils.date_to_serial(d0, date1904: true))
    assert_equal(d0, Xlsxrb::Ooxml::Utils.serial_to_date(0, date1904: true))

    # Pre-epoch dates (< 1904-01-01) raise ArgumentError
    err1 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.date_to_serial(Date.new(1903, 12, 31), date1904: true) }
    assert_equal("Date is before the 1904 date system epoch (1904-01-01)", err1.message)

    # Negative serials raise ArgumentError
    err2 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(-1, date1904: true) }
    assert_equal("Excel serial date must be non-negative", err2.message)

    # Maximum date: 9999-12-31 is serial 2,957,003
    d_max = Date.new(9999, 12, 31)
    assert_equal(2_957_003, Xlsxrb::Ooxml::Utils.date_to_serial(d_max, date1904: true))
    assert_equal(d_max, Xlsxrb::Ooxml::Utils.serial_to_date(2_957_003, date1904: true))

    # Exceeding maximum date raises ArgumentError
    err3 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.date_to_serial(Date.new(10_000, 1, 1), date1904: true) }
    assert_equal("Date exceeds the maximum supported date (9999-12-31)", err3.message)
    err3b = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.date_to_serial(Date.new(10_001, 1, 1), date1904: true) }
    assert_equal("Date exceeds the maximum supported date (9999-12-31)", err3b.message)
    err4 = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(2_957_004, date1904: true) }
    assert_equal("Excel serial date exceeds maximum supported date (9999-12-31)", err4.message)
    err4b = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(2_957_005, date1904: true) }
    assert_equal("Excel serial date exceeds maximum supported date (9999-12-31)", err4b.message)
    err4c = assert_raise(ArgumentError) { Xlsxrb::Ooxml::Utils.serial_to_date(3_000_000, date1904: true) }
    assert_equal("Excel serial date exceeds maximum supported date (9999-12-31)", err4c.message)
  end

  test "valid_excel_date? validates numeric serial date ranges" do
    # 1900 system
    assert_true(Xlsxrb::Ooxml::Utils.valid_excel_date?(0))
    assert_true(Xlsxrb::Ooxml::Utils.valid_excel_date?(0.5))
    assert_true(Xlsxrb::Ooxml::Utils.valid_excel_date?(1))
    assert_true(Xlsxrb::Ooxml::Utils.valid_excel_date?(2_958_465))
    assert_true(Xlsxrb::Ooxml::Utils.valid_excel_date?(2_958_465.999))
    assert_false(Xlsxrb::Ooxml::Utils.valid_excel_date?(2_958_466))
    assert_false(Xlsxrb::Ooxml::Utils.valid_excel_date?(-1))
    assert_false(Xlsxrb::Ooxml::Utils.valid_excel_date?(-0.01))
    assert_false(Xlsxrb::Ooxml::Utils.valid_excel_date?("46023"))
    assert_false(Xlsxrb::Ooxml::Utils.valid_excel_date?(nil))
    assert_false(Xlsxrb::Ooxml::Utils.valid_excel_date?(Complex(1, 0)))
    assert_true(Xlsxrb::Ooxml::Utils.valid_excel_date?(Rational(3, 2)))

    # 1904 system
    assert_true(Xlsxrb::Ooxml::Utils.valid_excel_date?(0, date1904: true))
    assert_true(Xlsxrb::Ooxml::Utils.valid_excel_date?(2_957_003, date1904: true))
    assert_true(Xlsxrb::Ooxml::Utils.valid_excel_date?(2_957_003.999, date1904: true))
    assert_false(Xlsxrb::Ooxml::Utils.valid_excel_date?(2_957_004, date1904: true))
    assert_false(Xlsxrb::Ooxml::Utils.valid_excel_date?(-1, date1904: true))
  end

  test "serial_to_date drops fractional time portion for both 1900 and 1904 epochs" do
    d1900 = Date.new(2025, 1, 16)
    s1900 = Xlsxrb::Ooxml::Utils.date_to_serial(d1900) + 0.00001157408
    res1900 = Xlsxrb::Ooxml::Utils.serial_to_date(s1900)
    assert_equal(d1900, res1900)

    d1904 = Date.new(2025, 1, 16)
    s1904 = Xlsxrb::Ooxml::Utils.date_to_serial(d1904, date1904: true) + 0.00001157408
    res1904 = Xlsxrb::Ooxml::Utils.serial_to_date(s1904, date1904: true)
    assert_equal(d1904, res1904)

    # Fractional serial on fictitious Feb 29, 1900 stays on 1900-03-01 without rational offset
    assert_equal(Date.new(1900, 3, 1), Xlsxrb::Ooxml::Utils.serial_to_date(60.5))
  end

  test "element? finds the start of an element name with and without a namespace prefix" do
    assert_true(Xlsxrb::Ooxml::Utils.element?("<worksheet><cols/></worksheet>", "cols"))
    assert_true(Xlsxrb::Ooxml::Utils.element?("<x:worksheet><x:cols/></x:worksheet>", "cols"))
    assert_true(Xlsxrb::Ooxml::Utils.element?("<mergeCells>", "mergeCell"))
    assert_false(Xlsxrb::Ooxml::Utils.element?("<worksheet><v>cols</v></worksheet>", "cols"))
    assert_false(Xlsxrb::Ooxml::Utils.element?("", "cols"))
  end

  test "valid_zoom_scale accepts 10..400 and rejects out-of-range or nil values" do
    assert_nil(Xlsxrb::Ooxml::Utils.valid_zoom_scale(nil))
    assert_nil(Xlsxrb::Ooxml::Utils.valid_zoom_scale(0))
    assert_nil(Xlsxrb::Ooxml::Utils.valid_zoom_scale(9))
    assert_equal(10, Xlsxrb::Ooxml::Utils.valid_zoom_scale(10))
    assert_equal(100, Xlsxrb::Ooxml::Utils.valid_zoom_scale("100"))
    assert_equal(400, Xlsxrb::Ooxml::Utils.valid_zoom_scale(400))
    assert_nil(Xlsxrb::Ooxml::Utils.valid_zoom_scale(401))
  end

  test "serial_to_date and serial_to_datetime return frozen values" do
    utils = Xlsxrb::Ooxml::Utils
    [utils.serial_to_date(1), utils.serial_to_date(46_024), utils.serial_to_date(46_024, date1904: true), utils.serial_to_datetime(46_024.5), utils.serial_to_datetime(1.25, date1904: true)].each do |value|
      assert_true(value.frozen?, value.inspect)
    end
    assert_equal([Date.new(2026, 1, 2), Date.new(2030, 1, 3), Time.utc(2026, 1, 2, 12)], [utils.serial_to_date(46_024), utils.serial_to_date(46_024, date1904: true), utils.serial_to_datetime(46_024.5)])
  end

  test "utf8_text converts text and takes bytes as UTF-8" do
    helper = Xlsxrb::Ooxml::Utils.method(:utf8_text)
    utf8 = "表A"
    ascii = "A".encode(Encoding::US_ASCII)
    assert_same(utf8, helper.call(utf8))
    assert_same(ascii, helper.call(ascii))
    bytes = utf8.b.freeze
    [bytes, utf8.encode(Encoding::Shift_JIS), utf8.encode(Encoding::UTF_16LE)].each do |text|
      assert_equal([utf8, Encoding::UTF_8], [helper.call(text), helper.call(text).encoding])
    end
    assert_equal(Encoding::BINARY, bytes.encoding)
    assert_raise(Encoding::UndefinedConversionError) { helper.call("\x81\xAD".dup.force_encoding(Encoding::Shift_JIS)) }
  end

  test "file_line_breaks writes each line break as Excel does" do
    assert_equal("a_x000a_b_x000a_c_x000a__x000a_d", Xlsxrb::Ooxml::Utils.file_line_breaks("a\nb\r\nc\r\rd"))
    assert_equal(["2024", ""], [Xlsxrb::Ooxml::Utils.file_line_breaks(2024), Xlsxrb::Ooxml::Utils.file_line_breaks(nil)])
  end

  test "drawing_rgb gives the color of each kind that has a fixed one" do
    color = ->(name, attributes) { Xlsxrb::Ooxml::Utils.drawing_rgb(name, attributes) }
    assert_equal(["1a2B3c", nil], [color["srgbClr", { "val" => "1a2B3c" }], color["srgbClr", {}]])
    assert_equal("ABCDEF", color["sysClr", { "val" => "windowText", "lastClr" => "ABCDEF" }])
    assert_equal(["000000", "FFFFFF", nil], %w[windowText window btnFace].map { |val| color["sysClr", { "val" => val }] })
    names = { "red" => "FF0000", "green" => "008000", "dkGreen" => "006400", "darkGreen" => "006400", "ltBlue" => "ADD8E6", "medOrchid" => "BA55D3",
              "mediumOrchid" => "BA55D3", "antiqueWhite" => "FAEBD7", "white" => "FFFFFF", "aliceBlue" => "F0F8FF", "medal" => nil, "none" => nil }
    assert_equal(names, names.to_h { |name, _| [name, color["prstClr", { "val" => name }]] })
    assert_nil(color["prstClr", {}])
    assert_nil(color["hslClr", { "val" => "red" }])
  end
end
