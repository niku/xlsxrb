# frozen_string_literal: true

require "test_helper"

# What 0.5.x warns about, because 0.6.0 changes it. Each warning names the line of the caller.
class DeprecationsTest < Test::Unit::TestCase
  E = Xlsxrb::Elements
  PNG = "\x89PNG\r\n\x1A\n".b.freeze
  REJECTED = "It will raise ArgumentError in version 0.6.0."

  setup { omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test) }

  def assert_quiet(&)
    assert_equal("", capture_warnings(&))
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
end
