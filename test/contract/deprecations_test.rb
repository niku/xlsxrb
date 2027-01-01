# frozen_string_literal: true

require "test_helper"

# What 0.5.x warns about, because 0.6.0 changes it. Each warning names the line of the caller.
class DeprecationsTest < Test::Unit::TestCase
  E = Xlsxrb::Elements
  REJECTED = "It will raise ArgumentError in version 0.6.0."

  setup { omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test) }

  def assert_quiet(&)
    assert_equal("", capture_warnings(&))
  end

  test "false for the code name of a sheet in a build" do
    assert_deprecated("sheet code_name: takes a String or a Symbol, got false. #{REJECTED}") { Xlsxrb.build { |workbook| workbook.sheet("S", code_name: false) } }
    assert_quiet { [nil, "Code", :Code].each { |name| Xlsxrb.build { |workbook| workbook.sheet("S", code_name: name) } } }
  end
end
