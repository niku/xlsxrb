# frozen_string_literal: true

require "test_helper"

class StyleColorTest < Test::Unit::TestCase
  test "standard color symbols are supported" do
    builder = Xlsxrb::StyleBuilder.new("red_style")
    builder.font_color = :red
    builder.fill(foreground_color: :blue)
    builder.border_all = { color: :lime }

    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), builder.font_props[:color])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), builder.fill_props[:foreground_color])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF00FF00"), builder.border_props[:top][:color])

    # Unknown symbol raises ArgumentError per ADR 0032
    assert_raise(ArgumentError) { builder.font_color = :unknown_custom_color }
  end
end
