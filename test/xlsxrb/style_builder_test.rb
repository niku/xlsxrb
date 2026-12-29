# frozen_string_literal: true

require "test_helper"

class StyleBuilderTest < Test::Unit::TestCase
  cover Xlsxrb::StyleBuilder

  test "the color :green warns, wherever its name is resolved, and the other names do not" do
    builder = Xlsxrb::StyleBuilder
    message = 'The color :green is 00FF00, and will be 008000, as in CSS, in version 0.4.0. Use :lime for 00FF00, or "008000" for the green of CSS.'
    assert_deprecated(message) { assert_equal("FF00FF00", builder.named_color_rgb(:green)) }
    assert_deprecated(message) { assert_equal("FF00FF00", builder.resolve_color(:green)) }
    assert_deprecated(message) { assert_equal("FF00FF00", builder.resolve_color(":green")) }
    assert_deprecated(message) { assert_equal("FF00FF00", builder.normalize_color("green")) }
    assert_deprecated(message) { assert_equal("00FF00", Xlsxrb::Colors.to_hex(:green)) }
    assert_equal("", capture_warnings do
      assert_equal(%w[FF00FF00 FF006400 FF00FF00], [:lime, :darkgreen, "00FF00"].map { |color| builder.normalize_color(color) })
      assert_equal(%w[FF00FF00 FFFF0000], %i[lime red].map { |color| builder.named_color_rgb(color) })
      assert_equal(%w[FF00FF00 FFFF0000 008000], [:lime, :red, "008000"].map { |color| builder.resolve_color(color) })
    end)
  end

  # --- resolve_color ---

  test "resolve_color resolves symbols, prefixed strings, hex, and nil" do
    b = Xlsxrb::StyleBuilder.new

    assert_nil(b.send(:resolve_color, nil))
    assert_equal("FF000000", b.send(:resolve_color, :black))
    assert_equal("FFFFFFFF", b.send(:resolve_color, :white))
    assert_equal("FFFF0000", b.send(:resolve_color, :red))
    assert_equal("FF00FF00", b.send(:resolve_color, :green))
    assert_equal("FF0000FF", b.send(:resolve_color, :blue))
    assert_equal("FFFFFF00", b.send(:resolve_color, :yellow))
    assert_equal("FF00FFFF", b.send(:resolve_color, :cyan))
    assert_equal("FFFF00FF", b.send(:resolve_color, :magenta))
    assert_equal("FF808080", b.send(:resolve_color, :gray))
    assert_equal("FF808080", b.send(:resolve_color, :grey))

    # Colon-prefixed string and single colon boundary
    assert_equal("FFFF0000", b.send(:resolve_color, ":red"))
    assert_equal("FF0000FF", b.send(:resolve_color, ":blue"))
    assert_equal(":not_in_colors", b.send(:resolve_color, ":not_in_colors"))
    assert_equal(":", b.send(:resolve_color, ":"))

    # Unknown symbol falls back to symbol to_s
    assert_equal("custom_sym", b.send(:resolve_color, :custom_sym))

    # Custom hex, empty string, and arbitrary types
    assert_equal("FF112233", b.send(:resolve_color, "FF112233"))
    assert_equal("custom_color", b.send(:resolve_color, "custom_color"))
    assert_equal("", b.send(:resolve_color, ""))
    assert_equal("12345", b.send(:resolve_color, 12_345))

    # Pure class method direct calls
    assert_nil(Xlsxrb::StyleBuilder.resolve_color(nil))
    assert_equal("FFFF0000", Xlsxrb::StyleBuilder.resolve_color(:red))
    assert_equal("FF0000FF", Xlsxrb::StyleBuilder.resolve_color(":blue"))
    assert_equal("FF112233", Xlsxrb::StyleBuilder.resolve_color("FF112233"))
    assert_equal("FF000080", Xlsxrb::StyleBuilder.resolve_color(:navy))
    assert_equal("FFFF0000", Xlsxrb::StyleBuilder.resolve_color("#FF0000"))
    assert_equal("FF0000FF", Xlsxrb::StyleBuilder.resolve_color(12))
    assert_equal("FF000000", Xlsxrb::StyleBuilder.resolve_color(0))
    assert_equal("FFFFFFFF", Xlsxrb::StyleBuilder.resolve_color(1))
    assert_equal("FF333333", Xlsxrb::StyleBuilder.resolve_color(63))
  end

  test "normalize_color normalizes CSS colors, hex codes, integers, and alpha" do
    assert_nil(Xlsxrb::StyleBuilder.normalize_color(nil))
    assert_nil(Xlsxrb::StyleBuilder.normalize_color(""))
    assert_nil(Xlsxrb::StyleBuilder.normalize_color(":"))
    assert_nil(Xlsxrb::StyleBuilder.normalize_color("unknown_color"))

    # CSS color names (with and without alpha)
    assert_equal("FF000080", Xlsxrb::StyleBuilder.normalize_color(:navy))
    assert_equal("000080", Xlsxrb::StyleBuilder.normalize_color(:navy, alpha: false))
    assert_equal("FFFFD700", Xlsxrb::StyleBuilder.normalize_color("gold"))
    assert_equal("FFDC143C", Xlsxrb::StyleBuilder.normalize_color(:crimson))
    assert_equal("FF663399", Xlsxrb::StyleBuilder.normalize_color(:rebeccapurple))

    # Hex strings (3-digit, 6-digit, 8-digit)
    assert_equal("FFFF0000", Xlsxrb::StyleBuilder.normalize_color("#F00"))
    assert_equal("FF0000", Xlsxrb::StyleBuilder.normalize_color("#F00", alpha: false))
    assert_equal("FFFF0000", Xlsxrb::StyleBuilder.normalize_color("F00"))
    assert_equal("FFFF0000", Xlsxrb::StyleBuilder.normalize_color("#FF0000"))
    assert_equal("FF0000", Xlsxrb::StyleBuilder.normalize_color("#FF0000", alpha: false))
    assert_equal("FFFF0000", Xlsxrb::StyleBuilder.normalize_color("FF0000"))
    assert_equal("FFFF0000", Xlsxrb::StyleBuilder.normalize_color("#FFFF0000"))
    assert_equal("FF0000", Xlsxrb::StyleBuilder.normalize_color("#FFFF0000", alpha: false))
    assert_equal("FF123456", Xlsxrb::StyleBuilder.normalize_color("FF123456"))
    assert_equal("123456", Xlsxrb::StyleBuilder.normalize_color("FF123456", alpha: false))

    # Integer RGB
    assert_equal("FFFF0000", Xlsxrb::StyleBuilder.normalize_color(0xFF0000))
    assert_equal("FF0000", Xlsxrb::StyleBuilder.normalize_color(0xFF0000, alpha: false))
    assert_equal("FF000080", Xlsxrb::StyleBuilder.normalize_color(0x000080))
  end

  test "normalize_border_style normalizes canonical border symbols and integer indices and rejects legacy aliases" do
    assert_nil(Xlsxrb::StyleBuilder.normalize_border_style(nil))
    assert_nil(Xlsxrb::StyleBuilder.normalize_border_style(:invalid_style))

    # Integer mappings 0..13
    assert_equal(:none, Xlsxrb::StyleBuilder.normalize_border_style(0))
    assert_equal(:thin, Xlsxrb::StyleBuilder.normalize_border_style(1))
    assert_equal(:medium, Xlsxrb::StyleBuilder.normalize_border_style(2))
    assert_equal(:dashed, Xlsxrb::StyleBuilder.normalize_border_style(3))
    assert_equal(:dotted, Xlsxrb::StyleBuilder.normalize_border_style(4))
    assert_equal(:thick, Xlsxrb::StyleBuilder.normalize_border_style(5))
    assert_equal(:double, Xlsxrb::StyleBuilder.normalize_border_style(6))
    assert_equal(:hair, Xlsxrb::StyleBuilder.normalize_border_style(7))
    assert_equal(:medium_dashed, Xlsxrb::StyleBuilder.normalize_border_style(8))
    assert_equal(:dash_dot, Xlsxrb::StyleBuilder.normalize_border_style(9))
    assert_equal(:medium_dash_dot, Xlsxrb::StyleBuilder.normalize_border_style(10))
    assert_equal(:dash_dot_dot, Xlsxrb::StyleBuilder.normalize_border_style(11))
    assert_equal(:medium_dash_dot_dot, Xlsxrb::StyleBuilder.normalize_border_style(12))
    assert_equal(:slant_dash_dot, Xlsxrb::StyleBuilder.normalize_border_style(13))
    assert_nil(Xlsxrb::StyleBuilder.normalize_border_style(99))

    # Canonical Symbols accepted; Strings, camelCase, and prefixed aliases return nil
    assert_equal(:thin, Xlsxrb::StyleBuilder.normalize_border_style(:thin))
    assert_equal(:medium_dashed, Xlsxrb::StyleBuilder.normalize_border_style(:medium_dashed))
    assert_nil(Xlsxrb::StyleBuilder.normalize_border_style("thin"))
    assert_nil(Xlsxrb::StyleBuilder.normalize_border_style(:border_thin))
    assert_nil(Xlsxrb::StyleBuilder.normalize_border_style(:border_medium_dashed))
    assert_nil(Xlsxrb::StyleBuilder.normalize_border_style(:mediumDashed))
    assert_nil(Xlsxrb::StyleBuilder.normalize_border_style("mediumDashed"))

    unless defined?(RBS::Test)
      assert_raise(ArgumentError) { Xlsxrb::StyleBuilder.border_style!(99) }
      assert_raise(ArgumentError) { Xlsxrb::StyleBuilder.border_style!("thin") }
      assert_raise(ArgumentError) { Xlsxrb::StyleBuilder.border_style!(nil) }
    end
  end

  # --- Font properties & getters ---

  test "font property setters and 0-argument getters" do
    b = Xlsxrb::StyleBuilder.new("header")
    assert_equal(false, b.bold?)
    assert_equal(false, b.italic?)
    assert_nil(b.font_size)
    assert_nil(b.font_name)
    assert_nil(b.font_color)
    assert_nil(b.underline)
    assert_equal(false, b.strike?)
    assert_nil(b.font_vertical_align)
    assert_equal(false, b.superscript?)
    assert_equal(false, b.subscript?)

    refute_respond_to(b, :bold)
    refute_respond_to(b, :italic)
    refute_respond_to(b, :strike)
    refute_respond_to(b, :vertical_align)
    refute_respond_to(b, :vertical_align=)
    refute_respond_to(b, :vert_align)
    refute_respond_to(b, :vert_align=)
    refute_respond_to(b, :superscript)
    refute_respond_to(b, :subscript)

    b.bold = true
    b.italic = true
    b.font_size = 14
    b.font_name = "Arial"
    b.font_color = :red
    b.underline = :double
    b.strike = true
    b.font_vertical_align = :superscript

    assert_equal(true, b.bold?)
    assert_equal(true, b.font_props[:bold])
    assert_equal(true, b.italic?)
    assert_equal(true, b.font_props[:italic])
    assert_equal(14, b.font_size)
    assert_equal("Arial", b.font_name)
    assert_equal("Arial", b.font_props[:name])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), b.font_color)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), b.font_props[:color])
    assert_equal(:double, b.underline)
    assert_equal(:double, b.font_props[:underline])
    assert_equal(true, b.strike?)
    assert_equal(true, b.font_props[:strike])
    assert_equal(:superscript, b.font_vertical_align)
    assert_equal(:superscript, b.font_props[:vert_align])
    assert_equal(true, b.superscript?)

    b.subscript = true
    assert_equal(:subscript, b.font_vertical_align)
    assert_equal(true, b.subscript?)
    assert_equal(false, b.superscript?)

    # font(**opts) bulk helper and 0-arg getter
    b2 = Xlsxrb::StyleBuilder.new
    assert_equal(Xlsxrb::Elements::Font.new, b2.font)
    assert_nil(b2.font(bold: false, size: 10.5, name: "Calibri", color: :blue))
    assert_equal(false, b2.font_props[:bold])
    assert_equal(10.5, b2.font_props[:size])
    assert_equal("Calibri", b2.font_props[:name])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), b2.font_props[:color])
    assert_equal(Xlsxrb::Elements::Font.new(bold: false, size: 10.5, name: "Calibri", color: "FF0000FF"), b2.font)
    assert_true(b2.font.frozen?)

    b2.superscript = true
    assert_equal(:superscript, b2.font.vertical_align)
    assert_equal({ bold: false, size: 10.5, name: "Calibri", color: { rgb: "FF0000FF" }, vertical_align: :superscript }, b2.font.to_h)
  end

  # --- Fill properties ---

  test "fill property setters, getters, and gradient" do
    b = Xlsxrb::StyleBuilder.new
    assert_nil(b.fill_color)
    assert_nil(b.fill_pattern)
    assert_equal(Xlsxrb::Elements::Fill.new, b.fill)
    assert_nil(b.fill_gradient)

    b.fill_color = :yellow
    assert_equal(:solid, b.fill_props[:pattern_type])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFFFF00"), b.fill_props[:fg_color])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFFFF00"), b.fill_color)

    assert_nil(b.fill(pattern_type: :gray125, foreground_color: :white, background_color: :black))
    assert_equal(:gray125, b.fill_props[:pattern_type])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFFFFFF"), b.fill_props[:fg_color])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF000000"), b.fill_props[:bg_color])
    assert_equal(Xlsxrb::Elements::Fill.new(pattern_type: :gray125, foreground_color: "FFFFFFFF", background_color: "FF000000"), b.fill)
    assert_nil(b.fill_gradient)

    assert_nil(b.fill_gradient(type: :linear, degree: 90, stops: [{ position: 0, color: "FF000000" }]))
    assert_equal(:linear, b.fill_props[:gradient][:type])
    assert_equal(90, b.fill_props[:gradient][:degree])
    assert_equal(1, b.fill_props[:gradient][:stops].size)
    gradient = { type: :linear, degree: 90, stops: [{ position: 0, color: Xlsxrb::Elements::Color.new(rgb: "FF000000") }] }
    assert_equal(Xlsxrb::Elements::Fill.new(gradient: gradient), b.fill_gradient)
    assert_equal(Xlsxrb::Elements::GradientFill.new(**gradient), b.fill_gradient.gradient)
    # Stops that Elements::GradientFill does not take raise where they are given and leave the fill as it was.
    assert_raise(ArgumentError) { b.fill_gradient(type: :linear, stops: [{ pos: 0 }]) }
    assert_raise(ArgumentError) { b.fill_gradient(type: :linear, stops: [{ position: 0, color: "nope" }]) }
    assert_equal(Xlsxrb::Elements::GradientFill.new(**gradient), b.fill_gradient.gradient)
    assert_equal(b.fill_gradient, b.fill)
    assert_nil(b.fill.pattern_type)
  end

  test "switching StyleBuilder fill modes clears incompatible fill properties" do
    grad_to_solid = Xlsxrb::StyleBuilder.new
    grad_to_solid.fill_gradient(type: :linear, degree: 90, stops: [{ position: 0, color: "FFFF0000" }, { position: 1, color: "FF0000FF" }])
    grad_to_solid.fill_color = :yellow
    assert_nil(grad_to_solid.fill_gradient)
    assert_equal(:solid, grad_to_solid.fill_pattern)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFFFF00"), grad_to_solid.fill_color)
    assert_equal({ pattern_type: :solid, fg_color: Xlsxrb::Elements::Color.new(rgb: "FFFFFF00") }, grad_to_solid.fill_props)

    fresh_solid = Xlsxrb::StyleBuilder.new
    fresh_solid.fill_color = :yellow
    assert_true(grad_to_solid.same_format?(fresh_solid))

    pat_to_solid = Xlsxrb::StyleBuilder.new
    pat_to_solid.fill_pattern(:gray125, foreground_color: "FF112233", background_color: "FF445566")
    pat_to_solid.fill_color = "#00FF00"
    assert_equal({ pattern_type: :solid, fg_color: Xlsxrb::Elements::Color.new(rgb: "FF00FF00") }, pat_to_solid.fill_props)

    grad_to_pattern = Xlsxrb::StyleBuilder.new
    grad_to_pattern.fill_gradient(type: :linear, degree: 45, stops: [{ position: 0, color: "FFFF0000" }])
    grad_to_pattern.fill_pattern(:dark_gray, foreground_color: "FF111111", background_color: "FF222222")
    assert_nil(grad_to_pattern.fill_gradient)
    assert_equal(:dark_gray, grad_to_pattern.fill_pattern)

    solid_to_grad = Xlsxrb::StyleBuilder.new
    solid_to_grad.fill_pattern(:gray125, foreground_color: "FF111111", background_color: "FF222222")
    solid_to_grad.fill_gradient(type: :linear, degree: 90, stops: [{ position: 0, color: "FF000000" }, { position: 1, color: "FFFFFFFF" }])
    assert_nil(solid_to_grad.fill_pattern)
    assert_nil(solid_to_grad.fill_color)
    assert_equal([:gradient], solid_to_grad.fill_props.keys)

    writer = Xlsxrb::Ooxml::Writer.new
    xf_solid = grad_to_solid.register_with(writer)
    xf_pat = grad_to_pattern.register_with(writer)
    xf_grad = solid_to_grad.register_with(writer)
    styles = Xlsxrb::Ooxml::StylesParser.parse(writer.send(:generate_styles_xml))

    parsed_solid = styles.fill(styles.cell_format(xf_solid).fill_id)
    assert_nil(parsed_solid.gradient)
    assert_equal(:solid, parsed_solid.pattern_type)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFFFF00"), parsed_solid.foreground_color)
    assert_nil(parsed_solid.background_color)

    parsed_pat = styles.fill(styles.cell_format(xf_pat).fill_id)
    assert_nil(parsed_pat.gradient)
    assert_equal(:dark_gray, parsed_pat.pattern_type)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF111111"), parsed_pat.foreground_color)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF222222"), parsed_pat.background_color)

    parsed_grad = styles.fill(styles.cell_format(xf_grad).fill_id)
    assert_not_nil(parsed_grad.gradient)
    assert_nil(parsed_grad.pattern_type)
    assert_nil(parsed_grad.foreground_color)
    assert_nil(parsed_grad.background_color)
  end

  # --- Border properties ---

  test "border directional setters and 0-argument getters" do
    b = Xlsxrb::StyleBuilder.new
    assert_equal(Xlsxrb::Elements::Border.new, b.border)

    b.border_all = { style: :thick, color: :blue }
    assert_equal({ style: :thick, color: Xlsxrb::Elements::Color.new(rgb: "FF0000FF") }, b.border_props[:left])
    assert_equal({ style: :thick, color: Xlsxrb::Elements::Color.new(rgb: "FF0000FF") }, b.border_props[:right])
    assert_equal({ style: :thick, color: Xlsxrb::Elements::Color.new(rgb: "FF0000FF") }, b.border_props[:top])
    assert_equal({ style: :thick, color: Xlsxrb::Elements::Color.new(rgb: "FF0000FF") }, b.border_props[:bottom])

    b.border_left = { style: :double, color: :red }
    b.border_right = { style: :dashed }
    b.border_top = { style: :dotted, color: :green }
    b.border_bottom = { style: :thin }
    b.border_diagonal = { style: :medium, color: :black, up: true, down: true }

    assert_equal({ style: :double, color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000") }, b.border_props[:left])
    assert_equal({ style: :dashed }, b.border_props[:right])
    assert_equal({ style: :dotted, color: Xlsxrb::Elements::Color.new(rgb: "FF00FF00") }, b.border_props[:top])
    assert_equal({ style: :thin }, b.border_props[:bottom])
    assert_equal({ style: :medium, color: Xlsxrb::Elements::Color.new(rgb: "FF000000") }, b.border_props[:diagonal])
    assert_equal(true, b.border_props[:diagonal_up])
    assert_equal(true, b.border_props[:diagonal_down])

    side = Xlsxrb::Elements::BorderSide
    assert_equal(
      Xlsxrb::Elements::Border.new(
        left: side.new(style: :double, color: "FFFF0000"), right: side.new(style: :dashed),
        top: side.new(style: :dotted, color: "FF00FF00"), bottom: side.new(style: :thin),
        diagonal: side.new(style: :medium, color: "FF000000"), diagonal_up: true, diagonal_down: true
      ),
      b.border
    )
    assert_equal(b.border_left, b.border.left)
    assert_true(b.border.frozen?)
  end

  test "border methods accept integer styles and canonical symbols" do
    b = Xlsxrb::StyleBuilder.new
    b.border_all = { style: 1, color: :navy }
    assert_equal({ style: :thin, color: Xlsxrb::Elements::Color.new(rgb: "FF000080") }, b.border_props[:left])
    assert_equal({ style: :thin, color: Xlsxrb::Elements::Color.new(rgb: "FF000080") }, b.border_props[:right])

    b.border_left = { style: :medium, color: "#FF0000" }
    b.border_right = { style: :medium_dashed }
    assert_equal({ style: :medium, color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000") }, b.border_props[:left])
    assert_equal({ style: :medium_dashed }, b.border_props[:right])
  end

  # --- Alignment properties ---

  test "setters reject values that do not match the type of the option" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    boolean = "(expected true or false)"
    {
      bold: ["false", boolean], italic: [1, boolean], strike: [0, boolean], outline: [:a, boolean], shadow: ["", boolean],
      condense: [1, boolean], extend: [1, boolean], superscript: ["x", boolean], subscript: ["x", boolean],
      wrap_text: ["yes", boolean], shrink_to_fit: [1, boolean], locked: [0, boolean], hidden: ["x", boolean], border_outline: [1, boolean],
      font_name: [:Arial, "(expected a String)"], font_size: [0.5, "(expected a number in 1.0..409.0)"],
      indent: [251, "(expected an Integer in 0..250)"], text_rotation: [181, "(expected an Integer in -90..180 or an Integer in 255..255)"],
      number_format: [:date, "(expected an Integer in 0..4294967295 or a String)"]
    }.each do |name, (value, expected)|
      builder = Xlsxrb::StyleBuilder.new
      assert_raise(ArgumentError.new("Invalid #{name}: #{value.inspect} #{expected}"), name.to_s) { builder.public_send(:"#{name}=", value) }
      assert_equal([{}, {}, {}, nil], [builder.font_props, builder.alignment.to_h, builder.protection.to_h, builder.number_format], name.to_s)
    end
    [["12", 409.5, -1], [2.0, "2", -1], [90.0, 254, 256, -91], [1.5, -1]].zip(%i[font_size indent text_rotation number_format]) do |values, name|
      values.each { |value| assert_raise(ArgumentError, "#{name} #{value.inspect}") { Xlsxrb::StyleBuilder.new.public_send(:"#{name}=", value) } }
    end

    builder = Xlsxrb::StyleBuilder.new
    builder.font_size = 1
    builder.indent = 250
    builder.text_rotation = 255
    builder.number_format = 14
    builder.bold = nil
    builder.font_name = "Arial"
    assert_equal([{ size: 1, bold: false, name: "Arial" }, { indent: 250, text_rotation: 255 }, 14], [builder.font_props, builder.alignment.to_h, builder.number_format])
    builder.font_size = 409
    builder.text_rotation = 0
    builder.indent = 0
    builder.number_format = "0.00"
    assert_equal([409, { indent: 0, text_rotation: 0 }, "0.00"], [builder.font_size, builder.alignment.to_h, builder.number_format])
  end

  test "alignment property setters and 0-argument getters" do
    b = Xlsxrb::StyleBuilder.new
    assert_equal(Xlsxrb::Elements::Alignment.new, b.alignment)
    assert_nil(b.align_horizontal)
    assert_nil(b.align_vertical)
    assert_equal(false, b.wrap_text?)
    assert_equal(false, b.shrink_to_fit?)
    assert_nil(b.text_rotation)
    assert_nil(b.indent)

    refute_respond_to(b, :wrap_text)
    refute_respond_to(b, :shrink_to_fit)

    b.align_horizontal = :center
    b.align_vertical = :top
    b.wrap_text = true
    b.shrink_to_fit = false
    b.text_rotation = 45
    b.indent = 2

    assert_equal(:center, b.alignment.horizontal)
    assert_equal(:center, b.align_horizontal)
    assert_equal(:top, b.alignment.vertical)
    assert_equal(:top, b.align_vertical)
    assert_equal(true, b.alignment.wrap_text?)
    assert_equal(true, b.wrap_text?)
    assert_equal(false, b.alignment.shrink_to_fit?)
    assert_equal(false, b.shrink_to_fit?)
    assert_equal(45, b.alignment.text_rotation)
    assert_equal(45, b.text_rotation)
    assert_equal(2, b.alignment.indent)
    assert_equal(2, b.indent)
  end

  # --- Protection properties ---

  test "protection property setters and 0-argument getters" do
    b = Xlsxrb::StyleBuilder.new
    assert_equal(Xlsxrb::Elements::CellProtection.new, b.protection)
    assert_equal(true, b.locked?)
    assert_equal(false, b.hidden?)

    refute_respond_to(b, :locked)
    refute_respond_to(b, :hidden)

    b.locked = false
    b.hidden = true
    assert_equal(false, b.locked?)
    assert_equal(true, b.hidden?)
    assert_equal(Xlsxrb::Elements::CellProtection.new(locked: false, hidden: true), b.protection)

    b2 = Xlsxrb::StyleBuilder.new
    assert_nil(b2.protection(locked: true, hidden: false))
    assert_equal(Xlsxrb::Elements::CellProtection.new(locked: true, hidden: false), b2.protection)
  end

  # --- Number format & style options ---

  test "number format and style option hash" do
    b = Xlsxrb::StyleBuilder.new
    assert_nil(b.number_format)
    b.number_format = "$#,##0.00"
    assert_equal("$#,##0.00", b.number_format)

    # internal option application with nested hashes
    b_opt = Xlsxrb::StyleBuilder.new
    b_opt.__send__(
      :apply_options_internal!,
      font: { bold: true, color: :red },
      fill: { foreground_color: :yellow },
      border: { all: { style: :thin, color: :black } },
      alignment: { horizontal: :right, wrap_text: true },
      number_format: 49
    )

    assert_equal(true, b_opt.font_props[:bold])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), b_opt.font_props[:color])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFFFF00"), b_opt.fill_props[:fg_color])
    assert_equal({ style: :thin, color: Xlsxrb::Elements::Color.new(rgb: "FF000000") }, b_opt.border_props[:left])
    assert_equal(:right, b_opt.alignment.horizontal)
    assert_equal(true, b_opt.alignment.wrap_text?)
    assert_equal(49, b_opt.number_format)
  end

  test "fractional font_size preserves Float and serializes to sz val in styles XML" do
    b1 = Xlsxrb::StyleBuilder.new
    b1.font_size = 10.5
    assert_equal(10.5, b1.font_size)
    assert_equal(10.5, b1.font_props[:size])

    b2 = Xlsxrb::StyleBuilder.new
    b2.font_size = 10.5
    assert_equal(10.5, b2.font_size)
    assert_equal(10.5, b2.font_props[:size])

    # Normalization of whole Float to Integer
    b3 = Xlsxrb::StyleBuilder.new
    b3.font_size = 12.0
    assert_equal(12, b3.font_size)
    assert_instance_of(Integer, b3.font_props[:size])

    # XML serialization contains <sz val="10.5"/>
    wb = Xlsxrb.build do |b|
      b.style(:half_pt, font_size: 10.5)
      b.sheet("Sheet1") do |s|
        s.row(["Test"], row_style: :half_pt)
      end
    end
    data = Xlsxrb.write(wb)
    styles_xml = Xlsxrb::Ooxml::ZipReader.open(data) { |reader| reader.read_entry("xl/styles.xml") }
    assert_include(styles_xml, '<sz val="10.5"/>')
  end

  test "border and alignment accept explicit keyword arguments" do
    sb = Xlsxrb::StyleBuilder.new
    assert_nil(
      sb.border(
        left: { style: :thin, color: :red },
        right: { style: :double, color: :blue },
        top: { style: :dashed },
        bottom: { style: :thick },
        diagonal: { style: :thin, up: true }
      )
    )
    assert_equal(:thin, sb.border_props[:left][:style])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), sb.border_props[:left][:color])
    assert_equal(:double, sb.border_props[:right][:style])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), sb.border_props[:right][:color])
    assert_equal(:dashed, sb.border_props[:top][:style])
    assert_equal(:thick, sb.border_props[:bottom][:style])
    assert_equal(:thin, sb.border_props[:diagonal][:style])
    assert_equal(true, sb.border_props[:diagonal_up])

    assert_nil(
      sb.alignment(
        horizontal: :center,
        vertical: :top,
        wrap_text: true,
        text_rotation: 45,
        indent: 2,
        shrink_to_fit: false,
        reading_order: 1,
        justify_last_line: true,
        relative_indent: 3
      )
    )
    assert_equal(:center, sb.alignment.horizontal)
    assert_equal(:top, sb.alignment.vertical)
    assert_equal(true, sb.alignment.wrap_text?)
    assert_equal(45, sb.alignment.text_rotation)
    assert_equal(2, sb.alignment.indent)
    assert_equal(false, sb.alignment.shrink_to_fit?)
    assert_equal(1, sb.alignment.reading_order)
    assert_equal(true, sb.alignment.justify_last_line?)
    assert_equal(3, sb.alignment.relative_indent)
  end

  test "style option validation rejects unknown keys with a suggestion" do
    error = assert_raise(ArgumentError) { Xlsxrb::StyleBuilder.new("h").__send__(:apply_options_internal!, bolt: true) }
    assert_match(/\AUnknown style option :bolt; did you mean :bold\?/, error.message)

    error = assert_raise(ArgumentError) { Xlsxrb::StyleBuilder.new("h").__send__(:apply_options_internal!, font: { sise: 14 }) }
    assert_match(/\AUnknown font: option :sise; did you mean :size\?/, error.message)

    error = assert_raise(ArgumentError) { Xlsxrb::StyleBuilder.new("h").__send__(:apply_options_internal!, alignment: { horizontal: :center, wrap: true }) }
    assert_match(/\AUnknown alignment: option :wrap/, error.message)
  end

  test "style option validation rejects a nested group mixed with its flat keys" do
    error = assert_raise(ArgumentError) { Xlsxrb::StyleBuilder.new("h").__send__(:apply_options_internal!, font: { size: 14 }, bold: true) }
    assert_equal("Give font options either as font: { ... } or as flat keys, not both (got font: and :bold)", error.message)

    style = Xlsxrb::StyleBuilder.new("h").__send__(:apply_options_internal!, font: { size: 14, bold: true }, fill_color: "FFFF00")
    assert_equal([14, true], [style.font_size, style.bold?])
  end

  test "undefined style names raise in streaming and in-memory writers" do
    {
      "cell style" => ->(w) { w.sheet("S") { |s| s.row(["x"], cell_styles: [:headr]) } },
      "single cell style" => ->(w) { w.sheet("S") { |s| s.row(%w[x y], cell_styles: :headr) } },
      "row style" => ->(w) { w.sheet("S") { |s| s.row(["x"], row_style: :headr) } },
      "column style" => ->(w) { w.sheet("S") { |s| s.column(0, column_style: :headr) } }
    }.each do |label, body|
      error = assert_raise(ArgumentError, "stream #{label}") do
        Xlsxrb.write(StringIO.new) do |w|
          w.style(:header, bold: true)
          body.call(w)
        end
      end
      assert_equal("Undefined style :headr; did you mean :header? (defined styles: :header)", error.message, "stream #{label}")
    end

    error = assert_raise(ArgumentError) do
      Xlsxrb.build { |b| b.sheet("S") { |s| s.row(["x"], cell_styles: [:header]) } }
    end
    assert_equal("Undefined style :header (no styles are defined; define one with style(name, ...))", error.message)
  end

  test "default style names, style indexes, and styles defined later in build are accepted" do
    assert_nothing_raised do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.row(%w[x y z], cell_styles: [:default, "none", 0]) } }
      Xlsxrb.build do |b|
        b.sheet("S") { |s| s.row(["x"], cell_styles: [:late]) }
        b.style(:late, bold: true)
      end
    end
  end

  test "font, font=, and fill_pattern= reject unknown keyword arguments" do
    omit "Passes unknown keywords rejected by RBS::Test runtime hooks before method validation" if defined?(RBS::Test)

    sb = Xlsxrb::StyleBuilder.new("s")
    assert_match(/unknown keyword: :sise/, assert_raise(ArgumentError) { sb.font(sise: 14) }.message)
    assert_match(/unknown keyword: :sise/, assert_raise(ArgumentError) { sb.font = { sise: 14 } }.message)
    assert_match(/unknown keyword: :patrn/, assert_raise(ArgumentError) { sb.fill_pattern = { patrn: "solid" } }.message)
  end

  test "font_vertical_align, non-clobbering superscript/subscript, fill(color:), fill_pattern colors, border_outline=, and deprecations" do
    b = Xlsxrb::StyleBuilder.new("s")
    b.font_vertical_align = :superscript
    assert_equal(:superscript, b.font_vertical_align)
    b.font_vertical_align = :subscript
    assert_equal(:subscript, b.font_vertical_align)
    b.font_vertical_align = :baseline
    assert_equal(:baseline, b.font_vertical_align)
    b.font_vertical_align = nil
    assert_nil(b.font_vertical_align)
    assert_raise(ArgumentError) { b.font_vertical_align = :middle }
    assert_raise(ArgumentError) { b.font_vertical_align = :super }
    assert_raise(ArgumentError) { b.font_vertical_align = :sub }
    assert_raise(ArgumentError) { b.font_vertical_align = "superscript" } unless defined?(RBS::Test)

    # Flat font_vertical_align: vs nested font: { vertical_align: } and rejection of old keys
    wb = Xlsxrb.build do |w|
      w.style(:flat, font_vertical_align: :superscript)
      w.style(:nested, font: { vertical_align: :subscript })
      w.sheet("S") { |s| s.row(%w[x y], cell_styles: %i[flat nested]) }
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb)))
    cells = loaded.sheet(0).rows.first.cells
    assert_equal(:superscript, loaded.styles.font(loaded.styles.cell_format(cells[0].style_index).font_id).vertical_align)
    assert_equal(:subscript, loaded.styles.font(loaded.styles.cell_format(cells[1].style_index).font_id).vertical_align)
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.style(:bad1, vertical_align: :superscript) } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.style(:bad2, vert_align: :superscript) } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.style(:bad3, font: { vert_align: :superscript }) } }

    # Non-clobbering false on superscript= and subscript=
    assert_equal(true, b.superscript = true)
    assert_equal(false, b.subscript = false)
    assert_equal(true, b.superscript?)
    assert_equal(false, b.superscript = false)
    assert_nil(b.font_vertical_align)

    assert_equal(true, b.subscript = true)
    assert_equal(false, b.superscript = false)
    assert_equal(true, b.subscript?)
    assert_equal(false, b.subscript = false)
    assert_nil(b.font_vertical_align)

    # fill(foreground_color:) and fill_pattern color resolution
    b.fill(foreground_color: :yellow)
    assert_equal(Xlsxrb::Elements::Fill.new(pattern_type: :solid, foreground_color: "FFFFFF00"), b.fill)
    assert_raise(ArgumentError) { b.fill(color: :red) } unless defined?(RBS::Test)
    err_color = assert_raise(ArgumentError) { b.fill = { color: :red } }
    assert_include(err_color.message, ":foreground_color")
    err_opt_color = assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.style(:bad, fill: { color: :red }) }
    end
    assert_include(err_opt_color.message, ":foreground_color")
    err = assert_raise(ArgumentError) { b.fill = { pattern: :solid, foreground_color: "FF0000" } }
    assert_include(err.message, ":pattern_type")
    err_pat = assert_raise(ArgumentError) { b.fill_pattern = { pattern: :solid, foreground_color: "FF0000" } }
    assert_include(err_pat.message, ":pattern_type")

    b.fill_pattern(:solid, foreground_color: :red, background_color: :blue)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), b.fill_props[:fg_color])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), b.fill_props[:bg_color])

    # border_outline= / border_outline?
    assert_equal(false, b.border_outline?)
    b.border_outline = true
    assert_equal(true, b.border_outline?)
    b.border_outline = false
    assert_equal(false, b.border_outline?)

    # The removed vert_align methods, border_outline(value), and apply_options! stay absent
    refute_respond_to(b, :vert_align)
    refute_respond_to(b, :vert_align=)
    refute_respond_to(b, :border_outline)
    refute_respond_to(b, :apply_options!)
  end

  test "border directional setters accept scalars, hashes, and nil without deprecation warnings" do
    b = Xlsxrb::StyleBuilder.new("bordered")
    no_warn = capture_stderr_for_style do
      b.border_all = :thin
      assert_equal({ style: :thin }, b.border_props[:left])
      assert_equal({ style: :thin }, b.border_props[:bottom])

      b.border_left = { style: :double, color: :red }
      assert_equal({ style: :double, color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000") }, b.border_props[:left])
      b.border_left = nil
      assert_nil(b.border_props[:left])

      b.border_right = :dashed
      b.border_top = { color: :lime }
      b.border_bottom = 1
      b.border_diagonal = { style: :medium, color: :black, up: true, down: false }
      b.border_start = :thin
      b.border_end = :medium
      b.border_vertical = :dotted
      b.border_horizontal = :dashed

      assert_equal({ style: :dashed }, b.border_props[:right])
      assert_equal({ style: :thin, color: Xlsxrb::Elements::Color.new(rgb: "FF00FF00") }, b.border_props[:top])
      assert_equal({ style: :thin }, b.border_props[:bottom])
      assert_equal({ style: :medium, color: Xlsxrb::Elements::Color.new(rgb: "FF000000") }, b.border_props[:diagonal])
      assert_equal(true, b.border_props[:diagonal_up])
      assert_nil(b.border_props[:diagonal_down])
      assert_equal({ style: :thin }, b.border_props[:start])
      assert_equal({ style: :medium }, b.border_props[:end])
      assert_equal({ style: :dotted }, b.border_props[:vertical])
      assert_equal({ style: :dashed }, b.border_props[:horizontal])

      b.border_diagonal = nil
      assert_nil(b.border_props[:diagonal])
      assert_nil(b.border_props[:diagonal_up])

      b.border_all = nil
      %i[left right top bottom].each { |side| assert_nil(b.border_props[side]) }

      b.border(left: { style: :thick }, right: { style: :thin }, outline: false)
      assert_equal({ style: :thick }, b.border_props[:left])
      assert_equal(false, b.border_outline?)
    end
    assert_equal("", no_warn)

    assert_raise(ArgumentError) { b.border_left = { style: :thin, unknown_key: true } }
    assert_raise(ArgumentError) { b.border_all = { style: :thin, unknown_key: true } }
    assert_raise(ArgumentError) { b.border_diagonal = { style: :thin, unknown_key: true } }
  end

  test "border side getters return the side as an Elements::BorderSide and take no arguments" do
    b = Xlsxrb::StyleBuilder.new("sides")
    sides = %i[left right top bottom diagonal start end vertical horizontal]
    sides.each { |side| assert_nil(b.public_send(:"border_#{side}")) }

    b.border_left = { style: :double, color: :red }
    b.border_diagonal = { style: :medium, up: true }
    (sides - %i[left diagonal]).each { |side| b.public_send(:"border_#{side}=", :thin) }

    assert_equal(Xlsxrb::Elements::BorderSide.new(style: :double, color: "FFFF0000"), b.border_left)
    assert_predicate(b.border_left, :frozen?)
    assert_equal(Xlsxrb::Elements::BorderSide.new(style: :medium), b.border_diagonal)
    (sides - %i[left diagonal]).each do |side|
      assert_equal(Xlsxrb::Elements::BorderSide.new(style: :thin), b.public_send(:"border_#{side}"))
    end

    b.border_left = nil
    assert_nil(b.border_left)

    # RBS runtime checks wrap every method, which changes its arity and rejects the arguments first.
    unless defined?(RBS::Test)
      sides.each do |side|
        assert_equal(0, b.method(:"border_#{side}").arity)
        assert_raise(ArgumentError) { b.public_send(:"border_#{side}", style: :thin) }
      end
    end
    refute_respond_to(b, :border_all)
  end

  test "StyleBuilder rejects String, camelCase Symbol, and removed legacy enum aliases (ADR 0024)" do
    b = Xlsxrb::StyleBuilder.new("strict_enums")

    assert_raise(ArgumentError) { b.font_vertical_align = :super }
    assert_raise(ArgumentError) { b.font_vertical_align = :sub }
    assert_raise(ArgumentError) { b.underline = :singleAccounting }
    assert_raise(ArgumentError) { b.fill_pattern(:darkGray) }
    assert_raise(ArgumentError) { b.fill_gradient(type: :Linear) }
    assert_raise(ArgumentError) { b.align_horizontal = :centerContinuous }
    assert_raise(ArgumentError) { b.border_all = :border_thin }
    assert_raise(ArgumentError) { b.border_left = { style: :slantDashDot } }

    unless defined?(RBS::Test)
      assert_raise(ArgumentError) { b.font_vertical_align = "superscript" }
      assert_raise(ArgumentError) { b.underline = "double" }
      assert_raise(ArgumentError) { b.fill_pattern("solid") }
      assert_raise(ArgumentError) { b.fill_gradient(type: "linear") }
      assert_raise(ArgumentError) { b.align_horizontal = "center" }
      assert_raise(ArgumentError) { b.align_vertical = "top" }
      assert_raise(ArgumentError) { b.border_all = "thin" }
    end
  end

  test "keyword style fill and fill_pattern honor pattern_type in build and stream modes" do
    built_bytes = Xlsxrb.write(Xlsxrb.build do |w|
      w.style(:dark, fill: { foreground_color: "FF0000", pattern_type: :dark_gray })
      w.style(:gray, fill: { pattern_type: :gray125 })
      w.style(:pat, fill_pattern: { pattern_type: :dark_gray, foreground_color: "FF0000" })
      w.sheet("S") { |s| s.row(%w[a b c], cell_styles: %i[dark gray pat]) }
    end)

    streamed = StringIO.new
    Xlsxrb.write(streamed) do |w|
      w.style(:dark, fill: { foreground_color: "FF0000", pattern_type: :dark_gray })
      w.style(:gray, fill: { pattern_type: :gray125 })
      w.style(:pat, fill_pattern: { pattern_type: :dark_gray, foreground_color: "FF0000" })
      w.sheet("S") { |s| s.row(%w[a b c], cell_styles: %i[dark gray pat]) }
    end

    { built: built_bytes, streamed: streamed.string }.each do |mode, bytes|
      wb = Xlsxrb.load(StringIO.new(bytes))
      sheet = wb.sheet("S")
      fills = %w[A1 B1 C1].map { |ref| wb.styles.fills[wb.styles.cell_formats[sheet[ref].style_index].fill_id].pattern_type }
      assert_equal(%i[dark_gray gray125 dark_gray], fills, "#{mode} should preserve keyword pattern_type")
    end
  end

  test "flat Symbol fill_pattern works with fill_color and invalid types raise ArgumentError" do
    built_bytes = Xlsxrb.write(Xlsxrb.build do |w|
      w.style(:s, fill_color: "FF0000", fill_pattern: :solid)
      w.style(:d, fill_color: "00FF00", fill_pattern: :dark_gray)
      w.sheet("S") { |s| s.row(%w[a b], cell_styles: %i[s d]) }
    end)

    streamed = StringIO.new
    Xlsxrb.write(streamed) do |w|
      w.style(:s, fill_color: "FF0000", fill_pattern: :solid)
      w.style(:d, fill_color: "00FF00", fill_pattern: :dark_gray)
      w.sheet("S") { |s| s.row(%w[a b], cell_styles: %i[s d]) }
    end

    { built: built_bytes, streamed: streamed.string }.each do |mode, bytes|
      wb = Xlsxrb.load(StringIO.new(bytes))
      sheet = wb.sheet("S")
      fills = %w[A1 B1].map { |ref| wb.styles.fills[wb.styles.cell_formats[sheet[ref].style_index].fill_id] }
      assert_equal(%i[solid dark_gray], fills.map(&:pattern_type), mode.to_s)
      assert_equal("FFFF0000", fills[0].foreground_color.rgb, mode.to_s)
      assert_equal("FF00FF00", fills[1].foreground_color.rgb, mode.to_s)
    end

    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.style(:bad, fill_pattern: 123) }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.style(:bad, fill_pattern: "solid") }
    end
  end

  private

  test "fill= takes the fill that fill returns and the Hash of it, for a pattern fill and for a gradient fill" do
    pattern = Xlsxrb::StyleBuilder.new
    pattern.fill = { pattern_type: :dark_gray, foreground_color: "FFFF0000", background_color: "FF0000FF" }
    gradient = Xlsxrb::StyleBuilder.new
    gradient.fill_gradient(type: :linear, degree: 90, stops: [{ position: 0, color: "FFFF0000" }, { position: 1, color: "FF0000FF" }])

    [pattern.fill, gradient.fill].each do |fill|
      [fill, fill.to_h].each do |given|
        builder = Xlsxrb::StyleBuilder.new
        builder.fill = { pattern_type: :solid, foreground_color: "FF00FF00" }

        # The Hash of a fill names its colors as the 0.3 series holds them, which warns.
        assert_same(given, without_warnings { builder.fill = given })
        assert_equal(fill, builder.fill)
      end
    end
    assert_equal(:linear, gradient.fill.gradient.type)

    builder = Xlsxrb::StyleBuilder.new
    builder.fill = :gray125

    assert_equal(Xlsxrb::Elements::Fill.new(pattern_type: :gray125), builder.fill)
    error = assert_raise(ArgumentError) { builder.fill = { gradient: { type: :linear }, foreground_color: "FFFF0000" } }
    assert_include(error.message, "either gradient: or a pattern")
  end

  test "border= takes the border that border returns and the Hash of it, with the directions of the diagonal line" do
    source = Xlsxrb::StyleBuilder.new
    source.border = { left: { style: :thin, color: "FF00FF00" }, top: { style: :double },
                      diagonal: { style: :dashed, color: "FFFF0000", up: true, down: true }, outline: false }
    border = source.border

    assert_equal({ left: { style: :thin, color: { rgb: "FF00FF00" } }, top: { style: :double },
                   diagonal: { style: :dashed, color: { rgb: "FFFF0000" } }, diagonal_up: true, diagonal_down: true, outline: false }, border.to_h)
    [border, border.to_h].each do |given|
      builder = Xlsxrb::StyleBuilder.new

      assert_same(given, builder.border = given)
      assert_equal(border, builder.border)
    end

    one_direction = Xlsxrb::StyleBuilder.new
    one_direction.border = { diagonal: { style: :thin, down: true } }
    builder = Xlsxrb::StyleBuilder.new
    builder.border = one_direction.border

    assert_equal({ diagonal: { style: :thin }, diagonal_down: true }, builder.border.to_h)

    builder.border = { diagonal: { style: :thick } }

    assert_equal({ diagonal: { style: :thick } }, builder.border.to_h)

    # The directions alone name no line, as in a border that has none.
    builder = Xlsxrb::StyleBuilder.new
    builder.border = { left: { style: :thin }, diagonal_up: true }

    assert_equal({ left: { style: :thin } }, builder.border.to_h)
  end

  test "the setters of the border sides take the border side their readers return" do
    source = Xlsxrb::StyleBuilder.new
    source.border = { left: { style: :thin, color: "FF00FF00" }, diagonal: { style: :dashed, up: true } }
    side = source.border_left
    builder = Xlsxrb::StyleBuilder.new
    builder.border_diagonal = { style: :thick, down: true }

    %i[left right top bottom start end vertical horizontal].each do |name|
      assert_same(side, builder.public_send("border_#{name}=", side))
      assert_equal(side, builder.public_send("border_#{name}"))
    end
    diagonal = source.border_diagonal

    assert_same(diagonal, builder.border_diagonal = diagonal)
    assert_equal({ style: :dashed }, builder.border_diagonal.to_h)
    assert_equal({ diagonal_down: true }, builder.border.to_h.slice(:diagonal_up, :diagonal_down))

    builder.border_all = side

    assert_equal([side] * 4, [builder.border_left, builder.border_right, builder.border_top, builder.border_bottom])
  end

  test "a style takes the colors of a fill as foreground_color and background_color, in build and stream, and warns for fg_color and bg_color" do
    omit "Compares the line a warning names, which is the wrapper's under RBS runtime checks" if defined?(RBS::Test)

    fills = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/styles.xml") }[%r{<fills.*</fills>}m] }
    message = lambda do |key, context|
      replacement = { fg_color: :foreground_color, bg_color: :background_color }.fetch(key)
      "[Xlsxrb DEPRECATION] keyword #{key.inspect} for #{context} is deprecated; use #{replacement.inspect}. It will be rejected in version 0.4.0.\n"
    end
    current = { pattern_type: :dark_gray, foreground_color: "FFFF0000", background_color: "FF0000FF" }
    going = { pattern_type: :dark_gray, fg_color: "FFFF0000", bg_color: "FF0000FF" }
    written = '<fill><patternFill patternType="darkGray"><fgColor rgb="FFFF0000"/><bgColor rgb="FF0000FF"/></patternFill></fill>'
    line = nil
    forms = {
      "style fill" => ->(w, colors) { line = __LINE__ and w.style(:a, fill: colors) },
      "style fill_pattern" => ->(w, colors) { line = __LINE__ and w.style(:a, fill_pattern: colors) },
      "StyleBuilder#fill" => ->(w, colors) { w.style(:a) { |style| line = __LINE__ and style.fill(**colors) } },
      "StyleBuilder#fill_pattern" => ->(w, colors) { w.style(:a) { |style| line = __LINE__ and style.fill_pattern(:dark_gray, **colors.except(:pattern_type)) } },
      "StyleBuilder#fill=" => ->(w, colors) { w.style(:a) { |style| line = __LINE__ and style.fill = colors } },
      "StyleBuilder#fill_pattern=" => ->(w, colors) { w.style(:a) { |style| line = __LINE__ and style.fill_pattern = colors } }
    }
    forms.each do |context, form|
      %i[build stream].each do |mode|
        write = lambda do |colors|
          definition = lambda do |w|
            form.call(w, colors)
            w.sheet("S") { |s| s.row(["x"], cell_styles: [:a]) }
          end
          mode == :build ? Xlsxrb.write(Xlsxrb.build(&definition)) : Xlsxrb.write(&definition)
        end
        assert_equal("", capture_warnings { assert_include(fills.call(write.call(current)), written, "#{context} #{mode}") })
        warnings = capture_warnings { assert_include(fills.call(write.call(going)), written, "#{context} #{mode}") }
        assert_equal(%i[fg_color bg_color].map { |key| "#{__FILE__}:#{line}: warning: #{message.call(key, context)}" }, warnings.lines, "#{context} #{mode}")
        error = assert_raise(ArgumentError, "#{context} #{mode}") { capture_warnings { write.call(current.merge(fg_color: "FFFF0000")) } }
        assert_equal("#{context} takes :foreground_color or :fg_color, not both", error.message)
      end
    end
  end

  test "StyleBuilder takes the fill it returns without a warning, and warns for the Hash of it, which names the colors as the 0.3 series holds them" do
    source = Xlsxrb::StyleBuilder.new
    source.fill(pattern_type: :dark_gray, foreground_color: "FFFF0000", background_color: "FF0000FF")
    builder = Xlsxrb::StyleBuilder.new
    assert_equal("", capture_warnings { builder.fill = source.fill })
    assert_equal(source.fill, builder.fill)
    copy = Xlsxrb::StyleBuilder.new
    warnings = capture_warnings { copy.fill = source.fill.to_h }
    assert_equal(%w[:fg_color :bg_color], warnings.lines.map { |text| text[/keyword (\S+) for StyleBuilder#fill= is deprecated/, 1] })
    assert_equal(source.fill, copy.fill)
  end

  test "a misspelled color of a fill is answered with the spelled-out names" do
    error = assert_raise(ArgumentError) { Xlsxrb.build { |w| w.style(:a, fill: { forground_color: "FF0000" }) } }
    assert_equal("Unknown fill: option :forground_color; did you mean :foreground_color? (valid: :pattern_type, :foreground_color, :background_color)", error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::StyleBuilder.new.fill = { background_colour: "FF0000" } }
    assert_equal("unknown keyword: :background_colour for StyleBuilder#fill=; did you mean :background_color?", error.message)
  end

  test "a group of style options that is no Hash raises where it is given and names the form to use" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    forms = {
      font: '{ name: "Arial", size: 12 }, or font_name: "Arial"', fill: '{ pattern_type: :solid, foreground_color: "FFFF00" }, or fill_color: "FFFF00"',
      border: "{ top: :thin }, or border_all: :thin", alignment: "{ horizontal: :center }, or align_horizontal: :center", protection: "{ locked: false }, or locked: false"
    }
    error = ->(group, value) { ArgumentError.new("Invalid #{group}: #{value.inspect} (expected a Hash such as #{forms.fetch(group)})") }
    rule = ->(**options) { Xlsxrb.build { |w| w.sheet("S") { |s| s.conditional_format("A1", type: :expression, formulas: "TRUE", **options) } } }
    forms.each_key do |group|
      ["Arial", 1, true, [1]].each do |value|
        assert_raise(error.call(group, value)) { Xlsxrb.build { |w| w.style(:a, group => value) } }
        assert_raise(error.call(group, value)) { Xlsxrb::StyleBuilder.new.public_send(:"#{group}=", value) }
        assert_raise(error.call(group, value)) { rule.call(group => value) } if %i[font fill].include?(group)
      end
      # Neither sets anything.
      [nil, false].each { |value| assert_nothing_raised { Xlsxrb.build { |w| [w.style(:a, group => value), w.sheet("S")] } } }
      assert_nothing_raised { Xlsxrb::StyleBuilder.new.public_send(:"#{group}=", nil) }
    end
    assert_nothing_raised { Xlsxrb::StyleBuilder.new.fill = false }
    assert_raise(error.call(:border, :thin)) { Xlsxrb.build { |w| w.style(:a, border: :thin) } }
    assert_raise(error.call(:fill, :solid)) { rule.call(fill: :solid) }
    assert_raise(ArgumentError.new('Invalid dxf: "x" (expected a Hash such as { border: { top: { style: :thin } } })')) { rule.call(dxf: "x") }
    gradient = '{ type: :linear, stops: [{ position: 0, color: "FFFFFF" }, { position: 1, color: "FFFF00" }] }'
    assert_raise(ArgumentError.new("Invalid fill_gradient: 90 (expected a Hash such as #{gradient})")) { Xlsxrb.build { |w| w.style(:a, fill_gradient: 90) } }
  end

  test "style takes the font, fill, border, alignment, and protection that its block takes" do
    source = Xlsxrb::StyleBuilder.new
    source.font(bold: true, name: "Arial")
    source.fill(pattern_type: :dark_gray, foreground_color: "FFFF0000")
    source.border(top: :thin)
    source.alignment(horizontal: :center)
    source.protection(locked: false)
    groups = %i[font fill border alignment protection].to_h { |group| [group, source.public_send(group)] }
    formats = lambda do |**options, &block|
      definition = lambda do |w|
        w.style(:a, **options, &block)
        w.sheet("S") { |s| s.row([1], cell_styles: :a) }
      end
      [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].map { |bytes| Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)["xl/styles.xml"] }
    end
    groups.each do |group, value|
      expected = formats.call { |style| style.public_send(:"#{group}=", value) }
      assert_equal(expected, formats.call(group => value), group.inspect)
      assert_not_equal(formats.call { |style| style.bold = false }, expected, group.inspect)
    end
    assert_raise_message(/\AGive font options either as font: \{ ... \} or as flat keys, not both/) { Xlsxrb.build { |w| w.style(:a, font: source.font, bold: true) } }
  end

  def capture_stderr_for_style(&)
    capture_warnings(&)
  end
end
