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
    several = E::Shape.new(paragraphs: [{ text: "a", paragraph_properties: { level: 1 } }, { runs: [{ text: "b" }, { text: "c" }] }])
    assert_equal(several, assert_quiet { E::Shape.new(**several.to_h) })
    workbook = assert_quiet { Xlsxrb.build { |w| w.sheet("S") { |s| [shape, several].each { |held| s.shape(**held.to_h) } } } }
    assert_equal([1, 2], workbook.sheets[0].shapes.map { |held| held.paragraphs.size })
  end
end
