# frozen_string_literal: true

require "test_helper"

class SheetReferencesTest < Test::Unit::TestCase
  cover "Xlsxrb::Ooxml::SheetReferences*" if respond_to?(:cover)

  REFERENCES = Xlsxrb::Ooxml::SheetReferences

  # Gives the sheet "Sheet1" the name "My Data", or another one.
  def renamed(formula, from: "Sheet1", to: "My Data")
    REFERENCES.renamed(formula) { |name| to if name.casecmp?(from) }
  end

  test "the name of a sheet is found wherever a formula refers to it" do
    {
      "Sheet1!A1" => "'My Data'!A1",
      "SUM(Sheet1!A1:B2)" => "SUM('My Data'!A1:B2)",
      "'Sheet1'!A1" => "'My Data'!A1",
      "sheet1!A1" => "'My Data'!A1",
      "Sheet1:Sheet3!A1" => "'My Data:Sheet3'!A1",
      "'Sheet1:Sheet 3'!A1" => "'My Data:Sheet 3'!A1",
      "Sheet0:Sheet1!A1" => "'Sheet0:My Data'!A1",
      "\"a\"&Sheet1!A1&\"Sheet1!\"" => "\"a\"&'My Data'!A1&\"Sheet1!\"",
      "Table1[[#This Row],[Sheet1!]]+Sheet1!A1" => "Table1[[#This Row],[Sheet1!]]+'My Data'!A1",
      "Table1[Qty]:Sheet1!B2" => "Table1[Qty]:'My Data'!B2",
      "[1]Sheet0:Sheet1!A1+Sheet1!A1" => "[1]Sheet0:Sheet1!A1+'My Data'!A1",
      "Table1['[Sheet1!]+Sheet1!A1" => "Table1['[Sheet1!]+'My Data'!A1",
      "IF(A1,#REF!,Sheet1!A1)" => "IF(A1,#REF!,'My Data'!A1)",
      "Sheet1!A1:Sheet1!B2" => "'My Data'!A1:'My Data'!B2",
      "$A$1:Sheet1!B2" => "$A$1:'My Data'!B2",
      "A1:Sheet1!B2" => "A1:'My Data'!B2",
      "Sheet1!Total" => "'My Data'!Total",
      "Other!A1+Sheet1!A1+'x y'!A1" => "Other!A1+'My Data'!A1+'x y'!A1",
      "Sheet1!#REF!" => "'My Data'!#REF!",
      "A1#+Sheet1!A1#" => "A1#+'My Data'!A1#",
      "(Sheet1!$A$1:$A$3,Sheet1!$C$1)" => "('My Data'!$A$1:$A$3,'My Data'!$C$1)",
      "Sheet1!A1 Sheet1!B:B" => "'My Data'!A1 'My Data'!B:B",
      "-Sheet1!A1%" => "-'My Data'!A1%",
      "{1,2}*Sheet1!A1" => "{1,2}*'My Data'!A1",
      "@Sheet1!A:A" => "@'My Data'!A:A",
      "A1=Sheet1!A1<>Sheet1!B1" => "A1='My Data'!A1<>'My Data'!B1",
      "1^Sheet1!A1/Sheet1!B1;Sheet1!C1\nSheet1!D1" => "1^'My Data'!A1/'My Data'!B1;'My Data'!C1\n'My Data'!D1"
    }.each { |formula, expected| assert_equal expected, renamed(formula), formula }
  end

  test "a text that is no reference to the sheet is the same object afterwards" do
    [
      "Sheet1", "A1+B2", "Sheet1[Qty]", "Sheet11!A1", "MySheet1!A1", "x.Sheet1!A1", "'O''Brien'!A1", "Sheet1x:Sheet3!A1",
      "[1]Sheet1!A1", "'[Book.xlsx]Sheet1'!A1", "'C:\\dir\\[Book.xlsx]Sheet1'!A1", "[1]Sheet0:Sheet1!A1", "[Book.xlsx]Sheet1:Sheet3!A1", "[1]!Sheet1", "[0]!Total",
      "\"Sheet1!A1\"", "INDIRECT(\"Sheet1!A1\")", "\"a\"\"Sheet1!A1\"", "Table1[Sheet1!x]", "#REF!Sheet1", "Other!Sheet1!A1",
      "\"unterminated Sheet1!A1", "'unterminated Sheet1!A1", "'a' Sheet1", "Table1[unterminated Sheet1!A1", "\u30C7\u30FC\u30BF!A1", ""
    ].each { |formula| assert_same formula, renamed(formula), formula }
  end

  test "a name that a formula has in quotes is given without them" do
    formulas = {
      "'O''Brien'!A1" => ["O'Brien"], "\u30C7\u30FC\u30BF!A1" => ["\u30C7\u30FC\u30BF"], "'a:b c'!A1+D.E!A1" => ["a", "b c", "D.E"], "A1:B2!C3" => ["B2"], "B2!C3" => ["B2"], "'A1:B2'!C3" => %w[A1 B2],
      "'a''b''c'!A1" => ["a'b'c"], "'[Book.xlsx]Sheet1'!A1" => []
    }
    formulas.each do |formula, expected|
      names = [] #: Array[String]
      REFERENCES.renamed(formula) { |name| (names << name) && nil }
      assert_equal expected, names
    end
  end

  test "a new name has quotes if it needs them, or if the old one had them" do
    { "Data" => "Data!A1", "_x" => "_x!A1", "\u30C7\u30FC\u30BF" => "\u30C7\u30FC\u30BF!A1", "O'Brien" => "'O''Brien'!A1", "A1" => "'A1'!A1" }.each do |name, expected|
      assert_equal expected, renamed("Sheet1!A1", to: name)
    end
    assert_equal "'Data'!A1", renamed("'Sheet1'!A1", to: "Data")
    assert_equal "Data:Sheet3!A1", renamed("Sheet1:Sheet3!A1", to: "Data")
  end

  test "a name that looks like a cell, a number, or a value is not plain" do
    %W[Data _x Sales2026 XFE1 Rate Cat Truth \u30C7\u30FC\u30BF].each { |name| assert_true REFERENCES.plain?(name), name }
    ["Q1", "XFD1048576", "R1C1", "RC", "r", "C12", "R5", "TRUE", "false", "A.B", "1st", "Sheet-1", "My Data", "a\nb", ""].each { |name| assert_false REFERENCES.plain?(name), name }
  end

  test "the place of a thing on a sheet has the name as it is" do
    name = ->(text) { REFERENCES.renamed_place(text) { |sheet| "O'Neil & Co" if ["It's", "Its'"].include?(sheet) } }
    ["It's!Sales", "Its'!Sales"].each { |text| assert_equal "O'Neil & Co!Sales", name.call(text) }
    assert_equal "'O''Neil & Co'!Sales", name.call("'It''s'!Sales")
    ["Its!Sales", "It's", "!Sales", ""].each { |text| assert_same text, name.call(text) }
  end

  test "the titles of the parts have the new name for the sheet and for the sheet of a defined name" do
    titles = ["Data", "Hi!", "Data!Print_Area", "'Data'!Total", "Data", "Other!Data"]
    given = ->(from) { REFERENCES.in_titles(titles) { |sheet| "New" if sheet == from } }
    assert_equal ["New", "Hi!", "New!Print_Area", "'New'!Total", "Data", "Other!Data"], given.call("Data")
    assert_equal ["Data", "New", *titles.drop(2)], given.call("Hi!")
    assert_same titles, given.call("None")
  end

  test "the name of a series is a reference if it has the form of one, or a sheet of the workbook" do
    ["S!$B$1", "'My Sheet'!B1:B2", "(S!A1,S!B1)", "#REF!", "S!#REF!", "[0]!Total", "Data!Total", "'data'!Total"].each { |name| assert_true REFERENCES.series_name?(name, ["Data"]), name }
    ["Sales", "Q1! results", "Data!", "None!Total", "Data!a b", ""].each { |name| assert_false REFERENCES.series_name?(name, ["Data"]), name }
  end
end
