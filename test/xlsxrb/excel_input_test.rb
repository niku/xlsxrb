# frozen_string_literal: true

require "test_helper"

# The input below was written to files that were opened in Excel: it opened the ones that have no
# problem here, and refused the others.
class ExcelInputTest < Test::Unit::TestCase
  cover "Xlsxrb::ExcelInput*"

  ENDING = ". Excel does not open a file with it. It will raise ArgumentError in version 0.4.0, except with strict_excel_mode: false."

  test "formula_problem finds what makes a formula of a cell not one" do
    {
      "SUM(1,2" => 'has a "(" that is not closed',
      "1)" => 'has a ")" that nothing opens',
      "SUM({1,2)" => 'has a ")" that nothing opens',
      '"a' => "has a text that is not closed",
      "'S!A1" => "has a sheet name that is not closed",
      "T[a" => "has a bracket that is not closed",
      "T]" => 'has a "]" that nothing opens',
      "SUM(1;2)" => "has a semicolon, where a file has a comma between arguments",
      "1;2" => "has a semicolon, where a file has a comma between arguments",
      "1+" => 'ends with "+"',
      "A2> " => 'ends with ">"',
      "A1:" => 'ends with ":"',
      "*1" => 'has "*" without a value before it',
      "1<>=2" => 'has "=" without a value before it',
      "SUM(1+)" => 'has an operator before ")"',
      "SUM(1+,2)" => "has an operator before a comma",
      "S!$A$" => 'has a "$" without a reference',
      "1#{"+1" * 4096}" => "has 8193 characters, more than 8192",
      (["CONCAT(\"a\")"] * 456).join("&") => "has 8207 characters, more than 8192"
    }.each { |formula, problem| assert_equal(problem, Xlsxrb::ExcelInput.formula_problem(formula), formula[0, 40]) }
  end

  test "formula_problem has nothing to say about a formula that Excel reads" do
    [
      "SUM(A1:B10)", "=1+1", "SUM({1;2})", 'LEN("a;b")', "A2 A3", "foo bar", "IF(TRUE,,2)", "1++2", "5%", '"a""b"', "#REF!+1", '"("', "'S'!A2",
      "1+\n1", "@A2", "SUM(1,)", "SUM('a;b'!A1)", "NOW()", "A2>-1", "2*-1", "A1>=10", "SUM($2:$3)", "SUM(A:A)", "T[[#This Row],[a]]", "",
      %("#{"a" * 256}"), %("#{'""' * 200}"), "1#{"+1" * 4095}", (["CONCAT(\"a\")"] * 455).join("&")
    ].each { |formula| assert_nil(Xlsxrb::ExcelInput.formula_problem(formula), formula[0, 40]) }
    assert_nil(Xlsxrb::ExcelInput.formula_problem(nil))
  end

  test "formula_problem knows what a rule and a name do not take" do
    { "foo bar" => "has a space between two values, which Excel does not take here", "A1:B2,C1" => "has a union of ranges, which Excel does not take here",
      "SUM((A1,B1))>0" => "has a union of ranges, which Excel does not take here", "SUM(A1:B1 A1:A2)>0" => "has a space between two values, which Excel does not take here",
      "S!$A$" => 'has a "$" without a reference', "A1>" => 'ends with ">"' }.each do |formula, problem|
      assert_equal(problem, Xlsxrb::ExcelInput.formula_problem(formula, :rule))
    end
    ["A1>1", "=A1>1", "foo", " A1 > 1 ", "AND(A1>1,\n A1<5)", "(A1)>1", "SUM({1,2})>0", "SUM(A1,(B1))>0"].each { |formula| assert_nil(Xlsxrb::ExcelInput.formula_problem(formula, :rule), formula) }

    ["$A$1:$B$2", "A1", "S!A1+B1", "SUM(A1)"].each { |formula| assert_equal("names a cell without its sheet", Xlsxrb::ExcelInput.formula_problem(formula, :name), formula) }
    ["S!$A$1:$B$2", "'A1'!B2", "foo", "0.25", '"A1"', "T[A1]", "LOG10(2)", "S!$A$1,S!$C$1"].each { |formula| assert_nil(Xlsxrb::ExcelInput.formula_problem(formula, :name), formula) }
  end

  test "number_format_problem finds what makes a number format not one" do
    {
      "yen 0" => 'has a "n" that is not in quotes', "0 kg" => 'has "g" next to digits and not in quotes', "0 days" => 'has "d" next to digits and not in quotes',
      "0E0" => 'has "E" next to digits and not in quotes', '"a0' => "has a quotation mark that is not closed", "[foo" => "has a bracket that is not closed",
      "0\\" => 'ends with "\\\\", which nothing follows', "0;0;0;@;0" => "has 5 sections, more than 4", "0;0;0;0;" => "has 5 sections, more than 4",
      "0_" => 'ends with "_", which nothing follows', "0*" => 'ends with "*", which nothing follows'
    }.each { |code, problem| assert_equal(problem, Xlsxrb::ExcelInput.number_format_problem(code), code) }
    [
      '0 "kg"', "0\\k\\g", "0;d", "mm:ss.0", "h:mm:ss.00 AM/PM", "0;0;0;@", "[Red]0", "0E+0", "0.00e-00", "# ?/?", "[h]:mm", "0 円", "yyyy-mm-dd", "ggge", "", "@",
      "_-* #,##0_-", '0";"0', "General", "[$-411]ggge"
    ].each { |code| assert_nil(Xlsxrb::ExcelInput.number_format_problem(code), code) }
  end

  # Runs the block for the sheet "S" in a build and in a stream and asserts that both warn with
  # +messages+ and nothing else, and that neither warns without strict_excel_mode.
  def assert_refused(*messages, &block)
    both = [->(**options, &sheet) { Xlsxrb.build(**options, &sheet) }, ->(**options, &sheet) { Xlsxrb.write(StringIO.new, **options, &sheet) }]
    both.each do |run|
      strict, lenient = [{}, { strict_excel_mode: false }].map do |options|
        warnings = capture_warnings { run.call(**options) { |w| w.sheet("S") { |s| block.call(s, w) } } }
        lines = warnings.lines(chomp: true).map { |line| line.sub(/\A.*?: warning: /, "") }
        # RBS runtime checks read the deprecated attributes of the values they check, which warns too.
        defined?(RBS::Test) ? lines.select { |line| line.end_with?(ENDING) } : lines
      end
      assert_equal(messages.map { |message| "[Xlsxrb DEPRECATION] #{message}#{ENDING}" }, strict)
      assert_equal([], lenient)
    end
  end

  test "a build and a stream warn about a formula that Excel does not read" do
    formula = Xlsxrb.method(:formula)
    assert_refused('The formula "SUM(1;2)" has a semicolon, where a file has a comma between arguments') { |s, _w| s.row([formula.call("SUM(1;2)")]) }
    assert_refused('The formula "1+" ends with "+"') { |s, _w| s.row([formula.call("1+")], cell_styles: [{ bold: true }]) }
    assert_refused('The formula "SUM(1)" is an array formula without ref:') { |s, _w| s.row([formula.call("SUM(1)", type: :array)]) }
    assert_refused { |s, _w| s.row([formula.call("SUM(1)", type: :array, ref: "A1"), formula.call("SUM(1)")]) }
    assert_refused('The formula "A1" is a shared formula without ref:, and no cell before it gives one') do |s, _w|
      s.row([1, formula.call("A1", type: :shared, ref: "B1:B2", shared_index: 0)])
      s.row([1, formula.call("", type: :shared, shared_index: 0), formula.call("A1", type: :shared, shared_index: 1)])
    end
    assert_refused('The formula "1+" of a conditional format ends with "+"') { |s, _w| s.conditional_format("A1", type: :expression, formulas: ["1+"], bold: true) }
    assert_refused('The formula "foo bar" of a data validation has a space between two values, which Excel does not take here') do |s, _w|
      s.data_validation("A1", type: :custom, formula1: "foo bar")
      s.data_validation("A1", type: :list, list: ["a b;", "c" * 1000])
      s.data_validation("A1", type: :custom, formula1: "A1>1")
    end
    assert_refused('The formula "A1:B1" of a sparkline names a cell without its sheet', 'The formula "S!$A$" of a sparkline has a "$" without a reference') do |s, _w|
      s.sparkline_group(sparklines: [{ location: "C1", formula: "A1:B1" }, { location_ref: "C2", data_ref: "S!$A$" }, { location: "C3", formula: "S!A1:B1" }])
    end
    assert_refused('The formula "$A$1:$B$2" of the defined name nm names a cell without its sheet') { |_s, w| w.defined_name("nm", "A1:B2") && w.defined_name("ok", "A1:B2", sheet: "S") }
  end

  test "a build and a stream warn about the second formula of a data validation" do
    assert_refused('The formula "2+" of a data validation ends with "+"') { |s, _w| s.data_validation("A1", type: :whole, operator: :between, formula1: "1", formula2: "2+") }
  end

  test "a warning holds the start of a long text" do
    assert_refused(%(The formula "#{"1+" * 30}"... ends with "+")) { |s, _w| s.row([Xlsxrb.formula("1+" * 31)]) }
    assert_refused(%(The formula "#{"1+" * 30}" ends with "+")) { |s, _w| s.row([Xlsxrb.formula("1+" * 30)]) }
  end

  test "a check takes text in another encoding, and the value objects of a part" do
    assert_equal("has a semicolon, where a file has a comma between arguments", Xlsxrb::ExcelInput.formula_problem('LEN("表";1)'.encode(Encoding::Shift_JIS)))
    assert_nil(Xlsxrb::ExcelInput.formula_problem('LEN("表;")'.encode(Encoding::UTF_16LE)))
    assert_nil(Xlsxrb::ExcelInput.number_format_problem('0"表"'.encode(Encoding::UTF_16LE)))
    assert_equal('has "g" next to digits and not in quotes', Xlsxrb::ExcelInput.number_format_problem("0 kg".encode(Encoding::UTF_16LE)))
    assert_nil(Xlsxrb::ExcelInput.length_problem(:tooltip, ("表" * 255).b))
    assert_equal("has 256 characters, more than 255", Xlsxrb::ExcelInput.length_problem(:tooltip, ("表" * 256).encode(Encoding::UTF_16LE)))
    assert_refused('The formula "A1" of a sparkline names a cell without its sheet', 'The formula "B1" of a sparkline names a cell without its sheet') do |s, _w|
      s.sparkline_group(sparklines: [Xlsxrb::Elements::Sparkline.new(formula: "A1", sqref: "C1"), { sqref: "C2", f: "B1" }])
    end
  end

  test "a build and a stream warn about a text that is too long for Excel, counted as Excel does" do
    assert_refused("The odd_header of a sheet has 256 characters, more than 255") { |s, _w| s.header_footer(odd_header: "\u{1F600}" * 128, odd_footer: "a" * 255) }
    assert_refused("The even_footer of a sheet has 256 characters, more than 255") { |s, _w| s.header_footer = { even_footer: "a" * 256 } }
    assert_refused("The tooltip of the link on A1 has 256 characters, more than 255") do |s, _w|
      s.hyperlink("A1", "https://example.com/", tooltip: "a" * 256)
      s.hyperlink("A2", "https://example.com/", tooltip: "a" * 255)
    end
    assert_refused("The tooltip of the link on A1 has 256 characters, more than 255") do |s, _w|
      s.hyperlink("A1", Xlsxrb::Elements::Hyperlink.new(url: "https://example.com/", tooltip: "a" * 256))
    end
    assert_refused("The prompt_title of a data validation has 256 characters, more than 255", "The error of a data validation has 256 characters, more than 255") do |s, _w|
      s.data_validation("A1:A3 B1", type: :whole, operator: :greater_than, formula1: "1", prompt: "#{"a" * 250}#{"\n" * 5}", prompt_title: "a" * 256, error: "a" * 256)
    end
    assert_refused("The prompt of a data validation has 256 characters, more than 255", "The error_title of a data validation has 256 characters, more than 255") do |s, _w|
      s.data_validation("A1", type: :whole, operator: :greater_than, formula1: "1", prompt: "a" * 256, prompt_title: "a" * 255, error: "a" * 255, error_title: "a" * 256)
    end
    assert_refused("The comment on A1 has 32768 characters, more than 32767", "The threaded comment on B1 has 32768 characters, more than 32767") do |s, _w|
      s.comment("A1", "a" * 32_768)
      s.comment("A2", Xlsxrb.rich_text("a" * 32_767))
      s.threaded_comment("B1", "a" * 32_768)
    end
    assert_refused("The font name #{("a" * 32).inspect} has 32 characters, more than 31") { |_s, w| w.style(:x, font_name: "a" * 32) || w.style(:y, font_name: "a" * 31) }
  end

  test "a build and a stream warn about a number format and a second comment" do
    assert_refused('The number format "0 kg" has "g" next to digits and not in quotes', 'The number format "yen 0" has a "n" that is not in quotes') do |_s, w|
      w.style(:a, number_format: "0 kg")
      w.cell_style("b", number_format: "yen 0")
      w.style(:c, number_format: '0 "kg"')
    end
    assert_refused("A second comment on A1 is not possible") do |s, _w|
      s.comment("A1", "a")
      s.comment("A1", "b")
      s.threaded_comment("A1", "c")
    end
  end

  test "a build and a stream warn about a rule, a pane, and a sheet name that Excel does not read" do
    assert_refused("The conditional format on A1:B2 has no type:", "The conditional format on A1 is of type :cell_is and has no operator:") do |s, _w|
      s.conditional_format("A1:B2", bold: true)
      s.conditional_format("A1", type: :cell_is, formulas: ["1"])
      s.conditional_format("B1", type: :cell_is, operator: :equal, formulas: ["1"])
      s.conditional_format("A1", type: :expression, formulas: ["A1>1"])
    end
    assert_refused("A freeze_pane of 1048576 rows leaves no row of the sheet", "A freeze_pane of 16384 columns leaves no column of the sheet") do |s, _w|
      s.freeze_pane(row: 1_048_576, column: 16_384)
    end
    assert_refused("A freeze_pane of 1048576 rows leaves no row of the sheet") { |s, _w| s.freeze_pane = { row: 1_048_576, column: 16_383 } }
    assert_refused("A freeze_pane of 16384 columns leaves no column of the sheet") { |s, _w| s.freeze_pane = { row: 1_048_575, column: 16_384 } }
    assert_refused("A freeze_pane of 2000000 rows leaves no row of the sheet", "A freeze_pane of 16385 columns leaves no column of the sheet") { |s, _w| s.freeze_pane(row: 2_000_000, column: 16_385) }
    [->(&block) { Xlsxrb.build(&block) }, ->(&block) { Xlsxrb.write(&block) }].each do |run|
      warnings = capture_warnings { run.call { |w| w.sheet("") && w.sheet } }
      assert_equal(1, warnings.scan("DEPRECATION").size)
      assert_include(warnings, "The sheet name \"\" is empty#{ENDING}")
    end
  end

  test "a build and a stream warn about a workbook that a formula names by a number" do
    problem = "names another workbook by a number, for which the file has no link; name it as in [Book1.xlsx]Sheet1!A1"
    numbered = ["[1]S!A1", "'[1]My S'!A1", "[12]!nm", "SUM([1]S!A1:A3)", "1+'[2]It''s'!A1", '"a"&[1]S!A1', "[1]S1:S3!A1", "SUM(1,[1]S!A1)", '"a"&"b"&[1]S!A1']
    assert_refused(*numbered.map { |text| "The formula #{text.inspect} #{problem}" }) do |s, _w|
      numbered.each { |text| s.row([Xlsxrb.formula(text)]) }
    end
    assert_refused("The formula \"[1]S!$A$1\" of a data validation #{problem}") { |s, _w| s.data_validation("A1", type: :list, formula1: "[1]S!$A$1") }
    assert_refused("The formula \"[1]S!$A$1\" of the defined name nm #{problem}") { |_s, w| w.defined_name("nm", "[1]S!$A$1") }
    named = ["[b.xlsx]S!A1", "'[b.xlsx]S'!A1", "'/tmp/[b.xlsx]S'!A1", "'https://example.com/[b.xlsx]S'!A1", "[0]!nm", '"[1]S!A1"', "SUM(T[1])", "T[1]*S!A2", "T[[#This Row],[1]]+S!A1", "[1]+S!A1", '"a"&""&"[1]S!A1"']
    assert_refused { |s, _w| named.each { |text| s.row([Xlsxrb.formula(text)]) } }
  end

  test "a build and a stream warn about a setting over the largest number of Excel" do
    assert_refused("The tab_ratio 1001 is more than 1000") do |_s, w|
      w.tab_ratio = 1001
      w.tab_ratio = 1000
      w.tab_ratio = nil
    end
    assert_refused("copies: 32768 of a page setup is more than 32767", "fit_to_width: 32768 of a page setup is more than 32767") do |s, _w|
      s.page_setup(copies: 32_768, fit_to_width: 32_768, fit_to_height: 32_767, first_page_number: 40_000)
    end
    assert_refused { |s, _w| s.page_setup(copies: nil, scale: 50) }
    assert_refused("fit_to_height: 32768 of a page setup is more than 32767") { |s, _w| s.page_setup = { copies: 32_767, fit_to_height: 32_768 } }
    assert_refused("A sheet with 1025 row breaks has more than 1024", "A sheet with 1025 column breaks has more than 1024") do |s, _w|
      1026.times { |index| s.row_break(index + 1) }
      1026.times { |index| s.column_break(index + 1) }
    end
    assert_refused("The code_name of a sheet has 32 characters, more than 31") do |s, _w|
      s.code_name = "\u{1F600}" * 16
      s.code_name = "a" * 31
      s.code_name = nil
    end
  end

  test "a build and a stream warn about the code name of a workbook that is too long" do
    block = lambda do |w|
      w.code_name = "a" * 32
      w.code_name = "a" * 31
      w.sheet("S")
    end
    [-> { Xlsxrb.build(&block) }, -> { Xlsxrb.write(&block) }].each do |run|
      warnings = capture_warnings(&run)
      assert_equal(1, warnings.scan("DEPRECATION").size)
      assert_include(warnings, "The code_name of a workbook has 32 characters, more than 31#{ENDING}")
    end
  end

  test "a build and a stream warn about the name of a protected range" do
    assert_refused('The protected range "" has an empty name', 'The protected range "a b!" has a name with "!"', 'The protected range "1a" has a name with "1"',
                   "The protected range #{("a" * 60).inspect}... has 256 characters, more than 255", 'The protected range "OK" has the name of another one') do |s, _w|
      ["", "a b!", "1a", "a" * 256, "ok", "OK"].each { |name| s.protected_range(name, "A1") }
    end
    check = ->(name) { capture_warnings { Xlsxrb::ExcelInput.check_protected_range(name, []) } }
    assert_equal(1, capture_warnings { Xlsxrb::ExcelInput.check_protected_range("", [{ name: "" }]) }.scan("DEPRECATION").size)
    assert_equal("", check.call("\u{65E5}\u{672C}".encode(Encoding::Shift_JIS)))
    ["a b", " a", "a ", "A1", "R1C1", "a.b", "a?b", "a\\b", "\\a", "_a", "true", "RC", "\u{65E5}\u{672C}", "a\u{1F600}b", "a1", "a" * 255].each { |name| assert_equal("", check.call(name), name) }
    "!-/:(),&'\"+#@$%=;[]~<>^{|}`*".each_char { |char| assert_include(check.call("a#{char}b"), "has a name with #{char.inspect}#{ENDING}") }
    %w[.a ?a 0a 9a].each { |name| assert_include(check.call(name), "has a name with #{name[0].inspect}#{ENDING}") }
  end

  test "a build and a stream warn about a table that does not fit its cells" do
    table = ->(s, ref = "A1:B2", **options) { s.table(ref, columns: %w[Name Price], **options) }
    assert_refused('The table on A1:B2 has a column "Price", but its header cell B1 holds "Cost"') { |s, _w| (s << %w[name Cost] << [1, 2]) && table.call(s) }
    assert_refused('The table on A1:B2 has a column "Price", but its header cell B1 is empty') { |s, _w| (s << ["Name"] << [1, 2]) && table.call(s) }
    assert_refused('The table on A1:B2 has a column "Name", but its header cell A1 is empty') { |s, _w| table.call(s) }
    assert_refused('The table on A1:B2 has a column "2024", but its header cell B1 holds 2024 (Integer)') do |s, _w|
      s << ["a", 2024] << [1, 2]
      s.table("A1:B2", columns: %w[a 2024])
    end
    assert_refused('The table on C3:D4 has a column "Price", but its header cell D3 holds "Cost"') do |s, _w|
      s << [] << [] << [nil, nil, Xlsxrb.rich_text("Name"), "Cost"] << [nil, nil, 1, 2]
      s.table("C3:D4", columns: [{ name: "Name" }, { name: "Price" }])
    end
    assert_refused('The table on A1:A2 has a column "Name", but its header cell A1 holds "Cost"') { |s, _w| (s << [Xlsxrb.rich_text("Cost")] << [1]) && s.table("A1:A2", columns: ["Name"]) }
    assert_refused { |s, _w| (s << ["a\nB", "表".encode(Encoding::Shift_JIS)] << [1, 2]) && s.table("A1:B2", columns: %W[a\nb 表]) }
    assert_refused { |s, _w| (s << ["a\nb"] << [1]) && s.table("A1:A2", columns: ["a_x000a_b"]) }
    assert_refused("The table on C3:D3 has no row for data") { |s, _w| (s << [] << [] << [nil, nil, "Name", "Price"]) && table.call(s, "C3:D3") }
    assert_refused("The table on A1:B1 has no row for data") { |s, _w| (s << %w[Name Price]) && table.call(s, "A1:B1") }
    assert_refused("The table on A1:B2 has no row for data") { |s, _w| (s << %w[Name Price] << [1, 2]) && table.call(s, totals_row_count: 1) }
    assert_refused { |s, _w| s.row([1, 2]) || table.call(s, "A1:B1", header_row_count: 0) }
    assert_refused do |s, _w|
      s << ["NAME", Xlsxrb.rich_text("Price"), nil, Xlsxrb.formula('"Name"'), "Price"]
      s << [1, 2]
      table.call(s)
      table.call(s, "D1:E9")
    end
    filter = "The auto_filter on B1:C2 is on the table on A1:B2, which has its own filter"
    assert_refused(filter) do |s, _w|
      s << %w[Name Price] << [1, 2]
      table.call(s)
      s.auto_filter = "B1:C2"
    end
    assert_refused(filter) do |s, _w|
      s << %w[Name Price] << [1, 2]
      s.auto_filter = "B1:C2"
      table.call(s)
    end
    assert_refused do |s, _w|
      s << %w[Name Price] << [1, 2]
      table.call(s)
      s.auto_filter = "D1:D2"
      s.auto_filter = nil
    end
  end

  test "a stream checks a header far down when it holds the row, and a build always" do
    wrong = lambda do |s|
      20.times { s << %w[a b] }
      s.row(%w[x y])
      s.row([1, 2])
    end
    warning = /The table on A21:B22 has a column "Name", but its header cell A21 holds "x"/
    before = ->(w) { w.sheet("S") { |s| s.table("A21:B22", columns: %w[Name Price]) || wrong.call(s) } }
    after = ->(w) { w.sheet("S") { |s| wrong.call(s) || s.table("A21:B22", columns: %w[Name Price]) } }
    [-> { Xlsxrb.build(&before) }, -> { Xlsxrb.build(&after) }, -> { Xlsxrb.write(StringIO.new, &before) }].each { |run| assert_match(warning, capture_warnings(&run)) }
    assert_equal("", capture_warnings { Xlsxrb.write(StringIO.new, &after) })
  end
end
