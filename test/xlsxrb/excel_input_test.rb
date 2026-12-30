# frozen_string_literal: true

require "test_helper"

# The input below was written to files that were opened in Excel: it opened the ones that have no
# problem here, and refused the others.
class ExcelInputTest < Test::Unit::TestCase
  cover "Xlsxrb::ExcelInput*"

  ENDING = ". Excel does not open a file with it"

  # Passes calls on to a builder and keeps what they are refused with, so that the block of a test
  # goes on after the error, as a caller can who rescues it.
  class Recorder < BasicObject
    def initialize(target, refusals)
      @target = target
      @refusals = refusals
    end

    def respond_to_missing?(...)
      true
    end

    def method_missing(...)
      @target.public_send(...)
    rescue ::ArgumentError => e
      @refusals << e.message
      nil
    end
  end

  test "formula_problem finds what makes a formula of a cell not one" do
    {
      "SUM(1,2" => 'has a "(" that is not closed',
      "1)" => 'has a ")" that nothing opens',
      "SUM({1,2)" => 'has a ")" that nothing opens',
      ")SUM(" => 'has a ")" that nothing opens',
      "(A1))+((B1)" => 'has a ")" that nothing opens',
      "SUM(({A1)})" => 'has a ")" that nothing opens',
      "}1,2{" => 'has a "}" that nothing opens',
      "]A1[" => 'has a "]" that nothing opens',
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
      "(A1)#" => 'has a "#" that follows neither a cell nor a name',
      "1#" => 'has a "#" that follows neither a cell nor a name',
      "T[x]#+1" => 'has a "#" that follows neither a cell nor a name',
      '"a"#' => 'has a "#" that follows neither a cell nor a name',
      "9:00" => "has 9:00, which is no range of rows; a time is written as TIME(9,0,0)",
      "S!$1:1048577" => "has $1:1048577, which is no range of rows; a time is written as TIME(9,0,0)",
      "SUM(1:2:3)" => "has 1:2:3, which is no range of rows; a time is written as TIME(9,0,0)",
      "10kg" => "has 10kg, which is neither a number nor a name",
      "A1+1_000" => "has 1_000, which is neither a number nor a name",
      "1#{"+1" * 4096}" => "has 8193 characters, more than 8192",
      (["CONCAT(\"a\")"] * 456).join("&") => "has 8207 characters, more than 8192"
    }.each { |formula, problem| assert_equal(problem, Xlsxrb::ExcelInput.formula_problem(formula), formula[0, 40]) }
  end

  test "formula_problem has nothing to say about a formula that Excel reads" do
    [
      "SUM(A1:B10)", "=1+1", "SUM({1;2})", 'LEN("a;b")', "A2 A3", "foo bar", "IF(TRUE,,2)", "1++2", "5%", "$1:1048576", "17:30", "1E5+1.5e-3+1E+5", "A1+1.", "'9:00'!A1", '"9:00 10kg"', "T[9:00]", "'9:00'!A1+'10:00'!A1", "x1y", "ATAN2(1,2)", '"a""b"', "#REF!+1", '"("', "'S'!A2",
      "1+\n1", "@A2", "SUM(1,)", "SUM('a;b'!A1)", "NOW()", "A2>-1", "2*-1", "A1>=10", "SUM($2:$3)", "SUM(A:A)", "T[[#This Row],[a]]", "",
      "SUM(A1#)", "OFFSET(A1,0,0)#", "S!#REF!", "{1,#N/A}", "A1 #REF!", '"1#"', "T[#All]", "T[@a]", 'IF(A1>1,")(",2)', "'a)('!A1", "(1+T[[a],[b]])*SUM({1,2})",
      %("#{"a" * 256}"), %("#{'""' * 200}"), "1#{"+1" * 4095}", (["CONCAT(\"a\")"] * 455).join("&")
    ].each { |formula| assert_nil(Xlsxrb::ExcelInput.formula_problem(formula), formula[0, 40]) }
    assert_nil(Xlsxrb::ExcelInput.formula_problem(nil))
    # What stands on the two sides of a text is not one word.
    assert_equal('has no operator before "\\"a\\""', Xlsxrb::ExcelInput.formula_problem('10"a"x&"9:00"'))
  end

  NEIGHBORS = {
    { "1 2" => "2", "A1 2" => "2", "2 A1" => "A1", '"a" "b"' => '"b"', "TRUE A1" => "A1", "A1 false" => "false", "{1} {2}" => "{2}", "5% A1" => "A1", "SUM(A1 2)" => "2", "1 (A1)" => "(",
      '"a"1' => "1", '1"a"' => '"a"', "(1)2" => "2", "(A1)B1" => "B1", "1(2)" => "(", "5%5" => "5", "SUM(1)A1" => "A1", "A1@B1" => "@", "A1\n2" => "2", "5%(1)" => "(", "{1}(1)" => "(",
      "SUM(1) 1" => "1" } => "has no operator before %p",
    { "1..2" => "1..2", "1.2.3" => "1.2.3", "1.5." => "1.5.", ".." => "..", "1e" => "1e", "A1+..5" => "..5", "1.1.1" => "1.1.1" } => "has %s, which is neither a number nor a name",
    { "%5" => nil, "SUM(%)" => nil, "1+%" => nil, "IF(1,%)" => nil } => 'has "%%" without a value before it',
    { "@@" => nil, "1+@" => nil, "(@)" => nil, "@*A1" => nil, "SUM(@,1)" => nil } => 'has "@" without a value after it',
    { "A1!" => nil, "S!!A1" => nil, "S!+1" => nil, "SUM(S!)" => nil, "S!,A1" => nil } => 'has "!" without a cell or a name after it',
    { "!A1" => nil, "SUM(!A1)" => nil, "-!A1" => nil } => 'has "!" without the name of a sheet before it',
    { "'S'" => "'S'", "'S'A1" => "'S'", "A1+'S'" => "'S'", "'S'+1" => "'S'" } => 'has the sheet name %s without a "!" after it',
    { "()" => nil, "SUM(( ))" => nil, "A1+()" => nil, "A1 ()" => nil } => "has parentheses with nothing in them",
    { "A1,,B1" => nil, ",A1" => nil, "(,A1)" => nil, "1,2" => nil, "(1,2)" => nil, '"a",A1' => nil } => "has a comma outside of a call without a range before it",
    { "A1," => nil, "(A1,)" => nil, "SUM((A1,1))" => nil, "A1,TRUE" => nil } => "has a comma outside of a call without a range after it",
    { "{}" => "{}", "{1,}" => "{1,}", "{A1}" => "{A1}", "{1+1}" => "{1+1}", "{--1}" => "{--1}", "{-TRUE}" => "{-TRUE}", "{1%}" => "{1%}", "{1..2}" => "{1..2}",
      "SUM({\"a\"b})" => '{"a"b}' } => "has the array %s, whose items are not all constants",
    { "{1,2;3}" => "{1,2;3}", '{"a;b";1,2}' => '{"a;b";1,2}' } => "has the array %s, whose rows are not of one length",
    { "~A1" => "~", "A1`" => "`" } => "has %p, which is no operator"
  }.freeze

  READ = ["(A1) (B1)", "(A1) B1", "foo A1", "A1 foo", "A1 A1 A1", "1:3 A:A", "$1:$3 A1", "A1:A3 1:3", "A1 #REF!", "A1(1)", "(SUM)(1)", "TRUE()", "NOW()", "INDEX(A1:B2,1,1):B2", "A1:INDEX(A1:B2,1,1)",
          "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(1)", "5%%", "(1)%", "5 %", '"5"%', "{1}%", "1.", ".5", "1.E5", "2e+1", "1E-5", "A1,B1", "(A1, B1)", "foo,bar", "1:1,3:3", "$1:$2,$4:$5", "A1,#REF!", "A1,B1+1",
          "SUM((A1,B1),1)", "SUM((A1),)", "SUM(,)", "SUM(,,1)", "IF(A1,,)", "@1", "@@A1", '@"a"', "@(A1)", "@ A1", "A1 @B1", "-@A1", "@-A1", "@+A1", "{-1}", "{+1}", "{true}", '{""}', '{"a""b"}', "{ 1 , 2 }",
          "{1,\n2}", "{#N/A}", "{#DIV/0!,1}", '{"a;b",1;2,3}', '{"}",1}', "{1;2;3}", "{-1.5E-3}", "\\a", "A1?", "A1:B1:C1", "A1 : B1", "S! A1", "'S'!A1", "'S:T'!A1", "'S':'T'!A1", "S:T!A1", "S!1:3",
          "2020!A1", "1.1.1!A1", "S!#REF!", "S!foo", "A1:(B1)", "A1:foo", "§", "あ", "A1\u3002", "cmd|'x'!A0", "--1", "T[[#This Row],[a b]]*2", "T[a]", 'IF(A1>1,")(",2)', "'a)('!A1"].freeze

  test "Neighbors finds what is missing or left over between the values of a formula" do
    problem = ->(formula, place = :cell) { Xlsxrb::ExcelInput::Neighbors.new(formula, place).problem }
    NEIGHBORS.each do |formulas, message|
      formulas.each do |formula, part|
        assert_equal([formula, format(message, part)], [formula, problem[formula]])
        assert_false(Xlsxrb::ExcelInput.__send__(:plain_formula?, formula), formula)
      end
    end
    READ.each { |formula| assert_equal([formula, nil], [formula, problem[formula]]) }
    assert_equal("has the sheet name '#{"a" * 29} without a \"!\" after it", problem["'#{"a" * 40}'"])
    # A name can stand for a cell of the sheet that it is used on.
    ["!$A$1", "!$A$1:$B$2", "S!$A$1,S!$B$1", "S!$1:$1,S!$A:$A"].each { |formula| assert_nil(problem[formula, :name], formula) }
    assert_equal('has "!" without a cell or a name after it', problem["S!", :name])
  end

  test "plain_formula? knows a formula in which nothing has to be looked for" do
    ["A1", "=A1+B1", "SUM(A1:J1)", 'IF(AND($A1>1,B$2<>"a b"),SUM(C1:C9)*2,"x")', "'My Sheet'!$A$1*VLOOKUP(A1,Data!$A:$C,3,FALSE)", "-(1.5E-3+.5)^2%", "SUM(T[[#This Row],[Price]],T[a])", "IF(A1,,)", "NOW()",
     'MATCH(A1,{1,-2.5,"a"},0)', "@A1+SUM(-@B1:B9)", "合計+1", "1#{"+1" * 4095}", "SUM(A1)".encode("UTF-16LE")].each { |formula| assert_equal([formula, true], [formula, Xlsxrb::ExcelInput.__send__(:plain_formula?, formula)]) }
    ["", "A1 B1", "1..2", "9:00", "10kg", "{A1}", "{1,2;3}", "{1}(1)", "A1@B1", "@", "[1]S!A1", "A1#", "SUM(1;2)", "SUM(1", ")SUM(", "A$", "S!", "1+", "1#{"+1" * 4096}"].each do |formula|
      assert_equal([formula, false], [formula, Xlsxrb::ExcelInput.__send__(:plain_formula?, formula)])
    end
    # What it lets pass has no mistake that the other checks find.
    random = Random.new(1)
    parts = [" ", *%q(A1 $A$1 $A:$C 1 1.5 00 . E5 TRUE foo あ SUM\( \( \) \) , : ! S! 'S'! "x" " ' % @ & + - * < > = <> $ # { } {1,2} ; [ ] T[a] [1] ? 10kg 9:00).split]
    plain = Array.new(20_000) { Array.new(random.rand(1..7)) { parts.sample(random:) }.join }.select { |formula| Xlsxrb::ExcelInput.__send__(:plain_formula?, formula) }
    assert_operator(plain.size, :>, 500)
    plain.each do |formula|
      text = formula.delete_prefix("=")
      assert_equal([formula, nil], [formula, Xlsxrb::ExcelInput.formula_problem(formula) || Xlsxrb::ExcelInput::Scan.new(text, :cell).problem || Xlsxrb::ExcelInput::Neighbors.new(text, :cell).problem])
    end
  end

  test "the time to read a formula grows with its length only" do
    # The time of the processor does not grow with what else the machine does. RBS runtime checks wrap every method,
    # so there is no limit under them.
    limit = defined?(RBS::Test) ? Float::INFINITY : 0.5
    time = lambda do |text|
      started = Process.clock_gettime(Process::CLOCK_PROCESS_CPUTIME_ID)
      Xlsxrb::ExcelInput.__send__(:plain_formula?, text)
      Xlsxrb::ExcelInput::Neighbors.new(text, :cell).problem
      Process.clock_gettime(Process::CLOCK_PROCESS_CPUTIME_ID) - started
    end
    ["(", "F(", "F(A1,", "(A1+", "F(,", "A1:", "-", "a ", "1,", "{1,", "{", "{\"", "\"", "[[", "'", "@", "$A", "'a'!", "T[["].each do |part|
      [250, 8000].each { |size| assert_operator(Array.new(3) { time[part * (size / part.size)] }.min, :<, limit, "#{part.inspect} #{size}") }
    end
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

  test "a sparkline draws the cells of one row or one column" do
    lines = ["", "#REF!", "S!A1:E1", "=S!A1:E1", " S!A1 ", "S!$B$1:$B$9", "S!b2:a2", "S!2:2", "S!$A:$A", "S!A1:A1048576", "S!A1:XFD1", "S!B2:A2", "'My Sheet'!A1:B1", "'It''s'!A1", "S:T!A1:B1", "sales", "S!sales", "売上", "a.b", "XFE1", "S!A1"]
    others = ["S!A1:B5", "S!A:B", "S!1:2", "S!A1:B", "S!A0:B0", "S!A1:A1048577", "S!XFE1:XFE2", "S!XFD1:XFE1", "S!A1:ZZZZ9", "S!A2:B2,S!A3:B3", "(S!A1)", "OFFSET(S!A2,0,0)", "[1]S!A1", "T[a]", '"x"', "S!#REF!", "{1,2}", "TRUE", "false",
              "S!A1+S!B1", "S!A1:B1:C1", "My Sheet!A1:B1", "''!A1:B1", "5", "abc def"]
    assert_equal([], lines.reject { |formula| Xlsxrb::ExcelInput.data_line?(formula) })
    assert_equal([], others.select { |formula| Xlsxrb::ExcelInput.data_line?(formula) })

    assert_refused('The sparkline on C1 has the formula "S!A1:B2", which is not the cells of one row or one column, such as "Sheet1!A1:E1"') do |s, _w|
      s.sparkline_group(sparklines: [{ sqref: "C1", formula: "S!A1:B2" }, Xlsxrb::Elements::Sparkline.new(sqref: "C2:C3", formula: "S!A1:B1"), { sqref: "C2 C3", formula: "S!A1:B1" }])
    end
    message = rejection { Xlsxrb::ExcelInput.check_sparklines([{ sqref: "C2 C3", formula: "S!A1:B1" }, { sqref: "zz", formula: "S!A1:B1" }]) }
    assert_equal("The sparkline on \"zz\" is not on a cell#{ENDING}", message)
    assert_refused("A sparkline_group has no sparklines") { |s, _w| s.sparkline_group(sparklines: []) }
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

  # Runs the block for the sheet "S" in a build and in a stream and asserts that both raise
  # +messages+ and nothing else, in the calls or at the end, and that neither raises without strict_excel_mode.
  # +told+ is what the errors of the workbook say, which holds what the last call for a setting gave.
  def assert_refused(*messages, told: messages, &block)
    both = [->(**options, &sheet) { Xlsxrb.build(**options, &sheet) }, ->(**options, &sheet) { Xlsxrb.write(StringIO.new, **options, &sheet) }]
    both.each do |run|
      refusals = []
      ending = rejection { run.call { |w| w.sheet("S") { |s| block.call(Recorder.new(s, refusals), Recorder.new(w, refusals)) } } }
      assert_equal(messages.map { |message| "#{message}#{ENDING}" }, [*refusals, *ending])
      lenient = []
      run.call(strict_excel_mode: false) { |w| w.sheet("S") { |s| block.call(Recorder.new(s, lenient), Recorder.new(w, lenient)) } }
      assert_equal([], lenient)
    end
    assert_told(told, &block)
  end

  # Asserts that the errors of a workbook that is built without the checks, and the ones of its file, are
  # +messages+, and that the file is written again.
  def assert_told(messages, &block)
    workbook = Xlsxrb.build(strict_excel_mode: false) { |w| w.sheet("S") { |s| block.call(s, w) } }
    read = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))
    { "built" => workbook, "read" => read }.each { |name, held| assert_equal(messages.sort, held.errors.map(&:message).sort, name) }
    assert_nothing_raised { Xlsxrb.write(read) }
  end

  test "a build and a stream raise for a formula that Excel does not read" do
    formula = Xlsxrb.method(:formula)
    assert_refused('The formula "SUM(1;2)" has a semicolon, where a file has a comma between arguments') { |s, _w| s.row([formula.call("SUM(1;2)")]) }
    assert_refused('The formula "A1)+(B1" has a ")" that nothing opens') { |s, _w| s.row([formula.call("A1)+(B1")]) }
    assert_refused('The formula "1+" ends with "+"') { |s, _w| s.row([formula.call("1+")], cell_styles: [{ bold: true }]) }
    assert_refused('The formula "SUM(1)" is an array formula without ref:') { |s, _w| s.row([formula.call("SUM(1)", type: :array)]) }
    assert_refused { |s, _w| s.row([formula.call("SUM(1)", type: :array, ref: "A1"), formula.call("SUM(1)")]) }
    [nil, { bold: true }].each do |style|
      assert_refused('The formula "A2" is an array formula whose ref: B1:B2 does not start at its cell B2', 'The formula "A2" is a shared formula whose ref: C1:D1 does not include its cell D2',
                     'The formula "A3" is a shared formula with the shared_index: 2 of one before it',
                     # A workbook is written with such shared formulas as the ones of their cells alone.
                     told: ['The formula "A2" is an array formula whose ref: B1:B2 does not start at its cell B2']) do |s, _w|
        s.row([1, formula.call("A1", type: :shared, ref: "B1:C2", shared_index: 2)], cell_styles: [style] * 2)
        s.row([1, formula.call("A2", type: :array, ref: "B1:B2")], cell_styles: [style] * 2)
        # The row that is refused leaves its first shared formula to the next one.
        [[formula.call("A2", type: :shared, ref: "C1:D1", shared_index: 0)], []].each do |last|
          s.row([1, 2, formula.call("A2", type: :shared, ref: "B1:D2", shared_index: 1), *last], cell_styles: [style] * 4)
        end
        s.row([formula.call("A3", type: :shared, ref: "A3", shared_index: 2)], cell_styles: [style])
      end
    end
    assert_refused('The formula "" is a shared formula without ref:, and no cell before it gives one') do |s, _w|
      s.row([1, formula.call("A1", type: :shared, ref: "B1:B2", shared_index: 0)])
      [[formula.call("", type: :shared, shared_index: 1)], [2, formula.call("A1", type: :shared, shared_index: 1)], []].each do |cells|
        s.row([1, formula.call("", type: :shared, shared_index: 0), *cells])
      end
    end
    assert_refused('The formula "1+" of a conditional format ends with "+"') { |s, _w| s.conditional_format("A1", type: :expression, formulas: ["1+"], bold: true) }
    assert_refused('The formula "foo bar" of a data validation has a space between two values, which Excel does not take here') do |s, _w|
      s.data_validation("A1", type: :custom, formula1: "foo bar")
      s.data_validation("A1", type: :list, list: ["a b;", "c" * 1000])
      s.data_validation("A1", type: :custom, formula1: "A1>1")
    end
    assert_refused('The formula "A1+B1" of a sparkline names a cell without its sheet', 'The formula "S!$A$" of a sparkline has a "$" without a reference') do |s, _w|
      ["A1+B1", "S!$A$", "S!A1:B1"].each { |line| s.sparkline_group(sparklines: [{ sqref: "C3", formula: "S!A1:B1" }, { sqref: "C1", formula: line }]) }
    end
    assert_refused('The formula "$A$1:$B$2" of the defined name nm names a cell without its sheet') { |_s, w| w.defined_name("nm", "A1:B2") && w.defined_name("ok", "A1:B2", sheet: "S") }
  end

  test "a build and a stream raise for the second formula of a data validation" do
    assert_refused('The formula "2+" of a data validation ends with "+"') { |s, _w| s.data_validation("A1", type: :whole, operator: :between, formula1: "1", formula2: "2+") }
  end

  test "an error holds the start of a long text" do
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
    # A loaded sheet can hold a sparkline whose cells have no sheet.
    group = Xlsxrb::Elements::SparklineGroup.new(sparklines: [Xlsxrb::Elements::Sparkline.new(formula: "A1", sqref: "C1")])
    assert_equal(['The formula "A1" of a sparkline names a cell without its sheet'], Xlsxrb::ExcelInput.problems { Xlsxrb::ExcelInput.check_sparklines(group.sparklines) })
  end

  test "a build and a stream raise for a text that is too long for Excel, counted as Excel does" do
    assert_refused("The odd_header of a sheet has 256 characters, more than 255") { |s, _w| s.header_footer(odd_header: "\u{1F600}" * 128, odd_footer: "a" * 255) }
    assert_refused("The even_footer of a sheet has 256 characters, more than 255") { |s, _w| s.header_footer = { even_footer: "a" * 256, different_odd_even: true } }
    assert_refused("The tooltip of the link on A1 has 256 characters, more than 255") do |s, _w|
      s.hyperlink("A1", "https://example.com/", tooltip: "a" * 256)
      s.hyperlink("A2", "https://example.com/", tooltip: "a" * 255)
    end
    assert_refused("The tooltip of the link on A1 has 256 characters, more than 255") do |s, _w|
      s.hyperlink("A1", Xlsxrb::Elements::Hyperlink.new(url: "https://example.com/", tooltip: "a" * 256))
    end
    assert_refused("The prompt_title of a data validation has 256 characters, more than 255", "The error of a data validation has 256 characters, more than 255") do |s, _w|
      rule = { type: :whole, operator: :greater_than, formula1: "1", prompt: "#{"a" * 250}#{"\n" * 5}" }
      s.data_validation("A1:A3 B1", **rule, prompt_title: "a" * 256)
      s.data_validation("A1:A3 B1", **rule, error: "a" * 256)
    end
    assert_refused("The prompt of a data validation has 256 characters, more than 255", "The error_title of a data validation has 256 characters, more than 255") do |s, _w|
      rule = { type: :whole, operator: :greater_than, formula1: "1", prompt_title: "a" * 255, error: "a" * 255 }
      s.data_validation("A1", **rule, prompt: "a" * 256)
      s.data_validation("A1", **rule, error_title: "a" * 256)
    end
    assert_refused("The comment on A1 has 32768 characters, more than 32767", "The threaded comment on B1 has 32768 characters, more than 32767") do |s, _w|
      s.comment("A1", "a" * 32_768)
      s.comment("A2", Xlsxrb.rich_text("a" * 32_767))
      s.threaded_comment("B1", "a" * 32_768)
    end
    assert_refused("The font name #{("a" * 32).inspect} has 32 characters, more than 31") { |_s, w| w.style(:x, font_name: "a" * 32) || w.style(:y, font_name: "a" * 31) }
  end

  test "a build and a stream raise for a number format and a second comment" do
    assert_refused('The number format "0 kg" has "g" next to digits and not in quotes', 'The number format "yen 0" has a "n" that is not in quotes') do |_s, w|
      w.style(:a, number_format: "0 kg")
      w.cell_style("b", number_format: "yen 0")
      w.style(:c, number_format: '0 "kg"')
    end
    assert_refused("A second comment on A1 is not possible") do |s, _w|
      s.comment("A1", "a")
      s.comment("A1", "b")
      s.threaded_comment("A2", "c")
    end
  end

  test "a build and a stream raise for a rule, a pane, and a sheet name that Excel does not read" do
    assert_refused("The conditional format on A1:B2 has no type:", "The conditional format on A1 is of type :cell_is and has no operator:") do |s, _w|
      s.conditional_format("A1:B2", bold: true)
      s.conditional_format("A1", type: :cell_is, formulas: ["1"])
      s.conditional_format("B1", type: :cell_is, operator: :equal, formulas: ["1"])
      s.conditional_format("A1", type: :expression, formulas: ["A1>1"])
    end
    # The cell at the top left of the part that moves follows from the pane.
    rows = "A freeze_pane of 1048576 rows leaves no row of the sheet"
    columns = ->(count) { "A freeze_pane of #{count} columns leaves no column of the sheet" }
    cell = ->(ref) { "Invalid freeze_pane top_left_cell cell reference: #{ref.inspect}" }
    assert_refused(rows, told: [rows, columns.call(16_384), cell.call("XFE1048577")]) { |s, _w| s.freeze_pane(row: 1_048_576, column: 16_384) }
    assert_refused(rows, told: [rows, cell.call("XFD1048577")]) { |s, _w| s.freeze_pane = { row: 1_048_576, column: 16_383 } }
    assert_refused(columns.call(16_384), told: [columns.call(16_384), cell.call("XFE1048576")]) { |s, _w| s.freeze_pane = { row: 1_048_575, column: 16_384 } }
    assert_refused(columns.call(16_385), told: [columns.call(16_385), cell.call("XFF1")]) { |s, _w| s.freeze_pane(column: 16_385) }
    assert_refused('The sheet name "" is empty', told: ['worksheet name must be a non-empty String (got "")']) { |_s, w| w.sheet("") }
  end

  test "a build and a stream raise for a workbook that a formula names by a number" do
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

  test "a build and a stream raise for a setting over the largest number of Excel" do
    assert_refused("The tab_ratio 1001 is more than 1000", told: []) do |_s, w|
      w.tab_ratio = 1001
      w.tab_ratio = 1000
      w.tab_ratio = nil
    end
    assert_refused("copies: 32768 of a page setup is more than 32767") { |s, _w| s.page_setup(copies: 32_768, fit_to_height: 32_767, first_page_number: 40_000) }
    assert_refused("fit_to_width: 32768 of a page setup is more than 32767") { |s, _w| s.page_setup(copies: 32_767, fit_to_width: 32_768) }
    assert_refused { |s, _w| s.page_setup(copies: nil, scale: 50) }
    assert_refused("fit_to_height: 32768 of a page setup is more than 32767") { |s, _w| s.page_setup = { copies: 32_767, fit_to_height: 32_768 } }
    assert_refused("A sheet with 1025 row breaks has more than 1024", "A sheet with 1025 column breaks has more than 1024") do |s, _w|
      1025.times { |index| s.row_break(index + 1) }
      1025.times { |index| s.column_break(index + 1) }
    end
    assert_refused("The code_name of a sheet has 32 characters, more than 31", told: []) do |s, _w|
      s.code_name = "\u{1F600}" * 16
      s.code_name = "a" * 31
      s.code_name = nil
    end
  end

  test "a build and a stream raise for a code name that is too long in the properties of a sheet and of a workbook" do
    long = "a" * 32
    properties = Xlsxrb::Elements::SheetProperties.new(code_name: long)
    %i[build write].each do |way|
      sheet_messages = []
      workbook_messages = []
      kept = []
      Xlsxrb.public_send(way) do |w|
        w.workbook_properties(code_name: "b" * 31)
        workbook_messages << rejection { w.workbook_properties(code_name: long) } << rejection { w.workbook_properties = { code_name: long } }
        kept << w.code_name
        w.sheet("S") do |s|
          s.sheet_properties(code_name: "a" * 31)
          sheet_messages << rejection { s.sheet_properties(code_name: long) } << rejection { s.sheet_properties = { code_name: long } } << rejection { s.sheet_properties = properties }
          kept << s.code_name
        end
      end
      assert_equal(["The code_name of a sheet has 32 characters, more than 31#{ENDING}"] * 3, sheet_messages)
      assert_equal(["The code_name of a workbook has 32 characters, more than 31#{ENDING}"] * 2, workbook_messages)
      assert_equal(["b" * 31, "a" * 31], kept)
    end
    file = StringIO.new
    Xlsxrb.write(file, strict_excel_mode: false) do |w|
      w.workbook_properties(code_name: long)
      w.sheet("S") { |s| s.sheet_properties(code_name: long) }
    end
    assert_equal([long, long], Xlsxrb.load(file.tap(&:rewind)).then { |workbook| [workbook.code_name, workbook.sheet(0).code_name] })
  end

  test "a build and a stream raise for the code name of a workbook that is too long" do
    %i[build write].each do |way|
      names = []
      Xlsxrb.public_send(way) do |w|
        w.code_name = "a" * 31
        names << rejection { w.code_name = "a" * 32 } << w.code_name
        w.sheet("S")
      end
      assert_equal(["The code_name of a workbook has 32 characters, more than 31#{ENDING}", "a" * 31], names)
    end
  end

  test "a build and a stream raise for the name of a protected range" do
    assert_refused('The protected range "" has an empty name', 'The protected range "a b!" has a name with "!"', 'The protected range "1a" has a name with "1"',
                   "The protected range #{("a" * 60).inspect}... has 256 characters, more than 255", 'The protected range "OK" has the name of another one') do |s, _w|
      ["", "a b!", "1a", "a" * 256, "ok", "OK"].each { |name| s.protected_range(name, "A1") }
    end
    check = ->(name) { Xlsxrb::ExcelInput.problems { Xlsxrb::ExcelInput.check_protected_range(name, Set.new) } }
    assert_equal(1, Xlsxrb::ExcelInput.problems { Xlsxrb::ExcelInput.check_protected_range("", Set[""]) }.size)
    assert_equal([], check.call("\u{65E5}\u{672C}".encode(Encoding::Shift_JIS)))
    ["a b", " a", "a ", "A1", "R1C1", "a.b", "a?b", "a\\b", "\\a", "_a", "true", "RC", "\u{65E5}\u{672C}", "a\u{1F600}b", "a1", "a" * 255].each { |name| assert_equal([], check.call(name), name) }
    "!-/:(),&'\"+#@$%=;[]~<>^{|}`*".each_char { |char| assert_equal(["The protected range #{"a#{char}b".inspect} has a name with #{char.inspect}"], check.call("a#{char}b")) }
    %w[.a ?a 0a 9a].each { |name| assert_equal(["The protected range #{name.inspect} has a name with #{name[0].inspect}"], check.call(name)) }
  end

  test "a build and a stream raise for totals cells that do not hold what the columns of a table give" do
    formula = ->(text) { Xlsxrb.formula(text) }
    table = lambda do |column, cell, **options|
      lambda do |s, _w|
        s << %w[Name Price] << ["a", 1] << ["b", 2] << [nil, cell]
        s.table("A1:B4", columns: ["Name", { name: "Price", **column }], totals_row_count: 1, **options)
      end
    end
    sum = { totals_row_function: :sum }
    label = { totals_row_label: "Total" }
    custom = { totals_row_formula: "SUM(B2:B3)*2" }
    [
      [{}, nil], [{}, "x"], [{}, Xlsxrb.rich_text("x")], [sum, formula.call("SUBTOTAL(109,B2:B3)")], [sum, formula.call("=subtotal(109,b2:b3)")],
      [sum, formula.call("SUBTOTAL(109,Table1[Price])")], [{ totals_row_function: :average }, formula.call("SUBTOTAL(101,B2:B3)")], [sum, 3], [sum, "x"], [sum, false], [label, "Total"], [{ **sum, **label }, "Total"],
      [custom, formula.call("SUM(B2:B3)*2")], [custom, formula.call("1+1")], [{ totals_row_function: :none }, "x"]
    ].each { |column, cell| assert_refused(&table.call(column, cell)) }
    neither = 'no totals_row_function:, totals_row_formula:, or totals_row_label: for the column "Price"'
    of_sum = 'totals_row_function: :sum for the column "Price", whose formula is SUBTOTAL(109,B2:B3)'
    {
      [{}, 3] => [neither, "3 (Integer)"], [{}, true] => [neither, "true (TrueClass)"], [{ totals_row_function: :none }, 3] => [neither, "3 (Integer)"],
      [label, "total"] => ['totals_row_label: "Total" for the column "Price"', '"total"'], [{ totals_row_label: "6" }, 6] => ['totals_row_label: "6" for the column "Price"', "6 (Integer)"],
      [custom, 3] => ['totals_row_formula: for the column "Price"', "3 (Integer)"]
    }.each { |(column, cell), (gives, held)| assert_refused("The table on A1:B4 has #{gives}, but the totals cell B4 holds #{held}", &table.call(column, cell)) }
    ["SUM(B2:B3)", "SUBTOTAL(9,B2:B3)", "SUBTOTAL(109,$B$2:$B$3)", "SUBTOTAL(109, B2:B3)", "SUBTOTAL(109,S!B2:B3)", "SUBTOTAL(109,B2:B2)", "SUBTOTAL(109,B2:B3)+1"].each do |text|
      assert_refused("The table on A1:B4 has #{of_sum}, but the totals cell B4 holds #{text} (Xlsxrb::Elements::Formula)", &table.call(sum, formula.call(text)))
    end
    assert_refused('The table on A1:B4 has totals_row_formula: for the column "Price", but the totals cell B4 is empty', &table.call(custom, nil))
    { sum => of_sum, label => 'totals_row_label: "Total" for the column "Price"' }.each do |column, gives|
      message = "The table on A1:B4 has #{gives}, but the totals cell B4 is empty, and Excel shows no total"
      define = ->(w) { w.sheet("S") { |s| table.call(column, nil).call(s, w) } }
      assert_equal([message] * 2, %i[build write].map { |way| rejection { Xlsxrb.public_send(way, &define) } })
    end
  end

  test "a build and a stream raise for a table with more than one header row or totals row" do
    table = ->(s, **options) { [%w[a b], [nil, nil], [nil, nil], [nil, nil]].each { |row| s.row(row) } && s.table("A1:B4", columns: %w[a b], **options) }
    assert_refused("The table on A1:B4 has header_row_count: 2, more than 1") { |s, _w| table.call(s, header_row_count: 2) }
    assert_refused("The table on A1:B4 has totals_row_count: 2, more than 1") { |s, _w| table.call(s, totals_row_count: 2) }
    assert_refused { |s, _w| table.call(s, header_row_count: 1, totals_row_count: 1) }
  end

  test "a stream checks the totals row that was given, not what the caller has put into its Array since" do
    message = rejection do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("S") do |s|
          row = ["N"]
          s << row
          20.times { |index| s << row.replace([index]) }
          s << row.replace(["Total"])
          row.clear
          s.table("A1:A22", columns: [{ name: "N", totals_row_label: "Total" }], totals_row_count: 1)
        end
      end
    end
    assert_nil(message)
  end

  test "a stream checks the totals row of a table given before its rows, and the last row for one given after them" do
    write = lambda do |given_first|
      rejection do
        Xlsxrb.write(StringIO.new) do |w|
          w.sheet("S") do |s|
            table = -> { s.table("A1:A41", columns: ["N"], totals_row_count: 1) }
            table.call if given_first
            s << ["N"]
            40.times { |index| s << [index] }
            s << ["below"] if given_first
            table.call unless given_first
          end
        end
      end
    end
    [true, false].each { |given_first| assert_include(write.call(given_first), 'for the column "N", but the totals cell A41 holds 39 (Integer)') }
  end

  test "a build and a stream raise for a table that does not fit its cells" do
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
    assert_refused("The table on A1:B2 has no row for data") { |s, _w| (s << %w[Name Price] << %w[a b]) && table.call(s, totals_row_count: 1) }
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
    message = /The table on A21:B22 has a column "Name", but its header cell A21 holds "x"/
    before = ->(w) { w.sheet("S") { |s| s.table("A21:B22", columns: %w[Name Price]) || wrong.call(s) } }
    after = ->(w) { w.sheet("S") { |s| wrong.call(s) || s.table("A21:B22", columns: %w[Name Price]) } }
    [-> { Xlsxrb.build(&before) }, -> { Xlsxrb.build(&after) }, -> { Xlsxrb.write(StringIO.new, &before) }].each { |run| assert_match(message, rejection(&run)) }
    assert_nil(rejection { Xlsxrb.write(StringIO.new, &after) })
  end

  # Returns the problems that the parts of a chart have.
  def chart_problems(**options)
    chart = { type: :line, series: [{ values: "S!$A$1:$A$2" }], **options }
    Xlsxrb::ExcelInput.problems { Xlsxrb::ExcelInput.check_chart(chart) }
  end

  test "check_chart finds the numbers of a chart that Excel does not open" do
    ranges = {
      [{}, "chart"] => { gap_width: 0..500, gap_depth: 0..500, overlap: -100..100, first_slice_angle: 0..360, hole_size: 0..90, bubble_scale: 0..300, style: 1..48 },
      [{ part: :view_3d }, "chart view_3d"] => { rotation_x: -90..90, rotation_y: 0..360, height_percent: 5..500, depth_percent: 20..2000, perspective: 0..120 },
      [{ part: :value_axis }, "chart value_axis"] => { log_base: 2..1000, major_unit: 0.., minor_unit: 0.. },
      [{ part: :category_axis }, "chart category_axis"] => { log_base: 2..1000, label_offset: 0..1000, tick_label_skip: 1.., tick_mark_skip: 1.. },
      [{ part: :series_axis }, "chart series_axis"] => { tick_label_skip: 1.., tick_mark_skip: 1.. }
    }
    ranges.each do |(place, context), keys|
      keys.each do |key, range|
        given = ->(number) { place[:part] ? { place[:part] => { key => number } } : { key => number } }
        good = [range.begin, range.end || 1_000_000]
        good.each { |number| assert_equal([], chart_problems(**given.call(number)), "#{key} #{number}") }
        assert_equal(["#{context} #{key}: #{range.end + 1} is not in #{range}"], chart_problems(**given.call(range.end + 1))) if range.end
      end
    end
    { gap_width: "x", overlap: 1.5, style: true, hole_size: -1 }.each { |key, value| assert_equal([], chart_problems(key => value), key.to_s) }
    assert_equal(["chart overlap: -101 is not in -100..100"], chart_problems(overlap: -101))
    assert_equal(["chart style: 0 is not in 1..48"], chart_problems(style: 0))
    assert_equal(["chart value_axis major_unit: -0.5 is less than 0"], chart_problems(value_axis: { major_unit: -0.5 }))
    assert_equal(["chart category_axis tick_label_skip: 0 is less than 1"], chart_problems(category_axis: { tick_label_skip: 0 }))
    assert_equal(["chart category_axis major_unit: -1 is less than 0"], chart_problems(category_axis: { type: :date, major_unit: -1 }))
    points = [{ values: "S!$A$1:$A$3", type: :scatter }]
    assert_equal(["chart category_axis minor_unit: -1 is less than 0"], chart_problems(series: points, category_axis: { minor_unit: -1 }))
    assert_equal(["chart value_axis log_base: 1 is not in 2..1000"], chart_problems(series: points, value_axis: { log_base: 1 }))
    assert_equal([], chart_problems(category_axis: { major_unit: -1 }))
    assert_equal([], chart_problems(category_axis: { type: :category, major_unit: -1 }))
  end

  test "check_chart looks into the series of a chart" do
    problems = ->(part) { chart_problems(series: [{ values: "S!$A$1", **part }]) }
    marker = ->(size) { { marker: { symbol: :circle, size: size } } }
    [marker.call(2), marker.call(72), { data_points: [{ index: 0, **marker.call(72) }] }, { trendlines: [{ type: :polynomial, order: 2 }, { type: :polynomial, order: 6 }] },
     { trendlines: [{ type: :moving_average, period: 2 }, { type: :moving_average, period: 255 }] }].each { |part| assert_equal([], problems.call(part)) }
    {
      marker.call(1) => "series marker size: 1 is not in 2..72", marker.call(73) => "series marker size: 73 is not in 2..72",
      { data_points: [{ index: 0, **marker.call(73) }] } => "series data_points marker size: 73 is not in 2..72",
      { trendlines: [{ type: :linear, order: 7 }] } => "series trendlines order: 7 is not in 2..6", { trendlines: [{ type: :linear, period: 256 }] } => "series trendlines period: 256 is not in 2..255",
      { data_points: [{}] } => "series data_points has an entry without index:", { data_labels: { labels: [{ show_value: true }] } } => "series data_labels labels has an entry without index:"
    }.each { |part, problem| assert_equal(["chart #{problem}"], problems.call(part)) }
    units = ->(**given) { chart_problems(value_axis: { display_units: given }) }
    assert_equal([[], [], ["chart value_axis display_units has built_in_unit: and custom_unit:, which are two units"]], [units.call(built_in_unit: :thousands), units.call(custom_unit: 5), units.call(built_in_unit: :thousands, custom_unit: 5)])
    assert_equal(["chart legend entries has an entry without index:"], chart_problems(legend: { entries: [{ delete: true }] }))
    assert_equal(["chart pivot_formats marker size: 73 is not in 2..72"], chart_problems(pivot_formats: [{ index: 0, marker: { size: 73 } }]))
    assert_equal([], chart_problems(pivot_formats: [{ marker: { size: 72 } }]))
  end

  test "check_chart knows the sizes of the fonts" do
    [1, 4000, 10.5].each { |size| assert_equal([], chart_problems(legend: { font: { size: size } })) }
    { 0.5 => 0.5, 4001 => 4001 }.each { |size, shown| assert_equal(["chart legend font size: #{shown} is not in 1..4000"], chart_problems(legend: { font: { size: size } })) }
    [1, 409].each { |size| assert_equal([], chart_problems(title: { text: "T", font: { size: size } })) }
  end

  test "check_chart knows what an axis with a logarithmic scale needs" do
    [{ log_base: 10, min: 1, max: 0.5 }, { log_base: nil, min: 0 }, { min: 0, max: -1 }, { log_base: 10, min: "x" }].each { |axis| assert_equal([], chart_problems(value_axis: axis)) }
    { min: 0, max: -1 }.each do |key, number|
      problem = "#{key}: #{number} is not more than 0, which an axis with log_base: needs"
      assert_equal(["chart value_axis #{problem}"], chart_problems(value_axis: { log_base: 10, key => number }))
      assert_equal(["chart category_axis #{problem}"], chart_problems(category_axis: { log_base: 10, key => number }))
    end
  end

  test "check_chart finds the series with the order of another one" do
    series = { values: "S!$A$1" }
    problem = ->(order) { ["The order #{order} of a chart series is the one of another series, where a series without order: has its index"] }
    assert_equal(problem.call(1), chart_problems(series: [{ **series, order: 1 }, series]))
    assert_equal(problem.call(5), chart_problems(series: [{ **series, order: 5 }, series, { **series, order: 5 }, { **series, type: :area, order: 5 }]))
    [[series, series], [{ **series, order: 1 }, { **series, order: 0 }], [{ **series, order: 5 }, series], []].each { |list| assert_equal([], chart_problems(series: list)) }
  end

  test "check_chart knows the types that have band formats" do
    bands = { band_formats: [{ index: 0 }] }
    %i[surface surface3d].each { |type| assert_equal([], chart_problems(type: type, **bands)) }
    assert_equal(["chart band_formats has an entry without index:"], chart_problems(type: :surface, band_formats: [{}]))
    assert_equal(["band_formats: of a chart is given for a series of type :line"], chart_problems(type: :line, **bands))
    assert_equal(["band_formats: of a chart is given for a series of type :bar"], chart_problems(type: :combo, series: [], band_formats: []))
    assert_equal([], chart_problems(type: :surface, series: [], **bands))
    assert_equal([], chart_problems(type: :line, band_formats: nil))
    mixed = [{ values: "S!$A$1" }, { values: "S!$A$1", type: :area }]
    assert_equal(["band_formats: of a chart is given for a series of type :area"], chart_problems(type: :surface, series: mixed, **bands))
    [{}, { series: [{}] }].each { |chart| assert_nothing_raised { Xlsxrb::ExcelInput.check_chart(chart) } }
  end

  test "check_chart knows where a chart of a type has its data labels" do
    around = %i[bottom center left right top]
    slices = %i[best_fit center in_end out_end]
    bars = %i[center in_base in_end out_end]
    places = { column: bars, bar: bars, line: around, scatter: around, bubble: around, stock: around, pie: slices, pie3d: slices, of_pie: slices,
               area: [], area3d: [], line3d: [], bar3d: [], doughnut: [], radar: [], surface: [] }
    all = Xlsxrb::Elements::Enums.symbols_for(:chart_data_label_position)
    message = lambda do |position, type, has|
      ["The position #{position.inspect} of a data label is none of a chart of type #{type.inspect}, which has #{has.empty? ? "none" : has.map(&:inspect).join(", ")}"]
    end
    places.each do |type, has|
      shown = type == :column ? :bar : type
      all.each do |position|
        expected = has.include?(position) ? [] : message.call(position, shown, has)
        assert_equal(expected, chart_problems(type: type, data_labels: { position: position }))
      end
    end
    %i[stacked percent_stacked].each do |grouping|
      assert_equal(message.call(:out_end, :bar, bars - [:out_end]), chart_problems(type: :bar, grouping: grouping, data_labels: { position: :out_end }))
      assert_equal([], chart_problems(type: :line, grouping: grouping, data_labels: { position: :top }))
    end
    assert_equal([], chart_problems(type: :bar, grouping: :clustered, data_labels: { position: :out_end }))
    out_end = { data_labels: { position: :out_end }, series: [{ values: "S!$A$1", grouping: :clustered }] }
    assert_equal([], chart_problems(type: :bar, grouping: :stacked, **out_end))
    values = { values: "S!$A$1" }
    own = { **values, data_labels: { labels: [{ index: 0, position: :top }] } }
    assert_equal(message.call(:top, :pie, slices), chart_problems(type: :pie, series: [own]))
    assert_equal([], chart_problems(type: :column, data_labels: { position: :out_end }, series: [values, { **own, type: :line }]))
    assert_equal([], chart_problems(type: :column, series: [{ **values, data_labels: { show_value: true } }]))
  end

  test "a chart is checked where it is given, and not without strict_excel_mode" do
    chart = ->(s) { s.chart(type: :column, gap_width: 501, series: [{ values: "S!$A$1:$A$2" }]) }
    assert_refused("chart gap_width: 501 is not in 0..500") { |s, _w| chart.call(s) }
    assert_refused { |s, _w| s.chart(type: :column, gap_width: 500, series: [{ values: "S!$A$1:$A$2" }]) }
  end

  test "check_pivot_table finds the fields, names, and items that Excel does not take" do
    problems = lambda do |source = "S!A1:C4", **options|
      entry = Xlsxrb::DslHelpers.normalize_pivot_table_options(source, row_fields: [0], data_fields: [{ field: 2 }], **options)
      Xlsxrb::ExcelInput.problems { Xlsxrb::ExcelInput.check_pivot_table(entry) }
    end
    unknown = ->(field, count = 3) { ["The field #{field} of a pivot table is none of its source, which has #{count}, counted from 0"] }
    twice = ->(field) { ["The field #{field} of a pivot table is given twice in row_fields: and column_fields:"] }
    items = ->(problem) { ["The items of the field 1 of a pivot table have #{problem}"] }
    {
      { row_fields: [3] } => unknown.call(3), { column_fields: [-1] } => unknown.call(-1), { data_fields: [{ field: 3 }] } => unknown.call(3), { data_fields: [{ field: -2 }] } => unknown.call(-2),
      { field_names: %w[a b], data_fields: [{ field: 2 }] } => unknown.call(2, 2), { column_fields: [0] } => twice.call(0), { row_fields: [1, 0, 1] } => twice.call(1),
      { field_names: ["a", "", "b"] } => ["The field 1 of a pivot table has an empty name in field_names:"], { field_names: %w[a b b] } => ['The field name "b" of a pivot table is given twice in field_names:'],
      { row_fields: [0, -2], column_fields: [-2] } => twice.call(-2), { data_fields: [1, 2, { field: 2 }] } => ['The data field "Sum of Field3" of a pivot table has the name of another one'],
      { items: { 1 => %w[a b B] } } => items.call('"b" twice'), { items: { 1 => ["b", Class.new(String).new("B")] } } => items.call('"b" twice'), { items: { 1 => [1, 1.0] } } => items.call("1 twice"), { items: { 1 => [nil, "x", nil] } } => items.call("nil twice"),
      { items: { 1 => ["\u00C4", "\u00E4".encode("UTF-16LE")] } } => items.call("\"\u00C4\" twice"), { items: { 1 => ["a" * 256, "b"] } } => items.call("a text of 256 characters, more than 255"),
      { items: { 0 => [1], 1 => ["x", "a" * 256] } } => items.call("a text of 256 characters, more than 255"),
      { first_header_row: 2 } => ["first_header_row: 2 of a pivot table is after first_data_row: 1"], { first_data_row: 0 } => ["first_header_row: 1 of a pivot table is after first_data_row: 0"]
    }.each { |options, expected| assert_equal(expected, problems.call(**options), options.inspect) }
    [
      {}, { row_fields: [0, 1], column_fields: [2] }, { row_fields: [], data_fields: [] }, { column_fields: [-2] }, { data_fields: [1, 2] }, { data_fields: [{ field: 0 }] },
      { data_fields: [{ field: 2, name: "x" }, { field: 1, name: "X" }] }, { items: { 1 => [1, 1.5, "1", true, "TRUE", nil, false], 0 => nil } }, { items: { 1 => %W[\u00DF ss] } }, { items: { 1 => ["a" * 255, "\u{1F600}" * 127] } },
      { first_header_row: 3, first_data_row: 3 }, { first_header_row: 0 }, { first_data_row: 20 }
    ].each { |options| assert_equal([], problems.call(**options), options.inspect) }
    assert_equal(items.call("a text of 256 characters, more than 255"), problems.call(items: { 1 => ["\u{1F600}" * 128] }))
    %i[first_header_row first_data_row].each { |key| assert_equal("pivot_table #{key}: takes an Integer in 0..4294967295, got \"x\"", rejection { problems.call(key => "x") }) }
  end

  test "check_pivot_base finds the field and the item that the values of a data field cannot be shown by" do
    problems = lambda do |shown, base = nil, item = nil, **pivot|
      field = { show_data_as: shown, base_field: base, base_item: item }
      Xlsxrb::ExcelInput.problems { Xlsxrb::ExcelInput.check_pivot_base(field, { field_names: %w[a b], items: { 0 => %w[x y] }, **pivot }) }.map { |text| text.delete_prefix("show_data_as: #{shown.inspect} of a pivot table data field ") }
    end
    beyond = ->(field) { ["has base_field: #{field}, but the pivot table has 2 fields"] }
    unknown = ->(item, count = 2) { ["has base_item: #{item}, but items: gives #{count} items for the field #{count.zero? ? 1 : 0}; 1048828 is the previous item, and 1048829 the next one"] }
    %i[difference percent percent_difference].each do |shown|
      assert_equal([["has no base_field:"], beyond.call(2), beyond.call(5), unknown.call(2), unknown.call(1, 0)], [[], [2], [5], [0, 2], [1, 1]].map { |given| problems.call(shown, *given) }, shown)
      [[0], [1], [0, 1], [0, 1_048_828], [0, 1_048_829]].each { |given| assert_equal([], problems.call(shown, *given), [shown, *given].inspect) }
    end
    # A running total is of a field, and takes no item.
    assert_equal([["has no base_field:"], beyond.call(2), [], []], [[], [2], [0], [0, 9]].map { |given| problems.call(:run_total, *given) })
    assert_equal([[], [], []], [problems.call(:percent_of_total), problems.call(nil, 9, 9), problems.call(:percent, 9, field_names: nil)])
  end

  test "check_pivot_names raises for fields without names and for others than the source gives" do
    said = ->(names, header) { rejection { Xlsxrb::ExcelInput.check_pivot_names({ source_ref: "S!A1:B2", field_names: names }, header) } }
    unnamed = "The pivot table of S!A1:B2 has no field_names:, and not every header cell of its source is known and has a text, so Excel shows it empty"
    assert_equal([unnamed, unnamed], [said.call(nil, nil), said.call(nil, %w[a b])])
    assert_equal('The pivot table of S!A1:B2 has the field name "c", but its source gives "b", so Excel shows the field empty', said.call(%w[a c d], %w[a b e]))
    # Excel compares the names without regard to case, and what is not known of the source is not compared.
    [[%w[a b], %w[A b]], [[:a, "b"], %w[a b]], [%w[a b], nil], [%w[a b], %w[a]]].each { |names, header| assert_nil(said.call(names, header), [names, header].inspect) }
  end

  test "check_pivot_table finds the page fields that Excel does not take" do
    names = %w[a b c]
    problems = lambda do |**options|
      entry = Xlsxrb::DslHelpers.normalize_pivot_table_options("S!A1:C4", field_names: names, row_fields: [0], data_fields: [{ field: 2 }], **options)
      Xlsxrb::ExcelInput.problems { Xlsxrb::ExcelInput.check_pivot_table(entry) }
    end
    item = ->(given, count) { ["The page field 1 of a pivot table has item: #{given}, but the field has #{count} items"] }
    room = ->(place, rows) { ["The pivot table at #{place} has #{rows} rows of page fields, which take the rows above it with an empty one between"] }
    listed = [{}, { items: [{ index: 0 }, { index: 1, type: :data }, { type: :default }] }, {}]
    cached = ->(list) { { cache: { fields: names.map { |name| name == "b" ? { name: name, shared_items: list } : { name: name } } } } }
    long = "a" * 256
    relative = { field: 2, show_data_as: :percent, base_field: 0, base_item: 0 }
    base = ["show_data_as: :percent of a pivot table data field has base_item: 0, but items: gives 0 items for the field 0; 1048828 is the previous item, and 1048829 the next one"]
    {
      { page_fields: [0] } => ["The field 0 of a pivot table is given twice in page_fields:, row_fields: and column_fields:"],
      { page_fields: [3] } => ["The field 3 of a pivot table is none of its source, which has 3, counted from 0"],
      { page_fields: [1], column_fields: [0] } => ["The field 0 of a pivot table is given twice in row_fields: and column_fields:"],
      { page_fields: [{ field: 1, item: 0 }] } => item.call(0, 0), { page_fields: [{ field: 1, item: 3 }], items: { 1 => %w[x y] } } => item.call(3, 2), { page_fields: [{ field: 1, item: 2 }], items: { 1 => %w[x y] } } => item.call(2, 2),
      { page_fields: [{ field: 1, item: 2 }], fields: listed } => item.call(2, 2), { page_fields: [{ field: 1, item: 0 }], fields: [{}, {}, {}] } => item.call(0, 0),
      { page_fields: [{ field: 1, item: 1 }], fields: listed, items: { 1 => %w[x] } } => item.call(1, 1), { page_fields: [{ field: 1, item: 0 }], items: { 0 => %w[x] } } => item.call(0, 0),
      { data_fields: [relative] } => base, { data_fields: [relative], fields: [] } => base,
      { page_fields: [1], destination: "A1" } => room.call("A1", 1), { page_fields: [1], destination: "B2:C9" } => room.call("B2:C9", 1),
      { row_fields: [], page_fields: [0, 1], destination: "A3" } => room.call("A3", 2), { row_fields: [], page_fields: [0, 1], page_wrap: 1, destination: "A2" } => room.call("A2", 1),
      { row_fields: [], page_fields: [0, 1], page_over_then_down: true, destination: "A2" } => room.call("A2", 1), { page_fields: [1], row_page_count: 4, column_page_count: 1, destination: "A5" } => room.call("A5", 4),
      { **cached.call(["x", long]), fields: listed } => ["The items of the field 1 of a pivot table have a text of 256 characters, more than 255"],
      { **cached.call(%w[x X]), fields: listed } => ['The items of the field 1 of a pivot table have "x" twice']
    }.each { |options, expected| assert_equal(expected, problems.call(**options), options.inspect) }
    [
      { page_fields: [1] }, { page_fields: [] }, { page_fields: [], destination: "A1" }, { page_fields: [1], destination: "A3" }, { page_fields: [{ field: 1, item: 1 }], items: { 1 => %w[x y] } },
      { page_fields: [{ field: 1, item: 1 }], fields: listed }, { row_fields: [], page_fields: [0, 1], destination: "A4" }, { row_fields: [], page_fields: [0, 1], page_wrap: 2, page_over_then_down: true, destination: "A3" },
      { page_fields: [{ field: 1, item: 1 }], fields: listed, items: { 0 => %w[x] } }, { page_fields: [], row_page_count: 4, column_page_count: 1, destination: "A1" },
      { cache: { fields: names.map { |name| { name: name } } }, fields: listed }, { **cached.call([long]), fields: [{}, {}, {}] }, cached.call([long]), { **cached.call(nil), fields: listed }, { **cached.call(["x", long]), fields: listed, items: { 1 => ["x"] } }
    ].each { |options| assert_equal([], problems.call(**options), options.inspect) }
  end

  test "a pivot table is checked where it is given, and not without strict_excel_mode" do
    assert_refused("The field 5 of a pivot table is none of its source, which has 2, counted from 0") { |s, _w| s.pivot_table("S!A1:B2", field_names: %w[a b], row_fields: [5], data_fields: [1]) }
    assert_refused { |s, _w| s.pivot_table("S!A1:B2", field_names: %w[a b], row_fields: [0], data_fields: [1]) }
  end

  test "the errors of a workbook tell of its charts, also when it is read from a file" do
    cells = { values: "S!$A$1:$A$2" }
    {
      "chart gap_width: 501 is not in 0..500" => { type: :column, gap_width: 501, series: [cells] },
      "chart value_axis log_base: 1.0 is not in 2..1000" => { type: :column, value_axis: { log_base: 1.0 }, series: [cells] },
      "chart value_axis min: 0.0 is not more than 0, which an axis with log_base: needs" => { type: :column, value_axis: { log_base: 10, min: 0.0 }, series: [cells] },
      "chart category_axis label_offset: 1001 is not in 0..1000" => { type: :column, category_axis: { label_offset: 1001 }, series: [cells] },
      "chart value_axis font size: 0.5 is not in 1..4000" => { type: :column, value_axis: { font: { size: 0.5 } }, series: [cells] },
      "chart series marker size: 73 is not in 2..72" => { type: :line, series: [{ **cells, marker: { symbol: :circle, size: 73 } }] },
      "The order 1 of a chart series is the one of another series, where a series without order: has its index" => { type: :column, series: [{ **cells, order: 1 }, cells] },
      "The position :best_fit of a data label is none of a chart of type :bar, which has :center, :in_base, :in_end, :out_end" =>
        { type: :column, series: [{ **cells, data_labels: { show_value: true, position: :best_fit } }] },
      "chart view_3d perspective: 120.5 is not in 0..120" => { type: :column3d, view_3d: { perspective: 120.5 }, series: [cells] }
    }.each { |problem, chart| assert_told([problem]) { |s, _w| s.chart(**chart) } }
    # The labels that a series is without are not the ones of the chart.
    assert_told([]) { |s, _w| s.chart(type: :pie, data_labels: { show_value: true, position: :best_fit }, series: [cells, { **cells, data_labels: false }]) }
    # The fonts of a title are given in the units of the file, and the errors do not warn.
    assert_equal("", capture_warnings { assert_equal([], told_of(charts: [Xlsxrb::Elements::Chart.new(type: :line, title: { text: "T", font: { size: 14 } }, series: [cells])])) })
  end

  # Returns the errors of a workbook of value objects whose sheet has the parts.
  def told_of(**parts)
    Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S", **parts)]).errors.map(&:message)
  end

  test "the errors of a workbook tell of its pivot tables, also when it is read from a file" do
    names = %w[Region Qty Price]
    pivot = { row_fields: ["Region"], data_fields: ["Qty"] }
    {
      { row_fields: [5] } => "The field 5 of a pivot table is none of its source, which has 3, counted from 0",
      { column_fields: ["Region"] } => "The field 0 of a pivot table is given twice in row_fields: and column_fields:",
      { data_fields: [{ field: 1, name: "a" }, { field: 2, name: "a" }] } => 'The data field "a" of a pivot table has the name of another one',
      { data_fields: [{ field: 1, show_data_as: :run_total }] } => "show_data_as: :run_total of a pivot table data field has no base_field:",
      { data_fields: [{ field: 1, show_data_as: :percent, base_field: 3 }] } => "show_data_as: :percent of a pivot table data field has base_field: 3, but the pivot table has 3 fields",
      { data_fields: [{ field: 1, show_data_as: :percent, base_field: 0, base_item: 2 }], items: { 0 => %w[x y] } } =>
        "show_data_as: :percent of a pivot table data field has base_item: 2, but items: gives 2 items for the field 0; 1048828 is the previous item, and 1048829 the next one",
      { first_header_row: 2, first_data_row: 1 } => "first_header_row: 2 of a pivot table is after first_data_row: 1"
    }.each { |options, problem| assert_told([problem]) { |s, _w| s.pivot_table("S!A1:C3", field_names: names, **pivot, **options) } }
    ok = { data_fields: [{ field: 1, show_data_as: :percent, base_field: 0, base_item: 1 }], items: { 0 => %w[x y] } }
    assert_told([]) { |s, _w| s.pivot_table("S!A1:C3", field_names: names, **pivot, **ok) }
  end

  test "the errors of a workbook tell of a pivot table that names its fields, and of one with few parts" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    held = ->(**options) { told_of(pivot_tables: [Xlsxrb::Elements::PivotTable.new(source_ref: "S!A1:C3", destination: "F1", row_fields: ["Region"], data_fields: [{ field: "Qty" }], **options)]) }
    assert_equal([], held.call(field_names: %w[Region Qty Price]))
    assert_equal(['The field name "Qty" of a pivot table is given twice in field_names:'], held.call(field_names: %w[Region Qty Qty]))
    assert_equal('pivot table field "Region" is not in field_names ["a", "Qty"]', rejection { held.call(field_names: %w[a Qty]) })
    # Nothing tells how many fields a source has that is given by a name.
    table = Xlsxrb::Elements::PivotTable.new(source_ref: nil, source_name: "T", destination: "F1", row_fields: [0], data_fields: [{ field: 3 }])
    assert_equal([], told_of(pivot_tables: [table]))
    # Values that the constructor holds are told of, as the keywords would reject them.
    assert_equal(["pivot_table page_wrap: takes an Integer in 0..4294967295, got -1"], held.call(field_names: %w[Region Qty Price], page_wrap: -1))
    assert_equal(["pivot_table data_fields base_item: takes an Integer in 0..4294967295, got -1"], held.call(field_names: %w[Region Qty Price], data_fields: [{ field: 1, base_item: -1 }]))
    assert_equal(["The field 5 of a pivot table is none of its source, which has 3, counted from 0"], told_of(pivot_tables: [Xlsxrb::Elements::PivotTable.new(source_ref: "S!A1:C3", row_fields: [5], data_fields: [1])]))
    named = { source_ref: nil, source_name: "T", row_fields: [5], page_fields: [6], data_fields: [{ field: 3 }] }
    assert_equal([], told_of(pivot_tables: [Xlsxrb::Elements::PivotTable.new(**named)]))
    assert_equal(['The data field "Sum of Qty" of a pivot table has the name of another one'], held.call(field_names: %w[Region Qty Price], data_fields: [1, { field: 2, name: "Sum of Qty" }]))
    # A base field that was read without its items says nothing about them.
    read = { fields: [{ axis: "axisRow" }, { data_field: true }], cache: { fields: [{ name: "a" }, { name: "b" }] } }
    shown = { row_fields: [0], data_fields: [{ field: 1, show_data_as: :percent, base_field: 0, base_item: 7 }] }
    assert_equal([], told_of(pivot_tables: [Xlsxrb::Elements::PivotTable.new(destination: "F1", **shown, **read)]))
  end

  test "the errors of a workbook tell of its properties" do
    build = ->(**given) { Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S")], **given).errors.map(&:message) }
    assert_equal(["The code_name of a workbook has 32 characters, more than 31"], build.call(workbook_properties: { code_name: "a" * 32 }))
    assert_equal(['The app_version "16" is no version such as "16.0300"'], build.call(app_properties: { app_version: "16" }))
    assert_equal(["A custom property has an empty name"], build.call(custom_properties: { "" => 1 }))
    assert_equal([], build.call(workbook_properties: { code_name: "a" * 31 }, app_properties: { app_version: "16.0300" }, custom_properties: { "a" => 1 }))
  end
end

# A sheet that is loaded or made from value objects has not been through the checks of a builder.
class ExcelInputSheetTest < Test::Unit::TestCase
  %w[check_sheet check_sheet_comments check_sheet_settings check_sheet_tables].each { |name| cover "Xlsxrb::ExcelInput.#{name}" }

  # What is found in a sheet with the parts.
  def told_of(**parts)
    sheet = Xlsxrb::Elements::Worksheet.new(name: "S", **parts)
    Xlsxrb::ExcelInput.problems { Xlsxrb::ExcelInput.check_sheet(sheet) }
  end

  def row(index, *values)
    Xlsxrb::Elements::Row.new(index: index, cells: values.each_with_index.map { |value, column| Xlsxrb::Elements::Cell.new(row_index: index, column_index: column, value: value) })
  end

  test "the check of a sheet tells of each of its parts" do
    long = "a" * 256
    rule = { sqref: "A1", type: :custom, formula1: "1" }
    chart = { type: :column, series: [{ values: "S!$A$1:$A$2" }] }
    pivot = { source_ref: "S!A1:C3", data_fields: [1] }
    {
      { data_validations: [rule, { **rule, formula1: "1+" }, { **rule, prompt: long }] } => ['The formula "1+" of a data validation ends with "+"', "The prompt of a data validation has 256 characters, more than 255"],
      { conditional_formats: [{ sqref: "A1" }, { sqref: "A2", type: :cell_is, formulas: ["1"] }] } => ["The conditional format on A1 has no type:", "The conditional format on A2 is of type :cell_is and has no operator:"],
      { sparkline_groups: [{ sparklines: [{ sqref: "A1", formula: "S!A1:B1" }] }, { sparklines: [] }] } => ["A sparkline_group has no sparklines"],
      { hyperlinks: [{ ref: "A1", url: "http://a" }, { ref: "A2", url: "http://a", tooltip: long }] } => ["The tooltip of the link on A2 has 256 characters, more than 255"],
      { charts: [chart, { **chart, gap_width: 501 }] } => ["chart gap_width: 501 is not in 0..500"],
      { pivot_tables: [Xlsxrb::Elements::PivotTable.new(**pivot, row_fields: [5])] } => ["The field 5 of a pivot table is none of its source, which has 3, counted from 0"],
      { comments: [{ ref: "A1", text: "a" }, { ref: "A2", text: "a" }, { ref: "A1", text: "b" }] } => ["A second comment on A1 is not possible"],
      { auto_filter: "A1:B2", filter_columns: { 1 => { type: :top10, value: 501 } } } => ["The filter of column 1 is of type :top10 and has value: 501, which is not in 1..500"]
    }.each { |parts, problems| assert_equal(problems, told_of(**parts), parts.keys[0].to_s) }
    assert_equal([], told_of)
  end

  test "the check of a sheet tells of the ids of its threads, and of no thread without one" do
    id = "{00000000-0000-0000-0000-000000000001}"
    thread = { ref: "A1", text: "a" }
    {
      [thread, { **thread, text: "a" * 40_000 }] => [], [{ **thread, id: "x" }] => ["The threaded comment on A1 has the id x, which is no GUID"], [{ **thread, id: id }] => [],
      [{ **thread, id: id }, { **thread, ref: "A2", id: id }] => ["The threaded comment on A2 has the id of another comment, #{id}"]
    }.each { |threads, problems| assert_equal(problems, told_of(threaded_comments: threads), threads.inspect[0, 200]) }
  end

  test "the check of a sheet tells of its settings" do
    links = (1..65_531).map { |row| Xlsxrb::Elements::Hyperlink.new(ref: "A#{row}", location: "A1") }
    {
      { header_footer: { odd_header: "a" * 256 } } => "The odd_header of a sheet has 256 characters, more than 255", { page_setup: { copies: 40_000 } } => "copies: 40000 of a page setup is more than 32767",
      { print_titles: { rows: "1:x" } } => 'The print_titles rows: "1:x" is no range of rows of a sheet, such as "1:2"', { print_titles: { columns: "A:1" } } => 'The print_titles columns: "A:1" is no range of columns of a sheet, such as "A:B"',
      { freeze_pane: { row: 1_048_576 } } => "A freeze_pane of 1048576 rows leaves no row of the sheet", { freeze_pane: { column: 16_384 } } => "A freeze_pane of 16384 columns leaves no column of the sheet",
      { selections: [{ pane: :bottom_left, active_cell: "A1" }] } => "The selection of the pane bottomLeft is in none of the panes of the sheet",
      { sheet_properties: { code_name: "a" * 32 } } => "The code_name of a sheet has 32 characters, more than 31", { sheet_properties: { sync_ref: "x" } } => 'The sync_ref "x" is no cell or range of a sheet',
      { row_breaks: (1..1026).to_a } => "A sheet with 1025 row breaks has more than 1024", { column_breaks: (1..1025).to_a } => "A sheet with 1025 column breaks has more than 1024",
      { hyperlinks: links } => "A sheet with 65531 hyperlinks has more than 65530", { protected_ranges: [{ name: "a", sqref: "A1" }, { name: "A", sqref: "A2" }] } => 'The protected range "A" has the name of another one'
    }.each { |parts, problem| assert_equal([problem], told_of(**parts), parts.keys[0].to_s) }
    lower = { selections: [{ pane: :bottom_left, active_cell: "A3" }] }
    assert_equal([], told_of(**lower, freeze_pane: { row: 1 }, sheet_properties: { sync_ref: "A1:B2", code_name: "S" }, hyperlinks: links.drop(1), row_breaks: (1..1024).to_a))
    assert_equal([], told_of(**lower, split_pane: { y_split: 20 }))
  end

  test "the check of a sheet compares the cells of a table with its columns" do
    table = { ref: "A1:B3", name: "T", columns: %w[a b] }
    header = row(0, "a", "b")
    empty = 'The table on A1:B3 has a column "a", but its header cell A1 is empty'
    {
      { tables: [table] } => [empty], { tables: [table], rows: [header] } => [], { tables: [table], rows: [header, row(2, "x")] } => [], { tables: [table], rows: [row(1, "a", "b")] } => [empty],
      { tables: [{ **table, columns: [{ name: "a" }, { name: "c" }] }], rows: [header] } => ['The table on A1:B3 has a column "c", but its header cell B1 holds "b"'],
      { tables: [{ **table, totals_row_count: 1, columns: ["a", { name: "b", totals_row_label: "Sum" }] }], rows: [header, row(2, nil, "x")] } => ['The table on A1:B3 has totals_row_label: "Sum" for the column "b", but the totals cell B3 holds "x"'],
      { tables: [table], rows: [header], auto_filter: "B2:C9" } => ["The auto_filter on B2:C9 is on the table on A1:B3, which has its own filter"], { tables: [table], rows: [header], auto_filter: "C1:D9" } => []
    }.each { |parts, problems| assert_equal(problems, told_of(**parts), parts.inspect) }
  end

  test "the check of a sheet tells of its sort state when each condition has a range or none" do
    outside = "The sort_state on A1:B2 with the condition on D1:D2 is outside of the range"
    {
      [{ ref: "A1:A2" }] => [], [{ ref: "D1:D2" }] => [outside], [{ ref: nil }] => ["The sort_state on A1:B2 has a condition without ref:"],
      # Another check of the workbook tells of a reference that is none.
      [{ ref: "??" }, { ref: "D1:D2" }] => []
    }.each { |conditions, problems| assert_equal(problems, told_of(sort_state: { ref: "A1:B2", conditions: conditions }), conditions.inspect) }
    columns = { sort_state: { ref: "A1:B2", column_sort: true, conditions: [{ ref: "A1:B1" }] } }
    assert_equal([[], ["The sort_state on A1:B2 has column_sort: on a sheet with an auto_filter, which sorts rows"]], [told_of(**columns), told_of(**columns, auto_filter: "A1:B2")])
  end
end

class ExcelInputPartsTest < Test::Unit::TestCase
  %w[
    check_filter_column check_date_group check_conditional_format check_columns check_comment check_threaded_comment check_thread_shown check_font_name check_custom_property check_print_titles check_breaks
    check_table check_table_column check_sort_state format_indexes data_line? length_problem
  ].each { |name| cover "Xlsxrb::ExcelInput.#{name}" }

  # What a check finds, as the errors of a workbook tell of it.
  def told_by(check, *) = Xlsxrb::ExcelInput.problems { Xlsxrb::ExcelInput.__send__(check, *) }

  # What a builder raises for it.
  def raised_by(check, *) = assert_raise(ArgumentError) { Xlsxrb::ExcelInput.__send__(check, *) }.message

  test "a filter has what its type needs, in the ranges of Excel" do
    column = "The filter of column 2 "
    item = { date_time_grouping: :day, year: 2026, month: 12, day: 31 }
    {
      { type: :values, values: %w[a] } => [], { type: :top10, value: 1 } => [], { type: :top10, value: 500 } => [], { type: :dynamic, dynamic_type: :today } => [], { type: :icon_filter, icon_set: :five_arrows, icon_id: 4 } => [], { type: :icon_filter, icon_set: :three_arrows, icon_id: nil } => [],
      { type: :top10, value: 0 } => ["#{column}is of type :top10 and has value: 0, which is not in 1..500"], { type: :top10, value: 500.5 } => ["#{column}is of type :top10 and has value: 500.5, which is not in 1..500"], { type: :top10, value: "x" } => [], { value: 501 } => [],
      { type: :top10 } => ["#{column}is of type :top10 and has no value:"], { type: :dynamic } => ["#{column}is of type :dynamic and has no dynamic_filter: { type: }"], { type: :color } => [], { type: :top10, value: "" } => ["#{column}is of type :top10 and has no value:"],
      { type: :icon_filter, icon_set: :five_arrows, icon_id: 5 } => ["#{column}has icon_id: 5, but its icons are 0 to 4"], { type: :icon_filter, icon_id: 3 } => ["#{column}is of type :icon_filter and has no icon_set:", "#{column}has icon_id: 3, but its icons are 0 to 2"], { type: :values, icon_id: 9 } => [],
      { date_group_items: [item, { **item, month: 13 }] } => ["#{column}has a date group with month: 13, which is not in 1..12"], { date_group_items: [{ **item, day: 0 }] } => ["#{column}has a date group with day: 0, which is not in 1..31"],
      { date_group_items: [{ year: 2026 }] } => ["#{column}has a date group without date_time_grouping:"], { date_group_items: [{ date_time_grouping: :year }] } => ["#{column}has a date group without year:"], { date_group_items: [{ **item, month: "13" }] } => []
    }.each { |filter, problems| assert_equal(problems, told_by(:check_filter_column, 2, filter), filter.inspect) }
  end

  test "a rule has a type, an operator, the type of each threshold, and formulas" do
    rule = { sqref: "A1:A3", type: :color_scale }
    what = "The conditional format on A1:A3 has"
    {
      [] => [], [rule] => [], [{ sqref: "A1:A3" }] => ["#{what} no type:"], [{ sqref: "A1:A3", type: :cell_is, formulas: ["1"] }] => ["The conditional format on A1:A3 is of type :cell_is and has no operator:"],
      [{ sqref: "A1:A3", type: :cell_is, operator: :equal, formulas: ["1+"] }] => ['The formula "1+" of a conditional format ends with "+"'], [rule, { sqref: "B1" }] => [],
      [{ **rule, color_scale: { thresholds: [{ type: :min }, { value: 1 }] } }] => ["#{what} an entry of thresholds: without type:"], [{ **rule, data_bar: { thresholds: [{}] } }] => ["#{what} an entry of thresholds: without type:"],
      [{ **rule, icon_set: { thresholds: [{}] } }] => ["#{what} an entry of thresholds: without type:"], [{ **rule, icon_set: { icon_style: :three_arrows }, data_bar: true, color_scale: { thresholds: [{ type: :min }] } }] => []
    }.each { |rules, problems| assert_equal(problems, told_by(:check_conditional_format, rules), rules.inspect) }
  end

  test "a cell has one comment, which stands for its thread where it has one" do
    comment = ->(author, text = "a") { Xlsxrb::Elements::Comment.new(ref: "A1", text: text, author: author) }
    cells = {}
    assert_equal([], told_by(:check_comment, comment.call("Me"), cells))
    assert_equal({ "A1" => ["Me"] }, cells)
    assert_equal([["A second comment on A1 is not possible"], ["The comment on A1 has 32768 characters, more than 32767"]], [told_by(:check_comment, comment.call("Me"), cells), told_by(:check_comment, comment.call("Me", "a" * 32_768), {})])
    assert_equal("The threaded comment on A1 is not shown by Excel, as the cell has a comment", raised_by(:check_comment, comment.call("Me"), { "A1" => [true] }))
    assert_equal([[true, "tc={x}"]] * 2, [comment.call("tc={x}"), comment.call("tc={x}")].map { |held| { "A1" => [true] }.tap { |found| Xlsxrb::ExcelInput.check_comment(held, found) }.fetch("A1") })
  end

  test "a thread has an id of its own, and a reply is one to a thread before it" do
    first = "{00000000-0000-0000-0000-000000000001}"
    second = "{00000000-0000-0000-0000-000000000002}"
    what = "The threaded comment on A1 "
    thread = { ref: "A1", text: "a", id: first }
    threads = {}
    cells = {}
    assert_equal([], told_by(:check_threaded_comment, thread, threads, cells))
    assert_equal([], told_by(:check_threaded_comment, { **thread, id: second, parent_id: first }, threads, cells))
    assert_equal([{ first => true, second => false }, { "A1" => [true] }], [threads, cells])
    {
      { id: "x" } => ["#{what}has the id x, which is no GUID"], { id: first } => ["#{what}has the id of another comment, #{first}"], { text: "a" * 32_768 } => ["#{what}has 32768 characters, more than 32767"],
      { parent_id: second } => ["#{what}answers #{second}, which is no comment before it that starts a thread"], { parent_id: "x" } => []
    }.each { |given, problems| assert_equal(problems, told_by(:check_threaded_comment, { **thread, id: "{00000000-0000-0000-0000-000000000003}", **given }, threads.dup, {}), given.keys.inspect) }
    { ["Me"] => "a comment", [true] => "another thread" }.each do |held, other|
      assert_equal("The threaded comment on A1 is not shown by Excel, as the cell has #{other}", raised_by(:check_threaded_comment, thread, {}, { "A1" => held }))
    end
    assert_nothing_raised { Xlsxrb::ExcelInput.check_threaded_comment(thread, {}, { "A1" => ["tc={x}"] }) }
    assert_nothing_raised { Xlsxrb::ExcelInput.check_threaded_comment({ **thread, id: second, parent_id: first }, { first => true }, { "A1" => [true] }) }
  end

  test "the names, the columns, and the breaks of a sheet are in the limits of Excel" do
    {
      [:check_columns, [0, 16_383]] => [], [:check_columns, [16_384, 16_385]] => ["The column 16384 is outside a sheet, whose last one is 16383, counted from 0"], [:check_font_name, nil] => [], [:check_font_name, "Arial"] => [], %i[check_font_name a] => [],
      [:check_font_name, ""] => ['The font name "" is empty'], [:check_font_name, "a" * 32] => ["The font name \"#{"a" * 32}\" has 32 characters, more than 31"], [:check_custom_property, "a"] => [], [:check_custom_property, ""] => ["A custom property has an empty name"],
      [:check_breaks, "row", 1024] => [], [:check_breaks, "row", 1025] => ["A sheet with 1025 row breaks has more than 1024"], [:check_breaks, "row", 1026] => [], [:check_print_titles, nil, nil] => [], [:check_print_titles, "1:1048576", "A:XFD"] => [],
      [:check_print_titles, "1:1048577", "A:XFE"] => ['The print_titles rows: "1:1048577" is no range of rows of a sheet, such as "1:2"', 'The print_titles columns: "A:XFE" is no range of columns of a sheet, such as "A:B"'],
      [:check_print_titles, "1048577:1", "1:2"] => ['The print_titles rows: "1048577:1" is no range of rows of a sheet, such as "1:2"', 'The print_titles columns: "1:2" is no range of columns of a sheet, such as "A:B"']
    }.each { |given, problems| assert_equal(problems, told_by(*given), given.inspect[0, 80]) }
    assert_equal("A custom property has an empty name. Excel does not open a file with it", raised_by(:check_custom_property, ""))
    assert_equal('print_titles rows: "x" is no range of rows of a sheet, such as "1:2"', raised_by(:check_print_titles, "x", nil))
    assert_equal([nil, nil, "has 32 characters, more than 31", nil], ["a" * 31, "é" * 31, "é" * 32, nil].map { |text| Xlsxrb::ExcelInput.length_problem(:font_name, text) })
    assert_equal("has 32 characters, more than 31", Xlsxrb::ExcelInput.length_problem(:font_name, "é".encode("ISO-8859-1") * 32))
  end

  test "the data of a sparkline is one row or one column of cells, or a name" do
    yes = ["", "S!A1:E1", "=Total", "S!$1:$1", "S!B$2:$B9", "=S!A1:A9", "S!$A$1:$E$1", "S!A:A", "S!1:1", "Total", "#REF!", "'My S'!B2", "S!XFD1:XFD2", "S!A1048576:B1048576", " S!A1:E1 "]
    no = ["S!A1:B2", "S!A:B", "S!1:2", "TRUE", "false", "S!XFE1:XFE2", "S!A1048577:B1048577", "1+2", "S!A0:B0", "S!A1:E1,S!A2:E2", "=TRUE", "S!XFD1:XFE1", "S!A1048576:A1048577"]
    assert_equal([yes, no], (yes + no).partition { |formula| Xlsxrb::ExcelInput.data_line?(formula) })
  end

  test "a table has room for its data, and columns with formats and texts that Excel takes" do
    table = { ref: "A1:B3", columns: %w[a b] }
    what = "The table on A1:B3 "
    column = 'The column "a" of the table on A1:B3 '
    {
      {} => [], { totals_row_count: 1 } => [], { ref: "A1:B1" } => ["The table on A1:B1 has no row for data"], { ref: "A1:B2", totals_row_count: 1 } => ["The table on A1:B2 has no row for data"], { ref: "A1:B1", header_row_count: 0 } => [], { ref: "x" } => [], { ref: "C5:D7", totals_row_count: 1 } => [], { ref: "C5:D6", totals_row_count: 1 } => ["The table on C5:D6 has no row for data"],
      { header_row_count: 2 } => ["#{what}has header_row_count: 2, more than 1"], { totals_row_count: 2 } => ["#{what}has totals_row_count: 2, more than 1", "#{what}has no row for data"], { comment: "a" * 256 } => ["The comment of the table on A1:B3 has 256 characters, more than 255"],
      { filter_columns: { 1 => { type: :top10, value: 0 } } } => ["The filter of column 1 is of type :top10 and has value: 0, which is not in 1..500"], { sort_state: { ref: "A2:B3", column_sort: true } } => ["#{what}has a sort_state with column_sort:, and a table sorts its rows"],
      { sort_state: { ref: "A2:B3", conditions: [{ ref: "D1:D2" }] } } => ["The sort_state on A2:B3 with the condition on D1:D2 is outside of the range"], { columns: [{ name: "a", header_row_cell_style: "x" }] } => ["#{column}has header_row_cell_style:, a format of its header cell; format the cell itself"],
      { columns: ["b", { name: "a", header_row_differential_format_id: 0 }] } => ["#{column}has header_row_differential_format_id:, a format of its header cell; format the cell itself"], { columns: [{ name: "a", totals_row_formula: "" }] } => ["#{column}has an empty formula"],
      { columns: [{ name: "a", calculated_column_formula: "1+" }] } => ['The formula "1+" of the column "a" of the table on A1:B3 ends with "+"'], { columns: [{ name: "a", unique_name: "b" * 256 }] } => ['The unique_name of the column "a" of the table on A1:B3 has 256 characters, more than 255'],
      { columns: [{ name: "a", totals_row_label: "b" * 32_768 }] } => ['The totals_row_label of the column "a" of the table on A1:B3 has 32768 characters, more than 32767']
    }.each { |given, problems| assert_equal(problems, told_by(:check_table, { **table, **given }, nil), given.inspect[0, 120]) }
    assert_equal([["The auto_filter on B3:C9 is on the table on A1:B3, which has its own filter"], []], %w[B3:C9 C1:D2].map { |filter| told_by(:check_table, table, filter) })
    assert_equal(['The column "a" has 256 characters, more than 255'], told_by(:check_table_column, 'The column "a"', "a" * 256))
  end

  test "a sort state has conditions of one column each, once, in its range" do
    state = { ref: "A1:C9" }
    what = "The sort_state on A1:C9 "
    row = { ref: "A2:C2" }
    {
      [nil, nil] => [], [{ ref: nil }, nil] => [], [state, nil] => [], [{ **state, conditions: [{ ref: "A1:A9" }, { ref: "B1:B9" }] }, "A1:C9"] => [], [{ **state, column_sort: true, conditions: [row] }, nil] => [],
      [{ **state, column_sort: true, conditions: [row] }, "A1:C9"] => ["#{what}has column_sort: on a sheet with an auto_filter, which sorts rows"], [{ **state, conditions: [row] }, nil] => ["#{what}with the condition on A2:C2 is not in one column"],
      [{ **state, column_sort: true, conditions: [{ ref: "A1:A9" }] }, nil] => ["#{what}with the condition on A1:A9 is not in one row"], [{ **state, conditions: [{ ref: "D1:D9" }] }, nil] => ["#{what}with the condition on D1:D9 is outside of the range"],
      [{ **state, conditions: [{ ref: "A1:A9" }, { ref: "B1:B9" }, { ref: "B1:B9" }] }, nil] => ["#{what}has two conditions for B1:B9"], [{ **state, conditions: [{}] }, nil] => ["#{what}has a condition without ref:"],
      [{ **state, conditions: [{ ref: "A1:A9", icon_id: 3 }] }, nil] => ["#{what}with the condition on A1:A9 has icon_id: 3, but its icons are 0 to 2"],
      [{ ref: "A1:BM9", conditions: (0..64).map { |index| { ref: "#{Xlsxrb::Elements::Cell._column_letter(index)}1:#{Xlsxrb::Elements::Cell._column_letter(index)}9" } } }, nil] => ["The sort_state on A1:BM9 has 65 conditions, more than 64"]
    }.each { |given, problems| assert_equal(problems, told_by(:check_sort_state, *given), given.inspect[0, 120]) }
  end

  test "the formats that the parts of a sheet name are told with where they are given" do
    table = { ref: "A1:B3", columns: ["x", { name: "a", data_differential_format_id: 4, totals_row_differential_format_id: 5 }], data_differential_format_id: 3 }
    found = Xlsxrb::ExcelInput.format_indexes(rules: [{ sqref: "A1", differential_format_id: 1 }, { sqref: "A2" }], tables: [table], filters: { 2 => { type: :color, differential_format_id: 6 } }, sort_state: { conditions: [{ ref: "A1:A2", differential_format_id: 7 }] })
    column = 'The column "a" of the table on A1:B3 has'
    assert_equal([
                   ["The conditional format on A1 has differential_format_id:", 1], ["The table on A1:B3 has data_differential_format_id:", 3], ["#{column} data_differential_format_id:", 4], ["#{column} totals_row_differential_format_id:", 5],
                   ["The filter of column 2 has differential_format_id:", 6], ["The sort condition on A1:A2 has differential_format_id:", 7]
                 ], found)
    held = { rules: [Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", type: :expression, differential_format_id: 1)], tables: [Xlsxrb::Elements::Table.new(name: "T", **table)], filters: { 2 => Xlsxrb::Elements::FilterColumn.new(column_id: 2, color_filter: { differential_format_id: 6 }) } }
    assert_equal(found, Xlsxrb::ExcelInput.format_indexes(**held, sort_state: { conditions: [Xlsxrb::Elements::SortCondition.new(ref: "A1:A2", differential_format_id: 7)] }))
    assert_equal([], Xlsxrb::ExcelInput.format_indexes(rules: [{ sqref: "A1", differential_format_id: "x" }], tables: [], filters: {}, sort_state: nil))
  end
end
