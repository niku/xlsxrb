# frozen_string_literal: true

require "test_helper"

class FormulaNamesTest < Test::Unit::TestCase
  cover "Xlsxrb::Ooxml::FormulaNames*" if respond_to?(:cover)

  def to_file(formula) = Xlsxrb::Ooxml::FormulaNames.to_file(formula)

  data(
    "newer function" => ["XLOOKUP(1,A:A,B:B)", "_xlfn.XLOOKUP(1,A:A,B:B)"],
    "function with a dot" => ["1+STDEV.S(A1:A9)", "1+_xlfn.STDEV.S(A1:A9)"],
    "worksheet function" => ["SORT(FILTER(A1:A9,B1:B9))", "_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A9,B1:B9))"],
    "lower case" => ["xlookup(1,A:A,B:B)", "_xlfn.XLOOKUP(1,A:A,B:B)"],
    "inside an older function" => ["SUM(1,IFS(A1>1,2))", "SUM(1,_xlfn.IFS(A1>1,2))"],
    "after a string" => ['"IFS(""x"")"&IFS(TRUE,1)', '"IFS(""x"")"&_xlfn.IFS(TRUE,1)'],
    "after a sheet name" => ["'It''s IFS(1)'!A1+IFS(TRUE,1)", "'It''s IFS(1)'!A1+_xlfn.IFS(TRUE,1)"],
    "after a table column" => ["T[[#This Row],[IFS(x)]]+T['[IFS(x)]+IFS(TRUE,1)", "T[[#This Row],[IFS(x)]]+T['[IFS(x)]+_xlfn.IFS(TRUE,1)"],
    "next to a prefixed one" => ["_xlfn.IFS(TRUE,XOR(1,0))", "_xlfn.IFS(TRUE,_xlfn.XOR(1,0))"],
    "names of LET" => ["LET(x, 1, y, X+1, x*y+X1)", "_xlfn.LET(_xlpm.x, 1, _xlpm.y, _xlpm.X+1, _xlpm.x*_xlpm.y+X1)"],
    "name of LET that is called" => ["LET(f,LAMBDA(x,x+1),f(2))", "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(2))"],
    "name outside its LET" => ["LET(x,1,x)+x", "_xlfn.LET(_xlpm.x,1,_xlpm.x)+x"],
    "sheet with the name of a parameter" => ["LET(x,1,x!A1+x)", "_xlfn.LET(_xlpm.x,1,x!A1+_xlpm.x)"],
    "optional parameter" => ["LAMBDA(x,[y],IF(ISOMITTED(y),x,y))(1)", "_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.y))(1)"],
    "prefixed names of LET" => ["_xlfn.LET(_xlpm.x,1,IFS(_xlpm.x,1))", "_xlfn.LET(_xlpm.x,1,_xlfn.IFS(_xlpm.x,1))"],
    "expression in the place of a name" => ["LET(A1+1,2,A1)", "_xlfn.LET(A1+1,2,A1)"],
    "function given by its name" => ["BYROW(A1:B9,sum)", "_xlfn.BYROW(A1:B9,_xleta.SUM)"],
    "newer function given by its name" => ["REDUCE(0,A1:A9,XOR)", "_xlfn.REDUCE(0,A1:A9,_xleta.XOR)"],
    "LAMBDA given to a function" => ["MAP(A1:A9,LAMBDA(c,c+1))", "_xlfn.MAP(A1:A9,_xlfn.LAMBDA(_xlpm.c,_xlpm.c+1))"],
    "defined name with the name of a function" => ["IFS(sum,1)", "_xlfn.IFS(sum,1)"],
    "parentheses that do not match" => ["IFS(1))+XOR(1", "_xlfn.IFS(1))+_xlfn.XOR(1"],
    "name in another script" => ["LET(\u5024,1,\u5024+1)", "_xlfn.LET(_xlpm.\u5024,1,_xlpm.\u5024+1)"]
  )
  test "to_file adds the prefix of a newer function" do |(formula, expected)|
    assert_equal expected, to_file(formula)
    assert_equal expected, to_file(expected)
  end

  data(
    "older function" => "SUM(A1:A9)",
    "no function" => "A1*(B1+1)",
    "part of a longer name" => "MYIFS(1)+X.IFS(1)+_IFS(1)+IFS_A(1)",
    "letter of another script before it" => "\u00C4IFS(1)",
    "function stored without a prefix" => "NETWORKDAYS.INTL(1,10)+ISO.CEILING(1.5)",
    "name without a call" => "IFS+1",
    "string only" => '"IFS(1)"',
    "empty" => ""
  )
  test "to_file leaves a formula without a newer function" do |formula|
    assert_equal formula, to_file(formula)
  end

  test "to_file takes a formula in another encoding" do
    formula = "IFS(A1=\"\u3042\",1)"
    assert_equal "_xlfn.#{formula}", to_file(formula.encode(Encoding::Shift_JIS))
  end

  test "to_file reads a formula up to the length that Excel takes" do
    fits = "IFS(#{"1" * 8187})"
    assert_equal "_xlfn.#{fits}", to_file(fits)
    long = "IFS(#{"1" * 8188})"
    assert_equal long, to_file(long)
  end

  data(
    "quotes" => "IFS(#{"'" * 8000}",
    "double quotes" => "IFS(#{'"' * 8001}",
    "brackets" => "IFS(#{"[" * 8000}",
    "letters" => "IFS(#{"a" * 8000}",
    "calls" => "LET(" * 2000
  )
  test "to_file takes a bounded time" do |formula|
    started = Process.clock_gettime(Process::CLOCK_MONOTONIC)
    to_file(formula)
    assert_operator Process.clock_gettime(Process::CLOCK_MONOTONIC) - started, :<, 2.0
  end
end
