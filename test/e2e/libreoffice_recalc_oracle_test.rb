# frozen_string_literal: true

require "test_helper"
require "date"
require "json"
require "open3"
require "tmpdir"
require_relative "../support/kitchen_sink_workbook"

# Uses headless LibreOffice Calc via Python UNO as an independent recalculation and display
# oracle for workbooks written by both `Xlsxrb.write` (StreamWriter) and `Xlsxrb.build`.
class LibreofficeRecalcOracleTest < Test::Unit::TestCase
  UNO_RECALC_SCRIPT = <<~'PY'
    import argparse
    import json
    import os
    import shutil
    import socket
    import subprocess
    import sys
    import tempfile
    import time
    import uno
    from com.sun.star.beans import PropertyValue

    FORMULA_ERRORS = ("#REF!", "#NAME?", "#VALUE!", "#N/A", "#DIV/0!", "Err:")

    def free_port():
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.bind(("127.0.0.1", 0))
            return s.getsockname()[1]

    def cell_snapshot(cell):
        text = cell.getString()
        err = cell.getError()
        value_type = str(cell.getType().value)
        return {
            "type": value_type,
            "value": cell.getValue(),
            "string": text,
            "formula": cell.getFormula(),
            "error": err,
        }

    def main():
        parser = argparse.ArgumentParser()
        parser.add_argument("--file", required=True)
        parser.add_argument("--specs", required=True)
        parser.add_argument("--save-recalc", default="")
        parser.add_argument("--password", default="")
        args = parser.parse_args()

        specs = json.loads(args.specs)
        port = free_port()
        profile_dir = tempfile.mkdtemp(prefix="lo_recalc_")
        lo_proc = subprocess.Popen(
            [
                "soffice",
                "--headless",
                f"--accept=socket,host=127.0.0.1,port={port};urp;",
                f"-env:UserInstallation=file://{profile_dir}",
            ],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )

        try:
            local_ctx = uno.getComponentContext()
            resolver = local_ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.bridge.UnoUrlResolver", local_ctx
            )
            ctx = None
            for _ in range(50):
                try:
                    ctx = resolver.resolve(
                        f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"
                    )
                    break
                except Exception:
                    time.sleep(0.2)

            if not ctx:
                sys.stderr.write("Failed to connect to LibreOffice UNO bridge\n")
                sys.exit(1)

            desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            props = [PropertyValue("Hidden", 0, True, 0)]
            if args.password:
                props.append(PropertyValue("Password", 0, args.password, 0))

            try:
                doc = desktop.loadComponentFromURL(
                    uno.systemPathToFileUrl(os.path.abspath(args.file)),
                    "_blank",
                    0,
                    tuple(props),
                )
            except Exception as exc:
                sys.stderr.write(f"Load failed: {exc}\n")
                sys.exit(2)

            if not doc:
                sys.stderr.write("Document loaded as None\n")
                sys.exit(2)

            doc.calculateAll()
            sheets = doc.getSheets()
            results = []
            for spec in specs:
                sheet = sheets.getByName(spec["sheet"]) if "sheet" in spec else sheets.getByIndex(spec.get("sheet_index", 0))
                cell = sheet.getCellByPosition(spec["col"], spec["row"])
                results.append(cell_snapshot(cell))

            if args.save_recalc:
                p_filter = PropertyValue("FilterName", 0, "Calc Office Open XML", 0)
                doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(args.save_recalc)), (p_filter,))

            doc.close(True)
            print(json.dumps(results))
        finally:
            lo_proc.terminate()
            lo_proc.wait()
            shutil.rmtree(profile_dir, ignore_errors=True)

    if __name__ == "__main__":
        main()
  PY

  FORMULA_ERRORS = %w[#REF! #NAME? #VALUE! #N/A #DIV/0! Err:].freeze

  def uno_available?
    system("which soffice > /dev/null 2>&1") && system("python3 -c 'import uno' > /dev/null 2>&1")
  end

  def require_uno!
    return if uno_available?

    flunk "LibreOffice UNO is required when CI_REQUIRE_LIBREOFFICE=1" if ENV["CI_REQUIRE_LIBREOFFICE"] == "1"

    omit "LibreOffice UNO is not available"
  end

  def run_uno_recalc(xlsx_path, specs, save_recalc: nil, password: nil)
    script_file = File.join(File.dirname(xlsx_path), "uno_recalc.py")
    File.write(script_file, UNO_RECALC_SCRIPT)

    cmd = ["python3", script_file, "--file", xlsx_path, "--specs", JSON.generate(specs)]
    cmd.push("--save-recalc", save_recalc) if save_recalc
    cmd.push("--password", password) if password

    stdout, stderr, status = Open3.capture3(*cmd)
    [status, stdout, stderr]
  end

  def assert_no_formula_errors!(results)
    results.each do |res|
      assert_equal 0, res["error"], "Calc formula error on #{res.inspect}"
      FORMULA_ERRORS.each do |marker|
        refute_includes res["string"].to_s, marker, "Calc rendered error #{marker} in #{res.inspect}"
      end
    end
  end

  test "libreoffice recalculates formulas and cross-sheet refs for both stream and build" do
    require_uno!

    author_proc = lambda do |wb|
      wb.sheet("Q1 Sales (2026)") do |s|
        s.row(%w[Region Amount Status FormulaCheck])
        s.row(["East", 100, "Open", Xlsxrb.formula('IF(B2>150,"High","Low")')])
        s.row(["West", 200, "Closed", Xlsxrb.formula('IF(B3>150,"High","Low")')])
        s.row(["East", 300, "Open", Xlsxrb.formula('A4&"-"&C4')])
        s.row(["North", 400, "Closed", Xlsxrb.formula("SUM(B2:B5)")])
      end

      wb.sheet("売上データ") do |s|
        s.row(%w[Metric Result])
        s.row(["Total Q1", Xlsxrb.formula("SUM('Q1 Sales (2026)'!B2:B5)")])
        s.row(["Avg Q1", Xlsxrb.formula("AVERAGE('Q1 Sales (2026)'!B2:B5)")])
        s.row(["Min Q1", Xlsxrb.formula("MIN('Q1 Sales (2026)'!B2:B5)")])
        s.row(["Max Q1", Xlsxrb.formula("MAX('Q1 Sales (2026)'!B2:B5)")])
        s.row(["East Count", Xlsxrb.formula('COUNTIF(\'Q1 Sales (2026)\'!A2:A5,"East")')])
        s.row(["West Lookup", Xlsxrb.formula('VLOOKUP("West",\'Q1 Sales (2026)\'!A2:B5,2,FALSE)')])
        s.row(["Stale Override", Xlsxrb.formula("SUM(B2:B2)", cached_value: 99_999)])
      end

      wb.sheet("Summary") do |s|
        s.sheet_calculation_properties = { full_calculation_on_load: true }
        s.row(["Grand Total", Xlsxrb.formula("SUM('売上データ'!B2:B2)")])
      end
    end

    specs = [
      { sheet: "Q1 Sales (2026)", col: 3, row: 1 }, # Low
      { sheet: "Q1 Sales (2026)", col: 3, row: 2 }, # High
      { sheet: "Q1 Sales (2026)", col: 3, row: 3 }, # East-Open
      { sheet: "Q1 Sales (2026)", col: 3, row: 4 }, # 1000
      { sheet: "売上データ", col: 1, row: 1 },      # 1000
      { sheet: "売上データ", col: 1, row: 2 },      # 250
      { sheet: "売上データ", col: 1, row: 3 },      # 100
      { sheet: "売上データ", col: 1, row: 4 },      # 400
      { sheet: "売上データ", col: 1, row: 5 },      # 2
      { sheet: "売上データ", col: 1, row: 6 },      # 200
      { sheet: "売上データ", col: 1, row: 7 },      # 1000 (recomputed over stale cached 99999)
      { sheet: "Summary", col: 1, row: 0 } # 1000
    ]

    Dir.mktmpdir do |dir|
      %i[stream build].each do |mode|
        xlsx_path = File.join(dir, "formulas_#{mode}.xlsx")
        recalc_path = File.join(dir, "formulas_#{mode}_recalc.xlsx")
        if mode == :stream
          Xlsxrb.write(xlsx_path, &author_proc)
        else
          Xlsxrb.write(xlsx_path, Xlsxrb.build(&author_proc))
        end

        status, stdout, stderr = run_uno_recalc(xlsx_path, specs, save_recalc: recalc_path)
        assert_true status.success?, "UNO recalc failed (#{mode}): #{stderr}\n#{stdout}"

        res = JSON.parse(stdout)
        assert_no_formula_errors!(res)

        assert_equal "Low", res[0]["string"]
        assert_equal "High", res[1]["string"]
        assert_equal "East-Open", res[2]["string"]
        assert_in_delta 1000.0, res[3]["value"], 1e-6
        assert_in_delta 1000.0, res[4]["value"], 1e-6
        assert_in_delta 250.0, res[5]["value"], 1e-6
        assert_in_delta 100.0, res[6]["value"], 1e-6
        assert_in_delta 400.0, res[7]["value"], 1e-6
        assert_in_delta 2.0, res[8]["value"], 1e-6
        assert_in_delta 200.0, res[9]["value"], 1e-6
        assert_in_delta 1000.0, res[10]["value"], 1e-6
        assert_in_delta 1000.0, res[11]["value"], 1e-6

        reloaded = Xlsxrb.load(recalc_path)
        assert_equal 1000, reloaded.sheet("Summary")["B1"].value
        assert_equal 1000, reloaded.sheet("売上データ")["B8"].value
      end
    end
  end

  test "libreoffice displays dates and number formats accurately for stream and build" do
    require_uno!

    Dir.mktmpdir do |dir|
      [false, true].each do |date1904_enabled|
        author_proc = lambda do |wb|
          wb.workbook_properties(date1904: date1904_enabled)
          wb.style(:iso_date, number_format: "yyyy-mm-dd")
          wb.style(:comma_int, number_format: "#,##0")
          wb.style(:pct, number_format: "0.0%")
          wb.style(:jpy, number_format: "¥#,##0")
          wb.sheet("Formats") do |s|
            s.row([Date.new(2026, 5, 1), 12_345, 0.256, 45_000], cell_styles: %i[iso_date comma_int pct jpy])
          end
        end

        %i[stream build].each do |mode|
          xlsx_path = File.join(dir, "fmt_#{date1904_enabled}_#{mode}.xlsx")
          mode == :stream ? Xlsxrb.write(xlsx_path, &author_proc) : Xlsxrb.write(xlsx_path, Xlsxrb.build(&author_proc))

          specs = (0..3).map { |col| { sheet: "Formats", col: col, row: 0 } }
          status, stdout, stderr = run_uno_recalc(xlsx_path, specs)
          assert_true status.success?, "UNO format check failed (#{mode}, 1904=#{date1904_enabled}): #{stderr}"

          res = JSON.parse(stdout)
          assert_no_formula_errors!(res)
          assert_equal "2026-05-01", res[0]["string"]
          assert_equal "12,345", res[1]["string"]
          assert_equal "25.6%", res[2]["string"]
          assert_equal "¥45,000", res[3]["string"]
        end
      end
    end
  end

  test "libreoffice opens and recalculates kitchen-sink workbooks and enforces encryption password" do
    require_uno!

    specs = [
      { sheet: "Summary & KPIs", col: 1, row: 2 },
      { sheet: "Summary & KPIs", col: 4, row: 2 },
      { sheet: "Summary & KPIs", col: 1, row: 3 },
      { sheet: "Summary & KPIs", col: 4, row: 3 },
      { sheet: "Summary & KPIs", col: 1, row: 4 },
      { sheet: "日本語シート", col: 2, row: 2 },
      { sheet: "日本語シート", col: 2, row: 3 },
      { sheet: "日本語シート", col: 2, row: 4 }
    ]

    Dir.mktmpdir do |dir|
      %i[stream build].each do |mode|
        xlsx_path = File.join(dir, "ks_#{mode}.xlsx")
        File.binwrite(xlsx_path, KitchenSinkWorkbook.build_bytes(mode: mode))

        status, stdout, stderr = run_uno_recalc(xlsx_path, specs)
        assert_true status.success?, "UNO Kitchen-Sink failed (#{mode}): #{stderr}"

        res = JSON.parse(stdout)
        assert_no_formula_errors!(res)
        assert_in_delta KitchenSinkWorkbook.expected_total_sales.to_f, res[0]["value"], 1e-6
        assert_in_delta 100_000.0, res[1]["value"], 1e-6
        assert_in_delta KitchenSinkWorkbook.expected_average_sales, res[2]["value"], 1e-6
        assert_in_delta 33_333.3333333, res[3]["value"], 1e-4
        assert_in_delta 667.0, res[4]["value"], 1e-6
        assert_in_delta 50_000.0, res[5]["value"], 1e-6
        assert_in_delta 30_000.0, res[6]["value"], 1e-6
        assert_in_delta 20_000.0, res[7]["value"], 1e-6
      end

      enc_path = File.join(dir, "ks_encrypted.xlsx")
      password = "KitchenSinkUnoPass2026"
      File.binwrite(enc_path, KitchenSinkWorkbook.build_bytes(mode: :stream, password: password, large_rows: 100))

      st_bad, _out_bad, _err_bad = run_uno_recalc(enc_path, [specs.first], password: "WrongPassword")
      assert_false st_bad.success?

      st_ok, out_ok, err_ok = run_uno_recalc(enc_path, [specs.first], password: password)
      assert_true st_ok.success?, "UNO encrypted Kitchen-Sink failed: #{err_ok}"
      res_ok = JSON.parse(out_ok)
      assert_in_delta KitchenSinkWorkbook.expected_total_sales(large_rows: 100).to_f, res_ok[0]["value"], 1e-6
    end
  end
end
