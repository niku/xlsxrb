# frozen_string_literal: true

require "test_helper"
require "date"
require "json"
require "open3"
require "tmpdir"

# Uses headless LibreOffice Calc via Python UNO as an independent display-string oracle
# comparing `cell.getString()` against `Xlsxrb::NumberFormatter.format`.
class LibreofficeNumberFormatOracleTest < Test::Unit::TestCase
  UNO_DISPLAY_SCRIPT = <<~'PY'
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

    def free_port():
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.bind(("127.0.0.1", 0))
            return s.getsockname()[1]

    def main():
        parser = argparse.ArgumentParser()
        parser.add_argument("--file", required=True)
        parser.add_argument("--specs", required=True)
        args = parser.parse_args()

        specs = json.loads(args.specs)
        port = free_port()
        profile_dir = tempfile.mkdtemp(prefix="lo_numfmt_")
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
            doc = desktop.loadComponentFromURL(
                uno.systemPathToFileUrl(os.path.abspath(args.file)),
                "_blank",
                0,
                (PropertyValue("Hidden", 0, True, 0),),
            )
            if not doc:
                sys.stderr.write("Document loaded as None\n")
                sys.exit(2)

            sheets = doc.getSheets()
            results = []
            for spec in specs:
                sheet = sheets.getByName(spec["sheet"])
                cell = sheet.getCellByPosition(spec["col"], spec["row"])
                results.append(cell.getString())

            doc.close(True)
            print(json.dumps(results))
        finally:
            lo_proc.terminate()
            lo_proc.wait()
            shutil.rmtree(profile_dir, ignore_errors=True)

    if __name__ == "__main__":
        main()
  PY

  DISPLAY_CASES = [
    [1042, "0"],
    [1042, "000000"],
    [-1042, "000000"],
    [1042, "0.00"],
    [1042, "#,##0"],
    [1042.5, "#,##0.00"],
    [-1042.5, "#,##0.00"],
    [1042, "0%"],
    [0.125, "0.00%"],
    [1042, "0.00E+00"],
    [1042, "#,##0;(#,##0)"],
    [-1042, "#,##0;(#,##0)"],
    [1042, "#,##0.00;(#,##0.00)"],
    [-1042, "#,##0.00;(#,##0.00)"],
    [20.51, "\"$\"#,##0.00"],
    [20.51, "$#,##0.00"],
    [1042, "¥#,##0"],
    [20.51, "€#,##0.00"],
    [20.51, "£#,##0.00"],
    [Date.new(2015, 1, 25), "yyyy-mm-dd"],
    [Date.new(2015, 1, 25), "mm-dd-yy"],
    [Date.new(2015, 1, 25), "yyyy/mm/dd"],
    [DateTime.new(2015, 1, 25, 8, 15, 0), "yyyy/mm/dd hh:mm:ss"],
    [DateTime.new(2015, 1, 25, 8, 15, 0), "h:mm"],
    [DateTime.new(2015, 1, 25, 8, 15, 0), "h:mm:ss"],
    [DateTime.new(2015, 1, 25, 8, 15, 0), "h:mm AM/PM"],
    [Date.new(2024, 1, 15), 'yyyy"年"m"月"d"日"'],
    [Date.new(2024, 1, 15), 'yyyy"年"mm"月"dd"日"'],
    [DateTime.new(2024, 1, 15, 8, 5, 0), 'yyyy-mm-dd" at "hh:mm'],
    [Date.new(2024, 1, 15), '[$-411]yyyy"年"m"月"d"日"'],
    [1.5, "[h]:mm:ss"],
    [0.0751, "[hh]:mm:ss"],
    [0.0751, "[m]:ss"],
    [0.0751, "[s]"],
    [1.5 + (0.5 / 86_400.0), "[h]:mm:ss.00"],
    [1.5, '[h]"時間"mm"分"'],
    ["Sample", "@"],
    [true, nil],
    [false, nil]
  ].freeze

  DATE_1904_CASES = [
    [Date.new(2015, 1, 25), "yyyy-mm-dd"],
    [DateTime.new(2024, 6, 1, 14, 30, 5), "yyyy/mm/dd hh:mm:ss"]
  ].freeze

  def uno_available?
    system("which soffice > /dev/null 2>&1") && system("python3 -c 'import uno' > /dev/null 2>&1")
  end

  def require_uno!
    return if uno_available?

    flunk "LibreOffice UNO is required when CI_REQUIRE_LIBREOFFICE=1" if ENV["CI_REQUIRE_LIBREOFFICE"] == "1"

    omit "LibreOffice UNO is not available"
  end

  def run_uno_display(xlsx_path, specs)
    script_file = File.join(File.dirname(xlsx_path), "uno_numfmt_display.py")
    File.write(script_file, UNO_DISPLAY_SCRIPT)

    stdout, stderr, status = Open3.capture3(
      "python3", script_file, "--file", xlsx_path, "--specs", JSON.generate(specs)
    )
    assert(status.success?, "UNO script failed: #{stderr}\n#{stdout}")
    JSON.parse(stdout)
  end

  def verify_display_cases(cases, mode:, date1904: false)
    author_proc = lambda do |wb|
      wb.workbook_properties(date1904: true) if date1904
      cases.each_with_index do |(_, fmt), idx|
        wb.style(:"fmt_#{idx}", number_format: fmt) if fmt
      end
      wb.sheet("Formats") do |s|
        cases.each_with_index do |(val, fmt), idx|
          style_arg = fmt ? [:"fmt_#{idx}"] : nil
          s.row([val], cell_styles: style_arg)
        end
      end
    end

    Dir.mktmpdir do |dir|
      xlsx_path = File.join(dir, "formats_#{mode}_#{date1904 ? "1904" : "1900"}.xlsx")
      case mode
      when :stream
        Xlsxrb.write(xlsx_path, &author_proc)
      when :build
        Xlsxrb.write(xlsx_path, Xlsxrb.build(&author_proc))
      else
        raise ArgumentError, "Unknown mode: #{mode}"
      end

      specs = cases.each_index.map { |row| { sheet: "Formats", row: row, col: 0 } }
      lo_strings = run_uno_display(xlsx_path, specs)

      cases.each_with_index do |(val, fmt), idx|
        expected = Xlsxrb::NumberFormatter.formatted(val, fmt, date1904: date1904)
        assert_equal(
          expected,
          lo_strings[idx],
          "Display mismatch (#{mode}, date1904=#{date1904}) at index #{idx} for format=#{fmt.inspect} value=#{val.inspect}"
        )
      end
    end
  end

  def test_number_formatter_matches_libreoffice_display_strings_in_both_modes
    require_uno!

    verify_display_cases(DISPLAY_CASES, mode: :stream, date1904: false)
    verify_display_cases(DISPLAY_CASES, mode: :build, date1904: false)
    verify_display_cases(DATE_1904_CASES, mode: :stream, date1904: true)
    verify_display_cases(DATE_1904_CASES, mode: :build, date1904: true)
  end
end
