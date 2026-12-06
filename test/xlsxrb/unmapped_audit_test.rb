# frozen_string_literal: true

require "test_helper"
require "json"
require "tmpdir"
require_relative "../support/unmapped_audit"

class UnmappedAuditTest < Test::Unit::TestCase
  test "scan detects unknown ZIP parts, ext URIs, unknown XML elements, and skips encrypted files" do
    Dir.mktmpdir("xlsxrb_unmapped_audit") do |dir|
      clean_path = File.join(dir, "clean.xlsx")
      Xlsxrb.write(clean_path) do |w|
        w.sheet("Data") { |s| s.row(%w[A B]) }
      end

      encrypted_path = File.join(dir, "encrypted.xlsx")
      Xlsxrb.write(encrypted_path, password: "AuditSecret123", encryption_mode: :agile) do |w|
        w.sheet("Secret") { |s| s.row([1]) }
      end

      custom_path = File.join(dir, "custom_extensions.xlsx")
      entries = Xlsxrb::Ooxml::ZipReader.open(clean_path, &:read_all)
      entries["xl/slicers/slicer1.xml"] = '<?xml version="1.0" encoding="UTF-8"?><slicers/>'
      entries["xl/worksheets/sheet1.xml"] = entries["xl/worksheets/sheet1.xml"].sub(
        "</worksheet>",
        '<futureFeature foo="1"/><extLst><ext uri="{TEST-AUDIT-URI}"><future/></ext></extLst></worksheet>'
      )
      Xlsxrb::Ooxml::ZipWriter.open(custom_path) do |zip|
        entries.each { |name, content| zip.add_entry(name, content) }
      end

      report = Xlsxrb::Audit::UnmappedAudit.scan([dir])

      assert_equal 2, report[:scanned_files]
      assert_equal 1, report[:skipped_encrypted]
      assert_empty report[:errors]

      assert_equal 1, report[:unknown_parts].dig("xl/slicers/slicerN.xml", :count)
      assert_equal [custom_path], report[:unknown_parts].dig("xl/slicers/slicerN.xml", :files)

      assert_equal 1, report[:unknown_ext_uris].dig("{TEST-AUDIT-URI}", :count)
      assert_equal 1, report[:unknown_xml_elements].dig("worksheet/futureFeature", :count)

      md = Xlsxrb::Audit::UnmappedAudit.format_markdown(report)
      assert_includes md, "xl/slicers/slicerN.xml"
      assert_includes md, "{TEST-AUDIT-URI}"
      assert_includes md, "worksheet/futureFeature"
      assert_includes md, "Skipped encrypted files: 1"

      parsed = JSON.parse(Xlsxrb::Audit::UnmappedAudit.format_json(report))
      assert_equal 2, parsed["scanned_files"]
      assert_equal 1, parsed["skipped_encrypted"]
      assert_equal 0, parsed["skipped_regressions"]
      assert_equal 1, parsed.dig("unknown_parts", "xl/slicers/slicerN.xml", "count")
    end
  end

  test "scan skips regressions subdirectories unless explicitly targeted" do
    Dir.mktmpdir("xlsxrb_unmapped_regressions") do |dir|
      clean_path = File.join(dir, "clean.xlsx")
      Xlsxrb.write(clean_path) { |w| w.sheet("Data") { |s| s.row([1]) } }

      regressions_dir = File.join(dir, "regressions")
      Dir.mkdir(regressions_dir)
      File.binwrite(File.join(regressions_dir, "corrupt.xlsx"), "not a zip")

      report = Xlsxrb::Audit::UnmappedAudit.scan([dir])
      assert_equal 1, report[:scanned_files]
      assert_equal 1, report[:skipped_regressions]
      assert_empty report[:errors]
      assert_includes Xlsxrb::Audit::UnmappedAudit.format_markdown(report), "Skipped regression fixtures: 1"

      explicit_report = Xlsxrb::Audit::UnmappedAudit.scan([regressions_dir])
      assert_equal 1, explicit_report[:scanned_files]
      assert_equal 0, explicit_report[:skipped_regressions]
      assert_equal 1, explicit_report[:errors].size
    end
  end

  test "repository fixtures and docs corpus produce zero unmapped findings" do
    corpus = [
      File.expand_path("../fixtures", __dir__),
      File.expand_path("../../vendor/docs", __dir__)
    ].select { |dir| File.directory?(dir) }
    report = Xlsxrb::Audit::UnmappedAudit.scan(corpus)

    assert_operator report[:scanned_files], :>, 0
    assert_empty report[:errors]
    assert_empty report[:unknown_parts]
    assert_empty report[:unknown_ext_uris]
    assert_empty report[:unknown_xml_elements]
    assert_empty report[:element_unmapped]
  end
end
