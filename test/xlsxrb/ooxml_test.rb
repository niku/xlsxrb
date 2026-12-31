# frozen_string_literal: true

require "test_helper"
require "stringio"
require "open3"
require "tempfile"

class OoxmlTest < Test::Unit::TestCase
  cover Xlsxrb::Ooxml::XmlBuilder
  cover Xlsxrb::Ooxml::XmlParser::BaseListener
  cover Xlsxrb::Ooxml::SharedStringsParser
  cover Xlsxrb::Ooxml::StylesParser
  cover Xlsxrb::Ooxml::WorkbookParser
  cover Xlsxrb::Ooxml::RelationshipsParser
  # --- ZipReader ---

  test "zip_reader reads entries from a real XLSX created by ZipWriter" do
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("hello.txt", "Hello, World!")
      w.add_entry("nested/file.xml", "<root/>")
    end

    io.rewind
    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    entries = reader.read_all

    assert_equal(2, entries.size)
    assert_equal("Hello, World!", entries["hello.txt"])
    assert_equal("<root/>", entries["nested/file.xml"])
  end

  test "zip_reader read_entry returns nil for missing entry" do
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("a.txt", "data")
    end
    io.rewind

    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    assert_nil(reader.read_entry("nonexistent.txt"))
  end

  test "zip_reader each_entry yields all entries" do
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("one.txt", "1")
      w.add_entry("two.txt", "2")
    end
    io.rewind

    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    names = []
    reader.each_entry { |name, _data| names << name }
    assert_equal(%w[one.txt two.txt], names.sort)
  end

  test "zip_reader each_entry_chunk streams entry uncompressed chunks" do
    io = StringIO.new
    content = "A" * 150_000
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("large.txt", content)
    end
    io.rewind

    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    assert_equal(true, reader.entry?("large.txt"))
    assert_equal(false, reader.entry?("missing.txt"))
    assert_equal(["large.txt"], reader.entry_names)

    chunks = []
    reader.each_entry_chunk("large.txt", chunk_size: 32_768) do |chunk|
      chunks << chunk
    end
    assert_operator chunks.size, :>, 1
    assert_equal(content, chunks.join)

    # Test open_entry_io
    stream = reader.open_entry_io("large.txt")
    part1 = stream.read(5000)
    part2 = stream.read(10_000)
    rest = stream.read
    stream.close
    assert_equal("A" * 5000, part1)
    assert_equal("A" * 10_000, part2)
    assert_equal("A" * (150_000 - 15_000), rest)
  end

  test "zip_reader open_entry_io read(0) returns unfrozen empty string without consuming data" do
    stored_io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(stored_io, compression_level: 0) do |w|
      w.add_entry("stored.txt", "hello")
    end
    deflated_io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(deflated_io, compression_level: 6) do |w|
      w.add_entry("deflated.txt", "world" * 20)
    end

    [
      [stored_io.string, "stored.txt", "hello"],
      [deflated_io.string, "deflated.txt", "world" * 20]
    ].each do |archive_bytes, name, expected|
      reader = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(archive_bytes))

      bin_stream = reader.open_entry_io(name)
      empty_bin = bin_stream.read(0)
      assert_equal("", empty_bin)
      assert_equal(false, empty_bin.frozen?)
      assert_equal(Encoding::BINARY, empty_bin.encoding)
      assert_equal(expected.b, bin_stream.read)
      bin_stream.close

      utf8_stream = reader.open_entry_io(name, encoding: Encoding::UTF_8)
      empty_utf8 = utf8_stream.read(0)
      assert_equal("", empty_utf8)
      assert_equal(false, empty_utf8.frozen?)
      assert_equal(Encoding::UTF_8, empty_utf8.encoding)
      assert_equal(expected, utf8_stream.read)
      utf8_stream.close
    end
  end

  test "zip_reader normalizes Windows backslash path separators" do
    # ZipWriter rejects backslashes, so write the names with slashes and replace them in the
    # local headers and the central directory.
    written = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(written) do |w|
      w.add_entry("xl/workbook.xml", "<workbook/>")
      w.add_entry("xl/worksheets/sheet1.xml", "<worksheet/>")
    end
    io = StringIO.new(written.string.gsub("xl/workbook.xml", "xl\\workbook.xml").gsub("xl/worksheets/sheet1.xml", "xl\\worksheets\\sheet1.xml"))

    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    assert_equal(true, reader.entry?("xl/workbook.xml"))
    assert_equal(true, reader.entry?("xl\\workbook.xml"))
    assert_equal(true, reader.entry?("xl/worksheets/sheet1.xml"))
    assert_equal("<workbook/>", reader.read_entry("xl/workbook.xml"))
    assert_equal("<workbook/>", reader.read_entry("xl\\workbook.xml"))
    assert_equal("<worksheet/>", reader.read_entry("xl/worksheets/sheet1.xml"))

    stream = reader.open_entry_io("xl/workbook.xml")
    assert_equal("<workbook/>", stream.read)
    stream.close

    stream_bs = reader.open_entry_io("xl\\workbook.xml")
    assert_equal("<workbook/>", stream_bs.read)
    stream_bs.close
  end

  test "zip_reader matches part names case-insensitively per ECMA-376 Part 2" do
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("xl/sharedstrings.xml", "<sst/>")
      w.add_entry("xl/STYLES.XML", "<styleSheet/>")
    end
    io.rewind

    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    assert_equal(true, reader.entry?("xl/sharedStrings.xml"))
    assert_equal(true, reader.entry?("xl/sharedstrings.xml"))
    assert_equal(true, reader.entry?("xl/styles.xml"))
    assert_equal(true, reader.entry?("xl/STYLES.XML"))
    assert_equal("<sst/>", reader.read_entry("xl/sharedStrings.xml"))
    assert_equal("<sst/>", reader.read_entry("xl/sharedstrings.xml"))
    assert_equal("<styleSheet/>", reader.read_entry("xl/styles.xml"))
    assert_equal("<styleSheet/>", reader.read_entry("xl/STYLES.XML"))

    stream = reader.open_entry_io("xl/sharedStrings.xml")
    assert_equal("<sst/>", stream.read)
    stream.close
  end

  test "zip_reader normalizes UTF-16LE, UTF-16BE, and UTF-8 BOM encodings to UTF-8" do
    utf16le_content = "\uFEFF<root>UTF16LE Content</root>".encode(Encoding::UTF_16LE)
    utf16be_content = "\uFEFF<root>UTF16BE Content</root>".encode(Encoding::UTF_16BE)
    utf8_bom_content = "\xEF\xBB\xBF<root>UTF8 BOM Content</root>".b

    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_binary_entry("utf16le.xml", utf16le_content.b)
      w.add_binary_entry("utf16be.xml", utf16be_content.b)
      w.add_binary_entry("utf8bom.xml", utf8_bom_content)
    end
    io.rewind

    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    assert_equal("<root>UTF16LE Content</root>", reader.read_entry("utf16le.xml"))
    assert_equal("<root>UTF16BE Content</root>", reader.read_entry("utf16be.xml"))
    assert_equal("<root>UTF8 BOM Content</root>", reader.read_entry("utf8bom.xml"))

    stream_le = reader.open_entry_io("utf16le.xml")
    assert_equal("<root>UTF16LE Content</root>", stream_le.read)
    stream_le.close

    stream_be = reader.open_entry_io("utf16be.xml")
    assert_equal("<root>UTF16BE Content</root>", stream_be.read)
    stream_be.close

    stream_bom = reader.open_entry_io("utf8bom.xml")
    assert_equal("<root>UTF8 BOM Content</root>", stream_bom.read)
    stream_bom.close
  end

  test "zip_reader preserves BOM bytes in non-XML binary entries while normalizing uppercase XML parts" do
    feff = "\xFE\xFF".b
    fffe = "\xFF\xFE\x00\x01".b
    utf8_bom = "\xEF\xBB\xBF\x89PNG".b
    upper_xml = "\uFEFF<root/>".encode(Encoding::UTF_16BE).b

    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_binary_entry("feff.bin", feff)
      w.add_binary_entry("fffe.bin", fffe)
      w.add_binary_entry("utf8bom.bin", utf8_bom)
      w.add_binary_entry("UPPER.XML", upper_xml)
    end
    io.rewind

    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    assert_equal(feff, reader.read_entry("feff.bin").b)
    assert_equal(fffe, reader.read_entry("fffe.bin").b)
    assert_equal(utf8_bom, reader.read_entry("utf8bom.bin").b)
    assert_equal("<root/>", reader.read_entry("UPPER.XML"))

    { "feff.bin" => feff, "fffe.bin" => fffe, "utf8bom.bin" => utf8_bom }.each do |entry_name, expected|
      s = reader.open_entry_io(entry_name)
      assert_equal(expected, s.read.b)
      s.close
    end

    xml_raw_stream = reader.open_entry_io("UPPER.XML", encoding: false)
    assert_equal("<root/>".b, xml_raw_stream.read)
    xml_raw_stream.close
  end

  test "zip_reader streaming yields UTF-8 chunks for XML and rels entries and respects encoding option" do
    xml_data = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><is><t>日本語テスト</t></is></c></row></sheetData></worksheet>"
    txt_data = "plain binary text"

    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("xl/worksheets/sheet1.xml", xml_data)
      w.add_entry("_rels/.rels", "<Relationships/>")
      w.add_entry("data.txt", txt_data)
    end
    io.rewind

    reader = Xlsxrb::Ooxml::ZipReader.new(io)

    # XML entries default to UTF-8
    stream = reader.open_entry_io("xl/worksheets/sheet1.xml")
    chunk = stream.read
    assert_equal(Encoding::UTF_8, chunk.encoding)
    assert_match(/日本語/, chunk)
    stream.close

    # each_entry_chunk defaults to UTF-8 for XML
    chunks = []
    reader.each_entry_chunk("xl/worksheets/sheet1.xml", chunk_size: 32) do |c|
      assert_equal(Encoding::UTF_8, c.encoding)
      chunks << c
    end
    assert_equal(xml_data, chunks.join)

    # .rels defaults to UTF-8
    rels_stream = reader.open_entry_io("_rels/.rels")
    assert_equal(Encoding::UTF_8, rels_stream.read.encoding)
    rels_stream.close

    # Non-XML defaults to binary (ASCII-8BIT)
    txt_stream = reader.open_entry_io("data.txt")
    assert_equal(Encoding::ASCII_8BIT, txt_stream.read.encoding)
    txt_stream.close

    # Explicit encoding option can override
    raw_xml_stream = reader.open_entry_io("xl/worksheets/sheet1.xml", encoding: false)
    assert_equal(Encoding::ASCII_8BIT, raw_xml_stream.read.encoding)
    raw_xml_stream.close

    custom_txt_stream = reader.open_entry_io("data.txt", encoding: "UTF-8")
    assert_equal(Encoding::UTF_8, custom_txt_stream.read.encoding)
    custom_txt_stream.close
  end

  test "EntryStreamIO#read with byte length slices exact bytes on UTF-8 stream" do
    data = "日本語" * 20
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("test.xml", data)
    end
    io.rewind

    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    stream = reader.open_entry_io("test.xml", encoding: Encoding::UTF_8)
    part = stream.read(18)
    assert_equal(18, part.bytesize)
    assert_equal(6, part.chars.size)
    assert_equal("日本語日本語", part)
    stream.close
  end

  # --- ZipWriter ---

  test "zip_writer creates valid ZIP with entries" do
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("test.txt", "content")
    end

    data = io.string
    assert_equal([0x50, 0x4B, 0x03, 0x04], data.bytes[0..3])
  end

  test "zip_writer streaming entry write" do
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.start_entry("stream.txt")
      w.write_data("Hello ")
      w.write_data("World!")
      w.finish_entry
    end

    io.rewind
    reader = Xlsxrb::Ooxml::ZipReader.new(io)
    assert_equal("Hello World!", reader.read_entry("stream.txt"))
  end

  test "zip_writer copy_raw_entry and zip_reader copy_to_writer preserves payload and metadata" do
    io1 = StringIO.new
    binary_data = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR".b * 20
    Xlsxrb::Ooxml::ZipWriter.open(io1) do |w|
      w.add_entry("text.txt", "Original text content")
      w.add_binary_entry("image.png", binary_data)
    end

    reader1 = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(io1.string))
    io2 = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io2) do |w|
      reader1.copy_to_writer("text.txt", w)
      reader1.copy_to_writer("image.png", w)
    end

    reader2 = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(io2.string))
    assert_equal("Original text content", reader2.read_entry("text.txt"))
    assert_equal(binary_data, reader2.read_entry("image.png").b)

    # Validate catalog metadata parity
    e1 = reader1.entry_catalog["image.png"]
    e2 = reader2.entry_catalog["image.png"]
    assert_equal(e1.crc32, e2.crc32)
    assert_equal(e1.compressed_size, e2.compressed_size)
    assert_equal(e1.uncompressed_size, e2.uncompressed_size)
    assert_equal(e1.method, e2.method)
  end

  test "zip_writer keeps plain ZIP records below the ZIP64 limits" do
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("a.txt", "plain")
      w.start_entry("b.txt")
      w.write_data("streamed")
      w.finish_entry
    end

    data = io.string.b
    assert_nil(data.index("PK\x06\x06".b))
    assert_nil(data.index("PK\x06\x07".b))
    assert_equal(20, data.byteslice(4, 2).unpack1("v"))
    cd = data.index("PK\x01\x02".b)
    assert_equal([20, 20], data.byteslice(cd + 4, 4).unpack("vv"))
    assert_equal(0, data.byteslice(cd + 30, 2).unpack1("v")) # no extra field
  end

  test "zip_writer declares streamed entries on unseekable output as ZIP64 up front" do
    content = "<a>streamed</a>"
    buf = +"".b
    sink = Object.new
    sink.define_singleton_method(:write) do |d|
      buf << d.b
      d.bytesize
    end
    w = Xlsxrb::Ooxml::ZipWriter.new(sink)
    w.start_entry("streamed.xml")
    w.write_data(content)
    w.finish_entry
    w.add_entry("plain.txt", "plain")
    w.close

    # Local header: version needed 4.5, bit 3, zero CRC and sizes
    assert_equal([45, 8], buf.byteslice(4, 4).unpack("vv"))
    assert_equal([0, 0, 0], buf.byteslice(14, 12).unpack("VVV"))
    # Data descriptor with 8-byte sizes
    desc = buf.index("PK\x07\x08".b)
    crc, csize, usize = buf.byteslice(desc + 4, 20).unpack("VQ<Q<")
    assert_equal([Zlib.crc32(content), content.bytesize], [crc, usize])
    # Central directory: the streamed entry lists both sizes in a ZIP64 extra field
    cd = buf.index("PK\x01\x02".b)
    assert_equal([45, 45, 8], buf.byteslice(cd + 4, 6).unpack("vvv"))
    assert_equal([0xFFFF_FFFF, 0xFFFF_FFFF], buf.byteslice(cd + 20, 8).unpack("VV"))
    assert_equal([1, 16, usize, csize], buf.byteslice(cd + 46 + "streamed.xml".bytesize, 20).unpack("vvQ<Q<"))
    # Entries whose size is known up front, and the archive end, stay plain ZIP
    cd2 = buf.index("PK\x01\x02".b, cd + 4)
    assert_equal([20, 20, 0], buf.byteslice(cd2 + 4, 6).unpack("vvv"))
    assert_nil(buf.index("PK\x06\x06".b))

    reader = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(buf))
    assert_equal(content, reader.read_entry("streamed.xml"))
    assert_equal("plain", reader.read_entry("plain.txt"))
    assert_external_zip_test(buf)

    # Without a central directory, the local header walk skips the 8-byte data descriptor
    fallback = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(buf.byteslice(0, cd)))
    assert_equal(content, fallback.read_entry("streamed.xml"))
    assert_equal("plain", fallback.read_entry("plain.txt"))
  end

  test "Xlsxrb.write to unseekable output reads back" do
    buf = +"".b
    sink = Object.new
    sink.define_singleton_method(:write) do |d|
      buf << d.b
      d.bytesize
    end
    Xlsxrb.write(sink) do |w|
      w.sheet("Data") { |s| 50.times { |i| s.row(["row #{i}", i, i * 1.5]) } }
    end

    rows = Xlsxrb.load(StringIO.new(buf)).sheets.first.rows.map { |r| r.cells.map(&:value) }
    assert_equal(50, rows.size)
    assert_equal(["row 49", 49, 73.5], rows.last)
    assert_external_zip_test(buf)
  end

  test "zip_writer writes ZIP64 records for sizes and offsets at or above the limit" do
    payload = "<row>#{"x" * 200}</row>" * 50
    binary = Random.new(1).bytes(300)
    copy_source = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(copy_source) { |w| w.add_binary_entry("copied.bin", binary) }
    source_reader = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(copy_source.string))

    seekable = StringIO.new
    unseekable_buf = +"".b
    unseekable = Object.new
    unseekable.define_singleton_method(:write) do |d|
      unseekable_buf << d.b
      d.bytesize
    end

    [seekable, unseekable].each do |out|
      w = Xlsxrb::Ooxml::ZipWriter.new(out)
      # Lower the threshold so that a small archive takes every ZIP64 path.
      w.instance_variable_set(:@zip64_limit, 100)
      w.add_entry("raw.xml", payload)
      w.start_entry("streamed.xml")
      payload.each_char.each_slice(1000) { |chunk| w.write_data(chunk.join) }
      w.finish_entry
      source_reader.copy_to_writer("copied.bin", w)
      w.close
    end

    [seekable.string.b, unseekable_buf].each do |data|
      assert_not_nil(data.index("PK\x06\x06".b), "ZIP64 end of central directory record")
      assert_not_nil(data.index("PK\x06\x07".b), "ZIP64 end of central directory locator")
      eocd = data.rindex("PK\x05\x06".b)
      assert_equal([3, 3, 0xFFFF_FFFF, 0xFFFF_FFFF], data.byteslice(eocd + 8, 12).unpack("vvVV"))

      reader = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data))
      assert_not_nil(reader.send(:parse_catalog_from_central_directory, StringIO.new(data)))
      assert_equal(payload, reader.read_entry("raw.xml"))
      assert_equal(payload, reader.read_entry("streamed.xml"))
      assert_equal(binary, reader.read_entry("copied.bin").b)
      assert_equal(payload.bytesize, reader.entry_catalog["streamed.xml"].uncompressed_size)
      assert_external_zip_test(data)
    end
  end

  test "zip_writer sets UTF-8 general purpose bit 11 for non-ASCII entry names" do
    require "zip"
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("ascii.txt", "a")
      w.add_entry("日本語.txt", "raw_utf8")
      w.start_entry("stream_📝.txt")
      w.write_data("streamed_utf8")
      w.finish_entry
    end

    data = io.string.b
    # ASCII entry keeps gp_flag = 0; UTF-8 entries set bit 11 (0x0800) in central directory
    cd_ascii = data.index("PK\x01\x02".b)
    cd_utf8 = data.index("PK\x01\x02".b, cd_ascii + 4)
    cd_stream = data.index("PK\x01\x02".b, cd_utf8 + 4)
    assert_equal(0, data.byteslice(cd_ascii + 8, 2).unpack1("v"))
    assert_equal(0x0800, data.byteslice(cd_utf8 + 8, 2).unpack1("v"))
    assert_equal(0x0800, data.byteslice(cd_stream + 8, 2).unpack1("v"))

    Zip::File.open_buffer(StringIO.new(data)) do |zf|
      assert_equal(["ascii.txt", "日本語.txt", "stream_📝.txt"], zf.entries.map { |e| e.name.dup.force_encoding("UTF-8") })
      assert_equal([0, 0x0800, 0x0800], zf.entries.map { |e| e.gp_flags & 0x0800 })
      assert_equal("raw_utf8", zf.read("日本語.txt".b))
      assert_equal("streamed_utf8", zf.read("stream_📝.txt".b))
    end
  end

  test "zip_reader parses ZIP64 extra fields in central directory and local headers" do
    filename = "test.txt"
    payload = "Hello ZIP64!"
    crc = Zlib.crc32(payload)
    u_size = 5_000_000_000
    c_size = 4_000_000_000
    local_offset = 0

    # Local extra
    local_extra = [1, 16, u_size, c_size].pack("vvQ<Q<")
    local_hdr = "PK\x03\x04#{[45, 0, 0, 0, 0, crc, 0xFFFF_FFFF, 0xFFFF_FFFF, filename.bytesize, local_extra.bytesize].pack("vvvvvVVVvv")}#{filename}#{local_extra}"

    # Central Directory extra
    cd_extra = [1, 24, u_size, c_size, local_offset].pack("vvQ<Q<Q<")
    cd_hdr = "PK\x01\x02#{[45, 45, 0, 0, 0, 0, crc, 0xFFFF_FFFF, 0xFFFF_FFFF, filename.bytesize, cd_extra.bytesize, 0, 0, 0, 0, 0xFFFF_FFFF].pack("vvvvvvVVVvvvvvVV")}#{filename}#{cd_extra}"

    cd_offset = local_hdr.bytesize + payload.bytesize
    cd_size = cd_hdr.bytesize
    eocd = "PK\x05\x06#{[0, 0, 1, 1, cd_size, cd_offset, 0].pack("vvvvVVv")}"

    buf = local_hdr + payload + cd_hdr + eocd
    reader = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(buf))
    entry = reader.entry_catalog["test.txt"]

    assert_equal u_size, entry.uncompressed_size
    assert_equal c_size, entry.compressed_size
    assert_equal local_offset, entry.local_header_offset

    # Local header fallback test
    local_extra_fallback = [1, 16, payload.bytesize, payload.bytesize].pack("vvQ<Q<")
    local_hdr_fallback = "PK\x03\x04#{[45, 0, 0, 0, 0, crc, 0xFFFF_FFFF, 0xFFFF_FFFF, filename.bytesize, local_extra_fallback.bytesize].pack("vvvvvVVVvv")}#{filename}#{local_extra_fallback}"
    reader_fallback = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(local_hdr_fallback + payload))
    entry_fallback = reader_fallback.entry_catalog["test.txt"]

    assert_equal payload.bytesize, entry_fallback.uncompressed_size
    assert_equal payload.bytesize, entry_fallback.compressed_size
    assert_equal payload, reader_fallback.read_entry("test.txt")
  end

  test "zip_reader scrubs invalid UTF-8 bytes in entry names during catalog lookup" do
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      w.add_entry("xl/aa.xml", "<ok/>")
    end
    bytes = io.string.b.gsub("xl/aa.xml".b, "xl/\xFFa.xml".b)

    reader = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes))
    assert_equal(["xl/\uFFFDa.xml"], reader.entry_names)
    assert_true(reader.entry_names.all?(&:valid_encoding?))
    assert_equal(false, reader.entry?("xl/workbook.xml"))
    assert_raise(Xlsxrb::ParseError) { Xlsxrb.load(StringIO.new(bytes)) }
  ensure
    reader&.close
  end

  # --- XmlBuilder ---

  test "xml_builder builds XML with tags and attributes" do
    io = StringIO.new
    b = Xlsxrb::Ooxml::XmlBuilder.new(io)
    b.declaration
    b.tag("root", { xmlns: "http://example.com" }) do |_|
      b.tag("child", { id: "1" }) { |_| b.text("hello") }
      b.empty_tag("empty", { flag: "true" })
    end

    xml = io.string
    assert_include(xml, '<?xml version="1.0"')
    assert_include(xml, '<root xmlns="http://example.com">')
    assert_include(xml, '<child id="1">hello</child>')
    assert_include(xml, '<empty flag="true"/>')
    assert_include(xml, "</root>")
  end

  test "xml_builder escapes special characters in text and attributes" do
    io = StringIO.new
    b = Xlsxrb::Ooxml::XmlBuilder.new(io)
    attrs = { nil_before: nil, quote: 'He said "Hello" & smiled', nil_middle: nil, valid: "yes", nil_after: nil }
    b.tag("t", attrs) do |_|
      b.text("Tom & Jerry's <Great \"Show\">")
    end

    expected = '<t quote="He said &quot;Hello&quot; &amp; smiled" valid="yes">Tom &amp; Jerry&apos;s &lt;Great &quot;Show&quot;&gt;</t>'
    assert_equal(expected, io.string)
    assert_equal(expected, b.to_s)
  end

  test "XmlBuilder names a text with bytes that are no characters" do
    builder = Xlsxrb::Ooxml::XmlBuilder
    text = "a\xFF#{"b" * 70}"
    message = "The text #{text[0, 60].inspect} has bytes that are no characters in UTF-8"
    [builder.method(:escape), builder.method(:encode_xstring), builder.method(:valid_text!)].each { |call| assert_raise(ArgumentError.new(message)) { call.call(text) } }
    assert_same(message, builder.valid_text!(message))
  end

  test "XmlBuilder.escape correctly escapes XML special characters" do
    assert_equal("Tom &amp; Jerry", Xlsxrb::Ooxml::XmlBuilder.escape("Tom & Jerry"))
    assert_equal("&lt;tag&gt;", Xlsxrb::Ooxml::XmlBuilder.escape("<tag>"))
    assert_equal("&quot;quote&quot; and &apos;single&apos;", Xlsxrb::Ooxml::XmlBuilder.escape('"quote" and \'single\''))
    plain = "no_special_chars"
    assert_same(plain, Xlsxrb::Ooxml::XmlBuilder.escape(plain))
    assert_equal("123", Xlsxrb::Ooxml::XmlBuilder.escape(123))
    empty = ""
    assert_same(empty, Xlsxrb::Ooxml::XmlBuilder.escape(empty))
  end

  test "XmlBuilder.escape gives text of another encoding in UTF-8" do
    escape = Xlsxrb::Ooxml::XmlBuilder.method(:escape)
    [Encoding::Shift_JIS, Encoding::UTF_16LE].each { |encoding| assert_equal("表&amp;B", escape.call("表&B".encode(encoding))) }
    assert_equal("表&amp;B", escape.call("表&B".b))
    assert_equal(Encoding::UTF_8, escape.call("表".b).encoding)
  end

  test "XmlBuilder.escape raises for characters that XML 1.0 cannot hold" do
    escape = Xlsxrb::Ooxml::XmlBuilder.method(:escape)
    codepoints = ->(*points) { points.pack("U*") }

    { "a\u0001b" => 1, "a&\u001Fb" => 0x1F, "日<\x01".b => 1, "a\u0001".encode("UTF-16LE") => 1 }.merge([0x00, 0x08, 0x0B, 0x0C, 0x0E, 0xFFFE, 0xFFFF].to_h { |code| [codepoints.call(code), code] }).each do |text, code|
      error = assert_raise(ArgumentError, text.inspect) { escape.call(text) }
      assert_match(/ has U\+#{format("%04X", code)}, which XML cannot hold; leave it out\z/, error.message)
    end

    kept = codepoints.call(0x09, 0x0A, 0x0D, 0x20, 0x7F, 0xD7FF, 0xE000, 0xFFFD, 0x10000, 0x10FFFF)
    assert_same(kept, escape.call(kept))

    # Text of another encoding is converted, and binary text is taken as UTF-8.
    assert_equal("日&lt;", escape.call("日<".b))
    assert_equal("日&lt;", escape.call("日<".encode("Shift_JIS")))
    assert_raise(ArgumentError) { escape.call("a\xFF".b) }
  end

  test "XmlBuilder.encode_xstring encodes text that unescape would change" do
    encode = ->(text) { Xlsxrb::Ooxml::XmlBuilder.encode_xstring(text) }
    plain = "no_x_sequences_x12_ or _X0041_ here"
    assert_same(plain, encode.call(plain))
    empty = ""
    assert_same(empty, encode.call(empty))

    # An underscore that starts _xHHHH_ (lowercase x, four hex digits, closing underscore).
    assert_equal("_x005F_x0041_", encode.call("_x0041_"))
    assert_equal("a_x005F_x00ff_b", encode.call("a_x00ff_b"))
    assert_equal("__x005F_xABCD_", encode.call("__xABCD_"))
    assert_equal("_x005F_x005f_", encode.call("_x005f_"))
    assert_equal("_x004_", encode.call("_x004_"))
    assert_equal("_x00412_", encode.call("_x00412_"))
    assert_equal("_x004g_", encode.call("_x004g_"))
    assert_equal("x0041_", encode.call("x0041_"))

    # Characters XML 1.0 cannot hold, as four uppercase hex digits.
    assert_equal("a_x0001_b", encode.call("a\u0001b"))
    assert_equal("_x0000__x001F_", encode.call("\u0000\u001F"))
    assert_equal("_x000B__x000C_", encode.call("\u000B\u000C"))
    assert_equal("a_xFFFE__xFFFF_", encode.call("a￾￿"))
    kept = "tab\tline\nreturn\rあ\u{1F600}퟿�"
    assert_same(kept, encode.call(kept))

    %W[_x0041_ a\u0001b x_x005f_y \u0000￾ _x0041_\u0002].each do |text|
      assert_equal(text, Xlsxrb::Ooxml::XmlBuilder.unescape(encode.call(text)))
    end
  end

  test "XmlBuilder.unescape correctly unescapes XML entities" do
    assert_equal("Tom & Jerry", Xlsxrb::Ooxml::XmlBuilder.unescape("Tom &amp; Jerry"))
    assert_equal("<tag>", Xlsxrb::Ooxml::XmlBuilder.unescape("&lt;tag&gt;"))
    assert_equal('"quote" and \'single\'', Xlsxrb::Ooxml::XmlBuilder.unescape("&quot;quote&quot; and &apos;single&apos;"))
    plain = "no_special_chars"
    assert_same(plain, Xlsxrb::Ooxml::XmlBuilder.unescape(plain))
    assert_equal("123", Xlsxrb::Ooxml::XmlBuilder.unescape(123))
    empty = ""
    assert_same(empty, Xlsxrb::Ooxml::XmlBuilder.unescape(empty))
    assert_equal("&unknown;", Xlsxrb::Ooxml::XmlBuilder.unescape("&unknown;"))
    assert_equal("a &# b", Xlsxrb::Ooxml::XmlBuilder.unescape("a &# b"))

    # Decimal entities
    assert_equal("ABC", Xlsxrb::Ooxml::XmlBuilder.unescape("&#65;&#66;&#67;"))
    assert_equal("A", Xlsxrb::Ooxml::XmlBuilder.unescape("&#65;"))

    # Hexadecimal entities (lowercase, uppercase, multibyte)
    assert_equal("ABC", Xlsxrb::Ooxml::XmlBuilder.unescape("&#x41;&#x42;&#x43;"))
    assert_equal("a", Xlsxrb::Ooxml::XmlBuilder.unescape("&#x61;"))
    assert_equal("\x10", Xlsxrb::Ooxml::XmlBuilder.unescape("&#x10;"))
    emoji = Xlsxrb::Ooxml::XmlBuilder.unescape("&#x1F600;")
    assert_equal("😀", emoji)
    assert_equal(Encoding::UTF_8, emoji.encoding)

    # Out of range codepoints (RangeError rescued to match string)
    assert_equal("&#9999999999;", Xlsxrb::Ooxml::XmlBuilder.unescape("&#9999999999;"))
    assert_equal("&#xFFFFFFFFF;", Xlsxrb::Ooxml::XmlBuilder.unescape("&#xFFFFFFFFF;"))

    # Mixed entities and text
    assert_equal("Hello <World> & 😀!", Xlsxrb::Ooxml::XmlBuilder.unescape("Hello &lt;World&gt; &amp; &#x1F600;!"))

    # Each entity is decoded once: the output of one is not the start of another.
    assert_equal("&lt;", Xlsxrb::Ooxml::XmlBuilder.unescape("&amp;lt;"))
    assert_equal("&#60;", Xlsxrb::Ooxml::XmlBuilder.unescape("&amp;#60;"))
    assert_equal("&#x3C;", Xlsxrb::Ooxml::XmlBuilder.unescape("&amp;#x3C;"))
    assert_equal("&lt;", Xlsxrb::Ooxml::XmlBuilder.unescape("&#38;lt;"))
    assert_equal("&#60;", Xlsxrb::Ooxml::XmlBuilder.unescape("&#38;#60;"))
    assert_equal("&amp;<A", Xlsxrb::Ooxml::XmlBuilder.unescape("&amp;amp;&lt;&#65;"))
    assert_equal("&#xD800;", Xlsxrb::Ooxml::XmlBuilder.unescape("&#xD800;"))

    # ISO/IEC 29500-1 ST_Xstring (_xHHHH_) escape sequences
    assert_equal("\r", Xlsxrb::Ooxml::XmlBuilder.unescape("_x000D_"))
    assert_equal("\n", Xlsxrb::Ooxml::XmlBuilder.unescape("_x000A_"))
    assert_equal("\t", Xlsxrb::Ooxml::XmlBuilder.unescape("_x0009_"))
    assert_equal(" ", Xlsxrb::Ooxml::XmlBuilder.unescape("_x0020_"))
    assert_equal("ABC", Xlsxrb::Ooxml::XmlBuilder.unescape("_x0041__x0042__x0043_"))
    assert_equal("abc", Xlsxrb::Ooxml::XmlBuilder.unescape("_x0061__x0062__x0063_"))
    assert_equal("_x000D_", Xlsxrb::Ooxml::XmlBuilder.unescape("_x005F_x000D_"))
    assert_equal("Line 1\rLine 2", Xlsxrb::Ooxml::XmlBuilder.unescape("Line 1_x000D_Line 2"))
    assert_equal("AT&T\rLine", Xlsxrb::Ooxml::XmlBuilder.unescape("AT&amp;T_x000D_Line"))
    assert_equal("_xZZZZ_", Xlsxrb::Ooxml::XmlBuilder.unescape("_xZZZZ_"))
    assert_equal("_x12_", Xlsxrb::Ooxml::XmlBuilder.unescape("_x12_"))
    assert_equal("_x12345_", Xlsxrb::Ooxml::XmlBuilder.unescape("_x12345_"))
    assert_equal("あ", Xlsxrb::Ooxml::XmlBuilder.unescape("_x3042_"))
    assert_equal("_xD800_", Xlsxrb::Ooxml::XmlBuilder.unescape("_xD800_"))

    # WorksheetParser.decode_xml_entities delegation
    assert_equal("Tom & Jerry", Xlsxrb::Ooxml::WorksheetParser.decode_xml_entities("Tom &amp; Jerry"))
    assert_equal("Tom\rJerry", Xlsxrb::Ooxml::WorksheetParser.decode_xml_entities("Tom_x000D_Jerry"))
    assert_equal("Tom\nJerry", Xlsxrb::Ooxml::WorksheetParser.normalize_text("Tom_x000D_Jerry"))
  end

  test "xml_builder method chaining with declaration and tags" do
    io = StringIO.new
    b = Xlsxrb::Ooxml::XmlBuilder.new(io)
    ret = b.declaration.open_tag("item", { id: 1 }).text("chained").close_tag("item")
    assert_same(b, ret)
    assert_equal(%(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<item id="1">chained</item>), io.string)
  end

  test "xml_builder tag without block emits empty_tag and handles raw" do
    io = StringIO.new
    b = Xlsxrb::Ooxml::XmlBuilder.new(io)
    b.tag("col", { min: 1, max: 2 })
    b.raw("<raw>unescaped & content</raw>")

    assert_equal('<col min="1" max="2"/><raw>unescaped & content</raw>', io.string)
  end

  test "xml_builder write_unmapped restores unknown elements" do
    io = StringIO.new
    b = Xlsxrb::Ooxml::XmlBuilder.new(io)
    node = { tag: "custom", attrs: { "val" => "42" }, children: [], text: "data" }
    b.write_unmapped(node)

    assert_equal('<custom val="42">data</custom>', io.string)

    # Empty text and empty children produces empty tag
    io_empty = StringIO.new
    b_empty = Xlsxrb::Ooxml::XmlBuilder.new(io_empty)
    b_empty.write_unmapped({ tag: "empty_node", attrs: { "a" => "b" }, children: [], text: "" })
    assert_equal('<empty_node a="b"/>', io_empty.string)

    # Non-hash or missing tag does nothing
    io_noop = StringIO.new
    b_noop = Xlsxrb::Ooxml::XmlBuilder.new(io_noop)
    b_noop.write_unmapped(nil)
    b_noop.write_unmapped("invalid")
    b_noop.write_unmapped({})
    assert_equal("", io_noop.string)
  end

  test "xml_builder build, plain declaration, text_tag, and xstring_text" do
    plain = Xlsxrb::Ooxml::XmlBuilder.build(declaration: :plain) do |b|
      assert_same(b, b.text_tag("t", "a & b", { id: 1 }))
      b.text_tag("u", "plain")
    end
    assert_equal('<?xml version="1.0" encoding="UTF-8"?><t id="1">a &amp; b</t><u>plain</u>', plain)

    standalone = Xlsxrb::Ooxml::XmlBuilder.build(declaration: :standalone) do |b|
      b.empty_tag("root")
    end
    assert_equal(%(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<root/>), standalone)

    fragment = Xlsxrb::Ooxml::XmlBuilder.build do |b|
      assert_same(b, b.xstring_text("_x0001_&\u0001<"))
      bin = "caf\xC3\xA9\x01<".b.freeze
      b.xstring_text(bin)
      assert_equal(Encoding::BINARY, bin.encoding)
      b.xstring_text(123)
    end
    assert_equal("_x005F_x0001_&amp;_x0001_&lt;café_x0001_&lt;123", fragment)
  end

  test "xml_builder asks to keep the white space at the start and the end of a text" do
    builder = Xlsxrb::Ooxml::XmlBuilder
    plain = ["", "a", "!a!", "a b", "a\nb", "\u00A0a\u00A0", "\u3000a\u3000", "_x0001_"]
    outer = [" ", " a", "\na", "\ta", "\ra", "a ", "a\n", "a\t", "a\r"]
    plain.each do |text|
      assert_equal([false, {}, "<t>"], [builder.outer_space?(text), builder.space_attrs(text), builder.text_start_tag(text)], text.inspect)
    end
    outer.each do |text|
      assert_equal([true, { "xml:space": "preserve" }, '<t xml:space="preserve">'],
                   [builder.outer_space?(text), builder.space_attrs(text), builder.text_start_tag(text)], text.inspect)
    end

    xml = builder.build do |b|
      assert_same(b, b.xstring_tag("t", " a & _x0041_"))
      b.xstring_tag("t", "a")
      b.xstring_tag("t", 1)
      b.xstring_tag("t", nil)
    end
    assert_equal('<t xml:space="preserve"> a &amp; _x005F_x0041_</t><t>a</t><t>1</t><t></t>', xml)
  end

  # --- XmlParser::BaseListener ---

  test "base_listener captures unknown elements as nested unmapped_data trees" do
    listener_class = Class.new(Xlsxrb::Ooxml::XmlParser::BaseListener) do
      def recognized_tag?(_uri, localname, _qname)
        %w[root known].include?(localname)
      end
    end

    xml = <<~XML
      <root>
        <known id="1">Known Text</known>
        <extLst version="1.0">
          <ext uri="{1234}">
            <customFeature enabled="true">Feature Value</customFeature>
          </ext>
        </extLst>
      </root>
    XML

    listener = listener_class.new
    Xlsxrb::Ooxml::XmlParser.parse(xml, listener)

    unmapped = listener.unmapped_data
    assert_operator unmapped.size, :>=, 1
    ext_node = unmapped.find { |n| n[:tag] == "extLst" }
    assert_not_nil ext_node
    assert_equal({ "version" => "1.0" }, ext_node[:attrs])
    assert_equal(1, ext_node[:children].size)

    child = ext_node[:children].first
    assert_equal("ext", child[:tag])
    assert_equal({ "uri" => "{1234}" }, child[:attrs])
    assert_equal(1, child[:children].size)

    grandchild = child[:children].first
    assert_equal("customFeature", grandchild[:tag])
    assert_equal("Feature Value", grandchild[:text])
  end

  test "xml_parser parse_listeners broadcasts one pass and enforces element depth limit" do
    listener_class = Class.new do
      attr_reader :events

      def initialize(stop_tag)
        @stop_tag = stop_tag
        @events = []
      end

      def start_element(_uri, localname, _qname, attrs)
        @events << [:start, localname, attrs.dup]
      end

      def characters(text)
        @events << [:chars, text] unless text.strip.empty?
      end

      def end_element(_uri, localname, _qname)
        @events << [:end, localname] if localname == @stop_tag
      end
    end

    xml = %(<root><item label="A &amp; B">hello<![CDATA[raw & <data>]]></item></root>)
    l1 = listener_class.new("item")
    l2 = listener_class.new("root")

    Xlsxrb::Ooxml::XmlParser.parse_listeners(xml, [l1, l2])

    expected_shared = [
      [:start, "root", {}],
      [:start, "item", { "label" => "A & B" }],
      [:chars, "hello"],
      [:chars, "raw & <data>"]
    ]
    assert_equal(expected_shared + [[:end, "item"]], l1.events)
    assert_equal(expected_shared + [[:end, "root"]], l2.events)

    assert_nothing_raised do
      Xlsxrb::Ooxml::XmlParser.parse_listeners(xml, [])
    end

    deep_xml = +"<a>" * 300
    deep_xml << ("</a>" * 300)
    assert_raise(Xlsxrb::ParseError) do
      Xlsxrb::Ooxml::XmlParser.parse_listeners(deep_xml, [l1, l2])
    end
  end

  test "xml_parser wraps unknown XML declaration encoding errors as ParseError" do
    listener = Xlsxrb::Ooxml::XmlParser::BaseListener.new
    assert_raise(Xlsxrb::ParseError) do
      Xlsxrb::Ooxml::XmlParser.parse('<?xml version="1.0" encoding="TF-8"?><root/>', listener)
    end
    assert_raise(Xlsxrb::ParseError) do
      Xlsxrb::Ooxml::XmlParser.parse(+'<?xml version="1.0" encoding="UTF-16LE"?><root>a</root>'.b, listener)
    end
  end

  # --- SharedStringsParser ---

  test "shared_strings_parser parses shared strings" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">
        <si><t>Hello</t></si>
        <si><t>World</t></si>
        <si><t>Test</t></si>
      </sst>
    XML

    strings = Xlsxrb::Ooxml::SharedStringsParser.parse(xml)
    assert_equal(%w[Hello World Test], strings)
  end

  test "shared_strings_parser returns empty array for nil input" do
    assert_equal([], Xlsxrb::Ooxml::SharedStringsParser.parse(nil))
  end

  test "shared_strings_parser handles rich text" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
        <si><r><t>Hello </t></r><r><t>World</t></r></si>
      </sst>
    XML

    strings = Xlsxrb::Ooxml::SharedStringsParser.parse(xml)
    assert_equal(1, strings.size)
    assert_instance_of(Xlsxrb::Elements::RichText, strings[0])
    assert_equal("Hello World", strings[0].to_s)
    assert_equal(2, strings[0].runs.size)
  end

  test "shared_strings_parser decodes XML entities and handles self-closing tags" do
    xml = <<~XML
      <sst>
        <si><t>A &amp; B &lt; C &gt; &quot;D&quot; &apos;E&apos;</t></si>
        <si/>
        <si><t/></si>
        <si></si>
      </sst>
    XML

    strings = Xlsxrb::Ooxml::SharedStringsParser.parse(xml)
    assert_equal(["A & B < C > \"D\" 'E'", "", "", ""], strings)
  end

  test "shared_strings_parser decodes ST_Xstring _xHHHH_ sequences and normalizes newlines" do
    xml = <<~XML
      <sst>
        <si><t>Line1_x000D_\nLine2</t></si>
        <si><t>Line1_x000D_Line2</t></si>
        <si><t>Literal_x005F_x000D_Escaped</t></si>
        <si><r><t>Run1_x000D_</t></r><r><t>Run2</t></r></si>
      </sst>
    XML

    strings = Xlsxrb::Ooxml::SharedStringsParser.parse(xml)
    assert_instance_of(Xlsxrb::Elements::RichText, strings[3])
    assert_equal(%W[Line1\nLine2 Line1\nLine2 Literal_x000D_Escaped Run1\nRun2], strings.map(&:to_s))
  end

  test "shared_strings_parser handles self-closing sst and empty inputs" do
    assert_equal([], Xlsxrb::Ooxml::SharedStringsParser.parse("<sst/>"))
    assert_equal([], Xlsxrb::Ooxml::SharedStringsParser.parse("<sst></sst>"))
    assert_equal([], Xlsxrb::Ooxml::SharedStringsParser.parse(""))
    assert_equal([], Xlsxrb::Ooxml::SharedStringsParser.parse(nil))
  end

  test "shared_strings_parser and worksheet_parser scrub invalid UTF-8 bytes before unescaping" do
    sst_xml = +"<sst><si><t>A\xFF&amp;B\r\nC</t></si><si><r><t>R1\xFF</t></r><r><t>R2&amp;ok</t></r></si></sst>".b
    strings = Xlsxrb::Ooxml::SharedStringsParser.parse(sst_xml)
    assert_equal(["A\uFFFD&B\nC", "R1\uFFFDR2&ok"], strings.map(&:to_s))
    assert_instance_of(String, strings[0])
    assert_instance_of(Xlsxrb::Elements::RichText, strings[1])
    assert_true(strings.all? { |s| s.to_s.valid_encoding? })

    ws_xml = +"<worksheet><sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>X\xFF&amp;Y\r\nZ</t></is></c></row></sheetData></worksheet>".b
    rows = Xlsxrb::Ooxml::WorksheetParser.parse(ws_xml)
    assert_equal("X\uFFFD&Y\nZ", rows[0][0].value)
    assert_true(rows[0][0].value.valid_encoding?)

    streamed_rows = []
    Xlsxrb::Ooxml::WorksheetParser.each_row(ws_xml) { |row| streamed_rows << row.cells.map(&:value) }
    assert_equal([["X\uFFFD&Y\nZ"]], streamed_rows)
  end

  test "shared_strings_parser handles rich text with empty t tags and entities" do
    xml = <<~XML
      <sst>
        <si>
          <r><t>Prefix: </t></r>
          <r><t/></r>
          <r><t>Middle &amp; &lt;special&gt; </t></r>
          <r><t>Suffix</t></r>
        </si>
      </sst>
    XML

    strings = Xlsxrb::Ooxml::SharedStringsParser.parse(xml)
    assert_equal(1, strings.size)
    assert_instance_of(Xlsxrb::Elements::RichText, strings[0])
    assert_equal(["Prefix: Middle & <special> Suffix"], strings.map(&:to_s))
  end

  test "shared_strings_parser handles XML namespace prefixes" do
    xml = <<~XML
      <?xml version="1.0" encoding="utf-8"?>
      <x:sst count="3" uniqueCount="3" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <x:si><x:t>First</x:t></x:si>
        <x:si><x:r><x:t>Rich </x:t></x:r><x:r><x:t>Text</x:t></x:r></x:si>
        <x:si><x:t>Third</x:t><x:rPh sb="0" eb="2"><x:t>Furigana</x:t></x:rPh></x:si>
      </x:sst>
    XML

    strings = Xlsxrb::Ooxml::SharedStringsParser.parse(xml)
    assert_instance_of(String, strings[0])
    assert_instance_of(Xlsxrb::Elements::RichText, strings[1])
    assert_instance_of(String, strings[2])
    assert_equal(["First", "Rich Text", "Third"], strings.map(&:to_s))

    events = Xlsxrb::Ooxml::SharedStringsParser.each_event(xml).to_a
    assert_equal(3, events.size)
    assert_equal(["First"], events[0].args)
    assert_equal(["Rich Text"], events[1].args.map(&:to_s))
    assert_equal(["Third"], events[2].args)
  end

  test "shared_strings_parser each_event enumerates events with custom part_name" do
    xml = "<sst><si><t>Item 0</t></si><si><t>Item 1</t></si></sst>"
    events = Xlsxrb::Ooxml::SharedStringsParser.each_event(xml, part_name: "custom/sst.xml").to_a

    assert_equal(2, events.size)
    assert_equal(:sst_item, events[0].type)
    assert_equal(["Item 0"], events[0].args)
    assert_equal({ part: "custom/sst.xml", index: 0 }, events[0].source)
    assert_equal(["Item 1"], events[1].args)
    assert_equal({ part: "custom/sst.xml", index: 1 }, events[1].source)

    # Nil/empty each_event
    called = false
    assert_nil(Xlsxrb::Ooxml::SharedStringsParser.each_event(nil) { |_| called = true })
    assert_false(called)
  end

  # --- StylesParser ---

  test "styles_parser parses number formats" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <numFmts count="1">
          <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
        </numFmts>
      </styleSheet>
    XML

    result = Xlsxrb::Ooxml::StylesParser.parse(xml)
    assert_equal({ 164 => "yyyy-mm-dd" }, result.number_formats)
  end

  test "styles_parser parses cellXfs" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <cellXfs count="1">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
        </cellXfs>
      </styleSheet>
    XML

    result = Xlsxrb::Ooxml::StylesParser.parse(xml)
    assert_equal(1, result.cell_formats.size)
    assert_equal(0, result.cell_format(0).number_format_id)
  end

  test "styles_parser parses fonts, fills, borders, alignments, and cellStyleXfs" do
    xml = <<~XML
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="1">
          <font>
            <b/>
            <i/>
            <u val="double"/>
            <sz val="14.5"/>
            <color rgb="FFFF0000"/>
            <name val="Calibri"/>
          </font>
        </fonts>
        <fills count="1">
          <fill>
            <patternFill patternType="solid">
              <fgColor rgb="FF00FF00"/>
              <bgColor indexed="64"/>
            </patternFill>
          </fill>
        </fills>
        <borders count="1">
          <border>
            <left style="thin"/>
            <right style="thick"/>
            <top style="dashed"/>
            <bottom style="double"/>
            <diagonal style="medium"/>
          </border>
        </borders>
        <cellStyleXfs count="1">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
        </cellStyleXfs>
        <cellXfs count="1">
          <xf numFmtId="14" fontId="0" fillId="0" borderId="0" applyNumberFormat="1" applyFont="1">
            <alignment horizontal="center" vertical="top" wrapText="1" textRotation="90"/>
          </xf>
        </cellXfs>
      </styleSheet>
    XML

    result = Xlsxrb::Ooxml::StylesParser.parse(xml)
    assert_equal(1, result.fonts.size)
    assert_true(result.font(0).bold?)
    assert_true(result.font(0).italic?)
    assert_equal(:double, result.font(0).underline)
    assert_equal(14.5, result.font(0).size)
    assert_equal({ rgb: "FFFF0000" }, result.font(0).color.to_h)
    assert_equal("Calibri", result.font(0).name)

    assert_equal(1, result.fills.size)
    assert_equal(:solid, result.fill(0).pattern_type)
    assert_equal({ rgb: "FF00FF00" }, result.fill(0).foreground_color.to_h)
    assert_equal({ indexed: 64 }, result.fill(0).background_color.to_h)

    assert_equal(1, result.borders.size)
    assert_equal({ style: :thin }, result.border(0).left.to_h)
    assert_equal({ style: :thick }, result.border(0).right.to_h)
    assert_equal({ style: :dashed }, result.border(0).top.to_h)
    assert_equal({ style: :double }, result.border(0).bottom.to_h)
    assert_equal({ style: :medium }, result.border(0).diagonal.to_h)

    assert_equal(1, result.cell_style_formats.size)
    assert_equal(1, result.cell_formats.size)
    xf = result.cell_format(0)
    assert_equal(14, xf.number_format_id)
    assert_true(xf.apply_number_format?)
    assert_true(xf.apply_font?)
    assert_equal({ horizontal: :center, vertical: :top, wrap_text: true, text_rotation: 90 }, xf.alignment.to_h)
  end

  test "styles_parser returns empty styles for nil input" do
    assert_equal(Xlsxrb::Elements::Styles.new, Xlsxrb::Ooxml::StylesParser.parse(nil))
    assert_equal(Xlsxrb::Elements::Styles.new, Xlsxrb::Ooxml::StylesParser.parse(""))
  end

  # --- WorkbookParser ---

  test "workbook_parser parses sheet list" do
    xml = <<~XML
      <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <sheets>
          <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
          <sheet name="Data" sheetId="2" r:id="rId2"/>
        </sheets>
      </workbook>
    XML

    sheets = Xlsxrb::Ooxml::WorkbookParser.parse(xml)
    assert_equal(2, sheets.size)
    assert_equal("Sheet1", sheets[0][:name])
    assert_equal("rId1", sheets[0][:r_id])
    assert_equal("Data", sheets[1][:name])
  end

  test "workbook_parser handles unnormalized names and fallback id attributes" do
    xml = <<~XML
      <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:other="http://example.com/rel">
        <sheets>
          <sheet name="Tom &amp; Jerry" sheetId="1" id="fallbackId1"/>
          <sheet name="Plain" sheetId="2" other:id="nsId2"/>
        </sheets>
      </workbook>
    XML

    sheets = Xlsxrb::Ooxml::WorkbookParser.parse(xml)
    assert_equal("Tom & Jerry", sheets[0][:name])
    assert_equal("fallbackId1", sheets[0][:r_id])
    assert_equal("nsId2", sheets[1][:r_id])

    assert_equal([], Xlsxrb::Ooxml::WorkbookParser.parse(""))
    assert_equal([], Xlsxrb::Ooxml::WorkbookParser.parse(nil))
  end

  test "workbook_parser parse_with_properties captures workbook_protection attributes" do
    self_closing_xml = <<~XML
      <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <workbookProtection lockStructure="1" lockWindows="true" lockRevision="0" workbookPassword="ABCD" workbookAlgorithmName="SHA-512" workbookSaltValue="c2FsdA==" workbookSpinCount="100000" unknownAttr="ignored"/>
        <sheets><sheet name="S1" sheetId="1" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></sheets>
      </workbook>
    XML
    parsed = Xlsxrb::Ooxml::WorkbookParser.parse_with_properties(self_closing_xml)
    assert_equal(
      {
        lock_structure: true,
        lock_windows: true,
        lock_revision: false,
        legacy_password_hash: "ABCD",
        algorithm_name: "SHA-512",
        salt_value: "c2FsdA==",
        spin_count: 100_000
      },
      parsed[:workbook_protection]
    )

    wrapped_xml = <<~XML
      <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <workbookProtection lockStructure="0" revisionsAlgorithmName="SHA-256" revisionsSpinCount="50000"></workbookProtection>
        <sheets/>
      </workbook>
    XML
    wrapped = Xlsxrb::Ooxml::WorkbookParser.parse_with_properties(wrapped_xml)
    assert_equal(
      {
        lock_structure: false,
        revisions_algorithm_name: "SHA-256",
        revisions_spin_count: 50_000
      },
      wrapped[:workbook_protection]
    )

    empty_prot_xml = %(<workbook><workbookProtection/><sheets/></workbook>)
    assert_nil(Xlsxrb::Ooxml::WorkbookParser.parse_with_properties(empty_prot_xml)[:workbook_protection])

    no_prot_xml = %(<workbook><sheets/></workbook>)
    assert_nil(Xlsxrb::Ooxml::WorkbookParser.parse_with_properties(no_prot_xml)[:workbook_protection])
  end

  # --- RelationshipsParser ---

  test "relationships_parser parses relationships" do
    xml = <<~XML
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
        <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
      </Relationships>
    XML

    rels = Xlsxrb::Ooxml::RelationshipsParser.parse(xml)
    assert_equal("worksheets/sheet1.xml", rels["rId1"])
    assert_equal("styles.xml", rels["rId2"])
  end

  test "relationships_parser handles missing attributes and empty inputs" do
    xml = <<~XML
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="validId" Target="sheet1.xml"/>
        <Relationship Id="missingTarget"/>
        <Relationship Target="missingId.xml"/>
      </Relationships>
    XML

    rels = Xlsxrb::Ooxml::RelationshipsParser.parse(xml)
    assert_equal({ "validId" => "sheet1.xml" }, rels)
    assert_equal({}, Xlsxrb::Ooxml::RelationshipsParser.parse(""))
    assert_equal({}, Xlsxrb::Ooxml::RelationshipsParser.parse(nil))
  end

  test "relationships_parser handles duplicate xml declarations and malformed xml" do
    duplicate_decl_xml = %(<?xml version="1.0" encoding="UTF-8"?><?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>)
    assert_equal({ "rId1" => "worksheets/sheet1.xml" }, Xlsxrb::Ooxml::RelationshipsParser.parse(duplicate_decl_xml))

    malformed_xml = %(<Relationships><Relationship Target="worksheets/sheet2.xml" Type="http://..." Id="rId2"><broken xml>)
    assert_equal({ "rId2" => "worksheets/sheet2.xml" }, Xlsxrb::Ooxml::RelationshipsParser.parse(malformed_xml))
  end

  test "relationships_parser parse_all returns entries, targets, and types across valid, malformed, and empty inputs" do
    valid_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
        <Relationship Id="rId2" Target="https://example.com" TargetMode="External"/>
        <Relationship Id="rId3"/>
        <Relationship Target="missing-id.xml"/>
      </Relationships>
    XML
    parsed = Xlsxrb::Ooxml::RelationshipsParser.parse_all(valid_xml)
    expected_entries = [
      { id: "rId1", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet", target: "worksheets/sheet1.xml" },
      { id: "rId2", type: nil, target: "https://example.com" }
    ]
    assert_equal(expected_entries, parsed[:entries])
    assert_equal({ "rId1" => "worksheets/sheet1.xml", "rId2" => "https://example.com" }, parsed[:targets])
    assert_equal({ "rId1" => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" }, parsed[:types])

    dup_xml = %(  <?xml version="1.0"?><?xml version="1.0"?><Relationships><Relationship Id="rId4" Type="urn:t" Target="a.xml"/></Relationships>)
    dup_parsed = Xlsxrb::Ooxml::RelationshipsParser.parse_all(dup_xml)
    assert_equal({ "rId4" => "a.xml" }, dup_parsed[:targets])
    assert_equal({ "rId4" => "urn:t" }, dup_parsed[:types])

    malformed_xml = %(<Relationships><Relationship Id="rId5" Type="urn:m" Target="m.xml"><broken xml>)
    malformed_parsed = Xlsxrb::Ooxml::RelationshipsParser.parse_all(malformed_xml)
    assert_equal([{ id: "rId5", type: "urn:m", target: "m.xml" }], malformed_parsed[:entries])
    assert_equal({ "rId5" => "m.xml" }, malformed_parsed[:targets])
    assert_equal({ "rId5" => "urn:m" }, malformed_parsed[:types])
    assert_equal(malformed_parsed[:entries], Xlsxrb::Ooxml::RelationshipsParser.parse_entries(malformed_xml))

    assert_equal({ entries: [], targets: {}, types: {} }, Xlsxrb::Ooxml::RelationshipsParser.parse_all(""))
    assert_equal({ entries: [], targets: {}, types: {} }, Xlsxrb::Ooxml::RelationshipsParser.parse_all(nil))

    bad_utf8 = "<?xml version=\"1.0\"?><Relationships><Relationship Id=\"rId1\" Type=\"urn:t\" Target=\"sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"urn:t\" Target=\"x\xFF\"/><Relationship Id=\"rId3\""
    bad_utf8_parsed = Xlsxrb::Ooxml::RelationshipsParser.parse_all(bad_utf8)
    assert_equal("sheet1.xml", bad_utf8_parsed[:targets]["rId1"])
    assert_equal("x\uFFFD", bad_utf8_parsed[:targets]["rId2"])

    bad_bin = bad_utf8.b
    bad_bin_parsed = Xlsxrb::Ooxml::RelationshipsParser.parse_all(bad_bin)
    assert_equal("sheet1.xml", bad_bin_parsed[:targets]["rId1"])
    assert_equal("x\uFFFD", bad_bin_parsed[:targets]["rId2"])
  end

  # --- WorksheetParser ---

  test "worksheet_parser parses rows and cells" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" t="s"><v>0</v></c>
            <c r="B1"><v>42</v></c>
          </row>
          <row r="2">
            <c r="A2" t="b"><v>1</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    shared_strings = ["Hello"]
    rows = Xlsxrb::Ooxml::WorksheetParser.parse(xml, shared_strings: shared_strings)

    assert_equal(2, rows.size)
    assert_equal(0, rows[0].index)
    assert_equal("Hello", rows[0].cells[0].value)
    assert_equal(42, rows[0].cells[1].value)
    assert_equal(true, rows[1].cells[0].value)
  end

  test "worksheet_parser gives a formula the text of a cached result that is stored as rich text" do
    rich = Xlsxrb::Elements::RichText.new(runs: [{ text: "4 May " }, { text: "2026", font: { bold: true } }])
    inline = "<is><r><t>4 May </t></r><r><rPr><b/></rPr><t>2026</t></r></is>"
    with_refs = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" t="s"><f>B1</f><v>0</v></c>
            <c r="B1" t="s"><f t="array" ref="B1">C1</f><v>0</v></c>
            <c r="C1" t="inlineStr"><f>D1</f>#{inline}</c>
            <c r="D1" t="str"><f>E1</f><v>plain</v></c>
            <c r="E1" t="s"><v>0</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML
    without_refs = with_refs.gsub(/ r="[A-E]1"/, "")

    [with_refs, without_refs].each do |xml|
      warning = capture_warnings do
        cells = Xlsxrb::Ooxml::WorksheetParser.parse(xml, shared_strings: [rich]).first.cells
        assert_equal(["4 May 2026", "4 May 2026", "4 May 2026", "plain", nil], cells.map { |cell| cell.formula&.cached_value })
        assert_equal([String, String, String, String, NilClass], cells.map { |cell| cell.formula&.cached_value.class })
        assert_equal(["B1", "C1", "D1", "E1", nil], cells.map { |cell| cell.formula&.expression })
        assert_equal([rich, rich, rich, "plain", rich], cells.map(&:value))
      end
      assert_equal("", warning)
    end
  end

  test "worksheet_parser streaming each_row yields rows" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1"><c r="A1"><v>1</v></c></row>
          <row r="2"><c r="A2"><v>2</v></c></row>
          <row r="3"><c r="A3"><v>3</v></c></row>
        </sheetData>
      </worksheet>
    XML

    collected = []
    Xlsxrb::Ooxml::WorksheetParser.each_row(xml, shared_strings: []) do |row|
      collected << row.index
    end

    assert_equal([0, 1, 2], collected)
  end

  test "worksheet_parser streaming each_row works with IO stream and chunks" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1"><c r="A1"><v>10</v></c></row>
          <row r="2"><c r="A2"><v>20</v></c></row>
          <row r="3"><c r="A3"><v>30</v></c></row>
        </sheetData>
      </worksheet>
    XML

    io = StringIO.new(xml)
    collected = []
    Xlsxrb::Ooxml::WorksheetParser.each_row(io, shared_strings: []) do |row|
      collected << [row.index, row[0].value]
    end

    assert_equal([[0, 10], [1, 20], [2, 30]], collected)
  end

  test "worksheet_parser handles self-closing row tags preserving attributes and events" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1"><c r="A1"><v>100</v></c></row>
          <row r="2" ht="28.5" hidden="1" customHeight="1"/>
          <row r="3"><c r="A3"><v>300</v></c></row>
        </sheetData>
      </worksheet>
    XML

    # 1. String source (fast_scan_rows_direct)
    rows = Xlsxrb::Ooxml::WorksheetParser.each_row(xml).to_a
    assert_equal(3, rows.size)

    assert_equal(0, rows[0].index)
    assert_equal([100], rows[0].values)

    assert_equal(1, rows[1].index)
    assert_equal(28.5, rows[1].height)
    assert_equal(true, rows[1].hidden?)
    assert_equal(true, rows[1].custom_height?)
    assert_empty(rows[1].cells)
    assert_empty(rows[1].values)

    assert_equal(2, rows[2].index)
    assert_equal([300], rows[2].values)

    # 2. IO source (scan_rows_stream)
    io_rows = Xlsxrb::Ooxml::WorksheetParser.each_row(StringIO.new(xml)).to_a
    assert_equal(3, io_rows.size)
    assert_equal(1, io_rows[1].index)
    assert_equal(28.5, io_rows[1].height)
    assert_equal(true, io_rows[1].hidden?)
    assert_empty(io_rows[1].values)

    # 3. Events (each_event / fast_scan_events)
    events = Xlsxrb::Ooxml::WorksheetParser.each_event(xml).to_a
    row_starts = events.select { |e| e.type == :row_start }
    assert_equal(3, row_starts.size)
    assert_equal(1, row_starts[1].args[0])
    assert_equal(28.5, row_starts[1].args[1][:height])
    assert_equal(true, row_starts[1].args[1][:hidden])
    row_ends = events.select { |e| e.type == :row_end }
    assert_equal(3, row_ends.size)
  end

  test "worksheet_parser parses columns" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <cols>
          <col min="1" max="1" width="20.5" customWidth="1"/>
          <col min="2" max="3" width="10.0" hidden="1"/>
        </cols>
        <sheetData/>
      </worksheet>
    XML

    columns = Xlsxrb::Ooxml::WorksheetParser.parse_columns(xml)
    assert_equal(2, columns.size)
    assert_equal(1, columns[0][:min])
    assert_in_delta(20.5, columns[0][:width])
    assert_equal(true, columns[1][:hidden])
  end

  test "worksheet_parser parses formula cells" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1"><f>SUM(B1:B10)</f><v>55</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    rows = Xlsxrb::Ooxml::WorksheetParser.parse(xml, shared_strings: [])
    cell = rows[0].cells[0]
    assert_equal("SUM(B1:B10)", cell.formula_expression)
    assert_equal(55, cell.value)
  end

  test "worksheet_parser parses shared formula cells with self-closing f tags" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" s="2"><f t="shared" ref="A1:C1" si="0">B1+C1</f><v>10</v></c>
            <c r="B1" s="2"><f t="shared" si="0"/><v>20</v></c>
            <c r="C1" s="2"><f t="shared" si="0" /><v>30</v></c>
          </row>
          <row r="2">
            <c s="1" r="A2"><f t="shared" si="0"/><v>40</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    rows = Xlsxrb::Ooxml::WorksheetParser.parse(xml, shared_strings: [])
    assert_equal(2, rows.size)

    row1_cells = rows[0].cells
    assert_equal(3, row1_cells.size)
    assert_equal("A1", row1_cells[0].ref)
    assert_equal(10, row1_cells[0].value)
    assert_equal("B1+C1", row1_cells[0].formula_expression)
    assert_equal(:shared, row1_cells[0].formula&.type)
    assert_equal("A1:C1", row1_cells[0].formula&.ref)
    assert_equal(0, row1_cells[0].formula&.shared_index)

    assert_equal("B1", row1_cells[1].ref)
    assert_equal(20, row1_cells[1].value)
    assert_equal("C1+D1", row1_cells[1].formula_expression)
    assert_equal(:shared, row1_cells[1].formula&.type)
    assert_equal(0, row1_cells[1].formula&.shared_index)

    assert_equal("C1", row1_cells[2].ref)
    assert_equal(30, row1_cells[2].value)
    assert_equal("D1+E1", row1_cells[2].formula_expression)
    assert_equal(:shared, row1_cells[2].formula&.type)
    assert_equal(0, row1_cells[2].formula&.shared_index)

    row2_cells = rows[1].cells
    assert_equal(1, row2_cells.size)
    assert_equal("A2", row2_cells[0].ref)
    assert_equal(40, row2_cells[0].value)
    assert_equal("B2+C2", row2_cells[0].formula_expression)
    assert_equal(:shared, row2_cells[0].formula&.type)
    assert_equal(0, row2_cells[0].formula&.shared_index)
  end

  # --- WorksheetWriter ---

  test "worksheet_writer generates valid worksheet XML" do
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.start
    writer.write_row(0, [
                       { ref: "A1", value: 0, type: "s" },
                       { ref: "B1", value: 42 }
                     ])
    writer.finish

    xml = io.string
    assert_include(xml, "<worksheet")
    assert_include(xml, "<sheetData>")
    assert_include(xml, '<row r="1">')
    assert_include(xml, '<c r="A1" t="s">')
    assert_include(xml, "<v>0</v>")
    assert_include(xml, '<c r="B1">')
    assert_include(xml, "<v>42</v>")
    assert_include(xml, "</sheetData>")
    assert_include(xml, "</worksheet>")
  end

  test "worksheet_writer write_row_values serializes styled shared-string cells" do
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    shared = Xlsxrb::Ooxml::SharedStringsWriter.new

    writer.start
    writer.write_row_values(0, ["name", 10, nil], styles: { 0 => "header", 2 => "header" }, style_map: { "header" => 3 }, shared_strings: shared)
    writer.finish

    xml = io.string
    assert_include(xml, '<row r="1">')
    assert_include(xml, '<c r="A1" s="3" t="s"><v>0</v></c>')
    assert_include(xml, '<c r="B1"><v>10</v></c>')
    assert_include(xml, '<c r="C1" s="3"/>')
    assert_equal({ "name" => 0 }, shared.texts)
  end

  test "worksheet_writer emits fallback <v>0</v> for formula cells without cached value" do
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.start
    formula_obj = Xlsxrb::Elements::Formula.new(expression: "SUM(A1:A10)")
    formula_with_val = Xlsxrb::Elements::Formula.new(expression: "SUM(B1:B10)", cached_value: 42)
    writer.write_row(0, [
                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, formula: formula_obj),
                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, formula: formula_with_val)
                     ])
    writer.write_row_values(1, [Xlsxrb.formula("A1*2", cached_value: 0), formula_obj, Xlsxrb.formula("NOW()", cached_value: 0)])
    writer.finish

    xml = io.string
    assert_include(xml, '<c r="A1"><f ca="1">SUM(A1:A10)</f><v>0</v></c>')
    assert_include(xml, '<c r="B1"><f>SUM(B1:B10)</f><v>42</v></c>')
    assert_include(xml, '<c r="A2"><f>A1*2</f><v>0</v></c>')
    assert_include(xml, '<c r="B2"><f ca="1">SUM(A1:A10)</f><v>0</v></c>')
    assert_include(xml, '<c r="C2"><f>NOW()</f><v>0</v></c>')
  end

  test "worksheet_writer write_row_values properly serializes styled formula cells" do
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.start
    writer.write_row_values(0, [Xlsxrb.formula("SUM(A1:A5)", cached_value: 0)], styles: { 0 => "currency" }, style_map: { "currency" => 5 })
    writer.finish

    xml = io.string
    assert_include(xml, '<c r="A1" s="5"><f>SUM(A1:A5)</f><v>0</v></c>')
  end

  test "worksheet_writer write_row_values writes formula-prefixed strings as text instead of formulas" do
    io = StringIO.new
    shared = Xlsxrb::Ooxml::SharedStringsWriter.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.start
    writer.write_row_values(0, ["=SUM(A1:A5)"], shared_strings: shared)
    writer.finish

    xml = io.string
    assert_equal({ "=SUM(A1:A5)" => 0 }, shared.texts)
    assert_include(xml, '<c r="A1" t="s"><v>0</v></c>')
    assert_not_include(xml, "<f>")
  end

  test "extract_inline_text parses formatted rich text without confusing formatting tags with t elements" do
    is_xml = '<is><r><rPr><b/><sz val="11"/><vertAlign val="superscript"/></rPr><t>Bold</t></r><r><t>Normal</t></r></is>'
    text = Xlsxrb::Ooxml::WorksheetParser.send(:extract_inline_text, is_xml, 0, is_xml.bytesize)
    assert_equal "BoldNormal", text
  end

  test "worksheet_writer write_row_values escapes string formula cached_value" do
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.start
    formula = Xlsxrb.formula("CONCAT(A1, B1)", cached_value: "A & B < C >")
    writer.write_row_values(0, [formula])
    writer.finish

    xml = io.string
    assert_include(xml, '<c r="A1" t="str"><f>_xlfn.CONCAT(A1, B1)</f><v>A &amp; B &lt; C &gt;</v></c>')
  end

  test "worksheet_writer write_row_values properly serializes styled cell error formula" do
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.start
    formula = Xlsxrb.formula("1/0", cached_value: Xlsxrb::Elements::CellError.new(code: "#DIV/0!"))
    writer.write_row_values(0, [formula], styles: { 0 => "warn" }, style_map: { "warn" => 3 })
    writer.finish

    xml = io.string
    assert_include(xml, '<c r="A1" s="3" t="e"><f>1/0</f><v>#DIV/0!</v></c>')
  end

  test "extract_inline_text handles UTF-8 strings with multibyte characters without byte drift" do
    is_xml = "<is><r><t>日本語</t></r><r><t>テスト</t></r></is>"
    text = Xlsxrb::Ooxml::WorksheetParser.send(:extract_inline_text, is_xml, 0, is_xml.bytesize)
    assert_equal "日本語テスト", text
  end

  test "SharedStringsParser handles rich text when first t is self-closing" do
    xml = %(<sst count="1" uniqueCount="1"><si><r><t/></r><r><t>Hello</t></r></si></sst>)
    strings = Xlsxrb::Ooxml::SharedStringsParser.parse(xml)
    assert_instance_of(Xlsxrb::Elements::RichText, strings[0])
    assert_equal(["Hello"], strings.map(&:to_s))
  end

  test "SharedStringsParser parses full rPr font attributes into RichText runs" do
    xml = <<~XML
      <sst>
        <si>
          <r>
            <rPr>
              <b/><i val="1"/><strike val="0"/><outline/><shadow/><condense/><extend/>
              <u val="double"/><vertAlign val="superscript"/><sz val="12.5"/>
              <color rgb="FFFF0000"/><rFont val="Arial &amp; Co"/><family val="2"/><scheme val="minor"/>
            </rPr>
            <t xml:space="preserve">One </t>
          </r>
          <r>
            <rPr><u/><color theme="4" tint="0.5"/></rPr>
            <t>Two</t>
          </r>
          <r>
            <rPr><color indexed="64"/></rPr>
            <t>Three</t>
          </r>
        </si>
        <si><t>Plain</t><rPh sb="0" eb="5"><t>Reading</t></rPh></si>
      </sst>
    XML

    rt, plain = Xlsxrb::Ooxml::SharedStringsParser.parse(xml)
    assert_instance_of(Xlsxrb::Elements::RichText, rt)
    assert_equal("One TwoThree", rt.to_s)
    expected = Xlsxrb::Elements::Font.new(
      bold: true, italic: true, strike: false, outline: true, shadow: true, condense: true, extend: true,
      underline: :double, vertical_align: :superscript, size: 12.5, color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000"),
      name: "Arial & Co", family: 2, scheme: :minor
    )
    assert_equal(expected, rt.runs[0].font)
    assert_equal({ strike: false }, rt.runs[0].font.to_h.slice(:strike))

    assert_equal(:single, rt.runs[1].font.underline)
    assert_equal(Xlsxrb::Elements::Color.new(theme: 4, tint: 0.5), rt.runs[1].font.color)
    assert_equal(Xlsxrb::Elements::Color.new(indexed: 64), rt.runs[2].font.color)

    assert_instance_of(String, plain)
    assert_equal("Plain", plain)
  end

  test "WorksheetListener excludes phonetic readings and ignores empty self-closing string cells" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" t="inlineStr"><is><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></is></c>
            <c r="B1" s="1" t="s"/>
          </row>
        </sheetData>
      </worksheet>
    XML

    listener = Xlsxrb::Ooxml::Reader::WorksheetListener.new([])
    parser = REXML::Parsers::SAX2Parser.new(xml)
    parser.listen(listener)
    parser.parse

    assert_equal "東京", listener.cells["A1"]
    assert_nil listener.cells["B1"]
  end

  test "SharedStringsListener excludes phonetic readings from parsed strings" do
    xml = <<~XML
      <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <si><t>部門1</t><rPh sb="0" eb="2"><t>ブモン</t></rPh></si>
      </sst>
    XML

    listener = Xlsxrb::Ooxml::Reader::SharedStringsListener.new
    parser = REXML::Parsers::SAX2Parser.new(xml)
    parser.listen(listener)
    parser.parse

    assert_equal ["部門1"], listener.strings
  end

  test "worksheet_writer correctly formats formula cells with boolean, zero, string, and nil cached_value" do
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.start

    formula_false = Xlsxrb::Elements::Formula.new(expression: "A1>10", cached_value: false)
    formula_true = Xlsxrb::Elements::Formula.new(expression: "A1>5", cached_value: true)
    formula_zero = Xlsxrb::Elements::Formula.new(expression: "SUM(B1:B5)", cached_value: 0)
    formula_str = Xlsxrb::Elements::Formula.new(expression: "CONCAT(A1,B1)", cached_value: "res")
    formula_nil = Xlsxrb::Elements::Formula.new(expression: "A1+1")

    writer.write_row(0, [
                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, formula: formula_false),
                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, formula: formula_true),
                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, formula: formula_zero),
                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 3, formula: formula_str),
                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 4, formula: formula_nil)
                     ])

    writer.write_row_values(1, [
                              formula_false,
                              formula_true,
                              formula_zero,
                              Xlsxrb::Elements::Formula.new(expression: "A1>10", cached_value: false),
                              Xlsxrb::Elements::Formula.new(expression: "A1>5", cached_value: true),
                              Xlsxrb::Elements::Formula.new(expression: "SUM(A1:A5)", cached_value: 0)
                            ])
    writer.finish

    xml = io.string
    # Row 1 (write_row)
    assert_include(xml, '<c r="A1" t="b"><f>A1&gt;10</f><v>0</v></c>')
    assert_include(xml, '<c r="B1" t="b"><f>A1&gt;5</f><v>1</v></c>')
    assert_include(xml, '<c r="C1"><f>SUM(B1:B5)</f><v>0</v></c>')
    assert_include(xml, '<c r="D1" t="str"><f>_xlfn.CONCAT(A1,B1)</f><v>res</v></c>')
    assert_include(xml, '<c r="E1"><f ca="1">A1+1</f><v>0</v></c>')

    # Row 2 (write_row_values)
    assert_include(xml, '<c r="A2" t="b"><f>A1&gt;10</f><v>0</v></c>')
    assert_include(xml, '<c r="B2" t="b"><f>A1&gt;5</f><v>1</v></c>')
    assert_include(xml, '<c r="C2"><f>SUM(B1:B5)</f><v>0</v></c>')
    assert_include(xml, '<c r="D2" t="b"><f>A1&gt;10</f><v>0</v></c>')
    assert_include(xml, '<c r="E2" t="b"><f>A1&gt;5</f><v>1</v></c>')
    assert_include(xml, '<c r="F2"><f>SUM(A1:A5)</f><v>0</v></c>')
  end

  test "formula retains false and zero cached_values with proper type in round-trip" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.row([
                Xlsxrb::Elements::Formula.new(expression: "A1>10", cached_value: false),
                Xlsxrb::Elements::Formula.new(expression: "SUM(A1:A5)", cached_value: 0)
              ])
      end
    end
    assert_equal(false, wb.sheet("S1")["A1"].value)
    assert_equal("A1>10", wb.sheet("S1")["A1"].formula.expression)
    assert_equal(0, wb.sheet("S1")["B1"].value)
    assert_equal("SUM(A1:A5)", wb.sheet("S1")["B1"].formula.expression)

    bytes = Xlsxrb.write(wb)
    sheet_xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zr| zr.read_entry("xl/worksheets/sheet1.xml") }
    assert_include(sheet_xml, '<c r="A1" t="b"><f>A1&gt;10</f><v>0</v></c>')
    assert_include(sheet_xml, '<c r="B1"><f>SUM(A1:A5)</f><v>0</v></c>')

    loaded_wb = Xlsxrb.load(StringIO.new(bytes))
    s1 = loaded_wb.sheet("S1")
    assert_equal(false, s1["A1"].value)
    assert_equal("A1>10", s1["A1"].formula&.expression)
    assert_equal(0, s1["B1"].value)
    assert_equal("SUM(A1:A5)", s1["B1"].formula&.expression)
  end

  test "Ooxml::Reader resolves case-insensitive part names via ZipReader" do
    Dir.mktmpdir do |dir|
      xlsx_path = File.join(dir, "case_insensitive.xlsx")
      Xlsxrb::Ooxml::ZipWriter.open(xlsx_path) do |zw|
        zw.add_entry("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>')
        zw.add_entry("_rels/.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        zw.add_entry("xl/WORKBOOK.XML", '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Main" sheetId="1" r:id="rId1"/></sheets></workbook>')
        zw.add_entry("xl/_rels/workbook.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        zw.add_entry("xl/sharedstrings.xml", '<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>CaseInsensitiveValue</t></si></sst>')
        zw.add_entry("xl/worksheets/SHEET1.XML", '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>')
      end

      reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
      assert_equal(["Main"], reader.sheet_names)
      assert_equal({ "A1" => "CaseInsensitiveValue" }, reader.cells)
      assert_include(reader.entry_names, "xl/sharedstrings.xml")
    end
  end

  test "WorksheetBuilder#row forwards explicit array and shared Formula attributes in round-trip" do
    dom_wb = Xlsxrb.build do |wb|
      wb.sheet("S1") do |s|
        s.row([
                Xlsxrb.array_formula("A2:C2*10", ref: "A1:C1", cached_value: 10),
                Xlsxrb.shared_formula("A2*2", ref: "B1:B5", shared_index: 0, cached_value: 2)
              ])
      end
    end
    s_dom = dom_wb.sheet("S1")
    assert_equal("A2:C2*10", s_dom["A1"].formula.expression)
    assert_equal(:array, s_dom["A1"].formula.type)
    assert_equal("A1:C1", s_dom["A1"].formula.ref)
    assert_equal(10, s_dom["A1"].value)

    assert_equal("A2*2", s_dom["B1"].formula.expression)
    assert_equal(:shared, s_dom["B1"].formula.type)
    assert_equal("B1:B5", s_dom["B1"].formula.ref)
    assert_equal(0, s_dom["B1"].formula.shared_index)
    assert_equal(2, s_dom["B1"].value)

    dom_bytes = Xlsxrb.write(dom_wb)
    dom_sheet_xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(dom_bytes)) { |zr| zr.read_entry("xl/worksheets/sheet1.xml") }
    assert_include(dom_sheet_xml, '<f t="array" ref="A1:C1">A2:C2*10</f>')
    assert_include(dom_sheet_xml, '<f t="shared" si="0" ref="B1:B5">A2*2</f>')

    wb = Xlsxrb.load(StringIO.new(dom_bytes))
    s1 = wb.sheet("S1")
    assert_equal("A2:C2*10", s1["A1"].formula&.expression)
    assert_equal(10, s1["A1"].value)
    assert_equal("A2*2", s1["B1"].formula&.expression)
    assert_equal(2, s1["B1"].value)
  end

  test "WorkbookParser and Xlsxrb.read extract and round-trip activeTab and fullCalcOnLoad" do
    bytes = Xlsxrb.write do |w|
      w.workbook_view(active_sheet_index: 1)
      w.calculation_properties(full_calculation_on_load: true)
      w.sheet("First") { |s| s.row(["A"]) }
      w.sheet("Second") { |s| s.row(["B"]) }
    end

    wb = Xlsxrb.load(StringIO.new(bytes))
    assert_equal(1, wb.active_sheet_index)
    assert_true(wb.full_calculation_on_load?)
    assert_equal(1, wb.workbook_view.active_sheet_index)
    assert_true(wb.calculation_properties.full_calculation_on_load?)

    roundtrip_bytes = Xlsxrb.write(wb)
    wb2 = Xlsxrb.load(StringIO.new(roundtrip_bytes))
    assert_equal(1, wb2.active_sheet_index)
    assert_true(wb2.full_calculation_on_load?)
  end

  test "WorksheetListener and Xlsxrb.read preserve boolean true and false on t='b' cells and formula cached values" do
    bytes = Xlsxrb.write do |w|
      w.sheet("Booleans") do |s|
        s.row([
                true,
                false,
                Xlsxrb.formula("1=1", cached_value: true),
                Xlsxrb.formula("1=2", cached_value: false)
              ])
      end
    end

    Dir.mktmpdir do |dir|
      xlsx_path = File.join(dir, "booleans.xlsx")
      File.binwrite(xlsx_path, bytes)
      reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
      cells = reader.cells
      assert_equal(true, cells["A1"])
      assert_equal(false, cells["B1"])
      assert_instance_of(Xlsxrb::Elements::Formula, cells["C1"])
      assert_equal(true, cells["C1"].cached_value)
      assert_instance_of(Xlsxrb::Elements::Formula, cells["D1"])
      assert_equal(false, cells["D1"].cached_value)
    end

    wb = Xlsxrb.load(StringIO.new(bytes))
    sheet = wb.sheets.first
    assert_equal(true, sheet["A1"].value)
    assert_equal(false, sheet["B1"].value)
    assert_equal(true, sheet["C1"].value)
    assert_equal(false, sheet["D1"].value)

    roundtrip_bytes = Xlsxrb.write(wb)
    wb2 = Xlsxrb.load(StringIO.new(roundtrip_bytes))
    sheet2 = wb2.sheets.first
    assert_equal(true, sheet2["A1"].value)
    assert_equal(false, sheet2["B1"].value)
    assert_equal(true, sheet2["C1"].value)
    assert_equal(false, sheet2["D1"].value)
  end

  test "WorkbookParser parses workbookPasswordCharacterSet and revisionsPasswordCharacterSet" do
    xml = <<~XML
      <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <workbookProtection workbookPassword="ABCD" workbookPasswordCharacterSet="ISO-8859-1" revisionsPassword="1234" revisionsPasswordCharacterSet="UTF-8"/>
        <sheets><sheet name="S1" sheetId="1" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></sheets>
      </workbook>
    XML
    parsed = Xlsxrb::Ooxml::WorkbookParser.parse_with_properties(xml)
    assert_equal("ISO-8859-1", parsed[:workbook_protection][:workbook_password_character_set])
    assert_equal("UTF-8", parsed[:workbook_protection][:revisions_password_character_set])
  end

  private

  # Cross-checks an archive with Info-ZIP `unzip -t`, which validates ZIP64 records and CRCs.
  def assert_external_zip_test(data)
    return unless system("unzip", "-v", out: File::NULL, err: File::NULL)

    Tempfile.create(["zip64", ".zip"], binmode: true) do |f|
      f.write(data)
      f.flush
      out, status = Open3.capture2e("unzip", "-t", f.path)
      assert_true(status.success?, out)
    end
  end
end

# Writes 65,535 ZIP entries, which takes over a second. It covers the Ooxml
# namespace instead of joining OoxmlTest so mutant selects it only for subjects
# that no class-level cover reaches (such as ZipWriter), not for every mutation of
# the classes OoxmlTest covers, none of which this test calls.
class OoxmlZip64EntryCountTest < Test::Unit::TestCase
  cover Xlsxrb::Ooxml

  test "zip_writer writes ZIP64 end of central directory for 65,535 or more entries" do
    omit "Makes the same call 65,535 times, which takes long under RBS runtime checks" if defined?(RBS::Test)
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |w|
      65_535.times { |i| w.add_entry("f#{i}.txt", i.to_s) }
    end

    data = io.string.b
    eocd = data.rindex("PK\x05\x06".b)
    assert_equal([0xFFFF, 0xFFFF], data.byteslice(eocd + 8, 4).unpack("vv"))
    zip64_eocd = data.index("PK\x06\x06".b)
    assert_equal([65_535, 65_535], data.byteslice(zip64_eocd + 24, 16).unpack("Q<Q<"))

    reader = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data))
    assert_equal(65_535, reader.entry_names.size)
    assert_equal("65534", reader.read_entry("f65534.txt"))
  end
end

# These tests are in a class of their own so that mutant selects them, and only them, for the
# methods that read the cells of a row.
class WorksheetParserCellScanTest < Test::Unit::TestCase
  cover "Xlsxrb::Ooxml::WorksheetParser.scan_plain_cells"
  cover "Xlsxrb::Ooxml::WorksheetParser.plain_integer"
  cover "Xlsxrb::Ooxml::WorksheetParser.cast_serial"
  cover "Xlsxrb::Ooxml::WorksheetParser.scrub_row"

  # Reading a cell by the regular expression gives the same result, so only a call of the scanner
  # itself shows which cells it reads, and at which byte it stops.
  test "the byte scanner reads the cells written as Excel writes them and stops at any other" do
    shared = Array.new(13) { |i| "text #{i}" }
    scan = lambda do |chunk, raw: true|
      cells = []
      stopped = Xlsxrb::Ooxml::WorksheetParser.send(:scan_plain_cells, chunk.b, shared, raw) { |*cell| cells << cell }
      [cells, *stopped]
    end
    plain = {
      '<c r="A1"/>' => [0, nil, nil, nil], '<c r="Z1" s="3"/>' => [25, 3, nil, nil], '<c r="AA1960" s="12" t="n"/>' => [26, 12, nil, nil],
      '<c r="B1"><v>70</v></c>' => [1, nil, 70, "70"], '<c r="XFD1048576" t="n"><v>-5</v></c>' => [16_383, nil, -5, "-5"],
      '<c r="A1" s="0"><v>007</v></c>' => [0, 0, 7, "007"], %(<c r="A1"><v>#{"9" * 18}</v></c>) => [0, nil, (10**18) - 1, "9" * 18],
      %(<c r="A1"><v>#{"9" * 19}</v></c>) => [0, nil, (10**19) - 1, "9" * 19], '<c r="A1"><v>-1.50</v></c>' => [0, nil, -1.5, "-1.50"],
      '<c r="A1"><v>1e3</v></c>' => [0, nil, 1000.0, "1e3"], '<c r="A1" t="s"><v>0</v></c>' => [0, nil, "text 0", "text 0"], '<c r="A1" t="s"><v>12</v></c>' => [0, nil, "text 12", "text 12"],
      '<c r="A1" t="s"><v>13</v></c>' => [0, nil, "", ""], '<c r="A1" t="s"><v>0000000001</v></c>' => [0, nil, "text 1", "text 1"],
      '<c r="A1" t="b"><v>1</v></c>' => [0, nil, true, "1"], '<c r="A1" t="b"><v>0</v></c>' => [0, nil, false, "0"], '<c r="A1" t="b"><v>true</v></c>' => [0, nil, true, "true"],
      '<c r="A1" t="b"><v>2</v></c>' => [0, nil, false, "2"], '<c r="A1" t="b"><v>01</v></c>' => [0, nil, false, "01"]
    }
    plain.each do |chunk, cell|
      assert_equal([[cell], chunk.bytesize, cell[0] + 1], scan.call(chunk), chunk)
      row = "<c r=\"A#{chunk[/\d+/]}\" s=\"0\" t=\"n\"/>#{chunk}"
      assert_equal([[[0, 0, nil, nil], cell], row.bytesize, cell[0] + 1], scan.call(row), row)
      assert_equal([cell.first(3)], scan.call(chunk, raw: false).first.map { |found| found.first(3) }, chunk)
    end
    assert_nil(scan.call('<c r="B1"><v>70</v></c>', raw: false).dig(0, 0, 3))
    together = plain.select { |chunk, _cell| chunk.start_with?('<c r="A1"') }
    row = together.keys.join
    assert_equal([together.values, row.bytesize, 1], scan.call(row))

    first = '<c r="B1"><v>2</v></c>'
    ["", "x", " <c r=\"C1\"/>", '<c r="C2"/>', '<c r="C11"/>', '<c r="C"/>', '<c r="1"/>', '<c r="c1"/>', '<c r="XFE1"/>', '<c r="AAAA1"/>', '<c r="C1" s=""/>', '<c r="C1" s="-1"/>', '<c r="C1" s="x"/>',
     '<c r="C1" s="1/>', '<c r="C1" t="e"/>', '<c r="C1" t="str"/>', '<c r="C1" t="sx"/>', '<c r="C1" t=""/>', '<c r="C1" cm="1"/>', '<c r="C1" s="1" cm="1"/>', '<c r="C1"></c>', '<c r="C1"><v>1</v>', '<c r="C1"><v>1',
     '<c r="C1"><v>1</v><x/></c>', '<c r="C1"><f>1</f><v>1</v></c>', '<c r="C1"', '<c r="C1" /', '<c s="1" r="C1"/>', "<c/>", "<c ",
     # Bytes next to those of a letter, a digit, or a part that has a fixed text.
     '<c r="A@1"/>', '<c r="A[1"/>', '<c r="A1/"/>', '<c r="A1:"/>', '<c r="A1x"/>', '<c r="A1x/>', '<c r="Cxx/><c r="D1"/>', 'xxxxxxC1"/><c r="D1"/>', '<c r="C1" sxy1"/><c r="D1" s="1"/>', '<c r="C1" tabs"/><c r="D1" t="s"/>',
     '<c r="C1"><w>1</v></c>', '<c r="C1"><w>1</v></c><c r="D1"><v>1</v></c>', '<c r="C1"><v>1<w/></v></c>', '<c r="C1" t="ss/>', '<c r="C1"/x', '<c r="C1"x>'].each do |other|
      assert_equal([[[1, nil, 2, "2"]], first.bytesize, 2], scan.call(first + other), other)
      assert_equal([[], 0, 0], scan.call(other), other) unless other.match?(/"C(2|11)"/)
    end
  end

  test "the byte scanner goes on from a byte and a column that are given" do
    row = '<c r="A1"><f>B1</f></c><c r="B1"><v>2</v></c><c r="D1" s="1"/><c r="E1"><f>1</f></c>'
    scan = lambda do |*from|
      cells = []
      [cells, *Xlsxrb::Ooxml::WorksheetParser.send(:scan_plain_cells, row.b, [], true, *from) { |*cell| cells << cell }]
    end
    first = row.index('<c r="B1"')
    last = row.index('<c r="E1"')
    assert_equal([[[1, nil, 2, "2"], [3, 1, nil, nil]], last, 4], scan.call(first, 1))
    assert_equal([[], last, 9], scan.call(last, 9))
    assert_equal([[], row.bytesize, 5], scan.call(row.bytesize, 5))
    assert_equal([[], 0, 0], scan.call)
  end

  # More cells with a formula than the byte scanner goes on after, and cells without a reference and a style after them.
  test "cells after one with a formula are read as the cells before it" do
    parser = Xlsxrb::Ooxml::WorksheetParser
    styles = Xlsxrb::Elements::Styles.new(cell_formats: [{ number_format_id: 0 }, { number_format_id: 14 }])
    group = lambda do |column|
      name = ->(offset) { Xlsxrb.column_letter(column + offset) }
      %(<c r="#{name.call(0)}1" s="1"><f>1+1</f><v>2</v></c><c r="#{name.call(1)}1"><v>1.5</v></c><c><f>2+2</f><v>4</v></c><c r="#{name.call(3)}1" t="b"><v>1</v></c>)
    end
    row = Array.new(100) { |i| group.call(i * 4) }.join.b
    cells = []
    parser.send(:fast_scan_cells_direct, row, 0, row.bytesize, [], 0, "", styles) { |cell| cells << [cell.column_index, cell.value, cell.style_index, cell.formula&.expression, cell.number_format] }
    expected = Array.new(100) { |i| [[4 * i, 2, 1, "1+1", "mm-dd-yy"], [(4 * i) + 1, 1.5, nil, nil, nil], [(4 * i) + 2, 4, nil, "2+2", nil], [(4 * i) + 3, true, nil, nil, nil]] }.flatten(1)
    assert_equal(expected, cells)
    assert_equal([2, 1.5, 4, true] * 100, parser.send(:fast_scan_row_values, row, 0, row.bytesize, [], styles))
    assert_equal([Date.new(1900, 1, 2), 1.5, 4, true] * 100, parser.send(:fast_scan_row_values, row, 0, row.bytesize, [], styles, type_cast: true))
  end

  test "shared formulas are found in any row, also when the rows before are not read" do
    cell = { 1 => '<f t="shared" ref="A1:A2" si="0">B1+1</f><v>1</v>', 2 => '<f t="shared" si="0"/>', 5 => "<f>shared</f>", 6 => '<f t="shared" ref="A6:A9" si="1">B6*2</f>', 9 => '<f t="shared" si="1"/>' }
    rows = (1..12).map { |row| %(<row r="#{row}"><c r="A#{row}">#{cell[row]}</c></row>) }.join
    texts = []
    Xlsxrb::Ooxml::WorksheetParser.send(:fast_scan_rows_direct, "<worksheet><sheetData>#{rows}</sheetData></worksheet>", [], "sheet1.xml") { |row| texts << row.cells.first.formula&.expression unless row.index == 5 }
    assert_equal(["B1+1", "B2+1", nil, nil, "shared", nil, nil, "B9*2", nil, nil, nil], texts)
  end

  test "values that the byte scanner makes are frozen, and their text is UTF-8" do
    shared = [+"text", +"other", Xlsxrb::Elements::RichText.new(runs: [{ text: "rich" }])]
    row = ["0", " 1 ", "2", " 2 ", "9", "x"].map { |text| %(<c r="A1" t="s"><v>#{text}</v></c>) }.join
    row += ["7", "1.5", "x", "a&amp;b"].map { |text| %(<c r="A1"><v>#{text}</v></c>) }.join
    found = []
    Xlsxrb::Ooxml::WorksheetParser.send(:scan_plain_cells, row.b, shared, true) { |*, value, raw_value| found << [value, raw_value] }
    assert_equal(["text", "other", shared[2], shared[2], "", "text", 7, 1.5, "x", "a&b"], found.map(&:first))
    assert_equal(["text", "other", "rich", "rich", "", "text", "7", "1.5", "x", "a&b"], found.map(&:last))
    found.each { |value, raw_value| assert_equal([true, true, Encoding::UTF_8], [value.frozen?, raw_value.frozen?, raw_value.encoding], raw_value) }
  end

  test "bytes are read as an integer of at most 18 digits" do
    read = ->(text) { Xlsxrb::Ooxml::WorksheetParser.send(:plain_integer, "<v>#{text}</v>".b, 3, 3 + text.bytesize) }
    { "0" => 0, "9" => 9, "10" => 10, "-1" => -1, "-907" => -907, "007" => 7, "9" * 18 => (10**18) - 1, "-#{"9" * 18}" => 1 - (10**18), "1#{"0" * 16}" => 10**16 }.each do |text, number|
      assert_equal(number, read.call(text), text)
    end
    ["", "-", "9" * 19, "-#{"9" * 19}", "+1", "1.5", "1-", "--1", "1:", "/1", " 1", "é"].each { |text| assert_nil(read.call(text), text) }
  end

  test "a serial number becomes a date only under a date or time format" do
    styles = Xlsxrb::Elements::Styles.new(cell_formats: [{ number_format_id: 0 }, { number_format_id: 14 }, { number_format_id: 22 }, { number_format_id: 20 }])
    cast = ->(*arguments) { Xlsxrb::Ooxml::WorksheetParser.send(:cast_serial, *arguments) }
    assert_equal(44_927, cast.call(44_927, 0, styles, false))
    assert_equal([Date.new(2023, 1, 1), Date.new(2027, 1, 2)], [false, true].map { |date1904| cast.call(44_927, 1, styles, date1904) })
    [2, 3].each do |style|
      assert_equal([Time.utc(2023, 1, 1, 12), Time.utc(2027, 1, 2, 12)], [false, true].map { |date1904| cast.call(44_927.5, style, styles, date1904) })
    end
    assert_equal([1e300] * 2, [1, 2].map { |style| cast.call(1e300, style, styles, false) })
  end

  test "both ways to read a row take the type cast and the date system that are asked for" do
    parser = Xlsxrb::Ooxml::WorksheetParser
    styles = Xlsxrb::Elements::Styles.new(cell_formats: [{ number_format_id: 0 }, { number_format_id: 14 }])
    row = '<c r="A1" s="1"><v>44927</v></c><c r="B1"><v>44927</v></c><c r="C1" s="0"><v>44927</v></c><c r="D1" s="1" t="s"><v>0</v></c>'
    # The space sends the row past the byte scanner.
    [row.b, " #{row}".b].each do |chunk|
      values = ->(*options, **keywords) { parser.fast_scan_row_values(chunk, 0, chunk.bytesize, ["7"], *options, **keywords) }
      numbers = [44_927, 44_927, 44_927, "7"]
      assert_equal([numbers] * 3, [values.call, values.call(styles, true), values.call(nil, false, type_cast: true)])
      assert_equal([Date.new(2023, 1, 1), 44_927, 44_927, "7"], values.call(styles, false, type_cast: true))
      assert_equal([Date.new(2027, 1, 2), 44_927, 44_927, "7"], values.call(styles, true, type_cast: true))
      assert_true(values.call.frozen?)

      [false, true].each do |date1904|
        cells = []
        parser.fast_scan_cells_direct(chunk, 0, chunk.bytesize, ["7"], 0, "", styles, date1904) { |cell| cells << cell }
        assert_equal([date1904] * 4, cells.map(&:date1904?))
      end
    end
  end

  test "a row is returned as it is unless it has bytes that are not UTF-8" do
    scrub = ->(chunk) { Xlsxrb::Ooxml::WorksheetParser.send(:scrub_row, chunk) }
    ["<c/>", "é"].each { |text| assert_equal([text.b, Encoding::BINARY], [scrub.call(text.b), scrub.call(text.b).encoding]) }
    assert_equal("a\uFFFDb\uFFFD".b, scrub.call("a\xFFb\xC3".b))
  end

  test "a row that is cut off inside a cell raises after the cells before it" do
    row = %(<c r="A1"><v>1</v></c><c r="B1"><v>2</v>).b
    parser = Xlsxrb::Ooxml::WorksheetParser
    assert_raise(Xlsxrb::ParseError) { parser.fast_scan_cells_direct(row, 0, row.bytesize, [], 0) { |cell| cell } }
    assert_raise(Xlsxrb::ParseError) { parser.fast_scan_row_values(row, 0, row.bytesize, []) }
  end

  # The byte scanner reads the cells at the start of a row, and stops at a leading space, so a row
  # with a space before it is read by the regular expression alone.
  test "the byte scanner and the regular expression read a row alike" do
    parser = Xlsxrb::Ooxml::WorksheetParser
    shared = ["plain", "é", Xlsxrb::Elements::RichText.new(runs: [{ text: "rich" }])]
    styles = Xlsxrb::Elements::Styles.new(cell_formats: [{ number_format_id: 0 }, { number_format_id: 14 }, { number_format_id: 22 }])
    values = ["0", "7", "007", "-1", "-0", "+3", "1.5", "-2.25", "1.", ".5", ".", "-.", "1e3", "9" * 18, "9" * 19, "00000000001", "1.#{"1" * 30}",
              " 5 ", "", " ", "abc", "a&amp;b", "é", "\xFF", "true", "#N/A", "1_000", "-", "--1", "44927"]
    attributes = [%(r="C1"), %(r="AB12"), %(r="XFD1"), %(r="XFE1"), %(r="ZZZZ1"), %(r="a1"), %(r="A"), %(r="1"), %(r=""), %(s="1"), "",
                  %(r="A1" s="1"), %(r="A1" s="2"), %(r="A1" s="-1"), %(r="A1" s=""), %(r="A1" s="1" cm="1"), %(s="1" r="A1")]
    # Every value under one reference, and a few values under every form of the attributes.
    cells = [nil, "s", "b", "n", "e", "d", "str"].flat_map do |type|
      [[%(r="A1"), values], *attributes.map { |attrs| [attrs, %w[1 1.5 abc]] }].flat_map do |attrs, texts|
        start = "<c #{attrs}#{%( t="#{type}") if type}"
        ["#{start}/>", "#{start}></c>", *texts.map { |text| "#{start}><v>#{text}</v></c>" }]
      end
    end
    cells.push(%(<c r="A1"><f>B1+1</f><v>2</v></c>), %(<c r="A1" t="inlineStr"><is><t>in</t></is></c>), %(<x:c r="A1"><x:v>1</x:v></x:c>), %(<c r="A1"> <v>1</v> </c>))

    read = lambda do |row|
      row = row.b
      found = []
      parser.fast_scan_cells_direct(row, 0, row.bytesize, shared, 4, "", styles) { |cell| found << [cell, cell.raw_value, cell.raw_value&.encoding, cell.number_format] }
      [found, *[false, true].map { |cast| parser.fast_scan_row_values(row, 0, row.bytesize, shared, styles, false, type_cast: cast).map { |value| [value, value.class] } }]
    rescue Xlsxrb::ParseError => e
      e.class
    end
    rows = cells.flat_map { |cell| ["#{cell}<c r=\"AC1\"><v>3</v></c>", "<c r=\"A1\" t=\"s\"><v>1</v></c>#{cell}", "<c><v>1</v></c>#{cell}"] }
    assert_equal([], rows.reject { |row| read.call(" #{row}") == read.call(row) })
  end

  test "plain markup of a part does not depend on where the part is cut" do
    xml = <<~XML.b
      <?xml version='1.0'?>
      <s a='1"' b = "x > y" c="'"><!-- <r a='1'> -- ><c/> --><r\n\tz="é"\t/><t ><![CDATA[a]] > <b> & 'c' é]]></t >a = 'b' > c\r\n<v x="1"/><!----><![CDATA[]]></s>
    XML
    plain = %(<?xml version='1.0'?>\n<s a="1&quot;" b="x &gt; y" c="'"><r z="é"/><t>a]] &gt; &lt;b&gt; &amp; 'c' é</t>a = 'b' > c\r\n<v x="1"/></s>\n).b
    markup = Xlsxrb::Ooxml::PlainMarkup
    assert_equal(plain, markup.of(xml))
    cut = lambda do |chunks|
      rewriter = markup.new
      chunks.map { |chunk| rewriter.push(chunk) }.join + rewriter.finish
    end
    assert_equal([], (0..xml.bytesize).reject { |at| cut.call([xml.byteslice(0, at), xml.byteslice(at..)]) == plain })
    assert_equal(plain, cut.call(xml.each_char.to_a))

    usual = %(<?xml version='1.0'?>\r\n<s a="b"><t>it's = 1 > 0</t></s>)
    assert_same(usual, markup.of(usual))
    assert_raise_message("Malformed XML: a comment is not closed") { markup.of("<a><!-- b") }
    assert_raise_message("Malformed XML: a CDATA section is not closed") { markup.of("<a><![CDATA[ b") }
    assert_raise_message("Malformed XML: a tag exceeds 1048576 bytes") { markup.new.push("<a #{"b" * 1_048_576}") }
  end
end
