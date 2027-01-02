# frozen_string_literal: true

require "test_helper"

# The shared strings of a workbook that is streamed (ADR 0055).
class SharedStringsWriterTest < Test::Unit::TestCase
  RICH = Xlsxrb.rich_text([{ text: "bold", font: { bold: true } }, { text: " & plain" }])

  def new_writer(**) = Xlsxrb::Ooxml::SharedStringsWriter.new(**)

  # Returns the part that +shared+ writes.
  def part(shared)
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| shared.write_to(zip) }
    Xlsxrb::Ooxml::ZipReader.open(io.string) { |zip| zip.read_entry("xl/sharedStrings.xml") }.force_encoding(Encoding::UTF_8)
  end

  def texts(shared) = part(shared).scan(%r{<si><t>(.*?)</t></si>}m).flatten

  def add(shared, text, rich = nil) = (rich ? shared.place_of_rich_text(rich) : shared.texts[text]) || shared.index(text, rich) { |xml| xml << "<si><t>#{text}</t></si>" }

  def written(target = StringIO.new, **, &)
    Xlsxrb.write(target, **) { |w| w.sheet("S", &) }
    target.rewind if target.is_a?(StringIO)
    target
  end

  def read_values(source)
    rows = []
    Xlsxrb.read(source) { |sheet| sheet.each { |row| rows << row.values } }
    rows
  end

  # Runs the block with a Tempfile.create that keeps the files it gives and, after +writes+ writes, a full disk.
  def with_temporary_files(writes: nil, error: nil)
    files = []
    singleton = Tempfile.singleton_class
    original = Tempfile.method(:create)
    singleton.define_method(:create) do |*args, **options|
      raise error if error

      file = original.call(*args, **options)
      files << file
      if writes
        left = writes
        file.define_singleton_method(:write) do |*data|
          raise Errno::ENOSPC if (left -= 1).negative?

          super(*data)
        end
      end
      file
    end
    yield files
  ensure
    singleton.define_method(:create, original)
  end

  # Texts that compress badly, so that few of them pass the limit of what is held in memory.
  def noise(count, seed: 1)
    random = Random.new(seed)
    Array.new(count) { [random.bytes(3_000)].pack("m0") }
  end

  test "a text has the place of its first use, and only new texts are added" do
    shared = new_writer
    assert_true(shared.empty?)
    assert_equal([0, 1, 0, 2, 1], %w[a b a c b].map { |text| add(shared, text) })
    assert_false(shared.empty?)
    assert_equal(%w[a b c], texts(shared))
  end

  test "the part has no counts, and is well-formed" do
    shared = new_writer
    add(shared, "a")
    assert_equal('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' \
                 '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>a</t></si></sst>', part(shared).delete("\n"))
  end

  test "a text is known by itself, then by its fingerprint, and then it is added each time" do
    # Each text takes 101 bytes of the room, and two have it.
    { true => [0, 1, 2, 3, 4, 0, 1, 2, 3, 5], false => [0, 1, 2, 3, 4, 0, 1, 5, 6, 7] }.each do |fingerprints, places|
      shared = new_writer(texts_limit: 202, fingerprints_limit: 2, fingerprints: fingerprints)
      assert_equal(places, %w[a b c d e a b c d e].map { |text| add(shared, text) }, "fingerprints: #{fingerprints}")
      assert_equal(%w[a b], shared.texts.keys)
      assert_equal(places.max + 1, texts(shared).size)
    end
  end

  test "a long text that has no room among the texts is known by its fingerprint, and a short one after it by itself" do
    shared = new_writer(texts_limit: 250)
    long = "x" * 200
    assert_equal([0, 1, 0, 1], [long, "a", long, "a"].map { |text| add(shared, text) })
    assert_equal(%w[a], shared.texts.keys)
  end

  test "a text of an equal hash and another checksum is another text" do
    shared = new_writer(texts_limit: 0)
    same_hash = %w[a b].map { |text| text.dup.tap { |copy| copy.define_singleton_method(:hash) { 7 } } }
    assert_equal([0, 1, 1], [*same_hash, same_hash.last].map { |text| shared.index(text) { |xml| xml << "<si><t>#{text}</t></si>" } })
    assert_equal(%w[a b], texts(shared))
  end

  test "a text that is the XML of a rich text is not that rich text" do
    xml = "<si><r><t>a</t></r></si>"
    rich = Xlsxrb.rich_text([{ text: "a" }])
    [2_000, 0].each do |limit|
      shared = new_writer(texts_limit: limit)
      assert_equal([0, 1, 0, 1], [nil, rich, nil, rich].map { |given| add(shared, xml, given) }, "limit: #{limit}")
    end
  end

  test "equal rich texts are one, whether they are one object or not" do
    [500_000, 0].each do |limit|
      shared = new_writer(texts_limit: limit)
      rich_texts = Array.new(300) { |i| Xlsxrb.rich_text([{ text: "text #{i}" }]) }
      again = Array.new(300) { |i| Xlsxrb.rich_text([{ text: "text #{i}" }]) }
      places = [*rich_texts, *rich_texts, *again].map { |rich| add(shared, "<r><t>#{rich}</t></r>", rich) }
      assert_equal([*0..299] * 3, places, "limit: #{limit}")
    end
  end

  test "a text whose XML cannot be made leaves nothing" do
    shared = new_writer
    assert_raise(ArgumentError) { shared.index("a") { raise ArgumentError, "bad" } }
    assert_true(shared.empty?)
    assert_equal(0, add(shared, "a"))
    assert_equal(%w[a], texts(shared))
  end

  test "more than the limit of the memory goes to a file without a name, which is closed" do
    values = noise(300)
    with_temporary_files do |files|
      shared = new_writer(memory_limit: 100_000)
      values.each { |text| add(shared, text) }
      assert_equal(1, files.size)
      assert_false(File.file?(files[0].path))
      assert_equal(values, texts(shared))
      shared.close
      shared.close
      assert_true(files[0].closed?)
    end
  end

  test "a small table and one that must stay in memory make no file" do
    with_temporary_files do |files|
      small = new_writer
      add(small, "a")
      kept = new_writer(memory_limit: 100_000, temporary_file: false)
      values = noise(60)
      values.each { |text| add(kept, text) }
      assert_equal([%w[a], values], [texts(small), texts(kept)])
      assert_empty(files)
    end
  end

  test "without a place for a temporary file the texts stay in memory" do
    values = noise(100)
    [Errno::EACCES, Errno::EROFS, ArgumentError, NotImplementedError].each do |error|
      with_temporary_files(error: error) do
        shared = new_writer(memory_limit: 100_000)
        values.each { |text| add(shared, text) }
        assert_equal(values, texts(shared), error.name)
      end
    end
  end

  test "a disk that is full keeps what was written, and the rest stays in memory" do
    values = noise(1_000)
    [0, 1, 3].each do |writes|
      with_temporary_files(writes: writes) do |files|
        shared = new_writer(memory_limit: 1_000_000)
        values.each { |text| add(shared, text) }
        assert_equal(values, texts(shared), "after #{writes} writes")
        assert_equal([true], files.map(&:closed?))
      end
    end
  end

  test "streamed texts are read back as they were given" do
    values = ["a", "日本語", "😀 & <b>", " spaces ", "line\nbreak", "_x0041_", "", RICH, "a", RICH, "é".encode("ISO-8859-1"), "日本".encode("Shift_JIS")]
    file = StringIO.new
    Xlsxrb.write(file) do |w|
      w.style(:b, bold: true)
      w.sheet("S") do |s|
        s.row(values)
        s.row(values, cell_styles: :b)
      end
    end
    file.rewind
    expected = values.map { |value| value.is_a?(String) ? value.encode("UTF-8") : value }
    assert_equal([expected, expected], read_values(file))
    assert_equal(10, part_of(file).scan("<si>").size)
  end

  test "a String that the caller fills again gives the text it had in each row" do
    line = +""
    file = written { |s| %w[one two one].each { |text| s.row([line.replace(text)]) } }
    assert_equal([["one"], ["two"], ["one"]], read_values(file))
  end

  test "a stream and a built workbook write the same shared strings but for the counts" do
    fonts = [{ bold: true, italic: false, color: "FF0000" }, { size: 12, name: "Arial", underline: :double, color: { theme: 1, tint: 0.5 } }, { vertical_align: :superscript, color: { indexed: 3 } }, { underline: :single, strike: true }]
    row = ["a", *fonts.map { |font| Xlsxrb.rich_text([{ text: " t&", font: font }, { text: "x" }]) }, "b", " b"]
    streamed = part_of(written { |s| s.row(row) })
    built = part_of(StringIO.new(Xlsxrb.write(Xlsxrb.build { |b| b.sheet("S") { |s| s.row(row) } })))
    assert_equal(built.sub(' count="7" uniqueCount="7"', ""), streamed.sub("?>\n", "?>"))
  end

  test "a stream without texts has no shared strings" do
    assert_not_include(Xlsxrb::Ooxml::ZipReader.open(written { |s| s.row([1]) }.string, &:entry_names), "xl/sharedStrings.xml")
  end

  test "a large table of a stream to a path goes to a temporary file, and one to a memory does not" do
    rows = noise(2_000).each_slice(4).to_a
    dir = Dir.mktmpdir
    path = File.join(dir, "a.xlsx")
    with_temporary_files do |files|
      written(path) { |s| rows.each { |row| s.row(row) } }
      assert_equal([true], files.map(&:closed?))
      assert_equal(rows, read_values(path))
      in_memory = written { |s| rows.each { |row| s.row(row) } }
      assert_equal(rows, read_values(in_memory))
      Xlsxrb.write(path, password: "secret") { |w| w.sheet("S") { |s| rows.each { |row| s.row(row) } } }
      assert_equal(1, files.size, "a text of a workbook in memory, such as an encrypted one, was written to a file")
    end
  ensure
    FileUtils.rm_rf(dir) if dir
  end

  test "an exception and an interrupt in the block close the temporary file" do
    rows = noise(2_000).each_slice(4).to_a
    dir = Dir.mktmpdir
    # With threads, the shared strings may still wait for one of them, and have no file yet.
    [[RuntimeError, 0, [[true]]], [Interrupt, 0, [[true]]], [RuntimeError, 2, [[], [true]]]].each do |error, threads, closed|
      with_temporary_files do |files|
        assert_raise(error) do
          written(File.join(dir, "a.xlsx"), compression_threads: threads) do |s|
            rows.each { |row| s.row(row) }
            raise error, "stop"
          end
        end
        assert_includes(closed, files.map(&:closed?))
      end
    end
    assert_empty(Dir.children(dir))
  ensure
    FileUtils.rm_rf(dir) if dir
  end

  test "the archive of a target that only writes has the table" do
    target = Struct.new(:data) { def write(bytes) = (data << bytes) && bytes.bytesize }.new("".b)
    Xlsxrb.write(target) { |w| w.sheet("S") { |s| s.row(%w[a b a]) } }
    assert_equal([%w[a b a]], read_values(StringIO.new(target.data)))
  end

  test "a copied entry is not written to the path of the target" do
    dir = Dir.mktmpdir
    other = File.join(dir, "other")
    File.write(other, "untouched")
    io = StringIO.new
    target = Object.new
    target.define_singleton_method(:write) { |bytes| io.write(bytes) }
    target.define_singleton_method(:to_path) { other }
    zip = Xlsxrb::Ooxml::ZipWriter.new(target)
    zip.copy_raw_entry("a", StringIO.new("abc"), data_offset: 0, compressed_size: 3, uncompressed_size: 3, crc32: Zlib.crc32("abc"), method: 0)
    zip.close
    assert_equal(%w[untouched abc], [File.read(other), Xlsxrb::Ooxml::ZipReader.open(io.string) { |reader| reader.read_entry("a") }])
    error = assert_raise(Xlsxrb::Error) do
      Xlsxrb::Ooxml::ZipWriter.new(StringIO.new).copy_raw_entry("a", StringIO.new("ab"), data_offset: 0, compressed_size: 3, uncompressed_size: 3, crc32: 0)
    end
    assert_include(error.message, "ends")
  ensure
    FileUtils.rm_rf(dir) if dir
  end

  test "the hash of a text has the bits that ADR 0055 counts on" do
    omit "a 32-bit Ruby keeps the texts themselves" unless Xlsxrb::Ooxml::SharedStringsWriter::WIDE_HASH
    hashes = Array.new(10_000) { |i| "text #{i}".hash }
    # The highest bit is the sign, which no hash has in Ruby 4.1.
    counts = Array.new(62) { |bit| hashes.count { |hash| hash[bit] == 1 } }
    assert_operator(counts.min, :>, 4_500)
    assert_operator(counts.max, :<, 5_500)
  end

  private

  def part_of(io) = Xlsxrb::Ooxml::ZipReader.open(io.string) { |zip| zip.read_entry("xl/sharedStrings.xml") }.force_encoding(Encoding::UTF_8)
end
