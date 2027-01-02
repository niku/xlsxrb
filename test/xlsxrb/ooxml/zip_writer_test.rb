# frozen_string_literal: true

require "test_helper"

# How the data of an archive reaches zlib and the output.
class ZipWriterTest < Test::Unit::TestCase
  Part = Xlsxrb::Ooxml::ZlibStream::Part
  LINES = Array.new(120_000) { |i| "<c r=\"A#{i}\"><v>#{(i * 7919) % 10_007}</v></c>" }.join.freeze
  NOISE = Random.new(1).bytes(1_500_000).freeze

  # An output that only has write.
  class Output
    attr_reader :bytes

    def initialize = @bytes = "".b

    def write(data)
      @bytes << data
      data.bytesize
    end
  end

  # An output that can be sought in, and counts the writes.
  class SeekableOutput < StringIO
    attr_reader :writes

    def write(...)
      @writes = @writes.to_i + 1
      super
    end
  end

  # Returns how often the block calls zlib, and its value.
  def zlib_calls
    calls = 0
    value = nil
    TracePoint.new(:c_call) { |call| calls += 1 if call.defined_class <= Zlib::ZStream && %i[deflate finish].include?(call.method_id) }.enable { value = yield }
    [calls, value]
  end

  def pieces(data, size) = (0...data.bytesize).step(size) { |place| yield data.byteslice(place, size) }

  # What a stream writes that gets each piece when it arrives.
  def deflated(data, size, level)
    stream = Zlib::Deflate.new(level, -Zlib::MAX_WBITS)
    bytes = "".b
    pieces(data, size) { |piece| bytes << stream.deflate(piece) }
    bytes << stream.finish
  ensure
    stream&.close
  end

  test "a part that is gathered has the bytes of one that is compressed piece by piece" do
    [LINES, NOISE, NOISE[0, 200_000], "é" * 10, ""].each do |data|
      [-1, 0, 1, 6].product([33_000, 250_000]).each do |level, size|
        bytes = "".b
        part = Part.new(level) { |output| bytes << output }
        pieces(data, size) { |piece| part.write(piece) }
        part.finish
        assert_true(deflated(data, size, level) == bytes, "#{data.bytesize} bytes in pieces of #{size} at level #{level}")
      end
    end
  end

  test "zlib is called once for each MiB and for the end, whatever the data is" do
    [LINES, NOISE].each do |data|
      calls, = zlib_calls do
        part = Part.new(1) { |_| nil }
        pieces(data, 100) { |piece| part.write(piece) }
        part.finish
      end
      assert_equal((data.bytesize / Part::BATCH_SIZE) + 1, calls)
    end
    assert_equal(1, zlib_calls { Xlsxrb::Ooxml::ZlibStream.deflate(LINES, 6) }.first)
  end

  test "there is room for the output of a batch, so that zlib does not ask for more" do
    room = Class.new(Zlib::Deflate) do
      attr_reader :rooms

      def avail_out=(size)
        (@rooms ||= []) << size
        super
      end
    end
    stream = room.new(0, -Zlib::MAX_WBITS)
    bytes = Xlsxrb::Ooxml::ZlibStream.finish(stream, NOISE)
    assert_operator(stream.rooms.first, :>, bytes.bytesize)
    # What an earlier call left in the stream is written with the next one.
    stream = room.new(1, -Zlib::MAX_WBITS)
    stream.deflate(NOISE)
    bytes = Xlsxrb::Ooxml::ZlibStream.finish(stream, "x")
    assert_operator(stream.rooms.first, :>, bytes.bytesize)
  end

  test "the last data of an interrupted stream is not lost" do
    interrupted = Class.new(Zlib::Deflate) do
      def deflate(...)
        @given = super
        raise Zlib::BufError
      end

      def flush_next_out = [@given, @given = "".b].first
    end
    bytes = Xlsxrb::Ooxml::ZlibStream.finish(interrupted.new(1, -Zlib::MAX_WBITS), LINES)
    assert_true(Xlsxrb::Ooxml::ZlibStream.deflate(LINES, 1) == bytes)
  end

  test "a sheet and the small parts of a workbook take few calls of zlib and one write" do
    rows = Array.new(4_000) { |i| Array.new(20) { |n| i * n } }
    output = SeekableOutput.new("".b)
    calls, = zlib_calls { Xlsxrb.write(output) { |w| w.sheet("S") { |s| rows.each { |row| s.row(row) } } } }
    sheet = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(output.string)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml") }
    parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(output.string), &:entry_names).size
    assert_operator(sheet.bytesize, :>, 2 * Part::BATCH_SIZE)
    assert_equal((sheet.bytesize / Part::BATCH_SIZE) + parts, calls)
    assert_equal(1, output.writes)
  end

  test "the header of an entry is completed where it is held, and where it is written" do
    [NOISE[0, 1_000], NOISE * 2].each do |data|
      [["".b, "w+b"], ["in front".b, "a+b"]].each do |front, mode|
        output = StringIO.new(front.dup, mode)
        zip = Xlsxrb::Ooxml::ZipWriter.new(output)
        %w[first second].each do |name|
          zip.start_entry(name)
          pieces(data, 100_000) { |piece| zip.write_data(piece) }
          zip.finish_entry
        end
        zip.close
        bytes = output.string.byteslice(front.bytesize..)
        assert_equal(zip.bytes_written, bytes.bytesize)
        first = Xlsxrb::Ooxml::ZlibStream.deflate(data, 1)
        [0, 35 + first.bytesize].each { |place| assert_equal([Zlib.crc32(data), first.bytesize, data.bytesize], bytes.unpack("@#{place + 14}VVV")) }
        Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |archive| %w[first second].each { |name| assert_true(archive.read_entry(name).b == data) } }
      end
    end
  end

  test "an output that cannot be sought in gets the start of an entry at once" do
    output = Output.new
    zip = Xlsxrb::Ooxml::ZipWriter.new(output)
    zip.start_entry("part")
    assert_equal("PK\x03\x04".b, output.bytes[0, 4])
    zip.write_data(NOISE)
    assert_operator(output.bytes.bytesize, :>, Part::BATCH_SIZE)
    zip.finish_entry
    zip.close
    assert_equal(zip.bytes_written, output.bytes.bytesize)
  end

  test "bytes that the output did not take are not written again" do
    error = IOError.new("the disk is full")
    output = SeekableOutput.new("".b)
    output.define_singleton_method(:write) { |_| raise error }
    zip = Xlsxrb::Ooxml::ZipWriter.new(output)
    assert_same(error, assert_raise(IOError) { zip.add_binary_entry("part", NOISE) })
    output.singleton_class.remove_method(:write)
    zip.close
    assert_false(output.string.include?("PK\x03\x04".b))
  end
end
