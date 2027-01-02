# frozen_string_literal: true

require "test_helper"

# How the data of an archive reaches zlib and the output.
class ZipWriterTest < Test::Unit::TestCase
  Deflate = Xlsxrb::Ooxml::ChunkedDeflate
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

  # An output that raises another error for each write from the one with the number +at+ on, counted from 0, or only
  # for +failures+ of them. It can be sought in if it is made with +seekable+.
  class FailingOutput
    attr_reader :errors, :after

    def initialize(seekable:, at: nil, failures: nil)
      @io = StringIO.new("".b)
      @at = at
      @failures = failures
      @count = 0
      @errors = []
      @after = 0
      singleton_class.include(Seekable) if seekable
    end

    def writes = @count

    def bytes = @io.string

    def write(data)
      place = @count
      @count += 1
      @after += 1 if @errors.any?
      if @at && place >= @at && (@failures.nil? || @errors.size < @failures)
        @errors << IOError.new("write #{place} failed")
        raise @errors.last
      end

      @io.write(data)
    end

    # What an output has that can be sought in.
    module Seekable
      def seek(...) = @io.seek(...)

      def tell = @io.tell
    end
  end

  ROWS = Array.new(450) { |i| [i, "#{i} is a long text " * 150, Xlsxrb.formula(Array.new(25) { |n| "\"#{"#{i * n} " * 30}\"" }.join("&"), cached_value: 0.5)] }.freeze

  def self.workbook = @workbook ||= Xlsxrb.build { |w| w.sheet("S") { |s| ROWS.each { |row| s.row(row) } } }

  # The ways to write an archive to an output, each of which compresses large parts.
  WRITES = {
    "a stream" => ->(output, threads) { Xlsxrb.write(output, compression_threads: threads, compression_level: 1) { |w| w.sheet("S") { |s| ROWS.each { |row| s.row(row) } } } },
    "a workbook" => ->(output, threads) { Xlsxrb.write(output, workbook, compression_threads: threads, compression_level: 1) },
    "an archive" => lambda do |output, threads|
      Xlsxrb::Ooxml::ZipWriter.open(output, compression_threads: threads) do |zip|
        zip.start_entry("large")
        3.times { zip.write_data(NOISE) }
        zip.finish_entry
        zip.add_binary_entry("small", "small")
      end
    end
  }.freeze

  # Returns what the block raises, and how many threads are there more than before.
  def error_and_threads
    before = Thread.list
    yield
    [nil, 0]
  rescue StandardError => e
    [e, (Thread.list - before).size]
  end

  # Returns how often the block calls zlib, and its value.
  def zlib_calls
    calls = 0
    value = nil
    TracePoint.new(:c_call) { |call| calls += 1 if call.defined_class <= Zlib::ZStream && %i[deflate finish].include?(call.method_id) }.enable { value = yield }
    [calls, value]
  end

  def pieces(data, size) = (0...data.bytesize).step(size) { |place| yield data.byteslice(place, size) }

  test "a stored part has the bytes of one that gets each piece when it arrives" do
    [LINES, NOISE, "é" * 10, ""].product([33_000, 250_000]).each do |data, size|
      stream = Zlib::Deflate.new(0, -Zlib::MAX_WBITS)
      expected = "".b
      bytes = "".b
      part = Deflate.new(0, threads: 0).part { |output| bytes << output }
      pieces(data, size) do |piece|
        expected << stream.deflate(piece)
        part.write(piece)
      end
      part.finish
      assert_true((expected << stream.finish) == bytes, "#{data.bytesize} bytes in pieces of #{size}")
    ensure
      stream&.close
    end
  end

  test "zlib is called once for each MiB and for the end, whatever the data is" do
    [LINES, NOISE].each do |data|
      calls, = zlib_calls do
        part = Deflate.new(1, threads: 0).part { |_| nil }
        pieces(data, 100) { |piece| part.write(piece) }
        part.finish
      end
      assert_equal((data.bytesize / Deflate::CHUNK_SIZE) + 1, calls)
    end
    assert_equal(1, zlib_calls { Xlsxrb::Ooxml::ZlibStream.deflate(LINES, 6) }.first)
  end

  test "there is room for the output of a new stream, so that zlib does not ask for more" do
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
    calls, = zlib_calls { Xlsxrb.write(output, compression_threads: 0) { |w| w.sheet("S") { |s| rows.each { |row| s.row(row) } } } }
    sheet = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(output.string)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml") }
    parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(output.string), &:entry_names).size
    assert_operator(sheet.bytesize, :>, 2 * Deflate::CHUNK_SIZE)
    assert_equal((sheet.bytesize / Deflate::CHUNK_SIZE) + parts, calls)
    assert_equal(1, output.writes)
  end

  test "the header of an entry is completed where it is held, and where it is written" do
    [NOISE[0, 1_000], NOISE * 2].each do |data|
      [["".b, "w+b"], ["in front".b, "a+b"]].each do |front, mode|
        output = StringIO.new(front.dup, mode)
        zip = Xlsxrb::Ooxml::ZipWriter.new(output, compression_threads: 0)
        %w[first second].each do |name|
          zip.start_entry(name)
          pieces(data, 100_000) { |piece| zip.write_data(piece) }
          zip.finish_entry
        end
        zip.close
        bytes = output.string.byteslice(front.bytesize..)
        assert_equal(zip.bytes_written, bytes.bytesize)
        first = Deflate.new(1, threads: 0).deflate(data)
        [0, 35 + first.bytesize].each { |place| assert_equal([Zlib.crc32(data), first.bytesize, data.bytesize], bytes.unpack("@#{place + 14}VVV")) }
        Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |archive| %w[first second].each { |name| assert_true(archive.read_entry(name).b == data) } }
      end
    end
  end

  test "an output that cannot be sought in gets the start of an entry at once" do
    output = Output.new
    zip = Xlsxrb::Ooxml::ZipWriter.new(output, compression_threads: 0)
    zip.start_entry("part")
    assert_equal("PK\x03\x04".b, output.bytes[0, 4])
    zip.write_data(NOISE)
    assert_operator(output.bytes.bytesize, :>, Deflate::CHUNK_SIZE)
    zip.finish_entry
    zip.close
    assert_equal(zip.bytes_written, output.bytes.bytesize)
  end

  test "the first error of an output reaches the caller, and nothing is written after it" do
    WRITES.each do |name, write|
      [true, false].product([0, 3]).each do |seekable, threads|
        output = FailingOutput.new(seekable: seekable)
        write.call(output, threads)
        writes = output.writes
        # The last writes have the directory of the archive, and the one in the middle has data of an entry.
        [0, 1, writes / 2, writes - 1].uniq.product([nil, 1]).each do |at, failures|
          label = "#{name}, seekable: #{seekable}, threads: #{threads}, write #{at} of #{writes}, failures: #{failures.inspect}"
          output = FailingOutput.new(seekable: seekable, at: at, failures: failures)
          error, threads_left = error_and_threads { write.call(output, threads) }
          assert_same(output.errors.first, error, label)
          assert_equal([0, 0], [output.after, threads_left], label)
        end
      end
    end
  end

  test "an error of an output that the block rescues is raised again, and nothing is written after it" do
    writes = {
      "a stream" => ->(output) { Xlsxrb.write(output, compression_threads: 0, compression_level: 0) { |w| w.sheet("S") { |s| ROWS.each { |row| assert_error(output) { s.row(row) } } } } },
      "an archive" => ->(output) { Xlsxrb::Ooxml::ZipWriter.open(output) { |zip| %w[a b].each { |path| assert_error(output) { zip.add_binary_entry(path, NOISE) } } } }
    }
    writes.each do |name, write|
      output = FailingOutput.new(seekable: true, at: 0, failures: 1)
      error, = error_and_threads { write.call(output) }
      assert_equal([1, 0], [output.errors.size, output.after], name)
      assert_same(output.errors.first, error, name)
    end
  end

  # Rescues the error of the output, if the block raises one.
  def assert_error(output)
    yield
  rescue IOError => e
    assert_same(output.errors.first, e)
  end

  test "a write to the output that was interrupted is not taken for a whole one" do
    interrupt = Class.new(Exception) # rubocop:disable Lint/InheritException
    output = FailingOutput.new(seekable: false)
    zip = Xlsxrb::Ooxml::ZipWriter.new(output)
    zip.add_entry("first", "first")
    output.define_singleton_method(:write) { |_| raise interrupt }
    assert_raise(interrupt) { zip.add_entry("second", "second") }
    output.singleton_class.remove_method(:write)
    size = output.bytes.bytesize
    message = "A write to the output was interrupted, so the file is not complete"
    assert_raise(Xlsxrb::Error.new(message)) { zip.add_entry("third", "third") }
    assert_raise(Xlsxrb::Error.new(message)) { zip.close }
    assert_equal(size, output.bytes.bytesize)
  end

  test "the error of the caller is not replaced by one of the output when a write is given up" do
    error = ArgumentError.new("the caller")
    [true, false].each do |seekable|
      output = FailingOutput.new(seekable: seekable, at: 0)
      raised, = error_and_threads { Xlsxrb::Ooxml::ZipWriter.open(output) { raise error } }
      assert_same(error, raised)
      assert_equal([1, 0], [output.errors.size, output.after])
    end
    Dir.mktmpdir do |dir|
      raised, = error_and_threads { Xlsxrb::Ooxml::ZipWriter.open(File.join(dir, "a.zip")) { raise error } }
      assert_same(error, raised)
    end
  end

  test "an entry that is not finished when a write is given up is not in the directory" do
    [0, 3].each do |threads|
      output = StringIO.new("".b)
      raised, threads_left = error_and_threads do
        Xlsxrb::Ooxml::ZipWriter.open(output, compression_threads: threads) do |zip|
          zip.add_entry("whole", "whole")
          zip.start_entry("half")
          zip.write_data(NOISE)
          raise ArgumentError, "the caller"
        end
      end
      assert_equal(["the caller", 0], [raised.message, threads_left])
      Xlsxrb::Ooxml::ZipReader.open(StringIO.new(output.string)) do |archive|
        assert_equal(%w[whole], archive.entry_names)
        assert_equal("whole", archive.read_entry("whole"))
      end
    end
  end

  test "bytes that the output did not take are not written again" do
    output = FailingOutput.new(seekable: true, at: 0, failures: 1)
    zip = Xlsxrb::Ooxml::ZipWriter.new(output)
    error = assert_raise(IOError) { zip.add_binary_entry("part", NOISE) }
    assert_same(output.errors.first, error)
    assert_same(error, assert_raise(IOError) { zip.close })
    assert_empty(output.bytes)
  end
end
