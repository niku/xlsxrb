# frozen_string_literal: true

require "test_helper"
require "open3"

class ChunkedDeflateTest < Test::Unit::TestCase
  def deflated(data, level: 1, chunk_size: 1000, pieces: 300)
    bytes = "".b
    part = Xlsxrb::Ooxml::ChunkedDeflate.new(level, chunk_size: chunk_size).part { |segment| bytes << segment }
    (0...data.bytesize).step(pieces) { |place| part.write(data.byteslice(place, pieces)) }
    part.finish
    bytes
  end

  test "the bytes depend on the level and the chunk size, and not on the pieces" do
    data = Array.new(3_000) { |i| "é#{i * i}" }.join
    [1, 6].each do |level|
      expected = deflated(data, level: level)
      assert_equal(data.b, Zlib::Inflate.new(-Zlib::MAX_WBITS).inflate(expected))
      [7, 1000, 2500, data.bytesize].each { |pieces| assert_equal(expected, deflated(data, level: level, pieces: pieces)) }
      assert_not_equal(expected, deflated(data, level: level, chunk_size: 500))
    end
  end

  test "data of no bytes, of one chunk, and of several whole chunks makes a stream" do
    [0, 1, 999, 1000, 1001, 2000, 5000].each do |size|
      data = ("abcdefg" * 715)[0, size]
      bytes = deflated(data)
      stream = Zlib::Inflate.new(-Zlib::MAX_WBITS)
      assert_equal(data, stream.inflate(bytes))
      assert_true(stream.finished?)
      assert_equal(bytes, Xlsxrb::Ooxml::ChunkedDeflate.new(1, chunk_size: 1000).deflate(data))
      # A part that is smaller than a chunk is an ordinary stream.
      assert_equal(size < 1000, bytes == Xlsxrb::Ooxml::ZlibStream.deflate(data, 1))
    end
  end

  test "a part is read back where a cut is in a character, in a repetition, and in data that does not repeat" do
    window = 32_768
    random = Random.new(1)
    noise = random.bytes(window)
    data = {
      "a character of three bytes" => "行列 " * 30_000,
      "a repetition of one byte" => "a" * 200_000,
      "what is as far back as a stream can refer" => noise * 6,
      "what is too far back" => "#{noise}x" * 6,
      "no repetition" => random.bytes(200_000)
    }
    [-1, *1..9].product(data.to_a).each do |level, (name, text)|
      # A chunk that is smaller than the window, as large, and larger.
      [10_000, window, 70_001].each do |chunk_size|
        bytes = deflated(text, level: level, chunk_size: chunk_size, pieces: 50_000)
        stream = Zlib::Inflate.new(-Zlib::MAX_WBITS)
        assert_true(stream.inflate(bytes) == text.b && stream.finished?, "#{name} at level #{level} in chunks of #{chunk_size}")
        assert_equal(bytes.bytesize, stream.total_in)
      end
    end
  end

  test "a chunk refers to the data before it, so that a cut takes little room" do
    block = Random.new(1).bytes(30_000)
    # Each chunk repeats the end of the one before it, which takes its full size without a dictionary.
    whole, cut = [300_001, 30_000].map { |chunk_size| deflated(block * 10, level: 6, chunk_size: chunk_size).bytesize }
    assert_operator(whole, :<, 35_000)
    assert_operator(cut, :<, whole + 2_000)
  end

  test "parts take turns, and each gets its own bytes" do
    outputs = ["".b, "".b]
    owner = Xlsxrb::Ooxml::ChunkedDeflate.new(1, chunk_size: 100)
    parts = outputs.map { |output| owner.part { |bytes| output << bytes } }
    50.times { |i| parts[i % 2].write("#{i % 2}#{"ab" * i}") }
    parts.each(&:finish)
    assert_equal([0, 1].map { |rest| (0...50).select { |i| i % 2 == rest }.map { |i| "#{rest}#{"ab" * i}" }.join }, outputs.map { |bytes| Zlib::Inflate.new(-Zlib::MAX_WBITS).inflate(bytes) })
  end

  test "an interrupted segment is read to its end" do
    # Gives a part of its output at a time, with and without an error, as a stream does when a signal arrives.
    parts = Class.new(Zlib::Deflate) do
      def deflate(data, flush)
        @parts = super.scan(/.{1,5}/mn) unless data.empty?
        raise Zlib::BufError if @parts.size.odd?

        flush_next_out
      end

      def flush_next_out = @parts.shift || "".b
    end
    data = Array.new(99) { |i| "<c>#{i}</c>" }.join
    bytes = Xlsxrb::Ooxml::ZlibStream.__send__(:flush, parts.new(1, -Zlib::MAX_WBITS), data)
    assert_equal(Xlsxrb::Ooxml::ZlibStream.segment(data, 1), bytes)
    assert_equal(data, Zlib::Inflate.new(-Zlib::MAX_WBITS).inflate(bytes))
  end

  test "a segment takes one call of zlib, with and without a dictionary" do
    calls = []
    count = Module.new { define_method(:deflate) { |*arguments| calls << arguments.size and super(*arguments) } }
    Zlib::Deflate.prepend(count)
    [nil, "some data " * 50].each { |dictionary| Xlsxrb::Ooxml::ZlibStream.segment("some data " * 99, 1, dictionary) }
    assert_equal([2, 2], calls)
  ensure
    count&.remove_method(:deflate)
  end

  test "a segment is made without a warning" do
    script = 'require "xlsxrb"; $stdout.binmode.write(Xlsxrb::Ooxml::ZlibStream.segment("data " * 99, 1))'
    output, errors, = Open3.capture3(RbConfig.ruby, "-w", "-I", File.expand_path("../../../lib", __dir__), "-e", script, binmode: true)
    assert_equal([Xlsxrb::Ooxml::ZlibStream.segment("data " * 99, 1), ""], [output, errors])
  end
end
