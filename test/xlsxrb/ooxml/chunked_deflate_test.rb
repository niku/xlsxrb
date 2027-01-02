# frozen_string_literal: true

require "test_helper"
require "etc"
require "open3"
require "timeout"

class ChunkedDeflateTest < Test::Unit::TestCase
  # Few cells that fill more than one chunk of a sheet and of the shared strings.
  ROWS = Array.new(450) { |i| [i, "#{i} is a long text " * 150, Xlsxrb.formula(Array.new(25) { |n| "\"#{"#{i * n} " * 30}\"" }.join("&"), cached_value: 0.5)] }.freeze
  # An output that cannot be read or sought in, and that fails once it has +room+ bytes.
  Sink = Struct.new(:room, :bytes, :error) do
    def write(data)
      raise error if room && bytes.bytesize > room

      bytes << data
      data.bytesize
    end
  end

  def self.rows = ->(w) { w.sheet("S") { |s| ROWS.each { |row| s.row(row) } } }

  def silence
    verbose = $VERBOSE
    $VERBOSE = nil
    yield
  ensure
    $VERBOSE = verbose
  end

  # The default on a machine with 8 processors, with these files in place of those of Linux.
  def threads_with(files)
    Dir.mktmpdir do |dir|
      files.each do |name, text|
        FileUtils.mkdir_p(File.dirname(File.join(dir, name)))
        File.binwrite(File.join(dir, name), text)
      end
      Xlsxrb::Ooxml::ChunkedDeflate.default_threads(processors: 8, cgroup: dir)
    end
  end

  # Runs the block in a thread group of its own, and returns its value and the threads that are left.
  def in_group(enclosed: false)
    group = ThreadGroup.new
    start = Thread::Queue.new
    runner = Thread.new do
      start.pop
      yield(group)
    end
    runner.report_on_exception = false
    group.add(runner)
    group.enclose if enclosed
    start << true
    runner.join
    [runner.value, group.list]
  end

  def sheets(bytes) = Xlsxrb.load(StringIO.new(bytes)).sheets

  def archive(data, level, threads)
    output = StringIO.new("".b)
    zip = Xlsxrb::Ooxml::ZipWriter.new(output, compression_level: level, compression_threads: threads)
    zip.start_entry("streamed")
    (0...data.bytesize).step(300_000) { |place| zip.write_data(data.byteslice(place, 300_000)) }
    zip.finish_entry
    zip.add_binary_entry("whole", data)
    zip.close
    output.string
  end

  def deflated(data, threads:, level: 1, chunk_size: 1000, pieces: 300)
    bytes = "".b
    owner = Xlsxrb::Ooxml::ChunkedDeflate.new(level, threads: threads, chunk_size: chunk_size)
    part = owner.part { |segment| bytes << segment }
    (0...data.bytesize).step(pieces) { |place| part.write(data.byteslice(place, pieces)) }
    part.finish
    bytes
  end

  test "the bytes depend on the level and the chunk size, and not on the threads or the pieces" do
    data = Array.new(3_000) { |i| "é#{i * i}" }.join
    [1, 6].each do |level|
      expected = deflated(data, threads: 1, level: level)
      assert_equal(data.b, Zlib::Inflate.new(-Zlib::MAX_WBITS).inflate(expected))
      [[0, 300], [0, 2500], [1, 7], [2, 300], [7, 1000], [3, 2500], [7, data.bytesize]].each do |threads, pieces|
        assert_equal(expected, deflated(data, threads: threads, level: level, pieces: pieces))
      end
      assert_not_equal(expected, deflated(data, threads: 1, level: level, chunk_size: 500))
    end
  end

  test "data of no bytes, of one chunk, and of several whole chunks makes a stream" do
    [0, 1, 999, 1000, 1001, 2000, 5000].product([0, 2]).each do |size, threads|
      data = ("abcdefg" * 715)[0, size]
      bytes = deflated(data, threads: threads)
      stream = Zlib::Inflate.new(-Zlib::MAX_WBITS)
      assert_equal(data, stream.inflate(bytes))
      assert_true(stream.finished?)
      assert_equal(bytes, Xlsxrb::Ooxml::ChunkedDeflate.new(1, threads: threads, chunk_size: 1000).deflate(data))
      # A part that is smaller than a chunk is an ordinary stream.
      assert_equal(size < 1000, bytes == Xlsxrb::Ooxml::ZlibStream.deflate(data, 1))
    end
  end

  test "an entry has the same bytes for any number of threads, below, at, and above the size of a chunk" do
    text = Array.new(160_000) { |i| "<v>#{(i * 7919) % 10_007}</v>" }.join
    chunk = Xlsxrb::Ooxml::ChunkedDeflate::CHUNK_SIZE
    [0, 1, 6, 9].product([chunk - 1, chunk, chunk + 1]).each do |level, size|
      data = text.byteslice(0, size)
      entries = [0, 1, 2, 7].map { |threads| archive(data, level, threads) }
      entries << in_group(enclosed: true) { archive(data, level, 2) }.first
      assert_equal([true] * 5, entries.map { |bytes| bytes == entries.first }, "#{size} bytes at level #{level}")
      names = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(entries.first)) { |zip| %w[streamed whole].map { |name| zip.read_entry(name).b == data } }
      assert_equal([true, true], names)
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
        bytes = deflated(text, threads: 2, level: level, chunk_size: chunk_size, pieces: 50_000)
        stream = Zlib::Inflate.new(-Zlib::MAX_WBITS)
        assert_true(stream.inflate(bytes) == text.b && stream.finished?, "#{name} at level #{level} in chunks of #{chunk_size}")
        assert_equal(bytes.bytesize, stream.total_in)
      end
    end
  end

  test "a chunk refers to the data before it, so that a cut takes little room" do
    block = Random.new(1).bytes(30_000)
    # Each chunk repeats the end of the one before it, which takes its full size without a dictionary.
    whole, cut = [300_001, 30_000].map { |chunk_size| deflated(block * 10, threads: 0, level: 6, chunk_size: chunk_size).bytesize }
    assert_operator(whole, :<, 35_000)
    assert_operator(cut, :<, whole + 2_000)
  end

  test "parts take turns, and each gets its own bytes" do
    outputs = ["".b, "".b]
    owner = Xlsxrb::Ooxml::ChunkedDeflate.new(1, threads: 3, chunk_size: 100)
    parts = outputs.map { |output| owner.part { |bytes| output << bytes } }
    50.times { |i| parts[i % 2].write("#{i % 2}#{"ab" * i}") }
    parts.each(&:finish)
    assert_equal([0, 1].map { |rest| (0...50).select { |i| i % 2 == rest }.map { |i| "#{rest}#{"ab" * i}" }.join }, outputs.map { |bytes| Zlib::Inflate.new(-Zlib::MAX_WBITS).inflate(bytes) })
  end

  test "no more threads are at work than were asked for" do
    [1, 3].each do |threads|
      most, left = in_group do |group|
        sizes = []
        owner = Xlsxrb::Ooxml::ChunkedDeflate.new(9, threads: threads, chunk_size: 50_000)
        part = owner.part { |_| nil }
        40.times do |i|
          part.write("#{i} of some data " * 3_000)
          sizes << (group.list.size - 1)
        end
        part.finish
        sizes.max
      end
      assert_operator(most, :<=, threads)
      assert_empty(left)
    end
  end

  test "a chunk is compressed by the caller if no thread can be made" do
    data = "some data of a part " * 500
    bytes, = in_group(enclosed: true) { deflated(data, threads: 2) }
    assert_equal(deflated(data, threads: 2), bytes)
  end

  test "an error of a thread is raised to the caller, and a thread that was killed is reported" do
    _, left = in_group do
      assert_raise(Zlib::StreamError) { deflated("x" * 5000, threads: 2, level: 42) }
    end
    assert_empty(left)

    owner = Xlsxrb::Ooxml::ChunkedDeflate.new(1, threads: 2, chunk_size: 10)
    owner.define_singleton_method(:new_thread) { |_, _| Thread.new { Thread.current.kill } }
    error = assert_raise(Xlsxrb::Error) { owner.deflate("x" * 15) }
    assert_equal("A thread that compresses the file was stopped", error.message)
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

  test "a file is the same for any number of threads, and has what was written" do
    workbook = Xlsxrb.build(&self.class.rows)
    { stream: ->(**options) { Xlsxrb.write(**options, &self.class.rows) }, workbook: ->(**options) { Xlsxrb.write(workbook, **options) } }.each_value do |write|
      [0, 1, 6, 9].each do |level|
        files = [0, 1, 2, 63, nil].map { |threads| write.call(compression_level: level, compression_threads: threads) }
        assert_equal(1, files.uniq.size, "level #{level}")
        assert_equal(ROWS.map { |row| row[0, 2] }, sheets(files.first).first.rows.map { |row| row.values[0, 2] })
      end
      assert_equal(write.call(compression_threads: 0), write.call)
    end
  end

  test "an encrypted file has the same archive for any number of threads" do
    plain = Xlsxrb.write(compression_threads: 0, &self.class.rows)
    [0, 2].each do |threads|
      locked = Xlsxrb.write(compression_threads: threads, password: "secret", &self.class.rows)
      assert_equal(plain, Xlsxrb::Ooxml::Crypto.decrypt(locked, "secret"))
    end
  end

  test "a workbook of small parts and one that is stored need no thread" do
    small = ->(w) { 5.times { |i| w.sheet("S#{i}") { |s| s.row([i, "text"]) } } }
    made = []
    watch = Module.new { define_method(:new_thread) { |chunk, dictionary| made << chunk.bytesize and super(chunk, dictionary) } }
    Xlsxrb::Ooxml::ChunkedDeflate.prepend(watch)
    assert_equal(Xlsxrb.write(compression_threads: 0, &small), Xlsxrb.write(compression_threads: 4, &small))
    stored = [0, 4].map { |threads| Xlsxrb.write(compression_level: 0, compression_threads: threads, &self.class.rows) }
    assert_equal(stored[0], stored[1])
    assert_empty(made)
    Xlsxrb.write(compression_threads: 4, &self.class.rows)
    assert_equal([1_048_576], made.uniq)
  ensure
    watch&.remove_method(:new_thread)
  end

  test "the number of threads without compression_threads is that of the usable processors less one" do
    { 1 => 0, 2 => 1, 3 => 2, 8 => 7, 96 => 95 }.each do |processors, threads|
      assert_equal(threads, Xlsxrb::Ooxml::ChunkedDeflate.default_threads(processors: processors, cgroup: nil))
    end
    assert_equal(Xlsxrb::Ooxml::ChunkedDeflate.default_threads, Xlsxrb::DEFAULT_COMPRESSION_THREADS)
    assert_operator(Xlsxrb::DEFAULT_COMPRESSION_THREADS, :<=, Etc.nprocessors - 1)
  end

  test "a limit on the CPU time counts as the processors whose time it is, rounded down" do
    limits = {
      "max 100000\n" => 7, "50000 100000\n" => 0, "100000 100000\n" => 0, "199999 100000\n" => 0, "200000 100000\n" => 1, "399999 100000\n" => 2,
      "400000 100000\n" => 3, "40000 10000\n" => 3, "1600000 100000\n" => 7
    }
    limits.each { |text, threads| assert_equal(threads, threads_with("cpu.max" => text), text) }
    { "-1\n" => 7, "0\n" => 7, "50000\n" => 0, "100000\n" => 0, "400000\n" => 3, "1600000\n" => 7 }.each do |quota, threads|
      files = { "cpu,cpuacct/cpu.cfs_quota_us" => quota, "cpu,cpuacct/cpu.cfs_period_us" => "100000\n" }
      assert_equal(threads, threads_with(files), quota)
      assert_equal(2, threads_with(files.merge("cpu.max" => "300000 100000\n")), "version 2 goes first")
    end
  end

  test "a limit on the CPU time that cannot be read counts as none" do
    assert_equal(7, threads_with({}))
    ["", "\n", "400000", "400000 0", "400000 -1", "-1 100000", "many 100000", "4e5 100000", "\xFF\xFE 1", "max"].each do |text|
      assert_equal(7, threads_with("cpu.max" => text), text.inspect)
    end
    assert_equal(7, threads_with("cpu,cpuacct/cpu.cfs_quota_us" => "400000"))
    assert_equal(7, threads_with("cpu,cpuacct/cpu.cfs_quota_us" => "400000", "cpu,cpuacct/cpu.cfs_period_us" => "0"))
    # A directory cannot be read, for root neither.
    assert_equal(7, threads_with("cpu.max/file" => "400000 100000"))
  end

  test "a machine that does not tell its processors counts as one" do
    [NotImplementedError.new("nprocessors() function is unimplemented on this machine"), Errno::ENOENT.new, NoMethodError.new].each do |error|
      count = Etc.method(:nprocessors)
      silence { Etc.define_singleton_method(:nprocessors) { raise error } }
      assert_equal(0, Xlsxrb::Ooxml::ChunkedDeflate.default_threads)
    ensure
      silence { Etc.define_singleton_method(:nprocessors, count) }
    end
    Xlsxrb::Ooxml::ChunkedDeflate.define_singleton_method(:require) { |name| raise LoadError, "cannot load such file -- #{name}" }
    assert_equal(0, Xlsxrb::Ooxml::ChunkedDeflate.default_threads)
  ensure
    Xlsxrb::Ooxml::ChunkedDeflate.singleton_class.send(:remove_method, :require)
  end

  test "a file is the same where no thread can be made, no processors are counted, and no cgroup is there, as in WebAssembly" do
    missing = <<~RUBY
      require "etc"
      Etc.define_singleton_method(:nprocessors) { raise NotImplementedError }
      Thread.define_singleton_method(:new) { |*| raise NotImplementedError }
    RUBY
    write = <<~RUBY
      require "xlsxrb"
      files = [nil, 7, 0].map do |threads|
        Xlsxrb.write(compression_threads: threads) do |w|
          w.sheet("S") { |s| 450.times { |i| s.row([i, "\#{i} is a long text " * 150, i * 0.5] * 3) } }
        end
      end
      print [Xlsxrb::DEFAULT_COMPRESSION_THREADS, *files.map { |file| OpenSSL::Digest::SHA256.hexdigest(file) }].join(" ")
    RUBY
    alone, with_threads = [missing + write, write].map do |script|
      output, status = Open3.capture2(RbConfig.ruby, "-W0", *$LOAD_PATH.map { |path| "-I#{path}" }, "-e", script)
      assert_true(status.success?)
      output.split
    end
    assert_equal("0", alone[0])
    assert_equal(with_threads.drop(1), alone.drop(1))
    assert_equal(1, alone.drop(1).uniq.size)
  end

  test "a path, a pipe, and a password take files that are compressed in threads" do
    expected = Xlsxrb.write(compression_threads: 2, &self.class.rows)
    Tempfile.create(["threads", ".xlsx"]) do |file|
      assert_equal(expected.bytesize, Xlsxrb.write(file.path, compression_threads: 3, &self.class.rows))
      assert_equal(expected, File.binread(file.path))
    end

    reader, writer = IO.pipe(binmode: true)
    copy = Thread.new { reader.read }
    Xlsxrb.write(writer, compression_threads: 2, &self.class.rows)
    writer.close
    assert_equal(sheets(expected), sheets(copy.value))

    locked = Xlsxrb.write(compression_threads: 2, password: "secret", &self.class.rows)
    assert_equal(sheets(expected), Xlsxrb.load(StringIO.new(locked), password: "secret").sheets)
  ensure
    reader&.close
  end

  test "entries that need ZIP64, whole entries, and copied entries are written with threads" do
    large = Array.new(150_000) { |i| "data #{i * 7}," }.join
    [StringIO.new("".b), Sink.new(nil, "".b)].each do |target|
      zip = Xlsxrb::Ooxml::ZipWriter.new(target, compression_threads: 2)
      zip.instance_variable_set(:@zip64_limit, 1000)
      zip.start_entry("streamed")
      zip.write_data(large)
      zip.finish_entry
      zip.add_binary_entry("whole", large)
      raw = Xlsxrb::Ooxml::ZlibStream.deflate("copied", 1)
      zip.copy_raw_entry("raw", StringIO.new(raw), data_offset: 0, compressed_size: raw.bytesize, uncompressed_size: 6, crc32: Zlib.crc32("copied"))
      zip.close
      bytes = target.is_a?(StringIO) ? target.string : target.bytes
      entries = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |archive| %w[streamed whole raw].map { |name| archive.read_entry(name).b } }
      assert_equal([large, large, "copied"], entries)
    end
  end

  test "no thread is left after an error, and the error is the one that was raised" do
    error = IOError.new("the disk is gone")
    writes = {
      "the block" => -> { Xlsxrb.write(StringIO.new, compression_threads: 3) { |w| self.class.rows.call(w) && raise(error) } },
      "the middle of a sheet" => -> { Xlsxrb.write(StringIO.new, compression_threads: 3) { |w| w.sheet("S") { |s| ROWS.each_with_index { |row, i| i == 400 ? raise(error) : s.row(row) } } } },
      "the output" => -> { Xlsxrb.write(Sink.new(5_000, "".b, error), compression_threads: 3, &self.class.rows) },
      "the output of a workbook" => -> { Xlsxrb.write(Sink.new(5_000, "".b, error), @workbook ||= Xlsxrb.build(&self.class.rows), compression_threads: 3) }
    }
    writes.each do |name, write|
      raised, left = in_group do
        write.call
      rescue IOError => e
        e
      end
      assert_same(error, raised, name)
      assert_empty(left, name)
    end
  end

  test "no thread is left after a write that is interrupted" do
    random = Random.new(1)
    left = Array.new(20) do
      in_group do
        Timeout.timeout(0.001 + (random.rand * 0.05)) { Xlsxrb.write(compression_threads: 3) { |w| w.sheet("S") { |s| loop { s.row(ROWS[random.rand(450)]) } } } }
      rescue Timeout::Error
        nil
      end.last
    end
    assert_empty(left.flatten)
  end

  test "compression_threads is an Integer of 0 or more" do
    # The type check of RBS rejects what is not an Integer before the method sees it.
    (defined?(RBS::Test) ? [-1] : [-1, 1.5, "2", true]).each do |value|
      [-> { Xlsxrb.write(StringIO.new, compression_threads: value) { |w| w.sheet("S") } }, -> { Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") }, compression_threads: value) }].each do |write|
        error = assert_raise(ArgumentError) { write.call }
        assert_equal("Invalid compression_threads: #{value.inspect}. Must be an Integer of 0 or more.", error.message)
      end
    end
  end

  test "a Ractor compresses in threads" do
    omit "RBS::Test runtime hooks are incompatible with Ractor isolation" if defined?(RBS::Test)
    omit "Spawning Ractors is tested on Ruby 4.0 and later" if Gem::Version.new(RUBY_VERSION) < Gem::Version.new("4.0")

    bytes = Ractor.new { Xlsxrb.write(compression_threads: 2) { |w| w.sheet("S") { |s| 700.times { |i| s.row([i, "#{i} text " * 700]) } } } }.value
    assert_equal([699, "699 text " * 700], sheets(bytes).first.rows.last.values)
  end
end
