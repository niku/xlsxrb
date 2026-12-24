# frozen_string_literal: true

require "test_helper"
require_relative "../../../lib/xlsxrb/ooxml/cfb"

module Xlsxrb
  module Ooxml
    class CfbTest < Test::Unit::TestCase
      cover Xlsxrb::Ooxml::Cfb

      def test_cfb_write_and_read_streams
        streams = {
          "EncryptionInfo" => "Sample Encryption Info XML data <encryption>...</encryption>".b,
          "EncryptedPackage" => ("A" * 5000).b # Spans multiple sectors (> 512 bytes)
        }

        cfb_bytes = Cfb::Writer.write(streams)
        assert_operator cfb_bytes.bytesize, :>, 512
        assert_true Cfb::Reader.cfb?(cfb_bytes)

        reader = Cfb::Reader.new(cfb_bytes)
        assert_equal %w[EncryptionInfo EncryptedPackage], reader.stream_names

        info_read = reader.read_stream("EncryptionInfo")
        assert_equal streams["EncryptionInfo"], info_read

        pkg_read = reader.read_stream("EncryptedPackage")
        assert_equal streams["EncryptedPackage"], pkg_read

        # Non-existent stream
        assert_nil reader.read_stream("NonExistentStream")
      end

      def test_cfb_predicate_and_corrupt_data
        assert_false Cfb::Reader.cfb?(nil)
        assert_false Cfb::Reader.cfb?("")
        assert_false Cfb::Reader.cfb?("short".b)
        assert_false Cfb::Reader.cfb?(123)
        assert_false Cfb::Reader.cfb?(:symbol)
        assert_false Cfb::Reader.cfb?("日本語テキスト".encode(Encoding::UTF_8))
        assert_false Cfb::Reader.cfb?((+"\xFF\xFEabc").force_encoding(Encoding::UTF_8))

        plain_zip = "PK\x03\x04SomeZipData".b
        assert_false Cfb::Reader.cfb?(plain_zip)
        assert_raise(Xlsxrb::Error) do
          Cfb::Reader.new(plain_zip)
        end

        # Header matching magic but too small (< 512 bytes)
        corrupted_short_cfb = Cfb::MAGIC + ("\x00".b * 100)
        assert_raise(Xlsxrb::Error) do
          Cfb::Reader.new(corrupted_short_cfb)
        end

        valid_cfb = Cfb::Writer.write({ "Test" => "Data".b })

        # Corrupted major version
        corrupted_ver = valid_cfb.dup
        corrupted_ver[0x1A, 2] = [99].pack("v")
        assert_raise(Xlsxrb::Error) { Cfb::Reader.new(corrupted_ver) }

        # Corrupted sector shift
        corrupted_shift = valid_cfb.dup
        corrupted_shift[0x1E, 2] = [20].pack("v")
        assert_raise(Xlsxrb::Error) { Cfb::Reader.new(corrupted_shift) }

        # Corrupted mini sector shift
        corrupted_mini_shift = valid_cfb.dup
        corrupted_mini_shift[0x20, 2] = [12].pack("v")
        assert_raise(Xlsxrb::Error) { Cfb::Reader.new(corrupted_mini_shift) }
      end

      # Version 4 files have 4,096-byte sectors, and their header takes the whole first one.
      def test_cfb_reads_version_4_files
        sector_size = 4096
        payload = Array.new(5000) { |i| i % 251 }.pack("C*")
        end_of_chain = 0xFFFFFFFE
        free = 0xFFFFFFFF
        dir_entry = lambda do |name, type, child, start, size|
          utf16 = "#{name}\0".encode("UTF-16LE").b
          utf16.ljust(64, "\0".b) + [utf16.bytesize, type, 1, free, free, child].pack("vCCVVV") +
            ("\0".b * 36) + [start, size].pack("VQ<")
        end

        header = "\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1".b + ("\0".b * 16) +
                 [0x3E, 4, 0xFFFE, 12, 6].pack("v5") + ("\0".b * 6) +
                 [1, 1, 1, 0, 4096, end_of_chain, 0, end_of_chain, 0].pack("V9") +
                 ([0] + ([free] * 108)).pack("V109")
        # Sector 0 is the FAT, sector 1 the directory, and sectors 2 and 3 the stream.
        fat = [0xFFFFFFFD, end_of_chain, 3, end_of_chain].pack("V4").ljust(sector_size, "\xFF".b)
        directory = (dir_entry.call("Root Entry", Cfb::OBJ_ROOT, 1, end_of_chain, 0) +
                     dir_entry.call("Data", Cfb::OBJ_STREAM, free, 2, payload.bytesize)).ljust(sector_size, "\0".b)
        file = header.ljust(sector_size, "\0".b) + fat + directory + payload.ljust(sector_size * 2, "\0".b)

        reader = Cfb::Reader.new(file)
        assert_equal ["Data"], reader.stream_names
        assert_equal payload, reader.read_stream("Data")

        # The file may end where the last stream ends, without padding the sector, as some
        # files written by Excel 2007 do.
        unpadded = Cfb::Reader.new(file[0, (sector_size * 3) + payload.bytesize])
        assert_equal payload, unpadded.read_stream("Data")

        # A file cut short inside the stream has the bytes before the cut.
        cut = Cfb::Reader.new(file[0, (sector_size * 4) + 100])
        assert_equal payload[0, sector_size + 100], cut.read_stream("Data")
      end

      def test_cfb_dir_entry_predicates
        entry_stream = Cfb::DirEntry.new(name: "TestStream", type: Cfb::OBJ_STREAM)
        assert_true entry_stream.stream?
        assert_false entry_stream.root?
        assert_false entry_stream.storage?

        entry_root = Cfb::DirEntry.new(name: "Root", type: Cfb::OBJ_ROOT)
        assert_false entry_root.stream?
        assert_true entry_root.root?
        assert_false entry_root.storage?

        entry_storage = Cfb::DirEntry.new(name: "Storage", type: Cfb::OBJ_STORAGE)
        assert_false entry_storage.stream?
        assert_false entry_storage.root?
        assert_true entry_storage.storage?
      end

      def test_cfb_multi_sector_directory_and_multi_sector_fat
        streams = {
          "EmptyStream" => "".b,
          "MiniA" => ("m" * 100).b,
          "MiniB" => ("n" * 4095).b,
          "RegularSmall" => ("r" * 4096).b,
          "LargePackage" => (0...75_000).map { |i| (i % 251).chr }.join.b,
          "TrailingMeta" => "<meta/>".b
        }

        cfb_bytes = Cfb::Writer.write(streams)
        reader = Cfb::Reader.new(cfb_bytes)
        assert_equal streams.keys, reader.stream_names

        streams.each do |name, expected|
          assert_equal expected, reader.read_stream(name)
        end
      end

      def test_cfb_difat_chain_beyond_109_fat_sectors
        payload = ("D" * 7_200_000).b
        cfb_bytes = Cfb::Writer.write({ "HugeStream" => payload })
        reader = Cfb::Reader.new(cfb_bytes)
        assert_equal ["HugeStream"], reader.stream_names
        assert_equal payload, reader.read_stream("HugeStream")
      end

      def test_cfb_oversized_uint64_stream_size_and_truncated_difat_sector
        # 1. Oversized uint64 (>= 2**63) StreamSize in directory entry must not raise RangeError.
        payload = ("A" * 5000).b
        cfb_bytes = Cfb::Writer.write({ "Payload" => payload })
        name_marker = "Payload\u0000".encode("UTF-16LE").b
        entry_offset = cfb_bytes.index(name_marker)
        assert_not_nil entry_offset
        assert_equal 0, (entry_offset - 512) % 128

        corrupted = cfb_bytes.dup
        corrupted[entry_offset + 0x78, 8] = [0xFFFF_FFFF_FFFF_FFFF].pack("Q<")
        regular_data = Cfb::Reader.new(corrupted).read_stream("Payload")
        assert_equal 5120, regular_data.bytesize
        assert_true regular_data.start_with?(payload)

        # 2. Oversized uint64 size passed to read_mini_stream_data must not raise RangeError.
        mini_payload = ("B" * 100).b
        mini_reader = Cfb::Reader.new(Cfb::Writer.write({ "Mini" => mini_payload }))
        mini_data = mini_reader.send(:read_mini_stream_data, 0, 0xFFFF_FFFF_FFFF_FFFF)
        assert_true mini_data.start_with?(mini_payload)

        # 3. Out-of-range @first_difat_sector must not raise NoMethodError.
        out_of_range_difat = cfb_bytes.dup
        out_of_range_difat[0x44, 4] = [9999].pack("V")
        assert_nothing_raised { Cfb::Reader.new(out_of_range_difat) }

        # 4. Truncated DIFAT sector (short sector < 512 bytes) must not raise NoMethodError.
        difat_cfb = Cfb::Writer.write({ "Huge" => ("D" * 7_200_000).b })
        first_difat_sector = difat_cfb[0x44, 4].unpack1("V")
        truncated_difat = difat_cfb[0, ((first_difat_sector + 1) * 512) + 200]
        assert_nothing_raised { Cfb::Reader.new(truncated_difat) }
      end
    end

    # Compares whole written files. It names the writer it covers, so a mutation of the writer runs only this class.
    class CfbWriterTest < Test::Unit::TestCase
      cover Xlsxrb::Ooxml::Cfb::Writer

      FREE = 0xFFFFFFFF
      END_OF_CHAIN = 0xFFFFFFFE
      FAT_SECTOR = 0xFFFFFFFD
      DIFAT_SECTOR = 0xFFFFFFFC

      # A file with no streams is a header, a directory sector with the root entry, and a FAT sector.
      def test_cfb_writer_writes_an_empty_file
        directory = written_dir_entry("Root Entry", Cfb::OBJ_ROOT, start: END_OF_CHAIN, size: 0) + ("\0".b * 384)
        fat = written_table([END_OF_CHAIN, FAT_SECTOR])
        expected = written_header(fat_sectors: [1], directory: 0) + directory + fat
        assert_written(expected, Cfb::Writer.write({}))
      end

      # A stream under 4,096 bytes is stored in 64-byte mini sectors inside the root entry's stream.
      def test_cfb_writer_writes_a_stream_in_mini_sectors
        data = written_bytes(100, 3)
        mini_stream = data.ljust(512, "\0".b)
        mini_fat = written_table([1, END_OF_CHAIN])
        directory = written_dir_entry("Root Entry", Cfb::OBJ_ROOT, child: 1, start: 0, size: 128) +
                    written_dir_entry("A", Cfb::OBJ_STREAM, start: 0, size: 100) + ("\0".b * 256)
        fat = written_table([END_OF_CHAIN, END_OF_CHAIN, END_OF_CHAIN, FAT_SECTOR])
        expected = written_header(fat_sectors: [3], directory: 2, mini_fat: [1, 1]) + mini_stream + mini_fat + directory + fat
        assert_written(expected, Cfb::Writer.write({ "A" => data }))
      end

      # A stream of 4,096 bytes or more is stored in sectors of its own.
      def test_cfb_writer_writes_a_stream_in_sectors
        data = written_bytes(5000, 5)
        directory = written_dir_entry("Root Entry", Cfb::OBJ_ROOT, child: 1, start: END_OF_CHAIN, size: 0) +
                    written_dir_entry("A", Cfb::OBJ_STREAM, start: 0, size: 5000) + ("\0".b * 256)
        fat = written_table([*1..9, END_OF_CHAIN, END_OF_CHAIN, FAT_SECTOR])
        expected = written_header(fat_sectors: [11], directory: 10) + data.ljust(5120, "\0".b) + directory + fat
        assert_written(expected, Cfb::Writer.write({ "A" => data }))
      end

      # Streams of every kind in one file: empty, in mini sectors (one that fills its last mini sector
      # and two that do not), and in sectors (one that fills its last sector and one that does not).
      def test_cfb_writer_lays_out_streams_of_every_size
        streams = {
          "Empty" => "".b, "mini" => written_bytes(64, 1), "edge" => written_bytes(4095, 2),
          "Big" => written_bytes(4096, 3), "Tail" => written_bytes(4097, 4), "ALongerName" => "x".b
        }
        # Sectors 0-7 hold Big, 8-16 Tail, 17-25 the mini stream, 26 the mini FAT, 27-28 the directory, and 29 the FAT.
        mini_stream = streams["mini"] + streams["edge"].ljust(4096, "\0".b) + "x".b.ljust(64, "\0".b)
        mini_fat = written_table([END_OF_CHAIN, *2..64, END_OF_CHAIN, END_OF_CHAIN])
        # A shorter name goes to the left whatever its letters, and names of one length are ordered without
        # regard to case. Each entry is placed under the first stream.
        directory = written_dir_entry("Root Entry", Cfb::OBJ_ROOT, child: 1, start: 17, size: 4224) +
                    written_dir_entry("Empty", Cfb::OBJ_STREAM, left: 2, right: 6, start: END_OF_CHAIN, size: 0) +
                    written_dir_entry("mini", Cfb::OBJ_STREAM, left: 3, right: 5, start: 0, size: 64) +
                    written_dir_entry("edge", Cfb::OBJ_STREAM, left: 4, start: 1, size: 4095) +
                    written_dir_entry("Big", Cfb::OBJ_STREAM, start: 0, size: 4096) +
                    written_dir_entry("Tail", Cfb::OBJ_STREAM, start: 8, size: 4097) +
                    written_dir_entry("ALongerName", Cfb::OBJ_STREAM, start: 65, size: 1) + ("\0".b * 128)
        fat = written_table([*1..7, END_OF_CHAIN, *9..16, END_OF_CHAIN, *18..25, END_OF_CHAIN, END_OF_CHAIN, 28, END_OF_CHAIN, FAT_SECTOR])
        expected = written_header(fat_sectors: [29], directory: 27, mini_fat: [26, 1]) +
                   streams["Big"] + streams["Tail"].ljust(4608, "\0".b) + mini_stream.ljust(4608, "\0".b) + mini_fat + directory + fat
        assert_written(expected, Cfb::Writer.write(streams))
      end

      # The directory takes whole sectors of four entries, and the entries past the last stream are blank.
      def test_cfb_writer_starts_a_directory_sector_for_a_fifth_entry
        directory = written_dir_entry("Root Entry", Cfb::OBJ_ROOT, child: 1, start: END_OF_CHAIN, size: 0) +
                    written_dir_entry("A", Cfb::OBJ_STREAM, right: 2, start: END_OF_CHAIN, size: 0) +
                    written_dir_entry("B", Cfb::OBJ_STREAM, right: 3, start: END_OF_CHAIN, size: 0) +
                    written_dir_entry("C", Cfb::OBJ_STREAM, right: 4, start: END_OF_CHAIN, size: 0) +
                    written_dir_entry("D", Cfb::OBJ_STREAM, start: END_OF_CHAIN, size: 0) + ("\0".b * 384)
        fat = written_table([1, END_OF_CHAIN, FAT_SECTOR])
        expected = written_header(fat_sectors: [2], directory: 0) + directory + fat
        assert_written(expected, Cfb::Writer.write({ "A" => "", "B" => "", "C" => "", "D" => "" }))
      end

      # A name and its terminator take up to 64 bytes of a directory entry: 31 UTF-16 code units and no more.
      def test_cfb_writer_raises_for_a_name_that_does_not_fit_a_directory_entry
        longest = "n" * 31
        directory = written_dir_entry("Root Entry", Cfb::OBJ_ROOT, child: 1, start: END_OF_CHAIN, size: 0) +
                    written_dir_entry(longest, Cfb::OBJ_STREAM, start: END_OF_CHAIN, size: 0) + ("\0".b * 256)
        expected = written_header(fat_sectors: [1], directory: 0) + directory + written_table([END_OF_CHAIN, FAT_SECTOR])
        assert_written(expected, Cfb::Writer.write({ longest => "" }))

        too_long = "n" * 32
        error = assert_raise(Xlsxrb::Error) { Cfb::Writer.write({ too_long => "" }) }
        assert_equal("CFB entry name is longer than 31 UTF-16 code units: #{too_long.inspect}", error.message)
        # A character outside the Basic Multilingual Plane is two code units.
        assert_raise(Xlsxrb::Error) { Cfb::Writer.write({ "\u{1F600}" * 16 => "" }) }
        assert_nothing_raised { Cfb::Writer.write({ "#{"\u{1F600}" * 15}n" => "" }) }
      end

      # A stream given as text is stored as its bytes, whatever its encoding says.
      def test_cfb_writer_stores_text_as_bytes
        short = "\u00E9" * 40
        long = "\u00E9" * 3000
        assert_equal([Encoding::UTF_8, 80, 6000], [short.encoding, short.bytesize, long.bytesize])
        assert_written(Cfb::Writer.write({ "Short" => short.b, "Long" => long.b }), Cfb::Writer.write({ "Short" => short, "Long" => long }))
      end

      # The FAT has an entry for every sector, its own included, so 127 sectors beside the directory
      # take a second FAT sector. The header lists 109 FAT sectors; a file that needs more lists the
      # rest in DIFAT sectors of 127 entries each, which follow the FAT sectors and are chained to
      # one another, and which take FAT entries too.
      def test_cfb_writer_sizes_the_fat_and_adds_difat_sectors_past_109_fat_sectors
        [
          [64_512, 1, 0], [64_513, 2, 0], [7_087_104, 109, 0], [7_087_105, 110, 1],
          [7_151_616, 110, 1], [7_151_617, 111, 1], [15_344_640, 236, 1], [15_344_641, 237, 2]
        ].each do |size, fat_count, difat_count|
          data = written_bytes(size, 7)
          data_sectors = (size + 511) / 512
          fat_ids = Array.new(fat_count) { |index| data_sectors + 1 + index }
          first_difat = data_sectors + 1 + fat_count
          chain = [*1...data_sectors, END_OF_CHAIN, END_OF_CHAIN] + ([FAT_SECTOR] * fat_count) + ([DIFAT_SECTOR] * difat_count)
          fat = (chain + ([FREE] * ((fat_count * 128) - chain.size))).pack("V*")
          difat = fat_ids.drop(109).each_slice(127).with_index.map do |ids, index|
            following = index == difat_count - 1 ? END_OF_CHAIN : first_difat + index + 1
            (ids + ([FREE] * (127 - ids.size)) + [following]).pack("V*")
          end
          directory = written_dir_entry("Root Entry", Cfb::OBJ_ROOT, child: 1, start: END_OF_CHAIN, size: 0) +
                      written_dir_entry("A", Cfb::OBJ_STREAM, start: 0, size: size) + ("\0".b * 256)
          header = written_header(fat_sectors: fat_ids, directory: data_sectors, difat: difat_count.zero? ? [END_OF_CHAIN, 0] : [first_difat, difat_count])
          expected = header + data.ljust(data_sectors * 512, "\0".b) + directory + fat + difat.join
          assert_written(expected, Cfb::Writer.write({ "A" => data }), "#{size} bytes")
        end
      end

      private

      # Bytes that differ from one position to the next, so that a sector out of place is noticed.
      def written_bytes(size, seed)
        pattern = Array.new(251) { |index| (index + seed) % 251 }.pack("C*")
        (pattern * ((size / 251) + 1))[0, size]
      end

      # The header of a version 3 file: 512-byte sectors, 64-byte mini sectors, and no directory sector count.
      def written_header(fat_sectors:, directory:, mini_fat: [END_OF_CHAIN, 0], difat: [END_OF_CHAIN, 0])
        listed = fat_sectors.first(109)
        Cfb::MAGIC + ("\0".b * 16) + [0x3B, 3, 0xFFFE, 9, 6].pack("v5") + ("\0".b * 6) +
          [0, fat_sectors.size, directory, 0, 4096, *mini_fat, *difat].pack("V9") +
          (listed + ([FREE] * (109 - listed.size))).pack("V109")
      end

      def written_dir_entry(name, type, start:, size:, left: FREE, right: FREE, child: FREE)
        utf16 = "#{name}\0".encode("UTF-16LE").b
        utf16.ljust(64, "\0".b) + [utf16.bytesize, type, 0, left, right, child].pack("vCCVVV") + ("\0".b * 36) + [start, size].pack("VQ<")
      end

      # One sector of 32-bit entries, the unused ones free.
      def written_table(entries)
        (entries + ([FREE] * (128 - entries.size))).pack("V128")
      end

      # Compares whole files without printing them, and names the first sector that differs.
      def assert_written(expected, actual, message = nil)
        differing = if expected == actual
                      nil
                    else
                      offset = (0...[expected.bytesize, actual.bytesize].min).find { |index| expected.getbyte(index) != actual.getbyte(index) }
                      "sizes #{expected.bytesize} and #{actual.bytesize}, first difference at byte #{offset.inspect}"
                    end
        assert_nil(differing, message)
      end
    end
  end
end
