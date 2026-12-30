# frozen_string_literal: true

# rbs_inline: enabled

require "zlib"
require "stringio"
require "tempfile"
require_relative "zlib_stream"

module Xlsxrb
  module Ooxml
    # Reads ZIP archives using only stdlib (zlib).
    # Supports streaming entry decompression with bounded memory consumption.
    class ZipReader
      LOCAL_HEADER_SIG = "PK\x03\x04".b.freeze
      MAX_UNCOMPRESSED_SIZE = 500 * 1024 * 1024 # 500MB per file limit
      DEFAULT_MAX_TOTAL_UNCOMPRESSED_SIZE = 1024 * 1024 * 1024 # 1 GiB across the entries read on one reader (ADR 0018)
      attr_accessor :max_uncompressed_size, :max_total_uncompressed_size #: Integer?

      # Metadata record for a single archive entry.
      class Entry
        attr_reader :name, :method, :compressed_size, :uncompressed_size, :crc32, :local_header_offset, :data_offset

        #: (name: String, method: Integer, compressed_size: Integer, uncompressed_size: Integer, crc32: Integer, local_header_offset: Integer, data_offset: Integer) -> void
        def initialize(name:, method:, compressed_size:, uncompressed_size:, crc32:, local_header_offset:, data_offset:)
          @name = name
          @method = method
          @compressed_size = compressed_size
          @uncompressed_size = uncompressed_size
          @crc32 = crc32
          @local_header_offset = local_header_offset
          @data_offset = data_offset
        end
      end

      # IO-like stream wrapper that decompresses entry chunks on demand without full buffering.
      class EntryStreamIO
        DEFAULT_CHUNK_SIZE = 65_536

        attr_reader :data_offset, :compressed_size, :compression_method

        #: (untyped io, Integer data_offset, Integer compressed_size, Integer compression_method, ?max_uncompressed_size: Integer?, ?encoding: Encoding?, ?normalize_bom: bool, ?on_bytes: (^(Integer) -> void)?) -> void
        def initialize(io, data_offset, compressed_size, compression_method, max_uncompressed_size: nil, encoding: nil, normalize_bom: true, on_bytes: nil)
          @io = io
          @data_offset = data_offset
          @compressed_size = compressed_size
          @compression_method = compression_method
          @max_uncompressed_size = max_uncompressed_size || ZipReader::MAX_UNCOMPRESSED_SIZE
          @encoding = encoding
          @normalize_bom = normalize_bom
          @on_bytes = on_bytes
          @buffer = +"".b
          # Read offset into @buffer. Consuming by offset instead of slice! avoids moving the
          # rest of the inflated chunk (often ten times the requested length) on every read.
          @buffer_pos = 0
          @bytes_read_compressed = 0
          @total_uncompressed = 0
          @eof = false
          @closed = false
          @bom_checked = false
          @inflater = @compression_method == 8 ? Zlib::Inflate.new(-Zlib::MAX_WBITS) : nil
        end

        #: (?Integer? length) -> String?
        def read(length = nil)
          raise IOError, "closed stream" if @closed

          check_bom_encoding!

          if length.nil?
            result = @buffer.byteslice(@buffer_pos, @buffer.bytesize - @buffer_pos).b
            @buffer = +"".b
            @buffer_pos = 0
            while (chunk = fetch_chunk(DEFAULT_CHUNK_SIZE))
              result << chunk
            end
            result.force_encoding(@encoding) if @encoding
            return result
          end

          return String.new(encoding: @encoding || Encoding::BINARY) if length.zero?

          while @buffer.bytesize - @buffer_pos < length && !@eof
            chunk = fetch_chunk([length - (@buffer.bytesize - @buffer_pos), DEFAULT_CHUNK_SIZE].max)
            break unless chunk

            compact_buffer
            @buffer << chunk
          end

          available = @buffer.bytesize - @buffer_pos
          return nil if available.zero? && @eof

          sliced = @buffer.byteslice(@buffer_pos, [length, available].min)
          @buffer_pos += sliced.bytesize
          compact_buffer if @buffer_pos == @buffer.bytesize
          sliced.force_encoding(@encoding) if @encoding
          sliced
        end

        #: (?Integer chunk_size) { (String) -> void } -> void
        #: (?Integer chunk_size) -> Enumerator[String, void]
        def each_chunk(chunk_size = DEFAULT_CHUNK_SIZE, &block)
          return enum_for(:each_chunk, chunk_size) unless block
          raise IOError, "closed stream" if @closed

          while (chunk = read(chunk_size))
            break if chunk.nil? || chunk.empty?

            yield chunk
          end
        end

        #: () -> void
        def close
          return if @closed

          @closed = true
          begin
            @inflater&.reset
          rescue StandardError
            nil
          end
          @inflater&.close
          @inflater = nil
          @buffer.clear
          @buffer_pos = 0
          nil
        end

        #: () -> bool
        def closed?
          @closed
        end

        #: () -> bool
        def eof?
          @eof && @buffer.bytesize == @buffer_pos
        end

        private

        # Drops the consumed prefix of @buffer.
        def compact_buffer
          return if @buffer_pos.zero?

          if @buffer_pos == @buffer.bytesize
            @buffer.clear
          else
            @buffer = @buffer.byteslice(@buffer_pos, @buffer.bytesize - @buffer_pos)
          end
          @buffer_pos = 0
        end

        def fetch_chunk(chunk_size)
          return nil if @eof || @closed

          if @compression_method.zero?
            remaining = @compressed_size - @bytes_read_compressed
            if remaining <= 0
              @eof = true
              return nil
            end

            read_len = [remaining, chunk_size].min
            @io.seek(@data_offset + @bytes_read_compressed, IO::SEEK_SET)
            raw = @io.read(read_len)
            if raw.nil? || raw.empty?
              @eof = true
              return nil
            end

            @bytes_read_compressed += raw.bytesize
            @total_uncompressed += raw.bytesize
            raise ZipBombError, "ZIP bomb detected: Uncompressed size exceeds #{@max_uncompressed_size} bytes" if @total_uncompressed > @max_uncompressed_size

            @on_bytes&.call(raw.bytesize)

            raw
          elsif @compression_method == 8
            inflated = +""
            while inflated.empty? && !@eof
              if @bytes_read_compressed < @compressed_size
                remaining_compressed = @compressed_size - @bytes_read_compressed
                read_len = [remaining_compressed, chunk_size].min
                @io.seek(@data_offset + @bytes_read_compressed, IO::SEEK_SET)
                raw = @io.read(read_len)
                if raw.nil? || raw.empty?
                  @eof = true
                else
                  @bytes_read_compressed += raw.bytesize
                  inflater = @inflater
                  begin
                    inflated << ZlibStream.run(inflater, raw) if inflater
                  rescue Zlib::Error => e
                    raise ZipError, "Corrupt ZIP entry data: #{e.message}"
                  end
                end
              else
                inflater = @inflater
                if inflater && !inflater.finished?
                  begin
                    inflated << ZlibStream.finish(inflater)
                  rescue Zlib::BufError, Zlib::DataError
                    # Stream ended
                  end
                end
                @eof = true
              end
            end

            @eof = true if @inflater&.finished?

            @total_uncompressed += inflated.bytesize
            raise ZipBombError, "ZIP bomb detected: Uncompressed size exceeds #{@max_uncompressed_size} bytes" if @total_uncompressed > @max_uncompressed_size

            @on_bytes&.call(inflated.bytesize)

            inflated.empty? && @eof ? nil : inflated
          else
            raise ZipError, "Unsupported ZIP compression method: #{@compression_method}"
          end
        end

        def check_bom_encoding!
          return if @bom_checked || !@normalize_bom

          @bom_checked = true
          peek = fetch_chunk(DEFAULT_CHUNK_SIZE)
          return unless peek

          raw_b = peek.b
          if raw_b.start_with?("\xFF\xFE".b)
            rest = +"".b
            while (chunk = fetch_chunk(DEFAULT_CHUNK_SIZE))
              rest << chunk
            end
            full = (peek + rest).force_encoding(Encoding::UTF_16LE).encode(Encoding::UTF_8, invalid: :replace, undef: :replace).delete_prefix("\uFEFF")
            @buffer = full.b
            @eof = true
          elsif raw_b.start_with?("\xFE\xFF".b)
            rest = +"".b
            while (chunk = fetch_chunk(DEFAULT_CHUNK_SIZE))
              rest << chunk
            end
            full = (peek + rest).force_encoding(Encoding::UTF_16BE).encode(Encoding::UTF_8, invalid: :replace, undef: :replace).delete_prefix("\uFEFF")
            @buffer = full.b
            @eof = true
          elsif raw_b.start_with?("\xEF\xBB\xBF".b)
            @buffer << peek.b.delete_prefix("\xEF\xBB\xBF".b)
          else
            @buffer << peek.b
          end
        end
      end

      # Opens a ZIP from a file path or IO and yields the reader.
      # A max_total_uncompressed_size of nil turns the limit across entries off.
      #: (untyped source, ?max_uncompressed_size: Integer, ?max_total_uncompressed_size: Integer?) ?{ (ZipReader) -> untyped } -> (ZipReader | untyped)
      def self.open(source, max_uncompressed_size: MAX_UNCOMPRESSED_SIZE, max_total_uncompressed_size: DEFAULT_MAX_TOTAL_UNCOMPRESSED_SIZE)
        validate_positive_limit!(max_total_uncompressed_size, "max_total_uncompressed_size")
        is_binary = source.is_a?(String) && (source.start_with?(LOCAL_HEADER_SIG) || source.include?("\x00"))
        should_close = source.is_a?(String) && !is_binary && File.file?(source)
        io = if should_close
               File.open(source, "rb")
             elsif source.is_a?(String)
               StringIO.new(source.b)
             else
               source
             end
        reader = new(
          io,
          max_uncompressed_size: max_uncompressed_size,
          max_total_uncompressed_size: max_total_uncompressed_size,
          should_close_io: should_close,
          filepath: (source if should_close)
        )
        if block_given?
          begin
            yield reader
          ensure
            reader.close
          end
        else
          reader
        end
      end

      #: (untyped limit, String name) -> Integer?
      def self.validate_positive_limit!(limit, name)
        return nil if limit.nil?
        raise ArgumentError, "#{name} must be a positive Integer" unless limit.is_a?(Integer) && limit.positive?

        limit
      end

      #: (untyped io, ?max_uncompressed_size: Integer, ?max_total_uncompressed_size: Integer?, ?should_close_io: bool, ?filepath: String?) -> void
      def initialize(io, max_uncompressed_size: MAX_UNCOMPRESSED_SIZE, max_total_uncompressed_size: DEFAULT_MAX_TOTAL_UNCOMPRESSED_SIZE, should_close_io: false, filepath: nil)
        @raw_io = io
        @max_uncompressed_size = max_uncompressed_size
        @max_total_uncompressed_size = self.class.validate_positive_limit!(max_total_uncompressed_size, "max_total_uncompressed_size")
        @total_bytes_decompressed = 0
        @should_close_io = should_close_io
        @filepath = filepath
        @tempfile = nil
        @io = nil
        @closed = false
        @catalog = nil
        @ci_catalog = nil
        @archive_size = 0
      end

      # Returns a Hash { entry_name => raw_bytes } for all entries.
      #: () -> Hash[String, String?]
      def read_all
        result = {}
        catalog.each_key do |name|
          result[name] = read_entry(name)
        end
        result
      end

      # Returns the bytes of a picture, which the sheets that show it share while one of them holds it.
      #: (String name) -> String?
      def read_shared_entry(name)
        entry = catalog[name]
        return read_entry(name) unless entry

        (@shared_data ||= ObjectSpace::WeakMap.new)[entry] ||= read_entry(name).freeze
      end

      # Counts data that the entries give when they are read, such as the text of shared formulas,
      # toward the limit across the entries.
      #: (Integer bytes) -> void
      def count_expanded(bytes)
        track_total_uncompressed!(bytes)
      end

      XML_PART_SUFFIXES = %w[.xml .rels .vml].freeze
      private_constant :XML_PART_SUFFIXES

      # Returns raw bytes for a single entry, or nil if not found.
      #: (String name) -> String?
      def read_entry(name)
        entry = lookup_entry(name)
        return nil unless entry

        verify_entry_bounds!(entry)
        limit = @max_uncompressed_size || MAX_UNCOMPRESSED_SIZE
        raise ZipBombError, "ZIP bomb detected: Uncompressed size exceeds #{limit} bytes" if entry.method.zero? && entry.compressed_size > limit

        raw = if @should_close_io && @raw_io.respond_to?(:closed?) && @raw_io.closed? && @filepath
                warn_closed if @closed
                File.open(@filepath, "rb") do |f|
                  f.seek(entry.data_offset, IO::SEEK_SET)
                  f.read(entry.compressed_size)
                end
              else
                io.seek(entry.data_offset, IO::SEEK_SET)
                io.read(entry.compressed_size)
              end
        is_xml = xml_part?(entry.name)
        data = decompress(raw, entry.method, normalize_bom: is_xml)
        # Bytes that are not UTF-8 in an XML part become U+FFFD, so that the parsers and the
        # strings they return never hold an invalid sequence. Other parts are left as they are.
        data = data.scrub if is_xml && data.encoding == Encoding::UTF_8 && !data.valid_encoding?
        data
      end

      # Yields (entry_name, data_string) for each file in the archive.
      #: () { (String, String?) -> void } -> void
      #: () -> Enumerator[[String, String?], void]
      def each_entry(&block)
        return enum_for(:each_entry) unless block

        catalog.each_key do |name|
          block.call(name, read_entry(name))
        end
      end

      # Opens an EntryStreamIO for an entry by name.
      # When called with a block, yields the stream and ensures it is closed afterward.
      #: (String entry_name, ?encoding: (Encoding | String | false | nil)) -> EntryStreamIO
      #: [T] (String entry_name, ?encoding: (Encoding | String | false | nil)) { (EntryStreamIO) -> T } -> T
      def open_entry_io(entry_name, encoding: nil)
        entry = lookup_entry(entry_name)
        raise ZipError, "Entry not found in archive: #{entry_name}" unless entry

        verify_entry_bounds!(entry)
        is_xml = xml_part?(entry_name) || xml_part?(entry.name)
        resolved_encoding = if encoding == false
                              nil
                            elsif encoding
                              encoding.is_a?(String) ? Encoding.find(encoding) : encoding
                            elsif is_xml
                              Encoding::UTF_8
                            end

        stream = EntryStreamIO.new(
          io,
          entry.data_offset,
          entry.compressed_size,
          entry.method,
          max_uncompressed_size: @max_uncompressed_size,
          encoding: resolved_encoding,
          normalize_bom: is_xml,
          on_bytes: entry_byte_tracker
        )
        return stream unless block_given?

        begin
          yield stream
        ensure
          stream.close
        end
      end

      # Yields inflated binary chunks directly from the compressed stream.
      #: (String entry_name, ?chunk_size: Integer, ?encoding: (Encoding | String | false | nil)) { (String) -> void } -> void
      #: (String entry_name, ?chunk_size: Integer, ?encoding: (Encoding | String | false | nil)) -> Enumerator[String, void]
      def each_entry_chunk(entry_name, chunk_size: 65_536, encoding: nil, &block)
        return enum_for(:each_entry_chunk, entry_name, chunk_size: chunk_size, encoding: encoding) unless block

        if @should_close_io && @raw_io.respond_to?(:closed?) && @raw_io.closed? && @filepath
          warn_closed if @closed
          File.open(@filepath, "rb") do |f|
            entry = lookup_entry(entry_name)
            raise ZipError, "Entry not found in archive: #{entry_name}" unless entry

            verify_entry_bounds!(entry)
            is_xml = xml_part?(entry_name) || xml_part?(entry.name)
            resolved_encoding = if encoding == false
                                  nil
                                elsif encoding
                                  encoding.is_a?(String) ? Encoding.find(encoding) : encoding
                                elsif is_xml
                                  Encoding::UTF_8
                                end

            stream = EntryStreamIO.new(
              f,
              entry.data_offset,
              entry.compressed_size,
              entry.method,
              max_uncompressed_size: @max_uncompressed_size,
              encoding: resolved_encoding,
              normalize_bom: is_xml,
              on_bytes: entry_byte_tracker
            )
            begin
              stream.each_chunk(chunk_size, &block)
            ensure
              stream.close
            end
          end
        else
          stream = open_entry_io(entry_name, encoding: encoding)
          begin
            stream.each_chunk(chunk_size, &block)
          ensure
            stream.close
          end
        end
      end

      # Returns true if the archive contains the specified entry.
      #: (String name) -> bool
      def entry?(name)
        !lookup_entry(name).nil?
      end

      # Returns entry metadata catalog.
      #: () -> Hash[String, Entry]
      def entry_catalog
        catalog
      end

      # Returns array of all entry names.
      #: () -> Array[String]
      def entry_names
        catalog.keys
      end

      # Copies the specified entry to a ZipWriter directly without decompression.
      #: (String entry_name, ZipWriter writer, ?target_path: String?) -> void
      def copy_to_writer(entry_name, writer, target_path: nil)
        entry = lookup_entry(entry_name)
        raise ZipError, "Entry not found in archive: #{entry_name}" unless entry

        verify_entry_bounds!(entry)
        if entry.compressed_size.zero? && entry.uncompressed_size.positive?
          data = read_entry(entry_name)
          writer.add_binary_entry(target_path || entry_name, data || "")
          return
        end

        writer.copy_raw_entry(
          target_path || entry_name,
          io,
          data_offset: entry.data_offset,
          compressed_size: entry.compressed_size,
          uncompressed_size: entry.uncompressed_size,
          crc32: entry.crc32,
          method: entry.method
        )
      end

      # Closes the archive reader and cleans up any temporary resources.
      #: () -> void
      def close
        @raw_io.close if @should_close_io && @raw_io.respond_to?(:close) && !@raw_io.closed?
        if @tempfile
          @tempfile.close
          @tempfile.unlink
          @tempfile = nil
        end
        @closed = true
        nil
      end

      private

      # Warns about the first use after the archive was closed, which a file in memory or a path still allows.
      #: () -> void
      def warn_closed
        @closed = false
        return if !@filepath && @io.respond_to?(:closed?) && @io.closed?

        Deprecation.warn("A sheet of Xlsxrb.read is used after the block, when its file is closed. It will raise Xlsxrb::Error in version 0.5.0. " \
                         "Use it in the block, or load the workbook with Xlsxrb.load.", uplevel: nil)
      end

      def io
        warn_closed if @closed
        @io ||= begin
          prepared = if @raw_io.is_a?(StringIO) || (@raw_io.respond_to?(:read) && @raw_io.respond_to?(:seek) && @raw_io.respond_to?(:pos))
                       @raw_io
                     elsif @raw_io.respond_to?(:each) || @raw_io.is_a?(Enumerator)
                       @tempfile = Tempfile.new("xlsxrb_zip")
                       @tempfile.binmode
                       @raw_io.each { |chunk| @tempfile.write(chunk) }
                       @tempfile.rewind
                       @tempfile
                     else
                       StringIO.new(@raw_io.read.b)
                     end
          prepared.binmode if prepared.respond_to?(:binmode)
          prepared
        end
      end

      def catalog
        @catalog ||= parse_catalog
      end

      def parse_catalog
        start = io.pos
        first_sig = io.read(4)
        unless first_sig == LOCAL_HEADER_SIG
          hint = "; it is read from its position #{start}, so rewind it if the file starts before that" if start.positive?
          raise ZipError, "Invalid magic number: Expected a valid ZIP/XLSX file format (PK\\x03\\x04)#{hint}"
        end

        io.seek(0, IO::SEEK_END)
        @archive_size = io.pos

        # Try Central Directory first
        cd_catalog = parse_catalog_from_central_directory(io)
        return cd_catalog if cd_catalog && !cd_catalog.empty?

        io.seek(0, IO::SEEK_SET) if io.respond_to?(:seek)
        parse_catalog_from_local_headers(io)
      end

      def parse_catalog_from_central_directory(io)
        return nil unless io.respond_to?(:seek) && io.respond_to?(:pos)

        io.seek(0, IO::SEEK_END)
        file_size = io.pos
        return nil if file_size < 22

        max_search = [file_size, 65_557].min
        search_offset = file_size - max_search
        io.seek(search_offset, IO::SEEK_SET)
        search_buf = io.read(max_search)
        return nil unless search_buf

        eocd_index = search_buf.rindex("PK\x05\x06")
        return nil unless eocd_index

        eocd_pos = search_offset + eocd_index
        io.seek(eocd_pos + 4, IO::SEEK_SET)
        eocd_data = io.read(18)
        return nil unless eocd_data && eocd_data.bytesize == 18

        _disk_num, _cd_disk, _disk_entries, total_entries, _cd_size, cd_offset, _comment_len = eocd_data.unpack("vvvvVVv")
        total_entries, cd_offset = read_zip64_end_of_central_directory(io, eocd_pos, total_entries, cd_offset) if total_entries == 0xFFFF || cd_offset == 0xFFFF_FFFF
        return nil if cd_offset > file_size

        io.seek(cd_offset, IO::SEEK_SET)
        result = {}

        total_entries.times do
          sig = io.read(4)
          break unless sig == "PK\x01\x02"

          cd_header = io.read(42)
          break unless cd_header && cd_header.bytesize == 42

          _v_made, _v_need, _gp, method, _time, _date, crc, csize, usize, nlen, elen, clen, _dnum, _iattr, _eattr, offset = cd_header.unpack("vvvvvvVVVvvvvvVV")
          raw_name = io.read(nlen)
          break unless raw_name && raw_name.bytesize == nlen

          entry_name = raw_name.force_encoding(Encoding::UTF_8)
          entry_name = entry_name.scrub unless entry_name.valid_encoding?
          extra_data = elen.positive? ? io.read(elen) : nil
          io.read(clen) if clen.positive?

          usize, csize, offset = parse_zip64_extra(extra_data, usize, csize, offset) if extra_data && (usize == 0xFFFF_FFFF || csize == 0xFFFF_FFFF || offset == 0xFFFF_FFFF)

          norm_name = normalize_entry_name(entry_name)
          next if norm_name.end_with?("/")

          current_cd_pos = io.pos

          io.seek(offset, IO::SEEK_SET)
          local_sig = io.read(4)
          next unless local_sig == LOCAL_HEADER_SIG

          local_header = io.read(26)
          next unless local_header && local_header.bytesize == 26

          local_nlen = local_header[22, 2].unpack1("v")
          local_elen = local_header[24, 2].unpack1("v")
          data_offset = offset + 30 + local_nlen + local_elen

          entry = Entry.new(
            name: norm_name,
            method: method,
            compressed_size: csize,
            uncompressed_size: usize,
            crc32: crc,
            local_header_offset: offset,
            data_offset: data_offset
          )
          result[norm_name] = entry
          result[entry_name] = entry if entry_name != norm_name

          io.seek(current_cd_pos, IO::SEEK_SET)
        end

        result
      rescue ArgumentError => e
        raise e
      rescue StandardError
        nil
      end

      def parse_catalog_from_local_headers(io)
        result = {}
        loop do
          header_pos = io.pos
          sig = io.read(4)
          break unless sig == LOCAL_HEADER_SIG

          header = io.read(26)
          break unless header && header.bytesize == 26

          version_needed  = header[0, 2].unpack1("v")
          gp_flag         = header[2, 2].unpack1("v")
          method          = header[4, 2].unpack1("v")
          crc             = header[10, 4].unpack1("V")
          compressed_size = header[14, 4].unpack1("V")
          uncompressed_size = header[18, 4].unpack1("V")
          name_len        = header[22, 2].unpack1("v")
          extra_len       = header[24, 2].unpack1("v")

          entry_name = io.read(name_len)
          break unless entry_name && entry_name.bytesize == name_len

          entry_name.force_encoding(Encoding::UTF_8)
          entry_name = entry_name.scrub unless entry_name.valid_encoding?
          extra_data = extra_len.positive? ? io.read(extra_len) : nil
          uncompressed_size, compressed_size, = parse_zip64_extra(extra_data, uncompressed_size, compressed_size, 0) if extra_data && (uncompressed_size == 0xFFFF_FFFF || compressed_size == 0xFFFF_FFFF)
          data_offset = io.pos

          norm_name = normalize_entry_name(entry_name)
          next if norm_name.end_with?("/")

          has_data_descriptor = gp_flag.anybits?(0x08)

          if has_data_descriptor && compressed_size.zero?
            # A ZIP64 entry (version needed 4.5) carries 8-byte sizes in its data descriptor.
            compressed_size, uncompressed_size, descriptor_crc = scan_data_descriptor_entry(io, method, zip64: version_needed >= 45)
            entry = Entry.new(
              name: norm_name,
              method: method,
              compressed_size: compressed_size,
              uncompressed_size: uncompressed_size,
              crc32: descriptor_crc || crc,
              local_header_offset: header_pos,
              data_offset: data_offset
            )
            result[norm_name] = entry
            result[entry_name] = entry if entry_name != norm_name
          else
            entry = Entry.new(
              name: norm_name,
              method: method,
              compressed_size: compressed_size,
              uncompressed_size: uncompressed_size,
              crc32: crc,
              local_header_offset: header_pos,
              data_offset: data_offset
            )
            result[norm_name] = entry
            result[entry_name] = entry if entry_name != norm_name

            # An entry that claims to run past the end of the archive ends the scan; reading
            # it raises ZipError.
            break if data_offset + compressed_size > @archive_size

            io.seek(compressed_size, IO::SEEK_CUR) if io.respond_to?(:seek)
          end
        end
        result
      end

      # Finds where a deflate stream of unknown length ends by inflating it, without keeping
      # the output, and consumes the data descriptor that follows.
      # Returns the compressed size, the uncompressed size, and the descriptor's CRC-32.
      #: (untyped io, Integer method, ?zip64: bool) -> [Integer, Integer, Integer?]
      def scan_data_descriptor_entry(io, method, zip64: false)
        return [0, 0, nil] unless method == 8

        inflater = Zlib::Inflate.new(-Zlib::MAX_WBITS)
        limit = @max_uncompressed_size || MAX_UNCOMPRESSED_SIZE
        chunk_size = 4096
        fed = 0
        uncompressed_size = 0
        begin
          while !inflater.finished? && (chunk = io.read(chunk_size))
            break if chunk.empty?

            fed += chunk.bytesize
            delta = ZlibStream.run(inflater, chunk).bytesize
            uncompressed_size += delta
            raise ZipBombError, "ZIP bomb detected: Uncompressed size exceeds #{limit} bytes" if uncompressed_size > limit

            track_total_uncompressed!(delta)
          end
        rescue Zlib::BufError, Zlib::DataError
          # Inflation ended
        ensure
          # Ruby's Zlib::Inflate drops input past the end of the deflate stream (avail_in
          # is 0), so rewind by what was read beyond the compressed length (total_in).
          compressed_size = inflater.total_in
          inflater.close
        end

        remaining_bytes = fed - compressed_size
        io.seek(-remaining_bytes, IO::SEEK_CUR) if io.respond_to?(:seek) && remaining_bytes.positive?

        desc_sig = io.read(4)
        sizes_len = zip64 ? 16 : 8
        descriptor_crc = nil
        if desc_sig == [0x50, 0x4B, 0x07, 0x08].pack("C4")
          descriptor_crc = io.read(4)&.unpack1("V")
          io.read(sizes_len)
        elsif desc_sig == [0x50, 0x4B, 0x03, 0x04].pack("C4") || desc_sig == [0x50, 0x4B, 0x01, 0x02].pack("C4")
          io.seek(-4, IO::SEEK_CUR) if io.respond_to?(:seek)
        elsif desc_sig
          descriptor_crc = desc_sig.unpack1("V") if desc_sig.bytesize == 4
          io.read(sizes_len)
        end

        [compressed_size, uncompressed_size, descriptor_crc]
      end

      #: (String raw, Integer method, ?normalize_bom: bool) -> String
      def decompress(raw, method, normalize_bom: true)
        data = case method
               when 0
                 limit = @max_uncompressed_size || MAX_UNCOMPRESSED_SIZE
                 bytes = raw ? raw.bytesize : 0
                 raise ZipBombError, "ZIP bomb detected: Uncompressed size exceeds #{limit} bytes" if bytes > limit

                 track_total_uncompressed!(bytes)
                 raw&.dup || ""
               when 8 then safe_inflate(raw || "", -Zlib::MAX_WBITS)
               else raise ZipError, "Unsupported ZIP compression method: #{method}"
               end
        normalize_bom ? normalize_text_encoding(data) : data.force_encoding(Encoding::UTF_8)
      rescue Zlib::Error => e
        raise ZipError, "Corrupt ZIP entry data: #{e.message}"
      end

      # Raises ZipError when the entry's data would lie outside the archive, so that a
      # forged size is never passed to IO#read as a length to allocate.
      #: (Entry entry) -> void
      def verify_entry_bounds!(entry)
        return if entry.data_offset + entry.compressed_size <= @archive_size

        raise ZipError, "Malformed ZIP archive: entry #{entry.name.inspect} extends past the end of the archive"
      end

      def safe_inflate(raw, wbits)
        inflater = Zlib::Inflate.new(wbits)
        result = +""
        chunk_size = 32_768
        offset = 0
        raw_len = raw.bytesize
        limit = @max_uncompressed_size || MAX_UNCOMPRESSED_SIZE

        begin
          while offset < raw_len
            chunk = raw.byteslice(offset, chunk_size)
            inflated = ZlibStream.run(inflater, chunk)
            raise ZipBombError, "ZIP bomb detected: Uncompressed size exceeds #{limit} bytes" if result.bytesize + inflated.bytesize > limit

            track_total_uncompressed!(inflated.bytesize)
            result << inflated
            offset += chunk_size
          end
          inflated = ZlibStream.finish(inflater)
          raise ZipBombError, "ZIP bomb detected: Uncompressed size exceeds #{limit} bytes" if result.bytesize + inflated.bytesize > limit

          track_total_uncompressed!(inflated.bytesize)
          result << inflated
        ensure
          inflater.close
        end

        result.force_encoding("UTF-8")
      end

      #: () -> (^(Integer) -> void)?
      def entry_byte_tracker
        return nil unless @max_total_uncompressed_size

        ->(bytes) { track_total_uncompressed!(bytes) }
      end

      #: (Integer bytes) -> void
      def track_total_uncompressed!(bytes)
        limit = @max_total_uncompressed_size
        return unless limit && bytes.positive?

        @total_bytes_decompressed += bytes
        return if @total_bytes_decompressed <= limit

        raise ZipBombError, "ZIP bomb detected: Total uncompressed size exceeds #{limit} bytes"
      end

      #: (String name) -> bool
      def xml_part?(name)
        name.downcase.end_with?(*XML_PART_SUFFIXES)
      end

      def normalize_entry_name(name)
        safe = name.valid_encoding? ? name : name.scrub
        safe.include?("\\") ? safe.tr("\\", "/") : safe
      end

      def lookup_entry(name)
        norm_name = normalize_entry_name(name)
        catalog[norm_name] || ci_catalog[norm_name.downcase]
      end

      def ci_catalog
        @ci_catalog ||= catalog.transform_keys { |k| (k.valid_encoding? ? k : k.scrub).downcase }
      end

      def normalize_text_encoding(data)
        return data if data.nil? || data.empty?

        raw_b = data.b
        if raw_b.start_with?("\xFF\xFE".b)
          data.force_encoding(Encoding::UTF_16LE).encode(Encoding::UTF_8, invalid: :replace, undef: :replace).delete_prefix("\uFEFF")
        elsif raw_b.start_with?("\xFE\xFF".b)
          data.force_encoding(Encoding::UTF_16BE).encode(Encoding::UTF_8, invalid: :replace, undef: :replace).delete_prefix("\uFEFF")
        elsif raw_b.start_with?("\xEF\xBB\xBF".b)
          data.b.delete_prefix("\xEF\xBB\xBF".b).force_encoding(Encoding::UTF_8)
        else
          data.force_encoding(Encoding::UTF_8)
        end
      end

      # Reads the entry count and central directory offset from the ZIP64 end of central
      # directory record, located through the locator just before the end of central directory.
      # Returns the given values unchanged when the archive has no ZIP64 record.
      #: (untyped io, Integer eocd_pos, Integer total_entries, Integer cd_offset) -> [Integer, Integer]
      def read_zip64_end_of_central_directory(io, eocd_pos, total_entries, cd_offset)
        return [total_entries, cd_offset] if eocd_pos < 20

        io.seek(eocd_pos - 20, IO::SEEK_SET)
        locator = io.read(20)
        return [total_entries, cd_offset] unless locator && locator.bytesize == 20 && locator.start_with?("PK\x06\x07")

        io.seek(locator.byteslice(8, 8).unpack1("Q<"), IO::SEEK_SET)
        record = io.read(56)
        return [total_entries, cd_offset] unless record && record.bytesize == 56 && record.start_with?("PK\x06\x06")

        [record.byteslice(32, 8).unpack1("Q<"), record.byteslice(48, 8).unpack1("Q<")]
      end

      #: (String extra_data, Integer usize, Integer csize, Integer offset) -> [Integer, Integer, Integer]
      def parse_zip64_extra(extra_data, usize, csize, offset)
        pos = 0
        len = extra_data.bytesize
        while pos + 4 <= len
          header_id, data_size = extra_data.byteslice(pos, 4).unpack("vv")
          pos += 4
          if header_id == 0x0001
            field_data = extra_data.byteslice(pos, data_size)
            if field_data
              fpos = 0
              if usize == 0xFFFF_FFFF && fpos + 8 <= field_data.bytesize
                usize = field_data.byteslice(fpos, 8).unpack1("Q<")
                fpos += 8
              end
              if csize == 0xFFFF_FFFF && fpos + 8 <= field_data.bytesize
                csize = field_data.byteslice(fpos, 8).unpack1("Q<")
                fpos += 8
              end
              offset = field_data.byteslice(fpos, 8).unpack1("Q<") if offset == 0xFFFF_FFFF && fpos + 8 <= field_data.bytesize
            end
            break
          end
          pos += data_size
        end
        [usize, csize, offset]
      end
    end
  end
end
