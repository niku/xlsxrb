# frozen_string_literal: true

require "fileutils"
require "json"
require "rexml/document"
require "stringio"
require "timeout"
require "zlib"
require "xlsxrb"
require_relative "kitchen_sink_workbook"

module Xlsxrb
  module Fuzz
    # Structure-aware mutation fuzzer for OOXML (.xlsx) containers and XML parts.
    # Combines ZIP/CFB container corruption, relationship/content-type tampering,
    # and spreadsheet XML structural mutations with deterministic replay and shrinking.
    class StructuredOoxmlFuzzer
      ALLOWED_EXCEPTIONS = [
        Xlsxrb::Error,
        Zlib::Error,
        REXML::ParseException,
        EncodingError,
        ArgumentError
      ].freeze

      DEFAULT_TIMEOUT_SECONDS = 2.0

      ZIP_SENTINELS = [
        "\x00\x00\x00\x00".b,
        "\xFF\xFF\xFF\xFF".b,
        "\x7F\xFF\xFF\xFF".b,
        "\xFF\xFF".b,
        "PK\x03\x04".b,
        "PK\x01\x02".b,
        "PK\x05\x06".b
      ].map(&:freeze).freeze

      MALFORMED_XML_SNIPPETS = [
        '<c r="ZZZ99999999" s="99999999" t="s"><v>abc</v></c>',
        '<c r="A1" t="s"><v>-1</v></c>',
        '<c r="B2" t="s"><v>999999999</v></c>',
        "<c r=\"A1\" t=\"inlineStr\"><is><t>\xFF\xFE</t></is></c>".b,
        "<c r=\"C3\" t=\"str\"><f>1+1</f><v>\x00\x01</v></c>",
        ("<a>" * 150) + ("</a>" * 150),
        "<!-- unclosed comment",
        '<!ENTITY lol "lol">',
        "<![CDATA[<corrupt>]]>"
      ].map(&:freeze).freeze

      UNEXPECTED_ENTRY_PATHS = [
        "../evil.xml",
        "xl/worksheets/sheet99.xml",
        "xl/unknown_part.bin",
        "/abs/path.xml",
        "xl/styles.xml"
      ].freeze

      RELS_REPLACEMENTS = [
        "../worksheets/sheet99.xml",
        "../../etc/passwd",
        "",
        "xl/workbook.xml",
        "/xl/worksheets/sheet1.xml"
      ].freeze

      attr_reader :seeds, :timeout_seconds

      def initialize(seeds: nil, timeout_seconds: DEFAULT_TIMEOUT_SECONDS)
        @timeout_seconds = Float(timeout_seconds)
        @seeds = seeds || default_seeds
      end

      def default_seeds
        minimal_io = StringIO.new
        Xlsxrb.write(minimal_io) do |wb|
          wb.core_properties(title: "Fuzz Seed", creator: "Fuzzer")
          wb.sheet("Data") do |s|
            s.style(:bold, bold: true)
            s.row(%w[Header Value Formula], cell_styles: %i[bold bold bold])
            s.row(["Alpha", 42.5, Xlsxrb.formula("B2*2", cached_value: 85.0)])
            s.row(["Date", Date.new(2026, 1, 15), Xlsxrb.rich_text({ text: "Rich", font: { bold: true } }, { text: "Text" })])
            s.merge("A1:B1")
            s.comment("A2", "Note", author: "Fuzzer")
          end
        end

        kitchen_sink_bytes = KitchenSinkWorkbook.build_bytes(mode: :stream, large_rows: 12)

        encrypted_io = StringIO.new
        Xlsxrb.write(encrypted_io, password: "fuzz") do |wb|
          wb.sheet("Secret") do |s|
            s.row(%w[Key Secret])
            s.row([1, "confidential"])
          end
        end

        [
          { name: "minimal", bytes: minimal_io.string.b, password: nil },
          { name: "kitchen_sink", bytes: kitchen_sink_bytes.b, password: nil },
          { name: "agile_encrypted", bytes: encrypted_io.string.b, password: "fuzz" },
          { name: "agile_no_password", bytes: encrypted_io.string.b, password: nil }
        ]
      end

      def run(iterations: 500, seed: Random.new_seed, output_dir: nil, timeout_seconds: @timeout_seconds)
        rng = Random.new(seed)
        failures = []
        passed = 0
        allowed_errors = 0

        iterations.times do |idx|
          seed_entry = @seeds[rng.rand(@seeds.size)]
          ops = generate_operations(seed_entry[:bytes], rng)
          mutated = apply_operations(seed_entry[:bytes], ops)
          result = evaluate(mutated, password: seed_entry[:password], timeout_seconds: timeout_seconds)

          if result.nil?
            passed += 1
          elsif result[:allowed]
            allowed_errors += 1
          else
            shrunk = shrink(
              seed_entry[:bytes],
              mutated,
              operations: ops,
              password: seed_entry[:password],
              timeout_seconds: timeout_seconds
            )
            failure_record = {
              seed: seed,
              iteration: idx,
              seed_name: seed_entry[:name],
              password: seed_entry[:password],
              mode: result[:mode],
              exception_class: result[:exception_class],
              message: result[:message],
              backtrace: result[:backtrace],
              original_bytesize: mutated.bytesize,
              minimized_bytesize: shrunk[:bytes].bytesize,
              operations: shrunk[:operations]
            }
            failures << failure_record
            write_failure_artifacts(output_dir, seed, idx, shrunk[:bytes], failure_record) if output_dir
          end
        end

        {
          seed: seed,
          iterations: iterations,
          passed: passed,
          allowed_errors: allowed_errors,
          failures: failures
        }
      end

      def evaluate(bytes, password: nil, timeout_seconds: @timeout_seconds)
        allowed_saw = false

        %i[load read].each do |mode|
          result = evaluate_mode(mode, bytes, password: password, timeout_seconds: timeout_seconds)
          return result if result && !result[:allowed]

          allowed_saw ||= result&.fetch(:allowed, false)
        end

        allowed_saw ? { allowed: true } : nil
      end

      def generate_operations(seed_bytes, rng)
        is_cfb = Ooxml::Cfb::Reader.cfb?(seed_bytes.byteslice(0, 8) || "".b)
        count = rng.rand(1..3)
        Array.new(count) do
          if !is_cfb && rng.rand < 0.72
            generate_package_operation(rng)
          else
            generate_binary_operation(seed_bytes, rng)
          end
        end
      end

      def apply_operations(seed_bytes, operations)
        bytes = seed_bytes.b
        operations.each do |operation|
          bytes = apply_single_operation(bytes, operation)
        end
        bytes
      end

      def shrink(seed_bytes, mutated_bytes, operations: nil, password: nil, max_steps: 40, timeout_seconds: @timeout_seconds, &custom_oracle)
        oracle = custom_oracle || ->(candidate) { failing_result?(candidate, password: password, timeout_seconds: timeout_seconds) }
        current_bytes = mutated_bytes.b
        current_ops = operations&.dup

        if current_ops && current_ops.size > 1
          reduced_ops = shrink_operations(seed_bytes, current_ops, max_steps: max_steps, oracle: oracle)
          candidate_bytes = apply_operations(seed_bytes, reduced_ops)
          if oracle.call(candidate_bytes)
            current_ops = reduced_ops
            current_bytes = candidate_bytes
          end
        elsif current_ops && current_ops.size == 1
          candidate_bytes = apply_operations(seed_bytes, current_ops)
          current_bytes = candidate_bytes if oracle.call(candidate_bytes)
        end

        current_bytes = shrink_raw_bytes(current_bytes, max_steps: max_steps, oracle: oracle) if current_ops.nil?

        { bytes: current_bytes, operations: current_ops }
      end

      private

      def evaluate_mode(mode, bytes, password:, timeout_seconds:)
        Timeout.timeout(timeout_seconds) do
          io = StringIO.new(bytes)
          case mode
          when :load
            wb = Xlsxrb.load(io, password: password)
            wb.sheets.each { |ws| ws.rows.each(&:cells) }
          when :read
            Xlsxrb.read(io, password: password) do |sheet|
              sheet.each_row(&:values)
            end
          end
        end
        nil
      rescue *ALLOWED_EXCEPTIONS
        { allowed: true }
      rescue StandardError, ScriptError, NoMemoryError => e
        {
          allowed: false,
          mode: mode,
          exception_class: e.class.name,
          message: e.message.to_s,
          backtrace: Array(e.backtrace).first(15)
        }
      end

      def failing_result?(bytes, password:, timeout_seconds:)
        res = evaluate(bytes, password: password, timeout_seconds: timeout_seconds)
        !res.nil? && !res[:allowed]
      end

      def shrink_operations(seed_bytes, ops, max_steps:, oracle:)
        current = ops.dup
        steps = 0
        chunk_size = [current.size / 2, 1].max

        while chunk_size >= 1 && current.size > 1 && steps < max_steps
          removed = false
          idx = 0
          while idx < current.size && steps < max_steps
            candidate = current[0...idx] + current[(idx + chunk_size)..].to_a
            steps += 1
            if !candidate.empty? && oracle.call(apply_operations(seed_bytes, candidate))
              current = candidate
              removed = true
              break
            end
            idx += chunk_size
          end
          chunk_size = removed ? [current.size / 2, 1].max : chunk_size / 2
        end

        current
      end

      def shrink_raw_bytes(bytes, max_steps:, oracle:)
        current = bytes.b
        steps = 0
        chunk_size = [current.bytesize / 2, 1].max

        while chunk_size >= 1 && current.bytesize > 1 && steps < max_steps
          removed = false
          offset = 0
          while offset < current.bytesize && steps < max_steps
            left = current.byteslice(0, offset) || "".b
            right = current.byteslice(offset + chunk_size, current.bytesize - offset - chunk_size) || "".b
            candidate = left + right
            steps += 1
            if !candidate.empty? && oracle.call(candidate)
              current = candidate
              removed = true
              break
            end
            offset += chunk_size
          end
          chunk_size = removed ? [current.bytesize / 2, 1].max : chunk_size / 2
        end

        current
      end

      def generate_package_operation(rng)
        kind = %i[
          drop_entry
          duplicate_entry
          inject_unexpected_entry
          mutate_rels_or_content_types
          mutate_xml_entry
        ][rng.rand(5)]

        {
          type: kind,
          entry_pick: rng.rand(10_000),
          sub_kind: rng.rand(6),
          pos_frac: rng.rand,
          len: rng.rand(1..32),
          snippet_idx: rng.rand(MALFORMED_XML_SNIPPETS.size),
          path_idx: rng.rand(UNEXPECTED_ENTRY_PATHS.size),
          rel_idx: rng.rand(RELS_REPLACEMENTS.size),
          payload_bytes: rng.bytes(rng.rand(4..24)).unpack1("H*")
        }
      end

      def generate_binary_operation(_seed_bytes, rng)
        kind = %i[truncate_archive corrupt_zip_header corrupt_random_bytes][rng.rand(3)]
        {
          type: kind,
          pos_frac: rng.rand,
          cut_frac: 0.1 + (rng.rand * 0.85),
          sentinel_idx: rng.rand(ZIP_SENTINELS.size),
          payload_bytes: rng.bytes(rng.rand(2..16)).unpack1("H*")
        }
      end

      def apply_single_operation(bytes, operation)
        case operation[:type]
        when :truncate_archive
          new_len = [(bytes.bytesize * operation[:cut_frac]).to_i, 1].max
          bytes.byteslice(0, new_len) || "".b
        when :corrupt_zip_header
          mutate_zip_header_bytes(bytes, operation)
        when :corrupt_random_bytes
          mutate_random_span(bytes, operation)
        else
          mutate_zip_package(bytes, operation)
        end
      end

      def mutate_zip_header_bytes(bytes, operation)
        out = bytes.dup.b
        return out if out.empty?

        signatures = ["PK\x03\x04".b, "PK\x01\x02".b, "PK\x05\x06".b]
        offsets = signatures.filter_map { |sig| out.index(sig) }
        sentinel = ZIP_SENTINELS[operation[:sentinel_idx] % ZIP_SENTINELS.size]

        target_offset = if offsets.empty?
                          (operation[:pos_frac] * [out.bytesize - 1, 0].max).to_i
                        else
                          base = offsets[operation[:sentinel_idx] % offsets.size]
                          [base + 4 + (operation[:pos_frac] * 24).to_i, out.bytesize - 1].min
                        end

        overwrite_bytes(out, target_offset, sentinel)
      end

      def mutate_random_span(bytes, operation)
        out = bytes.dup.b
        return out if out.empty?

        offset = (operation[:pos_frac] * [out.bytesize - 1, 0].max).to_i
        patch = [operation[:payload_bytes]].pack("H*")
        overwrite_bytes(out, offset, patch)
      end

      def overwrite_bytes(buffer, offset, patch)
        patch.bytesize.times do |i|
          idx = offset + i
          break if idx >= buffer.bytesize

          buffer.setbyte(idx, patch.getbyte(i))
        end
        buffer
      end

      def mutate_zip_package(bytes, operation)
        entries = extract_zip_entries(bytes)
        return mutate_random_span(bytes, operation.merge(payload_bytes: operation[:payload_bytes] || "ff00")) if entries.nil? || entries.empty?

        case operation[:type]
        when :drop_entry
          drop_idx = operation[:entry_pick] % entries.size
          entries.delete_at(drop_idx)
        when :duplicate_entry
          src = entries[operation[:entry_pick] % entries.size]
          entries << [src[0], mutate_xml_content(src[1], operation)]
        when :inject_unexpected_entry
          extra_path = UNEXPECTED_ENTRY_PATHS[operation[:path_idx] % UNEXPECTED_ENTRY_PATHS.size]
          entries << [extra_path, MALFORMED_XML_SNIPPETS[operation[:snippet_idx] % MALFORMED_XML_SNIPPETS.size].b]
        when :mutate_rels_or_content_types
          mutate_package_metadata_entries!(entries, operation)
        when :mutate_xml_entry
          xml_indices = entries.each_index.select { |i| entries[i][0].end_with?(".xml", ".rels") }
          unless xml_indices.empty?
            target_idx = xml_indices[operation[:entry_pick] % xml_indices.size]
            entries[target_idx][1] = mutate_xml_content(entries[target_idx][1], operation)
          end
        end

        build_zip(entries)
      end

      def mutate_package_metadata_entries!(entries, operation)
        meta_indices = entries.each_index.select do |i|
          path = entries[i][0]
          path == "[Content_Types].xml" || path.end_with?(".rels")
        end
        return if meta_indices.empty?

        idx = meta_indices[operation[:entry_pick] % meta_indices.size]
        content = entries[idx][1].dup.b
        replacement = RELS_REPLACEMENTS[operation[:rel_idx] % RELS_REPLACEMENTS.size].b

        entries[idx][1] = if content.include?('Target="'.b) && (operation[:sub_kind] % 3).zero?
                            content.sub(/Target="[^"]*"/n, "Target=\"#{replacement}\"".b)
                          elsif content.include?('PartName="'.b) && (operation[:sub_kind] % 3) == 1
                            content.sub(/PartName="[^"]*"/n, "PartName=\"#{replacement}\"".b)
                          else
                            mutate_xml_content(content, operation)
                          end
      end

      def mutate_xml_content(raw_content, operation)
        content = raw_content.dup.b
        return [operation[:payload_bytes]].pack("H*") if content.empty?

        case operation[:sub_kind] % 5
        when 0
          cut = [(content.bytesize * operation[:pos_frac]).to_i, 1].max
          content.byteslice(0, cut) || "".b
        when 1
          closing_idx = content.rindex("</".b)
          if closing_idx
            end_gt = content.index(">".b, closing_idx)
            if end_gt
              (content.byteslice(0, closing_idx) || "".b) + (content.byteslice(end_gt + 1, content.bytesize - end_gt - 1) || "".b)
            else
              content.byteslice(0, closing_idx) || "".b
            end
          else
            content.byteslice(0, content.bytesize / 2) || "".b
          end
        when 2
          snippet = MALFORMED_XML_SNIPPETS[operation[:snippet_idx] % MALFORMED_XML_SNIPPETS.size].b
          insert_pos = content.rindex("</".b) || (operation[:pos_frac] * content.bytesize).to_i
          (content.byteslice(0, insert_pos) || "".b) + snippet + (content.byteslice(insert_pos, content.bytesize - insert_pos) || "".b)
        when 3
          "".b
        else
          [operation[:payload_bytes]].pack("H*")
        end
      end

      def extract_zip_entries(bytes)
        entries = []
        Ooxml::ZipReader.open(StringIO.new(bytes)) do |zip|
          zip.each_entry do |name, data|
            content = data.respond_to?(:read) ? data.read : data
            entries << [name.dup, content.to_s.b]
          end
        end
        entries
      rescue StandardError
        nil
      end

      def build_zip(entries)
        out = +"".b
        central_directory = +"".b

        entries.each do |name, raw_data|
          name_bytes = name.to_s.encode("UTF-8", invalid: :replace, undef: :replace).b
          data = raw_data.to_s.b
          crc = Zlib.crc32(data)
          deflater = Zlib::Deflate.new(Zlib::DEFAULT_COMPRESSION, -Zlib::MAX_WBITS)
          compressed = deflater.deflate(data, Zlib::FINISH)
          deflater.close

          local_offset = out.bytesize
          out << "PK\x03\x04".b
          out << [20, 0x0800, 8, 0, 0, crc, compressed.bytesize, data.bytesize, name_bytes.bytesize, 0].pack("vvvvvVVVVv")
          out << name_bytes
          out << compressed

          central_directory << "PK\x01\x02".b
          central_directory << [20, 20, 0x0800, 8, 0, 0, crc, compressed.bytesize, data.bytesize, name_bytes.bytesize, 0, 0, 0, 0, 0, local_offset].pack("vvvvvvVVVVvvvvVV")
          central_directory << name_bytes
        end

        cd_offset = out.bytesize
        out << central_directory
        out << "PK\x05\x06".b
        out << [0, 0, entries.size, entries.size, central_directory.bytesize, cd_offset, 0].pack("vvvvVVv")
        out
      end

      def write_failure_artifacts(output_dir, seed, iteration, bytes, metadata)
        FileUtils.mkdir_p(output_dir)
        base = "failure_#{seed}_#{iteration}"
        File.binwrite(File.join(output_dir, "#{base}.xlsx"), bytes)
        File.write(File.join(output_dir, "#{base}.json"), JSON.pretty_generate(metadata))
      end
    end
  end
end
