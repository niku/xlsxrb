# frozen_string_literal: true

# rbs_inline: enabled

require_relative "xml_parser"
require_relative "xml_builder"

module Xlsxrb
  module Ooxml
    # SAX-based parser for xl/sharedStrings.xml.
    # Returns an Array of strings (index = SST index).
    class SharedStringsParser
      TAG_DELIM_BYTES = [62, 32, 47, 9, 10, 13].freeze # '>', ' ', '/', '\t', '\n', '\r'
      private_constant :TAG_DELIM_BYTES

      # Parses all shared strings and returns an Array of strings.
      def self.parse(xml_string, _part_name: "xl/sharedStrings.xml")
        return [] if xml_string.nil? || xml_string.empty?

        if xml_string.include?("<!DOCTYPE") || xml_string.include?("<!ENTITY")
          listener = Class.new { include REXML::SAX2Listener }.new
          XmlParser.parse(xml_string, listener)
        end

        strings = []
        fast_scan(xml_string) do |str|
          strings << str
        end
        strings
      end

      # Yields Event objects for each shared string.
      def self.each_event(xml_string, part_name: "xl/sharedStrings.xml", &block)
        return enum_for(:each_event, xml_string, part_name: part_name) unless block
        return if xml_string.nil? || xml_string.empty?

        index = 0
        fast_scan(xml_string) do |str|
          block.call(Event.new(
                       type: :sst_item,
                       args: [str],
                       source: { part: part_name, index: index }
                     ))
          index += 1
        end
      end

      def self.fast_scan(xml_src)
        xml = xml_src.b
        sst_term = xml.index("sst")
        return unless sst_term

        sst_start = xml.rindex("<", sst_term)
        return unless sst_start

        prefix = xml.byteslice(sst_start + 1, sst_term - (sst_start + 1))
        return if !prefix.empty? && !prefix.end_with?(":")

        sst_open_end = xml.index(">", sst_start)
        return unless sst_open_end
        return if xml.getbyte(sst_open_end - 1) == 47 # self-closing <sst/>

        sst_end = xml.index("</#{prefix}sst>", sst_open_end)
        sst_end ||= xml.bytesize

        si_start_pattern = "<#{prefix}si"
        si_start_len = si_start_pattern.bytesize
        si_end_tag = "</#{prefix}si>"
        si_end_len = si_end_tag.bytesize

        t_start_pattern = "<#{prefix}t"
        t_start_len = t_start_pattern.bytesize
        t_end_tag = "</#{prefix}t>"
        t_end_len = t_end_tag.bytesize

        r_start_pattern = "<#{prefix}r"
        r_hint = nil

        rph_start_pattern = "<#{prefix}rPh"
        rph_end_tag = "</#{prefix}rPh>"
        rph_end_len = rph_end_tag.bytesize
        has_rph = xml.include?(rph_start_pattern)

        # Position of the next <t at or after the last position searched from. Searching
        # again from every <si> that has no <t> would scan the rest of the part each time.
        t_hint = nil

        pos = sst_open_end + 1
        while pos < sst_end
          si_start = xml.index(si_start_pattern, pos)
          break unless si_start && si_start < sst_end

          si_open_end = xml.index(">", si_start + si_start_len)
          break unless si_open_end

          # Self-closing <si/>
          if xml.getbyte(si_open_end - 1) == 47
            yield ""
            pos = si_open_end + 1
            next
          end

          si_end = xml.index(si_end_tag, si_open_end + 1)
          break unless si_end

          # Option 5A (ADR/v0.3): preserve any <si> containing <r> run elements as Elements::RichText
          r_pos = r_hint = next_delimited_index(xml, r_start_pattern, si_open_end + 1, r_hint)
          if r_pos < si_end
            yield parse_rich_text_runs(xml, r_pos, si_end, prefix: prefix)
            pos = si_end + si_end_len
            next
          end

          # Fast path: check for simple single <t>...</t> inside <si>
          first_t = t_hint = next_index(xml, t_start_pattern, si_open_end + 1, t_hint)
          if first_t < si_end
            tb = xml.getbyte(first_t + t_start_len)
            if TAG_DELIM_BYTES.include?(tb)
              t_open_end = xml.index(">", first_t + t_start_len)
              if t_open_end && t_open_end < si_end
                if xml.getbyte(t_open_end - 1) == 47 # <t/>
                  next_t = t_hint = next_index(xml, t_start_pattern, t_open_end + 1, t_hint)
                  str = if next_t < si_end
                          extract_multi_t(xml, si_open_end + 1, si_end, t_start_pattern, t_start_len, t_end_tag, t_end_len, rph_start_pattern, rph_end_tag, rph_end_len, has_rph: has_rph)
                        else
                          ""
                        end
                else
                  t_end = xml.index(t_end_tag, t_open_end + 1)
                  if t_end && t_end <= si_end
                    next_t = t_hint = next_index(xml, t_start_pattern, t_end + t_end_len, t_hint)
                    if next_t < si_end
                      # Multiple <t> tags (rich text runs)
                      str = extract_multi_t(xml, si_open_end + 1, si_end, t_start_pattern, t_start_len, t_end_tag, t_end_len, rph_start_pattern, rph_end_tag, rph_end_len, has_rph: has_rph)
                    else
                      raw_str = xml.byteslice(t_open_end + 1, t_end - t_open_end - 1).force_encoding(Encoding::UTF_8)
                      raw_str = raw_str.scrub unless raw_str.valid_encoding?
                      str = XmlBuilder.unescape(raw_str)
                    end
                  else
                    str = ""
                  end
                end
              else
                str = ""
              end
            else
              str = extract_multi_t(xml, si_open_end + 1, si_end, t_start_pattern, t_start_len, t_end_tag, t_end_len, rph_start_pattern, rph_end_tag, rph_end_len, has_rph: has_rph)
            end
          else
            str = ""
          end

          yield normalize_newlines(str).freeze
          pos = si_end + si_end_len
        end
      end

      private_class_method :fast_scan

      # Returns the index of the first +pattern+ at or after +from+, or the size of +xml+ when
      # there is none. +cached+ is the result of the previous call for the same pattern with a
      # smaller +from+; while it is not behind +from+ it is still the answer, so a caller that
      # moves forward searches each stretch of +xml+ once.
      #: (String xml, String pattern, Integer from, Integer? cached) -> Integer
      def self.next_index(xml, pattern, from, cached)
        return cached if cached && cached >= from

        xml.index(pattern, from) || xml.bytesize
      end

      private_class_method :next_index

      def self.extract_multi_t(xml, from, to, t_start_pattern, t_start_len, t_end_tag, t_end_len, rph_start_pattern, rph_end_tag, rph_end_len, has_rph: false)
        buf = +""
        pos = from
        rph_hint = nil
        while pos < to
          t_start = xml.index(t_start_pattern, pos)
          break unless t_start && t_start < to

          # Ensure the tag is actually <t>, <t ...>, or <t/> and not <theme>, <table>, etc.
          b = xml.getbyte(t_start + t_start_len)
          # rubocop:disable Style/MultipleComparison -- Zero-allocation hot path check
          unless b == 62 || b == 32 || b == 47 || b == 9 || b == 10 || b == 13
            pos = t_start + t_start_len
            next
          end
          # rubocop:enable Style/MultipleComparison

          if has_rph
            # Phonetic runs (<rPh>) hold furigana readings and are not part of the string
            rph_start = rph_hint = next_index(xml, rph_start_pattern, pos, rph_hint)
            if rph_start < t_start
              rph_end = xml.index(rph_end_tag, rph_start)
              break unless rph_end && rph_end < to

              pos = rph_end + rph_end_len
              next
            end
          end

          t_open_end = xml.index(">", t_start + t_start_len)
          break unless t_open_end

          if xml.getbyte(t_open_end - 1) == 47
            pos = t_open_end + 1
            next
          end

          t_end = xml.index(t_end_tag, t_open_end + 1)
          break unless t_end && t_end <= to

          raw_chunk = xml.byteslice(t_open_end + 1, t_end - t_open_end - 1).force_encoding(Encoding::UTF_8)
          raw_chunk = raw_chunk.scrub unless raw_chunk.valid_encoding?
          buf << XmlBuilder.unescape(raw_chunk)
          pos = t_end + t_end_len
        end
        buf
      end

      private_class_method :extract_multi_t

      # Returns the namespace prefix ("" or "ns:") if +xml_src+ contains a rich-text <r> element,
      # or nil if it contains only plain <t> (and optional <rPh>) elements.
      #: (String xml_src) -> String?
      def self.rich_text_prefix(xml_src)
        return nil if xml_src.nil? || xml_src.empty?

        xml = xml_src.b
        return nil unless xml.include?("<")

        pos = 0
        len = xml.bytesize
        while (lt = xml.index("<", pos)) && lt < len
          nb = xml.getbyte(lt + 1)
          if nb == 47 # </
            gt = xml.index(">", lt + 2)
            break unless gt

            pos = gt + 1
            next
          end

          gt = xml.index(">", lt + 1)
          break unless gt

          header_end = gt
          sp = xml.index(%r{[ \t\r\n/]}, lt + 1)
          header_end = sp if sp && sp < header_end
          tag = xml.byteslice(lt + 1, header_end - lt - 1)
          if tag == "r"
            return ""
          elsif tag.end_with?(":r")
            return tag.byteslice(0, tag.bytesize - 1)
          end

          pos = gt + 1
        end
        nil
      end

      # Parses rich-text <r> run elements in +xml[from...to]+ into an {Elements::RichText}.
      # Caller must pass a binary-encoded String (+xml.b+).
      #: (String xml, Integer from, Integer to, ?prefix: String) -> Elements::RichText
      def self.parse_rich_text_runs(xml, from, to, prefix: "")
        r_start_pat = "<#{prefix}r"
        r_start_len = r_start_pat.bytesize
        r_end_tag = "</#{prefix}r>"
        r_end_len = r_end_tag.bytesize
        rpr_start_pat = "<#{prefix}rPr"
        rpr_start_len = rpr_start_pat.bytesize
        rpr_end_tag = "</#{prefix}rPr>"
        t_start_pat = "<#{prefix}t"
        t_start_len = t_start_pat.bytesize
        t_end_tag = "</#{prefix}t>"

        runs = [] #: Array[Hash[Symbol, untyped]]
        pos = from
        rpr_hint = nil
        t_hint = nil
        while pos < to
          r_start = xml.index(r_start_pat, pos)
          break unless r_start && r_start < to

          rb = xml.getbyte(r_start + r_start_len)
          unless rb && TAG_DELIM_BYTES.include?(rb)
            pos = r_start + r_start_len
            next
          end

          r_open_end = xml.index(">", r_start + r_start_len)
          break unless r_open_end && r_open_end < to

          if xml.getbyte(r_open_end - 1) == 47 # <r/>
            runs << Elements::RichTextRun.new(text: "")
            pos = r_open_end + 1
            next
          end

          r_end = xml.index(r_end_tag, r_open_end + 1)
          break unless r_end && r_end <= to

          rpr_pos = rpr_hint = next_delimited_index(xml, rpr_start_pat, r_open_end + 1, rpr_hint)
          font = nil
          t_from = r_open_end + 1
          if rpr_pos < r_end
            font, rpr_end_pos = parse_rpr_at(xml, rpr_pos, r_end, rpr_start_len, rpr_end_tag, prefix)
            t_from = rpr_end_pos if rpr_end_pos
          end

          t_pos = t_hint = next_delimited_index(xml, t_start_pat, t_from, t_hint)
          text = t_pos < r_end ? extract_run_text_at(xml, t_pos, r_end, t_start_len, t_end_tag) : ""

          runs << Elements::RichTextRun.new(text: text, font: (font && !font.empty? ? font : nil))
          pos = r_end + r_end_len
        end

        Elements::RichText.new(runs: runs)
      end

      def self.next_delimited_index(xml, pattern, from, cached)
        return cached if cached && cached >= from

        pos = from
        pat_len = pattern.bytesize
        while (idx = xml.index(pattern, pos))
          b = xml.getbyte(idx + pat_len)
          return idx if b && TAG_DELIM_BYTES.include?(b)

          pos = idx + pat_len
        end
        xml.bytesize
      end

      private_class_method :next_delimited_index

      def self.parse_rpr_at(xml, rpr_start, to, rpr_start_len, rpr_end_tag, prefix)
        rpr_open_end = xml.index(">", rpr_start + rpr_start_len)
        return [nil, nil] unless rpr_open_end && rpr_open_end < to
        return [nil, rpr_open_end + 1] if xml.getbyte(rpr_open_end - 1) == 47 # <rPr/>

        rpr_end = xml.index(rpr_end_tag, rpr_open_end + 1)
        return [nil, nil] unless rpr_end && rpr_end <= to

        font = {} #: Hash[Symbol, untyped]
        prefix_len = prefix.bytesize
        pos = rpr_open_end + 1
        while pos < rpr_end
          lt = xml.index("<", pos)
          break unless lt && lt < rpr_end

          nb = xml.getbyte(lt + 1)
          if nb == 47 # </
            gt = xml.index(">", lt + 2)
            break unless gt

            pos = gt + 1
            next
          end

          gt = xml.index(">", lt + 1)
          break unless gt && gt < rpr_end

          self_close = xml.getbyte(gt - 1) == 47
          content_end = self_close ? gt - 1 : gt
          header = xml.byteslice(lt + 1, content_end - lt - 1)
          sp = header.index(/[ \t\r\n]/)
          tag_name = sp ? header.byteslice(0, sp) : header
          local_name = if prefix_len.positive? && tag_name.start_with?(prefix)
                         tag_name.byteslice(prefix_len, tag_name.bytesize - prefix_len)
                       elsif tag_name.include?(":")
                         tag_name.split(":", 2).last
                       else
                         tag_name
                       end
          attrs_str = sp ? header.byteslice(sp + 1, header.bytesize - sp - 1) : nil

          apply_rpr_tag(font, local_name, attrs_str)
          pos = gt + 1
        end
        [font, rpr_end + rpr_end_tag.bytesize]
      end

      private_class_method :parse_rpr_at

      def self.apply_rpr_tag(font, local_name, attrs_str)
        case local_name
        when "b"
          font[:bold] = rpr_bool?(attrs_str)
        when "i"
          font[:italic] = rpr_bool?(attrs_str)
        when "strike"
          font[:strike] = rpr_bool?(attrs_str)
        when "outline"
          font[:outline] = rpr_bool?(attrs_str)
        when "shadow"
          font[:shadow] = rpr_bool?(attrs_str)
        when "condense"
          font[:condense] = rpr_bool?(attrs_str)
        when "extend"
          font[:extend] = rpr_bool?(attrs_str)
        when "u"
          val = extract_attr(attrs_str, "val")
          font[:underline] = val ? Elements::Enums.from_xml(:underline, val) : :single
        when "vertAlign"
          val = extract_attr(attrs_str, "val")
          font[:vertical_align] = Elements::Enums.from_xml(:vertical_align_run, val) if val
        when "sz"
          val = extract_attr(attrs_str, "val")
          font[:size] = val.to_f if val
        when "color"
          apply_rpr_color(font, attrs_str)
        when "rFont"
          val = extract_attr(attrs_str, "val")
          font[:name] = val if val
        when "family"
          val = extract_attr(attrs_str, "val")
          font[:family] = val.to_i if val
        when "charset"
          val = extract_attr(attrs_str, "val")
          font[:charset] = val.to_i if val
        when "scheme"
          val = extract_attr(attrs_str, "val")
          font[:scheme] = Elements::Enums.from_xml(:font_scheme, val) if val
        end
      end

      private_class_method :apply_rpr_tag

      def self.apply_rpr_color(font, attrs_str)
        if (rgb = extract_attr(attrs_str, "rgb"))
          font[:color] = Elements::Color.new(rgb: rgb)
        elsif (theme = extract_attr(attrs_str, "theme"))
          tint = extract_attr(attrs_str, "tint")
          font[:color] = Elements::Color.new(theme: theme.to_i, tint: tint&.to_f)
        elsif (indexed = extract_attr(attrs_str, "indexed"))
          font[:color] = Elements::Color.new(indexed: indexed.to_i)
        elsif (auto = extract_attr(attrs_str, "auto")) && auto != "0" && !auto.casecmp?("false")
          font[:color] = Elements::Color.new(auto: true)
        end
      rescue ArgumentError
        nil
      end

      private_class_method :apply_rpr_color

      def self.rpr_bool?(attrs_str)
        val = extract_attr(attrs_str, "val")
        return true if val.nil?

        val != "0" && !val.casecmp?("false")
      end

      private_class_method :rpr_bool?

      def self.extract_attr(attrs_str, name)
        return nil if attrs_str.nil? || attrs_str.empty?

        pos = 0
        name_len = name.bytesize
        len = attrs_str.bytesize
        while (idx = attrs_str.index(name, pos)) && idx < len
          if idx.positive?
            prev = attrs_str.getbyte(idx - 1)
            unless [32, 9, 10, 13].include?(prev)
              pos = idx + name_len
              next
            end
          end

          eq_idx = idx + name_len
          eq_idx += 1 while eq_idx < len && [32, 9, 10, 13].include?(attrs_str.getbyte(eq_idx))
          if eq_idx < len && attrs_str.getbyte(eq_idx) == 61 # '='
            val_start = eq_idx + 1
            val_start += 1 while val_start < len && [32, 9, 10, 13].include?(attrs_str.getbyte(val_start))
            quote = attrs_str.getbyte(val_start)
            if [34, 39].include?(quote) # '"' or "'"
              val_end = attrs_str.index(quote.chr, val_start + 1)
              if val_end
                raw = attrs_str.byteslice(val_start + 1, val_end - val_start - 1).force_encoding(Encoding::UTF_8)
                raw = raw.scrub unless raw.valid_encoding?
                return XmlBuilder.unescape(raw)
              end
            end
          end

          pos = idx + name_len
        end
        nil
      end

      private_class_method :extract_attr

      def self.extract_run_text_at(xml, t_start, to, t_start_len, t_end_tag)
        t_open_end = xml.index(">", t_start + t_start_len)
        return "" unless t_open_end && t_open_end < to
        return "" if xml.getbyte(t_open_end - 1) == 47 # <t/>

        t_end = xml.index(t_end_tag, t_open_end + 1)
        return "" unless t_end && t_end <= to

        raw = xml.byteslice(t_open_end + 1, t_end - t_open_end - 1).force_encoding(Encoding::UTF_8)
        raw = raw.scrub unless raw.valid_encoding?
        normalize_newlines(XmlBuilder.unescape(raw))
      end

      private_class_method :extract_run_text_at

      def self.normalize_newlines(str)
        str.include?("\r") ? str.gsub("\r\n", "\n").tr("\r", "\n") : str
      end

      private_class_method :normalize_newlines
    end
  end
end
