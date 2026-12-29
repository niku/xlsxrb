# frozen_string_literal: true

# rbs_inline: enabled

require_relative "xml_parser"

module Xlsxrb
  module Ooxml
    # SAX-based parser for xl/workbook.xml.
    # Returns sheet list: [{ name:, sheet_id:, r_id: }, ...].
    class WorkbookParser
      # The attributes that a file states and the value objects do not hold, by element. Xlsxrb.load keeps their
      # texts, and a workbook writes them again. calcId and calcCompleted are left out: they tell Excel that the
      # results of the formulas are up to date, which only the program that calculated them knows.
      KEPT_ATTRIBUTES = {
        "fileSharing" => %w[readOnlyRecommended userName reservationPassword algorithmName hashValue saltValue spinCount],
        "workbookPr" => %w[
          showObjects showBorderUnselectedTables promptedSolutions showInkAnnotation backupFile saveExternalLinkValues
          hidePivotFieldList showPivotChartFilter allowRefreshQuery publishItems checkCompatibility autoCompressPictures
        ],
        "workbookView" => %w[visibility minimized showHorizontalScroll showVerticalScroll xWindow yWindow windowWidth windowHeight autoFilterDateGrouping],
        "calcPr" => %w[calcMode refMode iterate iterateCount iterateDelta fullPrecision calcOnSave concurrentCalc concurrentManualCount forceFullCalc],
        "fileRecoveryPr" => %w[autoRecover crashSave dataExtractLoad repairLoad]
      }.transform_values { |names| names.map(&:-@).freeze }.freeze

      def self.parse(xml_string)
        parse_with_properties(xml_string)[:sheets]
      end

      def self.parse_with_properties(xml_string)
        if xml_string.nil? || xml_string.empty?
          return {
            sheets: [], date1904: false, date1904_given: false, defined_names: [], active_tab: nil,
            full_calculation_on_load: nil, first_sheet: nil, show_sheet_tabs: nil,
            tab_ratio: nil, code_name: nil, filter_privacy: nil,
            default_theme_version: nil, refresh_all_connections: nil,
            update_links: nil, workbook_protection: nil, external_references: [], kept_attributes: {}
          }
        end

        listener = Listener.new
        XmlParser.parse(xml_string, listener)
        {
          sheets: listener.sheets,
          date1904: listener.date1904,
          date1904_given: listener.date1904_given,
          defined_names: listener.defined_names,
          active_tab: listener.active_tab,
          full_calculation_on_load: listener.full_calculation_on_load,
          first_sheet: listener.first_sheet,
          show_sheet_tabs: listener.show_sheet_tabs,
          tab_ratio: listener.tab_ratio,
          code_name: listener.code_name,
          filter_privacy: listener.filter_privacy,
          default_theme_version: listener.default_theme_version,
          refresh_all_connections: listener.refresh_all_connections,
          update_links: listener.update_links,
          workbook_protection: listener.workbook_protection,
          external_references: listener.external_references,
          kept_attributes: listener.kept_attributes
        }
      end

      # SAX listener for workbook.xml sheets, properties, and defined names.
      class Listener
        include REXML::SAX2Listener

        WORKBOOK_PROTECTION_ATTRIBUTES = {
          "workbookPassword" => %i[legacy_password_hash string],
          "workbookPasswordCharacterSet" => %i[workbook_password_character_set string],
          "lockStructure" => %i[lock_structure bool],
          "lockWindows" => %i[lock_windows bool],
          "lockRevision" => %i[lock_revision bool],
          "revisionsPassword" => %i[legacy_revisions_password_hash string],
          "revisionsPasswordCharacterSet" => %i[revisions_password_character_set string],
          "workbookAlgorithmName" => %i[algorithm_name string],
          "workbookHashValue" => %i[hash_value string],
          "workbookSaltValue" => %i[salt_value string],
          "workbookSpinCount" => %i[spin_count int],
          "revisionsAlgorithmName" => %i[revisions_algorithm_name string],
          "revisionsHashValue" => %i[revisions_hash_value string],
          "revisionsSaltValue" => %i[revisions_salt_value string],
          "revisionsSpinCount" => %i[revisions_spin_count int]
        }.transform_values(&:freeze).freeze
        private_constant :WORKBOOK_PROTECTION_ATTRIBUTES

        attr_reader :sheets, :date1904, :date1904_given, :defined_names, :active_tab, :full_calculation_on_load, :first_sheet, :show_sheet_tabs, :tab_ratio, :code_name, :filter_privacy, :default_theme_version, :refresh_all_connections, :update_links, :workbook_protection, :external_references, :kept_attributes

        def initialize
          @sheets = []
          @date1904 = false
          @date1904_given = false
          @defined_names = []
          @active_tab = nil
          @full_calculation_on_load = nil
          @first_sheet = nil
          @show_sheet_tabs = nil
          @tab_ratio = nil
          @code_name = nil
          @filter_privacy = nil
          @default_theme_version = nil
          @refresh_all_connections = nil
          @update_links = nil
          @workbook_protection = nil
          @external_references = []
          @kept_attributes = {}
          @in_defined_name = false
          @current_dn = nil
          @dn_text = +""
        end

        def start_element(_uri, localname, _qname, attrs)
          # A file with several windows has a view for each of them. Only one is written, which is the first.
          return if localname == "workbookView" && @kept_attributes.key?(localname)

          names = KEPT_ATTRIBUTES[localname]
          @kept_attributes[localname] ||= attrs.to_h.slice(*names) if names
          case localname
          when "sheet"
            name_attr = attrs["name"]
            raw_state = attrs["state"]
            state_sym = case raw_state
                        when "hidden" then :hidden
                        when "veryHidden" then :very_hidden
                        else :visible
                        end

            @sheets << {
              name: name_attr,
              sheet_id: attrs["sheetId"]&.to_i,
              r_id: relationship_id(attrs),
              state: state_sym
            }
          when "externalReference"
            @external_references << relationship_id(attrs)
          when "workbookPr"
            d1904 = attrs["date1904"]
            unless d1904.nil?
              @date1904 = %w[1 true].include?(d1904)
              @date1904_given = true
            end
            @code_name = attrs["codeName"] if attrs["codeName"]
            fp = attrs["filterPrivacy"]
            @filter_privacy = %w[1 true].include?(fp) unless fp.nil?
            dtv = attrs["defaultThemeVersion"]
            @default_theme_version = dtv.to_i if dtv
            rac = attrs["refreshAllConnections"]
            @refresh_all_connections = %w[1 true].include?(rac) unless rac.nil?
            ul = attrs["updateLinks"]
            @update_links = ul if ul
          when "workbookView"
            at = attrs["activeTab"]
            @active_tab = at.to_i if at
            fs = attrs["firstSheet"]
            @first_sheet = fs.to_i if fs
            sst = attrs["showSheetTabs"]
            @show_sheet_tabs = %w[1 true].include?(sst) unless sst.nil?
            tr = attrs["tabRatio"]
            @tab_ratio = tr.to_i if tr
          when "calcPr"
            fcol = attrs["fullCalcOnLoad"]
            @full_calculation_on_load = %w[1 true].include?(fcol) unless fcol.nil?
          when "workbookProtection"
            prot = {}
            attrs.each do |attr, value|
              key, kind = WORKBOOK_PROTECTION_ATTRIBUTES[attr]
              next unless key
              next if %i[legacy_password_hash legacy_revisions_password_hash].include?(key) && value.empty?

              prot[key] = case kind
                          when :bool then %w[1 true].include?(value)
                          when :int then value.to_i
                          else value
                          end
            end
            @workbook_protection = prot unless prot.empty?
          when "definedName"
            @in_defined_name = true
            @current_dn = {
              name: attrs["name"],
              hidden: %w[1 true].include?(attrs["hidden"])
            }
            @current_dn[:local_sheet_id] = attrs["localSheetId"].to_i if attrs["localSheetId"]
            @current_dn[:comment] = attrs["comment"] if attrs["comment"]
            @dn_text = +""
          end
        end

        def characters(text)
          @dn_text << text if @in_defined_name
        end

        def end_element(_uri, localname, _qname)
          return unless localname == "definedName" && @in_defined_name

          @current_dn[:value] = FormulaNames.from_file(@dn_text.strip)
          @defined_names << @current_dn
          @in_defined_name = false
          @current_dn = nil
        end

        private

        #: (Hash[String, String] attrs) -> String?
        def relationship_id(attrs)
          attrs["r:id"] || attrs["id"] || attrs.find { |k, _| k.end_with?(":id") }&.last
        end
      end
    end

    # Parses .rels files to build rId -> target, type, and entry mappings.
    class RelationshipsParser
      EMPTY_PARSED_RELS = { entries: [].freeze, targets: {}.freeze, types: {}.freeze }.freeze
      private_constant :EMPTY_PARSED_RELS

      # Parses a .rels XML part in one pass, returning targets, types, and entry hashes.
      #: (String? xml_string) -> Hash[Symbol, untyped]
      def self.parse_all(xml_string)
        return EMPTY_PARSED_RELS if xml_string.nil? || xml_string.empty?

        listener = listen(xml_string)
        { entries: listener.entries, targets: listener.relationships, types: listener.types }
      end

      # Returns the entries, with +external: true+ in one to something outside the file.
      #: (String? xml_string) -> Array[Hash[Symbol, untyped]]
      def self.parse_with_modes(xml_string)
        return [] if xml_string.nil? || xml_string.empty?

        listener = listen(xml_string)
        listener.entries.zip(listener.modes).map { |entry, mode| mode == "External" ? { **entry, external: true } : entry }
      end

      #: (String xml_string) -> Listener
      def self.listen(xml_string)
        sanitized = sanitize_xml_declarations(xml_string)
        listener = Listener.new
        begin
          XmlParser.parse(sanitized, listener)
        rescue StandardError
          # Fallback to regex scanning if SAX parser fails on malformed XML
          listener = Listener.new
          safe = sanitized.encoding == Encoding::UTF_8 ? sanitized : sanitized.dup.force_encoding(Encoding::UTF_8)
          safe = safe.scrub unless safe.valid_encoding?
          safe.scan(%r{<(?:[a-zA-Z0-9_.-]+:)?Relationship\b([^>]*)/?>}i) do |match|
            attrs_str = match[0]
            id = attrs_str[/\bId=["']([^"']+)["']/i, 1]
            type = attrs_str[/\bType=["']([^"']+)["']/i, 1]
            target = attrs_str[/\bTarget=["']([^"']+)["']/i, 1]
            listener.record(id, target, type, attrs_str[/\bTargetMode=["']([^"']+)["']/i, 1])
          end
        end
        listener
      end
      private_class_method :listen

      def self.parse(xml_string)
        parse_all(xml_string)[:targets]
      end

      # Parses .rels files to return array of relationship hashes with id, type, and target.
      def self.parse_entries(xml_string)
        parse_all(xml_string)[:entries]
      end

      #: (String xml_string) -> String
      def self.sanitize_xml_declarations(xml_string)
        sanitized = xml_string.lstrip
        return sanitized unless sanitized.start_with?("<?xml")

        first_decl_end = sanitized.index("?>")
        return sanitized unless first_decl_end

        decl = sanitized[0..(first_decl_end + 1)]
        rest = sanitized[(first_decl_end + 2)..].gsub(/<\?xml\b[^>]*\?>/i, "")
        "#{decl}#{rest}".lstrip
      rescue ArgumentError
        # Keep raw bytes unchanged if invalid byte sequences prevent declaration stripping.
        xml_string
      end
      private_class_method :sanitize_xml_declarations

      # SAX listener for .rels relationship files.
      class Listener
        include REXML::SAX2Listener

        attr_reader :relationships, :types, :entries, :modes

        def initialize
          @relationships = {}
          @types = {}
          @entries = []
          @modes = [] #: Array[String?]
        end

        def start_element(_uri, localname, _qname, attrs)
          return unless localname == "Relationship"

          record(attrs["Id"], attrs["Target"], attrs["Type"], attrs["TargetMode"])
        end

        #: (String? rid, String? target, String? rel_type, ?String? mode) -> void
        def record(rid, target, rel_type, mode = nil)
          return unless rid && target

          @relationships[rid] = target
          @types[rid] = rel_type if rel_type
          @entries << { id: rid, type: rel_type, target: target }
          @modes << mode
        end

        def end_element(_uri, _localname, _qname); end

        def characters(_text); end
      end
    end
  end
end
