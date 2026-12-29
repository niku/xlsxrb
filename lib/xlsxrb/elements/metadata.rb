# frozen_string_literal: true

# rbs_inline: enabled

require "date"
require "time"

module Xlsxrb
  # Immutable value objects that describe workbook content and metadata.
  module Elements
    # Shared mixin for immutable metadata value objects.
    #
    # @api public
    module MetadataRecord
      include ValueObject
      include DeepFreeze

      #: (Module base) -> void
      def self.included(base) # :nodoc:
        base.extend(ClassMethods)
        base.singleton_class.prepend(StrictKeywords)
      end

      # Raises ArgumentError unless the legacy password hash +value+ is nil or a non-empty String.
      #
      # @api private
      #: (Symbol name, untyped value) -> void
      def self.check_password_hash!(name, value)
        valid = case value
                when nil then true
                when String then !value.empty?
                end
        raise ArgumentError, "#{name} must be a non-empty String" unless valid
      end

      # Returns +value+ as the part of an element that +klass+ models: nil and an instance of
      # +klass+ as they are, and a Hash of the keywords of its constructor as a new instance.
      #
      # @api private
      # @param klass [Class] The class of the part.
      # @param name [Symbol] The attribute that holds the part, for the error message.
      # @param value [Object, Hash, nil]
      # @param removable [Boolean] Whether +value+ can also be false, for a part that is there unless it is
      #   removed. It is returned as it is.
      # @return [Object, false, nil]
      # @raise [ArgumentError] If +value+ is none of these, or the Hash has an unknown key.
      #: (untyped klass, Symbol name, untyped value, ?removable: bool) -> untyped
      def self.part(klass, name, value, removable: false)
        case value
        when nil, klass then value
        when Hash then klass.new(**value)
        else
          return false if removable && value == false

          raise ArgumentError, "#{name} must be an #{klass.name.delete_prefix("Xlsxrb::")}, a Hash, #{"false, " if removable}or nil (got #{value.inspect})"
        end
      end

      # Returns +values+ as the parts of an element that +klass+ models: a frozen Array with
      # each instance of +klass+ as it is and each Hash of the keywords of its constructor as
      # a new instance, or nil for nil.
      #
      # @api private
      # @param klass [Class] The class of a part.
      # @param name [Symbol] The attribute that holds the parts, for the error message.
      # @param values [Array<Object, Hash>, nil]
      # @return [Array<Object>, nil]
      # @raise [ArgumentError] If +values+ is not an Array or nil, a value is neither an instance
      #   nor a Hash, or a Hash has an unknown key.
      #: (untyped klass, Symbol name, untyped values) -> Array[untyped]?
      def self.parts(klass, name, values)
        return nil if values.nil?
        raise ArgumentError, "#{name} must be an Array or nil (got #{values.inspect})" unless values.is_a?(Array)

        values.map do |value|
          case value
          when klass then value
          when Hash then klass.new(**value)
          else raise ArgumentError, "#{name} must hold #{klass.name.delete_prefix("Xlsxrb::")} or Hash values (got #{value.inspect})"
          end
        end.freeze
      end

      # Returns the value of an attribute that a constructor takes under two keywords: the one
      # 0.4.0 keeps and the one the attribute is held under.
      #
      # @api private
      # @param klass [Class] The class of the value object, for the error message.
      # @param kept [Symbol] The keyword that 0.4.0 keeps.
      # @param value [Object, nil] What +kept+ was given.
      # @param old [Symbol] The keyword the attribute is held under.
      # @param old_value [Object, nil] What +old+ was given.
      # @return [Object, nil]
      # @raise [ArgumentError] If both keywords are given a value.
      #: (untyped klass, Symbol kept, untyped value, Symbol old, untyped old_value) -> untyped
      def self.renamed(klass, kept, value, old, old_value)
        return old_value if value.nil?
        return value if old_value.nil?

        raise ArgumentError, "#{klass.name.delete_prefix("Xlsxrb::")} takes #{kept.inspect} or #{old.inspect}, not both"
      end

      # Returns a number as the Float that a file gives for it, and any other value as it is.
      #
      # @api private
      # @param value [Object]
      # @return [Object]
      #: (untyped value) -> untyped
      def self.float(value)
        value.is_a?(Numeric) ? value.to_f : value
      end

      # Returns +value+ as {#to_h} holds it: a value object or a Struct as its Hash, and any other value as it is.
      #
      # What is Enumerable responds to to_h too, and takes each of its items for a key-value pair. A
      # RichText, a value object over its runs, stays one, which the writers accept as cell and
      # comment text, and so do the [name, count] pairs of AppProperties#heading_pairs.
      #
      # @api private
      # @param value [Object]
      # @return [Object]
      #: (untyped value) -> untyped
      def self.plain(value)
        case value
        when Struct then value.to_h
        when Enumerable then value
        else value.respond_to?(:to_h) ? value.to_h : value
        end
      end

      # Returns whether all attributes are nil or empty.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty?
        # to_h leaves out the attributes that are nil.
        to_h.each_value.all? { |v| v.respond_to?(:empty?) && v.empty? }
      end

      # Converts the value object to a Hash of non-nil attributes.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        ivars = self.class.const_get(:VALUE_IVARS)
        res = {} #: Hash[Symbol, untyped]
        ivars.each do |name, ivar|
          val = instance_variable_get(ivar)
          next if val.nil?

          res[name] = val.is_a?(Array) ? val.map { |v| MetadataRecord.plain(v) }.freeze : MetadataRecord.plain(val)
        end
        # Options are folded in under the attributes, which take precedence over them.
        res.delete(:options)&.each { |ok, ov| res[ok] ||= ov }
        res.freeze
      end

      # Returns what {#to_h} returns.
      #
      # @return [Hash{Symbol => Object}]
      # @deprecated Removed in 0.4.0. Use {#to_h}, also where Ruby converts for itself, as in +**object+ and +Hash#merge(object)+.
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_hash
        Deprecation.warn(Elements.to_hash_deprecation(self.class))
        to_h
      end
    end

    # Core document properties (docProps/core.xml).
    # @api public
    class CoreProperties
      include MetadataRecord

      value_attributes(
        :title, :subject, :creator, :keywords, :description, :last_modified_by,
        :revision, :created, :modified, :category, :content_status,
        :language
      )

      # Document title.
      attr_reader :title #: String?
      # Document subject.
      attr_reader :subject #: String?
      # Document creator/author.
      attr_reader :creator #: String?
      # Document search keywords.
      attr_reader :keywords #: String?
      # Document description.
      attr_reader :description #: String?
      # Last modifier name.
      attr_reader :last_modified_by #: String?
      # Document revision identifier.
      attr_reader :revision #: String?
      # Creation timestamp.
      attr_reader :created #: Time?
      # Last modification timestamp.
      attr_reader :modified #: Time?
      # Document category.
      attr_reader :category #: String?
      # Content status.
      attr_reader :content_status #: String?
      # Document language tag.
      attr_reader :language #: String?

      # Normalizes a core property timestamp to a UTC Time (or nil).
      #
      # @api private
      #: (untyped value, name: Symbol) -> Time?
      def self.parse_timestamp(value, name:)
        case value
        when nil then nil
        when Time then value.getutc
        when DateTime then value.to_time.utc
        when Date then Time.utc(value.year, value.month, value.day)
        when String then CustomProperty.parse_w3cdtf_timestamp(value, name: name)
        else
          raise ArgumentError, "Invalid #{name} timestamp: #{value.inspect} (expected Time, Date, or ISO-8601 String)"
        end
      end

      #: (?title: String?, ?subject: String?, ?creator: String?, ?keywords: String?, ?description: String?, ?last_modified_by: String?, ?revision: (String | Integer)?, ?created: (Time | Date | String)?, ?modified: (Time | Date | String)?, ?category: String?, ?content_status: String?, ?language: String?) -> void
      def initialize(title: nil, subject: nil, creator: nil, keywords: nil, description: nil, last_modified_by: nil, revision: nil, created: nil, modified: nil, category: nil, content_status: nil, language: nil)
        @title = title
        @subject = subject
        @creator = creator
        @keywords = keywords
        @description = description
        @last_modified_by = last_modified_by
        @revision = revision&.to_s
        @created = self.class.parse_timestamp(created, name: :created)
        @modified = self.class.parse_timestamp(modified, name: :modified)
        @category = category
        @content_status = content_status
        @language = language
        freeze
      end
    end

    # Application document properties (docProps/app.xml).
    # @api public
    class AppProperties
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { document_security: :doc_security, shared_document: :shared_doc }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes(
        :app_name, :app_version, :doc_security, :scale_crop, :heading_pairs,
        :titles_of_parts, :manager, :company, :links_up_to_date, :shared_doc,
        :hyperlink_base, :hyperlinks_changed
      )

      # Creating application name.
      attr_reader :app_name #: String?
      # Creating application version.
      attr_reader :app_version #: String?
      # Heading pairs metadata.
      attr_reader :heading_pairs #: Array[untyped]?
      # Titles of document parts.
      attr_reader :titles_of_parts #: Array[untyped]?
      # Manager name.
      attr_reader :manager #: String?
      # Company name.
      attr_reader :company #: String?
      # Base URL for relative hyperlinks.
      attr_reader :hyperlink_base #: String?

      # +doc_security:+ is also taken as +document_security:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      # +shared_doc:+ is also taken as +shared_document:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?app_name: String?, ?app_version: String?, ?doc_security: Integer?, ?scale_crop: bool?, ?heading_pairs: Array[untyped]?, ?titles_of_parts: Array[untyped]?, ?manager: String?, ?company: String?, ?links_up_to_date: bool?, ?shared_doc: bool?, ?hyperlink_base: String?, ?hyperlinks_changed: bool?) -> void
      def initialize(app_name: nil, app_version: nil, doc_security: nil, scale_crop: nil, heading_pairs: nil, titles_of_parts: nil, manager: nil, company: nil, links_up_to_date: nil, shared_doc: nil, hyperlink_base: nil, hyperlinks_changed: nil)
        @app_name = app_name
        @app_version = app_version
        @doc_security = doc_security
        @scale_crop = scale_crop
        @heading_pairs = heading_pairs
        @titles_of_parts = titles_of_parts
        @manager = manager
        @company = company
        @links_up_to_date = links_up_to_date
        @shared_doc = shared_doc
        @hyperlink_base = hyperlink_base
        @hyperlinks_changed = hyperlinks_changed
        freeze
      end

      # Returns the document security level code.
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def document_security
        @doc_security
      end

      # Returns the document security level code.
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#document_security}.
      # @api public
      #: () -> Integer?
      def doc_security
        Deprecation.warn("Elements::AppProperties#doc_security is deprecated and will be removed in 0.4.0; use document_security.")
        @doc_security
      end

      # Returns whether scale and crop are enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def scale_crop?
        @scale_crop ? true : false
      end

      # Returns whether links are up to date.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def links_up_to_date?
        @links_up_to_date ? true : false
      end

      # Returns whether the document is shared.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def shared_document?
        @shared_doc ? true : false
      end

      # Returns whether the document is shared.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#shared_document?}.
      # @api public
      #: () -> bool
      def shared_doc?
        Deprecation.warn("Elements::AppProperties#shared_doc? is deprecated and will be removed in 0.4.0; use shared_document?.")
        shared_document?
      end

      # Returns whether hyperlinks have changed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hyperlinks_changed?
        @hyperlinks_changed ? true : false
      end
    end

    # Workbook-level properties (<workbookPr>).
    # @api public
    class WorkbookProperties
      include MetadataRecord

      value_attributes(
        :date1904, :code_name, :filter_privacy,
        :default_theme_version, :refresh_all_connections,
        :update_links
      )

      ATTRIBUTE_TYPES = {
        date1904: :boolean, code_name: :string, filter_privacy: :boolean,
        default_theme_version: AttributeTypes::UNSIGNED_INT, refresh_all_connections: :boolean
      }.freeze # :nodoc:

      # VBA or application code name.
      attr_reader :code_name #: String?
      # Default theme version identifier.
      attr_reader :default_theme_version #: (Integer | String)?
      # External link update policy (:user_set, :never, :always).
      attr_reader :update_links #: (Symbol | String)?

      #: (?date1904: bool?, ?code_name: String?, ?filter_privacy: bool?, ?default_theme_version: (Integer | String)?, ?refresh_all_connections: bool?, ?update_links: (Symbol | String)?) -> void
      def initialize(date1904: nil, code_name: nil, filter_privacy: nil, default_theme_version: nil, refresh_all_connections: nil, update_links: nil)
        @date1904 = date1904
        @code_name = code_name
        @filter_privacy = filter_privacy
        @default_theme_version = default_theme_version
        @refresh_all_connections = refresh_all_connections
        @update_links = Enums.from_xml(:update_links, update_links)
        freeze
      end

      # Returns whether the 1904 date system is used.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def date1904?
        @date1904 ? true : false
      end

      # Returns whether filter privacy is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def filter_privacy?
        @filter_privacy ? true : false
      end

      # Returns whether all external data ranges and PivotTables are refreshed on open.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def refresh_all_connections?
        @refresh_all_connections ? true : false
      end
    end

    # Workbook window and tab view settings (<workbookView>).
    # @api public
    class WorkbookView
      include MetadataRecord

      value_attributes :active_sheet_index, :first_sheet_index, :show_sheet_tabs, :tab_ratio

      # The sheet indices are checked against the sheets of the workbook, not here.
      ATTRIBUTE_TYPES = { show_sheet_tabs: :boolean, tab_ratio: (0..1000) }.freeze # :nodoc:

      # 0-based active worksheet index.
      attr_reader :active_sheet_index #: Integer?
      # 0-based index of the first sheet tab visible in the tab scroll area.
      attr_reader :first_sheet_index #: Integer?
      # Sheet tabs bar to horizontal scroll bar ratio (0..1000).
      attr_reader :tab_ratio #: Integer?

      #: (?active_sheet_index: Integer?, ?first_sheet_index: Integer?, ?show_sheet_tabs: bool?, ?tab_ratio: Integer?) -> void
      def initialize(active_sheet_index: nil, first_sheet_index: nil, show_sheet_tabs: nil, tab_ratio: nil)
        @active_sheet_index = active_sheet_index
        @first_sheet_index = first_sheet_index
        @show_sheet_tabs = show_sheet_tabs
        @tab_ratio = tab_ratio
        freeze
      end

      # Returns whether sheet tabs are visible.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_sheet_tabs?
        @show_sheet_tabs.nil? || @show_sheet_tabs ? true : false
      end
    end

    # Workbook calculation properties (<calcPr>).
    # @api public
    class CalculationProperties
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { full_calculation_on_load: :full_calc_on_load }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :full_calc_on_load

      ATTRIBUTE_TYPES = { full_calc_on_load: :boolean }.freeze # :nodoc:

      # +full_calc_on_load:+ is also taken as +full_calculation_on_load:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?full_calc_on_load: bool?) -> void
      def initialize(full_calc_on_load: nil)
        @full_calc_on_load = full_calc_on_load
        freeze
      end

      # Returns whether full calculation is performed on load.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def full_calculation_on_load?
        @full_calc_on_load ? true : false
      end

      # Returns whether full calculation is performed on load.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#full_calculation_on_load?}.
      # @api public
      #: () -> bool
      def full_calc_on_load?
        Deprecation.warn("Elements::CalculationProperties#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.")
        full_calculation_on_load?
      end
    end

    # Workbook protection settings (<workbookProtection>).
    # @api public
    class WorkbookProtection
      include MetadataRecord

      value_attributes(
        :legacy_password_hash, :workbook_password_character_set, :lock_structure, :lock_windows, :legacy_revisions_password_hash,
        :revisions_password_character_set, :lock_revision, :algorithm_name, :hash_value, :salt_value, :spin_count,
        :revisions_algorithm_name, :revisions_hash_value, :revisions_salt_value, :revisions_spin_count
      )

      # Legacy 16-bit XOR workbook password hash.
      attr_reader :legacy_password_hash #: String?
      # Character set used when hashing the legacy workbook password.
      attr_reader :workbook_password_character_set #: String?
      # Legacy 16-bit XOR revisions password hash.
      attr_reader :legacy_revisions_password_hash #: String?
      # Character set used when hashing the legacy revisions password.
      attr_reader :revisions_password_character_set #: String?
      # Password hash algorithm name (e.g. "SHA-512").
      attr_reader :algorithm_name #: String?
      # Base64-encoded password hash value.
      attr_reader :hash_value #: String?
      # Base64-encoded password salt value.
      attr_reader :salt_value #: String?
      # Password hash iteration spin count.
      attr_reader :spin_count #: Integer?
      # Revisions password hash algorithm name.
      attr_reader :revisions_algorithm_name #: String?
      # Base64-encoded revisions password hash value.
      attr_reader :revisions_hash_value #: String?
      # Base64-encoded revisions password salt value.
      attr_reader :revisions_salt_value #: String?
      # Revisions password hash iteration spin count.
      attr_reader :revisions_spin_count #: Integer?

      #: (?legacy_password_hash: String?, ?workbook_password_character_set: String?, ?lock_structure: bool?, ?lock_windows: bool?, ?legacy_revisions_password_hash: String?, ?revisions_password_character_set: String?, ?lock_revision: bool?, ?algorithm_name: String?, ?hash_value: String?, ?salt_value: String?, ?spin_count: Integer?, ?revisions_algorithm_name: String?, ?revisions_hash_value: String?, ?revisions_salt_value: String?, ?revisions_spin_count: Integer?) -> void
      def initialize(legacy_password_hash: nil, workbook_password_character_set: nil, lock_structure: nil, lock_windows: nil, legacy_revisions_password_hash: nil, revisions_password_character_set: nil, lock_revision: nil, algorithm_name: nil, hash_value: nil, salt_value: nil, spin_count: nil, revisions_algorithm_name: nil, revisions_hash_value: nil, revisions_salt_value: nil, revisions_spin_count: nil)
        MetadataRecord.check_password_hash!(:legacy_password_hash, legacy_password_hash)
        MetadataRecord.check_password_hash!(:legacy_revisions_password_hash, legacy_revisions_password_hash)

        @legacy_password_hash = legacy_password_hash
        @workbook_password_character_set = workbook_password_character_set
        @lock_structure = lock_structure
        @lock_windows = lock_windows
        @legacy_revisions_password_hash = legacy_revisions_password_hash
        @revisions_password_character_set = revisions_password_character_set
        @lock_revision = lock_revision
        @algorithm_name = algorithm_name
        @hash_value = hash_value
        @salt_value = salt_value
        @spin_count = spin_count
        @revisions_algorithm_name = revisions_algorithm_name
        @revisions_hash_value = revisions_hash_value
        @revisions_salt_value = revisions_salt_value
        @revisions_spin_count = revisions_spin_count
        freeze
      end

      # Returns whether the workbook structure is locked.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def lock_structure?
        @lock_structure ? true : false
      end

      # Returns whether workbook windows are locked.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def lock_windows?
        @lock_windows ? true : false
      end

      # Returns whether workbook revisions are locked.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def lock_revision?
        @lock_revision ? true : false
      end
    end

    # Worksheet page setup properties (<pageSetup>).
    # @api public
    class PageSetup
      include MetadataRecord

      value_attributes(
        :paper_size, :orientation, :scale, :fit_to_width, :fit_to_height,
        :first_page_number, :use_first_page_number, :black_and_white, :draft,
        :cell_comments, :use_printer_defaults, :copies, :id,
        :page_order, :horizontal_dpi, :vertical_dpi, :cell_errors, :paper_width, :paper_height
      )

      ATTRIBUTE_TYPES = {
        paper_size: AttributeTypes::UNSIGNED_INT, scale: (10..400),
        fit_to_width: AttributeTypes::UNSIGNED_INT, fit_to_height: AttributeTypes::UNSIGNED_INT,
        first_page_number: AttributeTypes::UNSIGNED_INT, use_first_page_number: :boolean,
        black_and_white: :boolean, draft: :boolean, use_printer_defaults: :boolean,
        copies: AttributeTypes::UNSIGNED_INT, id: :string,
        horizontal_dpi: AttributeTypes::UNSIGNED_INT, vertical_dpi: AttributeTypes::UNSIGNED_INT,
        paper_width: :length, paper_height: :length
      }.freeze # :nodoc:

      # Paper size code (e.g. 9 for A4, 1 for Letter).
      attr_reader :paper_size #: Integer?
      # Page orientation (:default, :portrait, :landscape).
      attr_reader :orientation #: (Symbol | String)?
      # Print scaling percentage (10..400).
      attr_reader :scale #: Integer?
      # Number of horizontal pages to fit onto.
      attr_reader :fit_to_width #: Integer?
      # Number of vertical pages to fit onto.
      attr_reader :fit_to_height #: Integer?
      # Starting page number.
      attr_reader :first_page_number #: Integer?
      # Cell comment printing mode (:none, :as_displayed, :at_end).
      attr_reader :cell_comments #: (Symbol | String)?
      # Number of copies to print.
      attr_reader :copies #: Integer?
      # Relationship ID referencing a binary printer settings part.
      attr_reader :id #: String?
      # Page numbering order (:down_then_over, :over_then_down).
      attr_reader :page_order #: (Symbol | String)?
      # Horizontal print resolution in DPI.
      attr_reader :horizontal_dpi #: Integer?
      # Vertical print resolution in DPI.
      attr_reader :vertical_dpi #: Integer?
      # How cells with an error are printed (:displayed, :blank, :dash, or :na for "#N/A").
      attr_reader :cell_errors #: (Symbol | String)?
      # Width of a paper that has no paper size code, with its unit (e.g. "210mm").
      attr_reader :paper_width #: String?
      # Height of a paper that has no paper size code, with its unit (e.g. "297mm").
      attr_reader :paper_height #: String?

      #: (?paper_size: Integer?, ?orientation: (Symbol | String)?, ?scale: Integer?, ?fit_to_width: Integer?, ?fit_to_height: Integer?, ?first_page_number: Integer?, ?use_first_page_number: bool?, ?black_and_white: bool?, ?draft: bool?, ?cell_comments: (Symbol | String)?, ?use_printer_defaults: bool?, ?copies: Integer?, ?id: String?, ?page_order: (Symbol | String)?, ?horizontal_dpi: Integer?, ?vertical_dpi: Integer?, ?cell_errors: (Symbol | String)?, ?paper_width: String?, ?paper_height: String?) -> void
      def initialize(paper_size: nil, orientation: nil, scale: nil, fit_to_width: nil, fit_to_height: nil, first_page_number: nil, use_first_page_number: nil, black_and_white: nil, draft: nil, cell_comments: nil, use_printer_defaults: nil, copies: nil, id: nil, page_order: nil, horizontal_dpi: nil, vertical_dpi: nil, cell_errors: nil, paper_width: nil, paper_height: nil)
        @paper_size = paper_size
        @orientation = Enums.from_xml(:orientation, orientation)
        @scale = scale
        @fit_to_width = fit_to_width
        @fit_to_height = fit_to_height
        @first_page_number = first_page_number
        @use_first_page_number = use_first_page_number
        @black_and_white = black_and_white
        @draft = draft
        @cell_comments = Enums.from_xml(:cell_comments, cell_comments)
        @use_printer_defaults = use_printer_defaults
        @copies = copies
        @id = id
        @page_order = Enums.from_xml(:page_order, page_order)
        @horizontal_dpi = horizontal_dpi
        @vertical_dpi = vertical_dpi
        @cell_errors = Enums.from_xml(:cell_errors, cell_errors)
        @paper_width = paper_width
        @paper_height = paper_height
        freeze
      end

      # Returns whether black and white print mode is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def black_and_white?
        @black_and_white ? true : false
      end

      # Returns whether draft print mode is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def draft?
        @draft ? true : false
      end

      # Returns whether first page number is used.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def use_first_page_number?
        @use_first_page_number ? true : false
      end

      # Returns whether printer defaults are used (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def use_printer_defaults?
        @use_printer_defaults.nil? || @use_printer_defaults ? true : false
      end
    end

    # Worksheet page margins (<pageMargins>).
    # @api public
    class PageMargins
      include MetadataRecord

      value_attributes :left, :right, :top, :bottom, :header, :footer

      ATTRIBUTE_TYPES = {
        left: AttributeTypes::NON_NEGATIVE, right: AttributeTypes::NON_NEGATIVE,
        top: AttributeTypes::NON_NEGATIVE, bottom: AttributeTypes::NON_NEGATIVE,
        header: AttributeTypes::NON_NEGATIVE, footer: AttributeTypes::NON_NEGATIVE
      }.freeze # :nodoc:

      # Left margin in inches.
      attr_reader :left #: (Float | Integer)?
      # Right margin in inches.
      attr_reader :right #: (Float | Integer)?
      # Top margin in inches.
      attr_reader :top #: (Float | Integer)?
      # Bottom margin in inches.
      attr_reader :bottom #: (Float | Integer)?
      # Header margin in inches.
      attr_reader :header #: (Float | Integer)?
      # Footer margin in inches.
      attr_reader :footer #: (Float | Integer)?

      # A margin given as an Integer is held as the Float that a file gives for it.
      #
      #: (?left: (Float | Integer)?, ?right: (Float | Integer)?, ?top: (Float | Integer)?, ?bottom: (Float | Integer)?, ?header: (Float | Integer)?, ?footer: (Float | Integer)?) -> void
      def initialize(left: nil, right: nil, top: nil, bottom: nil, header: nil, footer: nil)
        @left = MetadataRecord.float(left)
        @right = MetadataRecord.float(right)
        @top = MetadataRecord.float(top)
        @bottom = MetadataRecord.float(bottom)
        @header = MetadataRecord.float(header)
        @footer = MetadataRecord.float(footer)
        freeze
      end
    end

    # Worksheet header and footer (<headerFooter>).
    # @api public
    class HeaderFooter
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { scale_with_document: :scale_with_doc }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes(
        :odd_header, :odd_footer, :even_header, :even_footer,
        :first_header, :first_footer, :different_odd_even, :different_first,
        :scale_with_doc, :align_with_margins
      )

      ATTRIBUTE_TYPES = {
        odd_header: :string, odd_footer: :string, even_header: :string, even_footer: :string,
        first_header: :string, first_footer: :string, different_odd_even: :boolean,
        different_first: :boolean, scale_with_doc: :boolean, align_with_margins: :boolean
      }.freeze # :nodoc:

      # Header text for odd pages.
      attr_reader :odd_header #: String?
      # Footer text for odd pages.
      attr_reader :odd_footer #: String?
      # Header text for even pages.
      attr_reader :even_header #: String?
      # Footer text for even pages.
      attr_reader :even_footer #: String?
      # Header text for the first page.
      attr_reader :first_header #: String?
      # Footer text for the first page.
      attr_reader :first_footer #: String?

      # +scale_with_doc:+ is also taken as +scale_with_document:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?odd_header: String?, ?odd_footer: String?, ?even_header: String?, ?even_footer: String?, ?first_header: String?, ?first_footer: String?, ?different_odd_even: bool?, ?different_first: bool?, ?scale_with_doc: bool?, ?align_with_margins: bool?) -> void
      def initialize(odd_header: nil, odd_footer: nil, even_header: nil, even_footer: nil, first_header: nil, first_footer: nil, different_odd_even: nil, different_first: nil, scale_with_doc: nil, align_with_margins: nil)
        @odd_header = odd_header
        @odd_footer = odd_footer
        @even_header = even_header
        @even_footer = even_footer
        @first_header = first_header
        @first_footer = first_footer
        @different_odd_even = different_odd_even
        @different_first = different_first
        @scale_with_doc = scale_with_doc
        @align_with_margins = align_with_margins
        freeze
      end

      # Returns whether different first page header/footer is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def different_first?
        @different_first ? true : false
      end

      # Returns whether different odd and even page header/footer is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def different_odd_even?
        @different_odd_even ? true : false
      end

      # Returns whether header and footer scale with document (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def scale_with_document?
        @scale_with_doc.nil? || @scale_with_doc ? true : false
      end

      # Returns whether header and footer scale with document (ECMA-376 default: true).
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#scale_with_document?}.
      # @api public
      #: () -> bool
      def scale_with_doc?
        Deprecation.warn("Elements::HeaderFooter#scale_with_doc? is deprecated and will be removed in 0.4.0; use scale_with_document?.")
        scale_with_document?
      end

      # Returns whether header and footer align with page margins (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def align_with_margins?
        @align_with_margins.nil? || @align_with_margins ? true : false
      end
    end

    # Worksheet print options (<printOptions>).
    # @api public
    class PrintOptions
      include MetadataRecord

      value_attributes :grid_lines, :grid_lines_set, :headings, :horizontal_centered, :vertical_centered

      ATTRIBUTE_TYPES = {
        grid_lines: :boolean, grid_lines_set: :boolean, headings: :boolean,
        horizontal_centered: :boolean, vertical_centered: :boolean
      }.freeze # :nodoc:

      #: (?grid_lines: bool?, ?grid_lines_set: bool?, ?headings: bool?, ?horizontal_centered: bool?, ?vertical_centered: bool?) -> void
      def initialize(grid_lines: nil, grid_lines_set: nil, headings: nil, horizontal_centered: nil, vertical_centered: nil)
        @grid_lines = grid_lines
        @grid_lines_set = grid_lines_set
        @headings = headings
        @horizontal_centered = horizontal_centered
        @vertical_centered = vertical_centered
        freeze
      end

      # Returns whether grid lines are printed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def grid_lines?
        @grid_lines ? true : false
      end

      # Returns whether the grid lines setting was explicitly set (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def grid_lines_set?
        @grid_lines_set.nil? || @grid_lines_set ? true : false
      end

      # Returns whether row and column headings are printed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def headings?
        @headings ? true : false
      end

      # Returns whether printing is centered horizontally.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def horizontal_centered?
        @horizontal_centered ? true : false
      end

      # Returns whether printing is centered vertically.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def vertical_centered?
        @vertical_centered ? true : false
      end
    end

    # Worksheet repeating print titles.
    # @api public
    class PrintTitles
      include MetadataRecord

      value_attributes :rows, :columns

      # Repeating row range (e.g. "1:2"), or nil.
      attr_reader :rows #: String?
      # Repeating column range (e.g. "A:B"), or nil.
      attr_reader :columns #: String?

      #: (?rows: String?, ?columns: String?) -> void
      def initialize(rows: nil, columns: nil)
        @rows = rows
        @columns = columns
        freeze
      end
    end

    # Worksheet freeze pane settings (<pane>).
    # @api public
    #
    # +top_left_cell+ is the first visible cell of the bottom-right pane (the topLeftCell
    # attribute). When nil, the writer uses the cell just past the frozen rows and columns.
    class FreezePane
      include MetadataRecord

      value_attributes :row, :column, :top_left_cell, :active_pane, :state

      # 0-based count of frozen top rows.
      attr_reader :row #: Integer?
      # 0-based count of frozen left columns or column reference.
      attr_reader :column #: (Integer | String | Symbol)?
      # Top-left visible cell of the bottom-right pane.
      attr_reader :top_left_cell #: String?
      # Active pane name (:bottom_right, :top_right, :bottom_left, :top_left).
      attr_reader :active_pane #: (Symbol | String)?
      # Pane state symbol (:frozen or :frozen_split).
      attr_reader :state #: (Symbol | String)

      #: (?row: Integer?, ?column: (Integer | String | Symbol)?, ?top_left_cell: String?, ?active_pane: (Symbol | String)?, ?state: (Symbol | String)?) -> void
      def initialize(row: nil, column: nil, top_left_cell: nil, active_pane: nil, state: nil)
        @row = row
        @column = column
        @top_left_cell = top_left_cell
        @active_pane = Enums.from_xml(:pane, active_pane)
        @state = Enums.from_xml(:pane_state, state || :frozen)
        freeze
      end
    end

    # Worksheet split pane settings (<pane>).
    # @api public
    #
    # +top_left_cell+ is the first visible cell of the bottom-right pane (the topLeftCell attribute).
    class SplitPane
      include MetadataRecord

      value_attributes :x_split, :y_split, :top_left_cell, :active_pane, :state

      # Distance of the split from the left edge, in twentieths of a point. In 0.4.0 it is in points.
      attr_reader :x_split #: (Integer | Float)?
      # Distance of the split from the top edge, in the same unit.
      attr_reader :y_split #: (Integer | Float)?
      # Top-left visible cell of the bottom-right pane.
      attr_reader :top_left_cell #: String?
      # Active pane name (:bottom_right, :top_right, :bottom_left, :top_left).
      attr_reader :active_pane #: (Symbol | String)?
      # Pane state symbol (:split, :frozen, :frozen_split) or unknown string.
      attr_reader :state #: (String | Symbol)?

      #: (?x_split: (Integer | Float)?, ?y_split: (Integer | Float)?, ?top_left_cell: String?, ?active_pane: (Symbol | String)?, ?state: (String | Symbol)?) -> void
      def initialize(x_split: nil, y_split: nil, top_left_cell: nil, active_pane: nil, state: nil)
        @x_split = x_split
        @y_split = y_split
        @top_left_cell = top_left_cell
        @active_pane = Enums.from_xml(:pane, active_pane)
        @state = Enums.from_xml(:pane_state, state)
        freeze
      end
    end

    # Worksheet selection / active cell (<selection>).
    # @api public
    class Selection
      include MetadataRecord

      value_attributes :pane, :active_cell, :active_cell_id, :sqref

      # Target pane identifier (:bottom_right, :top_right, :bottom_left, :top_left).
      attr_reader :pane #: (String | Symbol)?
      # Active cell coordinate reference (e.g. "A1").
      attr_reader :active_cell #: String?
      # 0-based active cell index within +sqref+.
      attr_reader :active_cell_id #: Integer?
      # Selected range sequence reference.
      attr_reader :sqref #: String?

      #: (?pane: (String | Symbol)?, ?active_cell: String?, ?active_cell_id: Integer?, ?sqref: String?) -> void
      def initialize(pane: nil, active_cell: nil, active_cell_id: nil, sqref: nil)
        @pane = Enums.from_xml(:pane, pane)
        @active_cell = active_cell
        @active_cell_id = active_cell_id
        @sqref = sqref
        freeze
      end
    end

    # Worksheet protection options (<sheetProtection>).
    # @api public
    class SheetProtection
      include MetadataRecord

      value_attributes(
        :legacy_password_hash, :sheet, :allow_objects, :allow_scenarios, :allow_format_cells,
        :allow_format_columns, :allow_format_rows, :allow_insert_columns, :allow_insert_rows,
        :allow_insert_hyperlinks, :allow_delete_columns, :allow_delete_rows,
        :allow_select_locked_cells, :allow_select_unlocked_cells, :allow_sort,
        :allow_auto_filter, :allow_pivot_tables, :algorithm_name, :hash_value,
        :salt_value, :spin_count
      )

      # Legacy 16-bit XOR sheet password hash.
      attr_reader :legacy_password_hash #: String?
      # Password hash algorithm name (e.g. "SHA-512").
      attr_reader :algorithm_name #: String?
      # Base64-encoded password hash value.
      attr_reader :hash_value #: String?
      # Base64-encoded password salt value.
      attr_reader :salt_value #: String?
      # Password hash iteration spin count.
      attr_reader :spin_count #: Integer?

      #: (?legacy_password_hash: String?, ?sheet: bool?, ?allow_objects: bool?, ?allow_scenarios: bool?, ?allow_format_cells: bool?, ?allow_format_columns: bool?, ?allow_format_rows: bool?, ?allow_insert_columns: bool?, ?allow_insert_rows: bool?, ?allow_insert_hyperlinks: bool?, ?allow_delete_columns: bool?, ?allow_delete_rows: bool?, ?allow_select_locked_cells: bool?, ?allow_select_unlocked_cells: bool?, ?allow_sort: bool?, ?allow_auto_filter: bool?, ?allow_pivot_tables: bool?, ?algorithm_name: String?, ?hash_value: String?, ?salt_value: String?, ?spin_count: Integer?) -> void
      def initialize(legacy_password_hash: nil, sheet: nil, allow_objects: nil, allow_scenarios: nil, allow_format_cells: nil, allow_format_columns: nil, allow_format_rows: nil, allow_insert_columns: nil, allow_insert_rows: nil, allow_insert_hyperlinks: nil, allow_delete_columns: nil, allow_delete_rows: nil, allow_select_locked_cells: nil, allow_select_unlocked_cells: nil, allow_sort: nil, allow_auto_filter: nil, allow_pivot_tables: nil, algorithm_name: nil, hash_value: nil, salt_value: nil, spin_count: nil)
        MetadataRecord.check_password_hash!(:legacy_password_hash, legacy_password_hash)

        @legacy_password_hash = legacy_password_hash
        @sheet = sheet
        @allow_objects = allow_objects
        @allow_scenarios = allow_scenarios
        @allow_format_cells = allow_format_cells
        @allow_format_columns = allow_format_columns
        @allow_format_rows = allow_format_rows
        @allow_insert_columns = allow_insert_columns
        @allow_insert_rows = allow_insert_rows
        @allow_insert_hyperlinks = allow_insert_hyperlinks
        @allow_delete_columns = allow_delete_columns
        @allow_delete_rows = allow_delete_rows
        @allow_select_locked_cells = allow_select_locked_cells
        @allow_select_unlocked_cells = allow_select_unlocked_cells
        @allow_sort = allow_sort
        @allow_auto_filter = allow_auto_filter
        @allow_pivot_tables = allow_pivot_tables
        @algorithm_name = algorithm_name
        @hash_value = hash_value
        @salt_value = salt_value
        @spin_count = spin_count
        freeze
      end

      # Returns whether worksheet protection is enabled (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def sheet?
        @sheet ? true : false
      end

      # Returns whether editing objects is allowed on a protected sheet (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_objects?
        @allow_objects.nil? || @allow_objects ? true : false
      end

      # Returns whether editing scenarios is allowed on a protected sheet (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_scenarios?
        @allow_scenarios.nil? || @allow_scenarios ? true : false
      end

      # Returns whether formatting cells is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_format_cells?
        @allow_format_cells ? true : false
      end

      # Returns whether formatting columns is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_format_columns?
        @allow_format_columns ? true : false
      end

      # Returns whether formatting rows is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_format_rows?
        @allow_format_rows ? true : false
      end

      # Returns whether inserting columns is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_insert_columns?
        @allow_insert_columns ? true : false
      end

      # Returns whether inserting rows is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_insert_rows?
        @allow_insert_rows ? true : false
      end

      # Returns whether inserting hyperlinks is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_insert_hyperlinks?
        @allow_insert_hyperlinks ? true : false
      end

      # Returns whether deleting columns is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_delete_columns?
        @allow_delete_columns ? true : false
      end

      # Returns whether deleting rows is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_delete_rows?
        @allow_delete_rows ? true : false
      end

      # Returns whether selecting locked cells is allowed on a protected sheet (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_select_locked_cells?
        @allow_select_locked_cells.nil? || @allow_select_locked_cells ? true : false
      end

      # Returns whether selecting unlocked cells is allowed on a protected sheet (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_select_unlocked_cells?
        @allow_select_unlocked_cells.nil? || @allow_select_unlocked_cells ? true : false
      end

      # Returns whether sorting is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_sort?
        @allow_sort ? true : false
      end

      # Returns whether auto filtering is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_auto_filter?
        @allow_auto_filter ? true : false
      end

      # Returns whether using pivot tables is allowed on a protected sheet (ECMA-376 default: false).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_pivot_tables?
        @allow_pivot_tables ? true : false
      end
    end

    # Worksheet properties (<sheetPr>).
    # @api public
    class SheetProperties
      include MetadataRecord

      # The keywords that take as a Hash what other keywords take one by one, each with what to
      # do instead. They leave in 0.4.0.
      NESTED_KEYWORDS = {
        page_setup_properties: "give fit_to_page: and auto_page_breaks: instead",
        outline_properties: "give apply_styles:, summary_below:, summary_right:, and show_outline_symbols: instead"
      }.freeze
      private_constant :NESTED_KEYWORDS

      # Warns for the nested keywords given to new from outside this library.
      #
      # @api private
      module NestedKeywords # :nodoc: all
        # The wrapper that RBS runtime checks put around a method would be the caller this method asks about.
        # @rbs %a{rbs:test:skip}
        #: (*untyped args, **untyped kwargs) -> untyped
        def new(*args, **kwargs)
          warn_nested_keywords(kwargs, "Elements::SheetProperties") unless Deprecation.called_from_library?
          super
        end
      end
      singleton_class.prepend(NestedKeywords)

      # Warns, at the first caller outside this library, for each Hash of page setup or outline
      # properties among +kwargs+ that gives a property the keywords of its own do not give.
      # A Hash that only repeats those keywords, as the one in what {#to_h} returns does, is
      # not warned for, so that new(**to_h) stays quiet. +context+ names what took the keywords.
      #
      # @api private
      # @param kwargs [Hash{Symbol => Object}] Keyword arguments given to new, with, or sheet_properties.
      # @param context [String] The class or the method that took them, for the message.
      # @return [void]
      #: (Hash[Symbol, untyped] kwargs, String context) -> void
      def self.warn_nested_keywords(kwargs, context)
        NESTED_KEYWORDS.each do |keyword, advice|
          nested = kwargs[keyword]
          next unless nested.is_a?(Hash) && nested.any? { |key, _value| kwargs[key].nil? }

          Deprecation.warn("#{keyword}: for #{context} is deprecated and will be removed in 0.4.0; #{advice}.", uplevel: nil)
        end
      end

      value_attributes(
        :tab_color, :filter_mode, :enable_format_conditions_calculation, :page_setup_properties,
        :code_name, :fit_to_page, :outline_properties, :auto_page_breaks, :sync_horizontal, :sync_vertical, :sync_ref,
        :transition_evaluation, :transition_entry, :published,
        :apply_styles, :summary_below, :summary_right, :show_outline_symbols
      )

      ATTRIBUTE_TYPES = {
        filter_mode: :boolean, enable_format_conditions_calculation: :boolean, code_name: :string,
        fit_to_page: :boolean, auto_page_breaks: :boolean, sync_horizontal: :boolean, sync_vertical: :boolean,
        sync_ref: :string, transition_evaluation: :boolean, transition_entry: :boolean, published: :boolean,
        apply_styles: :boolean, summary_below: :boolean, summary_right: :boolean, show_outline_symbols: :boolean
      }.freeze # :nodoc:

      # Worksheet tab color.
      attr_reader :tab_color #: Elements::Color?
      # Worksheet VBA or application code name.
      attr_reader :code_name #: String?
      # Anchor cell reference for horizontal/vertical scroll synchronization.
      attr_reader :sync_ref #: String?

      #: (?tab_color: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?filter_mode: bool?, ?enable_format_conditions_calculation: bool?, ?page_setup_properties: Hash[Symbol, untyped]?, ?code_name: String?, ?fit_to_page: bool?, ?outline_properties: Hash[Symbol, untyped]?, ?auto_page_breaks: bool?, ?sync_horizontal: bool?, ?sync_vertical: bool?, ?sync_ref: String?, ?transition_evaluation: bool?, ?transition_entry: bool?, ?published: bool?, ?apply_styles: bool?, ?summary_below: bool?, ?summary_right: bool?, ?show_outline_symbols: bool?) -> void
      def initialize(tab_color: nil, filter_mode: nil, enable_format_conditions_calculation: nil, page_setup_properties: nil, code_name: nil, fit_to_page: nil, outline_properties: nil, auto_page_breaks: nil, sync_horizontal: nil, sync_vertical: nil, sync_ref: nil, transition_evaluation: nil, transition_entry: nil, published: nil, apply_styles: nil, summary_below: nil, summary_right: nil, show_outline_symbols: nil)
        page = page_setup_properties || {}
        outline = outline_properties || {}
        @tab_color = Color.normalize(tab_color)
        @filter_mode = filter_mode
        @enable_format_conditions_calculation = enable_format_conditions_calculation
        @page_setup_properties = page_setup_properties
        @code_name = code_name
        @fit_to_page = fit_to_page.nil? ? page[:fit_to_page] : fit_to_page
        @outline_properties = outline_properties
        @auto_page_breaks = auto_page_breaks.nil? ? page[:auto_page_breaks] : auto_page_breaks
        @sync_horizontal = sync_horizontal
        @sync_vertical = sync_vertical
        @sync_ref = sync_ref
        @transition_evaluation = transition_evaluation
        @transition_entry = transition_entry
        @published = published
        @apply_styles = apply_styles.nil? ? outline[:apply_styles] : apply_styles
        @summary_below = summary_below.nil? ? outline[:summary_below] : summary_below
        @summary_right = summary_right.nil? ? outline[:summary_right] : summary_right
        @show_outline_symbols = show_outline_symbols.nil? ? outline[:show_outline_symbols] : show_outline_symbols
        freeze
      end

      # Returns new sheet properties with the given attributes replaced.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [SheetProperties]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        self.class.warn_nested_keywords(changes, "Elements::SheetProperties")
        # What a nested Hash gives replaces the attribute that the object holds.
        given = NESTED_KEYWORDS.keys.filter_map { |keyword| changes[keyword] }.grep(Hash).reduce({}, :merge)
        super(**given.slice(*ATTRIBUTE_TYPES.keys), **changes)
      end

      # Returns the Hash of page setup properties the sheet properties were made with, or nil.
      #
      # @return [Hash{Symbol => Object}, nil]
      # @deprecated Removed in 0.4.0. Read {#fit_to_page?} and {#auto_page_breaks?}, which hold the same values.
      # @api public
      #: () -> Hash[Symbol, untyped]?
      def page_setup_properties
        Deprecation.warn("Elements::SheetProperties#page_setup_properties is deprecated and will be removed in 0.4.0; read fit_to_page? and auto_page_breaks? instead.")
        @page_setup_properties
      end

      # Returns the Hash of outline properties the sheet properties were made with, or nil.
      #
      # @return [Hash{Symbol => Object}, nil]
      # @deprecated Removed in 0.4.0. Read {#apply_styles?}, {#summary_below?}, {#summary_right?}, and
      #   {#show_outline_symbols?}, which hold the same values.
      # @api public
      #: () -> Hash[Symbol, untyped]?
      def outline_properties
        Deprecation.warn("Elements::SheetProperties#outline_properties is deprecated and will be removed in 0.4.0; " \
                         "read apply_styles?, summary_below?, summary_right?, and show_outline_symbols? instead.")
        @outline_properties
      end

      # Returns whether filter mode is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def filter_mode?
        @filter_mode ? true : false
      end

      # Returns whether format conditions calculation is enabled (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def enable_format_conditions_calculation?
        @enable_format_conditions_calculation.nil? || @enable_format_conditions_calculation ? true : false
      end

      # Returns whether automatic page breaks are enabled (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def auto_page_breaks?
        @auto_page_breaks.nil? || @auto_page_breaks ? true : false
      end

      # Returns whether horizontal scrolling is synced.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def sync_horizontal?
        @sync_horizontal ? true : false
      end

      # Returns whether vertical scrolling is synced.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def sync_vertical?
        @sync_vertical ? true : false
      end

      # Returns whether transition evaluation is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def transition_evaluation?
        @transition_evaluation ? true : false
      end

      # Returns whether transition entry is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def transition_entry?
        @transition_entry ? true : false
      end

      # Returns whether sheet is published (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def published?
        @published.nil? || @published ? true : false
      end

      # Returns whether fit to page is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def fit_to_page?
        @fit_to_page ? true : false
      end

      # Returns whether outline styles are applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_styles?
        @apply_styles ? true : false
      end

      # Returns whether summary rows appear below detail rows (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def summary_below?
        @summary_below.nil? || @summary_below ? true : false
      end

      # Returns whether summary columns appear to the right of detail columns (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def summary_right?
        @summary_right.nil? || @summary_right ? true : false
      end

      # Returns whether outline symbols are shown (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_outline_symbols?
        @show_outline_symbols.nil? || @show_outline_symbols ? true : false
      end
    end

    # Outline settings of a worksheet (<outlinePr>): where the summary rows and columns of
    # grouped rows and columns sit, and whether outline symbols and outline styles are used.
    #
    # @example
    #   outline = Elements::OutlineProperties.new(summary_below: false)
    #   outline.summary_below? #=> false
    #   outline.summary_right? #=> true
    #
    # @api public
    class OutlineProperties
      include MetadataRecord

      value_attributes :apply_styles, :summary_below, :summary_right, :show_outline_symbols

      #: (?apply_styles: bool?, ?summary_below: bool?, ?summary_right: bool?, ?show_outline_symbols: bool?) -> void
      def initialize(apply_styles: nil, summary_below: nil, summary_right: nil, show_outline_symbols: nil)
        @apply_styles = apply_styles
        @summary_below = summary_below
        @summary_right = summary_right
        @show_outline_symbols = show_outline_symbols
        freeze
      end

      # Returns whether outline styles are applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_styles?
        @apply_styles ? true : false
      end

      # Returns whether summary rows appear below detail rows (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def summary_below?
        @summary_below.nil? || @summary_below ? true : false
      end

      # Returns whether summary columns appear to the right of detail columns (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def summary_right?
        @summary_right.nil? || @summary_right ? true : false
      end

      # Returns whether outline symbols are shown (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_outline_symbols?
        @show_outline_symbols.nil? || @show_outline_symbols ? true : false
      end
    end

    # Worksheet format properties (<sheetFormatPr>).
    # @api public
    class SheetFormat
      include MetadataRecord

      value_attributes(
        :default_row_height, :default_column_width, :custom_height, :zero_height,
        :thick_top, :thick_bottom, :outline_level_row, :outline_level_column, :base_column_width
      )

      ATTRIBUTE_TYPES = {
        default_row_height: AttributeTypes::NON_NEGATIVE, default_column_width: AttributeTypes::NON_NEGATIVE,
        custom_height: :boolean, zero_height: :boolean, thick_top: :boolean, thick_bottom: :boolean,
        outline_level_row: AttributeTypes::OUTLINE_LEVEL, outline_level_column: AttributeTypes::OUTLINE_LEVEL,
        base_column_width: AttributeTypes::UNSIGNED_INT
      }.freeze # :nodoc:

      # Default row height in points.
      attr_reader :default_row_height #: (Float | Integer)?
      # Default column width in characters.
      attr_reader :default_column_width #: (Float | Integer)?
      # Maximum row outline grouping level.
      attr_reader :outline_level_row #: Integer?
      # Maximum column outline grouping level.
      attr_reader :outline_level_column #: Integer?
      # Base column width in characters of the Normal font's digit width.
      attr_reader :base_column_width #: (Float | Integer)?

      # A default row height or default column width given as an Integer is held as the Float
      # that a file gives for it.
      #
      #: (?default_row_height: (Float | Integer)?, ?default_column_width: (Float | Integer)?, ?custom_height: bool?, ?zero_height: bool?, ?thick_top: bool?, ?thick_bottom: bool?, ?outline_level_row: Integer?, ?outline_level_column: Integer?, ?base_column_width: (Float | Integer)?) -> void
      def initialize(default_row_height: nil, default_column_width: nil, custom_height: nil, zero_height: nil, thick_top: nil, thick_bottom: nil, outline_level_row: nil, outline_level_column: nil, base_column_width: nil)
        @default_row_height = MetadataRecord.float(default_row_height)
        @default_column_width = MetadataRecord.float(default_column_width)
        @custom_height = custom_height
        @zero_height = zero_height
        @thick_top = thick_top
        @thick_bottom = thick_bottom
        @outline_level_row = outline_level_row
        @outline_level_column = outline_level_column
        @base_column_width = base_column_width
        freeze
      end

      # Returns whether custom row height is set.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def custom_height?
        @custom_height ? true : false
      end

      # Returns whether zero row height is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def zero_height?
        @zero_height ? true : false
      end

      # Returns whether thick top border is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def thick_top?
        @thick_top ? true : false
      end

      # Returns whether thick bottom border is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def thick_bottom?
        @thick_bottom ? true : false
      end
    end

    # Worksheet view configuration (<sheetView>).
    # @api public
    class SheetView
      include MetadataRecord

      KEY_ALIASES = { show_row_col_headers: :show_row_column_headers }.freeze

      value_attributes(
        :workbook_view_id, :show_grid_lines, :show_row_column_headers, :show_ruler,
        :show_zeros, :right_to_left, :tab_selected, :zoom_scale, :zoom_scale_normal,
        :zoom_scale_page_layout_view, :zoom_scale_sheet_layout_view, :view,
        :window_protection, :show_formulas, :show_outline_symbols, :default_grid_color, :show_white_space,
        :top_left_cell, :color_id
      )

      # Zoom percentages are 10..400. The three per-view percentages also allow 0, which some
      # generators write to mean that the view has no zoom of its own.
      ATTRIBUTE_TYPES = {
        workbook_view_id: AttributeTypes::UNSIGNED_INT, show_grid_lines: :boolean, show_row_column_headers: :boolean,
        show_ruler: :boolean, show_zeros: :boolean, right_to_left: :boolean, tab_selected: :boolean,
        zoom_scale: (10..400), zoom_scale_normal: (0..400), zoom_scale_page_layout_view: (0..400),
        zoom_scale_sheet_layout_view: (0..400), window_protection: :boolean, show_formulas: :boolean,
        show_outline_symbols: :boolean, default_grid_color: :boolean, show_white_space: :boolean,
        top_left_cell: :string, color_id: AttributeTypes::UNSIGNED_INT
      }.freeze # :nodoc:

      # Index of the workbookView that this sheetView belongs to.
      attr_reader :workbook_view_id #: Integer?
      # Active view zoom percentage (10..400).
      attr_reader :zoom_scale #: Integer?
      # Normal view zoom percentage.
      attr_reader :zoom_scale_normal #: Integer?
      # Page layout view zoom percentage.
      attr_reader :zoom_scale_page_layout_view #: Integer?
      # Page break preview zoom percentage.
      attr_reader :zoom_scale_sheet_layout_view #: Integer?
      # View type (:normal, :page_break_preview, :page_layout).
      attr_reader :view #: (Symbol | String)?
      # Top-left visible cell coordinate.
      attr_reader :top_left_cell #: String?
      # Grid line color palette index.
      attr_reader :color_id #: Integer?

      #: (?workbook_view_id: Integer?, ?show_grid_lines: bool?, ?show_row_column_headers: bool?, ?show_ruler: bool?, ?show_zeros: bool?, ?right_to_left: bool?, ?tab_selected: bool?, ?zoom_scale: Integer?, ?zoom_scale_normal: Integer?, ?zoom_scale_page_layout_view: Integer?, ?zoom_scale_sheet_layout_view: Integer?, ?view: (Symbol | String)?, ?window_protection: bool?, ?show_formulas: bool?, ?show_outline_symbols: bool?, ?default_grid_color: bool?, ?show_white_space: bool?, ?top_left_cell: String?, ?color_id: Integer?) -> void
      def initialize(
        workbook_view_id: nil, show_grid_lines: nil, show_row_column_headers: nil, show_ruler: nil,
        show_zeros: nil, right_to_left: nil, tab_selected: nil, zoom_scale: nil, zoom_scale_normal: nil,
        zoom_scale_page_layout_view: nil, zoom_scale_sheet_layout_view: nil, view: nil,
        window_protection: nil, show_formulas: nil, show_outline_symbols: nil, default_grid_color: nil, show_white_space: nil,
        top_left_cell: nil, color_id: nil
      )
        @workbook_view_id = workbook_view_id
        @show_grid_lines = show_grid_lines
        @show_row_column_headers = show_row_column_headers
        @show_ruler = show_ruler
        @show_zeros = show_zeros
        @right_to_left = right_to_left
        @tab_selected = tab_selected
        @zoom_scale = zoom_scale
        @zoom_scale_normal = zoom_scale_normal
        @zoom_scale_page_layout_view = zoom_scale_page_layout_view
        @zoom_scale_sheet_layout_view = zoom_scale_sheet_layout_view
        @view = Enums.from_xml(:sheet_view_type, view)
        @window_protection = window_protection
        @show_formulas = show_formulas
        @show_outline_symbols = show_outline_symbols
        @default_grid_color = default_grid_color
        @show_white_space = show_white_space
        @top_left_cell = top_left_cell
        @color_id = color_id
        freeze
      end

      # Returns whether window protection is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def window_protection?
        @window_protection ? true : false
      end

      # Returns whether formulas are displayed instead of calculated values.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_formulas?
        @show_formulas ? true : false
      end

      # Returns whether grid lines are shown in the view (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_grid_lines?
        @show_grid_lines.nil? || @show_grid_lines ? true : false
      end

      # Returns whether row and column headers are shown (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_row_column_headers?
        @show_row_column_headers.nil? || @show_row_column_headers ? true : false
      end

      # Returns whether zero values are displayed (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_zeros?
        @show_zeros.nil? || @show_zeros ? true : false
      end

      # Returns whether right-to-left layout is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def right_to_left?
        @right_to_left ? true : false
      end

      # Returns whether this sheet tab is selected.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def tab_selected?
        @tab_selected ? true : false
      end

      # Returns whether the ruler is shown in page layout view (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_ruler?
        @show_ruler.nil? || @show_ruler ? true : false
      end

      # Returns whether outline symbols are shown (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_outline_symbols?
        @show_outline_symbols.nil? || @show_outline_symbols ? true : false
      end

      # Returns whether the default grid line color is used (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def default_grid_color?
        @default_grid_color.nil? || @default_grid_color ? true : false
      end

      # Returns whether white space is displayed in page layout view (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_white_space?
        @show_white_space.nil? || @show_white_space ? true : false
      end
    end

    # Phonetic text properties (<phoneticPr>).
    # @api public
    class PhoneticProperties
      include MetadataRecord

      value_attributes :font_id, :type, :alignment

      # Zero-based font index for phonetic text.
      attr_reader :font_id #: Integer?
      # Phonetic character type (:halfwidth_katakana, :fullwidth_katakana, :hiragana, :no_conversion).
      attr_reader :type #: (Symbol | String)?
      # Phonetic text alignment (:no_control, :left, :center, :distributed).
      attr_reader :alignment #: (Symbol | String)?

      #: (?font_id: Integer?, ?type: (Symbol | String)?, ?alignment: (Symbol | String)?) -> void
      def initialize(font_id: nil, type: nil, alignment: nil)
        @font_id = font_id
        @type = Enums.from_xml(:phonetic_type, type)
        @alignment = Enums.from_xml(:phonetic_alignment, alignment)
        freeze
      end
    end

    # Worksheet calculation properties (<sheetCalcPr>).
    # @api public
    class SheetCalculationProperties
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { full_calculation_on_load: :full_calc_on_load }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :full_calc_on_load

      ATTRIBUTE_TYPES = { full_calc_on_load: :boolean }.freeze # :nodoc:

      # +full_calc_on_load:+ is also taken as +full_calculation_on_load:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?full_calc_on_load: bool?) -> void
      def initialize(full_calc_on_load: nil)
        @full_calc_on_load = full_calc_on_load
        freeze
      end

      # Returns whether full calculation is performed on load.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def full_calculation_on_load?
        @full_calc_on_load ? true : false
      end

      # Returns whether full calculation is performed on load.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#full_calculation_on_load?}.
      # @api public
      #: () -> bool
      def full_calc_on_load?
        Deprecation.warn("Elements::SheetCalculationProperties#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.")
        full_calculation_on_load?
      end
    end

    # One condition of a sort state (<sortCondition>): a range and the way to order it.
    #
    # @example
    #   condition = Elements::SortCondition.new(ref: "B2:B10", descending: true)
    #   condition.descending? #=> true
    #
    # @api public
    class SortCondition
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { differential_format_id: :dxf_id }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :ref, :descending, :sort_by, :custom_list, :dxf_id, :icon_set, :icon_id

      # Range that the condition orders.
      attr_reader :ref #: String?
      # What the condition orders by (`sortBy`: "value", "cellColor", "fontColor", or "icon"), or nil.
      attr_reader :sort_by #: String?
      # Custom list that gives the order (`customList`), or nil.
      attr_reader :custom_list #: String?
      # Icon set to order by (`:three_arrows`, etc.), or nil.
      attr_reader :icon_set #: (Symbol | String)?
      # Index of the icon in the icon set (`iconId`), or nil.
      attr_reader :icon_id #: Integer?

      # @param ref [String, nil] Range that the condition orders.
      # @param descending [Boolean, nil] Whether the order is descending.
      # @param sort_by [Symbol, String, nil] What the condition orders by: :value, :cell_color, :font_color, or :icon. It is held as its OOXML name.
      # @param custom_list [String, nil] Custom list that gives the order.
      # @param dxf_id [Integer, nil] Index of the differential format to order by.
      # @param icon_set [Symbol, String, nil] Icon set to order by; an OOXML name such as "3Arrows" becomes its Symbol.
      # @param icon_id [Integer, nil] Index of the icon in the icon set.
      # +dxf_id:+ is also taken as +differential_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?ref: String?, ?descending: bool?, ?sort_by: (String | Symbol)?, ?custom_list: String?, ?dxf_id: Integer?, ?icon_set: (Symbol | String)?, ?icon_id: Integer?) -> void
      def initialize(ref: nil, descending: nil, sort_by: nil, custom_list: nil, dxf_id: nil, icon_set: nil, icon_id: nil)
        @ref = ref
        @descending = descending
        @sort_by = sort_by.is_a?(Symbol) ? Enums.to_xml(:sort_by, sort_by) : sort_by
        @custom_list = custom_list
        @dxf_id = dxf_id
        @icon_set = Enums.from_xml(:cf_icon_set, icon_set)
        @icon_id = icon_id
        freeze
      end

      # Returns the index of the differential format to order by (`dxfId`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def differential_format_id
        @dxf_id
      end

      # Returns the index of the differential format to order by (`dxfId`), or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#differential_format_id}.
      # @api public
      #: () -> Integer?
      def dxf_id
        Deprecation.warn("Elements::SortCondition#dxf_id is deprecated and will be removed in 0.4.0; use differential_format_id.")
        @dxf_id
      end

      # Returns whether the order is descending.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def descending?
        @descending ? true : false
      end
    end

    # Sort state configuration (<sortState>).
    # @api public
    class SortState
      include MetadataRecord

      value_attributes :ref, :column_sort, :case_sensitive, :sort_method, :conditions, open_keywords: true

      singleton_class.prepend(UnknownKeywords)
      include UnknownKeywords::With

      # Sorted range reference.
      attr_reader :ref #: String?
      # Sort method (:pin_yin, :stroke, or :none).
      attr_reader :sort_method #: (Symbol | String)?
      # Sort conditions, in the order they apply.
      attr_reader :conditions #: Array[Elements::SortCondition]?

      # @param ref [String, nil] Sorted range reference.
      # @param column_sort [Boolean, nil] Whether the sort orders columns, not rows.
      # @param case_sensitive [Boolean, nil] Whether sorting is case sensitive.
      # @param sort_method [Symbol, String, nil] Sort method.
      # @param conditions [Array<Elements::SortCondition, Hash>, nil] Sort conditions: each an
      #   {Elements::SortCondition}, or a Hash of its keywords (+{ ref: "B2:B10", descending: true }+).
      #   +sort_conditions:+ is taken in its place, warns, and is rejected from 0.4.0.
      # @raise [ArgumentError] If +conditions+ is not an Array of these, or a Hash has an unknown key.
      #: (?ref: String?, ?column_sort: bool?, ?case_sensitive: bool?, ?sort_method: (Symbol | String)?, ?conditions: Array[Elements::SortCondition | Hash[Symbol, untyped]]?, **untyped) -> void
      def initialize(ref: nil, column_sort: nil, case_sensitive: nil, sort_method: nil, conditions: nil, **extra)
        @ref = ref
        @column_sort = column_sort
        @case_sensitive = case_sensitive
        @sort_method = Enums.from_xml(:sort_method, sort_method)
        @conditions = MetadataRecord.parts(SortCondition, :conditions, conditions || extra[:sort_conditions])
        freeze
      end

      # Returns whether the sort orders columns, not rows.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def column_sort?
        @column_sort ? true : false
      end

      # Returns whether sorting is case sensitive.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def case_sensitive?
        @case_sensitive ? true : false
      end
    end

    # Lets the format of the image of a sheet that is no drawing follow a new file name, as {Image#with} does.
    #
    # @api private
    module ImageFormat
      # Returns a copy with the given attributes replaced. The extension follows the one of a new +filename:+, and the
      # content type follows the extension.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [self]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        named = File.extname((changes[:filename] || changes[:path]).to_s).delete_prefix(".")
        extension = changes[:extension] || (named unless named.empty?)
        written = extension ? Image.content_type_of("image.#{extension}") : content_type
        asked = changes[:content_type]
        DslHelpers.warn_unwritten_value("The content_type given to #{self.class.name.delete_prefix("Xlsxrb::")}#with is not written; the extension of filename: gives it, and #{written.inspect} is written") if ![nil, content_type, written].include?(asked) && !Deprecation.called_from_library?
        return super unless extension

        super(**changes, extension: extension, content_type: (written if asked || content_type))
      end
    end

    # Worksheet background image (<picture>).
    # @api public
    class BackgroundImage
      include MetadataRecord

      include RenamedAttributes
      include ImageFormat

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { filename: :path }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :path, :extension, :data, :content_type, extra_keywords: %i[filename]

      # Image file extension without leading dot.
      attr_reader :extension #: String?
      # Raw binary image bytes.
      attr_reader :data #: String?
      # MIME content type.
      attr_reader :content_type #: String?

      # @param path [String, nil] Path of the image in the archive (e.g. "xl/media/image1.png").
      # @param filename [String, nil] Taken in the place of +path:+. Beside a +path:+ it is not
      #   read, as in the versions that rejected it alone.
      #: (?path: String?, ?extension: String?, ?data: String?, ?content_type: String?, ?filename: String?) -> void
      def initialize(path: nil, extension: nil, data: nil, content_type: nil, filename: nil)
        @path = path || filename
        @extension = extension
        @data = data
        @content_type = content_type
        freeze
      end

      # Returns the name of the image file, without its directory in the archive (e.g. "image1.png").
      #
      # @return [String, nil] nil for an image without a path.
      # @api public
      #: () -> String?
      def filename
        File.basename(@path).freeze if @path
      end

      # Returns the path of the image in the archive (e.g. "xl/media/image1.png").
      #
      # @return [String, nil]
      # @deprecated Removed in 0.4.0. Use {#filename}, which returns the name without the directory.
      # @api public
      #: () -> String?
      def path
        Deprecation.warn("Elements::BackgroundImage#path is deprecated and will be removed in 0.4.0; use filename, which returns the name without the directory.")
        @path
      end

      # Returns the attributes a pattern asks for. +filename+ is what {#filename} returns.
      #
      # @param keys [Array<Symbol>, nil] The keys of the pattern, or nil for every attribute.
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        asked = super
        asked.key?(:filename) ? asked.merge(filename: filename).freeze : asked
      end
    end

    # Table styles configuration in stylesheet (<tableStyles>).
    # @api public
    class TableStyles
      include MetadataRecord

      value_attributes :default_table_style, :default_pivot_style, :styles

      # Default table style name.
      attr_reader :default_table_style #: String?
      # Default PivotTable style name.
      attr_reader :default_pivot_style #: String?
      # Custom tableStyle entries.
      attr_reader :styles #: Array[Hash[Symbol, untyped]]?

      #: (?default_table_style: String?, ?default_pivot_style: String?, ?styles: Array[Hash[Symbol, untyped]]?) -> void
      def initialize(default_table_style: nil, default_pivot_style: nil, styles: nil)
        @default_table_style = default_table_style
        @default_pivot_style = default_pivot_style
        @styles = styles
        freeze
      end
    end

    # Color palette of a stylesheet (<colors>).
    #
    # @api public
    class ColorPalette
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { recent: :mru }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :indexed, :mru

      # Indexed RGB hex color entries.
      attr_reader :indexed #: Array[String]?

      # +mru:+ is also taken as +recent:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?indexed: Array[String]?, ?mru: Array[Color | Hash[Symbol, untyped]]?) -> void
      def initialize(indexed: nil, mru: nil)
        @indexed = indexed
        @mru = mru
        freeze
      end

      # Returns the most recently used colors (<mruColors>), or nil.
      #
      # @return [Array<Elements::Color, Hash{Symbol => Object}>, nil]
      # @api public
      #: () -> Array[Color | Hash[Symbol, untyped]]?
      def recent
        @mru
      end

      # Returns the most recently used colors (<mruColors>), or nil.
      #
      # @return [Array<Hash{Symbol => Object}>, nil]
      # @deprecated Removed in 0.4.0. Use {#recent}.
      # @api public
      #: () -> Array[Color | Hash[Symbol, untyped]]?
      def mru
        Deprecation.warn("Elements::ColorPalette#mru is deprecated and will be removed in 0.4.0; use recent.")
        @mru
      end
    end

    # User-defined custom document property (<property>).
    # @api public
    class CustomProperty
      include MetadataRecord

      TYPES = %i[string integer float boolean date].freeze
      INT32_RANGE = (-2_147_483_648..2_147_483_647)
      TYPE_ALIASES = {
        int: :integer,
        number: :integer,
        i4: :integer,
        r8: :float,
        bool: :boolean,
        filetime: :date,
        lpwstr: :string
      }.freeze
      private_constant :TYPE_ALIASES, :INT32_RANGE

      value_attributes :name, :value, :type, :link_target

      # Property name.
      attr_reader :name #: String?
      # Property value.
      attr_reader :value #: untyped
      # Canonical property type symbol (:string, :integer, :float, :boolean, :date).
      attr_reader :type #: Symbol
      # Linked bookmark name (`linkTarget`), or nil.
      attr_reader :link_target #: String?

      # Infers the canonical custom property type from a Ruby value.
      #
      # @api private
      #: (untyped value) -> Symbol
      def self.infer_type(value)
        case value
        when Integer then :integer
        when Float, BigDecimal, Rational then :float
        when true, false then :boolean
        when Time, Date then :date
        else :string
        end
      end

      # Validates an explicit custom property type symbol or infers it from +value+.
      #
      # @api private
      #: (untyped type, untyped value) -> Symbol
      def self.normalize_type!(type, value)
        return infer_type(value) if type.nil?
        return type if TYPES.include?(type)

        canonical = TYPE_ALIASES[type]
        msg = "Invalid custom property type: #{type.inspect} (expected one of #{TYPES.map(&:inspect).join(", ")})"
        msg << "; use #{canonical.inspect}" if canonical
        raise ArgumentError, msg
      end

      # Normalizes a custom property value according to its canonical type.
      #
      # @api private
      #: (untyped value, Symbol type) -> untyped
      def self.normalize_value(value, type)
        return nil if value.nil?

        case type
        when :string
          value.to_s
        when :integer
          case value
          when Integer
            raise ArgumentError, "Invalid integer custom property value: #{value} (outside signed 32-bit vt:i4 range #{INT32_RANGE})" unless INT32_RANGE.cover?(value)

            value
          else
            raise ArgumentError, "Invalid integer custom property value: #{value.inspect} (expected Integer)"
          end
        when :float
          raise ArgumentError, "Invalid float custom property value: #{value.inspect} (expected finite Numeric)" unless value.is_a?(Numeric)

          num = value.to_f
          raise ArgumentError, "Invalid float custom property value: #{value.inspect} (expected finite Numeric)" unless num.finite?

          num
        when :boolean
          return value if [true, false].include?(value)

          raise ArgumentError, "Invalid boolean custom property value: #{value.inspect} (expected true or false)"
        when :date
          case value
          when Time then value.getutc
          when DateTime then value.to_time.utc
          when Date then Time.utc(value.year, value.month, value.day)
          when String then parse_w3cdtf_timestamp(value, name: :date)
          else
            raise ArgumentError, "Invalid date custom property value: #{value.inspect} (expected Time, Date, or ISO-8601 String)"
          end
        end
      end

      # Parses an ISO-8601 / W3CDTF timestamp string into a UTC Time.
      #
      # @api private
      #: (String value, name: Symbol) -> Time
      def self.parse_w3cdtf_timestamp(value, name:)
        if value.match?(/\A\d{4}-\d{2}-\d{2}\z/)
          d = Date.iso8601(value)
          return Time.utc(d.year, d.month, d.day)
        end

        Time.iso8601(value).utc
      rescue ArgumentError
        raise ArgumentError, "Invalid #{name} timestamp: #{value.inspect} (expected Time, Date, or ISO-8601 String)"
      end

      #: (?name: String?, ?value: untyped, ?type: Symbol?, ?link_target: String?) -> void
      def initialize(name: nil, value: nil, type: nil, link_target: nil)
        @name = name
        @type = self.class.normalize_type!(type, value)
        @value = self.class.normalize_value(value, @type)
        @link_target = link_target
        freeze
      end

      # Returns the string representation of the property value.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        value.to_s
      end

      # Matches against another CustomProperty or scalar value.
      #: (untyped other) -> bool
      def ==(other)
        case other
        when CustomProperty then super
        else value == other
        end
      end
    end

    # AutoFilter column configuration (<filterColumn>).
    # @api public
    class FilterColumn
      include MetadataRecord

      value_attributes :column_id, :filters, :custom_filters, :dynamic_filter, :top10, :color_filter, :icon_filter, :hidden_button, :show_button, :blank, :custom_filters_and, :calendar_type, :date_group_items

      # 0-based column index within the autoFilter range.
      attr_reader :column_id #: Integer?
      # Discrete filter values.
      attr_reader :filters #: Array[untyped]?
      # Custom filter condition entries.
      attr_reader :custom_filters #: Array[untyped]?
      # Dynamic date filter specification.
      attr_reader :dynamic_filter #: Hash[Symbol, untyped]?
      # Top/bottom N filter specification.
      attr_reader :top10 #: Hash[Symbol, untyped]?
      # Color filter specification.
      attr_reader :color_filter #: Hash[Symbol, untyped]?
      # Icon filter specification.
      attr_reader :icon_filter #: Hash[Symbol, untyped]?
      # Calendar of the discrete filter values and date groups (calendarType of <filters>), such as "gregorian".
      attr_reader :calendar_type #: (String | Symbol)?
      # Date groups of a discrete filter (<dateGroupItem>): Hashes with :date_time_grouping and,
      # down to that grouping, :year, :month, :day, :hour, :minute, and :second.
      attr_reader :date_group_items #: Array[Hash[Symbol, untyped]]?

      #: (?column_id: Integer?, ?filters: Array[untyped]?, ?custom_filters: Array[untyped]?, ?dynamic_filter: Hash[Symbol, untyped]?, ?top10: Hash[Symbol, untyped]?, ?color_filter: Hash[Symbol, untyped]?, ?icon_filter: Hash[Symbol, untyped]?, ?hidden_button: bool?, ?show_button: bool?, ?blank: bool?, ?custom_filters_and: bool?, ?calendar_type: (String | Symbol)?, ?date_group_items: Array[Hash[Symbol, untyped]]?) -> void
      def initialize(column_id: nil, filters: nil, custom_filters: nil, dynamic_filter: nil, top10: nil, color_filter: nil, icon_filter: nil, hidden_button: false, show_button: true, blank: nil, custom_filters_and: nil, calendar_type: nil, date_group_items: nil)
        @column_id = column_id
        @filters = filters
        @custom_filters = custom_filters
        @dynamic_filter = dynamic_filter
        @top10 = top10
        @color_filter = color_filter
        @icon_filter = icon_filter
        @hidden_button = hidden_button || false
        @show_button = show_button.nil? || show_button ? true : false
        @blank = blank
        @custom_filters_and = custom_filters_and
        @calendar_type = calendar_type
        @date_group_items = date_group_items
        freeze
      end

      # Returns the criteria of a filter by the index of their column, each as a FilterColumn.
      # @api private
      #: (Hash[untyped, untyped] columns) -> Hash[Integer, Elements::FilterColumn]
      def self.by_index(columns)
        columns.to_h do |key, value|
          index = key.to_i
          column = case value
                   when FilterColumn then value
                   when Hash then from_spec(index, value)
                   when Array then new(column_id: index, filters: value)
                   else new(column_id: index, filters: [value.to_s])
                   end
          [index, column]
        end
      end

      # Returns whether the AutoFilter button for this column is hidden.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden_button?
        @hidden_button ? true : false
      end

      # Returns whether the filter dropdown button is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_button?
        @show_button ? true : false
      end

      # Returns whether blank cells match the filter.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def blank?
        @blank ? true : false
      end

      # Returns the value {#blank?} is read from, or nil when it is not set.
      #
      # @return [Boolean, nil]
      # @deprecated Removed in 0.4.0. Use {#blank?}; {#to_h} has the key +:blank+ only when it is set.
      # @api public
      #: () -> bool?
      def blank
        Deprecation.warn("Elements::FilterColumn#blank is deprecated and will be removed in 0.4.0; use blank?.")
        @blank
      end

      # Returns whether both conditions of a custom filter have to match, and not one of them.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def custom_filters_and?
        @custom_filters_and ? true : false
      end

      # Returns the value {#custom_filters_and?} is read from, or nil when it is not set.
      #
      # @return [Boolean, nil]
      # @deprecated Removed in 0.4.0. Use {#custom_filters_and?}; {#to_h} has the key +:custom_filters_and+ only when it is set.
      # @api public
      #: () -> bool?
      def custom_filters_and
        Deprecation.warn("Elements::FilterColumn#custom_filters_and is deprecated and will be removed in 0.4.0; use custom_filters_and?.")
        @custom_filters_and
      end

      # Builds a FilterColumn from the filter Hash that the reader and Worksheet#filter_column
      # use: { type: :filters, values: [...], calendar_type:, date_group_items: [...] },
      # { type: :custom, operator:, val: } or
      # { type: :custom, filters: [...] }, { type: :dynamic, ... }, { type: :top10, ... },
      # { type: :color_filter, ... }, or { type: :icon_filter, ... }. A Hash with member
      # keys and no :type is passed to new as is.
      #
      # @param column_id [Integer] 0-based column within the filter range.
      # @param spec [Hash]
      # @return [FilterColumn]
      # @raise [ArgumentError] for an unknown :type.
      # @api private
      #: (Integer column_id, Hash[Symbol, untyped] spec) -> FilterColumn
      def self.from_spec(column_id, spec)
        type = spec[:type]
        return new(column_id: column_id, **spec.except(:column_id)) if type.nil?

        base = { column_id: column_id, hidden_button: spec[:hidden_button], show_button: spec[:show_button] }
        detail = spec.except(:type, :hidden_button, :show_button)
        case type.to_sym
        when :filters then new(**base, filters: Array(detail[:values]), blank: detail[:blank], calendar_type: detail[:calendar_type], date_group_items: detail[:date_group_items])
        when :custom then new(**base, custom_filters: detail[:filters] || [{ operator: detail[:operator], val: detail[:val] }], custom_filters_and: detail[:and])
        when :dynamic then new(**base, dynamic_filter: detail)
        when :top10 then new(**base, top10: detail)
        when :color_filter then new(**base, color_filter: detail)
        when :icon_filter then new(**base, icon_filter: detail)
        else raise ArgumentError, "unknown filter type: #{type.inspect}"
        end
      end

      # Returns the filter Hash that the worksheet writer emits (see .from_spec).
      #
      # @return [Hash{Symbol => Object}]
      # @api private
      #: () -> Hash[Symbol, untyped]
      def to_spec
        spec = if (filters && !filters.empty?) || @blank || calendar_type || (date_group_items && !date_group_items.empty?)
                 { type: :filters, values: filters || [], blank: @blank, calendar_type: calendar_type, date_group_items: date_group_items }.compact
               elsif custom_filters && custom_filters.size == 1 then { type: :custom, operator: custom_filters.first[:operator], val: custom_filters.first[:val] }
               elsif custom_filters && !custom_filters.empty? then { type: :custom, filters: custom_filters, and: @custom_filters_and }.compact
               elsif dynamic_filter then { type: :dynamic, **dynamic_filter }
               elsif top10 then { type: :top10, **top10 }
               elsif color_filter then { type: :color_filter, **color_filter }
               elsif icon_filter then { type: :icon_filter, **icon_filter }
               else {}
               end
        spec[:hidden_button] = true if hidden_button?
        spec[:show_button] = false unless show_button?
        spec
      end
    end

    # Workbook defined name (<definedName>).
    # @api public
    class DefinedName
      include MetadataRecord

      value_attributes :name, :value, :local_sheet_id, :local_sheet_name, :hidden, :comment

      FORMULA_ATTRIBUTES = %i[value].freeze
      private_constant :FORMULA_ATTRIBUTES
      singleton_class.prepend(FormulaValues)
      include FormulaValues::With

      # Defined name identifier.
      attr_reader :name #: String?
      # Formula or range expression.
      attr_reader :value #: String
      # 0-based sheet index for sheet-scoped names.
      attr_reader :local_sheet_id #: Integer?
      # Worksheet name for sheet-scoped names.
      attr_reader :local_sheet_name #: String?
      # Optional descriptive comment.
      attr_reader :comment #: String?

      #: (?name: String?, ?value: String?, ?local_sheet_id: Integer?, ?local_sheet_name: String?, ?hidden: bool?, ?comment: String?) -> void
      def initialize(name: nil, value: nil, local_sheet_id: nil, local_sheet_name: nil, hidden: nil, comment: nil)
        @name = name
        @value = value || ""
        @local_sheet_id = local_sheet_id
        @local_sheet_name = local_sheet_name
        @hidden = hidden
        @comment = comment
        freeze
      end

      # Returns whether the defined name is hidden.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @hidden ? true : false
      end

      # Returns the defined name formula or range expression string.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        value.to_s
      end
    end

    # Explicit page row or column break (<brk>).
    # @api public
    class PageBreak
      include MetadataRecord

      KEY_ALIASES = { man: :manual, pt: :pivot_table }.freeze

      value_attributes :id, :max, :min, :manual, :pivot_table

      # Zero-based row or column break index.
      attr_reader :id #: Integer?
      # Maximum row or column index affected by the break.
      attr_reader :max #: Integer?
      # Minimum row or column index affected by the break.
      attr_reader :min #: Integer?

      #: (?id: Integer?, ?max: Integer?, ?min: Integer?, ?manual: (Integer | bool)?, ?pivot_table: bool?) -> void
      def initialize(id: nil, max: nil, min: nil, manual: nil, pivot_table: nil)
        @id = id
        @max = max
        @min = min
        @manual = manual
        @pivot_table = pivot_table
        freeze
      end

      # Returns whether the page break is a manual break.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def manual?
        [1, true].include?(@manual)
      end

      # Returns whether the page break is a PivotTable automatic break.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def pivot_table?
        @pivot_table ? true : false
      end
    end

    # Cell comment or note (<comment>).
    #
    # +anchor+ places the comment box: the eight integers of the VML note's <x:Anchor>, that is
    # the left column, x offset, top row, y offset, right column, x offset, bottom row, and
    # y offset (0-based columns and rows, offsets in pixels). Without it, the box is placed
    # next to the cell.
    # @api public
    class Comment
      include MetadataRecord

      KEY_ALIASES = { anchor: :from_column }.freeze

      value_attributes(
        :ref, :text, :author, :author_id, :visible,
        :from_column, :from_column_offset, :from_row, :from_row_offset,
        :to_column, :to_column_offset, :to_row, :to_row_offset
      )

      # Target cell coordinate reference (e.g. "A1").
      attr_reader :ref #: String?
      # Comment text or rich text content.
      attr_reader :text #: untyped
      # Comment author display name.
      attr_reader :author #: String?
      # Zero-based author index in `<authors>`.
      attr_reader :author_id #: Integer?
      # Starting column index of the comment box (0-based), or nil for default placement.
      attr_reader :from_column #: Integer?
      # Starting column offset in pixels, or nil.
      attr_reader :from_column_offset #: Integer?
      # Starting row index of the comment box (0-based), or nil for default placement.
      attr_reader :from_row #: Integer?
      # Starting row offset in pixels, or nil.
      attr_reader :from_row_offset #: Integer?
      # Ending column index of the comment box (0-based), or nil for default placement.
      attr_reader :to_column #: Integer?
      # Ending column offset in pixels, or nil.
      attr_reader :to_column_offset #: Integer?
      # Ending row index of the comment box (0-based), or nil for default placement.
      attr_reader :to_row #: Integer?
      # Ending row offset in pixels, or nil.
      attr_reader :to_row_offset #: Integer?

      #: (?ref: String?, ?text: untyped, ?author: String?, ?author_id: Integer?, ?visible: bool?, ?from_column: Integer?, ?from_column_offset: Integer?, ?from_row: Integer?, ?from_row_offset: Integer?, ?to_column: Integer?, ?to_column_offset: Integer?, ?to_row: Integer?, ?to_row_offset: Integer?) -> void
      def initialize(ref: nil, text: nil, author: nil, author_id: nil, visible: false,
                     from_column: nil, from_column_offset: nil, from_row: nil, from_row_offset: nil,
                     to_column: nil, to_column_offset: nil, to_row: nil, to_row_offset: nil)
        anchor_coords = [from_column, from_column_offset, from_row, from_row_offset, to_column, to_column_offset, to_row, to_row_offset]
        unless anchor_coords.all?(&:nil?)
          required = { from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row }
          required.each { |k, v| self.class.check_integer!(k, v, " when positioning a comment") }
          from_column_offset = 0 if from_column_offset.nil?
          from_row_offset = 0 if from_row_offset.nil?
          to_column_offset = 0 if to_column_offset.nil?
          to_row_offset = 0 if to_row_offset.nil?
          {
            from_column_offset: from_column_offset,
            from_row_offset: from_row_offset,
            to_column_offset: to_column_offset,
            to_row_offset: to_row_offset
          }.each { |k, v| self.class.check_integer!(k, v) }
        end

        @ref = ref
        @text = text
        @author = author
        @author_id = author_id
        @visible = visible
        @from_column = from_column
        @from_column_offset = from_column_offset
        @from_row = from_row
        @from_row_offset = from_row_offset
        @to_column = to_column
        @to_column_offset = to_column_offset
        @to_row = to_row
        @to_row_offset = to_row_offset
        freeze
      end

      # Raises ArgumentError unless the anchor coordinate +value+ is an Integer.
      #
      # @api private
      #: (Symbol name, untyped value, ?String? context) -> void
      def self.check_integer!(name, value, context = nil)
        case value
        when Integer then nil
        else raise ArgumentError, "comment #{name} must be an Integer#{context}, got #{value.inspect}"
        end
      end

      # Returns the 8-integer VML `<x:Anchor>` array when positioned, or nil.
      #
      # @api private
      #: () -> Array[Integer]?
      def vml_anchor
        # The constructor sets either all eight coordinates or none.
        anchor = [@from_column, @from_column_offset, @from_row, @from_row_offset,
                  @to_column, @to_column_offset, @to_row, @to_row_offset].compact
        anchor unless anchor.empty?
      end

      # Returns whether the comment is visible by default.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def visible?
        @visible ? true : false
      end

      # The anchor of a comment box without an explicit anchor: next to the cell at the
      # 0-based +column+ and +row+, two columns wide and four rows high. Next to the last cells of
      # a sheet it starts so much earlier that it ends in the sheet, as Excel opens no other file.
      #
      # @param column [Integer]
      # @param row [Integer]
      # @return [Array<Integer>]
      # @api private
      #: (Integer column, Integer row) -> Array[Integer]
      def self.default_anchor(column, row)
        from_column = [column + 1, MAX_COLUMN - 3].min
        from_row = [row, MAX_ROW - 5].min
        [from_column, 15, from_row, 10, from_column + 2, 15, from_row + 4, 4]
      end

      # Returns whether the comment has no text.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty?
        text.nil? || text.empty?
      end

      # Returns the comment text as a string.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        text.to_s
      end
    end

    # Threaded comment (<threadedComment>).
    # @api public
    class ThreadedComment
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { created: :created_at }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :id, :ref, :text, :author, :author_id, :created_at, :parent_id, :resolved, :provider_id

      # Unique threaded comment identifier GUID.
      attr_reader :id #: String?
      # Target cell coordinate reference (e.g. "A1").
      attr_reader :ref #: String?
      # Comment text content.
      attr_reader :text #: String?
      # Author display name.
      attr_reader :author #: String?
      # Person identifier GUID referencing `<personList>`.
      attr_reader :author_id #: String?
      # Parent threaded comment identifier for replies.
      attr_reader :parent_id #: String?
      # Provider identifier string.
      attr_reader :provider_id #: String?

      # +created:+ is taken in the place of +created_at:+.
      #: (?id: String?, ?ref: String?, ?text: String?, ?author: String?, ?author_id: String?, ?created_at: untyped, ?parent_id: String?, ?resolved: bool?, ?provider_id: String?) -> void
      def initialize(
        id: nil, ref: nil, text: nil, author: nil,
        author_id: nil, created_at: nil,
        parent_id: nil, resolved: nil, provider_id: nil
      )
        @id = id
        @ref = ref
        @text = text
        @author = author
        @author_id = author_id
        @created_at = created_at
        @parent_id = parent_id
        @resolved = resolved
        @provider_id = provider_id
        freeze
      end

      # Returns the time the comment was created (`dT`), in UTC.
      #
      # The comment holds the timestamp as the file has it, which is a String for a comment that was
      # read. A timestamp without a time zone, as Excel writes it, is read as UTC, and one with only
      # a date as the start of that day.
      #
      # @return [Time, nil] nil for a comment without a timestamp, and for a timestamp that is
      #   neither a Time nor an ISO 8601 String.
      # @api public
      #: () -> Time?
      def created
        time = case (held = @created_at)
               when Time then held.getutc
               when /\A\d{4}-\d{2}-\d{2}\z/ then Time.iso8601("#{held}T00:00:00Z")
               when /T[\d:.]+\z/ then Time.iso8601("#{held}Z")
               when String then Time.iso8601(held).utc
               end
        time.freeze
      rescue ArgumentError
        nil
      end

      # Returns the timestamp of the comment as it is held: a String for a comment that was read.
      #
      # @return [Object, nil]
      # @deprecated Removed in 0.4.0. Use {#created}, which returns a Time.
      # @api public
      #: () -> untyped
      def created_at
        Deprecation.warn("Elements::ThreadedComment#created_at is deprecated and will be removed in 0.4.0; use created, which returns a Time.")
        @created_at
      end

      # Returns the attributes a pattern asks for. +created+ is the Time that {#created} returns.
      #
      # @param keys [Array<Symbol>, nil] The keys of the pattern, or nil for every attribute.
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        asked = super
        asked.key?(:created) ? asked.merge(created: created).freeze : asked
      end

      # Returns whether the threaded comment is resolved.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def resolved?
        @resolved ? true : false
      end

      # Returns the threaded comment text as a string.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        text.to_s
      end
    end

    # Data validation rule (<dataValidation>).
    # @api public
    class DataValidation
      include MetadataRecord

      value_attributes(
        :sqref, :type, :error_style, :operator, :allow_blank, :show_input_message,
        :show_error_message, :prompt_title, :prompt, :error_title, :error,
        :formula1, :formula2, :ime_mode, :hide_drop_down
      )

      FORMULA_ATTRIBUTES = %i[formula1 formula2].freeze
      private_constant :FORMULA_ATTRIBUTES
      singleton_class.prepend(FormulaValues)
      include FormulaValues::With

      # Target cell or range sequence reference.
      attr_reader :sqref #: String?
      # Validation type (:list, :whole, :decimal, :date, :time, :text_length, :custom, :none).
      attr_reader :type #: (String | Symbol)?
      # Error alert icon style (:stop, :warning, :information).
      attr_reader :error_style #: (String | Symbol)?
      # Comparison operator (:between, :not_between, :equal, etc.).
      attr_reader :operator #: (String | Symbol)?
      # Input prompt dialog title.
      attr_reader :prompt_title #: String?
      # Input prompt dialog body text.
      attr_reader :prompt #: String?
      # Error alert dialog title.
      attr_reader :error_title #: String?
      # Error alert dialog message body.
      attr_reader :error #: String?
      # First validation formula or list expression.
      attr_reader :formula1 #: String?
      # Second validation formula expression (for `between` / `not_between`).
      attr_reader :formula2 #: String?
      # IME composition mode (:no_control, :off, :on, :disabled, :hiragana, etc.).
      attr_reader :ime_mode #: (String | Symbol)?

      #: (?sqref: String?, ?type: (String | Symbol)?, ?error_style: (String | Symbol)?, ?operator: (String | Symbol)?, ?allow_blank: bool?, ?show_input_message: bool?, ?show_error_message: bool?, ?prompt_title: String?, ?prompt: String?, ?error_title: String?, ?error: String?, ?formula1: String?, ?formula2: String?, ?ime_mode: (String | Symbol)?, ?hide_drop_down: bool?) -> void
      def initialize(sqref: nil, type: nil, error_style: nil, operator: nil, allow_blank: nil, show_input_message: nil, show_error_message: nil, prompt_title: nil, prompt: nil, error_title: nil, error: nil, formula1: nil, formula2: nil, ime_mode: nil, hide_drop_down: nil)
        @sqref = sqref
        @type = Enums.from_xml(:data_validation_type, type)
        @error_style = Enums.from_xml(:data_validation_error_style, error_style)
        @operator = Enums.from_xml(:data_validation_operator, operator)
        @allow_blank = allow_blank
        @show_input_message = show_input_message
        @show_error_message = show_error_message
        @prompt_title = prompt_title
        @prompt = prompt
        @error_title = error_title
        @error = error
        @formula1 = formula1
        @formula2 = formula2
        @ime_mode = Enums.from_xml(:data_validation_ime_mode, ime_mode)
        @hide_drop_down = hide_drop_down
        freeze
      end

      # Returns whether blank cells are allowed in validation.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_blank?
        @allow_blank ? true : false
      end

      # Returns whether the input message prompt is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_input_message?
        @show_input_message ? true : false
      end

      # Returns whether the error alert message is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_error_message?
        @show_error_message ? true : false
      end

      # Returns whether in-cell list dropdown arrows are suppressed (`showDropDown="1"` in OOXML).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hide_drop_down?
        @hide_drop_down ? true : false
      end
    end

    # Conditional format definition (<conditionalFormatting> and <cfRule>).
    # @api public
    class ConditionalFormat
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { standard_deviation: :std_dev, differential_format_id: :dxf_id }.freeze
      private_constant :RENAMED_ATTRIBUTES

      OPTIONS_OF = :conditional_format
      private_constant :OPTIONS_OF
      singleton_class.prepend(OptionKeywords)
      include OptionKeywords::With

      REMOVED_KEYWORDS = {
        rules: "conditional formats are flat; pass rule attributes directly",
        format_id: "use :differential_format_id",
        formula: "use :formulas"
      }.freeze

      value_attributes(
        :sqref, :type, :dxf_id, :priority, :operator, :formulas, :text, :time_period,
        :rank, :std_dev, :above_average, :equal_average, :bottom, :percent,
        :stop_if_true, :color_scale, :data_bar, :icon_set, :pivot,
        :options,
        open_keywords: true
      )

      FORMULA_ATTRIBUTES = %i[formulas].freeze
      private_constant :FORMULA_ATTRIBUTES

      # Target cell or range sequence reference.
      attr_reader :sqref #: String?
      # Rule type.
      attr_reader :type #: (Symbol | String)?
      # Rule evaluation priority.
      attr_reader :priority #: Integer?
      # Comparison operator.
      attr_reader :operator #: (Symbol | String)?
      # Rule formula expressions.
      attr_reader :formulas #: Array[String]?
      # Target text substring.
      attr_reader :text #: String?
      # Date time period.
      attr_reader :time_period #: (Symbol | String)?
      # Top/bottom N rank value.
      attr_reader :rank #: Integer?
      # Color scale definition hash. Its thresholds are under +cfvo+, each with +type+, +val+, and +gte+.
      attr_reader :color_scale #: Hash[Symbol, untyped]?
      # Data bar definition hash. Its thresholds are held as those of a color scale.
      attr_reader :data_bar #: Hash[Symbol, untyped]?
      # Icon set definition hash. Its thresholds are held as those of a color scale.
      attr_reader :icon_set #: Hash[Symbol, untyped]?

      # Returns the Hash of the formatting options that are not attributes, or nil.
      #
      # @return [Hash{Symbol => Object}, nil]
      # @deprecated Removed in 0.4.0. Read an option from {#to_h}, which holds each one under its own key.
      # @api public
      #: () -> Hash[Symbol, untyped]?
      def options
        Deprecation.warn("Elements::ConditionalFormat#options is deprecated and will be removed in 0.4.0; read an option from to_h, which holds each one under its own key.") unless Deprecation.called_from_library?
        @options
      end

      # Normalizes the options of a color scale, data bar, or icon set into a frozen copy.
      #
      # @api private
      #: (untyped options) -> untyped
      def self.normalize_rule_options(options)
        case options
        when Hash
          options = DslHelpers.rename_keywords(options, DslHelpers::VISUAL_RULE_KEYWORDS, "a conditional format", warn: false)
          options.to_h { |key, value| [key, normalize_rule_option(key, value)] }.freeze
        else options
        end
      end

      # Normalizes one option of a rule: the thresholds, colors, and the icon set name.
      #
      # @api private
      #: (untyped key, untyped value) -> untyped
      def self.normalize_rule_option(key, value)
        case key
        when :cfvo then normalize_cfvo_list(value)
        when :colors then normalize_colors(value)
        when :color then Color.normalize(value)
        when :icon_set then Enums.from_xml(:cf_icon_set, value)
        else value
        end
      end

      # @api private
      #: (untyped colors) -> untyped
      def self.normalize_colors(colors)
        case colors
        when Array then colors.map { |color| Color.normalize(color) }.freeze
        else colors
        end
      end

      # Normalizes an array of the Hashes of thresholds (cfvo) by converting +type+ through {Enums} and +val+ to String.
      #
      # @api private
      #: (untyped cfvos) -> untyped
      def self.normalize_cfvo_list(cfvos)
        case cfvos
        when Array then cfvos.map { |cfvo| normalize_cfvo(cfvo) }.freeze
        else cfvos
        end
      end

      # @api private
      #: (untyped cfvo) -> untyped
      def self.normalize_cfvo(cfvo)
        case cfvo
        when Hash
          DslHelpers.rename_keywords(cfvo, DslHelpers::THRESHOLD_KEYWORDS, "a threshold", warn: false).to_h do |key, value|
            case key
            when :type then [key, Enums.from_xml(:cfvo_type, value)]
            when :val then [key, value&.to_s]
            else [key, value]
            end
          end.freeze
        else
          cfvo
        end
      end

      # The Hashes of +color_scale:+, +data_bar:+, and +icon_set:+ also take +cfvo:+ as +thresholds:+, and
      # its +val:+ and +gte:+ as +value:+ and +greater_than_or_equal:+, the names that version 0.4.0 gives them.
      # +std_dev:+ is also taken as +standard_deviation:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      # +dxf_id:+ is also taken as +differential_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?sqref: String?, ?type: (Symbol | String)?, ?dxf_id: Integer?, ?priority: Integer?, ?operator: (Symbol | String)?, ?formulas: (Array[untyped] | String | Numeric)?, ?text: String?, ?time_period: (Symbol | String)?, ?rank: Integer?, ?std_dev: Integer?, ?above_average: bool?, ?equal_average: bool?, ?bottom: bool?, ?percent: bool?, ?stop_if_true: bool?, ?color_scale: Hash[Symbol, untyped]?, ?data_bar: Hash[Symbol, untyped]?, ?icon_set: Hash[Symbol, untyped]?, ?pivot: bool?, ?options: Hash[Symbol, untyped]?, **untyped) -> void
      def initialize(sqref: nil, type: nil, dxf_id: nil, priority: nil, operator: nil, formulas: nil, text: nil, time_period: nil, rank: nil, std_dev: nil, above_average: nil, equal_average: nil, bottom: nil, percent: nil, stop_if_true: nil, color_scale: nil, data_bar: nil, icon_set: nil, pivot: nil, options: nil, **extra)
        opts = (options || {}).merge(extra)
        @sqref = sqref
        @type = Enums.from_xml(:cf_type, type)
        @dxf_id = dxf_id
        @priority = priority
        @operator = Enums.from_xml(:cf_operator, operator)
        @formulas = (Array(formulas).map(&:to_s).freeze unless formulas.nil?)
        @text = text
        @time_period = Enums.from_xml(:cf_time_period, time_period)
        @rank = rank
        @std_dev = std_dev
        @above_average = above_average
        @equal_average = equal_average
        @bottom = bottom
        @percent = percent
        @stop_if_true = stop_if_true
        @color_scale = self.class.normalize_rule_options(color_scale)
        @data_bar = self.class.normalize_rule_options(data_bar)
        @icon_set = self.class.normalize_rule_options(icon_set)
        @pivot = pivot
        @options = (opts unless opts.empty?)
        freeze
      end

      # Returns the index of the differential format of the rule (`dxfId`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def differential_format_id
        @dxf_id
      end

      # Returns the index of the differential format of the rule (`dxfId`), or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#differential_format_id}.
      # @api public
      #: () -> Integer?
      def dxf_id
        Deprecation.warn("Elements::ConditionalFormat#dxf_id is deprecated and will be removed in 0.4.0; use differential_format_id.")
        @dxf_id
      end

      # Returns the number of standard deviations from the mean that an :above_average rule takes (`stdDev`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def standard_deviation
        @std_dev
      end

      # Returns the number of standard deviations from the mean that an :above_average rule takes (`stdDev`), or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#standard_deviation}.
      # @api public
      #: () -> Integer?
      def std_dev
        Deprecation.warn("Elements::ConditionalFormat#std_dev is deprecated and will be removed in 0.4.0; use standard_deviation.")
        @std_dev
      end

      # Returns whether rule matches above average values (ECMA-376 default: true for :above_average rules).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def above_average?
        return @above_average ? true : false unless @type == :above_average

        @above_average.nil? || @above_average ? true : false
      end

      # Returns whether rule matches equal average values.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def equal_average?
        @equal_average ? true : false
      end

      # Returns whether rule matches bottom values.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def bottom?
        @bottom ? true : false
      end

      # Returns whether rank is evaluated as a percentage.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def percent?
        @percent ? true : false
      end

      # Returns whether formatting evaluation stops if rule is true.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def stop_if_true?
        @stop_if_true ? true : false
      end

      # Returns whether conditional format applies to pivot table.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def pivot?
        @pivot ? true : false
      end
    end

    # Column definition in an OpenXML table (<tableColumn>).
    # @api public
    class TableColumn
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { data_differential_format_id: :data_dxf_id, header_row_differential_format_id: :header_row_dxf_id, totals_row_differential_format_id: :totals_row_dxf_id }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes(
        :id, :name, :totals_row_function, :totals_row_label, :totals_row_formula, :data_dxf_id, :calculated_column_formula, :data_cell_style,
        :unique_name, :header_row_dxf_id, :totals_row_dxf_id, :header_row_cell_style, :totals_row_cell_style
      )

      FORMULA_ATTRIBUTES = %i[totals_row_formula calculated_column_formula].freeze
      private_constant :FORMULA_ATTRIBUTES
      singleton_class.prepend(FormulaValues)
      include FormulaValues::With

      # Unique column identifier within the table.
      attr_reader :id #: Integer?
      # Column header name.
      attr_reader :name #: String?
      # Totals row aggregation function (:sum, :average, :count, :custom, etc.).
      attr_reader :totals_row_function #: (Symbol | String)?
      # Literal text label displayed in the totals row.
      attr_reader :totals_row_label #: String?
      # Custom formula used when `totals_row_function` is :custom.
      attr_reader :totals_row_formula #: String?
      # Formula expression shared across the column body cells.
      attr_reader :calculated_column_formula #: String?
      # Named cell style applied to column data cells.
      attr_reader :data_cell_style #: String?
      # Name that identifies the column in a table that is mapped to XML or filled by a query.
      attr_reader :unique_name #: String?
      # Named cell style applied to the header cell of the column.
      attr_reader :header_row_cell_style #: String?
      # Named cell style applied to the totals cell of the column.
      attr_reader :totals_row_cell_style #: String?

      # +data_dxf_id:+ is also taken as +data_differential_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      # +header_row_dxf_id:+ is also taken as +header_row_differential_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      # +totals_row_dxf_id:+ is also taken as +totals_row_differential_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?id: Integer?, ?name: String?, ?totals_row_function: (Symbol | String)?, ?totals_row_label: String?, ?totals_row_formula: String?, ?data_dxf_id: Integer?, ?calculated_column_formula: String?, ?data_cell_style: String?, ?unique_name: String?, ?header_row_dxf_id: Integer?, ?totals_row_dxf_id: Integer?, ?header_row_cell_style: String?, ?totals_row_cell_style: String?) -> void
      def initialize(id: nil, name: nil, totals_row_function: nil, totals_row_label: nil, totals_row_formula: nil, data_dxf_id: nil, calculated_column_formula: nil, data_cell_style: nil,
                     unique_name: nil, header_row_dxf_id: nil, totals_row_dxf_id: nil, header_row_cell_style: nil, totals_row_cell_style: nil)
        @id = id
        @name = name
        @totals_row_function = Enums.from_xml(:totals_row_function, totals_row_function)
        @totals_row_label = totals_row_label
        @totals_row_formula = totals_row_formula
        @data_dxf_id = data_dxf_id
        @calculated_column_formula = calculated_column_formula
        @data_cell_style = data_cell_style
        @unique_name = unique_name
        @header_row_dxf_id = header_row_dxf_id
        @totals_row_dxf_id = totals_row_dxf_id
        @header_row_cell_style = header_row_cell_style
        @totals_row_cell_style = totals_row_cell_style
        freeze
      end

      # Returns the index of the differential format of the totals cell of the column, or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def totals_row_differential_format_id
        @totals_row_dxf_id
      end

      # Returns the index of the differential format of the totals cell of the column, or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#totals_row_differential_format_id}.
      # @api public
      #: () -> Integer?
      def totals_row_dxf_id
        Deprecation.warn("Elements::TableColumn#totals_row_dxf_id is deprecated and will be removed in 0.4.0; use totals_row_differential_format_id.")
        @totals_row_dxf_id
      end

      # Returns the index of the differential format of the header cell of the column, or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def header_row_differential_format_id
        @header_row_dxf_id
      end

      # Returns the index of the differential format of the header cell of the column, or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#header_row_differential_format_id}.
      # @api public
      #: () -> Integer?
      def header_row_dxf_id
        Deprecation.warn("Elements::TableColumn#header_row_dxf_id is deprecated and will be removed in 0.4.0; use header_row_differential_format_id.")
        @header_row_dxf_id
      end

      # Returns the index of the differential format of the data cells of the column, or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def data_differential_format_id
        @data_dxf_id
      end

      # Returns the index of the differential format of the data cells of the column, or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#data_differential_format_id}.
      # @api public
      #: () -> Integer?
      def data_dxf_id
        Deprecation.warn("Elements::TableColumn#data_dxf_id is deprecated and will be removed in 0.4.0; use data_differential_format_id.")
        @data_dxf_id
      end
    end

    # Table style information (<tableStyleInfo>).
    # @api public
    class TableStyleInfo
      include MetadataRecord

      value_attributes :name, :show_first_column, :show_last_column, :show_row_stripes, :show_column_stripes

      # Built-in or custom table style name (e.g. "TableStyleMedium2").
      attr_reader :name #: String?

      #: (?name: String?, ?show_first_column: bool?, ?show_last_column: bool?, ?show_row_stripes: bool?, ?show_column_stripes: bool?) -> void
      def initialize(name: nil, show_first_column: nil, show_last_column: nil, show_row_stripes: nil, show_column_stripes: nil)
        @name = name
        @show_first_column = show_first_column
        @show_last_column = show_last_column
        @show_row_stripes = show_row_stripes
        @show_column_stripes = show_column_stripes
        freeze
      end

      # Returns whether first column is formatted distinctly.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_first_column?
        @show_first_column ? true : false
      end

      # Returns whether last column is formatted distinctly.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_last_column?
        @show_last_column ? true : false
      end

      # Returns whether row stripes are shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_row_stripes?
        @show_row_stripes ? true : false
      end

      # Returns whether column stripes are shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_column_stripes?
        @show_column_stripes ? true : false
      end
    end

    # OpenXML Table (<table id=... ref=...>).
    # @api public
    class Table
      include MetadataRecord

      value_attributes :id, :name, :display_name, :ref, :totals_row_count, :header_row_count, :columns, :style_info, :auto_filter, :totals_row_shown,
                       :filter_columns, :sort_state, :comment, :header_row_differential_format_id, :data_differential_format_id, :totals_row_differential_format_id,
                       :header_row_border_differential_format_id, :table_border_differential_format_id, :totals_row_border_differential_format_id,
                       :header_row_cell_style, :data_cell_style, :totals_row_cell_style,
                       extra_keywords: %i[header_row_shown], open_keywords: true

      singleton_class.prepend(UnknownKeywords)
      include UnknownKeywords::With

      # Takes the columns as {WorksheetBuilder#table} does, and lets the display name and the range of
      # the filter, which Excel compares with the table, follow a new name and a new range.
      #: (**untyped changes) -> self
      def with(**changes)
        DslHelpers.warn_unwritten_keyword(:id, nil, "Elements::Table#with") if changes[:id] && changes[:id] != id && !Deprecation.called_from_library?
        super(**DslHelpers.held_table_changes(changes, self))
      end

      # Unique numeric table identifier.
      attr_reader :id #: Integer?
      # Internal table name.
      attr_reader :name #: String?
      # User-facing display name used in structured references.
      attr_reader :display_name #: String?
      # Range reference covered by the table (e.g. "A1:D10").
      attr_reader :ref #: String?
      # Number of totals rows at the bottom of the table.
      attr_reader :totals_row_count #: Integer?
      # Number of header rows at the top of the table.
      attr_reader :header_row_count #: Integer?
      # Column definitions within the table.
      attr_reader :columns #: Array[Elements::TableColumn]
      # Table style configuration, or nil.
      attr_reader :style_info #: Elements::TableStyleInfo?
      # AutoFilter settings scoped to the table, or nil.
      attr_reader :auto_filter #: (Hash[Symbol, untyped] | bool)?
      # Criteria of the filter by the 0-based index of their column in the table, as {Worksheet#filter_columns} holds them, or nil.
      attr_reader :filter_columns #: Hash[Integer, Elements::FilterColumn]?
      # How the rows of the table are sorted, or nil.
      attr_reader :sort_state #: Elements::SortState?
      # Comment of the table in the Name Manager of Excel.
      attr_reader :comment #: String?
      # Index of the differential format of the header row.
      attr_reader :header_row_differential_format_id #: Integer?
      # Index of the differential format of the data rows.
      attr_reader :data_differential_format_id #: Integer?
      # Index of the differential format of the totals row.
      attr_reader :totals_row_differential_format_id #: Integer?
      # Index of the differential format that holds the borders of the header row.
      attr_reader :header_row_border_differential_format_id #: Integer?
      # Index of the differential format that holds the borders around the table.
      attr_reader :table_border_differential_format_id #: Integer?
      # Index of the differential format that holds the borders of the totals row.
      attr_reader :totals_row_border_differential_format_id #: Integer?
      # Named cell style of the header row.
      attr_reader :header_row_cell_style #: String?
      # Named cell style of the data rows.
      attr_reader :data_cell_style #: String?
      # Named cell style of the totals row.
      attr_reader :totals_row_cell_style #: String?

      #: (?id: Integer?, ?name: String?, ?display_name: String?, ?ref: String?, ?totals_row_count: Integer?, ?header_row_count: Integer?, ?columns: Array[Elements::TableColumn | Hash[Symbol, untyped] | String | Symbol]?, ?style_info: (Elements::TableStyleInfo | Hash[Symbol, untyped] | bool)?, ?auto_filter: (Hash[Symbol, untyped] | bool)?, ?totals_row_shown: bool?, ?header_row_shown: bool?, ?filter_columns: Hash[Integer, Elements::FilterColumn | Hash[Symbol, untyped] | Array[untyped]]?, ?sort_state: (Elements::SortState | Hash[Symbol, untyped])?, ?comment: String?, ?header_row_differential_format_id: Integer?, ?data_differential_format_id: Integer?, ?totals_row_differential_format_id: Integer?, ?header_row_border_differential_format_id: Integer?, ?table_border_differential_format_id: Integer?, ?totals_row_border_differential_format_id: Integer?, ?header_row_cell_style: String?, ?data_cell_style: String?, ?totals_row_cell_style: String?, **untyped) -> void
      def initialize(id: nil, name: nil, display_name: nil, ref: nil, totals_row_count: nil, header_row_count: nil, columns: nil, style_info: nil, auto_filter: nil, totals_row_shown: nil, header_row_shown: nil,
                     filter_columns: nil, sort_state: nil, comment: nil, header_row_differential_format_id: nil, data_differential_format_id: nil, totals_row_differential_format_id: nil,
                     header_row_border_differential_format_id: nil, table_border_differential_format_id: nil, totals_row_border_differential_format_id: nil,
                     header_row_cell_style: nil, data_cell_style: nil, totals_row_cell_style: nil, **)
        @id = id
        @name = name
        @display_name = display_name
        @ref = ref
        @totals_row_count = row_count(totals_row_count, totals_row_shown)
        @header_row_count = row_count(header_row_count, header_row_shown)
        @columns = (columns || []).each_with_index.map do |column, index|
          case column
          when TableColumn then column
          when String, Symbol then TableColumn.new(name: column.to_s, id: index + 1)
          else TableColumn.new(**column)
          end
        end
        @style_info = case style_info
                      when Hash then TableStyleInfo.new(**style_info)
                      else style_info
                      end
        @auto_filter = auto_filter
        @totals_row_shown = totals_row_shown
        @filter_columns = case filter_columns
                          when Hash then (FilterColumn.by_index(filter_columns).freeze unless filter_columns.empty?)
                          else filter_columns
                          end
        @sort_state = case sort_state
                      when Hash then SortState.new(**sort_state)
                      else sort_state
                      end
        @comment = comment
        @header_row_differential_format_id = header_row_differential_format_id
        @data_differential_format_id = data_differential_format_id
        @totals_row_differential_format_id = totals_row_differential_format_id
        @header_row_border_differential_format_id = header_row_border_differential_format_id
        @table_border_differential_format_id = table_border_differential_format_id
        @totals_row_border_differential_format_id = totals_row_border_differential_format_id
        @header_row_cell_style = header_row_cell_style
        @data_cell_style = data_cell_style
        @totals_row_cell_style = totals_row_cell_style
        freeze
      end

      # Builds the style_info of a table hash whose style is given as :style: a style name with
      # the show_* flags at the root of the hash, or a Hash or TableStyleInfo as the reader returns.
      #
      # @param table [Hash{Symbol => Object}]
      # @return [Hash, Elements::TableStyleInfo, nil]
      # @api private
      #: (Hash[Symbol, untyped] table) -> (Hash[Symbol, untyped] | Elements::TableStyleInfo)?
      def self.style_info_from(table)
        style = table[:style]
        case style
        when nil, Hash, TableStyleInfo then style
        else { name: style.to_s, **table.slice(:show_first_column, :show_last_column, :show_row_stripes, :show_column_stripes) }
        end
      end

      # The number of header or totals rows: +count+, or 1 or 0 from the flag that shows the row.
      #: (Integer? count, bool? shown) -> Integer?
      def row_count(count, shown)
        return count unless count.nil?

        case shown
        when nil then nil
        when false then 0
        else 1
        end
      end
      private :row_count

      # Returns whether the table totals row is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def totals_row_shown?
        return @totals_row_shown ? true : false unless @totals_row_shown.nil?

        totals_row_count.to_i.positive?
      end

      # Returns whether the table header row is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def header_row_shown?
        header_row_count.nil? || header_row_count.to_i.positive?
      end

      # Returns the table style name.
      # @return [String, nil]
      # @deprecated Removed in 0.4.0. Use +style_info&.name+.
      # @api public
      #: () -> String?
      def style_name
        Deprecation.warn("Elements::Table#style_name is deprecated and will be removed in 0.4.0; use style_info&.name.")
        style_info&.name
      end

      # Returns whether first column is formatted distinctly.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use +style_info&.show_first_column?+.
      # @api public
      #: () -> bool
      def show_first_column?
        Deprecation.warn("Elements::Table#show_first_column? is deprecated and will be removed in 0.4.0; use style_info&.show_first_column?.")
        style_info ? style_info.show_first_column? : false
      end

      # Returns whether last column is formatted distinctly.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use +style_info&.show_last_column?+.
      # @api public
      #: () -> bool
      def show_last_column?
        Deprecation.warn("Elements::Table#show_last_column? is deprecated and will be removed in 0.4.0; use style_info&.show_last_column?.")
        style_info ? style_info.show_last_column? : false
      end

      # Returns whether row stripes are shown.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use +style_info&.show_row_stripes?+.
      # @api public
      #: () -> bool
      def show_row_stripes?
        Deprecation.warn("Elements::Table#show_row_stripes? is deprecated and will be removed in 0.4.0; use style_info&.show_row_stripes?.")
        style_info ? style_info.show_row_stripes? : false
      end

      # Returns whether column stripes are shown.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use +style_info&.show_column_stripes?+.
      # @api public
      #: () -> bool
      def show_column_stripes?
        Deprecation.warn("Elements::Table#show_column_stripes? is deprecated and will be removed in 0.4.0; use style_info&.show_column_stripes?.")
        style_info ? style_info.show_column_stripes? : false
      end
    end

    # Single sparkline definition (<x14:sparkline>).
    # @api public
    class Sparkline
      include MetadataRecord

      value_attributes :sqref, :formula

      FORMULA_ATTRIBUTES = %i[formula].freeze
      private_constant :FORMULA_ATTRIBUTES
      singleton_class.prepend(FormulaValues)
      include FormulaValues::With

      # Target cell reference displaying the sparkline.
      attr_reader :sqref #: String?
      # Data source formula range reference.
      attr_reader :formula #: String?

      #: (?sqref: String?, ?formula: String?) -> void
      def initialize(sqref: nil, formula: nil)
        @sqref = sqref
        @formula = formula
        freeze
      end
    end

    # Sparkline group (<x14:sparklineGroup>).
    # @api public
    class SparklineGroup
      include MetadataRecord

      value_attributes(
        :type, :color_series, :color_negative, :color_axis, :color_markers,
        :color_first, :color_last, :color_high, :color_low, :sparklines,
        :display_empty_cells_as, :markers, :high, :low, :first, :last, :negative,
        :manual_max, :manual_min, :line_weight,
        :min_axis_type, :max_axis_type, :display_x_axis, :display_hidden, :right_to_left,
        open_keywords: true
      )

      singleton_class.prepend(UnknownKeywords)
      include UnknownKeywords::With

      # Sparkline type (`line`, `column`, or `stacked`).
      attr_reader :type #: (String | Symbol)?
      # Main series color specification.
      attr_reader :color_series #: Elements::Color?
      # Negative point color specification.
      attr_reader :color_negative #: Elements::Color?
      # Horizontal axis color specification.
      attr_reader :color_axis #: Elements::Color?
      # Data marker color specification.
      attr_reader :color_markers #: Elements::Color?
      # First point color specification.
      attr_reader :color_first #: Elements::Color?
      # Last point color specification.
      attr_reader :color_last #: Elements::Color?
      # High point color specification.
      attr_reader :color_high #: Elements::Color?
      # Low point color specification.
      attr_reader :color_low #: Elements::Color?
      # Individual sparklines belonging to this group.
      attr_reader :sparklines #: Array[Elements::Sparkline]
      # How empty cells are plotted (`gap`, `zero`, or `span`).
      attr_reader :display_empty_cells_as #: (String | Symbol)?
      # Explicit vertical axis maximum value.
      attr_reader :manual_max #: (Integer | Float)?
      # Explicit vertical axis minimum value.
      attr_reader :manual_min #: (Integer | Float)?
      # Sparkline stroke weight in points.
      attr_reader :line_weight #: (Integer | Float)?
      # What the vertical axis starts at: the least value of each sparkline (`individual`), of the
      # group (`group`), or `manual_min` (`custom`). nil is `individual`.
      attr_reader :min_axis_type #: (String | Symbol)?
      # What the vertical axis ends at, as `min_axis_type`, with the greatest value and `manual_max`.
      attr_reader :max_axis_type #: (String | Symbol)?

      #: (?type: (String | Symbol)?, ?color_series: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_negative: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_axis: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_markers: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_first: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_last: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_high: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_low: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?sparklines: Array[Elements::Sparkline | Hash[Symbol, untyped]]?, ?display_empty_cells_as: (String | Symbol)?, ?markers: bool?, ?high: bool?, ?low: bool?, ?first: bool?, ?last: bool?, ?negative: bool?, ?manual_max: (Integer | Float)?, ?manual_min: (Integer | Float)?, ?line_weight: (Integer | Float)?, ?min_axis_type: (String | Symbol)?, ?max_axis_type: (String | Symbol)?, ?display_x_axis: bool?, ?display_hidden: bool?, ?right_to_left: bool?, **untyped) -> void
      def initialize(type: nil, color_series: nil, color_negative: nil, color_axis: nil, color_markers: nil, color_first: nil, color_last: nil, color_high: nil, color_low: nil, sparklines: nil, display_empty_cells_as: nil, markers: nil, high: nil, low: nil, first: nil, last: nil, negative: nil, manual_max: nil, manual_min: nil, line_weight: nil, min_axis_type: nil, max_axis_type: nil, display_x_axis: nil, display_hidden: nil, right_to_left: nil, **)
        @type = Enums.from_xml(:sparkline_type, type)
        @color_series = Color.normalize(color_series)
        @color_negative = Color.normalize(color_negative)
        @color_axis = Color.normalize(color_axis)
        @color_markers = Color.normalize(color_markers)
        @color_first = Color.normalize(color_first)
        @color_last = Color.normalize(color_last)
        @color_high = Color.normalize(color_high)
        @color_low = Color.normalize(color_low)
        @sparklines = (sparklines || []).map do |sparkline|
          case sparkline
          when Sparkline then sparkline
          else Sparkline.new(**sparkline)
          end
        end
        @display_empty_cells_as = Enums.from_xml(:display_empty_cells_as, display_empty_cells_as)
        @markers = markers
        @high = high
        @low = low
        @first = first
        @last = last
        @negative = negative
        @manual_max = manual_max
        @manual_min = manual_min
        @line_weight = line_weight
        @min_axis_type = Enums.from_xml(:sparkline_axis_type, min_axis_type)
        @max_axis_type = Enums.from_xml(:sparkline_axis_type, max_axis_type)
        @display_x_axis = display_x_axis
        @display_hidden = display_hidden
        @right_to_left = right_to_left
        freeze
      end

      # Returns whether the horizontal axis is drawn.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def display_x_axis?
        @display_x_axis ? true : false
      end

      # Returns whether the values of hidden rows and columns are drawn.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def display_hidden?
        @display_hidden ? true : false
      end

      # Returns whether the values are drawn from right to left.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def right_to_left?
        @right_to_left ? true : false
      end

      # Returns whether data markers are displayed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def markers?
        @markers ? true : false
      end

      # Returns whether high point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def high?
        @high ? true : false
      end

      # Returns whether low point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def low?
        @low ? true : false
      end

      # Returns whether first point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def first?
        @first ? true : false
      end

      # Returns whether last point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def last?
        @last ? true : false
      end

      # Returns whether negative point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def negative?
        @negative ? true : false
      end
    end

    # Protected range configuration (<protectedRange>).
    # @api public
    class ProtectedRange
      include MetadataRecord

      value_attributes :name, :sqref, :security_descriptor, :legacy_password_hash, :algorithm_name, :hash_value, :salt_value, :spin_count, :security_descriptors

      # Protected range title.
      attr_reader :name #: String?
      # Protected cell or range sequence reference.
      attr_reader :sqref #: String?
      # Windows SDDL security descriptor string.
      attr_reader :security_descriptor #: String?
      # Legacy 16-bit XOR password hash.
      attr_reader :legacy_password_hash #: String?
      # Password hash algorithm name (e.g. "SHA-512").
      attr_reader :algorithm_name #: String?
      # Base64-encoded password hash value.
      attr_reader :hash_value #: String?
      # Base64-encoded password salt value.
      attr_reader :salt_value #: String?
      # Password hash iteration spin count.
      attr_reader :spin_count #: Integer?

      # Returns the security descriptors that a file holds as elements of the range, beside {#security_descriptor}.
      #
      # @return [Array<String>]
      # @api public
      #: () -> Array[String]
      def security_descriptors
        @security_descriptors || EMPTY_ARRAY
      end

      #: (?name: String?, ?sqref: String?, ?security_descriptor: String?, ?legacy_password_hash: String?, ?algorithm_name: String?, ?hash_value: String?, ?salt_value: String?, ?spin_count: Integer?, ?security_descriptors: Array[String]?) -> void
      def initialize(name: nil, sqref: nil, security_descriptor: nil, legacy_password_hash: nil, algorithm_name: nil, hash_value: nil, salt_value: nil, spin_count: nil, security_descriptors: nil)
        MetadataRecord.check_password_hash!(:legacy_password_hash, legacy_password_hash)

        @name = name
        @sqref = sqref
        @security_descriptor = security_descriptor
        @legacy_password_hash = legacy_password_hash
        @algorithm_name = algorithm_name
        @hash_value = hash_value
        @salt_value = salt_value
        @spin_count = spin_count
        @security_descriptors = security_descriptors.is_a?(Array) ? security_descriptors.map { |text| -text.to_s }.freeze : security_descriptors
        freeze
      end
    end

    # Ignored error rule (<ignoredError>).
    # @api public
    class IgnoredError
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { evaluation_error: :eval_error }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes(
        :sqref, :eval_error, :two_digit_text_year, :number_stored_as_text,
        :formula, :formula_range, :unlocked_formula, :empty_cell_reference,
        :list_data_validation, :calculated_column
      )

      # Cell or range sequence reference where error checks are suppressed.
      attr_reader :sqref #: String?

      # +eval_error:+ is also taken as +evaluation_error:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?sqref: String?, ?eval_error: bool?, ?two_digit_text_year: bool?, ?number_stored_as_text: bool?, ?formula: bool?, ?formula_range: bool?, ?unlocked_formula: bool?, ?empty_cell_reference: bool?, ?list_data_validation: bool?, ?calculated_column: bool?) -> void
      def initialize(sqref: nil, eval_error: nil, two_digit_text_year: nil, number_stored_as_text: nil, formula: nil, formula_range: nil, unlocked_formula: nil, empty_cell_reference: nil, list_data_validation: nil, calculated_column: nil)
        @sqref = sqref
        @eval_error = eval_error
        @two_digit_text_year = two_digit_text_year
        @number_stored_as_text = number_stored_as_text
        @formula = formula
        @formula_range = formula_range
        @unlocked_formula = unlocked_formula
        @empty_cell_reference = empty_cell_reference
        @list_data_validation = list_data_validation
        @calculated_column = calculated_column
        freeze
      end

      # Returns whether evaluation error check is ignored.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def evaluation_error?
        @eval_error ? true : false
      end

      # Returns whether evaluation error check is ignored.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#evaluation_error?}.
      # @api public
      #: () -> bool
      def eval_error?
        Deprecation.warn("Elements::IgnoredError#eval_error? is deprecated and will be removed in 0.4.0; use evaluation_error?.")
        evaluation_error?
      end

      # Returns whether two-digit text year check is ignored.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def two_digit_text_year?
        @two_digit_text_year ? true : false
      end

      # Returns whether number stored as text check is ignored.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def number_stored_as_text?
        @number_stored_as_text ? true : false
      end

      # Returns whether formula syntax check is ignored.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def formula?
        @formula ? true : false
      end

      # Returns whether formula range check is ignored.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def formula_range?
        @formula_range ? true : false
      end

      # Returns whether unlocked formula check is ignored.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def unlocked_formula?
        @unlocked_formula ? true : false
      end

      # Returns whether empty cell reference check is ignored.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty_cell_reference?
        @empty_cell_reference ? true : false
      end

      # Returns whether list data validation error check is ignored.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def list_data_validation?
        @list_data_validation ? true : false
      end

      # Returns whether calculated column error check is ignored.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def calculated_column?
        @calculated_column ? true : false
      end
    end

    # Manual layout of a part of a chart (<c:manualLayout> in <c:layout>): where the part is
    # and how large, as fractions of the chart.
    #
    # The width, the height, and how each is read are held as +w+, +h+, +w_mode+, and +h_mode+,
    # the keys of +to_h+; 0.4.0 holds them as +width+, +height+, +width_mode+, and +height_mode+.
    #
    # @example
    #   layout = Elements::ChartLayout.new(x_mode: :edge, y_mode: :edge, x: 0.7, y: 0.1, width: 0.25)
    #   layout.x #=> 0.7
    #   layout.width #=> 0.25
    #
    # @api public
    class ChartLayout
      include MetadataRecord

      # The keywords that 0.4.0 holds in place of the ones a layout holds today, each with the
      # attribute it gives.
      REPLACING_KEYWORDS = Ractor.make_shareable({ width: :w, height: :h, width_mode: :w_mode, height_mode: :h_mode })
      private_constant :REPLACING_KEYWORDS

      value_attributes :target, :x_mode, :y_mode, :w_mode, :h_mode, :x, :y, :w, :h, extra_keywords: REPLACING_KEYWORDS.keys

      # What the layout places (`:inner` or `:outer`), or nil.
      attr_reader :target #: (Symbol | String)?
      # How +x+ is read (`:edge` or `:factor`), or nil.
      attr_reader :x_mode #: (Symbol | String)?
      # How +y+ is read (`:edge` or `:factor`), or nil.
      attr_reader :y_mode #: (Symbol | String)?
      # Horizontal position as a fraction of the chart width, or nil.
      attr_reader :x #: Float?
      # Vertical position as a fraction of the chart height, or nil.
      attr_reader :y #: Float?

      # @param target [Symbol, String, nil] What the layout places; an OOXML name such as "inner" becomes its Symbol.
      # @param x_mode [Symbol, String, nil] How +x+ is read.
      # @param y_mode [Symbol, String, nil] How +y+ is read.
      # @param w_mode [Symbol, String, nil] How the width is read. 0.4.0 takes +width_mode:+ in its place.
      # @param h_mode [Symbol, String, nil] How the height is read. 0.4.0 takes +height_mode:+ in its place.
      # @param x [Numeric, nil] Horizontal position; kept as a Float.
      # @param y [Numeric, nil] Vertical position; kept as a Float.
      # @param w [Numeric, nil] Width; kept as a Float. 0.4.0 takes +width:+ in its place.
      # @param h [Numeric, nil] Height; kept as a Float. 0.4.0 takes +height:+ in its place.
      # @param width [Numeric, nil] Width; kept as a Float.
      # @param height [Numeric, nil] Height; kept as a Float.
      # @param width_mode [Symbol, String, nil] How the width is read.
      # @param height_mode [Symbol, String, nil] How the height is read.
      # @raise [ArgumentError] If +width:+, +height:+, +width_mode:+, or +height_mode:+ is given together with
      #   the keyword it replaces.
      #: (?target: (Symbol | String)?, ?x_mode: (Symbol | String)?, ?y_mode: (Symbol | String)?, ?w_mode: (Symbol | String)?, ?h_mode: (Symbol | String)?, ?x: Numeric?, ?y: Numeric?, ?w: Numeric?, ?h: Numeric?, ?width: Numeric?, ?height: Numeric?, ?width_mode: (Symbol | String)?, ?height_mode: (Symbol | String)?) -> void
      def initialize(target: nil, x_mode: nil, y_mode: nil, w_mode: nil, h_mode: nil, x: nil, y: nil, w: nil, h: nil, # rubocop:disable Naming/MethodParameterName
                     width: nil, height: nil, width_mode: nil, height_mode: nil)
        @target = Enums.from_xml(:chart_layout_target, target)
        @x_mode = Enums.from_xml(:chart_layout_mode, x_mode)
        @y_mode = Enums.from_xml(:chart_layout_mode, y_mode)
        @w_mode = Enums.from_xml(:chart_layout_mode, MetadataRecord.renamed(ChartLayout, :width_mode, width_mode, :w_mode, w_mode))
        @h_mode = Enums.from_xml(:chart_layout_mode, MetadataRecord.renamed(ChartLayout, :height_mode, height_mode, :h_mode, h_mode))
        @x = MetadataRecord.float(x)
        @y = MetadataRecord.float(y)
        @w = MetadataRecord.float(MetadataRecord.renamed(ChartLayout, :width, width, :w, w))
        @h = MetadataRecord.float(MetadataRecord.renamed(ChartLayout, :height, height, :h, h))
        freeze
      end

      # Returns a new layout with the given attributes replaced. +width:+, +height:+,
      # +width_mode:+, and +height_mode:+ replace what the layout holds as +w+, +h+, +w_mode+,
      # and +h_mode+.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [ChartLayout]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        super(**REPLACING_KEYWORDS.slice(*changes.keys).to_h { |_, held| [held, nil] }, **changes)
      end

      # Returns the width as a fraction of the chart width, or nil.
      #
      # @return [Float, nil]
      # @api public
      #: () -> Float?
      def width
        @w
      end

      # Returns the height as a fraction of the chart height, or nil.
      #
      # @return [Float, nil]
      # @api public
      #: () -> Float?
      def height
        @h
      end

      # Returns how the width is read (`:edge` or `:factor`), or nil.
      #
      # @return [Symbol, String, nil]
      # @api public
      #: () -> (Symbol | String)?
      def width_mode
        @w_mode
      end

      # Returns how the height is read (`:edge` or `:factor`), or nil.
      #
      # @return [Symbol, String, nil]
      # @api public
      #: () -> (Symbol | String)?
      def height_mode
        @h_mode
      end

      # Returns the width as a fraction of the chart width, or nil.
      #
      # @return [Float, nil]
      # @deprecated Removed in 0.4.0. Use {#width}.
      # @api public
      #: () -> Float?
      def w
        Deprecation.warn("Elements::ChartLayout#w is deprecated and will be removed in 0.4.0; use width.")
        @w
      end

      # Returns the height as a fraction of the chart height, or nil.
      #
      # @return [Float, nil]
      # @deprecated Removed in 0.4.0. Use {#height}.
      # @api public
      #: () -> Float?
      def h
        Deprecation.warn("Elements::ChartLayout#h is deprecated and will be removed in 0.4.0; use height.")
        @h
      end

      # Returns how the width is read (`:edge` or `:factor`), or nil.
      #
      # @return [Symbol, String, nil]
      # @deprecated Removed in 0.4.0. Use {#width_mode}.
      # @api public
      #: () -> (Symbol | String)?
      def w_mode
        Deprecation.warn("Elements::ChartLayout#w_mode is deprecated and will be removed in 0.4.0; use width_mode.")
        @w_mode
      end

      # Returns how the height is read (`:edge` or `:factor`), or nil.
      #
      # @return [Symbol, String, nil]
      # @deprecated Removed in 0.4.0. Use {#height_mode}.
      # @api public
      #: () -> (Symbol | String)?
      def h_mode
        Deprecation.warn("Elements::ChartLayout#h_mode is deprecated and will be removed in 0.4.0; use height_mode.")
        @h_mode
      end
    end

    # Entry of a chart legend that is formatted or removed (<c:legendEntry>).
    #
    # @example
    #   entry = Elements::ChartLegendEntry.new(index: 1, delete: true)
    #   entry.index #=> 1
    #   entry.delete? #=> true
    #
    # @api public
    class ChartLegendEntry
      include MetadataRecord

      value_attributes :idx, :delete, :font, extra_keywords: %i[index]

      # Font options of the entry, or nil.
      attr_reader :font #: Hash[Symbol, untyped]?

      # @param idx [Integer, nil] 0-based index of the entry in the legend. 0.4.0 takes +index:+ in its place;
      #   the index is held as +idx+, the key of +to_h+, until then.
      # @param delete [Boolean, nil] Whether the entry is removed from the legend.
      # @param font [Hash, nil] Font options of the entry; a file holds them only for an entry that is not removed.
      # @param index [Integer, nil] 0-based index of the entry in the legend.
      # @raise [ArgumentError] If +index:+ is given together with +idx:+.
      #: (?idx: Integer?, ?delete: bool?, ?font: Hash[Symbol, untyped]?, ?index: Integer?) -> void
      def initialize(idx: nil, delete: nil, font: nil, index: nil)
        @idx = MetadataRecord.renamed(ChartLegendEntry, :index, index, :idx, idx)
        @delete = delete
        @font = font
        freeze
      end

      # Returns a new entry with the given attributes replaced. +index:+ replaces what the
      # entry holds as +idx+.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [ChartLegendEntry]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        changes.key?(:index) ? super(idx: nil, **changes) : super
      end

      # Returns the 0-based index of the entry in the legend, or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def index
        @idx
      end

      # Returns the 0-based index of the entry in the legend, or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#index}.
      # @api public
      #: () -> Integer?
      def idx
        Deprecation.warn("Elements::ChartLegendEntry#idx is deprecated and will be removed in 0.4.0; use index.")
        @idx
      end

      # Returns whether the entry is removed from the legend.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def delete?
        @delete ? true : false
      end
    end

    # Legend of a chart (<c:legend>).
    #
    # @example
    #   legend = Elements::ChartLegend.new(position: :bottom, entries: [{ idx: 0, delete: true }])
    #   legend.position        #=> :bottom
    #   legend.entries.first   #=> #<Xlsxrb::Elements::ChartLegendEntry idx=0, delete=true, font=nil>
    #
    # @example Read the border and the fill of a legend
    #   legend = Elements::ChartLegend.new(line: { color: "FF0000", width: 1.5 }, fill: { none: true })
    #   legend.line.width      #=> 1.5
    #   legend.line.color.rgb  #=> "FF0000"
    #   legend.fill.none?      #=> true
    #
    # @api public
    class ChartLegend
      include MetadataRecord

      # The keywords that 0.4.0 holds in place of the ones a legend holds today, each with the
      # attributes it gives.
      REPLACING_KEYWORDS = Ractor.make_shareable({ line: %i[line_color line_width line_dash no_line], fill: %i[fill_color no_fill] })
      private_constant :REPLACING_KEYWORDS

      value_attributes :position, :overlay, :entries, :layout, :fill_color, :no_fill, :line_color, :line_width, :line_dash, :no_line, :font,
                       extra_keywords: REPLACING_KEYWORDS.keys

      # Where the legend is (`:right`, `:left`, `:top`, `:bottom`, or `:top_right`), or nil.
      attr_reader :position #: (Symbol | String)?
      # Entries that are formatted or removed, or nil.
      attr_reader :entries #: Array[Elements::ChartLegendEntry]?
      # Manual layout of the legend, or nil.
      attr_reader :layout #: Elements::ChartLayout?
      # Font options of the legend text, or nil.
      attr_reader :font #: Hash[Symbol, untyped]?

      # @param position [Symbol, String, nil] Where the legend is; an OOXML name such as "tr" becomes its Symbol.
      # @param overlay [Boolean, nil] Whether the legend overlaps the plot area.
      # @param entries [Array<Elements::ChartLegendEntry, Hash>, nil] Entries that are formatted or removed: each an
      #   {Elements::ChartLegendEntry}, or a Hash of its keywords.
      # @param layout [Elements::ChartLayout, Hash, nil] Manual layout: an {Elements::ChartLayout}, or a Hash of its keywords.
      # @param fill_color [Object, nil] Fill color. 0.4.0 takes +fill:+ in its place.
      # @param no_fill [Boolean, nil] Whether the legend has no fill. 0.4.0 takes +fill:+ in its place.
      # @param line_color [Object, nil] Border line color. 0.4.0 takes +line:+ in its place.
      # @param line_width [Numeric, nil] Border line width in points; kept as a Float. 0.4.0 takes +line:+ in its place.
      # @param line_dash [Symbol, String, nil] Border line dash style. 0.4.0 takes +line:+ in its place.
      # @param no_line [Boolean, nil] Whether the legend has no border line. 0.4.0 takes +line:+ in its place.
      # @param font [Hash, nil] Font options of the legend text.
      # @param line [Elements::DrawingLine, Hash, nil] Border line: `{ color:, width:, dash: }`, the width in points, or
      #   `{ none: true }`. Not together with +line_color:+, +line_width:+, +line_dash:+, or +no_line:+.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill: `{ color: }` or `{ none: true }`. Not together with
      #   +fill_color:+ or +no_fill:+.
      # @raise [ArgumentError] If +entries+ or +layout+ is of another kind, a Hash has an unknown key, +line:+ or
      #   +fill:+ is given together with a keyword it replaces, or it has a value that the keyword of the
      #   legend of +chart+ rejects.
      #: (?position: (Symbol | String)?, ?overlay: bool?, ?entries: Array[Elements::ChartLegendEntry | Hash[Symbol, untyped]]?, ?layout: (Elements::ChartLayout | Hash[Symbol, untyped])?, ?fill_color: untyped, ?no_fill: bool?, ?line_color: untyped, ?line_width: Numeric?, ?line_dash: (Symbol | String)?, ?no_line: bool?, ?font: Hash[Symbol, untyped]?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(position: nil, overlay: nil, entries: nil, layout: nil, fill_color: nil, no_fill: nil, line_color: nil, line_width: nil, line_dash: nil, no_line: nil, font: nil,
                     line: nil, fill: nil)
        held = DslHelpers.chart_part_drawing(
          :legend, { fill_color: fill_color, no_fill: no_fill, line_color: line_color, line_width: line_width, line_dash: line_dash, no_line: no_line, line: line, fill: fill }.compact, [:legend]
        )
        @position = Enums.from_xml(:chart_legend_position, position)
        @overlay = overlay
        @entries = MetadataRecord.parts(ChartLegendEntry, :entries, entries)
        @layout = MetadataRecord.part(ChartLayout, :layout, layout)
        @fill_color = held[:fill_color]
        @no_fill = held[:no_fill]
        @line_color = held[:line_color]
        @line_width = MetadataRecord.float(held[:line_width])
        @line_dash = held[:line_dash]
        @no_line = held[:no_line]
        @font = font
        freeze
      end

      # Returns a new legend with the given attributes replaced. +line:+ and +fill:+ replace what
      # the legend holds as +line_color+, +line_width+, +line_dash+, and +no_line+, and as +fill_color+ and
      # +no_fill+, and nil for one of them clears it.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [ChartLegend]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        cleared = REPLACING_KEYWORDS.slice(*changes.keys).values.flatten.to_h { |name| [name, nil] }
        super(**cleared, **changes)
      end

      # Returns the border line of the legend, or nil for a legend without one.
      #
      # @return [Elements::DrawingLine, nil]
      # @api public
      #: () -> Elements::DrawingLine?
      def line
        DrawingLine.from_ooxml(none: @no_line, color: @line_color, width_points: @line_width, dash: @line_dash)
      end

      # Returns the fill of the legend, or nil for a legend that states none.
      #
      # @return [Elements::DrawingFill, nil]
      # @api public
      #: () -> Elements::DrawingFill?
      def fill
        DrawingFill.from_ooxml(none: @no_fill, color: @fill_color)
      end

      # Returns the fill color as an RGB String or a Hash of a scheme color, or nil.
      #
      # @return [Object]
      # @deprecated Removed in 0.4.0. Read {#fill}, whose +color+ holds it.
      # @api public
      #: () -> untyped
      def fill_color
        Deprecation.warn("Elements::ChartLegend#fill_color is deprecated and will be removed in 0.4.0; read fill, whose color holds it.")
        @fill_color
      end

      # Returns the color of the border line as an RGB String or a Hash of a scheme color, or nil.
      #
      # @return [Object]
      # @deprecated Removed in 0.4.0. Read {#line}, whose +color+ holds it.
      # @api public
      #: () -> untyped
      def line_color
        Deprecation.warn("Elements::ChartLegend#line_color is deprecated and will be removed in 0.4.0; read line, whose color holds it.")
        @line_color
      end

      # Returns the width of the border line in points, or nil.
      #
      # @return [Float, nil]
      # @deprecated Removed in 0.4.0. Read {#line}, whose +width+ holds it.
      # @api public
      #: () -> Float?
      def line_width
        Deprecation.warn("Elements::ChartLegend#line_width is deprecated and will be removed in 0.4.0; read line, whose width holds it.")
        @line_width
      end

      # Returns the dash style of the border line, or nil.
      #
      # @return [Symbol, String, nil]
      # @deprecated Removed in 0.4.0. Read {#line}, whose +dash+ holds it.
      # @api public
      #: () -> (Symbol | String)?
      def line_dash
        Deprecation.warn("Elements::ChartLegend#line_dash is deprecated and will be removed in 0.4.0; read line, whose dash holds it.")
        @line_dash
      end

      # Returns whether the legend overlaps the plot area.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def overlay?
        @overlay ? true : false
      end

      # Returns whether the legend has no fill.
      #
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Read {#fill}, whose +none?+ says it.
      # @api public
      #: () -> bool
      def no_fill?
        Deprecation.warn("Elements::ChartLegend#no_fill? is deprecated and will be removed in 0.4.0; read fill, whose none? says it.")
        @no_fill ? true : false
      end
    end

    # Drawing chart entry (<c:chart>).
    # @api public
    class Chart
      include MetadataRecord

      OPTIONS_OF = :chart
      private_constant :OPTIONS_OF
      singleton_class.prepend(OptionKeywords)
      include OptionKeywords::With

      REMOVED_KEYWORDS = {
        anchor: "use :from_column, :from_row, :to_column, :to_row",
        from: "use :from_column, :from_row",
        to: "use :to_column, :to_row",
        r_id: "internal relationship ID is no longer a public attribute",
        target: "internal part path is no longer a public attribute"
      }.freeze

      value_attributes(
        :name, :title, :type, :series, :legend,
        :category_axis, :value_axis, :secondary_value_axis, :grouping,
        :gap_width, :overlap, :from_column, :from_row, :to_column,
        :to_row, :from_column_offset, :from_row_offset, :to_column_offset,
        :to_row_offset, :width_emu, :height_emu, :data_labels, :options,
        open_keywords: true
      )

      # Chart object name.
      attr_reader :name #: String?
      # Chart title text or options hash.
      attr_reader :title #: (String | Hash[Symbol, untyped])?
      # Chart type (`bar`, `column`, `line`, `pie`, etc.).
      attr_reader :type #: (String | Symbol)?
      # Chart data series specifications.
      attr_reader :series #: Array[untyped]?
      # Primary category axis configuration.
      attr_reader :category_axis #: untyped
      # Primary value axis configuration.
      attr_reader :value_axis #: untyped
      # Secondary value axis configuration.
      attr_reader :secondary_value_axis #: untyped
      # Bar/column grouping mode.
      attr_reader :grouping #: untyped
      # Bar/column gap width percentage.
      attr_reader :gap_width #: untyped
      # Bar/column overlap percentage.
      attr_reader :overlap #: untyped
      # 0-based starting column index.
      attr_reader :from_column #: untyped
      # 0-based starting row index.
      attr_reader :from_row #: untyped
      # 0-based ending column index.
      attr_reader :to_column #: untyped
      # 0-based ending row index.
      attr_reader :to_row #: untyped
      # Starting column offset in EMUs.
      attr_reader :from_column_offset #: Integer?
      # Starting row offset in EMUs.
      attr_reader :from_row_offset #: Integer?
      # Ending column offset in EMUs.
      attr_reader :to_column_offset #: Integer?
      # Ending row offset in EMUs.
      attr_reader :to_row_offset #: Integer?
      # Width in EMUs (English Metric Units) of a drawing that has no ending cell, or nil.
      attr_reader :width_emu #: Integer?
      # Height in EMUs of a drawing that has no ending cell, or nil.
      attr_reader :height_emu #: Integer?
      # Data labels configuration.
      attr_reader :data_labels #: untyped

      # Returns the legend, or nil for a chart without one. A chart that was made without `legend:`
      # returns nil too, and is written with a legend at the right; {#to_h} has `legend: false` for a
      # chart without a legend.
      #
      # @return [Elements::ChartLegend, nil]
      # @api public
      #: () -> Elements::ChartLegend?
      def legend
        @legend || nil
      end

      # Returns the Hash of the chart styling and layout options that are not attributes, or nil.
      #
      # @return [Hash{Symbol => Object}, nil]
      # @deprecated Removed in 0.4.0. Read an option from {#to_h}, which holds each one under its own key.
      # @api public
      #: () -> Hash[Symbol, untyped]?
      def options
        Deprecation.warn("Elements::Chart#options is deprecated and will be removed in 0.4.0; read an option from to_h, which holds each one under its own key.")
        @options
      end

      #: (?name: String?, ?title: (String | Hash[Symbol, untyped])?, ?type: (String | Symbol)?, ?series: Array[untyped]?, ?legend: (Elements::ChartLegend | Hash[Symbol, untyped] | false)?, ?category_axis: untyped, ?value_axis: untyped, ?secondary_value_axis: untyped, ?grouping: untyped, ?gap_width: untyped, ?overlap: untyped, ?from_column: untyped, ?from_row: untyped, ?to_column: untyped, ?to_row: untyped, ?from_column_offset: Integer?, ?from_row_offset: Integer?, ?to_column_offset: Integer?, ?to_row_offset: Integer?, ?width_emu: Integer?, ?height_emu: Integer?, ?data_labels: untyped?, ?options: Hash[Symbol, untyped]?, **untyped) -> void
      def initialize(name: nil, title: nil, type: nil, series: nil, legend: nil, category_axis: nil, value_axis: nil, secondary_value_axis: nil, grouping: nil, gap_width: nil, overlap: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil, width_emu: nil, height_emu: nil, data_labels: nil, options: nil, **extra)
        opts = (options || {}).merge(extra)
        @name = name
        @title = title
        @type = Enums.from_xml(:chart_type, type)
        @series = series&.map { |entry| normalize_enums(entry, SERIES_ENUMS) }
        @legend = MetadataRecord.part(ChartLegend, :legend, legend, removable: true)
        @category_axis = normalize_enums(category_axis, AXIS_ENUMS)
        @value_axis = normalize_enums(value_axis, AXIS_ENUMS)
        @secondary_value_axis = normalize_enums(secondary_value_axis, AXIS_ENUMS)
        @grouping = Enums.from_xml(:chart_grouping, grouping)
        @gap_width = gap_width
        @overlap = overlap
        @from_column = from_column
        @from_row = from_row
        @to_column = to_column
        @to_row = to_row
        @from_column_offset = from_column_offset
        @from_row_offset = from_row_offset
        @to_column_offset = to_column_offset
        @to_row_offset = to_row_offset
        @width_emu = width_emu
        @height_emu = height_emu
        @data_labels = normalize_enums(data_labels, DATA_LABELS_ENUMS)
        @options = (normalize_enums(opts, OPTION_ENUMS) unless opts.empty?)
        freeze
      end

      # Returns a copy with the given attributes replaced. A size takes the place of the end of the
      # chart, and bars that a new +grouping:+ stacks get the overlap that puts them on each other.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Chart]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        held = to_h
        super(**DslHelpers.resized_drawing(changes, held), **DslHelpers.regrouped_chart(changes, held), **changes)
      end

      # Which enum category each chart option holds, by key. A nested Hash describes the option
      # Hash, or each Hash in the Array, found under that key. The entry under nil applies when
      # something other than a Hash or an Array is given there.
      LAYOUT_ENUMS = {
        target: :chart_layout_target,
        x_mode: :chart_layout_mode,
        y_mode: :chart_layout_mode,
        w_mode: :chart_layout_mode,
        h_mode: :chart_layout_mode
      }.freeze
      DATA_LABELS_ENUMS = {
        position: :chart_data_label_position,
        labels: { position: :chart_data_label_position, layout: LAYOUT_ENUMS }.freeze
      }.freeze
      DISP_UNITS_ENUMS = { nil => :chart_built_in_unit, built_in_unit: :chart_built_in_unit }.freeze
      AXIS_ENUMS = {
        orientation: :chart_axis_orientation,
        position: :chart_axis_position,
        tick_lbl_pos: :chart_tick_label_position,
        major_tick_mark: :chart_tick_mark,
        minor_tick_mark: :chart_tick_mark,
        crosses: :chart_axis_crosses,
        cross_between: :chart_axis_cross_between,
        lbl_algn: :chart_label_alignment,
        base_time_unit: :chart_time_unit,
        major_time_unit: :chart_time_unit,
        minor_time_unit: :chart_time_unit,
        disp_units: DISP_UNITS_ENUMS
      }.freeze
      TRENDLINE_ENUMS = { type: :chart_trendline_type, label: { layout: LAYOUT_ENUMS }.freeze }.freeze
      ERROR_BARS_ENUMS = { direction: :chart_error_direction, bar_type: :chart_error_bar_type, val_type: :chart_error_value_type }.freeze
      SERIES_ENUMS = {
        type: :chart_type,
        chart_type: :chart_type,
        grouping: :chart_grouping,
        shape: :chart_bar_shape,
        marker_symbol: :chart_marker_style,
        marker: { symbol: :chart_marker_style }.freeze,
        data_labels: DATA_LABELS_ENUMS,
        data_points: { marker_symbol: :chart_marker_style }.freeze,
        trendline: TRENDLINE_ENUMS,
        trendlines: TRENDLINE_ENUMS,
        error_bars: ERROR_BARS_ENUMS,
        error_bars_list: ERROR_BARS_ENUMS
      }.freeze
      OPTION_ENUMS = {
        edit_as: :edit_as,
        bar_dir: :chart_bar_direction,
        disp_blanks_as: :chart_display_blanks_as,
        display_blanks_as: :chart_display_blanks_as,
        scatter_style: :chart_scatter_style,
        radar_style: :chart_radar_style,
        bar_shape: :chart_bar_shape,
        size_represents: :chart_size_represents,
        of_pie_type: :chart_of_pie_type,
        split_type: :chart_split_type,
        cat_axis_orientation: :chart_axis_orientation,
        val_axis_orientation: :chart_axis_orientation,
        sec_val_axis_orientation: :chart_axis_orientation,
        ser_axis_orientation: :chart_axis_orientation,
        cat_axis_pos: :chart_axis_position,
        val_axis_pos: :chart_axis_position,
        sec_val_axis_pos: :chart_axis_position,
        ser_axis_pos: :chart_axis_position,
        cat_axis_tick_lbl_pos: :chart_tick_label_position,
        val_axis_tick_lbl_pos: :chart_tick_label_position,
        sec_val_axis_tick_lbl_pos: :chart_tick_label_position,
        ser_axis_tick_lbl_pos: :chart_tick_label_position,
        cat_axis_major_tick_mark: :chart_tick_mark,
        cat_axis_minor_tick_mark: :chart_tick_mark,
        val_axis_major_tick_mark: :chart_tick_mark,
        val_axis_minor_tick_mark: :chart_tick_mark,
        sec_val_axis_major_tick_mark: :chart_tick_mark,
        sec_val_axis_minor_tick_mark: :chart_tick_mark,
        ser_axis_major_tick_mark: :chart_tick_mark,
        ser_axis_minor_tick_mark: :chart_tick_mark,
        cat_axis_crosses: :chart_axis_crosses,
        val_axis_crosses: :chart_axis_crosses,
        sec_val_axis_crosses: :chart_axis_crosses,
        cat_axis_lbl_algn: :chart_label_alignment,
        cat_axis_cross_between: :chart_axis_cross_between,
        val_axis_cross_between: :chart_axis_cross_between,
        sec_val_axis_cross_between: :chart_axis_cross_between,
        cat_axis_base_time_unit: :chart_time_unit,
        cat_axis_major_time_unit: :chart_time_unit,
        cat_axis_minor_time_unit: :chart_time_unit,
        cat_axis_disp_units: DISP_UNITS_ENUMS,
        val_axis_disp_units: DISP_UNITS_ENUMS,
        sec_val_axis_disp_units: DISP_UNITS_ENUMS,
        plot_area_layout: LAYOUT_ENUMS,
        title_layout: LAYOUT_ENUMS,
        cat_axis_title_layout: LAYOUT_ENUMS,
        val_axis_title_layout: LAYOUT_ENUMS,
        sec_val_axis_title_layout: LAYOUT_ENUMS,
        series_axis: AXIS_ENUMS,
        print_settings: { page_setup: { orientation: :orientation }.freeze }.freeze,
        pivot_fmts: { marker: { symbol: :chart_marker_style }.freeze }.freeze
      }.freeze
      private_constant :LAYOUT_ENUMS, :DATA_LABELS_ENUMS, :DISP_UNITS_ENUMS, :AXIS_ENUMS,
                       :TRENDLINE_ENUMS, :ERROR_BARS_ENUMS, :SERIES_ENUMS, :OPTION_ENUMS

      private

      # Returns +value+ with the enum values that +enums+ names converted through {Enums}.
      #: (untyped value, untyped enums) -> untyped
      def normalize_enums(value, enums)
        case enums
        when Symbol
          Enums.from_xml(enums, value)
        when Hash
          case value
          when Hash then value.to_h { |key, item| [key, normalize_enums(item, enums[key])] }
          when Array then value.map { |item| normalize_enums(item, enums) }
          else normalize_enums(value, enums[nil])
          end
        else
          value
        end
      end
    end

    # Drawing shape entry (<xdr:sp>).
    # @api public
    class Shape
      include MetadataRecord

      OPTIONS_OF = :shape
      private_constant :OPTIONS_OF
      singleton_class.prepend(OptionKeywords)
      include OptionKeywords::With

      REMOVED_KEYWORDS = {
        anchor: "use :from_column, :from_row, :to_column, :to_row",
        from: "use :from_column, :from_row",
        to: "use :to_column, :to_row"
      }.freeze

      value_attributes(
        :id, :name, :type, :text, :preset, :width, :height, :left, :top,
        :from_column, :from_row, :to_column, :to_row,
        :from_column_offset, :from_row_offset, :to_column_offset, :to_row_offset, :width_emu, :height_emu,
        :options,
        open_keywords: true
      )

      # Drawing shape identifier.
      attr_reader :id #: Integer?
      # Shape name.
      attr_reader :name #: String?
      # Shape element type (`sp`, `cxnSp`, etc.).
      attr_reader :type #: String?
      # Text content inside the shape.
      attr_reader :text #: String?
      # Preset geometry (:rect, :round_rect, :ellipse, etc.).
      attr_reader :preset #: (Symbol | String)?
      # Extent width in EMUs or points.
      attr_reader :width #: (Float | Integer)?
      # Extent height in EMUs or points.
      attr_reader :height #: (Float | Integer)?
      # Absolute left offset.
      attr_reader :left #: (Float | Integer)?
      # Absolute top offset.
      attr_reader :top #: (Float | Integer)?
      # 0-based starting column index.
      attr_reader :from_column #: Integer?
      # 0-based starting row index.
      attr_reader :from_row #: Integer?
      # 0-based ending column index.
      attr_reader :to_column #: Integer?
      # 0-based ending row index.
      attr_reader :to_row #: Integer?
      # Starting column offset in EMUs.
      attr_reader :from_column_offset #: Integer?
      # Starting row offset in EMUs.
      attr_reader :from_row_offset #: Integer?
      # Ending column offset in EMUs.
      attr_reader :to_column_offset #: Integer?
      # Ending row offset in EMUs.
      attr_reader :to_row_offset #: Integer?
      # Width in EMUs (English Metric Units) of a drawing that has no ending cell, or nil.
      attr_reader :width_emu #: Integer?
      # Height in EMUs of a drawing that has no ending cell, or nil.
      attr_reader :height_emu #: Integer?

      # Returns the Hash of the shape styling and layout options that are not attributes, or nil.
      #
      # @return [Hash{Symbol => Object}, nil]
      # @deprecated Removed in 0.4.0. Read an option from {#to_h}, which holds each one under its own key.
      # @api public
      #: () -> Hash[Symbol, untyped]?
      def options
        Deprecation.warn("Elements::Shape#options is deprecated and will be removed in 0.4.0; read an option from to_h, which holds each one under its own key.")
        @options
      end

      #: (?id: Integer?, ?name: String?, ?type: String?, ?text: String?, ?preset: (Symbol | String)?, ?width: (Float | Integer)?, ?height: (Float | Integer)?, ?left: (Float | Integer)?, ?top: (Float | Integer)?, ?from_column: Integer?, ?from_row: Integer?, ?to_column: Integer?, ?to_row: Integer?, ?from_column_offset: Integer?, ?from_row_offset: Integer?, ?to_column_offset: Integer?, ?to_row_offset: Integer?, ?width_emu: Integer?, ?height_emu: Integer?, ?options: Hash[Symbol, untyped]?, **untyped) -> void
      def initialize(id: nil, name: nil, type: nil, text: nil, preset: nil, width: nil, height: nil, left: nil, top: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil, width_emu: nil, height_emu: nil, options: nil, **extra)
        given = (options || {}).merge(extra)
        opts = DslHelpers.held_shape_keywords(given, "Elements::Shape")
        opts = opts.merge(edit_as: Enums.from_xml(:edit_as, opts[:edit_as])) if opts[:edit_as]
        # A new preset takes the place of the outline that was read.
        opts = opts.except(:custom_geometry) if preset
        DslHelpers.custom_geometry!(opts[:custom_geometry])
        @id = id
        @name = name
        @type = type
        text = text.to_s if text.is_a?(Numeric)
        @text = DslHelpers.shape_text(given, opts, text)
        @preset = Enums.from_xml(:shape_preset, preset)
        @width = width
        @height = height
        @left = left
        @top = top
        @from_column = from_column
        @from_row = from_row
        @to_column = to_column
        @to_row = to_row
        @from_column_offset = from_column_offset
        @from_row_offset = from_row_offset
        @to_column_offset = to_column_offset
        @to_row_offset = to_row_offset
        @width_emu = width_emu
        @height_emu = height_emu
        @options = (opts unless opts.empty?)
        freeze
      end

      # Returns the outline of the shape, or nil for a shape that holds none.
      #
      # @return [Elements::DrawingLine, nil]
      # @api public
      #: () -> Elements::DrawingLine?
      def line
        held = @options || EMPTY_HASH
        DrawingLine.from_ooxml(
          none: held[:no_line], color: held[:line_color], alpha: held[:line_alpha], transforms: held[:line_color_transforms],
          width: held[:line_width], dash: held[:line_dash], custom_dash: held[:line_custom_dash], cap: held[:line_cap],
          compound: held[:line_compound], alignment: held[:line_align], join: held[:line_join],
          miter_limit: held[:line_miter_limit], head_end: held[:head_end], tail_end: held[:tail_end]
        )
      end

      # Returns the fill of the shape, or nil for a shape that holds none.
      #
      # @return [Elements::DrawingFill, nil]
      # @api public
      #: () -> Elements::DrawingFill?
      def fill
        held = @options || EMPTY_HASH
        DrawingFill.from_ooxml(
          none: held[:no_fill], color: held[:fill_color], alpha: held[:fill_alpha], transforms: held[:fill_color_transforms],
          gradient: held[:gradient_fill], pattern: held[:pattern_fill]
        )
      end

      # Returns the effects of the shape, or nil for a shape that holds none.
      #
      # @example
      #   shape = Elements::Shape.new(effects: { outer_shadow: { blur_radius: 4, color: "000000" } })
      #   shape.effects.outer_shadow.blur_radius #=> 4.0
      #
      # @return [Elements::DrawingEffects, nil]
      # @api public
      #: () -> Elements::DrawingEffects?
      def effects
        nested(DrawingEffects, :effects)
      end

      # Returns the properties of the text body of the shape, or nil for a shape that holds no
      # text or none of them.
      #
      # @example
      #   shape = Elements::Shape.new(text: "Total", text_body: { insets: { left: 7.2 } })
      #   shape.text_body.insets.left #=> 7.2
      #
      # @return [Elements::DrawingTextBody, nil]
      # @api public
      #: () -> Elements::DrawingTextBody?
      def text_body
        nested(DrawingTextBody, :text_body) unless paragraphs.nil?
      end

      # Returns the paragraphs of the text of the shape, one for a text given with +text:+, or
      # nil for a shape without a text. The runs of a text of one paragraph are not read from a
      # file: such a paragraph has the whole text and one font.
      #
      # @example
      #   shape = Elements::Shape.new(paragraphs: [{ runs: [{ text: "plain " }, { text: "bold", font: { bold: true } }] }])
      #   shape.paragraphs[0].runs[1].font.bold? #=> true
      #
      # @return [Array<Elements::DrawingTextParagraph>, nil]
      # @api public
      #: () -> Array[Elements::DrawingTextParagraph]?
      def paragraphs
        entries = DslHelpers.nested_shape_paragraphs(@text, @options || EMPTY_HASH)
        entries.map { |entry| DrawingTextParagraph.new(**entry) }.freeze unless entries.empty?
      end

      # Returns the properties of the paragraph of a text of one paragraph, or nil when it
      # holds none. A text of several paragraphs has them in {#paragraphs}.
      #
      # @example
      #   shape = Elements::Shape.new(text: "Total", paragraph: { alignment: :center })
      #   shape.paragraph.alignment #=> :center
      #
      # @return [Elements::DrawingParagraph, nil]
      # @api public
      #: () -> Elements::DrawingParagraph?
      def paragraph
        only_paragraph&.paragraph
      end

      # Returns the font of a text of one paragraph, or nil when it holds none. A text of
      # several paragraphs has the fonts in {#paragraphs}.
      #
      # @example
      #   shape = Elements::Shape.new(text: "Total", font: { size: 10.5 })
      #   shape.font.size #=> 10.5
      #
      # @return [Elements::DrawingFont, nil]
      # @api public
      #: () -> Elements::DrawingFont?
      def font
        only_paragraph&.font
      end

      # Returns the font of the end of the paragraph of a text of one paragraph, or nil when it
      # holds none. A text of several paragraphs has the fonts in {#paragraphs}.
      #
      # @return [Elements::DrawingFont, nil]
      # @api public
      #: () -> Elements::DrawingFont?
      def end_paragraph_font
        only_paragraph&.end_paragraph_font
      end

      # Returns the reference to the cell whose value the shape shows as its text, or nil.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def text_link
        nested_value(:text_link)
      end

      # Returns whether the text of the shape is locked when the sheet is protected. true when the shape does not say
      # so, as in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def locks_text?
        nested_value(:locks_text) != false
      end

      # Returns the value {#locks_text?} is read from, or nil when it is not set.
      #
      # @return [Boolean, nil]
      # @deprecated Removed in 0.4.0. Use {#locks_text?}; {#to_h} has the key +:locks_text+ only when it is set.
      # @api public
      #: () -> bool?
      def locks_text
        Deprecation.warn("Elements::Shape#locks_text is deprecated and will be removed in 0.4.0; use locks_text?.")
        nested_value(:locks_text)
      end

      # Returns whether the shape cannot be grouped with others.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_group?
        nested_value(:no_group) ? true : false
      end

      # Returns the value {#no_group?} is read from, or nil when it is not set.
      #
      # @return [Boolean, nil]
      # @deprecated Removed in 0.4.0. Use {#no_group?}; {#to_h} has the key +:no_group+ only when it is set.
      # @api public
      #: () -> bool?
      def no_group
        Deprecation.warn("Elements::Shape#no_group is deprecated and will be removed in 0.4.0; use no_group?.")
        nested_value(:no_group)
      end

      # Returns whether the shape cannot be rotated.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_rotation?
        nested_value(:no_rotation) ? true : false
      end

      # Returns the value {#no_rotation?} is read from, or nil when it is not set.
      #
      # @return [Boolean, nil]
      # @deprecated Removed in 0.4.0. Use {#no_rotation?}; {#to_h} has the key +:no_rotation+ only when it is set.
      # @api public
      #: () -> bool?
      def no_rotation
        Deprecation.warn("Elements::Shape#no_rotation is deprecated and will be removed in 0.4.0; use no_rotation?.")
        nested_value(:no_rotation)
      end

      # Returns a new shape with the given attributes replaced. A nested keyword, such as
      # +line:+ or +fill:+, replaces everything the shape holds for that part, and nil for one
      # of them clears the part.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Shape]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        cleared = DslHelpers.replaced_shape_keywords(changes.keys).to_h { |name| [name, nil] }
        held = to_h
        text = DslHelpers.changed_shape_text(changes, held)
        changes = changes.except(:paragraph, :end_paragraph_font) if text[:text_paragraphs]
        super(**cleared, **text, **DslHelpers.resized_drawing(changes, held), **changes)
      end

      private

      #: (Symbol key) -> untyped
      def nested_value(key)
        DslHelpers.nested_shape_keyword(key, @options)
      end

      #: (untyped klass, Symbol key) -> untyped
      def nested(klass, key)
        value = nested_value(key)
        klass.new(**value) if value
      end

      #: () -> Elements::DrawingTextParagraph?
      def only_paragraph
        list = paragraphs || EMPTY_ARRAY
        list.first if list.one?
      end
    end

    # Data field of a PivotTable (<dataField>): a field of the source and how it is summarized.
    #
    # @example
    #   field = Elements::PivotDataField.new(name: "Sum of Sales", field: 2, subtotal: :sum)
    #   field.subtotal #=> :sum
    #
    # @api public
    class PivotDataField
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { number_format_id: :num_fmt_id }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :name, :field, :subtotal, :show_data_as, :base_field, :base_item, :num_fmt_id

      # Name shown for the data field, or nil.
      attr_reader :name #: String?
      # 0-based index of the field of the source (`fld`).
      attr_reader :field #: Integer?
      # How the field is summarized (`:sum`, `:count`, `:average`, etc.), or nil.
      attr_reader :subtotal #: (Symbol | String)?
      # How the value is shown (`showDataAs`), or nil: the Symbol that was given, and the value of the
      # file for a workbook that was read ("percentOfTotal"), which 0.4.0 reads as its Symbol.
      attr_reader :show_data_as #: (String | Symbol)?
      # 0-based index of the base field of a calculation (`baseField`), or nil.
      attr_reader :base_field #: Integer?
      # Index of the base item of a calculation (`baseItem`), or nil.
      attr_reader :base_item #: Integer?

      # @param name [String, nil] Name shown for the data field.
      # @param field [Integer, nil] 0-based index of the field of the source.
      # @param subtotal [Symbol, String, nil] How the field is summarized; an OOXML name such as "countNums" becomes its Symbol.
      # @param show_data_as [Symbol, String, nil] How the value is shown (`:percent_of_total`, `:run_total`, etc.).
      # @param base_field [Integer, nil] 0-based index of the base field of a calculation.
      # @param base_item [Integer, nil] Index of the base item of a calculation.
      # @param num_fmt_id [Integer, nil] Number format id of the values.
      # +num_fmt_id:+ is also taken as +number_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?name: String?, ?field: Integer?, ?subtotal: (Symbol | String)?, ?show_data_as: (String | Symbol)?, ?base_field: Integer?, ?base_item: Integer?, ?num_fmt_id: Integer?) -> void
      def initialize(name: nil, field: nil, subtotal: nil, show_data_as: nil, base_field: nil, base_item: nil, num_fmt_id: nil)
        @name = name
        @field = field
        @subtotal = Enums.from_xml(:data_consolidate_function, subtotal)
        @show_data_as = show_data_as
        @base_field = base_field
        @base_item = base_item
        @num_fmt_id = num_fmt_id
        freeze
      end

      # Returns the number format id of the values (`numFmtId`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def number_format_id
        @num_fmt_id
      end

      # Returns the number format id of the values (`numFmtId`), or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#number_format_id}.
      # @api public
      #: () -> Integer?
      def num_fmt_id
        Deprecation.warn("Elements::PivotDataField#num_fmt_id is deprecated and will be removed in 0.4.0; use number_format_id.")
        @num_fmt_id
      end
    end

    # The style of a PivotTable (<pivotTableStyleInfo>): its name and the parts of the table that it formats.
    # @api public
    class PivotTableStyleInfo
      include MetadataRecord

      value_attributes :name, :show_row_headers, :show_column_headers, :show_row_stripes, :show_column_stripes, :show_last_column

      # Built-in or custom style name (e.g. "PivotStyleLight16").
      attr_reader :name #: String?

      #: (?name: String?, ?show_row_headers: bool?, ?show_column_headers: bool?, ?show_row_stripes: bool?, ?show_column_stripes: bool?, ?show_last_column: bool?) -> void
      def initialize(name: nil, show_row_headers: nil, show_column_headers: nil, show_row_stripes: nil, show_column_stripes: nil, show_last_column: nil)
        @name = name
        @show_row_headers = show_row_headers
        @show_column_headers = show_column_headers
        @show_row_stripes = show_row_stripes
        @show_column_stripes = show_column_stripes
        @show_last_column = show_last_column
        freeze
      end

      # Returns whether the row headers have the format of the style.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_row_headers?
        @show_row_headers ? true : false
      end

      # Returns whether the column headers have the format of the style.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_column_headers?
        @show_column_headers ? true : false
      end

      # Returns whether row stripes are shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_row_stripes?
        @show_row_stripes ? true : false
      end

      # Returns whether column stripes are shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_column_stripes?
        @show_column_stripes ? true : false
      end

      # Returns whether the last column has the format of the style.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_last_column?
        @show_last_column ? true : false
      end
    end

    # Pivot table entry (<pivotTableDefinition>).
    # @api public
    class PivotTable
      include MetadataRecord

      OPTIONS_OF = :pivot_table
      private_constant :OPTIONS_OF
      singleton_class.prepend(OptionKeywords)
      include OptionKeywords::With

      value_attributes(
        :name, :ref, :source_ref, :row_fields, :column_fields,
        :data_fields, :page_fields, :data_caption, :page_wrap,
        :column_grand_totals, :row_grand_totals, :show_row_headers,
        :show_column_headers, :show_row_stripes, :show_column_stripes,
        :cache, :options,
        open_keywords: true
      )

      # PivotTable name.
      attr_reader :name #: String?

      # Returns the cell, or the range in a file that Excel saved, where the pivot table is.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def destination
        @options&.fetch(:destination, nil) || @ref
      end

      # Returns the place of the pivot table.
      #
      # @return [String, nil]
      # @deprecated Removed in 0.4.0. Use {#destination}.
      # @api public
      #: () -> String?
      def ref
        Deprecation.warn("Elements::PivotTable#ref is deprecated and will be removed in 0.4.0; use destination.")
        @ref
      end

      # Source worksheet range supplying PivotCache data.
      attr_reader :source_ref #: String?
      # 0-based indexes of the fields on the row axis.
      attr_reader :row_fields #: Array[Integer]?
      # 0-based indexes of the fields on the column axis.
      attr_reader :column_fields #: Array[Integer]
      # Data fields: the fields that are summarized.
      attr_reader :data_fields #: Array[Elements::PivotDataField]?
      # Report filter page field specifications.
      attr_reader :page_fields #: Array[untyped]?
      # Label displayed for the data values header.
      attr_reader :data_caption #: String?
      # Number of page filter fields per column/row before wrapping.
      attr_reader :page_wrap #: Integer?
      # Parsed PivotCache metadata hash, or nil.
      attr_reader :cache #: Hash[Symbol, untyped]?

      # Returns the Hash of the layout and style options that are not attributes, or nil.
      #
      # @return [Hash{Symbol => Object}, nil]
      # @deprecated Removed in 0.4.0. Read an option from {#to_h}, which holds each one under its own key.
      # @api public
      #: () -> Hash[Symbol, untyped]?
      def options
        Deprecation.warn("Elements::PivotTable#options is deprecated and will be removed in 0.4.0; read an option from to_h, which holds each one under its own key.")
        @options
      end

      # Returns the name of the style and the parts of the pivot table that it formats.
      #
      # @return [Elements::PivotTableStyleInfo, nil] nil for a pivot table without a style.
      # @api public
      #: () -> Elements::PivotTableStyleInfo?
      def style_info
        DslHelpers.pivot_style_info(
          @options&.fetch(:pivot_table_style, nil),
          { show_row_headers: @show_row_headers, show_column_headers: @show_column_headers, show_row_stripes: @show_row_stripes, show_column_stripes: @show_column_stripes }
        )
      end

      # Returns the attributes a pattern asks for, {#destination} and {#style_info} included.
      #
      # @param keys [Array<Symbol>, nil] The keys of the pattern, or nil for every attribute.
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        asked = super
        others = %i[destination style_info] & [*keys]
        others.empty? ? asked : asked.merge(others.to_h { |key| [key, public_send(key)] }).freeze
      end

      #: (?name: String?, ?ref: String?, ?source_ref: String?, ?row_fields: Array[Integer]?, ?column_fields: Array[Integer]?, ?data_fields: Array[Elements::PivotDataField | Hash[Symbol, untyped]]?, ?page_fields: Array[untyped]?, ?data_caption: String?, ?page_wrap: Integer?, ?column_grand_totals: bool?, ?row_grand_totals: bool?, ?show_row_headers: bool?, ?show_column_headers: bool?, ?show_row_stripes: bool?, ?show_column_stripes: bool?, ?cache: Hash[Symbol, untyped]?, ?options: Hash[Symbol, untyped]?, **untyped) -> void
      def initialize(
        name: nil, ref: nil, source_ref: nil,
        row_fields: nil, column_fields: nil, data_fields: nil, page_fields: nil,
        data_caption: nil, page_wrap: nil, column_grand_totals: nil, row_grand_totals: nil,
        show_row_headers: nil, show_column_headers: nil, show_row_stripes: nil, show_column_stripes: nil,
        cache: nil, options: nil, **extra
      )
        merged_opts = (options || {}).merge(extra)
        @name = name
        @ref = ref
        @source_ref = source_ref
        @row_fields = row_fields
        @column_fields = column_fields || []
        @data_fields = MetadataRecord.parts(PivotDataField, :data_fields, data_fields)
        @page_fields = page_fields
        @data_caption = data_caption
        @page_wrap = page_wrap
        @column_grand_totals = column_grand_totals
        @row_grand_totals = row_grand_totals
        @show_row_headers = show_row_headers
        @show_column_headers = show_column_headers
        @show_row_stripes = show_row_stripes
        @show_column_stripes = show_column_stripes
        @cache = cache
        @options = (merged_opts unless merged_opts.empty?)
        freeze
      end

      # Returns whether column grand totals are displayed (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def column_grand_totals?
        shown = @column_grand_totals
        # A builder keeps the option under the name the pivot_table call takes.
        shown = (@options || {})[:col_grand_totals] if shown.nil?
        shown.nil? || shown ? true : false
      end

      # Returns whether row grand totals are displayed (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def row_grand_totals?
        @row_grand_totals.nil? || @row_grand_totals ? true : false
      end

      # Returns whether row headers formatting is shown.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#style_info}.
      # @api public
      #: () -> bool
      def show_row_headers?
        Deprecation.warn("Elements::PivotTable#show_row_headers? is deprecated and will be removed in 0.4.0; use style_info&.show_row_headers?.")
        style_flag?(@show_row_headers, :show_row_headers)
      end

      # Returns whether column headers formatting is shown.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#style_info}.
      # @api public
      #: () -> bool
      def show_column_headers?
        Deprecation.warn("Elements::PivotTable#show_column_headers? is deprecated and will be removed in 0.4.0; use style_info&.show_column_headers?.")
        style_flag?(@show_column_headers, :show_col_headers)
      end

      # Returns whether row stripe banding is shown.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#style_info}.
      # @api public
      #: () -> bool
      def show_row_stripes?
        Deprecation.warn("Elements::PivotTable#show_row_stripes? is deprecated and will be removed in 0.4.0; use style_info&.show_row_stripes?.")
        style_flag?(@show_row_stripes, :show_row_stripes)
      end

      # Returns whether column stripe banding is shown.
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#style_info}.
      # @api public
      #: () -> bool
      def show_column_stripes?
        Deprecation.warn("Elements::PivotTable#show_column_stripes? is deprecated and will be removed in 0.4.0; use style_info&.show_column_stripes?.")
        style_flag?(@show_column_stripes, :show_col_stripes)
      end

      # The attribute when it was given, otherwise the flag of the `style_info:` option,
      # where a builder and the reader keep what `<pivotTableStyleInfo>` holds.
      #: (bool? attribute, Symbol key) -> bool
      def style_flag?(attribute, key)
        return attribute ? true : false unless attribute.nil?

        style = (@options || {})[:pivot_table_style]
        style.instance_of?(Hash) && style[key] ? true : false
      end
      private :style_flag?
    end

    # Header or footer embedded image.
    # @api public
    class HeaderFooterImage
      include MetadataRecord

      include RenamedAttributes
      include ImageFormat
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { filename: :path }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :position, :path, :extension, :data, :content_type, :width, :height

      # Header/footer slot (:left_header, :center_header, :right_header, :left_footer, etc.).
      attr_reader :position #: (Symbol | String)?
      # Image file extension without leading dot.
      attr_reader :extension #: String?
      # Raw binary image bytes.
      attr_reader :data #: String?
      # MIME content type.
      attr_reader :content_type #: String?
      # Width in points. nil is written with the proportions of the image, in a box of 72 by 36 points.
      attr_reader :width #: Float?
      # Height in points, as `width`.
      attr_reader :height #: Float?

      # +filename:+ is taken in the place of +path:+.
      #: (?position: (Symbol | String)?, ?path: String?, ?extension: String?, ?data: String?, ?content_type: String?, ?width: Numeric?, ?height: Numeric?) -> void
      def initialize(position: nil, path: nil, extension: nil, data: nil, content_type: nil, width: nil, height: nil)
        @position = Enums.from_xml(:header_footer_position, position)
        @path = path
        @extension = extension
        @data = data
        @content_type = content_type
        @width = MetadataRecord.float(width)
        @height = MetadataRecord.float(height)
        freeze
      end

      # Returns the name of the image file, without its directory in the archive (e.g. "image1.png").
      #
      # @return [String, nil] nil for an image without a path.
      # @api public
      #: () -> String?
      def filename
        File.basename(@path).freeze if @path
      end

      # Returns the path of the image in the archive (e.g. "xl/media/image1.png").
      #
      # @return [String, nil]
      # @deprecated Removed in 0.4.0. Use {#filename}, which returns the name without the directory.
      # @api public
      #: () -> String?
      def path
        Deprecation.warn("Elements::HeaderFooterImage#path is deprecated and will be removed in 0.4.0; use filename, which returns the name without the directory.")
        @path
      end

      # Returns the attributes a pattern asks for. +filename+ is what {#filename} returns.
      #
      # @param keys [Array<Symbol>, nil] The keys of the pattern, or nil for every attribute.
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        asked = super
        asked.key?(:filename) ? asked.merge(filename: filename).freeze : asked
      end
    end

    # Font definition: a font of the stylesheet (<font>), or the font of a rich text run (<rPr>).
    # @api public
    class Font
      include MetadataRecord

      value_attributes :name, :size, :bold, :italic, :underline, :strike, :color, :family, :scheme, :outline, :shadow, :condense, :extend, :vertical_align, :charset

      # Typeface name (e.g. "Calibri").
      attr_reader :name #: String?
      # Font size in points.
      attr_reader :size #: (Integer | Float | String)?
      # Underline style (:single, :double, :single_accounting, :double_accounting, :none).
      attr_reader :underline #: (Symbol | String | bool)?
      # Font color specification.
      attr_reader :color #: Elements::Color?
      # Font family numeric identifier.
      attr_reader :family #: Integer?
      # Theme font scheme (:major, :minor, :none).
      attr_reader :scheme #: (Symbol | String)?
      # Vertical alignment mode (:superscript, :subscript, :baseline).
      attr_reader :vertical_align #: (Symbol | String)?
      # Character set numeric identifier (e.g. 128 for Shift JIS).
      attr_reader :charset #: Integer?

      #: (?name: String?, ?size: (Integer | Float | String)?, ?bold: bool?, ?italic: bool?, ?underline: (Symbol | String | bool)?, ?strike: bool?, ?color: (Elements::Color | Hash[Symbol, untyped] | String | Symbol)?, ?family: Integer?, ?scheme: (Symbol | String)?, ?outline: bool?, ?shadow: bool?, ?condense: bool?, ?extend: bool?, ?vertical_align: (Symbol | String)?, ?charset: Integer?) -> void
      def initialize(name: nil, size: nil, bold: nil, italic: nil, underline: nil, strike: nil, color: nil, family: nil, scheme: nil, outline: nil, shadow: nil, condense: nil, extend: nil, vertical_align: nil, charset: nil)
        @name = name
        @size = size
        @bold = bold
        @italic = italic
        @underline = case underline
                     when true then :single
                     when false then nil
                     else Enums.from_xml(:underline, underline)
                     end
        @strike = strike
        @color = Color.normalize(color)
        @family = family
        @scheme = Enums.from_xml(:font_scheme, scheme)
        @outline = outline
        @shadow = shadow
        @condense = condense
        @extend = extend
        @vertical_align = Enums.from_xml(:vertical_align_run, vertical_align)
        @charset = charset
        freeze
      end

      # Returns a copy with the given attributes replaced. A new name takes away the scheme, the family, and the
      # charset that are not given beside it: they tell of the old name, and Excel shows the font of a scheme in place
      # of the name.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Font]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        return super unless changes.key?(:name) && changes[:name] != name

        super(family: nil, charset: nil, scheme: nil, **changes)
      end

      # Returns whether the font is bold.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def bold?
        @bold ? true : false
      end

      # Returns whether the font is italic.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def italic?
        @italic ? true : false
      end

      # Returns whether the font has strikethrough.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def strike?
        @strike ? true : false
      end

      # Returns whether the font has outline effect.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def outline?
        @outline ? true : false
      end

      # Returns whether the font has shadow effect.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def shadow?
        @shadow ? true : false
      end

      # Returns whether the font is condensed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def condense?
        @condense ? true : false
      end

      # Returns whether the font is extended.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def extend?
        @extend ? true : false
      end
    end

    # One stop of a gradient fill (<stop>): a position along the gradient and the color there.
    #
    # @example
    #   stop = Elements::GradientStop.new(position: 0.5, color: "FF0000")
    #   stop.color #=> #<Xlsxrb::Elements::Color rgb="FFFF0000", ...>
    #
    # @api public
    class GradientStop
      include MetadataRecord

      value_attributes :position, :color

      # Position along the gradient, from 0.0 to 1.0.
      attr_reader :position #: Float?
      # Color at the position, or nil.
      attr_reader :color #: Elements::Color?

      # @param position [Numeric, nil] Position along the gradient, from 0 to 1; kept as a Float.
      # @param color [Elements::Color, Hash, String, Symbol, nil] Color at the position.
      # @raise [ArgumentError] If +color+ is not a color.
      #: (?position: Numeric?, ?color: (Elements::Color | Hash[Symbol, untyped] | String | Symbol)?) -> void
      def initialize(position: nil, color: nil)
        @position = MetadataRecord.float(position)
        @color = Color.normalize(color)
        freeze
      end
    end

    # Gradient of a fill (<gradientFill>): its kind, its direction or bounds, and its stops.
    #
    # The gradient of a cell and the one of a shape or a chart ({DrawingGradient}) have the names and the units of
    # their own elements. This one has its direction as +degree+ and the positions of its stops from 0 to 1; the
    # other has +angle+ and positions from 0 to 100, in percent. The Hash of one does not make the other.
    #
    # @example
    #   gradient = Elements::GradientFill.new(type: :linear, degree: 90, stops: [{ position: 0, color: "FFFFFF" }, { position: 1, color: "4F81BD" }])
    #   gradient.degree        #=> 90.0
    #   gradient.stops.size    #=> 2
    #
    # @api public
    class GradientFill
      include MetadataRecord

      value_attributes :type, :degree, :left, :right, :top, :bottom, :stops

      # Kind of gradient (`:linear` or `:path`), or nil.
      attr_reader :type #: (Symbol | String)?
      # Angle of a linear gradient in degrees, or nil.
      attr_reader :degree #: Float?
      # Left bound of the inner rectangle of a path gradient, from 0.0 to 1.0, or nil.
      attr_reader :left #: Float?
      # Right bound of the inner rectangle of a path gradient, or nil.
      attr_reader :right #: Float?
      # Top bound of the inner rectangle of a path gradient, or nil.
      attr_reader :top #: Float?
      # Bottom bound of the inner rectangle of a path gradient, or nil.
      attr_reader :bottom #: Float?
      # Stops of the gradient, in the order the file has them; empty without stops.
      attr_reader :stops #: Array[Elements::GradientStop]

      # @param type [Symbol, String, nil] Kind of gradient; an OOXML name such as "linear" becomes its Symbol.
      # @param degree [Numeric, nil] Angle of a linear gradient in degrees; kept as a Float.
      # @param left [Numeric, nil] Left bound of a path gradient; kept as a Float.
      # @param right [Numeric, nil] Right bound of a path gradient; kept as a Float.
      # @param top [Numeric, nil] Top bound of a path gradient; kept as a Float.
      # @param bottom [Numeric, nil] Bottom bound of a path gradient; kept as a Float.
      # @param stops [Array<Elements::GradientStop, Hash>, nil] Stops: each an {Elements::GradientStop}, or a Hash of its
      #   keywords (+{ position: 0, color: "FFFFFF" }+).
      # @raise [ArgumentError] If +stops+ is not an Array of these, or a Hash has an unknown key.
      #: (?type: (Symbol | String)?, ?degree: Numeric?, ?left: Numeric?, ?right: Numeric?, ?top: Numeric?, ?bottom: Numeric?, ?stops: Array[Elements::GradientStop | Hash[Symbol, untyped]]?) -> void
      def initialize(type: nil, degree: nil, left: nil, right: nil, top: nil, bottom: nil, stops: nil)
        @type = Enums.from_xml(:gradient_type, type)
        @degree = MetadataRecord.float(degree)
        @left = MetadataRecord.float(left)
        @right = MetadataRecord.float(right)
        @top = MetadataRecord.float(top)
        @bottom = MetadataRecord.float(bottom)
        @stops = MetadataRecord.parts(GradientStop, :stops, stops) || EMPTY_ARRAY
        freeze
      end
    end

    # Fill style definition in stylesheet (<fill>).
    #
    # +gradient+ describes a <gradientFill> in place of a pattern: an {Elements::GradientFill}, or a
    # Hash of its keywords, { type:, degree:, left:, right:, top:, bottom:, stops: [{ position:, color: }] }.
    # @api public
    class Fill
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the colors, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { foreground_color: :fg_color, background_color: :bg_color }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :pattern_type, :fg_color, :bg_color, :gradient

      # Fill pattern type (:solid, :gray125, :none, etc.).
      attr_reader :pattern_type #: (Symbol | String)?
      # Gradient that the fill has in place of a pattern, or nil.
      attr_reader :gradient #: Elements::GradientFill?

      # The colors are also taken as +foreground_color:+ and +background_color:+, the names that
      # version 0.4.0 gives them; a color given under both of its names raises ArgumentError.
      #
      #: (?pattern_type: (Symbol | String)?, ?fg_color: (Elements::Color | Hash[Symbol, untyped] | String | Symbol)?, ?bg_color: (Elements::Color | Hash[Symbol, untyped] | String | Symbol)?, ?gradient: (Elements::GradientFill | Hash[Symbol, untyped])?) -> void
      def initialize(pattern_type: nil, fg_color: nil, bg_color: nil, gradient: nil)
        @pattern_type = Enums.from_xml(:pattern_type, pattern_type)
        @fg_color = Color.normalize(fg_color)
        @bg_color = Color.normalize(bg_color)
        @gradient = MetadataRecord.part(GradientFill, :gradient, gradient)
        freeze
      end

      # The attributes of a pattern, under each of their names.
      PATTERN_ATTRIBUTES = %i[pattern_type foreground_color background_color fg_color bg_color].freeze
      private_constant :PATTERN_ATTRIBUTES

      # Returns a copy with the given attributes replaced. A pattern or its color takes away a gradient, and a gradient
      # takes away a pattern, as a fill has one of them.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Fill]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        pattern = PATTERN_ATTRIBUTES.any? { |name| changes[name] }
        if changes[:gradient] then pattern ? super : super(pattern_type: nil, fg_color: nil, bg_color: nil, **changes)
        elsif pattern && !changes.key?(:gradient) then super(gradient: nil, **changes)
        else super
        end
      end

      # Returns the foreground color of the pattern (<fgColor>), or nil.
      #
      # @return [Elements::Color, nil]
      # @api public
      #: () -> Elements::Color?
      def foreground_color
        @fg_color
      end

      # Returns the background color of the pattern (<bgColor>), or nil.
      #
      # @return [Elements::Color, nil]
      # @api public
      #: () -> Elements::Color?
      def background_color
        @bg_color
      end

      # Returns the foreground color of the pattern, or nil.
      #
      # @return [Elements::Color, nil]
      # @deprecated Removed in 0.4.0. Use {#foreground_color}.
      # @api public
      #: () -> Elements::Color?
      def fg_color
        Deprecation.warn("Elements::Fill#fg_color is deprecated and will be removed in 0.4.0; use foreground_color.")
        @fg_color
      end

      # Returns the background color of the pattern, or nil.
      #
      # @return [Elements::Color, nil]
      # @deprecated Removed in 0.4.0. Use {#background_color}.
      # @api public
      #: () -> Elements::Color?
      def bg_color
        Deprecation.warn("Elements::Fill#bg_color is deprecated and will be removed in 0.4.0; use background_color.")
        @bg_color
      end
    end

    # One side of a border in the stylesheet (<left>, <right>, <top>, <bottom>, <diagonal>,
    # <start>, <end>, <vertical>, or <horizontal>): a line style and a color.
    #
    # @example
    #   side = Elements::BorderSide.new(style: :thin, color: "FF0000")
    #   side.style #=> :thin
    #   side.color #=> #<Xlsxrb::Elements::Color rgb="FFFF0000" ...>
    #
    # @api public
    class BorderSide
      include MetadataRecord

      value_attributes :style, :color

      # Line style (`:thin`, `:medium`, `:dashed`, `:double`, etc.), or nil.
      attr_reader :style #: (Symbol | String | Integer)?
      # Line color, or nil.
      attr_reader :color #: Elements::Color?

      # Returns +side+ as a BorderSide: nil and a BorderSide as they are, and a Hash of the
      # keywords of {#initialize} as a new BorderSide.
      #
      # @api private
      # @param name [Symbol] The attribute that holds the side, for the error message.
      # @param side [Elements::BorderSide, Hash, nil]
      # @return [Elements::BorderSide, nil]
      # @raise [ArgumentError] If +side+ is none of these, or the Hash has an unknown key.
      #: (Symbol name, untyped side) -> Elements::BorderSide?
      def self.normalize(name, side)
        case side
        when nil, BorderSide then side
        when Hash then new(**side)
        else raise ArgumentError, "#{name} must be an Elements::BorderSide, a Hash, or nil (got #{side.inspect})"
        end
      end

      # @param style [Symbol, String, nil] Line style; an OOXML name such as "mediumDashed" becomes its Symbol.
      # @param color [Elements::Color, String, Symbol, Hash, nil] Line color in any form {Elements::Color.normalize} takes.
      #: (?style: (Symbol | String | Integer)?, ?color: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?) -> void
      def initialize(style: nil, color: nil)
        @style = Enums.from_xml(:border_style, style)
        @color = Color.normalize(color)
        freeze
      end
    end

    # Border style definition in stylesheet (<border>).
    # @api public
    class Border
      include MetadataRecord

      value_attributes :left, :right, :top, :bottom, :diagonal, :diagonal_up, :diagonal_down, :start, :end, :vertical, :horizontal, :outline

      # Left side.
      attr_reader :left #: Elements::BorderSide?
      # Right side.
      attr_reader :right #: Elements::BorderSide?
      # Top side.
      attr_reader :top #: Elements::BorderSide?
      # Bottom side.
      attr_reader :bottom #: Elements::BorderSide?
      # Diagonal line.
      attr_reader :diagonal #: Elements::BorderSide?
      # Leading side in the reading direction.
      attr_reader :start #: Elements::BorderSide?
      # Trailing side in the reading direction.
      attr_reader :end #: Elements::BorderSide?
      # Inner vertical line of a range.
      attr_reader :vertical #: Elements::BorderSide?
      # Inner horizontal line of a range.
      attr_reader :horizontal #: Elements::BorderSide?

      # Each side is an {Elements::BorderSide}, a Hash of its keywords (+{ style: :thin, color: "FF0000" }+), or nil.
      #
      # @raise [ArgumentError] If a side is something else, or its Hash has an unknown key.
      #: (?left: (Elements::BorderSide | Hash[Symbol, untyped])?, ?right: (Elements::BorderSide | Hash[Symbol, untyped])?, ?top: (Elements::BorderSide | Hash[Symbol, untyped])?, ?bottom: (Elements::BorderSide | Hash[Symbol, untyped])?, ?diagonal: (Elements::BorderSide | Hash[Symbol, untyped])?, ?diagonal_up: bool?, ?diagonal_down: bool?, ?start: (Elements::BorderSide | Hash[Symbol, untyped])?, ?end: (Elements::BorderSide | Hash[Symbol, untyped])?, ?vertical: (Elements::BorderSide | Hash[Symbol, untyped])?, ?horizontal: (Elements::BorderSide | Hash[Symbol, untyped])?, ?outline: bool?) -> void
      def initialize(left: nil, right: nil, top: nil, bottom: nil, diagonal: nil, diagonal_up: nil, diagonal_down: nil, start: nil, end: nil, vertical: nil, horizontal: nil, outline: nil)
        @left = BorderSide.normalize(:left, left)
        @right = BorderSide.normalize(:right, right)
        @top = BorderSide.normalize(:top, top)
        @bottom = BorderSide.normalize(:bottom, bottom)
        @diagonal = BorderSide.normalize(:diagonal, diagonal)
        @diagonal_up = diagonal_up
        @diagonal_down = diagonal_down
        @start = BorderSide.normalize(:start, start)
        @end = BorderSide.normalize(:end, binding.local_variable_get(:end))
        @vertical = BorderSide.normalize(:vertical, vertical)
        @horizontal = BorderSide.normalize(:horizontal, horizontal)
        @outline = outline
        freeze
      end

      # Returns whether diagonal up border is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def diagonal_up?
        @diagonal_up ? true : false
      end

      # Returns whether diagonal down border is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def diagonal_down?
        @diagonal_down ? true : false
      end

      # Returns whether outline borders are enabled (defaults to true per ECMA-376).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def outline?
        @outline.nil? || @outline ? true : false
      end
    end

    # Alignment style definition in stylesheet (<alignment>).
    # @api public
    class Alignment
      include MetadataRecord

      value_attributes(
        :horizontal, :vertical, :wrap_text, :text_rotation, :indent,
        :relative_indent, :shrink_to_fit, :reading_order, :justify_last_line
      )

      # Horizontal alignment (`left`, `center`, `right`, `fill`, `justify`, etc.).
      attr_reader :horizontal #: (String | Symbol)?
      # Vertical alignment (`top`, `center`, `bottom`, `justify`, `distributed`).
      attr_reader :vertical #: (String | Symbol)?
      # Text rotation as the file has it: 0 to 90 degrees up, 91 to 180 for -1 to -90, or 255 for stacked letters.
      # Version 0.4.0 returns -90 to -1 in place of 91 to 180.
      attr_reader :text_rotation #: Numeric?
      # Horizontal indentation level count.
      attr_reader :indent #: Integer?
      # Additional indentation delta in differential formats.
      attr_reader :relative_indent #: Integer?
      # Reading order (`0` context, `1` left-to-right, `2` right-to-left).
      attr_reader :reading_order #: Integer?

      #: (?horizontal: (String | Symbol)?, ?vertical: (String | Symbol)?, ?wrap_text: bool?, ?text_rotation: Numeric?, ?indent: Integer?, ?relative_indent: Integer?, ?shrink_to_fit: bool?, ?reading_order: Integer?, ?justify_last_line: bool?) -> void
      def initialize(horizontal: nil, vertical: nil, wrap_text: nil, text_rotation: nil, indent: nil, relative_indent: nil, shrink_to_fit: nil, reading_order: nil, justify_last_line: nil)
        @horizontal = Enums.from_xml(:horizontal_alignment, horizontal)
        @vertical = Enums.from_xml(:vertical_alignment, vertical)
        @wrap_text = wrap_text
        @text_rotation = text_rotation
        @indent = indent
        @relative_indent = relative_indent
        @shrink_to_fit = shrink_to_fit
        @reading_order = reading_order
        @justify_last_line = justify_last_line
        freeze
      end

      # Returns whether text wrapping is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def wrap_text?
        @wrap_text ? true : false
      end

      # Returns whether shrink to fit is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def shrink_to_fit?
        @shrink_to_fit ? true : false
      end

      # Returns whether justify last line is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def justify_last_line?
        @justify_last_line ? true : false
      end
    end

    # Cell protection style definition in stylesheet (<protection>, CT_CellProtection).
    # @api public
    class CellProtection
      include MetadataRecord

      value_attributes :locked, :hidden

      #: (?locked: bool?, ?hidden: bool?) -> void
      def initialize(locked: nil, hidden: nil)
        @locked = locked
        @hidden = hidden
        freeze
      end

      # Returns whether the cell is locked (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def locked?
        @locked.nil? || @locked ? true : false
      end

      # Returns whether the cell formula is hidden.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @hidden ? true : false
      end
    end

    # Cell format record in stylesheet (<xf> in <cellXfs> or <cellStyleXfs>).
    # @api public
    class CellFormat
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { number_format_id: :num_fmt_id, cell_style_format_id: :xf_id }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes(
        :num_fmt_id, :font_id, :fill_id, :border_id, :xf_id,
        :apply_number_format, :apply_font, :apply_fill, :apply_border,
        :apply_alignment, :apply_protection, :alignment, :protection,
        :quote_prefix, :pivot_button
      )

      # Zero-based font index (`fontId`).
      attr_reader :font_id #: Integer?
      # Zero-based fill index (`fillId`).
      attr_reader :fill_id #: Integer?
      # Zero-based border index (`borderId`).
      attr_reader :border_id #: Integer?
      # Cell alignment configuration, or nil.
      attr_reader :alignment #: Elements::Alignment?
      # Cell protection configuration, or nil.
      attr_reader :protection #: Elements::CellProtection?

      # +num_fmt_id:+ is also taken as +number_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      # +xf_id:+ is also taken as +cell_style_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?num_fmt_id: Integer?, ?font_id: Integer?, ?fill_id: Integer?, ?border_id: Integer?, ?xf_id: Integer?, ?apply_number_format: bool?, ?apply_font: bool?, ?apply_fill: bool?, ?apply_border: bool?, ?apply_alignment: bool?, ?apply_protection: bool?, ?alignment: (Elements::Alignment | Hash[Symbol, untyped])?, ?protection: (Elements::CellProtection | Hash[Symbol, untyped])?, ?quote_prefix: bool?, ?pivot_button: bool?) -> void
      def initialize(
        num_fmt_id: nil, font_id: nil, fill_id: nil, border_id: nil, xf_id: nil,
        apply_number_format: nil, apply_font: nil, apply_fill: nil, apply_border: nil,
        apply_alignment: nil, apply_protection: nil, alignment: nil, protection: nil,
        quote_prefix: nil, pivot_button: nil
      )
        @num_fmt_id = num_fmt_id
        @font_id = font_id
        @fill_id = fill_id
        @border_id = border_id
        @xf_id = xf_id
        @apply_number_format = apply_number_format
        @apply_font = apply_font
        @apply_fill = apply_fill
        @apply_border = apply_border
        @apply_alignment = apply_alignment
        @apply_protection = apply_protection
        @alignment = case alignment
                     when Hash then Alignment.new(**alignment)
                     else alignment
                     end
        @protection = case protection
                      when Hash then CellProtection.new(**protection)
                      else protection
                      end
        @quote_prefix = quote_prefix
        @pivot_button = pivot_button
        freeze
      end

      # Returns the index of the cell style format that the format is based on (`xfId`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def cell_style_format_id
        @xf_id
      end

      # Returns the index of the cell style format that the format is based on (`xfId`), or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#cell_style_format_id}.
      # @api public
      #: () -> Integer?
      def xf_id
        Deprecation.warn("Elements::CellFormat#xf_id is deprecated and will be removed in 0.4.0; use cell_style_format_id.")
        @xf_id
      end

      # Returns the id of the number format (`numFmtId`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def number_format_id
        @num_fmt_id
      end

      # Returns the id of the number format (`numFmtId`), or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#number_format_id}.
      # @api public
      #: () -> Integer?
      def num_fmt_id
        Deprecation.warn("Elements::CellFormat#num_fmt_id is deprecated and will be removed in 0.4.0; use number_format_id.")
        @num_fmt_id
      end

      # Returns whether quote prefix is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def quote_prefix?
        @quote_prefix ? true : false
      end

      # Returns whether pivot button is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def pivot_button?
        @pivot_button ? true : false
      end

      # Returns whether number format is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_number_format?
        @apply_number_format ? true : false
      end

      # Returns whether font is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_font?
        @apply_font ? true : false
      end

      # Returns whether fill is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_fill?
        @apply_fill ? true : false
      end

      # Returns whether border is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_border?
        @apply_border ? true : false
      end

      # Returns whether alignment is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_alignment?
        @apply_alignment ? true : false
      end

      # Returns whether protection is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_protection?
        @apply_protection ? true : false
      end
    end

    # Part of an image that is shown (<a:srcRect>): how much of each side is cropped, as a
    # share of the width or height of the image. {Image#source_rect} gives the sides in percent,
    # and {Image#src_rect}, which 0.4.0 removes, in thousandths of a percent.
    #
    # @example
    #   rect = Elements::SourceRect.new(top: 10, left: 5)
    #   rect.top #=> 10
    #
    # @api public
    class SourceRect
      include MetadataRecord

      value_attributes :top, :bottom, :left, :right

      # Crop from the top edge (`t`), or nil.
      attr_reader :top #: (Integer | Float)?
      # Crop from the bottom edge (`b`), or nil.
      attr_reader :bottom #: (Integer | Float)?
      # Crop from the left edge (`l`), or nil.
      attr_reader :left #: (Integer | Float)?
      # Crop from the right edge (`r`), or nil.
      attr_reader :right #: (Integer | Float)?

      # @param top [Integer, Float, nil] Crop from the top edge.
      # @param bottom [Integer, Float, nil] Crop from the bottom edge.
      # @param left [Integer, Float, nil] Crop from the left edge.
      # @param right [Integer, Float, nil] Crop from the right edge.
      #: (?top: (Integer | Float)?, ?bottom: (Integer | Float)?, ?left: (Integer | Float)?, ?right: (Integer | Float)?) -> void
      def initialize(top: nil, bottom: nil, left: nil, right: nil)
        @top = top
        @bottom = bottom
        @left = left
        @right = right
        freeze
      end
    end

    # Number format of a differential format (<numFmt> in <dxf>): an id and a format code.
    #
    # @example
    #   format = Elements::NumberFormat.new(number_format_id: 164, format_code: "0.00")
    #   format.format_code #=> "0.00"
    #
    # @api public
    class NumberFormat
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { number_format_id: :num_fmt_id }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :num_fmt_id, :format_code

      # Number format code (`formatCode`), or nil.
      attr_reader :format_code #: String?

      # @param num_fmt_id [Integer, nil] Number format id; 164 and above for a custom format.
      # @param format_code [String, nil] Number format code, such as "0.00".
      # +num_fmt_id:+ is also taken as +number_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?num_fmt_id: Integer?, ?format_code: String?) -> void
      def initialize(num_fmt_id: nil, format_code: nil)
        @num_fmt_id = num_fmt_id
        @format_code = format_code
        freeze
      end

      # Returns the number format id (`numFmtId`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def number_format_id
        @num_fmt_id
      end

      # Returns the number format id (`numFmtId`), or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#number_format_id}.
      # @api public
      #: () -> Integer?
      def num_fmt_id
        Deprecation.warn("Elements::NumberFormat#num_fmt_id is deprecated and will be removed in 0.4.0; use number_format_id.")
        @num_fmt_id
      end
    end

    # Differential format in stylesheet (<dxf> in <dxfs>).
    # @api public
    class DifferentialFormat
      include MetadataRecord

      value_attributes :font, :fill, :border, :number_format, :alignment, :protection

      # Differential font override, or nil.
      attr_reader :font #: Elements::Font?
      # Differential fill override, or nil.
      attr_reader :fill #: Elements::Fill?
      # Differential border override, or nil.
      attr_reader :border #: Elements::Border?
      # Differential number format, or nil.
      attr_reader :number_format #: Elements::NumberFormat?
      # Differential alignment override, or nil.
      attr_reader :alignment #: Elements::Alignment?
      # Differential protection override, or nil.
      attr_reader :protection #: Elements::CellProtection?

      # @param font [Elements::Font, Hash, nil] Differential font.
      # @param fill [Elements::Fill, Hash, nil] Differential fill.
      # @param border [Elements::Border, Hash, nil] Differential border.
      # @param number_format [Elements::NumberFormat, Hash, nil] Differential number format: an
      #   {Elements::NumberFormat}, or a Hash of its keywords (+{ number_format_id: 164, format_code: "0.00" }+).
      # @param alignment [Elements::Alignment, Hash, nil] Differential alignment.
      # @param protection [Elements::CellProtection, Hash, nil] Differential protection.
      # @raise [ArgumentError] If +number_format+ is none of these, or the Hash has an unknown key.
      #: (?font: (Elements::Font | Hash[Symbol, untyped])?, ?fill: (Elements::Fill | Hash[Symbol, untyped])?, ?border: (Elements::Border | Hash[Symbol, untyped])?, ?number_format: (Elements::NumberFormat | Hash[Symbol, untyped])?, ?alignment: (Elements::Alignment | Hash[Symbol, untyped])?, ?protection: (Elements::CellProtection | Hash[Symbol, untyped])?) -> void
      def initialize(font: nil, fill: nil, border: nil, number_format: nil, alignment: nil, protection: nil)
        # Differential styles from the styles reader name these members :vert_align and :pattern.
        @font = case font
                when Hash then Font.new(vertical_align: font[:vert_align], **font.except(:vert_align))
                else font
                end
        @fill = case fill
                when Hash then Fill.new(pattern_type: fill[:pattern], **fill.except(:pattern))
                else fill
                end
        @border = case border
                  when Hash then Border.new(**border)
                  else border
                  end
        @number_format = MetadataRecord.part(NumberFormat, :number_format, number_format)
        @alignment = case alignment
                     when Hash then Alignment.new(**alignment)
                     else alignment
                     end
        @protection = case protection
                      when Hash then CellProtection.new(**protection)
                      else protection
                      end
        freeze
      end
    end

    # Named cell style in stylesheet (<cellStyle> in <cellStyles>).
    # @api public
    class CellStyle
      include MetadataRecord

      include RenamedAttributes
      singleton_class.prepend(RenamedAttributes::Keywords)

      # The names that version 0.4.0 gives the attributes, with the attributes that hold them.
      RENAMED_ATTRIBUTES = { outline_level: :i_level, cell_style_format_id: :xf_id }.freeze
      private_constant :RENAMED_ATTRIBUTES

      value_attributes :name, :xf_id, :builtin_id, :i_level, :hidden, :custom_builtin

      # Named cell style title (e.g. "Normal").
      attr_reader :name #: String?
      # Built-in style index (`builtinId`).
      attr_reader :builtin_id #: Integer?

      # +i_level:+ is also taken as +outline_level:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      # +xf_id:+ is also taken as +cell_style_format_id:+, the name that version 0.4.0 gives it; giving both raises ArgumentError.
      #
      #: (?name: String?, ?xf_id: Integer?, ?builtin_id: Integer?, ?i_level: Integer?, ?hidden: bool?, ?custom_builtin: bool?) -> void
      def initialize(name: nil, xf_id: nil, builtin_id: nil, i_level: nil, hidden: nil, custom_builtin: nil)
        @name = name
        @xf_id = xf_id
        @builtin_id = builtin_id
        @i_level = i_level
        @hidden = hidden
        @custom_builtin = custom_builtin
        freeze
      end

      # Returns the index of the cell style format of the style (`xfId`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def cell_style_format_id
        @xf_id
      end

      # Returns the index of the cell style format of the style (`xfId`), or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#cell_style_format_id}.
      # @api public
      #: () -> Integer?
      def xf_id
        Deprecation.warn("Elements::CellStyle#xf_id is deprecated and will be removed in 0.4.0; use cell_style_format_id.")
        @xf_id
      end

      # Returns the outline level that the style is for (`iLevel`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def outline_level
        @i_level
      end

      # Returns the outline level that the style is for (`iLevel`), or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Use {#outline_level}.
      # @api public
      #: () -> Integer?
      def i_level
        Deprecation.warn("Elements::CellStyle#i_level is deprecated and will be removed in 0.4.0; use outline_level.")
        @i_level
      end

      # Returns whether the cell style is hidden from Excel's style gallery UI.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @hidden ? true : false
      end

      # Returns whether this built-in cell style definition has been customized.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def custom_builtin?
        @custom_builtin ? true : false
      end
    end

    # Color definition in stylesheet (<color>, CT_Color).
    # @api public
    class Color
      include MetadataRecord

      value_attributes :rgb, :indexed, :theme, :tint, :auto

      # Uppercase 8-digit ARGB hex string (e.g. "FFFF0000"), or nil.
      attr_reader :rgb #: String?
      # Indexed color table entry.
      attr_reader :indexed #: Integer?
      # Theme color slot index.
      attr_reader :theme #: Integer?
      # Color tint adjustment (-1.0..1.0).
      attr_reader :tint #: Float?

      #: (?rgb: (String | Symbol)?, ?indexed: Integer?, ?theme: Integer?, ?tint: Numeric?, ?auto: bool?) -> void
      def initialize(rgb: nil, indexed: nil, theme: nil, tint: nil, auto: nil)
        @rgb = self.class.normalize_rgb(rgb)
        raise ArgumentError, "invalid color indexed value: #{indexed.inspect} (expected non-negative Integer)" unless self.class.valid_index?(indexed)
        raise ArgumentError, "invalid color theme value: #{theme.inspect} (expected non-negative Integer)" unless self.class.valid_index?(theme)
        # A Range of Integers covers a Float inside it, and no NaN, no infinity, and nothing that is not
        # Numeric. A Range of Floats raises for NaN from Ruby 4.1.
        raise ArgumentError, "invalid color tint value: #{tint.inspect} (expected Numeric in -1.0..1.0)" unless tint.nil? || (-1..1).cover?(tint)
        raise ArgumentError, "invalid color auto value: #{auto.inspect} (expected true, false, or nil)" unless [nil, true, false].include?(auto)

        @indexed = indexed
        @theme = theme
        @tint = tint&.to_f
        @auto = auto
        freeze
      end

      # What a color is given by, one of them for each color.
      KINDS = %i[rgb indexed theme auto].freeze
      private_constant :KINDS

      # Returns a copy with the given attributes replaced. A color given another way takes away what gave the old one,
      # with its tint, as Excel shows the theme color of a color that has an RGB value too.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Color]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        given = KINDS.select { |kind| changes[kind] }
        return super if given.empty?

        held = to_h
        left = given.all? { |kind| held[kind] } ? KINDS : [*KINDS, :tint]
        super(**(left - given).to_h { |name| [name, nil] }, **changes)
      end

      # Returns whether automatic color is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def auto?
        @auto ? true : false
      end

      # Returns whether +value+ can be an indexed or theme color number: nil or a non-negative Integer.
      #
      # @api private
      #: (untyped value) -> bool?
      def self.valid_index?(value)
        case value
        when nil then true
        when Integer then value >= 0
        end
      end

      # Normalizes any supported SpreadsheetML color input to an {Elements::Color}, or returns nil.
      # Raises ArgumentError for unrecognized inputs per ADR 0032.
      #
      # @param spec [Elements::Color, String, Symbol, Hash, nil]
      # @return [Elements::Color, nil]
      # @api private
      #: (untyped spec) -> Elements::Color?
      def self.normalize(spec)
        case spec
        when nil, Color
          spec
        when Symbol, String
          new(rgb: spec)
        when Hash
          raise ArgumentError, "invalid color: {} (empty color hash)" if spec.empty?

          normalized = StrictKeywords.normalize(self, spec)
          new(**normalized)
        else
          raise ArgumentError, "invalid color: #{spec.inspect}"
        end
      end

      # Normalizes a hex String or named color Symbol to uppercase 8-character AARRGGBB.
      #
      # @param rgb [String, Symbol, nil]
      # @return [String, nil]
      # @api private
      #: (untyped rgb) -> String?
      def self.normalize_rgb(rgb)
        case rgb
        when nil
          nil
        when Symbol
          StyleBuilder.named_color_rgb(rgb) || raise(ArgumentError, "invalid color: #{rgb.inspect}")
        when /\A#\h{3}\z/
          "FF#{rgb.delete_prefix("#").gsub(/./, '\0\0').upcase}"
        when /\A#?\h{6}\z/
          "FF#{rgb.delete_prefix("#").upcase}"
        when /\A#?\h{8}\z/
          rgb.delete_prefix("#").upcase
        else
          raise ArgumentError, "invalid color rgb: #{rgb.inspect}"
        end
      end

      # Folds legacy flat listener tab_color_* keys into a single :tab_color Elements::Color entry.
      #
      # @param props [Hash]
      # @return [Hash]
      # @api private
      #: (Hash[Symbol, untyped] props) -> Hash[Symbol, untyped]
      def self.fold_tab_color(props)
        return props unless props.key?(:tab_color_theme) || props.key?(:tab_color_tint) || props.key?(:tab_color_indexed) || props.key?(:tab_color_auto)

        folded = props.dup
        theme = folded.delete(:tab_color_theme)
        tint = folded.delete(:tab_color_tint)
        indexed = folded.delete(:tab_color_indexed)
        auto = folded.delete(:tab_color_auto)
        given = folded[:tab_color]
        folded[:tab_color] = if given.nil?
                               new(theme: theme, indexed: (indexed unless theme), auto: (true if auto && !theme && !indexed), tint: tint) if theme || indexed || auto
                             elsif tint && !given.is_a?(Color)
                               new(rgb: given, tint: tint)
                             else
                               given
                             end
        folded
      end
    end

    # Old key names that readers and builders still emit next to the member they were renamed to
    # (see StrictKeywords).
    FreezePane::KEY_ALIASES = { col: :column }.freeze
    SplitPane::KEY_ALIASES = { row: :y_split, column: :x_split, col: :x_split }.freeze
    SheetFormat::KEY_ALIASES = { default_col_width: :default_column_width, base_col_width: :base_column_width, outline_level_col: :outline_level_column }.freeze
    SortState::KEY_ALIASES = { sort_conditions: :conditions }.freeze
    Table::KEY_ALIASES = { style: :style_info }.freeze
    SparklineGroup::KEY_ALIASES = { display_empty: :display_empty_cells_as, max: :manual_max, min: :manual_min }.freeze
    Sparkline::KEY_ALIASES = { data_ref: :formula, location_ref: :sqref }.freeze
    AppProperties::KEY_ALIASES = { application: :app_name }.freeze
    TableColumn::KEY_ALIASES = { data_formula: :calculated_column_formula }.freeze
    Font::KEY_ALIASES = { sz: :size, vert_align: :vertical_align }.freeze
    # The font with no attribute set, which a rich text run holds as no font.
    RichTextRun::NO_FONT = Font.new
    RichTextRun.private_constant :NO_FONT
    Fill::KEY_ALIASES = { pattern: :pattern_type }.freeze
    BackgroundImage::KEY_ALIASES = { ext: :extension, file_data: :data }.freeze
    SheetProtection::KEY_ALIASES = { password: :legacy_password_hash }.freeze
    ProtectedRange::KEY_ALIASES = { password: :legacy_password_hash }.freeze
    WorkbookProtection::KEY_ALIASES = {
      password: :legacy_password_hash,
      workbook_password: :legacy_password_hash,
      revisions_password: :legacy_revisions_password_hash
    }.freeze
    ThreadedComment::KEY_ALIASES = { dt: :created_at, timestamp: :created_at, done: :resolved, person_id: :author_id, user_id: :author_id }.freeze
  end
end
