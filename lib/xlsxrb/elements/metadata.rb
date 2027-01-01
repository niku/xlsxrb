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

      # Returns +values+ as {.parts} does, and an empty Array for nil.
      #
      # @api private
      #: (untyped klass, Symbol name, untyped values) -> Array[untyped]
      def self.list(klass, name, values)
        parts(klass, name, values) || EMPTY_ARRAY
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
        when Enumerable, nil then value
        else value.respond_to?(:to_h) ? value.to_h : value
        end
      end

      # Returns whether all attributes are nil or empty.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty?
        # to_h leaves out the attributes that are nil, and some that are empty.
        to_h.each_value.all? { |v| v.respond_to?(:empty?) && v.empty? }
      end

      # Returns the attributes as {#deconstruct_keys} does, without the lists that can be left out and have
      # nothing in them.
      #
      # @api private
      #: () -> Hash[Symbol, untyped]
      def filled_attributes
        lists = self.class.const_get(:VALUE_LISTS)
        deconstruct_keys(nil).reject { |name, value| lists.include?(name) && value.empty? }
      end

      # Converts the value object to a Hash of its attributes, without those that are nil and the lists that
      # can be left out and have nothing in them.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        ivars = self.class.const_get(:VALUE_IVARS)
        lists = self.class.const_get(:VALUE_LISTS)
        res = {} #: Hash[Symbol, untyped]
        ivars.each do |name, ivar|
          val = instance_variable_get(ivar)
          next if val.nil? || (lists.include?(name) && val.empty?)

          res[name] = case val
                      when Array then val.map { |v| MetadataRecord.plain(v) }.freeze
                      when Hash then val.each_value.any?(MetadataRecord) ? val.transform_values { |v| MetadataRecord.plain(v) }.freeze : val
                      else MetadataRecord.plain(val)
                      end
        end
        # Options are folded in under the attributes, which take precedence over them.
        res.delete(:options)&.each { |ok, ov| res[ok] ||= ov }
        res.freeze
      end
    end

    # Keeps the name that +paragraph_properties+ of a text had before 0.5.1, +paragraph+, until 0.6.0.
    #
    # @api private
    module ParagraphName # :nodoc: all
      # Gives the constructor the formatting of a paragraph under its new name.
      module Keywords
        # @rbs %a{rbs:test:skip}
        #: (**untyped kwargs) -> untyped
        def new(**kwargs)
          super(**DslHelpers.paragraph_properties(kwargs, name))
        end
      end

      #: (Module base) -> void
      def self.included(base)
        base.singleton_class.prepend(Keywords)
      end

      # Returns {#paragraph_properties}.
      #
      # @deprecated Use {#paragraph_properties}. 0.6.0 removes this name.
      # @return [Elements::DrawingParagraph, nil]
      # @api public
      # @rbs %a{rbs:test:skip}
      #: () -> Elements::DrawingParagraph?
      def paragraph
        Deprecation.warn("#{self.class.name.delete_prefix("Xlsxrb::")}#paragraph will be removed in version 0.6.0. Use paragraph_properties.") unless Deprecation.called_from_library?
        @paragraph_properties
      end

      # Returns the attributes with the old name in the place of +paragraph_properties+, as in 0.5.0. 0.6.0
      # gives the new name.
      #
      # @return [Hash{Symbol => Object}]
      #: () -> Hash[Symbol, untyped]
      def to_h
        super.to_h { |key, value| key == :paragraph_properties ? [:paragraph, Elements.handed_out(value)] : [key, value] }.freeze
      end

      # Returns the attributes for a pattern under both names.
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        return super if keys && !keys.include?(:paragraph)

        # Both are known as the ones of this object, so that the other one is taken where a caller gives one.
        properties = @paragraph_properties && Elements.handed_out(@paragraph_properties)
        held = super
        held = { **held, paragraph_properties: properties } if held.key?(:paragraph_properties)
        { **held, paragraph: properties }.freeze
      end

      #: () -> Hash[Symbol, untyped]
      def filled_attributes
        super.except(:paragraph)
      end

      # @rbs %a{rbs:test:skip}
      #: (**untyped changes) -> self
      def with(**changes)
        super(**DslHelpers.paragraph_properties(changes, self.class.name))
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

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { application: :app_name }.freeze
      private_constant :KEY_ALIASES

      REMOVED_KEYWORDS = { doc_security: "use :document_security", shared_doc: "use :shared_document" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :app_name, :app_version, :document_security, :scale_crop, :heading_pairs,
        :titles_of_parts, :manager, :company, :links_up_to_date, :shared_document,
        :hyperlink_base, :hyperlinks_changed
      )
      value_lists :heading_pairs, :titles_of_parts

      # Creating application name.
      attr_reader :app_name #: String?
      # Creating application version.
      attr_reader :app_version #: String?
      # Heading pairs metadata.
      attr_reader :heading_pairs #: Array[untyped]
      # Titles of document parts.
      attr_reader :titles_of_parts #: Array[untyped]
      # Manager name.
      attr_reader :manager #: String?
      # Company name.
      attr_reader :company #: String?
      # Base URL for relative hyperlinks.
      attr_reader :hyperlink_base #: String?

      #: (?app_name: String?, ?app_version: String?, ?document_security: Integer?, ?scale_crop: bool?, ?heading_pairs: Array[untyped]?, ?titles_of_parts: Array[untyped]?, ?manager: String?, ?company: String?, ?links_up_to_date: bool?, ?shared_document: bool?, ?hyperlink_base: String?, ?hyperlinks_changed: bool?) -> void
      def initialize(app_name: nil, app_version: nil, document_security: nil, scale_crop: nil, heading_pairs: nil, titles_of_parts: nil, manager: nil, company: nil, links_up_to_date: nil, shared_document: nil, hyperlink_base: nil, hyperlinks_changed: nil)
        @app_name = app_name
        @app_version = app_version
        @document_security = document_security
        @scale_crop = scale_crop
        @heading_pairs = heading_pairs || EMPTY_ARRAY
        @titles_of_parts = titles_of_parts || EMPTY_ARRAY
        @manager = manager
        @company = company
        @links_up_to_date = links_up_to_date
        @shared_document = shared_document
        @hyperlink_base = hyperlink_base
        @hyperlinks_changed = hyperlinks_changed
        freeze
      end

      # Returns the document security level code.
      attr_reader :document_security #: Integer?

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
        @shared_document ? true : false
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
      private_constant :ATTRIBUTE_TYPES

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
      private_constant :ATTRIBUTE_TYPES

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

      REMOVED_KEYWORDS = { full_calc_on_load: "use :full_calculation_on_load" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes :full_calculation_on_load

      ATTRIBUTE_TYPES = { full_calculation_on_load: :boolean }.freeze # :nodoc:
      private_constant :ATTRIBUTE_TYPES

      #: (?full_calculation_on_load: bool?) -> void
      def initialize(full_calculation_on_load: nil)
        @full_calculation_on_load = full_calculation_on_load
        freeze
      end

      # Returns whether full calculation is performed on load.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def full_calculation_on_load?
        @full_calculation_on_load ? true : false
      end
    end

    # Workbook protection settings (<workbookProtection>).
    # @api public
    class WorkbookProtection
      include MetadataRecord

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = {
        password: :legacy_password_hash,
        workbook_password: :legacy_password_hash,
        revisions_password: :legacy_revisions_password_hash
      }.freeze
      private_constant :KEY_ALIASES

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

    # User-defined custom document property (<property>).
    # @api public
    class CustomProperty
      include MetadataRecord

      TYPES = %i[string integer float boolean date].freeze
      private_constant :TYPES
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
      # @rbs %a{rbs:test:skip}
      #: (untyped value) -> Symbol
      def self.infer_type(value)
        Deprecation.warn_internal("Elements::CustomProperty.infer_type")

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
      # @rbs %a{rbs:test:skip}
      #: (untyped type, untyped value) -> Symbol
      def self.normalize_type!(type, value)
        Deprecation.warn_internal("Elements::CustomProperty.normalize_type!")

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
      # @rbs %a{rbs:test:skip}
      #: (untyped value, Symbol type) -> untyped
      def self.normalize_value(value, type)
        Deprecation.warn_internal("Elements::CustomProperty.normalize_value")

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
      # 0-based index of the sheet that the name is local to, or nil for a name of the workbook.
      attr_reader :local_sheet_id #: Integer?
      # Name of the sheet that the name is local to. A workbook gives its defined names the name of the sheet
      # at {#local_sheet_id}.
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

      # Returns a new defined name with the given attributes replaced. +local_sheet_id+ and +local_sheet_name+
      # say the same, so one that is given without the other replaces both.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [self]
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (**untyped changes) -> self
      def with(**changes)
        changes = { local_sheet_id: nil, local_sheet_name: nil, **changes } if changes.key?(:local_sheet_id) || changes.key?(:local_sheet_name)
        super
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
  end
end
