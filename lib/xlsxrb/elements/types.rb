# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    EMPTY_ERRORS = [].freeze # :nodoc:
    EMPTY_HASH = {}.freeze # :nodoc:
    EMPTY_CELLS = [].freeze # :nodoc:
    EMPTY_ARRAY = [].freeze # :nodoc:

    # Rejects keyword arguments that a value object does not have.
    #
    # Prepended to the singleton class of each value object, so Klass.new(**opts) raises
    # ArgumentError for an unknown key instead of dropping it. A class can declare
    # KEY_ALIASES, mapping old key names to the member they were renamed to: an alias is
    # dropped when its member is also given (readers emit both), and otherwise raises with
    # the new name.
    #
    # @api private
    module StrictKeywords # :nodoc: all
      # rbs-inline emits Class#new signatures strictly matching initialize defaults, while
      # KEY_ALIASES and negative tests pass alias/unknown keys at runtime. RBS 4.3 resolves
      # receiver signatures when checking prepended module methods.
      # @rbs %a{rbs:test:skip}
      #: (*untyped args, **untyped kwargs) -> untyped
      def new(*args, **kwargs)
        return super if kwargs.empty?

        allowed = const_get(:ALLOWED_KEYWORDS, false)
        return super if kwargs.each_key.all? { |key| allowed.include?(key) }

        super(*args, **StrictKeywords.normalize(self, kwargs))
      end

      # Removes alias keys whose member is also given; raises for any other unknown key.
      #
      # @param klass [Class] The value object class.
      # @param kwargs [Hash{Symbol => Object}] Keyword arguments given to new.
      # @return [Hash{Symbol => Object}]
      # @raise [ArgumentError] for an unknown key or an alias given without its member.
      #: (Class klass, Hash[Symbol, untyped] kwargs) -> Hash[Symbol, untyped]
      def self.normalize(klass, kwargs)
        if klass.const_defined?(:REMOVED_KEYWORDS, false)
          removed = klass.const_get(:REMOVED_KEYWORDS, false)
          kwargs.each_key do |key|
            next unless removed.key?(key)

            hint = removed[key]
            message = "unknown keyword: #{key.inspect} for #{klass.name}"
            message << "; #{hint}" if hint
            raise ArgumentError, message
          end
        end

        return kwargs if klass.const_get(:OPEN_KEYWORDS, false)

        allowed = klass.const_get(:ALLOWED_KEYWORDS, false)
        aliases = klass.const_defined?(:KEY_ALIASES, false) ? klass.const_get(:KEY_ALIASES, false) : {}
        result = kwargs.dup
        kwargs.each_key do |key|
          next if allowed.include?(key)

          member = aliases[key]
          if member && !kwargs[member].nil?
            result.delete(key)
            next
          end

          message = "unknown keyword: #{key.inspect} for #{klass.name}"
          if member
            message << "; use #{member.inspect}"
          elsif defined?(DidYouMean::SpellChecker) && (suggestion = DidYouMean::SpellChecker.new(dictionary: allowed.map(&:to_s)).correct(key.to_s).first)
            message << "; did you mean #{suggestion.to_sym.inspect}?"
          end
          raise ArgumentError, message
        end
        result
      end
    end

    # Shared value-object behavior for immutable, frozen {Xlsxrb::Elements} classes.
    #
    # Classes that include this module declare their value attributes via
    # +value_attributes+ and freeze instances at the end of +initialize+.
    #
    # @api public
    module ValueObject
      # Class-level helper defining the immutable attribute layout of a value object.
      #
      # @api private
      module ClassMethods
        # Declares the value attributes managed by {ValueObject}.
        #
        # @param names [Array<Symbol>] Ordered attribute names stored in matching instance variables.
        # @param extra_keywords [Array<Symbol>] Additional constructor keywords accepted alongside +names+.
        # @param open_keywords [Boolean] Whether constructors forward arbitrary unknown keywords via +**extra+.
        # @return [void]
        #: (*Symbol names, ?extra_keywords: Array[Symbol], ?open_keywords: bool) -> void
        def value_attributes(*names, extra_keywords: EMPTY_ARRAY, open_keywords: false)
          const_set(:VALUE_ATTRIBUTES, names.freeze)
          private_constant :VALUE_ATTRIBUTES
          const_set(:VALUE_IVARS, names.to_h { |n| [n, :"@#{n}"] }.freeze)
          private_constant :VALUE_IVARS
          const_set(:ALLOWED_KEYWORDS, (names | extra_keywords).freeze)
          private_constant :ALLOWED_KEYWORDS
          const_set(:OPEN_KEYWORDS, open_keywords ? true : false)
          private_constant :OPEN_KEYWORDS
          nil
        end
      end

      # Extends the including class with {ClassMethods}.
      #
      # @param base [Module] The class including {ValueObject}.
      # @return [void]
      #: (Module base) -> void
      def self.included(base)
        base.extend(ClassMethods)
      end

      # Returns true if +other+ is an instance of the same class with equal (`==`) attributes.
      #
      # @param other [Object]
      # @return [Boolean]
      # @api public
      #: (untyped other) -> bool
      def ==(other)
        return false unless other.instance_of?(self.class)

        self.class.const_get(:VALUE_IVARS, false).each_value do |ivar|
          return false unless instance_variable_get(ivar) == other.instance_variable_get(ivar)
        end
        true
      end

      # Returns true if +other+ is an instance of the same class with `eql?` attributes.
      #
      # @param other [Object]
      # @return [Boolean]
      # @api public
      #: (untyped other) -> bool
      def eql?(other)
        return false unless other.instance_of?(self.class)

        self.class.const_get(:VALUE_IVARS, false).each_value do |ivar|
          return false unless instance_variable_get(ivar).eql?(other.instance_variable_get(ivar))
        end
        true
      end

      # Computes a hash code derived from the class and all value attributes.
      #
      # @return [Integer]
      # @api public
      #: () -> Integer
      def hash
        values = [self.class] #: Array[untyped]
        self.class.const_get(:VALUE_IVARS, false).each_value do |ivar|
          values << instance_variable_get(ivar)
        end
        values.hash
      end

      # Returns a Hash of attribute values for keyword pattern matching (`in { ... }`).
      #
      # @param keys [Array<Symbol>, nil] Optional subset of requested keys, or nil for all keys.
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        ivars = self.class.const_get(:VALUE_IVARS, false)
        return ivars.transform_values { |ivar| instance_variable_get(ivar) } if keys.nil?

        result = {} #: Hash[Symbol, untyped]
        keys.each do |key|
          ivar = ivars[key]
          result[key] = instance_variable_get(ivar) if ivar
        end
        result
      end

      # Returns a new instance with specified keyword attributes replaced.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [self]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        return self if changes.empty?

        ivars = self.class.const_get(:VALUE_IVARS, false)
        current = ivars.transform_values { |ivar| instance_variable_get(ivar) }
        self.class.new(**current, **changes)
      end

      # Returns a Hash mapping every declared value attribute name to its value.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        self.class.const_get(:VALUE_IVARS, false).transform_values { |ivar| instance_variable_get(ivar) }
      end

      # Returns a human-readable string representation showing class name and attributes.
      #
      # @return [String]
      # @api public
      #: () -> String
      def inspect
        pairs = self.class.const_get(:VALUE_IVARS, false).map do |name, ivar|
          "#{name}=#{instance_variable_get(ivar).inspect}"
        end
        "#<#{self.class.name} #{pairs.join(", ")}>"
      end
    end

    # Represents an Excel formula with an optional cached value and calculation properties.
    #
    # @example Create a formula
    #   formula = Elements::Formula.new(expression: "SUM(A1:A10)")
    #
    # @api public
    class Formula
      include ValueObject
      singleton_class.prepend(StrictKeywords)

      KEY_ALIASES = {
        aca: :always_calculate_array,
        bx: :assign_to_name,
        dt2d: :data_table_2d,
        dtr: :data_table_row,
        r1: :data_table_ref1,
        r2: :data_table_ref2
      }.freeze

      value_attributes(
        :expression, :cached_value, :type, :ref, :shared_index, :calculate_always,
        :always_calculate_array, :assign_to_name, :data_table_2d, :data_table_row,
        :data_table_ref1, :data_table_ref2
      )

      # Excel formula expression without leading '=' (e.g. "SUM(A1:A10)").
      attr_reader :expression #: String
      # Optional precomputed cached value.
      attr_reader :cached_value #: untyped
      # Formula type (:normal, :array, :shared, :data_table), or nil.
      attr_reader :type #: (Symbol | String)?
      # Target cell or range reference, or nil.
      attr_reader :ref #: String?
      # Shared formula index, or nil.
      attr_reader :shared_index #: Integer?
      # First data table input cell reference (`r1`), or nil.
      attr_reader :data_table_ref1 #: String?
      # Second data table input cell reference (`r2`), or nil.
      attr_reader :data_table_ref2 #: String?

      # @param expression [String] Excel formula expression without leading '=' (e.g. "SUM(A1:A10)").
      # @param cached_value [Object, nil] Optional precomputed value.
      # @param type [Symbol, String, nil] Formula type (:shared, :array, etc.).
      # @param ref [String, nil] Target cell or range reference.
      # @param shared_index [Integer, nil] Shared formula index.
      # @param calculate_always [Boolean, nil] Force Excel to recalculate on open.
      # @param always_calculate_array [Boolean, nil] Always calculate array attribute (`aca`).
      # @param assign_to_name [Boolean, nil] Assigns formula to name flag (`bx`).
      # @param data_table_2d [Boolean, nil] 2D data table reference flag (`dt2D`).
      # @param data_table_row [Boolean, nil] 1D data table row reference flag (`dtr`).
      # @param data_table_ref1 [String, nil] First data table input cell reference (`r1`).
      # @param data_table_ref2 [String, nil] Second data table input cell reference (`r2`).
      #: (expression: String, ?cached_value: untyped, ?type: (Symbol | String)?, ?ref: String?, ?shared_index: Integer?, ?calculate_always: bool?, ?always_calculate_array: bool?, ?assign_to_name: bool?, ?data_table_2d: bool?, ?data_table_row: bool?, ?data_table_ref1: String?, ?data_table_ref2: String?) -> void
      def initialize(expression:, cached_value: nil, type: nil, ref: nil, shared_index: nil, calculate_always: nil, always_calculate_array: nil, assign_to_name: nil, data_table_2d: nil, data_table_row: nil, data_table_ref1: nil, data_table_ref2: nil)
        case cached_value
        when nil, String, Numeric, true, false, Date, CellError
          nil
        else
          unless cached_value.is_a?(Time)
            Xlsxrb::Deprecation.warn(
              "Unsupported cached_value type #{cached_value.class} in Elements::Formula is deprecated and will raise ArgumentError in 0.3.0.",
              uplevel: nil
            )
          end
        end
        @expression = expression
        @cached_value = cached_value
        @type = Enums.from_xml(:formula_type, type)
        @ref = ref
        @shared_index = shared_index
        @calculate_always = calculate_always
        @always_calculate_array = always_calculate_array
        @assign_to_name = assign_to_name
        @data_table_2d = data_table_2d
        @data_table_row = data_table_row
        @data_table_ref1 = data_table_ref1
        @data_table_ref2 = data_table_ref2
        freeze
      end

      # Returns the formula expression string.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        expression
      end

      # Returns whether Excel is forced to recalculate on open.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def calculate_always?
        @calculate_always ? true : false
      end

      # Returns whether the formula is shared.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def shared?
        [:shared, "shared"].include?(type)
      end

      # Returns whether the formula is an array formula.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def array?
        [:array, "array"].include?(type)
      end

      # Returns whether the formula is a data table.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def data_table?
        [:data_table, "data_table", :dataTable, "dataTable"].include?(type)
      end

      # Returns whether the always calculate array flag is set.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def always_calculate_array?
        @always_calculate_array ? true : false
      end

      # Returns whether the formula is assigned to a defined name.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def assign_to_name?
        @assign_to_name ? true : false
      end

      # Returns whether this is a 2D data table reference.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def data_table_2d?
        @data_table_2d ? true : false
      end

      # Returns whether this is a 1D data table row reference.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def data_table_row?
        @data_table_row ? true : false
      end
    end

    # Valid Excel error value strings recognized by CellError.
    # @api public
    VALID_ERROR_CODES = %w[#NULL! #DIV/0! #VALUE! #REF! #NAME? #NUM! #N/A #GETTING_DATA].freeze

    # Represents an Excel cell error value (e.g. +#N/A+, +#REF!+, +#DIV/0!+).
    #
    # @api public
    class CellError
      include ValueObject

      value_attributes :code

      # Valid Excel error code string (e.g. "#N/A", "#REF!").
      attr_reader :code #: String

      # @param code [String] Valid error code string (e.g. "#N/A").
      #: (code: String) -> void
      def initialize(code:)
        raise ArgumentError, "invalid error code: #{code.inspect} (must be one of #{VALID_ERROR_CODES.join(", ")})" unless VALID_ERROR_CODES.include?(code)

        @code = code
        freeze
      end

      # Returns the Excel error code string (e.g. "#REF!").
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        code
      end

      # Predefined frozen CellError constant for +#NULL!+.
      #: Elements::CellError
      NULL = new(code: "#NULL!").freeze
      # Predefined frozen CellError constant for +#DIV/0!+.
      #: Elements::CellError
      DIV0 = new(code: "#DIV/0!").freeze
      # Predefined frozen CellError constant for +#VALUE!+.
      #: Elements::CellError
      VALUE = new(code: "#VALUE!").freeze
      # Predefined frozen CellError constant for +#REF!+.
      #: Elements::CellError
      REF = new(code: "#REF!").freeze
      # Predefined frozen CellError constant for +#NAME?+.
      #: Elements::CellError
      NAME = new(code: "#NAME?").freeze
      # Predefined frozen CellError constant for +#NUM!+.
      #: Elements::CellError
      NUM = new(code: "#NUM!").freeze
      # Predefined frozen CellError constant for +#N/A+.
      #: Elements::CellError
      NA = new(code: "#N/A").freeze
      # Predefined frozen CellError constant for +#GETTING_DATA+.
      #: Elements::CellError
      GETTING_DATA = new(code: "#GETTING_DATA").freeze
    end

    # Represents a formatted text run within a rich text string.
    #
    # @example
    #   run = Elements::RichTextRun.new(text: "Hello", font: { bold: true })
    #
    # @api public
    class RichTextRun
      include ValueObject

      value_attributes :text, :font

      # Plain text for this run.
      attr_reader :text #: String
      # Optional font styling properties hash.
      attr_reader :font #: Hash[Symbol, untyped]?

      # @param text [String] Plain text for this run.
      # @param font [Hash, nil] Optional font styling properties.
      #: (?text: String, ?font: Hash[Symbol, untyped]?) -> void
      def initialize(text: "", font: nil)
        @text = text
        @font = normalize_run_font(font)
        freeze
      end

      # Returns the font size in points, if specified.
      #
      # @return [Numeric, nil]
      # @api public
      #: () -> Numeric?
      def font_size
        return nil unless font

        sz = font[:size]
        sz.is_a?(Numeric) ? sz : nil
      end

      # Returns the plain text of this run.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        text
      end

      private

      #: (Hash[Symbol, untyped]? raw_font) -> Hash[Symbol, untyped]?
      def normalize_run_font(raw_font)
        return nil if raw_font.nil?
        return raw_font unless raw_font.is_a?(Hash)

        changed = false
        out = nil #: Hash[Symbol, untyped]?
        if raw_font.key?(:underline) && !raw_font[:underline].nil?
          u_raw = raw_font[:underline]
          u_norm = if u_raw == true
                     :single
                   elsif u_raw == false
                     nil
                   else
                     Enums.from_xml(:underline, u_raw)
                   end
          unless u_norm == u_raw
            out ||= raw_font.dup
            out[:underline] = u_norm
            changed = true
          end
        end
        if raw_font.key?(:vert_align) && !raw_font[:vert_align].nil?
          va_norm = Enums.from_xml(:vertical_align_run, raw_font[:vert_align])
          unless va_norm == raw_font[:vert_align]
            out ||= raw_font.dup
            out[:vert_align] = va_norm
            changed = true
          end
        end
        if raw_font.key?(:vertical_align) && !raw_font[:vertical_align].nil?
          va_norm = Enums.from_xml(:vertical_align_run, raw_font[:vertical_align])
          unless va_norm == raw_font[:vertical_align]
            out ||= raw_font.dup
            out[:vertical_align] = va_norm
            changed = true
          end
        end
        if raw_font.key?(:scheme) && !raw_font[:scheme].nil?
          sc_norm = Enums.from_xml(:font_scheme, raw_font[:scheme])
          unless sc_norm == raw_font[:scheme]
            out ||= raw_font.dup
            out[:scheme] = sc_norm
            changed = true
          end
        end
        if raw_font.key?(:color) && !raw_font[:color].nil?
          color_norm = Elements::Color.normalize(raw_font[:color])
          unless color_norm == raw_font[:color]
            out ||= raw_font.dup
            out[:color] = color_norm
            changed = true
          end
        end
        changed ? out.freeze : raw_font
      end
    end

    # Represents a rich text string with multiple formatting runs.
    #
    # @example
    #   rt = Elements::RichText.new(runs: [{ text: "Hello ", font: { bold: true } }, { text: "World" }])
    #
    # @api public
    class RichText
      include ValueObject

      [Enumerable].each { |m| include m }

      value_attributes :runs

      # Formatting runs in this rich text string.
      attr_reader :runs #: Array[Elements::RichTextRun | Hash[Symbol, untyped]]

      # @param runs [Array<Elements::RichTextRun, Hash>] Text runs in this rich text string.
      #: (runs: Array[Elements::RichTextRun | Hash[Symbol, untyped]]) -> void
      def initialize(runs:)
        @runs = runs
        freeze
      end

      # Iterates over each text run in this rich text string.
      #
      # @yield [run]
      # @yieldparam run [Elements::RichTextRun, Hash]
      # @return [Enumerator, void]
      # @api public
      #: () { (Elements::RichTextRun | Hash[Symbol, untyped]) -> void } -> void
      #: () -> Enumerator[Elements::RichTextRun | Hash[Symbol, untyped], void]
      def each(&block)
        return enum_for(:each) unless block

        runs.each(&block)
      end

      # Accesses a text run by index.
      #
      # @param index [Integer]
      # @return [Elements::RichTextRun, Hash, nil]
      # @api public
      #: (Integer index) -> (Elements::RichTextRun | Hash[Symbol, untyped])?
      def [](index)
        runs[index]
      end

      # Returns the number of text runs.
      #
      # @return [Integer]
      # @api public
      #: () -> Integer
      def size
        runs.size
      end
      alias length size

      # Returns whether this rich text contains no text runs.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty?
        runs.empty?
      end

      # Returns concatenated plain text of all runs.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        runs.map { |r| r.is_a?(Hash) ? r[:text] : r.to_s }.join
      end
    end

    # Represents a worksheet hyperlink with an optional target URL, display text, tooltip (ScreenTip), and internal location.
    #
    # @example Create a hyperlink
    #   link = Elements::Hyperlink.new(url: "https://example.com", tooltip: "Visit website")
    #
    # @api public
    class Hyperlink
      include ValueObject
      singleton_class.prepend(StrictKeywords)

      value_attributes :url, :display, :tooltip, :location

      # Target external URL or URI, or nil.
      attr_reader :url #: String?
      # Friendly display label, or nil.
      attr_reader :display #: String?
      # Hover ScreenTip text, or nil.
      attr_reader :tooltip #: String?
      # Internal sheet/cell reference, or nil.
      attr_reader :location #: String?

      # @param url [String, nil] Target external URL or URI.
      # @param display [String, nil] Optional friendly display label.
      # @param tooltip [String, nil] Optional hover ScreenTip text.
      # @param location [String, nil] Optional internal sheet/cell reference.
      #: (?url: String?, ?display: String?, ?tooltip: String?, ?location: String?) -> void
      def initialize(url: nil, display: nil, tooltip: nil, location: nil)
        @url = url
        @display = display
        @tooltip = tooltip
        @location = location
        freeze
      end

      # Returns whether all attributes are nil or empty.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty?
        to_h.empty?
      end

      # Supports Hash conversion.
      #
      # @return [Hash{Symbol => String}]
      # @api public
      #: () -> Hash[Symbol, String]
      def to_h
        h = {} #: Hash[Symbol, String]
        h[:url] = url if url
        h[:display] = display if display
        h[:tooltip] = tooltip if tooltip
        h[:location] = location if location
        h
      end

      alias to_hash to_h

      # Returns the target URL or location string.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def to_s
        url || location
      end
    end
  end
end
