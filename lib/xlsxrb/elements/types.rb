# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  # Immutable value objects that describe workbook content and metadata.
  module Elements
    EMPTY_ERRORS = [].freeze # :nodoc:
    EMPTY_HASH = {}.freeze # :nodoc:
    EMPTY_CELLS = [].freeze # :nodoc:
    EMPTY_ARRAY = [].freeze # :nodoc:

    # The classes that version 0.3.4 renamed, each under the name it had with the name it has now.
    RENAMED_CLASSES = {
      CellXf: :CellFormat, Dxf: :DifferentialFormat,
      CalcProperties: :CalculationProperties, SheetCalcProperties: :SheetCalculationProperties
    }.freeze
    private_constant :RENAMED_CLASSES

    # @rbs!
    #   # Cell format record under the name it had before 0.3.4.
    #   # @deprecated Removed in 0.4.0. Use {Elements::CellFormat}.
    #   # @api public
    #   class CellXf = CellFormat
    #
    #   # Differential format under the name it had before 0.3.4.
    #   # @deprecated Removed in 0.4.0. Use {Elements::DifferentialFormat}.
    #   # @api public
    #   class Dxf = DifferentialFormat
    #
    #   # Workbook calculation properties under the name they had before 0.3.4.
    #   # @deprecated Removed in 0.4.0. Use {Elements::CalculationProperties}.
    #   # @api public
    #   class CalcProperties = CalculationProperties
    #
    #   # Worksheet calculation properties under the name they had before 0.3.4.
    #   # @deprecated Removed in 0.4.0. Use {Elements::SheetCalculationProperties}.
    #   # @api public
    #   class SheetCalcProperties = SheetCalculationProperties

    # Resolves a class under the name it had before 0.3.4, with a deprecation warning at the place
    # that names it. The old names are not constants of this module, so +constants+ and
    # +const_defined?+ do not list them.
    #
    # @api private
    # @param name [Symbol] The constant that was not found.
    # @return [Class]
    # @raise [NameError] If +name+ is not a name that a class had.
    #: (Symbol name) -> untyped
    def self.const_missing(name)
      current = RENAMED_CLASSES.fetch(name) { super }
      Deprecation.warn("Elements::#{name} is deprecated and will be removed in 0.4.0; use Elements::#{current}.")
      const_get(current)
    end

    # Returns +value+ as a value that cannot be changed in place (ADR 0015): +value+ itself when
    # it and everything it holds are frozen, and otherwise a frozen copy, so that the object the
    # caller gave is left as it was. A String, a Time, or a Date is copied; an Array or a Hash
    # is copied with each of its members treated the same way. An object of another kind is
    # returned as it is.
    #
    # @api private
    # @param value [Object]
    # @return [Object]
    #: (untyped value) -> untyped
    def self.frozen_value(value)
      case value
      when String, Time, Date
        value.frozen? ? value : value.dup.freeze
      when Array
        Ractor.shareable?(value) ? value : value.map { |member| frozen_value(member) }.freeze
      when Hash
        Ractor.shareable?(value) ? value : value.to_h { |key, member| [frozen_value(key), frozen_value(member)] }.freeze
      else
        value
      end
    end

    # Tells whether +value+ is a style index that version 0.4.0 rejects: one that is neither
    # an Integer nor nil.
    #
    # @api private
    # @param value [Object]
    # @return [Boolean]
    #: (untyped value) -> bool
    def self.deprecated_style_index?(value)
      case value
      when nil, Integer then false
      else true
      end
    end

    # Warns, at the first caller outside this library, that +klass+ stops taking the style
    # index +value+ in 0.4.0.
    #
    # @api private
    # @param klass [Class] The class of the cell, row, or column.
    # @param value [Object] The style index that is not an Integer.
    # @return [nil]
    #: (Class klass, untyped value) -> nil
    def self.warn_style_index(klass, value)
      Deprecation.warn("style_index: #{value.inspect} for #{klass.name.delete_prefix("Xlsxrb::")} is deprecated; " \
                       "give the Integer index of a style in the styles of the workbook, or nil. It will be rejected in version 0.4.0.", uplevel: nil)
    end

    # Returns the warning for +to_hash+ of +klass+, which 0.4.0 removes. The method warns for
    # itself, so that the warning names the line that called it, or that had Ruby call it, as
    # +**object+ and +Hash#merge(object)+ do.
    #
    # @api private
    # @param klass [Class] The class of the value object.
    # @return [String]
    #: (Class klass) -> String
    def self.to_hash_deprecation(klass)
      "#{klass.name.delete_prefix("Xlsxrb::")}#to_hash is deprecated and will be removed in 0.4.0; use to_h. " \
        "Ruby calls to_hash for **object and Hash#merge(object): write **object.to_h."
    end

    # Makes +freeze+, which ends the constructor of a value object, also freeze what the
    # attributes hold (ADR 0015): an attribute that is not deeply frozen is replaced by the
    # copy {Elements.frozen_value} gives, so the object the caller gave is left as it was.
    #
    # @api private
    module DeepFreeze
      # Freezes the value object and what its attributes hold.
      #
      # @return [self]
      # @api private
      #: () -> self
      def freeze
        instance_variables.each { |name| instance_variable_set(name, Elements.frozen_value(instance_variable_get(name))) } unless frozen?
        super
      end
    end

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
        unknown = kwargs.keys - klass.const_get(:ALLOWED_KEYWORDS)
        unknown.each do |key|
          hint = klass::REMOVED_KEYWORDS[key]
          raise ArgumentError, "unknown keyword: #{key.inspect} for #{klass}; #{hint}" if hint
        end
        return kwargs if klass.const_get(:OPEN_KEYWORDS)

        unknown.each do |key|
          message = message_for(klass, kwargs, key)
          raise ArgumentError, message if message
        end
        kwargs.except(*unknown)
      end

      # Returns the message for +key+, which +klass+ does not have, with the keyword to use where
      # one is known, or nil for an alias whose member is also given.
      #
      # @param klass [Class] The value object class.
      # @param kwargs [Hash{Symbol => Object}] Keyword arguments that +key+ was given with.
      # @param key [Symbol] The unknown keyword.
      # @return [String, nil]
      #: (Class klass, Hash[Symbol, untyped] kwargs, Symbol key) -> String?
      def self.message_for(klass, kwargs, key)
        member = klass::KEY_ALIASES[key]
        return unless kwargs[member].nil?

        message = "unknown keyword: #{key.inspect} for #{klass}"
        if member && key.to_s.end_with?("password")
          "#{message}; give the password in a Hash to with or to a builder, which hash it, or use #{member.inspect} for a hash"
        elsif member
          "#{message}; use #{member.inspect}"
        elsif (suggestion = DslHelpers.closest_name(key, suggested_names(klass)))
          "#{message}; did you mean #{suggestion.to_sym.inspect}?"
        else
          message
        end
      end

      # Returns the keywords of +klass+ to suggest for a misspelled one: a name that version 0.4.0
      # changes is suggested as it will be.
      #: (Class klass) -> Array[Symbol]
      def self.suggested_names(klass)
        names = klass.const_get(:ALLOWED_KEYWORDS)
        return names unless klass.const_defined?(:RENAMED_ATTRIBUTES)

        renames = klass.const_get(:RENAMED_ATTRIBUTES)
        names - renames.values + renames.keys
      end
    end

    # Warns for a keyword that a value object does not have, when it is given to new from outside
    # this library or to with, for a class that takes any keyword (+open_keywords+) and rejects an
    # unknown one from 0.4.0. Such a class prepends this module to its singleton class and
    # includes {With}. The library gives these classes what its readers return, which has the
    # names of older versions next to the current ones.
    #
    # @api private
    module UnknownKeywords # :nodoc: all
      # The wrapper that RBS runtime checks put around a method would be the caller this method asks about.
      # @rbs %a{rbs:test:skip}
      #: (**untyped kwargs) -> untyped
      def new(**kwargs)
        UnknownKeywords.warn(self, kwargs) unless Deprecation.called_from_library?
        super
      end

      # Warns for each keyword in +kwargs+ that +klass+ does not have, as {StrictKeywords} rejects it.
      #
      # @param klass [Class] The value object class.
      # @param kwargs [Hash{Symbol => Object}] Keyword arguments given to new or with.
      # @return [void]
      #: (Class klass, Hash[Symbol, untyped] kwargs) -> void
      def self.warn(klass, kwargs)
        (kwargs.keys - klass.const_get(:ALLOWED_KEYWORDS)).each do |key|
          message = StrictKeywords.message_for(klass, kwargs, key)
          next unless message

          message += "." unless message.end_with?("?")
          Deprecation.warn("#{message} It will be rejected in version 0.4.0.", uplevel: nil)
        end
      end

      # Warns for the unknown keywords given to with.
      module With
        #: (**untyped changes) -> self
        def with(**changes)
          UnknownKeywords.warn(self.class, changes)
          super
        end
      end
    end

    # Checks the keywords of a value object that holds, besides its attributes, the options of the
    # builder call that makes it, when they are given to new from outside this library or to with:
    # warns for those that 0.4.0 rejects, and gives the constructor the others as the object holds
    # them. Such a class names the call in OPTIONS_OF, prepends this module to its singleton class,
    # and includes {With}.
    #
    # @api private
    module OptionKeywords # :nodoc: all
      # The wrapper that RBS runtime checks put around a method would be the caller this method asks about.
      # @rbs %a{rbs:test:skip}
      #: (**untyped kwargs) -> untyped
      def new(**kwargs)
        kwargs = OptionKeywords.held(self, kwargs) unless Deprecation.called_from_library?
        super
      end

      # Returns +kwargs+ as an object of +klass+ holds them, after the warnings.
      #
      # @param klass [Class] The value object class.
      # @param kwargs [Hash{Symbol => Object}] Keyword arguments given to new or with.
      # @param object [Object, nil] The object that with was called on.
      # @return [Hash{Symbol => Object}]
      #: (Class klass, Hash[Symbol, untyped] kwargs, ?untyped object) -> Hash[Symbol, untyped]
      def self.held(klass, kwargs, object = nil)
        Deprecation.warn("options: for #{klass.name.delete_prefix("Xlsxrb::")} is deprecated and will be removed in 0.4.0; pass its keys as keywords instead.", uplevel: nil) unless kwargs[:options].nil?
        DslHelpers.held_object_options(klass, kwargs, object ? object.to_h : EMPTY_HASH)
      end

      # Checks the keywords given to with.
      module With
        #: (**untyped changes) -> self
        def with(**changes)
          changes = OptionKeywords.held(self.class, changes, self) unless Deprecation.called_from_library?(through: "with")
          super
        end
      end
    end

    # Gives a value object the formulas that are given to new from outside this library, or to with,
    # as a file holds them and as the methods of a builder store them: without the "=" that starts a
    # formula typed into a cell, and a date, a number, or a flag as a formula. A formula that was read from a
    # file is left as it is. Such a class lists the attributes in FORMULA_ATTRIBUTES, prepends this
    # module to its singleton class, and includes {With}.
    #
    # @api private
    module FormulaValues # :nodoc: all
      # The wrapper that RBS runtime checks put around a method would be the caller this method asks about.
      # @rbs %a{rbs:test:skip}
      #: (**untyped kwargs) -> untyped
      def new(**kwargs)
        held = FormulaValues.held(self, kwargs)
        kwargs = held unless held.equal?(kwargs) || Deprecation.called_from_library?
        super
      end

      # Returns +kwargs+ with its formulas as a file holds them, or +kwargs+ itself when they are.
      #
      # @param klass [Class] The value object class.
      # @param kwargs [Hash{Symbol => Object}] Keyword arguments given to new or with.
      # @param type [Object] The type of the object that with was called on.
      # @return [Hash{Symbol => Object}]
      #: (Class klass, Hash[Symbol, untyped] kwargs, ?untyped type) -> Hash[Symbol, untyped]
      def self.held(klass, kwargs, type = nil)
        changes = {} #: Hash[Symbol, untyped]
        klass.const_get(:FORMULA_ATTRIBUTES).each do |name|
          given = kwargs[name]
          next if given.nil?

          held = given.is_a?(Array) ? given.map { |formula| text(formula) } : text(given, kwargs.fetch(:type, type))
          changes[name] = held unless held == given
        end
        changes.empty? ? kwargs : kwargs.merge(changes)
      end

      #: (untyped formula, ?untyped type) -> untyped
      def self.text(formula, type = nil)
        case formula
        when String then formula.start_with?("=") ? DslHelpers.formula_text(formula) : formula
        when true, false, Numeric then DslHelpers.formula_text(formula)
        else DslHelpers.date?(formula) ? DslHelpers.condition_formula(formula, type) : formula
        end
      end

      # Converts the formulas given to with.
      module With
        #: (**untyped changes) -> self
        def with(**changes)
          held = FormulaValues.held(self.class, changes, (@type if defined?(@type)))
          changes = held unless held.equal?(changes) || Deprecation.called_from_library?(through: "with")
          super
        end
      end
    end

    # Takes the attributes of a value object under the names that version 0.4.0 gives them.
    #
    # A class lists them in RENAMED_ATTRIBUTES, each new name with the attribute that holds the
    # value in the 0.3 series, prepends {Keywords} to its singleton class after {StrictKeywords}
    # and before a module that asks who calls new, such as {OptionKeywords}, and includes this
    # module after {ValueObject}. new and with then take either name, and a
    # pattern can ask for either. to_h, ==, hash, inspect, and a pattern that asks for every
    # attribute keep the names of the 0.3 series, so that +new(**to_h)+ gives an equal object.
    #
    # @api private
    module RenamedAttributes # :nodoc: all
      # Gives new the keywords under the names that hold the values.
      module Keywords
        # rbs-inline emits Class#new signatures that match initialize, which has no keyword of a new name.
        # @rbs %a{rbs:test:skip}
        #: (**untyped kwargs) -> untyped
        def new(**kwargs)
          super(**RenamedAttributes.held(self, kwargs))
        end
      end

      # Returns +kwargs+ with each new name replaced by the attribute that holds its value.
      #
      # @param klass [Class] The value object class that declares RENAMED_ATTRIBUTES.
      # @param kwargs [Hash{Symbol => Object}] Keyword arguments given to new or with.
      # @return [Hash{Symbol => Object}]
      # @raise [ArgumentError] If an attribute is given under both of its names.
      #: (Class klass, Hash[Symbol, untyped] kwargs) -> Hash[Symbol, untyped]
      def self.held(klass, kwargs)
        renames = klass.const_get(:RENAMED_ATTRIBUTES)
        kwargs.each_with_object({}) do |(key, value), held|
          name = renames.fetch(key, key)
          raise ArgumentError, "#{klass} takes #{renames.key(name).inspect} or #{name.inspect}, not both" if held.key?(name)

          held[name] = value
        end
      end

      # Returns a new instance with the given attributes replaced, each under either of its names.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [self]
      # @raise [ArgumentError] If an attribute is given under both of its names.
      #: (**untyped changes) -> self
      def with(**changes)
        super(**RenamedAttributes.held(self.class, changes))
      end

      # Returns the attributes a pattern asks for, each under the name it was asked by. The class
      # is asked for these attributes alone, so one that it computes when asked is not computed for
      # a pattern that leaves it out.
      #
      # @param keys [Array<Symbol>, nil] The keys of the pattern, or nil for every attribute.
      # @return [Hash{Symbol => Object}]
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        return super if keys.nil?

        renames = self.class.const_get(:RENAMED_ATTRIBUTES)
        held = super(keys.map { |key| renames.fetch(key, key) })
        keys.each_with_object({}) do |key, asked|
          name = renames.fetch(key, key)
          asked[key] = held.fetch(name) if held.key?(name)
        end.freeze
      end
    end

    # Checks attribute values against the types that a value object declares in ATTRIBUTE_TYPES.
    #
    # A type is +:boolean+ (true or false), +:string+, +:number+ (a finite Integer or Float),
    # a Range of Integers (an Integer inside it), a Range of Floats (a finite Integer or Float
    # inside it), or an Array of types (a value that matches any of them). nil matches every type,
    # because every attribute can be left out.
    #
    # Builders raise the first message as ArgumentError. Value objects themselves accept any value,
    # so a file that breaks these rules can still be loaded, and {Workbook#errors} reports it.
    #
    # @api private
    module AttributeTypes # :nodoc: all
      # The values of xsd:unsignedInt.
      UNSIGNED_INT = (0..4_294_967_295) #: Range[Integer]
      # Outline levels that Excel accepts for rows and columns.
      OUTLINE_LEVEL = (0..7) #: Range[Integer]
      # Margins, widths, and heights have no upper limit in the schema.
      NON_NEGATIVE = (0.0..) #: Range[Float]

      NAMES = {
        boolean: "true or false", string: "a String", base64: "a String in Base64", length: "a length with its unit, such as \"210mm\"", text: "a String or a Symbol", number: "a finite number",
        formula: "a formula, a number, a date, or true or false"
      }.freeze #: Hash[Symbol, String]
      # The text of ST_PositiveUniversalMeasure.
      LENGTH = /\A[0-9]+(?:\.[0-9]+)?(?:mm|cm|in|pt|pc|pi)\z/
      # The text of xsd:base64Binary, without the spaces that it may have.
      BASE64 = %r{\A(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?\z}

      # Returns one message for each value in +attributes+ that does not match the type declared for its name.
      #
      # @param klass [Class] The value object class that declares ATTRIBUTE_TYPES.
      # @param attributes [Hash{Symbol => Object}] Attribute values by name.
      # @return [Array<String>]
      #: (Class klass, Hash[Symbol, untyped] attributes) -> Array[String]
      def self.errors(klass, attributes)
        types = klass::ATTRIBUTE_TYPES
        attributes.filter_map do |name, value|
          type = types[name]
          next if type.nil? || value.nil? || match?(type, value)

          "Invalid #{name}: #{value.inspect} (expected #{describe(type)})"
        end
      end

      # Raises ArgumentError with the first message of {errors}, and returns +attributes+ when there is none.
      #
      # @param klass [Class] The value object class that declares ATTRIBUTE_TYPES.
      # @param attributes [Hash{Symbol => Object}] Attribute values by name.
      # @return [Hash{Symbol => Object}]
      # @raise [ArgumentError] If a value does not match its declared type.
      #: (Class klass, Hash[Symbol, untyped] attributes) -> Hash[Symbol, untyped]
      def self.check!(klass, attributes)
        message = errors(klass, attributes).first
        raise ArgumentError, message if message

        attributes
      end

      # Returns whether +value+ matches +type+.
      #: (untyped type, untyped value) -> bool
      def self.match?(type, value)
        case type
        when Array then type.any? { |alternative| match?(alternative, value) }
        when :boolean then [true, false].include?(value)
        when :string then value.is_a?(String)
        when :base64 then value.is_a?(String) && value.match?(BASE64)
        when :length then value.is_a?(String) && value.match?(LENGTH)
        when :text then value.is_a?(String) || value.instance_of?(Symbol)
        when :formula then formula?(value)
        when :number then number?(value)
        else (type.begin.instance_of?(Integer) ? value.instance_of?(Integer) : number?(value)) && type.cover?(value)
        end
      end

      # Returns whether +value+ is an Integer or a Float other than NaN and the infinities.
      #: (untyped value) -> bool
      def self.number?(value)
        case value
        when Integer then true
        when Float then value.finite?
        else false
        end
      end

      # Returns whether +value+ stands for a formula: its text, or a constant.
      #: (untyped value) -> bool
      def self.formula?(value)
        case value
        when String, Symbol, Date, Time, Rational, BigDecimal, true, false then true
        else number?(value)
        end
      end

      # Describes +type+ for an error message.
      #: (untyped type) -> String
      def self.describe(type)
        case type
        when Array then type.map { |alternative| describe(alternative) }.join(" or ")
        when Symbol then NAMES.fetch(type)
        else
          kind = type.begin.instance_of?(Integer) ? "an Integer" : "a number"
          type.end ? "#{kind} in #{type}" : "#{kind} of at least #{type.begin}"
        end
      end
    end

    # Shared value-object behavior for immutable, frozen {Xlsxrb::Elements} classes.
    #
    # Classes that include this module declare their value attributes via
    # +value_attributes+ and freeze instances at the end of +initialize+.
    #
    # @api public
    module ValueObject
      # Defaults for classes that have not renamed or removed keywords; see {StrictKeywords}.
      KEY_ALIASES = EMPTY_HASH # :nodoc:
      REMOVED_KEYWORDS = EMPTY_HASH # :nodoc:
      # Default for classes that declare no attribute types; see {AttributeTypes}.
      ATTRIBUTE_TYPES = EMPTY_HASH # :nodoc:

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

        self.class.const_get(:VALUE_IVARS).each_value do |ivar|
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

        self.class.const_get(:VALUE_IVARS).each_value do |ivar|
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
        self.class.const_get(:VALUE_IVARS).each_value do |ivar|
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
        ivars = self.class.const_get(:VALUE_IVARS)
        return ivars.transform_values { |ivar| instance_variable_get(ivar) }.freeze if keys.nil?

        result = {} #: Hash[Symbol, untyped]
        keys.each do |key|
          ivar = ivars[key]
          result[key] = instance_variable_get(ivar) if ivar
        end
        result.freeze
      end

      # Returns a new instance with specified keyword attributes replaced.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [self]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        return self if changes.empty?

        ivars = self.class.const_get(:VALUE_IVARS)
        current = ivars.transform_values { |ivar| instance_variable_get(ivar) }
        self.class.new(**current, **changes)
      end

      # Returns a Hash mapping every declared value attribute name to its value.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        self.class.const_get(:VALUE_IVARS).transform_values { |ivar| instance_variable_get(ivar) }.freeze
      end

      # Returns a human-readable string representation showing class name and attributes.
      #
      # @return [String]
      # @api public
      #: () -> String
      def inspect
        pairs = self.class.const_get(:VALUE_IVARS).map do |name, ivar|
          "#{name}=#{instance_variable_get(ivar).inspect}"
        end
        "#<#{self.class} #{pairs.join(", ")}>"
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
      include DeepFreeze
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
        :data_table_ref1, :data_table_ref2, :dynamic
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
      # @param cached_value [String, Numeric, Boolean, Date, Time, Elements::CellError, nil] Optional precomputed value.
      #   A value that answers true to +is_a?(Time)+ counts as a Time.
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
      # @param dynamic [Boolean, nil] Whether an array formula spills its results into as many cells as they need.
      #   It makes the formula an array formula.
      # @raise [ArgumentError] if +cached_value+ is of another type, or a formula of another type is dynamic.
      #: (expression: String, ?cached_value: untyped, ?type: (Symbol | String)?, ?ref: String?, ?shared_index: Integer?, ?calculate_always: bool?, ?always_calculate_array: bool?, ?assign_to_name: bool?, ?data_table_2d: bool?, ?data_table_row: bool?, ?data_table_ref1: String?, ?data_table_ref2: String?, ?dynamic: bool?) -> void
      def initialize(expression:, cached_value: nil, type: nil, ref: nil, shared_index: nil, calculate_always: nil, always_calculate_array: nil, assign_to_name: nil, data_table_2d: nil, data_table_row: nil, data_table_ref1: nil, data_table_ref2: nil, dynamic: nil)
        case cached_value
        when nil, String, Numeric, true, false, Date, CellError
          nil
        else
          # is_a? also takes a value that claims to be a Time without being one, such as ActiveSupport::TimeWithZone.
          unless cached_value.is_a?(Time)
            raise ArgumentError, "unsupported cached_value type #{cached_value.class} for Xlsxrb::Elements::Formula; " \
                                 "pass a String, a number, true, false, a Date, a Time, an Xlsxrb::Elements::CellError, or nil"
          end
        end
        # As a file holds it. A formula that is typed into a cell starts with "=".
        @expression = expression.is_a?(String) ? expression.delete_prefix("=") : expression
        @cached_value = cached_value
        @type = Enums.from_xml(:formula_type, type) || (:array if dynamic)
        raise ArgumentError, "dynamic: is for an array formula, not for one of the type #{@type.inspect}" if dynamic && @type != :array

        @ref = ref
        @shared_index = shared_index
        @calculate_always = calculate_always
        @always_calculate_array = always_calculate_array
        @assign_to_name = assign_to_name
        @data_table_2d = data_table_2d
        @data_table_row = data_table_row
        @data_table_ref1 = data_table_ref1
        @data_table_ref2 = data_table_ref2
        @dynamic = dynamic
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
        type == :shared
      end

      # Returns whether the formula is an array formula.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def array?
        type == :array
      end

      # Returns whether the formula is an array formula that spills its results into as many cells as they need.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def dynamic?
        @dynamic ? true : false
      end

      # Returns whether the formula is a data table.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def data_table?
        type.to_s == "data_table"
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
      include DeepFreeze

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

    # Describes one rule that a workbook, worksheet, row, column, or cell breaks, and where it was
    # found. The location is relative to the object whose +errors+ returned it: an error from
    # {Workbook#errors} names its sheet, row, and column, and an error from {Cell#errors} has no
    # location, because the cell is the place.
    #
    # @example
    #   error = Xlsxrb::Elements::ValidationError.new(message: "height 500 must be between 0 and 409.5 points", sheet_index: 0, sheet_name: "Data", row_index: 4)
    #   error.message   #=> "height 500 must be between 0 and 409.5 points"
    #   error.row_index #=> 4
    #   error.to_s      #=> "Sheet \"Data\" (index 0): row 4: height 500 must be between 0 and 409.5 points"
    #
    # @api public
    class ValidationError
      include ValueObject
      include DeepFreeze

      value_attributes :message, :sheet_index, :sheet_name, :row_index, :column_index

      # The rule that is broken, without the location.
      attr_reader :message #: String
      # 0-based index of the sheet the error was found in, or nil.
      attr_reader :sheet_index #: Integer?
      # Name of the sheet the error was found in, or nil.
      attr_reader :sheet_name #: String?
      # 0-based index of the row the error was found in, or nil.
      attr_reader :row_index #: Integer?
      # 0-based index of the column the error was found in, or nil.
      attr_reader :column_index #: Integer?

      # @param message [String] The rule that is broken, without the location.
      # @param sheet_index [Integer, nil] 0-based index of the sheet.
      # @param sheet_name [String, nil] Name of the sheet.
      # @param row_index [Integer, nil] 0-based index of the row.
      # @param column_index [Integer, nil] 0-based index of the column.
      # @raise [ArgumentError] If +message+ is not a String.
      #: (message: String, ?sheet_index: Integer?, ?sheet_name: String?, ?row_index: Integer?, ?column_index: Integer?) -> void
      def initialize(message:, sheet_index: nil, sheet_name: nil, row_index: nil, column_index: nil)
        raise ArgumentError, "message must be a String (got #{message.inspect})" unless message.is_a?(String)

        @message = -message
        @sheet_index = sheet_index
        @sheet_name = sheet_name
        @row_index = row_index
        @column_index = column_index
        freeze
      end

      # Returns the message preceded by its location, as text for people.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        place = [("row #{row_index}" if row_index), ("column #{column_index}" if column_index)].compact
        located = place.empty? ? message : "#{place.join(", ")}: #{message}"
        sheet_index ? "Sheet #{sheet_name.inspect} (index #{sheet_index}): #{located}" : located
      end

      # Returns +errors+ as a list of errors, with each String in it as the message of an error
      # without a location.
      #
      # @api private
      #: (Array[untyped] errors) -> Array[Elements::ValidationError]
      def self.list(errors)
        return errors if errors.all?(ValidationError)

        errors.map do |error|
          case error
          when ValidationError then error
          when String then new(message: error)
          else raise ArgumentError, "errors must hold Xlsxrb::Elements::ValidationError or String values (got #{error.inspect})"
          end
        end
      end
    end

    # Represents a formatted text run within a rich text string.
    #
    # @example
    #   run = Elements::RichTextRun.new(text: "Hello", font: { bold: true, size: 12 })
    #   run.font.bold? #=> true
    #   run.font.size  #=> 12
    #
    # @api public
    class RichTextRun
      include ValueObject
      include DeepFreeze

      value_attributes :text, :font

      # Plain text for this run.
      attr_reader :text #: String
      # Font of this run, or nil when the run sets none.
      attr_reader :font #: Elements::Font?

      HASH_KEYS = %i[text font].freeze
      private_constant :HASH_KEYS

      # Raises ArgumentError when +run+, a Hash that describes a run, has a key other than
      # +:text+ and +:font+. A String key is one of those: the Hash would describe no run.
      #
      # @api private
      #: (Hash[untyped, untyped] run) -> void
      def self.check_keys!(run)
        unknown = run.keys - HASH_KEYS
        return if unknown.empty?

        raise ArgumentError, "unknown key#{"s" if unknown.size > 1} #{unknown.map(&:inspect).join(", ")} in a rich text run; " \
                             "a run takes :text and :font, and the options of a font go in font:"
      end

      # @param text [String] Plain text for this run.
      # @param font [Elements::Font, Hash, nil] Font of this run: an {Elements::Font}, or a Hash of its
      #   keywords (+{ bold: true, size: 12 }+). A font with no attribute set becomes nil.
      # @raise [ArgumentError] If +font+ is none of these, or the Hash has an unknown key.
      #: (?text: String, ?font: (Elements::Font | Hash[Symbol, untyped])?) -> void
      def initialize(text: "", font: nil)
        @text = text.is_a?(String) ? DslHelpers.own_text(text) : text
        @font = normalize_run_font(font)
        freeze
      end

      # Returns the font size in points, if specified.
      #
      # @return [Numeric, nil]
      # @api public
      #: () -> Numeric?
      def font_size
        size = font&.size
        size if size.is_a?(Numeric)
      end

      # Returns the text and the font, the font as a Hash of the attributes it sets.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        { text: text, font: font&.to_h }.freeze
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

      #: (untyped font) -> Elements::Font?
      def normalize_run_font(font)
        record = case font
                 when Font, nil then font
                 when Hash then Font.new(**font)
                 else raise ArgumentError, "font must be an Elements::Font, a Hash, or nil (got #{font.inspect})"
                 end
        record unless NO_FONT.eql?(record)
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
      include DeepFreeze

      [Enumerable].each { |m| include m }

      value_attributes :runs

      # Formatting runs in this rich text string.
      attr_reader :runs #: Array[Elements::RichTextRun]

      # @param runs [Array<Elements::RichTextRun, Hash>] Text runs in this rich text string. A Hash has
      #   the keys +:text+ and +:font+, as the keywords of {Elements::RichTextRun}.
      # @raise [ArgumentError] If +runs+ is not an Array, a run is neither of these, or a Hash has
      #   another key (a String key is one).
      #: (runs: Array[Elements::RichTextRun | Hash[Symbol, untyped]]) -> void
      def initialize(runs:)
        raise ArgumentError, "runs must be an Array of Elements::RichTextRun or Hash (got #{runs.inspect})" unless runs.is_a?(Array)

        @runs = runs.map do |run|
          case run
          when RichTextRun then run
          when Hash
            RichTextRun.check_keys!(run)
            RichTextRun.new(text: run[:text].to_s, font: run[:font])
          else raise ArgumentError, "a run must be an Elements::RichTextRun or a Hash (got #{run.inspect})"
          end
        end
        # A file can use one long text in every cell, so the text is put together once.
        @text = @runs.join.freeze
        freeze
      end

      # Iterates over each text run in this rich text string.
      #
      # @yield [run]
      # @yieldparam run [Elements::RichTextRun]
      # @return [Enumerator, void]
      # @api public
      #: () { (Elements::RichTextRun) -> void } -> void
      #: () -> Enumerator[Elements::RichTextRun, void]
      def each(&block)
        return enum_for(:each) unless block

        runs.each(&block)
      end

      # Accesses a text run by index.
      #
      # @param index [Integer]
      # @return [Elements::RichTextRun, nil]
      # @api public
      #: (Integer index) -> Elements::RichTextRun?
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
      # @return [String] The text, which is frozen.
      # @api public
      #: () -> String
      def to_s
        @text
      end

      # Returns the runs, each as the Hash {Elements::RichTextRun#to_h} returns.
      #
      # {Elements::RichText.new} takes the result back: +RichText.new(**rich_text.to_h)+ equals
      # +rich_text+. With a block, each run is turned into a pair as +Enumerable#to_h+ does.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      #: [K, V] () { (Elements::RichTextRun) -> [K, V] } -> Hash[K, V]
      def to_h(&)
        return runs.to_h(&) if block_given?

        { runs: map(&:to_h).freeze }.freeze
      end
    end

    # Represents a worksheet hyperlink with an optional target URL, display text, tooltip (ScreenTip), and internal location.
    #
    # A hyperlink that a worksheet holds knows the cell or range it is on ({#ref}). In the 0.3
    # series the reference is not one of its attributes: +to_h+, +==+, +hash+, and +inspect+ leave it out.
    #
    # @example Create a hyperlink
    #   link = Elements::Hyperlink.new(url: "https://example.com", tooltip: "Visit website")
    #
    # @api public
    class Hyperlink
      include ValueObject
      include DeepFreeze
      singleton_class.prepend(StrictKeywords)

      value_attributes :url, :display, :tooltip, :location, extra_keywords: %i[ref]

      # Reference of the cell or range the hyperlink is on (e.g. "A1"), or nil for one that no worksheet holds.
      attr_reader :ref #: String?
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
      # @param ref [String, nil] Reference of the cell or range the hyperlink is on.
      #: (?url: String?, ?display: String?, ?tooltip: String?, ?location: String?, ?ref: String?) -> void
      def initialize(url: nil, display: nil, tooltip: nil, location: nil, ref: nil)
        @url = url
        @display = display
        @tooltip = tooltip
        @location = location
        @ref = ref
        freeze
      end

      # Returns a copy with the given attributes replaced. The copy keeps the reference unless +ref:+ is given.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [self]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        return self if changes.empty?

        super(ref: @ref, **changes)
      end

      # Returns the attributes a pattern asks for, and the reference when the pattern asks for +ref+.
      #
      # @param keys [Array<Symbol>, nil] The keys of the pattern, or nil for every attribute.
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        asked = super
        keys&.include?(:ref) ? asked.merge(ref: @ref).freeze : asked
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
        h.freeze
      end

      # Returns what {#to_h} returns.
      #
      # @return [Hash{Symbol => String}]
      # @deprecated Removed in 0.4.0. Use {#to_h}, also where Ruby converts for itself, as in +**object+ and +Hash#merge(object)+.
      # @api public
      #: () -> Hash[Symbol, String]
      def to_hash
        Deprecation.warn(Elements.to_hash_deprecation(self.class))
        to_h
      end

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
