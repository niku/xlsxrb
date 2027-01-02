# frozen_string_literal: true

require "json"
require "rbs"
require "stringio"

module Xlsxrb
  module Quality
    # Extracts and diffs what the `@api public` containers and members promise: the signatures, from the RBS
    # files, and what signatures do not say (constants, keywords, keys, enumerated values, ancestors, and
    # defaults), from the loaded library.
    module PublicApiSnapshot
      # Each part of a snapshot, with what a message puts before the name of one of its entries.
      SECTIONS = {
        "containers" => "container ", "members" => "", "constants" => "constant ", "constructors" => "constructor of ",
        "options" => "options of ", "to_h_keys" => "to_h keys of ", "enums" => "enumeration ", "exceptions" => "ancestors of ",
        "defaults" => "defaults of "
      }.freeze

      # Constants that are held as the name of their class: the version changes with every release,
      # the number of threads with the machine, and the tables say how a value object checks its keywords and
      # what its messages say.
      CONSTANTS_WITHOUT_VALUE = %i[DEFAULT_COMPRESSION_THREADS VERSION KEY_ALIASES REMOVED_KEYWORDS ATTRIBUTE_TYPES].freeze

      PARAMETER_KINDS = { keyreq: "required", key: "optional", keyrest: "any other", req: "positional", opt: "positional", rest: "positional" }.freeze
      private_constant :CONSTANTS_WITHOUT_VALUE, :PARAMETER_KINDS

      module_function

      def extract(sig_dir: "sig/generated")
        containers = {}
        members = {}

        aliases = {}
        constant_comments = {}

        Dir.glob(File.join(sig_dir, "**", "*.rbs")).each do |path|
          _, _, decls = RBS::Parser.parse_signature(File.read(path, encoding: Encoding::UTF_8))
          walk_declarations(decls, [], containers, members, aliases, constant_comments)
        end
        copy_members_to_aliases(aliases, members)

        {
          "containers" => containers.sort.to_h,
          "members" => members.sort.to_h,
          **extract_runtime(containers.keys.sort, members, constant_comments)
        }
      end

      # Returns the sections that are read from the loaded library, for the containers and members that are public.
      def extract_runtime(names, members, constant_comments)
        classes = names.to_h { |name| [name, resolve_constant(name)] }.select { |_name, mod| mod.is_a?(Class) }
        elements = classes.select { |name, _klass| name.start_with?("Xlsxrb::Elements::") }
        {
          "constants" => public_constants(names, constant_comments),
          "constructors" => elements.transform_values { |klass| constructor_keywords(klass) },
          "options" => options(members),
          "to_h_keys" => elements.select { |_name, klass| klass.public_method_defined?(:to_h) }.transform_values { |klass| to_h_keys(klass) }.merge(streamed_to_h_keys(names)).sort.to_h,
          "enums" => Elements::Enums.const_get(:TO_XML).to_h { |category, values| [category.name, values.keys.map(&:name).sort] }.sort.to_h,
          "exceptions" => classes.select { |_name, klass| klass <= Exception }.transform_values { |klass| exception_ancestors(klass) },
          "defaults" => elements.select { |_name, klass| made_without_arguments?(klass) }.transform_values { |klass| plain_value(klass.new.to_h) }
        }
      end

      # The constants of the public containers, and those that are marked public themselves, except
      # private ones, those marked `@api private`, and classes and modules, which are containers.
      def public_constants(names, comments)
        listed = names.flat_map { |name| (resolve_constant(name)&.constants(false) || []).map { |constant| "#{name}::#{constant}" } }
        listed.reject! { |name| comments[name].to_s.include?("@api private") }
        listed.concat(comments.select { |name, comment| comment.include?("@api public") && public_constant?(name) }.keys)
        listed.uniq.sort.filter_map do |name|
          value = resolve_constant(name)
          [name, CONSTANTS_WITHOUT_VALUE.include?(name[/\w+\z/].to_sym) ? value.class.name : plain_value(value)] unless value.is_a?(Module)
        end.to_h
      end

      def public_constant?(name)
        namespace, _, constant = name.rpartition("::")
        resolve_constant(namespace)&.constants(false)&.include?(constant.to_sym)
      end

      # Returns +value+ as JSON holds it: a Symbol with its colon, a value object under the name of its
      # class, and an object of another kind as the name of its class, which is the same in every run.
      def plain_value(value)
        case value
        when nil, true, false, Integer, String then value
        when Float then value.finite? ? value : value.to_s
        when Symbol, Range, Regexp then value.inspect
        when Array then value.map { |item| plain_value(item) }
        when Hash then value.to_h { |key, item| [key.is_a?(Symbol) ? key.name : key.to_s, plain_value(item)] }.sort.to_h
        when Elements::ValueObject then { value.class.name => plain_value(value.to_h) }
        else value.class.name
        end
      end

      # Returns the parameters of the constructor by name, each with how it is given.
      def constructor_keywords(klass)
        klass.instance_method(:initialize).parameters.to_h { |kind, name| [name.name, PARAMETER_KINDS.fetch(kind)] }.sort.to_h
      end

      def made_without_arguments?(klass)
        klass.public_method_defined?(:to_h) && klass.instance_method(:initialize).parameters.none? { |kind, _name| %i[req keyreq].include?(kind) }
      end

      # Returns every key that to_h of a value object can have. to_h leaves out the attributes that are
      # nil and the lists that have nothing in them, so it is asked of an object that has a value for each.
      def to_h_keys(klass)
        # The entries of the styles are those of the file.
        return klass.const_get(:ENTRIES).map(&:name).sort if klass == Elements::Styles

        # A shape has either its text or its paragraphs.
        forms = klass == Elements::Shape ? [[], [{}]].map { |runs| { "@paragraphs": [Elements::DrawingTextParagraph.new(runs: runs)] } } : [{}]
        forms.flat_map { |form| filled(klass, form).to_h.keys.map(&:name) }.uniq.sort
      end

      # Returns an instance with an empty Hash for each attribute, which stands for a part and for a list alike, and
      # in a list for one that is left out when it is empty.
      def filled(klass, form)
        object = klass.allocate
        attributes, lists = klass.const_defined?(:VALUE_IVARS) ? [klass.const_get(:VALUE_IVARS), (klass.const_get(:VALUE_LISTS) if klass.include?(Elements::ValueObject))] : [{}, nil]
        attributes.each { |name, ivar| object.instance_variable_set(ivar, form.fetch(ivar) { lists&.include?(name) ? [{}] : {} }) }
        object
      end

      # The rows and sheets of Xlsxrb.read hold a part of a file, so they are read from one.
      def streamed_to_h_keys(names)
        return {} unless names.include?("Xlsxrb::StreamRow") && names.include?("Xlsxrb::StreamSheet")

        file = StringIO.new
        Xlsxrb.write(file) { |writer| writer.sheet("Sheet1") { |sheet| sheet.row([1]) } }
        file.rewind
        keys = {}
        Xlsxrb.read(file) do |sheet|
          [sheet, sheet.each_row.first].each { |object| keys[object.class.name] = object.to_h.keys.map(&:name).sort }
        end
        keys
      end

      # Modules that other libraries mix into Object are no part of the API, so the superclasses are listed.
      def exception_ancestors(klass)
        klass.ancestors.grep(Class).drop(1).take_while { |ancestor| ancestor != Object }.map(&:name)
      end

      # Returns the keys that each public method with `**` in its signature takes there, or nil where no
      # table of the library is known here. The keywords that the signature names are not repeated. `with`
      # takes the keywords of the constructor.
      def options(members)
        tables = option_tables.transform_values { |keys| keys.map(&:name).uniq.sort }
        entries = members.select { |name, member| !name.end_with?("#with") && member["signatures"].any? { |signature| signature.include?("**") } }
        entries.keys.sort.to_h { |name| [name, tables[name] || tables[name[/\w+\z/]]] }
      end

      # The tables by which the library checks the options, by the full name of the method or, where a method of
      # that name takes the same options in every builder, by its short name.
      def option_tables
        helpers = ->(name) { DslHelpers.const_get(name) }
        attributes = ->(name) { Elements.const_get(name).const_get(:ALLOWED_KEYWORDS) }
        data_validation = DataValidationBuilder.const_get(:ALLOWED_KEYS)
        {
          "Xlsxrb.array_formula" => attributes.call(:Formula), "Xlsxrb.comment" => attributes.call(:Comment), "Xlsxrb.rich_text" => attributes.call(:Font),
          "app_properties" => attributes.call(:AppProperties), "calculation_properties" => attributes.call(:CalculationProperties),
          "core_properties" => attributes.call(:CoreProperties), "workbook_properties" => attributes.call(:WorkbookProperties),
          "workbook_protection" => attributes.call(:WorkbookProtection), "workbook_view" => attributes.call(:WorkbookView),
          "header_footer" => attributes.call(:HeaderFooter), "ignored_error" => attributes.call(:IgnoredError), "page_setup" => attributes.call(:PageSetup),
          "print_options" => attributes.call(:PrintOptions), "protected_range" => attributes.call(:ProtectedRange),
          "sheet_calculation_properties" => attributes.call(:SheetCalculationProperties), "sheet_format" => attributes.call(:SheetFormat),
          "sheet_properties" => attributes.call(:SheetProperties), "sheet_protection" => attributes.call(:SheetProtection), "sheet_view" => attributes.call(:SheetView),
          "sheet" => helpers.call(:OPTION_TYPES).fetch(:sheet).keys + attributes.call(:SheetProperties),
          "conditional_format" => helpers.call(:CONDITIONAL_FORMAT_KEYS), "Xlsxrb::ConditionalFormatBuilder#initialize" => helpers.call(:CONDITIONAL_FORMAT_KEYS),
          "data_validation" => data_validation, "Xlsxrb::DataValidationBuilder#initialize" => data_validation,
          "default_font" => helpers.call(:DEFAULT_FONT_KEYS), "image" => helpers.call(:IMAGE_KEYS), "outline_properties" => helpers.call(:OUTLINE_PROPERTY_KEYS),
          "pivot_table" => helpers.call(:PIVOT_TABLE_KEYS), "shape" => helpers.call(:SHAPE_KEYS), "sort_state" => helpers.call(:SORT_STATE_KEYS),
          "sparkline_group" => helpers.call(:SPARKLINE_GROUP_KEYS),
          "table" => helpers.call(:TABLE_KEYS) - helpers.call(:TABLE_UNHELD_KEYS), "Xlsxrb::TableBuilder#initialize" => helpers.call(:TABLE_KEYS),
          "Xlsxrb::TableBuilder#column" => helpers.call(:TABLE_COLUMN_KEYS), "Xlsxrb::TableBuilder#calculated_column" => helpers.call(:TABLE_COLUMN_KEYS),
          "style" => StyleBuilder.const_get(:OPTION_KEYS), "cell_style" => StyleBuilder.const_get(:OPTION_KEYS), "Xlsxrb::StyleBuilder#font" => StyleBuilder.const_get(:NESTED_OPTION_KEYS).fetch(:font),
          **chart_option_tables(helpers.call(:CHART_PARTS))
        }
      end

      # The setters of a chart and of a series take the keywords of the part that they set.
      def chart_option_tables(parts)
        chart, series = parts.fetch_values(:chart, :series)
        {
          "chart" => chart.fetch(:keys),
          **chart.fetch(:parts).to_h { |name, kind| ["Xlsxrb::ChartBuilder##{name}", parts.fetch(kind).fetch(:keys)] },
          **series.fetch(:parts).to_h { |name, kind| ["Xlsxrb::ChartBuilder::SeriesBuilder##{name}", parts.fetch(kind).fetch(:keys)] },
          **series.slice(:line, :fill).transform_keys { |name| "Xlsxrb::ChartBuilder::SeriesBuilder##{name}" }
        }
      end

      def format_json(snapshot)
        "#{JSON.pretty_generate(snapshot)}\n"
      end

      def diff(expected, actual)
        removed = []
        added = []
        changed = []

        SECTIONS.each do |section, prefix|
          compare_maps(expected.fetch(section, {}), actual.fetch(section, {}), removed, added, changed, prefix: prefix)
        end

        {
          removed: removed.sort,
          added: added.sort,
          changed: changed.sort_by { |c| c[:key] }
        }
      end

      def compare_maps(expected_map, actual_map, removed, added, changed, prefix: "")
        expected_map.each do |key, exp_val|
          if actual_map.key?(key)
            act_val = actual_map[key]
            changed << { key: "#{prefix}#{key}", expected: exp_val, actual: act_val } if exp_val != act_val
          else
            removed << "#{prefix}#{key}"
          end
        end

        actual_map.each_key do |key|
          added << "#{prefix}#{key}" unless expected_map.key?(key)
        end
      end

      # Describes an entry of `changed`: what a list or a table lost and gained, and any other value as it was and is.
      def describe_change(expected, actual)
        return "expected #{expected.inspect}, actual #{actual.inspect}" unless [expected, actual].all?(Array) || [expected, actual].all?(Hash)

        "removed #{(expected.to_a - actual.to_a).inspect}, added #{(actual.to_a - expected.to_a).inspect}"
      end

      LIFECYCLE_METHODS = %i[initialize initialize_copy included extended inherited].freeze
      private_constant :LIFECYCLE_METHODS

      # A class that is declared as another name of a class (`class Old = New`) has the members of that class.
      def copy_members_to_aliases(aliases, members)
        aliases.each do |name, target|
          members.keys.each do |key|
            separator = key[target.size]
            members["#{name}#{key[target.size..]}"] = members[key] if key.start_with?(target) && [".", "#"].include?(separator)
          end
        end
      end

      def record_class_alias(decl, namespace, containers, aliases)
        comment = decl.comment&.string.to_s
        return if comment.include?("@api private") || !comment.include?("@api public")

        full_name = (namespace + [decl.new_name.name.to_s]).join("::")
        containers[full_name] = { "kind" => "class", "deprecated" => comment.include?("@deprecated") }
        aliases[full_name] = (namespace + [decl.old_name.name.to_s]).join("::")
      end

      def walk_declarations(decls, namespace, containers, members, aliases = {}, constant_comments = {})
        decls.each do |decl|
          record_class_alias(decl, namespace, containers, aliases) if decl.is_a?(RBS::AST::Declarations::ClassAlias)
          next unless decl.is_a?(RBS::AST::Declarations::Class) || decl.is_a?(RBS::AST::Declarations::Module)

          name = decl.name.name.to_s
          full_name = (namespace + [name]).join("::")
          comment = decl.comment&.string.to_s
          container_public = !comment.include?("@api private") && comment.include?("@api public")
          if container_public
            kind = decl.is_a?(RBS::AST::Declarations::Module) ? "module" : "class"
            containers[full_name] = {
              "kind" => kind,
              "deprecated" => comment.include?("@deprecated")
            }
          end

          visibility = :public
          decl.members.each do |member|
            case member
            when RBS::AST::Declarations::Class, RBS::AST::Declarations::Module, RBS::AST::Declarations::ClassAlias
              walk_declarations([member], namespace + [name], containers, members, aliases, constant_comments)
            when RBS::AST::Declarations::Constant
              constant_comments["#{full_name}::#{member.name.name}"] = member.comment&.string.to_s
            when RBS::AST::Members::Private
              visibility = :private
            when RBS::AST::Members::Public
              visibility = :public
            else
              record_member(full_name, member, members, container_public: container_public, visibility: visibility)
            end
          end
        end
      end

      def record_member(namespace, member, members, container_public: false, visibility: :public)
        return if visibility == :private

        case member
        when RBS::AST::Members::MethodDefinition
          comment = member.comment&.string.to_s
          return if comment.include?("@api private")

          explicit_public = comment.include?("@api public")
          return unless explicit_public || container_public

          deprecated = comment.include?("@deprecated")
          signatures = member.overloads.map { |overload| normalize_sig(overload.method_type.to_s) }.sort
          separators = case member.kind
                       when :singleton then ["."]
                       when :singleton_instance then [".", "#"]
                       else ["#"]
                       end
          separators.each do |sep|
            next if !explicit_public && runtime_private?(namespace, sep, member.name)

            members["#{namespace}#{sep}#{member.name}"] = {
              "kind" => "method",
              "signatures" => signatures,
              "deprecated" => deprecated
            }
          end
        when RBS::AST::Members::AttrReader, RBS::AST::Members::AttrWriter, RBS::AST::Members::AttrAccessor
          comment = member.comment&.string.to_s
          return if comment.include?("@api private")

          explicit_public = comment.include?("@api public")
          return unless explicit_public || container_public

          kind = case member
                 when RBS::AST::Members::AttrReader then "attr_reader"
                 when RBS::AST::Members::AttrWriter then "attr_writer"
                 else "attr_accessor"
                 end
          sep = member.kind == :singleton ? "." : "#"
          members["#{namespace}#{sep}#{member.name}"] = {
            "kind" => kind,
            "signatures" => [normalize_sig(member.type.to_s)],
            "deprecated" => comment.include?("@deprecated")
          }
        when RBS::AST::Members::Alias
          comment = member.comment&.string.to_s
          return if comment.include?("@api private")

          explicit_public = comment.include?("@api public")
          return unless explicit_public || container_public

          sep = member.kind == :singleton ? "." : "#"
          return if !explicit_public && runtime_private?(namespace, sep, member.new_name)

          members["#{namespace}#{sep}#{member.new_name}"] = {
            "kind" => "alias",
            "signatures" => [member.old_name.to_s],
            "deprecated" => comment.include?("@deprecated")
          }
        end
      end

      def runtime_private?(namespace, sep, name)
        return true if LIFECYCLE_METHODS.include?(name)

        mod = resolve_constant(namespace)
        return false unless mod

        if sep == "."
          mod.singleton_class.private_method_defined?(name, false)
        else
          mod.private_method_defined?(name, false)
        end
      end

      def resolve_constant(full_name)
        full_name.split("::").reduce(Object) do |const, part|
          return nil unless const.const_defined?(part, false)

          const.const_get(part, false)
        end
      end

      def normalize_sig(sig)
        sig.gsub(/\s+/, " ").strip
      end
    end
  end
end
