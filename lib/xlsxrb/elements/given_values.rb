# frozen_string_literal: true
# rbs_inline: enabled

module Xlsxrb
  # The check of the values that a caller gives to the value objects. It reads the tables of the methods of the builders,
  # and the classes themselves, so it is loaded after both.
  module DslHelpers
    # The types of the attributes of the value objects, for {rejected_values}: a type of {Elements::AttributeTypes},
    # a category of {Elements::Enums}, or an Array of such alternatives. Of a range only the kind of the number
    # counts here; {Elements::Workbook#errors} names a number outside it. A type is as wide as what the method of a
    # builder that makes the same takes, and as what a file gives. An attribute without a type here takes any
    # value, or its constructor rejects others.
    given_typed = ->(type, *names) { names.to_h { |name| [name, type] } }
    # The types that a class declares itself.
    given_own = ->(name) { Elements.const_get(name).const_get(:ATTRIBUTE_TYPES) } #: untyped
    given_integer = Elements::AttributeTypes::UNSIGNED_INT
    given_note = %i[text number].freeze
    given_place = {
      **given_typed.call(given_integer, *CHART_PLACE_KEYS), **given_typed.call(:number, *CHART_OFFSET_KEYS)
    }.freeze
    # The fields of a shape, without the parts, whose value objects are checked themselves.
    given_fields = lambda do |fields|
      kinds = { flag: :boolean, bool: :boolean, mark: :boolean, number: :number, text_points: :number, string: :string, word: :word }
      fields.filter_map { |name, (_key, kind, argument)| [name, kinds.fetch(kind, argument)] if kinds.key?(kind) || %i[enum integer].include?(kind) }.to_h
    end
    given_gradient, given_pattern = SHAPE_FILL.values_at(:gradient, :pattern).map { |field| field.fetch(2) } #: untyped
    given_types = {
      Formula: {
        **FORMULA_TYPES, type: :formula_type, data_table_ref1: :text, data_table_ref2: :text,
                         **given_typed.call(:boolean, :calculate_always, :always_calculate_array, :assign_to_name, :data_table_2d, :data_table_row)
      },
      Hyperlink: { **OPTION_TYPES.fetch(:hyperlink), ref: :text },
      Comment: { **OPTION_TYPES.fetch(:comment), ref: :text, author_id: given_integer },
      ThreadedComment: { **OPTION_TYPES.fetch(:threaded_comment), id: :string, ref: :text, created: :time },
      RichTextRun: { text: given_note },
      CoreProperties: OPTION_TYPES.fetch(:core_properties),
      AppProperties: OPTION_TYPES.fetch(:app_properties),
      # A theme version that is no number is held as the text of the file.
      WorkbookProperties: { **given_own.call(:WorkbookProperties), default_theme_version: [given_integer, :word] },
      # A sheet is given to workbook_view by its index or by its name, so these two take both.
      WorkbookView: given_own.call(:WorkbookView),
      CalculationProperties: given_own.call(:CalculationProperties),
      WorkbookProtection: { **OPTION_TYPES.fetch(:workbook_protection), **given_typed.call(:string, :legacy_password_hash, :legacy_revisions_password_hash) },
      CustomProperty: { **OPTION_TYPES.fetch(:custom_property), name: :text },
      DefinedName: { hidden: :boolean, comment: given_note, value: :formula, local_sheet_id: given_integer, **given_typed.call(:text, :name, :local_sheet_name) },
      DimensionBounds: given_typed.call(given_integer, :min_row, :max_row, :min_column, :max_column),
      Workbook: { date1904: :boolean },
      Worksheet: { name: :text, print_area: :text, state: :sheet_state, date1904: :boolean },
      Column: { **given_own.call(:Column), end_index: given_integer },
      SheetProperties: { **given_own.call(:SheetProperties), code_name: :text, sync_ref: :text },
      SheetFormat: { **given_own.call(:SheetFormat), base_column_width: :number },
      SheetView: { **given_own.call(:SheetView), top_left_cell: :text },
      SheetCalculationProperties: given_own.call(:SheetCalculationProperties),
      SheetProtection: { **OPTION_TYPES.fetch(:sheet_protection), legacy_password_hash: :string },
      ProtectedRange: { **OPTION_TYPES.fetch(:protected_range), sqref: :text, legacy_password_hash: :string },
      OutlineProperties: OPTION_TYPES.fetch(:outline_properties),
      IgnoredError: { **OPTION_TYPES.fetch(:ignored_error), sqref: :text },
      FreezePane: { row: given_integer, top_left_cell: :text },
      SplitPane: { x_split: :number, y_split: :number, top_left_cell: :text },
      Selection: { active_cell_id: given_integer, **given_typed.call(:text, :active_cell, :sqref) },
      BackgroundImage: { filename: :string, extension: :text, data: :word, content_type: :word },
      PageSetup: given_own.call(:PageSetup),
      PageMargins: given_own.call(:PageMargins),
      HeaderFooter: given_own.call(:HeaderFooter),
      PrintOptions: given_own.call(:PrintOptions),
      PageBreak: { **given_typed.call(given_integer, :id, :max, :min), manual: :boolean, pivot_table: :boolean },
      HeaderFooterImage: { filename: :string, extension: :text, data: :word, content_type: :word, width: :number, height: :number },
      DataValidation: { **OPTION_TYPES.fetch(:data_validation), sqref: :text },
      ConditionalFormat: { **OPTION_TYPES.fetch(:conditional_format), sqref: :text },
      Sparkline: { sqref: :text, formula: :formula },
      SparklineGroup: SPARKLINE_GROUP_TYPES,
      PhoneticProperties: { font_id: given_integer },
      AutoFilter: { ref: :text },
      FilterColumn: { column_id: given_integer, **FILTER_BUTTONS, blank: :boolean, custom_filters_and: :boolean },
      SortState: { ref: :text, **OPTION_TYPES.fetch(:sort_state) },
      SortCondition: { ref: :text, **SORT_CONDITION_VALUES },
      Table: { **OPTION_TYPES.fetch(:table), ref: :text, header_row_shown: :boolean },
      TableColumn: TABLE_COLUMN_VALUES,
      TableStyleInfo: TABLE_STYLE_VALUES,
      PivotTable: { **PIVOT_VALUE_TYPES.fetch(:pivot_table), destination: :text },
      PivotTableStyleInfo: PIVOT_VALUE_TYPES.fetch(:style_info),
      # A field is given by its index or by its name.
      PivotDataField: { **PIVOT_VALUE_TYPES.fetch(:data_fields), **given_typed.call([given_integer, :text], :field, :base_field) },
      PivotPageField: { **PIVOT_VALUE_TYPES.fetch(:page_fields), field: [given_integer, :text] },
      PivotField: PIVOT_VALUE_TYPES.fetch(:fields),
      PivotItem: PIVOT_VALUE_TYPES.fetch(:items),
      PivotCache: { **PIVOT_VALUE_TYPES.fetch(:cache), **PIVOT_VALUE_TYPES.fetch(:cache_source) },
      PivotCacheField: PIVOT_VALUE_TYPES.fetch(:cache_fields),
      Font: { **OPTION_TYPES.fetch(:rich_text), size: %i[number word], underline: %i[underline boolean] },
      GradientStop: { position: :number },
      GradientFill: given_typed.call(:number, :degree, :left, :right, :top, :bottom),
      BorderSide: { style: [:border_style, given_integer] },
      Border: given_typed.call(:boolean, :diagonal_up, :diagonal_down, :outline),
      Alignment: {
        **given_typed.call(given_integer, :text_rotation, :indent, :relative_indent, :reading_order),
        **given_typed.call(:boolean, :wrap_text, :shrink_to_fit, :justify_last_line)
      },
      CellProtection: { locked: :boolean, hidden: :boolean },
      CellFormat: {
        **given_typed.call(given_integer, :number_format_id, :font_id, :fill_id, :border_id, :cell_style_format_id),
        **given_typed.call(
          :boolean, :apply_number_format, :apply_font, :apply_fill, :apply_border, :apply_alignment, :apply_protection, :quote_prefix, :pivot_button
        )
      },
      CellStyle: { **OPTION_TYPES.fetch(:cell_style), name: :text, cell_style_format_id: given_integer },
      NumberFormat: { number_format_id: given_integer, format_code: :word },
      TableStyleElement: { size: given_integer, differential_format_id: given_integer },
      TableStyle: { name: :text, pivot: :boolean, table: :boolean },
      TableStyles: { default_table_style: :text, default_pivot_style: :text },
      SourceRect: given_typed.call(:number, :top, :bottom, :left, :right),
      Chart: given_place,
      ChartNumberFormat: { format_code: :word, source_linked: :boolean },
      Image: { **OPTION_TYPES.fetch(:image), **given_place, rotation: :number },
      Shape: {
        **OPTION_TYPES.fetch(:shape), **given_place, rotation: :number, text_link: :string, **given_typed.call(:boolean, :locks_text, :no_group, :no_rotation)
      },
      # A color can be given by its name inside another part.
      DrawingColor: { rgb: :text, scheme: :scheme_color, alpha: :number },
      DrawingPattern: given_fields.call(given_pattern),
      DrawingGradient: given_fields.call(given_gradient),
      DrawingGradientStop: { position: :number },
      # An edge can be a percentage in the other form that a file has for it, "50%".
      DrawingTileRect: given_typed.call(%i[number word], *SHAPE_RECT.keys),
      DrawingFill: { none: :boolean },
      DrawingDashStop: { dash: :number, space: :number },
      DrawingLineEnd: given_fields.call(SHAPE_LINE_END),
      DrawingLine: { none: :boolean, **given_fields.call(SHAPE_LINE) },
      DrawingOuterShadow: given_fields.call(SHAPE_OUTER_SHADOW),
      DrawingInnerShadow: given_fields.call(SHAPE_INNER_SHADOW),
      DrawingGlow: given_fields.call(SHAPE_GLOW),
      DrawingSoftEdge: given_fields.call(SHAPE_SOFT_EDGE),
      DrawingReflection: given_fields.call(SHAPE_REFLECTION),
      DrawingBlur: given_fields.call(SHAPE_BLUR),
      # The font of a chart takes a Symbol for its name.
      DrawingFont: { **given_fields.call(SHAPE_FONT), name: :text },
      DrawingInsets: given_fields.call(SHAPE_INSETS),
      DrawingAutofit: given_fields.call(SHAPE_AUTOFIT),
      DrawingTextWarp: given_fields.call(SHAPE_WARP),
      DrawingTextBody: given_fields.call(SHAPE_TEXT_BODY),
      DrawingSpacing: given_fields.call(SHAPE_SPACING),
      DrawingAdjustValue: given_fields.call(SHAPE_ADJUST_VALUE),
      DrawingTabStop: given_fields.call(SHAPE_TAB_STOP),
      DrawingBullet: given_fields.call(SHAPE_BULLET),
      DrawingParagraph: given_fields.call(SHAPE_PARAGRAPH),
      DrawingTextRun: { text: given_note },
      DrawingTextParagraph: { text: given_note },
      **PART_VALUES
    }
    given_enums = OBJECT_ENUMS.transform_values { |enums| enums.select { |_name, category| category.is_a?(Symbol) } }
    chart_classes = Elements.constants.select { |name| (klass = Elements.const_get(name)).is_a?(Class) && klass.include?(Elements::ChartRecord) } #: untyped
    # The parts of a chart reject the other values themselves, by CHART_PARTS.
    chart_classes.each { |name| given_enums[name] = chart_enums(Elements.const_get(name)) }
    # Each type as the category of the enumeration or nil, and the other types that are taken.
    given_kinds = lambda do |type|
      kinds = (type.is_a?(Array) ? type : [type]).map do |kind|
        case kind
        when Range then kind.begin.is_a?(Integer) ? :integer : :number
        when :length, :base64 then :string
        else kind
        end
      end
      categories, others = kinds.partition { |kind| Elements::Enums.category?(kind) }
      [categories.first, others]
    end
    GIVEN_TYPES = Ractor.make_shareable(
      given_enums.merge(given_types) { |_name, enums, types| { **enums, **types } }.to_h do |name, types|
        [Elements.const_get(name), types.transform_values(&given_kinds)]
      end
    )
    # The keys of a transform of a color, which is no value object.
    GIVEN_TRANSFORM = Ractor.make_shareable({ type: given_kinds.call(:color_transform), value: given_kinds.call(:number) })
    # The constants that a formula can be.
    GIVEN_CONSTANTS = [Numeric, TrueClass, FalseClass, Date, Time].freeze
    # The lists that hold no Hash of attributes and can be long.
    GIVEN_DATA = %i[rows cells shared_strings records shared_items unmapped_data].freeze

    # What holds the attributes that are no single value, and what is in them: an Array (or another list), a Hash, or
    # nothing for a part that is given itself. A class stands for its instances, and a Hash for the attributes of one.
    given_kind = ->(names) { names.map { |name| name.is_a?(Symbol) ? Elements.const_get(name) : name } } #: untyped
    given_part = ->(*names) { [[], given_kind.call([*names, Hash])] }
    given_list = ->(*names) { [[Array], given_kind.call(names)] }
    given_parts = ->(*names) { given_list.call(*names, Hash) }
    given_fields_of = [Integer, String, Symbol].freeze
    given_errors = given_list.call(:ValidationError, String)
    given_hash = [[Hash], nil] #: untyped
    given_looks = { alignment: given_part.call(:Alignment), protection: given_part.call(:CellProtection) }
    GIVEN_KINDS = Ractor.make_shareable(
      {
        AppProperties: { heading_pairs: given_list.call(Array), titles_of_parts: given_list.call(String, Symbol) },
        AutoFilter: { filter_columns: given_hash },
        Cell: { errors: given_errors, threaded_comments: given_parts.call(:ThreadedComment), formula: given_part.call(:Formula, String, Symbol), unmapped_data: given_hash },
        CellFormat: given_looks,
        ColorPalette: { indexed: given_list.call(String) },
        ColorScale: { colors: given_parts.call(:Color, String, Symbol) },
        Column: { errors: given_errors, unmapped_data: given_hash },
        ConditionalFormat: { formulas: [[Array, String, Symbol, *GIVEN_CONSTANTS], given_kind.call([String, Symbol, *GIVEN_CONSTANTS]), "a formula or an Array of formulas"] },
        DifferentialFormat: { **given_looks, border: given_part.call(:Border), fill: given_part.call(:Fill), font: given_part.call(:Font) },
        FilterColumn: { filters: given_list.call(String, Symbol, Numeric, TrueClass, FalseClass) },
        Image: { unmapped_data: given_hash },
        PivotTable: {
          row_fields: given_list.call(*given_fields_of), column_fields: given_list.call(*given_fields_of),
          field_attrs: [[Array, Hash], [Hash, NilClass]], field_names: given_list.call(String, Symbol, NilClass), items: [[Hash], [Array, NilClass]]
        },
        ProtectedRange: { security_descriptors: given_list.call(String, Symbol) },
        Row: { errors: given_errors, cells: given_list.call(:Cell), unmapped_data: given_hash },
        SparklineGroup: { sparklines: given_parts.call(:Sparkline) },
        Table: {
          filter_columns: given_hash, columns: given_parts.call(:TableColumn, String, Symbol), style_info: given_part.call(:TableStyleInfo, FalseClass)
        },
        Workbook: {
          errors: given_errors, unmapped_data: given_hash, defined_names: given_parts.call(:DefinedName), custom_properties: [[Hash, Array], nil],
          sheets: given_list.call(:Worksheet), shared_strings: given_list.call(String, Symbol, :RichText), styles: given_part.call(:Styles),
          workbook_properties: given_part.call(:WorkbookProperties), workbook_view: given_part.call(:WorkbookView),
          calculation_properties: given_part.call(:CalculationProperties), core_properties: given_part.call(:CoreProperties),
          app_properties: given_part.call(:AppProperties), workbook_protection: given_part.call(:WorkbookProtection)
        },
        Worksheet: {
          errors: given_errors, unmapped_data: given_hash, filter_columns: given_hash, rows: given_list.call(:Row), row_breaks: given_parts.call(:PageBreak, Integer),
          column_breaks: given_parts.call(:PageBreak, Integer, String, Symbol), styles: given_part.call(:Styles),
          freeze_pane: given_part.call(:FreezePane), split_pane: given_part.call(:SplitPane),
          print_titles: given_part.call(:PrintTitles), sheet_properties: given_part.call(:SheetProperties),
          **%i[cell_watches merged_cells].to_h { |name| [name, given_list.call(String, Symbol)] },
          **{
            charts: :Chart, columns: :Column, comments: :Comment, conditional_formats: :ConditionalFormat, data_validations: :DataValidation, header_footer_images: :HeaderFooterImage,
            ignored_errors: :IgnoredError, images: :Image, pivot_tables: :PivotTable, protected_ranges: :ProtectedRange, selections: :Selection, shapes: :Shape,
            sparkline_groups: :SparklineGroup, tables: :Table, threaded_comments: :ThreadedComment
          }.transform_values { |name| given_parts.call(name) },
          hyperlinks: [[Array, Hash], given_kind.call([:Hyperlink, String, Hash])]
        }
      }.transform_keys { |name| Elements.const_get(name) }
    )

    # What a value object takes today and version 0.6.0 rejects, besides what GIVEN_KINDS says: the types of the attributes
    # that take any value, those that take no nil, and those of which Excel fixes the words, so that a Symbol is rejected for
    # them (ADR 0069).
    given_later = {
      Cell: { raw_value: :string, number_format: :word },
      Formula: { expression: :string },
      FreezePane: { column: [given_integer, :string] },
      PivotCache: { refreshed_by: :string },
      PivotDataField: { name: :string },
      PivotTable: PIVOT_TEXTS.to_h { |name| [name, :string] },
      PrintTitles: { rows: :string, columns: :string },
      ValidationError: { sheet_name: :string },
      WorkbookView: given_typed.call([given_integer, :string], :active_sheet_index, :first_sheet_index),
      Worksheet: { dimension: :string }
    }
    GIVEN_LATER = Ractor.make_shareable(given_later.to_h { |name, types| [Elements.const_get(name), types.transform_values(&given_kinds)] })
    GIVEN_REQUIRED = Ractor.make_shareable(
      { Worksheet: { name: "a String" }, Formula: { expression: "a String" }, DimensionBounds: %i[min_row max_row min_column max_column].to_h { |name| [name, "an Integer"] } }
        .transform_keys { |name| Elements.const_get(name) }
    )
    GIVEN_FIXED = Ractor.make_shareable(
      {
        ColorPalette: %i[indexed], DrawingColor: %i[rgb], PivotTableStyleInfo: %i[name], TableStyle: %i[name], TableStyleInfo: %i[name], TableStyles: %i[default_table_style default_pivot_style]
      }.transform_keys { |name| Elements.const_get(name) }
    )
    # The attributes that take false as nil until version 0.6.0.
    GIVEN_FALSE = Ractor.make_shareable([Elements::BackgroundImage, Elements::HeaderFooterImage].to_h { |klass| [klass, %i[filename]] })
    # The attributes that one of these tables says something about.
    GIVEN_CHECKED = Ractor.make_shareable(
      [GIVEN_TYPES, GIVEN_KINDS, GIVEN_LATER, GIVEN_REQUIRED].flat_map(&:keys).uniq.to_h do |klass|
        names = [GIVEN_TYPES, GIVEN_KINDS, GIVEN_LATER, GIVEN_REQUIRED].flat_map { |table| table.fetch(klass, {}).keys }
        names += %i[hyperlink comment] if klass == Elements::Cell
        [klass, names.to_h { |name| [name, true] }]
      end
    )
    private_constant :GIVEN_CHECKED, :GIVEN_CONSTANTS, :GIVEN_TYPES, :GIVEN_TRANSFORM, :GIVEN_DATA, :GIVEN_KINDS, :GIVEN_LATER, :GIVEN_REQUIRED, :GIVEN_FIXED, :GIVEN_FALSE

    # Returns +given+ with a String in the place of each Symbol that is given for a text in the caller's words (ADR 0069).
    #
    # @param klass [Class] The class of the object.
    # @param given [Hash{Symbol => Object}] The keywords that it is made with.
    # @return [Hash{Symbol => Object}]
    # @api private
    #: (untyped klass, Hash[Symbol, untyped] given) -> Hash[Symbol, untyped]
    def self.held_strings(klass, given)
      types = GIVEN_TYPES[klass] or return given
      held = nil
      given.each do |name, value|
        next unless value.is_a?(Symbol) && types[name]&.last&.include?(:string)

        held ||= given.dup
        held[name] = value.name
      end
      held || given
    end

    # Returns what a caller gives to a value object and what its attributes do not take:
    # a value of another type, a Symbol that is no value of the enumeration, and the word that a file has for one
    # that is. nil and a String that the library knows no Symbol for are taken. A part that is given as a
    # Hash is checked as the value object that is made of it.
    #
    # @param object [Elements::ValueObject] The object that is made.
    # @param given [Hash{Symbol => Object}] The keywords that it is made with.
    # @return [Array<Array>] The class, the attribute, its types, and the value of each.
    # @api private
    #: (untyped object, Hash[Symbol, untyped] given) -> Array[untyped]
    def self.rejected_values(object, given)
      types = GIVEN_TYPES[object.class] || Elements::EMPTY_HASH
      found = Elements::EMPTY_ARRAY #: Array[untyped]
      given.each do |name, value|
        next if value.nil? || (value.equal?(false) && GIVEN_FALSE[object.class]&.include?(name))

        if (type = types[name])
          found += [[object.class, name, type, value]] unless given_value?(type, value) || float_for?(value, object, name)
        elsif value.is_a?(Hash) || (value.is_a?(Array) && !GIVEN_DATA.include?(name) && value.any?(Hash))
          found += rejected_parts(object, name, value)
        end
      end
      found
    end

    # Raises for the first value that {rejected_values} finds.
    #
    # @param object [Elements::ValueObject] The object that is made.
    # @param given [Hash{Symbol => Object}] The keywords that it is made with.
    # @param before [Elements::ValueObject, nil] The object that with was called on. What it holds is taken again.
    # @raise [ArgumentError]
    # @api private
    #: (untyped object, Hash[Symbol, untyped] given, ?untyped before) -> void
    def self.check_given_values(object, given, before = nil)
      if before
        held = before.to_h
        given = given.reject { |name, value| value == held[name] || value == held_attribute(before, name) }
      end
      # Those with PartKeywords check what they are given before they are made.
      rejected = rejected_values(object, given).first unless object.is_a?(Elements::PartKeywords)
      raise ArgumentError, given_problem(*rejected) if rejected

      later_problems(object, given).each { |problem| Deprecation.warn(problem, uplevel: nil) }
    end

    # Whether {check_given_values} has something to say about what a value object is given. The caller is
    # looked up only then, for speed.
    #
    # @api private
    #: (untyped object, Hash[Symbol, untyped] given) -> bool
    def self.doubtful_values?(object, given)
      checked = GIVEN_CHECKED[object.class] || Elements::EMPTY_HASH
      return false if given.none? { |name, value| checked.key?(name) || value.is_a?(Hash) || value.is_a?(Array) }

      rejected_values(object, given).any? || later_problems(object, given).any?
    end

    # Returns the messages about what a value object takes today, and what version 0.6.0 rejects or holds as
    # something else. A part that is given as a Hash is checked as the value object that is made of it.
    #
    # @param object [Elements::ValueObject] The object that is made.
    # @param given [Hash{Symbol => Object}] The keywords that it is made with.
    # @return [Array<String>]
    # @api private
    #: (untyped object, Hash[Symbol, untyped] given) -> Array[String]
    def self.later_problems(object, given)
      found = Elements::EMPTY_ARRAY #: Array[String]
      found += Elements::Cell._unwritten(object, given).map { |problem| later_rejected(problem) } if object.is_a?(Elements::Cell)
      unlisted = extension_problem(object, given)
      found += [later_rejected(unlisted)] if unlisted
      checked = GIVEN_CHECKED[object.class] || Elements::EMPTY_HASH
      given.each do |name, value|
        problem = (later_problem(object, name, value) if checked.key?(name))
        found += [problem] if problem
        next unless value.is_a?(Hash) || (value.is_a?(Array) && !GIVEN_DATA.include?(name) && value.any?(Hash))

        given_parts(object, name, value).each do |part, attributes|
          found += later_problems(part, part_attributes(part, attributes)) if part.is_a?(Elements::ValueObject)
        end
      end
      found
    end

    # Returns the message about the extension that a file would get for an image, when it is none of an image, or nil. A
    # name without an extension has none to judge, as in {normalize_image_format}.
    #: (untyped object, Hash[Symbol, untyped] given) -> String?
    def self.extension_problem(object, given)
      placed = object.is_a?(Elements::BackgroundImage) || object.is_a?(Elements::HeaderFooterImage)
      return unless placed || object.is_a?(Elements::Image)

      extension = given[:extension]&.to_s if placed
      if extension.nil? && text?(given[:filename]) && !(placed && object.extension)
        extension = File.extname(given[:filename].to_s)
        return if extension.delete_prefix(".").empty?
      end
      known = Elements::Image::MIME_TYPES
      return if extension.nil? || known.key?(extension.delete_prefix(".").downcase)

      "The image extension #{extension.delete_prefix(".").inspect} given to #{object.class.name.delete_prefix("Xlsxrb::")} is not one of #{known.keys.join(", ")}"
    end

    # Returns the message about +value+, given for the attribute +name+ of +object+, or nil.
    #: (untyped object, Symbol name, untyped value) -> String?
    def self.later_problem(object, name, value)
      klass = object.class
      if value.nil?
        form = GIVEN_REQUIRED.dig(klass, name)
        return form && later_rejected("#{attribute_place(klass, name)} takes #{form}, got nil")
      end
      return later_rejected(given_problem(klass, name, GIVEN_TYPES.dig(klass, name), value)) if value.equal?(false) && GIVEN_FALSE[klass]&.include?(name)

      kinds = GIVEN_KINDS.dig(klass, name)
      problem = kind_problem(klass, name, *kinds.values_at(0, 1, 2), value) if kinds
      return later_rejected(problem) if problem

      type = GIVEN_LATER.dig(klass, name) || GIVEN_TYPES.dig(klass, name)
      return unless type || kinds
      return if value == true && !type

      later_value_problem(object, name, type, value)
    end

    # Returns the message about a single value, or about the Symbols of a list, or nil.
    #: (untyped object, Symbol name, untyped type, untyped value) -> String?
    def self.later_value_problem(object, name, type, value)
      klass = object.class
      category = type&.first
      symbol = value.is_a?(Array) ? value.flatten(1).find { |item| item.is_a?(Symbol) } : (value if value.is_a?(Symbol))
      if category && value.is_a?(String)
        spelled = Elements::Enums.symbols_for(category).find { |known| known.name == value }
        later_rejected("#{attribute_place(klass, name)} takes #{spelled.inspect}, got #{value.inspect}") if spelled
      elsif symbol && (category.nil? || !Elements::Enums.symbols_for(category).include?(symbol))
        held = held_attribute(object, name)
        return unless held.is_a?(Symbol) || (held.is_a?(Array) && held.flatten(1).any?(Symbol))

        later_symbol_problem(klass, name, symbol)
      elsif GIVEN_LATER.dig(klass, name) && !given_value?(type, value)
        # A worksheet takes the rows and the columns of its titles in the forms of print_titles= too.
        return if klass == Elements::PrintTitles && held_attribute(object, name).is_a?(String)

        later_rejected(given_problem(klass, name, type, value))
      end
    end

    # Returns the message about a Symbol that is held.
    #: (untyped klass, Symbol name, Symbol value) -> String
    def self.later_symbol_problem(klass, name, value)
      return later_rejected("#{attribute_place(klass, name)} takes a String, got #{value.inspect}") if GIVEN_FIXED[klass]&.include?(name)

      later_held(attribute_place(klass, name), value)
    end

    # Returns the warning about a Symbol that is held as it is.
    #
    # @param place [String] What is given the Symbol.
    # @api private
    #: (String place, Symbol value) -> String
    def self.later_held(place, value)
      "#{place} holds the Symbol #{value.inspect}. It will hold the String #{value.name.inspect} in version 0.6.0. Give the String for the same result in both."
    end

    #: (String problem) -> String
    def self.later_rejected(problem)
      "#{problem}. It will raise ArgumentError in version 0.6.0."
    end

    #: (untyped klass, Symbol name) -> String
    def self.attribute_place(klass, name)
      "#{klass.name.delete_prefix("Xlsxrb::")} #{name}:"
    end

    # Returns the error for the value of another type with which a value object could not be made, or nil if each has
    # the type that its attribute takes. The constructors take a list, a Hash, or a part as it is, for
    # speed, and the wrong one raises where a method is called on it that it does not have.
    #
    # @param klass [Class] The class of the object.
    # @param given [Hash{Symbol => Object}] The keywords that it was to be made with.
    # @return [ArgumentError, nil]
    # @api private
    #: (untyped klass, Hash[Symbol, untyped] given) -> ArgumentError?
    def self.given_kind_error(klass, given)
      problem = kind_problems(klass, given).first
      problem ||= GIVEN_TYPES.fetch(klass, Elements::EMPTY_HASH).filter_map do |name, type|
        given_problem(klass, name, type, given[name]) unless given[name].nil? || given_value?(type, given[name])
      end.first
      ArgumentError.new(problem) if problem
    end

    # Returns the messages about the lists, the Hashes, and the parts that are of another kind than their attributes take.
    #: (untyped klass, Hash[Symbol, untyped] given) -> Array[String]
    def self.kind_problems(klass, given)
      GIVEN_KINDS.fetch(klass, Elements::EMPTY_HASH).filter_map { |name, (containers, kinds, form)| kind_problem(klass, name, containers, kinds, form, given[name]) unless given[name].nil? }
    end

    #: (untyped klass, Symbol name, untyped containers, untyped kinds, String? form, untyped value) -> String?
    def self.kind_problem(klass, name, containers, kinds, form, value)
      got = if containers.empty?
              value.inspect unless kinds.any? { |kind| value.is_a?(kind) }
            elsif containers.none? { |kind| value.is_a?(kind) || (kind == Array && given_list?(value)) }
              value.inspect
            elsif value.is_a?(Array) && kinds&.size == 1 && value.all?(kinds.first)
              # The rows of a sheet can be many, and are all of one class.
              nil
            elsif kinds && (value.is_a?(Hash) || given_list?(value))
              other = (value.is_a?(Hash) ? value.values : value.to_a).reject { |item| kinds.any? { |kind| item.is_a?(kind) } }
              "#{other.first.inspect} in it" unless other.empty?
            end
      return unless got
      return "#{attribute_place(klass, name)} takes #{form}, got #{got}" if form

      takes = containers.empty? ? kind_names(kinds, article: true) : kind_names(containers, article: true)
      takes += " of #{kind_names(kinds)}" if kinds && containers.any?
      "#{attribute_place(klass, name)} takes #{takes}, got #{got}"
    end

    #: (Array[untyped] kinds, ?article: bool) -> String
    def self.kind_names(kinds, article: false)
      names = (kinds - [NilClass]).map do |kind|
        next { TrueClass => "true", FalseClass => "false" }.fetch(kind) if [TrueClass, FalseClass].include?(kind)

        name = kind.name.delete_prefix("Xlsxrb::")
        if article
          "#{name.match?(/\A[AEI]/) ? "an" : "a"} #{name}"
        else
          name
        end
      end
      names.join(" or ")
    end

    # Whether +value+ is a list besides an Array, such as a Set.
    #: (untyped value) -> bool
    def self.given_list?(value)
      value.respond_to?(:to_ary) || (value.is_a?(Enumerable) && !value.is_a?(Hash) && !value.is_a?(Struct))
    end

    # Whether an attribute of the types +type+ takes +value+.
    #: (untyped type, untyped value) -> bool
    def self.given_value?(type, value)
      category, kinds = type
      if category && text?(value)
        return false unless Elements::Enums.from_xml(category, value).equal?(value)

        return value.is_a?(String) || Elements::Enums.form(category, value).nil?
      end
      Elements::AttributeTypes.match?(kinds, value) || (value.is_a?(Elements::RichText) && kinds.include?(:text)) || (value.is_a?(Symbol) && kinds.include?(:string))
    end

    # Whether +object+ holds a number of another class, such as a Rational, as the Float that is written for it.
    #: (untyped value, untyped object, Symbol name) -> bool
    def self.float_for?(value, object, name)
      value.is_a?(Numeric) && !value.is_a?(Float) && !value.is_a?(Integer) && held_attribute(object, name).is_a?(Float)
    end

    # Returns the message about a value that {rejected_values} finds.
    #: (untyped klass, untyped name, untyped type, untyped value) -> String
    def self.given_problem(klass, name, type, value)
      category, kinds = type
      word = category && Elements::Enums.from_xml(category, value)
      form = if category.nil? then Elements::AttributeTypes.describe(kinds)
             elsif !word.equal?(value) then word.inspect
             else ["one of #{Elements::Enums.listed(Elements::Enums.symbols_for(category))}", *kinds.map { |kind| Elements::AttributeTypes.describe(kind) }].join(" or ")
             end
      "#{klass.name.delete_prefix("Xlsxrb::")} #{name}: takes #{form}, got #{value.inspect}"
    end

    # Returns what +object+ holds under a keyword of its constructor, or nil.
    #: (untyped object, Symbol name) -> untyped
    def self.held_attribute(object, name)
      name = :selections if name == :selection
      ivar = object.class.const_get(:VALUE_IVARS)[name] if object.class.const_defined?(:VALUE_IVARS)
      return object.instance_variable_get(ivar) if ivar

      object.public_send(name) if object.respond_to?(name)
    end

    # Returns what {rejected_values} finds in the parts that a keyword gives as Hashes.
    #: (untyped object, Symbol name, untyped value) -> Array[untyped]
    def self.rejected_parts(object, name, value)
      given_parts(object, name, value).flat_map do |part, attributes|
        next rejected_values(part, part_attributes(part, attributes)) if part.is_a?(Elements::ValueObject)

        object.is_a?(Elements::DrawingColor) ? rejected_transform(attributes) : Elements::EMPTY_ARRAY
      end
    end

    # Returns the parts of +object+ that a keyword gives as Hashes, each with its Hash. The parts that
    # +object+ holds are in the order in which they are given.
    #: (untyped object, Symbol name, untyped value) -> Array[untyped]
    def self.given_parts(object, name, value)
      held = held_attribute(object, name)
      # A Hash gives one part by its attributes, or several by the index, the cell, or the name of each.
      several = value.is_a?(Hash) && (held.is_a?(Hash) || (held.is_a?(Array) && !value.keys.all?(Symbol)))
      given = several ? value.values : [value].flatten(1)
      parts = held.is_a?(Hash) ? held.values : [held].flatten(1)
      return Elements::EMPTY_ARRAY unless given.size == parts.size

      parts.zip(given).select { |_part, attributes| attributes.is_a?(Hash) }
    end

    # Returns the attributes that the Hash given for +part+ gives. Some parts take the names as Strings too, and
    # a filter can be given by its type, as filter_column takes it.
    #: (untyped part, Hash[untyped, untyped] given) -> Hash[Symbol, untyped]
    def self.part_attributes(part, given)
      given = given.transform_keys { |key| key.is_a?(String) ? key.to_sym : key } if given.keys.any?(String)
      case part
      when Elements::FilterColumn then given[:type] ? Elements::FilterColumn.spec_keywords(given) : given
      when Elements::DynamicFilter then given.transform_keys { |key| key == :dynamic_type ? :type : key }
      else given
      end
    end

    #: (Hash[untyped, untyped] given) -> Array[untyped]
    def self.rejected_transform(given)
      types = GIVEN_TRANSFORM.reject { |name, type| given[name].nil? || given_value?(type, given[name]) }
      types.map { |name, type| [Elements::DrawingColor, "transforms #{name}", type, given[name]] }
    end
    private_class_method :later_problem, :later_value_problem, :later_symbol_problem, :attribute_place, :kind_problems, :kind_problem, :kind_names, :given_list?, :given_value?, :float_for?, :given_problem, :held_attribute, :rejected_parts, :given_parts, :part_attributes, :rejected_transform
  end
end
