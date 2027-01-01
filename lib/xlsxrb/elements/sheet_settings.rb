# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Worksheet freeze pane settings (<pane>).
    # @api public
    #
    # +top_left_cell+ is the first visible cell of the bottom-right pane (the topLeftCell
    # attribute). When nil, the writer uses the cell just past the frozen rows and columns.
    class FreezePane
      include MetadataRecord

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { col: :column }.freeze
      private_constant :KEY_ALIASES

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

      # Returns the pane that a file has, as a pane or as its attributes. It can freeze nothing, which a caller cannot give.
      #
      # @api private
      #: (untyped pane) -> Elements::FreezePane?
      def self._from_file(pane)
        return pane if pane.nil? || (pane.is_a?(FreezePane) && pane._from_file?)

        pane = new(**pane.to_h).dup
        pane.instance_variable_set(:@from_file, true)
        pane.freeze
      end

      # @api private
      #: () -> bool
      def _from_file? = @from_file ? true : false
    end

    # Worksheet split pane settings (<pane>).
    # @api public
    #
    # +top_left_cell+ is the first visible cell of the bottom-right pane (the topLeftCell attribute).
    class SplitPane
      include MetadataRecord

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { row: :y_split, column: :x_split, col: :x_split }.freeze
      private_constant :KEY_ALIASES

      value_attributes :x_split, :y_split, :top_left_cell, :active_pane, :state

      # Distance of the split from the left edge in points.
      attr_reader :x_split #: Float?
      # Distance of the split from the top edge in points.
      attr_reader :y_split #: Float?
      # Top-left visible cell of the bottom-right pane.
      attr_reader :top_left_cell #: String?
      # Active pane name (:bottom_right, :top_right, :bottom_left, :top_left).
      attr_reader :active_pane #: (Symbol | String)?
      # Pane state symbol (:split, :frozen, :frozen_split) or unknown string.
      attr_reader :state #: (String | Symbol)?

      #: (?x_split: (Integer | Float)?, ?y_split: (Integer | Float)?, ?top_left_cell: String?, ?active_pane: (Symbol | String)?, ?state: (String | Symbol)?) -> void
      def initialize(x_split: nil, y_split: nil, top_left_cell: nil, active_pane: nil, state: nil)
        @x_split = MetadataRecord.float(x_split)
        @y_split = MetadataRecord.float(y_split)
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

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { password: :legacy_password_hash }.freeze
      private_constant :KEY_ALIASES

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

      REMOVED_KEYWORDS = {
        page_setup_properties: "use :fit_to_page and :auto_page_breaks",
        outline_properties: "use :apply_styles, :summary_below, :summary_right, and :show_outline_symbols"
      }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :tab_color, :filter_mode, :enable_format_conditions_calculation,
        :code_name, :fit_to_page, :auto_page_breaks, :sync_horizontal, :sync_vertical, :sync_ref,
        :transition_evaluation, :transition_entry, :published,
        :apply_styles, :summary_below, :summary_right, :show_outline_symbols
      )

      ATTRIBUTE_TYPES = {
        filter_mode: :boolean, enable_format_conditions_calculation: :boolean, code_name: :string,
        fit_to_page: :boolean, auto_page_breaks: :boolean, sync_horizontal: :boolean, sync_vertical: :boolean,
        sync_ref: :string, transition_evaluation: :boolean, transition_entry: :boolean, published: :boolean,
        apply_styles: :boolean, summary_below: :boolean, summary_right: :boolean, show_outline_symbols: :boolean
      }.freeze # :nodoc:
      private_constant :ATTRIBUTE_TYPES

      # Worksheet tab color.
      attr_reader :tab_color #: Elements::Color?
      # Worksheet VBA or application code name.
      attr_reader :code_name #: String?
      # Anchor cell reference for horizontal/vertical scroll synchronization.
      attr_reader :sync_ref #: String?

      #: (?tab_color: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?filter_mode: bool?, ?enable_format_conditions_calculation: bool?, ?code_name: String?, ?fit_to_page: bool?, ?auto_page_breaks: bool?, ?sync_horizontal: bool?, ?sync_vertical: bool?, ?sync_ref: String?, ?transition_evaluation: bool?, ?transition_entry: bool?, ?published: bool?, ?apply_styles: bool?, ?summary_below: bool?, ?summary_right: bool?, ?show_outline_symbols: bool?) -> void
      def initialize(tab_color: nil, filter_mode: nil, enable_format_conditions_calculation: nil, code_name: nil, fit_to_page: nil, auto_page_breaks: nil, sync_horizontal: nil, sync_vertical: nil, sync_ref: nil, transition_evaluation: nil, transition_entry: nil, published: nil, apply_styles: nil, summary_below: nil, summary_right: nil, show_outline_symbols: nil)
        @tab_color = Color.normalize(tab_color)
        @filter_mode = filter_mode
        @enable_format_conditions_calculation = enable_format_conditions_calculation
        @code_name = code_name
        @fit_to_page = fit_to_page
        @auto_page_breaks = auto_page_breaks
        @sync_horizontal = sync_horizontal
        @sync_vertical = sync_vertical
        @sync_ref = sync_ref
        @transition_evaluation = transition_evaluation
        @transition_entry = transition_entry
        @published = published
        @apply_styles = apply_styles
        @summary_below = summary_below
        @summary_right = summary_right
        @show_outline_symbols = show_outline_symbols
        freeze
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

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { default_col_width: :default_column_width, base_col_width: :base_column_width, outline_level_col: :outline_level_column }.freeze
      private_constant :KEY_ALIASES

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
      private_constant :ATTRIBUTE_TYPES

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
      private_constant :KEY_ALIASES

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
      private_constant :ATTRIBUTE_TYPES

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

    # Lets the format of the image of a sheet that is no drawing follow a new file name, as {Image#with} does.
    #
    # @api private
    module ImageFormat
      # Returns a copy with the given attributes replaced. The extension follows the one of a new +filename:+, and the
      # content type follows the extension. An extension and a content type that are the ones of the image are kept.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [self]
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (**untyped changes) -> self
      def with(**changes)
        named = File.extname(changes[:filename].to_s).delete_prefix(".")
        extension = changes[:extension] || (named unless named.empty?)
        written = extension ? Image.content_type_of("image.#{extension}") : content_type
        asked = changes[:content_type]
        raise ArgumentError, "The content_type given to #{self.class.name.delete_prefix("Xlsxrb::")}#with is not written; the extension of filename: gives it, #{written.inspect}" if ![nil, content_type, written].include?(asked) && !Deprecation.called_from_library?
        # What the image holds already is no change, as with the Hash of another attribute.
        return super if extension.nil? || (extension == self.extension && asked == content_type)

        super(**changes, extension: extension, content_type: (written if asked || content_type))
      end
    end

    # Worksheet background image (<picture>).
    # @api public
    class BackgroundImage
      include MetadataRecord

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { ext: :extension, file_data: :data }.freeze
      private_constant :KEY_ALIASES

      include ImageFormat

      REMOVED_KEYWORDS = { path: "use :filename" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes :filename, :extension, :data, :content_type

      # Name of the image file, without its directory in the archive (e.g. "sheet1_bg.png").
      attr_reader :filename #: String?
      # Image file extension without leading dot.
      attr_reader :extension #: String?
      # Raw binary image bytes.
      attr_reader :data #: String?
      # MIME content type.
      attr_reader :content_type #: String?

      # @param filename [String, nil] Name of the image file. The directory of a path is dropped.
      #: (?filename: String?, ?extension: String?, ?data: String?, ?content_type: String?) -> void
      def initialize(filename: nil, extension: nil, data: nil, content_type: nil)
        @filename = (File.basename(filename).freeze if filename)
        @extension = extension
        @data = data
        @content_type = content_type
        freeze
      end
    end

    # Protected range configuration (<protectedRange>).
    # @api public
    class ProtectedRange
      include MetadataRecord

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { password: :legacy_password_hash }.freeze
      private_constant :KEY_ALIASES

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

      REMOVED_KEYWORDS = { eval_error: "use :evaluation_error" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :sqref, :evaluation_error, :two_digit_text_year, :number_stored_as_text,
        :formula, :formula_range, :unlocked_formula, :empty_cell_reference,
        :list_data_validation, :calculated_column
      )

      # Cell or range sequence reference where error checks are suppressed.
      attr_reader :sqref #: String?

      #: (?sqref: String?, ?evaluation_error: bool?, ?two_digit_text_year: bool?, ?number_stored_as_text: bool?, ?formula: bool?, ?formula_range: bool?, ?unlocked_formula: bool?, ?empty_cell_reference: bool?, ?list_data_validation: bool?, ?calculated_column: bool?) -> void
      def initialize(sqref: nil, evaluation_error: nil, two_digit_text_year: nil, number_stored_as_text: nil, formula: nil, formula_range: nil, unlocked_formula: nil, empty_cell_reference: nil, list_data_validation: nil, calculated_column: nil)
        @sqref = sqref
        @evaluation_error = evaluation_error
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
        @evaluation_error ? true : false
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
  end
end
