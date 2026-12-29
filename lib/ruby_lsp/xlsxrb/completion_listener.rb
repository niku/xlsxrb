# frozen_string_literal: true

module RubyLsp
  module Xlsxrb
    # CompletionListener provides intelligent, context-aware method completions
    # for all xlsxrb public block variables (StreamWriter, WorkbookBuilder, WorksheetProxy,
    # StreamSheet, Elements::Workbook, Elements::Worksheet, Elements::Row, Elements::Cell,
    # ChartBuilder, StyleBuilder).
    #
    # Note: This is an interim enhancer for Ruby LSP until native RBS block argument
    # type propagation is fully supported upstream in Ruby LSP / language server tools.
    class CompletionListener
      STREAM_WRITER_ITEMS = [
        {
          label: "sheet",
          detail: "(name = nil, state: nil, tab_color: nil, code_name: nil, **opts) { |sheet| ... } -> WorksheetProxy",
          documentation: "Adds a new worksheet to the streaming XLSX writer, yields its `WorksheetProxy`, and returns it.\n\n```ruby\nwb.sheet(\"Sales\") do |s|\n  s.row([\"Product\", \"Price\"], cell_styles: :bold)\nend\n```"
        },
        {
          label: "style",
          detail: "(name, **opts) { |style_builder| ... } -> nil",
          documentation: "Registers a reusable named cell style (font, fill, border, alignment, number_format).\n\n```ruby\nwb.style(:bold_blue, font: { bold: true, color: \"0000FF\" })\n```"
        },
        {
          label: "cell_style",
          detail: "(name, builtin_id: nil, outline_level: nil, hidden: nil, custom_builtin: nil, **opts) { |style_builder| ... } -> void",
          documentation: "Defines a workbook-level named cell style (`<cellStyle>` / `<cellStyleXfs>`) visible in Excel's Cell Styles gallery."
        },
        {
          label: "workbook_properties",
          detail: "(**opts) -> Elements::WorkbookProperties | void",
          documentation: "Configures or queries workbook-level properties (e.g. `:update_links`).\n\n```ruby\nwb.workbook_properties(update_links: :never)\n```"
        },
        {
          label: "workbook_view",
          detail: "(**opts) -> Elements::WorkbookView | void",
          documentation: "Configures or queries workbook window and tab view settings (e.g. `:active_sheet_index`, `:first_sheet_index`, `:show_sheet_tabs`, `:tab_ratio`)."
        },
        {
          label: "calculation_properties",
          detail: "(**opts) -> Elements::CalculationProperties | void",
          documentation: "Configures or queries workbook calculation properties (e.g. `:full_calculation_on_load`)."
        },
        {
          label: "calc_properties",
          detail: "(**opts) -> Elements::CalculationProperties | void",
          documentation: "Deprecated; removed in 0.4.0. Use calculation_properties."
        },
        {
          label: "workbook_protection",
          detail: "(**opts) -> void",
          documentation: "Configures workbook protection options (e.g. `structure: true`, `windows: true`)."
        },
        {
          label: "defined_name",
          detail: "(name, value = nil, sheet: nil, range: nil, columns: nil, rows: nil, hidden: false, comment: nil) -> void",
          documentation: "Adds a workbook-level defined named range or formula expression."
        },
        {
          label: "core_properties",
          detail: "(**opts) -> Elements::CoreProperties | void",
          documentation: "Configures or queries core document metadata (e.g. `:title`, `:creator`, `:subject`, `:keywords`)."
        },
        {
          label: "app_properties",
          detail: "(**opts) -> Elements::AppProperties | void",
          documentation: "Configures or queries application document metadata (e.g. `:company`, `:manager`)."
        },
        {
          label: "custom_property",
          detail: "(name, value, type: nil, link_target: nil) -> void",
          documentation: "Adds a custom document property (type: `:string`, `:number`, `:bool`, `:date`; taken from the value when it is not given)."
        },
        {
          label: "close",
          detail: "() -> void",
          documentation: "Finalizes the streaming writer and writes the completed XLSX archive."
        }
      ].freeze

      WORKBOOK_BUILDER_ITEMS = [
        {
          label: "sheet",
          detail: "(name = nil, state: nil, tab_color: nil, code_name: nil, **opts) { |sheet_builder| ... } -> WorksheetBuilder",
          documentation: "Adds a new worksheet to the workbook builder, yields its `WorksheetBuilder`, and returns it.\n\n```ruby\nwb.sheet(\"Summary\") do |s|\n  s.row([\"Item\", \"Total\"])\nend\n```"
        },
        {
          label: "style",
          detail: "(name, **opts) { |style_builder| ... } -> nil",
          documentation: "Defines a named style in the workbook builder."
        },
        {
          label: "cell_style",
          detail: "(name, builtin_id: nil, outline_level: nil, hidden: nil, custom_builtin: nil, **opts) { |style_builder| ... } -> void",
          documentation: "Defines a workbook-level named cell style (`<cellStyle>` / `<cellStyleXfs>`) visible in Excel's Cell Styles gallery."
        },
        {
          label: "workbook_properties",
          detail: "(**opts) -> Elements::WorkbookProperties | void",
          documentation: "Configures or queries workbook properties."
        },
        {
          label: "workbook_view",
          detail: "(**opts) -> Elements::WorkbookView | void",
          documentation: "Configures or queries workbook window and tab view settings."
        },
        {
          label: "calculation_properties",
          detail: "(**opts) -> Elements::CalculationProperties | void",
          documentation: "Configures or queries workbook calculation properties."
        },
        {
          label: "calc_properties",
          detail: "(**opts) -> Elements::CalculationProperties | void",
          documentation: "Deprecated; removed in 0.4.0. Use calculation_properties."
        },
        {
          label: "workbook_protection",
          detail: "(**opts) -> void",
          documentation: "Sets workbook protection options."
        },
        {
          label: "defined_name",
          detail: "(name, value = nil, sheet: nil, range: nil, columns: nil, rows: nil, hidden: false, comment: nil) -> void",
          documentation: "Adds a defined name or formula to the workbook."
        },
        {
          label: "core_properties",
          detail: "(**opts) -> Elements::CoreProperties | void",
          documentation: "Configures or queries core document metadata."
        },
        {
          label: "app_properties",
          detail: "(**opts) -> Elements::AppProperties | void",
          documentation: "Configures or queries application document metadata."
        },
        {
          label: "custom_property",
          detail: "(name, value, type: nil, link_target: nil) -> void",
          documentation: "Adds a custom document metadata property."
        }
      ].freeze

      WORKSHEET_PROXY_ITEMS = [
        {
          label: "row",
          detail: "(values, cell_styles: nil, row_style: nil, height: nil, hidden: false, outline_level: nil) -> void",
          documentation: "Writes a single row of cells with optional style name, height, and outline level.\n\n```ruby\ns.row([\"Product\", \"Price\"], cell_styles: :bold)\ns.row([\"Laptop\", 1200])\n```"
        },
        {
          label: "column",
          detail: "(index, width: nil, hidden: false, custom_width: nil, outline_level: nil, collapsed: false, column_style: nil, best_fit: false) -> void",
          documentation: "Configures one column, a Range, or an Array of columns, each a 0-based index or a letter (width in characters, visibility, grouping, style).\n\n```ruby\ns.column(\"A\", width: 20)\n```"
        },
        {
          label: "merge",
          detail: "(range) -> void",
          documentation: "Merges a range of cells.\n\n```ruby\ns.merge(\"A1:C1\")\n```"
        },
        {
          label: "freeze_pane",
          detail: "(row: nil, column: nil, top_left_cell: nil, active_pane: nil) -> Elements::FreezePane | nil | void",
          documentation: "Freezes the given number of rows and columns at the top left.\n\n```ruby\ns.freeze_pane(row: 1) # Keep the header row in view\n```"
        },
        {
          label: "auto_filter=",
          detail: "(range) -> String?",
          documentation: "Shows the filter buttons of Excel over a cell range (e.g. `s.auto_filter = \"A1:D100\"`)."
        },
        {
          label: "hyperlink",
          detail: "(cell, url = nil, display: nil, tooltip: nil, location: nil) -> void",
          documentation: "Adds a clickable hyperlink to a cell reference.\n\n```ruby\ns.hyperlink(\"A1\", \"https://example.com\", display: \"Example\")\n```"
        },
        {
          label: "chart",
          detail: "(type = nil, **opts) { |chart| ... } -> void",
          documentation: "Adds a chart (bar, column, line, pie, scatter, area, doughnut, radar) to the worksheet."
        },
        {
          label: "table",
          detail: "(ref = nil, columns: nil, name: nil, display_name: nil, style: nil, **opts) { |table_builder| ... } -> void",
          documentation: "Adds an Excel table on the range.\n\n```ruby\ns.row([\"Product\", \"Price\"])\ns.table(\"A1:B10\", name: \"Sales\", columns: [\"Product\", \"Price\"])\n```"
        },
        {
          label: "conditional_format",
          detail: "(sqref = nil, **opts) { |rule_builder| ... } -> void",
          documentation: "Adds a conditional formatting rule (`type:` `:cell_is`, `:color_scale`, `:data_bar`, `:expression`, ...).\n\n```ruby\ns.conditional_format(\"B2:B10\", type: :cell_is, operator: :greater_than, formulas: 100, fill: { foreground_color: \"FFC7CE\" })\n```"
        },
        {
          label: "data_validation",
          detail: "(sqref = nil, **opts) { |validation_builder| ... } -> void",
          documentation: "Adds a data validation (`type:` `:list`, `:whole`, `:decimal`, `:date`, `:custom`, ...).\n\n```ruby\ns.data_validation(\"C2:C10\", list: [\"Yes\", \"No\"])\n```"
        },
        {
          label: "image",
          detail: "(file_data, extension: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, **opts) -> void",
          documentation: "Inserts an image, given as its bytes, an IO, or a Pathname."
        },
        {
          label: "header_footer_image",
          detail: "(data, position: :left_header, extension: nil, width: nil, height: nil) -> void",
          documentation: "Embeds a header/footer image (`legacyDrawingHF`) rendered where `&G` appears in `header_footer`."
        },
        {
          label: "comment",
          detail: "(cell, text, author: \"Author\", visible: false, from_column: nil, from_row: nil, to_column: nil, to_row: nil) -> void",
          documentation: "Adds a comment (note) to a cell, with an optional place for its box."
        },
        {
          label: "sparkline_group",
          detail: "(sparklines:, type: nil, **opts) -> void",
          documentation: "Adds in-cell sparklines (`type:` `:line`, `:column`, `:stacked`)."
        },
        {
          label: "pivot_table",
          detail: "(source_ref, row_fields:, data_fields:, column_fields: nil, ref: nil, name: nil, field_names: nil, items: nil, **opts) -> void",
          documentation: "Creates a native Excel Pivot Table from worksheet data."
        },
        {
          label: "shape",
          detail: "(preset: :rect, text: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, **opts) -> void",
          documentation: "Adds a drawing shape to the sheet."
        },
        {
          label: "page_setup",
          detail: "(**opts) -> Elements::PageSetup | void",
          documentation: "Configures page orientation, paper size (9 is A4), and scaling (e.g. `s.page_setup(orientation: :landscape, paper_size: 9)`)."
        },
        {
          label: "page_margins",
          detail: "(left: nil, right: nil, top: nil, bottom: nil, header: nil, footer: nil) -> void",
          documentation: "Configures print page margins in inches."
        },
        {
          label: "header_footer",
          detail: "(**opts) -> void",
          documentation: "Configures print header and footer text."
        },
        {
          label: "print_options",
          detail: "(**opts) -> void",
          documentation: "Configures print options (e.g. `s.print_options(grid_lines: true)`)."
        },
        {
          label: "sheet_protection",
          detail: "(**opts) -> void",
          documentation: "Protects worksheet with optional password hashing and capability flags."
        },
        {
          label: "sheet_view",
          detail: "(**opts) -> void",
          documentation: "Sets view settings (e.g. `s.sheet_view(show_grid_lines: false)`)."
        },
        {
          label: "sheet_properties",
          detail: "(**opts) -> void",
          documentation: "Sets sheet properties (e.g. `s.sheet_properties(tab_color: \"FF0000\")`)."
        },
        {
          label: "selection",
          detail: "(active_cell = nil, sqref: nil, pane: nil) -> void",
          documentation: "Sets the active / selected cell when opening the worksheet in Excel."
        },
        {
          label: "split_pane",
          detail: "(x_split: nil, y_split: nil, top_left_cell: nil, active_pane: nil) -> Elements::SplitPane | nil | void",
          documentation: "Splits worksheet view into independent scrollable panes."
        },
        {
          label: "filter_column",
          detail: "(col_id, filter) -> void",
          documentation: "Sets filter criteria for a column within the auto-filter range."
        },
        {
          label: "sort_state",
          detail: "(ref = nil, sort_conditions = nil, case_sensitive: false, sort_method: nil) -> Elements::SortState | nil | void",
          documentation: "Configures sort state conditions on a cell range."
        },
        {
          label: "row_break",
          detail: "(row_index) -> void",
          documentation: "Adds a horizontal page break before the given row index."
        },
        {
          label: "column_break",
          detail: "(col) -> void",
          documentation: "Adds a vertical page break before the given column."
        },
        {
          label: "print_area=",
          detail: "(range) -> String?",
          documentation: "Sets the print area for this worksheet (e.g. `s.print_area = \"A1:G50\"`)."
        },
        {
          label: "print_titles",
          detail: "(rows: nil, columns: nil) -> Elements::PrintTitles | nil | void",
          documentation: "Configures or queries repeating print titles for pagination (e.g. `s.print_titles(rows: \"1:2\")`)."
        },
        {
          label: "sheet_calculation_properties",
          detail: "(**opts) -> Elements::SheetCalculationProperties | nil | void",
          documentation: "Configures or queries worksheet calculation properties (e.g. `s.sheet_calculation_properties(full_calculation_on_load: true)`)."
        },
        {
          label: "sheet_calc_properties",
          detail: "(**opts) -> Elements::SheetCalculationProperties | nil | void",
          documentation: "Deprecated; removed in 0.4.0. Use sheet_calculation_properties."
        }
      ].freeze

      STREAM_SHEET_ITEMS = [
        {
          label: "each_row",
          detail: "() { |row| ... } -> void",
          documentation: "Yields each row in the streaming sheet as a `StreamRow`.\n\n```ruby\nsheet.each_row do |row|\n  puts row.values.inspect\nend\n```"
        },
        {
          label: "each",
          detail: "() { |row| ... } -> void",
          documentation: "Yields each row in the streaming sheet."
        },
        {
          label: "name",
          detail: "() -> String",
          documentation: "Returns the worksheet name."
        }
      ].freeze

      WORKBOOK_ELEMENT_ITEMS = [
        {
          label: "sheet",
          detail: "(index_or_name) -> Elements::Worksheet?",
          documentation: "Returns the worksheet by 0-based index or name.\n\n```ruby\nsheet = workbook.sheet(0)\n```"
        },
        {
          label: "[]",
          detail: "(index_or_name) -> Elements::Worksheet?",
          documentation: "Returns the worksheet by 0-based index or name.\n\n```ruby\nsheet = workbook[\"Sheet1\"]\n```"
        },
        {
          label: "sheet_names",
          detail: "() -> Array<String>",
          documentation: "Returns the list of all sheet names in the workbook."
        },
        {
          label: "each",
          detail: "() { |sheet| ... } -> void",
          documentation: "Yields each `Elements::Worksheet` in the workbook.\n\n```ruby\nworkbook.each do |sheet|\n  puts sheet.name\nend\n```"
        },
        {
          label: "valid?",
          detail: "() -> Boolean",
          documentation: "Returns true if all workbook elements and sheets are valid."
        },
        {
          label: "workbook_view",
          detail: "() -> Elements::WorkbookView",
          documentation: "Returns the workbook window and tab view settings (`<workbookView>`)."
        },
        {
          label: "calculation_properties",
          detail: "() -> Elements::CalculationProperties",
          documentation: "Returns the workbook calculation properties (`<calcPr>`)."
        },
        {
          label: "calc_properties",
          detail: "() -> Elements::CalculationProperties",
          documentation: "Deprecated; removed in 0.4.0. Use calculation_properties."
        },
        {
          label: "active_sheet",
          detail: "() -> Elements::Worksheet?",
          documentation: "Returns the active worksheet in the workbook, or the first worksheet if not set."
        },
        {
          label: "active_sheet_index",
          detail: "() -> Integer?",
          documentation: "Returns the 0-based active worksheet index, or nil if not set."
        },
        {
          label: "first_sheet",
          detail: "() -> Elements::Worksheet?",
          documentation: "Returns the first visible worksheet tab in the scroll area, or the first worksheet if not set."
        },
        {
          label: "first_sheet_index",
          detail: "() -> Integer?",
          documentation: "Returns the 0-based index of the first visible worksheet tab, or nil if not set."
        }
      ].freeze

      WORKSHEET_ELEMENT_ITEMS = [
        {
          label: "[]",
          detail: "(cell_ref) -> Elements::Cell?",
          documentation: "Finds and returns a cell by A1 reference.\n\n```ruby\ncell = sheet[\"B2\"]\n```"
        },
        {
          label: "each_row",
          detail: "() { |row| ... } -> void",
          documentation: "Yields each row in the worksheet as an `Elements::Row`.\n\n```ruby\nsheet.each_row do |row|\n  puts row.values.inspect\nend\n```"
        },
        {
          label: "each",
          detail: "() { |row| ... } -> void",
          documentation: "Yields each row in the worksheet as an `Elements::Row`."
        },
        {
          label: "each_cell",
          detail: "() { |cell| ... } -> void",
          documentation: "Yields every `Elements::Cell` across all rows."
        },
        {
          label: "row_at",
          detail: "(row_index) -> Elements::Row?",
          documentation: "Returns the row at the 0-based row index."
        },
        {
          label: "first_row",
          detail: "() -> Elements::Row?",
          documentation: "Returns the first row in the sheet."
        },
        {
          label: "last_row",
          detail: "() -> Elements::Row?",
          documentation: "Returns the last row in the sheet."
        },
        {
          label: "cells",
          detail: "() -> Array<Elements::Cell>",
          documentation: "Returns a flat array of all cells in the sheet."
        },
        {
          label: "name",
          detail: "() -> String",
          documentation: "Returns the worksheet name."
        },
        {
          label: "valid?",
          detail: "() -> Boolean",
          documentation: "Returns true if all cells and rows in the worksheet are valid."
        }
      ].freeze

      ROW_ELEMENT_ITEMS = [
        {
          label: "[]",
          detail: "(col_index_or_letter) -> Elements::Cell?",
          documentation: "Returns the cell at 0-based column index or column letter/Symbol.\n\n```ruby\ncell = row[0]\n```"
        },
        {
          label: "to_a",
          detail: "() -> Array<Elements::Cell>",
          documentation: "Returns an array of all `Elements::Cell` objects in this row.\n\n```ruby\ncells = row.to_a\n```"
        },
        {
          label: "values",
          detail: "() -> Array<Object?>",
          documentation: "Returns an array of cell values in this row."
        },
        {
          label: "cell_at",
          detail: "(col_index) -> Elements::Cell?",
          documentation: "Returns the cell at the 0-based column index."
        },
        {
          label: "each",
          detail: "() { |cell| ... } -> void",
          documentation: "Yields each `Elements::Cell` in this row."
        },
        {
          label: "each_cell",
          detail: "() { |cell| ... } -> void",
          documentation: "Yields each `Elements::Cell` in this row."
        },
        {
          label: "cells",
          detail: "() -> Array<Elements::Cell>",
          documentation: "Returns the list of cells in this row."
        },
        {
          label: "index",
          detail: "() -> Integer",
          documentation: "Returns the 0-based row index."
        },
        {
          label: "height",
          detail: "() -> Float?",
          documentation: "Returns custom row height in points, or nil."
        },
        {
          label: "valid?",
          detail: "() -> Boolean",
          documentation: "Returns true if all cells in this row are valid."
        }
      ].freeze

      CELL_ELEMENT_ITEMS = [
        {
          label: "value",
          detail: "() -> Object?",
          documentation: "Returns the cell's typed value (String, Integer, Float, Date, Time, nil)."
        },
        {
          label: "ref",
          detail: "() -> String",
          documentation: "Returns the cell's A1 reference (e.g. `\"B2\"`)."
        },
        {
          label: "to_s",
          detail: "() -> String",
          documentation: "Returns string representation of cell value."
        },
        {
          label: "to_i",
          detail: "() -> Integer",
          documentation: "Converts cell value to Integer."
        },
        {
          label: "to_f",
          detail: "() -> Float",
          documentation: "Converts cell value to Float."
        },
        {
          label: "to_date",
          detail: "() -> Date?",
          documentation: "Converts cell value to Date."
        },
        {
          label: "to_time",
          detail: "() -> Time?",
          documentation: "Converts cell value to Time."
        },
        {
          label: "row_index",
          detail: "() -> Integer",
          documentation: "Returns the 0-based row index."
        },
        {
          label: "column_index",
          detail: "() -> Integer",
          documentation: "Returns the 0-based column index."
        },
        {
          label: "style_index",
          detail: "() -> Integer?",
          documentation: "Returns the 0-based index into stylesheet formatting."
        },
        {
          label: "valid?",
          detail: "() -> Boolean",
          documentation: "Returns true if row_index, column_index, and value are valid."
        }
      ].freeze

      CHART_BUILDER_ITEMS = [
        {
          label: "type",
          detail: "() -> Symbol | String | nil",
          documentation: "Gets chart type (e.g. :line, :bar, :pie, :radar, :scatter)."
        },
        {
          label: "type=",
          detail: "(value) -> Symbol | String | nil",
          documentation: "Sets chart type (e.g. :line, :bar, :pie, :radar, :scatter)."
        },
        {
          label: "title",
          detail: "(**kwargs) -> String | Hash | nil",
          documentation: "Gets or configures chart title text or options."
        },
        {
          label: "title=",
          detail: "(value) -> String | Hash | nil",
          documentation: "Sets chart title text or options hash."
        },
        {
          label: "series",
          detail: "(**kwargs) { |series_builder| ... } -> Array<Hash> | nil",
          documentation: "Adds data series value range or yields a SeriesBuilder."
        },
        {
          label: "series=",
          detail: "(value) -> Array<Hash> | Hash",
          documentation: "Sets series array or configuration hash."
        },
        {
          label: "legend",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures chart legend properties."
        },
        {
          label: "legend=",
          detail: "(value) -> Object?",
          documentation: "Sets chart legend properties."
        },
        {
          label: "plot_area",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures plot area properties."
        },
        {
          label: "plot_area=",
          detail: "(value) -> Object?",
          documentation: "Sets plot area properties."
        },
        {
          label: "chart_space",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures chart space properties."
        },
        {
          label: "chart_space=",
          detail: "(value) -> Object?",
          documentation: "Sets chart space properties."
        },
        {
          label: "style",
          detail: "() -> Object?",
          documentation: "Gets built-in chart style number (1-48) or options."
        },
        {
          label: "style=",
          detail: "(value) -> Object?",
          documentation: "Sets built-in chart style number (1-48)."
        },
        {
          label: "data_labels",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures chart data labels."
        },
        {
          label: "data_labels=",
          detail: "(value) -> Object?",
          documentation: "Sets chart data labels."
        },
        {
          label: "plot_visible_only?",
          detail: "() -> bool",
          documentation: "Returns whether to plot visible cells only."
        },
        {
          label: "plot_visible_only=",
          detail: "(value) -> bool?",
          documentation: "Sets whether to plot visible cells only."
        },
        {
          label: "display_blanks_as",
          detail: "() -> String?",
          documentation: "Gets how blank cells are displayed in the chart."
        },
        {
          label: "display_blanks_as=",
          detail: "(value) -> String?",
          documentation: "Sets how blank cells are displayed in the chart."
        },
        {
          label: "view_3d",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures 3D view properties."
        },
        {
          label: "view_3d=",
          detail: "(value) -> Object?",
          documentation: "Sets 3D view properties."
        },
        {
          label: "view3d",
          detail: "(**kwargs) -> Object?",
          documentation: "Deprecated: use view_3d."
        },
        {
          label: "view3d=",
          detail: "(value) -> Object?",
          documentation: "Deprecated: use view_3d=."
        },
        {
          label: "category_axis",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures category axis properties."
        },
        {
          label: "category_axis=",
          detail: "(value) -> Object?",
          documentation: "Sets category axis properties."
        },
        {
          label: "value_axis",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures value axis properties."
        },
        {
          label: "value_axis=",
          detail: "(value) -> Object?",
          documentation: "Sets value axis properties."
        },
        {
          label: "secondary_value_axis",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures secondary value axis properties."
        },
        {
          label: "secondary_value_axis=",
          detail: "(value) -> Object?",
          documentation: "Sets secondary value axis properties."
        },
        {
          label: "show_legend_key?",
          detail: "() -> bool",
          documentation: "Deprecated: read show_legend_key of data_labels."
        },
        {
          label: "show_legend_key=",
          detail: "(value) -> bool?",
          documentation: "Deprecated: use data_labels(show_legend_key: value)."
        },
        {
          label: "data_table",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures the chart data table (`<c:dTable>`)."
        },
        {
          label: "data_table=",
          detail: "(value) -> Object?",
          documentation: "Sets the chart data table (`true` or options Hash)."
        },
        {
          label: "series_axis",
          detail: "(**kwargs) -> Object?",
          documentation: "Gets or configures 3D series axis (`<c:serAx>`) properties."
        },
        {
          label: "series_axis=",
          detail: "(value) -> Object?",
          documentation: "Sets 3D series axis (`<c:serAx>`) properties."
        },
        {
          label: "gap_width",
          detail: "() -> Integer?",
          documentation: "Gets the gap width percentage (`<c:gapWidth>`)."
        },
        {
          label: "gap_width=",
          detail: "(value) -> Integer?",
          documentation: "Sets the gap width percentage (`<c:gapWidth>`)."
        },
        {
          label: "hole_size",
          detail: "() -> Integer?",
          documentation: "Gets the doughnut hole size percentage (`<c:holeSize>`)."
        },
        {
          label: "hole_size=",
          detail: "(value) -> Integer?",
          documentation: "Sets the doughnut hole size percentage (`<c:holeSize>`, 10..90)."
        },
        {
          label: "first_slice_angle",
          detail: "() -> Integer?",
          documentation: "Gets the first pie/doughnut slice angle in degrees (`<c:firstSliceAng>`)."
        },
        {
          label: "first_slice_angle=",
          detail: "(value) -> Integer?",
          documentation: "Sets the first pie/doughnut slice angle in degrees (`<c:firstSliceAng>`, 0..360)."
        }
      ].freeze

      STYLE_BUILDER_ITEMS = [
        {
          label: "bold=",
          detail: "(bool) -> bool",
          documentation: "Sets whether font is bold."
        },
        {
          label: "bold?",
          detail: "() -> Boolean",
          documentation: "Returns whether font is bold."
        },
        {
          label: "italic=",
          detail: "(bool) -> bool",
          documentation: "Sets whether font is italic."
        },
        {
          label: "italic?",
          detail: "() -> Boolean",
          documentation: "Returns whether font is italic."
        },
        {
          label: "outline=",
          detail: "(bool) -> bool",
          documentation: "Sets font outline decoration."
        },
        {
          label: "outline?",
          detail: "() -> Boolean",
          documentation: "Returns whether font outline is enabled."
        },
        {
          label: "shadow=",
          detail: "(bool) -> bool",
          documentation: "Sets font shadow decoration."
        },
        {
          label: "shadow?",
          detail: "() -> Boolean",
          documentation: "Returns whether font shadow is enabled."
        },
        {
          label: "condense=",
          detail: "(bool) -> bool",
          documentation: "Sets font condense decoration."
        },
        {
          label: "condense?",
          detail: "() -> Boolean",
          documentation: "Returns whether font condense is enabled."
        },
        {
          label: "extend=",
          detail: "(bool) -> bool",
          documentation: "Sets font extend decoration."
        },
        {
          label: "extend?",
          detail: "() -> Boolean",
          documentation: "Returns whether font extend is enabled."
        },
        {
          label: "font_size=",
          detail: "(Numeric) -> Numeric",
          documentation: "Sets font size in points."
        },
        {
          label: "font_size",
          detail: "() -> Numeric?",
          documentation: "Returns font size in points."
        },
        {
          label: "font_name=",
          detail: "(String) -> String",
          documentation: "Sets font family name."
        },
        {
          label: "font_name",
          detail: "() -> String?",
          documentation: "Returns font family name."
        },
        {
          label: "font_color=",
          detail: "(color) -> Object",
          documentation: "Sets font text color."
        },
        {
          label: "font_color",
          detail: "() -> String?",
          documentation: "Returns font text color."
        },
        {
          label: "underline=",
          detail: "(val) -> Object",
          documentation: "Sets font underline style."
        },
        {
          label: "underline",
          detail: "() -> Object?",
          documentation: "Returns font underline style."
        },
        {
          label: "underline?",
          detail: "() -> Boolean",
          documentation: "Returns whether font underline is enabled."
        },
        {
          label: "strike=",
          detail: "(bool) -> bool",
          documentation: "Sets whether font has strikethrough."
        },
        {
          label: "strike?",
          detail: "() -> Boolean",
          documentation: "Returns whether font has strikethrough."
        },
        {
          label: "font_vertical_align=",
          detail: "(val) -> Symbol | nil",
          documentation: "Sets font vertical alignment (:superscript, :subscript, :baseline, or nil)."
        },
        {
          label: "font_vertical_align",
          detail: "() -> Symbol?",
          documentation: "Returns font vertical alignment."
        },
        {
          label: "superscript=",
          detail: "(bool) -> Object",
          documentation: "Sets font superscript."
        },
        {
          label: "superscript?",
          detail: "() -> Boolean",
          documentation: "Returns whether font superscript is enabled."
        },
        {
          label: "subscript=",
          detail: "(bool) -> Object",
          documentation: "Sets font subscript."
        },
        {
          label: "subscript?",
          detail: "() -> Boolean",
          documentation: "Returns whether font subscript is enabled."
        },
        {
          label: "fill_color=",
          detail: "(color) -> Object",
          documentation: "Sets solid background fill color."
        },
        {
          label: "fill_color",
          detail: "() -> String?",
          documentation: "Returns background fill color."
        },
        {
          label: "fill_pattern",
          detail: "(?pattern, ?foreground_color: nil, ?background_color: nil) -> Object?",
          documentation: "Gets or sets background fill pattern and colors."
        },
        {
          label: "fill_gradient",
          detail: "(?type: nil, ?degree: nil, ?stops: []) -> Elements::Fill | void",
          documentation: "Sets a gradient fill, or returns the fill when it is a gradient."
        },
        {
          label: "align_horizontal=",
          detail: "(val) -> Object",
          documentation: "Sets horizontal text alignment."
        },
        {
          label: "align_horizontal",
          detail: "() -> Object?",
          documentation: "Returns horizontal text alignment."
        },
        {
          label: "align_vertical=",
          detail: "(val) -> Object",
          documentation: "Sets vertical text alignment."
        },
        {
          label: "align_vertical",
          detail: "() -> Object?",
          documentation: "Returns vertical text alignment."
        },
        {
          label: "wrap_text=",
          detail: "(bool) -> bool",
          documentation: "Sets text wrapping."
        },
        {
          label: "wrap_text?",
          detail: "() -> Boolean",
          documentation: "Returns whether text wrapping is enabled."
        },
        {
          label: "shrink_to_fit=",
          detail: "(bool) -> bool",
          documentation: "Sets shrink to fit."
        },
        {
          label: "shrink_to_fit?",
          detail: "() -> Boolean",
          documentation: "Returns whether shrink to fit is enabled."
        },
        {
          label: "text_rotation=",
          detail: "(Numeric) -> Numeric",
          documentation: "Sets text rotation in degrees."
        },
        {
          label: "text_rotation",
          detail: "() -> Numeric?",
          documentation: "Returns text rotation in degrees."
        },
        {
          label: "indent=",
          detail: "(Numeric) -> Numeric",
          documentation: "Sets text indentation level."
        },
        {
          label: "indent",
          detail: "() -> Integer?",
          documentation: "Returns text indentation level."
        },
        {
          label: "locked=",
          detail: "(bool) -> bool",
          documentation: "Sets whether cell is locked."
        },
        {
          label: "locked?",
          detail: "() -> Boolean",
          documentation: "Returns whether cell is locked."
        },
        {
          label: "hidden=",
          detail: "(bool) -> bool",
          documentation: "Sets whether cell formula is hidden."
        },
        {
          label: "hidden?",
          detail: "() -> Boolean",
          documentation: "Returns whether cell formula is hidden."
        },
        {
          label: "number_format=",
          detail: "(code_or_id) -> Object",
          documentation: "Sets custom number format code or built-in ID."
        },
        {
          label: "number_format",
          detail: "() -> Object?",
          documentation: "Returns custom number format code or built-in ID."
        },
        {
          label: "border_all=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets all outer borders (left, right, top, bottom)."
        },
        {
          label: "border_top=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets top border style/color or clears with nil."
        },
        {
          label: "border_top",
          detail: "() -> Elements::BorderSide?",
          documentation: "Returns the top border, or nil when it is not set."
        },
        {
          label: "border_bottom=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets bottom border style/color or clears with nil."
        },
        {
          label: "border_bottom",
          detail: "() -> Elements::BorderSide?",
          documentation: "Returns the bottom border, or nil when it is not set."
        },
        {
          label: "border_left=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets left border style/color or clears with nil."
        },
        {
          label: "border_left",
          detail: "() -> Elements::BorderSide?",
          documentation: "Returns the left border, or nil when it is not set."
        },
        {
          label: "border_right=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets right border style/color or clears with nil."
        },
        {
          label: "border_right",
          detail: "() -> Elements::BorderSide?",
          documentation: "Returns the right border, or nil when it is not set."
        },
        {
          label: "border_diagonal=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets diagonal border style/color/direction or clears with nil."
        },
        {
          label: "border_diagonal",
          detail: "() -> Elements::BorderSide?",
          documentation: "Returns the diagonal border line, or nil when it is not set."
        },
        {
          label: "border_start=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets logical start border style/color or clears with nil."
        },
        {
          label: "border_start",
          detail: "() -> Elements::BorderSide?",
          documentation: "Returns the logical start border, or nil when it is not set."
        },
        {
          label: "border_end=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets logical end border style/color or clears with nil."
        },
        {
          label: "border_end",
          detail: "() -> Elements::BorderSide?",
          documentation: "Returns the logical end border, or nil when it is not set."
        },
        {
          label: "border_vertical=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets inner vertical border style/color or clears with nil."
        },
        {
          label: "border_vertical",
          detail: "() -> Elements::BorderSide?",
          documentation: "Returns the inner vertical border, or nil when it is not set."
        },
        {
          label: "border_horizontal=",
          detail: "(String | Symbol | Integer | Hash | nil) -> Object?",
          documentation: "Sets inner horizontal border style/color or clears with nil."
        },
        {
          label: "border_horizontal",
          detail: "() -> Elements::BorderSide?",
          documentation: "Returns the inner horizontal border, or nil when it is not set."
        },
        {
          label: "border_outline?",
          detail: "() -> bool",
          documentation: "Returns whether border outline attribute is enabled."
        },
        {
          label: "border_outline=",
          detail: "(bool) -> bool",
          documentation: "Sets whether border outline attribute is enabled."
        },
        {
          label: "font",
          detail: "(**opts) -> Elements::Font | void",
          documentation: "Configures font typography, size, weight, and color, or returns the font as an Elements::Font."
        },
        {
          label: "fill",
          detail: "(**opts) -> Elements::Fill | void",
          documentation: "Configures background fill pattern and foreground color, or returns the fill as an Elements::Fill."
        },
        {
          label: "border",
          detail: "(**opts) -> Elements::Border | void",
          documentation: "Configures cell border lines and colors, or returns the border as an Elements::Border."
        },
        {
          label: "alignment",
          detail: "(**opts) -> Elements::Alignment | void",
          documentation: "Configures cell text alignment and text wrap, or returns the alignment as an Elements::Alignment."
        },
        {
          label: "protection",
          detail: "(**opts) -> Elements::CellProtection | void",
          documentation: "Configures cell protection (locked, hidden), or returns the protection as an Elements::CellProtection."
        }
      ].freeze

      TABLE_BUILDER_ITEMS = [
        { label: "ref", detail: "() -> String?", documentation: "Returns the table cell range reference." },
        { label: "ref=", detail: "(String val) -> String", documentation: "Sets the table cell range reference." },
        { label: "columns", detail: "() -> Array<Elements::TableColumn>", documentation: "Returns column definitions for the table." },
        { label: "columns=", detail: "(cols) -> Array", documentation: "Sets the column definitions for the table." },
        { label: "column", detail: "(col, **opts) -> void", documentation: "Appends a single column name or definition." },
        { label: "calculated_column", detail: "(name, formula, **opts) -> void", documentation: "Appends a calculated column with formula and options." },
        { label: "name", detail: "() -> String?", documentation: "Returns the internal table name." },
        { label: "name=", detail: "(String val) -> String", documentation: "Sets the internal table name." },
        { label: "display_name", detail: "() -> String?", documentation: "Returns the display name used in formulas." },
        { label: "display_name=", detail: "(String val) -> String", documentation: "Sets the display name used in formulas." },
        { label: "style_info", detail: "() -> (String | Hash | Elements::TableStyleInfo)?", documentation: "Returns the style of the table as it was given." },
        { label: "style_info=", detail: "(String | Hash | Elements::TableStyleInfo val) -> untyped", documentation: "Sets the style of the table: a table style name, or a Hash of the name and the stripe and column flags." },
        { label: "style", detail: "() -> String?", documentation: "Deprecated; removed in 0.4.0. Use style_info." },
        { label: "style=", detail: "(String val) -> String", documentation: "Deprecated; removed in 0.4.0. Use style_info=." },
        { label: "show_row_stripes?", detail: "() -> bool", documentation: "Deprecated; removed in 0.4.0. Use style_info." },
        { label: "show_row_stripes=", detail: "(bool val) -> bool", documentation: "Deprecated; removed in 0.4.0. Use style_info= with a Hash." },
        { label: "show_column_stripes?", detail: "() -> bool", documentation: "Deprecated; removed in 0.4.0. Use style_info." },
        { label: "show_column_stripes=", detail: "(bool val) -> bool", documentation: "Deprecated; removed in 0.4.0. Use style_info= with a Hash." },
        { label: "show_first_column?", detail: "() -> bool", documentation: "Deprecated; removed in 0.4.0. Use style_info." },
        { label: "show_first_column=", detail: "(bool val) -> bool", documentation: "Deprecated; removed in 0.4.0. Use style_info= with a Hash." },
        { label: "show_last_column?", detail: "() -> bool", documentation: "Deprecated; removed in 0.4.0. Use style_info." },
        { label: "show_last_column=", detail: "(bool val) -> bool", documentation: "Deprecated; removed in 0.4.0. Use style_info= with a Hash." },
        { label: "totals_row_count", detail: "() -> Integer?", documentation: "Returns the number of totals rows." },
        { label: "totals_row_count=", detail: "(Integer val) -> Integer", documentation: "Sets the number of totals rows." },
        { label: "header_row_count", detail: "() -> Integer?", documentation: "Returns the number of header rows." },
        { label: "header_row_count=", detail: "(Integer? count) -> Integer?", documentation: "Sets the number of header rows (e.g. 0 for headerless)." },
        { label: "header_row_shown?", detail: "() -> bool", documentation: "Returns whether the table header row is shown." },
        { label: "header_row_shown=", detail: "(bool val) -> bool", documentation: "Shows or hides the table header row." },
        { label: "totals_row_shown?", detail: "() -> bool", documentation: "Returns whether the table's totals row is shown." },
        { label: "totals_row_shown=", detail: "(bool? val) -> bool?", documentation: "Sets whether the table's totals row is shown." },
        { label: "auto_filter?", detail: "() -> bool", documentation: "Returns whether AutoFilter dropdowns are enabled." },
        { label: "auto_filter=", detail: "(bool val) -> bool", documentation: "Enables or disables AutoFilter dropdowns." }
      ].freeze

      DATA_VALIDATION_BUILDER_ITEMS = [
        { label: "sqref", detail: "() -> String?", documentation: "Returns the target cell or range reference." },
        { label: "sqref=", detail: "(String val) -> String", documentation: "Sets the target cell or range reference." },
        { label: "columns", detail: "() -> Object?", documentation: "Returns the target column selector." },
        { label: "columns=", detail: "(val) -> Object?", documentation: "Sets the target column selector." },
        { label: "rows", detail: "() -> Object?", documentation: "Returns the target row selector." },
        { label: "rows=", detail: "(val) -> Object?", documentation: "Sets the target row selector." },
        { label: "except_rows", detail: "() -> Object?", documentation: "Returns excluded row indices." },
        { label: "except_rows=", detail: "(val) -> Object?", documentation: "Sets excluded row indices." },
        { label: "list", detail: "() -> Array?", documentation: "Returns list validation choices." },
        { label: "list=", detail: "(Array val) -> Array", documentation: "Sets list validation choices." },
        { label: "type", detail: "() -> Symbol | String | nil", documentation: "Returns the validation type (:list, :whole, :decimal, etc.)." },
        { label: "type=", detail: "(val) -> Symbol | String | nil", documentation: "Sets the validation type." },
        { label: "operator", detail: "() -> Symbol | String | nil", documentation: "Returns the comparison operator." },
        { label: "operator=", detail: "(val) -> Symbol | String | nil", documentation: "Sets the comparison operator." },
        { label: "formula1", detail: "() -> String | Numeric | nil", documentation: "Returns the primary formula or lower bound." },
        { label: "formula1=", detail: "(val) -> String | Numeric | nil", documentation: "Sets the primary formula or lower bound." },
        { label: "formula2", detail: "() -> String | Numeric | nil", documentation: "Returns the secondary formula or upper bound." },
        { label: "formula2=", detail: "(val) -> String | Numeric | nil", documentation: "Sets the secondary formula or upper bound." },
        { label: "allow_blank?", detail: "() -> bool", documentation: "Returns whether empty cells are permitted." },
        { label: "allow_blank=", detail: "(bool val) -> bool", documentation: "Sets whether empty cells are permitted." },
        { label: "hide_drop_down?", detail: "() -> bool", documentation: "Returns whether in-cell list dropdown arrows are suppressed (OOXML showDropDown=\"1\")." },
        { label: "hide_drop_down=", detail: "(bool val) -> bool", documentation: "Sets whether in-cell list dropdown arrows are suppressed (OOXML showDropDown=\"1\")." },
        { label: "ime_mode", detail: "() -> String | Symbol | nil", documentation: "Returns the IME input mode." },
        { label: "ime_mode=", detail: "(val) -> String | Symbol | nil", documentation: "Sets the IME input mode." },
        { label: "show_input_message?", detail: "() -> bool", documentation: "Returns whether the input prompt tooltip is shown." },
        { label: "show_input_message=", detail: "(bool val) -> bool", documentation: "Sets whether the input prompt tooltip is shown." },
        { label: "show_error_message?", detail: "() -> bool", documentation: "Returns whether the error alert dialog is shown." },
        { label: "show_error_message=", detail: "(bool val) -> bool", documentation: "Sets whether the error alert dialog is shown." },
        { label: "error_title", detail: "() -> String?", documentation: "Returns the error alert dialog title." },
        { label: "error_title=", detail: "(String val) -> String", documentation: "Sets the error alert dialog title." },
        { label: "error", detail: "() -> String?", documentation: "Returns the error alert dialog message body." },
        { label: "error=", detail: "(String val) -> String", documentation: "Sets the error alert dialog message body." },
        { label: "prompt_title", detail: "() -> String?", documentation: "Returns the input prompt tooltip title." },
        { label: "prompt_title=", detail: "(String val) -> String", documentation: "Sets the input prompt tooltip title." },
        { label: "prompt", detail: "() -> String?", documentation: "Returns the input prompt tooltip body text." },
        { label: "prompt=", detail: "(String val) -> String", documentation: "Sets the input prompt tooltip body text." },
        { label: "error_style", detail: "() -> Symbol | String | nil", documentation: "Returns the error alert icon style." },
        { label: "error_style=", detail: "(val) -> Symbol | String | nil", documentation: "Sets the error alert icon style." }
      ].freeze

      CONDITIONAL_FORMAT_BUILDER_ITEMS = [
        { label: "sqref", detail: "() -> String?", documentation: "Returns the target cell or range reference." },
        { label: "sqref=", detail: "(String val) -> String", documentation: "Sets the target cell or range reference." },
        { label: "columns", detail: "() -> Object?", documentation: "Returns the target column selector." },
        { label: "columns=", detail: "(val) -> Object?", documentation: "Sets the target column selector." },
        { label: "rows", detail: "() -> Object?", documentation: "Returns the target row selector." },
        { label: "rows=", detail: "(val) -> Object?", documentation: "Sets the target row selector." },
        { label: "except_rows", detail: "() -> Object?", documentation: "Returns excluded row indices." },
        { label: "except_rows=", detail: "(val) -> Object?", documentation: "Sets excluded row indices." },
        { label: "type", detail: "() -> Symbol | String | nil", documentation: "Returns the conditional formatting rule type." },
        { label: "type=", detail: "(val) -> Symbol | String | nil", documentation: "Sets the conditional formatting rule type." },
        { label: "operator", detail: "() -> Symbol | String | nil", documentation: "Returns the comparison operator." },
        { label: "operator=", detail: "(val) -> Symbol | String | nil", documentation: "Sets the comparison operator." },
        { label: "formulas", detail: "() -> Object?", documentation: "Returns the formulas or operands of the rule as they were given." },
        { label: "formulas=", detail: "(val) -> Object?", documentation: "Sets the formulas or operands of the rule: one, or a list of them." },
        { label: "formula", detail: "() -> Object?", documentation: "Deprecated; removed in 0.4.0. Use formulas." },
        { label: "formula=", detail: "(val) -> Object?", documentation: "Deprecated; removed in 0.4.0. Use formulas=." },
        { label: "font", detail: "() -> Hash?", documentation: "Returns the font styling options Hash." },
        { label: "font=", detail: "(val) -> Hash?", documentation: "Sets the font styling options Hash." },
        { label: "fill", detail: "() -> Hash?", documentation: "Returns the fill styling options Hash." },
        { label: "fill=", detail: "(val) -> Hash?", documentation: "Sets the fill styling options Hash." },
        { label: "fill_color", detail: "() -> String | Symbol | nil", documentation: "Returns the background fill color." },
        { label: "fill_color=", detail: "(val) -> String | Symbol | nil", documentation: "Sets the background fill color." },
        { label: "font_color", detail: "() -> String | Symbol | nil", documentation: "Returns the font color." },
        { label: "font_color=", detail: "(val) -> String | Symbol | nil", documentation: "Sets the font color." },
        { label: "bold?", detail: "() -> bool", documentation: "Returns whether matching cells use bold text." },
        { label: "bold=", detail: "(bool val) -> bool", documentation: "Sets whether matching cells use bold text." },
        { label: "italic?", detail: "() -> bool", documentation: "Returns whether matching cells use italic text." },
        { label: "italic=", detail: "(bool val) -> bool", documentation: "Sets whether matching cells use italic text." },
        { label: "underline", detail: "() -> Object?", documentation: "Returns the underline style." },
        { label: "underline=", detail: "(val) -> Object?", documentation: "Sets the underline style." },
        { label: "font_name", detail: "() -> String?", documentation: "Returns the font family name." },
        { label: "font_name=", detail: "(String val) -> String", documentation: "Sets the font family name." },
        { label: "font_size", detail: "() -> Numeric?", documentation: "Returns the font size in points." },
        { label: "font_size=", detail: "(Numeric? val) -> Numeric?", documentation: "Sets the font size in points." },
        { label: "stop_if_true?", detail: "() -> bool", documentation: "Returns whether evaluation stops after this rule matches." },
        { label: "stop_if_true=", detail: "(bool val) -> bool", documentation: "Sets whether evaluation stops after this rule matches." },
        { label: "pivot?", detail: "() -> bool", documentation: "Returns whether this rule applies to a PivotTable." },
        { label: "pivot=", detail: "(bool val) -> bool", documentation: "Sets whether this rule applies to a PivotTable." },
        { label: "priority", detail: "() -> Integer?", documentation: "Returns the evaluation priority." },
        { label: "priority=", detail: "(Integer val) -> Integer", documentation: "Sets the evaluation priority." },
        { label: "above_average?", detail: "() -> bool", documentation: "Returns whether :above_average matches above the average." },
        { label: "above_average=", detail: "(bool val) -> bool", documentation: "Sets whether :above_average matches above the average." },
        { label: "equal_average?", detail: "() -> bool", documentation: "Returns whether :above_average includes equal to average." },
        { label: "equal_average=", detail: "(bool val) -> bool", documentation: "Sets whether :above_average includes equal to average." },
        { label: "standard_deviation", detail: "() -> Integer?", documentation: "Returns standard deviations from the mean." },
        { label: "standard_deviation=", detail: "(Integer val) -> Integer", documentation: "Sets standard deviations from the mean." },
        { label: "std_dev", detail: "() -> Integer?", documentation: "Deprecated; removed in 0.4.0. Use standard_deviation." },
        { label: "std_dev=", detail: "(Integer val) -> Integer", documentation: "Deprecated; removed in 0.4.0. Use standard_deviation=." },
        { label: "rank", detail: "() -> Integer?", documentation: "Returns the N value for :top10 rules." },
        { label: "rank=", detail: "(Integer val) -> Integer", documentation: "Sets the N value for :top10 rules." },
        { label: "percent?", detail: "() -> bool", documentation: "Returns whether :top10 rank is a percentage." },
        { label: "percent=", detail: "(bool val) -> bool", documentation: "Sets whether :top10 rank is a percentage." },
        { label: "bottom?", detail: "() -> bool", documentation: "Returns whether :top10 selects bottom values." },
        { label: "bottom=", detail: "(bool val) -> bool", documentation: "Sets whether :top10 selects bottom values." },
        { label: "text", detail: "() -> String?", documentation: "Returns the target text pattern." },
        { label: "text=", detail: "(String val) -> String", documentation: "Sets the target text pattern." },
        { label: "time_period", detail: "() -> Symbol | String | nil", documentation: "Returns the time period constant." },
        { label: "time_period=", detail: "(val) -> Symbol | String | nil", documentation: "Sets the time period constant." },
        { label: "color_scale", detail: "() -> Hash?", documentation: "Returns the color scale configuration Hash." },
        { label: "color_scale=", detail: "(val) -> Hash?", documentation: "Sets the color scale configuration Hash." },
        { label: "colors", detail: "() -> Array?", documentation: "Deprecated; removed in 0.4.0. Use color_scale." },
        { label: "colors=", detail: "(val) -> Array?", documentation: "Deprecated; removed in 0.4.0. Use color_scale= with colors:." },
        { label: "data_bar", detail: "() -> Hash?", documentation: "Returns the data bar configuration Hash." },
        { label: "data_bar=", detail: "(val) -> Hash?", documentation: "Sets the data bar configuration Hash." },
        { label: "color", detail: "() -> String | Hash | nil", documentation: "Deprecated; removed in 0.4.0. Use data_bar." },
        { label: "color=", detail: "(val) -> String | Hash | nil", documentation: "Deprecated; removed in 0.4.0. Use data_bar= with color:." },
        { label: "icon_set", detail: "() -> Hash?", documentation: "Returns the icon set configuration Hash." },
        { label: "icon_set=", detail: "(val) -> Hash?", documentation: "Sets the icon set configuration Hash." },
        { label: "icon_style", detail: "() -> String | Symbol | nil", documentation: "Deprecated; removed in 0.4.0. Use icon_set." },
        { label: "icon_style=", detail: "(val) -> String | Symbol | nil", documentation: "Deprecated; removed in 0.4.0. Use icon_set= with icon_style:." },
        { label: "dxf", detail: "() -> Hash?", documentation: "Returns the differential formatting options Hash." },
        { label: "dxf=", detail: "(val) -> Hash?", documentation: "Sets the differential formatting options Hash." },
        { label: "differential_format_id", detail: "() -> Integer?", documentation: "Returns the differential format ID (dxfId)." },
        { label: "differential_format_id=", detail: "(Integer val) -> Integer", documentation: "Sets the differential format ID (dxfId)." },
        { label: "dxf_id", detail: "() -> Integer?", documentation: "Deprecated; removed in 0.4.0. Use differential_format_id." },
        { label: "dxf_id=", detail: "(Integer val) -> Integer", documentation: "Deprecated; removed in 0.4.0. Use differential_format_id=." }
      ].freeze

      CLASS_NAMES = {
        stream_writer: "Xlsxrb::StreamWriter",
        workbook_builder: "Xlsxrb::WorkbookBuilder",
        worksheet_proxy: "Xlsxrb::StreamWriter::WorksheetProxy",
        stream_sheet: "Xlsxrb::StreamSheet",
        workbook: "Xlsxrb::Elements::Workbook",
        worksheet: "Xlsxrb::Elements::Worksheet",
        row: "Xlsxrb::Elements::Row",
        cell: "Xlsxrb::Elements::Cell",
        chart_builder: "Xlsxrb::ChartBuilder",
        style_builder: "Xlsxrb::StyleBuilder",
        table_builder: "Xlsxrb::TableBuilder",
        data_validation_builder: "Xlsxrb::DataValidationBuilder",
        conditional_format_builder: "Xlsxrb::ConditionalFormatBuilder"
      }.freeze

      ITEMS_BY_TYPE = {
        stream_writer: STREAM_WRITER_ITEMS,
        workbook_builder: WORKBOOK_BUILDER_ITEMS,
        worksheet_proxy: WORKSHEET_PROXY_ITEMS,
        stream_sheet: STREAM_SHEET_ITEMS,
        workbook: WORKBOOK_ELEMENT_ITEMS,
        worksheet: WORKSHEET_ELEMENT_ITEMS,
        row: ROW_ELEMENT_ITEMS,
        cell: CELL_ELEMENT_ITEMS,
        chart_builder: CHART_BUILDER_ITEMS,
        style_builder: STYLE_BUILDER_ITEMS,
        table_builder: TABLE_BUILDER_ITEMS,
        data_validation_builder: DATA_VALIDATION_BUILDER_ITEMS,
        conditional_format_builder: CONDITIONAL_FORMAT_BUILDER_ITEMS
      }.freeze

      def initialize(response_builder, node_context, dispatcher, global_state)
        @response_builder = response_builder
        @node_context = node_context
        @global_state = global_state

        dispatcher.register(self, :on_call_node_enter)
      end

      def on_call_node_enter(node)
        receiver = node.receiver
        receiver_name = receiver.name if receiver.is_a?(Prism::LocalVariableReadNode) || (receiver.is_a?(Prism::CallNode) && receiver.receiver.nil?)
        return unless receiver_name

        target_type = infer_target_type(receiver_name)
        return unless target_type

        items = ITEMS_BY_TYPE[target_type]
        return unless items

        detail_prefix = "(#{CLASS_NAMES[target_type]}) "
        items.each_with_index do |item, index|
          sort_key = "#{index.to_s.rjust(3, "0")}_#{item[:label]}"
          @response_builder << ::RubyLsp::Interface::CompletionItem.new(
            label: item[:label],
            kind: ::RubyLsp::Constant::CompletionItemKind::METHOD,
            detail: "#{detail_prefix}#{item[:detail]}",
            sort_text: sort_key,
            documentation: {
              kind: ::RubyLsp::Constant::MarkupKind::MARKDOWN,
              value: item[:documentation]
            }
          )
        end
      end

      private

      def infer_target_type(receiver_name)
        parent = @node_context&.parent

        # 1. AST Context Analysis: Inspect enclosing block caller
        if parent.is_a?(Prism::CallNode)
          method_name = parent.name
          caller_receiver = parent.receiver

          if caller_receiver_is_xlsxrb?(caller_receiver)
            case method_name
            when :write then return :stream_writer
            when :read then return :stream_sheet
            when :build then return :workbook_builder
            when :load then return :workbook
            end
          end

          case method_name
          when :sheet then return :worksheet_proxy
          when :chart then return :chart_builder
          when :style then return :style_builder
          when :table then return :table_builder
          when :data_validation then return :data_validation_builder
          when :conditional_format then return :conditional_format_builder
          when :each_row then return :row
          when :each_cell then return :cell
          when :each
            return infer_each_block_target(caller_receiver)
          end
        end

        # 2. Variable Name Heuristics (fallback if parent node wasn't direct)
        infer_from_variable_name(receiver_name)
      end

      def infer_each_block_target(caller_receiver)
        if receiver_matches?(caller_receiver, %i[workbook wb])
          :worksheet
        elsif receiver_matches?(caller_receiver, %i[row r stream_row])
          :cell
        else
          :row
        end
      end

      def infer_from_variable_name(name)
        case name
        when :wb, :workbook
          :workbook_builder
        when :s, :sheet, :ws, :worksheet
          :worksheet_proxy
        when :stream_sheet, :ss
          :stream_sheet
        when :stream_writer, :sw
          :stream_writer
        when :r, :row
          :row
        when :c, :cell
          :cell
        when :chart, :chart_builder, :cb
          :chart_builder
        when :style, :style_builder, :sb
          :style_builder
        end
      end

      def caller_receiver_is_xlsxrb?(receiver)
        return false unless receiver

        if receiver.is_a?(Prism::ConstantReadNode) || receiver.is_a?(Prism::ConstantPathNode)
          receiver.slice == "Xlsxrb"
        else
          false
        end
      end

      def receiver_matches?(receiver, names)
        return false unless receiver

        rec_name = receiver.name if receiver.is_a?(Prism::LocalVariableReadNode) || (receiver.is_a?(Prism::CallNode) && receiver.receiver.nil?)
        names.include?(rec_name)
      end
    end
  end
end
