# frozen_string_literal: true

require "date"
require "stringio"
require "xlsxrb"
require_relative "kitchen_sink_workbook"

module Xlsxrb
  module TestSupport
    # Generates pairwise (2-wise) covering arrays over composable OOXML workbook features,
    # builds both streaming and in-memory workbooks, verifies multi-stage round-trip symmetry,
    # and shrinks any failing feature combination via delta debugging.
    module CombinatorialMatrix
      FEATURE_DSL_COVERAGE = {
        date1904: %i[workbook_properties],
        encryption: [],
        styles_and_number_formats: %i[style cell_style column],
        formulas: [],
        rich_text_and_unicode: [],
        merged_cells: %i[merge],
        hyperlinks: %i[hyperlink],
        comments: %i[comment],
        threaded_comments: %i[threaded_comment],
        data_validations: %i[data_validation],
        conditional_formats: %i[conditional_format],
        tables: %i[table],
        auto_filter_and_sort: %i[auto_filter filter_column sort_state],
        charts_and_shapes: %i[chart shape],
        images: %i[image],
        pivot_tables: %i[pivot_table],
        multi_sheet_and_defined_names: %i[sheet defined_name workbook_view active_sheet first_sheet tab_ratio show_sheet_tabs= state tab_color],
        outline_and_breaks: %i[group_rows group_columns outline_properties row_break column_break],
        page_and_print_setup: %i[page_setup page_margins header_footer header_footer_image print_options print_area print_titles fit_to_page=],
        views_and_protection: %i[sheet_view sheet_format sheet_properties sheet_protection protected_range freeze_pane selection code_name sheet_calculation_properties phonetic_properties background_image],
        sparklines_and_metadata: %i[sparkline_group ignored_error cell_watch],
        workbook_metadata: %i[core_properties app_properties custom_property calculation_properties default_font workbook_protection]
      }.transform_values(&:freeze).freeze

      # DSL methods intentionally outside feature fragments (core structural scaffolding,
      # duplicate setters/`=` aliases, getters/predicates, single-slot pane variant `split_pane`,
      # or names that 0.4.0 removes).
      NON_FEATURE_DSL_METHODS = %i[
        [] << row sheet name close snapshot name_pivot_fields row_values skip_rows split_pane
        active_sheet= app_properties= auto_filter= background_image= calculation_properties= code_name=
        core_properties= first_sheet= fit_to_page? freeze_pane= header_footer=
        outline_properties= page_margins= page_setup= phonetic_properties=
        print_area= print_options= print_titles= selection= sheet_calculation_properties=
        sheet_format= sheet_properties= sheet_protection= sheet_view= sort_state=
        split_pane= state= tab_color= tab_ratio= workbook_properties= workbook_protection= workbook_view=
        columns custom_properties defined_names ignored_errors sheet_names show_sheet_tabs? styles
        merged_cells hyperlinks hyperlinks_by_ref tables data_validations conditional_formats comments threaded_comments sparkline_groups
        pivot_tables row_breaks column_breaks protected_ranges cell_watches filter_columns selections
        calc_properties calc_properties= sheet_calc_properties sheet_calc_properties=
      ].freeze

      FEATURE_NAMES = FEATURE_DSL_COVERAGE.keys.freeze

      module_function

      def covered_dsl_methods
        FEATURE_DSL_COVERAGE.values.flatten.uniq
      end

      def covering_array(feature_names = FEATURE_NAMES)
        n = feature_names.size
        return [feature_names] if n.zero?

        uncovered = {}
        (0...n).each do |i|
          ((i + 1)...n).each do |j|
            [false, true].each do |vi|
              [false, true].each do |vj|
                uncovered[[i, j, vi, vj]] = true
              end
            end
          end
        end

        cases = []
        step = 0
        while uncovered.any? && step < 64
          seed_row = Array.new(n) { |idx| (step >> (idx % 4)).allbits?(1) }
          improved = true
          while improved
            improved = false
            (0...n).each do |idx|
              flipped = seed_row.dup
              flipped[idx] = !flipped[idx]
              if score_row(flipped, uncovered) > score_row(seed_row, uncovered)
                seed_row = flipped
                improved = true
              end
            end
          end

          mark_covered!(seed_row, uncovered)
          selected = feature_names.each_index.filter_map { |idx| feature_names[idx] if seed_row[idx] }
          cases << selected
          step += 1
        end

        cases << feature_names.dup unless cases.include?(feature_names)
        cases.uniq
      end

      def minimize_failing_features(feature_names)
        current = feature_names.dup
        return current unless yield(current)

        chunk_size = [current.size / 2, 1].max
        while chunk_size >= 1 && current.size > 1
          removed = false
          idx = 0
          while idx < current.size
            candidate = current[0...idx] + current[(idx + chunk_size)..].to_a
            if !candidate.empty? && yield(candidate)
              current = candidate
              removed = true
              break
            end
            idx += chunk_size
          end
          chunk_size = removed ? [current.size / 2, 1].max : chunk_size / 2
        end
        current
      end

      def build_workbook_bytes(features, mode: :stream)
        feature_set = features.to_h { |f| [f, true] }
        password = feature_set[:encryption] ? "combo-pass" : nil
        author_proc = build_author_proc(feature_set)

        io = StringIO.new
        case mode
        when :stream
          Xlsxrb.write(io, password: password, &author_proc)
        when :build
          wb = Xlsxrb.build(&author_proc)
          Xlsxrb.write(io, wb, password: password)
        else
          raise ArgumentError, "unknown mode: #{mode.inspect}"
        end

        { bytes: io.string.b, password: password }
      end

      def semantic_snapshot(bytes, password: nil)
        wb = Xlsxrb.load(StringIO.new(bytes), password: password)
        {
          date1904: wb.date1904?,
          title: wb.core_properties&.title,
          company: wb.app_properties&.company,
          custom_properties: wb.custom_properties.transform_values(&:value),
          defined_names: wb.defined_names.map { |dn| [dn.name, dn.value] }.sort,
          cell_styles: wb.styles.cell_styles.map(&:name).sort,
          sheets: wb.sheets.map do |ws|
            {
              name: ws.name,
              state: ws.state,
              tab_color: ws.tab_color,
              cells: extract_cells_snapshot(ws),
              merged_cells: ws.merged_cells.sort,
              comments: ws.comments.map { |c| [c.ref, c.text, c.author] }.sort,
              hyperlinks: ws.hyperlinks.transform_values { |h| [h.url, h.location, h.tooltip] },
              tables: ws.tables.map(&:name).sort,
              charts: ws.charts.size,
              shapes: ws.shapes.size,
              images: ws.images.size,
              pivot_tables: ws.pivot_tables.map(&:name).sort,
              data_validations: ws.data_validations.size,
              conditional_formats: ws.conditional_formats.size,
              sparkline_groups: ws.sparkline_groups.size,
              ignored_errors: ws.ignored_errors.size,
              protected_ranges: ws.protected_ranges.size,
              cell_watches: ws.cell_watches.sort,
              protected: ws.sheet_protection&.sheet? || false,
              orientation: ws.page_setup&.orientation,
              header_footer_images: ws.header_footer_images.map(&:position).sort,
              auto_filter: ws.auto_filter,
              sort_state: ws.sort_state&.ref,
              row_breaks: ws.row_breaks.size,
              column_breaks: ws.column_breaks.size
            }
          end
        }
      end

      def score_row(row, uncovered)
        hits = 0
        uncovered.each_key do |(i, j, vi, vj)|
          hits += 1 if row[i] == vi && row[j] == vj
        end
        hits
      end

      def mark_covered!(row, uncovered)
        uncovered.delete_if do |(i, j, vi, vj)|
          row[i] == vi && row[j] == vj
        end
      end

      def build_author_proc(feature_set)
        lambda do |workbook|
          apply_workbook_features(workbook, feature_set)
          apply_main_sheet(workbook, feature_set)
          apply_secondary_sheets(workbook, feature_set)
        end
      end

      def apply_workbook_features(workbook, feature_set)
        workbook.workbook_properties(date1904: feature_set[:date1904] || false, filter_privacy: feature_set[:workbook_metadata] || false)

        if feature_set[:workbook_metadata]
          workbook.core_properties(title: "Combo", creator: "Matrix")
          workbook.app_properties(company: "Xlsxrb")
          workbook.custom_property("MatrixEnv", "CI")
          workbook.default_font(name: "Arial", size: 11)
          workbook.workbook_protection(lock_structure: true)
          workbook.calculation_properties(full_calculation_on_load: true)
          workbook.code_name = "ThisWorkbook"
        end

        if feature_set[:styles_and_number_formats]
          workbook.style(:hdr, bold: true, fill_color: "FF1F4E78", font_color: "FFFFFFFF")
          workbook.style(:amt, number_format: "#,##0", font_color: "FF0F172A")
          workbook.cell_style("MatrixAccent", builtin_id: 16, bold: true, font_color: "FF1F4E78")
        end

        return unless feature_set[:multi_sheet_and_defined_names]

        workbook.workbook_view(active_sheet_index: 0, first_sheet_index: 0, tab_ratio: 600, show_sheet_tabs: true)
      end

      def apply_main_sheet(workbook, feature_set)
        sheet_opts = {}
        sheet_opts[:tab_color] = "FF3B82F6" if feature_set[:views_and_protection] || feature_set[:multi_sheet_and_defined_names]

        workbook.sheet("Main", **sheet_opts) do |s|
          apply_pre_row_sheet_settings(s, feature_set)

          hdr_style = feature_set[:styles_and_number_formats] ? :hdr : nil
          amt_style = feature_set[:styles_and_number_formats] ? :amt : nil
          s.row(%w[ID Region Quarter Date Amount Note ExtraKey ExtraVal], cell_styles: hdr_style)

          base_date = Date.new(2026, 1, 10)
          records = [
            [1, "East", "Q1", base_date, 1_000, "link", "K1", 10],
            [2, "West", "Q2", base_date + 1, 2_000, "note", "K2", 20],
            [3, "East", "Q2", base_date + 2, 3_000, "ok", "K3", 30],
            [4, "North", "Q1", base_date + 3, 4_000, "ok", "K4", 40]
          ]
          record_row = ->(rec) { s.row(rec, cell_styles: [nil, nil, nil, nil, amt_style, nil, nil, nil]) }
          if feature_set[:outline_and_breaks]
            s.group_rows(outline_level: 1) { records.first(2).each(&record_row) }
            records.drop(2).each(&record_row)
          else
            records.each(&record_row)
          end

          if feature_set[:formulas]
            s.row([Xlsxrb.formula("SUM(E2:E5)", cached_value: 10_000), Xlsxrb.shared_formula("E2*2", shared_index: 0, ref: "B6"), Xlsxrb.array_formula("E2:E3", ref: "C6"), Xlsxrb.cell_error("#N/A"), 0, "", "", ""])
          else
            s.row(["f1", "f2", "f3", "f4", 0, "", "", ""])
          end

          rich_val = feature_set[:rich_text_and_unicode] ? Xlsxrb.rich_text({ text: "Hi", font: { bold: true } }, { text: " 🚀" }) : "Hi"
          s.row([rich_val, "b7", "c7", "d7", "e7", "f7", "", ""])
          s.row(["a8", "b8", "c8", "d8", "e8", "f8", "", ""])

          apply_post_row_sheet_annotations(s, feature_set)
        end
      end

      def apply_pre_row_sheet_settings(sheet, feature_set)
        if feature_set[:styles_and_number_formats]
          sheet.column(0, width: 14)
          sheet.column(4, width: 14, column_style: :amt)
        end

        if feature_set[:outline_and_breaks]
          sheet.group_columns(1..2, outline_level: 1)
          sheet.outline_properties(summary_below: true)
        end

        sheet.fit_to_page = true if feature_set[:page_and_print_setup]

        return unless feature_set[:views_and_protection]

        sheet.sheet_view(show_grid_lines: true)
        sheet.sheet_format(default_row_height: 18)
        sheet.sheet_properties(fit_to_page: true, tab_color: "FF3B82F6")
        sheet.freeze_pane(row: 1, column: 1)
        sheet.selection("B2", sqref: "B2")
        sheet.code_name = "MainSheetCode"
        sheet.sheet_calculation_properties = { full_calculation_on_load: true }
        sheet.phonetic_properties = { font_id: 0 }
        sheet.background_image = { data: KitchenSinkWorkbook::MINIMAL_PNG, extension: "png" }
      end

      def apply_post_row_sheet_annotations(sheet, feature_set)
        sheet.merge("D7:E7") if feature_set[:merged_cells]
        if feature_set[:hyperlinks]
          sheet.hyperlink("F2", "https://example.com/item1", tooltip: "Spec")
          sheet.hyperlink("F3", location: "'Main'!A1", display: "Top")
        end
        sheet.comment("A2", "Comment note", author: "QA") if feature_set[:comments]
        sheet.threaded_comment("B2", "Thread note", author: "Reviewer") if feature_set[:threaded_comments]
        sheet.data_validation("C8:C8", list: %w[Open Closed]) if feature_set[:data_validations]
        sheet.conditional_format("E2:E5", type: :cell_is, operator: :greater_than, formulas: "1500", priority: 1, fill_color: "FFDBEAFE") if feature_set[:conditional_formats]
        sheet.table("A1:E5", name: "SalesTable", columns: %w[ID Region Quarter Date Amount]) if feature_set[:tables]

        if feature_set[:auto_filter_and_sort]
          sheet.auto_filter = "G1:H5"
          sheet.filter_column(0, { type: :filters, values: %w[K1 K2] })
          sheet.sort_state("G1:H5", conditions: [{ ref: "G2:G5" }])
        end

        if feature_set[:charts_and_shapes]
          sheet.chart(type: :column, title: "Sales Chart", from_column: 9, from_row: 1, to_column: 14, to_row: 10,
                      series: [{ name: "Amount", categories: "Main!$B$2:$B$5", values: "Main!$E$2:$E$5" }])
          sheet.shape(preset: :round_rect, text: "Banner", from_column: 9, from_row: 11, to_column: 12, to_row: 13)
        end

        sheet.image(KitchenSinkWorkbook::MINIMAL_PNG, extension: "png", from_column: 9, from_row: 15, to_column: 11, to_row: 17) if feature_set[:images]

        if feature_set[:outline_and_breaks]
          sheet.row_break(3)
          sheet.column_break(4)
        end

        if feature_set[:page_and_print_setup]
          sheet.page_setup(orientation: :landscape, paper_size: 9)
          sheet.page_margins(left: 0.5, right: 0.5, top: 0.6, bottom: 0.6)
          sheet.header_footer(odd_header: "&L&G&CReport", odd_footer: "&P")
          sheet.header_footer_image(KitchenSinkWorkbook::MINIMAL_PNG, position: :left_header, extension: "png")
          sheet.print_options(grid_lines: true)
          sheet.print_area = "A1:E5"
          sheet.print_titles(rows: "1:1")
        end

        if feature_set[:views_and_protection]
          sheet.sheet_protection(sheet: true)
          sheet.protected_range("Editable", "E2:E5")
        end

        return unless feature_set[:sparklines_and_metadata]

        sheet.sparkline_group(sparklines: [{ location: "G2", formula: "Main!E2:E5" }], type: :line)
        sheet.ignored_error("E2:E5", number_stored_as_text: true)
        sheet.cell_watch("E2")
      end

      def apply_secondary_sheets(workbook, feature_set)
        if feature_set[:multi_sheet_and_defined_names]
          workbook.sheet("Lookup", state: :hidden) do |s|
            s.row(%w[Code Label])
            s.row([1, "Primary"])
            s.print_titles(rows: "1:1", columns: "A:A")
          end
          workbook.defined_name("SALES_RANGE", sheet: "Main", columns: 4, rows: 1..4)
        end

        return unless feature_set[:pivot_tables]

        workbook.sheet("Pivot") do |s|
          s.row(%w[Region Total])
          s.row(["East", 4_000])
          s.row(["West", 2_000])
          s.row(["North", 4_000])
          s.pivot_table(
            "Main!A1:E5",
            field_names: %w[ID Region Quarter Date Amount],
            row_fields: ["Region"],
            data_fields: [{ field: "Amount", name: "Total", subtotal: :sum }],
            items: { 1 => %w[East North West] },
            destination: "A1",
            name: "MainPivot"
          )
        end
      end

      def extract_cells_snapshot(worksheet)
        cells = {}
        worksheet.rows.each do |row|
          row.cells.each do |cell|
            next if cell.value.nil? && cell.formula.nil? && cell.comment.nil? && cell.hyperlink.nil?

            val = case cell.value
                  when Elements::RichText then ["RichText", cell.value.to_s]
                  when Elements::CellError then ["CellError", cell.value.code]
                  when DateTime then ["DateTime", cell.value.iso8601]
                  when Date then ["Date", cell.value.iso8601]
                  when Float then ["Float", cell.value.round(8)]
                  else cell.value
                  end
            cells[[cell.row_index, cell.column_index]] = {
              value: val,
              formula: cell.formula&.expression,
              shared_index: cell.formula&.shared_index,
              formula_type: cell.formula&.type,
              comment: cell.comment&.text,
              hyperlink: cell.hyperlink&.url || cell.hyperlink&.location
            }
          end
        end
        cells.sort.to_h
      end
    end
  end
end
