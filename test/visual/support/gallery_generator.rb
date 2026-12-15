# frozen_string_literal: true

require "cgi"
require "fileutils"
require "json"
require "open3"

module Xlsxrb
  module Visual
    class GalleryGenerator
      EXPLANATIONS = {
        "basic_data" => "Demonstrates simple tabular data writing with basic Ruby types (Strings, Numbers, Dates, Booleans).",
        "styles_fonts_fills" => "Demonstrates cell formatting, including custom font sizing, bold/italic text, custom text colors, and background fill colors.",
        "borders" => "Demonstrates border styles (thin, medium, thick, hair, dashed, medium dashed, dotted, double, dash-dot, medium dash-dot, dash-dot-dot, slanted, and diagonal cross borders) applied to cell ranges.",
        "fonts" => "Demonstrates cell fonts properties (Arial, Georgia, Courier New, Times New Roman, Tahoma, sizes 10pt/16pt/24pt, red/green/blue colors, bold/italic/underline/double underline/strike-through styles, superscript/subscript).",
        "merge_freeze" => "Demonstrates merging a cell range into a single cell, and freezing the top rows of a sheet.",
        "conditional_formatting" => "Demonstrates adding conditional formatting rules that style cells automatically based on value ranges.",
        "japanese_text" => "Demonstrates writing multi-byte Japanese text and setting appropriate Japanese font names (e.g., Noto Sans CJK JP).",
        "chart_bar" => "Demonstrates embedding a standard 2D Bar Chart referencing worksheet cell ranges.",
        "cell_numbers" => "Demonstrates custom formatting for integers, floating point numbers, currencies, and percentages.",
        "cell_dates" => "Demonstrates dates serialized natively and formatted with standard or custom format strings.",
        "cell_times" => "Demonstrates timestamp values serialized natively and formatted showing hours, minutes, and seconds.",
        "cell_booleans" => "Demonstrates boolean values serialized and rendered.",
        "cell_rich_text" => "Demonstrates Rich Text cells with multiple font weights, styles, and colors in a single cell.",
        "cell_formulas" => "Demonstrates standard spreadsheet calculations and formulas (SUM, AVERAGE).",
        "fill_solid_colors" => "Demonstrates solid cell background fill colors.",
        "fill_patterns" => "Demonstrates standard pattern fills (darkGray, darkGrid) in cell backgrounds.",
        "fill_gradients" => "Demonstrates linear gradients inside cell backgrounds.",
        "align_horizontal" => "Demonstrates horizontal text alignment (left, center, right).",
        "align_vertical" => "Demonstrates vertical text alignment (top, center, bottom).",
        "align_text_rotation" => "Demonstrates text rotated by specific angles (45, 90 degrees).",
        "align_text_wrap" => "Demonstrates auto-wrapping multi-line text inside narrow cells.",
        "align_indent" => "Demonstrates text indentation inside cells.",
        "col_widths" => "Demonstrates setting custom column widths.",
        "row_heights" => "Demonstrates setting custom row heights.",
        "row_grouping" => "Demonstrates outline grouping for rows.",
        "col_grouping" => "Demonstrates outline grouping for columns.",
        "chart_line" => "Demonstrates embedding a standard 2D Line Chart.",
        "chart_area" => "Demonstrates embedding a standard 2D Area Chart.",
        "chart_pie" => "Demonstrates embedding a standard 2D Pie Chart.",
        "chart_doughnut" => "Demonstrates embedding a standard 2D Doughnut Chart.",
        "chart_scatter" => "Demonstrates embedding a standard 2D Scatter Plot.",
        "chart_radar" => "Demonstrates embedding a standard 2D Radar Chart.",
        "sparkline_line" => "Demonstrates embedded line sparklines in cell ranges.",
        "sparkline_column" => "Demonstrates embedded column sparklines in cell ranges.",
        "cf_color_scale" => "Demonstrates color scale/heatmap conditional formatting.",
        "cf_data_bar" => "Demonstrates data bar visual conditional formatting indicators.",
        "cf_icon_set" => "Demonstrates icon set indicators (red/yellow/green arrows).",
        "interactive_autofilter" => "Demonstrates enabling auto-filter sorting headers on tables. Download the sheet to interactively filter and sort columns.",
        "interactive_validation_list" => "Demonstrates dropdown list data validations. Open the sheet in Excel and select cell A1/A2 to see the dropdown list in action.",
        "interactive_validation_range" => "Demonstrates range constraints for whole number validations. Open the sheet in Excel and try entering a value outside 10-100 to trigger the warning.",
        "interactive_comments" => "Demonstrates cell pop-up comments. Open the sheet in Excel and hover your mouse over the cell with the red triangle to view the comment.",
        "embedded_images" => "Demonstrates embedding raster PNG images in cell ranges.",
        "cell_num_scientific" => "Demonstrates scientific number formats (0.00E+00).",
        "cell_num_fractions" => "Demonstrates fraction number formats (# ?/?).",
        "cell_num_percent_decimals" => "Demonstrates percentages with two decimal places (0.00%).",
        "cell_num_custom_colors" => "Demonstrates custom colored formats for positive and negative numbers.",
        "align_horizontal_fill" => "Demonstrates horizontal fill alignment (repeats value to fill cell width).",
        "align_horizontal_justify" => "Demonstrates horizontal justify text alignment.",
        "col_width_tall" => "Demonstrates setting very wide column widths.",
        "row_height_tall" => "Demonstrates setting very tall row heights.",
        "sheet_tab_colors" => "Demonstrates customizing tab colors of individual worksheets.",
        "workbook_three_sheets" => "Demonstrates creating workbooks with multiple worksheets.",
        "chart_bar_stacked" => "Demonstrates embedding a stacked 2D Bar Chart.",
        "chart_bar_percent_stacked" => "Demonstrates embedding a 100% stacked 2D Bar Chart.",
        "chart_line_stacked" => "Demonstrates embedding a stacked 2D Line Chart.",
        "chart_area_stacked" => "Demonstrates embedding a stacked 2D Area Chart.",
        "cf_cell_greater_than" => "Demonstrates conditional formatting highlighting cells greater than a threshold.",
        "cf_cell_less_than" => "Demonstrates conditional formatting highlighting cells less than a threshold.",
        "cf_cell_equal_to" => "Demonstrates conditional formatting highlighting cells equal to a target value.",
        "cf_cell_between" => "Demonstrates conditional formatting highlighting cells within a range.",
        "cf_contains_text" => "Demonstrates conditional formatting highlighting cells containing specific text.",
        "cf_begins_with" => "Demonstrates conditional formatting highlighting cells starting with specific text.",
        "cf_ends_with" => "Demonstrates conditional formatting highlighting cells ending with specific text.",
        "cf_cell_greater_equal" => "Demonstrates conditional formatting highlighting cells greater than or equal to a threshold.",
        "cf_expression_formula" => "Demonstrates conditional formatting using a custom formula expression.",
        "page_orientation_landscape" => "Demonstrates landscape page setup for printing.",
        "page_paper_size_a3" => "Demonstrates setting paper size to A3 (paper size 8).",
        "page_margins_wide" => "Demonstrates setting wide page margins.",
        "page_margins_narrow" => "Demonstrates setting narrow page margins.",
        "page_header_footer" => "Demonstrates setting odd page headers and footers.",
        "page_grid_lines_print" => "Demonstrates enabling printing of grid lines.",
        "page_headings_print" => "Demonstrates enabling printing of row and column headings.",
        "view_show_grid_lines" => "Demonstrates disabling visible grid lines in spreadsheet view.",
        "view_zoom_scale" => "Demonstrates setting custom zoom scale in sheet view (e.g. 150%).",
        "interactive_validation_date" => "Demonstrates interactive date range constraints validation rules.",
        "interactive_validation_text_length" => "Demonstrates interactive text length validation rules.",
        "interactive_validation_custom" => "Demonstrates interactive custom formula validation rules.",
        "interactive_validation_time" => "Demonstrates interactive time validation rules.",
        "cell_num_currency_jpy" => "Demonstrates Yen Currency format code formatting.",
        "hyperlinks" => "Demonstrates cell hyperlinks to external web URLs with custom tooltips, and internal workbook links jumping to specific sheets.",
        "column_styles" => "Demonstrates setting default cell styles and number formats at the column level so data rows automatically inherit them without per-cell style mapping.",
        "page_repeat_rows" => "Demonstrates repeating table header rows at the top of every printed page for multipage print layouts.",
        "sheet_protection" => "Demonstrates locking and password-protecting worksheets against modifications while configuring user interaction permissions.",
        "drawing_shapes" => "Demonstrates embedding vector shapes (rectangles, rounded rectangles, block arrows) with labels in worksheet drawings.",
        "pivot_table" => "Demonstrates embedding native Excel Pivot Tables summarizing regional data across quarters with sum aggregation.",
        "table_styles" => "Demonstrates creating native Excel formatted tables (ListObjects) with named table styles, headers, and column definitions.",
        "sheet_properties" => "Demonstrates advanced worksheet and workbook properties, including tab colors, active tab, fit to page, code names, calculation options, error check suppression, phonetic properties, and background images.",
        "chart_data_table" => "Demonstrates embedding a chart data table (<c:dTable>) beneath a clustered column chart along with custom bar gap width using ChartBuilder.",
        "chart_doughnut_options" => "Demonstrates configuring doughnut chart hole size (70%) and first slice starting angle (90 degrees) via ChartBuilder.",
        "table_header_and_totals" => "Demonstrates TableBuilder configuration for visible totals rows with SUBTOTAL formulas and headerless tables with header_row_count = 0.",
        "styles_named_cell_styles" => "Demonstrates workbook-level named cell styles (<cellStyles> / <cellStyleXfs>) defined with WorkbookBuilder#cell_style and StreamWriter#cell_style.",
        "styles_font_decorations" => "Demonstrates extended font decorations (outline, shadow, condense, extend) configured on StyleBuilder.",
        "interactive_comment_anchor" => "Demonstrates placing an always-visible cell comment box at explicit VML anchor coordinates ([left_col, dx1, top_row, dy1, right_col, dx2, bottom_row, dy2]).",
        "report_invoice" => "Demonstrates a compound Japanese business invoice combining merged title banners, borders, fills, JPY number formats, formulas, column widths, row heights, and portrait A4 page setup.",
        "report_sales_dashboard" => "Demonstrates a compound quarterly regional sales dashboard combining native Excel tables, formulas, currency/percentage formats, conditional formatting color scales, freeze panes, and an embedded bar chart.",
        "report_multipage_ja" => "Demonstrates a multi-page Japanese report with wrapped multi-line text, thin borders, custom row heights, repeating header rows, print area, and page headers/footers."
      }.freeze

      CATEGORIES = {
        "Fundamentals & Data Types" => %w[
          basic_data cell_numbers cell_dates cell_times cell_booleans cell_rich_text cell_formulas japanese_text
        ],
        "Styles & Formatting" => %w[
          styles_fonts_fills styles_named_cell_styles styles_font_decorations column_styles fonts borders fill_solid_colors fill_patterns fill_gradients sheet_tab_colors
        ],
        "Alignment & Layout" => %w[
          align_horizontal align_horizontal_fill align_horizontal_justify align_vertical align_text_wrap align_text_rotation align_indent col_widths col_width_tall row_heights row_height_tall merge_freeze col_grouping row_grouping
        ],
        "Number Formats & Currencies" => %w[
          cell_num_currency_jpy cell_num_percent_decimals cell_num_scientific cell_num_fractions cell_num_custom_colors
        ],
        "Conditional Formatting" => %w[
          conditional_formatting cf_color_scale cf_data_bar cf_icon_set cf_cell_greater_than cf_cell_less_than cf_cell_equal_to cf_cell_between cf_cell_greater_equal cf_contains_text cf_begins_with cf_ends_with cf_expression_formula
        ],
        "Charts & Sparklines" => %w[
          chart_bar chart_bar_stacked chart_bar_percent_stacked chart_data_table chart_line chart_line_stacked chart_area chart_area_stacked chart_pie chart_doughnut chart_doughnut_options chart_scatter chart_radar sparkline_line sparkline_column
        ],
        "Tables, Shapes & Pivot" => %w[
          table_styles table_header_and_totals pivot_table drawing_shapes embedded_images
        ],
        "Page Setup & Printing" => %w[
          page_orientation_landscape page_paper_size_a3 page_margins_narrow page_margins_wide page_header_footer page_grid_lines_print page_headings_print page_repeat_rows
        ],
        "Interactive & Sheet Features" => %w[
          hyperlinks sheet_protection sheet_properties interactive_autofilter interactive_comments interactive_comment_anchor interactive_validation_list interactive_validation_range interactive_validation_date interactive_validation_time interactive_validation_text_length interactive_validation_custom view_show_grid_lines view_zoom_scale workbook_three_sheets
        ],
        "Compound Business Reports" => %w[
          report_invoice report_sales_dashboard report_multipage_ja
        ]
      }.freeze

      FULL_PAGE_EXAMPLES = %w[
        page_orientation_landscape
        page_paper_size_a3
        page_margins_narrow
        page_margins_wide
        page_header_footer
        page_repeat_rows
        report_invoice
        report_multipage_ja
      ].freeze

      READ_PRESETS = [
        {
          id: "read_streaming",
          title: "Streaming Read (Xlsxrb.read)",
          category: "Read, Load & Streaming",
          mode: "read",
          description: "Streams rows with O(1) memory from uploaded.xlsx or an in-memory sample workbook.",
          code: <<~'RUBY'.chomp
            require "xlsxrb"
            require "stringio"
            require "date"

            source = if File.exist?("uploaded.xlsx")
                       puts "Reading uploaded.xlsx..."
                       "uploaded.xlsx"
                     else
                       puts "No uploaded file detected; generating sample workbook in memory..."
                       wb = Xlsxrb.build do |b|
                         b.sheet("Sales") do |s|
                           s.row(%w[Date Region Revenue Active])
                           s.row([Date.new(2026, 1, 15), "East", 120_000, true])
                           s.row([Date.new(2026, 2, 20), "West", 98_500, false])
                           s.row([Date.new(2026, 3, 10), "North", 142_000, true])
                         end
                       end
                       StringIO.new(Xlsxrb.write(wb))
                     end

            Xlsxrb.read(source) do |sheet|
              puts "=== Sheet: #{sheet.name} ==="
              sheet.each_row do |row|
                puts "Row #{row.index + 1}: #{row.values(type_cast: true).inspect}"
              end
            end
          RUBY
        },
        {
          id: "load_inspect",
          title: "In-Memory Load & Inspect (Xlsxrb.load)",
          category: "Read, Load & Streaming",
          mode: "read",
          description: "Loads uploaded.xlsx or a sample workbook into Elements::Workbook for random access and metadata inspection.",
          code: <<~'RUBY'.chomp
            require "xlsxrb"
            require "stringio"

            source = if File.exist?("uploaded.xlsx")
                       puts "Loading uploaded.xlsx..."
                       "uploaded.xlsx"
                     else
                       puts "No uploaded file detected; generating sample workbook in memory..."
                       built = Xlsxrb.build do |b|
                         b.sheet("Summary") do |s|
                           s.column(0, width: 20)
                           s.column(1, width: 14)
                           s.merge("A1:B1")
                           s.row(["Quarterly Report", nil])
                           s.row(["Revenue", 250_000])
                           s.row(["Tax (10%)", Xlsxrb.formula("B2*0.1", cached_value: 25_000)])
                           s.hyperlink("A4", "https://github.com/niku/xlsxrb", display: "Project Home")
                         end
                       end
                       StringIO.new(Xlsxrb.write(built))
                     end

            wb = Xlsxrb.load(source)
            puts "Sheets (#{wb.sheets.size}): #{wb.sheets.map(&:name).join(', ')}"
            wb.sheets.each do |sheet|
              puts "\n[#{sheet.name}] rows=#{sheet.rows.size} cols=#{sheet.columns.map { |c| [c.index, c.width] }.inspect}"
              puts "  Merged: #{sheet.merged_cells.inspect}" unless sheet.merged_cells.empty?
              formulas = sheet.rows.flat_map(&:cells).select(&:formula?).map { |c| "#{c.ref}=#{c.formula}" }
              puts "  Formulas: #{formulas.join(', ')}" unless formulas.empty?
              puts "  Hyperlinks: #{sheet.hyperlinks.size}" unless sheet.hyperlinks.empty?
            end
          RUBY
        },
        {
          id: "streaming_transform",
          title: "Streaming Transform (Read -> Write)",
          category: "Read, Load & Streaming",
          mode: "write",
          description: "Streams rows from uploaded.xlsx or a generated source workbook and writes a scaled output workbook.",
          code: <<~RUBY.chomp
            require "xlsxrb"
            require "stringio"
            require "date"

            source = if File.exist?("uploaded.xlsx")
                       puts "Transforming uploaded.xlsx..."
                       "uploaded.xlsx"
                     else
                       puts "No uploaded file detected; transforming generated sample workbook..."
                       wb = Xlsxrb.build do |b|
                         b.sheet("Pipeline") do |s|
                           s.row(%w[Quarter Date Baseline])
                           s.row(["Q1", Date.new(2026, 1, 1), 1000])
                           s.row(["Q2", Date.new(2026, 4, 1), 1500])
                           s.row(["Q3", Date.new(2026, 7, 1), 2200])
                         end
                       end
                       StringIO.new(Xlsxrb.write(wb))
                     end

            Xlsxrb.write("transformed.xlsx") do |out_wb|
              out_wb.style(:hdr, font: { bold: true, color: "FFFFFF" }, fill_color: "1E293B", align_horizontal: :center)
              Xlsxrb.read(source) do |in_sheet|
                out_wb.sheet(in_sheet.name) do |out_sheet|
                  in_sheet.each_row.with_index do |row, idx|
                    values = row.values(type_cast: true)
                    if idx.zero?
                      out_sheet.row(values, cell_styles: :hdr)
                    else
                      scaled = values.map { |v| v.is_a?(Numeric) ? (v * 1.1).round(2) : v }
                      out_sheet.row(scaled)
                    end
                  end
                end
              end
            end

            puts "Transformed workbook written to transformed.xlsx!"
          RUBY
        }
      ].freeze

      def self.find_imagemagick_cmd
        %w[magick convert].find { |cmd| system("command -v #{cmd} >/dev/null 2>&1") }
      end

      def self.prepare_gallery_image(src_path, dest_path, trim:, imagemagick_cmd: :detect)
        cmd = imagemagick_cmd == :detect ? find_imagemagick_cmd : imagemagick_cmd
        if trim && cmd
          _stdout, _stderr, status = Open3.capture3(
            cmd, src_path, "-fuzz", "2%", "-trim", "+repage",
            "-bordercolor", "white", "-border", "12", dest_path
          )
          return if status.success? && File.exist?(dest_path) && File.size(dest_path).positive?
        end
        FileUtils.cp(src_path, dest_path)
      end

      def self.playground_code_for(example_path)
        code = File.read(example_path, encoding: Encoding::UTF_8)
        code = code.sub(/\A# frozen_string_literal: true\r?\n+/, "")
        code = code.gsub(/^require ["'](?:date|time)["']\r?\n/, "")
        if code =~ /^output_path\s*=\s*ARGV\[0\]\s*\|\|\s*"([^"]+)"\r?\n+/
          default_filename = Regexp.last_match(1)
          code = code.sub(/^output_path\s*=\s*ARGV\[0\]\s*\|\|\s*"[^"]+"\r?\n+/, "")
          code = code.gsub(/\bXlsxrb\.write\(\s*output_path\b/, "Xlsxrb.write(#{default_filename.inspect}")
        end
        code = code.sub(/\A((?:require [^\n]+\n)+)\n*/, "\\1\n")
        code.strip
      end

      def self.extract_preview_presets(preview_html_path = File.expand_path("../../../docs/preview.html", __dir__))
        return {} unless File.exist?(preview_html_path)

        content = File.read(preview_html_path, encoding: Encoding::UTF_8)
        presets_block = content[%r{const PRESET_EXAMPLES = \{(.*?)\};\s*// Detect if running}m, 1]
        return {} unless presets_block

        presets_block.scan(/([a-z0-9_]+):\s*`([^`]*)`/m).to_h
      end

      def self.build_doc_assets(
        doc_visual_dir:,
        examples_dir: File.expand_path("../../../examples/visual", __dir__),
        baselines_dir: File.expand_path("../../../test/visual/baselines", __dir__),
        illustrations_dir: File.expand_path("illustrations", __dir__)
      )
        images_dir = File.join(doc_visual_dir, "images")
        FileUtils.rm_rf(images_dir)
        FileUtils.mkdir_p(images_dir)

        imagemagick_cmd = find_imagemagick_cmd
        warn "WARNING: ImageMagick (magick/convert) not found; Visual Gallery images will not be trimmed." if imagemagick_cmd.nil?

        examples = Dir.glob(File.join(examples_dir, "*.rb"))
        examples.each do |example_path|
          name = File.basename(example_path, ".rb")

          baseline_dir = File.join(baselines_dir, name)
          full_page = FULL_PAGE_EXAMPLES.include?(name)
          if File.directory?(baseline_dir)
            Dir.glob(File.join(baseline_dir, "page-*.png")).each do |png_path|
              page_num = png_path.match(/page-(\d+)\.png/)[1]
              dest_path = File.join(images_dir, "#{name}_page-#{page_num}.png")
              prepare_gallery_image(png_path, dest_path, trim: !full_page, imagemagick_cmd: imagemagick_cmd)
            end
          end

          illustration_src = File.join(illustrations_dir, "#{name}_page-2.png")
          FileUtils.cp(illustration_src, File.join(images_dir, "#{name}_illustration.png")) if File.exist?(illustration_src)
        end
      end

      def self.build_playground_catalog(
        output_path,
        examples_dir: File.expand_path("../../../examples/visual", __dir__),
        preview_html_path: File.expand_path("../../../docs/preview.html", __dir__)
      )
        inline_presets = extract_preview_presets(preview_html_path)
        featured = [
          {
            id: "quick_start",
            title: "Quick Start (Dashboard with Chart & Logo)",
            category: "Featured",
            mode: "write",
            description: "Executive dashboard combining KPI cards, formulas, embedded PNG logo, and a clustered bar chart.",
            code: inline_presets["quick_start"] || ""
          },
          {
            id: "sales_report",
            title: "Sales Report (Advanced Layout)",
            category: "Featured",
            mode: "write",
            description: "Styled product sales summary table with merged banners, currency formatting, and SUM formulas.",
            code: inline_presets["sales_report"] || ""
          }
        ].reject { |item| item[:code].empty? } + READ_PRESETS

        categories = CATEGORIES.filter_map do |cat_name, example_names|
          items = example_names.filter_map do |name|
            example_path = File.join(examples_dir, "#{name}.rb")
            next unless File.exist?(example_path)

            title = name.split("_").map(&:capitalize).join(" ")
            {
              id: name,
              title: title,
              category: cat_name,
              mode: "write",
              description: EXPLANATIONS[name] || "Visual demonstration for #{title}.",
              code: playground_code_for(example_path)
            }
          end
          next if items.empty?

          { name: cat_name, items: items }
        end

        catalog = {
          featured: featured,
          categories: categories,
          aliases: {
            "styles_borders" => "styles_fonts_fills",
            "number_formats" => "cell_numbers"
          }
        }
        FileUtils.mkdir_p(File.dirname(output_path))
        File.write(output_path, JSON.pretty_generate(catalog))
      end

      def self.generate
        require_relative "screenshot_capturer"

        gallery_dir = File.expand_path("../../../docs/visual", __dir__)
        images_dir = File.join(gallery_dir, "images")
        files_dir = File.join(gallery_dir, "files")
        baselines_dir = File.expand_path("../../../test/visual/baselines", __dir__)
        illustrations_dir = File.expand_path("illustrations", __dir__)

        # 0. Clean and recreate target directories, then capture interactive GUI screenshots if tools exist
        FileUtils.rm_rf(images_dir)
        FileUtils.rm_rf(files_dir)
        FileUtils.mkdir_p(images_dir)
        FileUtils.mkdir_p(files_dir)

        examples = Dir.glob(File.expand_path("../../../examples/visual/*.rb", __dir__))
        examples.each do |example_path|
          name = File.basename(example_path, ".rb")
          xlsx_path = File.join(files_dir, "#{name}.xlsx")
          system("ruby", "-Ilib", example_path, xlsx_path)
        end

        ScreenshotCapturer.capture_all
        build_doc_assets(doc_visual_dir: gallery_dir, examples_dir: File.expand_path("../../../examples/visual", __dir__), baselines_dir: baselines_dir, illustrations_dir: illustrations_dir)

        # 1. Build gallery items metadata referencing tracked relative image paths (for GitHub rendering)
        ordered_names = CATEGORIES.values.flatten
        examples = examples.sort_by do |example_path|
          name = File.basename(example_path, ".rb")
          ordered_names.index(name) || 999
        end

        items = []

        examples.each do |example_path|
          name = File.basename(example_path, ".rb")
          title = name.split("_").map(&:capitalize).join(" ")
          explanation = EXPLANATIONS[name] || "Visual demonstration for #{title}."

          puts "Generating gallery item: #{title}..."

          baseline_dir = File.join(baselines_dir, name)
          full_page = FULL_PAGE_EXAMPLES.include?(name)
          copied_pngs = []

          if File.directory?(baseline_dir)
            baseline_pngs = Dir.glob(File.join(baseline_dir, "page-*.png")).sort_by do |path|
              path.match(/page-(\d+)\.png/)[1].to_i
            end

            baseline_pngs.each_with_index do |_png_path, idx|
              copied_pngs << { path: "../../test/visual/baselines/#{name}/page-#{idx + 1}.png", page_frame: full_page }
            end
          else
            puts "  WARNING: No baseline found for #{name}, skipping images."
          end

          illustration_src = File.join(illustrations_dir, "#{name}_page-2.png")
          copied_pngs << { path: "../../test/visual/support/illustrations/#{name}_page-2.png", page_frame: false } if File.exist?(illustration_src)

          code = playground_code_for(example_path)
          xlsx_path = File.join(files_dir, "#{name}.xlsx")
          stdout, _stderr, _status = Open3.capture3("ruby", "-Ilib", example_path, xlsx_path)
          console_output = stdout && !stdout.strip.empty? ? stdout : nil

          items << {
            name: name,
            title: title,
            explanation: explanation,
            code: code,
            pngs: copied_pngs,
            full_page: full_page,
            console_output: console_output
          }
        end

        items_by_name = items.to_h { |item| [item[:name], item] }

        # Build Markdown
        markdown = +""
        markdown << "# Visual Examples Gallery\n\n"
        markdown << "This gallery showcases `xlsxrb` DSL usage side-by-side with the visual rendering in LibreOffice Calc.\n\n"
        markdown << "> [!TIP]\n"
        markdown << "> **Interactive WebAssembly Playground**: Experiment with `xlsxrb` directly in your browser. Open the [WebAssembly Live Playground](../preview.html) to run Ruby code and preview spreadsheets rendered in LibreOffice Calc without local installation.\n\n"
        markdown << "[◄ Back to README](../../README.md)\n\n"

        # 1. Add Visual Capability Grid (TOC) categorized with interactive filter bar placeholder
        markdown << "## Capability Overview\n\n"
        markdown << "<div id=\"galleryFilterBar\" class=\"gallery-filter-bar\"></div>\n\n"

        CATEGORIES.each do |cat_name, example_names|
          cat_items = example_names.map { |n| items_by_name[n] }.compact
          next if cat_items.empty?

          esc_cat = CGI.escapeHTML(cat_name)
          markdown << "### #{cat_name}\n\n"
          markdown << "<div class=\"gallery-grid\" data-category=\"#{esc_cat}\">\n"
          cat_items.each do |item|
            first_page = item[:pngs].first&.fetch(:path)
            anchor = item[:title].downcase.gsub(" ", "-")
            playground_url = "../preview.html?example=#{item[:name]}"
            thumb_class = item[:full_page] ? "gallery-card-thumb gallery-card-thumb--page" : "gallery-card-thumb"
            esc_title = CGI.escapeHTML(item[:title])
            esc_desc = CGI.escapeHTML(item[:explanation])

            markdown << "<div class=\"gallery-card\" data-name=\"#{item[:name]}\" data-title=\"#{esc_title}\" data-category=\"#{esc_cat}\" data-desc=\"#{esc_desc}\">\n"
            markdown << "<a class=\"#{thumb_class}\" href=\"##{anchor}\"><img src=\"#{first_page}\" alt=\"#{esc_title}\" loading=\"lazy\"/></a>\n" if first_page
            markdown << "<div class=\"gallery-card-body\">\n"
            markdown << "<div class=\"gallery-card-title\"><a href=\"##{anchor}\">#{esc_title}</a></div>\n"
            markdown << "<div class=\"gallery-card-actions\">\n"
            markdown << "<a class=\"gallery-action-code\" href=\"##{anchor}\">View Code</a>\n"
            markdown << "<a class=\"gallery-action-playground\" href=\"#{playground_url}\">Live Playground</a>\n"
            markdown << "</div>\n"
            markdown << "</div>\n"
            markdown << "</div>\n"
          end
          markdown << "</div>\n\n"
        end

        markdown << "---\n\n"

        # 2. Add Detailed Sections
        items.each do |item|
          playground_url = "../preview.html?example=#{item[:name]}"

          markdown << "## #{item[:title]}\n\n"

          if item[:name].start_with?("interactive_")
            markdown << "> [!TIP]\n"
            markdown << "> **Interactive Feature**: This example uses interactive Excel behaviors (such as validation dropdowns, comments, or autofilters). Since the static visual preview below represents a printed page layout, open the [Live Playground](#{playground_url}) to interact with it or download the generated file.\n\n"
          end

          markdown << "#{item[:explanation]}\n\n"

          markdown << "### Rendered Output (LibreOffice Calc)\n\n"
          item[:pngs].each do |png_entry|
            preview_class = png_entry[:page_frame] ? "gallery-preview gallery-preview--page" : "gallery-preview"
            markdown << "<div class=\"#{preview_class}\"><img src=\"#{png_entry[:path]}\" alt=\"#{CGI.escapeHTML(item[:title])} preview\" loading=\"lazy\"/></div>\n\n"
          end

          markdown << "### DSL Code\n\n"
          markdown << "[👉 Run and edit in Live Playground](#{playground_url})\n\n"
          markdown << "```ruby\n"
          markdown << item[:code].strip << "\n"
          markdown << "```\n\n"

          if item[:console_output]
            markdown << "### Console Output\n\n"
            markdown << "```text\n"
            markdown << item[:console_output].strip << "\n"
            markdown << "```\n\n"
          end

          markdown << "<hr/>\n\n"
        end

        # Write VisualGallery.md
        File.write(File.join(gallery_dir, "VisualGallery.md"), markdown)
        puts "Gallery generation complete: docs/visual/VisualGallery.md"
      end
    end
  end
end
