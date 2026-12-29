# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Bidirectional registry mapping closed ECMA-376 OOXML enumerations to
    # canonical +Symbol+ (+snake_case+) representations.
    #
    # Known OOXML strings normalize to Symbols, while unknown external XML
    # values remain Strings to preserve round-trip fidelity and avoid dynamic
    # Symbol registration from untrusted inputs.
    #
    # @api private
    module Enums
      # @api private
      #: (String xml_val) -> Symbol
      def self.xml_to_symbol(xml_val)
        xml_val.gsub(/([a-z0-9])([A-Z][a-z])/, '\1_\2')
               .gsub(/([a-z])([A-Z])/, '\1_\2')
               .downcase
               .to_sym
      end
      private_class_method :xml_to_symbol

      # @api private
      #: (Array[String] xml_values) -> Hash[Symbol, String]
      def self.enum_map(xml_values)
        xml_values.to_h { |xml_val| [xml_to_symbol(xml_val), -xml_val] }.freeze
      end
      private_class_method :enum_map

      SHAPE_PRESET_VALUES = %w[
        line lineInv triangle rtTriangle rect diamond parallelogram trapezoid
        nonIsoscelesTrapezoid pentagon hexagon heptagon octagon decagon dodecagon star4
        star5 star6 star7 star8 star10 star12 star16 star24
        star32 roundRect round1Rect round2SameRect round2DiagRect snipRoundRect snip1Rect snip2SameRect
        snip2DiagRect plaque ellipse teardrop homePlate chevron pieWedge pie
        blockArc donut noSmoking rightArrow leftArrow upArrow downArrow stripedRightArrow
        notchedRightArrow bentUpArrow leftRightArrow upDownArrow leftUpArrow leftRightUpArrow quadArrow leftArrowCallout
        rightArrowCallout upArrowCallout downArrowCallout leftRightArrowCallout upDownArrowCallout quadArrowCallout bentArrow uturnArrow
        circularArrow leftCircularArrow leftRightCircularArrow curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow swooshArrow
        cube can lightningBolt heart sun moon smileyFace irregularSeal1
        irregularSeal2 foldedCorner bevel frame halfFrame corner diagStripe chord
        arc leftBracket rightBracket leftBrace rightBrace bracketPair bracePair straightConnector1
        bentConnector2 bentConnector3 bentConnector4 bentConnector5 curvedConnector2 curvedConnector3 curvedConnector4 curvedConnector5
        callout1 callout2 callout3 accentCallout1 accentCallout2 accentCallout3 borderCallout1 borderCallout2
        borderCallout3 accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 wedgeRectCallout wedgeRoundRectCallout wedgeEllipseCallout cloudCallout
        cloud ribbon ribbon2 ellipseRibbon ellipseRibbon2 leftRightRibbon verticalScroll horizontalScroll
        wave doubleWave plus flowChartProcess flowChartDecision flowChartInputOutput flowChartPredefinedProcess flowChartInternalStorage
        flowChartDocument flowChartMultidocument flowChartTerminator flowChartPreparation flowChartManualInput flowChartManualOperation flowChartConnector flowChartPunchedCard
        flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate flowChartSort flowChartExtract flowChartMerge flowChartOfflineStorage
        flowChartOnlineStorage flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay flowChartDelay flowChartAlternateProcess flowChartOffpageConnector
        actionButtonBlank actionButtonHome actionButtonHelp actionButtonInformation actionButtonForwardNext actionButtonBackPrevious actionButtonEnd actionButtonBeginning
        actionButtonReturn actionButtonDocument actionButtonSound actionButtonMovie gear6 gear9 funnel mathPlus
        mathMinus mathMultiply mathDivide mathEqual mathNotEqual cornerTabs squareTabs plaqueTabs
        chartX chartStar chartPlus
      ].each(&:freeze).freeze
      private_constant :SHAPE_PRESET_VALUES

      TO_XML = {
        gradient_type: enum_map(%w[linear path]),
        sheet_state: enum_map(%w[visible hidden veryHidden]),
        formula_type: enum_map(%w[normal array dataTable shared]),
        orientation: enum_map(%w[default portrait landscape]),
        page_order: enum_map(%w[downThenOver overThenDown]),
        cell_comments: enum_map(%w[none asDisplayed atEnd]),
        cell_errors: enum_map(%w[displayed blank dash NA]),
        pane_state: enum_map(%w[split frozen frozenSplit]),
        pane: enum_map(%w[bottomRight topRight bottomLeft topLeft]),
        sheet_view_type: enum_map(%w[normal pageBreakPreview pageLayout]),
        update_links: enum_map(%w[userSet never always]),
        data_validation_type: enum_map(%w[none whole decimal list date time textLength custom]),
        data_validation_operator: enum_map(%w[between notBetween equal notEqual lessThan lessThanOrEqual greaterThan greaterThanOrEqual]),
        data_validation_error_style: enum_map(%w[stop warning information]),
        data_validation_ime_mode: enum_map(%w[noControl off on disabled hiragana fullKatakana halfKatakana fullAlpha halfAlpha fullHangul halfHangul]),
        cf_type: enum_map(%w[
                            expression cellIs colorScale dataBar iconSet top10 uniqueValues duplicateValues
                            containsText notContainsText beginsWith endsWith containsBlanks notContainsBlanks
                            containsErrors notContainsErrors timePeriod aboveAverage
                          ]),
        cf_operator: enum_map(%w[
                                lessThan lessThanOrEqual equal notEqual greaterThanOrEqual greaterThan
                                between notBetween containsText notContains beginsWith endsWith
                              ]),
        cf_time_period: enum_map(%w[today yesterday tomorrow last7Days thisMonth lastMonth nextMonth thisWeek lastWeek nextWeek]),
        cfvo_type: enum_map(%w[num percent max min formula percentile]),
        cf_icon_set: {
          three_arrows: "3Arrows",
          three_arrows_gray: "3ArrowsGray",
          three_flags: "3Flags",
          three_traffic_lights1: "3TrafficLights1",
          three_traffic_lights2: "3TrafficLights2",
          three_signs: "3Signs",
          three_symbols: "3Symbols",
          three_symbols2: "3Symbols2",
          four_arrows: "4Arrows",
          four_arrows_gray: "4ArrowsGray",
          four_red_to_black: "4RedToBlack",
          four_rating: "4Rating",
          four_traffic_lights: "4TrafficLights",
          five_arrows: "5Arrows",
          five_arrows_gray: "5ArrowsGray",
          five_rating: "5Rating",
          five_quarters: "5Quarters"
        }.freeze,
        underline: enum_map(%w[single double singleAccounting doubleAccounting none]),
        vertical_align_run: enum_map(%w[baseline superscript subscript]),
        font_scheme: enum_map(%w[none major minor]),
        pattern_type: enum_map(%w[
                                 none solid mediumGray darkGray lightGray darkHorizontal darkVertical
                                 darkDown darkUp darkGrid darkTrellis lightHorizontal lightVertical
                                 lightDown lightUp lightGrid lightTrellis gray125 gray0625
                               ]),
        border_style: enum_map(%w[
                                 none thin medium dashed dotted thick double hair
                                 mediumDashed dashDot mediumDashDot dashDotDot mediumDashDotDot slantDashDot
                               ]),
        horizontal_alignment: enum_map(%w[general left center right fill justify centerContinuous distributed]),
        vertical_alignment: enum_map(%w[top center bottom justify distributed]),
        totals_row_function: enum_map(%w[none sum min max average count countNums stdDev var custom]),
        data_consolidate_function: enum_map(%w[average count countNums max min product stdDev stdDevp sum var varp]),
        sort_method: enum_map(%w[stroke pinYin none]),
        sort_by: enum_map(%w[value cellColor fontColor icon]),
        filter_operator: enum_map(%w[equal lessThan lessThanOrEqual notEqual greaterThanOrEqual greaterThan]),
        dynamic_filter_type: enum_map(%w[
                                        null aboveAverage belowAverage tomorrow today yesterday nextWeek thisWeek lastWeek
                                        nextMonth thisMonth lastMonth nextQuarter thisQuarter lastQuarter nextYear thisYear lastYear
                                        yearToDate Q1 Q2 Q3 Q4 M1 M2 M3 M4 M5 M6 M7 M8 M9 M10 M11 M12
                                      ]),
        calendar_type: enum_map(%w[
                                  gregorian gregorianUs gregorianMeFrench gregorianArabic hijri hebrew taiwan japan thai korea saka
                                  gregorianXlitEnglish gregorianXlitFrench none
                                ]),
        date_time_grouping: enum_map(%w[year month day hour minute second]),
        phonetic_type: enum_map(%w[halfwidthKatakana fullwidthKatakana Hiragana noConversion]),
        phonetic_alignment: enum_map(%w[noControl left center distributed]),
        edit_as: enum_map(%w[twoCell oneCell absolute]),
        header_footer_position: {
          left_header: "LH",
          center_header: "CH",
          right_header: "RH",
          left_footer: "LF",
          center_footer: "CF",
          right_footer: "RF",
          left_header_even: "LHEVEN",
          center_header_even: "CHEVEN",
          right_header_even: "RHEVEN",
          left_footer_even: "LFEVEN",
          center_footer_even: "CFEVEN",
          right_footer_even: "RFEVEN",
          left_header_first: "LHFIRST",
          center_header_first: "CHFIRST",
          right_header_first: "RHFIRST",
          left_footer_first: "LFFIRST",
          center_footer_first: "CFFIRST",
          right_footer_first: "RFFIRST"
        }.freeze,
        sparkline_type: enum_map(%w[line column stacked]),
        display_empty_cells_as: enum_map(%w[gap zero span]),
        sparkline_axis_type: enum_map(%w[individual group custom]),
        chart_type: {
          bar: "barChart",
          column: "barChart",
          line: "lineChart",
          pie: "pieChart",
          area: "areaChart",
          scatter: "scatterChart",
          doughnut: "doughnutChart",
          radar: "radarChart",
          bar3d: "bar3DChart",
          column3d: "bar3DChart",
          line3d: "line3DChart",
          pie3d: "pie3DChart",
          area3d: "area3DChart",
          surface: "surfaceChart",
          surface3d: "surface3DChart",
          stock: "stockChart",
          bubble: "bubbleChart",
          of_pie: "ofPieChart",
          combo: "comboChart"
        }.freeze,
        chart_grouping: enum_map(%w[percentStacked clustered standard stacked]),
        show_data_as: {
          normal: "normal", difference: "difference", percent: "percent", percent_difference: "percentDiff", run_total: "runTotal",
          percent_of_row: "percentOfRow", percent_of_column: "percentOfCol", percent_of_total: "percentOfTotal", index: "index"
        }.freeze,
        chart_legend_position: { bottom: "b", top_right: "tr", left: "l", right: "r", top: "t" }.freeze,
        chart_bar_direction: { bar: "bar", column: "col" }.freeze,
        chart_axis_position: { bottom: "b", left: "l", right: "r", top: "t" }.freeze,
        chart_label_alignment: { center: "ctr", left: "l", right: "r" }.freeze,
        chart_data_label_position: {
          best_fit: "bestFit",
          bottom: "b",
          center: "ctr",
          in_base: "inBase",
          in_end: "inEnd",
          left: "l",
          out_end: "outEnd",
          right: "r",
          top: "t"
        }.freeze,
        chart_size_represents: { area: "area", width: "w" }.freeze,
        chart_axis_orientation: enum_map(%w[maxMin minMax]),
        chart_axis_crosses: enum_map(%w[autoZero max min]),
        chart_axis_cross_between: enum_map(%w[between midCat]),
        chart_tick_mark: enum_map(%w[cross in none out]),
        chart_tick_label_position: enum_map(%w[high low nextTo none]),
        chart_time_unit: enum_map(%w[days months years]),
        chart_built_in_unit: enum_map(%w[
                                        hundreds thousands tenThousands hundredThousands
                                        millions tenMillions hundredMillions billions trillions
                                      ]),
        chart_display_blanks_as: enum_map(%w[span gap zero]),
        chart_scatter_style: enum_map(%w[none line lineMarker marker smooth smoothMarker]),
        chart_radar_style: enum_map(%w[standard marker filled]),
        chart_bar_shape: enum_map(%w[cone coneToMax box cylinder pyramid pyramidToMax]),
        chart_of_pie_type: enum_map(%w[pie bar]),
        chart_split_type: enum_map(%w[auto cust percent pos val]),
        chart_marker_style: enum_map(%w[circle dash diamond dot none picture plus square star triangle x auto]),
        chart_trendline_type: enum_map(%w[exp linear log movingAvg poly power]),
        chart_error_direction: enum_map(%w[x y]),
        chart_error_bar_type: enum_map(%w[both minus plus]),
        chart_error_value_type: enum_map(%w[cust fixedVal percentage stdDev stdErr]),
        chart_layout_target: enum_map(%w[inner outer]),
        chart_layout_mode: enum_map(%w[edge factor]),
        line_cap: { round: "rnd", square: "sq", flat: "flat" }.freeze,
        line_compound: { single: "sng", double: "dbl", thick_thin: "thickThin", thin_thick: "thinThick", triple: "tri" }.freeze,
        line_alignment: { center: "ctr", inset: "in" }.freeze,
        line_dash: {
          solid: "solid",
          dot: "dot",
          dash: "dash",
          large_dash: "lgDash",
          dash_dot: "dashDot",
          large_dash_dot: "lgDashDot",
          large_dash_dot_dot: "lgDashDotDot",
          system_dash: "sysDash",
          system_dot: "sysDot",
          system_dash_dot: "sysDashDot",
          system_dash_dot_dot: "sysDashDotDot"
        }.freeze,
        line_join: enum_map(%w[round bevel miter]),
        line_end_type: enum_map(%w[none triangle stealth diamond oval arrow]),
        line_end_size: { small: "sm", medium: "med", large: "lg" }.freeze,
        scheme_color: {
          background1: "bg1",
          text1: "tx1",
          background2: "bg2",
          text2: "tx2",
          accent1: "accent1",
          accent2: "accent2",
          accent3: "accent3",
          accent4: "accent4",
          accent5: "accent5",
          accent6: "accent6",
          hyperlink: "hlink",
          followed_hyperlink: "folHlink",
          placeholder_color: "phClr",
          dark1: "dk1",
          light1: "lt1",
          dark2: "dk2",
          light2: "lt2"
        }.freeze,
        color_transform: {
          tint: "tint",
          shade: "shade",
          complement: "comp",
          inverse: "inv",
          gray: "gray",
          alpha: "alpha",
          alpha_offset: "alphaOff",
          alpha_modulation: "alphaMod",
          hue: "hue",
          hue_offset: "hueOff",
          hue_modulation: "hueMod",
          saturation: "sat",
          saturation_offset: "satOff",
          saturation_modulation: "satMod",
          luminance: "lum",
          luminance_offset: "lumOff",
          luminance_modulation: "lumMod",
          red: "red",
          red_offset: "redOff",
          red_modulation: "redMod",
          green: "green",
          green_offset: "greenOff",
          green_modulation: "greenMod",
          blue: "blue",
          blue_offset: "blueOff",
          blue_modulation: "blueMod",
          gamma: "gamma",
          inverse_gamma: "invGamma"
        }.freeze,
        gradient_path: { shape: "shape", circle: "circle", rectangle: "rect" }.freeze,
        tile_flip: enum_map(%w[none x y xy]),
        pattern_preset: {
          percent5: "pct5",
          percent10: "pct10",
          percent20: "pct20",
          percent25: "pct25",
          percent30: "pct30",
          percent40: "pct40",
          percent50: "pct50",
          percent60: "pct60",
          percent70: "pct70",
          percent75: "pct75",
          percent80: "pct80",
          percent90: "pct90",
          horizontal: "horz",
          vertical: "vert",
          light_horizontal: "ltHorz",
          light_vertical: "ltVert",
          dark_horizontal: "dkHorz",
          dark_vertical: "dkVert",
          narrow_horizontal: "narHorz",
          narrow_vertical: "narVert",
          dash_horizontal: "dashHorz",
          dash_vertical: "dashVert",
          cross: "cross",
          down_diagonal: "dnDiag",
          up_diagonal: "upDiag",
          light_down_diagonal: "ltDnDiag",
          light_up_diagonal: "ltUpDiag",
          dark_down_diagonal: "dkDnDiag",
          dark_up_diagonal: "dkUpDiag",
          wide_down_diagonal: "wdDnDiag",
          wide_up_diagonal: "wdUpDiag",
          dash_down_diagonal: "dashDnDiag",
          dash_up_diagonal: "dashUpDiag",
          diagonal_cross: "diagCross",
          small_check: "smCheck",
          large_check: "lgCheck",
          small_grid: "smGrid",
          large_grid: "lgGrid",
          dot_grid: "dotGrid",
          small_confetti: "smConfetti",
          large_confetti: "lgConfetti",
          horizontal_brick: "horzBrick",
          diagonal_brick: "diagBrick",
          solid_diamond: "solidDmnd",
          open_diamond: "openDmnd",
          dot_diamond: "dotDmnd",
          plaid: "plaid",
          sphere: "sphere",
          weave: "weave",
          divot: "divot",
          shingle: "shingle",
          wave: "wave",
          trellis: "trellis",
          zig_zag: "zigZag"
        }.freeze,
        rect_alignment: {
          top_left: "tl", top: "t", top_right: "tr", left: "l", center: "ctr", right: "r", bottom_left: "bl", bottom: "b", bottom_right: "br"
        }.freeze,
        text_wrap: enum_map(%w[none square]),
        text_anchor: { top: "t", center: "ctr", bottom: "b", justify: "just", distributed: "dist" }.freeze,
        text_vertical_overflow: enum_map(%w[overflow ellipsis clip]),
        text_horizontal_overflow: enum_map(%w[overflow clip]),
        text_direction: {
          horizontal: "horz", vertical: "vert", vertical270: "vert270", word_art_vertical: "wordArtVert",
          east_asian_vertical: "eaVert", mongolian_vertical: "mongolianVert", word_art_vertical_rtl: "wordArtVertRtl"
        }.freeze,
        text_alignment: {
          left: "l", center: "ctr", right: "r", justify: "just", justify_low: "justLow", distributed: "dist", thai_distributed: "thaiDist"
        }.freeze,
        text_font_alignment: { auto: "auto", top: "t", center: "ctr", baseline: "base", bottom: "b" }.freeze,
        text_tab_alignment: { left: "l", center: "ctr", right: "r", decimal: "dec" }.freeze,
        text_underline: {
          none: "none", words: "words", single: "sng", double: "dbl", heavy: "heavy", dotted: "dotted", dotted_heavy: "dottedHeavy",
          dash: "dash", dash_heavy: "dashHeavy", dash_long: "dashLong", dash_long_heavy: "dashLongHeavy", dot_dash: "dotDash",
          dot_dash_heavy: "dotDashHeavy", dot_dot_dash: "dotDotDash", dot_dot_dash_heavy: "dotDotDashHeavy", wavy: "wavy",
          wavy_heavy: "wavyHeavy", wavy_double: "wavyDbl"
        }.freeze,
        text_strike: { no_strike: "noStrike", single_strike: "sngStrike", double_strike: "dblStrike" }.freeze,
        text_capitals: enum_map(%w[none small all]),
        # The kinds of autofit and of bullet are elements in a file. Their values here are what
        # a shape holds for each kind.
        text_autofit_type: enum_map(%w[none normal shape]),
        text_bullet_type: { none: "none", character: "char", auto_number: "auto" }.freeze,
        text_autonumber_scheme: {
          alpha_lowercase_parenthesis_both: "alphaLcParenBoth", alpha_uppercase_parenthesis_both: "alphaUcParenBoth",
          alpha_lowercase_parenthesis_right: "alphaLcParenR", alpha_uppercase_parenthesis_right: "alphaUcParenR",
          alpha_lowercase_period: "alphaLcPeriod", alpha_uppercase_period: "alphaUcPeriod",
          arabic_parenthesis_both: "arabicParenBoth", arabic_parenthesis_right: "arabicParenR",
          arabic_period: "arabicPeriod", arabic_plain: "arabicPlain",
          roman_lowercase_parenthesis_both: "romanLcParenBoth", roman_uppercase_parenthesis_both: "romanUcParenBoth",
          roman_lowercase_parenthesis_right: "romanLcParenR", roman_uppercase_parenthesis_right: "romanUcParenR",
          roman_lowercase_period: "romanLcPeriod", roman_uppercase_period: "romanUcPeriod",
          circle_number_double_byte_plain: "circleNumDbPlain", circle_number_wingdings_black_plain: "circleNumWdBlackPlain",
          circle_number_wingdings_white_plain: "circleNumWdWhitePlain",
          arabic_double_byte_period: "arabicDbPeriod", arabic_double_byte_plain: "arabicDbPlain",
          east_asian1_chinese_simplified_period: "ea1ChsPeriod", east_asian1_chinese_simplified_plain: "ea1ChsPlain",
          east_asian1_chinese_traditional_period: "ea1ChtPeriod", east_asian1_chinese_traditional_plain: "ea1ChtPlain",
          east_asian1_japanese_chinese_simplified_double_byte_period: "ea1JpnChsDbPeriod",
          east_asian1_japanese_korean_plain: "ea1JpnKorPlain", east_asian1_japanese_korean_period: "ea1JpnKorPeriod",
          arabic1_minus: "arabic1Minus", arabic2_minus: "arabic2Minus", hebrew2_minus: "hebrew2Minus",
          thai_alpha_period: "thaiAlphaPeriod", thai_alpha_parenthesis_right: "thaiAlphaParenR",
          thai_alpha_parenthesis_both: "thaiAlphaParenBoth", thai_number_period: "thaiNumPeriod",
          thai_number_parenthesis_right: "thaiNumParenR", thai_number_parenthesis_both: "thaiNumParenBoth",
          hindi_alpha_period: "hindiAlphaPeriod", hindi_number_period: "hindiNumPeriod",
          hindi_number_parenthesis_right: "hindiNumParenR", hindi_alpha1_period: "hindiAlpha1Period"
        }.freeze,
        text_warp_preset: enum_map(
          %w[
            textNoShape textPlain textStop textTriangle textTriangleInverted textChevron textChevronInverted textRingInside
            textRingOutside textArchUp textArchDown textCircle textButton textArchUpPour textArchDownPour textCirclePour
            textButtonPour textCurveUp textCurveDown textCanUp textCanDown textWave1 textWave2 textDoubleWave1 textWave4
            textInflate textDeflate textInflateBottom textDeflateBottom textInflateTop textDeflateTop textDeflateInflate
            textDeflateInflateDeflate textFadeRight textFadeLeft textFadeUp textFadeDown textSlantUp textSlantDown
            textCascadeUp textCascadeDown
          ]
        ),
        shape_preset: enum_map(SHAPE_PRESET_VALUES)
      }.freeze
      private_constant :TO_XML

      FROM_XML = TO_XML.transform_values do |sym_to_xml|
        # Preserve the first canonical symbol when an XML token has an input alias (e.g. "barChart" -> :bar before :column).
        sym_to_xml.each_with_object({}) do |(sym, xml_val), acc|
          acc[xml_val] ||= sym
        end.freeze
      end.freeze
      private_constant :FROM_XML

      # The values that 0.4.0 renames because they contain a word that OOXML shortens, by category:
      # the Symbol that a workbook holds and its readers return in the 0.3 series, and the Symbol
      # that 0.4.0 holds in its place. The builders take both and hold the first, so the tables
      # above name the first. 0.4.0 moves the second into the tables above and empties this one.
      RENAMED_VALUES = {
        cfvo_type: { num: :number }.freeze,
        totals_row_function: { count_nums: :count_numbers, std_dev: :standard_deviation, var: :variance }.freeze,
        data_consolidate_function: {
          count_nums: :count_numbers, std_dev: :standard_deviation, std_devp: :standard_deviation_p, var: :variance, varp: :variance_p
        }.freeze,
        chart_axis_cross_between: { mid_cat: :mid_category }.freeze,
        chart_split_type: { cust: :custom, pos: :position, val: :value }.freeze,
        chart_trendline_type: { exp: :exponential, log: :logarithmic, moving_avg: :moving_average, poly: :polynomial }.freeze,
        chart_error_value_type: { cust: :custom, fixed_val: :fixed_value, std_dev: :standard_deviation, std_err: :standard_error }.freeze
      }.freeze
      # The Symbol that a workbook holds for each Symbol of 0.4.0 in {RENAMED_VALUES}.
      HELD_VALUES = RENAMED_VALUES.transform_values { |renamed| renamed.invert.freeze }.freeze
      private_constant :RENAMED_VALUES, :HELD_VALUES

      # An error message lists all values of an enumeration up to this number of values.
      MAX_LISTED_VALUES = 12
      private_constant :MAX_LISTED_VALUES

      # Returns the Symbol that a workbook holds for +value+: for a Symbol that 0.4.0 gives to a
      # renamed value, the Symbol of the 0.3 series, and any other value as it is.
      #
      # @param category [Symbol] Enum category name.
      # @param value [Object] A value of the category.
      # @return [Object]
      #: (Symbol category, untyped value) -> untyped
      def self.held(category, value)
        HELD_VALUES.fetch(category, EMPTY_HASH).fetch(value, value)
      end

      # Returns the Symbol that 0.4.0 holds for +value+: for a Symbol that it renames, the new
      # Symbol, and any other value as it is.
      #
      # @param category [Symbol] Enum category name.
      # @param value [Object] A value of the category.
      # @return [Object]
      #: (Symbol category, untyped value) -> untyped
      def self.renamed(category, value)
        RENAMED_VALUES.fetch(category, EMPTY_HASH).fetch(value, value)
      end

      # Warns, at the first caller outside this library, that +value+ is a Symbol that 0.4.0
      # renames, and names the new one. Other values do not warn.
      #
      # @param category [Symbol] Enum category name.
      # @param value [Object] The value as a caller gave it.
      # @param name [Symbol, String] Option name used in the message.
      # @return [void]
      #: (Symbol category, untyped value, ?name: Symbol | String) -> void
      def self.warn_renamed(category, value, name: category)
        current = renamed(category, value)
        return if current.equal?(value)

        Deprecation.warn("#{name}: #{value.inspect} is deprecated; use #{current.inspect}. It will be rejected in version 0.4.0.", uplevel: nil)
      end

      # Normalizes an XML string or Symbol into a canonical Symbol if recognized,
      # leaving unknown external XML strings untouched. A Symbol that 0.4.0 gives to a renamed
      # value is returned as the Symbol a workbook holds.
      #
      # @param category [Symbol] Enum category name.
      # @param value [Object] Raw XML string or symbol value.
      # @return [Object] Canonical Symbol if known, otherwise original value.
      #: (Symbol category, untyped value) -> untyped
      def self.from_xml(category, value)
        case value
        when Symbol, String
          # The text of a canonical Symbol is no other Symbol's XML value, so it stays as it is.
          FROM_XML.fetch(category)[value.to_s] || held(category, value)
        else
          value
        end
      end

      # Converts a canonical Symbol back to its ECMA-376 XML string representation,
      # passing unknown Strings through unchanged for lossless round-tripping.
      #
      # @param category [Symbol] Enum category name.
      # @param value [Object] Canonical Symbol or raw String.
      # @return [String, nil]
      #: (Symbol category, untyped value) -> String?
      def self.to_xml(category, value)
        return nil if value.nil?

        (TO_XML.fetch(category)[held(category, value)] || value).to_s
      end

      # Converts a value to the OOXML token of an attribute that takes nothing but the tokens of
      # +category+: a canonical Symbol to its token, and a token, as a String or a Symbol, to itself.
      # The line options of a workbook loaded from a file hold tokens.
      #
      # @param category [Symbol] Enum category name.
      # @param value [Object] Canonical Symbol or OOXML token.
      # @param name [Symbol, String] Option name used in error messages.
      # @return [String, nil]
      # @raise [ArgumentError] If +value+ is non-nil and neither a canonical Symbol nor a token of +category+.
      #: (Symbol category, untyped value, ?name: Symbol | String) -> String?
      def self.to_xml!(category, value, name: category)
        to_xml(category, normalize_input!(category, from_xml(category, value), name: name))
      end

      # Returns whether there is a category of this name.
      #
      # @param name [Symbol]
      # @return [Boolean]
      #: (Symbol name) -> bool
      def self.category?(name)
        TO_XML.key?(name)
      end

      # Returns what an option of +category+ takes, for a message, or nil if +value+ is nil, a
      # canonical Symbol, or a token.
      #
      # @param category [Symbol] Enum category name.
      # @param value [Object] What the option was given.
      # @return [String, nil]
      #: (Symbol category, untyped value) -> String?
      def self.form(category, value)
        return if value.nil? || FROM_XML.fetch(category).key?(to_xml(category, value).to_s)

        "one of #{listed(TO_XML.fetch(category).keys.map { |key| renamed(category, key) })}"
      end

      # Returns the Symbols of a category for a message: all of them, or the first ones if there are many.
      #
      # @param keys [Array<Symbol>]
      # @return [String]
      #: (Array[Symbol] keys) -> String
      def self.listed(keys)
        keys.size > MAX_LISTED_VALUES ? "#{keys.first(8).map(&:inspect).join(", ")}, ... (#{keys.size} values)" : keys.map(&:inspect).join(", ")
      end

      # Validates and returns a canonical Symbol for strict high-level DSL inputs.
      # Rejects Strings and non-canonical camelCase Symbols with ArgumentError.
      # A Symbol that 0.4.0 gives to a renamed value is taken, and returned as the Symbol a
      # workbook holds; the message for a rejected value names the Symbols of 0.4.0.
      #
      # @param category [Symbol] Enum category name.
      # @param value [Object] User-supplied enum value.
      # @param name [Symbol, String] Option name used in error messages.
      # @return [Symbol, nil]
      # @raise [ArgumentError] If +value+ is non-nil and not a canonical Symbol for +category+.
      #: (Symbol category, untyped value, ?name: Symbol | String) -> Symbol?
      def self.normalize_input!(category, value, name: category)
        return nil if value.nil?

        to_xml_map = TO_XML.fetch(category)
        canonical = held(category, value)
        return canonical if to_xml_map.key?(canonical)

        text = value.to_s
        keys = to_xml_map.keys.map { |key| renamed(category, key) }
        # The value is close when it is a token, the text of a Symbol of either series, or a misspelling.
        suggested = FROM_XML.fetch(category)[text] ||
                    [*to_xml_map.keys, *keys].find { |key| key.name == text } ||
                    DidYouMean::SpellChecker.new(dictionary: keys).correct(text).first
        suggested = renamed(category, suggested)

        msg = "Invalid #{name}: #{value.inspect} (expected a canonical Symbol such as #{listed(keys)})"
        msg << "; did you mean #{suggested.inspect}?" if suggested
        raise ArgumentError, msg
      end

      # Returns all canonical Symbols defined for +category+.
      #
      # @param category [Symbol] Enum category name.
      # @return [Array<Symbol>]
      #: (Symbol category) -> Array[Symbol]
      def self.symbols_for(category)
        TO_XML.fetch(category).keys.freeze
      end

      # Returns all canonical OOXML strings defined for +category+.
      #
      # @param category [Symbol] Enum category name.
      # @return [Array<String>]
      #: (Symbol category) -> Array[String]
      def self.xml_values_for(category)
        FROM_XML.fetch(category).keys.freeze
      end
    end
  end
end
