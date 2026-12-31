# frozen_string_literal: true

# rbs_inline: enabled

require_relative "elements/types"
require_relative "elements/enums"
require_relative "elements/metadata"
require_relative "elements/sheet_settings"
require_relative "elements/page_setup"
require_relative "elements/filters"
require_relative "elements/comments"
require_relative "elements/data_validation"
require_relative "elements/conditional_format"
require_relative "elements/table"
require_relative "elements/sparklines"
require_relative "elements/chart"
require_relative "elements/shape"
require_relative "elements/pivot_table"
require_relative "elements/formats"
require_relative "elements/drawing"
require_relative "elements/cell"
require_relative "elements/row"
require_relative "elements/column"
require_relative "elements/coordinate_access"
require_relative "elements/worksheet"
require_relative "elements/workbook"
require_relative "elements/styles"
require_relative "elements/image"
require_relative "elements/given_values"

module Xlsxrb
  # High-level domain model layer.
  # Provides immutable frozen value classes representing Excel concepts.
  module Elements
    # The font with no attribute set, which a rich text run holds as no font.
    RichTextRun::NO_FONT = Font.new
    RichTextRun.private_constant :NO_FONT
  end
end
