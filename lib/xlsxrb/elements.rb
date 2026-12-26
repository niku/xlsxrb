# frozen_string_literal: true

# rbs_inline: enabled

require_relative "elements/types"
require_relative "elements/enums"
require_relative "elements/metadata"
require_relative "elements/drawing"
require_relative "elements/cell"
require_relative "elements/row"
require_relative "elements/column"
require_relative "elements/coordinate_access"
require_relative "elements/worksheet"
require_relative "elements/workbook"
require_relative "elements/styles"
require_relative "elements/image"

module Xlsxrb
  # High-level domain model layer.
  # Provides immutable frozen value classes representing Excel concepts.
  module Elements
  end
end
