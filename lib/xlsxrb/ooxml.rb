# frozen_string_literal: true

# rbs_inline: enabled

require_relative "ooxml/utils"
require_relative "ooxml/formula_names"
require_relative "ooxml/sheet_references"
require_relative "ooxml/zip_reader"
require_relative "ooxml/zip_writer"
require_relative "ooxml/xml_parser"
require_relative "ooxml/xml_builder"
require_relative "ooxml/shared_strings_parser"
require_relative "ooxml/styles_parser"
require_relative "ooxml/workbook_parser"
require_relative "ooxml/worksheet_parser"
require_relative "ooxml/kept_parts"
require_relative "ooxml/lost_formats"
require_relative "ooxml/shared_strings_writer"
require_relative "ooxml/worksheet_writer"
require_relative "ooxml/workbook_writer"

module Xlsxrb
  # Low-level OOXML infrastructure layer.
  # Handles ZIP extraction, SAX XML parsing, and XML generation
  # in strict accordance with ECMA-376.
  module Ooxml
    Event = Data.define(:type, :args, :source)
  end
end
