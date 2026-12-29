# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Data validation rule (<dataValidation>).
    # @api public
    class DataValidation
      include MetadataRecord

      value_attributes(
        :sqref, :type, :error_style, :operator, :allow_blank, :show_input_message,
        :show_error_message, :prompt_title, :prompt, :error_title, :error,
        :formula1, :formula2, :ime_mode, :hide_drop_down
      )

      FORMULA_ATTRIBUTES = %i[formula1 formula2].freeze
      private_constant :FORMULA_ATTRIBUTES
      singleton_class.prepend(FormulaValues)
      include FormulaValues::With

      # Target cell or range sequence reference.
      attr_reader :sqref #: String?
      # Validation type (:list, :whole, :decimal, :date, :time, :text_length, :custom, :none).
      attr_reader :type #: (String | Symbol)?
      # Error alert icon style (:stop, :warning, :information).
      attr_reader :error_style #: (String | Symbol)?
      # Comparison operator (:between, :not_between, :equal, etc.).
      attr_reader :operator #: (String | Symbol)?
      # Input prompt dialog title.
      attr_reader :prompt_title #: String?
      # Input prompt dialog body text.
      attr_reader :prompt #: String?
      # Error alert dialog title.
      attr_reader :error_title #: String?
      # Error alert dialog message body.
      attr_reader :error #: String?
      # First validation formula or list expression.
      attr_reader :formula1 #: String?
      # Second validation formula expression (for `between` / `not_between`).
      attr_reader :formula2 #: String?
      # IME composition mode (:no_control, :off, :on, :disabled, :hiragana, etc.).
      attr_reader :ime_mode #: (String | Symbol)?

      #: (?sqref: String?, ?type: (String | Symbol)?, ?error_style: (String | Symbol)?, ?operator: (String | Symbol)?, ?allow_blank: bool?, ?show_input_message: bool?, ?show_error_message: bool?, ?prompt_title: String?, ?prompt: String?, ?error_title: String?, ?error: String?, ?formula1: String?, ?formula2: String?, ?ime_mode: (String | Symbol)?, ?hide_drop_down: bool?) -> void
      def initialize(sqref: nil, type: nil, error_style: nil, operator: nil, allow_blank: nil, show_input_message: nil, show_error_message: nil, prompt_title: nil, prompt: nil, error_title: nil, error: nil, formula1: nil, formula2: nil, ime_mode: nil, hide_drop_down: nil)
        @sqref = sqref
        @type = Enums.from_xml(:data_validation_type, type)
        @error_style = Enums.from_xml(:data_validation_error_style, error_style)
        @operator = Enums.from_xml(:data_validation_operator, operator)
        @allow_blank = allow_blank
        @show_input_message = show_input_message
        @show_error_message = show_error_message
        @prompt_title = prompt_title
        @prompt = prompt
        @error_title = error_title
        @error = error
        @formula1 = formula1
        @formula2 = formula2
        @ime_mode = Enums.from_xml(:data_validation_ime_mode, ime_mode)
        @hide_drop_down = hide_drop_down
        freeze
      end

      # Returns whether blank cells are allowed in validation.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def allow_blank?
        @allow_blank ? true : false
      end

      # Returns whether the input message prompt is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_input_message?
        @show_input_message ? true : false
      end

      # Returns whether the error alert message is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_error_message?
        @show_error_message ? true : false
      end

      # Returns whether in-cell list dropdown arrows are suppressed (`showDropDown="1"` in OOXML).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hide_drop_down?
        @hide_drop_down ? true : false
      end
    end
  end
end
