# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Conversion between the units a caller gives the numbers of a drawing or a chart in
    # (points, percent, degrees) and the units DrawingML stores them in (EMU, thousandths
    # of a percent, 60,000ths of a degree).
    #
    # @api private
    module DrawingUnits
      # How many DrawingML units make one point, one percent, and one degree.
      PER_UNIT = { points: 12_700, percent: 1_000, degrees: 60_000 }.freeze

      # Returns a number of points, percent, or degrees as the Integer DrawingML stores.
      #
      # @param value [Integer, Float] The number in +unit+.
      # @param unit [Symbol] +:points+, +:percent+, or +:degrees+.
      # @param turn [Integer, nil] For an angle that is stored from 0 up to a full turn, the
      #   size of a turn in the stored unit: -90 degrees is then stored as 270 degrees.
      # @return [Integer]
      #: (Integer | Float value, Symbol unit, ?Integer? turn) -> Integer
      def self.to_ooxml(value, unit, turn = nil)
        number = (value * PER_UNIT.fetch(unit)).round
        turn ? number % turn : number
      end

      # Returns a number DrawingML stores as a Float of points, percent, or degrees, and a
      # value that is not a number as it is.
      #
      # @param value [Object] The stored number, or what a file held in its place.
      # @param unit [Symbol] +:points+, +:percent+, or +:degrees+.
      # @return [Object]
      #: (untyped value, Symbol unit) -> untyped
      def self.from_ooxml(value, unit)
        value.is_a?(Numeric) ? value.fdiv(PER_UNIT.fetch(unit)) : value
      end
    end
  end
end
