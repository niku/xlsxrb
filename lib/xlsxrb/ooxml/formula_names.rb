# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Ooxml
    # Spells the functions and references of a formula as a file holds them, and the functions and
    # parameters of one that is read as Excel shows them (ADR 0049).
    #
    # Excel stores a function that was added after the file format, such as XLOOKUP, with a prefix
    # (_xlfn.XLOOKUP) and shows it without. A file that holds XLOOKUP as it is shown gives #NAME?,
    # and one that holds FILTER or SORT so does not open. The same is true of a reference to a
    # spilled range, which Excel shows as A1# and stores as _xlfn.ANCHORARRAY(A1), and of one to the
    # row of the formula, shown as Sales[@Qty] and stored as Sales[[#This Row],[Qty]].
    module FormulaNames
      # The functions that take the prefix "_xlfn.". Excel stores ECMA.CEILING, ISO.CEILING,
      # NETWORKDAYS.INTL, and WORKDAY.INTL without one.
      PREFIXED = Ractor.make_shareable(%w[
        ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE
        BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE
        CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT
        CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ENCODEURL
        ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE
        FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY
        FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS
        HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA
        ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT
        MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION
        PERCENTILE.EXC PERCENTILE.INC PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI
        POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE
        REGEXTEST RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST
        T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW
        TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS
        WRAPROWS XLOOKUP XMATCH XOR Z.TEST
      ].to_h { |name| [name, "_xlfn.#{name}"] }.merge("FILTER" => "_xlfn._xlws.FILTER", "SORT" => "_xlfn._xlws.SORT"))
      private_constant :PREFIXED

      # The functions by the names that a file holds.
      SHOWN = Ractor.make_shareable(PREFIXED.to_h { |name, stored| [stored.upcase, name] })
      # What begins every prefix that a file holds.
      PREFIX = "_xl"
      # What a formula has that takes parameters, or the name of a function without a call.
      PARAMETERS = /_xl(?:pm|op|eta)\.|LET|LAMBDA/i
      private_constant :SHOWN, :PREFIX, :PARAMETERS

      # The functions that take a function, and those that are often given to them by name alone.
      TAKES_FUNCTION = %w[BYCOL BYROW MAKEARRAY MAP REDUCE SCAN].freeze
      GIVEN_BY_NAME = %w[AVERAGE COUNT COUNTA MAX MEDIAN MIN PRODUCT SUM].freeze
      private_constant :TAKES_FUNCTION, :GIVEN_BY_NAME

      # The length up to which Excel takes a formula. A longer one is not read here, so that the time
      # it takes has a bound.
      MAX_LENGTH = 8192
      # How many parentheses in one another are read. Excel takes functions 64 deep.
      MAX_DEPTH = 128
      private_constant :MAX_LENGTH, :MAX_DEPTH

      # A String, a quoted sheet name, the brackets of a structured reference, a name, or one other character.
      # Brackets that are not closed are one token too: searched again from each "[", they would take a time
      # that grows with the square of their number.
      TOKEN = /"(?:[^"]|"")*+"|'(?:[^']|'')*+'|\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*+\])*+\]?+|[\p{L}_\\][\p{L}\p{N}_.\\?]*+|./m
      NAME = /\A[\p{L}_\\]/
      OPTIONAL_PARAMETER = /\A\[([\p{L}_][\p{L}\p{N}_.]*)\]\z/
      private_constant :TOKEN, :NAME, :OPTIONAL_PARAMETER

      # A String, the brackets of a structured reference, a cell or a name with its sheet, a quoted
      # sheet name, a number, or one other character.
      REFERENCE_TOKEN = /"(?:[^"]|"")*+"|\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*+\])*+\]?+|(?:(?:'(?:[^']|'')*+'|[\p{L}_\\][\p{L}\p{N}_.\\]*+)!)?\$?[\p{L}_\\][\p{L}\p{N}_.\\?$]*+|'(?:[^']|'')*+'|[\p{N}.]++|./m
      # A cell or a name, and a function with its arguments, which can stand before a "#".
      SPILLING = /[\p{L}\p{N}_.\\?]\z/
      LITERAL = /\A["\p{N}.]/
      private_constant :REFERENCE_TOKEN, :SPILLING, :LITERAL

      # A call in a formula: the name of its function, the positions of the tokens of each of its
      # arguments, and the names it declares, as the keys of a Hash.
      Call = Struct.new(:function, :arguments, :parameters)
      private_constant :Call

      class << self
        # Returns +formula+ with the prefixes that a file holds: "_xlfn." before a newer function,
        # and "_xlpm." before the names that LET and LAMBDA declare. References to a spilled range
        # and to the row of the formula get their stored form. A formula that has them already
        # is returned as it is, as is one without any of these.
        #: (String formula) -> String
        def to_file(formula)
          formula = Utils.utf8_text(formula)
          return formula if formula.length > MAX_LENGTH

          formula = DslHelpers.this_row_references(formula, "") if formula.include?("[@")
          formula = spilled_ranges(formula) if formula.include?("#")
          return formula unless newer_function?(formula)

          tokens = formula.scan(TOKEN) #: Array[String]
          names = {} #: Hash[Integer, String]
          calls_by_token = calls(tokens, names) or return formula
          tokens.each_with_index.map { |_token, index| names[index] || spelled(tokens, index, calls_by_token[index]) }.join
        end

        # Returns +formula+, as a file holds it, without the prefixes of the functions and parameters that
        # {to_file} gives them. A function that it does not know keeps its prefix, and so does a whole
        # formula that would be written as another one without them.
        #: (String formula) -> String
        def from_file(formula)
          return formula if !formula.include?(PREFIX) || formula.length > MAX_LENGTH

          tokens = formula.scan(TOKEN) #: Array[String]
          shown = tokens.each_with_index.map { |token, index| token.start_with?("_") ? shown(token, tokens[index + 1]) : token }.join
          return shown unless formula.match?(PARAMETERS) # A function alone gets the prefix that it had.

          to_file(shown).casecmp?(to_file(formula)) ? shown : formula
        end

        private

        #: (String token, String? following) -> String
        def shown(token, following)
          name = SHOWN[token.upcase] if following == "("
          name || token.sub(/\A_xl(?:pm|eta)\./, "").sub(/\A_xlop\.(.+)\z/m, '[\1]')
        end

        # Returns +formula+ with "_xlfn.ANCHORARRAY(A1)" in the place of "A1#", for a cell, a name, or
        # the call of a function. Any other "#", such as the one of an error value, stays.
        #: (String formula) -> String
        def spilled_ranges(formula)
          result = [] #: Array[String]
          open = [] #: Array[Integer?]
          called = nil #: Integer?
          formula.scan(REFERENCE_TOKEN) do |token|
            text = token.to_s
            before = result.last.to_s
            named = before.match?(SPILLING) && !before.match?(LITERAL)
            if text == "#" && (named || (called && before == ")"))
              reference = result.slice!((named ? -1 : called.to_i)..).to_a.join
              text = "_xlfn.ANCHORARRAY(#{reference})"
            end
            open << (named ? result.size - 1 : nil) if text == "("
            called = (open.pop if text == ")")
            result << text
          end
          result.join
        end

        # Tells whether a name before a "(" is one that takes a prefix. Nearly no formula has one, and
        # this is called for each formula of a sheet: it takes a twentieth of the time of a regular
        # expression with the names.
        #: (String formula) -> bool
        def newer_function?(formula)
          position = -1
          while (position = formula.byteindex("(", position + 1))
            start = position
            start -= 1 while start.positive? && name_byte?(formula.getbyte(start - 1))
            next if start == position

            name = formula.byteslice(start, position - start) #: String
            return true if PREFIXED.key?(name) || PREFIXED.key?(name.upcase)
          end
          false
        end

        #: (Integer byte) -> bool
        def name_byte?(byte)
          byte.between?(65, 122) || byte.between?(48, 57) || byte == 46
        end

        # Returns the calls around each token, the innermost last, and adds to +names+ the names
        # that are spelled by their position in a call. Returns nil for a formula with more calls in one
        # another than Excel takes, whose time would grow with the square of its length.
        #: (Array[String] tokens, Hash[Integer, String] names) -> Array[Array[Call]]?
        def calls(tokens, names)
          open = [] #: Array[Call]
          tokens.each_with_index.map do |token, index|
            argument = open.last.arguments.last unless open.empty?
            case token
            when "("
              return nil if open.size == MAX_DEPTH

              argument&.push(index)
              open += [Call.new((tokens[index - 1] if index.positive?).to_s.upcase.delete_prefix("_XLFN."), [[]], {})]
            when ")"
              finish(open.last, tokens, names) unless open.empty?
              open = open[0...-1] || []
            when "," then open.last&.arguments&.push([])
            else argument&.push(index) unless token.match?(/\A\s\z/)
            end
            open
          end
        end

        # Reads the arguments of a finished call that are names: the ones LET and LAMBDA declare,
        # and a function given by its name alone.
        #: (Call call, Array[String] tokens, Hash[Integer, String] names) -> void
        def finish(call, tokens, names)
          arguments = call.arguments
          declared = case call.function
                     when "LET" then arguments[0...-1].each_slice(2).map(&:first)
                     when "LAMBDA" then arguments[0...-1]
                     else return give_functions(call, tokens, names)
                     end
          declared.each do |positions|
            next unless positions.size == 1

            index = positions.first
            token = tokens[index]
            if (optional = token[OPTIONAL_PARAMETER, 1])
              names[index] = "_xlop.#{optional}"
              call.parameters[optional.downcase] = true
            elsif token.match?(NAME) && !token.start_with?("_xl")
              call.parameters[token.downcase] = true
            end
          end
        end

        #: (Call call, Array[String] tokens, Hash[Integer, String] names) -> void
        def give_functions(call, tokens, names)
          return unless TAKES_FUNCTION.include?(call.function)

          call.arguments.each do |positions|
            name = tokens[positions.first].upcase if positions.size == 1
            names[positions.first] = "_xleta.#{name}" if name && (PREFIXED.key?(name) || GIVEN_BY_NAME.include?(name))
          end
        end

        #: (Array[String] tokens, Integer index, Array[Call] calls) -> String
        def spelled(tokens, index, calls)
          token = tokens[index].to_s
          return token unless token.match?(NAME)

          if calls.any? { |call| call.parameters.key?(token.downcase) } && tokens[index + 1] != "!"
            "_xlpm.#{token}"
          elsif tokens[index + 1] == "("
            PREFIXED.fetch(token.upcase, token)
          else
            token
          end
        end
      end
    end
  end
end
