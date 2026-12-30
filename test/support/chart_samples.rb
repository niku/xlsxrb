# frozen_string_literal: true

# Values for every keyword of the parts of a chart, made from the table that says what the parts take.
module ChartSamples
  PARTS = Xlsxrb::DslHelpers.const_get(:CHART_PARTS)
  LISTS = Xlsxrb::DslHelpers.const_get(:CHART_LISTS)

  module_function

  # Yields each part that a chart can have, with its kind, its path as DslHelpers.chart_members takes it, and what
  # puts a Hash of its keywords in the keywords of a chart.
  def each_part(kind = :chart, path = [], place = ->(given) { given }, &)
    yield kind, path, place
    PARTS.fetch(kind).fetch(:parts).each do |key, inner|
      list = LISTS.key?(key)
      each_part(inner, [*path, list ? [key] : key], ->(given) { place.call({ key => list ? [given] : given }) }, &)
    end
  end

  # Returns a value of the keyword +key+ of a part, which differs from that of the next +seed+: a part is its
  # value object, or a Hash of its keywords with +plain+.
  def value(kind, key, seed, plain: false)
    spec = PARTS.fetch(kind)
    return drawing(spec, key, seed, plain) if %i[line fill].include?(key)

    inner = spec.fetch(:parts)[key]
    unless inner
      held = plain_value(spec.fetch(:values).fetch(key), seed)
      return plain && held.is_a?(Xlsxrb::Elements::MetadataRecord) ? held.to_h : held
    end

    part = part(inner, seed, plain: plain)
    LISTS.key?(key) ? [part] : part
  end

  # Returns a part with one of its keywords, or none for a part that has none that can be written.
  def part(kind, seed, plain: false)
    keywords = PARTS.fetch(kind).fetch(:keys).first(1).to_h { |key| [key, value(kind, key, seed, plain: plain)] }.compact
    plain ? keywords : Xlsxrb::Elements.const_get(PARTS.fetch(kind).fetch(:class)).new(**keywords)
  end

  def drawing(spec, key, seed, plain)
    return if spec.fetch(key).empty?

    keywords = { color: format("%06X", seed) }
    return keywords if plain

    (key == :line ? Xlsxrb::Elements::DrawingLine : Xlsxrb::Elements::DrawingFill).new(**keywords)
  end

  def plain_value(type, seed)
    case type
    when Hash then Xlsxrb::Elements::Enums.symbols_for(type.fetch(:enum)).then { |symbols| symbols[seed % symbols.size] }
    when :number, :degrees, :title_size then seed + 0.5
    when :boolean then seed.even?
    when :string, :text, :reference, :series_name then "v#{seed}"
    when :number_format then Xlsxrb::Elements::ChartNumberFormat.new(format_code: "0.#{"0" * seed}")
    when :indexes then [seed]
    when :cache then ["v#{seed}"]
    when :date then :date
    when :numbers then :number
    else seed
    end
  end
end
