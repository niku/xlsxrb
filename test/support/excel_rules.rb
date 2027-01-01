# frozen_string_literal: true

require "rexml/document"
require "stringio"

# Checks an XLSX package for rules that Excel enforces but the ECMA-376 schemas do not express,
# such as index ranges, relationships between parts, and pivot table consistency. A file that
# breaks one of them can pass schema validation and still make Excel repair it or crash.
module ExcelRules
  Violation = Data.define(:rule, :part, :message) do
    def to_s = "#{rule} #{part}: #{message}"
  end

  BUILTIN_TABLE_STYLE = /\ATableStyle(Light([1-9]|1\d|2[01])|Medium([1-9]|1\d|2[0-8])|Dark([1-9]|1[01]))\z/
  BUILTIN_PIVOT_STYLE = /\APivotStyle(Light|Medium|Dark)([1-9]|1\d|2[0-8])\z/

  # Package parts keyed by name. OPC compares part names case-insensitively, so lookups ignore case.
  class PartNames
    def initialize(parts)
      @parts = parts
      @by_lower = parts.keys.to_h { |name| [name.downcase, name] }
    end

    def keys = @parts.keys
    def key?(name) = @by_lower.key?(name.downcase)
    def [](name) = @parts[@by_lower[name.downcase]]
    def fetch(name) = self[name] || raise(KeyError, "part not found: #{name}")
  end

  module_function

  # Returns the violations found in the XLSX bytes +data+.
  def check(data)
    parts = PartNames.new(Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_all)
    docs = Hash.new { |cache, name| cache[name] = REXML::Document.new(parts.fetch(name)) }
    [
      duplicate_entries(data),
      relationship_targets(parts, docs),
      content_types(parts, docs),
      style_references(parts, docs),
      pivot_tables(parts, docs),
      style_names(parts, docs),
      comment_notes(parts, docs),
      comment_authors(parts, docs),
      threaded_comment_persons(parts, docs),
      workbook_sheets(parts, docs),
      shared_string_references(parts, docs),
      table_integrity(parts, docs),
      table_geometry_integrity(parts, docs),
      defined_name_integrity(parts, docs),
      custom_property_names(parts, docs),
      merged_cells(parts, docs),
      drawing_anchors(parts, docs),
      chart_axes(parts, docs),
      chart_band_formats(parts, docs),
      text_lengths(parts, docs)
    ].flatten
  end

  # Each part is stored once: Excel rejects a package with two entries of the same name.
  def duplicate_entries(data)
    names = central_directory_names(data)
    names.tally.select { |_, count| count > 1 }.map { |name, count| Violation.new(:duplicate_entry, name, "stored #{count} times") }
  end

  # Every internal relationship points to a part that exists.
  def relationship_targets(parts, docs)
    parts.keys.grep(%r{(\A|/)_rels/[^/]*\.rels\z}).flat_map do |rels|
      source_dir = File.dirname(rels, 2)
      elements(docs[rels], "Relationship").filter_map do |rel|
        next if rel.attributes["TargetMode"] == "External"
        # The link of a drawing object to a place in the workbook has no part.
        next if rel.attributes["Type"].end_with?("/hyperlink") && rel.attributes["Target"].start_with?("#")

        target = resolve(source_dir, rel.attributes["Target"])
        Violation.new(:relationship_target, rels, "#{rel.attributes["Id"]} points to missing #{target}") unless parts.key?(target)
      end
    end
  end

  # Every part has a content type, by Override or by the Default for its extension.
  def content_types(parts, docs)
    return [Violation.new(:content_type, "[Content_Types].xml", "is missing")] unless parts.key?("[Content_Types].xml")

    types = docs["[Content_Types].xml"]
    defaults = elements(types, "Default").map { |d| d.attributes["Extension"].downcase }
    overrides = elements(types, "Override").map { |o| o.attributes["PartName"].delete_prefix("/").downcase }
    parts.keys.reject { |name| name.casecmp?("[Content_Types].xml") || overrides.include?(name.downcase) || defaults.include?(name[%r{\.([^./]+)\z}, 1].to_s.downcase) }
         .map { |name| Violation.new(:content_type, name, "has no content type") }
  end

  # Style indexes stay within the lists they point into.
  def style_references(parts, docs)
    return [] unless parts.key?("xl/styles.xml")

    styles = docs["xl/styles.xml"]
    count = ->(list, item) { elements(styles, list).first&.then { |l| l.elements.to_a.count { |e| e.name == item } } || 0 }
    fonts = count.call("fonts", "font")
    fills = count.call("fills", "fill")
    borders = count.call("borders", "border")
    style_xfs = count.call("cellStyleXfs", "xf")
    cell_xfs = count.call("cellXfs", "xf")
    dxfs = count.call("dxfs", "dxf")
    custom_formats = elements(styles, "numFmt").map { |f| f.attributes["numFmtId"].to_i }
    violations = []
    check_index = lambda do |part, what, value, limit|
      violations << Violation.new(:style_index, part, "#{what} #{value} is outside 0...#{limit}") if value && value.to_i >= limit
    end
    %w[cellXfs cellStyleXfs].each do |list|
      list_node = elements(styles, list).first
      xfs = list_node ? list_node.elements.to_a : []
      xfs.each_with_index do |xf, i|
        at = "#{list}[#{i}]"
        check_index.call("xl/styles.xml", "#{at} fontId", xf.attributes["fontId"], fonts)
        check_index.call("xl/styles.xml", "#{at} fillId", xf.attributes["fillId"], fills)
        check_index.call("xl/styles.xml", "#{at} borderId", xf.attributes["borderId"], borders)
        check_index.call("xl/styles.xml", "#{at} xfId", xf.attributes["xfId"], style_xfs) if list == "cellXfs"
        format_id = xf.attributes["numFmtId"].to_i
        violations << Violation.new(:style_index, "xl/styles.xml", "#{at} numFmtId #{format_id} is not defined") if format_id >= 164 && !custom_formats.include?(format_id)
      end
    end
    elements(styles, "cellStyle").each { |cs| check_index.call("xl/styles.xml", "cellStyle #{cs.attributes["name"].inspect} xfId", cs.attributes["xfId"], style_xfs) }
    parts.keys.grep(%r{\Axl/worksheets/[^/]+\.xml\z}).each do |sheet|
      xml = parts[sheet]
      xml.scan(/<c [^>]*?\bs="(\d+)"/) { |(s)| check_index.call(sheet, "cell style", s, cell_xfs) }
      xml.scan(/<(?:row|col) [^>]*?\b(?:s|style)="(\d+)"/) { |(s)| check_index.call(sheet, "row or column style", s, cell_xfs) }
      xml.scan(/\bdxfId="(\d+)"/) { |(d)| check_index.call(sheet, "dxfId", d, dxfs) }
    end
    violations.uniq
  end

  # Pivot table field lists agree with their cache and with Excel's subtotal rules.
  def pivot_tables(parts, docs)
    parts.keys.grep(%r{\Axl/pivotTables/[^/]+\.xml\z}).flat_map do |part|
      table = docs[part]
      cache_fields = pivot_cache_fields(part, parts, docs)
      fields = elements(table, "pivotField")
      violations = []
      pivot_fields = elements(table, "pivotFields").first
      declared = pivot_fields && pivot_fields.attributes["count"]&.to_i
      violations << Violation.new(:pivot_fields, part, "pivotFields count #{declared} but #{fields.size} pivotField") if declared && declared != fields.size
      violations << Violation.new(:pivot_fields, part, "#{fields.size} pivotField but #{cache_fields.size} cacheField") if cache_fields && cache_fields.size != fields.size
      axis_fields = %w[rowFields colFields].flat_map { |list| elements(table, list).flat_map { |l| elements(l, "field").map { |f| f.attributes["x"].to_i } } }.reject(&:negative?)
      axis_fields.each do |index|
        field = fields[index]
        violations << Violation.new(:pivot_axis_items, part, "row or column field #{index} has no <items>") if field && elements(field, "items").empty?
      end
      fields.each_with_index do |field, index|
        items_list = elements(field, "items").first or next
        items = elements(items_list, "item")
        declared_items = items_list.attributes["count"]&.to_i
        violations << Violation.new(:pivot_items, part, "field #{index} items count #{declared_items} but #{items.size} item") if declared_items && declared_items != items.size
        violations << Violation.new(:pivot_default_subtotal, part, "field #{index} has defaultSubtotal=\"0\" and a default item") if field.attributes["defaultSubtotal"] == "0" && items.any? { |i| i.attributes["t"] == "default" }
        shared = cache_fields && cache_fields[index]
        next unless shared

        too_far = items.map { |i| i.attributes["x"] }.compact.map(&:to_i).select { |x| x >= shared }
        violations << Violation.new(:pivot_items, part, "field #{index} items #{too_far.inspect} are outside its #{shared} shared items") unless too_far.empty?
      end
      violations
    end
  end

  # Table and pivot table style names are built in or defined in styles.xml.
  def style_names(parts, docs)
    custom = parts.key?("xl/styles.xml") ? elements(docs["xl/styles.xml"], "tableStyle").map { |s| s.attributes["name"] } : []
    checks = { %r{\Axl/tables/[^/]+\.xml\z} => ["tableStyleInfo", BUILTIN_TABLE_STYLE], %r{\Axl/pivotTables/[^/]+\.xml\z} => ["pivotTableStyleInfo", BUILTIN_PIVOT_STYLE] }
    checks.flat_map do |pattern, (element, builtin)|
      parts.keys.grep(pattern).flat_map do |part|
        elements(docs[part], element).filter_map do |info|
          name = info.attributes["name"]
          next if name.nil? || name.match?(builtin) || custom.include?(name)

          Violation.new(:style_name, part, "#{element} name #{name.inspect} is neither built in nor defined")
        end
      end
    end
  end

  # Each comment has a note shape in the sheet's legacy VML drawing at the same cell.
  def comment_notes(parts, docs)
    parts.keys.grep(%r{\Axl/worksheets/_rels/[^/]+\.rels\z}).flat_map do |rels|
      rel_els = elements(docs[rels], "Relationship")
      by_id = rel_els.to_h { |r| [r.attributes["Id"], resolve("xl/worksheets", r.attributes["Target"])] }
      comments_rel = rel_els.find { |r| r.attributes["Type"].end_with?("/comments") }
      comments = comments_rel && resolve("xl/worksheets", comments_rel.attributes["Target"])
      next [] unless comments && parts.key?(comments)

      sheet_part = rels.sub(%r{_rels/([^/]+)\.rels\z}, '\1')
      legacy_el = parts.key?(sheet_part) ? elements(docs[sheet_part], "legacyDrawing").first : nil
      legacy_rid = legacy_el&.attributes&.[]("r:id") || legacy_el&.attributes&.[]("id")
      vml = if legacy_rid
              by_id[legacy_rid]
            else
              vml_rel = rel_els.find { |r| r.attributes["Type"].end_with?("/vmlDrawing") }
              vml_rel && resolve("xl/worksheets", vml_rel.attributes["Target"])
            end
      next [Violation.new(:comment_notes, comments, "comments without a VML drawing")] unless vml && parts.key?(vml)

      notes = parts[vml].split("</v:shape>").filter_map do |shape|
        next unless shape.include?('ObjectType="Note"')

        row = shape[%r{<x:Row>\s*(\d+)\s*</x:Row>}, 1]
        col = shape[%r{<x:Column>\s*(\d+)\s*</x:Column>}, 1]
        "#{Xlsxrb.column_letter(col.to_i)}#{row.to_i + 1}" if row && col
      end
      elements(docs[comments], "comment").map { |c| c.attributes["ref"] }.reject { |ref| notes.include?(ref) }
                                         .map { |ref| Violation.new(:comment_notes, vml, "no note for comment #{ref}") }
    end
  end

  def pivot_cache_fields(pivot_part, parts, docs)
    rels = "#{File.dirname(pivot_part)}/_rels/#{File.basename(pivot_part)}.rels"
    return unless parts.key?(rels)

    target = elements(docs[rels], "Relationship").find { |r| r.attributes["Type"].end_with?("/pivotCacheDefinition") }
    cache = target && resolve(File.dirname(pivot_part), target.attributes["Target"])
    return unless cache && parts.key?(cache)

    elements(docs[cache], "cacheField").map { |f| elements(f, "sharedItems").first&.elements&.size.to_i }
  end

  CELL_TEXT_LIMIT = 32_767
  SHEET_NAME_LIMIT = 31
  FORBIDDEN_SHEET_CHARS = %r{[\\/?*\[\]:]}
  # A table name or a defined name starts with a letter, "_" or "\", and its ASCII characters are
  # letters, digits, "_", ".", "\" and "?".
  NAME_PATTERN = /\A(?:[A-Za-z_\\]|[^\x00-\x7F])(?:[A-Za-z0-9_.\\?]|[^\x00-\x7F])*\z/
  # Names Excel reads as a logical value or as the row, the column, or the cell of an R1C1 reference.
  RESERVED_NAME = /\A(?:true|false|r|c|rc)\z/i

  # Returns why Excel does not accept +name+ as a table name or a defined name, or nil if it does.
  # Excel opens a workbook whose defined name is an A1 cell reference; +cell_reference+ says whether that holds for this kind of name.
  def name_problem(name, cell_reference:)
    coords = Xlsxrb::Elements::Cell._parse_ref(name)
    a1 = !coords.nil? && Xlsxrb::Elements::Cell.valid_coordinates?(coords[0], coords[1])
    # A number that a "." follows is not a row or a column to Excel.
    row = name[/\AR(\d+)(?![\d.])/i, 1].to_i
    column = name[/\AR?C(\d+)(?![\d.])/i, 1].to_i
    r1c1 = row.between?(1, 1_048_576) || column.between?(1, 16_384)
    if !name.match?(NAME_PATTERN) || name.encode("UTF-16LE").bytesize > 510 || name.match?(RESERVED_NAME) then "is not a name Excel accepts"
    elsif a1 then ("must not resemble a cell reference" unless cell_reference)
    elsif r1c1 then "starts as an R1C1 reference does"
    end
  end

  # Comment authorId indexes must fall within <authors> in the same comments part.
  def comment_authors(parts, docs)
    parts.keys.grep(%r{\Axl/comments\d*\.xml\z}).flat_map do |part|
      authors_count = elements(docs[part], "author").size
      elements(docs[part], "comment").filter_map do |comment|
        author_id = comment.attributes["authorId"]&.to_i
        next if author_id && author_id >= 0 && author_id < authors_count

        Violation.new(:comment_author, part, "comment #{comment.attributes["ref"]} authorId #{author_id.inspect} is outside 0...#{authors_count}")
      end
    end
  end

  # Threaded comments must reference a personId declared in xl/persons/person.xml.
  def threaded_comment_persons(parts, docs)
    tc_parts = parts.keys.grep(%r{\Axl/threadedComments/[^/]+\.xml\z})
    return [] if tc_parts.empty?
    return [Violation.new(:threaded_comment_person, "xl/persons/person.xml", "is missing")] unless parts.key?("xl/persons/person.xml")

    person_ids = elements(docs["xl/persons/person.xml"], "person").map { |p| p.attributes["id"] }.compact
    tc_parts.flat_map do |part|
      elements(docs[part], "threadedComment").filter_map do |tc|
        pid = tc.attributes["personId"]
        next if pid && person_ids.include?(pid)

        Violation.new(:threaded_comment_person, part, "threadedComment #{tc.attributes["ref"]} references unknown personId #{pid.inspect}")
      end
    end
  end

  # Workbook sheet IDs and names must be unique and valid, and activeTab/firstSheet must be in bounds.
  def workbook_sheets(parts, docs)
    return [] unless parts.key?("xl/workbook.xml")

    wb = docs["xl/workbook.xml"]
    sheets = elements(wb, "sheet")
    violations = []

    seen_ids = {}
    seen_names = {}
    sheets.each do |sheet|
      id = sheet.attributes["sheetId"]
      name = sheet.attributes["name"].to_s
      if id && seen_ids.key?(id)
        violations << Violation.new(:workbook_sheet, "xl/workbook.xml", "duplicate sheetId #{id.inspect}")
      elsif id
        seen_ids[id] = true
      end

      if name.empty? || name.match?(FORBIDDEN_SHEET_CHARS) || name.start_with?("'") || name.end_with?("'")
        violations << Violation.new(:workbook_sheet, "xl/workbook.xml", "invalid sheet name #{name.inspect}")
      elsif seen_names.key?(Xlsxrb::DslHelpers.excel_name_key(name))
        violations << Violation.new(:workbook_sheet, "xl/workbook.xml", "duplicate sheet name #{name.inspect} (case-insensitive)")
      else
        seen_names[Xlsxrb::DslHelpers.excel_name_key(name)] = true
      end
    end

    elements(wb, "workbookView").each do |view|
      %w[activeTab firstSheet].each do |attr|
        raw = view.attributes[attr]
        next if raw.nil?

        idx = raw.to_i
        violations << Violation.new(:workbook_sheet, "xl/workbook.xml", "#{attr} #{idx} is outside 0...#{sheets.size}") if idx.negative? || idx >= sheets.size
      end
    end

    violations
  end

  # Shared string cell indexes (t="s") must fall within xl/sharedStrings.xml, and uniqueCount must match <si>.
  def shared_string_references(parts, docs)
    violations = []
    si_count = nil
    if parts.key?("xl/sharedStrings.xml")
      sst_doc = docs["xl/sharedStrings.xml"]
      si_count = elements(sst_doc, "si").size
      sst = elements(sst_doc, "sst").first
      declared_unique = sst&.attributes&.[]("uniqueCount")
      violations << Violation.new(:shared_string_reference, "xl/sharedStrings.xml", "sst uniqueCount #{declared_unique} but #{si_count} <si>") if declared_unique && declared_unique.to_i != si_count
    end

    parts.keys.grep(%r{\Axl/worksheets/[^/]+\.xml\z}).each do |sheet|
      xml = parts[sheet]
      xml.scan(%r{<c\b([^>]*?)(?<!/)>(?:\s*<f\b[^>]*(?:/>|>[^<]*</f>))?\s*<v>(\d+)</v>\s*</c>}m) do |attrs, idx_str|
        next unless attrs.match?(/(?:\A|\s)t="s"(?:\s|\z)/)

        ref = attrs[/\br="([^"]+)"/, 1] || "?"
        if si_count.nil?
          violations << Violation.new(:shared_string_reference, sheet, "cell #{ref} uses t=\"s\" without xl/sharedStrings.xml")
          break
        end

        idx = idx_str.to_i
        violations << Violation.new(:shared_string_reference, sheet, "cell #{ref} shared string index #{idx} is outside 0...#{si_count}") if idx >= si_count
      end
    end

    violations
  end

  # Tables must have globally unique ids and names, matching column counts, and unique non-empty column names.
  def table_integrity(parts, docs)
    violations = []
    seen_ids = {}
    seen_names = {}
    seen_display_names = {}

    parts.keys.grep(%r{\Axl/tables/[^/]+\.xml\z}).each do |part|
      table = elements(docs[part], "table").first or next
      id = table.attributes["id"]
      name = table.attributes["name"].to_s
      display_name = table.attributes["displayName"].to_s
      ref = table.attributes["ref"].to_s

      if id && seen_ids.key?(id)
        violations << Violation.new(:table_integrity, part, "duplicate table id #{id.inspect}")
      elsif id
        seen_ids[id] = part
      end

      [[:name, name, seen_names], [:displayName, display_name, seen_display_names]].each do |label, val, seen|
        if (problem = name_problem(val, cell_reference: false))
          violations << Violation.new(:table_integrity, part, "table #{label} #{val.inspect} #{problem}")
        elsif seen.key?(Xlsxrb::DslHelpers.excel_name_key(val))
          violations << Violation.new(:table_integrity, part, "duplicate table #{label} #{val.inspect}")
        else
          seen[Xlsxrb::DslHelpers.excel_name_key(val)] = part
        end
      end

      cols_parent = elements(table, "tableColumns").first
      cols = cols_parent ? elements(cols_parent, "tableColumn") : []
      declared = cols_parent&.attributes&.[]("count")
      declared = declared&.to_i
      violations << Violation.new(:table_integrity, part, "tableColumns count #{declared} but #{cols.size} tableColumn") if declared && declared != cols.size

      if (bounds = parse_range(ref))
        ref_width = bounds[2] - bounds[0] + 1
        violations << Violation.new(:table_integrity, part, "ref #{ref.inspect} has #{ref_width} columns but #{cols.size} tableColumn") if ref_width != cols.size
      end

      col_names = {}
      cols.each do |col|
        cname = col.attributes["name"].to_s
        if cname.empty?
          violations << Violation.new(:table_integrity, part, "empty tableColumn name")
        elsif col_names.key?(Xlsxrb::DslHelpers.excel_name_key(cname))
          violations << Violation.new(:table_integrity, part, "duplicate tableColumn name #{cname.inspect}")
        else
          col_names[Xlsxrb::DslHelpers.excel_name_key(cname)] = true
        end
        # Excel shows a reference to the row of a formula as [@Name] and stores it as
        # Table[[#This Row],[Name]]. It does not open a file that holds the short form.
        %w[calculatedColumnFormula totalsRowFormula].each do |tag|
          formula = elements(col, tag).first&.text.to_s.gsub(/"(?:[^"]|"")*"/, "")
          violations << Violation.new(:table_integrity, part, "#{tag} of #{cname.inspect} holds the short form of a row reference") if formula.include?("[@")
        end
      end
    end

    violations
  end

  # Tables on the same worksheet must not overlap each other or intersect any merged cell range.
  def table_geometry_integrity(parts, docs)
    violations = []
    parts.keys.grep(%r{\Axl/worksheets/([^/]+\.xml)\z}).each do |sheet|
      rels_path = "xl/worksheets/_rels/#{File.basename(sheet)}.rels"
      next unless parts.key?(rels_path)

      sheet_dir = File.dirname(sheet)
      table_refs = []
      elements(docs.fetch(rels_path), "Relationship").each do |rel|
        target = rel.attributes["Target"].to_s
        next unless target.include?("tables/")

        table_part = resolve(sheet_dir, target)
        next unless parts.key?(table_part)

        table_el = elements(docs.fetch(table_part), "table").first or next
        ref = table_el.attributes["ref"].to_s
        bounds = parse_range(ref) or next
        table_refs.each do |prev_ref, prev_bounds|
          next if bounds[2] < prev_bounds[0] || bounds[0] > prev_bounds[2] || bounds[3] < prev_bounds[1] || bounds[1] > prev_bounds[3]

          violations << Violation.new(:table_geometry, sheet, "overlapping table ranges #{prev_ref} and #{ref}")
        end
        table_refs << [ref, bounds]
      end
      next if table_refs.empty?

      elements(docs[sheet], "mergeCell").each do |mc|
        mref = mc.attributes["ref"].to_s
        mbounds = parse_range(mref) or next
        table_refs.each do |tref, tbounds|
          next if mbounds[2] < tbounds[0] || mbounds[0] > tbounds[2] || mbounds[3] < tbounds[1] || mbounds[1] > tbounds[3]

          violations << Violation.new(:table_geometry, sheet, "table range #{tref} overlaps merged cell range #{mref}")
        end
      end
    end
    violations
  end

  # Defined names must be names Excel accepts and must not collide with table names.
  def defined_name_integrity(parts, docs)
    return [] unless parts.key?("xl/workbook.xml")

    table_names = {}
    parts.keys.grep(%r{\Axl/tables/[^/]+\.xml\z}).each do |part|
      table = elements(docs[part], "table").first or next
      %w[name displayName].each do |attr|
        val = table.attributes[attr].to_s
        table_names[Xlsxrb::DslHelpers.excel_name_key(val)] = val unless val.empty?
      end
    end

    violations = []
    elements(docs.fetch("xl/workbook.xml"), "definedName").each do |dn|
      name = dn.attributes["name"].to_s
      if (problem = name_problem(name, cell_reference: true))
        violations << Violation.new(:defined_name_integrity, "xl/workbook.xml", "definedName #{name.inspect} #{problem}")
      elsif table_names.key?(Xlsxrb::DslHelpers.excel_name_key(name))
        violations << Violation.new(:defined_name_integrity, "xl/workbook.xml", "definedName #{name.inspect} collides with table name #{table_names[Xlsxrb::DslHelpers.excel_name_key(name)].inspect}")
      end
    end
    violations
  end

  # Custom property names are unique without regard to letter case: Excel takes names that differ
  # only by case for one name and does not open a workbook that holds both.
  def custom_property_names(parts, docs)
    return [] unless parts.key?("docProps/custom.xml")

    names = elements(docs["docProps/custom.xml"], "property").map { |property| property.attributes["name"].to_s }
    names.group_by(&:downcase).values.select { |group| group.size > 1 }.map do |group|
      Violation.new(:custom_property_names, "docProps/custom.xml", "names that Excel takes for one: #{group.map(&:inspect).join(", ")}")
    end
  end

  # Merged cell ranges on each worksheet must have valid bounds and must not overlap each other.
  def merged_cells(parts, docs)
    parts.keys.grep(%r{\Axl/worksheets/[^/]+\.xml\z}).flat_map do |sheet|
      ranges = []
      violations = []
      elements(docs[sheet], "mergeCell").each do |mc|
        ref = mc.attributes["ref"].to_s
        bounds = parse_range(ref)
        if bounds.nil? || bounds[0] > bounds[2] || bounds[1] > bounds[3]
          violations << Violation.new(:merged_cell, sheet, "invalid merged cell range #{ref.inspect}")
          next
        end
        ranges.each do |prev_ref, (c1, r1, c2, r2)|
          next if bounds[2] < c1 || bounds[0] > c2 || bounds[3] < r1 || bounds[1] > r2

          violations << Violation.new(:merged_cell, sheet, "overlapping merged ranges #{prev_ref} and #{ref}")
        end
        ranges << [ref, bounds]
      end
      violations
    end
  end

  # Two-cell drawing anchors must have non-negative coordinates with from <= to.
  def drawing_anchors(parts, docs)
    parts.keys.grep(%r{\Axl/drawings/[^/]+\.xml\z}).flat_map do |part|
      elements(docs[part], "twoCellAnchor").filter_map do |anchor|
        from_el = elements(anchor, "from").first
        to_el = elements(anchor, "to").first
        next unless from_el && to_el

        fc = elements(from_el, "col").first&.text&.to_i
        fr = elements(from_el, "row").first&.text&.to_i
        tc = elements(to_el, "col").first&.text&.to_i
        tr = elements(to_el, "row").first&.text&.to_i
        next unless fc && fr && tc && tr

        next if fc >= 0 && fr >= 0 && tc >= fc && tr >= fr

        Violation.new(:drawing_anchor, part, "invalid twoCellAnchor bounds (#{fc},#{fr}) -> (#{tc},#{tr})")
      end
    end
  end

  # Every axis a chart uses is in the plot area under an id of its own, every axis there is used, and a surface or contour chart has a series axis:
  # Excel does not open a workbook that breaks this.
  def chart_axes(parts, docs)
    parts.keys.grep(%r{\Axl/charts/chart\d+\.xml\z}).flat_map do |part|
      plot = elements(docs[part], "plotArea").first
      next [] unless plot

      axes, others = plot.elements.to_a.partition { |node| node.name.end_with?("Ax") }
      defined = axes.map { |axis| [axis.name, axis.elements.to_a.find { |node| node.name == "axId" }.attributes["val"]] }
      charts = others.select { |node| node.name.end_with?("Chart") }
      used_in_part = charts.flat_map { |chart| chart.elements.to_a.select { |node| node.name == "axId" }.map { |node| node.attributes["val"] } }
      unused = (defined.map(&:last) - used_in_part).map { |id| Violation.new(:chart_axes, part, "no chart uses the axis #{id}") }
      unused + charts.flat_map do |chart|
        used = chart.elements.to_a.select { |node| node.name == "axId" }.map { |node| node.attributes["val"] }
        missing = (used - defined.map(&:last)).map { |id| Violation.new(:chart_axes, part, "#{chart.name} uses the axis #{id}, which is not in the chart") }
        missing += defined.map(&:last).tally.select { |_, count| count > 1 }.keys.map { |id| Violation.new(:chart_axes, part, "more than one axis has the id #{id}") }
        next missing unless %w[surfaceChart surface3DChart].include?(chart.name) && defined.none? { |name, id| name == "serAx" && used.include?(id) }

        [*missing, Violation.new(:chart_axes, part, "#{chart.name} has no series axis")]
      end
    end
  end

  # A chart with band formats has a series with numbers, if any of its series has values. An empty cache is enough.
  # Excel quits when it opens a workbook that breaks this.
  def chart_band_formats(parts, docs)
    parts.keys.grep(%r{\Axl/charts/chart\d+\.xml\z}).filter_map do |part|
      next if elements(docs[part], "bandFmt").empty?

      values = elements(docs[part], "val")
      next if values.empty? || values.any? { |node| (elements(node, "numCache") + elements(node, "numLit")).any? }

      Violation.new(:chart_band_formats, part, "has band formats, and no series has a numCache")
    end
  end

  def parse_range(ref)
    m = ref.match(/\A([A-Z]+)(\d+):([A-Z]+)(\d+)\z/)
    return nil unless m

    [Xlsxrb.column_index(m[1]), m[2].to_i, Xlsxrb.column_index(m[3]), m[4].to_i]
  end

  # Cell text and sheet names are within Excel's limits, counted in UTF-16 code units as
  # Excel counts them (ADR 0011). Excel repairs a file with a longer one.
  def text_lengths(parts, docs)
    too_long = lambda do |part, text, limit, what|
      length = Xlsxrb::Ooxml::Utils.utf16_length(Xlsxrb::Ooxml::XmlBuilder.unescape(text))
      Violation.new(:text_length, part, "#{what} has #{length} UTF-16 code units, over #{limit}") if length > limit
    end
    names = parts.key?("xl/workbook.xml") ? elements(docs["xl/workbook.xml"], "sheet").map { |sheet| sheet.attributes["name"].to_s } : []
    shared = parts.key?("xl/sharedStrings.xml") ? elements(docs["xl/sharedStrings.xml"], "si") : []
    inline = parts.keys.grep(%r{\Axl/worksheets/[^/]+\.xml\z}).flat_map { |sheet| elements(docs[sheet], "is").map { |is| [sheet, is] } }
    [
      names.filter_map { |name| too_long.call("xl/workbook.xml", name, SHEET_NAME_LIMIT, "a sheet name") },
      shared.each_with_index.filter_map { |si, i| too_long.call("xl/sharedStrings.xml", run_text(si), CELL_TEXT_LIMIT, "shared string #{i}") },
      inline.filter_map { |sheet, is| too_long.call(sheet, run_text(is), CELL_TEXT_LIMIT, "an inline string") }
    ]
  end

  # The text of a string item: its t elements, except phonetic runs (rPh).
  def run_text(node)
    elements(node, "t").reject { |t| t.parent&.name == "rPh" }.map { |t| t.text.to_s }.join
  end

  def elements(node, name)
    REXML::XPath.match(node, ".//*[local-name()='#{name}']")
  end

  def resolve(source_dir, target)
    return target.delete_prefix("/") if target.start_with?("/")

    parts = (source_dir.empty? || source_dir == "." ? [] : source_dir.split("/"))
    target.split("/").each { |segment| segment == ".." ? parts.pop : parts << segment }
    parts.join("/")
  end

  # Entry names from the central directory, duplicates included (ZipReader keeps the last one).
  def central_directory_names(data)
    data = data.b
    eocd = data.rindex("PK\x05\x06".b) or return []
    count, size, offset = data.byteslice(eocd + 10, 10).unpack("vVV")
    return [] if [count, size, offset].intersect?([0xFFFF, 0xFFFFFFFF])

    pos = offset
    Array.new(count) do
      name_length, extra_length, comment_length = data.byteslice(pos + 28, 6).unpack("vvv")
      name = data.byteslice(pos + 46, name_length).force_encoding("UTF-8")
      pos += 46 + name_length + extra_length + comment_length
      name
    end
  end
end
