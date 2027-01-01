# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Ooxml
    class Writer
      # Mixin containing DrawingML, Chart, Shape, Comment, and VML XML generation logic.
      module DrawingXml
        # : (untyped drawing_parts) -> ::String
        def generate_drawing_xml(drawing_parts)
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("xdr:wsDr", { "xmlns:xdr": XDR_NS, "xmlns:a": A_NS, "xmlns:r": DOC_REL_NS }) do
              drawing_parts.each do |dp|
                case dp[:kind]
                when :pic
                  write_pic_anchor_xml(xml, dp)
                when :chart
                  write_chart_anchor_xml(xml, dp)
                when :sp
                  write_shape_anchor_xml(xml, dp)
                when :kept
                  dp[:moved] ? write_moved_anchor_xml(xml, dp) : xml.raw(dp[:anchor].to_xml(**dp.slice(:numbers, :written, :relationship_ids)))
                end
              end
            end
          end
        end

        # : (untyped rels_data) -> ::String
        def generate_drawing_rels(rels_data)
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("Relationships", { xmlns: REL_NS }) do
              rels_data.each_with_index do |rel, i|
                rel_type = case rel[:type]
                           when :image then "#{DOC_REL_NS}/image"
                           when :chart then "#{DOC_REL_NS}/chart"
                           when :hyperlink then "#{DOC_REL_NS}/hyperlink"
                           end
                xml.empty_tag("Relationship", { Id: "rId#{i + 1}", Type: rel_type || "", Target: rel[:target] || "", TargetMode: ("External" if rel[:external]) })
              end
            end
          end
        end

        # : (Elements::Chart chart) -> ::String
        def generate_chart_xml(chart)
          XmlBuilder.build(declaration: :plain) { |xml| write_chart_space_xml(xml, chart) }
        end

        # Returns the chart as it is read from the part and the frame that are written for it. A type that is not
        # known is written as another one, and such a chart is returned as it is.
        # : (Elements::Chart chart) -> Elements::Chart
        def completed_chart(chart)
          return chart unless chart.type.nil? || CHART_TYPE_MAP.key?(chart.type)

          frame = chart.deconstruct_keys(KeptParts::CHART_FRAME_KEYS)
          texts = { **frame, name: chart_frame_name(chart) }.transform_values { |value| value.is_a?(String) ? Reader::ChartListener::Builder.parsed(value) : value }
          set = %i[frame_hidden frame_no_group published].to_h { |key| [key, frame[key] || nil] }
          Elements::Chart.holding({ **Reader::ChartListener.read_written { |xml| write_chart_space_xml(xml, chart) }, **texts, **set })
        end

        # : (Elements::Chart chart) -> ::String
        def chart_frame_name(chart)
          chart.name || chart.title&.text || "Chart"
        end

        # : (untyped xml, Elements::Chart chart) -> void
        def write_chart_space_xml(xml, chart)
          chart = attributes_of(chart)
          # A type that is not known is one of a file, as its text.
          chart_type = CHART_TYPE_MAP[chart[:type]] || CHART_TYPE_MAP.values.find { |element| element == chart[:type].to_s } || "barChart"
          xml.tag("c:chartSpace", { "xmlns:c": C_NS, "xmlns:a": A_NS, "xmlns:r": DOC_REL_NS }) do
            write_flag_xml(xml, "c:roundedCorners", chart[:rounded_corners])
            write_val_xml(xml, "c:style", chart[:style])
            write_chart_protection_xml(xml, chart[:protection]) if chart[:protection]
            xml.tag("c:chart") do
              write_chart_title_xml(xml, chart[:title]) if chart[:title]
              write_flag_xml(xml, "c:autoTitleDeleted", chart[:auto_title_deleted])
              write_chart_pivot_fmts_xml(xml, chart[:pivot_formats]) if chart[:pivot_formats]&.any?
              write_view_3d_xml(xml, chart[:view_3d]) if chart[:view_3d]
              write_chart_walls_xml(xml, chart)
              write_plot_area_xml(xml, chart, chart_type)
              write_chart_legend_xml(xml, chart[:legend]) unless chart[:legend].equal?(false)
              write_flag_xml(xml, "c:plotVisOnly", chart[:plot_visible_only])
              write_enum_xml(xml, "c:dispBlanksAs", :chart_display_blanks_as, chart[:display_blanks_as])
              write_flag_xml(xml, "c:showDLblsOverMax", chart[:show_data_labels_over_max])
            end
            space = attributes_of(chart[:chart_space])
            write_box_xml(xml, space)
            write_text_properties_xml(xml, space[:font])
            write_chart_print_settings_xml(xml, chart[:print_settings]) if chart[:print_settings]
          end
        end

        # : (untyped xml, Elements::ChartProtection protection) -> void
        def write_chart_protection_xml(xml, protection)
          protection = attributes_of(protection)
          xml.tag("c:protection") do
            write_flag_xml(xml, "c:chartObject", protection[:chart_object])
            write_flag_xml(xml, "c:data", protection[:data])
            write_flag_xml(xml, "c:formatting", protection[:formatting])
            write_flag_xml(xml, "c:selection", protection[:selection])
            write_flag_xml(xml, "c:userInterface", protection[:user_interface])
          end
        end

        # : (untyped sheet_comments) -> ::String
        def generate_comments_xml(sheet_comments)
          authors = sheet_comments.map { |c| c[:author] }.uniq.each_with_index.to_h
          has_comment_pr = sheet_comments.any? { |c| c[:comment_pr] }
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("comments", { xmlns: SSML_NS, "xmlns:xdr": (XDR_NS if has_comment_pr) }) do
              xml.tag("authors") do
                authors.each_key { |a| xml.tag("author") { xml.xstring_text(a) } }
              end
              xml.tag("commentList") do
                sheet_comments.each do |c|
                  aid = authors.fetch(c[:author])
                  xml.tag("comment", { ref: c[:ref] || "", authorId: aid, guid: c[:guid], shapeId: c[:shape_id] }) do
                    xml.tag("text") do
                      if c[:text].is_a?(Xlsxrb::Elements::RichText)
                        write_rich_text_xml(xml, c[:text])
                      else
                        xml.tag("r") { xml.xstring_tag("t", c[:text]) }
                      end
                    end
                    write_comment_pr_xml(xml, c[:comment_pr]) if c[:comment_pr]
                  end
                end
              end
            end
          end
        end

        # : (XmlBuilder xml, Hash[Symbol, untyped] comment_pr) -> void
        def write_comment_pr_xml(xml, comment_pr)
          cp_attrs = {
            locked: xml_bool_attr(comment_pr[:locked]),
            defaultSize: xml_bool_attr(comment_pr[:default_size]),
            print: xml_bool_attr(comment_pr[:print]),
            disabled: xml_bool_attr(comment_pr[:disabled]),
            autoFill: xml_bool_attr(comment_pr[:auto_fill]),
            autoLine: xml_bool_attr(comment_pr[:auto_line]),
            altText: comment_pr[:alt_text],
            textHAlign: comment_pr[:text_h_align],
            textVAlign: comment_pr[:text_v_align],
            lockText: xml_bool_attr(comment_pr[:lock_text]),
            justLastX: xml_bool_attr(comment_pr[:just_last_x]),
            autoScale: xml_bool_attr(comment_pr[:auto_scale])
          }
          anchor = comment_pr[:anchor] || {}
          anchor_attrs = {
            moveWithCells: xml_bool_attr(anchor[:move_with_cells]),
            sizeWithCells: xml_bool_attr(anchor[:size_with_cells])
          }
          from_m = anchor[:from] || {}
          to_m = anchor[:to] || {}
          xml.tag("commentPr", cp_attrs) do
            xml.tag("anchor", anchor_attrs) do
              write_anchor_xml(xml, "from", from_m[:col] || 0, from_m[:row] || 0, col_off: from_m[:col_off] || 0, row_off: from_m[:row_off] || 0)
              write_anchor_xml(xml, "to", to_m[:col] || 0, to_m[:row] || 0, col_off: to_m[:col_off] || 0, row_off: to_m[:row_off] || 0)
            end
          end
        end

        # : (untyped sheet_comments) -> ::String
        def generate_vml_drawing_xml(sheet_comments)
          XmlBuilder.build do |xml|
            xml.tag(
              "xml",
              {
                "xmlns:v": "urn:schemas-microsoft-com:vml",
                "xmlns:o": "urn:schemas-microsoft-com:office:office",
                "xmlns:x": "urn:schemas-microsoft-com:office:excel"
              }
            ) do
              xml.tag("o:shapelayout", { "v:ext": "edit" }) do
                xml.empty_tag("o:idmap", { "v:ext": "edit", data: 1 })
              end
              xml.tag(
                "v:shapetype",
                {
                  id: "_x0000_t202",
                  coordsize: "21600,21600",
                  "o:spt": 202,
                  path: "m,l,21600r21600,l21600,xe"
                }
              ) do
                xml.empty_tag("v:stroke", { joinstyle: "miter" })
                xml.empty_tag("v:path", { gradientshapeok: "t", "o:connecttype": "rect" })
              end

              sheet_comments.each_with_index do |c, idx|
                col, row = cell_to_col_row(c[:ref])
                shape_id = 1025 + idx
                style = "position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:#{idx + 1};visibility:#{c[:visible] ? "visible" : "hidden"}"
                xml.tag(
                  "v:shape",
                  {
                    id: "_x0000_s#{shape_id}",
                    type: "#_x0000_t202",
                    style: style,
                    fillcolor: "#ffffe1",
                    "o:insetmode": "auto"
                  }
                ) do
                  xml.empty_tag("v:fill", { color2: "#ffffe1" })
                  xml.empty_tag("v:shadow", { on: "t", color: "black", obscured: "t" })
                  xml.empty_tag("v:path", { "o:connecttype": "none" })
                  xml.tag("v:textbox", { style: "mso-direction-alt:auto" }) do
                    xml.open_tag("div", { style: "text-align:left" })
                    xml.close_tag("div")
                  end
                  xml.tag("x:ClientData", { ObjectType: "Note" }) do
                    xml.empty_tag("x:MoveWithCells")
                    xml.empty_tag("x:SizeWithCells")
                    anchor = c[:anchor] || Xlsxrb::Elements::Comment.default_anchor(col, row)
                    xml.text_tag("x:Anchor", anchor.join(", "))
                    xml.text_tag("x:AutoFill", "False")
                    xml.text_tag("x:Row", row)
                    xml.text_tag("x:Column", col)
                    xml.empty_tag("x:Visible") if c[:visible]
                  end
                end
              end
            end
          end
        end

        # : (untyped cell_ref) -> (::Array[0] | ::Array[untyped])
        def cell_to_col_row(cell_ref)
          m = cell_ref.match(/\A([A-Z]+)(\d+)\z/)
          return [0, 0] unless m

          col = column_letter_to_index(m[1]) - 1
          row = m[2].to_i - 1
          [col, row]
        end

        THREADED_COMMENTS_NS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"

        # Formats or generates a GUID in standard uppercase braced format {UUID}.
        # : (?String? val) -> String
        def format_guid(val = nil)
          return "{#{SecureRandom.uuid.upcase}}" if val.nil? || val.to_s.empty?

          str = val.to_s.strip
          str = "{#{str}}" unless str.start_with?("{") && str.end_with?("}")
          str.upcase
        end

        # Generates XML for xl/threadedComments/threadedComment{N}.xml.
        # : (Array[Hash[Symbol, untyped]] sheet_threaded_comments) -> String
        def generate_threaded_comments_xml(sheet_threaded_comments)
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("ThreadedComments", { xmlns: THREADED_COMMENTS_NS }) do
              sheet_threaded_comments.each do |c|
                ref = c[:ref] || c[:cell]
                dt = c[:timestamp] || c[:dt]
                dt_str = case dt
                         when Time, DateTime
                           dt.to_time.getutc.strftime("%Y-%m-%dT%H:%M:%SZ")
                         when String
                           dt
                         else
                           Time.now.utc.strftime("%Y-%m-%dT%H:%M:%SZ")
                         end
                person_id = c[:person_id] || c[:author_id] || "{00000000-0000-0000-0000-000000000000}"
                comment_id = c[:id] || format_guid(nil)
                attrs = {
                  ref: ref || "",
                  dT: dt_str,
                  personId: person_id,
                  id: comment_id,
                  parentId: c[:parent_id],
                  done: ([true, "true", "1"].include?(c[:done]) ? "true" : nil)
                }
                xml.tag("threadedComment", attrs) do
                  xml.text_tag("text", c[:text].to_s)
                end
              end
            end
          end
        end

        # Generates XML for xl/persons/person.xml.
        # : (Array[Hash[Symbol, untyped]] persons) -> String
        def generate_persons_xml(persons)
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("personList", { xmlns: THREADED_COMMENTS_NS }) do
              persons.each do |p|
                p_id = p[:id] || format_guid(nil)
                name = p[:display_name] || p[:name] || "Author"
                user_id = p[:user_id] || "AD:#{name}"
                provider_id = p[:provider_id] || "AD"
                xml.empty_tag("person", { displayName: name, id: p_id, userId: user_id, providerId: provider_id })
              end
            end
          end
        end

        private

        # Writes a picture or a shape of a loaded file, as it was read, in an anchor for the place that it has now.
        # : (XmlBuilder xml, untyped part) -> void
        def write_moved_anchor_xml(xml, part)
          kind, drawing = part[:moved]
          drawing = drawing.to_ooxml if drawing.is_a?(Elements::Shape)
          anchor = part[:anchor]
          size = drawing.values_at(:width_emu, :height_emu) if kind == :image && (drawing[:width_emu] || drawing[:height_emu])
          write_drawing_anchor_xml(xml, kind, drawing, declarations: anchor.declarations) do
            xml.raw(anchor.content_xml(size: size, **part.slice(:numbers, :written, :relationship_ids)))
          end
        end

        # : (XmlBuilder xml, untyped part) -> void
        def write_pic_anchor_xml(xml, part)
          img = part[:img]
          sources = { "r:embed": part[:rid_index], "r:link": part[:link_index] }.compact.transform_values { |index| "rId#{index}" }
          write_drawing_anchor_xml(xml, :image, img, edit_as: "oneCell") do
            xml.tag("xdr:pic", { macro: img[:macro], fPublished: (1 if img[:published]) }) do
              xml.tag("xdr:nvPicPr") do
                xml.empty_tag(
                  "xdr:cNvPr",
                  {
                    id: part[:id],
                    name: img[:name] || "",
                    descr: img[:description],
                    title: img[:title],
                    hidden: (1 if img[:hidden])
                  }
                )
                xml.tag("xdr:cNvPicPr") do
                  xml.empty_tag(
                    "a:picLocks",
                    {
                      noChangeAspect: (1 if img[:no_change_aspect]),
                      noCrop: (1 if img[:no_crop])
                    }
                  )
                end
              end
              xml.tag("xdr:blipFill") do
                if img[:alpha_mod_fix]
                  xml.tag("a:blip", sources) do
                    xml.empty_tag("a:alphaModFix", { amt: img[:alpha_mod_fix] })
                  end
                else
                  xml.empty_tag("a:blip", sources)
                end
                if (sr = img[:src_rect])
                  xml.empty_tag("a:srcRect", { t: sr[:top], b: sr[:bottom], l: sr[:left], r: sr[:right] })
                end
                xml.tag("a:stretch") { xml.empty_tag("a:fillRect") }
              end
              xml.tag("xdr:spPr") do
                # The anchor gives the place and, without a size, the extent. A rotation alone has
                # no a:off and no a:ext: zeros there state a size of nothing.
                if img[:width_emu] || img[:height_emu]
                  xml.tag("a:xfrm", { rot: stored_number(img[:rotation], :degrees) }) do
                    xml.empty_tag("a:off", { x: 0, y: 0 })
                    xml.empty_tag("a:ext", { cx: (img[:width_emu] || 0).to_i, cy: (img[:height_emu] || 0).to_i })
                  end
                elsif img[:rotation]
                  xml.empty_tag("a:xfrm", { rot: stored_number(img[:rotation], :degrees) })
                end
                xml.tag("a:prstGeom", { prst: "rect" }) { xml.empty_tag("a:avLst") }
                if img[:line_color] || img[:line_width]
                  xml.tag("a:ln", { w: img[:line_width]&.to_i }) do
                    xml.tag("a:solidFill") { write_drawing_color_xml(xml, img[:line_color]) } if img[:line_color]
                  end
                end
              end
            end
            write_client_data_xml(xml, img)
          end
        end

        # : (XmlBuilder xml, untyped part) -> void
        def write_chart_anchor_xml(xml, part)
          name = chart_frame_name(part[:chart])
          chart = part[:chart].filled_attributes
          rid = "rId#{part[:rid_index]}"
          write_drawing_anchor_xml(xml, :chart, chart) do
            xml.tag("xdr:graphicFrame", { macro: chart[:frame_macro] || "", fPublished: (1 if chart[:published]) }) do
              xml.tag("xdr:nvGraphicFramePr") do
                xml.empty_tag(
                  "xdr:cNvPr",
                  {
                    id: part[:id],
                    name: name,
                    descr: chart[:description],
                    title: chart[:frame_title],
                    hidden: (1 if chart[:frame_hidden])
                  }
                )
                if chart[:frame_no_group]
                  xml.tag("xdr:cNvGraphicFramePr") { xml.empty_tag("a:graphicFrameLocks", { noGrp: 1 }) }
                else
                  xml.empty_tag("xdr:cNvGraphicFramePr")
                end
              end
              xml.tag("xdr:xfrm") do
                xml.empty_tag("a:off", { x: 0, y: 0 })
                xml.empty_tag("a:ext", { cx: 5_000_000, cy: 3_000_000 })
              end
              xml.tag("a:graphic") do
                xml.tag("a:graphicData", { uri: C_NS }) do
                  xml.empty_tag("c:chart", { "xmlns:c": C_NS, "xmlns:r": DOC_REL_NS, "r:id": rid })
                end
              end
            end
            write_client_data_xml(xml, chart)
          end
        end

        # : (XmlBuilder xml, untyped part) -> void
        def write_shape_anchor_xml(xml, part)
          shape = part[:shape]
          shape = shape.to_ooxml if shape.is_a?(Elements::Shape)
          write_drawing_anchor_xml(xml, :shape, shape) do
            xml.tag("xdr:sp", { macro: shape[:macro], textlink: shape[:textlink], fLocksText: shape_lock_attr(shape[:f_locks_text]), fPublished: (1 if shape[:published]) }) do
              xml.tag("xdr:nvSpPr") do
                xml.empty_tag(
                  "xdr:cNvPr",
                  {
                    id: part[:id] || "",
                    name: shape[:name] || "",
                    descr: shape[:description],
                    title: shape[:title],
                    hidden: (1 if shape[:hidden])
                  }
                )
                if [shape[:no_grp], shape[:no_rot]].any? { |lock| !lock.nil? }
                  xml.tag("xdr:cNvSpPr") do
                    xml.empty_tag(
                      "a:spLocks",
                      {
                        noGrp: shape_lock_attr(shape[:no_grp]),
                        noRot: shape_lock_attr(shape[:no_rot])
                      }
                    )
                  end
                else
                  xml.empty_tag("xdr:cNvSpPr")
                end
              end
              xml.tag("xdr:spPr") do
                # The anchor gives the place and the extent of a shape, so its rotation has no a:off and no a:ext.
                xml.empty_tag("a:xfrm", { rot: stored_number(shape[:rotation], :degrees) }) if shape[:rotation]
                write_shape_geometry_xml(xml, shape)
                write_shape_fill_xml(xml, shape)
                write_shape_line_xml(xml, shape)
                write_effect_lst_xml(xml, shape)
              end
              write_shape_text_body_xml(xml, shape) if shape[:text] || shape[:text_paragraphs]
            end
            write_client_data_xml(xml, shape)
          end
        end

        # Writes the preset of a shape, a rectangle if it has none, or the outline of a freeform shape.
        # : (XmlBuilder xml, untyped shape) -> void
        def write_shape_geometry_xml(xml, shape)
          geometry = DslHelpers.custom_geometry(shape[:custom_geometry]) unless shape[:preset]
          return write_geometry_element_xml(xml, geometry) if geometry

          xml.tag("a:prstGeom", { prst: Elements::Enums.to_xml(:shape_preset, shape[:preset]) || "rect" }) do
            if (shape[:adjust_values] || []).any?
              xml.tag("a:avLst") do
                shape[:adjust_values].each do |gd|
                  xml.empty_tag("a:gd", { name: gd[:name] || "", fmla: gd[:fmla] || "" })
                end
              end
            else
              xml.empty_tag("a:avLst")
            end
          end
        end

        # : (XmlBuilder xml, Hash[Symbol, untyped] element) -> void
        def write_geometry_element_xml(xml, element)
          children = element.fetch(:children)
          name = "a:#{element.fetch(:name)}"
          return xml.empty_tag(name, element.fetch(:attributes)) if children.empty?

          xml.tag(name, element.fetch(:attributes)) { children.each { |child| write_geometry_element_xml(xml, child) } }
        end

        # : (XmlBuilder xml, untyped shape) -> void
        def write_shape_fill_xml(xml, shape)
          if shape[:no_fill]
            xml.empty_tag("a:noFill")
          elsif shape[:fill_color]
            xml.tag("a:solidFill") do
              write_drawing_color_xml(xml, shape[:fill_color], alpha: shape[:fill_alpha], transforms: shape[:fill_color_transforms])
            end
          elsif (gf = shape[:gradient_fill])
            rot = xml_bool_attr(gf[:rot_with_shape])
            xml.tag("a:gradFill", { rotWithShape: rot, flip: gf[:flip] }) do
              xml.tag("a:gsLst") do
                (gf[:stops] || []).each do |gs|
                  xml.tag("a:gs", { pos: gs[:pos] || "" }) { write_drawing_color_xml(xml, gs[:color]) }
                end
              end
              if gf[:path]
                xml.empty_tag("a:path", { path: gf[:path] })
              elsif gf[:angle]
                xml.empty_tag("a:lin", { ang: gf[:angle], scaled: gf[:scaled] ? 1 : 0 })
              end
              xml.empty_tag("a:tileRect", gf[:tile_rect]) if gf[:tile_rect]
            end
          elsif (pf = shape[:pattern_fill])
            xml.tag("a:pattFill", { prst: pf[:preset] || "" }) do
              xml.tag("a:fgClr") { write_drawing_color_xml(xml, pf[:foreground_color]) } if pf[:foreground_color]
              xml.tag("a:bgClr") { write_drawing_color_xml(xml, pf[:background_color]) } if pf[:background_color]
            end
          end
        end

        # : (XmlBuilder xml, untyped shape) -> void
        def write_shape_line_xml(xml, shape)
          return unless shape[:no_line] || shape[:line_color] || shape[:line_width] || shape[:line_dash] || shape[:line_custom_dash] || shape[:head_end] || shape[:tail_end] || shape[:line_cap] || shape[:line_align] || shape[:line_compound] || shape[:line_join]

          xml.tag(
            "a:ln",
            {
              w: shape[:line_width]&.to_i,
              cap: line_token(:line_cap, shape[:line_cap]),
              algn: line_token(:line_alignment, shape[:line_align], :line_align),
              cmpd: line_token(:line_compound, shape[:line_compound])
            }
          ) do
            if shape[:no_line]
              xml.empty_tag("a:noFill")
            elsif shape[:line_color]
              xml.tag("a:solidFill") do
                write_drawing_color_xml(xml, shape[:line_color], alpha: shape[:line_alpha], transforms: shape[:line_color_transforms])
              end
            end
            if shape[:line_custom_dash]
              xml.tag("a:custDash") do
                shape[:line_custom_dash].each do |ds|
                  xml.empty_tag("a:ds", { d: ds[:d] || "", sp: ds[:sp] || "" })
                end
              end
            else
              write_preset_dash_xml(xml, shape[:line_dash])
            end
            write_line_join_xml(xml, shape[:line_join], shape[:line_miter_limit])
            write_line_end_xml(xml, "headEnd", shape[:head_end])
            write_line_end_xml(xml, "tailEnd", shape[:tail_end])
          end
        end

        # The OOXML token of a line option. A String is written as it is: it is what a loaded
        # workbook holds, a token or a value xlsxrb does not know, which is written back as it was
        # read. A Symbol is a canonical Symbol or a token; any other Symbol raises ArgumentError.
        # : (::Symbol category, untyped value, ?::Symbol name) -> ::String?
        def line_token(category, value, name = category)
          return value if value.is_a?(String)

          Elements::Enums.to_xml!(category, value, name: name) if value
        end

        # : (XmlBuilder xml, untyped line_dash) -> void
        def write_preset_dash_xml(xml, line_dash)
          xml.empty_tag("a:prstDash", { val: line_token(:line_dash, line_dash) }) if line_dash
        end

        # A join is an element, so a value that names none of the three writes nothing.
        # : (XmlBuilder xml, untyped line_join, untyped miter_limit) -> void
        def write_line_join_xml(xml, line_join, miter_limit)
          case Elements::Enums.to_xml(:line_join, line_join)
          when "round" then xml.empty_tag("a:round")
          when "bevel" then xml.empty_tag("a:bevel")
          when "miter" then xml.empty_tag("a:miter", { lim: miter_limit&.to_i })
          end
        end

        # The effects are written in the order of CT_EffectList.
        # : (XmlBuilder xml, untyped source) -> void
        def write_effect_lst_xml(xml, source)
          return unless source[:outer_shadow] || source[:inner_shadow] || source[:glow] || source[:soft_edge] || source[:reflection] || source[:blur]

          xml.tag("a:effectLst") do
            if (bl = source[:blur])
              xml.empty_tag(
                "a:blur",
                {
                  rad: bl[:rad],
                  grow: xml_bool_attr(bl[:grow])
                }
              )
            end
            if (gl = source[:glow])
              xml.tag("a:glow", { rad: gl[:rad] }) do
                write_drawing_color_xml(xml, gl[:color], alpha: gl[:alpha]) if gl[:color]
              end
            end
            write_shadow_xml(xml, "a:innerShdw", source[:inner_shadow], include_algn: false) if source[:inner_shadow]
            write_shadow_xml(xml, "a:outerShdw", source[:outer_shadow], include_algn: true) if source[:outer_shadow]
            if (rf = source[:reflection])
              xml.empty_tag(
                "a:reflection",
                {
                  blurRad: rf[:blur_rad],
                  stA: rf[:st_a],
                  endA: rf[:end_a],
                  dist: rf[:dist],
                  dir: rf[:dir],
                  fadeDir: rf[:fade_dir],
                  sx: rf[:sx],
                  sy: rf[:sy],
                  kx: rf[:kx],
                  ky: rf[:ky],
                  algn: rf[:algn],
                  rotWithShape: xml_bool_attr(rf[:rot_with_shape])
                }
              )
            end
            xml.empty_tag("a:softEdge", { rad: source[:soft_edge][:rad] || "" }) if source[:soft_edge]
          end
        end

        # : (XmlBuilder xml, ::String tag, untyped spec, include_algn: bool) -> void
        def write_shadow_xml(xml, tag, spec, include_algn:)
          attrs = { blurRad: spec[:blur_rad], dist: spec[:dist], dir: spec[:dir] }
          if include_algn
            attrs[:algn] = spec[:algn]
            attrs[:rotWithShape] = (spec[:rot_with_shape] ? 1 : 0) unless spec[:rot_with_shape].nil?
          end
          xml.tag(tag, attrs) do
            write_drawing_color_xml(xml, spec[:color], alpha: spec[:alpha]) if spec[:color]
          end
        end

        # : (XmlBuilder xml, untyped shape) -> void
        def write_shape_text_body_xml(xml, shape)
          ins = shape[:text_insets]
          body_pr_attrs = {
            rot: shape[:text_rot],
            spcFirstLastPara: shape_flag_attr(shape[:text_spc_first_last_para]),
            wrap: shape[:text_wrap],
            anchor: shape[:text_anchor],
            anchorCtr: shape_flag_attr(shape[:text_anchor_ctr]),
            vertOverflow: shape[:text_vert_overflow],
            horzOverflow: shape[:text_horz_overflow],
            numCol: shape[:text_num_col],
            spcCol: shape[:text_spc_col],
            rtlCol: shape_flag_attr(shape[:text_rtl_col]),
            fromWordArt: shape_flag_attr(shape[:text_from_word_art]),
            upright: shape_flag_attr(shape[:text_upright]),
            compatLnSpc: shape_flag_attr(shape[:text_compat_ln_spc]),
            forceAA: shape_flag_attr(shape[:text_force_aa]),
            vert: shape[:text_vertical],
            lIns: ins&.[](:left),
            tIns: ins&.[](:top),
            rIns: ins&.[](:right),
            bIns: ins&.[](:bottom)
          }
          autofit = shape[:autofit]
          has_autofit = %w[none shape normal].include?(autofit) || (autofit.is_a?(Hash) && %w[normal none shape].include?(autofit[:type]))
          xml.tag("xdr:txBody") do
            if shape[:text_warp] || has_autofit
              xml.tag("a:bodyPr", body_pr_attrs) do
                if (tw = shape[:text_warp])
                  xml.tag("a:prstTxWarp", { prst: tw[:preset] || "" }) { xml.empty_tag("a:avLst") }
                end
                write_autofit_xml(xml, autofit) if has_autofit
              end
            else
              xml.empty_tag("a:bodyPr", body_pr_attrs)
            end
            xml.empty_tag("a:lstStyle")
            if shape[:text_paragraphs]
              shape[:text_paragraphs].each { |para| write_paragraph_xml(xml, para) }
            elsif shape[:text]
              write_paragraph_xml(
                xml,
                text: shape[:text], font: shape[:text_font],
                align: shape[:text_align], font_align: shape[:text_font_align],
                def_tab_sz: shape[:text_def_tab_sz], rtl: shape[:text_rtl],
                ea_ln_brk: shape[:text_ea_ln_brk], latin_ln_brk: shape[:text_latin_ln_brk],
                hanging_punct: shape[:text_hanging_punct], level: shape[:text_level],
                indent: shape[:text_indent], spacing: shape[:text_spacing],
                tab_stops: shape[:text_tab_stops], bullet: shape[:text_bullet],
                def_rpr: shape[:text_def_rpr], end_para_rpr: shape[:text_end_para_rpr]
              )
            end
          end
        end

        # : (XmlBuilder xml, untyped autofit) -> void
        def write_autofit_xml(xml, autofit)
          case autofit
          when "none" then xml.empty_tag("a:noAutofit")
          when "shape" then xml.empty_tag("a:spAutoFit")
          when "normal" then xml.empty_tag("a:normAutofit")
          when Hash
            case autofit[:type]
            when "normal"
              xml.empty_tag("a:normAutofit", { fontScale: autofit[:font_scale], lnSpcReduction: autofit[:ln_spc_reduction] })
            when "none"
              xml.empty_tag("a:noAutofit")
            when "shape"
              xml.empty_tag("a:spAutoFit")
            end
          end
        end

        # : (XmlBuilder xml, untyped para) -> void
        def write_paragraph_xml(xml, para)
          ti = para[:indent]
          ppr_attrs = {
            algn: para[:align],
            fontAlgn: para[:font_align],
            defTabSz: para[:def_tab_sz],
            rtl: shape_flag_attr(para[:rtl]),
            eaLnBrk: shape_flag_attr(para[:ea_ln_brk]),
            latinLnBrk: shape_flag_attr(para[:latin_ln_brk]),
            hangingPunct: shape_flag_attr(para[:hanging_punct]),
            lvl: para[:level],
            marL: ti&.[](:left),
            marR: ti&.[](:right),
            indent: ti&.[](:indent)
          }.compact
          has_children = paragraph_ppr_has_children?(para)

          xml.tag("a:p") do
            if has_children
              xml.tag("a:pPr", ppr_attrs) { write_paragraph_ppr_children_xml(xml, para) }
            elsif !ppr_attrs.empty?
              xml.empty_tag("a:pPr", ppr_attrs)
            end
            if para[:runs]
              para[:runs].each do |run|
                r_font = run.respond_to?(:font) ? run.font : run[:font]
                r_text = run.respond_to?(:text) ? run.text : run[:text]
                xml.tag("a:r") do
                  write_text_char_props_xml(xml, "a:rPr", r_font) if r_font
                  xml.text_tag("a:t", r_text || "")
                end
              end
            else
              xml.tag("a:r") do
                write_text_char_props_xml(xml, "a:rPr", para[:font]) if para[:font]
                xml.text_tag("a:t", para[:text] || "")
              end
            end
            write_text_char_props_xml(xml, "a:endParaRPr", para[:end_para_rpr]) if para[:end_para_rpr]
          end
        end

        # : (untyped para) -> bool
        def paragraph_ppr_has_children?(para)
          return true if para[:tab_stops]&.any? || para[:def_rpr]

          ts = para[:spacing]
          return true if ts && (ts[:line] || ts[:line_pct] || ts[:before] || ts[:before_pct] || ts[:after] || ts[:after_pct])

          bu = para[:bullet]
          return true if bu && (bu[:color] || bu[:size_pts] || bu[:size_pct] || bu[:font] || %w[none char auto].include?(bu[:type]))

          false
        end

        # The children are written in the order of CT_TextParagraphProperties: the spacing, the
        # bullet, the tab stops, and the default run properties.
        # : (XmlBuilder xml, untyped para) -> void
        def write_paragraph_ppr_children_xml(xml, para)
          if (ts = para[:spacing])
            if ts[:line]
              xml.tag("a:lnSpc") { xml.empty_tag("a:spcPts", { val: ts[:line] }) }
            elsif ts[:line_pct]
              xml.tag("a:lnSpc") { xml.empty_tag("a:spcPct", { val: ts[:line_pct] }) }
            end
            if ts[:before]
              xml.tag("a:spcBef") { xml.empty_tag("a:spcPts", { val: ts[:before] }) }
            elsif ts[:before_pct]
              xml.tag("a:spcBef") { xml.empty_tag("a:spcPct", { val: ts[:before_pct] }) }
            end
            if ts[:after]
              xml.tag("a:spcAft") { xml.empty_tag("a:spcPts", { val: ts[:after] }) }
            elsif ts[:after_pct]
              xml.tag("a:spcAft") { xml.empty_tag("a:spcPct", { val: ts[:after_pct] }) }
            end
          end
          if (bu = para[:bullet])
            xml.tag("a:buClr") { write_drawing_color_xml(xml, bu[:color]) } if bu[:color]
            xml.empty_tag("a:buSzPts", { val: bu[:size_pts] }) if bu[:size_pts]
            xml.empty_tag("a:buSzPct", { val: bu[:size_pct] }) if bu[:size_pct]
            xml.empty_tag("a:buFont", { typeface: bu[:font] }) if bu[:font]
            case bu[:type]
            when "none"
              xml.empty_tag("a:buNone")
            when "char"
              xml.empty_tag("a:buChar", { char: bu[:char] || "" })
            when "auto"
              xml.empty_tag("a:buAutoNum", { type: bu[:auto_type] || "", startAt: bu[:start_at] })
            end
          end
          if para[:tab_stops]&.any?
            xml.tag("a:tabLst") do
              para[:tab_stops].each do |tab|
                xml.empty_tag("a:tab", { pos: tab[:pos] || "", algn: tab[:align] })
              end
            end
          end
          write_text_char_props_xml(xml, "a:defRPr", para[:def_rpr]) if para[:def_rpr]
        end

        # The value of a boolean attribute of the text of a shape that is written when it is
        # set: 1 for a truthy value, and 0 for the Integer 0, which is how a shape holds a false
        # given in a nested keyword. false and nil write nothing.
        #
        # : (untyped value) -> Integer?
        def shape_flag_attr(value)
          return 0 if value.eql?(0)

          1 if value
        end

        # A lock that is off is written as such, false too: the text of a shape is locked without it.
        # : (untyped value) -> ::Integer?
        def shape_lock_attr(value)
          value == false ? 0 : shape_flag_attr(value)
        end

        # : (XmlBuilder xml, ::String tag, untyped font) -> void
        def write_text_char_props_xml(xml, tag, font)
          attrs = {
            b: shape_flag_attr(font[:bold]),
            i: shape_flag_attr(font[:italic]),
            noProof: shape_flag_attr(font[:no_proof]),
            normalizeH: shape_flag_attr(font[:normalize_h]),
            kumimoji: shape_flag_attr(font[:kumimoji]),
            sz: font[:size],
            strike: font[:strike],
            u: font[:underline],
            baseline: font[:baseline],
            spc: font[:spacing],
            kern: font[:kern],
            cap: font[:cap],
            lang: font[:lang],
            altLang: font[:alt_lang],
            dirty: shape_flag_attr(font[:dirty]),
            smtClean: shape_flag_attr(font[:smt_clean]),
            err: shape_flag_attr(font[:err]),
            bmk: font[:bmk]
          }
          has_ln = font[:line_color] || font[:line_width] || font[:line_dash] || font[:line_cap] || font[:line_join]
          has_eff = font[:outer_shadow] || font[:inner_shadow] || font[:glow] || font[:soft_edge] || font[:reflection] || font[:blur]
          has_children = has_ln || font[:color] || has_eff || font[:highlight] || font[:u_ln_tx] || font[:u_fill_tx] || font[:name] || font[:ea_font] || font[:cs_font] || font[:sym_font]

          unless has_children
            xml.empty_tag(tag, attrs)
            return
          end

          xml.tag(tag, attrs) do
            if has_ln
              xml.tag("a:ln", { w: font[:line_width]&.to_i, cap: line_token(:line_cap, font[:line_cap]) }) do
                xml.tag("a:solidFill") { write_drawing_color_xml(xml, font[:line_color]) } if font[:line_color]
                write_preset_dash_xml(xml, font[:line_dash])
                write_line_join_xml(xml, font[:line_join], font[:line_miter_limit])
              end
            end
            xml.tag("a:solidFill") { write_drawing_color_xml(xml, font[:color]) } if font[:color]
            write_effect_lst_xml(xml, font)
            xml.tag("a:highlight") { write_drawing_color_xml(xml, font[:highlight]) } if font[:highlight]
            xml.empty_tag("a:uLnTx") if font[:u_ln_tx]
            xml.empty_tag("a:uFillTx") if font[:u_fill_tx]
            xml.empty_tag("a:latin", { typeface: font[:name] }) if font[:name]
            xml.empty_tag("a:ea", { typeface: font[:ea_font] }) if font[:ea_font]
            xml.empty_tag("a:cs", { typeface: font[:cs_font] }) if font[:cs_font]
            xml.empty_tag("a:sym", { typeface: font[:sym_font] }) if font[:sym_font]
          end
        end

        # The keywords of the place of a drawing, each with the name the methods of this writer take it under.
        ANCHOR_KEYS = {
          from_column: :from_col, from_row: :from_row, to_column: :to_col, to_row: :to_row,
          from_column_offset: :from_col_off, from_row_offset: :from_row_off, to_column_offset: :to_col_off, to_row_offset: :to_row_off,
          width_emu: :width_emu, height_emu: :height_emu
        }.freeze
        private_constant :ANCHOR_KEYS

        # Writes the anchor of a drawing around what the block writes: a one-cell anchor for a
        # drawing with a size and without an end, and a two-cell anchor for any other. It has the namespaces
        # that +declarations+ gives.
        #: (XmlBuilder xml, Symbol kind, untyped drawing, ?edit_as: String?, ?declarations: Hash[String, String]) { () -> void } -> void
        def write_drawing_anchor_xml(xml, kind, drawing, edit_as: nil, declarations: XmlBuilder::EMPTY_HASH)
          place = DslHelpers.placed_drawing(kind, ANCHOR_KEYS.to_h { |key, name| [key, drawing[key] || drawing[name]] })
          from = [place[:from_column], place[:from_row]]
          from_offsets, to_offsets = %i[from to].map do |edge|
            { col_off: stored_number(place[:"#{edge}_column_offset"] || 0, :points), row_off: stored_number(place[:"#{edge}_row_offset"] || 0, :points) }
          end
          if DslHelpers.one_cell_drawing?(place)
            xml.tag("xdr:oneCellAnchor", declarations) do
              write_anchor_xml(xml, "from", *from, **from_offsets)
              xml.empty_tag("xdr:ext", { cx: place[:width_emu].to_i, cy: place[:height_emu].to_i })
              yield
            end
          else
            xml.tag("xdr:twoCellAnchor", { **declarations, editAs: Elements::Enums.to_xml(:edit_as, drawing[:edit_as]) || edit_as }) do
              write_anchor_xml(xml, "from", *from, **from_offsets)
              write_anchor_xml(xml, "to", place[:to_column], place[:to_row], **to_offsets)
              yield
            end
          end
        end

        # Returns +value+, a number of points or degrees, as the Integer that the file has for it, and nil for nil.
        # : (untyped value, ::Symbol unit) -> untyped
        def stored_number(value, unit)
          return if value.nil?

          Elements::DrawingUnits.to_ooxml(value.is_a?(Numeric) ? value : value.to_f, unit)
        end

        # Returns +points+, the size of a font of a chart, in the hundredths of a point that the file has, and nil for nil.
        # : (untyped points) -> untyped
        def stored_font_size(points)
          (points.to_f * 100).round if points
        end

        # Writes an end of an anchor, with its offsets as the file has them.
        # : (XmlBuilder xml, ::String tag, untyped col, untyped row, ?col_off: untyped, ?row_off: untyped) -> void
        def write_anchor_xml(xml, tag, col, row, col_off: 0, row_off: 0)
          c = col.to_s.empty? ? 0 : col.to_i
          r = row.to_s.empty? ? 0 : row.to_i
          co = col_off.to_s.empty? ? 0 : col_off.to_i
          ro = row_off.to_s.empty? ? 0 : row_off.to_i
          xml.tag("xdr:#{tag}") do
            xml.text_tag("xdr:col", c)
            xml.text_tag("xdr:colOff", co)
            xml.text_tag("xdr:row", r)
            xml.text_tag("xdr:rowOff", ro)
          end
        end

        # : (XmlBuilder xml, untyped obj) -> void
        def write_client_data_xml(xml, obj)
          locks = case obj[:locks_with_sheet]
                  when false then 0
                  when true then 1
                  end
          prints = case obj[:prints_with_sheet]
                   when false then 0
                   when true then 1
                   end
          xml.empty_tag("xdr:clientData", { fLocksWithSheet: locks, fPrintsWithSheet: prints })
        end

        # Writes +value+, an attribute +val+, unless it is nil.
        # : (untyped xml, ::String tag, untyped value) -> void
        def write_val_xml(xml, tag, value)
          xml.empty_tag(tag, { val: value }) unless value.nil?
        end

        # Writes a flag as Excel does, unless it is nil.
        # : (untyped xml, ::String tag, bool? value) -> void
        def write_flag_xml(xml, tag, value)
          xml.empty_tag(tag, { val: value ? 1 : 0 }) unless value.nil?
        end

        # Writes a number, unless it is nil: a whole one without decimal places, as Excel does.
        # : (untyped xml, ::String tag, untyped value) -> void
        def write_number_xml(xml, tag, value)
          xml.empty_tag(tag, { val: number_text(value) }) unless value.nil?
        end

        # : (untyped value) -> untyped
        def number_text(value)
          value.is_a?(Float) && value.abs < 1e15 && value == value.to_i ? value.to_i : value
        end

        # Writes an enumeration value, or +default+ for nil, unless that is nil too.
        # : (untyped xml, ::String tag, ::Symbol category, untyped value, ?untyped default) -> void
        def write_enum_xml(xml, tag, category, value, default = nil)
          write_val_xml(xml, tag, Elements::Enums.to_xml(category, value) || default)
        end

        # Returns the attributes of a part of a chart by name, with the parts in it as they are, or an empty Hash for nil.
        # : (untyped part) -> ::Hash[::Symbol, untyped]
        def attributes_of(part)
          part ? part.filled_attributes : XmlBuilder::EMPTY_HASH
        end

        # Writes the text of a title or of a label. A run has its properties if +font+ or +styled+ is given.
        # : (untyped xml, ::String text, ?rotation: untyped, ?font: untyped, ?styled: bool) -> void
        def write_chart_text_xml(xml, text, rotation: nil, font: nil, styled: false)
          xml.tag("c:tx") do
            xml.tag("c:rich") do
              xml.empty_tag("a:bodyPr", { rot: stored_number(rotation, :degrees) })
              xml.empty_tag("a:lstStyle")
              xml.tag("a:p") do
                xml.tag("a:r") do
                  write_run_properties_xml(xml, "a:rPr", font) if styled
                  xml.text_tag("a:t", text)
                end
              end
            end
          end
        end

        # : (untyped xml, ::String tag, untyped font) -> void
        def write_run_properties_xml(xml, tag, font)
          font = attributes_of(font)
          size = { sz: stored_font_size(font[:size]) }
          flags = { b: flag_value(font[:bold]), i: flag_value(font[:italic]) }
          attributes = tag == "a:rPr" ? { **flags, **size } : { **size, **flags }
          return xml.empty_tag(tag, attributes) unless font[:color] || font[:name]

          xml.tag(tag, attributes) do
            xml.tag("a:solidFill") { write_drawing_color_xml(xml, font[:color].to_ooxml) } if font[:color]
            xml.empty_tag("a:latin", { typeface: font[:name] }) if font[:name]
          end
        end

        # : (bool? value) -> ::Integer?
        def flag_value(value)
          return if value.nil?

          value ? 1 : 0
        end

        # Writes a title. One without a text is that which Excel makes from the data, such as the name of the only series.
        # : (untyped xml, untyped title) -> void
        def write_chart_title_xml(xml, title)
          title = attributes_of(title)
          xml.tag("c:title") do
            write_chart_text_xml(xml, title[:text], rotation: title[:rotation], font: title[:font], styled: title.except(:text, :overlay).any? { |_, value| value }) if title[:text]
            write_layout_xml(xml, title[:layout], keys: TITLE_LAYOUT_KEYS)
            xml.empty_tag("c:overlay", { val: title[:overlay] ? 1 : 0 })
            write_box_xml(xml, title)
            write_text_properties_xml(xml, title[:font], title[:rotation]) unless title[:text]
          end
        end

        # The number of points that a cache can state.
        MAX_CACHE_POINTS = 4_294_967_295
        private_constant :MAX_CACHE_POINTS

        # Returns the number of cells of a reference like "Sheet1!$A$1:$A$5", and the values of the ones
        # that are in @sheets with their places in the range, or nil if there is no such sheet or the range
        # has more cells than a cache can state.
        # : (untyped ref) -> [::Integer, ::Array[[::Integer, untyped]]]?
        def resolve_sheet_ref(ref)
          return nil unless ref

          m = if ref.start_with?("'")
                ref.match(/\A'((?:[^']|'')+)'!(.+)\z/)
              else
                ref.match(/\A([^!]+)!(.+)\z/)
              end
          return nil unless m

          cells = @sheets[m[1].gsub("''", "'")]
          return nil unless cells

          names = m[2].delete("$").split(":", 2)
          first, last = names.map { |name| cell_place(name) }
          return [1, [[0, cells[names[0]]]]] unless first && (last || names.one?)

          last ||= first
          columns = [last[0] - first[0] + 1, 0].max
          count = [last[1] - first[1] + 1, 0].max * columns
          return nil if count > MAX_CACHE_POINTS

          [count, count > cells.size ? places_in_range(cells, first, last, columns) : values_of_range(cells, first, last, columns)]
        end

        # Returns the values of the cells of a range, by looking up each of them.
        # : (::Hash[::String, untyped] cells, ::Array[::Integer] first, ::Array[::Integer] last, ::Integer columns) -> ::Array[[::Integer, untyped]]
        def values_of_range(cells, first, last, columns)
          letters = (first[0]..last[0]).map { |column| index_to_column_letter(column) }
          (first[1]..last[1]).flat_map do |row|
            letters.each_with_index.map { |letter, index| [((row - first[1]) * columns) + index, cells["#{letter}#{row}"]] }
          end
        end

        # Returns the values of the cells of a range that has more cells than the sheet holds, by looking
        # for each cell of the sheet in the range. The range of whole rows would take minutes otherwise.
        # : (::Hash[::String, untyped] cells, ::Array[::Integer] first, ::Array[::Integer] last, ::Integer columns) -> ::Array[[::Integer, untyped]]
        def places_in_range(cells, first, last, columns)
          found = cells.filter_map do |address, value|
            column, row = cell_place(address)
            next unless column&.between?(first[0], last[0]) && row.between?(first[1], last[1])

            [((row - first[1]) * columns) + column - first[0], value]
          end
          found.sort_by!(&:first)
        end

        # Returns the 1-based column and row of a cell address, or nil for another text.
        # : (::String address) -> ::Array[::Integer]?
        def cell_place(address)
          place = address.match(/\A([A-Z]+)(\d+)\z/)
          [column_letter_to_index(place[1]), place[2].to_i] if place
        end

        # Returns the number of points of a cache, and its values with their places: those of the cells of +ref+, or +cached+,
        # what the chart holds for cells that are not known here, such as those of another workbook.
        # : (::String ref, ::Array[untyped]? cached) -> [::Integer, ::Array[[::Integer, untyped]]]?
        def cached_points(ref, cached)
          found = resolve_sheet_ref(ref)
          return found if cached.nil? || cached.empty? || found&.last&.any? { |_, value| value }

          [[found ? found.first : 0, cached.size].max, cached.each_with_index.map { |value, index| [index, value] }]
        end

        # Writes the numbers of the cells of a reference. Excel does not open a file with a text, a
        # flag, or an error here, such as that of the header above the values. A cell without a number
        # has no point, as an empty one, and Excel reads all of them again from the sheet. With +required+,
        # a reference whose cells are not known has an empty cache.
        # : (untyped xml, ::String ref, ::Array[untyped]? cached, ?required: bool) -> void
        def write_num_cache_xml(xml, ref, cached, required: false)
          count, values = cached_points(ref, cached)
          unless values
            xml.tag("c:numCache") { xml.empty_tag("c:ptCount", { val: 0 }) } if required
            return
          end

          xml.tag("c:numCache") do
            xml.text_tag("c:formatCode", "General")
            xml.empty_tag("c:ptCount", { val: count })
            values.each do |index, value|
              next unless value.is_a?(Numeric) || (value.equal?(cached&.at(index)) && value.is_a?(String) && value.match?(CACHED_NUMBER))

              xml.chart_point(index, value.to_s)
            end
          end
        end

        # The text of a number in a file.
        CACHED_NUMBER = /\A[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?\z/
        private_constant :CACHED_NUMBER

        # : (untyped xml, ::String ref, ::Array[untyped]? cached) -> void
        def write_str_cache_xml(xml, ref, cached)
          count, values = cached_points(ref, cached)
          return unless values

          xml.tag("c:strCache") do
            xml.empty_tag("c:ptCount", { val: count })
            values.each { |index, value| xml.chart_point(index, value.to_s) if value }
          end
        end

        # : (XmlBuilder xml, untyped color, ?alpha: untyped?, ?transforms: untyped?) -> void
        def write_drawing_color_xml(xml, color, alpha: nil, transforms: nil)
          if color.is_a?(Hash) && color[:scheme]
            tag = "a:schemeClr"
            val = color[:scheme]
            transforms = color[:transforms] || transforms
          else
            tag = "a:srgbClr"
            val = normalize_drawing_rgb(color)
          end
          has_children = alpha || (transforms && !transforms.empty?)
          unless has_children
            xml.empty_tag(tag, { val: val || "" })
            return
          end

          xml.tag(tag, { val: val || "" }) do
            xml.empty_tag("a:alpha", { val: alpha }) if alpha
            (transforms || []).each do |t|
              type = t[:type].to_s
              raise ArgumentError, "Unknown color transform: #{type.inspect}. Use one of: #{COLOR_TRANSFORMS.join(", ")}." unless COLOR_TRANSFORMS.include?(type)

              next xml.empty_tag("a:#{type}") if VALUELESS_COLOR_TRANSFORMS.include?(type)

              xml.empty_tag("a:#{type}", { val: t[:val] || "" })
            end
          end
        end

        # : (untyped color) -> untyped
        def normalize_drawing_rgb(color)
          str = color.to_s
          hex = str.delete_prefix("#")

          # Common shorthand (e.g. #f00 -> FF0000)
          return hex.chars.map { |c| c * 2 }.join.upcase if hex.match?(/\A[0-9A-Fa-f]{3}\z/)

          # ARGB -> RGB for DrawingML srgbClr (expects RRGGBB)
          return hex[-6, 6].upcase if hex.match?(/\A[0-9A-Fa-f]{8}\z/)

          return hex.upcase if hex.match?(/\A[0-9A-Fa-f]{6}\z/)

          str
        end

        # Writes the text properties of a part of a chart, unless there are none.
        # : (untyped xml, untyped font, ?untyped rotation) -> void
        def write_text_properties_xml(xml, font, rotation = nil)
          return unless rotation || font

          xml.tag("c:txPr") do
            xml.empty_tag("a:bodyPr", { rot: stored_number(rotation, :degrees) })
            xml.empty_tag("a:lstStyle")
            xml.tag("a:p") do
              xml.tag("a:pPr") { write_run_properties_xml(xml, "a:defRPr", font) }
              xml.empty_tag("a:endParaRPr")
            end
          end
        end

        # Writes a value axis, which the horizontal axis of a chart of points is too.
        # : (untyped xml, untyped axis, ax_id: ::Integer, ?default_pos: ::String, ?default_crosses: ::String?, ?cross_ax_id: ::Integer) -> void
        def write_val_ax_xml(xml, axis, ax_id:, default_pos: "l", default_crosses: nil, cross_ax_id: 1)
          axis = attributes_of(axis)
          xml.tag("c:valAx") do
            write_axis_start_xml(xml, axis, ax_id, default_pos)
            xml.empty_tag("c:crossAx", { val: cross_ax_id })
            write_crosses_xml(xml, axis, default_crosses)
            write_enum_xml(xml, "c:crossBetween", :chart_axis_cross_between, axis[:cross_between])
            write_number_xml(xml, "c:majorUnit", axis[:major_unit])
            write_number_xml(xml, "c:minorUnit", axis[:minor_unit])
            write_disp_units_xml(xml, axis[:display_units]) if axis[:display_units]
          end
        end

        # Writes the category or date axis of a chart.
        # : (untyped xml, untyped axis) -> void
        def write_cat_ax_xml(xml, axis)
          axis = attributes_of(axis)
          dates = axis[:type] == :date
          xml.tag(dates ? "c:dateAx" : "c:catAx") do
            write_axis_start_xml(xml, axis, 1, "b")
            xml.empty_tag("c:crossAx", { val: 2 })
            write_crosses_xml(xml, axis, nil)
            write_flag_xml(xml, "c:auto", axis[:auto])
            write_enum_xml(xml, "c:lblAlgn", :chart_label_alignment, axis[:label_alignment])
            write_val_xml(xml, "c:lblOffset", axis[:label_offset])
            write_val_xml(xml, "c:tickLblSkip", axis[:tick_label_skip])
            write_val_xml(xml, "c:tickMarkSkip", axis[:tick_mark_skip])
            write_flag_xml(xml, "c:noMultiLvlLbl", axis[:no_multi_level_labels])
            if dates
              write_enum_xml(xml, "c:baseTimeUnit", :chart_time_unit, axis[:base_time_unit])
              write_number_xml(xml, "c:majorUnit", axis[:major_unit])
              write_enum_xml(xml, "c:majorTimeUnit", :chart_time_unit, axis[:major_time_unit])
              write_number_xml(xml, "c:minorUnit", axis[:minor_unit])
              write_enum_xml(xml, "c:minorTimeUnit", :chart_time_unit, axis[:minor_time_unit])
            end
          end
        end

        # Writes what every axis but the series axis begins with.
        # : (untyped xml, ::Hash[::Symbol, untyped] axis, ::Integer ax_id, ::String default_pos) -> void
        def write_axis_start_xml(xml, axis, ax_id, default_pos)
          xml.empty_tag("c:axId", { val: ax_id })
          xml.tag("c:scaling") do
            write_number_xml(xml, "c:logBase", axis[:log_base])
            write_enum_xml(xml, "c:orientation", :chart_axis_orientation, axis[:orientation], "minMax")
            write_number_xml(xml, "c:max", axis[:max])
            write_number_xml(xml, "c:min", axis[:min])
          end
          xml.empty_tag("c:delete", { val: axis[:delete] ? 1 : 0 })
          write_enum_xml(xml, "c:axPos", :chart_axis_position, axis[:position], default_pos)
          write_lines_xml(xml, "c:majorGridlines", axis[:major_gridlines])
          write_lines_xml(xml, "c:minorGridlines", axis[:minor_gridlines])
          write_chart_title_xml(xml, axis[:title]) if axis[:title]
          write_chart_num_fmt_xml(xml, axis[:number_format], unlinked: 0)
          write_tick_marks_xml(xml, axis)
          write_box_xml(xml, axis)
          write_text_properties_xml(xml, axis[:font], axis[:label_rotation])
        end

        # : (untyped xml, ::Hash[::Symbol, untyped] axis) -> void
        def write_tick_marks_xml(xml, axis)
          write_enum_xml(xml, "c:majorTickMark", :chart_tick_mark, axis[:major_tick_mark])
          write_enum_xml(xml, "c:minorTickMark", :chart_tick_mark, axis[:minor_tick_mark])
          write_enum_xml(xml, "c:tickLblPos", :chart_tick_label_position, axis[:tick_label_position])
        end

        # : (untyped xml, ::Hash[::Symbol, untyped] axis, ::String? default) -> void
        def write_crosses_xml(xml, axis, default)
          crosses = Elements::Enums.to_xml(:chart_axis_crosses, axis[:crosses])
          crosses ||= default unless axis[:crosses_at]
          write_val_xml(xml, "c:crosses", crosses)
          write_number_xml(xml, "c:crossesAt", axis[:crosses_at]) unless crosses
        end

        # Writes the number format of a part of a chart. +unlinked+ is what the part has for a format that is not that of the cells.
        # : (untyped xml, ::Xlsxrb::Elements::ChartNumberFormat? format, ?unlinked: ::Integer?) -> void
        def write_chart_num_fmt_xml(xml, format, unlinked: nil)
          xml.empty_tag("c:numFmt", { formatCode: format.format_code || "", sourceLinked: format.source_linked? ? 1 : unlinked }) if format
        end

        # : (untyped xml, untyped display_units) -> void
        def write_disp_units_xml(xml, display_units)
          units = attributes_of(display_units)
          return if !units[:built_in_unit] && !units[:custom_unit]

          xml.tag("c:dispUnits") do
            write_enum_xml(xml, "c:builtInUnit", :chart_built_in_unit, units[:built_in_unit])
            write_number_xml(xml, "c:custUnit", units[:custom_unit])
            if units[:label]
              xml.tag("c:dispUnitsLbl") do
                write_box_xml(xml, units[:label])
                write_text_properties_xml(xml, units[:label].font)
              end
            end
          end
        end

        # : (untyped xml, untyped view) -> void
        def write_view_3d_xml(xml, view)
          view = attributes_of(view)
          xml.tag("c:view3D") do
            write_val_xml(xml, "c:rotX", view[:rotation_x])
            write_val_xml(xml, "c:hPercent", view[:height_percent])
            write_val_xml(xml, "c:rotY", view[:rotation_y])
            write_val_xml(xml, "c:depthPercent", view[:depth_percent])
            write_flag_xml(xml, "c:rAngAx", view[:right_angle_axes])
            # A file has the angle in half degrees.
            write_val_xml(xml, "c:perspective", view[:perspective]&.then { |angle| (angle * 2).round })
          end
        end

        # : (untyped xml, ::Hash[::Symbol, untyped] chart) -> void
        def write_chart_walls_xml(xml, chart)
          { floor: "c:floor", side_wall: "c:sideWall", back_wall: "c:backWall" }.each do |name, tag|
            wall = chart[name]
            xml.tag(tag) { write_box_xml(xml, wall) { xml.tag("c:spPr") { nil } } } if wall
          end
        end

        # : (untyped xml, ::Hash[::Symbol, untyped] chart, ::String chart_type) -> void
        def write_plot_area_xml(xml, chart, chart_type)
          area = attributes_of(chart[:plot_area])
          xml.tag("c:plotArea") do
            write_layout_xml(xml, area[:layout], emit_empty: true)
            # A chart that names no series has an empty one, which Excel shows as a chart without data.
            groups = group_chart_series(chart[:series] || [Elements::ChartSeries.new], chart_type)
            groups.each { |group| write_chart_group_xml(xml, group, chart) }

            with_axes = groups.reject { |group| NO_AXIS_CHARTS.include?(group[:type]) }
            write_chart_axes_xml(xml, chart, with_axes) unless with_axes.empty?
            write_chart_data_table_xml(xml, chart[:data_table]) if chart[:data_table]
            write_box_xml(xml, area)
          end
        end

        # Writes the +keys+ of a layout that a part of a chart has, or nothing for a part without one
        # unless +emit_empty+ is true.
        # : (untyped xml, untyped layout, ?keys: ::Array[::Symbol], ?emit_empty: bool) -> void
        def write_layout_xml(xml, layout, keys: LAYOUT_ELEMENTS.keys, emit_empty: false)
          layout = attributes_of(layout)
          places = keys.filter_map do |key|
            tag, enum = LAYOUT_ELEMENTS.fetch(key)
            value = enum ? Elements::Enums.to_xml(enum, layout[key]) : number_text(layout[key])
            [tag, value] if value
          end
          if places.empty?
            xml.empty_tag("c:layout") if emit_empty
          else
            xml.tag("c:layout") do
              xml.tag("c:manualLayout") { places.each { |tag, value| xml.empty_tag(tag, { val: value }) } }
            end
          end
        end

        # : (::Array[Elements::ChartSeries] all_series, ::String chart_type) -> ::Array[untyped]
        def group_chart_series(all_series, chart_type)
          groups = [] #: Array[Hash[Symbol, untyped]]
          chart_type = "barChart" if chart_type == "comboChart"
          all_series.each_with_index do |item, index|
            series = attributes_of(item)
            type = series[:type]
            # The type is written as an element name, so only known types are accepted.
            name = type ? CHART_TYPE_MAP[type] || CHART_TYPE_MAP.values.find { |element| element == type.to_s } : chart_type
            raise ArgumentError, "Unknown chart series type: #{type.inspect}. Use one of: #{CHART_TYPE_MAP.keys.map(&:inspect).join(", ")}." unless name

            value_axis = series[:secondary_axis] ? 3 : 2
            group = groups.find { |held| held[:type] == name && held[:val_ax_id] == value_axis }
            groups << (group = { type: name, val_ax_id: value_axis, series: [] }) unless group
            group[:series] << [series, index]
          end
          groups << { type: chart_type, val_ax_id: 2, series: [] } if groups.empty?
          assign_horizontal_axes(groups)
        end

        # Gives each group the id of its horizontal axis. Excel draws a group on the secondary value
        # axis only if the group has a horizontal axis of its own, next to a group on the primary axes.
        # Without such a group, the secondary value axis is the only one of the chart and has the id of the primary one.
        # : (::Array[untyped] groups) -> ::Array[untyped]
        def assign_horizontal_axes(groups)
          with_axes = groups.reject { |group| NO_AXIS_CHARTS.include?(group[:type]) }
          paired = with_axes.any? { |group| group[:val_ax_id] == 2 }
          groups.each do |group|
            secondary = group[:val_ax_id] == 3
            group[:cat_ax_id] = paired && secondary ? 4 : 1
            group.update(val_ax_id: 2, only_secondary: true) if secondary && !paired
          end
        end

        # Returns the direction of the bars of a chart. The type +:bar+ is the one of horizontal bars, as in
        # Excel, and any other chart has vertical ones.
        # : (untyped chart) -> ::String
        def bar_direction(chart)
          Elements::Enums.to_xml(:chart_bar_direction, chart[:bar_direction]) || (%i[bar bar3d].include?(chart[:type]) ? "bar" : "col")
        end

        # : (untyped xml, untyped group, ::Hash[::Symbol, untyped] chart) -> void
        def write_chart_group_xml(xml, group, chart)
          type = group[:type]
          grouping = group[:series].filter_map { |series, _| series[:grouping] }.first || chart[:grouping]
          direction = bar_direction(chart)
          chart, = DslHelpers.chart_options_of_type(CHART_TYPE_MAP.key(type), chart, {})

          xml.tag("c:#{type}") do
            write_enum_xml(xml, "c:ofPieType", :chart_of_pie_type, chart[:of_pie_type], "pie") if type == "ofPieChart"
            if %w[barChart bar3DChart].include?(type)
              xml.empty_tag("c:barDir", { val: direction })
              write_enum_xml(xml, "c:grouping", :chart_grouping, grouping, "clustered")
            elsif GROUPING_CHARTS.include?(type)
              # Lines over clustered columns stand on their own, and the schema has no clustered ones.
              write_enum_xml(xml, "c:grouping", :chart_grouping, (grouping unless grouping.to_s == "clustered"), "standard")
            end
            write_enum_xml(xml, "c:scatterStyle", :chart_scatter_style, chart[:scatter_style], "lineMarker") if type == "scatterChart"
            write_enum_xml(xml, "c:radarStyle", :chart_radar_style, chart[:radar_style], "standard") if type == "radarChart"
            write_flag_xml(xml, "c:varyColors", chart[:vary_colors])
            write_flag_xml(xml, "c:wireframe", chart[:wireframe])

            bare = chart[:band_formats]&.any? && group[:series].none? { |series, _| series[:values] && cached_points(series[:values], series[:values_cache]) }
            group[:series].each { |series, index| write_chart_series_xml(xml, series, index, type, chart, cache_required: bare || false) }
            write_data_labels_xml(xml, chart[:data_labels]) if group_labels?(group[:series], chart[:data_labels])

            write_band_fmts_xml(xml, chart[:band_formats]) if chart[:band_formats]
            write_val_xml(xml, "c:gapWidth", chart[:gap_width])
            write_enum_xml(xml, "c:splitType", :chart_split_type, chart[:split_type])
            write_number_xml(xml, "c:splitPos", chart[:split_position])
            if chart[:custom_split]&.any?
              xml.tag("c:custSplit") do
                chart[:custom_split].each { |index| xml.empty_tag("c:secondPiePt", { val: index }) }
              end
            end
            write_val_xml(xml, "c:secondPieSize", chart[:second_pie_size])
            write_lines_xml(xml, "c:dropLines", chart[:drop_lines])
            write_val_xml(xml, "c:gapDepth", chart[:gap_depth])
            write_val_xml(xml, "c:overlap", chart[:overlap])
            write_enum_xml(xml, "c:shape", :chart_bar_shape, chart[:bar_shape])
            write_val_xml(xml, "c:bubbleScale", chart[:bubble_scale])
            write_flag_xml(xml, "c:showNegBubbles", chart[:show_negative_bubbles])
            write_enum_xml(xml, "c:sizeRepresents", :chart_size_represents, chart[:size_represents])
            # Doughnut charts carry both; Excel's defaults are 0 and 50.
            doughnut = type == "doughnutChart"
            write_val_xml(xml, "c:firstSliceAng", chart[:first_slice_angle] || (0 if doughnut))
            write_val_xml(xml, "c:holeSize", chart[:hole_size] || (50 if doughnut))
            write_lines_xml(xml, "c:serLines", chart[:series_lines])
            write_lines_xml(xml, "c:hiLowLines", chart[:high_low_lines])
            write_up_down_bars_xml(xml, chart[:up_down_bars]) if chart[:up_down_bars]
            write_flag_xml(xml, "c:marker", chart[:marker])
            write_flag_xml(xml, "c:smooth", chart[:smooth])
            unless NO_AXIS_CHARTS.include?(type)
              xml.empty_tag("c:axId", { val: group[:cat_ax_id] })
              xml.empty_tag("c:axId", { val: group[:val_ax_id] })
              xml.empty_tag("c:axId", { val: 3 }) if series_axis?(type, chart)
            end
          end
        end

        # Writes a name that refers to a cell as a reference, and any other as the text it is. Excel shows
        # neither a text nor a name of its own for a reference it cannot read. A name with the text of its cell
        # is that of a file, which has it as a reference.
        # : (untyped xml, ::String name, ::String? cached) -> void
        def write_series_name_xml(xml, name, cached)
          xml.tag("c:tx") do
            ref = name.delete_prefix("=")
            if series_name_reference?(ref) || (cached && ref.include?("!"))
              xml.tag("c:strRef") do
                xml.text_tag("c:f", ref)
                write_str_cache_xml(xml, ref, cached)
              end
            else
              xml.text_tag("c:v", name)
            end
          end
        end

        # Whether the name of a series refers to cells: "S!$B$1", "'My Sheet'!B1", or a defined name with a
        # sheet of this workbook, "S!Total", or with the workbook, "[0]!Total".
        # : (::String name) -> bool
        def series_name_reference?(name)
          SheetReferences.series_name?(name, @sheets.keys)
        end

        # Writes a series. Excel quits when it opens a chart with band formats and no cache in any of its series,
        # so each of them gets one with +cache_required+.
        # : (untyped xml, ::Hash[::Symbol, untyped] series, ::Integer index, ::String type, ::Hash[::Symbol, untyped] chart, ?cache_required: bool) -> void
        def write_chart_series_xml(xml, series, index, type, chart, cache_required: false)
          _, series = DslHelpers.chart_options_of_type(CHART_TYPE_MAP.key(type), {}, series)
          xml.tag("c:ser") do
            xml.empty_tag("c:idx", { val: index })
            xml.empty_tag("c:order", { val: series[:order] || index })
            write_series_name_xml(xml, series[:name], series[:name_cache]) if series[:name]

            # The series schemas order these children spPr, then invertIfNegative, marker, or
            # explosion (by chart type), then dPt.
            write_box_xml(xml, series)
            write_flag_xml(xml, "c:invertIfNegative", series[:invert_if_negative])
            write_val_xml(xml, "c:explosion", series[:explosion])
            write_marker_xml(xml, series[:marker])
            series[:data_points]&.each { |point| write_data_point_xml(xml, point) }
            labels = series[:data_labels]
            labels = chart[:data_labels] if labels.nil? && chart[:data_labels] && !idle_labels?(chart[:data_labels])
            write_data_labels_xml(xml, labels) if labels
            series[:trendlines]&.each { |trendline| write_trendline_xml(xml, trendline) }
            series[:error_bars]&.each { |bars| write_error_bars_xml(xml, bars) }

            points = XY_CHARTS.include?(type)
            numbers = points || series[:category_ref_type] == :number
            write_series_data_xml(xml, points ? "c:xVal" : "c:cat", series[:categories], series[:categories_cache], numbers: numbers)
            write_series_data_xml(xml, points ? "c:yVal" : "c:val", series[:values], series[:values_cache], required: cache_required)
            write_series_data_xml(xml, "c:bubbleSize", series[:bubble_sizes], series[:bubble_sizes_cache])
            # Excel does not open a file with this element of the chart itself, which the schema has too.
            write_flag_xml(xml, "c:bubble3D", chart[:bubble_3d]) if type == "bubbleChart"
            write_flag_xml(xml, "c:smooth", series[:smooth])
            write_enum_xml(xml, "c:shape", :chart_bar_shape, series[:shape])
          end
        end

        # Writes the reference to the cells of the data of a series, with the values that they have.
        # : (untyped xml, ::String tag, ::String? ref, ::Array[untyped]? cached, ?numbers: bool, ?required: bool) -> void
        def write_series_data_xml(xml, tag, ref, cached, numbers: true, required: false)
          return unless ref

          xml.tag(tag) do
            xml.tag(numbers ? "c:numRef" : "c:strRef") do
              xml.text_tag("c:f", ref)
              numbers ? write_num_cache_xml(xml, ref, cached, required: required) : write_str_cache_xml(xml, ref, cached)
            end
          end
        end

        # : (untyped xml, untyped marker) -> void
        def write_marker_xml(xml, marker)
          return if marker.nil? || marker.empty?

          marker = attributes_of(marker)
          xml.tag("c:marker") do
            write_enum_xml(xml, "c:symbol", :chart_marker_style, marker[:symbol])
            write_val_xml(xml, "c:size", marker[:size])
            write_box_xml(xml, marker)
          end
        end

        # : (untyped xml, untyped point) -> void
        def write_data_point_xml(xml, point)
          point = attributes_of(point)
          xml.tag("c:dPt") do
            xml.empty_tag("c:idx", { val: point[:index] || "" })
            write_flag_xml(xml, "c:invertIfNegative", point[:invert_if_negative])
            write_marker_xml(xml, point[:marker])
            write_flag_xml(xml, "c:bubble3D", point[:bubble_3d])
            write_val_xml(xml, "c:explosion", point[:explosion])
            write_box_xml(xml, point)
          end
        end

        # The parts of a data label that are shown or not.
        LABEL_FLAGS = %i[show_legend_key show_value show_category_name show_series_name show_percent show_bubble_size].freeze
        private_constant :LABEL_FLAGS

        # Whether the data labels of a chart show nothing, as in the charts that Excel makes. Those of single points can.
        # : (untyped labels) -> bool
        def idle_labels?(labels)
          held = attributes_of(labels)
          held[:labels].to_a.empty? && held.values_at(*LABEL_FLAGS).all?(false)
        end

        # Whether the data labels of a chart are written next to its series, where a reader takes them for the ones of the
        # chart: if they show nothing, or if a series has others. Each series has labels of its own then, and they are left
        # out for a series without any, which would show them.
        # : (::Array[[::Hash[::Symbol, untyped], ::Integer]] series, untyped labels) -> bool
        def group_labels?(series, labels)
          return false unless labels
          return true if idle_labels?(labels)

          held = attributes_of(labels)
          own = series.map { |attributes, _| attributes[:data_labels] }
          held[:labels].to_a.empty? && own.none?(false) && own.compact.any? { |other| attributes_of(other) != held }
        end

        # : (untyped xml, untyped labels) -> void
        def write_data_labels_xml(xml, labels)
          labels = attributes_of(labels)
          xml.tag("c:dLbls") do
            labels[:labels]&.each { |label| write_data_label_xml(xml, attributes_of(label)) }
            write_data_label_look_xml(xml, labels)
            write_flag_xml(xml, "c:showLeaderLines", labels[:show_leader_lines])
            write_lines_xml(xml, "c:leaderLines", labels[:leader_lines])
          end
        end

        # : (untyped xml, ::Hash[::Symbol, untyped] label) -> void
        def write_data_label_xml(xml, label)
          xml.tag("c:dLbl") do
            xml.empty_tag("c:idx", { val: label[:index] || "" })
            next xml.empty_tag("c:delete", { val: 1 }) if label[:delete]

            write_layout_xml(xml, label[:layout], keys: LABEL_LAYOUT_KEYS, emit_empty: true) if label[:layout]
            write_chart_text_xml(xml, label[:text]) if label[:text]
            write_data_label_look_xml(xml, label)
          end
        end

        # Writes what the labels of a series and the one of a point have in common.
        # : (untyped xml, ::Hash[::Symbol, untyped] label) -> void
        def write_data_label_look_xml(xml, label)
          write_chart_num_fmt_xml(xml, label[:number_format])
          write_box_xml(xml, label)
          write_text_properties_xml(xml, label[:font])
          write_enum_xml(xml, "c:dLblPos", :chart_data_label_position, label[:position])
          write_flag_xml(xml, "c:showLegendKey", label[:show_legend_key])
          write_flag_xml(xml, "c:showVal", label[:show_value])
          write_flag_xml(xml, "c:showCatName", label[:show_category_name])
          write_flag_xml(xml, "c:showSerName", label[:show_series_name])
          write_flag_xml(xml, "c:showPercent", label[:show_percent])
          write_flag_xml(xml, "c:showBubbleSize", label[:show_bubble_size])
          xml.text_tag("c:separator", label[:separator]) if label[:separator]
        end

        # : (untyped xml, untyped trendline) -> void
        def write_trendline_xml(xml, trendline)
          trendline = attributes_of(trendline)
          xml.tag("c:trendline") do
            xml.text_tag("c:name", trendline[:name]) if trendline[:name]
            write_box_xml(xml, trendline)
            write_enum_xml(xml, "c:trendlineType", :chart_trendline_type, trendline[:type], "linear")
            write_val_xml(xml, "c:order", trendline[:order])
            write_val_xml(xml, "c:period", trendline[:period])
            write_number_xml(xml, "c:forward", trendline[:forward])
            write_number_xml(xml, "c:backward", trendline[:backward])
            write_number_xml(xml, "c:intercept", trendline[:intercept])
            write_flag_xml(xml, "c:dispRSqr", trendline[:display_r_squared])
            write_flag_xml(xml, "c:dispEq", trendline[:display_equation])
            write_trendline_label_xml(xml, attributes_of(trendline[:label])) if trendline[:label]
          end
        end

        # : (untyped xml, ::Hash[::Symbol, untyped] label) -> void
        def write_trendline_label_xml(xml, label)
          xml.tag("c:trendlineLbl") do
            write_layout_xml(xml, label[:layout], keys: TITLE_LAYOUT_KEYS)
            write_chart_text_xml(xml, label[:text]) if label[:text]
            write_chart_num_fmt_xml(xml, label[:number_format], unlinked: 0)
            write_box_xml(xml, label)
            write_text_properties_xml(xml, label[:font])
          end
        end

        # : (untyped xml, untyped bars) -> void
        def write_error_bars_xml(xml, bars)
          bars = attributes_of(bars)
          xml.tag("c:errBars") do
            write_enum_xml(xml, "c:errDir", :chart_error_direction, bars[:direction])
            write_enum_xml(xml, "c:errBarType", :chart_error_bar_type, bars[:bar_type], "both")
            write_enum_xml(xml, "c:errValType", :chart_error_value_type, bars[:value_type], "fixedVal")
            write_flag_xml(xml, "c:noEndCap", bars[:no_end_cap])
            xml.tag("c:plus") { xml.tag("c:numRef") { xml.text_tag("c:f", bars[:plus]) } } if bars[:plus]
            xml.tag("c:minus") { xml.tag("c:numRef") { xml.text_tag("c:f", bars[:minus]) } } if bars[:minus]
            write_number_xml(xml, "c:val", bars[:value])
            write_box_xml(xml, bars)
          end
        end

        # : (untyped xml, ::Array[Elements::ChartPivotFormat] pivot_formats) -> void
        def write_chart_pivot_fmts_xml(xml, pivot_formats)
          xml.tag("c:pivotFmts") do
            pivot_formats.each do |format|
              xml.tag("c:pivotFmt") do
                xml.empty_tag("c:idx", { val: format.index || 0 })
                write_box_xml(xml, format)
                marker = format.marker or next
                xml.tag("c:marker") do
                  write_enum_xml(xml, "c:symbol", :chart_marker_style, marker.symbol)
                  write_val_xml(xml, "c:size", marker.size)
                end
              end
            end
          end
        end

        # : (untyped xml, ::Array[Elements::ChartBandFormat] band_formats) -> void
        def write_band_fmts_xml(xml, band_formats)
          xml.tag("c:bandFmts") do
            band_formats.each do |format|
              xml.tag("c:bandFmt") do
                xml.empty_tag("c:idx", { val: format.index || "" })
                write_box_xml(xml, format)
              end
            end
          end
        end

        # : (untyped xml, Elements::ChartUpDownBars bars) -> void
        def write_up_down_bars_xml(xml, bars)
          xml.tag("c:upDownBars") do
            write_val_xml(xml, "c:gapWidth", bars.gap_width)
            { "c:upBars" => bars.up_bars, "c:downBars" => bars.down_bars }.each do |tag, bar|
              bar.nil? || bar.empty? ? xml.empty_tag(tag) : xml.tag(tag) { write_box_xml(xml, bar) }
            end
          end
        end

        # Writes the axes that the groups name, and no other: Excel does not open a file with an axis
        # that no group uses.
        # : (untyped xml, ::Hash[::Symbol, untyped] chart, ::Array[untyped] groups) -> void
        def write_chart_axes_xml(xml, chart, groups)
          secondary, primary = groups.partition { |group| group[:cat_ax_id] == 4 }
          category_axis = chart[:category_axis]
          if value_axis_across?(primary, chart)
            write_val_ax_xml(xml, category_axis, ax_id: 1, default_pos: "b", cross_ax_id: 2)
          else
            write_cat_ax_xml(xml, category_axis)
          end
          beside = { default_pos: "r", default_crosses: "max" }
          if groups.any? { |group| group[:only_secondary] }
            write_val_ax_xml(xml, chart[:secondary_value_axis], ax_id: 2, **beside)
          else
            write_val_ax_xml(xml, chart[:value_axis], ax_id: 2)
          end
          unless secondary.empty?
            write_val_ax_xml(xml, chart[:secondary_value_axis], ax_id: 3, cross_ax_id: 4, **beside)
            write_secondary_horizontal_axis_xml(xml, secondary, chart)
          end

          with_series = groups.select { |group| series_axis?(group[:type], chart) }
          write_series_axis_xml(xml, chart[:series_axis], with_series) unless with_series.empty?
        end

        # : (untyped xml, Elements::ChartAxis? series_axis, ::Array[untyped] groups) -> void
        def write_series_axis_xml(xml, series_axis, groups)
          axis = attributes_of(series_axis)
          # The axis that only the schema asks for is hidden.
          hidden = axis[:delete].nil? ? series_axis.nil? && groups.all? { |group| group[:type] == "line3DChart" } : axis[:delete]
          xml.tag("c:serAx") do
            xml.empty_tag("c:axId", { val: 3 })
            xml.tag("c:scaling") { write_enum_xml(xml, "c:orientation", :chart_axis_orientation, axis[:orientation], "minMax") }
            xml.empty_tag("c:delete", { val: hidden ? 1 : 0 })
            write_enum_xml(xml, "c:axPos", :chart_axis_position, axis[:position], "b")
            write_tick_marks_xml(xml, axis)
            xml.empty_tag("c:crossAx", { val: 2 })
            write_val_xml(xml, "c:tickLblSkip", axis[:tick_label_skip])
            write_val_xml(xml, "c:tickMarkSkip", axis[:tick_mark_skip])
          end
        end

        # Returns whether a group of the type has a series axis: the schema asks for one, or the
        # type can have one and the chart gives its settings.
        # : (::String type, ::Hash[::Symbol, untyped] chart) -> bool
        def series_axis?(type, chart)
          THREE_AXIS_CHARTS.include?(type) || (DEPTH_AXIS_CHARTS.include?(type) && !chart[:series_axis].nil?)
        end

        # Returns whether the horizontal axis of the groups is a value axis.
        # : (::Array[untyped] groups, ::Hash[::Symbol, untyped] chart) -> bool
        def value_axis_across?(groups, chart)
          chart[:category_axis]&.type != :date && groups.all? { |group| XY_CHARTS.include?(group[:type]) }
        end

        # Writes the horizontal axis that belongs to the secondary value axis. It is hidden, as in the
        # files of Excel, which then places the series along the primary one.
        # : (untyped xml, ::Array[untyped] groups, ::Hash[::Symbol, untyped] chart) -> void
        def write_secondary_horizontal_axis_xml(xml, groups, chart)
          category_axis = chart[:category_axis]&.type == :date ? "c:dateAx" : "c:catAx"
          xml.tag(value_axis_across?(groups, chart) ? "c:valAx" : category_axis) do
            xml.empty_tag("c:axId", { val: 4 })
            xml.tag("c:scaling") { xml.empty_tag("c:orientation", { val: "minMax" }) }
            xml.empty_tag("c:delete", { val: 1 })
            xml.empty_tag("c:axPos", { val: "b" })
            xml.empty_tag("c:crossAx", { val: 3 })
          end
        end

        # : (untyped xml, Elements::ChartDataTable data_table) -> void
        def write_chart_data_table_xml(xml, data_table)
          table = attributes_of(data_table)
          xml.tag("c:dTable") do
            write_flag_xml(xml, "c:showHorzBorder", table[:show_horizontal_border])
            write_flag_xml(xml, "c:showVertBorder", table[:show_vertical_border])
            write_flag_xml(xml, "c:showOutline", table[:show_outline])
            write_flag_xml(xml, "c:showKeys", table[:show_keys])
            write_box_xml(xml, table)
            write_text_properties_xml(xml, table[:font])
          end
        end

        # : (untyped xml, Elements::ChartLegend? legend) -> void
        def write_chart_legend_xml(xml, legend)
          legend = attributes_of(legend)
          xml.tag("c:legend") do
            write_enum_xml(xml, "c:legendPos", :chart_legend_position, legend[:position], "r")
            legend[:entries]&.each do |item|
              entry = attributes_of(item)
              xml.tag("c:legendEntry") do
                xml.empty_tag("c:idx", { val: entry[:index] || "" })
                write_flag_xml(xml, "c:delete", entry[:delete])
                write_text_properties_xml(xml, entry[:font]) if entry[:delete].nil?
              end
            end
            write_layout_xml(xml, legend[:layout])
            write_flag_xml(xml, "c:overlay", legend[:overlay])
            write_box_xml(xml, legend)
            write_text_properties_xml(xml, legend[:font])
          end
        end

        # The margins of a printed chart, all of which the file needs, with what Excel writes for them.
        PRINT_MARGINS = {
          b: [:bottom, 0.75].freeze, l: [:left, 0.7].freeze, r: [:right, 0.7].freeze, t: [:top, 0.75].freeze,
          header: [:header, 0.3].freeze, footer: [:footer, 0.3].freeze
        }.freeze #: Hash[Symbol, [Symbol, Float]]
        PRINT_TEXTS = {
          odd_header: "c:oddHeader", odd_footer: "c:oddFooter", even_header: "c:evenHeader", even_footer: "c:evenFooter", first_header: "c:firstHeader", first_footer: "c:firstFooter"
        }.freeze #: Hash[Symbol, String]
        private_constant :PRINT_MARGINS, :PRINT_TEXTS

        # : (untyped xml, Elements::ChartPrintSettings print_settings) -> void
        def write_chart_print_settings_xml(xml, print_settings)
          texts, margins, setup = [print_settings.header_footer, print_settings.page_margins, print_settings.page_setup].map { |part| part&.deconstruct_keys(nil) }
          xml.tag("c:printSettings") do
            xml.tag("c:headerFooter") { PRINT_TEXTS.each { |name, tag| xml.text_tag(tag, texts[name]) if texts[name] } } if texts
            xml.empty_tag("c:pageMargins", PRINT_MARGINS.to_h { |name, (side, margin)| [name, number_text(margins[side]) || margin] }) if margins
            if setup
              xml.empty_tag(
                "c:pageSetup",
                {
                  paperSize: setup[:paper_size], firstPageNumber: setup[:first_page_number], orientation: Elements::Enums.to_xml(:orientation, setup[:orientation]),
                  horizontalDpi: setup[:horizontal_dpi], verticalDpi: setup[:vertical_dpi], copies: setup[:copies]
                }
              )
            end
          end
        end

        # Writes the fill and the line of a part of a chart, or what the block writes for a part with neither.
        #: (untyped xml, untyped part) ?{ () -> void } -> void
        def write_box_xml(xml, part)
          line, fill = part.is_a?(Hash) ? part.values_at(:line, :fill) : part.deconstruct_keys(%i[line fill]).values_at(:line, :fill)
          line = nil if line && line.empty?
          fill = nil if fill && fill.empty?
          if line.nil? && fill.nil?
            yield if block_given?
            return
          end

          xml.tag("c:spPr") do
            if fill&.none?
              xml.empty_tag("a:noFill")
            elsif fill&.color
              xml.tag("a:solidFill") { write_drawing_color_xml(xml, fill.color.to_ooxml) }
            end
            write_chart_line_xml(xml, line) if line
          end
        end

        # : (untyped xml, Elements::DrawingLine line) -> void
        def write_chart_line_xml(xml, line)
          xml.tag("a:ln", { w: stored_number(line.width, :points), cap: line_token(:line_cap, line.cap) }) do
            if line.none?
              xml.empty_tag("a:noFill")
            elsif line.color
              xml.tag("a:solidFill") { write_drawing_color_xml(xml, line.color.to_ooxml) }
            end
            write_preset_dash_xml(xml, line.dash)
            write_line_join_xml(xml, line.join, stored_number(line.miter_limit, :percent))
          end
        end

        # Writes lines that have nothing but their look, unless there are none.
        # : (untyped xml, ::String tag, Elements::ChartLines? lines) -> void
        def write_lines_xml(xml, tag, lines)
          return if lines.nil?

          lines.empty? ? xml.empty_tag(tag) : xml.tag(tag) { write_box_xml(xml, lines) }
        end
      end
    end
  end
end
