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
                  xml.raw(dp[:anchor].to_xml(numbers: dp[:numbers], written: dp[:written], relationship_ids: dp[:relationship_ids]))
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

        # : (untyped chart) -> ::String
        def generate_chart_xml(chart)
          # Charts read from files carry the element name ("lineChart") as their type.
          chart_type = CHART_TYPE_MAP[chart[:type]] || CHART_TYPE_MAP.values.find { |element| element == chart[:type].to_s } || "barChart"
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("c:chartSpace", { "xmlns:c": C_NS, "xmlns:a": A_NS, "xmlns:r": DOC_REL_NS }) do
              xml.empty_tag("c:roundedCorners", { val: chart[:rounded_corners] ? 1 : 0 }) unless chart[:rounded_corners].nil?
              xml.empty_tag("c:style", { val: chart[:style] }) if chart[:style]
              if (prot = chart[:protection])
                xml.tag("c:protection") do
                  xml.empty_tag("c:chartObject", { val: prot[:chart_object] ? 1 : 0 }) unless prot[:chart_object].nil?
                  xml.empty_tag("c:data", { val: prot[:data] ? 1 : 0 }) unless prot[:data].nil?
                  xml.empty_tag("c:formatting", { val: prot[:formatting] ? 1 : 0 }) unless prot[:formatting].nil?
                  xml.empty_tag("c:selection", { val: prot[:selection] ? 1 : 0 }) unless prot[:selection].nil?
                  xml.empty_tag("c:userInterface", { val: prot[:user_interface] ? 1 : 0 }) unless prot[:user_interface].nil?
                end
              end

              xml.tag("c:chart") do
                write_chart_top_title_xml(xml, chart)
                xml.empty_tag("c:autoTitleDeleted", { val: chart[:auto_title_deleted] ? 1 : 0 }) unless chart[:auto_title_deleted].nil?
                write_chart_pivot_fmts_xml(xml, chart[:pivot_formats]) if chart[:pivot_formats] && !chart[:pivot_formats].empty?
                write_view_3d_xml(xml, chart[:view_3d]) if chart[:view_3d]
                write_chart_walls_xml(xml, chart)

                write_plot_area_xml(xml, chart, chart_type)

                write_chart_legend_xml(xml, chart[:legend]) unless chart[:legend].equal?(false)
                xml.empty_tag("c:plotVisOnly", { val: chart[:plot_visible_only] ? 1 : 0 }) unless chart[:plot_visible_only].nil?
                xml.empty_tag("c:dispBlanksAs", { val: Elements::Enums.to_xml(:chart_display_blanks_as, chart[:display_blanks_as]) }) if chart[:display_blanks_as]
                xml.empty_tag("c:showDLblsOverMax", { val: chart[:show_data_labels_over_max] ? 1 : 0 }) unless chart[:show_data_labels_over_max].nil?
              end

              if chart[:chart_fill] || chart[:chart_no_fill] || chart[:chart_line_color] || chart[:chart_line_dash] || chart[:chart_no_line]
                write_simple_sp_pr(
                  xml,
                  fill_color: chart[:chart_fill],
                  no_fill: chart[:chart_no_fill],
                  line_color: chart[:chart_line_color],
                  line_width: chart[:chart_line_width],
                  line_dash: chart[:chart_line_dash],
                  no_line: chart[:chart_no_line]
                )
              end
              write_axis_txpr(xml, nil, chart[:chart_font]) if chart[:chart_font]
              write_chart_print_settings_xml(xml, chart[:print_settings]) if chart[:print_settings]
            end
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
          chart = part[:chart]
          rid = "rId#{part[:rid_index]}"
          write_drawing_anchor_xml(xml, :chart, chart) do
            xml.tag("xdr:graphicFrame", { macro: chart[:frame_macro] || "", fPublished: (1 if chart[:published]) }) do
              # A title given with its formatting is a Hash; its text names the frame.
              chart_title = chart[:title]
              chart_title = chart_title[:text] if chart_title.is_a?(Hash)
              chart_frame_name = chart[:name] || chart_title || "Chart"
              xml.tag("xdr:nvGraphicFramePr") do
                xml.empty_tag(
                  "xdr:cNvPr",
                  {
                    id: part[:id],
                    name: chart_frame_name,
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
          shape = shape.to_h if shape.is_a?(Elements::MetadataRecord)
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
          if shape[:no_line]
            xml.tag("a:ln") { xml.empty_tag("a:noFill") }
          elsif shape[:line_color] || shape[:line_width] || shape[:line_dash] || shape[:line_custom_dash] || shape[:head_end] || shape[:tail_end] || shape[:line_cap] || shape[:line_align] || shape[:line_compound] || shape[:line_join]
            xml.tag(
              "a:ln",
              {
                w: shape[:line_width]&.to_i,
                cap: line_token(:line_cap, shape[:line_cap]),
                algn: line_token(:line_alignment, shape[:line_align], :line_align),
                cmpd: line_token(:line_compound, shape[:line_compound])
              }
            ) do
              if shape[:line_color]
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
        # given in a nested keyword. false and nil write nothing, as they do for the keywords of
        # the 0.3 series.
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
        # drawing with a size and without an end, and a two-cell anchor for any other.
        #: (XmlBuilder xml, Symbol kind, untyped drawing, ?edit_as: String?) { () -> void } -> void
        def write_drawing_anchor_xml(xml, kind, drawing, edit_as: nil)
          place = DslHelpers.placed_drawing(kind, ANCHOR_KEYS.to_h { |key, name| [key, drawing[key] || drawing[name]] })
          from = [place[:from_column], place[:from_row]]
          from_offsets, to_offsets = %i[from to].map do |edge|
            { col_off: stored_number(place[:"#{edge}_column_offset"] || 0, :points), row_off: stored_number(place[:"#{edge}_row_offset"] || 0, :points) }
          end
          if DslHelpers.one_cell_drawing?(place)
            xml.tag("xdr:oneCellAnchor") do
              write_anchor_xml(xml, "from", *from, **from_offsets)
              xml.empty_tag("xdr:ext", { cx: place[:width_emu].to_i, cy: place[:height_emu].to_i })
              yield
            end
          else
            xml.tag("xdr:twoCellAnchor", { editAs: Elements::Enums.to_xml(:edit_as, drawing[:edit_as]) || edit_as }) do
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

        # : (XmlBuilder xml, untyped title_spec, ?overlay: bool) -> void
        def write_chart_title_xml(xml, title_spec, overlay: false)
          overlay_val = overlay ? 1 : 0
          xml.tag("c:title") do
            if title_spec.is_a?(Hash)
              text = title_spec[:text].to_s
              rotation = title_spec[:rotation]
              font = title_spec[:font] || {}
              xml.tag("c:tx") do
                xml.tag("c:rich") do
                  xml.empty_tag("a:bodyPr", { rot: stored_number(rotation, :degrees) })
                  xml.empty_tag("a:lstStyle")
                  xml.tag("a:p") do
                    xml.tag("a:r") do
                      rpr_attrs = { b: (1 if font[:bold]), i: (1 if font[:italic]), sz: stored_font_size(font[:size]) }
                      if font[:color] || font[:name]
                        xml.tag("a:rPr", rpr_attrs) do
                          xml.tag("a:solidFill") { write_drawing_color_xml(xml, font[:color]) } if font[:color]
                          xml.empty_tag("a:latin", { typeface: font[:name] }) if font[:name]
                        end
                      else
                        xml.empty_tag("a:rPr", rpr_attrs)
                      end
                      xml.text_tag("a:t", text)
                    end
                  end
                end
              end
              write_layout_xml(xml, title_spec[:layout], keys: TITLE_LAYOUT_KEYS)
              xml.empty_tag("c:overlay", { val: overlay_val })
              write_title_sp_pr(xml, title_spec)
            else
              xml.tag("c:tx") do
                xml.tag("c:rich") do
                  xml.empty_tag("a:bodyPr")
                  xml.empty_tag("a:lstStyle")
                  xml.tag("a:p") { xml.tag("a:r") { xml.text_tag("a:t", title_spec || "") } }
                end
              end
              xml.empty_tag("c:overlay", { val: overlay_val })
            end
          end
        end

        # : (untyped title_spec, untyped chart, untyped prefix) -> untyped
        def merge_flat_title_styling(title_spec, chart, prefix)
          font_key = :"#{prefix}_font"
          fill_key = :"#{prefix}_fill"
          no_fill_key = :"#{prefix}_no_fill"
          lc_key = :"#{prefix}_line_color"
          lw_key = :"#{prefix}_line_width"
          ld_key = :"#{prefix}_line_dash"
          no_line_key = :"#{prefix}_no_line"
          rot_key = :"#{prefix}_rotation"
          layout_key = :"#{prefix}_layout"
          return title_spec unless chart[font_key] || chart[fill_key] || chart[no_fill_key] ||
                                   chart[lc_key] || chart[lw_key] || chart[ld_key] || chart[no_line_key] || chart[rot_key] || chart[layout_key]

          spec = title_spec.is_a?(Hash) ? title_spec.dup : { text: title_spec }
          spec[:font] ||= chart[font_key] if chart[font_key]
          spec[:fill_color] ||= chart[fill_key] if chart[fill_key]
          spec[:no_fill] = chart[no_fill_key] if spec[:no_fill].nil? && !chart[no_fill_key].nil?
          spec[:line_color] ||= chart[lc_key] if chart[lc_key]
          spec[:line_width] ||= chart[lw_key] if chart[lw_key]
          spec[:line_dash] ||= chart[ld_key] if chart[ld_key]
          spec[:no_line] = chart[no_line_key] if spec[:no_line].nil? && !chart[no_line_key].nil?
          spec[:rotation] ||= chart[rot_key] if chart[rot_key]
          spec[:layout] ||= chart[layout_key] if chart[layout_key]
          spec
        end

        # : (XmlBuilder xml, untyped spec) -> void
        def write_title_sp_pr(xml, spec)
          write_simple_sp_pr_from_hash(xml, spec)
        end

        # : (XmlBuilder xml, ::String tag, untyped spec) -> void
        def write_gridlines_xml(xml, tag, spec)
          write_line_sp_tag(xml, "c:#{tag}", spec)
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

        # Writes the numbers of the cells of a reference. Excel does not open a file with a text, a
        # flag, or an error here, such as that of the header above the values. A cell without a number
        # has no point, as an empty one, and Excel reads all of them again from the sheet.
        # : (XmlBuilder xml, untyped ref) -> void
        def write_num_cache_xml(xml, ref)
          count, values = resolve_sheet_ref(ref)
          return unless values

          xml.tag("c:numCache") do
            xml.text_tag("c:formatCode", "General")
            xml.empty_tag("c:ptCount", { val: count })
            values.each do |i, v|
              next unless v.is_a?(Numeric)

              xml.tag("c:pt", { idx: i }) { xml.text_tag("c:v", v.to_s) }
            end
          end
        end

        # : (XmlBuilder xml, untyped ref) -> void
        def write_str_cache_xml(xml, ref)
          count, values = resolve_sheet_ref(ref)
          return unless values

          xml.tag("c:strCache") do
            xml.empty_tag("c:ptCount", { val: count })
            values.each do |i, v|
              next unless v

              xml.tag("c:pt", { idx: i }) { xml.text_tag("c:v", v.to_s) }
            end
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

        # : (XmlBuilder xml, untyped rotation, untyped font) -> void
        def write_axis_txpr(xml, rotation, font)
          return unless rotation || font

          xml.tag("c:txPr") do
            xml.empty_tag("a:bodyPr", { rot: stored_number(rotation, :degrees) })
            xml.empty_tag("a:lstStyle")
            xml.tag("a:p") do
              xml.tag("a:pPr") do
                rpr_attrs = if font
                              {
                                sz: stored_font_size(font[:size]),
                                b: (1 if font[:bold]),
                                i: (1 if font[:italic])
                              }
                            else
                              XmlBuilder::EMPTY_HASH
                            end
                if font && (font[:color] || font[:name])
                  xml.tag("a:defRPr", rpr_attrs) do
                    xml.tag("a:solidFill") { write_drawing_color_xml(xml, font[:color]) } if font[:color]
                    xml.empty_tag("a:latin", { typeface: font[:name] }) if font[:name]
                  end
                else
                  xml.empty_tag("a:defRPr", rpr_attrs)
                end
              end
              xml.empty_tag("a:endParaRPr")
            end
          end
        end

        # : (XmlBuilder xml, ax_id: ::Integer, prefix: ::Symbol, chart: untyped, ?default_pos: ::String, ?default_crosses: ::String?, ?cross_ax_id: ::Integer) -> void
        def write_val_ax_xml(xml, ax_id:, prefix:, chart:, default_pos: "l", default_crosses: nil, cross_ax_id: 1)
          del_key = :"#{prefix}_delete"
          orient_key = :"#{prefix}_orientation"
          log_key = :"#{prefix}_log_base"
          max_key = :"#{prefix}_scaling_max"
          min_key = :"#{prefix}_scaling_min"
          pos_key = :"#{prefix}_pos"
          major_grid_key = :"#{prefix}_major_gridlines"
          minor_grid_key = :"#{prefix}_minor_gridlines"
          title_key = :"#{prefix}_title"
          num_fmt_key = :"#{prefix}_num_fmt"
          major_tick_key = :"#{prefix}_major_tick_mark"
          minor_tick_key = :"#{prefix}_minor_tick_mark"
          tick_lbl_pos_key = :"#{prefix}_tick_lbl_pos"
          line_color_key = :"#{prefix}_line_color"
          fill_key = :"#{prefix}_fill"
          no_fill_key = :"#{prefix}_no_fill"
          line_dash_key = :"#{prefix}_line_dash"
          line_width_key = :"#{prefix}_line_width"
          no_line_key = :"#{prefix}_no_line"
          rotation_key = :"#{prefix}_label_rotation"
          font_key = :"#{prefix}_font"
          crosses_key = :"#{prefix}_crosses"
          crosses_at_key = :"#{prefix}_crosses_at"
          cross_between_key = :"#{prefix}_cross_between"
          major_unit_key = :"#{prefix}_major_unit"
          minor_unit_key = :"#{prefix}_minor_unit"
          disp_units_key = :"#{prefix}_disp_units"

          xml.tag("c:valAx") do
            xml.empty_tag("c:axId", { val: ax_id })
            xml.tag("c:scaling") do
              xml.empty_tag("c:logBase", { val: chart[log_key] }) if chart[log_key]
              xml.empty_tag("c:orientation", { val: Elements::Enums.to_xml(:chart_axis_orientation, chart[orient_key]) || "minMax" })
              xml.empty_tag("c:max", { val: chart[max_key] }) if chart[max_key]
              xml.empty_tag("c:min", { val: chart[min_key] }) if chart[min_key]
            end
            xml.empty_tag("c:delete", { val: chart[del_key] ? 1 : 0 })
            xml.empty_tag("c:axPos", { val: Elements::Enums.to_xml(:chart_axis_position, chart[pos_key]) || default_pos })
            write_gridlines_xml(xml, "majorGridlines", chart[major_grid_key]) if chart[major_grid_key]
            write_gridlines_xml(xml, "minorGridlines", chart[minor_grid_key]) if chart[minor_grid_key]
            if chart[title_key]
              val_title_spec = merge_flat_title_styling(chart[title_key], chart, title_key)
              write_chart_title_xml(xml, val_title_spec)
            end
            if (vnf = chart[num_fmt_key])
              vnf_hash = vnf.is_a?(Hash) ? vnf : { format_code: vnf }
              xml.empty_tag("c:numFmt", { formatCode: vnf_hash[:format_code] || "", sourceLinked: vnf_hash[:source_linked] ? 1 : 0 })
            end
            xml.empty_tag("c:majorTickMark", { val: Elements::Enums.to_xml(:chart_tick_mark, chart[major_tick_key]) }) if chart[major_tick_key]
            xml.empty_tag("c:minorTickMark", { val: Elements::Enums.to_xml(:chart_tick_mark, chart[minor_tick_key]) }) if chart[minor_tick_key]
            xml.empty_tag("c:tickLblPos", { val: Elements::Enums.to_xml(:chart_tick_label_position, chart[tick_lbl_pos_key]) }) if chart[tick_lbl_pos_key]
            if chart[line_color_key] || chart[fill_key] || chart[no_fill_key] || chart[line_dash_key] || chart[no_line_key]
              xml.tag("c:spPr") do
                xml.empty_tag("a:noFill") if chart[no_fill_key]
                xml.tag("a:solidFill") { write_drawing_color_xml(xml, chart[fill_key]) } if chart[fill_key]
                if chart[line_color_key] || chart[line_dash_key] || chart[no_line_key]
                  write_ln_xml(
                    xml, line_color: chart[line_color_key], line_width: chart[line_width_key], line_dash: chart[line_dash_key], no_line: chart[no_line_key], emu: false
                  )
                end
              end
            end
            write_axis_txpr(xml, chart[rotation_key], chart[font_key])
            xml.empty_tag("c:crossAx", { val: cross_ax_id })
            crosses_val = Elements::Enums.to_xml(:chart_axis_crosses, chart[crosses_key])
            crosses_val ||= default_crosses unless chart[crosses_at_key]
            xml.empty_tag("c:crosses", { val: crosses_val }) if crosses_val
            xml.empty_tag("c:crossesAt", { val: chart[crosses_at_key] }) if !crosses_val && chart[crosses_at_key]
            xml.empty_tag("c:crossBetween", { val: Elements::Enums.to_xml(:chart_axis_cross_between, chart[cross_between_key]) }) if chart[cross_between_key]
            xml.empty_tag("c:majorUnit", { val: chart[major_unit_key] }) if chart[major_unit_key]
            xml.empty_tag("c:minorUnit", { val: chart[minor_unit_key] }) if chart[minor_unit_key]
            write_disp_units_xml(xml, chart[disp_units_key]) if chart[disp_units_key]
          end
        end

        # : (XmlBuilder xml, untyped display_units) -> void
        def write_disp_units_xml(xml, display_units)
          return if display_units.is_a?(Hash) && !display_units[:built_in_unit] && !display_units[:custom_unit]

          xml.tag("c:dispUnits") do
            if display_units.is_a?(Hash)
              xml.empty_tag("c:builtInUnit", { val: Elements::Enums.to_xml(:chart_built_in_unit, display_units[:built_in_unit]) }) if display_units[:built_in_unit]
              xml.empty_tag("c:custUnit", { val: display_units[:custom_unit] }) if display_units[:custom_unit]
              if (dul = display_units[:label])
                xml.tag("c:dispUnitsLbl") do
                  write_simple_sp_pr_from_hash(xml, dul)
                  write_axis_txpr(xml, nil, dul[:font]) if dul[:font]
                end
              end
            else
              xml.empty_tag("c:builtInUnit", { val: Elements::Enums.to_xml(:chart_built_in_unit, display_units) })
            end
          end
        end

        # : (XmlBuilder xml, untyped chart) -> void
        def write_chart_top_title_xml(xml, chart)
          return unless chart[:title]

          title_spec = chart[:title]
          if chart[:title_font] || chart[:title_fill_color] || chart[:title_no_fill] ||
             chart[:title_line_color] || chart[:title_line_width] || chart[:title_line_dash] || chart[:title_no_line] ||
             chart[:title_rotation] || chart[:title_layout]
            title_spec = title_spec.is_a?(Hash) ? title_spec.dup : { text: title_spec }
            title_spec[:font] ||= chart[:title_font] if chart[:title_font]
            title_spec[:fill_color] ||= chart[:title_fill_color] if chart[:title_fill_color]
            title_spec[:no_fill] = chart[:title_no_fill] if title_spec[:no_fill].nil? && !chart[:title_no_fill].nil?
            title_spec[:line_color] ||= chart[:title_line_color] if chart[:title_line_color]
            title_spec[:line_width] ||= chart[:title_line_width] if chart[:title_line_width]
            title_spec[:line_dash] ||= chart[:title_line_dash] if chart[:title_line_dash]
            title_spec[:no_line] = chart[:title_no_line] if title_spec[:no_line].nil? && !chart[:title_no_line].nil?
            title_spec[:rotation] ||= chart[:title_rotation] if chart[:title_rotation]
            title_spec[:layout] ||= chart[:title_layout] if chart[:title_layout]
          end
          write_chart_title_xml(xml, title_spec, overlay: chart[:title_overlay])
        end

        # : (XmlBuilder xml, untyped v3d) -> void
        def write_view_3d_xml(xml, v3d)
          xml.tag("c:view3D") do
            xml.empty_tag("c:rotX", { val: v3d[:rotation_x] }) if v3d[:rotation_x]
            xml.empty_tag("c:hPercent", { val: v3d[:height_percent] }) if v3d[:height_percent]
            xml.empty_tag("c:rotY", { val: v3d[:rotation_y] }) if v3d[:rotation_y]
            xml.empty_tag("c:depthPercent", { val: v3d[:depth_percent] }) if v3d[:depth_percent]
            xml.empty_tag("c:rAngAx", { val: v3d[:right_angle_axes] ? 1 : 0 }) unless v3d[:right_angle_axes].nil?
            xml.empty_tag("c:perspective", { val: v3d[:perspective] }) if v3d[:perspective]
          end
        end

        # : (XmlBuilder xml, untyped chart) -> void
        def write_chart_walls_xml(xml, chart)
          { floor: "floor", side_wall: "sideWall", back_wall: "backWall" }.each do |wall_key, tag|
            next unless (wall = chart[wall_key])

            xml.tag("c:#{tag}") do
              xml.tag("c:spPr") do
                xml.tag("a:solidFill") { write_drawing_color_xml(xml, wall[:fill_color]) } if wall[:fill_color]
                xml.empty_tag("a:noFill") if wall[:no_fill]
                write_ln_xml(xml, line_color: wall[:line_color], line_width: wall[:line_width], line_dash: wall[:line_dash], no_line: wall[:no_line], emu: false) if wall[:line_color] || wall[:line_dash] || wall[:no_line]
              end
            end
          end
        end

        # : (XmlBuilder xml, untyped chart, ::String chart_type) -> void
        def write_plot_area_xml(xml, chart, chart_type)
          xml.tag("c:plotArea") do
            write_layout_xml(xml, chart[:plot_area_layout], emit_empty: true)
            all_series = chart[:series] || []

            groups = group_chart_series(all_series, chart_type)
            groups.each { |grp| write_chart_group_xml(xml, grp, chart) }

            with_axes = groups.reject { |group| NO_AXIS_CHARTS.include?(group[:type]) }
            write_chart_axes_xml(xml, chart, with_axes) unless with_axes.empty?
            write_chart_data_table_xml(xml, chart[:data_table]) if chart[:data_table]

            if chart[:plot_area_fill] || chart[:plot_area_no_fill] || chart[:plot_area_line_color] || chart[:plot_area_line_dash] || chart[:plot_area_no_line]
              write_simple_sp_pr(
                xml,
                fill_color: chart[:plot_area_fill],
                no_fill: chart[:plot_area_no_fill],
                line_color: chart[:plot_area_line_color],
                line_width: chart[:plot_area_line_width],
                line_dash: chart[:plot_area_line_dash],
                no_line: chart[:plot_area_no_line],
                emu: false
              )
            end
          end
        end

        # Writes the +keys+ of a layout that a part of a chart has, or nothing for a part without one
        # unless +emit_empty+ is true.
        # : (XmlBuilder xml, untyped layout, ?keys: ::Array[::Symbol], ?emit_empty: bool) -> void
        def write_layout_xml(xml, layout, keys: LAYOUT_ELEMENTS.keys, emit_empty: false)
          ml_entries = (layout.is_a?(Hash) ? keys : []).filter_map do |key|
            tag_name, enum = LAYOUT_ELEMENTS.fetch(key)
            value = enum ? Elements::Enums.to_xml(enum, layout[key]) : layout[key]
            [tag_name, value] if value
          end
          if ml_entries.empty?
            xml.empty_tag("c:layout") if emit_empty
          else
            xml.tag("c:layout") do
              xml.tag("c:manualLayout") do
                ml_entries.each { |tag_name, val| xml.empty_tag(tag_name, { val: val }) }
              end
            end
          end
        end

        # : (untyped all_series, ::String chart_type) -> ::Array[untyped]
        def group_chart_series(all_series, chart_type)
          groups = []
          all_series.each_with_index do |ser, idx|
            raw_type = ser[:type]
            s_type = if raw_type
                       # The type is written as an element name, so only known types are accepted.
                       CHART_TYPE_MAP[raw_type] || CHART_TYPE_MAP.values.find { |element| element == raw_type.to_s } ||
                         raise(ArgumentError, "Unknown chart series type: #{raw_type.inspect}. Use one of: #{CHART_TYPE_MAP.keys.map(&:inspect).join(", ")}.")
                     elsif chart_type == "comboChart"
                       "barChart"
                     else
                       chart_type
                     end
            s_sec = ser[:secondary_axis]
            s_val_ax = s_sec ? 3 : 2

            group = groups.find { |g| g[:type] == s_type && g[:val_ax_id] == s_val_ax }
            if group
              group[:series] << [ser, idx]
            else
              groups << { type: s_type, val_ax_id: s_val_ax, series: [[ser, idx]] }
            end
          end

          if groups.empty?
            groups << { type: (chart_type == "comboChart" ? "barChart" : chart_type), val_ax_id: 2, series: [] }
          end
          assign_horizontal_axes(groups)
        end

        # Gives each group the id of its horizontal axis. Excel draws a group on the secondary value
        # axis only if the group has a horizontal axis of its own, next to a group on the primary axes.
        # : (::Array[untyped] groups) -> ::Array[untyped]
        def assign_horizontal_axes(groups)
          with_axes = groups.reject { |group| NO_AXIS_CHARTS.include?(group[:type]) }
          paired = with_axes.any? { |group| group[:val_ax_id] == 2 }
          groups.each { |group| group[:cat_ax_id] = paired && group[:val_ax_id] == 3 ? 4 : 1 }
        end

        # Returns the direction of the bars of a chart. The type +:bar+ is the one of horizontal bars, as in
        # Excel, and any other chart has vertical ones.
        # : (untyped chart) -> ::String
        def bar_direction(chart)
          Elements::Enums.to_xml(:chart_bar_direction, chart[:bar_direction]) || (%i[bar bar3d].include?(chart[:type]) ? "bar" : "col")
        end

        # : (XmlBuilder xml, untyped grp, untyped chart) -> void
        def write_chart_group_xml(xml, grp, chart)
          g_type = grp[:type]
          g_val_ax = grp[:val_ax_id]
          g_no_axes = NO_AXIS_CHARTS.include?(g_type)
          type = CHART_TYPE_MAP.key(g_type)
          grouping = grp[:series].filter_map { |ser, _| ser[:grouping] }.first || chart[:grouping]
          direction = bar_direction(chart)
          chart, = DslHelpers.chart_options_of_type(type, chart, {})

          xml.tag("c:#{g_type}") do
            xml.empty_tag("c:ofPieType", { val: Elements::Enums.to_xml(:chart_of_pie_type, chart[:of_pie_type]) || "pie" }) if g_type == "ofPieChart"
            if %w[barChart bar3DChart].include?(g_type)
              xml.empty_tag("c:barDir", { val: direction })
              xml.empty_tag("c:grouping", { val: Elements::Enums.to_xml(:chart_grouping, grouping) || "clustered" })
            elsif GROUPING_CHARTS.include?(g_type)
              # Lines over clustered columns stand on their own, and the schema has no clustered ones.
              grouping = nil if grouping.to_s == "clustered"
              xml.empty_tag("c:grouping", { val: Elements::Enums.to_xml(:chart_grouping, grouping) || "standard" })
            end
            xml.empty_tag("c:scatterStyle", { val: Elements::Enums.to_xml(:chart_scatter_style, chart[:scatter_style]) || "lineMarker" }) if g_type == "scatterChart"
            xml.empty_tag("c:radarStyle", { val: Elements::Enums.to_xml(:chart_radar_style, chart[:radar_style]) || "standard" }) if g_type == "radarChart"
            xml.empty_tag("c:varyColors", { val: chart[:vary_colors] ? 1 : 0 }) unless chart[:vary_colors].nil?
            xml.empty_tag("c:wireframe", { val: chart[:wireframe] ? 1 : 0 }) unless chart[:wireframe].nil?

            grp[:series].each { |ser, idx| write_chart_series_xml(xml, ser, idx, g_type, chart) }

            write_band_fmts_xml(xml, chart[:band_formats]) if chart[:band_formats]
            xml.empty_tag("c:gapWidth", { val: chart[:gap_width] }) if chart[:gap_width]
            xml.empty_tag("c:splitType", { val: Elements::Enums.to_xml(:chart_split_type, chart[:split_type]) }) if chart[:split_type]
            xml.empty_tag("c:splitPos", { val: chart[:split_position] }) if chart[:split_position]
            if chart[:custom_split]&.any?
              xml.tag("c:custSplit") do
                chart[:custom_split].each { |idx| xml.empty_tag("c:secondPiePt", { val: idx || "" }) }
              end
            end
            xml.empty_tag("c:secondPieSize", { val: chart[:second_pie_size] }) if chart[:second_pie_size]
            write_line_sp_tag(xml, "c:dropLines", chart[:drop_lines]) if chart[:drop_lines]
            xml.empty_tag("c:gapDepth", { val: chart[:gap_depth] }) if chart[:gap_depth]
            xml.empty_tag("c:overlap", { val: chart[:overlap] }) if chart[:overlap]
            xml.empty_tag("c:shape", { val: Elements::Enums.to_xml(:chart_bar_shape, chart[:bar_shape]) }) if chart[:bar_shape]
            xml.empty_tag("c:bubbleScale", { val: chart[:bubble_scale] }) if chart[:bubble_scale]
            xml.empty_tag("c:showNegBubbles", { val: chart[:show_negative_bubbles] ? 1 : 0 }) unless chart[:show_negative_bubbles].nil?
            xml.empty_tag("c:sizeRepresents", { val: Elements::Enums.to_xml(:chart_size_represents, chart[:size_represents]) }) if chart[:size_represents]
            # Doughnut charts carry both; Excel's defaults are 0 and 50.
            first_slice_angle = chart[:first_slice_angle] || (0 if g_type == "doughnutChart")
            hole_size = chart[:hole_size] || (50 if g_type == "doughnutChart")
            xml.empty_tag("c:firstSliceAng", { val: first_slice_angle }) if first_slice_angle
            xml.empty_tag("c:holeSize", { val: hole_size }) if hole_size
            write_line_sp_tag(xml, "c:serLines", chart[:series_lines]) if chart[:series_lines]
            write_line_sp_tag(xml, "c:hiLowLines", chart[:high_low_lines]) if chart[:high_low_lines]
            write_up_down_bars_xml(xml, chart[:up_down_bars]) if chart[:up_down_bars]
            xml.empty_tag("c:marker", { val: chart[:marker] ? 1 : 0 }) unless chart[:marker].nil?
            xml.empty_tag("c:smooth", { val: chart[:smooth] ? 1 : 0 }) unless chart[:smooth].nil?
            unless g_no_axes
              xml.empty_tag("c:axId", { val: grp[:cat_ax_id] })
              xml.empty_tag("c:axId", { val: g_val_ax })
              xml.empty_tag("c:axId", { val: 3 }) if series_axis?(g_type, chart)
            end
          end
        end

        # Writes a name that refers to a cell as a reference, and any other as the text it is. Excel shows
        # neither a text nor a name of its own for a reference it cannot read.
        # : (XmlBuilder xml, ::String name) -> void
        def write_series_name_xml(xml, name)
          xml.tag("c:tx") do
            ref = name.delete_prefix("=")
            if series_name_reference?(ref)
              xml.tag("c:strRef") do
                xml.text_tag("c:f", ref)
                write_str_cache_xml(xml, ref)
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
          return true if name.match?(SERIES_NAME_REFERENCE)

          sheet, defined_name = name.split("!", 2)
          return false unless sheet && defined_name

          defined_name.match?(/\A[^\s!]+\z/) && !DslHelpers.sheet_place(@sheets.keys, sheet).nil?
        end

        # : (XmlBuilder xml, untyped ser, ::Integer idx, ::String g_type, untyped chart) -> void
        def write_chart_series_xml(xml, ser, idx, g_type, chart)
          _, ser = DslHelpers.chart_options_of_type(CHART_TYPE_MAP.key(g_type), {}, ser)
          ser_order = ser[:order] || idx
          xml.tag("c:ser") do
            xml.empty_tag("c:idx", { val: idx })
            xml.empty_tag("c:order", { val: ser_order })
            write_series_name_xml(xml, ser[:name].to_s) if ser[:name]

            # The series schemas order these children spPr, then invertIfNegative, marker, or
            # explosion (by chart type), then dPt.
            write_series_sp_pr_xml(xml, ser)
            xml.empty_tag("c:invertIfNegative", { val: ser[:invert_if_negative] ? 1 : 0 }) unless ser[:invert_if_negative].nil?
            xml.empty_tag("c:explosion", { val: ser[:explosion] }) if ser[:explosion]
            write_marker_xml(xml, ser)
            ser[:data_points]&.each { |dp| write_data_point_xml(xml, dp) }

            if (dl = ser[:data_labels].nil? ? chart[:data_labels] : ser[:data_labels])
              write_data_labels_xml(xml, dl)
            end
            part_list(ser[:trendlines]).each { |tl| write_trendline_xml(xml, tl) }
            part_list(ser[:error_bars]).each { |eb| write_error_bars_xml(xml, eb) }

            uses_xy = XY_CHARTS.include?(g_type)
            cat_tag = uses_xy ? "xVal" : "cat"
            val_tag = uses_xy ? "yVal" : "val"
            cat_ref = ser[:categories]
            if cat_ref
              xml.tag("c:#{cat_tag}") do
                if uses_xy || ser[:category_ref_type] == :num
                  xml.tag("c:numRef") do
                    xml.text_tag("c:f", cat_ref)
                    write_num_cache_xml(xml, cat_ref)
                  end
                else
                  xml.tag("c:strRef") do
                    xml.text_tag("c:f", cat_ref)
                    write_str_cache_xml(xml, cat_ref)
                  end
                end
              end
            end
            val_ref = ser[:values]
            if val_ref
              xml.tag("c:#{val_tag}") do
                xml.tag("c:numRef") do
                  xml.text_tag("c:f", val_ref)
                  write_num_cache_xml(xml, val_ref)
                end
              end
            end
            if ser[:bubble_sizes]
              xml.tag("c:bubbleSize") do
                xml.tag("c:numRef") do
                  xml.text_tag("c:f", ser[:bubble_sizes])
                  write_num_cache_xml(xml, ser[:bubble_sizes])
                end
              end
            end
            # Excel does not open a file with this element of the chart itself, which the schema has too.
            xml.empty_tag("c:bubble3D", { val: chart[:bubble_3d] ? 1 : 0 }) if g_type == "bubbleChart" && !chart[:bubble_3d].nil?
            xml.empty_tag("c:smooth", { val: ser[:smooth] ? 1 : 0 }) unless ser[:smooth].nil?
            xml.empty_tag("c:shape", { val: Elements::Enums.to_xml(:chart_bar_shape, ser[:shape]) }) if ser[:shape]
          end
        end

        # : (XmlBuilder xml, untyped ser) -> void
        def write_series_sp_pr_xml(xml, ser)
          has_ln = ser[:line_color] || ser[:no_line] || ser[:line_width] || ser[:line_cap] || ser[:line_join] || ser[:line_dash]
          return unless ser[:fill_color] || ser[:no_fill] || has_ln

          xml.tag("c:spPr") do
            xml.tag("a:solidFill") { write_drawing_color_xml(xml, ser[:fill_color]) } if ser[:fill_color]
            xml.empty_tag("a:noFill") if ser[:no_fill]
            if has_ln
              lw = ser[:line_width] ? (ser[:line_width] * 12_700).to_i : nil
              xml.tag("a:ln", { w: lw, cap: line_token(:line_cap, ser[:line_cap]) }) do
                xml.empty_tag("a:noFill") if ser[:no_line]
                xml.tag("a:solidFill") { write_drawing_color_xml(xml, ser[:line_color]) } if ser[:line_color]
                write_preset_dash_xml(xml, ser[:line_dash])
                write_line_join_xml(xml, ser[:line_join], ser[:line_miter_limit])
              end
            end
          end
        end

        # : (XmlBuilder xml, untyped source) -> void
        def write_marker_xml(xml, source)
          has_sp = source[:marker_fill] || source[:marker_no_fill] || source[:marker_line_color] || source[:marker_line_dash] || source[:marker_no_line]
          return unless source[:marker_symbol] || source[:marker_size] || has_sp

          xml.tag("c:marker") do
            xml.empty_tag("c:symbol", { val: Elements::Enums.to_xml(:chart_marker_style, source[:marker_symbol]) }) if source[:marker_symbol]
            xml.empty_tag("c:size", { val: source[:marker_size] }) if source[:marker_size]
            if has_sp
              xml.tag("c:spPr") do
                xml.empty_tag("a:noFill") if source[:marker_no_fill]
                xml.tag("a:solidFill") { write_drawing_color_xml(xml, source[:marker_fill]) } if source[:marker_fill]
                if source[:marker_no_line]
                  xml.tag("a:ln") { xml.empty_tag("a:noFill") }
                elsif source[:marker_line_color] || source[:marker_line_dash]
                  lw = source[:marker_line_width] ? (source[:marker_line_width] * 12_700).to_i : nil
                  xml.tag("a:ln", { w: lw }) do
                    xml.tag("a:solidFill") { write_drawing_color_xml(xml, source[:marker_line_color]) } if source[:marker_line_color]
                    write_preset_dash_xml(xml, source[:marker_line_dash])
                  end
                end
              end
            end
          end
        end

        # : (XmlBuilder xml, untyped data_point) -> void
        def write_data_point_xml(xml, data_point)
          xml.tag("c:dPt") do
            xml.empty_tag("c:idx", { val: data_point[:index] || "" })
            xml.empty_tag("c:invertIfNegative", { val: data_point[:invert_if_negative] ? 1 : 0 }) unless data_point[:invert_if_negative].nil?
            write_marker_xml(xml, data_point)
            xml.empty_tag("c:bubble3D", { val: data_point[:bubble_3d] ? 1 : 0 }) unless data_point[:bubble_3d].nil?
            xml.empty_tag("c:explosion", { val: data_point[:explosion] }) if data_point[:explosion]
            has_ln = data_point[:no_line] || data_point[:line_color] || data_point[:line_width] || data_point[:line_dash]
            if data_point[:fill_color] || data_point[:no_fill] || has_ln
              xml.tag("c:spPr") do
                xml.tag("a:solidFill") { write_drawing_color_xml(xml, data_point[:fill_color]) } if data_point[:fill_color]
                xml.empty_tag("a:noFill") if data_point[:no_fill]
                write_ln_xml(xml, line_color: data_point[:line_color], line_width: data_point[:line_width], line_dash: data_point[:line_dash], no_line: data_point[:no_line])
              end
            end
          end
        end

        # : (XmlBuilder xml, untyped data_labels) -> void
        def write_data_labels_xml(xml, data_labels)
          xml.tag("c:dLbls") do
            data_labels[:labels]&.each do |lbl|
              xml.tag("c:dLbl") do
                xml.empty_tag("c:idx", { val: lbl[:index] || "" })
                if lbl[:delete]
                  xml.empty_tag("c:delete", { val: 1 })
                else
                  write_layout_xml(xml, lbl[:layout], keys: LABEL_LAYOUT_KEYS, emit_empty: true) if lbl[:layout]
                  if lbl[:text]
                    xml.tag("c:tx") do
                      xml.tag("c:rich") do
                        xml.empty_tag("a:bodyPr")
                        xml.empty_tag("a:lstStyle")
                        xml.tag("a:p") { xml.tag("a:r") { xml.text_tag("a:t", lbl[:text]) } }
                      end
                    end
                  end
                  if (lnf = lbl[:number_format])
                    lnf = { format_code: lnf } unless lnf.is_a?(Hash)
                    xml.empty_tag("c:numFmt", { formatCode: lnf[:format_code] || "", sourceLinked: (1 if lnf[:source_linked]) })
                  end
                  write_simple_sp_pr_from_hash(xml, lbl)
                  write_axis_txpr(xml, nil, lbl[:font]) if lbl[:font]
                  write_data_label_flags_xml(xml, lbl)
                end
              end
            end
            if (nf = data_labels[:number_format])
              nf = { format_code: nf } unless nf.is_a?(Hash)
              xml.empty_tag("c:numFmt", { formatCode: nf[:format_code] || "", sourceLinked: (1 if nf[:source_linked]) })
            end
            write_simple_sp_pr_from_hash(xml, data_labels)
            write_axis_txpr(xml, nil, data_labels[:font]) if data_labels[:font]
            write_data_label_flags_xml(xml, data_labels)
            xml.empty_tag("c:showLeaderLines", { val: data_labels[:show_leader_lines] ? 1 : 0 }) unless data_labels[:show_leader_lines].nil?
            write_line_sp_tag(xml, "c:leaderLines", data_labels[:leader_lines]) if data_labels[:leader_lines]
          end
        end

        # : (XmlBuilder xml, untyped lbl) -> void
        def write_data_label_flags_xml(xml, lbl)
          xml.empty_tag("c:dLblPos", { val: Elements::Enums.to_xml(:chart_data_label_position, lbl[:position]) }) if lbl[:position]
          xml.empty_tag("c:showLegendKey", { val: lbl[:show_legend_key] ? 1 : 0 }) unless lbl[:show_legend_key].nil?
          xml.empty_tag("c:showVal", { val: lbl[:show_value] ? 1 : 0 }) unless lbl[:show_value].nil?
          xml.empty_tag("c:showCatName", { val: lbl[:show_category_name] ? 1 : 0 }) unless lbl[:show_category_name].nil?
          xml.empty_tag("c:showSerName", { val: lbl[:show_series_name] ? 1 : 0 }) unless lbl[:show_series_name].nil?
          xml.empty_tag("c:showPercent", { val: lbl[:show_percent] ? 1 : 0 }) unless lbl[:show_percent].nil?
          xml.empty_tag("c:showBubbleSize", { val: lbl[:show_bubble_size] ? 1 : 0 }) unless lbl[:show_bubble_size].nil?
          xml.text_tag("c:separator", lbl[:separator]) if lbl[:separator]
        end

        # Returns the parts of a series that are given as one Hash or as an Array of them.
        # : (untyped value) -> untyped
        def part_list(value)
          value.is_a?(Hash) ? [value] : value || []
        end

        # : (XmlBuilder xml, untyped trendline) -> void
        def write_trendline_xml(xml, trendline)
          xml.tag("c:trendline") do
            xml.text_tag("c:name", trendline[:name]) if trendline[:name]
            if trendline[:line_color] || trendline[:line_width] || trendline[:line_dash] || trendline[:no_line]
              xml.tag("c:spPr") do
                write_ln_xml(xml, line_color: trendline[:line_color], line_width: trendline[:line_width], line_dash: trendline[:line_dash], no_line: trendline[:no_line])
              end
            end
            xml.empty_tag("c:trendlineType", { val: Elements::Enums.to_xml(:chart_trendline_type, trendline[:type]) || "linear" })
            xml.empty_tag("c:order", { val: trendline[:order] }) if trendline[:order]
            xml.empty_tag("c:period", { val: trendline[:period] }) if trendline[:period]
            xml.empty_tag("c:forward", { val: trendline[:forward] }) if trendline[:forward]
            xml.empty_tag("c:backward", { val: trendline[:backward] }) if trendline[:backward]
            xml.empty_tag("c:intercept", { val: trendline[:intercept] }) if trendline[:intercept]
            xml.empty_tag("c:dispRSqr", { val: trendline[:display_r_squared] ? 1 : 0 }) unless trendline[:display_r_squared].nil?
            xml.empty_tag("c:dispEq", { val: trendline[:display_equation] ? 1 : 0 }) unless trendline[:display_equation].nil?
            if (lbl = trendline[:label])
              xml.tag("c:trendlineLbl") do
                write_layout_xml(xml, lbl[:layout], keys: TITLE_LAYOUT_KEYS)
                if lbl[:text]
                  xml.tag("c:tx") do
                    xml.tag("c:rich") do
                      xml.empty_tag("a:bodyPr")
                      xml.empty_tag("a:lstStyle")
                      xml.tag("a:p") { xml.tag("a:r") { xml.text_tag("a:t", lbl[:text]) } }
                    end
                  end
                end
                if (nf = lbl[:number_format])
                  nf_src = nf.is_a?(Hash) ? nf : { format_code: nf }
                  nf_linked = nf_src[:source_linked] ? 1 : 0
                  xml.empty_tag("c:numFmt", { formatCode: nf_src[:format_code] || "", sourceLinked: nf_linked })
                end
                write_simple_sp_pr_from_hash(xml, lbl)
                write_axis_txpr(xml, nil, lbl[:font]) if lbl[:font]
              end
            end
          end
        end

        # : (XmlBuilder xml, untyped err_bars) -> void
        def write_error_bars_xml(xml, err_bars)
          xml.tag("c:errBars") do
            xml.empty_tag("c:errDir", { val: Elements::Enums.to_xml(:chart_error_direction, err_bars[:direction]) }) if err_bars[:direction]
            xml.empty_tag("c:errBarType", { val: Elements::Enums.to_xml(:chart_error_bar_type, err_bars[:bar_type]) || "both" })
            xml.empty_tag("c:errValType", { val: Elements::Enums.to_xml(:chart_error_value_type, err_bars[:value_type]) || "fixedVal" })
            xml.empty_tag("c:noEndCap", { val: err_bars[:no_end_cap] ? 1 : 0 }) unless err_bars[:no_end_cap].nil?
            xml.tag("c:plus") { xml.tag("c:numRef") { xml.text_tag("c:f", err_bars[:plus]) } } if err_bars[:plus]
            xml.tag("c:minus") { xml.tag("c:numRef") { xml.text_tag("c:f", err_bars[:minus]) } } if err_bars[:minus]
            xml.empty_tag("c:val", { val: err_bars[:value] }) if err_bars[:value]
            write_simple_sp_pr_from_hash(xml, err_bars)
          end
        end

        # : (XmlBuilder xml, untyped pivot_formats) -> void
        def write_chart_pivot_fmts_xml(xml, pivot_formats)
          xml.tag("c:pivotFmts") do
            pivot_formats.each do |pf|
              xml.tag("c:pivotFmt") do
                xml.empty_tag("c:idx", { val: pf[:index] || 0 })
                write_simple_sp_pr_from_hash(xml, pf)
                if (m = pf[:marker])
                  xml.tag("c:marker") do
                    xml.empty_tag("c:symbol", { val: Elements::Enums.to_xml(:chart_marker_style, m[:symbol]) }) if m[:symbol]
                    xml.empty_tag("c:size", { val: m[:size] }) if m[:size]
                  end
                end
              end
            end
          end
        end

        # : (XmlBuilder xml, untyped band_formats) -> void
        def write_band_fmts_xml(xml, band_formats)
          xml.tag("c:bandFmts") do
            band_formats.each do |bf|
              xml.tag("c:bandFmt") do
                xml.empty_tag("c:idx", { val: bf[:index] || "" })
                write_simple_sp_pr_from_hash(xml, bf)
              end
            end
          end
        end

        # : (XmlBuilder xml, untyped udb) -> void
        def write_up_down_bars_xml(xml, udb)
          xml.tag("c:upDownBars") do
            xml.empty_tag("c:gapWidth", { val: udb[:gap_width] }) if udb.is_a?(Hash) && udb[:gap_width]
            %i[up_bars down_bars].each do |bar_key|
              tag = bar_key == :up_bars ? "c:upBars" : "c:downBars"
              bar = udb.is_a?(Hash) ? udb[bar_key] : nil
              if bar && (bar[:fill_color] || bar[:no_fill] || bar[:line_color] || bar[:line_width] || bar[:line_dash] || bar[:no_line])
                xml.tag(tag) { write_simple_sp_pr_from_hash(xml, bar) }
              else
                xml.empty_tag(tag)
              end
            end
          end
        end

        # Writes the axes that the groups name, and no other: Excel does not open a file with an axis
        # that no group uses.
        # : (XmlBuilder xml, untyped chart, ::Array[untyped] groups) -> void
        def write_chart_axes_xml(xml, chart, groups)
          secondary, primary = groups.partition { |group| group[:cat_ax_id] == 4 }
          value_axes = groups.map { |group| group[:val_ax_id] }.uniq
          cross_ax_id = value_axes.min
          if value_axis_across?(primary, chart)
            write_val_ax_xml(xml, ax_id: 1, prefix: :cat_axis, chart: chart, default_pos: "b", cross_ax_id: cross_ax_id)
          else
            write_cat_ax_xml(xml, chart, cross_ax_id)
          end
          write_val_ax_xml(xml, ax_id: 2, prefix: :val_axis, chart: chart, default_pos: "l") if value_axes.include?(2)
          write_val_ax_xml(xml, ax_id: 3, prefix: :sec_val_axis, chart: chart, default_pos: "r", default_crosses: "max", cross_ax_id: secondary.empty? ? 1 : 4) if value_axes.include?(3)
          write_secondary_horizontal_axis_xml(xml, secondary, chart) unless secondary.empty?

          with_series = groups.select { |group| series_axis?(group[:type], chart) }
          return if with_series.empty?

          # The axis that only the schema asks for is hidden.
          hidden = chart.fetch(:ser_axis_delete) { !chart[:series_axis] && with_series.all? { |group| group[:type] == "line3DChart" } }
          xml.tag("c:serAx") do
            xml.empty_tag("c:axId", { val: 3 })
            xml.tag("c:scaling") { xml.empty_tag("c:orientation", { val: Elements::Enums.to_xml(:chart_axis_orientation, chart[:ser_axis_orientation]) || "minMax" }) }
            xml.empty_tag("c:delete", { val: hidden ? 1 : 0 })
            xml.empty_tag("c:axPos", { val: Elements::Enums.to_xml(:chart_axis_position, chart[:ser_axis_pos]) || "b" })
            xml.empty_tag("c:majorTickMark", { val: Elements::Enums.to_xml(:chart_tick_mark, chart[:ser_axis_major_tick_mark]) }) if chart[:ser_axis_major_tick_mark]
            xml.empty_tag("c:minorTickMark", { val: Elements::Enums.to_xml(:chart_tick_mark, chart[:ser_axis_minor_tick_mark]) }) if chart[:ser_axis_minor_tick_mark]
            xml.empty_tag("c:tickLblPos", { val: Elements::Enums.to_xml(:chart_tick_label_position, chart[:ser_axis_tick_lbl_pos]) }) if chart[:ser_axis_tick_lbl_pos]
            xml.empty_tag("c:crossAx", { val: 2 })
            xml.empty_tag("c:tickLblSkip", { val: chart[:ser_axis_tick_lbl_skip] }) if chart[:ser_axis_tick_lbl_skip]
            xml.empty_tag("c:tickMarkSkip", { val: chart[:ser_axis_tick_mark_skip] }) if chart[:ser_axis_tick_mark_skip]
          end
        end

        # Returns whether a group of the type has a series axis: the schema asks for one, or the
        # type can have one and the chart gives its settings.
        # : (::String type, untyped chart) -> bool
        def series_axis?(type, chart)
          THREE_AXIS_CHARTS.include?(type) || (DEPTH_AXIS_CHARTS.include?(type) && chart.any? { |key, value| value && key.start_with?("ser_axis_", "series_axis") })
        end

        # Returns whether the horizontal axis of the groups is a value axis.
        # : (::Array[untyped] groups, untyped chart) -> bool
        def value_axis_across?(groups, chart)
          chart[:cat_axis_type] != :date && groups.all? { |group| XY_CHARTS.include?(group[:type]) }
        end

        # Writes the horizontal axis that belongs to the secondary value axis. It is hidden, as in the
        # files of Excel, which then places the series along the primary one.
        # : (XmlBuilder xml, ::Array[untyped] groups, untyped chart) -> void
        def write_secondary_horizontal_axis_xml(xml, groups, chart)
          category_axis = chart[:cat_axis_type] == :date ? "c:dateAx" : "c:catAx"
          xml.tag(value_axis_across?(groups, chart) ? "c:valAx" : category_axis) do
            xml.empty_tag("c:axId", { val: 4 })
            xml.tag("c:scaling") { xml.empty_tag("c:orientation", { val: "minMax" }) }
            xml.empty_tag("c:delete", { val: 1 })
            xml.empty_tag("c:axPos", { val: "b" })
            xml.empty_tag("c:crossAx", { val: 3 })
          end
        end

        # Writes the category or date axis of a chart.
        # : (XmlBuilder xml, untyped chart, ::Integer cross_ax_id) -> void
        def write_cat_ax_xml(xml, chart, cross_ax_id)
          el_name = chart[:cat_axis_type] == :date ? "c:dateAx" : "c:catAx"
          xml.tag(el_name) do
            xml.empty_tag("c:axId", { val: 1 })
            xml.tag("c:scaling") do
              xml.empty_tag("c:logBase", { val: chart[:cat_axis_log_base] }) if chart[:cat_axis_log_base]
              xml.empty_tag("c:orientation", { val: Elements::Enums.to_xml(:chart_axis_orientation, chart[:cat_axis_orientation]) || "minMax" })
              xml.empty_tag("c:max", { val: chart[:cat_axis_scaling_max] }) if chart[:cat_axis_scaling_max]
              xml.empty_tag("c:min", { val: chart[:cat_axis_scaling_min] }) if chart[:cat_axis_scaling_min]
            end
            xml.empty_tag("c:delete", { val: chart[:cat_axis_delete] ? 1 : 0 })
            xml.empty_tag("c:axPos", { val: Elements::Enums.to_xml(:chart_axis_position, chart[:cat_axis_pos]) || "b" })
            write_gridlines_xml(xml, "majorGridlines", chart[:cat_axis_major_gridlines]) if chart[:cat_axis_major_gridlines]
            write_gridlines_xml(xml, "minorGridlines", chart[:cat_axis_minor_gridlines]) if chart[:cat_axis_minor_gridlines]
            if chart[:cat_axis_title]
              cat_title_spec = merge_flat_title_styling(chart[:cat_axis_title], chart, :cat_axis_title)
              write_chart_title_xml(xml, cat_title_spec)
            end
            if (cnf = chart[:cat_axis_num_fmt])
              # A String is the format code, as for the value axis.
              cnf = { format_code: cnf } unless cnf.is_a?(Hash)
              xml.empty_tag("c:numFmt", { formatCode: cnf[:format_code] || "", sourceLinked: cnf[:source_linked] ? 1 : 0 })
            end
            xml.empty_tag("c:majorTickMark", { val: Elements::Enums.to_xml(:chart_tick_mark, chart[:cat_axis_major_tick_mark]) }) if chart[:cat_axis_major_tick_mark]
            xml.empty_tag("c:minorTickMark", { val: Elements::Enums.to_xml(:chart_tick_mark, chart[:cat_axis_minor_tick_mark]) }) if chart[:cat_axis_minor_tick_mark]
            xml.empty_tag("c:tickLblPos", { val: Elements::Enums.to_xml(:chart_tick_label_position, chart[:cat_axis_tick_lbl_pos]) }) if chart[:cat_axis_tick_lbl_pos]
            if chart[:cat_axis_line_color] || chart[:cat_axis_fill] || chart[:cat_axis_no_fill] || chart[:cat_axis_line_dash] || chart[:cat_axis_no_line]
              xml.tag("c:spPr") do
                xml.empty_tag("a:noFill") if chart[:cat_axis_no_fill]
                xml.tag("a:solidFill") { write_drawing_color_xml(xml, chart[:cat_axis_fill]) } if chart[:cat_axis_fill]
                if chart[:cat_axis_line_color] || chart[:cat_axis_line_dash] || chart[:cat_axis_no_line]
                  write_ln_xml(
                    xml,
                    line_color: chart[:cat_axis_line_color], line_width: chart[:cat_axis_line_width], line_dash: chart[:cat_axis_line_dash],
                    no_line: chart[:cat_axis_no_line], emu: false
                  )
                end
              end
            end
            write_axis_txpr(xml, chart[:cat_axis_label_rotation], chart[:cat_axis_font])
            xml.empty_tag("c:crossAx", { val: cross_ax_id })
            xml.empty_tag("c:crosses", { val: Elements::Enums.to_xml(:chart_axis_crosses, chart[:cat_axis_crosses]) }) if chart[:cat_axis_crosses]
            xml.empty_tag("c:crossesAt", { val: chart[:cat_axis_crosses_at] }) if !chart[:cat_axis_crosses] && chart[:cat_axis_crosses_at]
            xml.empty_tag("c:auto", { val: chart[:cat_axis_auto] ? 1 : 0 }) unless chart[:cat_axis_auto].nil?
            xml.empty_tag("c:lblAlgn", { val: Elements::Enums.to_xml(:chart_label_alignment, chart[:cat_axis_lbl_algn]) }) if chart[:cat_axis_lbl_algn]
            xml.empty_tag("c:lblOffset", { val: chart[:cat_axis_lbl_offset] }) if chart[:cat_axis_lbl_offset]
            xml.empty_tag("c:tickLblSkip", { val: chart[:cat_axis_tick_lbl_skip] }) if chart[:cat_axis_tick_lbl_skip]
            xml.empty_tag("c:tickMarkSkip", { val: chart[:cat_axis_tick_mark_skip] }) if chart[:cat_axis_tick_mark_skip]
            xml.empty_tag("c:noMultiLvlLbl", { val: chart[:cat_axis_no_multi_lvl_lbl] ? 1 : 0 }) unless chart[:cat_axis_no_multi_lvl_lbl].nil?
            if el_name == "c:dateAx"
              xml.empty_tag("c:baseTimeUnit", { val: Elements::Enums.to_xml(:chart_time_unit, chart[:cat_axis_base_time_unit]) }) if chart[:cat_axis_base_time_unit]
              xml.empty_tag("c:majorUnit", { val: chart[:cat_axis_major_unit] }) if chart[:cat_axis_major_unit]
              xml.empty_tag("c:majorTimeUnit", { val: Elements::Enums.to_xml(:chart_time_unit, chart[:cat_axis_major_time_unit]) }) if chart[:cat_axis_major_time_unit]
              xml.empty_tag("c:minorUnit", { val: chart[:cat_axis_minor_unit] }) if chart[:cat_axis_minor_unit]
              xml.empty_tag("c:minorTimeUnit", { val: Elements::Enums.to_xml(:chart_time_unit, chart[:cat_axis_minor_time_unit]) }) if chart[:cat_axis_minor_time_unit]
            end
          end
        end

        # : (XmlBuilder xml, untyped data_table) -> void
        def write_chart_data_table_xml(xml, data_table)
          xml.tag("c:dTable") do
            xml.empty_tag("c:showHorzBorder", { val: data_table[:show_horizontal_border] ? 1 : 0 }) unless data_table[:show_horizontal_border].nil?
            xml.empty_tag("c:showVertBorder", { val: data_table[:show_vertical_border] ? 1 : 0 }) unless data_table[:show_vertical_border].nil?
            xml.empty_tag("c:showOutline", { val: data_table[:show_outline] ? 1 : 0 }) unless data_table[:show_outline].nil?
            xml.empty_tag("c:showKeys", { val: data_table[:show_keys] ? 1 : 0 }) unless data_table[:show_keys].nil?
            write_simple_sp_pr_from_hash(xml, data_table)
            write_axis_txpr(xml, nil, data_table[:font]) if data_table[:font]
          end
        end

        # : (XmlBuilder xml, untyped legend) -> void
        def write_chart_legend_xml(xml, legend)
          legend = legend.to_h if legend.is_a?(Elements::MetadataRecord)
          legend_pos = Elements::Enums.to_xml(:chart_legend_position, legend&.[](:position)) || "r"
          legend_overlay = legend&.[](:overlay)
          xml.tag("c:legend") do
            xml.empty_tag("c:legendPos", { val: legend_pos })
            legend&.[](:entries)&.each do |entry|
              xml.tag("c:legendEntry") do
                xml.empty_tag("c:idx", { val: entry[:index] || "" })
                if !entry[:delete].nil?
                  xml.empty_tag("c:delete", { val: entry[:delete] ? 1 : 0 })
                elsif entry[:font]
                  write_axis_txpr(xml, nil, entry[:font])
                end
              end
            end
            write_layout_xml(xml, legend&.[](:layout))
            xml.empty_tag("c:overlay", { val: legend_overlay ? 1 : 0 }) unless legend_overlay.nil?
            write_simple_sp_pr_from_hash(xml, legend_box(legend)) if legend
            write_axis_txpr(xml, nil, legend[:font]) if legend&.[](:font)
          end
        end

        # Returns the line and the fill of a legend as the other parts of a chart hold them.
        #: (Hash[Symbol, untyped] legend) -> Hash[Symbol, untyped]
        def legend_box(legend)
          line = legend[:line] && Elements::DrawingLine.new(**legend[:line])
          fill = legend[:fill] && Elements::DrawingFill.new(**legend[:fill])
          {
            **legend,
            **(line ? { no_line: line.none?, line_color: line.color&.to_ooxml, line_width: line.width, line_dash: line.dash } : {}),
            **(fill ? { no_fill: fill.none?, fill_color: fill.color&.to_ooxml } : {})
          }
        end

        # The margins of a printed chart, all of which the file needs, with what Excel writes for them.
        PRINT_MARGINS = {
          b: [:bottom, 0.75].freeze, l: [:left, 0.7].freeze, r: [:right, 0.7].freeze, t: [:top, 0.75].freeze,
          header: [:header, 0.3].freeze, footer: [:footer, 0.3].freeze
        }.freeze #: Hash[Symbol, [Symbol, Float]]
        private_constant :PRINT_MARGINS

        # : (XmlBuilder xml, untyped print_settings) -> void
        def write_chart_print_settings_xml(xml, print_settings)
          xml.tag("c:printSettings") do
            if (hf = print_settings[:header_footer])
              xml.tag("c:headerFooter") do
                xml.text_tag("c:oddHeader", hf[:odd_header]) if hf[:odd_header]
                xml.text_tag("c:oddFooter", hf[:odd_footer]) if hf[:odd_footer]
                xml.text_tag("c:evenHeader", hf[:even_header]) if hf[:even_header]
                xml.text_tag("c:evenFooter", hf[:even_footer]) if hf[:even_footer]
                xml.text_tag("c:firstHeader", hf[:first_header]) if hf[:first_header]
                xml.text_tag("c:firstFooter", hf[:first_footer]) if hf[:first_footer]
              end
            end
            if (pm = print_settings[:page_margins])
              xml.empty_tag("c:pageMargins", PRINT_MARGINS.to_h { |name, (side, margin)| [name, pm[side] || margin] })
            end
            if (psu = print_settings[:page_setup])
              xml.empty_tag(
                "c:pageSetup",
                {
                  paperSize: psu[:paper_size],
                  firstPageNumber: psu[:first_page_number],
                  orientation: Elements::Enums.to_xml(:orientation, psu[:orientation]),
                  horizontalDpi: psu[:horizontal_dpi],
                  verticalDpi: psu[:vertical_dpi],
                  copies: psu[:copies]
                }
              )
            end
          end
        end

        # : (XmlBuilder xml, untyped hash) -> void
        def write_simple_sp_pr_from_hash(xml, hash)
          return unless hash[:fill_color] || hash[:no_fill] || hash[:line_color] || hash[:line_width] || hash[:line_dash] || hash[:no_line]

          write_simple_sp_pr(
            xml,
            fill_color: hash[:fill_color],
            no_fill: hash[:no_fill],
            line_color: hash[:line_color],
            line_width: hash[:line_width],
            line_dash: hash[:line_dash],
            no_line: hash[:no_line]
          )
        end

        # : (XmlBuilder xml, ?fill_color: untyped?, ?no_fill: untyped?, ?line_color: untyped?, ?line_width: untyped?, ?line_dash: untyped?, ?no_line: untyped?, ?emu: bool) -> void
        def write_simple_sp_pr(xml, fill_color: nil, no_fill: false, line_color: nil, line_width: nil, line_dash: nil, no_line: nil, emu: true)
          xml.tag("c:spPr") do
            xml.tag("a:solidFill") { write_drawing_color_xml(xml, fill_color) } if fill_color
            xml.empty_tag("a:noFill") if no_fill
            write_ln_xml(xml, line_color: line_color, line_width: line_width, line_dash: line_dash, no_line: no_line, emu: emu)
          end
        end

        # : (XmlBuilder xml, ?line_color: untyped?, ?line_width: untyped?, ?line_dash: untyped?, ?no_line: untyped?, ?emu: bool) -> void
        def write_ln_xml(xml, line_color: nil, line_width: nil, line_dash: nil, no_line: nil, emu: true)
          return unless line_color || line_width || line_dash || no_line

          w = if line_width
                emu ? (line_width * 12_700).to_i : line_width.to_i
              end
          xml.tag("a:ln", { w: w }) do
            if no_line
              xml.empty_tag("a:noFill")
            elsif line_color
              xml.tag("a:solidFill") { write_drawing_color_xml(xml, line_color) }
            end
            write_preset_dash_xml(xml, line_dash)
          end
        end

        # : (XmlBuilder xml, ::String tag, untyped spec) -> void
        def write_line_sp_tag(xml, tag, spec)
          if spec.is_a?(Hash) && (spec[:line_color] || spec[:line_width] || spec[:line_dash] || spec[:no_line])
            xml.tag(tag) do
              xml.tag("c:spPr") do
                write_ln_xml(xml, line_color: spec[:line_color], line_width: spec[:line_width], line_dash: spec[:line_dash], no_line: spec[:no_line])
              end
            end
          else
            xml.empty_tag(tag)
          end
        end
      end
    end
  end
end
