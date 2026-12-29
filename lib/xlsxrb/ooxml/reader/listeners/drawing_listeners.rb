# frozen_string_literal: true

# rbs_inline: enabled

require "rexml/parsers/sax2parser"
require "rexml/sax2listener"
require_relative "../../xml_parser"

module Xlsxrb
  module Ooxml
    class Reader
      # Passes the events of a drawing on to the listeners of its images, charts, and shapes, and leaves out
      # the mc:Fallback of an mc:AlternateContent if one of them has read an object from the mc:Choice
      # before it. The two are versions of one object.
      class DrawingListener < XmlParser::MultiListener
        #: (images: DrawingImagesListener, charts: DrawingChartsListener, shapes: DrawingShapesListener) -> void
        def initialize(images:, charts:, shapes:)
          super([images, charts, shapes])
          @objects = -> { images.images.size + charts.charts.size + shapes.shapes.size }
          @counts = []
          @skipped = 0
        end

        #: (String? uri, String local_name, String qname, Hash[String, String] attributes) -> void
        def start_element(uri, local_name, qname, attributes)
          case qname[/[^:]*\z/]
          when "AlternateContent" then @counts << @objects.call
          when "Fallback" then @skipped += 1 if @skipped.positive? || (@counts.last && @counts.last < @objects.call)
          end
          super if @skipped.zero?
        end

        #: (String text) -> void
        def characters(text)
          super if @skipped.zero?
        end

        #: (String? uri, String local_name, String qname) -> void
        def end_element(uri, local_name, qname)
          super if @skipped.zero?
          case qname[/[^:]*\z/]
          when "AlternateContent" then @counts.pop
          when "Fallback" then @skipped -= 1 if @skipped.positive?
          end
        end
      end

      # Reads the numbers of the anchor of a drawing.
      module DrawingAnchor
        # Returns the number of a column or a row, or an offset ("colOff", "rowOff") in points.
        #: (String name, String text) -> (Integer | Float)
        def anchor_number(name, text)
          number = text.strip.to_i
          name.end_with?("Off") ? Elements::DrawingUnits.from_ooxml(number, :points) : number
        end
      end

      # SAX2 listener for parsing drawing XML to extract image information.
      class DrawingImagesListener
        include REXML::SAX2Listener
        include DrawingAnchor

        # The color transforms that carry a value. The writer writes each of them back with its value.
        VALUED_COLOR_TRANSFORMS = %w[
          tint shade alpha alphaOff alphaMod hue hueOff hueMod sat satOff satMod lum lumOff lumMod
          red redOff redMod green greenOff greenMod blue blueOff blueMod
        ].freeze
        # The color transforms that carry none: the element alone is the transform.
        VALUELESS_COLOR_TRANSFORMS = %w[comp inv gray gamma invGamma].freeze
        private_constant :VALUED_COLOR_TRANSFORMS, :VALUELESS_COLOR_TRANSFORMS

        attr_reader :images

        def initialize
          @images = []
          @current_image = nil
          @inside_anchor = false
          @inside_pic = false
          @inside_from = false
          @inside_to = false
          @current_field = nil
          @text_buffer = +""
          @anchor_from = {}
          @anchor_to = {}
          @inside_ln = false
          @inside_solid_fill = false
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "twoCellAnchor", "oneCellAnchor"
            @inside_anchor = true
            @anchor_from = {}
            @anchor_to = {}
            @anchor_edit_as = attributes["editAs"]
            # Versions up to 0.3.2 wrote the flag of the picture, the frame, or the shape on its anchor.
            @anchor_published = %w[1 true].include?(attributes["fPublished"])
          when "pic"
            @inside_pic = true
            @current_image = {}
            @current_image[:published] = true if %w[1 true].include?(attributes["fPublished"])
            @current_image[:macro] = attributes["macro"] if attributes["macro"] && !attributes["macro"].empty?
          when "cNvPr"
            if @inside_pic && @current_image
              @current_image[:name] = attributes["name"] if attributes["name"]
              @current_image[:id] = attributes["id"]&.to_i
              @current_image[:description] = attributes["descr"] if attributes["descr"]
              @current_image[:title] = attributes["title"] if attributes["title"]
              @current_image[:hidden] = %w[1 true].include?(attributes["hidden"]) if attributes["hidden"]
            end
          when "blip"
            rid = attributes["r:embed"] || attributes["embed"] || attributes.find { |k, _| k.end_with?(":embed") }&.last
            @current_image[:embed_rid] = rid if @inside_pic && @current_image && rid
            link = attributes.find { |k, _| k[/[^:]*\z/] == "link" }&.last
            @current_image[:link_rid] = link if @inside_pic && @current_image && link && !link.empty?
          when "alphaModFix"
            @current_image[:alpha_mod_fix] = attributes["amt"].to_i if @inside_pic && @current_image && attributes["amt"]
          when "srcRect"
            if @inside_pic && @current_image
              sr = {}
              sr[:top] = attributes["t"].to_i if attributes["t"]
              sr[:bottom] = attributes["b"].to_i if attributes["b"]
              sr[:left] = attributes["l"].to_i if attributes["l"]
              sr[:right] = attributes["r"].to_i if attributes["r"]
              @current_image[:src_rect] = sr unless sr.empty?
            end
          when "picLocks"
            if @inside_pic && @current_image
              @current_image[:no_change_aspect] = true if %w[1 true].include?(attributes["noChangeAspect"])
              @current_image[:no_crop] = true if %w[1 true].include?(attributes["noCrop"])
            end
          when "ln"
            if @inside_pic && @current_image
              @inside_ln = true
              @current_image[:line_width] = attributes["w"].to_i if attributes["w"]
            end
          when "solidFill"
            @inside_solid_fill = true if @inside_pic
          when "srgbClr", "sysClr", "prstClr"
            color = Utils.drawing_rgb(name, attributes)
            @current_image[:line_color] = color if @inside_pic && @current_image && @inside_solid_fill && @inside_ln && color
          when "schemeClr"
            @current_image[:line_color] = { scheme: attributes["val"] } if @inside_pic && @current_image && @inside_solid_fill && @inside_ln && attributes["val"]
          when *VALUED_COLOR_TRANSFORMS
            # The transforms of a scheme color are part of the color, as the image builder takes them.
            line_color = @current_image[:line_color] if @inside_pic && @current_image && @inside_solid_fill && @inside_ln
            (line_color[:transforms] ||= []) << { type: name, val: attributes["val"].to_i } if line_color.is_a?(Hash) && attributes["val"]
          when *VALUELESS_COLOR_TRANSFORMS
            line_color = @current_image[:line_color] if @inside_pic && @current_image && @inside_solid_fill && @inside_ln
            (line_color[:transforms] ||= []) << { type: name } if line_color.is_a?(Hash)
          when "xfrm"
            @current_image[:rotation] = Elements::DrawingUnits.from_ooxml(attributes["rot"].to_i, :degrees) if @inside_pic && @current_image && attributes["rot"]
          when "from"
            @inside_from = true if @inside_anchor
          when "to"
            @inside_to = true if @inside_anchor
          when "ext"
            cx = attributes["cx"]
            cy = attributes["cy"]
            if @inside_pic && @current_image
              # Versions up to 0.3.2 wrote an extent of 0 by 0 beside a rotation given without a size.
              unless cx.to_i.zero? && cy.to_i.zero?
                @current_image[:cx] = cx.to_i if cx
                @current_image[:cy] = cy.to_i if cy
              end
            elsif @inside_anchor
              @anchor_cx = cx.to_i if cx
              @anchor_cy = cy.to_i if cy
            end
          when "col", "colOff", "row", "rowOff"
            @current_field = name
            @text_buffer = +""
          when "clientData"
            if @inside_anchor
              @anchor_locks_with_sheet = attributes["fLocksWithSheet"]
              @anchor_prints_with_sheet = attributes["fPrintsWithSheet"]
            end
          end
        end

        def characters(text)
          @text_buffer << text if @current_field
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "pic"
            if @current_image && !@current_image.empty?
              @anchor_from.each { |k, v| @current_image[:"from_#{k}"] = v }
              @anchor_to.each { |k, v| @current_image[:"to_#{k}"] = v }
              @current_image[:edit_as] = @anchor_edit_as if @anchor_edit_as
              # The size of a one-cell anchor is the one that is drawn, whatever size the picture states.
              @current_image[:cx] = @anchor_cx if @anchor_cx
              @current_image[:cy] = @anchor_cy if @anchor_cy
              @images << @current_image
            end
            @current_image = nil
            @inside_pic = false
          when "twoCellAnchor", "oneCellAnchor"
            @images.last[:locks_with_sheet] = Utils.true_text?(@anchor_locks_with_sheet) if @anchor_locks_with_sheet && !@images.empty?
            @images.last[:prints_with_sheet] = Utils.true_text?(@anchor_prints_with_sheet) if @anchor_prints_with_sheet && !@images.empty?
            @images.last[:published] = true if @anchor_published && !@images.empty?
            @inside_anchor = false
            @anchor_from = {}
            @anchor_to = {}
            @anchor_cx = nil
            @anchor_cy = nil
            @anchor_locks_with_sheet = nil
            @anchor_prints_with_sheet = nil
            @anchor_published = false
          when "from"
            @inside_from = false
          when "to"
            @inside_to = false
          when "ln"
            @inside_ln = false
          when "solidFill"
            @inside_solid_fill = false
          when "col", "colOff", "row", "rowOff"
            if @current_field
              val = anchor_number(name, @text_buffer)
              if @inside_from
                @anchor_from[@current_field] = val
              elsif @inside_to
                @anchor_to[@current_field] = val
              end
            end
            @current_field = nil
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing drawing XML to extract chart references.
      class DrawingChartsListener
        include REXML::SAX2Listener
        include DrawingAnchor

        attr_reader :charts

        def initialize
          @charts = []
          @inside_graphic_frame = false
          @other_graphic = false
          @current_chart = nil
          @anchor_edit_as = nil
          @anchor_size = nil
          @inside_anchor = false
          @inside_from = false
          @inside_to = false
          @anchor_from = {}
          @anchor_to = {}
          @current_field = nil
          @text_buffer = +""
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "twoCellAnchor", "oneCellAnchor"
            @anchor_edit_as = attributes["editAs"]
            @anchor_published = %w[1 true].include?(attributes["fPublished"])
            @inside_anchor = true
            @anchor_from = {}
            @anchor_to = {}
          when "graphicFrame"
            @inside_graphic_frame = true
            @current_chart = {}
            @current_chart[:frame_macro] = attributes["macro"] if attributes["macro"] && !attributes["macro"].empty?
            @current_chart[:published] = true if %w[1 true].include?(attributes["fPublished"])
          when "cNvPr"
            if @inside_graphic_frame && @current_chart
              @current_chart[:name] = attributes["name"] if attributes["name"]
              @current_chart[:description] = attributes["descr"] if attributes["descr"]
              @current_chart[:frame_title] = attributes["title"] if attributes["title"]
              @current_chart[:frame_hidden] = %w[1 true].include?(attributes["hidden"]) if attributes["hidden"]
            end
          when "graphicData"
            # The chart types of Excel 2016, such as a waterfall, have a part of another format.
            @other_graphic = attributes["uri"] && !attributes["uri"].end_with?("/chart")
          when "chart"
            rid = attributes["r:id"] || attributes["id"] || attributes.find { |k, _| k.end_with?(":id") }&.last
            @current_chart[:rid] = rid if @inside_graphic_frame && @current_chart && rid && !@other_graphic
          when "graphicFrameLocks"
            @current_chart[:frame_no_group] = true if @inside_graphic_frame && @current_chart && %w[1 true].include?(attributes["noGrp"])
          when "from"
            @inside_from = true if @inside_anchor
          when "to"
            @inside_to = true if @inside_anchor
          when "col", "colOff", "row", "rowOff"
            @current_field = name
            @text_buffer = +""
          when "ext"
            @anchor_size = { width_emu: attributes["cx"].to_i, height_emu: attributes["cy"].to_i } if @inside_anchor && !@inside_graphic_frame && attributes["cx"]
          when "clientData"
            @anchor_locks_with_sheet = attributes["fLocksWithSheet"]
            @anchor_prints_with_sheet = attributes["fPrintsWithSheet"]
          end
        end

        def characters(text)
          @text_buffer << text if @current_field
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "col", "colOff", "row", "rowOff"
            val = anchor_number(name, @text_buffer)
            @anchor_from[name] = val if @inside_from
            @anchor_to[name] = val if @inside_to
            @current_field = nil
          when "from"
            @inside_from = false
          when "to"
            @inside_to = false
          when "graphicFrame"
            if @current_chart && @current_chart[:rid]
              @current_chart[:edit_as] = @anchor_edit_as if @anchor_edit_as
              @current_chart[:from_col] = @anchor_from["col"] if @anchor_from["col"]
              @current_chart[:from_row] = @anchor_from["row"] if @anchor_from["row"]
              @current_chart[:from_col_off] = @anchor_from["colOff"] if @anchor_from["colOff"]
              @current_chart[:from_row_off] = @anchor_from["rowOff"] if @anchor_from["rowOff"]
              @current_chart[:to_col] = @anchor_to["col"] if @anchor_to["col"]
              @current_chart[:to_row] = @anchor_to["row"] if @anchor_to["row"]
              @current_chart[:to_col_off] = @anchor_to["colOff"] if @anchor_to["colOff"]
              @current_chart[:to_row_off] = @anchor_to["rowOff"] if @anchor_to["rowOff"]
              @current_chart.merge!(@anchor_size) if @anchor_size
              @charts << @current_chart
            end
            @current_chart = nil
            @inside_graphic_frame = false
          when "twoCellAnchor", "oneCellAnchor"
            @charts.last[:locks_with_sheet] = Utils.true_text?(@anchor_locks_with_sheet) if @anchor_locks_with_sheet && !@charts.empty?
            @charts.last[:prints_with_sheet] = Utils.true_text?(@anchor_prints_with_sheet) if @anchor_prints_with_sheet && !@charts.empty?
            @charts.last[:published] = true if @anchor_published && !@charts.empty?
            @inside_anchor = false
            @anchor_edit_as = nil
            @anchor_locks_with_sheet = nil
            @anchor_prints_with_sheet = nil
            @anchor_published = false
            @anchor_size = nil
            @anchor_from = {}
            @anchor_to = {}
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing drawing XML to extract shape elements.
      class DrawingShapesListener
        include REXML::SAX2Listener
        include DrawingAnchor

        attr_reader :shapes

        def initialize
          @shapes = []
          @inside_anchor = false
          @inside_sp = false
          @inside_sp_pr = false
          @inside_underline = false
          @current_shape = nil
          @inside_from = false
          @inside_to = false
          @inside_tx_body = false
          @inside_t = false
          @current_field = nil
          @text_buffer = +""
          @anchor_from = {}
          @anchor_to = {}
          @anchor_size = nil
          @inside_solid_fill = false
          @inside_highlight = false
          @inside_ln = false
          @inside_rpr_ln = false
          @inside_rpr_effect_lst = false
          @inside_cust_dash = false
          @inside_prst_geom = false
          @inside_rpr = false
          @inside_end_para_rpr = false
          @inside_def_rpr = false
          @current_text_font = nil
          @inside_effect_lst = false
          @inside_outer_shdw = false
          @inside_inner_shdw = false
          @inside_glow = false
          @inside_grad_fill = false
          @inside_patt_fill = false
          @inside_fg_clr = false
          @inside_bg_clr = false
          @current_gs_pos = nil
          @inside_spc_bef = false
          @inside_spc_aft = false
          @inside_lnspc = false
          @inside_tab_lst = false
          @inside_bu_clr = false
          @current_paragraph = nil
          @paragraphs_for_shape = nil
          @inside_r = false
          @current_run = nil
          @geometry = [] #: Array[Hash[Symbol, untyped]]
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          return start_geometry(name, attributes) if @geometry.any? || (name == "custGeom" && @inside_sp_pr)

          case name
          when "twoCellAnchor", "oneCellAnchor"
            @inside_anchor = true
            @anchor_from = {}
            @anchor_to = {}
            @anchor_edit_as = attributes["editAs"]
            @anchor_published = %w[1 true].include?(attributes["fPublished"])
          when "sp"
            @inside_sp = true
            @current_shape = {}
            @current_shape[:macro] = attributes["macro"] if attributes["macro"] && !attributes["macro"].empty?
            @current_shape[:textlink] = attributes["textlink"] if attributes["textlink"] && !attributes["textlink"].empty?
            @current_shape[:f_locks_text] = %w[1 true].include?(attributes["fLocksText"]) if attributes["fLocksText"]
            @current_shape[:published] = true if %w[1 true].include?(attributes["fPublished"])
          when "spPr"
            # The fill, the outline, and the effects of a shape are those of xdr:spPr. A text run
            # has elements of the same names for its own fill and outline.
            @inside_sp_pr = true if @inside_sp
          when "uLn", "uFill"
            @inside_underline = true if @inside_rpr
          when "cNvPr"
            if @inside_sp && @current_shape
              @current_shape[:name] = attributes["name"] if attributes["name"]
              @current_shape[:id] = attributes["id"]&.to_i
              @current_shape[:description] = attributes["descr"] if attributes["descr"]
              @current_shape[:title] = attributes["title"] if attributes["title"]
              @current_shape[:hidden] = %w[1 true].include?(attributes["hidden"]) if attributes["hidden"]
            end
          when "prstGeom"
            if @inside_sp && @current_shape && attributes["prst"]
              @current_shape[:preset] = attributes["prst"]
              @inside_prst_geom = true
            end
          when "gd"
            if @inside_prst_geom && @inside_sp && @current_shape && attributes["name"] && attributes["fmla"]
              @current_shape[:adjust_values] ||= []
              @current_shape[:adjust_values] << { name: attributes["name"], fmla: attributes["fmla"] }
            end
          when "xfrm"
            @current_shape[:rotation] = Elements::DrawingUnits.from_ooxml(attributes["rot"].to_i, :degrees) if @inside_sp && @current_shape && attributes["rot"]
          when "solidFill"
            @inside_solid_fill = true if @inside_sp && !@inside_underline
          when "highlight"
            @inside_highlight = true if @inside_rpr && @inside_sp
          when "gradFill"
            if @inside_sp_pr && @current_shape && !@inside_ln
              @inside_grad_fill = true
              gf = { stops: [] }
              gf[:rot_with_shape] = %w[1 true].include?(attributes["rotWithShape"]) if attributes["rotWithShape"]
              gf[:flip] = attributes["flip"] if attributes["flip"]
              @current_shape[:gradient_fill] = gf
            end
          when "pattFill"
            if @inside_sp_pr && @current_shape && !@inside_ln
              @inside_patt_fill = true
              @current_shape[:pattern_fill] = { preset: attributes["prst"] } if attributes["prst"]
            end
          when "fgClr"
            @inside_fg_clr = true if @inside_patt_fill
          when "bgClr"
            @inside_bg_clr = true if @inside_patt_fill
          when "gs"
            @current_gs_pos = attributes["pos"].to_i if @inside_grad_fill && attributes["pos"]
          when "lin"
            if @inside_grad_fill && @current_shape
              @current_shape[:gradient_fill][:angle] = attributes["ang"].to_i if attributes["ang"]
              @current_shape[:gradient_fill][:scaled] = %w[1 true].include?(attributes["scaled"]) if attributes["scaled"]
            end
          when "path"
            @current_shape[:gradient_fill][:path] = attributes["path"] if @inside_grad_fill && @current_shape && attributes["path"]
          when "tileRect"
            if @inside_grad_fill && @current_shape
              tr = {}
              # An edge is an Integer in 1/1000 percent. The other form of ST_Percentage ("50%") is kept as read.
              %w[l t r b].each { |a| tr[a.to_sym] = Integer(attributes[a], 10, exception: false) || attributes[a] if attributes[a] }
              @current_shape[:gradient_fill][:tile_rect] = tr unless tr.empty?
            end
          when "ln"
            if @inside_rpr && @current_text_font
              @inside_ln = true
              @inside_rpr_ln = true
              @current_text_font[:line_width] = attributes["w"].to_i if attributes["w"]
              @current_text_font[:line_cap] = attributes["cap"] if attributes["cap"]
            elsif @inside_sp_pr && @current_shape
              @inside_ln = true
              @current_shape[:line_width] = attributes["w"].to_i if attributes["w"]
              @current_shape[:line_cap] = attributes["cap"] if attributes["cap"]
              @current_shape[:line_align] = attributes["algn"] if attributes["algn"]
              @current_shape[:line_compound] = attributes["cmpd"] if attributes["cmpd"]
            end
          when "effectLst"
            if @inside_rpr && @current_text_font
              @inside_rpr_effect_lst = true
            elsif @inside_sp_pr
              @inside_effect_lst = true
            end
          when "outerShdw"
            if @inside_rpr_effect_lst && @current_text_font
              @inside_outer_shdw = true
              os = {}
              os[:blur_rad] = attributes["blurRad"].to_i if attributes["blurRad"]
              os[:dist] = attributes["dist"].to_i if attributes["dist"]
              os[:dir] = attributes["dir"].to_i if attributes["dir"]
              os[:algn] = attributes["algn"] if attributes["algn"]
              os[:rot_with_shape] = %w[1 true].include?(attributes["rotWithShape"]) if attributes["rotWithShape"]
              @current_text_font[:outer_shadow] = os
            elsif @inside_sp && @inside_effect_lst && @current_shape
              @inside_outer_shdw = true
              os = {}
              os[:blur_rad] = attributes["blurRad"].to_i if attributes["blurRad"]
              os[:dist] = attributes["dist"].to_i if attributes["dist"]
              os[:dir] = attributes["dir"].to_i if attributes["dir"]
              os[:algn] = attributes["algn"] if attributes["algn"]
              os[:rot_with_shape] = %w[1 true].include?(attributes["rotWithShape"]) if attributes["rotWithShape"]
              @current_shape[:outer_shadow] = os
            end
          when "innerShdw"
            if @inside_rpr_effect_lst && @current_text_font
              @inside_inner_shdw = true
              is = {}
              is[:blur_rad] = attributes["blurRad"].to_i if attributes["blurRad"]
              is[:dist] = attributes["dist"].to_i if attributes["dist"]
              is[:dir] = attributes["dir"].to_i if attributes["dir"]
              @current_text_font[:inner_shadow] = is
            elsif @inside_sp && @inside_effect_lst && @current_shape
              @inside_inner_shdw = true
              is = {}
              is[:blur_rad] = attributes["blurRad"].to_i if attributes["blurRad"]
              is[:dist] = attributes["dist"].to_i if attributes["dist"]
              is[:dir] = attributes["dir"].to_i if attributes["dir"]
              @current_shape[:inner_shadow] = is
            end
          when "glow"
            if @inside_rpr_effect_lst && @current_text_font
              @inside_glow = true
              gl = {}
              gl[:rad] = attributes["rad"].to_i if attributes["rad"]
              @current_text_font[:glow] = gl
            elsif @inside_sp && @inside_effect_lst && @current_shape
              @inside_glow = true
              gl = {}
              gl[:rad] = attributes["rad"].to_i if attributes["rad"]
              @current_shape[:glow] = gl
            end
          when "softEdge"
            if @inside_rpr_effect_lst && @current_text_font
              se = {}
              se[:rad] = attributes["rad"].to_i if attributes["rad"]
              @current_text_font[:soft_edge] = se
            elsif @inside_sp && @inside_effect_lst && @current_shape
              se = {}
              se[:rad] = attributes["rad"].to_i if attributes["rad"]
              @current_shape[:soft_edge] = se
            end
          when "blur"
            if @inside_rpr_effect_lst && @current_text_font
              bl = {}
              bl[:rad] = attributes["rad"].to_i if attributes["rad"]
              bl[:grow] = %w[1 true].include?(attributes["grow"]) if attributes["grow"]
              @current_text_font[:blur] = bl
            elsif @inside_sp && @inside_effect_lst && @current_shape
              bl = {}
              bl[:rad] = attributes["rad"].to_i if attributes["rad"]
              bl[:grow] = %w[1 true].include?(attributes["grow"]) if attributes["grow"]
              @current_shape[:blur] = bl
            end
          when "reflection"
            if @inside_rpr_effect_lst && @current_text_font
              rf = {}
              rf[:blur_rad] = attributes["blurRad"].to_i if attributes["blurRad"]
              rf[:st_a] = attributes["stA"].to_i if attributes["stA"]
              rf[:end_a] = attributes["endA"].to_i if attributes["endA"]
              rf[:dist] = attributes["dist"].to_i if attributes["dist"]
              rf[:dir] = attributes["dir"].to_i if attributes["dir"]
              rf[:fade_dir] = attributes["fadeDir"].to_i if attributes["fadeDir"]
              rf[:sx] = attributes["sx"].to_i if attributes["sx"]
              rf[:sy] = attributes["sy"].to_i if attributes["sy"]
              rf[:kx] = attributes["kx"].to_i if attributes["kx"]
              rf[:ky] = attributes["ky"].to_i if attributes["ky"]
              rf[:algn] = attributes["algn"] if attributes["algn"]
              rf[:rot_with_shape] = %w[1 true].include?(attributes["rotWithShape"]) if attributes["rotWithShape"]
              @current_text_font[:reflection] = rf
            elsif @inside_sp && @inside_effect_lst && @current_shape
              rf = {}
              rf[:blur_rad] = attributes["blurRad"].to_i if attributes["blurRad"]
              rf[:st_a] = attributes["stA"].to_i if attributes["stA"]
              rf[:end_a] = attributes["endA"].to_i if attributes["endA"]
              rf[:dist] = attributes["dist"].to_i if attributes["dist"]
              rf[:dir] = attributes["dir"].to_i if attributes["dir"]
              rf[:fade_dir] = attributes["fadeDir"].to_i if attributes["fadeDir"]
              rf[:sx] = attributes["sx"].to_i if attributes["sx"]
              rf[:sy] = attributes["sy"].to_i if attributes["sy"]
              rf[:kx] = attributes["kx"].to_i if attributes["kx"]
              rf[:ky] = attributes["ky"].to_i if attributes["ky"]
              rf[:algn] = attributes["algn"] if attributes["algn"]
              rf[:rot_with_shape] = %w[1 true].include?(attributes["rotWithShape"]) if attributes["rotWithShape"]
              @current_shape[:reflection] = rf
            end
          when "prstDash"
            if @inside_rpr_ln && @current_text_font && attributes["val"]
              @current_text_font[:line_dash] = attributes["val"]
            elsif @inside_sp_pr && @inside_ln && @current_shape && attributes["val"]
              @current_shape[:line_dash] = attributes["val"]
            end
          when "custDash"
            @inside_cust_dash = true if @inside_sp_pr && @inside_ln && @current_shape
          when "ds"
            if @inside_cust_dash && @inside_sp_pr && @inside_ln && @current_shape
              ds = {}
              ds[:d] = attributes["d"].to_i if attributes["d"]
              ds[:sp] = attributes["sp"].to_i if attributes["sp"]
              @current_shape[:line_custom_dash] ||= []
              @current_shape[:line_custom_dash] << ds
            end
          when "round"
            if @inside_rpr_ln && @current_text_font
              @current_text_font[:line_join] = "round"
            elsif @inside_sp_pr && @inside_ln && @current_shape
              @current_shape[:line_join] = "round"
            end
          when "bevel"
            if @inside_rpr_ln && @current_text_font
              @current_text_font[:line_join] = "bevel"
            elsif @inside_sp_pr && @inside_ln && @current_shape
              @current_shape[:line_join] = "bevel"
            end
          when "miter"
            if @inside_rpr_ln && @current_text_font
              @current_text_font[:line_join] = "miter"
              @current_text_font[:line_miter_limit] = attributes["lim"].to_i if attributes["lim"]
            elsif @inside_sp_pr && @inside_ln && @current_shape
              @current_shape[:line_join] = "miter"
              @current_shape[:line_miter_limit] = attributes["lim"].to_i if attributes["lim"]
            end
          when "headEnd"
            if @inside_sp_pr && @inside_ln && @current_shape
              he = {}
              he[:type] = attributes["type"] if attributes["type"]
              he[:w] = attributes["w"] if attributes["w"]
              he[:len] = attributes["len"] if attributes["len"]
              @current_shape[:head_end] = he
            end
          when "tailEnd"
            if @inside_sp_pr && @inside_ln && @current_shape
              te = {}
              te[:type] = attributes["type"] if attributes["type"]
              te[:w] = attributes["w"] if attributes["w"]
              te[:len] = attributes["len"] if attributes["len"]
              @current_shape[:tail_end] = te
            end
          when "spLocks"
            if @inside_sp && @current_shape
              # Versions up to 0.3.2 wrote the flag of xdr:sp here.
              @current_shape[:f_locks_text] = true if %w[1 true].include?(attributes["fLocksText"])
              @current_shape[:no_grp] = %w[1 true].include?(attributes["noGrp"]) if attributes["noGrp"]
              @current_shape[:no_rot] = %w[1 true].include?(attributes["noRot"]) if attributes["noRot"]
            end
          when "srgbClr", "sysClr", "prstClr"
            color = Utils.drawing_rgb(name, attributes)
            assign_shape_color(color) if color
          when "schemeClr"
            assign_shape_color({ scheme: attributes["val"] }) if attributes["val"]
          when "noFill"
            if @inside_sp_pr && @current_shape
              if @inside_ln
                @current_shape[:no_line] = true
              else
                @current_shape[:no_fill] = true
              end
            end
          when "alpha"
            if @inside_sp && @current_shape && attributes["val"]
              alpha_val = attributes["val"].to_i
              if @inside_outer_shdw && !@inside_rpr_effect_lst
                @current_shape[:outer_shadow][:alpha] = alpha_val if @current_shape[:outer_shadow]
              elsif @inside_inner_shdw && !@inside_rpr_effect_lst
                @current_shape[:inner_shadow][:alpha] = alpha_val if @current_shape[:inner_shadow]
              elsif @inside_glow && !@inside_rpr_effect_lst
                @current_shape[:glow][:alpha] = alpha_val if @current_shape[:glow]
              elsif @inside_sp_pr && @inside_ln && @inside_solid_fill
                @current_shape[:line_alpha] = alpha_val
              elsif @inside_sp_pr && @inside_solid_fill && !@inside_ln
                @current_shape[:fill_alpha] = alpha_val
              end
            end
          when "tint", "shade", "lumMod", "lumOff", "satMod", "satOff", "hueMod", "hueOff"
            if @inside_sp_pr && @current_shape && @inside_solid_fill && attributes["val"]
              t = { type: name, val: attributes["val"].to_i }
              if @inside_ln
                (@current_shape[:line_color_transforms] ||= []) << t
              else
                (@current_shape[:fill_color_transforms] ||= []) << t
              end
            end
          when "from"
            @inside_from = true if @inside_anchor
          when "to"
            @inside_to = true if @inside_anchor
          when "txBody"
            @inside_tx_body = true if @inside_sp
            @paragraphs_for_shape = [] if @inside_sp
          when "p"
            @current_paragraph = {} if @inside_tx_body && @inside_sp
          when "r"
            if @inside_tx_body && @inside_sp && @current_paragraph
              @inside_r = true
              @current_run = {}
            end
          when "rPr"
            if @inside_tx_body && @inside_sp && @current_shape
              @inside_rpr = true
              tf = {}
              tf[:bold] = true if %w[1 true].include?(attributes["b"])
              tf[:italic] = true if %w[1 true].include?(attributes["i"])
              tf[:no_proof] = true if %w[1 true].include?(attributes["noProof"])
              tf[:normalize_h] = true if %w[1 true].include?(attributes["normalizeH"])
              tf[:kumimoji] = true if %w[1 true].include?(attributes["kumimoji"])
              tf[:strike] = attributes["strike"] if attributes["strike"]
              tf[:underline] = attributes["u"] if attributes["u"]
              tf[:baseline] = attributes["baseline"].to_i if attributes["baseline"]
              tf[:spacing] = attributes["spc"].to_i if attributes["spc"]
              tf[:kern] = attributes["kern"].to_i if attributes["kern"]
              tf[:cap] = attributes["cap"] if attributes["cap"]
              tf[:lang] = attributes["lang"] if attributes["lang"]
              tf[:alt_lang] = attributes["altLang"] if attributes["altLang"]
              tf[:dirty] = true if %w[1 true].include?(attributes["dirty"])
              tf[:smt_clean] = true if %w[1 true].include?(attributes["smtClean"])
              tf[:err] = true if %w[1 true].include?(attributes["err"])
              tf[:bmk] = attributes["bmk"] if attributes["bmk"]
              tf[:size] = attributes["sz"].to_i if attributes["sz"]
              @current_text_font = tf
            end
          when "endParaRPr"
            if @inside_tx_body && @inside_sp && @current_shape
              @inside_rpr = true
              @inside_end_para_rpr = true
              tf = {}
              tf[:bold] = true if %w[1 true].include?(attributes["b"])
              tf[:italic] = true if %w[1 true].include?(attributes["i"])
              tf[:no_proof] = true if %w[1 true].include?(attributes["noProof"])
              tf[:normalize_h] = true if %w[1 true].include?(attributes["normalizeH"])
              tf[:kumimoji] = true if %w[1 true].include?(attributes["kumimoji"])
              tf[:strike] = attributes["strike"] if attributes["strike"]
              tf[:underline] = attributes["u"] if attributes["u"]
              tf[:baseline] = attributes["baseline"].to_i if attributes["baseline"]
              tf[:spacing] = attributes["spc"].to_i if attributes["spc"]
              tf[:kern] = attributes["kern"].to_i if attributes["kern"]
              tf[:cap] = attributes["cap"] if attributes["cap"]
              tf[:lang] = attributes["lang"] if attributes["lang"]
              tf[:alt_lang] = attributes["altLang"] if attributes["altLang"]
              tf[:dirty] = true if %w[1 true].include?(attributes["dirty"])
              tf[:smt_clean] = true if %w[1 true].include?(attributes["smtClean"])
              tf[:err] = true if %w[1 true].include?(attributes["err"])
              tf[:bmk] = attributes["bmk"] if attributes["bmk"]
              tf[:size] = attributes["sz"].to_i if attributes["sz"]
              @current_text_font = tf
            end
          when "latin"
            @current_text_font[:name] = attributes["typeface"] if @inside_rpr && @current_text_font && attributes["typeface"]
          when "ea"
            @current_text_font[:ea_font] = attributes["typeface"] if @inside_rpr && @current_text_font && attributes["typeface"]
          when "cs"
            @current_text_font[:cs_font] = attributes["typeface"] if @inside_rpr && @current_text_font && attributes["typeface"]
          when "sym"
            @current_text_font[:sym_font] = attributes["typeface"] if @inside_rpr && @current_text_font && attributes["typeface"]
          when "uFillTx"
            @current_text_font[:u_fill_tx] = true if @inside_rpr && @current_text_font
          when "uLnTx"
            @current_text_font[:u_ln_tx] = true if @inside_rpr && @current_text_font
          when "pPr"
            if @inside_tx_body && @inside_sp && @current_paragraph
              @current_paragraph[:align] = attributes["algn"] if attributes["algn"]
              @current_paragraph[:font_align] = attributes["fontAlgn"] if attributes["fontAlgn"]
              @current_paragraph[:def_tab_sz] = attributes["defTabSz"].to_i if attributes["defTabSz"]
              @current_paragraph[:rtl] = %w[1 true].include?(attributes["rtl"]) if attributes["rtl"]
              @current_paragraph[:ea_ln_brk] = %w[1 true].include?(attributes["eaLnBrk"]) if attributes["eaLnBrk"]
              @current_paragraph[:latin_ln_brk] = %w[1 true].include?(attributes["latinLnBrk"]) if attributes["latinLnBrk"]
              @current_paragraph[:hanging_punct] = %w[1 true].include?(attributes["hangingPunct"]) if attributes["hangingPunct"]
              @current_paragraph[:level] = attributes["lvl"].to_i if attributes["lvl"]
              ti = {}
              ti[:left] = attributes["marL"].to_i if attributes["marL"]
              ti[:right] = attributes["marR"].to_i if attributes["marR"]
              ti[:indent] = attributes["indent"].to_i if attributes["indent"]
              @current_paragraph[:indent] = ti unless ti.empty?
            end
          when "defRPr"
            if @inside_tx_body && @inside_sp && @current_shape
              @inside_rpr = true
              @inside_def_rpr = true
              tf = {}
              tf[:bold] = true if %w[1 true].include?(attributes["b"])
              tf[:italic] = true if %w[1 true].include?(attributes["i"])
              tf[:no_proof] = true if %w[1 true].include?(attributes["noProof"])
              tf[:normalize_h] = true if %w[1 true].include?(attributes["normalizeH"])
              tf[:kumimoji] = true if %w[1 true].include?(attributes["kumimoji"])
              tf[:strike] = attributes["strike"] if attributes["strike"]
              tf[:underline] = attributes["u"] if attributes["u"]
              tf[:baseline] = attributes["baseline"].to_i if attributes["baseline"]
              tf[:spacing] = attributes["spc"].to_i if attributes["spc"]
              tf[:kern] = attributes["kern"].to_i if attributes["kern"]
              tf[:cap] = attributes["cap"] if attributes["cap"]
              tf[:lang] = attributes["lang"] if attributes["lang"]
              tf[:alt_lang] = attributes["altLang"] if attributes["altLang"]
              tf[:dirty] = true if %w[1 true].include?(attributes["dirty"])
              tf[:smt_clean] = true if %w[1 true].include?(attributes["smtClean"])
              tf[:err] = true if %w[1 true].include?(attributes["err"])
              tf[:bmk] = attributes["bmk"] if attributes["bmk"]
              tf[:size] = attributes["sz"].to_i if attributes["sz"]
              @current_text_font = tf
            end
          when "spcBef"
            @inside_spc_bef = true if @inside_tx_body && @inside_sp
          when "spcAft"
            @inside_spc_aft = true if @inside_tx_body && @inside_sp
          when "lnSpc"
            @inside_lnspc = true if @inside_tx_body && @inside_sp
          when "tabLst"
            @inside_tab_lst = true if @inside_tx_body && @inside_sp
          when "tab"
            if @inside_tab_lst && @inside_tx_body && @inside_sp && @current_paragraph && attributes["pos"]
              tab = { pos: attributes["pos"].to_i }
              tab[:align] = attributes["algn"] if attributes["algn"]
              @current_paragraph[:tab_stops] ||= []
              @current_paragraph[:tab_stops] << tab
            end
          when "buNone"
            if @inside_tx_body && @inside_sp && @current_paragraph
              @current_paragraph[:bullet] ||= {}
              @current_paragraph[:bullet][:type] = "none"
            end
          when "buClr"
            @inside_bu_clr = true if @inside_tx_body && @inside_sp
          when "buFont"
            if @inside_tx_body && @inside_sp && @current_paragraph && attributes["typeface"]
              @current_paragraph[:bullet] ||= {}
              @current_paragraph[:bullet][:font] = attributes["typeface"]
            end
          when "buSzPts"
            if @inside_tx_body && @inside_sp && @current_paragraph && attributes["val"]
              @current_paragraph[:bullet] ||= {}
              @current_paragraph[:bullet][:size_pts] = attributes["val"].to_i
            end
          when "buSzPct"
            if @inside_tx_body && @inside_sp && @current_paragraph && attributes["val"]
              @current_paragraph[:bullet] ||= {}
              @current_paragraph[:bullet][:size_pct] = attributes["val"].to_i
            end
          when "buChar"
            if @inside_tx_body && @inside_sp && @current_paragraph && attributes["char"]
              @current_paragraph[:bullet] ||= {}
              @current_paragraph[:bullet][:type] = "char"
              @current_paragraph[:bullet][:char] = attributes["char"]
            end
          when "buAutoNum"
            if @inside_tx_body && @inside_sp && @current_paragraph && attributes["type"]
              @current_paragraph[:bullet] ||= {}
              @current_paragraph[:bullet][:type] = "auto"
              @current_paragraph[:bullet][:auto_type] = attributes["type"]
              @current_paragraph[:bullet][:start_at] = attributes["startAt"].to_i if attributes["startAt"]
            end
          when "spcPts"
            if @inside_tx_body && @inside_sp && @current_paragraph && attributes["val"]
              @current_paragraph[:spacing] ||= {}
              if @inside_spc_bef
                @current_paragraph[:spacing][:before] = attributes["val"].to_i
              elsif @inside_spc_aft
                @current_paragraph[:spacing][:after] = attributes["val"].to_i
              elsif @inside_lnspc
                @current_paragraph[:spacing][:line] = attributes["val"].to_i
              end
            end
          when "spcPct"
            if @inside_tx_body && @inside_sp && @current_paragraph && attributes["val"]
              @current_paragraph[:spacing] ||= {}
              if @inside_spc_bef
                @current_paragraph[:spacing][:before_pct] = attributes["val"].to_i
              elsif @inside_spc_aft
                @current_paragraph[:spacing][:after_pct] = attributes["val"].to_i
              elsif @inside_lnspc
                @current_paragraph[:spacing][:line_pct] = attributes["val"].to_i
              end
            end
          when "bodyPr"
            if @inside_sp && @current_shape
              @current_shape[:text_rot] = attributes["rot"].to_i if attributes["rot"]
              @current_shape[:text_spc_first_last_para] = %w[1 true].include?(attributes["spcFirstLastPara"]) if attributes["spcFirstLastPara"]
              @current_shape[:text_wrap] = attributes["wrap"] if attributes["wrap"]
              @current_shape[:text_anchor] = attributes["anchor"] if attributes["anchor"]
              @current_shape[:text_anchor_ctr] = %w[1 true].include?(attributes["anchorCtr"]) if attributes["anchorCtr"]
              @current_shape[:text_vert_overflow] = attributes["vertOverflow"] if attributes["vertOverflow"]
              @current_shape[:text_horz_overflow] = attributes["horzOverflow"] if attributes["horzOverflow"]
              @current_shape[:text_num_col] = attributes["numCol"].to_i if attributes["numCol"]
              @current_shape[:text_spc_col] = attributes["spcCol"].to_i if attributes["spcCol"]
              @current_shape[:text_rtl_col] = %w[1 true].include?(attributes["rtlCol"]) if attributes["rtlCol"]
              @current_shape[:text_from_word_art] = %w[1 true].include?(attributes["fromWordArt"]) if attributes["fromWordArt"]
              @current_shape[:text_upright] = %w[1 true].include?(attributes["upright"]) if attributes["upright"]
              @current_shape[:text_compat_ln_spc] = %w[1 true].include?(attributes["compatLnSpc"]) if attributes["compatLnSpc"]
              @current_shape[:text_force_aa] = %w[1 true].include?(attributes["forceAA"]) if attributes["forceAA"]
              @current_shape[:text_vertical] = attributes["vert"] if attributes["vert"]
              ins = {}
              ins[:left] = attributes["lIns"].to_i if attributes["lIns"]
              ins[:top] = attributes["tIns"].to_i if attributes["tIns"]
              ins[:right] = attributes["rIns"].to_i if attributes["rIns"]
              ins[:bottom] = attributes["bIns"].to_i if attributes["bIns"]
              @current_shape[:text_insets] = ins unless ins.empty?
            end
          when "noAutofit"
            @current_shape[:autofit] = "none" if @inside_sp && @current_shape
          when "spAutoFit"
            @current_shape[:autofit] = "shape" if @inside_sp && @current_shape
          when "normAutofit"
            if @inside_sp && @current_shape
              if attributes["fontScale"] || attributes["lnSpcReduction"]
                af = { type: "normal" }
                af[:font_scale] = attributes["fontScale"].to_i if attributes["fontScale"]
                af[:ln_spc_reduction] = attributes["lnSpcReduction"].to_i if attributes["lnSpcReduction"]
                @current_shape[:autofit] = af
              else
                @current_shape[:autofit] = "normal"
              end
            end
          when "prstTxWarp"
            @current_shape[:text_warp] = { preset: attributes["prst"] } if @inside_sp && @current_shape && attributes["prst"]
          when "t"
            @inside_t = true if @inside_tx_body
            @text_buffer = +""
          when "br"
            add_line_break(@current_paragraph) if @inside_tx_body && @current_paragraph
          when "col", "colOff", "row", "rowOff"
            @current_field = name
            @text_buffer = +""
          when "ext"
            @anchor_size = { width_emu: attributes["cx"].to_i, height_emu: attributes["cy"].to_i } if @inside_anchor && !@inside_sp && attributes["cx"]
          when "clientData"
            if @inside_anchor
              @anchor_locks_with_sheet = attributes["fLocksWithSheet"]
              @anchor_prints_with_sheet = attributes["fPrintsWithSheet"]
            end
          end
        end

        def characters(text)
          @text_buffer << text if @current_field || @inside_t
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          return end_geometry if @geometry.any?

          case name
          when "sp"
            if @current_shape && !@current_shape.empty?
              @anchor_from.each { |k, v| @current_shape[:"from_#{k}"] = v }
              @anchor_to.each { |k, v| @current_shape[:"to_#{k}"] = v }
              @current_shape[:edit_as] = @anchor_edit_as if @anchor_edit_as
              @current_shape.merge!(@anchor_size) if @anchor_size
              @shapes << @current_shape
            end
            @current_shape = nil
            @inside_sp = false
            @inside_sp_pr = false
            @inside_tx_body = false
          when "twoCellAnchor", "oneCellAnchor"
            @shapes.last[:locks_with_sheet] = Utils.true_text?(@anchor_locks_with_sheet) if @anchor_locks_with_sheet && !@shapes.empty?
            @shapes.last[:prints_with_sheet] = Utils.true_text?(@anchor_prints_with_sheet) if @anchor_prints_with_sheet && !@shapes.empty?
            @shapes.last[:published] = true if @anchor_published && !@shapes.empty?
            @inside_anchor = false
            @anchor_from = {}
            @anchor_to = {}
            @anchor_locks_with_sheet = nil
            @anchor_prints_with_sheet = nil
            @anchor_published = false
            @anchor_size = nil
          when "from"
            @inside_from = false
          when "to"
            @inside_to = false
          when "spPr"
            @inside_sp_pr = false
          when "uLn", "uFill"
            @inside_underline = false
          when "solidFill"
            @inside_solid_fill = false
          when "highlight"
            @inside_highlight = false
          when "ln"
            @inside_ln = false
            @inside_rpr_ln = false
            @inside_cust_dash = false
          when "effectLst"
            @inside_effect_lst = false
            @inside_rpr_effect_lst = false
          when "outerShdw"
            @inside_outer_shdw = false
          when "innerShdw"
            @inside_inner_shdw = false
          when "glow"
            @inside_glow = false
          when "gradFill"
            @inside_grad_fill = false
          when "pattFill"
            @inside_patt_fill = false
          when "fgClr"
            @inside_fg_clr = false
          when "bgClr"
            @inside_bg_clr = false
          when "prstGeom"
            @inside_prst_geom = false
          when "spcBef"
            @inside_spc_bef = false
          when "spcAft"
            @inside_spc_aft = false
          when "lnSpc"
            @inside_lnspc = false
          when "tabLst"
            @inside_tab_lst = false
          when "buClr"
            @inside_bu_clr = false
          when "rPr"
            if @inside_rpr && !@inside_end_para_rpr && !@inside_def_rpr && @current_text_font&.any?
              if @current_run
                @current_run[:font] = @current_text_font
              elsif @current_paragraph
                @current_paragraph[:font] = @current_text_font
              end
            end
            @inside_rpr = false
            @current_text_font = nil
          when "endParaRPr"
            @current_paragraph[:end_para_rpr] = @current_text_font if @inside_end_para_rpr && @current_text_font&.any? && @current_paragraph
            @inside_rpr = false
            @inside_end_para_rpr = false
            @current_text_font = nil
          when "defRPr"
            @current_paragraph[:def_rpr] = @current_text_font if @inside_def_rpr && @current_text_font&.any? && @current_paragraph
            @inside_rpr = false
            @inside_def_rpr = false
            @current_text_font = nil
          when "t"
            if @inside_t && @inside_tx_body
              if @current_run
                @current_run[:text] = (@current_run[:text] || +"") << @text_buffer
              elsif @current_paragraph
                @current_paragraph[:text] = (@current_paragraph[:text] || +"") << @text_buffer
              end
            end
            @inside_t = false
          when "r"
            if @inside_r && @current_run && @current_paragraph
              @current_paragraph[:runs] ||= []
              @current_paragraph[:runs] << @current_run
              @current_run = nil
              @inside_r = false
            end
          when "p"
            if @inside_tx_body && @inside_sp && @current_paragraph && @paragraphs_for_shape
              finalize_paragraph_runs(@current_paragraph)
              @paragraphs_for_shape << @current_paragraph
              merge_paragraph_to_shape(@current_paragraph, @current_shape) if @current_shape
              @current_paragraph = nil
            end
          when "txBody"
            @current_shape[:text_paragraphs] = @paragraphs_for_shape if @inside_tx_body && @inside_sp && @current_shape && (@paragraphs_for_shape&.size.to_i > 1 || @paragraphs_for_shape&.any? { |para| para[:runs] })
            @inside_tx_body = false
            @paragraphs_for_shape = nil
          when "col", "colOff", "row", "rowOff"
            if @current_field
              val = anchor_number(name, @text_buffer)
              if @inside_from
                @anchor_from[@current_field] = val
              elsif @inside_to
                @anchor_to[@current_field] = val
              end
            end
            @current_field = nil
          end
        end

        private

        # Keeps an element of the outline of a freeform shape.
        #: (String name, Hash[String, String] attributes) -> void
        def start_geometry(name, attributes)
          node = { name: name, attributes: attributes.to_h, children: [] }
          @geometry.last&.fetch(:children)&.push(node)
          @geometry << node
        end

        #: () -> void
        def end_geometry
          node = @geometry.pop
          @current_shape[:custom_geometry] = DslHelpers.custom_geometry(node) if @geometry.empty?
        end

        def assign_shape_color(color_value)
          if @inside_rpr_ln && @current_text_font && @inside_solid_fill
            @current_text_font[:line_color] = color_value
          elsif @inside_rpr && @current_text_font && @inside_solid_fill
            @current_text_font[:color] = color_value
          elsif @inside_rpr && @current_text_font && @inside_highlight
            @current_text_font[:highlight] = color_value
          elsif @inside_bu_clr && @inside_sp && @current_paragraph
            @current_paragraph[:bullet] ||= {}
            @current_paragraph[:bullet][:color] = color_value
          elsif @inside_outer_shdw && @inside_rpr_effect_lst && @current_text_font
            @current_text_font[:outer_shadow][:color] = color_value
          elsif @inside_inner_shdw && @inside_rpr_effect_lst && @current_text_font
            @current_text_font[:inner_shadow][:color] = color_value
          elsif @inside_glow && @inside_rpr_effect_lst && @current_text_font
            @current_text_font[:glow][:color] = color_value
          elsif @inside_outer_shdw && @current_shape
            @current_shape[:outer_shadow][:color] = color_value
          elsif @inside_inner_shdw && @current_shape
            @current_shape[:inner_shadow][:color] = color_value
          elsif @inside_glow && @current_shape
            @current_shape[:glow][:color] = color_value
          elsif @inside_grad_fill && @current_gs_pos && @current_shape
            @current_shape[:gradient_fill][:stops] << { pos: @current_gs_pos, color: color_value }
            @current_gs_pos = nil
          elsif @inside_patt_fill && @current_shape
            if @inside_fg_clr
              @current_shape[:pattern_fill][:foreground_color] = color_value
            elsif @inside_bg_clr
              @current_shape[:pattern_fill][:background_color] = color_value
            end
          elsif @inside_sp_pr && @current_shape && @inside_solid_fill
            if @inside_ln
              @current_shape[:line_color] = color_value
            else
              @current_shape[:fill_color] = color_value
            end
          end
        end

        def finalize_paragraph_runs(para)
          return unless para[:runs]&.any?

          # Set paragraph text from concatenation of all run texts
          para[:text] = para[:runs].filter_map { |r| r[:text] }.join unless para[:text]
          # Set paragraph font from last run's font for backward compat
          last_font = para[:runs].reverse_each.find { |r| r[:font] }&.dig(:font)
          para[:font] = last_font if last_font && !para[:font]
          # Remove :runs key when only one run (simplify output)
          para.delete(:runs) if para[:runs].size <= 1
        end

        # Adds the break of a line, which a builder takes as "\n" in a text, to the last run of +para+.
        def add_line_break(para)
          run = (para[:runs] ||= []).last || para[:runs].push({}).last
          run[:text] = "#{run[:text]}\n"
        end

        def merge_paragraph_to_shape(para, shape)
          shape[:text] = shape[:text] ? "#{shape[:text]}\n#{para[:text]}" : para[:text] if para[:text]
          shape[:text_font] = para[:font] if para[:font]
          shape[:text_align] = para[:align] if para[:align]
          shape[:text_font_align] = para[:font_align] if para[:font_align]
          shape[:text_def_tab_sz] = para[:def_tab_sz] if para[:def_tab_sz]
          shape[:text_rtl] = para[:rtl] unless para[:rtl].nil?
          shape[:text_ea_ln_brk] = para[:ea_ln_brk] unless para[:ea_ln_brk].nil?
          shape[:text_latin_ln_brk] = para[:latin_ln_brk] unless para[:latin_ln_brk].nil?
          shape[:text_hanging_punct] = para[:hanging_punct] unless para[:hanging_punct].nil?
          shape[:text_level] = para[:level] if para[:level]
          shape[:text_indent] = para[:indent] if para[:indent]
          shape[:text_spacing] = para[:spacing] if para[:spacing]
          shape[:text_tab_stops] = para[:tab_stops] if para[:tab_stops]
          shape[:text_bullet] = para[:bullet] if para[:bullet]
          shape[:text_end_para_rpr] = para[:end_para_rpr] if para[:end_para_rpr]
          shape[:text_def_rpr] = para[:def_rpr] if para[:def_rpr]
        end

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing chart XML to identify chart type and title.
      class ChartTypeListener
        include REXML::SAX2Listener

        # The empty places that the cached ranges of a chart can have beside one for each value.
        MAX_CACHE_GAPS = 65_536
        private_constant :MAX_CACHE_GAPS

        GROUPING_DEFAULTS = {
          "barChart" => "clustered", "bar3DChart" => "clustered", "lineChart" => "standard", "line3DChart" => "standard",
          "areaChart" => "standard", "area3DChart" => "standard"
        }.freeze
        private_constant :GROUPING_DEFAULTS

        MANUAL_LAYOUT_KEYS = {
          "layoutTarget" => :target, "xMode" => :x_mode, "yMode" => :y_mode, "wMode" => :width_mode, "hMode" => :height_mode,
          "x" => :x, "y" => :y, "w" => :width, "h" => :height
        }.freeze
        PAGE_MARGIN_KEYS = {
          "b" => :bottom, "l" => :left, "r" => :right, "t" => :top, "header" => :header, "footer" => :footer
        }.freeze
        private_constant :PAGE_MARGIN_KEYS
        private_constant :MANUAL_LAYOUT_KEYS

        SECONDARY_VALUE_AXIS_SETTINGS = %i[
          sec_val_axis_title sec_val_axis_title_font sec_val_axis_title_fill sec_val_axis_title_no_fill
          sec_val_axis_title_line_color sec_val_axis_title_line_width sec_val_axis_title_line_dash sec_val_axis_title_no_line sec_val_axis_title_rotation
          sec_val_axis_title_layout
          sec_val_axis_major_gridlines sec_val_axis_minor_gridlines sec_val_axis_delete sec_val_axis_orientation
          sec_val_axis_num_fmt sec_val_axis_major_tick_mark sec_val_axis_minor_tick_mark sec_val_axis_tick_lbl_pos
          sec_val_axis_crosses sec_val_axis_crosses_at sec_val_axis_cross_between
          sec_val_axis_major_unit sec_val_axis_minor_unit sec_val_axis_disp_units
          sec_val_axis_scaling_max sec_val_axis_scaling_min sec_val_axis_log_base sec_val_axis_pos
          sec_val_axis_label_rotation sec_val_axis_font sec_val_axis_fill sec_val_axis_no_fill
          sec_val_axis_line_color sec_val_axis_line_width sec_val_axis_line_dash sec_val_axis_no_line
        ].freeze
        private_constant :SECONDARY_VALUE_AXIS_SETTINGS

        attr_reader :title, :title_overlay, :title_font,
                    :title_fill_color, :title_no_fill, :title_line_color, :title_line_width, :title_line_dash, :title_no_line,
                    :series, :legend, :data_labels, :cat_axis_title, :val_axis_title,
                    :secondary_value_axis, :sec_val_axis_title, :chart_types,
                    :sec_val_axis_major_gridlines, :sec_val_axis_minor_gridlines,
                    :sec_val_axis_delete, :sec_val_axis_orientation, :sec_val_axis_num_fmt,
                    :sec_val_axis_major_tick_mark, :sec_val_axis_minor_tick_mark, :sec_val_axis_crosses,
                    :sec_val_axis_crosses_at, :sec_val_axis_cross_between, :sec_val_axis_major_unit,
                    :sec_val_axis_minor_unit, :sec_val_axis_disp_units, :sec_val_axis_scaling_max,
                    :sec_val_axis_scaling_min, :sec_val_axis_log_base, :sec_val_axis_pos,
                    :sec_val_axis_label_rotation, :sec_val_axis_font, :sec_val_axis_fill,
                    :sec_val_axis_no_fill, :sec_val_axis_line_color, :sec_val_axis_line_width,
                    :sec_val_axis_line_dash, :sec_val_axis_no_line, :sec_val_axis_tick_lbl_pos,
                    :sec_val_axis_title_font, :sec_val_axis_title_fill, :sec_val_axis_title_no_fill,
                    :sec_val_axis_title_line_color, :sec_val_axis_title_line_width, :sec_val_axis_title_line_dash, :sec_val_axis_title_no_line,
                    :sec_val_axis_title_layout, :sec_val_axis_title_rotation,
                    :grouping, :bar_direction, :vary_colors, :plot_visible_only, :display_blanks_as, :style, :auto_title_deleted,
                    :rounded_corners, :cat_axis_tick_lbl_pos, :val_axis_tick_lbl_pos,
                    :cat_axis_major_gridlines, :val_axis_major_gridlines,
                    :cat_axis_minor_gridlines, :val_axis_minor_gridlines,
                    :show_data_labels_over_max, :cat_axis_delete, :val_axis_delete,
                    :cat_axis_orientation, :val_axis_orientation,
                    :gap_width, :overlap, :view_3d,
                    :gap_depth, :bar_shape,
                    :bubble_3d, :bubble_scale, :show_negative_bubbles, :size_represents,
                    :cat_axis_num_fmt, :val_axis_num_fmt,
                    :cat_axis_major_tick_mark, :cat_axis_minor_tick_mark,
                    :val_axis_major_tick_mark, :val_axis_minor_tick_mark,
                    :cat_axis_crosses, :val_axis_crosses,
                    :cat_axis_crosses_at, :val_axis_crosses_at,
                    :cat_axis_tick_lbl_skip, :cat_axis_tick_mark_skip,
                    :cat_axis_lbl_offset, :cat_axis_auto, :cat_axis_lbl_algn,
                    :cat_axis_no_multi_lvl_lbl,
                    :val_axis_cross_between, :val_axis_major_unit, :val_axis_minor_unit,
                    :val_axis_disp_units,
                    :cat_axis_scaling_max, :cat_axis_scaling_min,
                    :val_axis_scaling_max, :val_axis_scaling_min,
                    :cat_axis_log_base, :val_axis_log_base,
                    :first_slice_angle, :hole_size,
                    :smooth, :marker,
                    :drop_lines, :high_low_lines, :series_lines,
                    :up_down_bars,
                    :scatter_style, :radar_style,
                    :cat_axis_pos, :val_axis_pos,
                    :wireframe,
                    :band_formats, :pivot_formats,
                    :of_pie_type, :split_type, :split_position, :custom_split, :second_pie_size,
                    :data_table,
                    :plot_area_fill, :plot_area_no_fill, :plot_area_line_color, :plot_area_line_width, :plot_area_line_dash, :plot_area_no_line,
                    :plot_area_layout,
                    :cat_axis_label_rotation, :val_axis_label_rotation,
                    :cat_axis_font, :val_axis_font,
                    :cat_axis_fill, :cat_axis_no_fill, :val_axis_fill, :val_axis_no_fill,
                    :cat_axis_line_color, :cat_axis_line_width, :cat_axis_line_dash, :cat_axis_no_line,
                    :val_axis_line_color, :val_axis_line_width, :val_axis_line_dash, :val_axis_no_line,
                    :floor, :side_wall, :back_wall,
                    :legend_font,
                    :cat_axis_type, :cat_axis_base_time_unit,
                    :cat_axis_major_time_unit, :cat_axis_minor_time_unit,
                    :cat_axis_major_unit, :cat_axis_minor_unit, :cat_axis_cross_between, :cat_axis_disp_units,
                    :cat_axis_title_font, :val_axis_title_font,
                    :cat_axis_title_fill, :cat_axis_title_no_fill, :cat_axis_title_line_color, :cat_axis_title_line_width, :cat_axis_title_line_dash, :cat_axis_title_no_line,
                    :val_axis_title_fill, :val_axis_title_no_fill, :val_axis_title_line_color, :val_axis_title_line_width, :val_axis_title_line_dash, :val_axis_title_no_line,
                    :title_layout, :cat_axis_title_layout, :val_axis_title_layout,
                    :title_rotation, :cat_axis_title_rotation, :val_axis_title_rotation,
                    :chart_fill, :chart_no_fill, :chart_line_color, :chart_line_width, :chart_line_dash, :chart_no_line,
                    :protection, :print_settings, :chart_font,
                    :ser_axis_orientation, :ser_axis_delete, :ser_axis_pos, :ser_axis_tick_lbl_pos,
                    :ser_axis_major_tick_mark, :ser_axis_minor_tick_mark,
                    :ser_axis_tick_lbl_skip, :ser_axis_tick_mark_skip

        CHART_TYPES = %w[barChart lineChart pieChart areaChart scatterChart doughnutChart radarChart
                         bar3DChart line3DChart pie3DChart area3DChart surfaceChart surface3DChart stockChart bubbleChart
                         ofPieChart].freeze
        # The charts whose horizontal axis is a value axis (+valAx+) too, the first one they name.
        XY_CHARTS = %w[scatterChart bubbleChart].freeze

        def chart_type
          return "comboChart" if @chart_types && @chart_types.uniq.size > 1

          @chart_types&.first || @chart_type
        end

        def initialize
          @chart_type = nil
          @chart_types = []
          @current_chart_type = nil
          @current_chart_series = []
          @chart_axis_ids = []
          @chart_groups = []
          @group_data_labels = {}
          @horizontal_value_axis_ids = []
          @value_axis_ids = []
          @horizontal_axis_read = false
          @skipped_axis = nil
          @scheme_color = nil
          @is_secondary_val_ax = false
          @secondary_value_axis = nil
          @sec_val_axis_title = nil
          @sec_val_axis_major_gridlines = false
          @sec_val_axis_minor_gridlines = false
          @sec_val_axis_delete = nil
          @sec_val_axis_orientation = nil
          @sec_val_axis_num_fmt = nil
          @sec_val_axis_major_tick_mark = nil
          @sec_val_axis_minor_tick_mark = nil
          @sec_val_axis_crosses = nil
          @sec_val_axis_crosses_at = nil
          @sec_val_axis_cross_between = nil
          @sec_val_axis_major_unit = nil
          @sec_val_axis_minor_unit = nil
          @sec_val_axis_disp_units = nil
          @sec_val_axis_scaling_max = nil
          @sec_val_axis_scaling_min = nil
          @sec_val_axis_log_base = nil
          @sec_val_axis_pos = nil
          @sec_val_axis_label_rotation = nil
          @sec_val_axis_font = nil
          @sec_val_axis_fill = nil
          @sec_val_axis_no_fill = nil
          @sec_val_axis_line_color = nil
          @sec_val_axis_line_width = nil
          @sec_val_axis_line_dash = nil
          @sec_val_axis_no_line = nil
          @sec_val_axis_tick_lbl_pos = nil
          @sec_val_axis_title_font = nil
          @sec_val_axis_title_fill = nil
          @sec_val_axis_title_no_fill = nil
          @sec_val_axis_title_line_color = nil
          @sec_val_axis_title_line_width = nil
          @sec_val_axis_title_line_dash = nil
          @sec_val_axis_title_no_line = nil
          @sec_val_axis_title_layout = nil
          @sec_val_axis_title_rotation = nil
          @title = nil
          @title_overlay = nil
          @title_font = nil
          @title_fill_color = nil
          @title_no_fill = nil
          @title_line_color = nil
          @title_line_width = nil
          @title_line_dash = nil
          @title_no_line = nil
          @title_layout = nil
          @cat_axis_title_layout = nil
          @val_axis_title_layout = nil
          @title_rotation = nil
          @cat_axis_title_rotation = nil
          @val_axis_title_rotation = nil
          @inside_title_sp_pr = false
          @inside_title_ln = false
          @inside_title_solid_fill = false
          @chart_fill = nil
          @chart_no_fill = nil
          @chart_line_color = nil
          @chart_line_width = nil
          @chart_line_dash = nil
          @chart_no_line = nil
          @inside_chart = false
          @inside_chart_space_sp_pr = false
          @inside_chart_space_ln = false
          @inside_chart_space_solid_fill = false
          @chart_font = nil
          @inside_chart_space_tx_pr = false
          @protection = nil
          @inside_protection = false
          @print_settings = nil
          @inside_print_settings = false
          @inside_ps_header_footer = false
          @inside_ps_odd_header = false
          @inside_ps_odd_footer = false
          @inside_ps_even_header = false
          @inside_ps_even_footer = false
          @inside_ps_first_header = false
          @inside_ps_first_footer = false
          @series = []
          @legend = nil
          @data_labels = {}
          @cat_axis_title = nil
          @val_axis_title = nil
          @grouping = nil
          @group_grouping = nil
          @bar_direction = nil
          @vary_colors = nil
          @plot_visible_only = nil
          @display_blanks_as = nil
          @style = nil
          @auto_title_deleted = nil
          @rounded_corners = nil
          @cat_axis_tick_lbl_pos = nil
          @val_axis_tick_lbl_pos = nil
          @inside_ser_ax = false
          @ser_axis_orientation = nil
          @ser_axis_delete = nil
          @ser_axis_pos = nil
          @ser_axis_tick_lbl_pos = nil
          @ser_axis_major_tick_mark = nil
          @ser_axis_minor_tick_mark = nil
          @ser_axis_tick_lbl_skip = nil
          @ser_axis_tick_mark_skip = nil
          @cat_axis_major_gridlines = false
          @val_axis_major_gridlines = false
          @cat_axis_minor_gridlines = false
          @val_axis_minor_gridlines = false
          @inside_gridlines = false
          @inside_gridlines_sp_pr = false
          @inside_gridlines_ln = false
          @inside_gridlines_solid_fill = false
          @gridlines_target = nil
          @show_data_labels_over_max = nil
          @cat_axis_delete = nil
          @val_axis_delete = nil
          @cat_axis_orientation = nil
          @val_axis_orientation = nil
          @gap_width = nil
          @overlap = nil
          @gap_depth = nil
          @bar_shape = nil
          @bubble_3d = nil
          @bubble_scale = nil
          @show_negative_bubbles = nil
          @size_represents = nil
          @view_3d = nil
          @cat_axis_num_fmt = nil
          @val_axis_num_fmt = nil
          @cat_axis_major_tick_mark = nil
          @cat_axis_minor_tick_mark = nil
          @val_axis_major_tick_mark = nil
          @val_axis_minor_tick_mark = nil
          @cat_axis_crosses = nil
          @val_axis_crosses = nil
          @cat_axis_crosses_at = nil
          @val_axis_crosses_at = nil
          @cat_axis_tick_lbl_skip = nil
          @cat_axis_tick_mark_skip = nil
          @cat_axis_lbl_offset = nil
          @cat_axis_auto = nil
          @cat_axis_lbl_algn = nil
          @cat_axis_no_multi_lvl_lbl = nil
          @val_axis_cross_between = nil
          @val_axis_major_unit = nil
          @val_axis_minor_unit = nil
          @val_axis_disp_units = nil
          @inside_disp_units = false
          @inside_disp_units_lbl = false
          @inside_disp_units_lbl_sp_pr = false
          @inside_disp_units_lbl_ln = false
          @inside_disp_units_lbl_solid_fill = false
          @disp_units_lbl_font = nil
          @cat_axis_scaling_max = nil
          @cat_axis_scaling_min = nil
          @val_axis_scaling_max = nil
          @val_axis_scaling_min = nil
          @cat_axis_log_base = nil
          @val_axis_log_base = nil
          @first_slice_angle = nil
          @hole_size = nil
          @smooth = nil
          @marker = nil
          @drop_lines = nil
          @inside_drop_lines = false
          @inside_drop_lines_sp_pr = false
          @inside_drop_lines_ln = false
          @inside_drop_lines_solid_fill = false
          @high_low_lines = nil
          @inside_hi_low_lines = false
          @inside_hi_low_lines_sp_pr = false
          @inside_hi_low_lines_ln = false
          @inside_hi_low_lines_solid_fill = false
          @series_lines = nil
          @inside_ser_lines = false
          @inside_ser_lines_sp_pr = false
          @inside_ser_lines_ln = false
          @inside_ser_lines_solid_fill = false
          @up_down_bars = nil
          @inside_up_down_bars = false
          @inside_up_bars = false
          @inside_down_bars = false
          @inside_up_down_bar_sp_pr = false
          @inside_up_down_bar_ln = false
          @inside_up_down_bar_solid_fill = false
          @scatter_style = nil
          @radar_style = nil
          @cat_axis_pos = nil
          @cat_axis_type = nil
          @cat_axis_base_time_unit = nil
          @cat_axis_major_time_unit = nil
          @cat_axis_minor_time_unit = nil
          @cat_axis_major_unit = nil
          @cat_axis_minor_unit = nil
          @cat_axis_cross_between = nil
          @cat_axis_disp_units = nil
          @val_axis_pos = nil
          @wireframe = nil
          @band_formats = nil
          @pivot_formats = []
          @of_pie_type = nil
          @split_type = nil
          @split_position = nil
          @custom_split = nil
          @inside_cust_split = false
          @second_pie_size = nil
          @inside_band_fmts = false
          @inside_band_fmt = false
          @inside_band_fmt_sp_pr = false
          @inside_band_fmt_ln = false
          @inside_band_fmt_solid_fill = false
          @current_band_fmt = nil
          @inside_pivot_fmts = false
          @inside_pivot_fmt = false
          @inside_pivot_fmt_sp_pr = false
          @inside_pivot_fmt_ln = false
          @inside_pivot_fmt_solid_fill = false
          @inside_pivot_fmt_marker = false
          @current_pivot_fmt = nil
          @data_table = nil
          @plot_area_fill = nil
          @plot_area_no_fill = nil
          @plot_area_line_color = nil
          @plot_area_line_width = nil
          @plot_area_line_dash = nil
          @plot_area_no_line = nil
          @inside_plot_area = false
          @inside_plot_area_sp_pr = false
          @inside_plot_area_ln = false
          @inside_plot_area_solid_fill = false
          @inside_ax_sp_pr = false
          @inside_ax_ln = false
          @inside_ax_solid_fill = false
          @cat_axis_fill = nil
          @cat_axis_no_fill = nil
          @val_axis_fill = nil
          @val_axis_no_fill = nil
          @cat_axis_line_color = nil
          @cat_axis_line_width = nil
          @cat_axis_line_dash = nil
          @cat_axis_no_line = nil
          @val_axis_line_color = nil
          @val_axis_line_width = nil
          @val_axis_line_dash = nil
          @val_axis_no_line = nil
          @inside_d_table = false
          @inside_d_table_sp_pr = false
          @inside_d_table_ln = false
          @inside_d_table_solid_fill = false
          @d_table_font = nil
          @inside_view_3d = false
          @inside_wall = false
          @current_wall = nil
          @inside_wall_sp_pr = false
          @inside_wall_ln = false
          @inside_wall_solid_fill = false
          @floor = nil
          @side_wall = nil
          @back_wall = nil
          @inside_scaling = false
          @inside_title = false
          @inside_t = false
          @text_buffer = +""
          @inside_ser = false
          @inside_ser_sp_pr = false
          @inside_ser_solid_fill = false
          @inside_ser_ln = false
          @inside_ser_marker = false
          @inside_marker_sp_pr = false
          @inside_marker_ln = false
          @inside_marker_solid_fill = false
          @inside_dpt = false
          @inside_dpt_marker = false
          @inside_dpt_marker_sp_pr = false
          @inside_dpt_marker_solid_fill = false
          @inside_dpt_marker_ln = false
          @inside_dpt_sp_pr = false
          @inside_dpt_solid_fill = false
          @inside_dpt_ln = false
          @current_dpt = nil
          @inside_trendline = false
          @inside_trendline_name = false
          @current_trendline = nil
          @inside_trendline_sp_pr = false
          @inside_trendline_ln = false
          @inside_trendline_solid_fill = false
          @inside_trendline_lbl = false
          @inside_trendline_lbl_tx = false
          @inside_trendline_lbl_sp_pr = false
          @inside_trendline_lbl_ln = false
          @inside_trendline_lbl_solid_fill = false
          @trendline_lbl_font = nil
          @inside_err_bars = false
          @current_err_bars = nil
          @inside_err_bars_sp_pr = false
          @inside_err_bars_ln = false
          @inside_err_bars_solid_fill = false
          @inside_err_bars_plus = false
          @inside_err_bars_minus = false
          @current_ser = nil
          @inside_cat = false
          @inside_val = false
          @inside_bubble_size = false
          @inside_f = false
          @inside_num_cache = false
          @inside_str_cache = false
          @inside_cache_pt = false
          @inside_cache_v = false
          @current_cache_idx = 0
          @cache_values = []
          @cache_gaps = 0
          @cache_points = 0
          @inside_legend = false
          @inside_legend_entry = false
          @current_legend_entry = nil
          @legend_font = nil
          @inside_legend_sp_pr = false
          @inside_legend_ln = false
          @inside_legend_solid_fill = false
          @inside_dlbls = false
          @inside_dlbl = false
          @inside_dlbl_tx = false
          @inside_dlbl_sp_pr = false
          @inside_dlbl_solid_fill = false
          @inside_dlbl_ln = false
          @current_dlbl = nil
          @inside_dlbls_sp_pr = false
          @inside_dlbls_ln = false
          @inside_dlbls_solid_fill = false
          @dlbls_font = nil
          @dlbl_target = nil
          @inside_separator = false
          @inside_leader_lines = false
          @inside_leader_lines_sp_pr = false
          @inside_leader_lines_ln = false
          @inside_leader_lines_solid_fill = false
          @inside_cat_ax = false
          @inside_val_ax = false
          @inside_ax_title = false
          @inside_ax_title_rpr = false
          @inside_ax_title_sp_pr = false
          @inside_ax_title_ln = false
          @inside_ax_title_solid_fill = false
          @cat_axis_title_font = nil
          @val_axis_title_font = nil
          @cat_axis_title_fill = nil
          @cat_axis_title_no_fill = nil
          @cat_axis_title_line_color = nil
          @cat_axis_title_line_width = nil
          @cat_axis_title_line_dash = nil
          @cat_axis_title_no_line = nil
          @val_axis_title_fill = nil
          @val_axis_title_no_fill = nil
          @val_axis_title_line_color = nil
          @val_axis_title_line_width = nil
          @val_axis_title_line_dash = nil
          @val_axis_title_no_line = nil
          @inside_title_rpr = false
          @title_depth = 0
          @inside_axis_tx_pr = false
          @inside_axis_def_rpr = false
          @cat_axis_font = nil
          @val_axis_font = nil
        end

        # Returns the settings of the secondary value axis that the chart holds, by the keyword of
        # the writer. A setting that is not in the file is left out.
        def secondary_value_axis_settings
          SECONDARY_VALUE_AXIS_SETTINGS.to_h { |key| [key, public_send(key)] }.reject { |key, value| value.nil? || (value == false && key != :sec_val_axis_delete) }
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          return if @skipped_axis

          if CHART_TYPES.include?(name)
            @chart_type ||= name
            @chart_types << name
            @current_chart_type = name
            # The schema gives the direction a default, for a file that leaves it out.
            @bar_direction ||= "col" if %w[barChart bar3DChart].include?(name)
            @current_chart_series = []
            @chart_axis_ids = []
            @group_data_labels = {}
            @group_grouping = nil
          end

          case name
          when "chart"
            @inside_chart = true
          when "plotArea"
            @inside_plot_area = true
          when "axId"
            if @inside_val_ax
              start_value_axis(attributes["val"])
            elsif @current_chart_type
              @chart_axis_ids << attributes["val"]
            end
          when "grouping"
            @group_grouping = attributes["val"]
            @grouping ||= attributes["val"]
          when "barDir"
            @bar_direction = attributes["val"] if attributes["val"]
          when "varyColors"
            @vary_colors = !Utils.false_text?(attributes["val"])
          when "autoTitleDeleted"
            @auto_title_deleted = !Utils.false_text?(attributes["val"])
          when "view3D"
            @inside_view_3d = true
            @view_3d = {}
          when "rotX"
            @view_3d[:rotation_x] = attributes["val"].to_i if @inside_view_3d && attributes["val"]
          when "hPercent"
            @view_3d[:height_percent] = attributes["val"].to_i if @inside_view_3d && attributes["val"]
          when "rotY"
            @view_3d[:rotation_y] = attributes["val"].to_i if @inside_view_3d && attributes["val"]
          when "depthPercent"
            @view_3d[:depth_percent] = attributes["val"].to_i if @inside_view_3d && attributes["val"]
          when "rAngAx"
            @view_3d[:right_angle_axes] = !Utils.false_text?(attributes["val"]) if @inside_view_3d
          when "perspective"
            @view_3d[:perspective] = attributes["val"].to_i if @inside_view_3d && attributes["val"]
          when "floor"
            @inside_wall = true
            @current_wall = (@floor ||= {})
          when "sideWall"
            @inside_wall = true
            @current_wall = (@side_wall ||= {})
          when "backWall"
            @inside_wall = true
            @current_wall = (@back_wall ||= {})
          when "gapWidth"
            if @inside_up_down_bars && attributes["val"]
              @up_down_bars[:gap_width] = attributes["val"].to_i
            elsif attributes["val"]
              @gap_width = attributes["val"].to_i
            end
          when "overlap"
            @overlap = attributes["val"]&.to_i if attributes["val"]
          when "gapDepth"
            @gap_depth = attributes["val"]&.to_i if attributes["val"]
          when "shape"
            if @inside_ser && @current_ser && attributes["val"]
              @current_ser[:shape] = attributes["val"]
            elsif attributes["val"]
              @bar_shape = attributes["val"]
            end
          when "bubble3D"
            if @inside_dpt && @current_dpt && attributes["val"]
              @current_dpt[:bubble_3d] = !Utils.false_text?(attributes["val"])
            elsif attributes["val"] && @bubble_3d.nil?
              # Each series has its own; the chart holds the one of the first.
              @bubble_3d = !Utils.false_text?(attributes["val"])
            end
          when "bubbleScale"
            @bubble_scale = attributes["val"]&.to_i if attributes["val"]
          when "showNegBubbles"
            @show_negative_bubbles = !Utils.false_text?(attributes["val"])
          when "sizeRepresents"
            @size_represents = attributes["val"] if attributes["val"]
          when "firstSliceAng"
            @first_slice_angle = attributes["val"]&.to_i if attributes["val"]
          when "holeSize"
            @hole_size = attributes["val"]&.to_i if attributes["val"]
          when "smooth"
            if @inside_ser && @current_ser && attributes["val"]
              @current_ser[:smooth] = !Utils.false_text?(attributes["val"])
            elsif attributes["val"]
              @smooth = !Utils.false_text?(attributes["val"])
            end
          when "invertIfNegative"
            if @inside_dpt && @current_dpt && attributes["val"]
              @current_dpt[:invert_if_negative] = !Utils.false_text?(attributes["val"])
            elsif @inside_ser && @current_ser && attributes["val"]
              @current_ser[:invert_if_negative] = !Utils.false_text?(attributes["val"])
            end
          when "explosion"
            if @inside_dpt && @current_dpt && attributes["val"]
              @current_dpt[:explosion] = attributes["val"].to_i
            elsif @inside_ser && @current_ser && attributes["val"]
              @current_ser[:explosion] = attributes["val"].to_i
            end
          when "marker"
            if @inside_pivot_fmt
              @inside_pivot_fmt_marker = true
              (@current_pivot_fmt ||= {})[:marker] ||= {}
            elsif @inside_dpt
              @inside_dpt_marker = true
            elsif attributes["val"] && !@inside_ser
              @marker = !Utils.false_text?(attributes["val"])
            elsif @inside_ser
              @inside_ser_marker = true
            end
          when "symbol"
            if @inside_pivot_fmt_marker && @current_pivot_fmt && attributes["val"]
              (@current_pivot_fmt[:marker] ||= {})[:symbol] = attributes["val"]
            elsif @inside_dpt_marker && @current_dpt && attributes["val"]
              @current_dpt[:marker_symbol] = attributes["val"]
            elsif @inside_ser_marker && @current_ser && attributes["val"]
              @current_ser[:marker_symbol] = attributes["val"]
            end
          when "size"
            if @inside_pivot_fmt_marker && @current_pivot_fmt && attributes["val"]
              (@current_pivot_fmt[:marker] ||= {})[:size] = attributes["val"].to_i
            elsif @inside_dpt_marker && @current_dpt && attributes["val"]
              @current_dpt[:marker_size] = attributes["val"].to_i
            elsif @inside_ser_marker && @current_ser && attributes["val"]
              @current_ser[:marker_size] = attributes["val"].to_i
            end
          when "scatterStyle"
            @scatter_style = attributes["val"] if attributes["val"]
          when "radarStyle"
            @radar_style = attributes["val"] if attributes["val"]
          when "ofPieType"
            @of_pie_type = attributes["val"] if attributes["val"]
          when "splitType"
            @split_type = attributes["val"] if attributes["val"]
          when "splitPos"
            @split_position = attributes["val"].to_f if attributes["val"]
          when "custSplit"
            @custom_split = []
            @inside_cust_split = true
          when "secondPiePt"
            @custom_split << attributes["val"].to_i if @inside_cust_split && attributes["val"]
          when "secondPieSize"
            @second_pie_size = attributes["val"].to_i if attributes["val"]
          when "dropLines"
            @drop_lines = true
            @inside_drop_lines = true
          when "hiLowLines"
            @high_low_lines = true
            @inside_hi_low_lines = true
          when "serLines"
            @series_lines = true
            @inside_ser_lines = true
          when "upDownBars"
            @inside_up_down_bars = true
            @up_down_bars = {}
          when "upBars"
            @inside_up_bars = true if @inside_up_down_bars
          when "downBars"
            @inside_down_bars = true if @inside_up_down_bars
          when "wireframe"
            @wireframe = !Utils.false_text?(attributes["val"])
          when "bandFmts"
            @inside_band_fmts = true
            @band_formats = []
          when "bandFmt"
            if @inside_band_fmts
              @inside_band_fmt = true
              @current_band_fmt = {}
            end
          when "pivotFmts"
            @inside_pivot_fmts = true
          when "pivotFmt"
            if @inside_pivot_fmts
              @inside_pivot_fmt = true
              @current_pivot_fmt = {}
            end
          when "ser"
            @inside_ser = true
            @current_ser = {}
          when "dPt"
            if @inside_ser
              @inside_dpt = true
              @current_dpt = {}
            end
          when "trendline"
            if @inside_ser
              @inside_trendline = true
              @current_trendline = {}
            end
          when "trendlineType"
            @current_trendline[:type] = attributes["val"] if @inside_trendline && @current_trendline && attributes["val"]
          when "order"
            if @inside_trendline && @current_trendline && attributes["val"]
              @current_trendline[:order] = attributes["val"].to_i
            elsif @inside_ser && @current_ser && attributes["val"]
              @current_ser[:order] = attributes["val"].to_i
            end
          when "period"
            @current_trendline[:period] = attributes["val"].to_i if @inside_trendline && @current_trendline && attributes["val"]
          when "forward"
            @current_trendline[:forward] = attributes["val"].to_f if @inside_trendline && @current_trendline && attributes["val"]
          when "backward"
            @current_trendline[:backward] = attributes["val"].to_f if @inside_trendline && @current_trendline && attributes["val"]
          when "intercept"
            @current_trendline[:intercept] = attributes["val"].to_f if @inside_trendline && @current_trendline && attributes["val"]
          when "dispRSqr"
            @current_trendline[:display_r_squared] = !Utils.false_text?(attributes["val"]) if @inside_trendline && @current_trendline
          when "dispEq"
            @current_trendline[:display_equation] = !Utils.false_text?(attributes["val"]) if @inside_trendline && @current_trendline
          when "trendlineLbl"
            @inside_trendline_lbl = true if @inside_trendline
          when "errBars"
            if @inside_ser
              @inside_err_bars = true
              @current_err_bars = {}
            end
          when "errDir"
            @current_err_bars[:direction] = attributes["val"] if @inside_err_bars && @current_err_bars && attributes["val"]
          when "errBarType"
            @current_err_bars[:bar_type] = attributes["val"] if @inside_err_bars && @current_err_bars && attributes["val"]
          when "errValType"
            @current_err_bars[:value_type] = attributes["val"] if @inside_err_bars && @current_err_bars && attributes["val"]
          when "noEndCap"
            @current_err_bars[:no_end_cap] = !Utils.false_text?(attributes["val"]) if @inside_err_bars && @current_err_bars
          when "plus"
            @inside_err_bars_plus = true if @inside_err_bars
          when "minus"
            @inside_err_bars_minus = true if @inside_err_bars
          when "name"
            if @inside_trendline
              @inside_trendline_name = true
              @text_buffer = +""
            end
          when "spPr"
            if @inside_pivot_fmt
              @inside_pivot_fmt_sp_pr = true
            elsif @inside_band_fmt
              @inside_band_fmt_sp_pr = true
            elsif @inside_dpt_marker
              @inside_dpt_marker_sp_pr = true
            elsif @inside_dpt
              @inside_dpt_sp_pr = true
            elsif @inside_ser_marker
              @inside_marker_sp_pr = true
            elsif @inside_leader_lines
              @inside_leader_lines_sp_pr = true
            elsif @inside_dlbl
              @inside_dlbl_sp_pr = true
            elsif @inside_dlbls && !@inside_dlbl
              @inside_dlbls_sp_pr = true
            elsif @inside_trendline_lbl
              @inside_trendline_lbl_sp_pr = true
            elsif @inside_trendline
              @inside_trendline_sp_pr = true
            elsif @inside_err_bars
              @inside_err_bars_sp_pr = true
            elsif @inside_ser
              @inside_ser_sp_pr = true
            elsif @inside_drop_lines
              @inside_drop_lines_sp_pr = true
            elsif @inside_hi_low_lines
              @inside_hi_low_lines_sp_pr = true
            elsif @inside_ser_lines
              @inside_ser_lines_sp_pr = true
            elsif @inside_up_bars || @inside_down_bars
              @inside_up_down_bar_sp_pr = true
            elsif @inside_gridlines
              @inside_gridlines_sp_pr = true
            elsif @inside_ax_title
              @inside_ax_title_sp_pr = true
            elsif @inside_disp_units_lbl
              @inside_disp_units_lbl_sp_pr = true
            elsif @inside_cat_ax || @inside_val_ax
              @inside_ax_sp_pr = true
            elsif @inside_wall && @current_wall
              @inside_wall_sp_pr = true
            elsif @inside_legend
              @inside_legend_sp_pr = true
            elsif @inside_d_table
              @inside_d_table_sp_pr = true
            elsif @inside_title && @title_depth == 1 && !@inside_ax_title
              @inside_title_sp_pr = true
            elsif @inside_plot_area
              @inside_plot_area_sp_pr = true
            elsif !@inside_chart
              @inside_chart_space_sp_pr = true
            end
          when "ln"
            if @inside_pivot_fmt_sp_pr && @current_pivot_fmt
              @inside_pivot_fmt_ln = true
              @current_pivot_fmt[:line_width] = attributes["w"].to_i / 12_700.0 if attributes["w"]
            elsif @inside_band_fmt_sp_pr && @current_band_fmt
              @inside_band_fmt_ln = true
              @current_band_fmt[:line_width] = attributes["w"].to_i / 12_700.0 if attributes["w"]
            elsif @inside_dpt_marker_sp_pr && @current_dpt
              @inside_dpt_marker_ln = true
              @current_dpt[:marker_line_width] = attributes["w"].to_i / 12_700.0 if attributes["w"]
            elsif @inside_dpt && @inside_dpt_sp_pr
              @inside_dpt_ln = true
              @current_dpt[:line_width] = attributes["w"].to_i / 12_700.0 if @current_dpt && attributes["w"]
            elsif @inside_marker_sp_pr && @current_ser
              @inside_marker_ln = true
              @current_ser[:marker_line_width] = attributes["w"].to_i / 12_700.0 if attributes["w"]
            elsif @inside_dlbl_sp_pr && @current_dlbl
              @inside_dlbl_ln = true
              @current_dlbl[:line_width] = attributes["w"].to_i / 12_700.0 if attributes["w"]
            elsif @inside_dlbls_sp_pr
              @inside_dlbls_ln = true
              @dlbl_target[:line_width] = attributes["w"].to_i / 12_700.0 if attributes["w"]
            elsif @inside_trendline_lbl_sp_pr
              @inside_trendline_lbl_ln = true
              (@current_trendline[:label] ||= {})[:line_width] = attributes["w"].to_i / 12_700.0 if @current_trendline && attributes["w"]
            elsif @inside_trendline_sp_pr
              @inside_trendline_ln = true
              @current_trendline[:line_width] = attributes["w"].to_i / 12_700.0 if @current_trendline && attributes["w"]
            elsif @inside_err_bars_sp_pr
              @inside_err_bars_ln = true
              @current_err_bars[:line_width] = attributes["w"].to_i / 12_700.0 if @current_err_bars && attributes["w"]
            elsif @inside_leader_lines_sp_pr
              @inside_leader_lines_ln = true
              (@dlbl_target[:leader_lines] ||= {})[:line_width] = attributes["w"].to_i / 12_700.0 if attributes["w"] && @inside_dlbls
            elsif @inside_ser && @inside_ser_sp_pr
              @inside_ser_ln = true
              @current_ser[:line_width] = attributes["w"].to_i / 12_700.0 if @current_ser && attributes["w"]
              @current_ser[:line_cap] = Elements::Enums.from_xml(:line_cap, attributes["cap"]) if @current_ser && attributes["cap"]
            elsif @inside_drop_lines_sp_pr
              @inside_drop_lines_ln = true
              if attributes["w"]
                @drop_lines = {} if @drop_lines == true
                @drop_lines[:line_width] = attributes["w"].to_i / 12_700.0
              end
            elsif @inside_hi_low_lines_sp_pr
              @inside_hi_low_lines_ln = true
              if attributes["w"]
                @high_low_lines = {} if @high_low_lines == true
                @high_low_lines[:line_width] = attributes["w"].to_i / 12_700.0
              end
            elsif @inside_ser_lines_sp_pr
              @inside_ser_lines_ln = true
              if attributes["w"]
                @series_lines = {} if @series_lines == true
                @series_lines[:line_width] = attributes["w"].to_i / 12_700.0
              end
            elsif @inside_up_down_bar_sp_pr
              @inside_up_down_bar_ln = true
              bar_key = @inside_up_bars ? :up_bars : :down_bars
              if attributes["w"]
                @up_down_bars[bar_key] ||= {}
                @up_down_bars[bar_key][:line_width] = attributes["w"].to_i / 12_700.0
              end
            elsif @inside_ax_title_sp_pr
              @inside_ax_title_ln = true
              if attributes["w"]
                lw = attributes["w"].to_i / 12_700.0
                if @inside_cat_ax
                  @cat_axis_title_line_width = lw
                elsif @inside_val_ax
                  assign_axis(:title_line_width, lw)
                end
              end
            elsif @inside_disp_units_lbl_sp_pr
              @inside_disp_units_lbl_ln = true
              axis_disp_units_label[:line_width] = attributes["w"].to_i / 12_700.0 if attributes["w"]
            elsif @inside_gridlines_sp_pr
              @inside_gridlines_ln = true
              if attributes["w"] && @gridlines_target
                gl = instance_variable_get(:"@#{@gridlines_target}")
                gl = {} if gl == true
                gl[:line_width] = attributes["w"].to_i / 12_700.0
                instance_variable_set(:"@#{@gridlines_target}", gl)
              end
            elsif @inside_plot_area_sp_pr
              @inside_plot_area_ln = true
              @plot_area_line_width = attributes["w"].to_i if attributes["w"]
            elsif @inside_ax_sp_pr
              @inside_ax_ln = true
              if attributes["w"]
                if @inside_cat_ax
                  @cat_axis_line_width = attributes["w"].to_i
                elsif @inside_val_ax
                  assign_axis(:line_width, attributes["w"].to_i)
                end
              end
            elsif @inside_wall_sp_pr
              @inside_wall_ln = true
              @current_wall[:line_width] = attributes["w"].to_i if @current_wall && attributes["w"]
            elsif @inside_legend_sp_pr
              @inside_legend_ln = true
              @legend[:line_width] = attributes["w"].to_i / 12_700.0 if attributes["w"]
            elsif @inside_d_table_sp_pr
              @inside_d_table_ln = true
              @data_table[:line_width] = attributes["w"].to_i / 12_700.0 if @data_table && attributes["w"]
            elsif @inside_title_sp_pr
              @inside_title_ln = true
              @title_line_width = attributes["w"].to_i / 12_700.0 if attributes["w"]
            elsif @inside_chart_space_sp_pr
              @inside_chart_space_ln = true
              @chart_line_width = attributes["w"].to_i / 12_700.0 if attributes["w"]
            end
          when "round"
            @current_ser[:line_join] = :round if @inside_ser && @inside_ser_ln && @current_ser
          when "bevel"
            @current_ser[:line_join] = :bevel if @inside_ser && @inside_ser_ln && @current_ser
          when "prstDash"
            assign_line_setting(:line_dash, attributes["val"]) if attributes["val"]
          when "miter"
            if @inside_ser && @inside_ser_ln && @current_ser
              @current_ser[:line_join] = :miter
              @current_ser[:line_miter_limit] = attributes["lim"].to_i if attributes["lim"]
            end
          when "solidFill"
            if @inside_pivot_fmt_sp_pr
              @inside_pivot_fmt_solid_fill = true
            elsif @inside_band_fmt_sp_pr
              @inside_band_fmt_solid_fill = true
            elsif @inside_dpt_marker_sp_pr
              @inside_dpt_marker_solid_fill = true
            elsif @inside_dpt && @inside_dpt_sp_pr
              @inside_dpt_solid_fill = true
            elsif @inside_marker_sp_pr
              @inside_marker_solid_fill = true
            elsif @inside_dlbl_sp_pr
              @inside_dlbl_solid_fill = true
            elsif @inside_dlbls_sp_pr
              @inside_dlbls_solid_fill = true
            elsif @inside_trendline_lbl_sp_pr
              @inside_trendline_lbl_solid_fill = true
            elsif @inside_trendline_sp_pr
              @inside_trendline_solid_fill = true
            elsif @inside_err_bars_sp_pr
              @inside_err_bars_solid_fill = true
            elsif @inside_leader_lines_sp_pr
              @inside_leader_lines_solid_fill = true
            elsif @inside_ser && @inside_ser_sp_pr
              @inside_ser_solid_fill = true
            elsif @inside_drop_lines_sp_pr
              @inside_drop_lines_solid_fill = true
            elsif @inside_hi_low_lines_sp_pr
              @inside_hi_low_lines_solid_fill = true
            elsif @inside_ser_lines_sp_pr
              @inside_ser_lines_solid_fill = true
            elsif @inside_up_down_bar_sp_pr
              @inside_up_down_bar_solid_fill = true
            elsif @inside_ax_title_sp_pr
              @inside_ax_title_solid_fill = true
            elsif @inside_disp_units_lbl_sp_pr
              @inside_disp_units_lbl_solid_fill = true
            elsif @inside_plot_area_sp_pr
              @inside_plot_area_solid_fill = true
            elsif @inside_gridlines_sp_pr
              @inside_gridlines_solid_fill = true
            elsif @inside_ax_sp_pr
              @inside_ax_solid_fill = true
            elsif @inside_wall_sp_pr
              @inside_wall_solid_fill = true
            elsif @inside_legend_sp_pr
              @inside_legend_solid_fill = true
            elsif @inside_d_table_sp_pr
              @inside_d_table_solid_fill = true
            elsif @inside_title_sp_pr
              @inside_title_solid_fill = true
            elsif @inside_chart_space_sp_pr
              @inside_chart_space_solid_fill = true
            end
          when "noFill"
            if assign_line_setting(:no_line, true)
              # The line has no color, and the box of the part may have one.
            elsif @inside_pivot_fmt_sp_pr && @current_pivot_fmt
              @current_pivot_fmt[:no_fill] = true
            elsif @inside_band_fmt_sp_pr && @current_band_fmt
              @current_band_fmt[:no_fill] = true
            elsif @inside_dpt_marker_sp_pr && @current_dpt
              @current_dpt[:marker_no_fill] = true
            elsif @inside_ser && @inside_ser_sp_pr && @current_ser
              @current_ser[:no_fill] = true
            elsif @inside_marker_sp_pr && @current_ser
              @current_ser[:marker_no_fill] = true
            elsif @inside_dpt && @inside_dpt_sp_pr && @current_dpt
              @current_dpt[:no_fill] = true
            elsif @inside_up_down_bar_sp_pr
              bar_key = @inside_up_bars ? :up_bars : :down_bars
              @up_down_bars[bar_key] ||= {}
              @up_down_bars[bar_key][:no_fill] = true
            elsif @inside_wall_sp_pr && @current_wall
              @current_wall[:no_fill] = true
            elsif @inside_ax_title_sp_pr && @inside_cat_ax
              @cat_axis_title_no_fill = true
            elsif @inside_ax_title_sp_pr && @inside_val_ax
              assign_axis(:title_no_fill, true)
            elsif @inside_title_sp_pr
              @title_no_fill = true
            elsif @inside_dlbl_sp_pr && @current_dlbl
              @current_dlbl[:no_fill] = true
            elsif @inside_dlbls_sp_pr
              @dlbl_target[:no_fill] = true
            elsif @inside_trendline_lbl_sp_pr && @current_trendline
              (@current_trendline[:label] ||= {})[:no_fill] = true
            elsif @inside_err_bars_sp_pr && @current_err_bars
              @current_err_bars[:no_fill] = true
            elsif @inside_disp_units_lbl_sp_pr
              axis_disp_units_label[:no_fill] = true
            elsif @inside_legend_sp_pr
              @legend[:no_fill] = true
            elsif @inside_d_table_sp_pr && @data_table
              @data_table[:no_fill] = true
            elsif @inside_ax_sp_pr && @inside_cat_ax
              @cat_axis_no_fill = true
            elsif @inside_ax_sp_pr && @inside_val_ax
              assign_axis(:no_fill, true)
            elsif @inside_plot_area_sp_pr
              @plot_area_no_fill = true
            elsif @inside_chart_space_sp_pr
              @chart_no_fill = true
            end
          when "srgbClr", "sysClr", "prstClr"
            color = Utils.drawing_rgb(name, attributes)
            assign_chart_color(color) if color
          when "schemeClr"
            assign_chart_color(@scheme_color = { scheme: attributes["val"] }) if attributes["val"]
          when "tint", "shade", "alpha", "alphaOff", "alphaMod", "hue", "hueOff", "hueMod", "sat", "satOff", "satMod", "lum", "lumOff", "lumMod",
               "red", "redOff", "redMod", "green", "greenOff", "greenMod", "blue", "blueOff", "blueMod", "comp", "inv", "gray", "gamma", "invGamma"
            # The part of the chart that was given the color above holds this Hash.
            (@scheme_color[:transforms] ||= []) << { type: name, val: attributes["val"]&.to_i }.compact if @scheme_color
          when "cat", "xVal"
            @inside_cat = true if @inside_ser
          when "val", "yVal"
            if @inside_err_bars && @current_err_bars && attributes["val"]
              @current_err_bars[:value] = attributes["val"].to_f
            elsif @inside_ser
              @inside_val = true
            end
          when "bubbleSize"
            @inside_bubble_size = true if @inside_ser
          when "f"
            @inside_f = true
            @text_buffer = +""
          when "numRef"
            @current_ser[:category_ref_type] = :num if @inside_ser && @inside_cat && @current_ser
          when "numCache"
            @inside_num_cache = true
            @cache_values = []
          when "strCache"
            @inside_str_cache = true
            @cache_values = []
          when "pt"
            if (@inside_num_cache || @inside_str_cache) && attributes["idx"]
              @inside_cache_pt = true
              @current_cache_idx = attributes["idx"].to_i
            end
          when "v"
            if @inside_cache_pt
              @inside_cache_v = true
              @text_buffer = +""
            elsif @inside_ser_tx
              @inside_ser_name = true
              @text_buffer = +""
            end
          when "title"
            @title_depth += 1
            if @inside_cat_ax || @inside_val_ax
              @inside_ax_title = true
            elsif @title_depth == 1
              @inside_title = true
            end
          when "t"
            @inside_t = true
            @text_buffer = +""
          when "p", "br"
            # A paragraph after another one, and a break in one, start a line of the text.
            if @inside_dlbl_tx then @current_dlbl[:text] << "\n" if @current_dlbl&.key?(:text)
            elsif @inside_trendline_lbl_tx then @current_trendline[:label][:text] << "\n" if @current_trendline&.dig(:label, :text)
            elsif title_text then add_title_text("\n")
            end
          when "rPr"
            read_title_font(attributes)
          when "latin"
            if @inside_axis_def_rpr && attributes["typeface"]
              if @inside_disp_units_lbl
                (@disp_units_lbl_font ||= {})[:name] = attributes["typeface"]
              elsif @inside_cat_ax
                (@cat_axis_font ||= {})[:name] = attributes["typeface"]
              elsif @inside_val_ax
                axis_part(:font)[:name] = attributes["typeface"]
              elsif @inside_legend_entry && @current_legend_entry
                (@current_legend_entry[:font] ||= {})[:name] = attributes["typeface"]
              elsif @inside_legend
                (@legend_font ||= {})[:name] = attributes["typeface"]
              elsif @inside_d_table
                (@d_table_font ||= {})[:name] = attributes["typeface"]
              elsif @inside_dlbl && @current_dlbl
                (@current_dlbl[:font] ||= {})[:name] = attributes["typeface"]
              elsif @inside_dlbls
                (@dlbls_font ||= {})[:name] = attributes["typeface"]
              elsif @inside_trendline_lbl && @current_trendline
                (@trendline_lbl_font ||= {})[:name] = attributes["typeface"]
              elsif @inside_chart_space_tx_pr
                (@chart_font ||= {})[:name] = attributes["typeface"]
              end
            elsif @inside_title_rpr && @title_font && attributes["typeface"]
              @title_font[:name] = attributes["typeface"]
            elsif @inside_ax_title_rpr && attributes["typeface"]
              if @inside_cat_ax
                (@cat_axis_title_font ||= {})[:name] = attributes["typeface"]
              elsif @inside_val_ax
                axis_part(:title_font)[:name] = attributes["typeface"]
              end
            end
          when "legend"
            @inside_legend = true
            @legend = {}
          when "legendPos"
            @legend[:position] = attributes["val"] if @inside_legend && attributes["val"]
          when "manualLayout"
            @manual_layout = {}
          when "layoutTarget", "xMode", "yMode", "wMode", "hMode"
            @manual_layout[MANUAL_LAYOUT_KEYS.fetch(name)] = attributes["val"] if @manual_layout && attributes["val"]
          when "x", "y", "w", "h"
            @manual_layout[MANUAL_LAYOUT_KEYS.fetch(name)] = attributes["val"].to_f if @manual_layout && attributes["val"]
          when "legendEntry"
            if @inside_legend
              @inside_legend_entry = true
              @current_legend_entry = {}
            end
          when "idx"
            if @inside_pivot_fmt && @current_pivot_fmt && attributes["val"]
              @current_pivot_fmt[:index] = attributes["val"].to_i
            elsif @inside_band_fmt && @current_band_fmt && attributes["val"]
              @current_band_fmt[:index] = attributes["val"].to_i
            elsif @inside_dlbl && @current_dlbl && attributes["val"]
              @current_dlbl[:index] = attributes["val"].to_i
            elsif @inside_dpt && @current_dpt && attributes["val"]
              @current_dpt[:index] = attributes["val"].to_i
            elsif @inside_legend_entry && @current_legend_entry && attributes["val"]
              @current_legend_entry[:index] = attributes["val"].to_i
            end
          when "delete"
            if @inside_dlbl && @current_dlbl && attributes["val"]
              @current_dlbl[:delete] = !Utils.false_text?(attributes["val"])
            elsif @inside_dlbls
              @dlbl_target[:delete] = true unless Utils.false_text?(attributes["val"])
            elsif @inside_legend_entry && @current_legend_entry && attributes["val"]
              @current_legend_entry[:delete] = !Utils.false_text?(attributes["val"])
            elsif attributes["val"]
              if @inside_cat_ax
                @cat_axis_delete = !Utils.false_text?(attributes["val"])
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_delete = !Utils.false_text?(attributes["val"])
                else
                  @val_axis_delete = !Utils.false_text?(attributes["val"])
                end
              elsif @inside_ser_ax
                @ser_axis_delete = !Utils.false_text?(attributes["val"])
              end
            end
          when "overlay"
            if @inside_legend && attributes["val"]
              @legend[:overlay] = !Utils.false_text?(attributes["val"])
            elsif @inside_title && @title_depth == 1 && !@inside_ax_title && attributes["val"]
              @title_overlay = !Utils.false_text?(attributes["val"])
            end
          when "dLbls"
            if @inside_ser || @chart_type
              @inside_dlbls = true
              @dlbl_target = @inside_ser && @current_ser ? (@current_ser[:data_labels] ||= {}) : @group_data_labels
            end
          when "dLbl"
            if @inside_dlbls
              @inside_dlbl = true
              @current_dlbl = {}
            end
          when "tx"
            @inside_dlbl_tx = true if @inside_dlbl
            @inside_trendline_lbl_tx = true if @inside_trendline_lbl
            @inside_ser_tx = true if @inside_ser && !@inside_dlbl && !@inside_trendline_lbl
          when "showVal"
            if @inside_dlbl && @current_dlbl
              @current_dlbl[:show_value] = !Utils.false_text?(attributes["val"])
            elsif @inside_dlbls
              @dlbl_target[:show_value] = !Utils.false_text?(attributes["val"])
            end
          when "showCatName"
            if @inside_dlbl && @current_dlbl
              @current_dlbl[:show_category_name] = !Utils.false_text?(attributes["val"])
            elsif @inside_dlbls
              @dlbl_target[:show_category_name] = !Utils.false_text?(attributes["val"])
            end
          when "showSerName"
            if @inside_dlbl && @current_dlbl
              @current_dlbl[:show_series_name] = !Utils.false_text?(attributes["val"])
            elsif @inside_dlbls
              @dlbl_target[:show_series_name] = !Utils.false_text?(attributes["val"])
            end
          when "showPercent"
            if @inside_dlbl && @current_dlbl
              @current_dlbl[:show_percent] = !Utils.false_text?(attributes["val"])
            elsif @inside_dlbls
              @dlbl_target[:show_percent] = !Utils.false_text?(attributes["val"])
            end
          when "showLegendKey"
            if @inside_dlbl && @current_dlbl
              @current_dlbl[:show_legend_key] = !Utils.false_text?(attributes["val"])
            elsif @inside_dlbls
              @dlbl_target[:show_legend_key] = !Utils.false_text?(attributes["val"])
            end
          when "dLblPos"
            if @inside_dlbl && @current_dlbl && attributes["val"]
              @current_dlbl[:position] = attributes["val"]
            elsif @inside_dlbls && attributes["val"]
              @dlbl_target[:position] = attributes["val"]
            end
          when "showBubbleSize"
            if @inside_dlbl && @current_dlbl
              @current_dlbl[:show_bubble_size] = !Utils.false_text?(attributes["val"])
            elsif @inside_dlbls
              @dlbl_target[:show_bubble_size] = !Utils.false_text?(attributes["val"])
            end
          when "separator"
            if @inside_dlbls
              @inside_separator = true
              @text_buffer = +""
            end
          when "showLeaderLines"
            @dlbl_target[:show_leader_lines] = !Utils.false_text?(attributes["val"]) if @inside_dlbls
          when "leaderLines"
            @inside_leader_lines = true if @inside_dlbls
          when "catAx", "dateAx"
            start_horizontal_axis(name)
            @cat_axis_type = :date if name == "dateAx" && @inside_cat_ax
          when "valAx"
            # Its id, which comes first in it, says which axis it is.
            @inside_val_ax = true
          when "serAx"
            @inside_ser_ax = true
          when "scaling"
            @inside_scaling = true if @inside_cat_ax || @inside_val_ax || @inside_ser_ax
          when "logBase"
            if @inside_scaling && attributes["val"]
              if @inside_cat_ax
                @cat_axis_log_base = attributes["val"].to_f
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_log_base = attributes["val"].to_f
                else
                  @val_axis_log_base = attributes["val"].to_f
                end
              end
            end
          when "max"
            if @inside_scaling && attributes["val"]
              if @inside_cat_ax
                @cat_axis_scaling_max = attributes["val"].to_f
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_scaling_max = attributes["val"].to_f
                else
                  @val_axis_scaling_max = attributes["val"].to_f
                end
              end
            end
          when "min"
            if @inside_scaling && attributes["val"]
              if @inside_cat_ax
                @cat_axis_scaling_min = attributes["val"].to_f
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_scaling_min = attributes["val"].to_f
                else
                  @val_axis_scaling_min = attributes["val"].to_f
                end
              end
            end
          when "orientation"
            if attributes["val"]
              if @inside_cat_ax
                @cat_axis_orientation = attributes["val"]
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_orientation = attributes["val"]
                else
                  @val_axis_orientation = attributes["val"]
                end
              elsif @inside_ser_ax
                @ser_axis_orientation = attributes["val"]
              end
            end
          when "numFmt"
            if @inside_trendline_lbl && @current_trendline && attributes["formatCode"]
              nf = { format_code: attributes["formatCode"] }
              nf[:source_linked] = Utils.true_text?(attributes["sourceLinked"]) if attributes["sourceLinked"]
              (@current_trendline[:label] ||= {})[:number_format] = nf
            elsif @inside_disp_units_lbl && attributes["formatCode"]
              nf = { format_code: attributes["formatCode"] }
              nf[:source_linked] = Utils.true_text?(attributes["sourceLinked"]) if attributes["sourceLinked"]
              axis_disp_units_label[:number_format] = nf
            elsif (@inside_cat_ax || @inside_val_ax) && attributes["formatCode"]
              nf = { format_code: attributes["formatCode"] }
              nf[:source_linked] = Utils.true_text?(attributes["sourceLinked"]) if attributes["sourceLinked"]
              if @inside_cat_ax
                @cat_axis_num_fmt = nf
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_num_fmt = nf
                else
                  @val_axis_num_fmt = nf
                end
              end
            elsif @inside_dlbl && @current_dlbl && attributes["formatCode"]
              nf = { format_code: attributes["formatCode"] }
              nf[:source_linked] = Utils.true_text?(attributes["sourceLinked"]) if attributes["sourceLinked"]
              @current_dlbl[:number_format] = nf
            elsif @inside_dlbls && !@inside_dlbl && attributes["formatCode"]
              nf = { format_code: attributes["formatCode"] }
              nf[:source_linked] = Utils.true_text?(attributes["sourceLinked"]) if attributes["sourceLinked"]
              @dlbl_target[:number_format] = nf
            end
          when "majorTickMark"
            if attributes["val"]
              if @inside_cat_ax
                @cat_axis_major_tick_mark = attributes["val"]
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_major_tick_mark = attributes["val"]
                else
                  @val_axis_major_tick_mark = attributes["val"]
                end
              elsif @inside_ser_ax
                @ser_axis_major_tick_mark = attributes["val"]
              end
            end
          when "minorTickMark"
            if attributes["val"]
              if @inside_cat_ax
                @cat_axis_minor_tick_mark = attributes["val"]
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_minor_tick_mark = attributes["val"]
                else
                  @val_axis_minor_tick_mark = attributes["val"]
                end
              elsif @inside_ser_ax
                @ser_axis_minor_tick_mark = attributes["val"]
              end
            end
          when "crosses"
            if attributes["val"]
              if @inside_cat_ax
                @cat_axis_crosses = attributes["val"]
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_crosses = attributes["val"]
                else
                  @val_axis_crosses = attributes["val"]
                end
              end
            end
          when "crossesAt"
            if attributes["val"]
              if @inside_cat_ax
                @cat_axis_crosses_at = attributes["val"]&.to_f
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_crosses_at = attributes["val"]&.to_f
                else
                  @val_axis_crosses_at = attributes["val"]&.to_f
                end
              end
            end
          when "tickLblSkip"
            if attributes["val"]
              if @inside_cat_ax
                @cat_axis_tick_lbl_skip = attributes["val"]&.to_i
              elsif @inside_ser_ax
                @ser_axis_tick_lbl_skip = attributes["val"]&.to_i
              end
            end
          when "tickMarkSkip"
            if attributes["val"]
              if @inside_cat_ax
                @cat_axis_tick_mark_skip = attributes["val"]&.to_i
              elsif @inside_ser_ax
                @ser_axis_tick_mark_skip = attributes["val"]&.to_i
              end
            end
          when "auto"
            @cat_axis_auto = !Utils.false_text?(attributes["val"]) if @inside_cat_ax
          when "lblAlgn"
            @cat_axis_lbl_algn = attributes["val"] if attributes["val"] && @inside_cat_ax
          when "lblOffset"
            @cat_axis_lbl_offset = attributes["val"]&.to_i if attributes["val"] && @inside_cat_ax
          when "noMultiLvlLbl"
            @cat_axis_no_multi_lvl_lbl = !Utils.false_text?(attributes["val"]) if @inside_cat_ax
          when "axPos"
            if attributes["val"]
              if @inside_cat_ax
                @cat_axis_pos = attributes["val"]
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_pos = attributes["val"]
                else
                  @val_axis_pos = attributes["val"]
                end
              elsif @inside_ser_ax
                @ser_axis_pos = attributes["val"]
              end
            end
          when "crossBetween"
            assign_axis(:cross_between, attributes["val"]) if (@inside_cat_ax || @inside_val_ax) && attributes["val"]
          when "majorUnit"
            if @inside_cat_ax && attributes["val"]
              @cat_axis_major_unit = attributes["val"].to_f
            elsif @inside_val_ax && attributes["val"]
              if @is_secondary_val_ax
                @sec_val_axis_major_unit = attributes["val"].to_f
              else
                @val_axis_major_unit = attributes["val"].to_f
              end
            end
          when "minorUnit"
            if @inside_cat_ax && attributes["val"]
              @cat_axis_minor_unit = attributes["val"].to_f
            elsif @inside_val_ax && attributes["val"]
              if @is_secondary_val_ax
                @sec_val_axis_minor_unit = attributes["val"].to_f
              else
                @val_axis_minor_unit = attributes["val"].to_f
              end
            end
          when "baseTimeUnit"
            @cat_axis_base_time_unit = attributes["val"] if @inside_cat_ax && attributes["val"]
          when "majorTimeUnit"
            @cat_axis_major_time_unit = attributes["val"] if @inside_cat_ax && attributes["val"]
          when "minorTimeUnit"
            @cat_axis_minor_time_unit = attributes["val"] if @inside_cat_ax && attributes["val"]
          when "builtInUnit"
            assign_axis(:disp_units, attributes["val"]) if @inside_disp_units && attributes["val"]
          when "custUnit"
            assign_axis(:disp_units, { custom_unit: attributes["val"].to_f }) if @inside_disp_units && attributes["val"]
          when "dispUnits"
            @inside_disp_units = true if @inside_cat_ax || @inside_val_ax
          when "dispUnitsLbl"
            @inside_disp_units_lbl = true if @inside_disp_units
          when "txPr"
            # The text properties of a title belong to it, and not to the axis it is in.
            if in_title? then nil
            elsif @inside_cat_ax || @inside_val_ax || @inside_legend || @inside_legend_entry || @inside_d_table || @inside_dlbls || @inside_trendline_lbl || @inside_disp_units_lbl
              @inside_axis_tx_pr = true
            elsif !@inside_chart
              @inside_chart_space_tx_pr = true
              @inside_axis_tx_pr = true
            end
          when "bodyPr"
            if attributes["rot"]
              rotation = Elements::DrawingUnits.from_ooxml(attributes["rot"].to_i, :degrees)
              if @inside_axis_tx_pr
                if @inside_cat_ax
                  @cat_axis_label_rotation = rotation
                elsif @inside_val_ax
                  assign_axis(:label_rotation, rotation)
                end
              elsif @inside_ax_title
                if @inside_cat_ax
                  @cat_axis_title_rotation = rotation
                elsif @inside_val_ax
                  assign_axis(:title_rotation, rotation)
                end
              elsif @inside_title && @title_depth == 1
                @title_rotation = rotation
              end
            end
          when "defRPr"
            if in_title?
              read_title_font(attributes)
            elsif @inside_axis_tx_pr
              @inside_axis_def_rpr = true
              font = {}
              font[:size] = attributes["sz"].to_i / 100.0 if attributes["sz"]
              font[:bold] = true if Utils.true_text?(attributes["b"])
              font[:italic] = true if Utils.true_text?(attributes["i"])
              if @inside_disp_units_lbl
                @disp_units_lbl_font = (@disp_units_lbl_font || {}).merge(font)
              elsif @inside_cat_ax
                @cat_axis_font = (@cat_axis_font || {}).merge(font)
              elsif @inside_val_ax
                axis_part(:font).merge!(font)
              elsif @inside_legend_entry && @current_legend_entry
                @current_legend_entry[:font] = (@current_legend_entry[:font] || {}).merge(font)
              elsif @inside_legend
                @legend_font = (@legend_font || {}).merge(font)
              elsif @inside_d_table
                @d_table_font = (@d_table_font || {}).merge(font)
              elsif @inside_dlbl && @current_dlbl
                @current_dlbl[:font] = (@current_dlbl[:font] || {}).merge(font)
              elsif @inside_dlbls
                @dlbls_font = (@dlbls_font || {}).merge(font)
              elsif @inside_trendline_lbl && @current_trendline
                @trendline_lbl_font = (@trendline_lbl_font || {}).merge(font)
              elsif @inside_chart_space_tx_pr
                @chart_font = (@chart_font || {}).merge(font)
              end
            end
          when "tickLblPos"
            if attributes["val"]
              if @inside_cat_ax
                @cat_axis_tick_lbl_pos = attributes["val"]
              elsif @inside_val_ax
                if @is_secondary_val_ax
                  @sec_val_axis_tick_lbl_pos = attributes["val"]
                else
                  @val_axis_tick_lbl_pos = attributes["val"]
                end
              elsif @inside_ser_ax
                @ser_axis_tick_lbl_pos = attributes["val"]
              end
            end
          when "majorGridlines"
            @inside_gridlines = true
            if @inside_cat_ax
              @cat_axis_major_gridlines = true
              @gridlines_target = :cat_axis_major_gridlines
            elsif @inside_val_ax
              if @is_secondary_val_ax
                @sec_val_axis_major_gridlines = true
                @gridlines_target = :sec_val_axis_major_gridlines
              else
                @val_axis_major_gridlines = true
                @gridlines_target = :val_axis_major_gridlines
              end
            end
          when "minorGridlines"
            @inside_gridlines = true
            if @inside_cat_ax
              @cat_axis_minor_gridlines = true
              @gridlines_target = :cat_axis_minor_gridlines
            elsif @inside_val_ax
              if @is_secondary_val_ax
                @sec_val_axis_minor_gridlines = true
                @gridlines_target = :sec_val_axis_minor_gridlines
              else
                @val_axis_minor_gridlines = true
                @gridlines_target = :val_axis_minor_gridlines
              end
            end
          when "plotVisOnly"
            @plot_visible_only = !Utils.false_text?(attributes["val"])
          when "dispBlanksAs"
            @display_blanks_as = attributes["val"] if attributes["val"]
          when "style"
            @style = attributes["val"]&.to_i if attributes["val"]
          when "roundedCorners"
            @rounded_corners = !Utils.false_text?(attributes["val"])
          when "protection"
            unless @inside_chart
              @inside_protection = true
              @protection = {}
            end
          when "chartObject"
            @protection[:chart_object] = !Utils.false_text?(attributes["val"]) if @inside_protection
          when "data"
            @protection[:data] = !Utils.false_text?(attributes["val"]) if @inside_protection
          when "formatting"
            @protection[:formatting] = !Utils.false_text?(attributes["val"]) if @inside_protection
          when "selection"
            @protection[:selection] = !Utils.false_text?(attributes["val"]) if @inside_protection
          when "userInterface"
            @protection[:user_interface] = !Utils.false_text?(attributes["val"]) if @inside_protection
          when "showDLblsOverMax"
            @show_data_labels_over_max = !Utils.false_text?(attributes["val"])
          when "dTable"
            @inside_d_table = true
            @data_table = {}
          when "showHorzBorder"
            @data_table[:show_horizontal_border] = !Utils.false_text?(attributes["val"]) if @inside_d_table && @data_table
          when "showVertBorder"
            @data_table[:show_vertical_border] = !Utils.false_text?(attributes["val"]) if @inside_d_table && @data_table
          when "showOutline"
            @data_table[:show_outline] = !Utils.false_text?(attributes["val"]) if @inside_d_table && @data_table
          when "showKeys"
            @data_table[:show_keys] = !Utils.false_text?(attributes["val"]) if @inside_d_table && @data_table
          when "printSettings"
            unless @inside_chart
              @inside_print_settings = true
              @print_settings = {}
            end
          when "headerFooter"
            if @inside_print_settings
              @inside_ps_header_footer = true
              @print_settings[:header_footer] = {}
            end
          when "oddHeader"
            @inside_ps_odd_header = true if @inside_ps_header_footer
            @text_buffer = +""
          when "oddFooter"
            @inside_ps_odd_footer = true if @inside_ps_header_footer
            @text_buffer = +""
          when "evenHeader"
            @inside_ps_even_header = true if @inside_ps_header_footer
            @text_buffer = +""
          when "evenFooter"
            @inside_ps_even_footer = true if @inside_ps_header_footer
            @text_buffer = +""
          when "firstHeader"
            @inside_ps_first_header = true if @inside_ps_header_footer
            @text_buffer = +""
          when "firstFooter"
            @inside_ps_first_footer = true if @inside_ps_header_footer
            @text_buffer = +""
          when "pageMargins"
            if @inside_print_settings
              pm = PAGE_MARGIN_KEYS.filter_map { |name, key| [key, attributes[name].to_f] if attributes[name] }.to_h
              @print_settings[:page_margins] = pm unless pm.empty?
            end
          when "pageSetup"
            if @inside_print_settings
              psu = {}
              psu[:paper_size] = attributes["paperSize"].to_i if attributes["paperSize"]
              psu[:first_page_number] = attributes["firstPageNumber"].to_i if attributes["firstPageNumber"]
              psu[:orientation] = attributes["orientation"] if attributes["orientation"]
              psu[:horizontal_dpi] = attributes["horizontalDpi"].to_i if attributes["horizontalDpi"]
              psu[:vertical_dpi] = attributes["verticalDpi"].to_i if attributes["verticalDpi"]
              psu[:copies] = attributes["copies"].to_i if attributes["copies"]
              @print_settings[:page_setup] = psu unless psu.empty?
            end
          end
        end

        def characters(text)
          @text_buffer << text if @inside_t || @inside_f || @inside_ser_name || @inside_separator || @inside_trendline_name || @inside_cache_v ||
                                  @inside_ps_odd_header || @inside_ps_odd_footer ||
                                  @inside_ps_even_header || @inside_ps_even_footer ||
                                  @inside_ps_first_header || @inside_ps_first_footer
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          if @skipped_axis
            @skipped_axis = nil if name == @skipped_axis
            return
          end

          case name
          when "t"
            if @inside_dlbl_tx && @current_dlbl
              @current_dlbl[:text] = (@current_dlbl[:text] || +"") << @text_buffer
            elsif @inside_trendline_lbl_tx && @current_trendline
              (@current_trendline[:label] ||= {})[:text] = (@current_trendline.dig(:label, :text) || +"") << @text_buffer
            else
              add_title_text(@text_buffer)
            end
            @inside_t = false
          when "f"
            if @inside_err_bars && @current_err_bars
              if @inside_err_bars_plus
                @current_err_bars[:plus] = @text_buffer.dup
              elsif @inside_err_bars_minus
                @current_err_bars[:minus] = @text_buffer.dup
              end
            elsif @inside_ser
              if @inside_cat
                @current_ser[:categories] = @text_buffer.dup
              elsif @inside_val
                @current_ser[:values] = @text_buffer.dup
              elsif @inside_bubble_size
                @current_ser[:bubble_sizes] = @text_buffer.dup
              elsif @inside_ser_tx
                @current_ser[:name] = @text_buffer.dup
              end
            end
            @inside_f = false
          when "v"
            if @inside_cache_v
              # A title or a data label that is linked to cells has their text here.
              if @inside_dlbl_tx then @current_dlbl[:text] = [@current_dlbl[:text], @text_buffer.dup].compact.join(" ") if @current_dlbl
              elsif in_title? then add_title_text(title_text ? " #{@text_buffer}" : @text_buffer)
              else keep_cached_value(@current_cache_idx, @text_buffer.dup)
              end
              @inside_cache_v = false
            elsif @inside_ser_name
              @current_ser[:name] = @text_buffer.dup
              @inside_ser_name = false
            end
          when "pt"
            @inside_cache_pt = false
          when "numCache"
            if @inside_num_cache && @inside_ser && @current_ser
              if @inside_cat
                @current_ser[:categories_cache] = @cache_values.dup
              elsif @inside_val
                @current_ser[:values_cache] = @cache_values.dup
              elsif @inside_bubble_size
                @current_ser[:bubble_sizes_cache] = @cache_values.dup
              end
            end
            @inside_num_cache = false
            @cache_values = []
          when "strCache"
            if @inside_str_cache && @inside_ser && @current_ser
              if @inside_cat
                @current_ser[:categories_cache] = @cache_values.dup
              else
                @current_ser[:name_cache] = @cache_values.dup
              end
            end
            @inside_str_cache = false
            @cache_values = []
          when "cat", "xVal"
            @inside_cat = false
          when "val", "yVal"
            @inside_val = false
          when "bubbleSize"
            @inside_bubble_size = false
          when "dPt"
            if @inside_dpt && @current_dpt && @current_ser
              @current_ser[:data_points] ||= []
              @current_ser[:data_points] << @current_dpt
            end
            @current_dpt = nil
            @inside_dpt = false
            @inside_dpt_marker = false
            @inside_dpt_marker_sp_pr = false
            @inside_dpt_marker_solid_fill = false
            @inside_dpt_marker_ln = false
            @inside_dpt_sp_pr = false
            @inside_dpt_solid_fill = false
            @inside_dpt_ln = false
          when "trendline"
            (@current_ser[:trendlines] ||= []) << @current_trendline if @inside_trendline && @current_trendline && @current_ser
            @current_trendline = nil
            @inside_trendline = false
            @inside_trendline_name = false
            @inside_trendline_sp_pr = false
            @inside_trendline_ln = false
            @inside_trendline_solid_fill = false
            @inside_trendline_lbl = false
            @inside_trendline_lbl_tx = false
            @inside_trendline_lbl_sp_pr = false
            @inside_trendline_lbl_ln = false
            @inside_trendline_lbl_solid_fill = false
            @trendline_lbl_font = nil
          when "trendlineLbl"
            (@current_trendline[:label] ||= {})[:font] = @trendline_lbl_font if @trendline_lbl_font && @current_trendline
            @inside_trendline_lbl = false
            @inside_trendline_lbl_tx = false
            @inside_trendline_lbl_sp_pr = false
            @inside_trendline_lbl_ln = false
            @inside_trendline_lbl_solid_fill = false
            @trendline_lbl_font = nil
          when "errBars"
            (@current_ser[:error_bars] ||= []) << @current_err_bars if @inside_err_bars && @current_err_bars && @current_ser
            @current_err_bars = nil
            @inside_err_bars = false
            @inside_err_bars_sp_pr = false
            @inside_err_bars_ln = false
            @inside_err_bars_solid_fill = false
            @inside_err_bars_plus = false
            @inside_err_bars_minus = false
          when "plus"
            @inside_err_bars_plus = false if @inside_err_bars
          when "minus"
            @inside_err_bars_minus = false if @inside_err_bars
          when "name"
            @current_trendline[:name] = @text_buffer.dup if @inside_trendline_name && @current_trendline
            @inside_trendline_name = false
          when "ser"
            if @current_ser
              @current_ser[:type] = @current_chart_type if @current_chart_type
              @current_chart_series << @current_ser if @current_chart_series
              @series << @current_ser
            end
            @current_ser = nil
            @inside_ser = false
            @inside_ser_sp_pr = false
            @inside_ser_solid_fill = false
            @inside_ser_ln = false
            @inside_ser_marker = false
            @inside_marker_sp_pr = false
            @inside_marker_ln = false
            @inside_marker_solid_fill = false
          when "spPr"
            if @inside_pivot_fmt_sp_pr
              @inside_pivot_fmt_sp_pr = false
              @inside_pivot_fmt_ln = false
              @inside_pivot_fmt_solid_fill = false
            elsif @inside_band_fmt_sp_pr
              @inside_band_fmt_sp_pr = false
              @inside_band_fmt_ln = false
              @inside_band_fmt_solid_fill = false
            elsif @inside_dpt_marker_sp_pr
              @inside_dpt_marker_sp_pr = false
              @inside_dpt_marker_ln = false
              @inside_dpt_marker_solid_fill = false
            elsif @inside_dpt
              @inside_dpt_sp_pr = false
              @inside_dpt_solid_fill = false
            elsif @inside_marker_sp_pr
              @inside_marker_sp_pr = false
              @inside_marker_ln = false
              @inside_marker_solid_fill = false
            elsif @inside_leader_lines_sp_pr
              @inside_leader_lines_sp_pr = false
              @inside_leader_lines_ln = false
              @inside_leader_lines_solid_fill = false
            elsif @inside_dlbl_sp_pr
              @inside_dlbl_sp_pr = false
              @inside_dlbl_ln = false
              @inside_dlbl_solid_fill = false
            elsif @inside_dlbls_sp_pr
              @inside_dlbls_sp_pr = false
              @inside_dlbls_ln = false
              @inside_dlbls_solid_fill = false
            elsif @inside_trendline_lbl_sp_pr
              @inside_trendline_lbl_sp_pr = false
              @inside_trendline_lbl_ln = false
              @inside_trendline_lbl_solid_fill = false
            elsif @inside_trendline_sp_pr
              @inside_trendline_sp_pr = false
              @inside_trendline_ln = false
              @inside_trendline_solid_fill = false
            elsif @inside_err_bars_sp_pr
              @inside_err_bars_sp_pr = false
              @inside_err_bars_ln = false
              @inside_err_bars_solid_fill = false
            elsif @inside_drop_lines_sp_pr
              @inside_drop_lines_sp_pr = false
              @inside_drop_lines_ln = false
              @inside_drop_lines_solid_fill = false
            elsif @inside_hi_low_lines_sp_pr
              @inside_hi_low_lines_sp_pr = false
              @inside_hi_low_lines_ln = false
              @inside_hi_low_lines_solid_fill = false
            elsif @inside_ser_lines_sp_pr
              @inside_ser_lines_sp_pr = false
              @inside_ser_lines_ln = false
              @inside_ser_lines_solid_fill = false
            elsif @inside_up_down_bar_sp_pr
              @inside_up_down_bar_sp_pr = false
              @inside_up_down_bar_ln = false
              @inside_up_down_bar_solid_fill = false
            elsif @inside_ax_title_sp_pr
              @inside_ax_title_sp_pr = false
              @inside_ax_title_ln = false
              @inside_ax_title_solid_fill = false
            elsif @inside_ser
              @inside_ser_sp_pr = false
              @inside_ser_ln = false
            elsif @inside_gridlines
              @inside_gridlines_sp_pr = false
              @inside_gridlines_ln = false
              @inside_gridlines_solid_fill = false
            elsif @inside_disp_units_lbl_sp_pr
              @inside_disp_units_lbl_sp_pr = false
              @inside_disp_units_lbl_ln = false
              @inside_disp_units_lbl_solid_fill = false
            elsif @inside_cat_ax || @inside_val_ax
              @inside_ax_sp_pr = false
              @inside_ax_ln = false
              @inside_ax_solid_fill = false
            elsif @inside_wall
              @inside_wall_sp_pr = false
              @inside_wall_ln = false
              @inside_wall_solid_fill = false
            elsif @inside_legend
              @inside_legend_sp_pr = false
              @inside_legend_ln = false
              @inside_legend_solid_fill = false
            elsif @inside_d_table
              @inside_d_table_sp_pr = false
              @inside_d_table_ln = false
              @inside_d_table_solid_fill = false
            elsif @inside_title && @title_depth == 1
              @inside_title_sp_pr = false
              @inside_title_ln = false
              @inside_title_solid_fill = false
            elsif @inside_plot_area
              @inside_plot_area_sp_pr = false
              @inside_plot_area_solid_fill = false
              @inside_plot_area_ln = false
            elsif @inside_chart_space_sp_pr
              @inside_chart_space_sp_pr = false
              @inside_chart_space_ln = false
              @inside_chart_space_solid_fill = false
            end
          when "ln"
            @inside_pivot_fmt_ln = false if @inside_pivot_fmt_sp_pr
            @inside_band_fmt_ln = false if @inside_band_fmt_sp_pr
            @inside_dpt_marker_ln = false if @inside_dpt_marker_sp_pr
            @inside_dpt_ln = false if @inside_dpt
            @inside_marker_ln = false if @inside_marker_sp_pr
            @inside_leader_lines_ln = false if @inside_leader_lines_sp_pr
            @inside_dlbl_ln = false if @inside_dlbl_sp_pr
            @inside_dlbls_ln = false if @inside_dlbls_sp_pr
            @inside_trendline_lbl_ln = false if @inside_trendline_lbl_sp_pr
            @inside_trendline_ln = false if @inside_trendline_sp_pr
            @inside_err_bars_ln = false if @inside_err_bars_sp_pr
            @inside_ser_ln = false if @inside_ser
            @inside_drop_lines_ln = false if @inside_drop_lines_sp_pr
            @inside_hi_low_lines_ln = false if @inside_hi_low_lines_sp_pr
            @inside_ser_lines_ln = false if @inside_ser_lines_sp_pr
            @inside_up_down_bar_ln = false if @inside_up_down_bar_sp_pr
            @inside_ax_title_ln = false if @inside_ax_title_sp_pr
            @inside_disp_units_lbl_ln = false if @inside_disp_units_lbl_sp_pr
            @inside_gridlines_ln = false if @inside_gridlines_sp_pr
            @inside_ax_ln = false if @inside_ax_sp_pr
            @inside_wall_ln = false if @inside_wall_sp_pr
            @inside_legend_ln = false if @inside_legend_sp_pr
            @inside_d_table_ln = false if @inside_d_table_sp_pr
            @inside_title_ln = false if @inside_title_sp_pr
            @inside_plot_area_ln = false if @inside_plot_area_sp_pr
            @inside_chart_space_ln = false if @inside_chart_space_sp_pr
          when "marker"
            if @inside_pivot_fmt
              @inside_pivot_fmt_marker = false
            elsif @inside_dpt
              @inside_dpt_marker = false
            elsif @inside_ser
              @inside_ser_marker = false
            end
          when "schemeClr" then @scheme_color = nil
          when "rPr", "defRPr"
            @inside_title_rpr = false
            @inside_ax_title_rpr = false
          when "solidFill"
            if @inside_pivot_fmt_sp_pr
              @inside_pivot_fmt_solid_fill = false
            elsif @inside_band_fmt_sp_pr
              @inside_band_fmt_solid_fill = false
            elsif @inside_dpt_marker_sp_pr
              @inside_dpt_marker_solid_fill = false
            elsif @inside_dpt
              @inside_dpt_solid_fill = false
            elsif @inside_marker_sp_pr
              @inside_marker_solid_fill = false
            elsif @inside_dlbl_sp_pr
              @inside_dlbl_solid_fill = false
            elsif @inside_trendline_lbl_sp_pr
              @inside_trendline_lbl_solid_fill = false
            elsif @inside_trendline_sp_pr
              @inside_trendline_solid_fill = false
            elsif @inside_err_bars_sp_pr
              @inside_err_bars_solid_fill = false
            elsif @inside_ser
              @inside_ser_solid_fill = false
            elsif @inside_drop_lines_sp_pr
              @inside_drop_lines_solid_fill = false
            elsif @inside_hi_low_lines_sp_pr
              @inside_hi_low_lines_solid_fill = false
            elsif @inside_ser_lines_sp_pr
              @inside_ser_lines_solid_fill = false
            elsif @inside_up_down_bar_sp_pr
              @inside_up_down_bar_solid_fill = false
            elsif @inside_ax_title_sp_pr
              @inside_ax_title_solid_fill = false
            elsif @inside_gridlines_sp_pr
              @inside_gridlines_solid_fill = false
            elsif @inside_disp_units_lbl_sp_pr
              @inside_disp_units_lbl_solid_fill = false
            elsif @inside_ax_sp_pr
              @inside_ax_solid_fill = false
            elsif @inside_wall_sp_pr
              @inside_wall_solid_fill = false
            elsif @inside_plot_area_sp_pr
              @inside_plot_area_solid_fill = false
            elsif @inside_chart_space_sp_pr
              @inside_chart_space_solid_fill = false
            end
          when "majorGridlines", "minorGridlines"
            @inside_gridlines = false
            @inside_gridlines_sp_pr = false
            @inside_gridlines_ln = false
            @inside_gridlines_solid_fill = false
            @gridlines_target = nil
          when "chart"
            @inside_chart = false
          when "manualLayout"
            assign_manual_layout(@manual_layout) if @manual_layout && !@manual_layout.empty?
            @manual_layout = nil
          when "plotArea"
            @inside_plot_area = false
            assign_secondary_axis
            @series.each { |series| series.delete(:type) } unless chart_type == "comboChart"
            assign_group_data_labels
          when "title"
            @title_depth -= 1
            @inside_title = false if @title_depth.zero?
            @inside_ax_title = false
            @inside_ax_title_rpr = false
            @inside_ax_title_sp_pr = false
            @inside_ax_title_ln = false
            @inside_ax_title_solid_fill = false
            @inside_title_rpr = false
          when "legendEntry"
            if @inside_legend_entry && @current_legend_entry
              @legend[:entries] ||= []
              @legend[:entries] << @current_legend_entry
            end
            @current_legend_entry = nil
            @inside_legend_entry = false
            @inside_axis_tx_pr = false
            @inside_axis_def_rpr = false
          when "legend"
            @inside_legend = false
            @inside_axis_tx_pr = false
            @inside_axis_def_rpr = false
          when "dLbls"
            @dlbl_target[:font] = @dlbls_font if @dlbls_font
            @inside_dlbls = false
            @dlbl_target = nil
            @inside_dlbls_sp_pr = false
            @inside_dlbls_ln = false
            @inside_dlbls_solid_fill = false
            @inside_leader_lines = false
            @inside_leader_lines_sp_pr = false
            @inside_leader_lines_ln = false
            @inside_leader_lines_solid_fill = false
            @dlbls_font = nil
            @inside_axis_tx_pr = false
            @inside_axis_def_rpr = false
          when "dLbl"
            (@dlbl_target[:labels] ||= []) << @current_dlbl if @inside_dlbl && @current_dlbl && @dlbl_target
            @current_dlbl = nil
            @inside_dlbl = false
            @inside_dlbl_tx = false
            @inside_dlbl_sp_pr = false
            @inside_dlbl_solid_fill = false
            @inside_dlbl_ln = false
          when "tx"
            @inside_dlbl_tx = false if @inside_dlbl
            @inside_ser_tx = false
          when "separator"
            if @inside_separator
              if @inside_dlbl && @current_dlbl
                @current_dlbl[:separator] = @text_buffer.dup
              elsif @dlbl_target
                @dlbl_target[:separator] = @text_buffer.dup
              end
              @inside_separator = false
            end
          when "catAx", "dateAx"
            @inside_cat_ax = false
            @inside_axis_tx_pr = false
            @inside_axis_def_rpr = false
          when "valAx"
            @inside_cat_ax = false
            @inside_val_ax = false
            @is_secondary_val_ax = false
            @inside_axis_tx_pr = false
            @inside_axis_def_rpr = false
            @inside_disp_units = false
            @inside_disp_units_lbl = false
            @inside_disp_units_lbl_sp_pr = false
            @inside_disp_units_lbl_ln = false
            @inside_disp_units_lbl_solid_fill = false
            @disp_units_lbl_font = nil
          when "serAx"
            @inside_ser_ax = false
          when "dispUnits"
            @inside_disp_units = false
            @inside_disp_units_lbl = false
            @inside_disp_units_lbl_sp_pr = false
            @inside_disp_units_lbl_ln = false
            @inside_disp_units_lbl_solid_fill = false
            @disp_units_lbl_font = nil
          when "dispUnitsLbl"
            axis_disp_units_label[:font] = @disp_units_lbl_font if @disp_units_lbl_font
            @inside_disp_units_lbl = false
            @inside_disp_units_lbl_sp_pr = false
            @inside_disp_units_lbl_ln = false
            @inside_disp_units_lbl_solid_fill = false
            @disp_units_lbl_font = nil
          when "txPr"
            @inside_axis_def_rpr = false if @inside_axis_tx_pr
            if @inside_chart_space_tx_pr
              @inside_axis_tx_pr = false
              @inside_chart_space_tx_pr = false
            end
          when "scaling"
            @inside_scaling = false
          when "view3D"
            @inside_view_3d = false
          when "floor", "sideWall", "backWall"
            @inside_wall = false
            @current_wall = nil
            @inside_wall_sp_pr = false
            @inside_wall_ln = false
            @inside_wall_solid_fill = false
          when "dTable"
            @data_table[:font] = @d_table_font if @d_table_font && @data_table
            @inside_d_table = false
            @inside_d_table_sp_pr = false
            @inside_d_table_ln = false
            @inside_d_table_solid_fill = false
            @inside_axis_tx_pr = false
            @inside_axis_def_rpr = false
          when "protection"
            @inside_protection = false
          when "printSettings"
            @inside_print_settings = false
          when "headerFooter"
            @inside_ps_header_footer = false if @inside_print_settings
          when "oddHeader"
            if @inside_ps_odd_header
              @print_settings[:header_footer][:odd_header] = @text_buffer.dup unless @text_buffer.empty?
              @inside_ps_odd_header = false
            end
          when "oddFooter"
            if @inside_ps_odd_footer
              @print_settings[:header_footer][:odd_footer] = @text_buffer.dup unless @text_buffer.empty?
              @inside_ps_odd_footer = false
            end
          when "evenHeader"
            if @inside_ps_even_header
              @print_settings[:header_footer][:even_header] = @text_buffer.dup unless @text_buffer.empty?
              @inside_ps_even_header = false
            end
          when "evenFooter"
            if @inside_ps_even_footer
              @print_settings[:header_footer][:even_footer] = @text_buffer.dup unless @text_buffer.empty?
              @inside_ps_even_footer = false
            end
          when "firstHeader"
            if @inside_ps_first_header
              @print_settings[:header_footer][:first_header] = @text_buffer.dup unless @text_buffer.empty?
              @inside_ps_first_header = false
            end
          when "firstFooter"
            if @inside_ps_first_footer
              @print_settings[:header_footer][:first_footer] = @text_buffer.dup unless @text_buffer.empty?
              @inside_ps_first_footer = false
            end
          when "upDownBars"
            @up_down_bars = true if @up_down_bars && @up_down_bars.empty?
            @inside_up_down_bars = false
            @inside_up_bars = false
            @inside_down_bars = false
            @inside_up_down_bar_sp_pr = false
            @inside_up_down_bar_ln = false
            @inside_up_down_bar_solid_fill = false
          when "upBars"
            @inside_up_bars = false
            @inside_up_down_bar_sp_pr = false
            @inside_up_down_bar_ln = false
            @inside_up_down_bar_solid_fill = false
          when "downBars"
            @inside_down_bars = false
            @inside_up_down_bar_sp_pr = false
            @inside_up_down_bar_ln = false
            @inside_up_down_bar_solid_fill = false
          when "dropLines"
            @inside_drop_lines = false
            @inside_drop_lines_sp_pr = false
            @inside_drop_lines_ln = false
            @inside_drop_lines_solid_fill = false
          when "hiLowLines"
            @inside_hi_low_lines = false
            @inside_hi_low_lines_sp_pr = false
            @inside_hi_low_lines_ln = false
            @inside_hi_low_lines_solid_fill = false
          when "serLines"
            @inside_ser_lines = false
            @inside_ser_lines_sp_pr = false
            @inside_ser_lines_ln = false
            @inside_ser_lines_solid_fill = false
          when "custSplit"
            @inside_cust_split = false
          when "bandFmt"
            if @inside_band_fmt && @current_band_fmt
              @band_formats << @current_band_fmt
              @current_band_fmt = nil
              @inside_band_fmt = false
              @inside_band_fmt_sp_pr = false
              @inside_band_fmt_ln = false
              @inside_band_fmt_solid_fill = false
            end
          when "bandFmts"
            @inside_band_fmts = false
          when "pivotFmt"
            if @inside_pivot_fmt && @current_pivot_fmt
              @pivot_formats << @current_pivot_fmt
              @current_pivot_fmt = nil
              @inside_pivot_fmt = false
              @inside_pivot_fmt_sp_pr = false
              @inside_pivot_fmt_ln = false
              @inside_pivot_fmt_solid_fill = false
              @inside_pivot_fmt_marker = false
            end
          when "pivotFmts"
            @inside_pivot_fmts = false
          when "leaderLines"
            @inside_leader_lines = false
            @inside_leader_lines_sp_pr = false
            @inside_leader_lines_ln = false
            @inside_leader_lines_solid_fill = false
          end

          return unless CHART_TYPES.include?(name)

          assign_group_grouping(name)
          @chart_groups << { series: @current_chart_series, axis_ids: @chart_axis_ids, data_labels: @group_data_labels }
          @horizontal_value_axis_ids << @chart_axis_ids.first if XY_CHARTS.include?(name)
          @current_chart_type = nil
          @current_chart_series = nil
        end

        private

        # Keeps a value of a cached range at its number in the range. A number that would leave more empty
        # places than the values of the file and MAX_CACHE_GAPS together is ignored, since each place
        # takes memory, and one value is enough to ask for any number of them.
        #: (Integer index, String text) -> void
        def keep_cached_value(index, text)
          return if index.negative?

          gap = [index - @cache_values.size, 0].max
          return if @cache_gaps + gap > @cache_points + MAX_CACHE_GAPS

          @cache_gaps += gap
          @cache_points += 1
          @cache_values[index] = text
        end

        # Starts to read an axis along the bottom of the plot area. A chart has one here; the
        # second one of a file, which Excel writes along with the secondary value axis, is skipped.
        def start_horizontal_axis(name)
          if @horizontal_axis_read
            @skipped_axis = name
          else
            @horizontal_axis_read = true
            @inside_cat_ax = true
          end
        end

        # Tells which axis the value axis with the given id is: the horizontal one of a scatter or
        # bubble chart, the value axis (the first one), or the secondary value axis.
        def start_value_axis(id)
          if @horizontal_value_axis_ids.include?(id)
            @inside_val_ax = false
            start_horizontal_axis("valAx")
          else
            @value_axis_ids << id
            @is_secondary_val_ax = @value_axis_ids.size > 1
          end
        end

        # Marks the series of the groups that are drawn on the secondary value axis.
        def assign_secondary_axis
          secondary = @value_axis_ids.drop(1)
          @chart_groups.each do |group|
            next unless group.fetch(:axis_ids).intersect?(secondary)

            group.fetch(:series).each { |series| series[:secondary_axis] = true }
          end
        end

        # Gives the chart the data labels that hold for all its series, and leaves the others to the
        # series that has them. A group has labels for its series without own ones, and a series can
        # say that it has none where its group has some.
        def assign_group_data_labels
          held = @chart_groups.flat_map { |group| group.fetch(:series).map { |series| [series, series[:data_labels] || group.fetch(:data_labels)] } }
          labels = held.map(&:last)
          own = @chart_groups.first&.fetch(:data_labels) if @chart_groups.size < 2
          own = labels.first if (own.nil? || own.empty?) && labels.uniq.size == 1
          @data_labels = own || {} if labels.none? { |item| item.key?(:delete) }
          held.each do |series, item|
            if item.key?(:delete)
              series.delete(:data_labels)
            elsif @data_labels.empty? && !item.empty?
              series[:data_labels] ||= item.dup
            end
          end
        end

        # Returns the variable that holds a setting of the axis being read.
        def axis_variable(name)
          return :"@cat_axis_#{name}" if @inside_cat_ax

          @is_secondary_val_ax ? :"@sec_val_axis_#{name}" : :"@val_axis_#{name}"
        end

        def assign_axis(name, value)
          instance_variable_set(axis_variable(name), value)
        end

        # Whether the title of the chart or of an axis is being read.
        def in_title?
          @inside_ax_title || (@inside_title && @title_depth == 1)
        end

        # Returns the text that was read so far of the title being read, or nil.
        def title_text
          return @title unless @inside_ax_title

          @inside_cat_ax ? @cat_axis_title : instance_variable_get(axis_variable(:title))
        end

        # Adds text to the title being read. Excel cuts a title into runs where its format changes.
        def add_title_text(text)
          return unless in_title?

          text = "#{title_text}#{text}"
          if !@inside_ax_title then @title = text
          elsif @inside_cat_ax then @cat_axis_title = text
          else assign_axis(:title, text)
          end
        end

        # Reads the font of the title being read, which is that of its first text: from the paragraph
        # (a:defRPr), where Excel writes it, and from the run (a:rPr), which comes after it.
        def read_title_font(attributes)
          return if !in_title? || title_text

          font = if !@inside_ax_title then @title_font ||= {}
                 elsif @inside_cat_ax then @cat_axis_title_font ||= {}
                 else axis_part(:title_font)
                 end
          { "b" => :bold, "i" => :italic }.each do |attribute, key|
            font[key] = true if Utils.true_text?(attributes[attribute])
            font.delete(key) if Utils.false_text?(attributes[attribute])
          end
          font[:size] = attributes["sz"].to_i / 100.0 if attributes["sz"]
          @inside_ax_title ? @inside_ax_title_rpr = true : @inside_title_rpr = true
        end

        # Returns the Hash that holds a part of the axis being read, such as its font.
        def axis_part(name)
          instance_variable_get(axis_variable(name)) || assign_axis(name, {})
        end

        # Returns the Hash of the display-unit label of the axis being read.
        def axis_disp_units_label
          units = instance_variable_get(axis_variable(:disp_units))
          units = assign_axis(:disp_units, units.is_a?(String) ? { built_in_unit: units } : {}) unless units.is_a?(Hash)
          units[:label] ||= {}
        end

        # The grouping of the chart is that of its first group. The series of a group with another
        # one hold their own, such as the lines over the stacked columns of a combination chart.
        def assign_group_grouping(type)
          default = GROUPING_DEFAULTS[type]
          grouping = @group_grouping || default
          return if grouping == (@grouping || default)

          @current_chart_series&.each { |series| series[:grouping] = grouping }
        end

        # Sets +:line_dash+ or +:no_line+ of the line being read in the part that has the line. Returns
        # +name+, or nil when no line is being read, which tells a missing line from a missing fill.
        def assign_line_setting(name, value)
          value = Elements::Enums.from_xml(:line_dash, value) if name == :line_dash
          if @inside_pivot_fmt_ln && @current_pivot_fmt
            @current_pivot_fmt[name] = value
          elsif @inside_band_fmt_ln && @current_band_fmt
            @current_band_fmt[name] = value
          elsif @inside_gridlines_ln && @gridlines_target
            gl = instance_variable_get(:"@#{@gridlines_target}")
            gl = {} if gl == true
            gl[name] = value
            instance_variable_set(:"@#{@gridlines_target}", gl)
          elsif @inside_trendline_lbl_ln && @current_trendline
            (@current_trendline[:label] ||= {})[name] = value
          elsif @inside_trendline_ln && @current_trendline
            @current_trendline[name] = value
          elsif @inside_err_bars_ln && @current_err_bars
            @current_err_bars[name] = value
          elsif @inside_ser && @inside_ser_ln && @current_ser
            @current_ser[name] = value
          elsif @inside_marker_sp_pr && @inside_marker_ln && @current_ser
            @current_ser[:"marker_#{name}"] = value
          elsif @inside_dpt_marker_sp_pr && @inside_dpt_marker_ln && @current_dpt
            @current_dpt[:"marker_#{name}"] = value
          elsif @inside_drop_lines_ln
            @drop_lines = {} if @drop_lines == true
            @drop_lines[name] = value
          elsif @inside_hi_low_lines_ln
            @high_low_lines = {} if @high_low_lines == true
            @high_low_lines[name] = value
          elsif @inside_ser_lines_ln
            @series_lines = {} if @series_lines == true
            @series_lines[name] = value
          elsif @inside_leader_lines_ln && @inside_dlbls
            (@dlbl_target[:leader_lines] ||= {})[name] = value
          elsif @inside_legend_sp_pr && @inside_legend_ln
            @legend[name] = value
          elsif @inside_d_table_sp_pr && @inside_d_table_ln
            @data_table[name] = value
          elsif @inside_dlbl_sp_pr && @inside_dlbl_ln && @current_dlbl
            @current_dlbl[name] = value
          elsif @inside_dlbls_sp_pr && @inside_dlbls_ln
            @dlbl_target[name] = value
          elsif @inside_dpt && @inside_dpt_ln && @current_dpt
            @current_dpt[name] = value
          elsif @inside_up_down_bar_sp_pr && @inside_up_down_bar_ln
            bar_key = @inside_up_bars ? :up_bars : :down_bars
            @up_down_bars[bar_key] ||= {}
            @up_down_bars[bar_key][name] = value
          elsif @inside_wall_sp_pr && @inside_wall_ln && @current_wall
            @current_wall[name] = value
          elsif @inside_plot_area_sp_pr && @inside_plot_area_ln
            instance_variable_set(:"@plot_area_#{name}", value)
          elsif @inside_ax_title_sp_pr && @inside_ax_title_ln
            if @inside_cat_ax
              instance_variable_set(:"@cat_axis_title_#{name}", value)
            elsif @inside_val_ax
              assign_axis(:"title_#{name}", value)
            end
          elsif @inside_disp_units_lbl_ln
            axis_disp_units_label[name] = value
          elsif @inside_ax_sp_pr && @inside_ax_ln
            if @inside_cat_ax
              instance_variable_set(:"@cat_axis_#{name}", value)
            elsif @inside_val_ax
              assign_axis(name, value)
            end
          elsif @inside_title_sp_pr && @inside_title_ln
            instance_variable_set(:"@title_#{name}", value)
          elsif @inside_chart_space_sp_pr && @inside_chart_space_ln
            instance_variable_set(:"@chart_#{name}", value)
          else
            return
          end
          name
        end

        # Gives a layout to the innermost part it is in. The parts of a chart nest: the label of a
        # trendline, a data label, and the title of an axis are all in the plot area.
        def assign_manual_layout(layout)
          if @inside_trendline_lbl
            (@current_trendline[:label] ||= {})[:layout] = layout if @current_trendline
          elsif @inside_dlbl
            place = layout.slice(:x_mode, :y_mode, :x, :y)
            (@current_dlbl[:layout] ||= {}).merge!(place) if @current_dlbl && !place.empty?
          elsif @inside_ax_title
            if @inside_cat_ax
              @cat_axis_title_layout = layout
            else
              assign_axis(:title_layout, layout)
            end
          elsif @inside_title
            @title_layout = layout
          elsif @inside_legend
            @legend[:layout] = layout
          elsif @inside_plot_area && !@inside_disp_units_lbl
            @plot_area_layout = layout
          end
        end

        def assign_chart_color(color_value)
          if @inside_axis_def_rpr
            if @inside_disp_units_lbl
              (@disp_units_lbl_font ||= {})[:color] = color_value
            elsif @inside_cat_ax
              (@cat_axis_font ||= {})[:color] = color_value
            elsif @inside_val_ax
              axis_part(:font)[:color] = color_value
            elsif @inside_legend_entry && @current_legend_entry
              (@current_legend_entry[:font] ||= {})[:color] = color_value
            elsif @inside_legend
              (@legend_font ||= {})[:color] = color_value
            elsif @inside_d_table
              (@d_table_font ||= {})[:color] = color_value
            elsif @inside_dlbl && @current_dlbl
              (@current_dlbl[:font] ||= {})[:color] = color_value
            elsif @inside_dlbls
              (@dlbls_font ||= {})[:color] = color_value
            elsif @inside_trendline_lbl && @current_trendline
              (@trendline_lbl_font ||= {})[:color] = color_value
            elsif @inside_chart_space_tx_pr
              (@chart_font ||= {})[:color] = color_value
            end
          elsif @inside_title_rpr && @title_font
            @title_font[:color] = color_value
          elsif @inside_ax_title_rpr
            if @inside_cat_ax
              (@cat_axis_title_font ||= {})[:color] = color_value
            elsif @inside_val_ax
              axis_part(:title_font)[:color] = color_value
            end
          elsif @inside_ax_title_sp_pr && @inside_ax_title_ln && @inside_ax_title_solid_fill
            if @inside_cat_ax
              @cat_axis_title_line_color = color_value
            elsif @inside_val_ax
              assign_axis(:title_line_color, color_value)
            end
          elsif @inside_ax_title_sp_pr && @inside_ax_title_solid_fill
            if @inside_cat_ax
              @cat_axis_title_fill = color_value
            elsif @inside_val_ax
              assign_axis(:title_fill, color_value)
            end
          elsif @inside_pivot_fmt_sp_pr && @inside_pivot_fmt_ln && @inside_pivot_fmt_solid_fill && @current_pivot_fmt
            @current_pivot_fmt[:line_color] = color_value
          elsif @inside_pivot_fmt_sp_pr && @inside_pivot_fmt_solid_fill && @current_pivot_fmt
            @current_pivot_fmt[:fill_color] = color_value
          elsif @inside_band_fmt_sp_pr && @inside_band_fmt_ln && @inside_band_fmt_solid_fill && @current_band_fmt
            @current_band_fmt[:line_color] = color_value
          elsif @inside_band_fmt_sp_pr && @inside_band_fmt_solid_fill && @current_band_fmt
            @current_band_fmt[:fill_color] = color_value
          elsif @inside_dpt_marker_sp_pr && @inside_dpt_marker_ln && @inside_dpt_marker_solid_fill && @current_dpt
            @current_dpt[:marker_line_color] = color_value
          elsif @inside_dpt_marker_sp_pr && @inside_dpt_marker_solid_fill && @current_dpt
            @current_dpt[:marker_fill] = color_value
          elsif @inside_dpt && @inside_dpt_sp_pr && @inside_dpt_ln && @current_dpt
            @current_dpt[:line_color] = color_value
          elsif @inside_dpt && @inside_dpt_sp_pr && @inside_dpt_solid_fill && @current_dpt
            @current_dpt[:fill_color] = color_value
          elsif @inside_marker_sp_pr && @inside_marker_ln && @inside_marker_solid_fill && @current_ser
            @current_ser[:marker_line_color] = color_value
          elsif @inside_marker_sp_pr && @inside_marker_solid_fill && @current_ser
            @current_ser[:marker_fill] = color_value
          elsif @inside_leader_lines_sp_pr && @inside_leader_lines_ln && @inside_leader_lines_solid_fill
            (@dlbl_target[:leader_lines] ||= {})[:line_color] = color_value
          elsif @inside_dlbl_sp_pr && @inside_dlbl_ln && @inside_dlbl_solid_fill && @current_dlbl
            @current_dlbl[:line_color] = color_value
          elsif @inside_dlbl_sp_pr && @inside_dlbl_solid_fill && @current_dlbl
            @current_dlbl[:fill_color] = color_value
          elsif @inside_dlbls_sp_pr && @inside_dlbls_ln && @inside_dlbls_solid_fill
            @dlbl_target[:line_color] = color_value
          elsif @inside_dlbls_sp_pr && @inside_dlbls_solid_fill
            @dlbl_target[:fill_color] = color_value
          elsif @inside_trendline_lbl_sp_pr && @inside_trendline_lbl_ln && @inside_trendline_lbl_solid_fill && @current_trendline
            (@current_trendline[:label] ||= {})[:line_color] = color_value
          elsif @inside_trendline_lbl_sp_pr && @inside_trendline_lbl_solid_fill && @current_trendline
            (@current_trendline[:label] ||= {})[:fill_color] = color_value
          elsif @inside_trendline_sp_pr && @inside_trendline_ln && @inside_trendline_solid_fill && @current_trendline
            @current_trendline[:line_color] = color_value
          elsif @inside_err_bars_sp_pr && @inside_err_bars_ln && @inside_err_bars_solid_fill && @current_err_bars
            @current_err_bars[:line_color] = color_value
          elsif @inside_err_bars_sp_pr && @inside_err_bars_solid_fill && @current_err_bars
            @current_err_bars[:fill_color] = color_value
          elsif @inside_ser && @inside_ser_sp_pr && @inside_ser_ln && @inside_ser_solid_fill && @current_ser
            @current_ser[:line_color] = color_value
          elsif @inside_ser && @inside_ser_sp_pr && @inside_ser_solid_fill && @current_ser
            @current_ser[:fill_color] = color_value
          elsif @inside_drop_lines_sp_pr && @inside_drop_lines_ln && @inside_drop_lines_solid_fill
            @drop_lines = {} if @drop_lines == true
            @drop_lines[:line_color] = color_value
          elsif @inside_hi_low_lines_sp_pr && @inside_hi_low_lines_ln && @inside_hi_low_lines_solid_fill
            @high_low_lines = {} if @high_low_lines == true
            @high_low_lines[:line_color] = color_value
          elsif @inside_ser_lines_sp_pr && @inside_ser_lines_ln && @inside_ser_lines_solid_fill
            @series_lines = {} if @series_lines == true
            @series_lines[:line_color] = color_value
          elsif @inside_up_down_bar_sp_pr && @inside_up_down_bar_ln && @inside_up_down_bar_solid_fill
            bar_key = @inside_up_bars ? :up_bars : :down_bars
            @up_down_bars[bar_key] ||= {}
            @up_down_bars[bar_key][:line_color] = color_value
          elsif @inside_up_down_bar_sp_pr && @inside_up_down_bar_solid_fill
            bar_key = @inside_up_bars ? :up_bars : :down_bars
            @up_down_bars[bar_key] ||= {}
            @up_down_bars[bar_key][:fill_color] = color_value
          elsif @inside_plot_area_sp_pr && @inside_plot_area_ln && @inside_plot_area_solid_fill
            @plot_area_line_color = color_value
          elsif @inside_plot_area_sp_pr && @inside_plot_area_solid_fill
            @plot_area_fill = color_value
          elsif @inside_gridlines_sp_pr && @inside_gridlines_ln && @inside_gridlines_solid_fill && @gridlines_target
            gl = instance_variable_get(:"@#{@gridlines_target}")
            gl = {} if gl == true
            gl[:line_color] = color_value
            instance_variable_set(:"@#{@gridlines_target}", gl)
          elsif @inside_ax_sp_pr && @inside_ax_ln && @inside_ax_solid_fill
            if @inside_cat_ax
              @cat_axis_line_color = color_value
            elsif @inside_val_ax
              assign_axis(:line_color, color_value)
            end
          elsif @inside_ax_sp_pr && @inside_ax_solid_fill
            if @inside_cat_ax
              @cat_axis_fill = color_value
            elsif @inside_val_ax
              assign_axis(:fill, color_value)
            end
          elsif @inside_disp_units_lbl_sp_pr && @inside_disp_units_lbl_ln && @inside_disp_units_lbl_solid_fill
            axis_disp_units_label[:line_color] = color_value
          elsif @inside_disp_units_lbl_sp_pr && @inside_disp_units_lbl_solid_fill
            axis_disp_units_label[:fill_color] = color_value
          elsif @inside_wall_sp_pr && @inside_wall_ln && @inside_wall_solid_fill && @current_wall
            @current_wall[:line_color] = color_value
          elsif @inside_wall_sp_pr && @inside_wall_solid_fill && @current_wall
            @current_wall[:fill_color] = color_value
          elsif @inside_legend_sp_pr && @inside_legend_ln && @inside_legend_solid_fill
            @legend[:line_color] = color_value
          elsif @inside_legend_sp_pr && @inside_legend_solid_fill
            @legend[:fill_color] = color_value
          elsif @inside_d_table_sp_pr && @inside_d_table_ln && @inside_d_table_solid_fill && @data_table
            @data_table[:line_color] = color_value
          elsif @inside_d_table_sp_pr && @inside_d_table_solid_fill && @data_table
            @data_table[:fill_color] = color_value
          elsif @inside_title_sp_pr && @inside_title_ln && @inside_title_solid_fill
            @title_line_color = color_value
          elsif @inside_title_sp_pr && @inside_title_solid_fill
            @title_fill_color = color_value
          elsif @inside_chart_space_sp_pr && @inside_chart_space_ln && @inside_chart_space_solid_fill
            @chart_line_color = color_value
          elsif @inside_chart_space_sp_pr && @inside_chart_space_solid_fill
            @chart_fill = color_value
          end
        end

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing comments XML.
      class CommentsListener
        include REXML::SAX2Listener

        COMMENT_PR_BOOL_ATTRS = {
          "locked" => :locked,
          "defaultSize" => :default_size,
          "print" => :print,
          "disabled" => :disabled,
          "autoFill" => :auto_fill,
          "autoLine" => :auto_line,
          "lockText" => :lock_text,
          "justLastX" => :just_last_x,
          "autoScale" => :auto_scale
        }.freeze
        private_constant :COMMENT_PR_BOOL_ATTRS

        attr_reader :comments

        def initialize
          @comments = []
          @authors = []
          @inside_authors = false
          @inside_author = false
          @inside_comment = false
          @inside_text = false
          @inside_r = false
          @inside_rpr = false
          @inside_t = false
          @inside_rph = false
          @inside_comment_pr = false
          @inside_cp_anchor = false
          @cp_anchor_side = nil
          @cp_marker_tag = nil
          @cp_marker_buf = +""
          @current_comment_pr = nil
          @current_comment = nil
          @text_buffer = +""
          @runs = []
          @current_font = {}
          @has_runs = false
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "authors"
            @inside_authors = true
          when "author"
            @inside_author = true
            @text_buffer = +""
          when "comment"
            @inside_comment = true
            r = attributes["ref"]
            @current_comment = { ref: r, author_id: attributes["authorId"]&.to_i }
            @current_comment[:guid] = attributes["guid"] if attributes["guid"]
            sid = attributes["shapeId"]
            @current_comment[:shape_id] = sid.to_i if sid
          when "text"
            if @inside_comment
              @inside_text = true
              @text_buffer = +""
              @runs = []
              @has_runs = false
            end
          when "r"
            if @inside_text
              @inside_r = true
              @has_runs = true
              @current_font = {}
            end
          when "rPr"
            @inside_rpr = true if @inside_r
          when "rPh"
            # The furigana of the text.
            @inside_rph = true
          when "t"
            if @inside_text && !@inside_rph
              @inside_t = true
              @text_buffer = +"" if @inside_r
            end
          when "commentPr"
            if @inside_comment
              @inside_comment_pr = true
              cp = {}
              COMMENT_PR_BOOL_ATTRS.each do |xml_attr, key|
                val = attributes[xml_attr]
                cp[key] = %w[1 true].include?(val) unless val.nil?
              end
              cp[:alt_text] = attributes["altText"] if attributes["altText"]
              cp[:text_h_align] = attributes["textHAlign"] if attributes["textHAlign"]
              cp[:text_v_align] = attributes["textVAlign"] if attributes["textVAlign"]
              @current_comment_pr = cp
            end
          when "anchor"
            if @inside_comment_pr && @current_comment_pr
              @inside_cp_anchor = true
              anchor = {}
              mwc = attributes["moveWithCells"]
              swc = attributes["sizeWithCells"]
              anchor[:move_with_cells] = %w[1 true].include?(mwc) unless mwc.nil?
              anchor[:size_with_cells] = %w[1 true].include?(swc) unless swc.nil?
              @current_comment_pr[:anchor] = anchor
            end
          when "from", "to"
            if @inside_cp_anchor && @current_comment_pr&.key?(:anchor)
              @cp_anchor_side = name.to_sym
              @current_comment_pr[:anchor][@cp_anchor_side] = {}
            end
          when "col", "colOff", "row", "rowOff"
            if @cp_anchor_side
              @cp_marker_tag = name
              @cp_marker_buf = +""
            end
          else
            Reader.read_run_font(@current_font, name, attributes) if @inside_rpr
          end
        end

        def characters(text)
          @text_buffer << text if @inside_author || @inside_t
          @cp_marker_buf << text if @cp_marker_tag
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "authors"
            @inside_authors = false
          when "author"
            @authors << XmlBuilder.decode_xstring(@text_buffer) if @inside_authors
            @inside_author = false
          when "comment"
            if @current_comment
              aid = @current_comment[:author_id]
              @current_comment[:author] = @authors[aid] if aid && aid < @authors.size
              @current_comment.delete(:author_id)
              @comments << @current_comment
            end
            @inside_comment = false
            @current_comment = nil
          when "text"
            if @current_comment && @inside_text
              if @has_runs && @runs.any? { |r| r[:font] }
                @current_comment[:text] = Xlsxrb::Elements::RichText.new(runs: @runs)
              else
                plain = @has_runs ? @runs.map { |r| r[:text] }.join : Reader.rich_text_part(@text_buffer)
                @current_comment[:text] = plain
              end
            end
            @inside_text = false
          when "t"
            @inside_t = false
          when "rPr"
            @inside_rpr = false
          when "rPh"
            @inside_rph = false
          when "r"
            if @inside_r
              run = { text: Reader.rich_text_part(@text_buffer) }
              run[:font] = @current_font.dup unless @current_font.empty?
              @runs << run
              @inside_r = false
            end
          when "col", "colOff", "row", "rowOff"
            if @cp_marker_tag == name && @cp_anchor_side && @current_comment_pr
              key = { "col" => :col, "colOff" => :col_off, "row" => :row, "rowOff" => :row_off }[name]
              @current_comment_pr[:anchor][@cp_anchor_side][key] = @cp_marker_buf.to_i
              @cp_marker_tag = nil
              @cp_marker_buf = +""
            end
          when "from", "to"
            @cp_anchor_side = nil if @cp_anchor_side&.to_s == name
          when "anchor"
            @inside_cp_anchor = false
          when "commentPr"
            @current_comment[:comment_pr] = @current_comment_pr if @current_comment && @current_comment_pr
            @inside_comment_pr = false
            @current_comment_pr = nil
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end
    end
  end
end
