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
          when "twoCellAnchor", "oneCellAnchor", "absoluteAnchor"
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
          when "twoCellAnchor", "oneCellAnchor", "absoluteAnchor"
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
          when "twoCellAnchor", "oneCellAnchor", "absoluteAnchor"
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
              @current_chart[:edit_as] = Elements::Enums.from_xml(:edit_as, @anchor_edit_as) if @anchor_edit_as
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
          when "twoCellAnchor", "oneCellAnchor", "absoluteAnchor"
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

        # The attributes of a:rPr that are flags, numbers, and texts, each with the key a font is read under.
        FONT_FLAGS = {
          "b" => :bold, "i" => :italic, "noProof" => :no_proof, "normalizeH" => :normalize_h, "kumimoji" => :kumimoji, "dirty" => :dirty,
          "smtClean" => :smt_clean, "err" => :err
        }.freeze
        FONT_NUMBERS = { "sz" => :size, "baseline" => :baseline, "spc" => :spacing, "kern" => :kern }.freeze
        FONT_TEXTS = { "strike" => :strike, "u" => :underline, "cap" => :cap, "lang" => :lang, "altLang" => :alt_lang, "bmk" => :bmk }.freeze
        private_constant :FONT_FLAGS, :FONT_NUMBERS, :FONT_TEXTS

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
          @current_color = nil #: Hash[Symbol, untyped]?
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
          when "twoCellAnchor", "oneCellAnchor", "absoluteAnchor"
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
            assign_shape_color(@current_color = { scheme: attributes["val"] }) if attributes["val"]
          when "noFill"
            if @inside_sp_pr && @current_shape
              if @inside_ln
                @current_shape[:no_line] = true
              else
                @current_shape[:no_fill] = true
              end
            end
          when *Writer::COLOR_TRANSFORMS
            add_color_transform(name, attributes["val"]) if @inside_sp && @current_shape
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
              @current_text_font = text_font(attributes)
            end
          when "endParaRPr"
            if @inside_tx_body && @inside_sp && @current_shape
              @inside_rpr = true
              @inside_end_para_rpr = true
              @current_text_font = text_font(attributes)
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
              @current_text_font = text_font(attributes)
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
          when "twoCellAnchor", "oneCellAnchor", "absoluteAnchor"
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
          when "schemeClr"
            @current_color = nil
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

        # Returns what the attributes of a:rPr, a:defRPr, or a:endParaRPr say of a font.
        #: (Hash[String, String] attributes) -> Hash[Symbol, untyped]
        def text_font(attributes)
          flags = FONT_FLAGS.to_h { |name, held| [held, (%w[1 true].include?(attributes[name]) if attributes[name])] }
          numbers = FONT_NUMBERS.to_h { |name, held| [held, attributes[name]&.to_i] }
          { **flags, **numbers, **FONT_TEXTS.to_h { |name, held| [held, attributes[name]] } }.compact
        end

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

        # Adds a transform to the color that is read. The opacity of a shadow and of a glow, and that and the
        # transforms of the color of the fill and of the line, are beside the color, and the others are in it.
        #: (String name, String? value) -> void
        def add_color_transform(name, value)
          valueless = Writer::VALUELESS_COLOR_TRANSFORMS.include?(name)
          return if value.nil? && !valueless

          transform = valueless ? { type: name } : { type: name, val: value.to_i }
          part = @inside_ln ? "line" : "fill"
          if name == "alpha" && (effect = current_effect)
            effect[:alpha] = transform[:val]
          elsif @inside_sp_pr && @inside_solid_fill
            name == "alpha" ? @current_shape[:"#{part}_alpha"] = transform[:val] : (@current_shape[:"#{part}_color_transforms"] ||= []) << transform
          elsif @current_color
            (@current_color[:transforms] ||= []) << transform
          end
        end

        # The shadow or the glow whose color is read.
        #: () -> Hash[Symbol, untyped]?
        def current_effect
          name = if @inside_outer_shdw then :outer_shadow
                 elsif @inside_inner_shdw then :inner_shadow
                 elsif @inside_glow then :glow
                 end
          (@inside_rpr_effect_lst ? @current_text_font : @current_shape)&.fetch(name, nil) if name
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

      # Reads the part of a chart into the attributes of an {Elements::Chart}. The elements are held until the
      # part ends, since what a group of series, its data labels, and an axis mean depends on the other groups.
      class ChartListener
        include REXML::SAX2Listener

        # An element with its name without a prefix, its attributes, its elements, and the text in it.
        class Node
          attr_reader :name #: String
          attr_reader :attributes #: Hash[String, String]
          attr_reader :children #: Array[Node]
          attr_accessor :text #: String?

          #: (String name, Hash[String, String] attributes, ?String? text) -> void
          def initialize(name, attributes, text = nil)
            @name = name
            @attributes = attributes
            @text = text
            @children = []
          end

          # Returns the first element with the given name in this one, or nil.
          #: (String name) -> Node?
          def child(name)
            @children.find { |child| child.name == name }
          end

          #: (String name) -> Array[Node]
          def all(name)
            @children.select { |child| child.name == name }
          end

          # Adds a point of a cache, as {each_point} yields it.
          #: (Integer index, String text) -> void
          def add_point(index, text)
            (@points ||= []) << index << text
          end

          # Yields the place and the text of each point of a cache.
          #: () { (Integer?, String?) -> void } -> void
          def each_point
            @points&.each_slice(2) { |point| yield point[0], point[1] }
            @children.each { |child| yield child.attributes["idx"]&.to_i, child.child("v")&.text if child.name == "pt" }
          end

          # Returns the attribute +val+ of the element with the given name in this one, or nil.
          #: (String name) -> String?
          def value(name)
            child(name)&.attributes&.[]("val")
          end
        end

        # Takes what the writer of a chart writes, as {XmlBuilder} does, and holds it as the elements that a
        # listener of the written part gets.
        class Builder
          attr_reader :root #: Node?

          #: () -> void
          def initialize
            @open = []
          end

          #: (String name, ?Hash[untyped, untyped] attributes) ?{ (self) -> void } -> self
          def tag(name, attributes = XmlBuilder::EMPTY_HASH)
            node = add(name, attributes)
            return self unless block_given?

            @open << node
            yield self
            @open.pop
            self
          end

          alias empty_tag tag

          #: (String name, untyped text, ?Hash[untyped, untyped] attributes) -> self
          def text_tag(name, text, attributes = XmlBuilder::EMPTY_HASH)
            add(name, attributes, Builder.parsed(text.to_s))
            self
          end

          #: (Integer index, String text) -> self
          def chart_point(index, text)
            @open.last&.add_point(index, Builder.parsed(text))
            self
          end

          # Returns +text+ as a parser gives it, with one character for each end of a line.
          #: (String text) -> String
          def self.parsed(text)
            text.include?("\r") ? text.gsub(/\r\n?/, "\n") : text
          end

          private

          #: (String name, Hash[untyped, untyped] attributes, ?String? text) -> Node
          def add(name, attributes, text = nil)
            held = if attributes.empty?
                     attributes
                   else
                     attributes.each_with_object({}) { |(key, value), all| all[key.name] = value.is_a?(String) ? Builder.parsed(value) : value.to_s unless value.nil? }
                   end
            # Each name has the prefix c: or a:.
            node = Node.new(name.byteslice(2..) || name, held, text)
            (parent = @open.last) ? parent.children << node : @root ||= node
            node
          end
        end

        # The elements whose text is read.
        TEXTS = %w[t v f name separator oddHeader oddFooter evenHeader evenFooter firstHeader firstFooter].to_h { |name| [name, true] }.freeze
        TYPES = %w[
          barChart lineChart pieChart areaChart scatterChart doughnutChart radarChart bar3DChart line3DChart pie3DChart area3DChart
          surfaceChart surface3DChart stockChart bubbleChart ofPieChart
        ].freeze
        # The charts whose horizontal axis is a value axis (+valAx+) too, the first one they name.
        XY_TYPES = %w[scatterChart bubbleChart].freeze
        BAR_TYPES = %w[barChart bar3DChart].freeze
        GROUPINGS = {
          "barChart" => :clustered, "bar3DChart" => :clustered, "lineChart" => :standard, "line3DChart" => :standard, "areaChart" => :standard, "area3DChart" => :standard
        }.freeze
        COLORS = %w[srgbClr sysClr prstClr].freeze
        # The empty places that the cached ranges of a chart can have beside one for each value.
        MAX_CACHE_GAPS = 65_536

        # The attributes of the parts of a chart that are the +val+ of an element: the element, and what the value
        # is, +:flag+, +:integer+, +:number+, or the name of an enumeration.
        VALUES = {
          chart: {
            auto_title_deleted: ["autoTitleDeleted", :flag], plot_visible_only: ["plotVisOnly", :flag],
            display_blanks_as: ["dispBlanksAs", :chart_display_blanks_as], show_data_labels_over_max: ["showDLblsOverMax", :flag]
          },
          space: { rounded_corners: ["roundedCorners", :flag], style: ["style", :integer] },
          group: {
            vary_colors: ["varyColors", :flag], gap_width: ["gapWidth", :integer], overlap: ["overlap", :integer], gap_depth: ["gapDepth", :integer],
            bar_shape: ["shape", :chart_bar_shape], bubble_scale: ["bubbleScale", :integer], show_negative_bubbles: ["showNegBubbles", :flag],
            size_represents: ["sizeRepresents", :chart_size_represents], first_slice_angle: ["firstSliceAng", :integer], hole_size: ["holeSize", :integer],
            smooth: ["smooth", :flag], marker: ["marker", :flag], scatter_style: ["scatterStyle", :chart_scatter_style], radar_style: ["radarStyle", :chart_radar_style],
            of_pie_type: ["ofPieType", :chart_of_pie_type], split_type: ["splitType", :chart_split_type], split_position: ["splitPos", :number],
            second_pie_size: ["secondPieSize", :integer], wireframe: ["wireframe", :flag]
          },
          series: {
            order: ["order", :integer], smooth: ["smooth", :flag], shape: ["shape", :chart_bar_shape], invert_if_negative: ["invertIfNegative", :flag],
            explosion: ["explosion", :integer]
          },
          marker: { symbol: ["symbol", :chart_marker_style], size: ["size", :integer] },
          data_point: { index: ["idx", :integer], invert_if_negative: ["invertIfNegative", :flag], bubble_3d: ["bubble3D", :flag], explosion: ["explosion", :integer] },
          labels: {
            position: ["dLblPos", :chart_data_label_position], show_legend_key: ["showLegendKey", :flag], show_value: ["showVal", :flag],
            show_category_name: ["showCatName", :flag], show_series_name: ["showSerName", :flag], show_percent: ["showPercent", :flag],
            show_bubble_size: ["showBubbleSize", :flag]
          },
          data_labels: { show_leader_lines: ["showLeaderLines", :flag] },
          trendline: {
            type: ["trendlineType", :chart_trendline_type], order: ["order", :integer], period: ["period", :integer], forward: ["forward", :number],
            backward: ["backward", :number], intercept: ["intercept", :number], display_r_squared: ["dispRSqr", :flag], display_equation: ["dispEq", :flag]
          },
          error_bars: {
            direction: ["errDir", :chart_error_direction], bar_type: ["errBarType", :chart_error_bar_type], value_type: ["errValType", :chart_error_value_type],
            no_end_cap: ["noEndCap", :flag], value: ["val", :number]
          },
          scaling: { orientation: ["orientation", :chart_axis_orientation], log_base: ["logBase", :number], min: ["min", :number], max: ["max", :number] },
          axis: {
            delete: ["delete", :flag], position: ["axPos", :chart_axis_position], major_tick_mark: ["majorTickMark", :chart_tick_mark],
            minor_tick_mark: ["minorTickMark", :chart_tick_mark], tick_label_position: ["tickLblPos", :chart_tick_label_position]
          },
          axis_skips: { tick_label_skip: ["tickLblSkip", :integer], tick_mark_skip: ["tickMarkSkip", :integer] },
          axis_scale: {
            crosses: ["crosses", :chart_axis_crosses], crosses_at: ["crossesAt", :number], cross_between: ["crossBetween", :chart_axis_cross_between],
            major_unit: ["majorUnit", :number], minor_unit: ["minorUnit", :number]
          },
          category_axis: {
            auto: ["auto", :flag], label_alignment: ["lblAlgn", :chart_label_alignment], label_offset: ["lblOffset", :integer],
            no_multi_level_labels: ["noMultiLvlLbl", :flag], base_time_unit: ["baseTimeUnit", :chart_time_unit], major_time_unit: ["majorTimeUnit", :chart_time_unit],
            minor_time_unit: ["minorTimeUnit", :chart_time_unit]
          },
          display_units: { built_in_unit: ["builtInUnit", :chart_built_in_unit], custom_unit: ["custUnit", :number] },
          layout: {
            target: ["layoutTarget", :chart_layout_target], x_mode: ["xMode", :chart_layout_mode], y_mode: ["yMode", :chart_layout_mode],
            width_mode: ["wMode", :chart_layout_mode], height_mode: ["hMode", :chart_layout_mode], x: ["x", :number], y: ["y", :number], width: ["w", :number], height: ["h", :number]
          },
          legend: { position: ["legendPos", :chart_legend_position], overlay: ["overlay", :flag] },
          legend_entry: { index: ["idx", :integer], delete: ["delete", :flag] },
          data_table: {
            show_horizontal_border: ["showHorzBorder", :flag], show_vertical_border: ["showVertBorder", :flag], show_outline: ["showOutline", :flag], show_keys: ["showKeys", :flag]
          },
          view_3d: {
            rotation_x: ["rotX", :integer], height_percent: ["hPercent", :integer], rotation_y: ["rotY", :integer], depth_percent: ["depthPercent", :integer],
            right_angle_axes: ["rAngAx", :flag], perspective: ["perspective", :half_degrees]
          },
          protection: {
            chart_object: ["chartObject", :flag], data: ["data", :flag], formatting: ["formatting", :flag], selection: ["selection", :flag], user_interface: ["userInterface", :flag]
          },
          indexed: { index: ["idx", :integer] }
        }.transform_values { |values| values.transform_values(&:freeze).freeze }.freeze
        # The same by the name of the element, with the attribute and what the value is.
        ELEMENTS = VALUES.transform_values { |values| values.to_h { |key, (name, type)| [name, [key, type].freeze] }.freeze }.freeze
        # The attributes of the parts of the print settings, which are attributes of an element.
        PRINT_MARGINS = { left: ["l", :number], right: ["r", :number], top: ["t", :number], bottom: ["b", :number], header: ["header", :number], footer: ["footer", :number] }.each_value(&:freeze).freeze
        PRINT_SETUP = {
          orientation: ["orientation", :orientation], paper_size: ["paperSize", :integer], first_page_number: ["firstPageNumber", :integer],
          horizontal_dpi: ["horizontalDpi", :integer], vertical_dpi: ["verticalDpi", :integer], copies: ["copies", :integer]
        }.each_value(&:freeze).freeze
        PRINT_TEXTS = {
          odd_header: "oddHeader", odd_footer: "oddFooter", even_header: "evenHeader", even_footer: "evenFooter", first_header: "firstHeader", first_footer: "firstFooter"
        }.freeze
        private_constant :TEXTS, :TYPES, :XY_TYPES, :BAR_TYPES, :GROUPINGS, :COLORS, :MAX_CACHE_GAPS, :VALUES, :ELEMENTS, :PRINT_MARGINS, :PRINT_SETUP, :PRINT_TEXTS

        # Returns the attributes that the part +xml+ gives a chart.
        #: (String xml) -> Hash[Symbol, untyped]
        def self.read(xml)
          listener = new
          XmlParser.parse(xml, listener)
          listener.chart_members
        end

        # Returns the attributes that the part which the block writes gives a chart.
        #: () { (Builder) -> void } -> Hash[Symbol, untyped]
        def self.read_written
          builder = Builder.new
          yield builder
          new(builder.root).chart_members
        end

        #: (?Node? root) -> void
        def initialize(root = nil)
          @root = root
          @open = []
          @skipped = 0
          @cache_gaps = 0
          @cache_points = 0
        end

        #: (String? uri, String local_name, String qname, Hash[String, String] attributes) -> void
        def start_element(_uri, local_name, qname, attributes)
          name = local_name.nil? || local_name.empty? ? qname[/[^:]*\z/] : local_name
          # What a program adds in an extension is not a setting of this library, whatever its name is.
          return @skipped += 1 if @skipped.positive? || name == "extLst"

          node = Node.new(name, attributes, (+"" if TEXTS.key?(name)))
          (parent = @open.last) ? parent.children << node : @root ||= node
          @open << node
        end

        #: (String text) -> void
        def characters(text)
          @open.last&.text&.<<(text) if @skipped.zero?
        end

        #: (String? uri, String local_name, String qname) -> void
        def end_element(_uri, _local_name, _qname)
          return @skipped -= 1 if @skipped.positive?

          node = @open.pop
          return unless node&.name == "AlternateContent" && (parent = @open.last)

          # The version of a part for a program that does not know the other one.
          parent.children.pop
          parent.children.concat((node.child("Fallback") || node.child("Choice"))&.children || [])
        end

        # Returns the attributes of the chart that are not nil, its parts as value objects.
        #: () -> Hash[Symbol, untyped]
        def chart_members
          space = @root || Node.new("chartSpace", {})
          chart = space.child("chart") || Node.new("chart", {})
          plot_area = chart.child("plotArea") || Node.new("plotArea", {})
          groups = plot_area.children.select { |node| TYPES.include?(node.name) }
          horizontal, vertical = axes(plot_area, groups)
          given(
            **values(:space, space), **values(:chart, chart), **group_members(groups, vertical.drop(1).map { |node| node.value("axId") }),
            category_axis: axis(horizontal.first), value_axis: axis(vertical[0]), secondary_value_axis: axis(vertical[1]), series_axis: series_axis(plot_area.child("serAx")),
            title: title(chart.child("title")),
            pivot_formats: list(chart.child("pivotFmts"), "pivotFmt") { |node| part(:ChartPivotFormat, values(:indexed, node), box(node), marker: marker(node.child("marker"), look: false)) },
            view_3d: look(:ChartView3D, chart.child("view3D"), :view_3d), floor: wall(chart.child("floor")), side_wall: wall(chart.child("sideWall")),
            back_wall: wall(chart.child("backWall")), plot_area: filled(:ChartPlotArea, box(plot_area), layout: layout(plot_area)), legend: legend(chart.child("legend")) || false,
            data_table: (table = plot_area.child("dTable")) && part(:ChartDataTable, values(:data_table, table), box(table), font: font(table)),
            chart_space: filled(:ChartSpace, box(space), font: font(space)), protection: look(:ChartProtection, space.child("protection"), :protection),
            print_settings: print_settings(space.child("printSettings"))
          )
        end

        private

        #: (**untyped members) -> Hash[Symbol, untyped]
        def given(**members)
          members.compact
        end

        # Returns a value object of a chart with the members that are not nil.
        #: (Symbol name, *Hash[Symbol, untyped] held, **untyped members) -> untyped
        def part(name, *held, **members)
          Elements.const_get(name).holding(held.reduce(members) { |all, more| all.merge(more) })
        end

        # Returns such an object, or nil if all its members are nil.
        #: (Symbol name, *Hash[Symbol, untyped] held, **untyped members) -> untyped
        def filled(name, *held, **members)
          part(name, *held, **members) if members.any? { |_, value| !value.nil? } || held.any? { |more| more.any? { |_, value| !value.nil? } }
        end

        # Returns the object that has nothing but values, or nil without the element.
        #: (Symbol name, Node? node, Symbol table) -> untyped
        def look(name, node, table)
          part(name, values(table, node)) if node
        end

        # Returns the values of the element, by the table in {VALUES}.
        #: (Symbol table, Node node) -> Hash[Symbol, untyped]
        def values(table, node)
          entries = ELEMENTS.fetch(table)
          held = {} #: Hash[Symbol, untyped]
          node.children.each do |child|
            key, type = entries[child.name]
            next if key.nil? || held.key?(key)

            value = converted(child.attributes["val"], type)
            held[key] = value unless value.nil?
          end
          held
        end

        # Returns the values that are attributes of the element, by the table.
        #: (Node node, Hash[Symbol, [String, Symbol]] entries) -> Hash[Symbol, untyped]
        def attribute_values(node, entries)
          entries.filter_map { |key, (name, type)| [key, converted(node.attributes[name], type)] if node.attributes[name] }.to_h
        end

        # A flag without a value is set, and any other element without one gives nothing.
        #: (String? value, Symbol type) -> untyped
        def converted(value, type)
          case type
          when :flag then !Utils.false_text?(value)
          when :integer then value&.to_i
          when :number then value&.to_f
          when :half_degrees then value&.then { |angle| angle.to_i / 2.0 }
          else Elements::Enums.from_xml(type, value) if value
          end
        end

        #: (Node? node, String name) { (Node) -> untyped } -> Array[untyped]?
        def list(node, name, &)
          found = node&.all(name)
          found.map(&).freeze if found&.any?
        end

        # Returns the line and the fill of a part, without the ones that it does not have.
        #: (Node? node, ?ends: bool) -> Hash[Symbol, untyped]
        def box(node, ends: false)
          look = node&.child("spPr") or return XmlBuilder::EMPTY_HASH
          none, color = paint(look)
          fill = Elements::DrawingFill.new(none: none, color: color) if none || color
          { line: line(look.child("ln"), ends: ends), fill: fill }.compact
        end

        # Returns whether an element has no fill, and its color.
        #: (Node node) -> [bool?, Elements::DrawingColor?]
        def paint(node)
          fill = node.children.find { |child| %w[noFill solidFill].include?(child.name) }
          return [nil, nil] unless fill

          fill.name == "noFill" ? [true, nil] : [nil, color(fill)]
        end

        #: (Node? node) -> Elements::DrawingColor?
        def color(node)
          node&.children&.each do |child|
            value = child.attributes["val"]
            if child.name == "schemeClr"
              next unless value

              transforms = child.children.map { |transform| { type: transform.name, val: transform.attributes["val"]&.to_i }.compact }
              return Elements::DrawingColor.from_ooxml({ scheme: value, transforms: transforms })
            elsif COLORS.include?(child.name) && (rgb = Utils.drawing_rgb(child.name, child.attributes))
              return Elements::DrawingColor.new(rgb: rgb)
            end
          end
          nil
        end

        # Returns a line, or nil if it says nothing. Only the line of a series has +ends+: a cap and a join.
        #: (Node? node, ?ends: bool) -> Elements::DrawingLine?
        def line(node, ends: false)
          return unless node

          none, color = paint(node)
          width = node.attributes["w"]
          held = { none: none, color: color, width: width && Elements::DrawingUnits.from_ooxml(width.to_i, :points), dash: Elements::Enums.from_xml(:line_dash, node.value("prstDash")) }
          if ends
            held[:cap] = Elements::Enums.from_xml(:line_cap, node.attributes["cap"])
            if (join = %w[round bevel miter].find { |name| node.child(name) })
              limit = node.child(join)&.attributes&.[]("lim")
              held.update(join: join.to_sym, miter_limit: limit && Elements::DrawingUnits.from_ooxml(limit.to_i, :percent))
            end
          end
          held.compact!
          Elements::DrawingLine.new(**held) unless held.empty?
        end

        #: (Node? node) -> Elements::ChartLines?
        def lines(node)
          part(:ChartLines, line: line(node.child("spPr")&.child("ln"))) if node
        end

        #: (Node? node) -> Elements::ChartWall?
        def wall(node)
          part(:ChartWall, box(node)) if node
        end

        # Returns the font of the text of a part, from its text properties (<c:txPr>), or nil.
        #: (Node? node) -> Elements::DrawingFont?
        def font(node)
          texts = node&.child("txPr") or return
          properties = texts.all("p").filter_map { |paragraph| paragraph.child("pPr")&.child("defRPr") }
          drawing_font(properties.reduce({}) { |held, run| held.merge(run_font(run)) })
        end

        #: (Hash[Symbol, untyped] held) -> Elements::DrawingFont?
        def drawing_font(held)
          Elements::DrawingFont.new(**held) unless held.empty?
        end

        #: (Node node) -> Hash[Symbol, untyped]
        def run_font(node)
          size = node.attributes["sz"]
          {
            size: size && (size.to_i / 100.0), bold: flag(node.attributes["b"]), italic: flag(node.attributes["i"]),
            color: color(node.child("solidFill")), name: node.child("latin")&.attributes&.[]("typeface")
          }.compact
        end

        #: (String? value) -> bool?
        def flag(value)
          Utils.true_text?(value) unless value.nil?
        end

        # Returns the rotation of a text in degrees, or nil where Excel chooses it, for which it writes -1000 degrees.
        #: (Node? node) -> Float?
        def rotation(node)
          turn = (body = node&.child("bodyPr")) && body.attributes["rot"]
          Elements::DrawingUnits.from_ooxml(turn.to_i, :degrees) unless turn.nil? || turn == AUTOMATIC_ROTATION
        end

        AUTOMATIC_ROTATION = "-60000000"
        private_constant :AUTOMATIC_ROTATION

        #: (Node? node) -> Elements::ChartLayout?
        def layout(node)
          manual = node&.child("layout")&.child("manualLayout")
          filled(:ChartLayout, values(:layout, manual)) if manual
        end

        #: (Node node) -> Elements::ChartNumberFormat?
        def number_format(node)
          format = node.child("numFmt")
          code = format&.attributes&.[]("formatCode") or return
          linked = flag(format&.attributes&.[]("sourceLinked"))
          Elements::ChartNumberFormat.new(format_code: code, source_linked: linked)
        end

        # Returns the text of a title or a label, or nil if it has none of its own. Each paragraph and each break
        # in one starts a line, and the texts of the cells that it refers to follow one another.
        #: (Node? node) -> String?
        def text(node)
          held = node&.child("tx") or return
          if (rich = held.child("rich"))
            parts = [] #: Array[String]
            collect_text(rich, parts)
            parts.join unless parts.empty?
          else
            cached_text(held)
          end
        end

        #: (Node node, Array[String] parts) -> void
        def collect_text(node, parts)
          node.children.each do |child|
            case child.name
            when "t" then parts << child.text.to_s
            when "p", "br" then parts << "\n" unless parts.empty?
            end
            collect_text(child, parts)
          end
        end

        # Returns the texts that a reference holds of its cells as one, or nil.
        #: (Node node) -> String?
        def cached_text(node)
          cached(node, "strRef")&.compact&.join(" ")
        end

        # Returns the title, or nil without one.
        #: (Node? node, ?overlay: bool) -> Elements::ChartTitle?
        def title(node, overlay: true)
          return unless node

          rich = node.child("tx")&.child("rich")
          covers = node.child("overlay") ? converted(node.value("overlay"), :flag) : false
          members = {
            text: text(node), rotation: rotation(rich) || rotation(node.child("txPr")), overlay: (covers if overlay), layout: layout(node),
            font: rich ? title_font(rich) : font(node)
          }
          part(:ChartTitle, members, box(node))
        end

        # Returns the font of a title, which is that of its first text: from the paragraph, where Excel writes
        # it, and from the run, which comes after it.
        #: (Node rich) -> Elements::DrawingFont?
        def title_font(rich)
          paragraph = rich.children.find { |node| node.name == "p" && node.children.any? { |child| child.child("t") } } || rich.child("p")
          run = paragraph&.children&.find { |node| node.child("t") }
          drawing_font([paragraph&.child("pPr")&.child("defRPr"), run&.child("rPr")].compact.reduce({}) { |held, node| held.merge(run_font(node)) })
        end

        #: (Node? node) -> Elements::ChartLegend?
        def legend(node)
          return unless node

          entries = list(node, "legendEntry") { |entry| part(:ChartLegendEntry, values(:legend_entry, entry), font: font(entry)) }
          part(:ChartLegend, { position: :right }, values(:legend, node), box(node), entries: entries, layout: layout(node), font: font(node))
        end

        #: (Node? node) -> Elements::ChartPrintSettings?
        def print_settings(node)
          return unless node

          texts, margins, setup = %w[headerFooter pageMargins pageSetup].map { |name| node.child(name) }
          texts &&= PRINT_TEXTS.transform_values { |name| texts.child(name)&.text }.reject { |_, text| text.nil? || text.empty? }
          part(
            :ChartPrintSettings,
            header_footer: texts && Elements::HeaderFooter.new(**texts),
            page_margins: margins && Elements::PageMargins.new(**attribute_values(margins, PRINT_MARGINS)),
            page_setup: setup && Elements::PageSetup.new(**attribute_values(setup, PRINT_SETUP))
          )
        end

        # Returns what the groups of series give the chart. A chart has one of each setting, the last one of the file.
        # The series of a group with one of the axes +secondary+ are drawn on the secondary value axis.
        #: (Array[Node] groups, Array[String?] secondary) -> Hash[Symbol, untyped]
        def group_members(groups, secondary)
          held = {} #: Hash[Symbol, untyped]
          groups.each do |group|
            held.update(values(:group, group))
            held[:grouping] ||= Elements::Enums.from_xml(:chart_grouping, group.value("grouping")) if group.value("grouping")
            held[:bar_direction] = Elements::Enums.from_xml(:chart_bar_direction, group.value("barDir") || held[:bar_direction] || "col") if BAR_TYPES.include?(group.name)
            split = group.child("custSplit")&.all("secondPiePt")&.filter_map { |point| point.attributes["val"]&.to_i }
            held[:custom_split] = split.freeze if split&.any?
            { drop_lines: "dropLines", high_low_lines: "hiLowLines", series_lines: "serLines" }.each { |key, name| (found = lines(group.child(name))) && held[key] = found }
            held[:up_down_bars] = up_down_bars(group.child("upDownBars")) || held[:up_down_bars]
            formats = list(group.child("bandFmts"), "bandFmt") { |node| part(:ChartBandFormat, values(:indexed, node), box(node)) }
            held[:band_formats] = formats if formats
          end
          # Each series has its own; the chart holds the one of the first.
          bubble = groups.flat_map { |group| [*group.all("ser"), group] }.filter_map { |node| node.value("bubble3D") }.first
          held[:bubble_3d] = !Utils.false_text?(bubble) if bubble
          # The bars of a stack without an overlap stand side by side, and a built chart writes one of 100 for them.
          held[:overlap] ||= 0 if held[:bar_direction] && %i[stacked percent_stacked].include?(held[:grouping]) && groups.any? { |group| group.name == "barChart" }
          types = groups.map(&:name).uniq
          { type: Elements::Enums.from_xml(:chart_type, types.size > 1 ? "comboChart" : types.first), **held, **series_members(groups, held[:grouping], secondary) }
        end

        #: (Node? node) -> Elements::ChartUpDownBars?
        def up_down_bars(node)
          return unless node

          up_bars, down_bars = %w[upBars downBars].map { |name| filled(:ChartUpDownBar, box(node.child(name))) }
          width = node.value("gapWidth")
          part(:ChartUpDownBars, gap_width: width&.to_i, up_bars: up_bars, down_bars: down_bars)
        end

        # Returns the series of the groups, with the data labels that they have in common. A series says which
        # type it has only in a chart with more than one.
        #: (Array[Node] groups, untyped grouping, Array[String?] secondary) -> Hash[Symbol, untyped]
        def series_members(groups, grouping, secondary)
          combined = groups.uniq(&:name).size > 1
          shared = groups.map { |group| data_labels(group.child("dLbls")) }
          labels = [] #: Array[untyped]
          series = groups.zip(shared).flat_map do |group, group_labels|
            own_grouping = grouping_of(group, grouping)
            second = axis_ids(group).intersect?(secondary)
            group.all("ser").map do |node|
              own = data_labels(node.child("dLbls"))
              labels << (own.nil? ? group_labels : own)
              held = series_values(node)
              held[:type] = Elements::Enums.from_xml(:chart_type, group.name) if combined
              held[:grouping] = own_grouping if own_grouping
              held[:secondary_axis] = true if second
              held[:data_labels] = own if own
              held
            end
          end
          common = common_labels(shared, labels)
          series.zip(labels) { |held, own| held[:data_labels] = own if common.nil? && own }
          { data_labels: common, series: series.map { |held| part(:ChartSeries, held) }.freeze }.compact
        end

        # Returns the grouping of a group if it is not that of the chart, such as that of the lines over the
        # stacked columns of a combination chart.
        #: (Node group, untyped grouping) -> untyped
        def grouping_of(group, grouping)
          default = GROUPINGS[group.name]
          own = Elements::Enums.from_xml(:chart_grouping, group.value("grouping")) || default
          own unless own == (grouping || default)
        end

        # Returns the data labels that hold for all series, or nil: those of the only group, or those that every
        # series has. +labels+ has false for a series that says that it has none.
        #: (Array[untyped] shared, Array[untyped] labels) -> Elements::ChartDataLabels?
        def common_labels(shared, labels)
          return if labels.any?(false)

          (shared.first || nil if shared.size == 1) || (labels.first if labels.uniq.size == 1)
        end

        # Returns the data labels, false for labels that are taken away, or nil for none.
        #: (Node? node) -> untyped
        def data_labels(node)
          return unless node
          return false if (deleted = node.child("delete")) && !Utils.false_text?(deleted.attributes["val"])

          members = {
            number_format: number_format(node), separator: node.child("separator")&.text, labels: list(node, "dLbl") { |label| data_label(label) },
            leader_lines: lines(node.child("leaderLines")), font: font(node)
          }
          filled(:ChartDataLabels, members, values(:labels, node), values(:data_labels, node), box(node))
        end

        #: (Node node) -> Elements::ChartDataLabel
        def data_label(node)
          deleted = node.value("delete")
          members = {
            delete: deleted && !Utils.false_text?(deleted), text: text(node), number_format: number_format(node), separator: node.child("separator")&.text,
            layout: layout(node), font: font(node)
          }
          part(:ChartDataLabel, members, values(:indexed, node), values(:labels, node), box(node))
        end

        #: (Node node) -> Hash[Symbol, untyped]
        def series_values(node)
          name = node.child("tx")
          categories = node.child("cat") || node.child("xVal")
          amounts = node.child("val") || node.child("yVal")
          sizes = node.child("bubbleSize")
          members = {
            name: reference(name) || name&.child("v")&.text, name_cache: cached(name, "strRef"),
            categories: reference(categories), categories_cache: cached(categories), category_ref_type: (:number if categories&.child("numRef")),
            values: reference(amounts), values_cache: cached_numbers(amounts), bubble_sizes: reference(sizes), bubble_sizes_cache: cached_numbers(sizes),
            marker: marker(node.child("marker")),
            data_points: list(node, "dPt") { |point| part(:ChartDataPoint, values(:data_point, point), box(point), marker: marker(point.child("marker"))) },
            trendlines: list(node, "trendline") { |trendline| trendline(trendline) }, error_bars: list(node, "errBars") { |bars| error_bars(bars) }
          }
          { **values(:series, node), **box(node, ends: true), **members }.compact
        end

        # Returns the reference to the cells of a part of a series, or nil.
        #: (Node? node) -> String?
        def reference(node)
          node&.children&.each { |child| (found = child.child("f")) && (return found.text) }
          nil
        end

        # Returns the values that a reference holds of its cells, each at its place, or nil. A place that would
        # leave more empty ones than the values of the file and MAX_CACHE_GAPS together is ignored, since each
        # takes memory, and one value is enough to ask for any number of them.
        #: (Node? node, ?String? kind) -> Array[String?]?
        def cached(node, kind = nil)
          held = [] #: Array[String?]
          node&.children&.each do |child|
            next if kind && child.name != kind

            (child.child("numCache") || child.child("strCache"))&.each_point do |index, value|
              next if index.nil? || index.negative? || value.nil?

              gap = [index - held.size, 0].max
              next if @cache_gaps + gap > @cache_points + MAX_CACHE_GAPS

              @cache_gaps += gap
              @cache_points += 1
              held[index] = value
            end
          end
          held.freeze if held.any?
        end

        # Returns the values that {#cached} returns, with those that are numbers as numbers.
        #: (Node? node) -> Array[untyped]?
        def cached_numbers(node)
          cached(node)&.map { |value| DslHelpers.cached_number(value) }&.freeze
        end

        #: (Node? node, ?look: bool) -> Elements::ChartMarker?
        def marker(node, look: true)
          filled(:ChartMarker, values(:marker, node), look ? box(node) : XmlBuilder::EMPTY_HASH) if node
        end

        #: (Node node) -> Elements::ChartTrendline
        def trendline(node)
          label = node.child("trendlineLbl")
          label &&= part(:ChartTrendlineLabel, box(label), text: text(label), number_format: number_format(label), layout: layout(label), font: font(label))
          part(:ChartTrendline, values(:trendline, node), name: node.child("name")&.text, label: label, line: line(node.child("spPr")&.child("ln")))
        end

        #: (Node node) -> Elements::ChartErrorBars
        def error_bars(node)
          part(:ChartErrorBars, values(:error_bars, node), box(node), plus: reference(node.child("plus")), minus: reference(node.child("minus")))
        end

        # Returns the horizontal axes and the value axes of the chart. A chart has one horizontal axis here; the second
        # one of a file, which Excel writes along with the secondary value axis, is left out.
        #: (Node plot_area, Array[Node] groups) -> [Array[Node], Array[Node]]
        def axes(plot_area, groups)
          across = groups.filter_map { |group| axis_ids(group).first if XY_TYPES.include?(group.name) }
          plot_area.children.select { |node| %w[catAx dateAx valAx].include?(node.name) }.partition { |node| node.name != "valAx" || across.include?(node.value("axId")) }
        end

        #: (Node? node) -> Elements::ChartAxis?
        def series_axis(node)
          return unless node

          orientation = Elements::Enums.from_xml(:chart_axis_orientation, node.child("scaling")&.value("orientation"))
          part(:ChartAxis, values(:axis, node), values(:axis_skips, node), orientation: orientation)
        end

        #: (Node group) -> Array[String?]
        def axis_ids(group)
          group.all("axId").map { |node| node.attributes["val"] }
        end

        #: (Node? node) -> Elements::ChartAxis?
        def axis(node)
          return unless node

          scaling = node.child("scaling")
          across = node.name != "valAx"
          units = node.child("dispUnits")
          part(
            :ChartAxis, values(:axis, node), values(:axis_scale, node), scaling ? values(:scaling, scaling) : XmlBuilder::EMPTY_HASH,
            across ? values(:category_axis, node) : XmlBuilder::EMPTY_HASH, across ? values(:axis_skips, node) : XmlBuilder::EMPTY_HASH, box(node),
            type: (:date if node.name == "dateAx"), title: title(node.child("title"), overlay: false), number_format: number_format(node), label_rotation: rotation(node.child("txPr")),
            major_gridlines: lines(node.child("majorGridlines")), minor_gridlines: lines(node.child("minorGridlines")), display_units: units && display_units(units), font: font(node)
          )
        end

        #: (Node node) -> Elements::ChartDisplayUnits
        def display_units(node)
          label = node.child("dispUnitsLbl")
          part(:ChartDisplayUnits, values(:display_units, node), label: label && part(:ChartDisplayUnitsLabel, box(label), font: font(label)))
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
