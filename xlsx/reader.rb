# frozen_string_literal: true

module Xlsx
  class SheetInfo
    attr_reader :name, :index, :state, :path

    def initialize(name, index, state, path)
      @name = name
      @index = index
      @state = state
      @path = path
    end

    def hidden?
      @state == "hidden" || @state == "veryHidden"
    end
  end

  class Cell
    attr_reader :ref, :row, :col, :value, :formula, :type, :style, :raw_value

    def initialize(ref, row, col, value, formula, type, style, raw_value)
      @ref = ref
      @row = row
      @col = col
      @value = value
      @formula = formula
      @type = type
      @style = style
      @raw_value = raw_value
    end
  end

  class Reader
    attr_reader :sheets, :date1904

    def initialize(bytes)
      @zip = Zip::Reader.new(bytes)
      @date1904 = false
      @sheets = []
      @shared_strings = nil
      @styles = nil
      load_workbook
    end

    def sheet_names
      @sheets.map(&:name)
    end

    def sheet_info(sheet = 0)
      if sheet.is_a?(Integer)
        info = @sheets[sheet]
        raise SheetNotFoundError, "Sheet index out of range: #{sheet}" if info.nil?

        info
      else
        target = sheet.to_s
        info = @sheets.find { |s| s.name == target }
        raise SheetNotFoundError, "Sheet not found: #{target}" if info.nil?

        info
      end
    end

    def shared_strings
      return @shared_strings unless @shared_strings.nil?

      @shared_strings = parse_shared_strings
    end

    def styles
      return @styles unless @styles.nil?

      styles_path = resolve_workbook_part("xl/styles.xml")
      xml = @zip.exist?(styles_path) ? @zip.read(styles_path) : nil
      @styles = Styles.parse(xml)
    end

    def each_row(sheet = 0, coerce_integers: true, raw: false)
      return enum_for(:each_row, sheet, coerce_integers: coerce_integers, raw: raw) unless block_given?

      info = sheet_info(sheet)
      xml = @zip.read(info.path)
      current_row_idx = -1
      current_row = []
      expected_row = 0

      scan_cells(xml, coerce_integers: coerce_integers, raw: raw) do |cell|
        if cell.row != current_row_idx
          if current_row_idx >= 0
            yield current_row
            expected_row = current_row_idx + 1
          end
          while expected_row < cell.row
            yield []
            expected_row += 1
          end
          current_row_idx = cell.row
          current_row = []
        end

        while current_row.length < cell.col
          current_row << nil
        end
        current_row[cell.col] = cell.value
      end

      yield current_row if current_row_idx >= 0
      self
    end

    def read(sheet = 0, coerce_integers: true, raw: false)
      rows = []
      each_row(sheet, coerce_integers: coerce_integers, raw: raw) do |row|
        rows << row
      end
      rows
    end

    def each_hash(sheet = 0, coerce_integers: true, duplicate_headers: :first)
      return enum_for(:each_hash, sheet, coerce_integers: coerce_integers, duplicate_headers: duplicate_headers) unless block_given?

      headers = nil
      each_row(sheet, coerce_integers: coerce_integers) do |row|
        if headers.nil?
          headers = row.map { |h| h.nil? ? "" : h.to_s }
          next
        end
        h = {}
        i = 0
        while i < headers.length
          key = headers[i]
          val = i < row.length ? row[i] : nil
          if duplicate_headers == :last
            h[key] = val
          else
            h[key] = val unless h.key?(key)
          end
          i += 1
        end
        yield h
      end
      self
    end

    def formulas(sheet = 0)
      result = {}
      each_cell(sheet) do |cell|
        result[cell.ref] = cell.formula unless cell.formula.nil?
      end
      result
    end

    def each_cell(sheet = 0, coerce_integers: true, raw: false, &block)
      return enum_for(:each_cell, sheet, coerce_integers: coerce_integers, raw: raw) unless block_given?

      info = sheet_info(sheet)
      xml = @zip.read(info.path)
      scan_cells(xml, coerce_integers: coerce_integers, raw: raw, &block)
      self
    end

    private

    def resolve_workbook_part(default_path)
      default_path
    end

    def load_workbook
      wb_path = find_workbook_path
      raise ParseError, "Missing workbook XML: #{wb_path}" unless @zip.exist?(wb_path)

      wb_xml = @zip.read(wb_path)
      rels = parse_relationships(rels_path_for(wb_path))
      wb_dir = dirname(wb_path)

      pos = 0
      len = wb_xml.bytesize
      idx = 0
      while pos < len
        lt = wb_xml.index("<", pos)
        break if lt.nil?

        gt = wb_xml.index(">", lt + 1)
        break if gt.nil?

        if wb_xml.getbyte(lt + 1) == 47 || wb_xml.getbyte(lt + 1) == 63 || wb_xml.getbyte(lt + 1) == 33
          pos = gt + 1
          next
        end

        name_end = lt + 1
        while name_end < gt
          c = wb_xml.getbyte(name_end)
          break if c == 32 || c == 9 || c == 10 || c == 13 || c == 47

          name_end += 1
        end
        tag = Xml.strip_ns(wb_xml.byteslice(lt + 1, name_end - lt - 1))

        if tag == "workbookPr"
          attrs = Xml.parse_attrs(wb_xml, name_end, gt)
          @date1904 = (attrs["date1904"] == "1" || attrs["date1904"] == "true")
        elsif tag == "sheet"
          attrs = Xml.parse_attrs(wb_xml, name_end, gt)
          name = attrs["name"] || "Sheet#{idx + 1}"
          state = attrs["state"] || "visible"
          rid = attrs["r:id"] || attrs["id"]
          target = rid ? rels[rid] : nil
          path = target ? resolve_target(wb_dir, target) : "xl/worksheets/sheet#{idx + 1}.xml"
          @sheets << SheetInfo.new(name, idx, state, path)
          idx += 1
        end

        pos = gt + 1
      end
    end

    def find_workbook_path
      if @zip.exist?("_rels/.rels")
        rels = parse_relationships("_rels/.rels")
        rels.each do |_id, target|
          norm = Zip.normalize_name(target)
          return norm if norm.end_with?("workbook.xml")
        end
      end
      "xl/workbook.xml"
    end

    def rels_path_for(path)
      dir = dirname(path)
      base = basename(path)
      dir.empty? ? "_rels/#{base}.rels" : "#{dir}/_rels/#{base}.rels"
    end

    def dirname(path)
      slash = path.rindex("/")
      slash ? path.byteslice(0, slash) : ""
    end

    def basename(path)
      slash = path.rindex("/")
      slash ? path.byteslice(slash + 1, path.bytesize - slash - 1) : path
    end

    def resolve_target(base_dir, target)
      t = target.tr("\\", "/")
      return Zip.normalize_name(t) if t.start_with?("/")

      parts = base_dir.empty? ? [] : base_dir.split("/")
      t.split("/").each do |seg|
        if seg == ".."
          parts.pop
        elsif seg != "." && !seg.empty?
          parts << seg
        end
      end
      parts.join("/")
    end

    def parse_relationships(path)
      rels = {}
      return rels unless @zip.exist?(path)

      xml = @zip.read(path)
      pos = 0
      len = xml.bytesize
      while pos < len
        lt = xml.index("<", pos)
        break if lt.nil?

        gt = xml.index(">", lt + 1)
        break if gt.nil?

        name_end = lt + 1
        while name_end < gt
          c = xml.getbyte(name_end)
          break if c == 32 || c == 9 || c == 10 || c == 13 || c == 47

          name_end += 1
        end
        tag = Xml.strip_ns(xml.byteslice(lt + 1, name_end - lt - 1))
        if tag == "Relationship"
          attrs = Xml.parse_attrs(xml, name_end, gt)
          id = attrs["Id"]
          target = attrs["Target"]
          rels[id] = target if id && target
        end
        pos = gt + 1
      end
      rels
    end

    def parse_shared_strings
      list = []
      return list unless @zip.exist?("xl/sharedStrings.xml")

      xml = @zip.read("xl/sharedStrings.xml")
      pos = 0
      len = xml.bytesize
      while pos < len
        lt = xml.index("<", pos)
        break if lt.nil?

        gt = xml.index(">", lt + 1)
        break if gt.nil?

        name_end = lt + 1
        while name_end < gt
          c = xml.getbyte(name_end)
          break if c == 32 || c == 9 || c == 10 || c == 13 || c == 47

          name_end += 1
        end
        tag = Xml.strip_ns(xml.byteslice(lt + 1, name_end - lt - 1))

        if tag == "si"
          if xml.getbyte(gt - 1) == 47
            list << ""
            pos = gt + 1
          else
            close_pos = find_closing_tag(xml, gt + 1, "si")
            break if close_pos.nil?

            list << Xml.extract_text_runs(xml, gt + 1, close_pos)
            close_gt = xml.index(">", close_pos + 2)
            pos = close_gt ? close_gt + 1 : len
          end
        else
          pos = gt + 1
        end
      end
      list
    end

    def find_closing_tag(xml, from_pos, target_tag)
      pos = from_pos
      len = xml.bytesize
      while pos < len
        lt = xml.index("</", pos)
        return nil if lt.nil?

        gt = xml.index(">", lt + 2)
        return nil if gt.nil?

        name = Xml.strip_ns(xml.byteslice(lt + 2, gt - lt - 2).strip)
        return lt if name == target_tag

        pos = gt + 1
      end
      nil
    end

    def scan_cells(xml, coerce_integers: true, raw: false)
      sd_pos = xml.index("sheetData")
      return if sd_pos.nil?

      pos = xml.index(">", sd_pos)
      return if pos.nil?

      pos += 1
      len = xml.bytesize
      row_idx = -1
      next_col = 0

      while pos < len
        lt = xml.index("<", pos)
        break if lt.nil?

        gt = xml.index(">", lt + 1)
        break if gt.nil?

        if xml.getbyte(lt + 1) == 47
          close_tag = Xml.strip_ns(xml.byteslice(lt + 2, gt - lt - 2).strip)
          break if close_tag == "sheetData"

          pos = gt + 1
          next
        end

        name_end = lt + 1
        while name_end < gt
          c = xml.getbyte(name_end)
          break if c == 32 || c == 9 || c == 10 || c == 13 || c == 47

          name_end += 1
        end
        tag = Xml.strip_ns(xml.byteslice(lt + 1, name_end - lt - 1))

        if tag == "row"
          attrs = Xml.parse_attrs(xml, name_end, gt)
          row_idx = attrs["r"] ? attrs["r"].to_i - 1 : row_idx + 1
          next_col = 0
          pos = gt + 1
        elsif tag == "c"
          attrs = Xml.parse_attrs(xml, name_end, gt)
          ref = attrs["r"]
          if ref
            parsed = CellRef.parse(ref)
            cell_row = parsed[0]
            cell_col = parsed[1]
            row_idx = cell_row if cell_row >= 0
          else
            cell_row = row_idx < 0 ? 0 : row_idx
            cell_col = next_col
            ref = CellRef.format(cell_row, cell_col)
          end
          next_col = cell_col + 1

          cell_type = attrs["t"] || "n"
          style_idx = attrs["s"] ? attrs["s"].to_i : nil

          if xml.getbyte(gt - 1) == 47
            pos = gt + 1
            next
          end

          close_c = find_closing_tag(xml, gt + 1, "c")
          break if close_c.nil?

          raw_val = nil
          formula = nil
          inline_text = nil

          inner_pos = gt + 1
          while inner_pos < close_c
            ilt = xml.index("<", inner_pos)
            break if ilt.nil? || ilt >= close_c

            igt = xml.index(">", ilt + 1)
            break if igt.nil? || igt >= close_c

            if xml.getbyte(ilt + 1) == 47
              inner_pos = igt + 1
              next
            end

            iname_end = ilt + 1
            while iname_end < igt
              ic = xml.getbyte(iname_end)
              break if ic == 32 || ic == 9 || ic == 10 || ic == 13 || ic == 47

              iname_end += 1
            end
            itag = Xml.strip_ns(xml.byteslice(ilt + 1, iname_end - ilt - 1))

            if itag == "v" && xml.getbyte(igt - 1) != 47
              v_close = xml.index("<", igt + 1)
              if v_close && v_close <= close_c
                raw_val = Xml.unescape(xml.byteslice(igt + 1, v_close - igt - 1).force_encoding(Encoding::UTF_8))
                v_gt = xml.index(">", v_close + 1)
                inner_pos = v_gt ? v_gt + 1 : close_c
              else
                inner_pos = igt + 1
              end
            elsif itag == "f" && xml.getbyte(igt - 1) != 47
              f_close = xml.index("<", igt + 1)
              if f_close && f_close <= close_c
                formula = Xml.unescape(xml.byteslice(igt + 1, f_close - igt - 1).force_encoding(Encoding::UTF_8))
                f_gt = xml.index(">", f_close + 1)
                inner_pos = f_gt ? f_gt + 1 : close_c
              else
                inner_pos = igt + 1
              end
            elsif itag == "is" && xml.getbyte(igt - 1) != 47
              is_close = find_closing_tag(xml, igt + 1, "is")
              if is_close && is_close <= close_c
                inline_text = Xml.extract_text_runs(xml, igt + 1, is_close)
                is_gt = xml.index(">", is_close + 2)
                inner_pos = is_gt ? is_gt + 1 : close_c
              else
                inner_pos = igt + 1
              end
            else
              inner_pos = igt + 1
            end
          end

          val = decode_cell_value(cell_type, raw_val, inline_text, style_idx, coerce_integers: coerce_integers, raw: raw)
          if !val.nil? || !formula.nil? || cell_type == "e"
            yield Cell.new(ref, cell_row, cell_col, val, formula, cell_type, style_idx, raw_val)
          end

          close_gt = xml.index(">", close_c + 2)
          pos = close_gt ? close_gt + 1 : len
        else
          pos = gt + 1
        end
      end
    end

    def decode_cell_value(cell_type, raw_val, inline_text, style_idx, coerce_integers:, raw:)
      if cell_type == "s"
        return nil if raw_val.nil?

        shared_strings[raw_val.to_i]
      elsif cell_type == "inlineStr"
        inline_text
      elsif cell_type == "str"
        raw_val.nil? ? "" : Xml.decode_ooxml_escapes(raw_val)
      elsif cell_type == "b"
        return nil if raw_val.nil?

        raw_val == "1" || raw_val == "true"
      elsif cell_type == "e"
        raw_val
      else
        return nil if raw_val.nil? || raw_val.empty?
        return raw_val if raw

        if !style_idx.nil? && styles.date_style?(style_idx)
          Styles.serial_to_date_or_time(raw_val.to_f, date1904: @date1904)
        else
          parse_number(raw_val, coerce_integers: coerce_integers)
        end
      end
    end

    def parse_number(raw_val, coerce_integers:)
      if coerce_integers && integer_literal?(raw_val)
        return raw_val.to_i
      end

      f = raw_val.to_f
      if coerce_integers && f.finite?
        i = f.to_i
        return i if i.to_f == f && f.abs <= 9_007_199_254_740_992.0
      end
      f
    end

    def integer_literal?(s)
      len = s.bytesize
      return false if len == 0

      i = 0
      first = s.getbyte(0)
      if first == 45 || first == 43
        return false if len == 1

        i = 1
      end
      while i < len
        b = s.getbyte(i)
        return false if b < 48 || b > 57

        i += 1
      end
      true
    end
  end
end
