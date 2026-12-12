# frozen_string_literal: true

module Xlsx
  module Xml
    HEX_DIGITS = "0123456789ABCDEF"

    module_function

    def escape(str)
      s = str.to_s
      return s unless s.include?("&") || s.include?("<") || s.include?(">") || s.include?("\"") || s.include?("'")

      out = +""
      i = 0
      len = s.bytesize
      while i < len
        b = s.getbyte(i)
        if b == 38
          out << "&amp;"
        elsif b == 60
          out << "&lt;"
        elsif b == 62
          out << "&gt;"
        elsif b == 34
          out << "&quot;"
        elsif b == 39
          out << "&apos;"
        else
          out << s.byteslice(i, 1)
        end
        i += 1
      end
      out.force_encoding(Encoding::UTF_8)
    end

    def unescape(str)
      return str unless str.include?("&")

      out = +"".b
      i = 0
      len = str.bytesize
      while i < len
        amp = str.index("&", i)
        if amp.nil?
          out << str.byteslice(i, len - i)
          break
        end
        out << str.byteslice(i, amp - i) if amp > i
        semi = str.index(";", amp + 1)
        if semi.nil? || semi - amp > 12
          out << "&"
          i = amp + 1
          next
        end
        ent = str.byteslice(amp + 1, semi - amp - 1)
        if ent == "amp"
          out << "&"
        elsif ent == "lt"
          out << "<"
        elsif ent == "gt"
          out << ">"
        elsif ent == "quot"
          out << "\""
        elsif ent == "apos"
          out << "'"
        elsif ent.start_with?("#x") || ent.start_with?("#X")
          cp = ent.byteslice(2, ent.bytesize - 2).to_i(16)
          out << encode_utf8(cp)
        elsif ent.start_with?("#")
          cp = ent.byteslice(1, ent.bytesize - 1).to_i(10)
          out << encode_utf8(cp)
        else
          out << str.byteslice(amp, semi - amp + 1)
        end
        i = semi + 1
      end
      out.force_encoding(Encoding::UTF_8)
    end

    def encode_utf8(cp)
      if cp < 0x80
        cp.chr
      elsif cp < 0x800
        s = +"".b
        s << (0xc0 | (cp >> 6))
        s << (0x80 | (cp & 0x3f))
        s
      elsif cp < 0x10000
        s = +"".b
        s << (0xe0 | (cp >> 12))
        s << (0x80 | ((cp >> 6) & 0x3f))
        s << (0x80 | (cp & 0x3f))
        s
      elsif cp <= 0x10ffff
        s = +"".b
        s << (0xf0 | (cp >> 18))
        s << (0x80 | ((cp >> 12) & 0x3f))
        s << (0x80 | ((cp >> 6) & 0x3f))
        s << (0x80 | (cp & 0x3f))
        s
      else
        "".b
      end
    end

    def hex_val(b)
      if b >= 48 && b <= 57
        b - 48
      elsif b >= 65 && b <= 70
        b - 55
      elsif b >= 97 && b <= 102
        b - 87
      else
        -1
      end
    end

    def match_ooxml_escape?(str, pos)
      return false if pos + 7 > str.bytesize
      return false unless str.getbyte(pos) == 95 && str.getbyte(pos + 1) == 120 && str.getbyte(pos + 6) == 95

      hex_val(str.getbyte(pos + 2)) >= 0 &&
        hex_val(str.getbyte(pos + 3)) >= 0 &&
        hex_val(str.getbyte(pos + 4)) >= 0 &&
        hex_val(str.getbyte(pos + 5)) >= 0
    end

    def decode_ooxml_escapes(str)
      return str unless str.include?("_x")

      out = +"".b
      i = 0
      len = str.bytesize
      while i < len
        if match_ooxml_escape?(str, i)
          cp = (hex_val(str.getbyte(i + 2)) << 12) |
               (hex_val(str.getbyte(i + 3)) << 8) |
               (hex_val(str.getbyte(i + 4)) << 4) |
               hex_val(str.getbyte(i + 5))
          out << encode_utf8(cp)
          i += 7
        else
          out << str.byteslice(i, 1)
          i += 1
        end
      end
      out.force_encoding(Encoding::UTF_8)
    end

    def encode_ooxml_escapes(str)
      s = str.to_s
      needs = false
      i = 0
      len = s.bytesize
      while i < len
        b = s.getbyte(i)
        if b < 0x20 && b != 0x09 && b != 0x0a
          needs = true
          break
        elsif b == 95 && match_ooxml_escape?(s, i)
          needs = true
          break
        end
        i += 1
      end
      return s unless needs

      out = +"".b
      i = 0
      while i < len
        b = s.getbyte(i)
        if b < 0x20 && b != 0x09 && b != 0x0a
          out << "_x00"
          out << HEX_DIGITS.getbyte((b >> 4) & 0xf)
          out << HEX_DIGITS.getbyte(b & 0xf)
          out << "_"
          i += 1
        elsif b == 95 && match_ooxml_escape?(s, i)
          out << "_x005F_"
          i += 1
        else
          out << s.byteslice(i, 1)
          i += 1
        end
      end
      out.force_encoding(Encoding::UTF_8)
    end

    def strip_ns(name)
      colon = name.index(":")
      colon ? name.byteslice(colon + 1, name.bytesize - colon - 1) : name
    end

    def parse_attrs(xml, pos, limit)
      attrs = {}
      i = pos
      while i < limit
        b = xml.getbyte(i)
        if b == 32 || b == 9 || b == 10 || b == 13 || b == 47
          i += 1
          next
        end
        name_start = i
        while i < limit
          c = xml.getbyte(i)
          break if c == 61 || c == 32 || c == 9 || c == 10 || c == 13 || c == 47

          i += 1
        end
        name = xml.byteslice(name_start, i - name_start)
        while i < limit && (xml.getbyte(i) == 32 || xml.getbyte(i) == 9)
          i += 1
        end
        break if i >= limit || xml.getbyte(i) != 61

        i += 1
        while i < limit && (xml.getbyte(i) == 32 || xml.getbyte(i) == 9)
          i += 1
        end
        break if i >= limit

        quote = xml.getbyte(i)
        break unless quote == 34 || quote == 39

        i += 1
        val_start = i
        while i < limit && xml.getbyte(i) != quote
          i += 1
        end
        val = xml.byteslice(val_start, i - val_start).force_encoding(Encoding::UTF_8)
        attrs[name] = unescape(val)
        i += 1
      end
      attrs
    end

    def extract_text_runs(xml, start_pos, end_pos)
      out = +""
      pos = start_pos
      while pos < end_pos
        lt = xml.index("<", pos)
        break if lt.nil? || lt >= end_pos

        gt = xml.index(">", lt + 1)
        break if gt.nil? || gt >= end_pos

        tag_end = lt + 1
        while tag_end < gt
          c = xml.getbyte(tag_end)
          break if c == 32 || c == 9 || c == 10 || c == 13 || c == 47

          tag_end += 1
        end
        raw_tag = xml.byteslice(lt + 1, tag_end - lt - 1)
        tag = strip_ns(raw_tag)

        if tag == "t" && xml.getbyte(gt - 1) != 47
          close_lt = xml.index("<", gt + 1)
          break if close_lt.nil? || close_lt > end_pos

          chunk = xml.byteslice(gt + 1, close_lt - gt - 1).force_encoding(Encoding::UTF_8)
          out << unescape(chunk)
          close_gt = xml.index(">", close_lt + 1)
          pos = close_gt ? close_gt + 1 : end_pos
        else
          pos = gt + 1
        end
      end
      decode_ooxml_escapes(out)
    end
  end
end
