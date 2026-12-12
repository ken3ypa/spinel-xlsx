# frozen_string_literal: true

require "date"
require "time"

module Xlsx
  class Styles
    BUILTIN_DATE_IDS = {
      14 => true, 15 => true, 16 => true, 17 => true, 18 => true,
      19 => true, 20 => true, 21 => true, 22 => true,
      27 => true, 28 => true, 29 => true, 30 => true, 31 => true,
      32 => true, 33 => true, 34 => true, 35 => true, 36 => true,
      45 => true, 46 => true, 47 => true,
      50 => true, 51 => true, 52 => true, 53 => true, 54 => true,
      55 => true, 56 => true, 57 => true, 58 => true
    }

    EPOCH_1900 = Date.new(1899, 12, 30)
    EPOCH_1900_PRE_LEAP = Date.new(1899, 12, 31)
    EPOCH_1904 = Date.new(1904, 1, 1)

    def self.parse(xml)
      return new([], {}) if xml.nil? || xml.empty?

      custom_formats = {}
      cell_xfs = []
      in_cell_xfs = false
      pos = 0
      len = xml.bytesize

      while pos < len
        lt = xml.index("<", pos)
        break if lt.nil?

        gt = xml.index(">", lt + 1)
        break if gt.nil?

        if xml.getbyte(lt + 1) == 47
          close_name = Xml.strip_ns(xml.byteslice(lt + 2, gt - lt - 2).strip)
          in_cell_xfs = false if close_name == "cellXfs"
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

        if tag == "numFmt"
          attrs = Xml.parse_attrs(xml, name_end, gt)
          id_s = attrs["numFmtId"]
          code = attrs["formatCode"]
          custom_formats[id_s.to_i] = code if id_s && code
        elsif tag == "cellXfs"
          in_cell_xfs = xml.getbyte(gt - 1) != 47
        elsif tag == "xf" && in_cell_xfs
          attrs = Xml.parse_attrs(xml, name_end, gt)
          cell_xfs << (attrs["numFmtId"] ? attrs["numFmtId"].to_i : 0)
        end

        pos = gt + 1
      end

      new(cell_xfs, custom_formats)
    end

    def self.date_format_code?(code)
      return false if code.nil? || code.empty?

      i = 0
      len = code.bytesize
      in_quote = false
      while i < len
        b = code.getbyte(i)
        if in_quote
          in_quote = false if b == 34
          i += 1
          next
        end

        if b == 34
          in_quote = true
          i += 1
        elsif b == 92
          i += 2
        elsif b == 95
          i += 2
        elsif b == 91
          close_b = code.index("]", i + 1)
          break if close_b.nil?

          inner = code.byteslice(i + 1, close_b - i - 1).downcase
          return true if inner == "h" || inner == "hh" || inner == "m" || inner == "mm" || inner == "s" || inner == "ss"

          i = close_b + 1
        else
          c = (b >= 65 && b <= 90) ? (b + 32) : b
          return true if c == 121 || c == 100 || c == 104 || c == 115 || c == 109

          i += 1
        end
      end
      false
    end

    def self.serial_to_date_or_time(serial, date1904: false)
      days = serial.floor
      frac = serial - days

      date =
        if date1904
          EPOCH_1904 + days
        elsif days == 60
          Date.new(1900, 2, 28)
        elsif days < 60
          EPOCH_1900_PRE_LEAP + days
        else
          EPOCH_1900 + days
        end

      return date if frac.abs < 1e-12

      total_usec = (frac * 86_400_000_000.0).round
      if total_usec >= 86_400_000_000
        date = date + 1
        total_usec -= 86_400_000_000
      end
      total_sec = total_usec / 1_000_000
      usec = total_usec % 1_000_000
      hour = total_sec / 3600
      min = (total_sec % 3600) / 60
      sec = total_sec % 60
      Time.utc(date.year, date.month, date.day, hour, min, sec, usec)
    end

    def self.date_to_serial(date)
      days = (date - EPOCH_1900).to_i
      days < 61 ? days - 1 : days
    end

    def self.time_to_serial(time)
      t = time.utc
      d = Date.new(t.year, t.month, t.day)
      base = date_to_serial(d).to_f
      frac = (t.hour * 3600.0 + t.min * 60.0 + t.sec + t.usec / 1_000_000.0) / 86_400.0
      base + frac
    end

    def initialize(cell_xfs, custom_formats)
      @cell_xfs = cell_xfs
      @date_num_fmts = {}
      custom_formats.each do |id, code|
        @date_num_fmts[id] = Styles.date_format_code?(code)
      end
    end

    def date_style?(style_idx)
      return false if style_idx.nil? || style_idx < 0 || style_idx >= @cell_xfs.length

      fmt_id = @cell_xfs[style_idx]
      return true if BUILTIN_DATE_IDS[fmt_id]

      @date_num_fmts[fmt_id] == true
    end
  end
end
