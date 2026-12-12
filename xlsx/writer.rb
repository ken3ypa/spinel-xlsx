# frozen_string_literal: true

require "date"
require "time"

module Xlsx
  class SheetWriter
    attr_reader :name

    def initialize(name)
      @name = name.to_s
      @rows_xml = +""
      @row_num = 0
    end

    def add_row(values)
      @row_num += 1
      @rows_xml << "<row r=\"#{@row_num}\">"
      col_idx = 0
      values.each do |val|
        unless val.nil?
          ref = CellRef.format(@row_num - 1, col_idx)
          write_cell(ref, val)
        end
        col_idx += 1
      end
      @rows_xml << "</row>"
      self
    end

    def to_xml
      out = +'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      out << '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
      out << "<sheetData>"
      out << @rows_xml
      out << "</sheetData></worksheet>"
      out
    end

    private

    def write_cell(ref, val)
      if val.is_a?(Formula)
        @rows_xml << "<c r=\"#{ref}\"><f>#{Xml.escape(val.expression)}</f></c>"
      elsif val.is_a?(Integer)
        @rows_xml << "<c r=\"#{ref}\"><v>#{val}</v></c>"
      elsif val.is_a?(Float)
        if val.nan? || val.infinite?
          @rows_xml << "<c r=\"#{ref}\" t=\"e\"><v>#NUM!</v></c>"
        else
          @rows_xml << "<c r=\"#{ref}\"><v>#{val}</v></c>"
        end
      elsif val == true
        @rows_xml << "<c r=\"#{ref}\" t=\"b\"><v>1</v></c>"
      elsif val == false
        @rows_xml << "<c r=\"#{ref}\" t=\"b\"><v>0</v></c>"
      elsif val.is_a?(Time)
        serial = Styles.time_to_serial(val)
        @rows_xml << "<c r=\"#{ref}\" s=\"2\"><v>#{serial}</v></c>"
      elsif val.is_a?(Date)
        serial = Styles.date_to_serial(val)
        @rows_xml << "<c r=\"#{ref}\" s=\"1\"><v>#{serial}</v></c>"
      else
        encoded = Xml.escape(Xml.encode_ooxml_escapes(val.to_s))
        @rows_xml << "<c r=\"#{ref}\" t=\"inlineStr\"><is><t xml:space=\"preserve\">#{encoded}</t></is></c>"
      end
    end
  end

  class Writer
    def initialize
      @sheets = []
    end

    def add_sheet(name)
      sheet = SheetWriter.new(name)
      @sheets << sheet
      yield sheet if block_given?
      sheet
    end

    def to_bytes
      @sheets << SheetWriter.new("Sheet1") if @sheets.empty?

      zip = Zip::Writer.new
      zip.add_entry("[Content_Types].xml", content_types_xml)
      zip.add_entry("_rels/.rels", root_rels_xml)
      zip.add_entry("xl/workbook.xml", workbook_xml)
      zip.add_entry("xl/_rels/workbook.xml.rels", workbook_rels_xml)
      zip.add_entry("xl/styles.xml", styles_xml)

      i = 0
      while i < @sheets.length
        zip.add_entry("xl/worksheets/sheet#{i + 1}.xml", @sheets[i].to_xml)
        i += 1
      end

      zip.finish
    end

    private

    def content_types_xml
      out = +'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      out << '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      out << '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      out << '<Default Extension="xml" ContentType="application/xml"/>'
      out << '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      out << '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
      i = 0
      while i < @sheets.length
        out << "<Override PartName=\"/xl/worksheets/sheet#{i + 1}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
        i += 1
      end
      out << "</Types>"
      out
    end

    def root_rels_xml
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' \
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' \
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' \
        "</Relationships>"
    end

    def workbook_xml
      out = +'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      out << '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
      out << 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
      i = 0
      while i < @sheets.length
        name = Xml.escape(@sheets[i].name)
        out << "<sheet name=\"#{name}\" sheetId=\"#{i + 1}\" r:id=\"rId#{i + 1}\"/>"
        i += 1
      end
      out << "</sheets></workbook>"
      out
    end

    def workbook_rels_xml
      out = +'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      out << '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      i = 0
      while i < @sheets.length
        out << "<Relationship Id=\"rId#{i + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet#{i + 1}.xml\"/>"
        i += 1
      end
      out << "<Relationship Id=\"rId#{@sheets.length + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
      out << "</Relationships>"
      out
    end

    def styles_xml
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' \
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' \
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' \
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' \
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' \
        '<cellXfs count="3">' \
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' \
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
        '<xf numFmtId="22" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' \
        "</cellXfs>" \
        "</styleSheet>"
    end
  end
end
