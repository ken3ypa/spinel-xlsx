# frozen_string_literal: true

require "xlsx"

def assert(cond, msg)
  raise "FAIL: #{msg}" unless cond
end

zip = Xlsx::Zip::Writer.new
zip.add_entry("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
zip.add_entry("_rels/.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/xl/workbook.xml"/></Relationships>')
zip.add_entry("xl/workbook.xml",
  '<?xml version="1.0" encoding="UTF-8"?>' \
  '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' \
  '<workbookPr date1904="1"/>' \
  '<sheets>' \
  '<sheet name="Main" sheetId="1" r:id="rId1"/>' \
  '<sheet name="Secret" sheetId="2" state="hidden" r:id="rId2"/>' \
  '</sheets></workbook>'
)
zip.add_entry("xl/_rels/workbook.xml.rels",
  '<?xml version="1.0" encoding="UTF-8"?>' \
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' \
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' \
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet2.xml"/>' \
  '</Relationships>'
)
zip.add_entry("xl/sharedStrings.xml",
  '<?xml version="1.0" encoding="UTF-8"?>' \
  '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">' \
  '<si><t>Plain</t></si>' \
  '<si><r><t>Rich </t></r><r><t>Text_x000D_</t></r></si>' \
  '<si><t>FormulaStr</t></si>' \
  '</sst>'
)
zip.add_entry("xl/styles.xml",
  '<?xml version="1.0" encoding="UTF-8"?>' \
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
  '<numFmts count="2">' \
  '<numFmt numFmtId="164" formatCode="yyyy&quot;年&quot;mm&quot;月&quot;dd&quot;日&quot;"/>' \
  '<numFmt numFmtId="165" formatCode="&quot;USD&quot; #,##0.00"/>' \
  '</numFmts>' \
  '<cellXfs count="3">' \
  '<xf numFmtId="0"/>' \
  '<xf numFmtId="164"/>' \
  '<xf numFmtId="165"/>' \
  '</cellXfs></styleSheet>'
)
zip.add_entry("xl/worksheets/sheet1.xml",
  '<?xml version="1.0" encoding="UTF-8"?>' \
  '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
  '<x:sheetData>' \
  '<x:row r="1">' \
  '<x:c r="A1" t="s"><x:v>0</x:v></x:c>' \
  '<x:c r="C1" t="s"><x:v>1</x:v></x:c>' \
  '<x:c r="AA1" s="1"><x:v>1</x:v></x:c>' \
  '</x:row>' \
  '<x:row r="3">' \
  '<x:c r="A3" s="2"><x:v>1234.5</x:v></x:c>' \
  '<x:c r="B3" t="str"><x:f>CONCAT("a","b")</x:f><x:v>ab</x:v></x:c>' \
  '<x:c r="C3" t="e"><x:f>1/0</x:f><x:v>#DIV/0!</x:v></x:c>' \
  '</x:row>' \
  '</x:sheetData></x:worksheet>'
)
zip.add_entry("xl/worksheets/sheet2.xml",
  '<?xml version="1.0" encoding="UTF-8"?>' \
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' \
  '<sheetData><row r="1"><c r="A1"><v>99</v></c></row></sheetData></worksheet>'
)

bytes = zip.finish

Xlsx.open_bytes(bytes) do |r|
  assert(r.date1904 == true, "date1904 flag")
  assert(r.sheets[0].hidden? == false, "Main visible")
  assert(r.sheets[1].hidden? == true, "Secret hidden")

  rows = r.read("Main")
  assert(rows.length == 3, "sparse rows expanded")
  assert(rows[0][0] == "Plain", "shared string 0")
  assert(rows[0][1].nil?, "sparse col B1 nil")
  assert(rows[0][2] == "Rich Text\r", "rich text + _x000D_")
  assert(rows[0][26] == Date.new(1904, 1, 2), "AA1 custom date + date1904")
  assert(rows[1] == [], "sparse row 2 empty")
  assert((rows[2][0] - 1234.5).abs < 1e-9, "quoted USD format is numeric not date")
  assert(rows[2][1] == "ab", "formula string cached value")
  assert(rows[2][2] == "#DIV/0!", "formula error value")

  f = r.formulas("Main")
  assert(f["B3"] == 'CONCAT("a","b")', "formula B3")
  assert(f["C3"] == "1/0", "formula C3")

  assert(r.read("Secret") == [[99]], "hidden sheet absolute target")
end
puts "ooxml_edge: ok"
