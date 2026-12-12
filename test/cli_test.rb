# frozen_string_literal: true

require "xlsx"
require "xlsx/cli"
require "stringio"
require "tmpdir"

def assert(cond, msg)
  raise "FAIL: #{msg}" unless cond
end

dir = Dir.tmpdir
path_a = File.join(dir, "spinel_xlsx_cli_a_#{Process.pid}.xlsx")
path_b = File.join(dir, "spinel_xlsx_cli_b_#{Process.pid}.xlsx")
path_audit = File.join(dir, "spinel_xlsx_cli_audit_#{Process.pid}.xlsx")

begin
  Xlsx.write(path_a) do |wb|
    wb.add_sheet("Sales") do |s|
      s.add_row(["item", "qty", "total"])
      s.add_row(["apple", 2, Xlsx.formula("=B2*100")])
      s.add_row(["orange", 5, 500])
    end
  end

  Xlsx.write(path_b) do |wb|
    wb.add_sheet("Sales") do |s|
      s.add_row(["item", "qty", "total"])
      s.add_row(["apple", 3, Xlsx.formula("=B2*100")])
      s.add_row(["orange", 5, 500])
    end
  end

  out = StringIO.new
  err = StringIO.new
  code = Xlsx::CLI.run(["inspect", path_a, "--rows", "2"], out: out, err: err)
  assert(code == 0, "inspect exit 0")
  assert(out.string.include?("Sales (visible) 3x3"), "inspect sheet summary")
  assert(out.string.include?("formulas=1"), "inspect formula count")
  puts "cli_inspect: ok"

  out = StringIO.new
  code = Xlsx::CLI.run(["diff", path_a, path_b], out: out, err: err)
  assert(code == 1, "diff exit 1 when different")
  assert(out.string.include?("~ [Sales] B2: 2 -> 3"), "diff detects B2 change")
  puts "cli_diff: ok"

  out = StringIO.new
  code = Xlsx::CLI.run(["diff", path_a, path_a], out: out, err: err)
  assert(code == 0 && out.string.empty?, "diff identical exit 0")

  out = StringIO.new
  code = Xlsx::CLI.run(["textconv", path_a], out: out, err: err)
  assert(code == 0 && out.string.include?("C2\t=B2*100"), "textconv formula line")
  puts "cli_textconv: ok"

  out = StringIO.new
  code = Xlsx::CLI.run(["convert", path_a, "--format", "csv"], out: out, err: err)
  assert(code == 0 && out.string.include?("item,qty,total"), "convert csv")

  out = StringIO.new
  code = Xlsx::CLI.run(["convert", path_a, "--format", "json"], out: out, err: err)
  assert(code == 0 && out.string.include?('"item":"apple"'), "convert json")

  out = StringIO.new
  code = Xlsx::CLI.run(["convert", path_a, "--format", "jsonl"], out: out, err: err)
  assert(code == 0 && out.string.lines.length == 2, "convert jsonl")

  out = StringIO.new
  code = Xlsx::CLI.run(["convert", path_a, "--format", "md"], out: out, err: err)
  assert(code == 0 && out.string.include?("| item | qty | total |"), "convert md")
  puts "cli_convert: ok"

  zip = Xlsx::Zip::Writer.new
  zip.add_entry("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
  zip.add_entry("_rels/.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
  zip.add_entry("xl/workbook.xml", '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Hidden" sheetId="2" state="hidden" r:id="rId2"/></sheets></workbook>')
  zip.add_entry("xl/_rels/workbook.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>')
  zip.add_entry("xl/worksheets/sheet1.xml", '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>id</t></is></c><c r="B1" t="inlineStr"><is><t>val</t></is></c></row><row r="2"><c r="A2"><v>9007199254740993</v></c><c r="B2" t="e"><f>1/0</f><v>#DIV/0!</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>oops</t></is></c><c r="B3"><v>10</v></c></row></sheetData></worksheet>')
  zip.add_entry("xl/worksheets/sheet2.xml", '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>')
  File.binwrite(path_audit, zip.finish)

  out = StringIO.new
  code = Xlsx::CLI.run(["audit", path_audit], out: out, err: err)
  assert(code == 1, "audit exit 1 when issues found")
  assert(out.string.include?("hidden_sheet"), "audit hidden_sheet")
  assert(out.string.include?("formula_error"), "audit formula_error")
  assert(out.string.include?("precision_loss"), "audit precision_loss")
  assert(out.string.include?("mixed_column_types"), "audit mixed_column_types")
  puts "cli_audit: ok"
ensure
  File.delete(path_a) if File.exist?(path_a)
  File.delete(path_b) if File.exist?(path_b)
  File.delete(path_audit) if File.exist?(path_audit)
end
