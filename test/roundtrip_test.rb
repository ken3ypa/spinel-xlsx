# frozen_string_literal: true

require "xlsx"
require "tmpdir"

def assert(cond, msg)
  raise "FAIL: #{msg}" unless cond
end

def assert_raises(klass, msg)
  yield
  raise "FAIL: #{msg} (no exception raised)"
rescue klass
  true
end

bytes = Xlsx.to_bytes do |wb|
  wb.add_sheet("Types") do |s|
    s.add_row(["label", "int", "float", "bool", "date", "time", "formula"])
    s.add_row([
      "Hello <Spinel> & \"Ruby\"",
      42,
      3.14,
      true,
      Date.new(2026, 12, 12),
      Time.utc(2026, 12, 12, 15, 30, 45),
      Xlsx.formula("=SUM(B2:B3)")
    ])
    s.add_row([
      "日本語と改行\nテスト",
      -100,
      0.5,
      false,
      Date.new(1900, 1, 1),
      nil,
      nil
    ])
    s.add_row([
      "_x0041_",
      9_007_199_254_740_993,
      nil,
      nil,
      Date.new(1900, 2, 28),
      Date.new(1900, 3, 1),
      nil
    ])
    s.add_row(["_x000D_", "a\rb", "  padded  "])
  end

  wb.add_sheet("Hashes") do |s|
    s.add_row(["id", "name", "id"])
    s.add_row([1, "alice", 10])
    s.add_row([2, "bob", 20])
  end
end

Xlsx.open_bytes(bytes) do |r|
  assert(r.sheet_names == ["Types", "Hashes"], "sheet_names")
  rows = r.read("Types")
  assert(rows.length == 5, "row count")
  assert(rows[1][0] == "Hello <Spinel> & \"Ruby\"", "xml entities")
  assert(rows[1][1] == 42, "positive int")
  assert((rows[1][2] - 3.14).abs < 1e-9, "float")
  assert(rows[1][3] == true, "bool true")
  assert(rows[1][4] == Date.new(2026, 12, 12), "date 2026-12-12")
  t = rows[1][5]
  assert(t.is_a?(Time) && t.year == 2026 && t.hour == 15 && t.min == 30 && t.sec == 45, "time utc")
  assert(rows[2][0] == "日本語と改行\nテスト", "utf8 newline")
  assert(rows[2][1] == -100, "negative int")
  assert(rows[2][3] == false, "bool false")
  assert(rows[2][4] == Date.new(1900, 1, 1), "1900-01-01 pre-leap")
  assert(rows[3][0] == "_x0041_", "literal _x0041_ roundtrip")
  assert(rows[3][1] == 9_007_199_254_740_993, "large int > 2^53")
  assert(rows[3][4] == Date.new(1900, 2, 28), "1900-02-28")
  assert(rows[3][5] == Date.new(1900, 3, 1), "1900-03-01")
  assert(rows[4][0] == "_x000D_", "literal _x000D_ roundtrip")
  assert(rows[4][1] == "a\rb", "CR roundtrip")
  assert(rows[4][2] == "  padded  ", "xml:space preserve")

  f = r.formulas("Types")
  assert(f["G2"] == "SUM(B2:B3)", "formula G2")

  float_rows = r.read("Types", coerce_integers: false)
  assert(float_rows[1][1].is_a?(Float) && float_rows[1][1] == 42.0, "coerce_integers false")

  first_hashes = r.each_hash("Hashes", duplicate_headers: :first).to_a
  assert(first_hashes[0]["id"] == 1 && first_hashes[0]["name"] == "alice", "dup headers first")

  last_hashes = r.each_hash("Hashes", duplicate_headers: :last).to_a
  assert(last_hashes[0]["id"] == 10 && last_hashes[1]["id"] == 20, "dup headers last")

  assert_raises(Xlsx::SheetNotFoundError, "missing sheet name") { r.read("NoSuch") }
  assert_raises(Xlsx::SheetNotFoundError, "missing sheet idx") { r.read(99) }
end
puts "roundtrip_types: ok"

tmp_path = File.join(Dir.tmpdir, "spinel_xlsx_test_#{Process.pid}.xlsx")
begin
  n = Xlsx.write(tmp_path) do |wb|
    wb.add_sheet("Disk") { |s| s.add_row(["k", "v"]); s.add_row(["a", 123]) }
  end
  assert(n > 0, "file written")
  assert(Xlsx.sheet_names(tmp_path) == ["Disk"], "file sheet_names")
  assert(Xlsx.read(tmp_path) == [["k", "v"], ["a", 123]], "file read")
ensure
  File.delete(tmp_path) if File.exist?(tmp_path)
end
puts "file_io: ok"
