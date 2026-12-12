# frozen_string_literal: true

require "xlsx"

rows_count = (ARGV[0] || "5000").to_i
cols_count = (ARGV[1] || "10").to_i

t0 = Process.clock_gettime(Process::CLOCK_MONOTONIC)
bytes = Xlsx.to_bytes do |wb|
  wb.add_sheet("Bench") do |s|
    r = 0
    while r < rows_count
      row = [
        r,
        "item_#{r}",
        r * 1.25,
        (r % 2 == 0),
        "category_#{r % 10}",
        r * 100,
        "note for row #{r}",
        r + 0.5,
        "JP_#{r}",
        r * 3
      ]
      s.add_row(row.first(cols_count))
      r += 1
    end
  end
end
t1 = Process.clock_gettime(Process::CLOCK_MONOTONIC)

read_rows = 0
Xlsx.open_bytes(bytes) do |reader|
  reader.each_row(0) do |_row|
    read_rows += 1
  end
end
t2 = Process.clock_gettime(Process::CLOCK_MONOTONIC)

write_ms = ((t1 - t0) * 1000.0).round(2)
read_ms = ((t2 - t1) * 1000.0).round(2)
puts "rows=#{read_rows} cols=#{cols_count} bytes=#{bytes.bytesize} write_ms=#{write_ms} read_ms=#{read_ms}"
