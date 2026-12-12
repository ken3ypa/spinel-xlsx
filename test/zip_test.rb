# frozen_string_literal: true

require "xlsx"

def assert(cond, msg)
  raise "FAIL: #{msg}" unless cond
end

def assert_raises(klass, msg)
  yield
  raise "FAIL: #{msg} (no exception raised)"
rescue klass
  true
end

w = Xlsx::Zip::Writer.new
w.add_entry("hello.txt", "Hello, Spinel!" * 20, compress: true)
w.add_entry("empty.txt", "", compress: true)
w.add_entry("stored.txt", "tiny", compress: false)
w.add_entry("/nested\\日本語.txt", "こんにちは世界".b, compress: true)
bytes = w.finish

r = Xlsx::Zip::Reader.new(bytes)
assert(r.names.length == 4, "entry count")
assert(r.exist?("hello.txt"), "exist hello.txt")
assert(r.exist?("nested/日本語.txt"), "normalized UTF-8 name")
assert(r.read("hello.txt") == ("Hello, Spinel!" * 20).b, "deflate payload")
assert(r.read("empty.txt") == "".b, "empty payload")
assert(r.read("stored.txt") == "tiny".b, "stored payload")
assert(r.read("nested/日本語.txt").force_encoding("UTF-8") == "こんにちは世界", "utf8 payload")
puts "zip_roundtrip: ok"

comment = "zip comment test".b
with_comment = bytes.byteslice(0, bytes.bytesize - 2) + Xlsx::Zip.pack_u16(comment.bytesize) + comment
rc = Xlsx::Zip::Reader.new(with_comment)
assert(rc.read("stored.txt") == "tiny".b, "eocd with comment")
puts "zip_comment: ok"

bad_crc = bytes.dup
idx = bad_crc.index("tiny".b)
bad_crc.setbyte(idx, 88)
rb = Xlsx::Zip::Reader.new(bad_crc)
assert_raises(Xlsx::ZipError, "crc mismatch") { rb.read("stored.txt") }
assert_raises(Xlsx::ZipError, "missing entry") { r.read("nope.txt") }
assert_raises(Xlsx::ZipError, "too small") { Xlsx::Zip::Reader.new("PK") }
assert_raises(Xlsx::ZipError, "not a zip") { Xlsx::Zip::Reader.new("x" * 64) }
puts "zip_errors: ok"
