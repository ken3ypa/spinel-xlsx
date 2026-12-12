# frozen_string_literal: true

require_relative "xlsx/version"
require_relative "xlsx/error"
require_relative "xlsx/zip"
require_relative "xlsx/cell_ref"
require_relative "xlsx/xml"
require_relative "xlsx/styles"
require_relative "xlsx/reader"
require_relative "xlsx/writer"

module Xlsx
  def self.formula(expression)
    Formula.new(expression)
  end

  def self.open(path)
    reader = Reader.new(File.binread(path))
    block_given? ? yield(reader) : reader
  end

  def self.open_bytes(bytes)
    reader = Reader.new(bytes)
    block_given? ? yield(reader) : reader
  end

  def self.read(path, sheet = 0, coerce_integers: true, raw: false)
    open(path) { |r| r.read(sheet, coerce_integers: coerce_integers, raw: raw) }
  end

  def self.each_row(path, sheet = 0, coerce_integers: true, raw: false, &block)
    open(path) { |r| r.each_row(sheet, coerce_integers: coerce_integers, raw: raw, &block) }
  end

  def self.each_hash(path, sheet = 0, coerce_integers: true, duplicate_headers: :first, &block)
    open(path) { |r| r.each_hash(sheet, coerce_integers: coerce_integers, duplicate_headers: duplicate_headers, &block) }
  end

  def self.sheet_names(path)
    open(path, &:sheet_names)
  end

  def self.to_bytes
    writer = Writer.new
    yield writer if block_given?
    writer.to_bytes
  end

  def self.write(path, &block)
    bytes = to_bytes(&block)
    File.binwrite(path, bytes)
    bytes.bytesize
  end
end
