# frozen_string_literal: true

module Xlsx
  class Error < StandardError; end
  class ZipError < Error; end
  class ParseError < Error; end
  class SheetNotFoundError < Error; end

  class Formula
    attr_reader :expression

    def initialize(expression)
      s = expression.to_s
      @expression = s.start_with?("=") ? s.byteslice(1, s.bytesize - 1) : s
    end

    def ==(other)
      other.is_a?(Formula) && @expression == other.expression
    end

    def to_s
      "=#{@expression}"
    end

    def inspect
      "#<Xlsx::Formula #{@expression.inspect}>"
    end
  end
end
