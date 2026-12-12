# frozen_string_literal: true

module Xlsx
  module CellRef
    module_function

    def col_to_index(letters)
      idx = 0
      i = 0
      len = letters.bytesize
      while i < len
        b = letters.getbyte(i)
        if b >= 65 && b <= 90
          idx = idx * 26 + (b - 64)
        elsif b >= 97 && b <= 122
          idx = idx * 26 + (b - 96)
        else
          break
        end
        i += 1
      end
      idx - 1
    end

    def index_to_col(index)
      n = index + 1
      buf = +""
      while n > 0
        rem = (n - 1) % 26
        buf << (65 + rem).chr
        n = (n - 1) / 26
      end
      buf.reverse!
      buf
    end

    def parse(ref)
      len = ref.bytesize
      i = 0
      col = 0
      while i < len
        b = ref.getbyte(i)
        if b >= 65 && b <= 90
          col = col * 26 + (b - 64)
        elsif b >= 97 && b <= 122
          col = col * 26 + (b - 96)
        else
          break
        end
        i += 1
      end
      row = 0
      while i < len
        b = ref.getbyte(i)
        break if b < 48 || b > 57

        row = row * 10 + (b - 48)
        i += 1
      end
      [row - 1, col - 1]
    end

    def format(row_idx, col_idx)
      "#{index_to_col(col_idx)}#{row_idx + 1}"
    end
  end
end
