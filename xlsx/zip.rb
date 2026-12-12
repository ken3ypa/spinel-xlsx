# frozen_string_literal: true

require "zlib"

module Xlsx
  module Zip
    EOCD_SIG = "PK\x05\x06".b
    CD_SIG   = "PK\x01\x02".b
    LFH_SIG  = "PK\x03\x04".b

    MAX_UNCOMPRESSED_ENTRY = 256 * 1024 * 1024

    class Entry
      attr_reader :name, :method, :crc, :comp_size, :uncomp_size, :lh_offset

      def initialize(name, method, crc, comp_size, uncomp_size, lh_offset)
        @name = name
        @method = method
        @crc = crc
        @comp_size = comp_size
        @uncomp_size = uncomp_size
        @lh_offset = lh_offset
      end
    end

    module_function

    def u16(buf, off)
      buf.getbyte(off) | (buf.getbyte(off + 1) << 8)
    end

    def u32(buf, off)
      buf.getbyte(off) |
        (buf.getbyte(off + 1) << 8) |
        (buf.getbyte(off + 2) << 16) |
        (buf.getbyte(off + 3) << 24)
    end

    def pack_u16(val)
      v = val.to_i
      s = +"".b
      s << (v & 0xff)
      s << ((v >> 8) & 0xff)
      s
    end

    def pack_u32(val)
      v = val.to_i
      s = +"".b
      s << (v & 0xff)
      s << ((v >> 8) & 0xff)
      s << ((v >> 16) & 0xff)
      s << ((v >> 24) & 0xff)
      s
    end

    def normalize_name(name)
      s = name.tr("\\", "/")
      s = s.byteslice(1, s.bytesize - 1) while s.start_with?("/")
      s
    end

    def find_eocd(data)
      len = data.bytesize
      raise ZipError, "ZIP archive too small" if len < 22

      min_pos = len - 65_557
      min_pos = 0 if min_pos < 0
      pos = len - 22
      while pos >= min_pos
        if data.getbyte(pos) == 0x50 &&
           data.getbyte(pos + 1) == 0x4b &&
           data.getbyte(pos + 2) == 0x05 &&
           data.getbyte(pos + 3) == 0x06
          comment_len = u16(data, pos + 20)
          return pos if pos + 22 + comment_len == len
        end
        pos -= 1
      end
      raise ZipError, "End of central directory record not found"
    end

    class Reader
      def initialize(data)
        @data = data.b
        @entries = {}
        @names = []
        parse_central_directory
      end

      def names
        @names
      end

      def exist?(name)
        @entries.key?(Zip.normalize_name(name))
      end

      def read(name)
        key = Zip.normalize_name(name)
        entry = @entries[key]
        raise ZipError, "ZIP entry not found: #{name}" if entry.nil?

        lh = entry.lh_offset
        if lh + 30 > @data.bytesize || @data.byteslice(lh, 4) != LFH_SIG
          raise ZipError, "Invalid local file header for #{key}"
        end

        lh_name_len = Zip.u16(@data, lh + 26)
        lh_extra_len = Zip.u16(@data, lh + 28)
        data_off = lh + 30 + lh_name_len + lh_extra_len
        if data_off + entry.comp_size > @data.bytesize
          raise ZipError, "Truncated entry data for #{key}"
        end

        if entry.uncomp_size > MAX_UNCOMPRESSED_ENTRY
          raise ZipError, "Entry exceeds maximum uncompressed size: #{key}"
        end

        raw = @data.byteslice(data_off, entry.comp_size)
        payload =
          if entry.method == 0
            raw
          elsif entry.method == 8
            inf = Zlib::Inflate.new(-Zlib::MAX_WBITS)
            out = inf.inflate(raw)
            out << inf.finish
            inf.close
            out
          else
            raise ZipError, "Unsupported ZIP compression method #{entry.method} for #{key}"
          end

        if payload.bytesize != entry.uncomp_size
          raise ZipError, "Size mismatch for #{key}: expected #{entry.uncomp_size}, got #{payload.bytesize}"
        end

        actual_crc = Zlib.crc32(payload).to_i
        if actual_crc != entry.crc
          raise ZipError, "CRC32 mismatch for #{key}: expected #{entry.crc}, got #{actual_crc}"
        end

        payload
      end

      private

      def parse_central_directory
        eocd = Zip.find_eocd(@data)
        entry_count = Zip.u16(@data, eocd + 10)
        cd_offset = Zip.u32(@data, eocd + 16)
        len = @data.bytesize
        pos = cd_offset
        i = 0
        while i < entry_count
          if pos + 46 > len || @data.byteslice(pos, 4) != CD_SIG
            raise ZipError, "Invalid central directory header at #{pos}"
          end

          method = Zip.u16(@data, pos + 10)
          crc = Zip.u32(@data, pos + 16)
          comp_size = Zip.u32(@data, pos + 20)
          uncomp_size = Zip.u32(@data, pos + 24)
          name_len = Zip.u16(@data, pos + 28)
          extra_len = Zip.u16(@data, pos + 30)
          comment_len = Zip.u16(@data, pos + 32)
          lh_offset = Zip.u32(@data, pos + 42)

          if pos + 46 + name_len > len
            raise ZipError, "Truncated central directory entry name"
          end

          raw_name = @data.byteslice(pos + 46, name_len).force_encoding("UTF-8")
          name = Zip.normalize_name(raw_name)
          @entries[name] = Entry.new(name, method, crc, comp_size, uncomp_size, lh_offset)
          @names << name

          pos += 46 + name_len + extra_len + comment_len
          i += 1
        end
      end
    end

    class Writer
      def initialize
        @out = +"".b
        @cd = +"".b
        @count = 0
      end

      def add_entry(name, content, compress: true)
        name_b = Zip.normalize_name(name).b
        body_b = content.b
        crc = Zlib.crc32(body_b).to_i

        method = 0
        comp = body_b
        if compress && body_b.bytesize > 0
          def_stream = Zlib::Deflate.new(Zlib::DEFAULT_COMPRESSION, -Zlib::MAX_WBITS)
          deflated = def_stream.deflate(body_b, Zlib::FINISH)
          def_stream.close
          if deflated.bytesize < body_b.bytesize
            method = 8
            comp = deflated
          end
        end

        flags = 0x0800
        lh_offset = @out.bytesize

        @out << LFH_SIG
        @out << Zip.pack_u16(20)
        @out << Zip.pack_u16(flags)
        @out << Zip.pack_u16(method)
        @out << Zip.pack_u16(0)
        @out << Zip.pack_u16(0)
        @out << Zip.pack_u32(crc)
        @out << Zip.pack_u32(comp.bytesize)
        @out << Zip.pack_u32(body_b.bytesize)
        @out << Zip.pack_u16(name_b.bytesize)
        @out << Zip.pack_u16(0)
        @out << name_b
        @out << comp

        @cd << CD_SIG
        @cd << Zip.pack_u16(20)
        @cd << Zip.pack_u16(20)
        @cd << Zip.pack_u16(flags)
        @cd << Zip.pack_u16(method)
        @cd << Zip.pack_u16(0)
        @cd << Zip.pack_u16(0)
        @cd << Zip.pack_u32(crc)
        @cd << Zip.pack_u32(comp.bytesize)
        @cd << Zip.pack_u32(body_b.bytesize)
        @cd << Zip.pack_u16(name_b.bytesize)
        @cd << Zip.pack_u16(0)
        @cd << Zip.pack_u16(0)
        @cd << Zip.pack_u16(0)
        @cd << Zip.pack_u16(0)
        @cd << Zip.pack_u32(0)
        @cd << Zip.pack_u32(lh_offset)
        @cd << name_b

        @count += 1
        self
      end

      def finish
        cd_offset = @out.bytesize
        @out << @cd
        @out << EOCD_SIG
        @out << Zip.pack_u16(0)
        @out << Zip.pack_u16(0)
        @out << Zip.pack_u16(@count)
        @out << Zip.pack_u16(@count)
        @out << Zip.pack_u32(@cd.bytesize)
        @out << Zip.pack_u32(cd_offset)
        @out << Zip.pack_u16(0)
        @out
      end
    end
  end
end
