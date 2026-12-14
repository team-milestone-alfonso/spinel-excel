module SpinelExcel
  module BiffBinary
    def self.take(bytes, offset, size)
      if offset < 0 || size < 0 || offset + size > bytes.bytesize
        raise FormatError, "Truncated Excel binary data at offset #{offset}"
      end

      bytes.byteslice(offset, size)
    end

    def self.u16(bytes, offset)
      take(bytes, offset, 2).unpack1("v")
    end

    def self.u32(bytes, offset)
      take(bytes, offset, 4).unpack1("V")
    end

    def self.utf8(units)
      codepoints = []
      position = 0
      while position < units.length
        code = units[position]
        position += 1
        if code >= 0xd800 && code <= 0xdbff && position < units.length &&
            units[position] >= 0xdc00 && units[position] <= 0xdfff
          code = 0x10000 + ((code - 0xd800) << 10) + units[position] - 0xdc00
          position += 1
        elsif code >= 0xd800 && code <= 0xdfff
          code = 0xfffd
        end
        codepoints << code
      end
      codepoints.pack("U*")
    end
  end

  # Compound File Binary storage for the BIFF8 Workbook stream (MS-CFB).
  class CompoundFile
    SIGNATURE = "\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1".b
    FREE = 0xffffffff
    END_OF_CHAIN = 0xfffffffe
    MINI_SIZE = 64
    MINI_CUTOFF = 4096

    def initialize(path)
      @file = File.binread(path)
      unless @file.byteslice(0, 8) == SIGNATURE
        raise UnsupportedError, "Expected a compound file containing a BIFF8 workbook: #{path}"
      end

      @version, byte_order, shift, mini_shift = BiffBinary.take(@file, 26, 8).unpack("v4")
      unless byte_order == 0xfffe && mini_shift == 6 &&
          ((@version == 3 && shift == 9) || (@version == 4 && shift == 12))
        raise FormatError, "Invalid compound file sector format"
      end
      @sector_size = 1 << shift
      @sector_count = @file.bytesize / @sector_size - 1
      @fat = read_fat
      directory_size = @version == 4 ? BiffBinary.u32(@file, 40) * @sector_size : nil
      @directory = regular_stream(BiffBinary.u32(@file, 48), directory_size)
      @root = directory_entry(0)
      raise FormatError, "Missing compound file root directory" unless @root.getbyte(66) == 5
    end

    def workbook
      entry = workbook_entry
      size = stream_size(entry)
      first = BiffBinary.u32(entry, 116)
      if size >= MINI_CUTOFF
        regular_stream(first, size)
      else
        miniature_stream(first, size)
      end
    end

    private

    def sector(index)
      unless index < @sector_count
        raise FormatError, "Invalid compound file sector #{index}"
      end

      @file.byteslice((index + 1) * @sector_size, @sector_size)
    end

    def read_fat
      count = BiffBinary.u32(@file, 44)
      difat_count = BiffBinary.u32(@file, 72)
      if count == 0 || count > @sector_count || difat_count > @sector_count ||
          BiffBinary.u32(@file, 56) != MINI_CUTOFF
        raise FormatError, "Invalid compound file allocation tables"
      end

      fat_ids = BiffBinary.take(@file, 76, 436).unpack("V*").reject { |id| id == FREE }
      next_difat = BiffBinary.u32(@file, 68)
      seen = {}
      difat_count.times do
        raise FormatError, "Cyclic compound file DIFAT" if seen.key?(next_difat)

        seen[next_difat] = true
        entries = sector(next_difat).unpack("V*")
        next_difat = entries.pop
        fat_ids.concat(entries.reject { |id| id == FREE })
      end
      if fat_ids.length != count || fat_ids.uniq.length != count ||
          (difat_count > 0 && next_difat != END_OF_CHAIN)
        raise FormatError, "Invalid compound file DIFAT"
      end

      fat = []
      fat_ids.each { |id| fat.concat(sector(id).unpack("V*")) }
      fat
    end

    def chain(first, table, limit, expected)
      seen = {}
      ids = []
      id = first
      while id != END_OF_CHAIN
        if id >= limit || id >= table.length || seen.key?(id) ||
            (!expected.nil? && ids.length == expected)
          raise FormatError, "Invalid or cyclic compound file sector chain"
        end

        seen[id] = true
        ids << id
        id = table[id]
      end
      if !expected.nil? && ids.length != expected
        raise FormatError, "Truncated compound file sector chain"
      end

      ids
    end

    def regular_stream(first, size)
      return "".b if size == 0

      expected = size.nil? ? nil : (size + @sector_size - 1) / @sector_size
      bytes = "".b
      chain(first, @fat, @sector_count, expected).each { |id| bytes << sector(id) }
      size.nil? ? bytes : bytes.byteslice(0, size)
    end

    def miniature_stream(first, size)
      return "".b if size == 0

      fat_size = BiffBinary.u32(@file, 64) * @sector_size
      mini_fat = regular_stream(BiffBinary.u32(@file, 60), fat_size).unpack("V*")
      root_stream = regular_stream(BiffBinary.u32(@root, 116), stream_size(@root))
      bytes = "".b
      expected = (size + MINI_SIZE - 1) / MINI_SIZE
      chain(first, mini_fat, root_stream.bytesize / MINI_SIZE, expected).each do |id|
        bytes << root_stream.byteslice(id * MINI_SIZE, MINI_SIZE)
      end
      bytes.byteslice(0, size)
    end

    def stream_size(entry)
      low = BiffBinary.u32(entry, 120)
      high = @version == 3 ? 0 : BiffBinary.u32(entry, 124)
      if high > (@file.bytesize >> 32)
        raise FormatError, "Invalid compound file stream size"
      end
      size = (high << 32) + low
      raise FormatError, "Invalid compound file stream size" if size > @file.bytesize

      size
    end

    def directory_entry(id)
      BiffBinary.take(@directory, id * 128, 128)
    end

    def workbook_entry
      pending = [BiffBinary.u32(@root, 76)]
      seen = {}
      while !pending.empty?
        id = pending.pop
        next if id == FREE
        raise FormatError, "Cyclic compound file directory" if seen.key?(id)

        seen[id] = true
        entry = directory_entry(id)
        if entry.getbyte(66) == 2
          size = BiffBinary.u16(entry, 64)
          if size < 2 || size > 64 || size.odd?
            raise FormatError, "Invalid compound file stream name"
          end
          name = BiffBinary.utf8(entry.byteslice(0, size - 2).unpack("v*")).downcase
          return entry if name == "workbook" || name == "book"
        end
        pending << BiffBinary.u32(entry, 68) << BiffBinary.u32(entry, 72)
      end
      raise FormatError, "Missing Excel Workbook stream"
    end
  end
end
