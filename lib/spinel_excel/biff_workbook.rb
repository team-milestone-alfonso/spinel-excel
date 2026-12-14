module SpinelExcel
  class BiffRecords
    BOF = 0x0809
    EOF = 0x000a
    CONTINUE = 0x003c

    attr_reader :id, :position

    def initialize(stream, position)
      @stream = stream
      @position = position
      @id = 0
    end

    def read
      @id, length = BiffBinary.take(@stream, @position, 4).unpack("v2")
      raise FormatError, "Invalid BIFF8 record length #{length}" if length > 8_224

      body = BiffBinary.take(@stream, @position + 4, length)
      @position += length + 4
      body
    end

    def begin_substream(kind)
      body = read
      version, type = BiffBinary.take(body, 0, 4).unpack("v2")
      unless @id == BOF && version == 0x0600 && type == kind
        raise UnsupportedError, "Expected a BIFF8 substream of type #{kind}"
      end
    end

    def continuation
      body = read
      raise FormatError, "Missing BIFF8 Continue record" unless @id == CONTINUE

      body
    end
  end

  # Within BIFF8 strings a Continue record can change the character width.
  # The extra flag appears only when continuing the characters themselves.
  class BiffString
    def initialize(body, offset, records)
      @body = body
      @offset = offset
      @records = records
    end

    def read(short = false)
      length = short ? plain(1).getbyte(0) : plain(2).unpack1("v")
      flags = plain(1).getbyte(0)
      format_runs = (flags & 8) == 0 ? 0 : plain(2).unpack1("v")
      phonetic_size = (flags & 4) == 0 ? 0 : plain(4).unpack1("V")
      result = characters(length, (flags & 1) != 0)
      skip(format_runs * 4 + phonetic_size)
      result
    end

    private

    def remaining
      @body.bytesize - @offset
    end

    def next_piece
      @body = @records.continuation
      @offset = 0
    end

    def plain(size)
      output = "".b
      while size > 0
        next_piece if remaining == 0
        count = [size, remaining].min
        output << @body.byteslice(@offset, count)
        @offset += count
        size -= count
      end
      output
    end

    def skip(size)
      while size > 0
        next_piece if remaining == 0
        count = [size, remaining].min
        @offset += count
        size -= count
      end
    end

    def characters(length, wide)
      units = []
      while length > 0
        if remaining == 0
          next_piece
          raise FormatError, "Missing BIFF8 string continuation flag" if remaining == 0

          wide = (@body.getbyte(0) & 1) != 0
          @offset = 1
        end
        width = wide ? 2 : 1
        count = [length, remaining / width].min
        raise FormatError, "Truncated BIFF8 string character" if count == 0

        size = count * width
        chunk = @body.byteslice(@offset, size)
        units.concat(wide ? chunk.unpack("v*") : chunk.unpack("C*"))
        length -= count
        @offset += size
      end
      BiffBinary.utf8(units)
    end
  end

  class BiffWorkbook
    def initialize(path)
      @stream = CompoundFile.new(path).workbook
      @sheets = {}
      @worksheets = {}
      @first_worksheet = nil
      @shared_strings = []
      read_globals
    end

    def sheet_names
      @sheets.keys
    end

    def sheet(name = nil)
      name = @first_worksheet if name.nil?
      raise ArgumentError, "Unknown worksheet #{name.inspect}" unless @sheets.key?(name)

      offset = @sheets[name]
      raise UnsupportedError, "#{name.inspect} is not a worksheet" if offset.nil?

      @worksheets[name] ||= BiffWorksheet.new(@stream, offset, @shared_strings)
    end

    def save(path)
      raise UnsupportedError, "BIFF8 .xls workbooks are read-only"
    end

    private

    def read_globals
      records = BiffRecords.new(@stream, 0)
      records.begin_substream(0x0005)
      loop do
        body = records.read
        case records.id
        when BiffRecords::EOF
          break
        when 0x002f # FilePass
          raise UnsupportedError, "Encrypted BIFF8 workbooks are unsupported"
        when 0x0085 # BoundSheet8
          read_sheet(body, records)
        when 0x00fc # SST
          total, unique = BiffBinary.take(body, 0, 8).unpack("V2")
          if unique > total || unique > @stream.bytesize / 3
            raise FormatError, "Invalid BIFF8 shared string count"
          end
          strings = BiffString.new(body, 8, records)
          unique.times { @shared_strings << strings.read }
        end
      end
    end

    def read_sheet(body, records)
      offset = BiffBinary.u32(body, 0)
      type = BiffBinary.take(body, 5, 1).getbyte(0)
      name = BiffString.new(body, 6, records).read(true)
      if name.empty? || @sheets.key?(name) || offset < records.position || offset >= @stream.bytesize
        raise FormatError, "Invalid BIFF8 sheet directory entry #{name.inspect}"
      end

      @first_worksheet = name if type == 0 && @first_worksheet.nil?
      @sheets[name] = type == 0 ? offset : nil
    end
  end

  class BiffWorksheet
    ERRORS = {
      0x00 => "#NULL!", 0x07 => "#DIV/0!", 0x0f => "#VALUE!", 0x17 => "#REF!",
      0x1d => "#NAME?", 0x24 => "#NUM!", 0x2a => "#N/A", 0x2b => "#GETTING_DATA"
    }

    attr_reader :last_row

    def initialize(stream, offset, shared_strings)
      @cells = {}
      @last_row = 0
      @shared_strings = shared_strings
      @formula_string = nil
      read_sheet(BiffRecords.new(stream, offset))
    end

    def [](address)
      row, column = Address.parse(address)
      cell(row, column)
    end

    def cell(row, column)
      Address.validate(row, column)
      return nil if row > 65_536 || column > 256

      value = @cells[key(row - 1, column - 1)]
      value.is_a?(String) ? value.dup : value
    end

    def set(address, value)
      raise UnsupportedError, "BIFF8 .xls worksheets are read-only"
    end

    def set_cell(row, column, value)
      raise UnsupportedError, "BIFF8 .xls worksheets are read-only"
    end

    private

    def key(row, column)
      row * 256 + column
    end

    def store(row, column, value)
      raise FormatError, "Invalid BIFF8 cell column #{column}" if column >= 256

      @cells[key(row, column)] = value
      @last_row = row + 1 if row >= @last_row && !value.nil?
    end

    def read_sheet(records)
      records.begin_substream(0x0010)
      depth = 1
      while depth > 0
        body = records.read
        case records.id
        when BiffRecords::BOF
          depth += 1
        when BiffRecords::EOF
          depth -= 1
        else
          read_cell(records, body) if depth == 1
        end
      end
      raise FormatError, "Missing BIFF8 formula string result" unless @formula_string.nil?
    end

    def read_cell(records, body)
      case records.id
      when 0x0203 # Number
        store_single(body, number(BiffBinary.take(body, 6, 8)))
      when 0x027e # RK
        store_single(body, rk(BiffBinary.u32(body, 6)))
      when 0x00bd # MulRk
        multiple_rks(body)
      when 0x0205 # BoolErr
        data, error = BiffBinary.take(body, 6, 2).unpack("C2")
        store_single(body, error == 0 ? data != 0 : error_text(data))
      when 0x00fd # LabelSst
        index = BiffBinary.u32(body, 6)
        raise FormatError, "Invalid BIFF8 shared string index #{index}" if index >= @shared_strings.length

        store_single(body, @shared_strings[index])
      when 0x0204, 0x00d6 # Label, RString
        store_single(body, BiffString.new(body, 6, records).read)
      when 0x0006 # Formula
        formula(body)
      when 0x0207 # String (cached formula result)
        unless @formula_string.nil?
          store(@formula_string[0], @formula_string[1], BiffString.new(body, 0, records).read)
          @formula_string = nil
        end
      end
    end

    def store_single(body, value)
      row, column = BiffBinary.take(body, 0, 4).unpack("v2")
      store(row, column, value)
    end

    def multiple_rks(body)
      length = body.bytesize
      row, first = BiffBinary.take(body, 0, 4).unpack("v2")
      last = BiffBinary.u16(body, length - 2)
      count = last - first + 1
      unless count > 0 && last < 256 && length == 6 + count * 6
        raise FormatError, "Invalid BIFF8 MulRk record"
      end

      count.times { |index| store(row, first + index, rk(BiffBinary.u32(body, 6 + index * 6))) }
    end

    def number(bytes)
      value = bytes.unpack1("E")
      raise FormatError, "Invalid BIFF8 floating point value" unless value.finite?

      value
    end

    def rk(bits)
      value = if (bits & 2) != 0
        signed = bits >= 0x80000000 ? bits - 0x100000000 : bits
        signed >> 2
      else
        number([0, bits & 0xfffffffc].pack("V2"))
      end
      (bits & 1) == 0 ? value : value / 100.0
    end

    def error_text(code)
      text = ERRORS[code]
      raise FormatError, "Unknown BIFF8 cell error code #{code}" if text.nil?

      text
    end

    def formula(body)
      raise FormatError, "Missing BIFF8 formula string result" unless @formula_string.nil?

      row, column = BiffBinary.take(body, 0, 4).unpack("v2")
      result = BiffBinary.take(body, 6, 8)
      if BiffBinary.u16(result, 6) != 0xffff
        store(row, column, number(result))
        return
      end
      case result.getbyte(0)
      when 0
        @formula_string = [row, column]
      when 1
        store(row, column, result.getbyte(2) != 0)
      when 2
        store(row, column, error_text(result.getbyte(2)))
      when 3
        store(row, column, "")
      else
        raise FormatError, "Invalid BIFF8 formula result type"
      end
    end
  end
end
