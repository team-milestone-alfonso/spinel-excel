require "tempfile"
require "zlib"

module SpinelExcel
  # The package is kept in memory as compressed bytes. Only accessed parts are
  # inflated, and unchanged local records are copied without recompression.
  class ZipArchive
    LOCAL = "PK\x03\x04".b
    CENTRAL = "PK\x01\x02".b
    END_RECORD = "PK\x05\x06".b
    ZIP64_LOCATOR = "PK\x06\x07".b
    UINT16_MAX = 0xffff
    UINT32_MAX = 0xffffffff

    class Entry
      attr_reader :name, :central, :offset, :flags, :method, :crc, :compressed_size, :size
      attr_accessor :data_offset, :end_offset

      def initialize(name, central)
        @name = name
        @central = central
        @flags, @method = central.byteslice(8, 4).unpack("v2")
        @crc, @compressed_size, @size = central.byteslice(16, 12).unpack("V3")
        @offset = central.byteslice(42, 4).unpack1("V")
      end
    end

    def initialize(path)
      @source = File.binread(path)
      @entries = {}
      @local_entries = []
      @end_record = "".b
      read_directory
    end

    def read(name)
      entry = @entries[name.b]
      return nil if entry.nil?

      compressed = @source.byteslice(entry.data_offset, entry.compressed_size)
      data = if entry.method == 0
        compressed
      else
        Zlib::Inflate.new(-Zlib::MAX_WBITS).inflate(compressed)
      end
      unless data.bytesize == entry.size && Zlib.crc32(data) == entry.crc
        raise FormatError, "Invalid ZIP size or checksum for #{name}"
      end
      data
    rescue Zlib::Error => error
      raise FormatError, "Cannot inflate ZIP part #{name}: #{error.message}"
    end

    def save(path, replacements)
      Tempfile.create("spinel-excel-", File.dirname(path), binmode: true) do |file|
        write(file, replacements)
        temporary_path = file.path
        file.close
        File.rename(temporary_path, path)
      end
      path
    end

    private

    def end_record_offset
      position = @source.bytesize - 22
      lower = [0, position - UINT16_MAX].max
      while position >= lower
        if @source.byteslice(position, 4) == END_RECORD
          length = @source.byteslice(position + 20, 2).unpack1("v")
          return position if position + 22 + length == @source.bytesize
        end
        position -= 1
      end
      raise FormatError, "ZIP end of central directory not found"
    end

    def read_directory
      ending = end_record_offset
      @end_record = @source.byteslice(ending, @source.bytesize - ending)
      disk, central_disk, disk_count, count = @end_record.byteslice(4, 8).unpack("v4")
      length, start = @end_record.byteslice(12, 8).unpack("V2")
      if disk != 0 || central_disk != 0 || disk_count != count
        raise UnsupportedError, "Multi-disk ZIP archives are unsupported"
      end
      if count == UINT16_MAX || length == UINT32_MAX || start == UINT32_MAX ||
          (ending >= 20 && @source.byteslice(ending - 20, 4) == ZIP64_LOCATOR)
        raise UnsupportedError, "ZIP64 archives are unsupported"
      end
      raise FormatError, "Invalid ZIP central directory bounds" unless start + length == ending

      position = start
      count.times do
        entry = read_entry(position, ending)
        @entries[entry.name] = entry
        position += entry.central.bytesize
      end
      raise FormatError, "Invalid ZIP central directory length" unless position == ending

      @local_entries = @entries.values.sort_by { |entry| entry.offset }
      boundary = start
      @local_entries.reverse_each do |entry|
        read_local_header(entry, boundary)
        boundary = entry.offset
      end
    end

    def read_entry(position, ending)
      if position + 46 > ending || @source.byteslice(position, 4) != CENTRAL
        raise FormatError, "Invalid ZIP central directory entry"
      end
      name_size, extra_size, comment_size, disk = @source.byteslice(position + 28, 8).unpack("v4")
      length = 46 + name_size + extra_size + comment_size
      if name_size == 0 || position + length > ending
        raise FormatError, "Invalid ZIP central directory entry length"
      end
      raise UnsupportedError, "Multi-disk ZIP entry is unsupported" unless disk == 0

      name = @source.byteslice(position + 46, name_size)
      raise FormatError, "Duplicate ZIP part #{name}" if @entries.key?(name)

      entry = Entry.new(name, @source.byteslice(position, length))
      if entry.compressed_size == UINT32_MAX || entry.size == UINT32_MAX || entry.offset == UINT32_MAX
        raise UnsupportedError, "ZIP64 entries are unsupported"
      end
      raise UnsupportedError, "Encrypted ZIP part #{name}" if (entry.flags & 0x2041) != 0
      unless entry.method == 0 || entry.method == 8
        raise UnsupportedError, "Unsupported ZIP compression method #{entry.method} for #{name}"
      end
      entry
    end

    def read_local_header(entry, boundary)
      position = entry.offset
      if position + 30 > boundary || @source.byteslice(position, 4) != LOCAL
        raise FormatError, "Invalid ZIP local header for #{entry.name}"
      end
      flags, method = @source.byteslice(position + 6, 4).unpack("v2")
      name_size, extra_size = @source.byteslice(position + 26, 4).unpack("v2")
      data_offset = position + 30 + name_size + extra_size
      if data_offset + entry.compressed_size > boundary || flags != entry.flags ||
          method != entry.method || @source.byteslice(position + 30, name_size) != entry.name
        raise FormatError, "Invalid ZIP local record for #{entry.name}"
      end
      entry.data_offset = data_offset
      entry.end_offset = boundary
    end

    def write(file, replacements)
      if replacements.empty?
        file.write(@source)
        return
      end

      file.write(@source.byteslice(0, @local_entries.first.offset))
      central = {}
      @local_entries.each do |entry|
        offset = file.pos
        check_zip32(offset)
        record = entry.central.dup
        record[42, 4] = [offset].pack("V")
        part = replacements[entry.name]
        if part.nil?
          file.write(@source.byteslice(entry.offset, entry.end_offset - entry.offset))
        else
          write_replacement(file, entry, record, part)
        end
        central[entry.name] = record
      end

      start = file.pos
      check_zip32(start)
      @entries.each_key { |name| file.write(central[name]) }
      length = file.pos - start
      check_zip32(length)
      ending = @end_record.dup
      ending[12, 8] = [length, start].pack("V2")
      file.write(ending)
    end

    def write_replacement(file, entry, central, part)
      data = part.b
      compressed = Zlib::Deflate.new(Zlib::DEFAULT_COMPRESSION, -Zlib::MAX_WBITS).deflate(data, Zlib::FINISH)
      method = 8
      if compressed.bytesize >= data.bytesize
        compressed = data
        method = 0
      end
      check_zip32(data.bytesize)
      check_zip32(compressed.bytesize)
      # The new record carries its sizes directly and uses no data descriptor.
      flags = entry.flags & ~0x000e
      version = central.byteslice(6, 2).unpack1("v")
      if method == 8 && (version & 0xff) < 20
        central[6, 2] = [version & 0xff00 | 20].pack("v")
      end
      central[8, 4] = [flags, method].pack("v2")
      central[16, 12] = [Zlib.crc32(data), compressed.bytesize, data.bytesize].pack("V3")
      fields = central.byteslice(6, 22)
      file.write(LOCAL + fields + [entry.name.bytesize, 0].pack("v2") + entry.name)
      file.write(compressed)
    end

    def check_zip32(value)
      raise UnsupportedError, "Workbook exceeds the ZIP32 size limit" if value >= UINT32_MAX
    end
  end
end
