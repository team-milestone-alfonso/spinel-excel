module SpinelExcel
  class Worksheet
    INTEGER = /\A[+-]?[0-9]+\z/
    NUMBER = /\A[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?\z/

    attr_reader :last_row

    def initialize(document, part, shared_strings)
      @document = document
      @root = OOXML.spreadsheet_root(document, "worksheet", part)
      @namespace = @root.namespace
      @sheet_data = OOXML.child(@root, "sheetData", @namespace)
      raise FormatError, "Missing sheetData in #{part}" if @sheet_data.nil?

      @dimension = OOXML.child(@root, "dimension", @namespace)
      @bounds = @dimension.nil? ? nil : Address.bounds(@dimension.attributes["ref"].to_s)
      @shared_strings = shared_strings
      @rows = {}
      @cells = {}
      @formula_ranges = []
      @last_row = 0
      @changed = false
      index_cells
    rescue ArgumentError => error
      raise FormatError, "Invalid worksheet #{part}: #{error.message}"
    end

    def [](address)
      row, column = Address.parse(address)
      cell(row, column)
    end

    def cell(row, column)
      Address.validate(row, column)
      node = @cells[cell_key(row, column)]
      return nil if node.nil?

      type = node.attributes["t"]
      if type == "inlineStr"
        inline = OOXML.child(node, "is", @namespace)
        return inline.nil? ? nil : OOXML.string(inline, @namespace)
      end

      value = OOXML.child(node, "v", @namespace)
      return nil if value.nil?

      read_value(type, OOXML.text_value(value))
    end

    def set(address, value)
      row, column = Address.parse(address)
      set_cell(row, column, value)
    end

    def set_cell(row, column, value)
      Address.validate(row, column)
      node = @cells[cell_key(row, column)]
      if (!node.nil? && !OOXML.child(node, "f", @namespace).nil?) || formula_range?(row, column)
        raise UnsupportedError, "Cannot edit formula cell #{Address.format(row, column)}"
      end

      return nil if node.nil? && value.nil?

      type, text = cell_content(value)
      node = insert_cell(row, column, Address.format(row, column)) if node.nil?
      OOXML.children(node, "v", @namespace).each { |child| node.delete(child) }
      OOXML.children(node, "is", @namespace).each { |child| node.delete(child) }
      if type.nil?
        node.delete_attribute("t")
      else
        node.add_attribute("t", type)
      end
      unless text.nil?
        payload = build_payload(node, type, text)
        extension = OOXML.child(node, "extLst", @namespace)
        insert_before_or_append(node, extension, payload)
      end
      @changed = true
      value
    end

    def changed?
      @changed
    end

    def xml
      @document.to_s
    end

    private

    def cell_key(row, column)
      (row - 1) * Address::MAX_COLUMN + column
    end

    def index_cells
      OOXML.children(@sheet_data, "row", @namespace).each do |row_node|
        number = row_node.attributes["r"]
        row = number.nil? ? @last_row + 1 : number.to_i
        if row <= @last_row || row > Address::MAX_ROW || (!number.nil? && !number.match?(/\A[0-9]+\z/))
          raise FormatError, "Invalid or out-of-order row #{number.inspect}"
        end
        row_node.add_attribute("r", row.to_s) if number.nil?
        @last_row = row
        @rows[row] = row_node

        column = 0
        OOXML.children(row_node, "c", @namespace).each do |cell_node|
          reference = cell_node.attributes["r"]
          cell_row, cell_column = reference.nil? ? [row, column + 1] : Address.parse(reference)
          if cell_row != row || cell_column <= column || cell_column > Address::MAX_COLUMN
            raise FormatError, "Invalid or out-of-order cell #{reference.inspect} in row #{row}"
          end
          column = cell_column
          cell_node.add_attribute("r", Address.format(row, column)) if reference.nil?
          @cells[cell_key(row, column)] = cell_node
          formula = OOXML.child(cell_node, "f", @namespace)
          unless formula.nil?
            range = formula.attributes["ref"]
            @formula_ranges << Address.bounds(range) unless range.nil?
          end
        end
      end
    end

    def read_value(type, text)
      case type
      when "s"
        index = text.strip
        unless index.match?(/\A[0-9]+\z/) && index.to_i < @shared_strings.length
          raise FormatError, "Invalid shared string index #{text.inspect}"
        end
        @shared_strings[index.to_i].dup
      when "b"
        value = text.strip
        return true if value == "1" || value == "true"
        return false if value == "0" || value == "false"

        raise FormatError, "Invalid boolean cell value #{text.inspect}"
      when "str", "e", "d"
        OOXML.decode_string(text)
      when nil, "n"
        number = text.strip
        return nil if number.empty?
        if number.bytesize <= 20 && number.match?(INTEGER)
          begin
            return number.to_i
          rescue RangeError
            # Excel numbers can exceed Spinel's integer range.
          end
        end
        if number.match?(NUMBER)
          float = number.to_f
          return float if float.finite?
        end

        raise FormatError, "Invalid numeric cell value #{text.inspect}"
      else
        raise UnsupportedError, "Unsupported cell type #{type.inspect}"
      end
    end

    def cell_content(value)
      return [nil, nil] if value.nil?

      if value.is_a?(String)
        return ["inlineStr", OOXML.encode_string(value)]
      end
      if value == true || value == false
        return ["b", value ? "1" : "0"]
      end
      if (value.is_a?(Integer) || value.is_a?(Float)) && value.to_f.finite?
        return [nil, value.to_s]
      end

      raise ArgumentError, "Cell value must be UTF-8 text, a finite number, boolean, or nil"
    end

    def build_payload(cell_node, type, value)
      if type == "inlineStr"
        inline = OOXML.element(cell_node, "is")
        text = inline.add_element(OOXML.element(inline, "t"))
        text.add_attribute("xml:space", "preserve")
        text.text = value
        return inline
      end

      payload = OOXML.element(cell_node, "v")
      payload.text = value
      payload
    end

    def formula_range?(row, column)
      @formula_ranges.any? do |range|
        row >= range[0] && row <= range[2] && column >= range[1] && column <= range[3]
      end
    end

    def insert_cell(row, column, address)
      row_node = @rows[row]
      if row_node.nil?
        row_node = OOXML.element(@sheet_data, "row")
        row_node.add_attribute("r", row.to_s)
        later = nil
        if row < @last_row
          later = OOXML.children(@sheet_data, "row", @namespace).find { |item| item.attributes["r"].to_i > row }
        end
        insert_before_or_append(@sheet_data, later, row_node)
        @rows[row] = row_node
        @last_row = row if row > @last_row
      end

      node = OOXML.element(row_node, "c")
      node.add_attribute("r", address)
      later = OOXML.children(row_node, "c", @namespace).find do |item|
        Address.parse(item.attributes["r"])[1] > column
      end
      later = OOXML.child(row_node, "extLst", @namespace) if later.nil?
      insert_before_or_append(row_node, later, node)
      row_node.delete_attribute("spans")
      expand_dimension(row, column)
      @cells[cell_key(row, column)] = node
      node
    end

    def insert_before_or_append(parent, existing, node)
      if existing.nil?
        parent.add(node)
      else
        parent.insert_before(existing, node)
      end
    end

    def expand_dimension(row, column)
      return if @bounds.nil?

      @bounds = [row, column, row, column] if @cells.empty? && @bounds == [1, 1, 1, 1]
      @bounds[0] = row if row < @bounds[0]
      @bounds[1] = column if column < @bounds[1]
      @bounds[2] = row if row > @bounds[2]
      @bounds[3] = column if column > @bounds[3]
      first = Address.format(@bounds[0], @bounds[1])
      last = Address.format(@bounds[2], @bounds[3])
      @dimension.add_attribute("ref", first == last ? first : "#{first}:#{last}")
    end
  end
end
