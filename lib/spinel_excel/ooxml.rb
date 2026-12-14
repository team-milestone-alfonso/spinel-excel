require "rexml/document"
require_relative "ooxml_source" if RUBY_ENGINE == "spinel"

module SpinelExcel
  module Address
    MAX_ROW = 1_048_576
    MAX_COLUMN = 16_384
    PATTERN = /\A\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})\z/

    def self.parse(address)
      match = PATTERN.match(address)
      raise ArgumentError, "Invalid Excel cell address #{address.inspect}" if match.nil?

      column = 0
      match[1].upcase.each_byte { |byte| column = column * 26 + byte - 64 }
      row = match[2].to_i
      validate(row, column)
      [row, column]
    end

    def self.validate(row, column)
      unless row.is_a?(Integer) && column.is_a?(Integer) &&
          row >= 1 && row <= MAX_ROW && column >= 1 && column <= MAX_COLUMN
        raise ArgumentError, "Excel cell is outside the grid: row #{row}, column #{column}"
      end
    end

    def self.format(row, column)
      letters = +""
      while column > 0
        column -= 1
        letters = (65 + column % 26).chr + letters
        column /= 26
      end
      "#{letters}#{row}"
    end

    def self.bounds(reference)
      ends = reference.split(":", -1)
      raise ArgumentError, "Invalid Excel range #{reference.inspect}" if ends.empty? || ends.length > 2

      first_row, first_col = parse(ends[0])
      last_row, last_col = parse(ends[-1])
      unless first_row <= last_row && first_col <= last_col
        raise ArgumentError, "Invalid Excel range #{reference.inspect}"
      end
      [first_row, first_col, last_row, last_col]
    end
  end

  module OOXML
    SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    STRICT_SPREADSHEET_NS = "http://purl.oclc.org/ooxml/spreadsheetml/main"
    PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
    OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    STRICT_OFFICE_REL_NS = "http://purl.oclc.org/ooxml/officeDocument/relationships"

    def self.document(archive, part)
      xml = archive.read(part)
      raise FormatError, "Missing OOXML part #{part}" if xml.nil?

      xml.force_encoding("UTF-8")
      unless xml.valid_encoding? && !xml.include?("\x00")
        raise UnsupportedError, "OOXML part #{part} must use UTF-8"
      end
      doc = if RUBY_ENGINE == "spinel"
        OOXMLParser.new(xml, REXML::Document.new).parse
      else
        REXML::Document.new(xml)
      end
      raise FormatError, "OOXML part #{part} must have a root element" if doc.root.nil?
      encoding = doc.encoding.upcase
      unless encoding == "UTF-8" || encoding == "US-ASCII"
        raise UnsupportedError, "OOXML part #{part} must use UTF-8"
      end
      doc.xml_decl.encoding = "UTF-8" if encoding == "US-ASCII"

      doc
    rescue REXML::ParseException => error
      raise FormatError, "Invalid XML in #{part}: #{error.message}"
    rescue NotImplementedError => error
      raise UnsupportedError, "Unsupported XML in #{part}: #{error.message}"
    end

    def self.spreadsheet_root(document, name, part)
      root = document.root
      namespace = root.namespace
      unless root.name == name && (namespace == SPREADSHEET_NS || namespace == STRICT_SPREADSHEET_NS)
        raise FormatError, "Expected #{name} root in #{part}"
      end
      root
    end

    def self.children(parent, name, namespace)
      inherited = parent.namespaces
      parent.children.select do |node|
        node.is_a?(REXML::Element) && node.name == name && namespace_uri(node, inherited) == namespace
      end
    end

    def self.child(parent, name, namespace)
      parent.children.find do |node|
        node.is_a?(REXML::Element) && node.name == name && namespace_uri(node) == namespace
      end
    end

    # Siblings share their parent's namespace map. For a single child, find
    # only its own binding instead of building a full map at each ancestor.
    def self.namespace_uri(node, inherited = nil)
      prefix = node.prefix
      key = prefix.empty? ? "xmlns" : prefix
      declaration = prefix.empty? ? "xmlns" : "xmlns:#{prefix}"
      unless inherited.nil?
        binding = node.attributes[declaration] || inherited[key]
        return binding.nil? && prefix.empty? ? "" : binding
      end

      while node.is_a?(REXML::Element)
        binding = node.attributes[declaration]
        return binding unless binding.nil?

        node = node.parent
      end
      prefix.empty? ? "" : nil
    end

    def self.element(parent, name)
      prefix = parent.prefix
      REXML::Element.new(prefix.empty? ? name : "#{prefix}:#{name}")
    end

    def self.text_value(element)
      texts = element.texts
      return texts[0].value if texts.length == 1

      texts.map { |text| text.value }.join
    end

    def self.relationship_type?(type, name)
      type == "#{OFFICE_REL_NS}/#{name}" || type == "#{STRICT_OFFICE_REL_NS}/#{name}"
    end

    def self.relationship_id(sheet)
      sheet.attributes.each_attribute do |attribute|
        next unless attribute.name == "id" && !attribute.prefix.empty?

        namespace = sheet.namespace(attribute.prefix)
        return attribute.value if namespace == OFFICE_REL_NS || namespace == STRICT_OFFICE_REL_NS
      end
      nil
    end

    def self.relationship_part(part)
      segments = part.split("/")
      name = segments.pop
      (segments + ["_rels", "#{name}.rels"]).join("/")
    end

    def self.relationships(archive, part)
      root = document(archive, part).root
      unless root.name == "Relationships" && root.namespace == PACKAGE_REL_NS
        raise FormatError, "Invalid relationships root in #{part}"
      end

      items = {}
      children(root, "Relationship", PACKAGE_REL_NS).each do |relation|
        id = relation.attributes["Id"]
        if id.nil? || id.empty? || items.key?(id)
          raise FormatError, "Missing or duplicate relationship ID in #{part}"
        end
        items[id] = relation
      end
      items
    end

    def self.target(part, relation)
      target = relation.attributes["Target"]
      mode = relation.attributes["TargetMode"]
      if !mode.nil? && mode != "Internal"
        raise UnsupportedError, "External OOXML relationship in #{part}"
      end
      if target.nil? || target.empty? || target.include?("\\") ||
          target.include?("#") || target.include?("?") || target.include?(":") || target.start_with?("//")
        raise FormatError, "Invalid OOXML relationship target #{target.inspect}"
      end

      segments = part.split("/")
      segments.pop
      if target.start_with?("/")
        segments = []
        target = target.delete_prefix("/")
      end
      target.split("/", -1).each do |segment|
        if segment == ".."
          raise FormatError, "OOXML relationship escapes the package" if segments.empty?
          segments.pop
        elsif segment.empty?
          raise FormatError, "Invalid OOXML relationship target #{target.inspect}"
        elsif segment != "."
          segments << segment
        end
      end
      raise FormatError, "Empty OOXML relationship target" if segments.empty?

      segments.join("/")
    end

    # An OOXML string can be a single text node or a series of rich text runs.
    def self.string(element, namespace)
      output = +""
      element.children.each do |child_element|
        next unless child_element.is_a?(REXML::Element) && namespace_uri(child_element) == namespace

        if child_element.name == "t"
          output << decode_string(text_value(child_element))
        elsif child_element.name == "r"
          text = child(child_element, "t", namespace)
          output << decode_string(text_value(text)) unless text.nil?
        end
      end
      output
    end

    def self.decode_string(text)
      text.gsub(/_x[dD][89aAbB][0-9a-fA-F]{2}__x[dD][c-fC-F][0-9a-fA-F]{2}_|_x[0-9a-fA-F]{4}_/) do |escape|
        code = escape[2, 4].to_i(16)
        if escape.length == 14
          low = escape[9, 4].to_i(16)
          [0x10000 + (code - 0xd800) * 1024 + low - 0xdc00].pack("U")
        elsif code >= 0xd800 && code <= 0xdfff
          escape
        else
          [code].pack("U")
        end
      end
    end

    def self.encode_string(text)
      utf8 = text.dup.force_encoding("UTF-8")
      raise ArgumentError, "Cell text must use UTF-8" unless utf8.valid_encoding?

      utf8.gsub(/_x[0-9a-fA-F]{4}_|[\x00-\x08\x0b-\x1f\uFFFE\uFFFF]/) do |match|
        if match.length == 1
          "_x%04X_" % match.ord
        else
          "_x005F_#{match[1, 6]}"
        end
      end
    end
  end
end
