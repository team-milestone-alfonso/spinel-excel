module SpinelExcel
  # Spinel's REXML Source normally walks UTF-8 characters to reach each
  # absolute offset. Navigate the input as bytes and expose the short tokens
  # as UTF-8 so REXML still handles names, text, and attributes normally.
  class OOXMLSource < REXML::Source
    def initialize(xml)
      super(xml.delete_prefix("\uFEFF").b)
    end

    def buffer
      super.force_encoding("UTF-8")
    end

    def read_until(terminator)
      super(terminator).force_encoding("UTF-8")
    end

    def match(pattern, consume = false)
      minimum = 1
      loop do
        found = buffer.match(pattern)
        unless found.nil?
          self.position += found[0].bytesize if consume
          return found
        end
        return nil unless read(">", minimum)

        minimum *= 2
      end
    end

    def skip_spaces
      found = buffer.match(/\A\s+/)
      return false if found.nil?

      self.position += found[0].bytesize
      true
    end
  end

  class OOXMLParser < REXML::TreeParser
    def initialize(xml, document)
      super("", document)
      @source = OOXMLSource.new(xml)
      @source.ensure_buffer
    end
  end
end
