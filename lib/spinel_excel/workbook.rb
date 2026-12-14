module SpinelExcel
  class Workbook
    EXTENSIONS = [".xlsx", ".xlsm"]

    def initialize(path)
      @extension = File.extname(path).downcase
      unless EXTENSIONS.include?(@extension)
        raise UnsupportedError, "Expected an .xlsx or .xlsm workbook: #{path}"
      end

      @archive = ZipArchive.new(path)
      @sheet_paths = {}
      @worksheets = {}
      @shared_strings = nil
      @shared_strings_part = nil
      @first_worksheet = nil
      read_workbook
    end

    def sheet_names
      @sheet_paths.keys
    end

    def sheet(name = nil)
      name = @first_worksheet if name.nil?
      raise ArgumentError, "Unknown worksheet #{name.inspect}" unless @sheet_paths.key?(name)

      path = @sheet_paths[name]
      raise UnsupportedError, "#{name.inspect} is not a worksheet" if path.nil?

      @worksheets[path] ||= Worksheet.new(OOXML.document(@archive, path), path, shared_strings)
    end

    def save(path)
      unless File.extname(path).downcase == @extension
        raise ArgumentError, "Save requires the source workbook's #{@extension} extension"
      end

      replacements = {}
      @worksheets.each do |part, worksheet|
        replacements[part.b] = worksheet.xml if worksheet.changed?
      end
      @archive.save(path, replacements)
    end

    private

    def read_workbook
      package_relationships = OOXML.relationships(@archive, "_rels/.rels")
      office_document = package_relationships.values.find do |relation|
        OOXML.relationship_type?(relation.attributes["Type"], "officeDocument")
      end
      raise FormatError, "Missing workbook relationship" if office_document.nil?

      part = OOXML.target("", office_document)
      workbook = OOXML.spreadsheet_root(OOXML.document(@archive, part), "workbook", part)
      relationships = OOXML.relationships(@archive, OOXML.relationship_part(part))
      namespace = workbook.namespace
      sheets = OOXML.child(workbook, "sheets", namespace)
      raise FormatError, "Missing sheets in #{part}" if sheets.nil?

      OOXML.children(sheets, "sheet", namespace).each do |sheet_element|
        name = OOXML.decode_string(sheet_element.attributes["name"].to_s)
        relationship = relationships[OOXML.relationship_id(sheet_element)]
        if name.empty? || @sheet_paths.key?(name) || relationship.nil?
          raise FormatError, "Missing or duplicate sheet name or invalid relationship in #{part}"
        end

        path = nil
        if OOXML.relationship_type?(relationship.attributes["Type"], "worksheet")
          path = OOXML.target(part, relationship)
          @first_worksheet = name if @first_worksheet.nil?
        end
        @sheet_paths[name] = path
      end

      strings = relationships.values.find do |relation|
        OOXML.relationship_type?(relation.attributes["Type"], "sharedStrings")
      end
      @shared_strings_part = OOXML.target(part, strings) unless strings.nil?
    end

    def shared_strings
      return @shared_strings unless @shared_strings.nil?
      return [] if @shared_strings_part.nil?

      part = @shared_strings_part
      root = OOXML.spreadsheet_root(OOXML.document(@archive, part), "sst", part)
      namespace = root.namespace
      @shared_strings = OOXML.children(root, "si", namespace).map { |item| OOXML.string(item, namespace) }
    end
  end
end
