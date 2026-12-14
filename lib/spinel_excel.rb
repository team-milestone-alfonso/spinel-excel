module SpinelExcel
  class Error < StandardError; end
  class FormatError < Error; end
  class UnsupportedError < Error; end

  def self.open(path)
    Workbook.new(path)
  end
end

require_relative "spinel_excel/zip_archive"
require_relative "spinel_excel/ooxml"
require_relative "spinel_excel/worksheet"
require_relative "spinel_excel/workbook"
