module SpinelExcel
  class Error < StandardError; end
  class FormatError < Error; end
  class UnsupportedError < Error; end

  def self.open(path)
    return BiffWorkbook.new(path) if File.extname(path).downcase == ".xls"

    Workbook.new(path)
  end
end

require_relative "spinel_excel/zip_archive"
require_relative "spinel_excel/ooxml"
require_relative "spinel_excel/worksheet"
require_relative "spinel_excel/workbook"
require_relative "spinel_excel/biff_binary"
require_relative "spinel_excel/biff_workbook"
