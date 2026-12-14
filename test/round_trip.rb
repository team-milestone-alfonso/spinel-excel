require "spinel-excel"
require "tmpdir"

def check(expected, actual)
  raise "Expected #{expected.inspect}, got #{actual.inspect}" unless expected == actual
end

def check_round_trip(fixtures, directory, extension)
  path = "#{fixtures}/input.#{extension}"
  output = "#{directory}/output.#{extension}"
  copy = "#{directory}/copy.#{extension}"
  workbook = SpinelExcel.open(path)
  check(["데이터", "Chart", "Other"], workbook.sheet_names)
  sheet = workbook.sheet
  check("  공유 & text ", sheet["$a$1"])
  check(12, sheet.cell(1, 2))
  check(Integer, sheet.cell(1, 2).class)
  check(-125.0, sheet["C1"])
  check(true, sheet["D1"])
  check("inline <text>", sheet["E1"])
  check(24, sheet["F1"])
  check("#N/A", sheet["G1"])
  check("2026-12-14T00:00:00Z", sheet["H1"])
  check("🙂", sheet["I1"])
  check(false, sheet["J1"])
  check("", sheet["L1"])
  check(1e20, sheet["M1"])
  check(1e20, sheet["N1"])
  check(1e19, sheet["O1"])
  check(-1e20, sheet["P1"])
  check(nil, sheet["A2"])
  check(44, sheet["D4"])
  check(45, sheet["E5"])
  check(5, sheet.last_row)
  check("other", workbook.sheet("Other")["A1"])
  workbook.save(copy)
  check(File.binread(path), File.binread(copy))

  begin
    sheet.set("F1", 8)
    raise "Expected the formula cell to reject edits"
  rescue SpinelExcel::UnsupportedError
  end
  begin
    sheet.set("K2", 8)
    raise "Expected the array formula range to reject edits"
  rescue SpinelExcel::UnsupportedError
  end
  begin
    workbook.sheet("Chart")
    raise "Expected a chart sheet to reject cell access"
  rescue SpinelExcel::UnsupportedError
  end
  begin
    sheet.set("XFE1", 1)
    raise "Expected an out-of-grid address to be rejected"
  rescue ArgumentError
  end
  begin
    workbook.save("#{directory}/wrong.xls")
    raise "Expected a format conversion to be rejected"
  rescue ArgumentError
  end

  message = "  새  값 & < > _x0041_\r\t\n\x01  "
  sheet.set("A1", message)
  sheet.set_cell(1, 2, nil)
  sheet.set("A3", false)
  sheet.set("C4", "")
  sheet.set("B5", 2.5)
  sheet.set("XFD1048576", 77)
  workbook.save(output)

  reopened = SpinelExcel.open(output)
  modified = reopened.sheet("데이터")
  check(message, modified["A1"])
  check(nil, modified["B1"])
  check(false, modified["A3"])
  check("", modified["C4"])
  check(44, modified["D4"])
  check(2.5, modified["B5"])
  check(45, modified["E5"])
  check(77, modified["XFD1048576"])
  check(24, modified["F1"])
  check(1e20, modified["M1"])
  check(1e20, modified["N1"])
  check(1_048_576, modified.last_row)
  check("other", reopened.sheet("Other")["A1"])
  modified.set("A3", true)
  reopened.save(output)
  check(true, SpinelExcel.open(output).sheet["A3"])
  if extension == "xlsm"
    before = SpinelExcel::ZipArchive.new(path)
    after = SpinelExcel::ZipArchive.new(output)
    ["book/vbaProject.bin", "book/activeX/activeX1.bin", "book/drawings/vmlDrawing1.vml",
     "book/charts/chart1.xml", "book/sheets/_rels/measurements.xml.rels"].each do |part|
      original = before.read(part)
      raise "Missing fixture part #{part}" if original.nil?
      check(original, after.read(part))
    end
  end
  puts "#{extension}: read, edit, save, reopen and in-place save passed"
end

if ARGV.empty?
  fixtures = File.join(__dir__, "fixtures")
  Dir.mktmpdir("spinel-excel-test-") do |directory|
    ["xlsx", "xlsm"].each { |extension| check_round_trip(fixtures, directory, extension) }
  end
else
  fixtures = ARGV[0]
  ["xlsx", "xlsm"].each { |extension| check_round_trip(fixtures, fixtures, extension) }
end

begin
  SpinelExcel.open("unsupported.xlsb")
  raise "Expected an XLSB workbook to be rejected"
rescue SpinelExcel::UnsupportedError
end

begin
  SpinelExcel.open("#{fixtures}/bad-crc.xlsx")
  raise "Expected a bad checksum to be rejected"
rescue SpinelExcel::FormatError => error
  raise error unless error.message.include?("checksum")
end
