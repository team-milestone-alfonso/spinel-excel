require "spinel-excel"
require "tempfile"

def check(expected, actual)
  raise "Expected #{expected.inspect}, got #{actual.inspect}" unless expected == actual
end

fixtures = File.join(__dir__, "fixtures")
["legacy-mini.xls", "legacy-fat.xls"].each do |filename|
  path = File.join(fixtures, filename)
  workbook = SpinelExcel.open(path)
  check(["검증", "Chart", "Second"], workbook.sheet_names)
  sheet = workbook.sheet
  check("café!", sheet["A1"])
  check("한🙂", sheet.cell(1, 2))
  check("Z", sheet["C1"])
  check(1e20, sheet["D1"])
  check(-42, sheet["E1"])
  check(1.99, sheet["A2"])
  check(2.5, sheet["B2"])
  check(-7, sheet["C2"])
  check(true, sheet["D2"])
  check("#N/A", sheet["E2"])
  check("직접", sheet["F2"])
  check(3.5, sheet["A3"])
  check("find", sheet["B3"])
  check(false, sheet["C3"])
  check("#DIV/0!", sheet["D3"])
  check("", sheet["E3"])
  check(nil, sheet["F3"])
  check(77, sheet["IV65536"])
  check(nil, sheet["IW65536"])
  check(65_536, sheet.last_row)
  check(100, workbook.sheet("Second")["A1"])

  begin
    workbook.sheet("Chart")
    raise "Expected a chart sheet to reject cell access"
  rescue SpinelExcel::UnsupportedError
  end
  begin
    sheet.set("A1", 42)
    raise "Expected BIFF8 edits to be rejected"
  rescue SpinelExcel::UnsupportedError
  end
  begin
    workbook.save(path)
    raise "Expected BIFF8 saves to be rejected"
  rescue SpinelExcel::UnsupportedError
  end

  puts "#{filename}: read-only workbook and cell checks passed"
end

Tempfile.create(["cyclic-", ".xls"], binmode: true) do |file|
  data = File.binread(File.join(fixtures, "legacy-mini.xls"))
  data[516, 4] = [1].pack("V") # Make the directory sector point to itself.
  file.write(data)
  file.flush
  begin
    SpinelExcel.open(file.path)
    raise "Expected a cyclic sector chain to be rejected"
  rescue SpinelExcel::FormatError => error
    raise error unless error.message.include?("cyclic")
  end
end
