require_relative "../../spinel-excel"

source, destination, sheet_name, address = ARGV
workbook = SpinelExcel.open(source)
sheet = workbook.sheet(sheet_name)
original = sheet[address]
replacement = "Spinel 왕복 검증 & <Excel>"
replacement += "!" if replacement == original
sheet_names = workbook.sheet_names
sheet.set(address, replacement)
workbook.save(destination)

reopened = SpinelExcel.open(destination)
raise "Sheet list changed" unless reopened.sheet_names == sheet_names
raise "Edited value did not survive save" unless reopened.sheet(sheet_name)[address] == replacement
puts "#{File.extname(source)}: #{sheet_name}!#{address} #{original.inspect} -> #{replacement.inspect}"
