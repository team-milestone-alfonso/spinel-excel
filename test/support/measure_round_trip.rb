require "spinel-excel"

source, destination, name, address = ARGV
replacement = "performance test & 검증"
started = Process.clock_gettime(Process::CLOCK_MONOTONIC)
workbook = SpinelExcel.open(source)
sheet = workbook.sheet(name)
original = sheet[address]
opened = Process.clock_gettime(Process::CLOCK_MONOTONIC)
replacement += "!" if original == replacement
sheet.set(address, replacement)
workbook.save(destination)
saved = Process.clock_gettime(Process::CLOCK_MONOTONIC)
puts "open/read=%.3fs edit/save=%.3fs open-to-save=%.3fs" % [opened - started, saved - opened, saved - started]
STDOUT.flush

reopened = SpinelExcel.open(destination).sheet(name)[address]
finished = Process.clock_gettime(Process::CLOCK_MONOTONIC)
raise "Edited value did not survive save" unless reopened == replacement

puts "reopen/read=%.3fs total=%.3fs" % [finished - saved, finished - started]
