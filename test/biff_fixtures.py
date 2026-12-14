import struct
from pathlib import Path


SECTOR_END = 0xFFFFFFFE
FREE = 0xFFFFFFFF


def record(code, body=b""):
    return struct.pack("<HH", code, len(body)) + body


def bof(kind):
    return record(0x0809, struct.pack("<HHHHII", 0x0600, kind, 0x0DBB, 0x07CC, 0, 6))


def cell(code, row, column, value):
    return record(code, struct.pack("<HHH", row, column, 0) + value)


def formula(row, column, result):
    return cell(0x0006, row, column, result + struct.pack("<HIH", 0, 0, 0))


def bound_sheet(offset, name, kind):
    encoded = name.encode("utf-16le")
    return record(0x0085, struct.pack("<IBBBB", offset, 0, kind, len(encoded) // 2, 1) + encoded)


def rk_integer(value, divided_by_100=False):
    return ((value << 2) & 0xFFFFFFFF) | 2 | int(divided_by_100)


def biff():
    # The first shared string changes width across records. The second has
    # rich-text and phonetic metadata split across a separate continuation.
    strings = record(0x00FC, struct.pack("<IIHB", 3, 3, 5, 0) + b"caf")
    strings += record(0x003C, b"\1" + "é!".encode("utf-16le") + struct.pack("<HBHI", 3, 13, 1, 3)
                      + "한🙂".encode("utf-16le") + b"\0\0")
    strings += record(0x003C, b"\0\0abc" + struct.pack("<HB", 1, 0) + b"Z")
    globals_prefix = bof(5) + strings

    names = [("검증", 0), ("Chart", 2), ("Second", 0)]
    start = len(globals_prefix) + sum(len(bound_sheet(0, name, kind)) for name, kind in names) + 4
    first = bof(0x10)
    first += cell(0x00FD, 0, 0, struct.pack("<I", 0))
    first += cell(0x00FD, 0, 1, struct.pack("<I", 1))
    first += cell(0x00FD, 0, 2, struct.pack("<I", 2))
    first += cell(0x0203, 0, 3, struct.pack("<d", 1e20))
    first += cell(0x027E, 0, 4, struct.pack("<I", rk_integer(-42)))
    rk_fraction = struct.unpack("<II", struct.pack("<d", 2.5))[1]
    first += record(0x00BD, struct.pack("<HHHIHIHIH", 1, 0, 0, rk_integer(199, True), 0, rk_fraction,
                                        0, rk_integer(-7), 2))
    first += cell(0x0205, 1, 3, b"\x01\x00")
    first += cell(0x0205, 1, 4, b"\x2a\x01")
    first += cell(0x0204, 1, 5, struct.pack("<HB", 2, 1) + "직접".encode("utf-16le"))
    first += formula(2, 0, struct.pack("<d", 3.5))
    first += formula(2, 1, b"\0" * 6 + b"\xff\xff")
    first += record(0x0207, b"\x04\x00\x00fi") + record(0x003C, b"\x00nd")
    first += formula(2, 2, b"\1\0\0\0\0\0\xff\xff")
    first += formula(2, 3, b"\2\0\x07\0\0\0\xff\xff")
    first += formula(2, 4, b"\3\0\0\0\0\0\xff\xff")
    first += bof(0x20) + cell(0x0203, 2, 5, struct.pack("<d", 99)) + record(0x000A)
    first += cell(0x0203, 65535, 255, struct.pack("<d", 77)) + record(0x000A)
    chart = bof(0x20) + record(0x000A)
    second = bof(0x10) + cell(0x0203, 0, 0, struct.pack("<d", 100)) + record(0x000A)
    offsets = [start, start + len(first), start + len(first) + len(chart)]
    return (globals_prefix + b"".join(bound_sheet(offset, *item) for offset, item in zip(offsets, names))
            + record(0x000A) + first + chart + second)


def entry(name, kind, child=FREE, sector=SECTOR_END, size=0):
    output = bytearray(128)
    encoded = name.encode("utf-16le") + b"\0\0"
    output[:len(encoded)] = encoded
    struct.pack_into("<HBBIII", output, 64, len(encoded), kind, 1, FREE, FREE, child)
    struct.pack_into("<IQ", output, 116, sector, size)
    return output


def allocation_table(entries, size):
    entries = entries + [FREE] * (size // 4 - len(entries))
    return struct.pack(f"<{len(entries)}I", *entries)


def sector_chain(start, count):
    return list(range(start + 1, start + count)) + [SECTOR_END]


def compound(stream, size, miniature):
    header = bytearray(size)
    header[:8] = bytes.fromhex("d0 cf 11 e0 a1 b1 1a e1")
    version = 3 if size == 512 else 4
    struct.pack_into("<HHHHH", header, 24, 0x003E, version, 0xFFFE, size.bit_length() - 1, 6)
    struct.pack_into("<IIIIIIIII", header, 40, int(version == 4), 1, 1, 0, 4096,
                     2 if miniature else SECTOR_END, int(miniature), SECTOR_END, 0)
    header[76:512] = allocation_table([0], 436)

    if miniature:
        mini_count = (len(stream) + 63) // 64
        mini_stream = stream.ljust(mini_count * 64, b"\0")
        stream_sectors = (len(mini_stream) + size - 1) // size
        fat = allocation_table([0xFFFFFFFD, SECTOR_END, SECTOR_END] + sector_chain(3, stream_sectors), size)
        mini_fat = allocation_table(sector_chain(0, mini_count), size)
        root = entry("Root Entry", 5, child=1, sector=3, size=len(mini_stream))
        workbook = entry("Workbook", 2, sector=0, size=len(stream))
        contents = mini_fat + mini_stream.ljust(stream_sectors * size, b"\0")
    else:
        stream = stream.ljust(4096, b"\0")
        stream_sectors = (len(stream) + size - 1) // size
        fat = allocation_table([0xFFFFFFFD, SECTOR_END] + sector_chain(2, stream_sectors), size)
        root = entry("Root Entry", 5, child=1)
        workbook = entry("Workbook", 2, sector=2, size=len(stream))
        contents = stream.ljust(stream_sectors * size, b"\0")
    return header + fat + (root + workbook).ljust(size, b"\0") + contents


def generate(directory):
    stream = biff()
    (directory / "legacy-mini.xls").write_bytes(compound(stream, 512, True))
    (directory / "legacy-fat.xls").write_bytes(compound(stream, 4096, False))


if __name__ == "__main__":
    generate(Path(__file__).with_name("fixtures"))
