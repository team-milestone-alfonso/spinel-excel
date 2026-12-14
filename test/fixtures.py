import io
import struct
import subprocess
import sys
import tempfile
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile, ZipInfo


PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"
EDITED_SHEET = "book/sheets/measurements.xml"


class Unseekable(io.BytesIO):
    # Force ZipFile to place CRC and sizes in a trailing data descriptor.
    def seek(self, *args):
        raise OSError("unseekable")


def fixture(path):
    macro = path.suffix == ".xlsm"
    if macro:
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        workbook_type = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
    else:
        main = "http://purl.oclc.org/ooxml/spreadsheetml/main"
        office = "http://purl.oclc.org/ooxml/officeDocument/relationships"
        workbook_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"

    parts = {
        "[Content_Types].xml": f"""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="xml" ContentType="application/xml"/>
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
          <Default Extension="bin" ContentType="application/octet-stream"/>
          <Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
          <Override PartName="/book/main.xml" ContentType="{workbook_type}"/>
        </Types>""",
        "_rels/.rels": f"""<Relationships xmlns="{PACKAGE}">
          <Relationship Id="rId1" Type="{office}/officeDocument" Target="book/main.xml"/>
        </Relationships>""",
        "book/main.xml": f"""\ufeff<m:workbook xmlns:m="{main}" xmlns:rel="{office}">
          <m:sheets><m:sheet name="데이터" sheetId="5" rel:id="a"/>
          <m:sheet name="Chart" sheetId="1" rel:id="b"/>
          <m:sheet name="Other" sheetId="2" rel:id="c" state="hidden"/></m:sheets>
        </m:workbook>""",
        "book/_rels/main.xml.rels": f"""<Relationships xmlns="{PACKAGE}">
          <Relationship Id="a" Type="{office}/worksheet" Target="/book/sheets/measurements.xml"/>
          <Relationship Id="b" Type="{office}/chartsheet" Target="charts/overview.xml"/>
          <Relationship Id="c" Type="{office}/worksheet" Target="../outside.xml"/>
          <Relationship Id="s" Type="{office}/sharedStrings" Target="strings.xml"/>
          {('<Relationship Id="v" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>') if macro else ''}
        </Relationships>""",
        "book/strings.xml": f"""<m:sst xmlns:m="{main}"><m:si>
          <m:r><m:t xml:space="preserve">  공유 &amp; </m:t></m:r>
          <m:r><m:t xml:space="preserve">text </m:t></m:r>
          <m:rPh sb="0" eb="1"><m:t>phonetic</m:t></m:rPh></m:si></m:sst>""",
        EDITED_SHEET: f"""<m:worksheet xmlns:m="{main}" xmlns:rel="{office}">
          <m:dimension ref="A1:P5"/><m:sheetData>
            <m:row r="1" spans="1:16">
              <m:c r="A1" s="0" t="s"><m:v>0</m:v></m:c>
              <alt:c xmlns:alt="{main}" r="B1" s="0"><alt:v>12</alt:v></alt:c>
              <m:c r="C1"><m:v>-1.25e2</m:v></m:c>
              <m:c r="D1" t="b"><m:v>1</m:v></m:c>
              <m:c r="E1" t="inlineStr"><m:is><m:t>inline &lt;text&gt;</m:t></m:is></m:c>
              <m:c r="F1"><m:f>B1*2</m:f><m:v>24</m:v></m:c>
              <m:c r="G1" t="e"><m:v>#N/A</m:v></m:c>
              <m:c r="H1" t="d"><m:v>2026-12-14T00:00:00Z</m:v></m:c>
              <m:c r="I1" t="str"><m:v>_xD83D__xDE42_</m:v></m:c>
              <m:c r="J1" t="b"><m:v>0</m:v></m:c>
              <m:c r="K1"><m:f t="array" ref="K1:K2">ROW(K1:K2)</m:f><m:v>1</m:v></m:c>
              <m:c r="L1" t="str"><m:f>""</m:f><m:v/></m:c>
              <m:c r="M1"><m:v>100000000000000000000</m:v></m:c>
              <m:c r="N1"><m:v>1e20</m:v></m:c>
              <m:c r="O1"><m:v>10000000000000000000</m:v></m:c>
              <m:c r="P1"><m:v>-100000000000000000000</m:v></m:c>
            </m:row>
            <m:row r="4"><c xmlns="{main}" r="D4"><v>44</v></c></m:row>
            <m:row><m:c r="D5"/><m:c><m:v>45</m:v></m:c></m:row>
          </m:sheetData><m:legacyDrawing rel:id="vml"/>
          <m:extLst><m:ext uri="urn:fixture" xmlns:x="urn:fixture">
            <x:이름 x:속성="한글 &amp; 🙂"><![CDATA[한글 <text>]]></x:이름>
          </m:ext></m:extLst>
        </m:worksheet>""",
        "book/charts/overview.xml": f'<m:chartsheet xmlns:m="{main}"/>',
        "outside.xml": f"""<worksheet xmlns="{main}"><sheetData><row r="1">
          <c r="A1" t="inlineStr"><is><t>other</t></is></c></row></sheetData></worksheet>""",
    }
    if macro:
        parts.update({
            "book/vbaProject.bin": b"sample VBA\x00\xff" * 20,
            "book/activeX/activeX1.bin": b"sample ActiveX\x00\xff",
            "book/drawings/vmlDrawing1.vml": b"<xml><!-- sample VML --></xml>",
            "book/charts/chart1.xml": b"<chart/>",
            "book/sheets/_rels/measurements.xml.rels": f"""<Relationships xmlns="{PACKAGE}">
                <Relationship Id="vml" Type="{office}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
            </Relationships>""",
        })

    buffer = Unseekable()
    with ZipFile(buffer, "w") as archive:
        archive.comment = b"Excel package comment"
        for name, data in parts.items():
            if isinstance(data, str):
                data = data.encode()
            entry = ZipInfo(name)
            entry.comment = b"part comment"
            entry.extra = struct.pack("<HH", 0x1234, 1) + b"e"
            entry.compress_type = ZIP_STORED if name.endswith(".bin") else ZIP_DEFLATED
            if macro and name == EDITED_SHEET:
                entry.compress_type = ZIP_STORED
                entry.extract_version = 10
            archive.writestr(entry, data)
    path.write_bytes(buffer.getvalue())


def verify(source, result, edited_sheet):
    before_bytes = source.read_bytes()
    after_bytes = result.read_bytes()
    with ZipFile(source) as before, ZipFile(result) as after:
        assert before.namelist() == after.namelist()
        assert before.comment == after.comment
        assert after.testzip() is None
        changed = []
        old_offsets = local_record_ends(before)
        new_offsets = local_record_ends(after)
        for original, updated in zip(before.infolist(), after.infolist()):
            name = original.filename
            old_part = before.read(name)
            new_part = after.read(name)
            if old_part != new_part:
                changed.append(name)
                ElementTree.fromstring(new_part)
            else:
                assert original.comment == updated.comment, name
                assert original.extra == updated.extra, name
                assert original.flag_bits == updated.flag_bits, name
                assert original.compress_type == updated.compress_type, name
                assert original.compress_size == updated.compress_size, name
                old = original.header_offset
                new = updated.header_offset
                assert before_bytes[old:old_offsets[old]] == after_bytes[new:new_offsets[new]], name
        assert changed == [edited_sheet], changed
        print(f"{source.suffix}: {len(before.namelist()) - 1} untouched ZIP parts verified byte for byte")


def local_record_ends(archive):
    offsets = sorted(entry.header_offset for entry in archive.infolist())
    return dict(zip(offsets, offsets[1:] + [archive.start_dir]))


def generate(directory):
    for extension in ("xlsx", "xlsm"):
        fixture(directory / f"input.{extension}")

    data = bytearray((directory / "input.xlsx").read_bytes())
    with ZipFile(io.BytesIO(data)) as archive:
        central = archive.start_dir
        for entry in archive.infolist():
            if entry.filename == "_rels/.rels":
                data[central + 16] ^= 0x01
                break
            central += 46 + len(entry.filename.encode()) + len(entry.extra) + len(entry.comment)
    (directory / "bad-crc.xlsx").write_bytes(data)


def run(compiler):
    with tempfile.TemporaryDirectory(prefix="spinel-excel-test-") as temporary:
        directory = Path(temporary)
        binary = directory / "round-trip"
        script = Path(__file__).resolve().with_name("round_trip.rb")
        root = script.parent.parent
        subprocess.run([compiler, "--strict-require", "-I", root, script, "-o", binary], check=True)
        generate(directory)
        subprocess.run([binary, temporary], check=True)
        for extension in ("xlsx", "xlsm"):
            source = directory / f"input.{extension}"
            result = directory / f"output.{extension}"
            verify(source, result, EDITED_SHEET)
            with ZipFile(result) as archive:
                entry = archive.getinfo(EDITED_SHEET)
                assert entry.compress_type == ZIP_DEFLATED and entry.extract_version >= 20
                sheet = ElementTree.fromstring(archive.read(EDITED_SHEET))
                assert sheet.find("{*}dimension").get("ref") == "A1:XFD1048576"
                rows = sheet.findall("{*}sheetData/{*}row")
                assert [row.get("r") for row in rows] == ["1", "3", "4", "5", "1048576"]
                assert [cell.get("r") for cell in rows[2]] == ["C4", "D4"]
                assert [cell.get("r") for cell in rows[3]] == ["B5", "D5", "E5"]
                assert rows[0][0].get("s") == "0" and rows[0][1].get("s") == "0"
                assert sheet.find("{*}legacyDrawing") is not None
                extension = sheet.find(".//{urn:fixture}이름")
                assert extension.get("{urn:fixture}속성") == "한글 & 🙂"
                assert extension.text == "한글 <text>"


if __name__ == "__main__":
    if sys.argv[1] == "verify":
        verify(Path(sys.argv[2]), Path(sys.argv[3]), sys.argv[4])
    elif sys.argv[1] == "generate":
        generate(Path(sys.argv[2]))
    else:
        run(sys.argv[2])
