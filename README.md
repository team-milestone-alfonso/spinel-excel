# Spinel Excel

Read and edit cells in existing `.xlsx` and `.xlsm` workbooks from Spinel. The library also reads Excel 97–2003 `.xls` workbooks in CFB/BIFF8 format. When saving, it rewrites the edited worksheet XML and copies the remaining ZIP records as-is, including VBA, ActiveX, VML, charts, and relationship parts.

Add the package directly from GitHub while the index registration is pending.

```sh
spin add spinel-excel --git https://github.com/team-milestone-alfonso/spinel-excel
```

```ruby
require "spinel-excel"

book = SpinelExcel.open("input.xlsm")
p book.sheet_names
sheet = book.sheet("Data")
p sheet["A1"]
sheet.set("A1", "Updated")
book.save("output.xlsm")
```

Run `spin test` for the OOXML and BIFF8 tests. `make test` uses Python's standard library to verify the OOXML ZIP records independently. Regenerate the synthetic fixtures with `python3 test/fixtures.py generate test/fixtures` and `python3 test/biff_fixtures.py`.

## 한국어 사용법

Spinel로 기존 `.xlsx`와 `.xlsm` 통합 문서를 열고 워크시트의 셀 값을 읽거나 수정합니다. Excel 97–2003 `.xls`는 CFB/BIFF8을 직접 읽습니다. 라이브러리가 Spinel의 File/IO, Zlib, REXML로 ZIP과 OOXML을 처리합니다. 빌드한 프로그램은 Rust, Calamine, 외부 프로그램 없이 실행됩니다.

프로젝트 루트에 다음 내용으로 `example.rb`를 만들고 Spinel로 빌드합니다.

```ruby
require_relative "spinel-excel"

workbook = SpinelExcel.open(ARGV[0])
p workbook.sheet_names

sheet = workbook.sheet            # 이름을 생략하면 첫 번째 워크시트
p sheet["A1"]                     # A1 또는 $A$1 주소
p sheet.cell(2, 3)                # 행과 열 모두 1부터 시작
p sheet.last_row                  # 마지막 행 번호. 빈 시트는 0

sheet.set("A1", "새 값")
sheet.set_cell(2, 3, 42.5)
sheet.set("D2", true)
sheet.set("E2", nil)               # 값 지우기. 기존 셀 서식은 유지
workbook.save(ARGV[1])
```

```sh
spinel --strict-require example.rb -o excel-example
./excel-example input.xlsm output.xlsm
```

- `workbook.sheet(name)`으로 시트를 선택합니다. `sheet_names`는 워크시트, 숨겨진 시트, 차트 시트를 통합 문서의 순서대로 반환합니다. 셀 접근은 워크시트에서 지원합니다.
- 공유 문자열과 인라인 문자열, 정수와 실수, 불리언, 빈 셀을 읽습니다. 오류와 ISO 날짜 셀은 문자열로 반환하며 숫자로 저장된 날짜는 Excel 일련번호로 반환합니다. 수식은 저장된 계산 결과를 읽고 수식 셀과 수식 범위는 편집에서 보호합니다. 라이브러리에서 수식을 다시 계산하지는 않습니다.
- 문자열, 유한한 수, 불리언, `nil`을 쓸 수 있습니다. 저장 경로는 원본과 같은 확장자를 사용하며 원본 경로에도 저장할 수 있습니다. 새 ZIP을 같은 디렉터리에 만든 뒤 대상 파일을 교체합니다.
- 편집한 워크시트 XML만 다시 씁니다. VBA, ActiveX, VML, 차트, 관계 파일을 비롯한 나머지 ZIP 항목은 압축된 바이트 그대로 복사합니다. 수정 없이 저장하면 원본 전체를 그대로 복사합니다.
- `.xls`는 `SpinelExcel.open`에서 열고 같은 방식으로 시트 목록과 값을 읽습니다. BIFF8 시트의 저장된 수식 결과와 날짜 일련번호도 읽습니다. `.xls`는 읽기 전용입니다.
- 표준 ZIP32의 STORED 및 DEFLATE 항목과 UTF-8 OOXML을 지원합니다. BIFF8 이전 형식, ZIP64, 분할 ZIP, 암호화된 문서, 빈 통합 문서 생성은 지원 범위에서 제외합니다.

## 검증

```sh
spin test
make test
# 로컬 Spinel 체크아웃을 사용하는 경우
make test SPINEL=../spinel/spinel
```

테스트는 Spinel로 빌드한 실행 파일로 두 형식의 셀 읽기, 수정, 저장, 재열기를 확인합니다. 테스트에서만 Python 표준 라이브러리로 ZIP 입력을 만들고 저장된 ZIP의 체크섬과 수정 대상 외 파트를 원본과 비교합니다.

기존 `.xlsm` 파일의 사본으로도 확인할 수 있습니다. 다음 예시는 `Data!B3`를 수정하고, 그 시트 XML을 제외한 ZIP 항목의 바이트를 원본과 비교합니다.

```sh
spinel --strict-require test/support/file_round_trip.rb -o /tmp/spinel-excel-round-trip
/tmp/spinel-excel-round-trip input.xlsm /tmp/checked.xlsm Data B3
python3 test/fixtures.py verify input.xlsm /tmp/checked.xlsm xl/worksheets/sheet1.xml
```

대용량 파일은 다음 명령으로 읽기, 수정·저장, 재열기에 걸린 시간을 각각 측정할 수 있습니다.

```sh
spinel --strict-require -I . test/support/measure_round_trip.rb -o /tmp/spinel-excel-measure
/tmp/spinel-excel-measure input.xlsm /tmp/measured.xlsm Data A13
```
