CLI 도구
========

SheetKit은 별도 코드를 작성하지 않고도 터미널에서 Excel(`.xlsx`) 파일을 직접
조회, 수정, 변환할 수 있는 커맨드라인 도구를 제공합니다.


설치
----

`cli` feature를 활성화해 소스에서 바이너리를 설치하세요.

~~~~ bash
cargo install sheetkit --features cli
~~~~

저장소 로컬 환경에서 릴리스 바이너리를 직접 빌드할 수도 있습니다.

~~~~ bash
cargo build --release --package sheetkit --features cli
~~~~

빌드가 끝나면 `target/release/sheetkit` 경로에 실행 파일이 생성됩니다.


명령어
------

모든 하위 명령은 전역 플래그 `--trusted`를
지원합니다([신뢰할 수 있는 파일 열기](#신뢰할-수-있는-파일-열기) 참고).

### info

시트 목록, 활성 시트, 문서 속성 등 워크북 메타데이터를 출력합니다.

~~~~ bash
sheetkit info report.xlsx
~~~~

실행하면 다음과 같은 결과가 출력됩니다.

~~~~ text
File: report.xlsx
Sheets: 3
  1: Summary (active)
  2: Data
  3: Charts
Creator: John Smith
Modified: 2025-01-15T10:30:00Z
~~~~

`info` 명령이 지원하는 옵션은 다음과 같습니다.

| 플래그           | 단축 | 설명                                 |
| ---------------- | ---- | ------------------------------------ |
| `--format <fmt>` | `-f` | 출력 형식(`text` 기본값 또는 `json`) |

### sheets

워크북의 모든 시트 이름을 한 줄에 하나씩 출력합니다.

~~~~ bash
sheetkit sheets report.xlsx
~~~~

실행하면 다음과 같은 결과가 출력됩니다.

~~~~ text
Summary
Data
Charts
~~~~

셸 스크립트에서 공백이 포함된 시트 이름을 안전하게 처리하려면 `IFS=`와
`read -r`로 한 줄씩 읽으세요. `jq` 같은 JSON 도구로 처리하려면 `--format json`
옵션을 사용할 수 있습니다.

~~~~ bash
while IFS= read -r sheet; do
  sheetkit convert report.xlsx -f csv -o "${sheet}.csv" --sheet "$sheet"
done < <(sheetkit sheets report.xlsx)
~~~~

`sheets` 명령이 지원하는 옵션은 다음과 같습니다.

| 플래그           | 단축 | 설명                                 |
| ---------------- | ---- | ------------------------------------ |
| `--format <fmt>` | `-f` | 출력 형식(`text` 기본값 또는 `json`) |

### read

시트 데이터를 읽어 출력합니다. 기본값에서는 활성 시트를 탭으로 구분한 테이블
형식으로 표시합니다.

~~~~ bash
# 활성 시트를 테이블로 읽기
sheetkit read report.xlsx

# 특정 시트 읽기
sheetkit read report.xlsx --sheet Data

# CSV 형식으로 출력
sheetkit read report.xlsx --format csv

# JSON 형식으로 출력
sheetkit read report.xlsx --format json
~~~~

`read` 명령이 지원하는 옵션은 다음과 같습니다.

| 플래그                          | 단축 | 설명                                                                                                  |
| ------------------------------- | ---- | ----------------------------------------------------------------------------------------------------- |
| `--sheet <name>`                | `-s` | 읽을 시트(기본값: 활성 시트)                                                                          |
| `--format <fmt>`                | `-f` | 출력 형식(`table` 기본값, `csv`, `json`)                                                              |
| `--csv-formula-policy <policy>` | —    | CSV 수식 필드 처리(`spreadsheet-safe` 기본값으로 수식 문자열 무력화, 또는 `raw-exchange`로 원문 유지) |

파이프나 파일로 출력하는 CSV는 바이트 단위로 원본을 그대로 유지합니다. 반면
표준 출력이 대화형 터미널이면 `--format csv`는 셀 텍스트가 터미널 제어 시퀀스를
실행하지 못하도록 CSV 안의 제어 문자를 이스케이프합니다. 구체적으로 LF 레코드
구분자를 제외한 C0 제어 문자, DEL, C1 제어 문자, 아래에 나열한 양방향 제어
문자와 보이지 않는 서식 문자를 이스케이프합니다. 이스케이프된 CSV 출력도 64 MiB
제한을 적용받으며 이를 넘으면 오류로 중단되므로, 정확한 바이트가 필요하면 표준
출력을 리디렉션하거나 `convert` 명령을 사용하세요.

사람이 읽는 출력(`info`, `sheets`, `get`, `read`의 테이블 출력, 오류 메시지)은
제어 문자를 `\xNN`으로, 보이지 않는 서식 문자와 양방향 제어 문자를 `\u{XXXX}`로
표시해 화면에서 텍스트 순서가 바뀌거나 일부가 숨겨지는 것을 막습니다. 적용
대상은 U+061C, U+200B, U+200E, U+200F, U+202A–U+202E, U+2060–U+2064,
U+2066–U+2069, U+FEFF입니다. JSON 출력은 이 문자를 `\uXXXX` 이스케이프로
기록하므로 파싱하면 원래 텍스트와 일치합니다.

### get

단일 셀 값을 조회합니다.

~~~~ bash
sheetkit get report.xlsx Sheet1 A1
~~~~

이 명령은 셀 값을 표준 출력에 출력하며, 빈 셀일 때는 아무것도 출력하지
않습니다. 정수인 숫자는 불필요한 소수점 없이 표시되고, 불리언 값은 `TRUE` 또는
`FALSE`로 출력됩니다.

`get` 명령이 지원하는 옵션은 다음과 같습니다.

| 플래그           | 단축 | 설명                                 |
| ---------------- | ---- | ------------------------------------ |
| `--format <fmt>` | `-f` | 출력 형식(`text` 기본값 또는 `json`) |

### set

셀 값을 수정하고 결과를 새 파일로 저장합니다.

~~~~ bash
sheetkit set report.xlsx Sheet1 A1 "New Title" -o updated.xlsx
~~~~

`set` 명령은 입력 문자열을 보고 셀 타입을 자동으로 판별합니다.

 -  대소문자를 구분하지 않고 `TRUE` 또는 `FALSE`이면 불리언으로 저장합니다.
 -  음수를 포함한 유한한 숫자는 숫자 값으로 저장합니다.
 -  `NaN`, `inf`, `1e999`처럼 너무 큰 숫자를 포함해 그 외의 값은 문자열로
    저장합니다.

`-`로 시작하면서 단순한 음수가 아닌 값(예: `-.5`, `-1e-5`, `-draft`)은 옵션으로
해석됩니다. 이런 값은 `--` 뒤 맨 끝에 두세요.

~~~~ bash
sheetkit set report.xlsx Sheet1 B2 -5 -o updated.xlsx
sheetkit set report.xlsx Sheet1 B3 -o updated.xlsx -- -draft
~~~~

`set` 명령이 지원하는 옵션은 다음과 같습니다.

| 플래그            | 단축 | 설명                 |
| ----------------- | ---- | -------------------- |
| `--output <path>` | `-o` | 출력 파일 경로(필수) |

### convert

시트를 다른 형식으로 변환합니다.

~~~~ bash
# 활성 시트를 CSV로 변환
sheetkit convert report.xlsx -f csv -o output.csv

# 특정 시트를 변환
sheetkit convert report.xlsx -f csv -o data.csv --sheet Data
~~~~

`convert` 명령이 지원하는 옵션은 다음과 같습니다.

| 플래그                          | 단축 | 설명                                                                                                  |
| ------------------------------- | ---- | ----------------------------------------------------------------------------------------------------- |
| `--format <fmt>`                | `-f` | 대상 형식(`csv`, 필수)                                                                                |
| `--output <path>`               | `-o` | 출력 파일 경로(필수)                                                                                  |
| `--sheet <name>`                | `-s` | 변환할 시트(기본값: 활성 시트)                                                                        |
| `--csv-formula-policy <policy>` | —    | CSV 수식 필드 처리(`spreadsheet-safe` 기본값으로 수식 문자열 무력화, 또는 `raw-exchange`로 원문 유지) |

`convert`는 `set`이 워크북을 저장할 때와 같은 방식으로 출력합니다. 임시 파일에
먼저 쓰고 마지막에 출력 파일을 교체하므로, 실행이 실패해도 기존 파일은 그대로
남습니다. 새 파일에는 umask에 따른 권한이 적용되고, 기존 파일은 원래 권한을
유지합니다. 출력 경로가 심볼릭 링크이면 링크가 가리키는 파일을 교체하며, 이때
두 파일의 확장자가 같아야 합니다. 출력 경로가 입력 파일을 가리키면 오류가
발생합니다.


신뢰할 수 있는 파일 열기
------------------------

모든 CLI 명령은 기본적으로 입력 파일을 `untrusted` 상태로 열어 SheetKit의
유한한 기본 제한을 적용합니다. 신뢰할 수 있는 출처의 큰 파일을 다루려면 하위
명령 앞이나 뒤에 전역 `--trusted` 플래그를 전달하세요.

~~~~ bash
sheetkit --trusted info big-export.xlsx
sheetkit convert big-export.xlsx -f csv -o big-export.csv --trusted
~~~~

전역 플래그는 모든 하위 명령에 공통으로 적용됩니다.

| 플래그      | 설명                                                                      |
| ----------- | ------------------------------------------------------------------------- |
| `--trusted` | 입력 파일을 신뢰할 수 있는 출처로 간주하고 SheetKit의 기본 수량 제한 해제 |

 -  `--trusted`는 `info`, `sheets`, `read`, `get`, `set`, `convert`에 모두
    적용됩니다.
 -  `read`와 `get`은 터미널이나 파이프로 출력하므로 `--trusted` 상태에서도 64
    MiB 출력 상한을 유지합니다.
 -  `convert`는 `--trusted`에서 CSV 출력 크기 상한을 해제하며, `set`은
    `trusted` 저장 제한으로 저장합니다.
 -  `--trusted` 없이 실행한 명령이 `--trusted`로 해제되는 제한에 걸리면 표준
    오류에 오류 메시지(SheetKit 기본 제한이라면 끝에
    [안내 문구](./trust-levels.md#제한-오류의-안내-문구) 포함)와 함께 다음 줄을
    출력합니다.

~~~~ text
hint: if the file comes from a trusted source, rerun with --trusted
~~~~

`read`와 `get`의 64 MiB 출력 상한처럼 `--trusted`에서도 유지되는 제한에 걸렸을
때는 이 안내 줄을 출력하지 않습니다. 신뢰 수준별 해제 항목과 유지되는 검사는
[신뢰 수준](./trust-levels.md)에서 확인하세요.


종료 코드
---------

CLI는 실행 결과에 따라 다음 종료 코드를 반환합니다.

| 코드 | 의미                                                                 |
| ---- | -------------------------------------------------------------------- |
| `0`  | 성공                                                                 |
| `1`  | 오류(잘못된 파일, 없는 시트, 잘못된 셀 참조, 거부된 출력 경로 등)    |
| `2`  | 잘못된 사용법(알 수 없는 명령이나 옵션, 누락된 인수, 인수 없이 실행) |

오류 메시지는 표준 오류로 출력됩니다. `sheetkit read data.xlsx | head -5`처럼
출력 파이프가 먼저 닫히면 오류를 출력하지 않고 `0`으로 종료합니다.


사용 예시
---------

주요 CLI 활용 예시는 다음과 같습니다.

~~~~ bash
# 알 수 없는 스프레드시트 빠르게 확인
sheetkit info data.xlsx
sheetkit sheets data.xlsx
sheetkit read data.xlsx | head -5

# 스크립트에서 특정 셀 값 추출
total=$(sheetkit get data.xlsx Summary B10)
echo "Total: $total"

# 셀 값 업데이트 후 CSV로 내보내기
sheetkit set template.xlsx Report A1 "Q4 2025" -o report.xlsx
sheetkit convert report.xlsx -f csv -o report.csv

# 시트 이름의 공백을 보존하며 모든 시트를 CSV로 내보내기
while IFS= read -r sheet; do
  sheetkit convert workbook.xlsx -f csv -o "${sheet}.csv" --sheet "$sheet"
done < <(sheetkit sheets workbook.xlsx)
~~~~
