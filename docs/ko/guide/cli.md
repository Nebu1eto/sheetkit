# CLI 도구

SheetKit은 터미널에서 Excel (.xlsx) 파일을 직접 다룰 수 있는 커맨드라인 도구를 포함합니다. CLI를 통해 코드를 작성하지 않고도 일반적인 워크북 작업을 빠르게 수행할 수 있습니다.

## 설치

`cli` feature를 활성화하여 소스에서 빌드합니다:

```bash
cargo install sheetkit --features cli
```

또는 로컬에서 빌드합니다:

```bash
cargo build --release --package sheetkit --features cli
```

바이너리는 `target/release/sheetkit` 경로에 생성됩니다.

## 명령어

### info

시트 이름, 활성 시트, 문서 속성 등 워크북 정보를 표시합니다.

```bash
sheetkit info report.xlsx
```

출력 예시:

```
File: report.xlsx
Sheets: 3
  1: Summary (active)
  2: Data
  3: Charts
Creator: John Smith
Modified: 2025-01-15T10:30:00Z
```

### sheets

워크북의 모든 시트 이름을 한 줄에 하나씩 출력합니다.

```bash
sheetkit sheets report.xlsx
```

출력 예시:

```
Summary
Data
Charts
```

스크립팅에 활용할 수 있습니다:

```bash
for sheet in $(sheetkit sheets report.xlsx); do
  sheetkit convert report.xlsx -f csv -o "${sheet}.csv" --sheet "$sheet"
done
```

### read

시트 데이터를 읽어서 표시합니다. 기본적으로 활성 시트를 탭 구분 형식으로 출력합니다.

```bash
# 활성 시트를 테이블로 읽기
sheetkit read report.xlsx

# 특정 시트 읽기
sheetkit read report.xlsx --sheet Data

# CSV 형식으로 출력
sheetkit read report.xlsx --format csv
```

옵션:

| 플래그 | 단축 | 설명 |
|--------|------|------|
| `--sheet <name>` | `-s` | 읽을 시트 (기본값: 활성 시트) |
| `--format <fmt>` | `-f` | 출력 형식: `table` (기본값), `csv`, `json` |

파이프나 파일로 보내는 CSV는 원래 바이트를 그대로 유지합니다. stdout이 대화형 터미널이면 `--format csv`는 CSV 안의 터미널 제어 문자(레코드 구분자인 LF를 제외한 C0 제어 문자, DEL, C1 제어 문자, 아래에 나열한 양방향 제어 문자와 보이지 않는 서식 문자)를 escape하므로 셀 텍스트가 터미널을 조작할 수 없습니다. escape한 출력도 다른 CSV 출력과 마찬가지로 64 MiB로 제한되며, 이를 넘으면 오류로 멈춥니다. 정확한 바이트가 필요하면 출력을 리디렉션하거나 `convert`를 사용하세요.

사람이 읽는 출력(`info`, `sheets`, `get`, `read`의 표 출력, 오류 메시지)은 제어 문자를 `\xNN`으로, Unicode 양방향 제어 문자와 보이지 않는 서식 문자 U+061C, U+200B, U+200E, U+200F, U+202A~U+202E, U+2060~U+2064, U+2066~U+2069, U+FEFF를 `\u{XXXX}`로 표시합니다. 그래서 화면에서 텍스트 순서가 바뀌거나 일부가 숨겨지지 않습니다. JSON 출력은 이런 문자를 `\uXXXX` escape로 쓰므로 파싱하면 원래 텍스트와 같습니다.

### get

단일 셀 값을 가져옵니다.

```bash
sheetkit get report.xlsx Sheet1 A1
```

셀 값이 stdout으로 출력됩니다. 빈 셀은 출력이 없습니다. 정수인 숫자 값은 소수점 없이 표시됩니다. 불리언 값은 `TRUE` 또는 `FALSE`로 표시됩니다.

### set

셀 값을 설정하고 새 파일로 저장합니다.

```bash
sheetkit set report.xlsx Sheet1 A1 "New Title" -o updated.xlsx
```

값은 자동으로 해석됩니다:

- `TRUE` / `FALSE` (대소문자 무관)는 불리언으로 저장됩니다.
- 유효한 숫자는 숫자 값으로 저장됩니다.
- 그 외의 값은 문자열로 저장됩니다.

옵션:

| 플래그 | 단축 | 설명 |
|--------|------|------|
| `--output <path>` | `-o` | 출력 파일 경로 (필수) |

### convert

시트를 다른 형식으로 변환합니다.

```bash
# 활성 시트를 CSV로 변환
sheetkit convert report.xlsx -f csv -o output.csv

# 특정 시트를 변환
sheetkit convert report.xlsx -f csv -o data.csv --sheet Data
```

옵션:

| 플래그 | 단축 | 설명 |
| -------- | ------ | ------ |
| `--format <fmt>` | `-f` | 대상 형식: `csv` (필수) |
| `--output <path>` | `-o` | 출력 파일 경로 (필수) |
| `--sheet <name>` | `-s` | 변환할 시트 (기본값: 활성 시트) |

## 신뢰할 수 있는 파일 열기

CLI는 기본적으로 파일을 `untrusted`로 열어 SheetKit의 유한한 기본 제한을 적용합니다. 신뢰할 수 있는 출처의 큰 파일은 전역 플래그 `--trusted`를 지정하세요. 모든 명령(`info`, `sheets`, `read`, `get`, `set`, `convert`)에 적용되며, 명령 앞이나 뒤 어디에 써도 됩니다.

```bash
sheetkit --trusted convert big.xlsx -f csv -o big.csv
sheetkit read big.xlsx --sheet Data --trusted
```

| 플래그 | 설명 |
|--------|------|
| `--trusted` | 입력 파일을 신뢰할 수 있는 출처의 파일로 보고 SheetKit의 기본 수량 제한을 해제합니다 |

- `read`와 `get`은 출력이 터미널이나 pipe로 가므로 출력 제한(64 MiB)을 `--trusted`에서도 유지합니다.
- `convert`는 `--trusted`에서 CSV 출력 크기를 제한하지 않습니다. `set`은 trusted 저장 제한으로 저장합니다.
- `--trusted` 없이 실행한 명령이 `--trusted`로 해제되는 제한에 걸리면, stderr에 오류를 출력하고(SheetKit 기본 제한의 오류라면 끝에 [안내 문구](./trust-levels.md#제한-오류의-안내-문구)가 붙습니다) 다음 줄에 다음 안내를 출력합니다.

```text
hint: if the file comes from a trusted source, rerun with --trusted
```

`read`와 `get`의 출력 제한처럼 `--trusted`에서도 유지되는 제한에 걸렸을 때는 이 줄을 출력하지 않습니다.

신뢰 수준이 해제하는 제한과 유지되는 검사는 [신뢰 수준](./trust-levels.md)에 있습니다.

## 종료 코드

| 코드 | 의미 |
|------|------|
| 0 | 성공 |
| 1 | 오류 (잘못된 파일, 존재하지 않는 시트, 잘못된 셀 참조 등) |

오류 메시지는 stderr로 출력됩니다.

## 사용 예시

```bash
# 알 수 없는 스프레드시트를 빠르게 확인
sheetkit info data.xlsx
sheetkit sheets data.xlsx
sheetkit read data.xlsx | head -5

# 스크립트에서 특정 값 추출
total=$(sheetkit get data.xlsx Summary B10)
echo "Total: $total"

# 셀을 업데이트하고 내보내기
sheetkit set template.xlsx Report A1 "Q4 2025" -o report.xlsx
sheetkit convert report.xlsx -f csv -o report.csv

# 모든 시트를 CSV로 내보내기
for sheet in $(sheetkit sheets workbook.xlsx); do
  sheetkit convert workbook.xlsx -f csv -o "${sheet}.csv" --sheet "$sheet"
done
```
