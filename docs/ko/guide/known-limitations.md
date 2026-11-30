# 알려진 제한 사항

이 문서는 사용자가 관찰할 수 있는 SheetKit의 알려진 제한 사항을 정리합니다. 각 항목에는 영향, 가능한 경우 우회 방법, 상태를 적습니다. 상태는 현재 계획에 없는 제한이면 **예정된 작업이 없습니다**, SheetKit이 의도적으로 유지하는 제한이면 **설계대로 동작합니다**입니다. Excel과 결과가 다른 수식은 [Excel 호환성](./excel-compatibility.md)에 정리되어 있으며, 여기에는 큰 수식 engine 제한만 다시 적습니다.

## 수식 engine

### 빈 셀이 아닌 값의 일부 결과가 Excel과 다릅니다

1.1은 빈 셀을 Excel과 같은 방식으로 다룹니다([1.1 마이그레이션](./migration-v1-1.md#빈-셀-처리)). Microsoft Excel 16.115 for Mac으로 2026-11-17에 비교했을 때, 빈 셀과 관계없는 다음 경우는 결과가 여전히 다릅니다.

- 텍스트 조건과 와일드카드 조건이 숫자, 불리언, 오류 셀에도 맞습니다.
- 숫자 조건이 텍스트 셀을 사전순으로 비교합니다.
- `"<>5"` 조건이 텍스트 `"5"`를 세지 않습니다.
- `AND`, `OR`이 참조 안의 텍스트를 무시하지 않습니다.
- 근사 조회가 타입이 다른 값끼리도 비교합니다. Excel은 조회 값과 같은 타입만 비교합니다.
- 결과 벡터가 짧은 `LOOKUP`은 `#N/A`를 반환합니다. Excel은 벡터를 늘려서 읽습니다.
- 범위 모양이 서로 다른 `SUMIFS`, `COUNTIFS`가 계산됩니다. Excel은 `#VALUE!`를 반환합니다.
- 숫자를 받은 `HOUR`, `MINUTE`, `SECOND`가 `#VALUE!`를 반환합니다.
- `evaluate_formula`는 배열 계산을 하지 않습니다. 예를 들어 Excel의 Evaluate는 `SUM(BE1:BE3+1)`을 배열로 계산하지만 SheetKit은 하지 않습니다. 하나의 값이 필요한 자리의 범위는 첫 셀을 사용하며, 이 값은 Excel이 반환하는 배열의 첫 요소와 같습니다.

Excel의 근사 조회는 이진 탐색입니다. SheetKit은 빈 셀을 건너뛰며 앞에서부터 차례로 찾으므로 두 결과는 정렬된 데이터에서만 같습니다. Excel과의 비교도 정렬된 데이터로만 했습니다.

- **영향**: 이런 입력에서는 Excel에서 다시 계산하기 전까지 cached value가 Excel과 다릅니다.
- **우회 방법**: SheetKit에는 없습니다. SheetKit의 cached value가 중요하다면 이 입력을 피하세요.
- **상태**: 예정된 작업이 없습니다.

### untrusted 워크북은 범위 사용량을 넓이로 셉니다

열 전체 참조(`A:A`)와 행 전체 참조(`1:1`)는 계산됩니다. 평가기는 범위 안에서 값이 있는 셀만 읽지만, 수식 제한은 범위 넓이로 사용량을 셉니다. 셀 한 칸을 32바이트로 세므로 열 전체 참조 하나는 `per_formula_read_bytes`에서 32 MiB, `operation_range_cells`에서 1,048,576칸을 사용합니다. untrusted 기본값에서는 수식 하나에 열 전체 참조 약 8개, 계산 한 번 전체에 약 256개까지 들어가며, 시트 전체 범위는 거부됩니다.

- **영향**: 열 전체 참조가 많은 큰 워크북을 untrusted로 계산하면 안내 문구가 붙은 리소스 제한 오류가 날 수 있습니다.
- **우회 방법**: 신뢰할 수 있는 파일은 [trusted로 여세요](./trust-levels.md). untrusted에서는 `operationRangeCells`, `perFormulaReadBytes`를 높이세요.
- **상태**: 설계대로 동작합니다.

### `occupied_cells`를 구현하지 않은 provider는 모든 칸을 읽습니다

Rust에서 직접 구현한 `CellDataProvider`가 `occupied_cells`를 구현하지 않으면, 평가기는 범위마다 넓이 전체를 한 칸씩 읽습니다. 시트 전체 범위라면 `get_cell`을 17,179,869,184번 호출합니다. 공개 helper `Evaluator::expand_range`, `Evaluator::flatten_args_to_values`, `functions::collect_criteria_range_values`도 범위의 모든 칸에 값을 하나씩 만듭니다. 메모리 overcommit을 허용하는 시스템에서는 trusted 워크북에서 아주 넓은 범위로 이 helper를 호출하면 오류 대신 운영체제가 프로세스를 종료할 수 있습니다.

- **영향**: 이런 provider와 helper는 큰 범위의 모든 칸을 하나씩 다룹니다.
- **우회 방법**: `occupied_cells`를 구현하세요. [사용자 정의 셀 데이터 provider](../api-reference/advanced.md#사용자-정의-셀-데이터-provider)를 참고하세요.
- **상태**: 설계대로 동작합니다.

### Array constant는 평가되지 않습니다

`SUM({1,2;3,4})`처럼 array constant가 있는 수식은 `evaluate_formula`에서 수식 parse 오류를 반환하며, `calculate_all`도 계산하지 못합니다.

- **영향**: 위와 같습니다. 수식 text는 그대로 저장됩니다.
- **우회 방법**: 상수를 cell에 넣고 그 range를 참조하세요.
- **상태**: 예정된 작업이 없습니다.

### 오류 인수와 일부 날짜, 텍스트 경계 입력

텍스트 함수는 텍스트 인수로 받은 오류를 그대로 전파하지만, `LEFT("abc",1/0)`처럼 숫자 인수에 들어온 오류는 오류 값이 아닌 평가 오류로 나타납니다. `COUNT`와 `SUM`은 SheetKit의 기본 숫자 표기만 숫자 텍스트로 인식하므로, Excel이 세는 `" 3 "`, `"50%"`, `"1,000"`, `"(5)"`, `"12:00"`은 세지 않습니다. `EDATE(1/0,1)`과 `YEAR(1/0)`은 `#DIV/0!` 대신 `#VALUE!`를 반환합니다. `NETWORKDAYS`, `WEEKDAY`, `WEEKNUM`은 아직 calendar 산술을 사용하므로 serial 0을 거부하고 1900년 3월 이전의 요일이 Excel과 다릅니다. Excel 결과를 포함한 전체 목록은 [Excel 호환성](./excel-compatibility.md)에 있습니다.

- **영향**: Excel에서 workbook을 다시 계산하기 전까지 이 입력의 cached value가 Excel과 다릅니다.
- **우회 방법**: SheetKit에는 없습니다. SheetKit의 cached value가 중요하다면 이 입력을 피하세요.
- **상태**: 예정된 작업이 없습니다.

### `TODAY`와 `NOW`의 시간대 캐시, UTC 폴백, 미검증 Windows DST 설정

`TODAY()`와 `NOW()`는 `jiff::tz::TimeZone::system()`으로 로컬 시간대를 읽습니다. 먼저 성공적으로 조회한 시간대 캐시를 최대 5분간 재사용하며, 캐시가 비었거나 만료된 경우 `TZ` 환경 변수가 설정되어 있으면 Windows를 포함해 그 값을 플랫폼 설정보다 먼저 확인하고, 그렇지 않으면 플랫폼 설정을 사용합니다. jiff는 선택한 시간대 데이터베이스에서 시간대 이름을 조회하며, 이 데이터베이스는 번들에 포함된 것일 수 있습니다. 설정된 `TZ`를 해석할 수 없거나 플랫폼 조회에 실패하면 캐시하지 않고 UTC처럼 동작하는 `Etc/Unknown`을 반환합니다. Windows에서는 jiff가 Windows 시간대 키를 IANA 시간대로 매핑하며, Windows의 자동 일광 절약 시간제(DST) 조정을 끈 상태의 동작은 검증되지 않았습니다. 1970년 이전이거나 jiff의 범위(`-009999-01-02T01:59:59Z`~`9999-12-30T22:00:00.999999999Z`)를 벗어난 시계 값은 더 이상 panic을 일으키지 않으며(1.0.1은 1970년 이전 시계에서 panic했습니다), 범위 밖의 시계에서는 `TODAY()`와 `NOW()`가 `#NUM!`을 반환합니다.

- **영향**: 시간대 조회가 한 번 성공한 뒤 실행 중에 `TZ`나 시스템 시간대를 바꾸면 `TODAY()`와 `NOW()`에 반영되기까지 최대 5분이 걸릴 수 있습니다. 잘못된 `TZ`는 호스트 시간대로 폴백하지 않고 `Etc/Unknown`(UTC처럼 동작)을 반환하며(1.0.1에서는 Unix의 `chrono`가 잘못된 `TZ` 뒤에 호스트 시간대를 시도하고 그것도 실패할 때만 UTC를 기본값으로 사용했으며 Windows에서는 `TZ`를 읽지 않았습니다), 플랫폼 시간대 조회에 실패해도 UTC처럼 동작합니다. 자동 DST 조정을 끈 Windows 환경은 검증되지 않았습니다.
- **우회 방법**: 이전에 캐시한 시간대를 재사용하지 않도록 프로세스를 시작하기 전에 `TZ`에 유효한 시간대를 설정하세요.
- **상태**: `jiff::tz::TimeZone::system()`의 동작입니다. Windows의 자동 일광 절약 시간제(DST) 조정을 끈 상태의 동작은 검증되지 않았습니다.

## 구조 편집

### Pivot table은 행과 열의 삽입, 삭제에 맞춰 갱신되지 않습니다

`insert_rows`, `remove_row`, `insert_cols`, `remove_col`은 pivot table 위치와 pivot cache source range를 바꾸지 않습니다.

- **영향**: Pivot table이나 source data의 위쪽 또는 왼쪽을 편집하면 pivot table이 이전 좌표를 가리킵니다.
- **우회 방법**: 편집 후 `delete_pivot_table`로 pivot table을 삭제하고 `add_pivot_table`로 다시 추가하거나, Excel에서 새로 고치세요.
- **상태**: 예정된 작업이 없습니다.

### Table 안에 열을 삽입해도 table column이 추가되지 않습니다

Table 안에서 `insert_cols`를 호출하면 table range는 넓어지지만 `tableColumn` 항목은 추가되지 않습니다. `E1:F3`의 두 열 table에서 `insert_cols("Sheet1", "F", 1)`을 호출하면 range는 `E1:G3`이 되고 column은 두 개로 남습니다. Excel 16.114는 이 결과를 열 때 "We found a problem with some content"를 표시하고 파일을 복구했습니다.

- **영향**: 저장된 파일은 Excel에서 복구가 필요합니다.
- **우회 방법**: Table 밖에 열을 삽입하거나, `delete_table`로 table을 삭제한 뒤 새 column 목록으로 다시 추가하세요.
- **상태**: 예정된 작업이 없습니다.

### Shared formula의 master cell을 삭제해도 dependant가 다시 쓰이지 않습니다

Excel이 쓴 파일에서는 아래나 옆으로 채운 수식이 master cell 하나에 저장되고 다른 cell이 이를 공유하는 경우가 많습니다. `remove_row`나 `remove_col`이 master cell을 삭제하면 나머지 cell은 여전히 shared formula를 참조하지만, 그 수식을 정의하는 cell은 더 이상 없습니다.

- **영향**: SheetKit으로 읽을 때 dependant cell의 수식 text가 사라지며, Excel이 파일 복구가 필요하다고 보고할 수 있습니다.
- **우회 방법**: 편집 전에 `set_cell_formula`로 dependant cell의 수식을 명시적으로 설정하세요. SheetKit은 이를 일반 수식으로 씁니다.
- **상태**: 예정된 작업이 없습니다.

### Streaming reader는 shared formula를 해석하지 않습니다

`open_sheet_reader`(Node.js에서는 `openSheetReader`)는 다른 cell의 수식을 공유하는 cell을 캐시된 값으로만 읽습니다. `get_cell_value`, `get_rows`, `get_cols` 같은 다른 읽기 API는 위치에 맞게 이동된 수식을 반환합니다.

- **영향**: Excel에서 아래나 옆으로 채운 shared formula cell은 stream으로 읽은 행에서 수식 없이 나타납니다.
- **우회 방법**: 해당 cell은 `get_cell_value`, `get_rows`, `get_cols`로 읽으세요.
- **상태**: 예정된 작업이 없습니다.

### 삭제된 구간 안의 위치는 `#REF!`가 되지 않고 이동합니다

삭제된 행이나 열을 가리키는 고정 pane, selection, drawing anchor(chart, image, shape), sparkline 위치, 내부 hyperlink 대상은 삭제 구간 바로 다음 행이나 열로 이동합니다. 반면 수식은 `#REF!`가 됩니다.

- **영향**: 내부 hyperlink나 sparkline이 편집 전과 다른 cell을 가리킬 수 있습니다.
- **우회 방법**: 삭제 영역을 가리키던 내부 hyperlink와 sparkline을 확인하고 편집 후 다시 설정하세요.
- **상태**: 예정된 작업이 없습니다.

### 일부 차트 참조는 행과 열의 삽입, 삭제에 맞춰 갱신되지 않습니다

`insert_rows`, `remove_row`, `duplicate_row`, `insert_cols`, `remove_col`은 차트 series 참조(series 이름, category, 값, X 값, Y 값, bubble 크기)를 이동합니다. 차트 제목 참조, 다단계 category 참조, data label 범위, 오차 막대 범위, Excel 2013 확장 참조(`c15` namespace)는 바꾸지 않습니다. `add_chart`로 만든 차트와 파일에서 읽은 차트 모두 해당합니다.

- **영향**: 참조하는 cell보다 위나 왼쪽을 편집하면 이 참조는 계속 이전 좌표를 가리킵니다.
- **우회 방법**: 편집한 뒤 Excel에서 이 참조를 고치세요.
- **상태**: 예정된 작업이 없습니다.

### 차트의 category 열 전체를 삭제하면 `#REF!`가 기록됩니다

`remove_col`이 series의 category를 모두 담은 열을 삭제하면 series의 category 참조는 `Sheet1!#REF!`가 됩니다. Excel은 이 파일을 열지만 category 참조를 빈 값으로 표시합니다. 반면 Excel에서 같은 열을 삭제하면 Excel은 series에서 category를 제거합니다.

- **영향**: series에서 category 참조가 사라지지 않고 잘못된 참조로 남습니다.
- **우회 방법**: Excel에서 category를 다시 지정하세요. `add_chart`로 만든 차트라면 `delete_chart`로 지운 뒤 삭제한 열을 빼고 다시 추가하세요.
- **상태**: 예정된 작업이 없습니다.

### Table을 삭제해도 totals row 내용이 남습니다

`delete_table`은 table 정의를 제거하지만 `SUBTOTAL(…,[Column])` 수식을 포함한 totals row cell은 남깁니다. Excel 16.114에서 이렇게 남은 수식은 `=SUBTOTAL(102,#REF!)`로 표시되었습니다.

- **영향**: 남은 수식이 Excel에서 `#REF!`를 표시합니다.
- **우회 방법**: `delete_table` 후 totals row cell을 지우세요.
- **상태**: 예정된 작업이 없습니다.

## Table, slicer, comment

### Calculated column 수식과 custom totals 수식은 설정할 수 없습니다

기존 table의 `calculatedColumnFormula`와 `totalsRowFormula`는 저장할 때 보존되지만 `TableConfig`에는 이에 해당하는 field가 없습니다. 그래서 `custom` totals 함수는 거부됩니다.

- **영향**: 새 table에 calculated column이나 custom totals 수식을 만들 수 없습니다.
- **우회 방법**: `set_cell_formula`로 cell에 수식을 쓰세요. Excel은 이를 calculated column으로 취급하지 않습니다.
- **상태**: 예정된 작업이 없습니다.

### Pivot table에 연결된 slicer는 저장할 때 pivot data를 잃습니다

SheetKit은 table slicer의 slicer cache만 model로 다룹니다. Pivot table에 연결된 slicer가 있는 workbook을 열고 저장하면, slicer cache가 pivot table 목록과 item data 없이 저장됩니다.

- **영향**: SheetKit을 거쳐 저장하면 pivot slicer의 연결과 item이 사라집니다.
- **우회 방법**: 없습니다. 이런 workbook은 SheetKit으로 저장하지 않거나 Excel에서 slicer를 다시 만드세요.
- **상태**: 예정된 작업이 없습니다.

### 같은 cell의 note 작업과 thread 작업은 함께 쓸 수 없습니다

Excel은 각 threaded comment를 `[Threaded comment]` placeholder가 들어 있는 legacy note와 함께 저장하며, 한 cell에는 note 또는 thread 중 하나만 둡니다. SheetKit도 같은 규칙을 적용합니다. Thread가 있는 cell에 `add_comment`나 `remove_comment`를 호출하면 `InvalidArgument`를 반환하고, 일반 note가 있는 cell에 `add_threaded_comment`를 호출해도 `InvalidArgument`를 반환합니다. Thread root를 삭제하면 Excel처럼 reply도 함께 삭제됩니다.

- **영향**: note를 thread로 덮어쓰거나 placeholder note를 직접 수정하던 코드는 이제 Excel에서 thread를 잃는 대신 오류를 받습니다.
- **우회 방법**: Thread를 추가하기 전에 note를 제거하세요. Thread가 있는 cell을 비우려면 `delete_threaded_comment`를 사용하세요. `get_comments`는 placeholder note를 반환하지 않으므로 thread가 있는 cell은 `get_threaded_comments`로 찾으세요.
- **상태**: 설계로 해결되었습니다.

## VBA

### 동아시아 codepage의 VBA source는 손실을 감수하고 decode됩니다

`get_vba_modules`는 codepage 1252와 65001(UTF-8)의 module source를 완전히 decode합니다. Codepage 932(일본어), 949(한국어), 936(중국어 간체)에서는 ASCII와 CP932 반각 가타카나만 유지되고, 다른 2바이트 문자는 U+FFFD로 바뀝니다. Module마다 `VbaProject::warnings` 항목이 바뀐 sequence 수를 보고합니다. 그 밖의 codepage는 warning과 함께 손실이 있는 UTF-8 decode로 대체됩니다.

- **영향**: 이 module의 비ASCII identifier, 문자열, comment를 읽을 수 없습니다. Workbook을 저장할 때 VBA project byte는 그대로 보존됩니다.
- **우회 방법**: `get_vba_project`로 원본 project를 읽고 codepage를 지원하는 도구로 decode하세요.
- **상태**: 예정된 작업이 없습니다.

## 파일 열기

### 압축 비율 검사는 크기 하한을 넘는 entry에만 적용됩니다

Entry별 압축 비율 제한(기본값 100:1)은 압축을 풀었을 때 하한(기본값 8 MiB)보다 큰 ZIP entry에만 적용됩니다. 더 작은 entry는 비율 검사를 받지 않지만 entry 크기 제한과 전체 크기 제한에는 계속 포함됩니다. 하한을 넘으면 비율은 entry 전체에 적용됩니다. 압축된 byte가 0인 비어 있지 않은 entry는 항상 거부되며, 하한을 `0`으로 지정하면 모든 entry를 검사합니다.

- **영향**: 8 MiB보다 크고 비율이 100:1을 넘는 반복적인 part가 있는 정상 파일은 기본값에서 거부됩니다.
- **우회 방법**: 신뢰할 수 있는 파일은 [trusted로 여세요](./trust-levels.md). trusted에서는 비율 제한이 없습니다. untrusted에서는 `OpenOptions::compression_ratio_floor_bytes`(Node: `compressionRatioFloorBytes`)로 하한을 높이거나 `OpenOptions::max_compression_ratio`(Node: `maxCompressionRatio`)로 비율을 더 큰 유한 값으로 높이세요.
- **상태**: 설계대로 동작합니다. 변경 예정은 없습니다.

### ZIP 구조는 part를 읽기 전에 검사됩니다

다음 archive는 열 때 거부됩니다.

- central directory가 허용된 entry당 1 KiB(untrusted 기본값 4,096개에서는 4 MiB이며, trusted 열기에서는 ZIP entry 수 제한이 유한한 경우에만 적용)보다 큰 archive
- entry끼리 local header나 데이터 바이트를 공유하거나 겹치는 archive
- 선언된 압축 크기가 central directory 시작 위치를 넘어가는 archive
- local file header가 central directory entry와 다른 archive. 이름, Unicode Path나 AES extra field, 암호화, data descriptor, UTF-8 flag, 압축 방식, CRC-32, 크기, 두 번째 ZIP64 extra field를 비교하며, 두 header가 모두 data descriptor flag를 설정한 경우에만 local header가 CRC-32와 크기를 0으로 둘 수 있습니다. local header를 읽는 도구가 SheetKit이 읽는 part의 이름을 다르게 해석하지 않고, 두 header가 모두 data descriptor에 맡기지 않는 한 같은 CRC-32와 크기를 읽도록 하는 검사입니다. data descriptor 자체와 central directory에 없는 local entry는 SheetKit이 읽지 않으므로 비교하거나 검사하지 않습니다.
- ZIP64 extra field가 둘 이상인 entry가 있는 archive
- EOCD 레코드가 파일 끝에서 65,557바이트(EOCD 레코드와 최대 길이의 ZIP 주석) 안에 없는 archive. 이 경우 `Could not find EOCD` 오류가 발생합니다.

ZIP64 extra field는 APPNOTE 4.5.3에 따라 32비트 필드 값이 `0xFFFFFFFF`인 크기와 offset에만 값을 제공합니다. 어떤 읽기 모드에서든 entry가 central directory에 선언된 크기보다 크게 압축이 풀리면 그 자리에서 읽기를 멈춥니다. 이 실패는 리소스 제한 오류가 아니라 ZIP 오류로 보고됩니다.

- **영향**: 규격을 따르는 ZIP writer는 entry마다 별도의 local header와 데이터를 쓰고, entry 하나의 central directory 메타데이터는 1 KiB보다 훨씬 작습니다. 따라서 이 검사에 걸리는 파일은 대부분 손상되었거나 의도적으로 조작된 파일입니다.
- **우회 방법**: `max_zip_entries`(Node.js: `maxZipEntries`)나 Rust의 `limits.archive_entries`를 높이면 central directory 크기 한도도 함께 높아지며, 유한한 entry 수 제한 없이 trusted로 열면 이 제한이 해제됩니다. 다른 검사는 끌 수 없습니다.
- **상태**: 설계대로 동작합니다.

### 보조 part는 UTF-8이고 well-formed여야 합니다

메모, threaded comment, person list, 표, 문서 속성, 피벗 테이블, 슬라이서, drawing, 차트 part는 워크시트나 shared string과 마찬가지로 엄격한 UTF-8로 디코딩합니다. UTF-16 같은 다른 인코딩으로 된 part나 well-formed가 아닌 part(예: `&foo;`처럼 선언되지 않은 entity 참조가 있는 part)는 읽지 않습니다. 그렇다고 버리지도 않습니다. 워크북은 그대로 열리고, 저장하면 그 part의 원래 바이트를 바꾸지 않고 다시 씁니다.

- **영향**: 그 part가 필요한 작업은 모든 읽기 모드에서 part 경로로 시작하는 메시지와 함께 `XmlDeserialize` 오류를 반환합니다. 메모에서는 `get_comments`, `add_comment`, `remove_comment`와 양식 컨트롤 작업이, threaded comment와 person list에서는 `get_threaded_comments`, `add_threaded_comment`, `delete_threaded_comment`, `resolve_threaded_comment`가, 표에서는 `get_tables`, `add_table`, `delete_table`, `add_slicer`가 해당합니다. 행이나 열의 삽입과 삭제, 시트 삭제도 그 part를 고쳐야 할 때는 같은 방식으로 실패합니다. Node.js 메서드는 같은 오류를 던집니다. 오류를 반환하지 않는 getter(`get_doc_props`, `get_app_props`, `get_custom_property`, `get_persons`, `get_pivot_tables`, 그림과 차트 getter)는 그 part가 없는 것처럼 동작합니다. `set_doc_props`, `set_app_props`, `set_custom_property`는 읽을 수 없는 속성 part를 전달받은 값으로 바꿉니다.
- **우회 방법**: SheetKit으로 열기 전에 다른 도구로 그 part를 UTF-8로 변환하세요.
- **상태**: 예정된 작업이 없습니다.

### Markup Compatibility는 해석되지 않습니다

SheetKit은 워크시트 셀 데이터 안의 `mc:AlternateContent`와 `mc:Ignorable`(ECMA-376 Part 3)을 처리하지 않습니다. `sheetData` 아래에서 `get_rows`는 `mc:AlternateContent`로 감싼 행을 건너뛰고, 스트리밍 reader는 모든 분기의 행을 반환하며, 워크북을 저장하면 그 행은 사라집니다. `mc:Ignorable`에 나열된 namespace의 셀 값 요소는 Markup Compatibility를 따르는 애플리케이션이라면 무시하지만, 두 reader 모두 이를 셀 값으로 읽고 저장할 때 일반 값으로 씁니다. 저장소에 있는 Excel 작성 fixture는 `x14ac:dyDescent`처럼 무시해도 되는 속성에만 Markup Compatibility를 쓰며, 이런 속성은 셀 값에 영향을 주지 않고 정상적으로 읽힙니다.

- **영향**: 조작된 파일에서는 SheetKit이 Excel 화면과 다른 셀 내용을 보고할 수 있고, SheetKit으로 한 번 저장하면 Excel에 보이는 내용이 바뀔 수 있습니다.
- **우회 방법**: SheetKit에는 없습니다. `sheetData` 안에서 Markup Compatibility를 쓰는 신뢰할 수 없는 파일이라면 SheetKit이 읽은 셀 데이터에 의존하지 마세요.
- **상태**: 예정된 작업이 없습니다.

### 해결됨: prefix가 있는 SpreadsheetML namespace

Root가 prefix가 있는 main namespace를 쓰는 worksheet, workbook part, shared string, style(예: `<x:worksheet xmlns:x="…">`)은 eager, lazy, stream 읽기 mode에서 모두 열리고 올바르게 읽히고 저장됩니다. Relationship namespace 선언이 빠진 part도 열립니다. 이 동작은 namespace 호환성 regression test로 검증됩니다.

### XML 1.1 워크시트와 `sheetData` 앞에 `conditionalFormatting`이 있는 워크시트는 더 느리게 열립니다

SheetKit은 Excel과 SheetKit이 쓰는 형태, 즉 스키마 순서를 따르는 XML 1.0 워크시트를 전용 reader로 읽습니다. XML 1.1로 선언된 워크시트와 `conditionalFormatting`이 `sheetData`보다 앞에 있는 워크시트는 quick-xml의 serde 역직렬화기를 쓰는 일반 경로로 읽으며, `sheetData`가 있으면 임시 파일에 옮겨 읽습니다. 두 경로는 같은 값과 같은 파싱 오류를 반환합니다. 일반 경로는 `sheetData`를 임시 파일에 옮길 때 쓰기 가능한 임시 디렉터리도 필요합니다(다음 항목 참고).

- **영향**: 일반 reader는 전용 reader보다 느립니다. 결함이 여러 개 있으면 다른 결함을 먼저 보고할 수 있으며, 파싱 요소 제한 오류의 `observed` 값도 다를 수 있습니다.
- **우회 방법**: 파일을 Excel이나 SheetKit으로 다시 저장하면 전용 reader로 읽는 형태가 됩니다.
- **상태**: 설계대로 동작합니다. [아키텍처](../architecture.md#워크시트-읽기)를 참고하세요.

### 일부 워크시트는 쓰기 가능한 임시 디렉터리가 필요합니다

일반 경로로 읽는 워크시트(XML 1.1로 선언된 워크시트와 `conditionalFormatting`이 `sheetData`보다 앞에 있는 워크시트)에서 `sheetData`를 임시 파일에 옮길 때는 쓰기 가능한 시스템 임시 디렉터리가 필요합니다. 1.0.1에서도 행 수를 제한한 읽기에는 임시 파일을 사용했지만, 일반적인 전체 읽기에는 이 `sheetData` 임시 파일을 사용하지 않았습니다.

- **영향**: 임시 디렉터리가 없거나 쓸 수 없으면 이런 워크시트를 읽을 때 I/O 오류로 실패합니다. 전용 reader로 읽는 워크시트는 영향을 받지 않습니다.
- **우회 방법**: Unix에서는 `TMPDIR`를 쓰기 가능한 디렉터리로 지정하세요.
- **상태**: 예정된 작업이 없습니다.

### 공백만 있는 rich text run은 저장 후 공백을 잃습니다

텍스트가 공백뿐인 rich text run을 `xml:space="preserve"` 없이 읽었다면(예: CDATA 구간에서 읽은 경우) 저장할 때 그 공백이 빠집니다. 저장하고 다시 열면 `"a"`, `"  "`, `"b"` 세 run이 `"a  b"`가 아니라 `"ab"`로 읽힙니다.

- **영향**: 이런 run이 담고 있던 공백은 저장하고 다시 열면 사라집니다.
- **우회 방법**: 없습니다.
- **상태**: 예정된 작업이 없습니다.

## 신뢰 수준과 큰 파일

### trusted 워크북은 실행 환경의 한계에 걸릴 수 있습니다

trusted 워크북에는 SheetKit의 수량 제한이 없으므로 메모리, 임시 디스크 공간, Node.js의 문자열과 배열 최대 길이, `Buffer` 최대 크기가 실제 한계가 됩니다. raw 행 버퍼는 4 GiB offset 형식이므로 이를 넘으면 `row buffer {what} exceeds the 4 GiB range of its format` 오류가 발생합니다. 키 유도 반복 횟수에도 제한이 없으므로 반복 횟수가 매우 큰 암호화 파일은 그만큼 오래 걸립니다.

- **영향**: 매우 큰 파일을 trusted로 열면 SheetKit의 리소스 제한 오류 대신 메모리 부족이나 `RangeError`로 실패할 수 있습니다.
- **우회 방법**: 작업에 명시적 제한을 지정하세요. 자세한 내용은 [신뢰 수준](./trust-levels.md#명시적-제한)에 있습니다.
- **상태**: 설계대로 동작합니다.

### ZIP64 entry를 읽으려면 ZIP64를 지원하는 reader가 필요합니다

trusted 워크북을 저장할 때 4 GiB ZIP32 범위를 넘는 entry와 archive에는 ZIP64 필드를 씁니다.

- **영향**: ZIP64를 지원하지 않는 도구는 이런 파일을 읽지 못합니다. 2026-11-18에 Microsoft Excel 16.115 for Mac에서 이렇게 저장한 4.94 GB 파일이 열렸습니다. 다른 애플리케이션에서는 확인하지 않았습니다. 그보다 작은 파일은 이전과 같이 ZIP32 형식으로 씁니다.
- **우회 방법**: 없습니다. 4 GiB를 넘는 part는 ZIP64 없이 저장할 수 없습니다.
- **상태**: 설계대로 동작합니다.

### 큰 암호화 워크북에는 임시 디스크 공간이 필요합니다

trusted 워크북에서 256 MiB보다 큰 암호화 package를 저장하거나 열 때는 임시 파일을 거칩니다. 저장할 때는 package 크기의 약 두 배, 열 때는 package 크기 정도의 임시 디스크 여유 공간이 필요합니다. 2026-11-18에 Microsoft Excel 16.115 for Mac에서 SheetKit으로 저장한 4.94 GB의 암호화 워크북을 열었고, 첫 셀과 마지막 셀의 값이 저장한 값과 같았습니다. 다른 애플리케이션에서는 확인하지 않았습니다.

- **영향**: 큰 암호화 워크북을 저장하거나 열 때 임시 디렉터리의 공간이 부족하면 실패합니다.
- **우회 방법**: 시스템 임시 디렉터리(Unix에서는 `TMPDIR`)를 여유 공간이 충분한 볼륨으로 지정하세요.
- **상태**: 설계대로 동작합니다.

## Node.js 바인딩

### 네이티브 panic은 JavaScript 오류가 되며, 해당 인스턴스는 버려야 합니다

Node.js 바인딩의 모든 함수, 메서드, getter, 생성자는 Rust panic이 일어나면 프로세스를 끝내지 않고 `code: 'GenericFailure'`인 JavaScript `Error`를 던집니다. 비동기 작업(`Workbook.open`, `openBuffer`, `openWithPassword`, `openBufferWithPassword`, `save`, `saveWithPassword`, `writeBuffer`)은 고정된 메시지로 reject됩니다. 동기 호출의 오류에는 napi-rs가 전달하는 panic 메시지가 담기며, 이 메시지에 입력 파일의 텍스트가 인용될 수 있습니다. panic은 언제나 SheetKit의 버그입니다.

- **영향**: panic으로 작업이 중간에 멈출 수 있으므로, 그 작업을 실행한 `Workbook`, 스트림 writer, 스트림 reader가 일관되지 않은 상태로 남을 수 있습니다. SheetKit은 이 인스턴스를 사용 불가로 표시하지 않습니다. stack overflow, 그리고 다른 panic이 unwind되는 도중에 일어난 panic(예: `Drop` 구현 안의 panic)은 여전히 프로세스를 끝냅니다.
- **우회 방법**: 네이티브 호출에서 예상하지 못한 오류가 나면 그 인스턴스를 버리고 저장하지 마세요. 원본 파일을 다시 여세요. 이런 오류의 메시지를 신뢰할 수 없는 사용자에게 그대로 보여 주지 마세요. 원인이 된 입력은 보고해 주세요.
- **상태**: 설계대로 동작합니다. 개별 panic은 발견되는 대로 수정합니다.

## WebAssembly와 브라우저 build

이 항목은 `@sheetkit/browser`와 `@sheetkit/wasm`에 해당합니다. `@sheetkit/node`와의 차이 전체는 [브라우저 가이드](./browser.md#sheetkit-node와의-차이)에 정리되어 있습니다.

### trap이 나면 모듈 인스턴스를 사용할 수 없습니다

WebAssembly에서는 Rust panic을 잡을 수 없으므로 모듈이 trap을 일으킵니다. engine의 call stack을 소진해도 결과가 같습니다. 다만 [다음 항목](#webassembly에서는-수식-평가-깊이에-상한이-있습니다)에서 설명하는 경우에는 수식 평가가 그 전에 리소스 제한 오류로 멈춥니다. trap이 나면 loader는 이 모듈 인스턴스에 대한 모든 호출을 거부하며, 이미 만든 워크북, 스트림 writer, 스트림 reader에 대한 호출도 마찬가지입니다. 이때 `code`가 `'GenericFailure'`이고 메시지가 고정된 `Error`를 던집니다. runtime도 더 이상 모듈에 들어가지 않으므로, garbage collection이 예약한 finalizer와 다른 callback은 건너뜁니다. 사용자 코드가 잡을 수 없는 이런 callback 안에서 trap이 나도 같은 방식으로 인스턴스를 사용할 수 없게 되며, 다음 호출이 오류를 던집니다. panic 메시지에는 파일 내용이 인용될 수 있으므로 `debug: true`로 모듈을 불러온 경우에만 `console.error`로 출력합니다. panic은 언제나 SheetKit의 버그입니다.

- **영향**: trap 한 번으로 사용 중인 워크북뿐 아니라 그 모듈 인스턴스가 가진 모든 워크북을 더 이상 쓸 수 없습니다. 그 워크북에서 저장하지 않은 변경 사항은 사라집니다.
- **우회 방법**: 페이지나 worker를 다시 로드해 새 모듈 인스턴스를 만들고 원본 파일을 다시 여세요. SheetKit을 Web Worker에서 실행하면 worker만 다시 로드하면 됩니다. 원인이 된 입력은 보고해 주세요.
- **상태**: 설계대로 동작합니다. 개별 panic은 발견되는 대로 수정합니다.

### WebAssembly에서는 수식 평가 깊이에 상한이 있습니다

WebAssembly에서 재귀는 JavaScript engine 자체의 call stack에서 실행됩니다. 페이지는 이 stack의 크기를 정할 수 없고, 일부 환경에서는 stack이 작습니다. 측정한 환경 중에서는 Playwright의 WebKit과 Safari의 module worker stack이 가장 작았습니다. 모든 target에서 수식 parser와 연산자 chain 평가는 재귀하지 않으므로, parser 제한까지 중첩된 수식과 긴 `1+1+...` chain은 평가됩니다. 나머지 평가 과정은 여전히 몇 가지 frame을 거쳐 재귀합니다. 식, 함수 본문, 연산자 node, 이항 node의 오른쪽 피연산자, 참조나 범위로 읽는 각 수식 셀이 그 frame입니다. WebAssembly에서만 활성 frame마다 Playwright WebKit module worker에서 측정한 stack 사용량에 따른 가중치(위 순서대로 8, 12, 10, 9, 9, 20)를 더하며, 합계가 2,600을 넘게 되는 평가는 다음 오류로 멈춥니다.

```text
resource limit exceeded: operation=formula_calculate category=formula dimension=nesting_depth limit=2600 observed=<n> stage=calculate
```

이 오류는 `code: 'resource_limit_exceeded'`, `limit: 2600n`, `stage: 'calculate'`인 `ResourceLimitError`입니다. `observed`는 가중치 합계이며 단계 수가 아닙니다. 이 오류가 난 뒤에도 모듈은 계속 사용할 수 있습니다. Node.js와 네이티브 Rust에는 이 상한이 적용되지 않으며, 평가 깊이 제한 1,024가 그대로 적용됩니다.

함수 중첩은 줄어들지 않습니다. 측정한 함수 90개 모두 trusted parser 제한인 127단계 중첩 호출이 평가됩니다. 상한 때문에 짧아지는 것은 각 셀이 다음 셀을 참조하는 수식 셀 chain이며, `evaluateFormula`나 다른 수식 셀을 읽는 수식의 필요 시 평가에서만 해당합니다. 각 셀의 수식별로 측정한 최장 chain은 다음과 같습니다.

| 각 셀의 수식 | 평가된 링크 수 |
| --- | --- |
| `A2` | 152 |
| `A2:A2` | 92 |
| `A2+1` | 73 |
| `IF(1,A2,0)` | 70 |
| `SUM(A2:A2)` | 65 |
| `COUNTIFS(A2:A2,">0")` | 64 |
| `1+A2` | 58 |
| `1+(A2)` | 48 |

모든 단계에서 함수를 이항 연산자로 감싼 `F(0+F(...))`는 55단계까지 평가됩니다. 이보다 긴 입력은 브라우저에서는 위 오류를 반환하고 Node.js에서는 평가됩니다. `calculateAll`은 영향을 받지 않습니다. `calculateAll`은 의존성 순서대로 셀을 평가하며, 5,000셀과 20,000셀 chain에서 추가 stack을 쓰지 않는 것을 측정으로 확인했습니다.

여유분은 측정값이며 보장되지 않습니다. 가중치는 Playwright의 WebKit 27.2에서 보정했으며, 측정한 함수 중 가장 비용이 큰 함수를 127단계 중첩하면 가장 나쁜 상태에서 module worker stack의 약 80%를 사용했습니다. macOS의 Safari 27.2와 iOS Simulator의 Mobile Safari 27.2에서 수동으로 확인한 결과(둘의 결과는 같습니다) 이 보정은 Safari에도 들어맞습니다. Safari module worker에서 `SUM`을 63단계 중첩하면 처음 실행 시 stack의 12-17%(Playwright의 WebKit에서는 약 13%), `COUNTIFS`를 127단계 중첩하면 처음 실행 시 53-57%, warm-up 후 가장 나쁜 상태에서 76%를 사용했습니다. 측정한 허용 입력 중 가장 비용이 큰 것은 반복 평가한 152링크짜리 단순 참조 셀 chain으로 78%를 사용했습니다. 이 사용량은 몇 번 반복 평가한 뒤 가장 높고, engine이 코드를 최적화하면 줄어듭니다. 페이지에서는 같은 입력이 최대 약 6%를 사용했습니다. 이 확인에서 stress case 154개가 모두 문서대로 동작했습니다. 78개는 평가되었고, 76개는 제한 오류를 반환했으며, trap은 없었고 모듈은 계속 사용할 수 있었습니다. Safari에서는 함수 8개만 127단계로 측정했고 Playwright의 WebKit에서는 90개를 측정했습니다. `IRR`, `XIRR`, `RATE`와 대부분의 `IM*`, `BESSEL*` 함수를 포함해 약 60개 함수는 어느 쪽에서도 측정하지 않았습니다. 실제 iOS 기기, Android 브라우저, 다른 버전의 Safari는 측정하지 않았습니다. 그래도 stack을 소진하는 수식은 앞 항목에서 설명한 대로 trap을 일으키고 모듈 인스턴스를 사용할 수 없게 만듭니다.

- **영향**: WebAssembly에서 긴 수식 셀 chain에 `evaluateFormula`를 호출하면, Node.js에서는 값이 나오는 경우에도 리소스 제한 오류로 실패합니다. 측정 범위 밖의 수식은 stack이 작은 환경에서 여전히 stack을 소진해 모듈을 사용할 수 없게 만들 수 있습니다.
- **우회 방법**: 긴 chain은 마지막 셀에 `evaluateFormula`를 호출하지 말고 `calculateAll`을 호출한 뒤 `getCellValue`로 cached 결과를 읽으세요.
- **상태**: 설계대로 동작합니다.

### 비동기 메서드가 호출한 스레드에서 실행됩니다

모듈은 단일 스레드로 동작합니다. `Workbook.open`, `openBuffer`, `openWithPassword`, `openBufferWithPassword`, `save`, `saveWithPassword`, `writeBuffer`는 반환한 promise가 settle되기 전에 호출한 스레드에서 작업을 끝냅니다. `@sheetkit/node`에서는 이 작업이 worker thread에서 실행됩니다.

- **영향**: 페이지의 main thread에서 이 메서드를 await해도 페이지의 응답성이 유지되지 않습니다. 큰 워크북을 열거나 저장하는 동안 렌더링이 멈춥니다.
- **우회 방법**: SheetKit을 module Web Worker에서 실행하세요. [Web Worker에서 실행하기](./browser.md#web-worker에서-실행하기)를 참고하세요.
- **상태**: 설계대로 동작합니다.

### WebAssembly runtime이 pre-release 패키지에 의존합니다

`@sheetkit/wasm`은 pre-release 버전 `2.0.0-beta.3`의 `@emnapi/core`, `@emnapi/runtime`과 `@napi-rs/wasm-runtime` `1.2.7`에 의존합니다. 세 패키지 모두 정확한 버전으로 고정되어 있습니다.

- **영향**: 버전이 정확히 고정되어 있으므로, 이 패키지의 이후 릴리스에 포함된 수정은 SheetKit 릴리스를 거쳐야 SheetKit 사용자에게 전달됩니다.
- **우회 방법**: 없습니다.
- **상태**: 예정된 작업이 없습니다.

### `fromJSON`이 `Proxy`를 거부하지 않습니다

Node.js의 `fromJSON`은 행으로 전달된 `Proxy`를 `JSON import rows must be plain objects` 오류로 거부합니다. 브라우저에는 Proxy를 감지할 방법이 없으므로 browser build는 Proxy의 trap을 거쳐 행을 읽습니다. 열거 가능한 data property여야 한다는 조건 등 행에 대한 다른 검사는 그대로 적용됩니다.

- **영향**: 읽을 때마다 다른 값을 돌려주는 trap을 가진 Proxy 행도 처음부터 거부되지 않고 가져와집니다.
- **우회 방법**: 신뢰할 수 없는 코드가 준 행은 가져오기 전에 `{ ...row }` 등으로 일반 객체에 복사하세요.
- **상태**: 설계대로 동작합니다.

### 메모리 상한은 4 GiB입니다

모듈은 WebAssembly linear memory를 사용합니다. 이 메모리는 64 MiB로 시작해 최대 4 GiB까지, `maximumMemoryPages`를 지정하면 그보다 적게 늘어납니다. 모듈이 로드되어 있는 동안 메모리는 줄어들지 않으며, 브라우저가 상한에 닿기 전에 메모리 확장을 거부할 수도 있습니다.

- **영향**: 모듈이 얻을 수 있는 것보다 많은 메모리가 필요한 작업은 trap을 일으키고, 위에서 설명한 대로 모듈 인스턴스를 사용할 수 없게 됩니다.
- **우회 방법**: 메모리 파일 시스템의 파일은 필요 없어지면 삭제하고, 다 쓴 워크북은 참조를 놓아 모듈이 그 메모리를 다시 쓸 수 있게 하세요. 메모리를 브라우저에 돌려주려면 모듈을 다시 로드하세요.
- **상태**: 설계대로 동작합니다.

## 기여자 참고 사항

### 해결됨: `Cargo.lock`을 저장소에서 관리합니다

`Cargo.lock`을 저장소에 commit하므로, 같은 revision을 build하면 같은 dependency version을 사용합니다.
