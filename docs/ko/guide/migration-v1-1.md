1.0에서 1.1로 마이그레이션
==========================

SheetKit 1.1은 출처를 신뢰할 수 없는 파일을 읽고 쓰고 계산할 때 적용하는 검사를
강화했으며, 크고 정상적인 워크북이 계속 처리되도록 기본 제한을 함께 높였습니다.
대부분의 애플리케이션은 코드를 고치지 않고 업그레이드할 수 있습니다. 이
가이드는 1.0.x에서 달라지는 모든 동작과 영향 범위, 그리고 Rust 크레이트,
`@sheetkit/node` 패키지, CLI에서 수정해야 할 사항을 설명합니다.

0.5.1에서 업그레이드한다면
[0.5.1에서 1.0으로 마이그레이션](./migration-v1.md)을 먼저 읽으세요.


먼저 확인할 사항
----------------

대부분의 애플리케이션은 코드를 수정하지 않고 업그레이드할 수 있습니다. 먼저
다음 변경 사항에 해당하는지 확인하세요.

 -  **연 파일은 `untrusted`, 새 워크북은 `trusted`입니다.** 파일에서 연
    워크북은 기본으로 `untrusted`로 시작하며 유한한 제한을 유지합니다.
    `Workbook::new()`나 `new Workbook()`으로 만든 워크북은 `trusted`로 시작하며
    대부분의 수량 제한을 해제하므로(Excel 사양 제한, 깊이 제한, 유한한 수식별
    기본값은 유지), 외부 데이터를 새 워크북에 채울 때는 작업마다 제한을 직접
    지정하세요. 신뢰할 수 있는 파일은 `trust: 'trusted'`(Rust에서는
    `OpenOptions::new().trust(Trust::Trusted)`)로 여세요.
    [신뢰 수준](#신뢰-수준)을 참고하세요.
 -  **수식 제한 기본값이 크게 높아졌습니다.** `calculateAll`과 다른 수식 작업이
    기본적으로 훨씬 큰 워크북을 처리합니다. 신뢰할 수 없는 파일의 수식을 계산할
    때는 제한을 낮춰서 전달하세요.
    [신뢰할 수 없는 파일 다루기](#신뢰할-수-없는-파일-다루기)를 참고하세요.
 -  **열 전체와 행 전체 참조를 계산합니다.** `SUM(A:A)`와 `SUM(1:1)`이 파싱
    오류나 `#VALUE!` 대신 계산 결과를 반환합니다.
 -  **수식의 빈 셀 처리가 Excel을 따릅니다.** 조건 함수, 조회 함수, 비교 연산,
    단일 값이 필요한 자리의 범위가 Excel과 동일하게 동작합니다.
    [빈 셀 처리](#빈-셀-처리)를 참고하세요.
 -  **일반 셀의 잘못된 값은 모든 읽기에서 오류가 됩니다.** 모든 읽기 API가 일반
    셀의 범위 초과 공유 문자열 인덱스와 유한하지 않은 숫자를 거부합니다(1.0.1의
    `getCellValue`와 행 스트림 리더는 이미 범위 초과 공유 문자열 인덱스를
    거부했지만, 일괄 읽기 API는 빈 문자열이나 유한하지 않은 숫자를 반환할 수
    있었습니다). 잘못된 수식 캐시 결과는 읽기를 실패시키지 않고 생략될 수
    있습니다.
 -  **텍스트 앞뒤 공백이 유지됩니다.** 공유 문자열, 인라인 문자열, 메모, 수식
    텍스트는 XML 정규화 범위 안에서 공백이 아닌 텍스트 앞뒤의 공백을
    보존합니다. 공백만 있는 텍스트는 모든 읽기 경로에서 보존되지 않으며, 일반
    워크시트 읽기는 여전히 `<v>` 앞뒤 공백을 제거합니다.
 -  **Node.js 행이 열 위치를 유지합니다.** sparse `SheetData` 행은 `minCol`부터
    인덱싱하며 빈 셀을 `null`로 채우고, sparse CSV는 A열부터 빈 열마다 빈
    필드를 출력하며, sparse HTML은 버퍼의 첫 열부터 시작해 연속된 빈 열을 빈
    `colspan` 셀 하나로 표시할 수 있습니다.
 -  **스트림 쓰기의 스타일 ID를 저장 시 검사합니다.** 스트림으로 기록한 셀, 행,
    열이 등록되지 않은 스타일 ID를 참조하면 저장이 `style not found` 오류로
    실패합니다.
 -  **하이퍼링크와 조건부 서식 참조를 정규화하고 검증합니다.** 하이퍼링크 셀은
    어떤 A1 표기든 받아 표준 형태로 저장합니다. 조건부 서식 범위는 유효성
    검사를 거치며, 열 전체와 행 전체 범위는 Excel 형식(`A1:A1048576`,
    `A1:XFD1`)으로 저장됩니다.
 -  **Rust 구조체 리터럴이 변경되었습니다.** `OpenLimits`, `FormulaLimits`,
    `OpenOptions`(그리고 `sheetkit-xml`의 `SharedItems`,
    `PivotTableDefinition`)에 공개 필드가 추가되었습니다. 1.0.1 기준으로 작성한
    전체 필드 리터럴은 컴파일되지 않습니다. [Rust API](#rust-api)를 참고하세요.
 -  **날짜 처리를 `chrono`에서 `jiff`로 전환했습니다.** 공개 Rust 날짜 변환
    함수와 `CellValue`의 `From` 구현이 `jiff::civil::Date`와
    `jiff::civil::DateTime`(`-9999`년~`9999`년)을 사용하며, `serial_to_date` /
    `serial_to_datetime`은 `9999-12-31` 이후 시리얼에 `None`을 반환하고
    `TODAY()` / `NOW()`는 `jiff`로 로컬 시간대를 조회합니다.
    [Rust API](#rust-api)를 참고하세요.
 -  **날짜 셀, `DATE`, Node.js `DateValue` 동작이 바뀌었습니다.** 새로 쓰는
    `StreamWriter` 날짜와 캐시된 수식 날짜는 `1900`~`9999`년 범위에서 반올림
    시각이 `24:00:00` 미만일 때만 `t="d"`로 저장하고, 그 밖에는 일반 숫자 셀로
    저장합니다. 연 워크북의 변경되지 않은 `t="d"` 셀은 타입을 유지하며,
    `DATE`는 시리얼 `0` 이전 결과에 `#NUM!`을 반환하고, 네이티브 Node.js
    `DateValue`는 변환 실패 시 항상 `iso: null`을 포함합니다.
    [날짜 셀과 캐시된 수식 날짜](#date-cells-and-cached-formula-dates),
    [시리얼 0 이전의 `DATE`](#date-before-serial-0),
    [날짜 값과 입력 타입](#date-values-and-input-types)을 참고하세요.
 -  **패키지 검사가 엄격해졌습니다.** ZIP 구조, 파트 이름, 공유 파트가 잘못되어
    1.0에서 열리던 파일 일부가 이제 열리지 않습니다.
 -  **CSV 인용 규칙이 확대되었습니다.** 기본 CSV 출력은 `;`나 TAB이 들어 있는
    필드도 따옴표로 감쌉니다. [CSV와 CLI 출력](#csv와-cli-출력)을 참고하세요.
 -  **저장되는 바이트가 달라집니다.** 워크시트 행·셀 직접 라이터는 같은 모델에
    대해 serde 라이터와 동일한 XML을 생성하지만, 1.1에서는 텍스트 직렬화,
    차트·드로잉 루트, 피벗 캐시 레코드, 콘텐츠 유형 항목이 바뀌며 deflate
    백엔드에 따라 압축 바이트도 달라질 수 있습니다.
    [저장된 아카이브 바이트](#저장된-아카이브-바이트)를 참고하세요.
 -  **차트가 포함된 워크북 편집이 지원됩니다.** 파일에서 읽은 차트가 있는
    워크북에서도 행과 열을 편집할 수 있으며, 새로 직렬화하는 차트와 드로잉
    파트의 루트 요소에 네임스페이스 접두사가 붙습니다. [차트](#차트)를
    참고하세요.


신뢰 수준
---------

모든 워크북은 `untrusted` 또는 `trusted` 신뢰 수준을 가집니다. `untrusted`는
모든 유한한 기본 제한을 적용합니다. `trusted`는 수량 제한 대부분을 해제하지만
Excel 사양 제한, 안전 검사, 깊이 제한, 유한한 수식별 기본값은 유지합니다. 열기
옵션에 `untrusted` 기본값과 같은 값을 전달하면 생략한 것으로
처리합니다(명시적인 ZIP 엔트리 수와 압축 해제 크기 재정의는 예외입니다). 자세한
내용은 [신뢰 수준](./trust-levels.md)을 참고하세요.

### 기본값

다음 표는 워크북 생성 경로별 기본 신뢰 수준과 1.0 대비 차이를 보여 줍니다.

| 워크북                               | 1.1 신뢰 수준 | 1.0 대비 변화                                                                    |
| ------------------------------------ | ------------- | -------------------------------------------------------------------------------- |
| 파일이나 버퍼에서 열기               | `untrusted`   | 1.0과 같은 제한 유지(이 페이지의 변경 사항만 적용)                               |
| `Workbook::new()` / `new Workbook()` | `trusted`     | 저장, 수식, 순회, 출력의 기본 수량 제한 대부분 해제(유한한 수식별 기본값은 유지) |

새 워크북에는 애플리케이션이 직접 쓴 데이터만 들어가므로 1.1에서는 `trusted`로
취급합니다. `fromJSON` 등으로 외부 데이터를 새 워크북에 채울 때는 수식, 저장,
순회 호출에 제한을 명시적으로 전달하세요.

신뢰할 수 있는 출처의 파일을 `trusted`로 열려면 Rust에서 `Trust::Trusted`,
Node.js에서 `{ trust: 'trusted' }`, CLI에서 `--trusted`를 지정하세요.

~~~~ rust
use sheetkit::{OpenOptions, Trust, Workbook};

let wb = Workbook::open_with_options(
    "export.xlsx",
    &OpenOptions::new().trust(Trust::Trusted),
)?;
~~~~

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('export.xlsx', { trust: 'trusted' });
~~~~

**영향 범위:** `new Workbook()`으로 만든 워크북에 1.0의 기본 제한이 적용된다고
가정한 코드입니다.

**대응:** 신뢰할 수 없는 데이터를 새 워크북에 담을 때는 저장, 수식, 순회 호출에
명시적 제한을 전달하세요.

### 열고 나서 신뢰 수준 올리기

Rust의 `Workbook::set_trust(Trust::Trusted)`와 Node.js의
`wb.setTrust('trusted')`는 열린 워크북의 신뢰 수준을 올리며,
`Workbook::trust()`와 `wb.trust`로 현재 수준을 조회합니다. 신뢰 수준은 높이기만
할 수 있으며, 현재 수준을 다시 설정하면 아무 동작도 하지 않고 낮추려고 하면
`workbook trust cannot be lowered from trusted to untrusted`(`Error::InvalidArgument`
/ `invalid argument: ...`) 오류가 발생합니다.

신뢰 수준을 높인 뒤에 시작하는 작업(지연 로드되는 시트와 보조 파트, 저장, 수식
계산 등)에는 `trusted` 제한이 적용됩니다. 열기 시점에 이미 완료된 검사는 바뀌지
않으므로, `untrusted`로 열기에 실패한 파일은 `trusted`로 다시 열어야 합니다.

### 새 Node.js 열기 옵션                              {#new-nodejs-open-options}

Node.js에서도 Rust `OpenLimits`의 모든 열기 제한을 설정할 수 있습니다.
`maxParsedElementBytes`([열기](#열기) 참고) 외에 `trust`와 기존 Rust
`OpenLimits` 필드 여섯 개가 추가되었습니다.

| Node.js                     | Rust                                   | `untrusted` 기본값 | `untrusted` 상한 |
| --------------------------- | -------------------------------------- | ------------------ | ---------------- |
| `trust`                     | `OpenOptions::trust`                   | `'untrusted'`      | 해당 없음        |
| `maxEntryDeclaredBytes`     | `OpenLimits::entry_declared_bytes`     | 256 MiB            | 1 GiB            |
| `maxEntryActualBytes`       | `OpenLimits::entry_actual_bytes`       | 256 MiB            | 1 GiB            |
| `maxAggregateDeclaredBytes` | `OpenLimits::aggregate_declared_bytes` | 512 MiB            | 4 GiB            |
| `maxAggregateActualBytes`   | `OpenLimits::aggregate_actual_bytes`   | 512 MiB            | 4 GiB            |
| `maxCompressionRatio`       | `OpenLimits::compression_ratio`        | 100                | 1,000            |
| `maxRetainedPackageBytes`   | `OpenLimits::retained_package_bytes`   | 512 MiB            | 2 GiB            |

`trust: 'trusted'`에서는 여섯 개 숫자 옵션을 생략하거나 `untrusted` 기본값으로
전달하면 `trusted` 프로필(무제한)이 적용됩니다. 다른 값을 지정하려면
JavaScript의 양의 안전한 정수를 전달해야 하며 그 값이 그대로 유지됩니다.
`maxUnzipSize`를 지정하면 두 합계 바이트 제한에 모두 우선합니다. 잘못된
값(`NaN`, 무한대, 소수, 음수, 안전한 정수 범위 초과)은
`invalid argument: <name> must be a finite non-negative safe integer` 오류를,
`0`은 리소스 제한 오류를 발생시킵니다.

### 작업별 제한은 워크북의 기본 제한에서 시작합니다

1.1에서는 작업별 제한이 워크북 기본값을 상속하는 방식이 바뀌었습니다.

 -  Rust에서 `_with_limits`가 없는 메서드(`calculate_all`, `save`, `get_rows`
    등)는 워크북 신뢰 수준에 맞는 기본값을 사용합니다. 이 값은
    `default_open_limits()`, `default_crypt_limits()`, `default_vba_limits()`,
    `default_save_limits()`, `default_stream_limits()`,
    `default_traversal_limits()`, `default_formula_limits()`로 확인할 수
    있습니다. 일부 필드만 바꿀 때는
    `FormulaLimits { operation_range_cells: 1_000_000, ..wb.default_formula_limits() }`나
    `SaveLimits { output_bytes: n, ..wb.default_save_limits() }`처럼 작성하세요.
 -  `SaveLimits::default()`와 `FormulaLimits::secure_default()` 같은 생성자는
    여전히 1.0의 `untrusted` 기본값을 반환합니다. 이를 `_with_limits` 메서드에
    전달하면 `trusted` 워크북에서도 해당 제한이 적용됩니다.
 -  Node.js에서 수식, 저장, 암호화 저장, 스트림 라이터, 순회, raw 버퍼, VBA
    메서드에 일부 필드만 지정한 제한 객체를 전달하면, 생략한 필드는 고정된
    `untrusted` 기본값이 아니라 워크북의 기본 제한에서 채워집니다.
 -  `maxOutputBytes`를 생략하면 `toCSV`는 `untrusted` 워크북에서 64 MiB,
    `trusted` 워크북에서 제한 없음을 기본값으로 사용합니다(`toHTML`은
    `untrusted` 512 MiB, `trusted` 제한 없음). `untrusted` 워크북에서 `toCSV`의
    `maxOutputBytes`를 직접 지정하더라도 상한은 여전히 64 MiB입니다.
 -  Node.js `setSheetDataBuffer`와 새 Rust 메서드
    `Workbook::set_sheet_data_buffer(sheet, buf, start_cell)`는 워크북의 순회
    제한과 수식 제한으로 버퍼를 디코딩하므로, `trusted` 워크북에서는 더 큰
    버퍼도 허용됩니다.
 -  Rust에 `serialize_csv_with_limit(rows, policy, limit)`가
    추가되었습니다(`u64::MAX`를 전달하면 제한 없음). `serialize_csv`와
    `serialize_csv_with_policy`는 기존 64 MiB 제한을 유지합니다.

**영향 범위:** `trusted` 워크북에 `SaveLimits::default()`를 넘기던 Rust 코드와,
Node.js에서 일부 필드만 넘기면서 나머지 필드가 고정된 1.0 기본값을 유지한다고
가정한 코드입니다.

**대응:** Rust에서는 `..wb.default_*_limits()`를 기준으로 제한을 구성하세요.
Node.js에서 신뢰 수준과 무관하게 고정된 제한이 필요하면 모든 필드를 명시적으로
전달하세요.

### 제한 오류 메시지

`trusted`로 해제되는 `untrusted` 기본 제한 때문에 오류가 발생하면 메시지 끝에
다음 문구가 붙습니다.

~~~~ text
; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
~~~~

 -  제한 값을 `untrusted` 기본값과 같게 직접 지정한 경우에도 같은 문구가
    붙습니다. Rust에서는 `ResourceLimitError::suggests_trust()`로 이를 확인할
    수 있습니다.
 -  건너뛴 XML 이벤트 한도 초과
    오류(`deserializer buffered 4194304 events, limit exceeded`)에도 같은
    문구가 붙습니다.
 -  CLI는 `--trusted`로 해제되는 제한에 걸려 중단될 때 오류 다음 줄에
    `hint: if the file comes from a trusted source, rerun with --trusted`를
    출력합니다.
 -  워크시트가 XML 파트당 저장 제한을 초과하면, 워크시트를 아카이브에 직접
    스트리밍하므로 오류의 `observed` 값에 전체 워크시트 크기가 아니라 쓰기를
    중단한 시점까지의 바이트 수가 기록됩니다.

**영향 범위:** 오류 메시지 전체 문자열을 비교하는 코드입니다.

**대응:** 전체 메시지 비교 대신 Rust의 `Error::ResourceLimitExceeded`나
Node.js의 `isResourceLimitError(error)`로 오류를 판별하세요.

### CLI `--trusted`

모든 CLI 하위 명령은 명령 이름 앞이나 뒤에서 `--trusted` 플래그를 받아 입력
파일을 `trusted`로 엽니다. `--trusted`로 해제되는 제한에 걸려 실패하면 오류와
함께 `hint: if the file comes from a trusted source, rerun with --trusted`를
출력합니다. [CLI](./cli.md#신뢰할-수-있는-파일-열기)를 참고하세요.

### 큰 암호화 워크북

`trusted` 워크북은 256 MiB를 초과하는 암호화 패키지를 메모리에 여러 벌 올리지
않고 임시 파일을 거쳐 스트리밍하므로, 4 GiB를 넘는 암호화 파일도 저장하고 다시
열 수 있습니다. 저장에는 패키지 크기의 약 2배, 열기에는 약 1배의 임시 디스크
공간이 필요합니다. `untrusted` 워크북은 1.0 동작과 제한을 유지합니다.
[큰 암호화 파일](./trust-levels.md#큰-암호화-파일)을 참고하세요.


파일 열기와 읽기
----------------

### XML 불리언 속성

불리언 속성은 1.0과 동일한 표기(`true`, `1`, `True`, `TRUE`, `t`, `Yes`, `YES`,
`yes`, `y` / `false`, `0`, `False`, `FALSE`, `f`, `No`, `NO`, `no`, `n`)를
지원합니다. 이제 앞뒤 XML 공백을 무시하며, 비어 있는 선택적 불리언 속성은
설정되지 않은 것으로 읽습니다. 그 밖의 값은 여전히 열기 오류가 됩니다.

**영향 범위:** 기존 정상 파일에는 영향이 없으며, 공백이 포함된 불리언 속성을
가진 파일이 추가로 열립니다.

**대응:** 별도 조치가 필요하지 않습니다.

### 텍스트의 공백과 줄 끝

`xml:space="preserve"`가 없는 공유 문자열을 포함한 공유 문자열, 인라인 문자열,
메모, 수식 텍스트는 XML 정규화 규칙 범위 안에서 공백이 아닌 텍스트 앞뒤의
공백을 유지합니다. 공백만 있는 텍스트는 모든 읽기 경로에서 보존되지 않으며,
일반 워크시트 읽기는 여전히 `<v>` 앞뒤 공백을 제거합니다. 1.0.1에서도 행 스트림
리더는 인라인 문자열과 수식의 앞뒤 공백을 유지했고, 공유 문자열 리더는 raw 스캔
시 공백을 유지했습니다. 읽기 시 표준 XML 규칙에 따라 텍스트 안의 CRLF는 LF로
변환되고, 속성 값에 그대로 들어 있는 탭과 줄바꿈은 공백으로 변환됩니다.

**영향 범위:** 앞뒤 공백이 포함된 텍스트가 있는 파일과, SheetKit이 공백을
제거하거나 CRLF를 유지한다고 가정한 코드입니다.

**대응:** 필요한 곳에서 문자열 공백을 직접 제거하고, CRLF를 기대하는 테스트는
LF에 맞게 수정하세요.

### 잘못된 셀 값

이제 모든 읽기 경로(`getRows` / `get_rows`, `getCols` / `get_cols`, `toJSON`,
`toCSV`, `toHTML`, `getRowsBuffer` 및 다른 raw 버퍼, `getCellValue` /
`get_cell_value`, 행 스트림 리더)가 일반 셀의 범위 초과 공유 문자열 인덱스와
유한하지 않은 숫자를 거부합니다. 1.0.1의 `getCellValue`와 행 스트림 리더는 이미
범위 초과 공유 문자열 인덱스를 거부했지만(일괄 읽기 API는 빈 문자열을
반환했습니다), 모든 읽기 API가 유한하지 않은 숫자를 반환할 수 있었습니다.
잘못된 수식 캐시 결과는 읽기를 실패시키지 않고 생략될 수 있습니다.

**영향 범위:** 손상되었거나 비표준 도구로 만든 파일을 일괄 읽기 API로 처리하는
코드입니다.

**대응:** 읽기 오류를 명시적으로 처리하고 원본 파일을 수정하세요.

### 셀 값 해석 수정

다음 셀들은 Excel에 표시되는 방식에 맞춰 읽기 결과가 바뀌었습니다.

 -  서식 있는 텍스트로 된 인라인 문자열은 모든 읽기 API에서 이어 붙인 텍스트로
    읽힙니다(1.0.1의 `getCellValue` / `get_cell_value`, `get_rows`,
    `get_cols`는 빈 문자열을 반환했습니다).
 -  값이 `true`인 불리언 셀은 모든 읽기 API에서 `true`로 읽힙니다(1.0.1의
    `getCellValue` / `get_cell_value`, `get_rows`, `get_cols`, 행 스트림 리더는
    `false`를 반환했습니다).
 -  Excel 오류 코드가 아닌 값을 가진 오류 타입 셀은 모든 읽기 API에서 문자열로
    읽힙니다(1.0.1의 `getCellValue` / `get_cell_value`, 행 스트림 리더, raw
    버퍼는 오류 값으로 반환했습니다).
 -  일반 숫자, 날짜, 공유 문자열 셀의 빈 `<v></v>` 요소는 빈 셀로
    읽힙니다(1.0.1의 `getCellValue` / `get_cell_value`와 행 스트림 리더는 빈
    숫자 셀에서 오류를 냈습니다). 빈 불리언 값은 계속 `false`로 읽히며, 빈
    텍스트 값은 빈 문자열로 읽힐 수 있습니다.
 -  행 스트림 리더도 다른 읽기 API와 동일하게 잘못된 구조를 거부하며, 오류가
    발생하면 스트림이 종료됩니다.

**영향 범위:** 위 패턴을 포함한 파일과 1.0 읽기 값을 기대하는 테스트입니다.

**대응:** 테스트 기대값을 갱신하세요. 세부 규칙은
[저장된 값을 읽는 규칙](../api-reference/cell.md#저장된-값-읽기-규칙)을
참고하세요.

### `_xHHHH_` 이스케이프 해석

셀 문자열과 일반 메모 텍스트는 Excel이 화면에 표시하는 방식대로 `_xHHHH_`
이스케이프를 디코딩하므로, `lit_x0041_`은 `litA`로 읽힙니다. 스레드 댓글
텍스트는 `ST_Xstring` 디코딩을 사용하지 않습니다.

**영향 범위:** SheetKit 1.0이 이스케이프 없이 저장한 리터럴 `_x..._` 문자열이
1.1에서 다르게 읽힙니다.

**대응:** 리터럴 `_x..._` 패턴이 포함된 파일을 점검하고, 원래 문자열이 그대로
왕복해야 한다면 1.1로 다시 저장하세요. 1.1은 저장 시 리터럴 시퀀스를
`_x005F_x0041_` 형태로 이스케이프합니다([저장되는 텍스트](#저장되는-텍스트)
참고).

### XML 구조 제한

다음 고정 제한을 넘는 파일은 열리지 않습니다.

 -  한 요소의 유효 범위 안에 네임스페이스 선언이 128개를 초과하는 경우
 -  요소 중첩 깊이가 65,535단계를 초과하는 경우
 -  테이블 파트 중첩 깊이가 128단계를 초과하는 경우

일반적인 워크북은 이 제한에 한참 못 미칩니다.

### ZIP 구조 검사

열기 단계에서 ZIP 아카이브 구조 검사가 한층 엄격해졌습니다.

 -  중앙 디렉터리 끝(EOCD) 레코드는 파일 끝에서 최대 ZIP 주석 범위인
    65,557바이트 이내에서 시작해야 합니다. 끝에 더 큰 데이터가 덧붙은 파일은
    `Could not find EOCD` 오류로 실패합니다.
 -  서로 겹치거나 바이트를 공유하는 엔트리는 거부됩니다.
 -  중앙 디렉터리 크기가 허용된 엔트리당 1 KiB(`untrusted` 기본값 4,096개 기준
    4 MiB)를 넘으면 실패합니다. `trusted` 열기에서는 기본 엔트리 수 제한과 중앙
    디렉터리 상한을 해제하지만, 명시적인 유한 엔트리 제한(Node.js의
    `maxZipEntries`, Rust의 `max_zip_entries` 또는 기본값이 아닌
    `limits.archive_entries`)을 지정하면 비례하는 중앙 디렉터리 상한이
    적용됩니다.
 -  ZIP64 extra field를 두 개 이상 가진 엔트리는 실패합니다.
 -  선언된 압축 해제 크기를 넘어 풀리는 엔트리는 ZIP 오류로
    실패합니다(1.0.1에서는 바이트 또는 압축률 예산을 먼저 초과하면 리소스 제한
    오류를 반환했습니다).
 -  여러 아카이브가 이어 붙은 파일에서 앞쪽 아카이브로 폴백하지 않습니다.

**영향 범위:** 손상된 파일, 끝에 데이터가 덧붙은 파일, 그리고 크기 초과 ZIP
엔트리에 대해 리소스 제한 오류를 기대하던 오류 처리 코드입니다.

**대응:** 정상 아카이브의 중앙 디렉터리가 크다면 `maxZipEntries` /
`max_zip_entries`(Rust에서는 `limits.archive_entries`)를 높이고, 크기 불일치에
대해서는 ZIP 오류를 처리하도록 수정하세요. 자세한 내용은
[알려진 제한 사항](./known-limitations.md#zip-구조는-파트를-읽기-전에-검사합니다)을
참고하세요.

### 파트 이름과 관계

 -  `:`, `\`, 제어 문자, 앞쪽 `/`, `.` 또는 `..` 경로 구간을 포함한 ZIP 엔트리
    이름은 열리지 않습니다.
 -  워크북, 스타일, 공유 문자열, 테마 관계(relationship)가 다른 기존 파트를
    가리키면 열리지 않습니다.
 -  표준과 대소문자만 다른 고정 파트(`xl/sharedStrings.xml`, `xl/styles.xml`,
    `xl/theme/theme1.xml`, `xl/workbook.xml`, `docProps/core.xml`,
    `[Content_Types].xml`, `_rels/.rels`, `xl/_rels/workbook.xml.rels`,
    `docProps/app.xml`, `docProps/custom.xml` 등, 예: `xl/SharedStrings.xml`)를
    이제 찾아서 읽습니다. 1.0은 대소문자가 다른 공유 문자열 파트를 무시해
    문자열을 잃었습니다. 저장할 때는 표준 경로로 기록하고 참조를 갱신합니다.
 -  대소문자만 다른 두 엔트리가 함께 존재하는 파일은 여전히 열리지 않습니다.

**영향 범위:** 비표준 ZIP 경로나 대소문자를 쓰는 도구가 생성한 파일입니다.

**대응:** 대소문자만 다른 고정 파트는 자동으로 열립니다. 잘못된 경로 문자나
관계가 있는 파일은 표준 도구로 다시 저장하세요.

### 여러 시트가 공유하는 메모 파트

여러 시트나 여러 관계 유형이 하나의 메모, VML 드로잉, 스레드 댓글 파트를 함께
참조하면 `shared by multiple owners` 오류로 열기에 실패합니다.

**영향 범위:** 타사 도구가 만든 비표준 파일입니다(Excel은 시트마다 별도 파트를
씁니다).

**대응:** 각 시트가 독립된 파트를 갖도록 파일을 다시 생성하세요.

### 보조 파트의 인코딩

메모, 스레드 댓글, 작성자 목록(person list), 테이블은 엄격한 UTF-8 XML로
디코딩합니다. 파트가 잘못되면 관련 조회 메서드와 편집 메서드가 오류를 던지며,
문서 속성, 작성자 목록, 피벗, 그림, 차트 조회 메서드는 빈 결과를 반환합니다.
저장할 때는 읽을 수 없는 파트를 1.0.1처럼 지연 로드 후 버리지 않고 바이트
그대로 보존합니다.

**영향 범위:** UTF-16 등 UTF-8이 아닌 인코딩이나 형식이 손상된 보조 XML 파트가
포함된 파일입니다.

**대응:** 열기 전에 해당 파트를 UTF-8로 변환하세요. 영향받는 메서드 목록은
[알려진 제한 사항](./known-limitations.md#보조-파트는-utf-8이고-유효한-xml이어야-합니다)을
참고하세요.

### 암호화 파일과 VBA 프로젝트

 -  복합 파일 스토리지(compound-file storage) 내 대소문자 구분 없이 중복된
    이름이 있으면 열리지 않습니다.
 -  반복되는 FAT 섹터가 있으면 열리지 않습니다.
 -  스토리지 3단계보다 깊은 위치의 VBA `dir` 스트림은 찾지 않습니다.
 -  Agile 암호화는 정확한 Office 해시 알고리즘 이름을 요구합니다.

**영향 범위:** 손상된 파일과 비표준 암호화 또는 매크로 워크북입니다.

**대응:** Excel 등 Office 호환 애플리케이션에서 해당 파일을 다시 저장하세요.

### 테마 색상

6자리 16진수가 아닌 테마 색상 값은 `getThemeColor` / `get_theme_color`에서
1.0처럼 원문 텍스트를 반환하는 대신 `null` / `None`을 반환합니다.

### 양식 컨트롤

XML 주석이나 CDATA 섹션 안에 들어 있는 양식 컨트롤은 더 이상 보고되지 않습니다.

### 일반 경로로 읽는 워크시트

Excel과 SheetKit의 표준 레이아웃(XML 1.0, 스키마 요소 순서)을 따르는 워크시트는
이제 전용 직접 리더로 읽습니다. XML 1.1 문서와 `conditionalFormatting`이
`sheetData` 앞에 오는 워크시트는 `quick-xml`의 일반 serde 리더로 폴백합니다. 두
경로는 동일한 값과 파싱 오류를 반환하지만, 일반 경로가 더 느리고, 오류가 여러
개인 시트에서 다른 오류를 먼저 보고하거나 파싱 요소 제한 오류의 `observed`
수치가 다를 수 있습니다. 일반 리더가 `sheetData`를 스풀할 때는 쓰기 가능한 임시
디렉터리가 필요합니다(Unix에서는 필요시 `TMPDIR`을 설정하세요. 1.0.1에서는 행
제한 읽기만 스풀했습니다).

자세한 내용은 [아키텍처](../architecture.md#워크시트-읽기)를 참고하세요.

**영향 범위:** 외부 도구가 만든 비표준 워크시트와, 다중 오류가 있는 손상 시트의
정확한 오류 문자열을 비교하는 테스트입니다.

**대응:** `TMPDIR`에 쓸 수 있는 환경이라면 코드 수정이 필요하지 않습니다.
오류는 정확한 메시지 대신 오류 타입으로 비교하세요.


쓰기와 저장
-----------

### 하이퍼링크 셀 참조

`setCellHyperlink` / `set_cell_hyperlink`는 어떤 A1 표기(`b2`, `$B$2`,
`$b2:c$3`)든 받아 표준 형태(`B2`, `B2:C3`)로 저장하며, `getCellHyperlink`와
`deleteCellHyperlink`도 표기 형식과 무관하게 동작합니다. 1.0에서는 `B2` 뒤에
`b2`를 설정하면 링크가 두 개 생겼지만 1.1에서는 기존 링크를 덮어씁니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.setCellHyperlink('Sheet1', 'B2', { linkType: 'external', target: 'https://example.com' });
wb.setCellHyperlink('Sheet1', '$b$2', { linkType: 'external', target: 'https://example.org' });
wb.getCellHyperlink('Sheet1', 'B2')?.target; // 'https://example.org'(링크 1개)
~~~~

다음 입력은 이제 거부됩니다.

 -  빈 대상(target)
 -  외부 또는 이메일 대상에 포함된 제어 문자(TAB 포함)
 -  `mailto:`로 시작하지 않는 이메일 대상
 -  2,084 UTF-16 코드 유닛을 넘는 대상이나 표시 텍스트, 또는 255 코드 유닛을
    넘는 툴팁
 -  시작 셀이 끝 셀보다 아래쪽이거나 오른쪽인 범위
 -  `Sheet1!A1`처럼 셀이나 범위 참조가 아닌 문자열

**영향 범위:** 하이퍼링크 참조를 직접 정규화하던 코드와 검증되지 않은 대상이나
툴팁을 전달하던 코드입니다.

**대응:** 직접 작성한 정규화 코드를 제거하고, 신뢰할 수 없는 입력에는 유효성
검사 오류 처리를 추가하세요.

### 조건부 서식 범위

1.0에서는 `setConditionalFormat` / `set_conditional_format`이 어떤 문자열이든
허용했지만, 1.1에서는 `sqref`를 검증합니다. 공백으로 구분된 각 토큰은 셀, 셀
범위, 열 전체 범위, 행 전체 범위여야 합니다. 열 전체와 행 전체 범위는 Excel의
명시적 경계 형식으로 저장되며, 셀과 셀 범위는 입력한 형태 그대로 저장됩니다.

| 입력                        | 저장되는 형태 |
| --------------------------- | ------------- |
| `A:A`                       | `A1:A1048576` |
| `A:C`, `$A:$C`              | `A1:C1048576` |
| `1:1`                       | `A1:XFD1`     |
| `2:5`                       | `A2:XFD5`     |
| `B5`, `A1:B10`, `A1:B10 D1` | 변경 없음     |

`getConditionalFormats`는 저장된 형태를 반환하며, `deleteConditionalFormat`은
두 형태 모두를 인식해 삭제합니다.

~~~~ typescript
wb.setConditionalFormat('Sheet1', 'A:A', rules);
wb.getConditionalFormats('Sheet1')[0].sqref; // 'A1:A1048576'(1.0: 'A:A')
wb.deleteConditionalFormat('Sheet1', 'A:A'); // 규칙 삭제
~~~~

`Sheet1!A1`, `A`, `1`, `A:1`, `0:0`, `1048577:1048577`, `XFE:XFE`, `A1;B2`,
`=A1`, `""` 같은 잘못된 문자열은 잘못된 참조 오류로 실패합니다.

**영향 범위:** 시트 이름이 포함된 범위 등 잘못된 `sqref` 문자열을 넘기던
코드와, `getConditionalFormats` 결과를 열 전체·행 전체 입력 문자열과 직접
비교하던 코드입니다.

**대응:** 잘못된 범위 문자열을 수정하고, 읽어 온 범위는 저장된 형식을 기준으로
비교하세요.

### 쓰기에서 거부되는 값

다음 값들은 쓰기 전에 오류를 반환합니다.

 -  워크북 셀에 쓰려는 `NaN`과 무한대 숫자(`StreamWriter`는 1.0.1에서도
    거부했습니다)
 -  인식된 Excel 오류 코드가 아닌 오류 값(예: `#FOO`)
 -  모든 런(run)의 UTF-8 바이트 합계가 32,767바이트를 넘는 서식 있는 텍스트
 -  `0` 이하의 글꼴 크기
 -  음수 페이지 여백
 -  1,584 pt를 넘는 도형 선 굵기
 -  Rust에서 바깥 배열에 행이 하나 이상 포함된 경우 `start_row = 0`을 넘긴
    `set_sheet_data`(1.0.1에서는 빈 행 두 개 이상이 검사를 통과할 수 있었으며,
    바깥 배열이 비어 있으면 여전히 시작 행을 검사하지 않습니다)
 -  Rust `sheetkit_core::sheet::set_default_col_width`에 전달한 `NaN` 또는
    `-INFINITY`를 포함한 음수 너비(`set_col_width`와 같은 `0.0..=255.0` 범위를
    강제하며 `Error::ColumnWidthExceeded`를 반환합니다. Node.js 래퍼는 없습니다)

**영향 범위:** 검증하지 않은 값을 쓰기 API에 전달하는 코드입니다.

**대응:** 쓰기 전에 값을 검증하거나 쓰기 오류를 처리하세요.

### 정의된 이름

`setDefinedName` / `set_defined_name`은 비어 있거나 공백만 있는 값, 테이블
이름과 동일한 이름, `RC`, `R1C`, `RC2`처럼 행이나 열 일부가 생략된 R1C1 참조를
거부합니다(1.0.1에서도 전체 `R1C1` 참조와 `R` / `C`는 이미 거부했습니다).
자세한 내용은 [정의된 이름](../api-reference/advanced.md#정의된-이름)을
참고하세요.

### 스트림 쓰기의 스타일 ID

1.0에서는 스트림으로 기록한 스타일 ID를 검사하지 않고 저장했습니다. 1.1에서도
`applyStreamWriter` / `apply_stream_writer`는 아직 등록되지 않은 스타일 ID를
허용하지만, 모든 저장 메서드(`save`, `saveWithPassword`, `writeBuffer` 및
동기/Rust 메서드)가 바이트를 쓰기 전에 ID를 검증합니다. 스트림으로 기록한 셀,
행, 열 중 존재하지 않는 스타일 ID가 있으면 `style not found: <max_missing_id>`
오류로 실패하고 기존 대상 파일은 그대로 유지됩니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
const writer = wb.newStreamWriter('Report');
writer.writeRowWithStyle(1, ['Total'], 1); // 스타일 1을 아직 등록하지 않았습니다.
wb.applyStreamWriter(writer);              // 정상 적용됩니다.

wb.addStyle({ font: { bold: true } });     // 스타일 1을 등록합니다.
await wb.save('report.xlsx');              // 등록하지 않았다면 'style not found: 1' 오류가 발생합니다.
~~~~

이미 로드된 파일 안에 있던 스타일 인덱스는 1.0과 마찬가지로 변경 없이 그대로
저장됩니다.

**영향 범위:** 등록하지 않은 스타일 ID를 `StreamWriter`에 전달하고 1.0에서 검사
없이 저장되던 동작에 의존한 코드입니다.

**대응:** 저장을 호출하기 전에 스트림에서 사용한 모든 스타일 ID를 `addStyle` /
`add_style`로 등록하세요.

### 날짜 셀과 캐시된 수식 날짜            {#date-cells-and-cached-formula-dates}

새 `t="d"` 셀을 만드는 쓰기 경로는 `StreamWriter`(`CellValue::Date` 및 캐시된
수식 날짜 결과)와 캐시된 수식 날짜 결과를 기록하는 워크북 쓰기 API 두
곳뿐입니다. `set_cell_value` / `setCellValue`로 일반 날짜를 쓰는 경우에는
1.0.1과 동일하게 날짜 스타일이 적용된 숫자 셀을 기록합니다.

1.1에서는 새로 쓰는 날짜 시리얼이 `YYYY-MM-DDTHH:MM:SS`(가장 가까운 초로
반올림) 형식으로 표현 가능할 때만 `t="d"`를 사용합니다. 즉 `floor(serial)`이
`1..=2958465`(`1900`년~`9999`년)이고 반올림 시각이 `24:00:00` 미만인 유한
시리얼만 `t="d"`로 저장하며, 그 밖의 유한한 날짜 시리얼은 스타일(`s`)과
수식(`<f>`)을 유지한 채 `t` 속성 없는 일반 숫자 셀로 기록합니다. 연 워크북에
이미 들어 있던 변경되지 않은 `t="d"` 셀은 저장 시 `t="d"`를 유지하며(원본 복사
시 원래 XML 유지, 재작성 시 파싱된 값 기록), 유한하지 않은 날짜 시리얼은 쓰기
전에 `Error::StreamNonFiniteValue`(`fromJSON`의 `formulas: 'allow'`에서는
`TypeError`, `formulas: 'text'`는 결과 검증 없이 수식 텍스트 저장,
`formulas: 'reject'`는 수식 객체 거부)로 실패합니다.

날짜 숫자 서식이 없거나 `DateInterpretation::CellType` /
`dateInterpretation: 'cellType'`으로 연 경우, 숫자 셀로 대체 기록된 날짜는
숫자(`CellValue::Number` / `number`)로, 캐시된 수식 결과는
`{ valueType: 'number', numberValue }`로 읽힙니다. `SheetData`는 수식 문자열을
셀 값으로 반환하고 `getRowsRaw`는 이를 `cellStringValues`에 저장합니다. 기본
`NumFmt` 모드에서 날짜 숫자 서식이 있으면 일반 셀과 노출된 캐시 결과 모두
날짜로 승격됩니다.

다음 표는 스타일 없는 스트림 날짜와 캐시된 수식 날짜의 1.0.1과 1.1 결과를
비교합니다.

| 입력(스타일 없는 셀)                                     | 1.0.1 바이트 및 다시 읽기                                                                | 1.1 바이트 및 다시 읽기                                                         |
| -------------------------------------------------------- | ---------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------- |
| `StreamWriter` `Date(2958465.5)`                         | `<c r="A1" t="d"><v>9999-12-31T12:00:00</v></c>` -> `Date(2958465.5)`                    | 변경 없음                                                                       |
| `StreamWriter` `Date(2958466)`                           | `t="d"` 및 `<v>+10000-01-01T00:00:00</v>` -> `Date`                                      | `<c r="A1"><v>2958466</v></c>` -> `Number(2958466)`                             |
| `StreamWriter` `Date(0.5)`, `Date(-1)`, `Date(95051806)` | `t="d"` 및 숫자 `<v>` -> `Date`                                                          | `t` 없음, 동일 `<v>` -> `Number`                                                |
| `StreamWriter` `Date(45458.9999999)`(`24:00` 반올림)     | `t="d"` 및 `<v>45458.9999999</v>` -> `Date`                                              | `<c r="A1"><v>45458.9999999</v></c>` -> `Number(45458.9999999)`                 |
| 수식 `1`과 캐시된 `Date(2958466)`                        | `<c r="A1" t="d"><f>1</f><v>+10000-01-01T00:00:00</v></c>` -> `Formula { result: Date }` | `<c r="A1"><f>1</f><v>2958466</v></c>` -> `Formula { result: Number(2958466) }` |

**영향 범위:** `floor(serial)`이 `1..=2958465` 밖이거나 시각이 `24:00:00`으로
반올림되는 스타일 없는 스트림 날짜 또는 캐시된 수식 날짜입니다. 날짜 스타일
승격이 적용되지 않으면 숫자로 읽힙니다.

**대응:** `DateInterpretation::NumFmt` 승격이 필요하면 날짜 스타일을 적용하거나
숫자 읽기 결과를 처리하세요. 일반 날짜 값에 날짜 스타일을 자동으로 적용하는
API는 `set_cell_value` / `setCellValue`뿐이며(캐시된 수식 날짜에는 미적용),
`set_cell_values` / `setCellValues`, `set_row_values` / `setRowValues`,
`set_sheet_data` / `setSheetData`, `set_sheet_data_buffer` /
`setSheetDataBuffer`, `fromJSON`, `StreamWriter`는 날짜 스타일을 자동으로
붙이지 않습니다.

### 저장되는 텍스트

텍스트 직렬화는 XML 1.0 및 `ST_Xstring` 규칙을 따릅니다.

 -  XML에 담을 수 없는 문자는 셀 문자열과 일반 메모 텍스트에서 `_x0001_` 형식의
    이스케이프로 저장하고, 스레드 댓글 텍스트를 포함한 그 밖의 XML 필드에서는
    제거합니다.
 -  `ST_Xstring` 필드의 리터럴 `_x0041_` 같은 텍스트는 `_x005F_x0041_`로
    저장되어 저장 후 다시 읽어도 그대로 유지됩니다.
 -  일반 문자 데이터의 캐리지 리턴은 `&#13;`로, 속성 값의 탭·줄바꿈·캐리지
    리턴은 숫자 문자 참조로 기록합니다(XML 주석, CDATA, 처리 명령은 XML 무효
    문자만 제거하고 그대로 통과합니다).
 -  `"\r"`처럼 캐리지 리턴만 들어 있는 공유 문자열은 `xml:space="preserve"`를
    유지하므로 1.0처럼 빈 문자열로 사라지지 않고 보존됩니다.
 -  `StreamWriter`는 제어 문자를 버리지 않고 이스케이프합니다.

셀 문자열과 일반 메모에서 이스케이프된 문자는 저장 후 다시 열 때 복원되지만,
다른 필드에서 제거된 문자는 복원되지 않습니다. 자세한 규칙은
[텍스트와 오류 값 규칙](../api-reference/cell.md#텍스트-및-오류-값-규칙)을
참고하세요.

### 심볼릭 링크를 통한 저장

저장 대상이 심볼릭 링크이면 최종 대상 파일의 확장자가 전달한 경로의 확장자와
같아야 합니다. 디렉터리와 일반 파일이 아닌 대상은 거부됩니다. 심볼릭 링크를
아예 허용하지 않으려면 Node.js에서 `followSymlinks: false`, Rust에서
`SaveSymlinkPolicy::Refuse`를 지정하세요. 자세한 내용은
[Symbolic link와 대상 디렉터리](../api-reference/workbook.md#심볼릭-링크와-대상-디렉터리)를
참고하세요.

**영향 범위:** 다른 확장자의 파일을 가리키는 심볼릭 링크를 통해 저장하는
코드입니다.

**대응:** 링크 대상의 확장자를 일치시키거나 실제 경로로 직접 저장하세요.

### 그 밖의 저장 변경

 -  지연 모드로 연 워크북에서 수정하지 않은 워크시트를 raw 복사하기 전에 원본
    파일의 지문(fingerprint)이 바뀌었는지 확인하고, 변경이 감지되면 해당 시트를
    다시 검증합니다. 재검증에 실패하거나 복사 후 지문이 달라졌으면 저장이
    실패합니다.
 -  중복된 콘텐츠 유형 항목을 하나로 병합합니다.
 -  확장자 기본 MIME 타입과 다른 이미지는 콘텐츠 유형 override 항목을
    추가합니다.
 -  `deleteChart`는 다른 드로잉이 여전히 참조하는 차트 파트를 보존합니다.
 -  이름이 잘못된 메모 파트와 VML 파트는 저장 시 이름을 변경합니다.
 -  4 GiB를 넘는 엔트리처럼 ZIP64가 필요한 `trusted` 저장은 오프셋만 ZIP64가
    필요한 엔트리를 포함해 중앙 레코드에 ZIP64가 필요한 모든 엔트리의 최소 압축
    해제 버전을 4.5로 기록합니다.

### 피벗 테이블

SheetKit이 작성한 피벗 테이블은 Excel에서 복구 없이 열립니다. 피벗 정의에
`dataCaption="Values"`가 포함되며, 공유 항목(shared items)이 Excel과 동일한
형식으로 값 타입을 선언하고, 모든 피벗 캐시 레코드는 인라인 숫자 대신 필드의
공유 항목을 가리키는 `<x>` 인덱스를 저장합니다.

피벗 캐시 레코드를 직접 파싱하는 도구는 `<x>` 인덱스를 해석해야 합니다.

### 스타일 테이블 크기 제한

`untrusted` 워크북에서 `addStyle` / `add_style`과 `setConditionalFormat` /
`set_conditional_format`은 스캔하는 스타일 테이블이 130,860개(SheetKit의 65,430
스타일 상한의 2배)를 초과하면 워크북을 수정하지 않고 `cell styles exceeded`
오류로 실패합니다. 자세한 내용은 [스타일](../api-reference/style.md)을
참고하세요.

### ZIP 항목의 수정 시각

새로 쓰는 ZIP 엔트리는 다른 의존성이 `zip` 크레이트의 `time` 피처를 켜더라도
항상 고정 수정 시각 `1980-01-01 00:00`을 기록합니다. 지연 모드로 연 워크북에서
수정하지 않고 raw 복사하는 워크시트는 압축된 본문과 유효한 원본 수정 시각을
유지한 채 ZIP 헤더를 다시 구성합니다.

### 저장된 아카이브 바이트

워크시트 행과 셀은 이제 아카이브에 직접 스트리밍되며, 동일한 워크시트 모델에
대해 serde 라이터와 같은 XML을 출력합니다. 다만 1.1에서는 텍스트 직렬화,
차트·드로잉 루트, 피벗 캐시 레코드, 콘텐츠 유형 항목이 바뀌므로 다른 파트의
바이트는 1.0.1과 다를 수 있습니다.

또한 의존성 그래프에서 활성화된 `flate2` deflate 백엔드(기본 Rust 백엔드 또는
쓰기 분할 방식에 영향을 받는 `zlib-rs`)에 따라 압축된 바이트가 달라질 수
있습니다. 두 방식 모두 동일한 XML로 풀리는 유효한 deflate 스트림을 생성합니다.
`trusted` 저장은 4 GiB ZIP32 범위를 넘는 엔트리와 아카이브에만 ZIP64 헤더를
추가하고, 그보다 작은 파일은 ZIP32를 유지합니다.

**영향 범위:** `.xlsx` 아카이브 전체 바이트를 직접 비교하거나 해시하는
테스트입니다.

**대응:** 원시 ZIP 바이트 대신 압축을 푼 XML 파트나 다시 연 워크북 값을
비교하세요.


차트
----

### 차트가 있는 워크북의 행과 열 편집

1.0에서는 SheetKit이 직접 저장한 파일을 포함해 파일에서 읽은 차트가 하나라도
있는 워크북에서 행이나 열을 삽입·삭제하면
`XML deserialization error: ... missing field 'c:chart'` 오류로 실패했습니다.

1.1에서는 `insertRows`, `removeRow`, `duplicateRow`, `insertCols`,
`removeCol`(및 Rust 대응 메서드)이 로드된 차트의 계열(series) 참조를
`addChart`로 추가한 차트와 동일하게 이동시킵니다. 대상은
[차트](../api-reference/chart.md)에 나열된 차트 유형의 계열 이름,
항목(category), 값, X 값, Y 값, 거품 크기입니다. 참조 텍스트만 갱신하고 나머지
차트 XML은 바이트 그대로 유지하며, 다른 시트를 참조하는 차트는 건드리지
않습니다. 차트 파트를 읽을 수 없으면 워크북을 변경하지 않고 편집이 중단됩니다.

차트 제목 참조, 다단계 항목 참조, 데이터 레이블 범위, 오차 막대 범위, Excel
2013 확장 참조는 여전히 이동하지 않으며, 계열의 항목 열 전체를 삭제하면 항목
참조에 `#REF!`가 기록됩니다.
[알려진 제한 사항](./known-limitations.md#구조-편집)을 참고하세요.

### 저장한 파일의 차트와 드로잉 루트

1.0은 차트 파트를 접두사 없는 `chartSpace` 루트로, 드로잉 파트를 접두사 없는
`wsDr` 루트로 네임스페이스 없이 기록해 Excel에서 열리지 않았습니다. 1.1에서
새로 직렬화하는 차트와 드로잉 파트는 각 네임스페이스에 속한 `c:chartSpace`와
`xdr:wsDr`를 사용하므로 Excel이 세로 막대, 꺾은선, 원형, 분산형, 콤보 차트를
복구 없이 열고 행·열 편집 후에도 계열 수식을 유지합니다. 보존된 원본 XML 파트는
계열 참조 편집 이후의 구버전 접두사 없는 차트 루트를 포함해 기존 루트를 유지할
수 있습니다.

SheetKit은 두 형태를 모두 읽으므로 1.0 파일도 계속 열립니다. 저장된 XML을
검사하는 외부 도구는 네임스페이스가 아닌 루트의 로컬 이름으로 두 형태를 모두
인식해야 합니다.


수식 계산
---------

### 열 전체와 행 전체 참조

수식 엔진이 `A:A`, `$A:$C`, `Sheet1!A:B`, `'My Sheet'!$B:$B`, `1:1`, `$2:3`,
`Sheet1!1:3` 같은 열 전체와 행 전체 참조를 파싱하고 계산합니다. 1.0에서는
`evaluate_formula`가 파싱 오류를 반환하고 `calculate_all`이 `#VALUE!`를
저장했습니다. 격자 범위를 벗어난 표기(`XFE:XFE`, `0:0`)와 혼합 표기(`A:B1`,
`1:2A`)는 계속 파싱 오류입니다.

~~~~ typescript
wb.setCellFormula('Sheet1', 'D1', 'SUM(A:A)');
wb.calculateAll(); // 1.0: #VALUE!, 1.1: A열 합계
~~~~

범위 평가는 신뢰 수준과 무관하게 값이 있는 셀만 방문하지만, 수식 제한은 빈 셀을
포함한 전체 넓이를 기준으로 사용량을 계산합니다.

 -  **`untrusted`:** 64비트 빌드에서 셀당 32바이트로 계산하므로 열 전체 참조
    하나(1,048,576셀)가 `operation_range_cells`에서 1,048,576,
    `per_formula_read_bytes`에서 32 MiB를 소비합니다. 기본값에서는 수식당 약
    8개, 계산 전체에서 약 256개의 열 전체 참조까지 허용되며 초과 시
    [안내 문구](#제한-오류-메시지)가 포함된 리소스 제한 오류가 발생합니다. 시트
    전체 범위(`A1:XFD1048576`)는 읽기 전에 거부됩니다.
 -  **`trusted`:** 넓이와 읽기 바이트 제한이 해제되어 열 전체 참조와 시트 전체
    참조를 제한 오류 없이 계산합니다.

1.3부터 셀이 65,536개를 넘는 범위는 사용 중인 셀만 셉니다.
[큰 범위의 제한](./migration-v1-3.md#큰-범위의-제한)을 참고하세요.

Rust에서 커스텀 `sheetkit_core::formula::CellDataProvider`를 구현했다면 큰
범위에서 빈 셀을 순회하지 않도록 `occupied_cells`를 구현하세요(기본 구현은
`OccupiedCells::Unsupported`를 반환해 모든 좌표를 조회합니다).
[수식 계산](../api-reference/formula.md)을 참고하세요.

**영향 범위:** 열 전체·행 전체 참조를 포함한 시트의 계산 결과가 `#VALUE!`에서
실제 값으로 바뀌며, 열 전체 참조가 많은 `untrusted` 워크북은 리소스 제한에 걸릴
수 있습니다.

**대응:** 신뢰할 수 있는 파일은 `trust: 'trusted'` / `Trust::Trusted`로 열고,
`untrusted` 파일에는 필요에 따라 `FormulaLimits`를 높이세요.

### 빈 셀 처리

조건 함수, 조회 함수, 비교 연산, 단일 값이 필요한 위치의 범위에서 빈 셀 처리가
Excel과 일치하도록 변경되었습니다. 다음 표는 변경 전 SheetKit 동작과 1.1 및
Excel 결과를 비교합니다.

| 수식                                                 | 셀 상태                             | 변경 전          | 1.1 및 Excel         |
| ---------------------------------------------------- | ----------------------------------- | ---------------- | -------------------- |
| `COUNTIF(r,"*")`, `COUNTIF(r,"<b")`                  | `r`이 빈 셀                         | 1, 1             | 0, 0                 |
| `COUNTIF(r,"<>5")`                                   | `r`이 빈 셀                         | 0                | 1                    |
| `COUNTIF(r,"")`, `COUNTIF(r,"=")`, `COUNTIF(r,"<>")` | `r`이 `""`를 반환하는 수식          | 0, 1, 0          | 1, 0, 1              |
| `COUNTIF(r,"<=")`                                    | `r`이 빈 셀                         | 1                | 0                    |
| `COUNTIF(r,">0")`                                    | `r`이 `TRUE`                        | 1                | 0                    |
| `COUNTIF(A1:A30,ZZ1)`                                | `ZZ1`이 빈 셀, 범위에 `0` 1개       | 16               | 1                    |
| `COUNTBLANK(A3)`                                     | `A3`이 `""`를 반환하는 수식         | 0                | 1                    |
| `VLOOKUP(5,AH1:AI12,2)`                              | `AH`: 1, 2, 빈 셀, 4, 5, 이후 빈 셀 | `"a12"`          | `"a5"`               |
| `MATCH(0,AH1:AH12,0)`                                | `0` 없음, 빈 셀 포함                | 3                | `#N/A`               |
| `MATCH(ZZ1,AP1:AP5,0)`                               | `ZZ1`이 빈 셀, `AP3` = 0            | 1                | 3                    |
| 3행, 7행의 `=BE1:BE5*2`                              | `BE3` = 3                           | 2, 2             | 6, `#VALUE!`         |
| `HB2`의 `=Sheet2!HA1:HC5+0`                          | `Sheet2!HB2` = 22                   | 11               | 22                   |
| 3행의 `=N(BE1:BE5)`, `=EDATE(BF1:BF5,1)`             |                                     | 1, 45031         | 1, `#VALUE!`         |
| `=CONCAT(BE1:BE5)`                                   | 1, 빈 셀, 3, `"x"`, 5               | `"1"`            | `"13x5"`             |
| `=ZZ1`, `=INDEX(AP1:AP5,1)`                          | 빈 셀                               | 빈 값            | 0                    |
| `=CA1&"x"`                                           | `CA1`에 `=ZZ1`                      | `"x"`            | `"0x"`               |
| `=ZZ1=""`, `=ZZ1=FALSE`                              | `ZZ1`이 빈 셀                       | `FALSE`, `FALSE` | `TRUE`, `TRUE`       |
| `AND(ZZ1:ZZ5)`, `OR(ZZ1)`                            | 빈 셀                               | `TRUE`, `FALSE`  | `#VALUE!`, `#VALUE!` |
| `IMSUM(AR1:AR3)`                                     | `"1+i"`, 빈 셀, `"2"`               | `#NUM!`          | `"3+i"`              |

적용된 세부 규칙은 다음과 같습니다.

 -  **조건 함수(`COUNTIF`, `SUMIF`, `AVERAGEIF`, `*IFS`):** `""`는 빈 셀과 빈
    텍스트에 일치하고, `"="`는 빈 셀에만, `"<>"`는 비어 있지 않은 모든 셀에
    일치합니다. 피연산자가 없는 `<`, `>`, `<=`, `>=`는 아무 셀에도 일치하지
    않습니다. 피연산자가 있으면 빈 셀은 `<>`에만 일치합니다. 빈 셀을 참조하는
    조건은 `0`(값이 `""`인 셀은 `""`)으로 평가합니다. 불리언은 `<>`를 통해서만
    숫자 조건과 일치합니다.
 -  **조회 함수:** 빈 조회 값은 `0`으로 평가합니다. 빈 셀은 일치하지 않으며
    근사 조회(`VLOOKUP`, `HLOOKUP`, `1` / `-1` 모드의 `MATCH`, `LOOKUP`)는 빈
    셀을 건너뜁니다.
 -  **수식 셀:** 빈 값으로 평가된 수식은 다른 수식에서 읽을 때도 `0`으로
    저장됩니다. 비교 연산은 상대 피연산자에 따라 빈 셀을 `0`, `""`, `FALSE`로
    취급합니다.
 -  **단일 값 위치의 범위:** `calculate_all`은 수식 셀의 행이나 열(사각형
    범위는 둘 다)을 기준으로 암시적 교집합을 적용하며, 교차하는 셀이 없으면
    `#VALUE!`를 반환합니다. `N`과 `T`는 첫 번째 셀을 취하고, Analysis ToolPak
    함수(`EDATE`, `DEC2BIN`, `IMREAL` 등)는 다중 셀 범위에 `#VALUE!`를
    반환하며, `CONCAT`은 모든 셀을 읽습니다. 소속 셀이 없는
    `evaluate_formula`는 계속 범위의 첫 번째 셀을 읽습니다.
 -  **기타 함수:** `COUNTBLANK`는 빈 텍스트를 셉니다. 값이 없는 `AND`, `OR`,
    `XOR`은 `#VALUE!`를 반환합니다. `IMSUM`과 `IMPRODUCT`는 빈 셀을 `0`으로
    처리합니다.

**영향 범위:** 빈 셀을 참조하는 수식의 계산 결과와 테스트 기대값입니다.

**대응:** 1.0에서 저장한 캐시 결과를 다시 계산하고 테스트 기대값을 갱신하세요.
Excel과 남아 있는 차이는
[Excel 호환성](./excel-compatibility.md#excel-16-118과-비교해-확인한-차이)을
참고하세요.

### 시리얼 0 이전의 `DATE`                               {#date-before-serial-0}

`DATE`는 계산된 날짜가 `1899-12-31`(시리얼 `0`) 이전이면 1.0.1처럼 음수 날짜
시리얼을 반환하지 않고 `#NUM!`을 반환합니다.

| 수식                                 | 1.0.1            | 1.1       |
| ------------------------------------ | ---------------- | --------- |
| `DATE(1900,1,-5)`                    | 날짜 시리얼 `-5` | `#NUM!`   |
| `DATE(1900,0,30)`, `DATE(1900,1,-1)` | 날짜 시리얼 `-1` | `#NUM!`   |
| `DATE(1900,1,0)`                     | 시리얼 `0`       | 변경 없음 |
| `DATE(1900,2,28)` / `DATE(1900,3,1)` | `59` / `61`      | 변경 없음 |

**영향 범위:** `DATE`의 음수 시리얼 반환에 의존하는 수식이나 테스트입니다.

**대응:** 수식과 테스트가 `#NUM!`을 처리하도록 수정하세요.


Node.js API
-----------

### `SheetData` 행의 열 위치

sparse 버퍼에서 디코딩한 행은 열 위치를 유지합니다. sparse `SheetData` 행에서
`getRow`, `toArray`, `rows`는 각 값을 `column - minCol` 위치에 배치하며(인덱스
`0`이 `minCol`이며, 인덱스에 `minCol`을 더하면 1 기반 열 번호가 됩니다), 빈
셀은 `null`로 채웁니다. 1.0에서는 값이 있는 셀만 빈틈없이 모아 반환했습니다.

~~~~ typescript
import { SheetData, Workbook } from '@sheetkit/node';

// 1행의 A1과 C1에 값이 있고 시트의 첫 열은 A입니다.
const wb = new Workbook();
wb.setCellValue('Sheet1', 'A1', 'a');
wb.setCellValue('Sheet1', 'C1', 'c');

const sheet = new SheetData(wb.getRowsBuffer('Sheet1'));
sheet.getRow(1);
// 1.0: ['a', 'c']
// 1.1: ['a', null, 'c']
~~~~

`toArray()`와 `rows()`는 결과 위치 배열이 `maxPositionalCells`(기본값은
10,000,000칸과 값이 있는 셀당 4칸 중 큰 값)를 초과하면 리소스 제한 오류를
던집니다.

**영향 범위:** `SheetData` 행을 값이 빽빽하게 모인 배열로 순회하던 코드입니다.

**대응:** 배열 인덱스에 `minCol`을 더해 1 기반 열 번호를 구하고 `null`을
건너뛰세요. 멀리 떨어진 셀이 있는 sparse 시트에는 `occupiedRows()`를 사용하세요.

### CSV와 HTML의 열 위치

`toCSV`와 `toHTML`은 sparse 시트에서도 열 위치를 유지합니다. CSV는 A열부터 모든
열마다 필드를 출력하며, sparse HTML은 버퍼의 첫 열부터 시작해 연속된 빈 열을 빈
`colspan` 셀 하나로 나타낼 수 있습니다.

~~~~ typescript
// A1 = 'a', C1 = 'c'
wb.toCSV('Sheet1');
// 1.0: 'a,c'
// 1.1: 'a,,c'
~~~~

**영향 범위:** sparse CSV나 HTML 출력을 바이트 단위로 비교하는 테스트와 빠진
열을 직접 채우던 우회 코드입니다.

**대응:** 기대 출력을 갱신하고 수동 패딩 우회 코드를 제거하세요.

### `getRowsBufferV2`와 문자열 참조

`getRowsBufferV2`는 기본적으로 1.0과 동일한 버전 2 버퍼를 반환합니다. Node.js
`TraversalOptions`에 `stringReferences: true`(또는 Rust
`sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2_with_options`에
`TraversalOptions::with_string_references(true)`)를 전달하면 반복되는 공유
문자열을 한 번만 저장해 4바이트 참조(셀 타입 `0x08`)로 가리키며, 참조가 하나
이상 사용되면 헤더 버전을 3으로 기록합니다. 반복 문자열이 없으면 버전 2를
유지합니다.

~~~~ typescript
const bufV2 = wb.getRowsBufferV2('Sheet1');                              // 헤더 버전 2
const bufV3 = wb.getRowsBufferV2('Sheet1', { stringReferences: true }); // 반복 문자열이 있으면 버전 3
~~~~

`SheetData`, 내장 디코더, `setSheetDataBuffer`는 두 버전을 모두 읽습니다.
`getRows`, `getRowsRaw`, `getRowsIterator`, `toJSON`, `toCSV`, `toHTML`은
반환값을 바꾸지 않으면서 내부적으로 문자열 참조를 요청합니다.

**영향 범위:** `stringReferences`를 켰을 때 v2 버퍼를 읽는 커스텀 바이너리
디코더와 SheetKit 1.0 디코더입니다.

**대응:** 1.0 호환성이 필요하면 기본값(`false`)을 유지하거나, 커스텀 디코더가
셀 타입 `0x08`과 헤더 버전 3을 처리하도록 업데이트하세요. 형식은
[아키텍처](../architecture.md)를 참고하세요.

### `setSheetDataBuffer`와 디코더

 -  sparse v1 버퍼의 빈 셀 레코드는 더 이상 기존 셀을 삭제하지 않으며, 모든
    형식에서 빈 셀 레코드가 무시됩니다.
 -  길이 0 버퍼, `0`이나 `1`이 아닌 불리언 바이트, dense v1이나 v2 버퍼의 빈 행
    마커는 오류를 던집니다.
 -  Rust 디코더와 TypeScript 디코더는 동일한 버퍼 입력을 수용하며, 모든 문자열
    테이블 항목은 유효한 UTF-8이어야 하고 빈 버퍼는 16바이트 헤더만으로
    구성됩니다.
 -  `SharedArrayBuffer` 기반 버퍼는 디코딩 전에 별도 복사본을 만들어 Worker가
    호출 도중에 공유 메모리를 수정하지 못하게 보호합니다. 일반 버퍼는 계속 복사
    없이 디코딩합니다.

**영향 범위:** raw 버퍼를 수동으로 생성하거나 빈 셀 레코드로 셀을 지우던
코드입니다.

**대응:** 셀을 지울 때는 `setCellValue`에 `null`을 전달하고, 버퍼 인코더가 위
규칙을 준수하는지 확인하세요.

### `SheetData` 옵션

`new SheetData(buffer, { maxPositionalCells })`로 위치 배열 셀 제한을 설정할 수
있습니다. 양의 안전한 정수 또는 `Infinity`(무제한)를 받으며 그 밖의 값에는
`TypeError`를 던집니다. 기본값은 10,000,000칸과 값이 있는 셀당 4칸 중 큰
값이며, `Workbook`의 `toJSON`, `toCSV`, `toHTML`은 `trusted` 워크북에서
`Infinity`를 전달합니다.

### 날짜 값과 입력 타입                           {#date-values-and-input-types}

 -  **네이티브 `DateValue` 결과는 항상 `iso`를 포함합니다.** 모든 네이티브
    `DateValue`(`getCellValue`, `evaluateFormula`, 그리고 `getRows`,
    `getRowsIterator`, `getCols`, `SheetStreamReader`의
    `formula.result.date`)는 변환 실패 시에도 자체 속성 `iso: null`을
    포함합니다(예: 1.0.1처럼 생략하지 않고
    `{ type: 'date', serial: 95051806, iso: null }` 반환). `getCols`와
    `SheetStreamReader`의 일반 날짜 셀은 변환 실패 시 계속 `value`를 생략하며,
    `getRows` / `getRowsIterator`도 `value`를 설정하지 않습니다.

 -  **`SheetData`와 `toJSON`이 네이티브 `iso` 문자열과 일치합니다.**
    `SheetData`와 `toJSON`은 이제 네이티브 읽기와 완전히 같은 `iso`
    문자열(`YYYY-MM-DD` 또는 `YYYY-MM-DDTHH:MM:SS`)을 생성하며,
    `10000`년~`262142`년은 앞자리 0 채움 없이 `+`를 붙입니다. 유한하지 않은
    시리얼, `1` 미만 시리얼, `95051806` 이상 시리얼, 반올림 시각이 `24:00:00`인
    경우는 `iso: null`을 반환합니다(1.0.1은 `Date.prototype.toISOString()`을
    잘라 `9999`년 이후나 일부 `95051806` 이상 시리얼에서 잘린 문자열을
    반환했습니다).

    | 시리얼                                   | 1.0.1 `SheetData` `iso`                                                                   | 1.1 (네이티브와 동일)    |
    | ---------------------------------------- | ----------------------------------------------------------------------------------------- | ------------------------ |
    | `2958465` / `2958465.5`                  | `9999-12-31` / `9999-12-31T12:00:00`                                                      | 변경 없음                |
    | `2958466`                                | 잘린 문자열                                                                               | `+10000-01-01`           |
    | `2958466.5`                              | 잘린 문자열                                                                               | `+10000-01-01T12:00:00`  |
    | `95051805.9999942` (마지막 변환 가능 값) | 잘린 문자열                                                                               | `+262142-12-31T23:59:59` |
    | `95051806` 이상                          | 반올림 시각 < `24:00:00`이고 JS `Date` 범위 안이면 잘린 JS `toISOString()`, 아니면 `null` | `null`                   |


 -  **`iso` 없는 날짜 입력을 지원합니다.** `@sheetkit/node`는
    `DateValueInput`(`iso?: string | null`), `FormulaValueInput`,
    `FormulaResultValueInput`, `CellValueInput`을 내보냅니다. `setCellValue`,
    `setCellValues`, `setRowValues`, `setSheetData`, `fromJSON`,
    `JsStreamWriter`(`writeRow`, `writeRows`, `writeRowWithStyle`)가 이 입력
    타입을 받아 쓰기 시 `iso`를 무시합니다(`fromJSON`은 명시된 `iso`가 `null`,
    `undefined`, 또는 UTF-8 64바이트 이하 문자열인지 여전히 검사합니다). 출력
    타입 `DateValue`는 `iso: string | null`을 유지하며, `JsStreamWriter`도 이제
    명시적 `iso: null`을 바로 허용합니다.

~~~~ typescript
wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45000 });
~~~~

**영향 범위:** `iso: null`이 없는 네이티브 날짜 객체를 대상으로
`'iso' in value`, `Object.hasOwn(value, 'iso')`, 또는 스냅샷 동등성을 검사하는
코드입니다.

**대응:** `'iso' in value` 대신 `value.iso !== null`을 확인하도록 바꾸고
스냅샷을 갱신하세요.

### 인수와 오류

 -  `Workbook` 메서드는 복사 대상인 옵션, 제한, 셀 값 객체를 Rust에 전달하기
    전에 자체 문자열 키 속성만 네이티브 페이로드로 복사하며, 프로토타입 상속
    속성과 클래스 getter는 무시합니다. 단, `fromJSON`은 읽으려는 셀 필드의 자체
    accessor getter를 실행하지 않고 거부하며, 셀 쓰기 검증(`setCellValue`,
    `setCellValues`, `setRowValues`, `setSheetData`)은 자체 속성 복사 전에 일반
    속성 조회로 `value.type`(및 `setCellValues`의 `cell`/`value`)을 읽고,
    `new SheetData(buffer, options)`도 일반 속성 조회로 `maxPositionalCells`를
    읽습니다.
 -  `type` 필드가 나머지 필드와 맞지 않는 셀 값 객체는 오류를 던집니다.
 -  버퍼 인수(`openBuffer*`, `addImage`, `setSheetDataBuffer`)는 다른 모든
    인수를 읽은 뒤에 읽으므로, getter가 버퍼를 detach하거나 축소하면 그 이후의
    상태가 반영됩니다.
 -  짝이 없는 UTF-16 서로게이트를 포함한 비밀번호는 오류를 던집니다.
 -  오류 메시지에 반복되는 값(시트 이름, 테이블 이름, 셀 텍스트 등)은 제어
    문자를 이스케이프한 앞 64자로 잘리며, Rust와 Node.js가 동일한 메시지를
    생성합니다.
 -  내부 Rust panic이 발생하면 프로세스가 종료되지 않고 JavaScript 오류가
    발생합니다. 오류가 난 워크북 인스턴스는 버려야 합니다. 자세한 내용은
    [알려진 제한 사항](./known-limitations.md#네이티브-패닉은-javascript-오류가-되며-해당-인스턴스는-버려야-합니다)을
    참고하세요.

**영향 범위:** 클래스 인스턴스나 상속 getter를 옵션·값 객체로 전달하거나 전체
오류 문자열을 비교하는 코드입니다.

**대응:** 옵션과 셀 값에는 일반 객체 리터럴을 전달하고, 오류는 타입이나 오류
코드로 구분하세요.


Rust API
--------

다음 구조체에 공개 필드가 추가되어 1.0.1 기준으로 작성한 전체 필드 구조체
리터럴은 컴파일되지 않습니다.

 -  `OpenLimits::parsed_element_bytes`
 -  `FormulaLimits::per_formula_read_bytes`, `per_formula_output_bytes`,
    `operation_read_bytes`
 -  `OpenOptions::require_authenticated_encryption`(`encryption` 피처)
 -  `OpenOptions::trust`
 -  `sheetkit_xml::pivot_cache::SharedItems`: `contains_mixed_types`,
    `contains_integer`, `min_value`, `max_value`
 -  `sheetkit_xml::pivot_table::PivotTableDefinition`: `data_caption`

`OpenLimits`, `FormulaLimits`, `OpenOptions`는 기본값에서 시작해 필요한 필드만
덮어쓰세요(`SharedItems`와 `PivotTableDefinition`은 `Default`를 구현하지
않으므로 새 `Option` 필드를 `None` 등으로 명시해야 합니다).

~~~~ rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_range_cells: 1 << 20,
    ..FormulaLimits::secure_default()
};
wb.calculate_all_with_limits(limits)?;
~~~~

`sheetkit-zip`에 직접 의존하는 경우 다음 변경을 확인하세요.

 -  AES 암호화 ZIP 엔트리를 읽으려면 `aes-crypto` 피처를 활성화해야
    합니다(`aes-crypto`는 더 이상 기본 피처가 아닙니다).
 -  추출 메서드(`ZipArchive::extract`,
    `ZipArchive::extract_unwrapped_root_dir`, `ZipStreamReader::extract`),
    `extract` 피처, `path` 모듈,
    `sheetkit_zip::unstable::stream`(`ZipStreamReader` 및 visitor)이
    제거되었습니다.
 -  `sheetkit_zip::read::Config`에 `max_central_directory_size: Option<u64>`와
    `enforce_header_consistency: bool`이 추가되었으므로 필드를 지정하거나
    `..Config::default()`를 사용하세요.

새로 추가된 공개 Rust 항목은 다음과 같습니다.

 -  `Trust`(`Untrusted`, `Trusted`), `OpenOptions::trust`, `Workbook::trust`,
    `Workbook::set_trust`,
    `Workbook::default_*_limits`([신뢰 수준](./trust-levels.md) 참고)
 -  `OpenLimits`, `CryptLimits`, `VbaLimits`, `SaveLimits`, `StreamLimits`,
    `TraversalLimits`, `FormulaLimits`의 `for_trust(Trust)` 및
    `TraversalLimits::new_for(trust, max_rows, max_columns, max_cells, max_output_bytes)`
 -  `ResourceLimitError::suggests_trust()`
 -  `serialize_csv_with_limit(rows, policy, limit)`
 -  `Workbook::set_sheet_data_buffer(sheet, buf, start_cell)`
 -  `sheetkit_core::formula`의 `CellArea`, `OccupiedCells`,
    `CellDataProvider::occupied_cells`(기본 구현이 제공되므로 기존 구현도
    그대로 컴파일됩니다. [수식 계산](../api-reference/formula.md) 참고)

날짜 타입은 `chrono` 대신 [`jiff`]를 사용합니다. `sheetkit_core::cell`의
`date_to_serial`, `datetime_to_serial`, `serial_to_date`,
`serial_to_datetime`(`sheetkit` 및 `sheetkit::cell`에서 re-export)과
`CellValue::From` 구현이 `jiff::civil::Date`와 `jiff::civil::DateTime`을
사용합니다(`sheetkit-core`에서 `jiff`의 `serde` 피처가 켜져 있습니다). 의존성에
`jiff = "1.0"`을 추가하세요.

~~~~ rust
// 1.0
use chrono::NaiveDate;
if let Some(date) = NaiveDate::from_ymd_opt(2025, 1, 15) {
    wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;
}

// 1.1
let date = jiff::civil::date(2025, 1, 15);
wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;
~~~~

공개 Rust 날짜 API, 시스템 시계 수식(`TODAY()` / `NOW()`), 스레드 댓글
타임스탬프를 제외하면 기존 날짜 변환·서식·텍스트 파싱 규칙은 그대로
유지됩니다(이 문서의 다른 1.1 규칙은 적용됩니다). `jiff` 전환에 따른 차이는
다음과 같습니다.

 -  **공개 Rust 날짜 범위(`-9999..=9999`).** `jiff::civil::Date`와
    `jiff::civil::DateTime`은 `-9999`년부터 `9999`년까지를 다루며,
    `serial_to_date` / `serial_to_datetime`은
    `floor(serial) >= 2958466`(`9999-12-31` 이후; `2958465.5`는 여전히
    `9999-12-31` / `9999-12-31T12:00:00`)일 때 `None`을 반환합니다. 표현 가능한
    모든 값의 결과는 1.0.1과 동일합니다.
 -  **`TODAY()`와 `NOW()`의 시계 및 시간대.** 두 함수는
    `jiff::tz::TimeZone::system()`으로 로컬 시간대를 조회해 성공한 결과를 최대
    5분간 캐시하며, Windows를 포함해 플랫폼 설정보다 `TZ` 환경 변수를 먼저
    확인합니다. 해석할 수 없는 `TZ`나 조회 실패는 캐시되지 않고
    `Etc/Unknown`(UTC)으로 동작합니다. 1970년 이전이거나 `jiff`
    범위(`-009999-01-02T01:59:59Z`~`9999-12-30T22:00:00.999999999Z`) 밖의
    시스템 시계는 panic 대신 `#NUM!`을 반환합니다.
 -  **스레드 댓글 타임스탬프.** 1970년 이전이거나 `jiff` 범위 밖의 시스템
    시계는 panic을 일으키지 않고 가까운 끝값(`-9999-01-02T01:59:59.00` 또는
    `9999-12-30T22:00:00.99`)으로 고정되며, 타임스탬프 형식은 동일합니다.

[`jiff`]: https://docs.rs/jiff


CSV와 CLI 출력
--------------

### CSV 인용

기본 CSV 정책(`spreadsheet-safe`)은 Rust, Node.js, CLI 모두에서 `;`를 목록
구분자로 쓰는 스프레드시트가 필드를 분리하지 않도록 `;`나 TAB이 들어 있는
필드도 따옴표로 감쌉니다. Node.js에서 `,` 이외의 구분자를 지정하면 `,`가 들어
있는 필드도 따옴표로 감쌉니다. 1.0 방식이 필요하면
`CsvFormulaPolicy::RawExchange` / `formulaPolicy: 'raw-exchange'`를
사용하세요(수식 텍스트 무력화도 꺼지므로 신뢰할 수 있는 데이터에만 사용해야
합니다).

### 큰 정수

절댓값이 `2^53` 이상인 정수는 Rust CSV, CLI의 사람이 읽는 출력, SVG 출력에서
1.0처럼 `i64::MAX` / `i64::MIN`으로 포화되지 않고 `f64` 표시 형식으로
출력됩니다. CLI JSON은 이미 유한 숫자를 `f64`로 직렬화했습니다. 셀 숫자는
`f64`로 저장되므로 53비트를 넘는 정수 정밀도는 복원되지 않습니다.

### 터미널 출력

 -  `read -f csv`는 파이프 출력이나 `--trusted` 사용 시에도 원시 CSV 출력에 64
    MiB 제한을 적용합니다. stdout이 터미널이면 터미널 제어 문자, 양방향 제어
    문자, 일부 보이지 않는 서식 문자를 이스케이프하고(ZWNJ와 ZWJ는 그대로 유지)
    이스케이프된 출력에도 별도 64 MiB 제한을 적용합니다. 파이프나 파일 출력은
    이스케이프하지 않으며, `convert --trusted`는 CSV 출력 제한을 해제합니다.
 -  사람이 읽는 출력과 `-f json` 출력은 출력 대상과 무관하게 항상 양방향 제어
    문자와 일부 보이지 않는 서식 문자를 이스케이프합니다(ZWNJ와 ZWJ는 그대로
    유지; JSON은 `\uXXXX` 이스케이프를 사용하므로 파싱 값은 동일합니다).
    [CLI](./cli.md#read)를 참고하세요.

**영향 범위:** 원시 CLI stdout을 바이트 단위로 비교하는 스크립트입니다.

**대응:** 이스케이프되지 않은 바이트가 필요하면 CSV를 파일이나 파이프로
저장하고, JSON은 파싱된 값을 비교하세요.


새 옵션과 제한
--------------

Node.js는 숫자 옵션과 제한이 유한하고 음수가 아닌 안전한 정수인지 검사합니다.
Rust는 설정된 상한을 검사해 초과 시 리소스 제한 오류를 반환합니다.

### 열기

| Rust                                                                        | Node.js                 | `untrusted` 기본값 | `untrusted` 상한 | 제한 대상                                                                                                                      |
| --------------------------------------------------------------------------- | ----------------------- | ------------------ | ---------------- | ------------------------------------------------------------------------------------------------------------------------------ |
| `OpenLimits::parsed_element_bytes`, `OpenOptions::max_parsed_element_bytes` | `maxParsedElementBytes` | 1 GiB              | 4 GiB            | XML에서 파싱해 보관하는 목록 요소(공유 문자열, 스타일, 관계)의 고정 구조체 크기(힙 데이터, 할당 오버헤드, 워크시트 행/셀 제외) |

열기 1회 또는 지연 시트 로드 1회 동안 `parsed_element_bytes`는 최소
1바이트(Node.js에서는 양의 안전한 정수)여야 하며, 초과 시 category `xml`,
dimension `retained_bytes`의 리소스 제한 오류가 발생합니다(64비트 빌드에서 일반
공유 문자열 8,388,608개는 약 604 MB를 차지합니다). `trusted` 열기에서는
생략하거나 1 GiB 기본값을 그대로 두면 제한이 해제되지만, 다른 값을 지정하면 4
GiB를 넘더라도 그대로 적용됩니다. 1.3부터는 모델 없이 보관하는 XML도
합산합니다. [1.3 마이그레이션](./migration-v1-3.md#열기와-저장)을 참고하세요.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', { maxParsedElementBytes: 2 * 1024 ** 3 });
~~~~

~~~~ rust
use sheetkit::{OpenOptions, Workbook};

let opts = OpenOptions::new().max_parsed_element_bytes(2 * 1024 * 1024 * 1024);
let wb = Workbook::open_with_options("large.xlsx", &opts)?;
~~~~

다른 열기 기본값(입력 128 MiB, ZIP 엔트리 4,096개, 엔트리 및 XML 파트당 256
MiB, 합계 512 MiB, 압축률 100:1)은 1.0과 동일하며, 이제 Node.js에서도 각각
지정할 수 있습니다([새 Node.js 열기 옵션](#new-nodejs-open-options) 참고).
건너뛴 XML 이벤트 버퍼 4,194,304개(`trusted` 워크북에서는 해제), EOCD 검색 범위
65,557바이트, [XML 구조 제한](#xml-구조-제한)은 변경할 수 없는 고정 제한입니다.

### 수식 평가 제한

`FormulaLimits`는 Node.js의 `calculateAll`, `evaluateFormula`,
`setCellFormula`, `fillFormula`(camelCase 필드명 사용, 예:
`perFormulaReadBytes`)와 Rust의 `calculate_all_with_limits`,
`evaluate_formula_with_limits`, `set_cell_formula_with_limits`,
`fill_formula_with_limits`에 적용됩니다. `per_formula_*` 필드는 수식 하나에,
`operation_*` 필드는 작업 한 번 전체에 적용됩니다.

기본 `untrusted` 제한은 노드 16개 안팎의 수식 1,000,000개, 10,000행 범위의
`SUMIF` 10,000개, 수천 행 대상의 `VLOOKUP`/`COUNTIF`/`INDEX`·`MATCH`, 30바이트
수식을 200,000행에 채우는 `fillFormula` 같은 대형 워크북을 처리합니다.

| 필드(`snake_case` / `camelCase`) | 1.1 `untrusted` 기본값 | 1.0 기본값 | `untrusted` 상한 | 제한 대상                                          |
| -------------------------------- | ---------------------- | ---------- | ---------------- | -------------------------------------------------- |
| `per_formula_input_bytes`        | 32,768                 | 동일       | 65,536           | 수식 하나의 텍스트 길이                            |
| `per_formula_nesting_depth`      | 64                     | 동일       | 128              | 수식 하나의 중첩 깊이(Excel 한도: 64)              |
| `per_formula_binary_chain_depth` | 512                    | 동일       | 4,096            | 수식 하나의 연쇄 이항 연산자 수                    |
| `per_formula_tokens`             | 16,384                 | 동일       | 65,536           | 수식 하나의 토큰 수                                |
| `per_formula_ast_nodes`          | 16,384                 | 동일       | 32,768           | 수식 하나의 파싱된 AST 노드 수                     |
| `per_formula_read_bytes`         | 256 MiB                | 신규       | 4 GiB            | 수식 하나가 읽은 셀에서 복사해 유지하는 값 메모리  |
| `per_formula_output_bytes`       | 1 MiB                  | 신규       | 64 MiB           | 수식 하나가 생성하는 단일 텍스트 값 최대 크기      |
| `operation_input_bytes`          | 256 MiB                | 4 MiB      | 4 GiB            | 스캔한 수식 텍스트 합계                            |
| `operation_tokens`               | 268,435,456            | 1,048,576  | 4,294,967,296    | 스캔한 토큰 수                                     |
| `operation_ast_nodes`            | 16,777,216             | 1,048,576  | 67,108,864       | 한 계산 동안 유지하는 파싱된 노드 수               |
| `operation_range_cells`          | 268,435,456            | 131,072    | 4,294,967,296    | 방문한 범위 셀 수                                  |
| `operation_dependency_edges`     | 67,108,864             | 524,288    | 1,073,741,824    | 수식 셀 간 참조 수                                 |
| `operation_ready_queue_ops`      | 8,388,608              | 524,288    | 33,554,432       | 정렬 작업 수(수식당 2회)                           |
| `operation_evaluation_steps`     | 67,108,864             | 1,048,576  | 1,073,741,824    | 평가 단계 수                                       |
| `operation_match_work`           | 4,294,967,296          | 1,048,576  | 68,719,476,736   | 와일드카드 및 조건 일치 작업량                     |
| `operation_output_bytes`         | 1 GiB                  | 16 MiB     | 16 GiB           | 중간 값과 수식 편집 결과를 포함한 생성 텍스트 합계 |
| `operation_read_bytes`           | 4 GiB                  | 신규       | 64 GiB           | 평가 중 셀에서 복사한 모든 텍스트 합계             |

수식 제한 참고 사항은 다음과 같습니다.

 -  `per_formula_output_bytes`(기본 1 MiB)는 Excel 셀 최대 길이(32,767자)의 약
    10배를 수용하며, `trusted` 워크북에는 기본 수식별 텍스트 출력 상한이
    없습니다.
 -  `operation_dependency_edges`는 수식 셀 사이의 간선만 세므로 값 셀을
    가리키는 일반 범위가 제곱으로 늘어나지 않습니다.
 -  `operation_ready_queue_ops`는 수식 파싱 전에 검사하므로 `untrusted` 기본값
    기준 단일 계산당 최대 4,194,304개 수식을 허용합니다.
 -  `untrusted`의 `per_formula_*` 상한은 동일하며 `operation_*` 상한은 모두
    상향되었습니다. `trusted` 워크북에서는 스택 보호
    상한(`per_formula_nesting_depth` 128, `per_formula_binary_chain_depth`
    4,096)만 강제됩니다.
 -  `new Workbook()`을 포함한 `trusted` 워크북은 중첩 깊이 128, 이항 연쇄
    4,096, 토큰 65,536, AST 노드 32,768로 상향하고 `per_formula_input_bytes`는
    32,768로 유지하며 나머지 필드는 해제합니다. 제한을 명시하지 않는 메서드는
    `secure_default()` 대신 워크북의 기본값을 사용합니다.

제한을 초과하면 category, dimension, limit, observed, stage를 담은 리소스 제한
오류가 발생합니다.

| 제한                                               | Dimension                              |
| -------------------------------------------------- | -------------------------------------- |
| `per_formula_read_bytes`                           | `retained_bytes`                       |
| `per_formula_output_bytes`, `operation_read_bytes` | `output_bytes`                         |
| 수식 수(수식당 ready queue 연산 2회)               | `operation_count`(수식 파싱 전에 검사) |

~~~~ typescript
wb.calculateAll({ operationRangeCells: 1_048_576, operationReadBytes: 256 * 1024 * 1024 });
~~~~

### 그 밖의 제한

`SheetData` 위치 배열(`new SheetData(buffer, { maxPositionalCells })`로 설정
가능하며 `trusted` 워크북의 `toJSON`, `toCSV`, `toHTML`은 `Infinity`를 전달)을
제외한 1.1의 새 제한들은 고정값입니다. “`untrusted` 전용” 항목은 `trusted`
워크북에서 해제됩니다.

| 대상                                                                                    | 제한                                          |
| --------------------------------------------------------------------------------------- | --------------------------------------------- |
| 그림, 메모, 스레드 댓글, 조건부 서식 조회 메서드의 반복 페이로드 복사(`untrusted` 전용) | 호출당 256 MiB                                |
| 숫자 서식 코드 길이                                                                     | 4,096바이트 초과 시 `` `General` `` 서식 적용 |
| `addStyle`과 `setConditionalFormat`이 스캔하는 스타일 테이블(`untrusted` 전용)          | 130,860개                                     |
| 하이퍼링크 대상 및 표시 텍스트 / 툴팁                                                   | 2,084 / 255 UTF-16 코드 유닛                  |
| `SheetData` 위치 배열                                                                   | 10,000,000칸과 값이 있는 셀당 4칸 중 큰 값    |
| CLI 터미널 CSV 출력(이스케이프 후)                                                      | 64 MiB                                        |
| 오류 메시지에 반복되는 값                                                               | 64자                                          |


옵션으로 켜는 기능
------------------

다음 기능들은 1.1에 새로 추가되었으며 활성화하지 않으면 기본 동작이 바뀌지
않습니다.

| 기능                                      | Rust                                             | Node.js                                                             |
| ----------------------------------------- | ------------------------------------------------ | ------------------------------------------------------------------- |
| JSON 수식 객체를 거부하거나 텍스트로 저장 | 없음                                             | `fromJSON(..., { formulas: 'reject' \| 'text' })`(기본값 `'allow'`) |
| 지정한 하이퍼링크 스킴만 허용             | `HyperlinkPolicy::check`                         | `setCellHyperlink(..., { allowedSchemes })`                         |
| 비인증(Standard) 암호화 거부              | `OpenOptions::require_authenticated_encryption`  | `requireAuthenticatedEncryption: true`                              |
| 저장 시 심볼릭 링크 거부                  | `SaveSymlinkPolicy::Refuse`                      | `followSymlinks: false`                                             |
| v2 버퍼에서 반복 문자열을 한 번만 저장    | `TraversalOptions::with_string_references(true)` | `stringReferences: true`                                            |
| 스트림 라이터 임시 파일 조기 해제         | `StreamWriter` 드롭                              | `close()` 또는 `using`                                              |

`fromJSON`에서 `"=1+1"` 같은 일반 문자열은 항상 텍스트로 저장되며, `formulas`
옵션은 `{ type: 'formula', formula }` 객체의 처리 방식(`'allow'`, `'reject'`,
`'text'`)을 제어합니다. 자세한 내용은
[데이터 기능](../api-reference/data-features.md)(JSON, 하이퍼링크),
[보안과 보호](../api-reference/security-and-protection.md)(암호화),
[스트리밍과 대량 전송](../api-reference/streaming-and-transfer.md)(`StreamWriter`),
[워크북](../api-reference/workbook.md)(저장, 버퍼)을 참고하세요.


신뢰할 수 없는 파일 다루기
--------------------------

1.1의 `untrusted` 수식 기본값은 큰 정상 워크북을 수용하므로, 악의적인 파일에
`calculateAll`을 실행하면 제한에 걸리기 전까지 약 5 GB의 추가 메모리와 수십
초의 CPU를 사용할 수 있습니다. 메모리가 제한된 환경의 서비스는 더 낮은 제한을
명시적으로 전달하세요.

연 파일은 `trusted`로 열거나 `set_trust` / `setTrust('trusted')`로 승격하지
않는 한 `untrusted`가 기본값입니다. `Workbook::new()`나 `new Workbook()`으로
만든 워크북은 `trusted`로 시작하므로, 신뢰할 수 없는 데이터를 채울 때는
작업마다 제한을 명시하세요.

위 표의 1.0 기본값이 보수적인 기준선이 됩니다. 다만 일반 워크북 상당수도 거부할
수 있으므로 실제 워크로드로 먼저 검증하세요. 1.1에 추가된 세 필드는 지정하지
않으면 기본값을 유지합니다.

~~~~ rust
use sheetkit::FormulaLimits;

let conservative = FormulaLimits {
    operation_input_bytes: 4 * 1024 * 1024,
    operation_tokens: 1_048_576,
    operation_ast_nodes: 1_048_576,
    operation_range_cells: 131_072,
    operation_dependency_edges: 524_288,
    operation_ready_queue_ops: 524_288,
    operation_evaluation_steps: 1_048_576,
    operation_match_work: 1_048_576,
    operation_output_bytes: 16 * 1024 * 1024,
    ..FormulaLimits::secure_default()
};
wb.calculate_all_with_limits(conservative)?;
~~~~

~~~~ typescript
const conservative = {
  operationInputBytes: 4 * 1024 * 1024,
  operationTokens: 1_048_576,
  operationAstNodes: 1_048_576,
  operationRangeCells: 131_072,
  operationDependencyEdges: 524_288,
  operationReadyQueueOps: 524_288,
  operationEvaluationSteps: 1_048_576,
  operationMatchWork: 1_048_576,
  operationOutputBytes: 16 * 1024 * 1024,
};
wb.calculateAll(conservative);
~~~~

신뢰할 수 없는 데이터를 다룰 때는 다음 보호 장치도 함께 검토하세요.

 -  신뢰할 수 없는 하이퍼링크 대상에는 `allowedSchemes` 허용 목록을 적용하세요.
 -  `fromJSON`에는 `formulas: 'reject'` 또는 `'text'`를 전달하세요.
 -  무결성 검증이 필요한 암호화 파일에는 `requireAuthenticatedEncryption`을
    켜세요.
 -  공유 디렉터리에 저장할 때는 `followSymlinks: false`를 지정하세요.
 -  예상 입력 크기에 맞춰 열기 제한(`maxOuterInputBytes`,
    `maxParsedElementBytes`)을 낮추세요.


성능
----

다음 아키텍처 변경은 반환값이 아니라 입력 크기에 따른 확장 방식을 개선합니다.

 -  **워크시트 읽기:**
    [일반 경로로 읽는 워크시트](#일반-경로로-읽는-워크시트)를 제외하면
    `quick-xml`의 serde 계층 대신 직접 파서로 행과 셀을 읽습니다.
 -  **워크시트 저장:** 전체 워크시트 XML을 메모리에 먼저 조립하지 않고 행과
    셀을 아카이브에 직접 스트리밍합니다.
 -  **암호화 워크북:** `trusted` 저장과 열기는 패키지를 메모리에 여러 벌 두지
    않고 임시 파일을 통해 스트리밍합니다.

Apple Silicon Mac에서 1.1과 1.0.1의 release 빌드를 비교한 결과는 다음과
같습니다.

 -  **열기:** Rust에서 큰 워크북의 패키지와 공유 문자열을 읽는 시간은 42%,
    워크시트를 로드하는 시간은 14% 줄었습니다. Node.js에서는 벤치마크 픽스처
    전체의 중앙값 기준 열기 시간이 33% 줄었고, 암호화 파일 열기 시간은 64%
    줄었습니다.
 -  **파일로 저장:** Rust에서 생성한 50,000행 x 20열 워크북을 파일로 저장하는
    시간이 58% 줄었습니다.
 -  **메모리:** Rust에서 큰 파일을 열고 50,000행 x 20열 워크북을 생성해 5회
    저장하는 프로세스의 최대 상주 메모리가 506 MB에서 229 MB로 줄었습니다.
 -  **수식 계산:** Node.js에서 단일 수식 평가 시간이 중앙값 기준 8%(픽스처 및
    실행에 따라 6%~11%) 줄었습니다.
 -  **작은 파일:** Node.js에서 작은 파일 열기는 1.0.1보다 약 9~18마이크로초 더
    걸립니다(예: `formulas.xlsx`에서 8%~11% 증가). 약 1,000행 이상인 파일은 더
    빠르게 열립니다.

이 수치는 단일 머신의 측정값입니다. 전체 표와 주의 사항은
[1.1과 1.0.1 비교](../performance.md#v1-1-vs-1-0-1)와
[성능](../performance.md)을 참고하세요.


업그레이드 체크리스트
---------------------

1.  Rust 크레이트와 `@sheetkit/node`를 함께 업데이트하고, 네이티브 바인딩을
    다시 빌드한 뒤 TypeScript를 다시 컴파일하세요.
2.  `new Workbook()` / `Workbook::new()` 호출 중 신뢰할 수 없는 데이터를 담는
    경로를 점검하고 필요한 제한을 명시적으로 전달하세요.
3.  신뢰할 수 있는 대용량 파일은 모든 제한을 수동으로 높이는 대신
    `trust: 'trusted'` / `Trust::Trusted`(CLI에서는 `--trusted`)로 여세요.
4.  Rust의 전체 필드 구조체 리터럴(`OpenLimits`, `FormulaLimits`,
    `OpenOptions`, `SharedItems`, `PivotTableDefinition`,
    `sheetkit_zip::read::Config`)을 갱신하고 Rust 날짜 코드를 `chrono`에서
    `jiff`로 전환하세요.
5.  저장을 호출하기 전에 `StreamWriter`에서 사용한 모든 스타일 ID를 `addStyle`
    / `add_style`로 등록하세요.
6.  `SheetData`, CSV, HTML 소비 코드가 보존된 열 위치(`minCol`과 `null` 빈
    칸)를 처리하도록 수정하세요.
7.  Node.js 날짜 검사를 `'iso' in value`에서 `value.iso !== null`로 바꾸고,
    스타일 없는 스트림 날짜나 `1900`~`9999`년 밖의 캐시된 수식 날짜를
    점검하세요.
8.  열 전체·행 전체 참조, 빈 셀 규칙, 시리얼 `0` 이전의 `DATE`에 맞춰 수식
    테스트 기대값을 갱신하세요.
9.  전체 오류 메시지 문자열 비교를 `Error::ResourceLimitExceeded` 또는
    `isResourceLimitError(error)`로 바꾸세요.
10. 신뢰할 수 없는 입력을 다루는 서비스에 보수적인 `FormulaLimits`와 옵션
    가드(`formulas: 'reject'`, `allowedSchemes`,
    `requireAuthenticatedEncryption`, `followSymlinks: false`)를 적용하세요.
