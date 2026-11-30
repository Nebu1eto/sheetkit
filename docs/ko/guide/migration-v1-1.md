# 1.0에서 1.1로 마이그레이션

SheetKit 1.1은 출처를 믿을 수 없는 파일을 읽고, 쓰고, 계산할 때 적용하는 검사를 강화했습니다. 동시에 크고 정상적인 워크북이 계속 처리되도록 기본 제한을 다시 정했습니다. 그 결과 일부 기본값과 동작이 바뀌었습니다. 이 문서는 1.0.x에서 업그레이드할 때 달라지는 동작을 모두 나열하고, 변경마다 영향을 받는 코드와 대응 방법을 설명합니다.

Rust crate(`sheetkit`, `sheetkit-core`), `@sheetkit/node` 패키지, CLI를 다룹니다. 0.5.1에서 업그레이드한다면 [1.0 마이그레이션](./migration-v1.md)을 먼저 읽으세요.

## 먼저 확인할 사항

대부분의 애플리케이션은 코드를 고치지 않고 업그레이드할 수 있습니다. 다음 항목에 해당하는지 먼저 확인하세요.

- **연 파일은 untrusted, 새 워크북은 trusted입니다.** 여는 파일은 기본적으로 `untrusted`로 시작하며 유한한 제한을 유지합니다. `Workbook::new()`나 `new Workbook()`으로 만든 워크북은 `trusted`로 시작하며 대부분의 수량 제한을 해제하므로(Excel 사양 제한, 깊이 제한, 유한한 수식별 기본값은 유지), 신뢰할 수 없는 데이터로 새 워크북을 만들 때는 작업마다 명시적인 제한을 지정하세요. 신뢰할 수 있는 출처의 파일에 trusted 프로필을 적용하려면 `trust: 'trusted'`(Rust에서는 `OpenOptions::new().trust(Trust::Trusted)`)로 여세요. [신뢰 수준](#신뢰-수준)을 참고하세요.
- **수식 제한 기본값.** untrusted 기본값이 크게 올라 `calculateAll` 같은 수식 작업이 훨씬 큰 워크북을 처리합니다. 신뢰할 수 없는 파일의 수식을 계산한다면 제한을 직접 낮추세요. [신뢰할 수 없는 파일 다루기](#신뢰할-수-없는-파일-다루기)를 참고하세요.
- **수식 결과.** `A:A`, `1:1` 같은 열 전체 참조와 행 전체 참조를 계산하고, 빈 셀 처리는 기록된 확인에서 Excel과 일치하도록 바뀌었습니다. 이 때문에 일부 수식의 결과가 바뀝니다. [수식 계산](#수식-계산)을 참고하세요.
- **일반 셀의 잘못된 값.** 읽기 API는 읽는 일반 셀의 범위를 벗어난 shared string 인덱스와 유한하지 않은 숫자를 거부합니다. 1.0.1의 `getCellValue`와 행 스트림 reader는 범위를 벗어난 shared string 인덱스를 이미 거부했지만, 모든 읽기 API가 유한하지 않은 숫자는 반환할 수 있었습니다. 수식의 잘못된 캐시 결과는 읽기를 실패시키지 않고 생략될 수 있습니다.
- **텍스트 공백.** shared string, 인라인 문자열, 메모, 수식 텍스트에서 XML 정규화 범위 안에서 공백이 아닌 텍스트 앞뒤의 공백을 유지합니다. 공백만 있는 텍스트는 모든 읽기 경로에서 보존되지 않으며, 일반 워크시트 읽기는 여전히 `<v>` 앞뒤 공백을 제거합니다.
- **Node.js 행의 열 위치.** sparse `SheetData` 행은 `minCol`부터 인덱싱하며 빈 셀을 `null`로 채우고, sparse CSV는 A열부터 빈 열마다 빈 필드를 쓰며, sparse HTML은 버퍼의 첫 열부터 시작해 빈 열 여러 개를 빈 `colspan` 셀 하나로 표시할 수 있습니다. 값만 앞으로 모은 배열을 기대하던 코드는 고쳐야 합니다.
- **스트림 쓰기의 스타일 ID.** 스트림으로 쓴 셀, 행, 열의 스타일 ID를 저장할 때 검사합니다. 존재하지 않는 ID가 남아 있으면 저장이 `style not found` 오류로 실패합니다.
- **하이퍼링크와 조건부 서식의 참조.** 하이퍼링크 셀 참조는 어떤 A1 표기든 받아 표준 형태로 저장합니다. 조건부 서식 범위는 검사를 거치며, `A:A` 같은 열 전체 참조는 Excel과 같이 `A1:A1048576`으로 저장합니다.
- **Rust struct literal.** `OpenLimits`, `FormulaLimits`, `OpenOptions`와 `sheetkit-xml`의 `SharedItems`, `PivotTableDefinition`에 공개 필드가 추가되었습니다. 1.0.1에 맞춰 모든 필드를 나열한 struct literal은 컴파일되지 않습니다. [Rust API](#rust-api)를 참고하세요.
- **날짜 처리를 chrono에서 jiff로 전환.** Rust 날짜 변환 함수와 `CellValue`의 `From` 구현이 `chrono::NaiveDate`와 `chrono::NaiveDateTime` 대신 `jiff::civil::Date`와 `jiff::civil::DateTime`(-9999년~9999년 범위)을 사용합니다. `serial_to_date`와 `serial_to_datetime`은 9999-12-31 이후 시리얼에 `None`을 반환하고, `TODAY()`와 `NOW()`는 jiff로 로컬 시간대를 조회합니다. 공개 Rust 날짜 API, 시스템 시계 수식(`TODAY()`와 `NOW()`), 스레드 댓글 타임스탬프를 제외하면 `chrono`에서 `jiff`로의 전환은 기존의 날짜 변환·서식 규칙과 지원하는 날짜 텍스트 형식을 그대로 유지합니다(이 문서에 설명된 그 밖의 1.1 수식, 숫자 서식, 유효성 검사 변경은 여전히 적용됩니다). [Rust API](#rust-api)를 참고하세요.
- **날짜 셀, `DATE`, Node.js `DateValue`.** 새로 쓰는 값에서 `StreamWriter` 날짜와 쓰기 API로 설정하는 수식의 캐시된 날짜 결과는 시리얼이 1900~9999년 범위에서 반올림 시각 24:00:00 미만의 `YYYY-MM-DDTHH:MM:SS`로 변환될 때만 `t="d"`로 저장하며, 그 밖의 유한한 시리얼은 일반 숫자 셀로 저장합니다(다시 열 때 셀에 날짜 숫자 서식이 있고 `DateInterpretation::NumFmt` 모드로 읽는 경우에만 날짜로 승격되며, 그 밖에는 숫자로 읽힙니다). 연 워크북에 이미 들어 있던 변경되지 않은 `t="d"` 셀은 저장 시 숫자로 변환되지 않습니다. `DATE`는 시리얼 0 이전 결과에 `#NUM!`을 반환합니다. Node.js에서는 네이티브 `DateValue` 결과가 변환 실패 시 항상 `iso: null`을 포함하므로 `'iso' in value`를 검사하던 코드를 확인하세요. 쓰기 API는 `iso`가 선택 사항인 `DateValueInput`과 `CellValueInput`을 받습니다. [날짜 셀과 캐시된 수식 날짜](#date-cells-and-cached-formula-dates), [시리얼 0 이전의 `DATE`](#date-before-serial-0), [날짜 값과 입력 타입](#date-values-and-input-types)을 참고하세요.
- **더 엄격한 패키지 검사.** ZIP 구조, part 이름, 공유 part가 잘못된 파일 가운데 1.0에서 열리던 일부가 이제 열리지 않습니다.
- **CSV 인용.** 기본 CSV 출력은 `;`나 TAB이 들어 있는 필드도 따옴표로 감쌉니다.
- **저장된 바이트.** 워크시트의 행과 셀을 직접 쓰는 writer는 같은 워크시트 모델에 대해 serde writer와 동일한 바이트를 쓰지만, 1.1에서는 텍스트 직렬화, 차트와 드로잉의 루트, 피벗 캐시 레코드, 콘텐츠 유형 항목도 바뀌며 deflate backend에 따라 압축된 바이트가 1.0과 다를 수 있습니다. [저장된 archive의 압축 바이트](#저장된-archive의-압축-바이트)를 참고하세요.
- **차트.** 파일에서 읽은 차트가 있는 워크북에서도 행과 열을 편집할 수 있고, 새로 직렬화하는 차트 part와 drawing part의 root 요소에 prefix가 붙습니다. [차트](#차트)를 참고하세요.

## 신뢰 수준

1.1은 워크북마다 신뢰 수준(`untrusted` 또는 `trusted`)을 둡니다. `untrusted`는 이 문서에 나오는 유한한 기본 제한을 모두 적용합니다. trusted 워크북은 기본 수량 제한 대부분을 해제하지만 Excel 제한, 안전 검사, 깊이 제한, 유한한 수식별 기본값은 유지합니다. 열기 옵션에 untrusted 기본값과 같은 값을 지정하면 생략한 것으로 처리합니다. 단, ZIP entry 수와 압축 해제 크기의 명시적 재정의는 그대로 적용합니다. 해제되는 제한과 유지되는 검사의 전체 목록은 [신뢰 수준](./trust-levels.md)에 있습니다.

### 기본값

- 연 파일은 `untrusted`입니다. 1.0과 같은 기본 제한을 쓰며, 달라진 점은 이 문서에 나온 변경뿐입니다.
- `Workbook::new()` / `new Workbook()`은 `trusted`입니다. 1.0에서는 새 워크북도 유한한 기본 제한으로 저장, 계산, 순회했지만, 1.1에서는 기본 수량 제한 대부분이 해제됩니다(유한한 수식별 기본값은 유지됩니다). 외부에서 받은 데이터로 새 워크북을 만든다면 작업마다 제한을 지정하세요.
- 파일을 trusted로 열려면 Rust에서는 `OpenOptions::new().trust(Trust::Trusted)`를, Node.js에서는 `{ trust: 'trusted' }`를, CLI에서는 `--trusted`를 지정하세요.

```rust
use sheetkit::{OpenOptions, Trust, Workbook};

let wb = Workbook::open_with_options("internal.xlsx", &OpenOptions::new().trust(Trust::Trusted))?;
```

```typescript
const wb = await Workbook.open("internal.xlsx", { trust: "trusted" });
```

**영향 범위:** `new Workbook()`으로 만든 워크북에 1.0의 기본 제한이 적용된다고 가정한 코드입니다.

**대응:** 이런 코드는 저장, 계산, 출력 호출에 제한을 직접 넘기세요.

### 열고 나서 신뢰 수준 올리기

Rust의 `Workbook::set_trust(Trust::Trusted)`와 Node.js의 `wb.setTrust('trusted')`는 신뢰 수준을 올립니다. 현재 수준은 `Workbook::trust()`와 `wb.trust`로 확인합니다. 신뢰 수준은 올릴 수만 있습니다. 같은 수준을 지정하면 아무 일도 일어나지 않고, 낮추려고 하면 `invalid argument: workbook trust cannot be lowered from trusted to untrusted` 오류가 납니다.

올린 뒤에 시작하는 작업(나중에 읽는 시트와 보조 part, 저장, 계산, 출력 등)은 trusted 제한을 사용합니다. 열 때 이미 끝난 검사는 바뀌지 않으므로, untrusted로 열기에 실패한 파일은 trusted로 다시 여세요.

### 새 Node.js 열기 옵션

Node.js에서도 Rust `OpenLimits`의 모든 열기 제한을 설정할 수 있습니다. `maxParsedElementBytes`([열기](#열기) 참고) 외에 새로 추가된 옵션은 `trust`와 기존의 Rust `OpenLimits` 필드 여섯 개입니다.

| Node.js | Rust | untrusted 기본값 | untrusted 상한 |
| --- | --- | --- | --- |
| `trust` | `OpenOptions::trust` | `'untrusted'` | 해당 없음 |
| `maxEntryDeclaredBytes` | `OpenLimits::entry_declared_bytes` | 256 MiB | 1 GiB |
| `maxEntryActualBytes` | `OpenLimits::entry_actual_bytes` | 256 MiB | 1 GiB |
| `maxAggregateDeclaredBytes` | `OpenLimits::aggregate_declared_bytes` | 512 MiB | 4 GiB |
| `maxAggregateActualBytes` | `OpenLimits::aggregate_actual_bytes` | 512 MiB | 4 GiB |
| `maxCompressionRatio` | `OpenLimits::compression_ratio` | 100 | 1,000 |
| `maxRetainedPackageBytes` | `OpenLimits::retained_package_bytes` | 512 MiB | 2 GiB |

`trust: 'trusted'`에서는 이 여섯 숫자 옵션을 생략하거나 untrusted 기본값으로 지정하면 trusted 프로필의 값(제한 없음)을 사용합니다. 다른 값을 지정하려면 JavaScript의 양의 안전한 정수를 사용하세요. `maxUnzipSize`를 지정하면 두 합계 바이트 제한에 모두 우선합니다. 다른 옵션과 마찬가지로 `NaN`, 무한대, 소수, 음수, 안전한 정수 범위를 넘는 값은 `invalid argument: <name> must be a finite non-negative safe integer` 오류를, 0은 리소스 제한 오류를 냅니다.

### 작업별 제한은 워크북의 기본 제한에서 시작합니다

- Rust에서 `_with_limits`가 없는 메서드는 워크북의 신뢰 수준에 맞는 기본 제한을 사용합니다. 그 값은 `default_save_limits()`, `default_formula_limits()` 같은 `default_*_limits()` 메서드로 확인합니다. `_with_limits` 메서드는 전달한 값을 그대로 사용합니다. 필드 하나만 바꾸려면 `SaveLimits { output_bytes: n, ..wb.default_save_limits() }`처럼 쓰세요.
- `SaveLimits::default()`, `FormulaLimits::secure_default()` 같은 생성자는 1.0과 같은 untrusted 기본값을 반환합니다. trusted 워크북에 이 값을 넘기면 그 값이 명시적 제한으로 적용됩니다.
- Node.js에서 작업마다 받는 제한 옵션(저장, 암호화 저장, 스트림 writer, VBA, 수식, 순회, raw 버퍼)은 지정하지 않은 필드를 워크북의 기본 제한으로 채웁니다. 1.0은 항상 고정된 기본값으로 채웠습니다.
- Node.js `toCSV`는 `maxOutputBytes`를 지정하지 않으면 untrusted 워크북에서 64 MiB, trusted 워크북에서 제한 없음을 사용합니다. `toHTML`의 기본 출력 제한은 untrusted 512 MiB, trusted 제한 없음입니다.
- Node.js `setSheetDataBuffer`와 Rust의 새 메서드 `Workbook::set_sheet_data_buffer(sheet, buf, start_cell)`은 워크북의 순회 제한과 수식 제한으로 버퍼를 디코딩합니다. trusted 워크북은 untrusted 기본값보다 큰 버퍼도 받습니다.
- Rust에 `serialize_csv_with_limit(rows, policy, limit)`이 공개되었습니다. 출력 한도를 직접 정하며, `u64::MAX`를 넘기면 제한하지 않습니다.

**영향 범위:** trusted 워크북에서 `SaveLimits::default()` 같은 값을 넘기던 Rust 코드, 그리고 Node.js에서 일부 필드만 지정하고 나머지가 고정된 기본값이라고 가정한 코드입니다.

**대응:** Rust에서는 `..wb.default_*_limits()`로 시작하세요. Node.js에서 고정된 값이 필요하면 모든 필드를 지정하세요.

### 제한 오류 메시지

untrusted 기본값 때문에 발생했고 trusted가 해제하는 제한의 오류 메시지 끝에 다음 문구가 붙습니다.

```text
; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
```

- 이 문구는 오류가 만들어질 때 limit 값이 untrusted 기본값과 같은지로 정합니다. 명시적으로 untrusted 기본값과 같은 값을 지정한 제한에 대한 오류에도 이 안내가 붙습니다.
- Rust에서는 `ResourceLimitError::suggests_trust()`가 `true`를 반환합니다. 리소스 제한 오류의 category, dimension, limit, observed 값은 바뀌지 않습니다.
- 건너뛴 XML 이벤트 한도에 걸린 XML 오류(`deserializer buffered 4194304 events, limit exceeded`)에도 같은 문구가 붙습니다.
- CLI는 `--trusted`로 해제되는 제한에 걸리면 오류 다음 줄에 `hint: if the file comes from a trusted source, rerun with --trusted`를 출력합니다.

워크시트 하나가 XML part 저장 제한을 넘으면, 오류의 observed 값은 워크시트 전체 크기가 아니라 쓰기를 멈춘 시점까지의 크기입니다. 1.1은 워크시트를 archive에 바로 쓰므로 전체 크기를 미리 알 수 없습니다.

**영향 범위:** 오류 메시지 전체를 문자열로 비교하던 코드입니다.

**대응:** 메시지 대신 `Error::ResourceLimitExceeded`나 `isResourceLimitError`로 오류 종류를 판별하세요.

### CLI `--trusted`

모든 CLI 명령은 입력 파일을 trusted로 여는 `--trusted` 플래그를 받으며, 명령 이름 앞이나 뒤 어디에 써도 됩니다. `--trusted`로 해제되는 제한에 걸려 명령이 실패하면, CLI는 오류 다음 줄에 `hint: if the file comes from a trusted source, rerun with --trusted`를 출력합니다. [CLI](./cli.md#신뢰할-수-있는-파일-열기)를 참고하세요.

### 큰 암호화 워크북

trusted 워크북은 4 GiB를 넘는 암호화 파일을 저장하고 열 수 있습니다. 암호화와 복호화는 스트림으로 처리되며, 256 MiB를 넘는 package는 메모리 대신 임시 파일에 보관합니다. 저장할 때는 package 크기의 약 두 배, 열 때는 약 한 배의 임시 디스크 공간이 필요합니다. ZIP64 필드는 ZIP64가 필요한 entry에만 씁니다. untrusted 워크북의 암호화 저장과 열기는 1.0과 같습니다. 자세한 내용은 [신뢰 수준](./trust-levels.md#큰-암호화-파일)에 있습니다.

## 파일 열기와 읽기

### XML 불리언 속성

1.1은 1.0과 같은 표기를 받아들입니다. 참은 `true`, `1`, `True`, `TRUE`, `t`, `Yes`, `YES`, `yes`, `y`이고, 거짓은 `false`, `0`, `False`, `FALSE`, `f`, `No`, `NO`, `no`, `n`입니다. 이제 값 앞뒤의 XML 공백도 허용하며, 비어 있는 선택적 불리언 속성은 설정되지 않은 것으로 읽습니다. 그 밖의 값은 여전히 열기 오류가 됩니다.

**영향 범위:** 실제로 달라지는 파일은 없습니다. 1.0에서 열리던 파일은 그대로 열리고, 공백이 붙은 값을 쓴 파일이 추가로 열립니다.

**대응:** 필요하지 않습니다.

### 텍스트의 공백과 줄 끝

`xml:space="preserve"`가 없는 shared string을 포함해 shared string, 인라인 문자열, 메모, 수식 텍스트는 XML 정규화 범위 안에서 공백이 아닌 텍스트 앞뒤의 공백을 유지합니다. 공백만 있는 텍스트는 모든 읽기 경로에서 보존되지 않으며, 일반 워크시트 읽기는 여전히 `<v>` 앞뒤 공백을 제거합니다. 1.0.1에서도 행 스트림 reader는 인라인 문자열과 수식의 앞뒤 공백을 이미 유지했고, shared string reader도 raw 스캔을 사용할 때는 이미 유지했습니다. XML의 줄 끝 규칙에 따라 텍스트 안의 CRLF는 LF로 읽고, XML 속성 값 정규화 규칙에 따라 속성 값에 그대로 들어 있는 줄바꿈과 탭은 공백으로 읽습니다.

**영향 범위:** 앞뒤에 공백이 있는 텍스트를 담은 파일, 그리고 SheetKit이 공백을 잘라 준다고 가정한 코드입니다.

**대응:** 공백 제거가 필요하면 읽은 값에 직접 적용하세요. CRLF를 기대하던 테스트는 LF로 고치세요.

### 잘못된 셀 값은 읽기 오류가 됩니다

읽기 API는 읽는 일반 셀의 범위를 벗어난 shared string 인덱스와 유한하지 않은 숫자를 거부합니다(`getRows`/`get_rows`, `getCols`/`get_cols`, `toJSON`, `toCSV`, `toHTML`, `getRowsBuffer`를 비롯한 raw 버퍼, `getCellValue`/`get_cell_value`, 행 스트림 reader). 1.0.1의 `getCellValue`와 행 스트림 reader는 범위를 벗어난 shared string 인덱스를 이미 거부했지만(일괄 읽기 API는 빈 문자열을 반환했습니다), 모든 읽기 API가 유한하지 않은 숫자는 반환할 수 있었습니다. 수식의 잘못된 캐시 결과는 읽기를 실패시키지 않고 생략될 수 있습니다. 이제 어떤 API로 읽어도 결과가 같습니다.

**영향 범위:** 손상되었거나 잘못 만들어진 파일을 일괄 읽기 API로 처리하던 코드입니다.

**대응:** 읽기 오류를 잡아서 처리하고, 원본 파일을 고치세요.

### 셀 값 해석 수정

다음 셀은 1.0과 다른 값으로 읽힙니다.

- 서식 있는 텍스트로 된 인라인 문자열을 모든 읽기 API에서 텍스트로 읽습니다. 1.0.1의 `getCellValue`/`get_cell_value`, `get_rows`, `get_cols`는 빈 문자열을 반환했습니다(raw 버퍼와 행 스트림 reader는 이미 run을 이어 붙였습니다).
- 값이 `true`인 불리언 셀을 모든 읽기 API에서 `true`로 읽습니다. 1.0.1의 `getCellValue`/`get_cell_value`, `get_rows`, `get_cols`, 행 스트림 reader는 `false`로 읽었습니다(raw 버퍼는 이미 `true`로 읽었습니다).
- 오류 타입 셀의 값이 Excel 오류 코드가 아니면 모든 읽기 API에서 문자열로 읽습니다(1.0.1의 `getCellValue`/`get_cell_value`, 행 스트림 reader, raw 버퍼는 오류로 반환했습니다).
- 일반 숫자, 날짜 또는 shared string 셀의 빈 `<v></v>`는 빈 셀로 읽습니다. 1.0.1의 `getCellValue` / `get_cell_value`와 행 스트림 reader는 빈 숫자 값에서 오류를 냈습니다. 빈 불리언 값은 여전히 `false`로 읽으며, 빈 텍스트 값은 빈 문자열로 읽을 수 있습니다.
- 행 스트림 reader는 다른 읽기 API가 거부하는 잘못된 구조를 똑같이 거부합니다. 오류가 나면 스트림은 그 자리에서 끝납니다.

**영향 범위:** 이런 셀이 있는 파일과, 1.0의 결과를 기대값으로 쓰던 테스트입니다.

**대응:** 테스트 기대값을 갱신하세요. 자세한 규칙은 [저장된 값을 읽는 규칙](../api-reference/cell.md#저장된-값을-읽는-규칙)에 있습니다.

### `_xHHHH_` escape 해석

셀 문자열과 일반 메모(comment) 텍스트의 `_xHHHH_` escape를 Excel이 화면에 보여 주는 것과 같게 해석합니다. 예를 들어 `lit_x0041_`은 `litA`로 읽힙니다. 스레드 댓글의 텍스트 필드는 `ST_Xstring` 디코딩을 사용하지 않습니다.

**영향 범위:** SheetKit 1.0이 escape 없이 저장한 텍스트 가운데 `_x0041_`처럼 `_x…_` 형태를 그대로 담은 값은 다르게 읽힙니다.

**대응:** 이런 값이 있는 파일은 읽은 결과를 확인하세요. 원래 텍스트가 중요하다면 1.1로 다시 저장하세요. 1.1은 이런 텍스트를 `_x005F_x0041_`처럼 저장하므로([저장되는 텍스트](#저장되는-텍스트)), 다시 읽어도 값이 바뀌지 않습니다.

### XML 구조 제한

다음 파일은 열리지 않습니다. 이 한도는 고정값이며 옵션으로 바꿀 수 없습니다. 일반적인 워크북은 이 한도에 한참 못 미칩니다.

- 한 요소에 적용되는 namespace 선언이 128개를 넘는 파일
- 요소 중첩이 65,535단계보다 깊은 파일
- table part의 중첩이 128단계보다 깊은 파일

### ZIP 구조 검사

열기 전에 ZIP 구조를 더 엄격하게 검사합니다.

- EOCD(end of central directory) 레코드는 그 레코드의 시작 위치부터 파일 끝까지가 65,557바이트(ZIP 주석의 최대 길이를 포함한 크기) 이하인 범위에서만 찾습니다. 파일 끝에 큰 데이터가 덧붙은 파일은 `Could not find EOCD` 오류로 열리지 않습니다.
- 서로 겹치거나 같은 데이터를 공유하는 entry가 있으면 열리지 않습니다.
- central directory가 허용된 entry당 1 KiB(untrusted 기본값 4,096개에서는 4 MiB)보다 크면 열리지 않습니다. trusted 열기에서는 기본 entry 수 제한과 central directory 크기 제한을 해제하지만, ZIP entry 수 제한이 유한하면(Node.js의 `maxZipEntries`, Rust의 `max_zip_entries` 또는 기본값이 아닌 `limits.archive_entries`) central directory 크기 제한도 적용됩니다.
- ZIP64 extra field가 둘 이상인 entry는 거부합니다.
- 선언된 크기보다 크게 압축이 풀리는 entry는 ZIP 오류로 실패합니다. 1.0.1에서는 바이트 또는 압축 비율 예산을 먼저 초과하면 리소스 제한 오류로 보고했습니다.
- 여러 archive를 이어 붙인 파일을 앞쪽 archive로 대신 열지 않습니다.

**영향 범위:** 손상되었거나 다른 데이터가 덧붙은 파일, 그리고 ZIP 압축 해제 실패를 리소스 제한 오류로 구분하던 코드입니다.

**대응:** central directory 한도는 `maxZipEntries`/`max_zip_entries`(Rust에서는 `limits.archive_entries` 포함)를 올리면 함께 커집니다. 이 옵션은 entry 수와 central directory 크기에만 영향을 주며, 나머지 검사는 끌 수 없습니다. 크기를 넘는 entry를 리소스 제한 오류로 판별하던 코드는 ZIP 오류로 판별하도록 고치세요. 자세한 내용은 [알려진 제한 사항](./known-limitations.md#zip-구조는-part를-읽기-전에-검사됩니다)에 있습니다.

### Part 이름

- ZIP entry 이름에 `:`, `\`, 제어 문자가 있거나, 이름이 `/`로 시작하거나, `.` 또는 `..` 경로 구간이 있으면 열리지 않습니다.
- workbook, styles, shared strings, theme에 대한 relationship이 원래 part가 아닌 다른 기존 part를 가리키면 열리지 않습니다.
- 다음 고정 part가 대소문자만 다른 이름으로 저장되어 있어도 이제 찾아서 읽습니다: `xl/sharedStrings.xml`, `xl/styles.xml`, `xl/theme/theme1.xml`, `xl/workbook.xml`, `docProps/core.xml`, `[Content_Types].xml`, `_rels/.rels`, `xl/_rels/workbook.xml.rels`, `docProps/app.xml`, `docProps/custom.xml`. 예를 들어 `xl/SharedStrings.xml`이나 `xl/Styles.xml`도 읽습니다. 1.0은 대소문자가 다른 shared strings part를 조용히 무시했기 때문에 그 문자열이 사라졌습니다. 저장할 때는 표준 이름으로 쓰고 참조도 함께 고칩니다.
- 이름이 대소문자만 다른 entry가 둘 있는 파일은 여전히 열리지 않습니다.

**영향 범위:** 다른 도구가 비표준 경로나 대소문자로 part를 쓴 파일입니다.

**대응:** 대소문자가 다른 고정 part는 별도 작업 없이 읽힙니다. 잘못된 이름이나 relationship이 있는 파일은 만든 도구에서 다시 저장해야 합니다.

### 여러 시트가 공유하는 메모 part

메모, VML drawing, threaded comment part를 여러 시트가 함께 참조하거나 한 part를 여러 relationship 타입으로 참조하면, 열기가 `shared by multiple owners` 오류로 실패합니다.

**영향 범위:** Excel은 시트마다 별도의 part를 쓰므로 다른 도구로 만든 일부 파일만 해당합니다.

**대응:** 시트마다 별도의 part를 쓰도록 파일을 다시 만드세요.

### 보조 part의 인코딩

메모, threaded comment, person list, table part를 엄격한 UTF-8 XML로 디코딩합니다. 디코딩할 수 없는 part가 있으면 관련된 getter와 편집 메서드가 오류를 던집니다. 문서 속성, person list, 피벗, 그림, 차트 getter는 오류 대신 빈 결과를 반환합니다. 읽을 수 없는 part는 저장할 때 원래 바이트 그대로 다시 씁니다. 1.0.1에서는 lazy hydration을 거친 뒤 파싱할 수 없는 part가 저장 결과에서 빠졌습니다.

**영향 범위:** UTF-16 등 다른 인코딩이나 형식이 잘못된 보조 part가 있는 파일입니다.

**대응:** 해당 part를 UTF-8로 변환한 뒤 여세요. 영향을 받는 메서드 목록은 [알려진 제한 사항](./known-limitations.md#보조-part는-utf-8이고-well-formed여야-합니다)에 있습니다.

### 암호화 파일과 VBA 프로젝트

- compound file의 한 storage 안에 이름이 같은 항목(대소문자 구분 없이 비교)이 있으면 실패합니다.
- 같은 FAT sector가 반복되면 실패합니다.
- storage 3단계보다 깊은 곳에 있는 VBA `dir` stream은 찾지 않습니다.
- Agile 암호화의 해시 알고리즘 이름은 Office가 정의한 이름과 정확히 같아야 합니다.

**영향 범위:** 손상되었거나 비표준 도구로 만든 암호화 파일과 매크로 파일입니다.

**대응:** Office에서 다시 저장한 파일을 사용하세요.

### 테마 색상

6자리 16진수가 아닌 테마 색상은 `getThemeColor`/`get_theme_color`에서 `null`/`None`으로 읽습니다. 1.0은 원래 텍스트를 그대로 반환했습니다.

### 양식 컨트롤

XML 주석이나 CDATA 구간 안에 있는 양식 컨트롤은 더 이상 반환하지 않습니다.

### XML 1.1 워크시트와 `sheetData` 앞의 `conditionalFormatting`

1.1은 Excel과 SheetKit이 쓰는 형태의 워크시트(XML 1.0, 스키마 순서)를 전용 reader로 읽습니다. XML 1.1로 선언된 워크시트와 `conditionalFormatting`이 `sheetData`보다 앞에 있는 워크시트는 quick-xml의 serde 역직렬화기를 쓰는 일반 경로로 읽습니다. 읽은 값과 파싱 오류는 같지만 일반 경로가 더 느립니다. 오류가 여러 개 있는 문서는 일반 경로에서 그중 다른 오류를 먼저 보고할 수 있으며, 파싱 요소 제한 오류에서 보고되는 `observed` 값도 다를 수 있습니다. 일반 reader가 `sheetData`를 임시 파일에 옮길 때는 쓰기 가능한 시스템 임시 디렉터리가 필요합니다. 1.0.1에서도 행 수를 제한한 읽기에는 임시 파일을 사용했지만, 일반적인 전체 읽기에는 이 `sheetData` 임시 파일을 사용하지 않았습니다. Unix에서는 필요할 때 `TMPDIR`를 쓰기 가능한 디렉터리로 지정하세요.

자세한 내용은 [아키텍처](../architecture.md#워크시트-읽기)에 있습니다.

**영향 범위:** 다른 도구가 이런 형태로 쓴 파일, 그리고 손상된 파일의 오류 메시지를 비교하던 테스트입니다.

**대응:** 필요하지 않습니다. 오류는 메시지 전체 대신 오류 종류로 구분하세요.

## 쓰기와 저장

### 하이퍼링크 셀 참조

`setCellHyperlink`/`set_cell_hyperlink`는 대소문자와 `$` 표시에 관계없이 셀이나 범위 참조를 받습니다(`b2`, `$B$2`, `$b2:c$3`). 저장할 때는 표준 형태인 `B2`, `B2:C3`으로 바꿉니다. `getCellHyperlink`와 `deleteCellHyperlink`도 어떤 표기든 받습니다. 1.0은 참조를 받은 그대로 저장하고 문자열이 정확히 같을 때만 같은 셀로 보았기 때문에, `B2`에 링크를 설정한 뒤 `b2`로 설정하면 링크가 두 개 생겼습니다. 1.1에서는 기존 링크가 교체됩니다.

```typescript
wb.setCellHyperlink('Sheet1', 'B2', { linkType: 'external', target: 'https://example.com/a' });
wb.setCellHyperlink('Sheet1', '$b$2', { linkType: 'external', target: 'https://example.com/b' });
wb.getCellHyperlink('Sheet1', 'B2'); // target은 'https://example.com/b'이고, 링크는 하나만 남습니다
```

1.0에서는 받아들였지만 이제 거부되는 입력은 다음과 같습니다.

- 비어 있는 대상
- 외부 대상이나 이메일 대상에 들어 있는 제어 문자(TAB 포함)
- `mailto:`로 시작하지 않는 이메일 대상
- 2,084 UTF-16 code unit보다 긴 대상이나 표시 텍스트, 255보다 긴 툴팁
- 첫 셀이 마지막 셀보다 아래나 오른쪽에 있는 범위
- `Sheet1!A1`처럼 셀이나 범위 참조가 아닌 값

**영향 범위:** 하이퍼링크 셀 참조를 직접 정규화하던 코드, 그리고 검증하지 않은 대상이나 텍스트를 넘기던 코드입니다.

**대응:** 정규화 코드는 지워도 됩니다. 입력이 거부될 수 있는 곳에서는 오류를 처리하세요.

### 조건부 서식 범위

`setConditionalFormat`/`set_conditional_format`은 범위(`sqref`)를 검사합니다. 1.0은 어떤 문자열이든 받아들였습니다. 열 전체 참조와 행 전체 참조도 받으며, Excel과 같은 형태로 바꿔 저장합니다. 셀과 셀 범위는 입력한 그대로 저장합니다.

| 입력 | 저장되는 형태 |
| --- | --- |
| `A:A` | `A1:A1048576` |
| `A:C`, `$A:$C` | `A1:C1048576` |
| `1:1` | `A1:XFD1` |
| `2:5` | `A2:XFD5` |
| `B5`, `A1:B10`, `A1:B10 D1` | 입력과 같음 |

`getConditionalFormats`는 저장된 형태를 반환합니다. `deleteConditionalFormat`은 두 형태 중 어느 쪽으로 지정해도 같은 규칙을 지웁니다.

다음과 같은 잘못된 참조는 invalid reference 오류로 실패합니다: `Sheet1!A1`, `A`, `1`, `A:1`, `0:0`, `1048577:1048577`, `XFE:XFE`, `A1;B2`, `=A1`, 빈 문자열.

**영향 범위:** 시트 이름이 붙은 범위처럼 잘못된 문자열을 넘기던 코드, 그리고 `getConditionalFormats` 결과를 입력 문자열과 비교하던 코드입니다.

**대응:** 범위를 위 규칙에 맞게 고치고, 결과를 비교할 때는 저장된 형태를 기준으로 하세요.

### 쓰기에서 거부되는 값

다음 값은 쓰기 단계에서 오류가 됩니다.

- 워크북 셀에 쓰는 유한하지 않은 숫자(`NaN`, `Infinity`, `StreamWriter`는 1.0.1에서도 이를 거부했습니다)
- Excel 오류 코드가 아닌 오류 값(예: `#FOO`)
- 모든 run의 UTF-8 길이를 합쳐 32,767바이트를 넘는 서식 있는 텍스트
- 0 이하의 글꼴 크기
- 음수 페이지 여백
- 1,584pt보다 굵은 도형 선
- Rust의 `set_sheet_data`는 바깥 배열에 행이 하나라도 있으면 `start_row = 0`을 거부합니다. 1.0.1에서는 행을 두 개 이상 전달하고 모든 행이 비어 있으면 시작 행이 0이어도 검사를 통과할 수 있었습니다. 바깥 배열이 비어 있으면 여전히 시작 위치를 검사하지 않습니다.
- Rust의 `sheetkit_core::sheet::set_default_col_width`는 `set_col_width`와 같이 `NaN`과 음수 너비(`-INFINITY` 포함)를 `Error::ColumnWidthExceeded`로 거부합니다(`0.0..=255.0` 허용; 1.0.1에서도 `+INFINITY`를 포함해 `255.0`을 넘는 너비는 이미 거부했지만 `NaN`, 음수, `-INFINITY`는 그대로 저장해 `defaultColWidth="NaN"` 등이 기록될 수 있었습니다). Node.js에는 해당 함수가 없습니다.

**영향 범위:** 이런 값을 검증 없이 넘기던 코드입니다.

**대응:** 쓰기 전에 값을 검사하거나 오류를 처리하세요.

### 정의된 이름

`setDefinedName`/`set_defined_name`은 비어 있거나 공백뿐인 값, 표 이름과 같은 이름, 그리고 `RC`, `R1C`, `RC2`처럼 행이나 열 일부가 생략된 R1C1 참조를 거부합니다(1.0.1에서도 완전한 `R1C1` 참조와 `R`/`C`는 이미 거부했습니다). 자세한 규칙은 [정의된 이름](../api-reference/advanced.md#정의된-이름)을 참고하세요.

### 스트림 쓰기의 스타일 ID

1.0은 스트림으로 쓴 셀, 행, 열의 스타일 ID를 검사하지 않고 그대로 저장했습니다. 그래서 스타일시트에 없는 스타일을 가리키는 파일이 만들어질 수 있었습니다. 1.1은 이 ID를 저장할 때 검사합니다.

`applyStreamWriter`/`apply_stream_writer`는 아직 등록되지 않은 스타일 ID를 쓴 writer도 받아들입니다. 저장할 때 스트림으로 쓴 셀, 행, 열 가운데 하나라도 존재하지 않는 스타일 ID를 쓰고 있으면, 모든 저장 메서드(`save`, `writeBuffer`와 각각의 동기 버전, 비밀번호 저장 포함)가 아무것도 쓰기 전에 `style not found` 오류로 실패합니다. 대상 경로에 이미 있던 파일은 바뀌지 않습니다. 오류 메시지에는 빠진 ID 가운데 가장 큰 값이 들어갑니다.

```typescript
const writer = wb.newStreamWriter('Report');
writer.writeRowWithStyle(1, ['Total'], 1); // 스타일 1은 아직 없습니다
wb.applyStreamWriter(writer);              // 성공합니다

wb.addStyle({ font: { bold: true } });     // 스타일 1을 등록합니다
await wb.save('report.xlsx');              // 등록하지 않았다면 'style not found: 1'로 실패합니다
```

불러온 파일 안에 있는 스타일 인덱스는 1.0과 같이 그대로 다시 씁니다.

**영향 범위:** 스트림 쓰기에서 등록하지 않은 스타일 ID를 쓰던 코드입니다. 1.0에서는 저장이 성공했지만 1.1에서는 실패합니다.

**대응:** 스트림에 쓰는 스타일 ID를 모두 `addStyle`로 등록한 뒤 저장하세요.

### 날짜 셀과 캐시된 수식 날짜 {#date-cells-and-cached-formula-dates}

새 `t="d"` 셀을 만드는 쓰기 경로는 두 곳뿐입니다. `StreamWriter`(`CellValue::Date`와 수식의 캐시된 날짜 결과)와 수식의 캐시된 날짜 결과를 저장하는 워크북 쓰기 API입니다. `set_cell_value` / `setCellValue`로 일반 날짜를 쓰는 경우에는 1.0.1과 마찬가지로 날짜 서식이 붙은 숫자 셀로 저장합니다.

1.1에서는 이렇게 새로 쓰는 값에 대해 내부 변환기가 시리얼을 `YYYY-MM-DDTHH:MM:SS`(1.0.1과 같이 가장 가까운 초로 반올림)로 변환할 수 있을 때만 `t="d"`로 저장합니다. 즉 `floor(serial)`이 `1..=2958465`(`1900..=9999`년)이고 반올림된 시각이 `24:00:00` 미만인 유한 시리얼만 해당합니다. 그 밖의 유한한 날짜 시리얼은 `t` 속성 없이 숫자 셀로 기록되며, 기존 스타일(`s`)과 수식(`<f>`)은 유지됩니다. 연 워크북에 이미 들어 있던 변경되지 않은 `t="d"` 셀은 저장 시 `t="d"` 타입을 유지하며 숫자로 변환되지 않습니다. 이때 `<v>` 텍스트는 워크시트 XML을 그대로 복사하면 원본 그대로 유지되고, 워크시트를 다시 쓰면 파싱된 값(예: 앞뒤 XML 공백이 제거된 값)으로 기록됩니다. 유한하지 않은 날짜 시리얼은 쓰기 전에 `Error::StreamNonFiniteValue`(또는 `fromJSON`에서 `TypeError`)로 거부됩니다. 단, `fromJSON`에서 수식의 캐시된 결과 값은 기본값인 `formulas: 'allow'`에서만 검사하며, `formulas: 'text'`에서는 결과 값을 검사하지 않고 수식 원문을 텍스트로 저장하고 `formulas: 'reject'`에서는 수식 객체 자체를 거부합니다.

날짜 숫자 서식이 없거나 `CellType` 모드(`DateInterpretation::CellType` / `dateInterpretation: 'cellType'`)로 열면 숫자로 저장된 일반 날짜 셀은 숫자(Rust `CellValue::Number`, Node.js `number`)로 읽힙니다. 수식의 캐시 결과를 제공하는 API는 숫자 결과(Node.js `{ valueType: 'number', numberValue }`)를 반환합니다. 캐시 결과 대신 `SheetData`는 수식 표현식을 셀 값으로 반환하고, `getRowsRaw`는 이를 `cellStringValues`에 담습니다. 날짜 숫자 서식이 있고 기본값인 `NumFmt` 모드(`DateInterpretation::NumFmt`)로 열면 일반 셀 값이나 API가 제공하는 캐시 결과는 날짜로 읽힙니다.

| 입력 (스타일 없는 셀) | 1.0.1 저장 바이트 및 다시 읽기 | 1.1.0 저장 바이트 및 다시 읽기 |
| --- | --- | --- |
| `StreamWriter` `Date(2958465.5)` | `<c r="A1" t="d"><v>9999-12-31T12:00:00</v></c>` -> `Date(2958465.5)` | 변경 없음 |
| `StreamWriter` `Date(2958466)` | `t="d"`와 `<v>+10000-01-01T00:00:00</v>` -> `Date` | `<c r="A1"><v>2958466</v></c>` -> `Number(2958466)` |
| `StreamWriter` `Date(0.5)`, `Date(-1)`, `Date(95051806)` | `t="d"`와 숫자 `<v>` -> `Date` | `t` 없음, 같은 `<v>` -> `Number` |
| `StreamWriter` `Date(45458.9999999)` (`24:00`으로 반올림) | `t="d"`와 `<v>45458.9999999</v>` -> `Date` | `<c r="A1"><v>45458.9999999</v></c>` -> `Number(45458.9999999)` |
| 수식 `1`과 캐시된 `Date(2958466)` | `<c r="A1" t="d"><f>1</f><v>+10000-01-01T00:00:00</v></c>` -> `Formula { result: Date }` | `<c r="A1"><f>1</f><v>2958466</v></c>` -> `Formula { result: Number(2958466) }` |

**영향 범위:** 날짜 스타일 없이 쓰는 스트림 날짜나 수식의 캐시된 날짜 결과 중 유한한 시리얼의 `floor(serial)`이 `1..=2958465` 범위를 벗어나거나 시각이 `24:00:00`으로 반올림되는 코드입니다. 날짜 서식 승격이 적용되지 않으면 이제 숫자로 읽힙니다.

**대응:** `DateInterpretation::NumFmt`로 날짜 승격이 필요하면 셀에 날짜 스타일을 적용하거나, 숫자로 읽히는 경우를 처리하세요. 일반 날짜 값에 날짜 스타일을 자동으로 적용하는 API는 `set_cell_value` / `setCellValue`뿐입니다(수식의 캐시된 날짜 결과에는 자동 적용하지 않습니다). `set_cell_values` / `setCellValues`, `set_row_values` / `setRowValues`, `set_sheet_data` / `setSheetData`, `set_sheet_data_buffer` / `setSheetDataBuffer`, `fromJSON`, 그리고 `StreamWriter`(`write_row`, `write_rows`, `write_row_with_style` / `writeRow`, `writeRows`, `writeRowWithStyle`)는 날짜 스타일을 자동으로 적용하지 않습니다.

### 저장되는 텍스트

- XML에 담을 수 없는 문자는 셀 문자열과 일반 메모(comment) 텍스트에서 `_x0001_` 형식의 escape로 저장하고, 스레드 댓글 텍스트를 포함한 그 밖의 생성되는 XML 필드에서는 제거합니다.
- 이 `ST_Xstring` 필드의 `_x0041_`처럼 escape 형태를 띤 텍스트는 `_x005F_x0041_`로 저장하므로 다시 읽어도 바뀌지 않습니다.
- 생성되는 XML의 일반 문자 데이터에 있는 carriage return은 `&#13;`로, 속성 값의 tab, line feed, carriage return은 숫자 문자 참조로 저장합니다(XML 주석, CDATA 구간, 처리 명령은 XML에 담을 수 없는 문자 제거 외에는 그대로 통과합니다).
- carriage return만으로 된 shared string(예: `"\r"`)은 `xml:space="preserve"`를 유지하므로 저장하고 다시 열어도 그대로입니다. 1.0에서는 빈 문자열로 읽혔습니다.
- 스트림 쓰기는 제어 문자를 버리지 않고 escape해서 저장합니다.

지원되는 셀 문자열과 일반 메모에서 escape한 텍스트는 다시 읽을 때 복원됩니다. 그 밖의 필드에서 제거한 문자는 복원되지 않습니다. 규칙은 [텍스트와 오류 값 규칙](../api-reference/cell.md#텍스트와-오류-값-규칙)에 있습니다.

### Symbolic link를 통한 저장

저장 경로가 symbolic link이면 link가 가리키는 대상도 같은 워크북 형식의 확장자를 가져야 합니다. 디렉터리처럼 일반 파일이 아닌 대상에는 저장하지 않습니다. 더 엄격하게 하려면 `followSymlinks: false`(Rust: `SaveSymlinkPolicy::Refuse`)를 지정하세요. 자세한 내용은 [Symbolic link와 대상 디렉터리](../api-reference/workbook.md#symbolic-link와-대상-디렉터리)에 있습니다.

**영향 범위:** 확장자가 다른 파일을 가리키는 link로 저장하던 코드입니다.

**대응:** link 대상의 확장자를 맞추거나 실제 경로로 저장하세요.

### 그 밖의 저장 변경

- lazy 방식으로 연 워크북에서 수정되지 않은 워크시트를 raw 복사하기 전에 원본 파일의 fingerprint 변경을 감지하면 해당 워크시트를 다시 검증하며, 재검증에 실패하거나 복사 뒤 fingerprint 검사에서 변경이 감지되면 저장이 실패합니다.
- 중복된 content type 항목은 하나로 합칩니다.
- 이미지의 MIME 타입이 확장자의 기본 타입과 다르면 override 항목을 추가합니다.
- `deleteChart`는 다른 drawing이 아직 쓰고 있는 차트 part를 남겨 둡니다.
- 이름이 잘못된 메모 part와 VML part는 저장할 때 이름을 바꿉니다.
- 4 GiB를 넘는 entry가 있는 경우처럼 ZIP64가 필요한 trusted 저장은 central record에 ZIP64가 필요한 entry(offset만 ZIP64가 필요한 entry 포함)에 최소 압축 해제 버전 4.5 이상을 기록하며, 기록된 Excel 확인에서는 생성한 파일이 열렸습니다. [저장된 archive의 압축 바이트](#저장된-archive의-압축-바이트)를 참고하세요.

### Pivot table

2026-11-18에 Microsoft Excel 16.115 for Mac으로 기록한 확인에서는 SheetKit이 쓴 pivot table이 복구 없이 열렸습니다. pivot 정의에 `dataCaption="Values"`를 기록하고, shared item은 Excel처럼 값의 타입을 선언하며, pivot cache record의 모든 값은 숫자를 그대로 쓰지 않고 해당 field의 shared item을 가리키는 `<x>` index로 씁니다. pivot cache record를 직접 읽는 도구는 `<x>` index를 해석해야 합니다.

### 스타일 테이블 크기 제한

untrusted 워크북에서 `addStyle`/`add_style`과 `setConditionalFormat`/`set_conditional_format`은 검사하는 스타일 테이블 중 하나라도 항목이 130,860개를 넘으면 `cell styles exceeded` 오류로 실패하고 워크북을 바꾸지 않습니다. 이 값은 SheetKit이 허용하는 셀 서식 최대 개수(65,430)의 두 배입니다. 검사하는 테이블은 [스타일](../api-reference/style.md)에 있습니다.

### ZIP 항목의 수정 시각

새로 쓰는 ZIP 항목에는 고정 수정 시각 1980-01-01 00:00이 기록됩니다. 기본 빌드는 이미 이렇게 동작했습니다. zip crate의 `time` feature를 켠 빌드도 새로 쓰는 항목의 수정 시각이 더 이상 시스템 시계에 따라 달라지지 않습니다. lazy 방식으로 연 워크북에서 수정하지 않고 raw 복사하는 워크시트는 압축된 본문과 유효한 원본 수정 시각을 유지하며, ZIP 헤더는 다시 작성됩니다.

### 저장된 archive의 압축 바이트

1.1은 워크시트의 행과 셀을 archive에 바로 쓰고, 나머지 요소는 이전과 같이 quick-xml의 serializer로 씁니다. 워크시트의 행과 셀을 직접 쓰는 writer는 같은 워크시트 모델에 대해 serde writer와 동일한 바이트를 씁니다. 저장한 모든 part가 1.0.1과 같다는 뜻은 아닙니다. 1.1에서는 텍스트 직렬화, 차트와 드로잉의 루트, 피벗 캐시 레코드, 콘텐츠 유형 항목도 바뀝니다.

다만 압축된 바이트는 1.0과 다를 수 있습니다. SheetKit은 `flate2` crate로 압축하며, 그 deflate backend는 애플리케이션의 의존성 그래프 어딘가에서 켜진 feature에 따라 기본 Rust backend나 `zlib-rs`로 정해집니다. `zlib-rs`의 출력은 입력을 나눠 쓰는 방식에 따라 달라지는데, 1.1의 writer는 1.0과 다르게 나눠 씁니다. 어느 쪽이든 결과는 같은 워크시트 모델에 대해 같은 워크시트 XML로 풀리는 올바른 deflate 데이터입니다.

trusted 워크북을 저장할 때는 4 GiB ZIP32 범위를 넘는 entry와 archive에만 ZIP64 필드를 씁니다. 그 밖의 파일은 이전과 같이 ZIP32 형식으로 씁니다.

**영향 범위:** 저장한 `.xlsx` 파일 전체를 바이트 단위로 비교하거나 해시하던 테스트입니다.

**대응:** archive 대신 압축을 푼 part를 비교하세요.

## 차트

### 차트가 있는 워크북의 행과 열 편집

1.0에서는 파일에서 읽은 차트가 하나라도 있는 워크북에서 행과 열을 편집할 수 없었습니다. SheetKit이 직접 저장한 차트를 다시 읽은 경우도 마찬가지였습니다. `insertRows`, `removeRow`, `duplicateRow`, `insertCols`, `removeCol`(Rust에서는 `insert_rows`, `remove_row`, `duplicate_row`, `insert_cols`, `remove_col`)이 어느 시트에서든 `` XML deserialization error: ... missing field `c:chart` `` 오류로 실패했습니다.

1.1에서는 이 편집이 성공합니다. 파일에서 읽은 차트의 series 참조도 `addChart`로 추가한 차트와 같은 방식으로 이동합니다. 대상은 [차트](../api-reference/chart.md)에 나열된 차트 유형의 series 이름, category, 값, X 값, Y 값, bubble 크기입니다. 이 수식의 텍스트만 고쳐 쓰고, 차트 part의 나머지 바이트는 읽은 그대로 저장합니다. 편집한 시트를 참조하지 않는 차트는 바뀌지 않습니다. 차트 part를 읽을 수 없으면 워크북을 바꾸기 전에 편집이 실패합니다.

차트 제목, 다단계 category 참조, data label 범위, 오차 막대, Excel 2013 확장 참조는 여전히 갱신되지 않으며, series의 category 열 전체를 삭제하면 그 참조에 `#REF!`가 기록됩니다. [알려진 제한 사항](./known-limitations.md#구조-편집)을 참고하세요.

### 저장한 파일의 차트와 drawing root

1.0은 차트 part를 prefix 없는 `chartSpace` root로, drawing part를 prefix 없는 `wsDr` root로 썼으며, 둘 다 어떤 namespace에도 속하지 않았습니다. 2026-11-18에 Microsoft Excel 16.115 for Mac으로 기록한 확인에서 Excel은 이런 파일을 열지 않았습니다. 1.1에서 새로 직렬화하는 차트와 드로잉 part는 각자의 namespace에 속한 `c:chartSpace`와 `xdr:wsDr`를 사용합니다. 보관한 원본 XML로 저장하는 part는 series 참조를 편집한 뒤의 구버전 prefix 없는 차트 root를 포함해 기존 root 요소를 유지할 수 있습니다. 해당 기록된 확인에서는 Excel 16.115 for Mac이 1.1로 새로 저장한 세로 막대, 꺾은선, 원형, 분산형, 콤보 차트를 복구 없이 열었고, SheetKit이 쓴 series 수식을 그대로 보여 주었습니다. SheetKit으로 파일을 다시 열어 행과 열을 삽입한 뒤에도 결과는 같았습니다.

SheetKit은 두 root 형태를 모두 읽으므로 1.0으로 저장한 파일도 계속 열립니다. 저장 파일을 읽는 도구는 두 형태를 모두 처리하세요. `<chartSpace`나 `<wsDr` 텍스트를 찾아 이 part를 식별하던 도구는 prefix가 붙은 root도 찾도록 고치세요. 1.0의 root는 namespace에 속하지 않으므로, XML parser로 읽을 때는 namespace가 아니라 root의 local name을 비교해야 두 형태를 모두 찾습니다.

## 수식 계산

### 열 전체와 행 전체 참조

`A:A`, `$A:$C`, `Sheet1!A:B`, `'My Sheet'!$B:$B` 같은 열 전체 참조와 `1:1`, `$2:3`, `Sheet1!1:3` 같은 행 전체 참조를 계산합니다. 1.0에서는 `evaluate_formula`가 수식 parse 오류를 반환하고 `calculate_all`이 결과로 `#VALUE!`를 저장했습니다. `XFE:XFE`, `0:0`, `A:B1`, `1:2A` 같은 참조는 계속 parse 오류입니다.

```typescript
wb.setCellFormula("Sheet1", "D1", "SUM(A:A)");
wb.calculateAll(); // 1.0: #VALUE!, 1.1: A열의 합계
```

범위를 읽을 때 평가기는 신뢰 수준과 관계없이 범위 안에서 값이 있는 셀만 방문합니다. 다만 수식 제한은 빈 셀을 포함한 범위 넓이로 사용량을 셉니다.

- **untrusted:** 64비트 빌드에서 셀 한 칸을 32바이트로 세므로 열 전체 참조 하나는 `per_formula_read_bytes`에서 32 MiB를, `operation_range_cells`에서 1,048,576칸을 사용합니다. 기본값에서는 수식 하나에 열 전체 참조 약 8개, 계산 한 번 전체에 약 256개까지 들어가며, 넘으면 오류에 [안내 문구](#제한-오류-메시지)가 붙습니다. `A1:XFD1048576`처럼 시트 전체를 가리키는 범위는 셀을 읽기 전에 거부됩니다.
- **trusted:** 이런 제한이 없으므로 열 전체나 시트 전체 참조도 제한 오류 없이 계산합니다.

Rust에서 `sheetkit_core::formula::CellDataProvider`를 직접 구현했다면 새 메서드 `occupied_cells`를 구현하세요. 구현하지 않으면 기본 구현이 `OccupiedCells::Unsupported`를 반환하고, 평가기는 범위의 모든 칸을 `get_cell`로 읽습니다. 공개 helper `Evaluator::expand_range`, `flatten_args_to_values`, `collect_criteria_range_values`, `build_dependency_graph`는 이전처럼 범위의 모든 칸을 다룹니다.

**영향 범위:** 열 전체나 행 전체 참조가 있는 워크북을 계산하던 코드입니다. 1.0의 `#VALUE!` 대신 값이 저장되며, untrusted 워크북에서 이런 참조가 많으면 리소스 제한 오류가 날 수 있습니다.

**대응:** 신뢰할 수 있는 파일은 trusted로 여세요. untrusted 워크북에서는 필요하면 수식 제한을 높이세요.

### 빈 셀 처리

조건 함수, 조회 함수, 비교, 하나의 값이 필요한 자리에 쓴 범위의 빈 셀 처리를 Excel에 맞추어 고쳤습니다. 2026-11-17에 Microsoft Excel 16.115 for Mac으로 기록한 확인에서는 아래의 모든 행에서 1.1과 Excel의 결과가 일치했습니다. "이전 결과" 열은 이 변경을 적용하기 직전의 SheetKit 개발 버전으로 계산한 값이며, 1.0.x 릴리스로 따로 확인하지는 않았습니다.

| 수식 | 입력 | 이전 결과 | 1.1과 Excel |
| --- | --- | --- | --- |
| `COUNTIF(r,"*")` / `COUNTIF(r,"<b")` | 빈 셀 | 1 / 1 | 0 / 0 |
| `COUNTIF(r,"<>5")` | 빈 셀 | 0 | 1 |
| `COUNTIF(r,"")` / `"="` / `"<>"` | 수식 결과 `""` | 0 / 1 / 0 | 1 / 0 / 1 |
| `COUNTIF(r,"<=")` | 빈 셀 | 1 | 0 |
| `COUNTIF(r,">0")` | `TRUE` | 1 | 0 |
| `COUNTIF(A1:A30,ZZ1)` | ZZ1은 빈 셀, 범위에 0이 하나 | 16 | 1 |
| `COUNTBLANK(A3)` | 수식 결과 `""` | 0 | 1 |
| `VLOOKUP(5,AH1:AI12,2)` | AH열: 1, 2, 빈 셀, 4, 5, 이후 빈 셀 | `"a12"` | `"a5"` |
| `MATCH(0,AH1:AH12,0)` | 0은 없고 빈 셀이 있음 | 3 | `#N/A` |
| `MATCH(ZZ1,AP1:AP5,0)` | ZZ1은 빈 셀, AP3 = 0 | 1 | 3 |
| 3행 / 7행의 `=BE1:BE5*2` | BE3 = 3 | 2 / 2 | 6 / `#VALUE!` |
| HB2의 `=Sheet2!HA1:HC5+0` | Sheet2!HB2 = 22 | 11 | 22 |
| 3행의 `=EDATE(BF1:BF5,1)` | | 45031 | `#VALUE!` |
| `=CONCAT(BE1:BE5)` | 1, 빈 셀, 3, x, 5 | `"1"` | `"13x5"` |
| `=ZZ1`, `=INDEX(AP1:AP5,1)` | 빈 셀 | 빈 값 | 0 |
| `=CA1&"x"`(CA1은 `=ZZ1`) | ZZ1은 빈 셀 | `"x"` | `"0x"` |
| `=ZZ1=""` / `=ZZ1=FALSE` | 빈 셀 | `FALSE` / `FALSE` | `TRUE` / `TRUE` |
| `AND(ZZ1:ZZ5)` / `OR(ZZ1)` | 빈 셀 | `TRUE` / `FALSE` | `#VALUE!` / `#VALUE!` |
| `IMSUM(AR1:AR3)` | `"1+i"`, 빈 셀, `"2"` | `#NUM!` | `"3+i"` |

규칙은 다음과 같습니다.

- **조건(`COUNTIF`, `SUMIF`, `AVERAGEIF`와 `*IFS` 함수):** `""`는 빈 셀과 빈 텍스트에, `"="`는 빈 셀에만, `"<>"`는 비어 있지 않은 모든 셀에 맞습니다. 피연산자가 없는 `<`, `>`, `<=`, `>=`는 아무 셀에도 맞지 않습니다. 피연산자가 있으면 빈 셀은 `<>` 조건에만 맞습니다. 조건으로 빈 셀을 참조하면 0으로 보고, `""`를 담은 셀을 참조하면 `""`로 봅니다. 불리언 셀은 숫자 조건에 `<>`로만 맞습니다.
- **조회(`VLOOKUP`, `HLOOKUP`, `MATCH`, `LOOKUP`):** 빈 조회 값은 0입니다. 조회 범위의 빈 셀은 일치하지 않으며, 근사 조회는 빈 셀을 건너뜁니다.
- **셀 수식에서 하나의 값이 필요한 자리의 범위:** `calculate_all`은 수식이 있는 행이나 열과 겹치는 셀을 사용합니다(암시적 교집합). 겹치는 셀이 없으면 `#VALUE!`입니다. `N`과 `T`는 첫 셀을 사용하고, Analysis ToolPak 함수(`EDATE`, `DEC2BIN`, `IMREAL` 등)는 여러 셀 범위에 `#VALUE!`를 반환하며, `CONCAT`은 범위의 모든 셀을 읽습니다. `evaluate_formula`는 수식이 놓인 셀이 없으므로 이전처럼 범위의 첫 셀을 사용합니다.
- **그 밖의 규칙:** 셀 수식의 결과가 빈 값이면 0이 되며, 다른 수식이 그 셀을 읽을 때도 0입니다. 비교에서 빈 셀은 상대 피연산자에 따라 0, `""`, `FALSE`로 봅니다. `COUNTBLANK`는 빈 텍스트도 셉니다. 값이 하나도 없는 `AND`, `OR`, `XOR`은 `#VALUE!`입니다. `IMSUM`과 `IMPRODUCT`는 빈 셀을 0으로 봅니다.

빈 셀과 관계없는 일부 차이는 남아 있습니다. 목록은 [알려진 제한 사항](./known-limitations.md#빈-셀이-아닌-값의-일부-결과가-excel과-다릅니다)에 있습니다.

**영향 범위:** 빈 셀이 있는 범위를 조건, 조회, 비교에 쓰는 워크북의 계산 결과와, 이전 결과를 기대값으로 쓰던 테스트입니다.

**대응:** 테스트 기대값을 Excel 결과에 맞게 갱신하세요.

### 시리얼 0 이전의 `DATE` {#date-before-serial-0}

`DATE`는 계산된 날짜가 `1899-12-31`(시리얼 `0`) 이전이면 `#NUM!`을 반환합니다. 1.0.1에서는 음수 날짜 시리얼을 반환했습니다.

| 수식 | 1.0.1 | 1.1.0 |
| --- | --- | --- |
| `DATE(1900,1,-5)` | 날짜 시리얼 `-5` | `#NUM!` |
| `DATE(1900,0,30)`, `DATE(1900,1,-1)` | 날짜 시리얼 `-1` | `#NUM!` |
| `DATE(1900,1,0)` | 시리얼 `0` | 변경 없음 |
| `DATE(1900,2,28)` / `DATE(1900,3,1)` | `59` / `61` | 변경 없음 |

**영향 범위:** `DATE`가 음수 시리얼을 반환하기를 기대하던 수식이나 테스트입니다.

**대응:** 음수 날짜 시리얼을 기대하던 수식이나 테스트를 `#NUM!`에 맞게 수정하세요.

## Node.js API

### `SheetData` 행의 열 위치

sparse 버퍼로 만든 `SheetData`의 `getRow`, `toArray`, `rows`는 열 위치를 유지하는 배열을 반환합니다. sparse `SheetData` 행의 인덱스 0은 `minCol`입니다. 인덱스에 `minCol`을 더하면 1부터 시작하는 워크시트 열 번호가 되며, 빈 셀은 `null`입니다. 1.0은 값이 있는 셀만 앞으로 모아 반환했습니다.

```typescript
// A1 = 'a', C1 = 'c'
const sheet = new SheetData(wb.getRowsBuffer('Sheet1'));
sheet.getRow(1);
// 1.0: ['a', 'c']
// 1.1: ['a', null, 'c']
```

`toArray()`와 `rows()`는 결과 배열의 칸 수가 10,000,000과 값이 있는 셀 수의 4배 중 큰 값을 넘으면 리소스 제한 오류를 던집니다. 멀리 떨어진 셀 몇 개 때문에 큰 배열이 만들어지지 않게 하기 위해서입니다.

**영향 범위:** `SheetData` 행을 값 목록으로 다루던 코드입니다.

**대응:** 배열 인덱스에 `minCol`을 더해 1부터 시작하는 열 번호로 해석하고 `null`을 건너뛰세요. 셀이 드문드문 있는 큰 시트에는 `occupiedRows()`를 사용하세요.

### CSV와 HTML의 열 위치

sparse 시트에서도 `toCSV`와 `toHTML`은 열 위치를 유지합니다. CSV는 A열부터 열마다 필드를 쓰며, sparse HTML은 버퍼의 첫 열부터 시작하고 빈 열 여러 개를 빈 `colspan` 셀 하나로 표시할 수 있습니다.

```typescript
// A1 = 'a', C1 = 'c'
wb.toCSV('Sheet1');
// 1.0: 'a,c'
// 1.1: 'a,,c'
```

**영향 범위:** sparse CSV나 HTML 출력을 바이트 단위로 비교하던 테스트, 그리고 열 이동을 직접 보정하던 코드입니다.

**대응:** 기대값을 갱신하고 보정 코드를 지우세요.

### `getRowsBufferV2`와 문자열 참조

`getRowsBufferV2`는 기본적으로 1.0과 같은 버전 2 형식을 반환합니다. 새 옵션 `stringReferences: true`(Node.js `TraversalOptions`)나 `TraversalOptions::with_string_references(true)`(Rust)를 지정하면, 여러 셀이 쓰는 shared string을 한 번만 저장하고 이후 셀에는 4바이트 참조(셀 타입 `0x08`)를 저장합니다. 참조가 하나라도 있으면 헤더 버전이 3이 되고, 반복되는 문자열이 없으면 옵션을 켜도 버전 2로 저장됩니다.

```typescript
const bufV2 = wb.getRowsBufferV2('Sheet1');                              // 헤더 버전 2
const bufV3 = wb.getRowsBufferV2('Sheet1', { stringReferences: true }); // 반복 문자열이 있으면 버전 3
```

`SheetData`, SheetKit에 포함된 디코더, `setSheetDataBuffer`는 두 버전을 모두 읽습니다. `getRows`, `getRowsRaw`, `getRowsIterator`, `toJSON`, `toCSV`, `toHTML`은 sparse 읽기에서 내부적으로 문자열 참조를 요청하지만 반환값은 바뀌지 않습니다.

**영향 범위:** `getRowsBufferV2` 버퍼를 직접 작성한 디코더나 SheetKit 1.0의 디코더로 읽는 코드입니다. 기본값을 쓰면 영향이 없습니다.

**대응:** `stringReferences`를 켜려면 직접 작성한 디코더가 셀 타입 `0x08`을 처리하거나 버전 3을 거부하도록 고치세요. SheetKit 1.0의 디코더는 버전 3을 거부합니다. 형식은 [아키텍처](../architecture.md)에 있습니다.

### `setSheetDataBuffer`와 디코더

- sparse v1 버퍼의 빈 셀 레코드는 더 이상 셀을 지우지 않습니다. 모든 형식에서 빈 셀 레코드는 무시됩니다.
- 길이가 0인 버퍼, 0이나 1이 아닌 불리언 값, dense v1이나 v2 버퍼의 빈 행 표시는 오류가 됩니다.
- Rust 디코더와 TypeScript 디코더는 같은 버퍼를 받아들입니다. 문자열 테이블의 모든 항목은 올바른 UTF-8이어야 하며, 빈 버퍼는 16바이트 헤더만으로 만듭니다.
- `SharedArrayBuffer`를 사용하는 Buffer는 별도의 복사본에서 디코딩하므로, 호출 중에 Worker가 공유 메모리를 바꿔도 결과가 바뀌지 않습니다. 일반 Buffer는 지금처럼 복사 없이 디코딩합니다.

**영향 범위:** 버퍼를 직접 만들어 `setSheetDataBuffer`에 넘기거나, 빈 셀 레코드로 셀을 지우던 코드입니다.

**대응:** 셀을 지울 때는 `setCellValue`에 `null`을 넘기세요. 버퍼 생성 코드가 위 규칙을 지키는지 확인하세요.

### `SheetData` 옵션

`new SheetData(buffer, { maxPositionalCells })`로 위치 배열의 칸 수 제한을 지정할 수 있습니다. 양의 안전한 정수나 `Infinity`(제한 없음)를 받고, 다른 값은 `TypeError`를 던집니다. 새 기본값은 10,000,000칸과 값이 있는 셀당 4칸 중 큰 값입니다. trusted 워크북의 `toJSON`, `toCSV`, `toHTML`은 이 제한을 쓰지 않습니다.

### 날짜 값과 입력 타입 {#date-values-and-input-types}

- **네이티브 `DateValue` 결과는 항상 `iso`를 포함합니다.** 모든 네이티브 `DateValue` 결과(`getCellValue`, `evaluateFormula`, 그리고 `getRows`, `getRowsIterator`, `getCols`, `SheetStreamReader`의 `formula.result.date`)는 변환에 실패해도 자체 속성 `iso: null`을 가집니다. 1.0.1에서는 네이티브 읽기가 변환 실패 시 `iso`를 생략했습니다. 예를 들어 시리얼 `95051806`은 1.0.1에서 `{ type: 'date', serial: 95051806 }`였지만 1.1.0에서는 `{ type: 'date', serial: 95051806, iso: null }`입니다. 1.0.1에서도 `SheetData`와 `toJSON`은 자체 변환에 실패하면 `iso: null`을 반환했지만, 네이티브 변환과 같은 상한을 적용하지는 않았습니다. `getCols`와 `SheetStreamReader`의 일반 날짜 셀(`JsColCell` / `JsRowCell`)은 변환 실패 시 여전히 `value`를 생략하며, `getRows`와 `getRowsIterator`는 `value`를 설정하지 않습니다.
- **`SheetData`와 `toJSON`의 `iso` 문자열이 네이티브와 일치합니다.** `SheetData`와 `toJSON`은 이제 네이티브 읽기와 완전히 같은 `iso` 문자열(`YYYY-MM-DD` 또는 `YYYY-MM-DDTHH:MM:SS`)을 반환합니다. `10000`년부터 `262142`년까지는 연도 앞에 `+`가 붙으며 연도 자릿수를 0으로 채우지 않습니다. 유한하지 않은 시리얼, `1` 미만 시리얼, `95051806` 이상 시리얼, 반올림 시각이 `24:00:00`인 경우에는 `null`을 반환합니다. 1.0.1의 `SheetData`는 `Date.prototype.toISOString()`을 10자 또는 19자로 잘랐으므로 `9999`년 이후에는 잘린 문자열이 나왔습니다. 1.0.1에서는 `95051806` 이상인 시리얼도 반올림된 시각이 `24:00:00` 미만이고 타임스탬프가 JavaScript `Date` 범위 안에 있을 때만 잘린 ISO 문자열을 반환했습니다. 그 밖에는 `null`을 반환했습니다. 1.1.0에서는 이 시리얼에 항상 `iso: null`을 반환합니다.

  | 시리얼 | 1.0.1 `SheetData` `iso` | 1.1.0 (네이티브와 동일) |
  | --- | --- | --- |
  | `2958465` / `2958465.5` | `9999-12-31` / `9999-12-31T12:00:00` | 변경 없음 |
  | `2958466` | 잘린 문자열 | `+10000-01-01` |
  | `2958466.5` | 잘린 문자열 | `+10000-01-01T12:00:00` |
  | `95051805.9999942` (마지막 변환 가능 값) | 잘린 문자열 | `+262142-12-31T23:59:59` |
  | `95051806` 이상 | 반올림 시각이 `24:00:00` 미만이고 JS `Date` 범위 안일 때만 잘린 JS `toISOString()` 문자열을 반환하고, 그 밖에는 `null`을 반환했습니다 | `null` |

- **`iso` 없는 날짜 입력.** `@sheetkit/node`는 `DateValueInput`(`iso?: string | null`), `FormulaValueInput`, `FormulaResultValueInput`, `CellValueInput`을 새로 내보냅니다. `setCellValue`, `setCellValues`, `setRowValues`, `setSheetData`, `fromJSON`, `JsStreamWriter`(`writeRow`, `writeRows`, `writeRowWithStyle`)는 이 입력 타입을 받으며, `iso`는 선택 사항이고 쓰기 시 무시됩니다(`fromJSON`은 명시된 `iso`가 `null`, `undefined`, 또는 UTF-8 64바이트 이하의 문자열인지 여전히 검사합니다). 출력 타입 `DateValue`는 `iso: string | null`을 유지하며, 네이티브 `JsStreamWriter`도 이제 명시적 `iso: null`을 직접 받아들입니다(1.0.1의 `JsStreamWriter`는 명시적 `null`을 거부했습니다).

```typescript
wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45000 });
```

**영향 범위:** 네이티브 날짜 결과에 `'iso' in value`, `Object.hasOwn(value, 'iso')`, 또는 `iso: null`이 없는 deep-equal 스냅샷을 검사하던 코드입니다.

**대응:** `value.iso !== null`로 변환 여부를 확인하도록 바꾸세요.

### 인수와 오류

- `Workbook` 메서드는 스냅샷 대상인 옵션, 제한, 셀 값 객체를 네이티브 코드에 넘기기 전에 자체 문자열 키 속성만 네이티브 페이로드에 복사하며, 프로토타입에서 상속된 속성(클래스의 getter 포함)은 복사하지 않습니다. 복사 과정에서 복사 대상 자체 속성의 getter가 네이티브 호출 전에 실행될 수 있습니다. `fromJSON`은 셀 데이터를 별도로 검증하며, 날짜의 `serial`처럼 읽는 필드가 자체 accessor 속성이면 getter를 실행하지 않고 오류를 던집니다. 다만 `setCellValue`, `setCellValues`, `setRowValues`, `setSheetData`의 셀 쓰기 검증에서는 자체 속성 검사 전에 원래 셀 값 객체의 `value.type`을 읽으므로, 상속된 `type` getter가 네이티브 호출 전에 실행되어 오류를 던질 수 있습니다(`setCellValues`는 각 항목의 `cell`과 `value`도 일반 속성 조회로 읽습니다). 독립 `SheetData` 생성자는 일반 JavaScript 속성 조회로 `maxPositionalCells`를 읽습니다.
- Buffer 인수(`openBuffer*`, `addImage`, `setSheetDataBuffer`)는 다른 인수를 모두 읽은 뒤에 읽습니다. getter가 Buffer의 메모리를 detach, transfer하거나 줄이면 호출은 이미 해제된 메모리가 아니라 그 이후의 Buffer(대개 빈 Buffer)를 봅니다.
- `type` 필드가 나머지 필드와 맞지 않는 셀 값 객체는 오류를 던집니다.
- 짝이 없는 UTF-16 서로게이트가 든 비밀번호는 오류를 던집니다.
- 오류 메시지에 되풀이되는 값(시트 이름, 표 이름, enum 값, 수식 변환 오류의 셀 텍스트 등)은 앞 64자까지만 넣고 `...`를 붙이며, 제어 문자는 `\u{..}` 형식으로 escape합니다. Rust와 Node.js는 같은 메시지를 만듭니다.
- Rust 내부에서 panic이 일어나면 프로세스가 끝나지 않고 JavaScript 오류가 발생합니다. 이때 해당 인스턴스는 버리세요. 자세한 내용은 [알려진 제한 사항](./known-limitations.md#네이티브-panic은-javascript-오류가-되며-해당-인스턴스는-버려야-합니다)에 있습니다.

**영향 범위:** 클래스 인스턴스나 상속으로 옵션을 넘기던 코드, 오류 메시지 전체를 비교하던 코드입니다.

**대응:** 옵션은 일반 객체 리터럴로 넘기고, 오류는 메시지 전체 대신 오류 종류로 구분하세요.

## Rust API

새 공개 필드가 추가되었습니다.

- `OpenLimits::parsed_element_bytes`
- `FormulaLimits::per_formula_read_bytes`, `per_formula_output_bytes`, `operation_read_bytes`
- `OpenOptions::require_authenticated_encryption`(`encryption` feature)
- `OpenOptions::trust`
- `sheetkit_xml::pivot_cache::SharedItems`: `contains_mixed_types`, `contains_integer`, `min_value`, `max_value`
- `sheetkit_xml::pivot_table::PivotTableDefinition`: `data_caption`

1.0.1에 맞춰 이 구조체들의 모든 필드를 나열한 struct literal은 컴파일되지 않습니다. `OpenLimits`, `FormulaLimits`, `OpenOptions`는 기본값에서 시작하세요.

```rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_range_cells: 1 << 20,
    ..FormulaLimits::default()
};
wb.calculate_all_with_limits(limits)?;
```

`SharedItems`와 `PivotTableDefinition`은 `Default`를 구현하지 않으므로, 직접 생성하는 struct literal에는 새 `Option` 필드(예: `None`)를 명시적으로 넣어야 합니다.

신뢰 수준과 함께 다음 API가 추가되었습니다.

- `Trust`(`sheetkit::Trust`), `OpenOptions::trust(Trust)`
- `Workbook::trust()`, `Workbook::set_trust(Trust)`
- `Workbook::default_open_limits()`, `default_crypt_limits()`(`encryption` feature), `default_vba_limits()`, `default_save_limits()`, `default_stream_limits()`, `default_traversal_limits()`, `default_formula_limits()`
- `OpenLimits`, `CryptLimits`, `VbaLimits`, `SaveLimits`, `StreamLimits`, `TraversalLimits`, `FormulaLimits`의 `for_trust(Trust)`, 그리고 `TraversalLimits::new_for(trust, max_rows, max_columns, max_cells, max_output_bytes)`
- `ResourceLimitError::suggests_trust()`
- `Workbook::set_sheet_data_buffer(sheet, buf, start_cell)`
- `serialize_csv_with_limit(rows, policy, limit)`
- `sheetkit_core::formula`의 `CellArea`, `OccupiedCells`, `CellDataProvider::occupied_cells`(기본 구현이 있으므로 기존 구현은 그대로 컴파일됩니다)

기존 `X::default()`, `FormulaLimits::secure_default()`, `hard_ceiling()`, `validate()`, `TraversalLimits::new`는 1.0과 같은 untrusted 값과 상한을 사용합니다.

`sheetkit-zip`을 직접 사용한다면 AES로 암호화된 ZIP entry를 읽을 때 `aes-crypto` feature를 켜세요. `aes-crypto`는 더 이상 기본 feature가 아닙니다. 1.1.0 이후 릴리스에서는 zip 2.4.2에 대한 upstream 보안 권고가 해당하는 코드를 제거했습니다. 1.1.0에서 `extract` feature가 필요했던 추출 메서드(`ZipArchive::extract`, `ZipArchive::extract_unwrapped_root_dir`, `ZipStreamReader::extract`)와 `extract` feature, 그리고 1.1.0에서 feature 없이 제공되던 `sheetkit_zip::unstable::stream`(`ZipStreamReader`와 visitor)이 제거되었습니다. `sheetkit_zip::read::Config`에는 `max_central_directory_size: Option<u64>` 필드와, 1.1.0 이후 `enforce_header_consistency: bool` 필드가 추가되었으므로, 모든 필드를 나열하는 struct literal에서는 이 필드를 추가하거나 `..Config::default()`를 사용하세요.

날짜 처리에 chrono 대신 [jiff](https://docs.rs/jiff)를 사용합니다. `sheetkit_core::cell`의 `date_to_serial`, `datetime_to_serial`, `serial_to_date`, `serial_to_datetime`(`sheetkit` 루트와 `sheetkit::cell`에서도 re-export됩니다)은 `chrono::NaiveDate`와 `chrono::NaiveDateTime` 대신 `jiff::civil::Date`와 `jiff::civil::DateTime`을 받고 반환합니다. `CellValue`도 chrono 타입 대신 `From<jiff::civil::Date>`와 `From<jiff::civil::DateTime>`을 구현합니다. `sheetkit-core`에서 `jiff`의 `serde` feature가 켜져 있으므로 반환되는 날짜 타입은 계속 serde로 직렬화할 수 있습니다. 의존성에 `jiff = "1.0"`을 추가하고 jiff로 날짜를 만드세요.

```rust
// 1.0
use chrono::NaiveDate;
let date = NaiveDate::from_ymd_opt(2025, 1, 15).unwrap();
wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;

// 1.1
let date = jiff::civil::date(2025, 1, 15);
wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;
```

공개 Rust 날짜 API, 아래 시스템 시계 수식(`TODAY()`와 `NOW()`), 스레드 댓글 타임스탬프를 제외하면 `chrono`에서 `jiff`로의 전환은 기존의 날짜 변환·서식 규칙과 지원하는 날짜 텍스트 형식을 그대로 유지합니다. 이 문서에 설명된 그 밖의 1.1 수식, 숫자 서식, 유효성 검사 변경은 여전히 적용됩니다([날짜 셀과 캐시된 수식 날짜](#date-cells-and-cached-formula-dates), [시리얼 0 이전의 `DATE`](#date-before-serial-0), [날짜 값과 입력 타입](#date-values-and-input-types) 포함). 전환으로 인해 달라지는 점은 다음 세 가지입니다.

- **공개 Rust 날짜 범위(`-9999..=9999`).** `jiff::civil::Date`와 `jiff::civil::DateTime`은 `-9999`년부터 `9999`년까지를 다루므로, `date_to_serial`, `datetime_to_serial`, `CellValue::from`에 이 범위 밖의 날짜를 더 이상 넘길 수 없습니다(1.0.1의 `chrono` 타입은 `-262143`~`262142`년을 허용했습니다). 출력 쪽에서는 `serial_to_date`와 `serial_to_datetime`이 `floor(serial) >= 2958466`(`9999-12-31` 이후; 1.0.1은 `262142-12-31`까지 변환했습니다)일 때 `None`을 반환합니다. `2958465.5`는 여전히 `9999-12-31` / `9999-12-31T12:00:00`으로 변환됩니다. 표현 가능한 모든 값의 결과는 1.0.1과 같습니다(유한하지 않은 값, 1 미만 시리얼, 그리고 `serial_to_datetime`에서 시각 소수부가 24:00:00으로 반올림되는 경우에 `None`을 반환하는 동작도 그대로입니다).
- **`TODAY()`와 `NOW()`의 시계와 시간대.** 두 함수는 `jiff::tz::TimeZone::system()`으로 로컬 시간대를 읽습니다. 먼저 성공적으로 조회한 시간대 캐시를 최대 5분간 재사용하며, 캐시가 비었거나 만료된 경우 `TZ` 환경 변수가 설정되어 있으면 Windows를 포함해 그 값을 플랫폼 설정보다 먼저 확인하고, 그렇지 않으면 플랫폼 설정을 사용합니다. jiff는 선택한 시간대 데이터베이스에서 시간대 이름을 조회하며, 이 데이터베이스는 번들에 포함된 것일 수 있습니다. 이전에 캐시한 시간대를 재사용하지 않도록 프로세스를 시작하기 전에 `TZ`를 설정하세요. 설정된 `TZ`를 해석할 수 없거나 플랫폼 조회에 실패하면 캐시하지 않고 UTC처럼 동작하는 `Etc/Unknown`을 사용합니다. 특수한 환경에서는 1.0.1과 다르게 해석될 수 있습니다. Windows에서도 `TZ`가 적용되며, 잘못된 `TZ`는 `Etc/Unknown`(UTC)으로 처리됩니다(1.0.1에서는 Unix의 `chrono`가 잘못된 `TZ` 뒤에 호스트 시간대를 먼저 시도하고 그것도 실패할 때만 UTC를 기본값으로 사용했습니다). Windows에서는 jiff가 Windows 시간대 키를 IANA 시간대로 매핑하며, Windows의 자동 일광 절약 시간제(DST) 조정을 끈 상태의 동작은 검증되지 않았습니다. 1970년 이전이거나 jiff의 범위(`-009999-01-02T01:59:59Z`~`9999-12-30T22:00:00.999999999Z`)를 벗어난 시계 값은 더 이상 panic을 일으키지 않으며(1.0.1은 1970년 이전 시계에서 panic했습니다), 범위 밖의 시계에서는 `TODAY()`와 `NOW()`가 `#NUM!`을 반환합니다.
- **스레드 댓글 타임스탬프.** 1970년 이전이거나 jiff의 범위(`-009999-01-02T01:59:59Z`~`9999-12-30T22:00:00.999999999Z`)를 벗어난 시계 값은 더 이상 panic을 일으키지 않습니다(1.0.1은 1970년 이전 시계에서 panic했습니다). jiff의 범위를 벗어난 시각은 가까운 끝값(`-9999-01-02T01:59:59.00` 또는 `9999-12-30T22:00:00.99`)으로 고정되며, 타임스탬프 형식은 바뀌지 않았습니다.

## CSV와 CLI 출력

### CSV 인용

기본 CSV 출력(spreadsheet-safe 수식 정책)은 Rust, CLI, Node.js 모두에서 `;`나 TAB이 들어 있는 필드도 따옴표로 감쌉니다. 목록 구분자로 `;`를 쓰는 스프레드시트에서도 필드가 나뉘지 않게 하기 위해서입니다. Node.js에서 쉼표가 아닌 구분자를 지정하면 `,`가 들어 있는 필드도 따옴표로 감쌉니다. 이전 동작이 필요하면 `CsvFormulaPolicy::RawExchange` 또는 `formulaPolicy: 'raw-exchange'`를 지정하세요. 이 정책은 수식 텍스트 중화도 함께 끄므로 신뢰할 수 있는 데이터에만 사용하세요.

### 큰 정수

절댓값이 2^53 이상인 정수 값(양수와 음수 모두)은 Rust CSV, CLI의 사람이 읽는 출력, SVG 출력에서 포화(saturating) `i64` 변환 대신 `f64` 표시 형식으로 출력되어 `i64` 범위를 벗어난 값의 포화를 피합니다(1.0은 `i64` 범위를 넘는 값을 `9223372036854775807`이나 `-9223372036854775808`로 출력했습니다). CLI JSON은 이미 유한한 숫자를 `f64`로 직렬화했습니다. 셀 숫자는 `f64`로 저장되므로 53비트를 넘는 정수 정밀도는 복원할 수 없습니다.

### 터미널 출력

- `read -f csv`는 파이프로 보내거나 `--trusted`를 지정해도 원본 CSV 출력을 64 MiB로 제한합니다. stdout이 터미널이면 터미널 제어 문자, 양방향 제어 문자, 일부 보이지 않는 서식 문자를 escape하고(ZWNJ와 ZWJ는 그대로 출력합니다), escape한 출력에도 별도의 64 MiB 제한을 적용합니다. 파이프나 파일로 보내는 CSV는 escape하지 않으며, CSV 출력 제한 해제는 `convert --trusted`에서만 적용됩니다.
- 사람이 읽는 출력과 `-f json` 출력은 출력 대상과 관계없이 양방향 제어 문자와 일부 보이지 않는 서식 문자를 escape합니다. ZWNJ와 ZWJ는 그대로 출력합니다. JSON은 이 문자를 `\uXXXX` escape로 쓰므로 파싱하면 원래 값과 같습니다. 자세한 내용은 [CLI](./cli.md#read)에 있습니다.

**영향 범위:** CLI 출력을 바이트 단위로 비교하던 스크립트입니다.

**대응:** 원래 바이트가 필요한 CSV는 파이프나 파일로 받으세요. JSON은 파싱한 값을 비교하세요.

## 새 옵션과 제한

Node.js는 옵션 숫자가 유한하고 음수가 아닌 안전한 정수인지 확인하고, 상한은 Rust가 검사합니다. 상한을 넘는 값은 리소스 제한 오류로 거부됩니다.

### 열기

| Rust | Node.js | untrusted 기본값 | untrusted 상한 | 설명 |
| --- | --- | --- | --- | --- |
| `OpenLimits::parsed_element_bytes`, `OpenOptions::max_parsed_element_bytes` | `maxParsedElementBytes` | 1 GiB | 4 GiB | XML에서 파싱해 보관하는 각 목록 요소(shared strings, styles, relationships 등)의 고정 크기만 계산하며, 요소가 소유하는 heap 데이터와 할당 오버헤드는 포함하지 않습니다. 워크시트의 행과 셀은 포함하지 않습니다. |

이 제한은 열기 한 번이나 lazy 시트 로드 한 번에 적용되며, 1바이트 이상이어야 합니다(0은 거부되며 Node.js에서는 양의 안전한 정수여야 합니다). 넘으면 category `xml`, dimension `retained_bytes`인 리소스 제한 오류가 발생합니다. 1.0에는 이 제한이 없었습니다. 64비트 빌드에서는 일반 shared string 항목 8,388,608개가 이 한도에서 약 604 MB를 차지합니다. 이는 전체 메모리 사용량이 아닙니다. trusted 열기에서는 기본 제한을 해제합니다. 파싱 요소 제한이 untrusted 기본값인 1 GiB와 다르면 그 제한을 적용하며, 4 GiB를 넘을 수도 있습니다. ZIP entry 수 제한이 유한하면 central directory 크기 제한도 적용됩니다.

```typescript
const wb = await Workbook.open('large.xlsx', { maxParsedElementBytes: 2 * 1024 ** 3 });
```

```rust
let opts = OpenOptions::new().max_parsed_element_bytes(2 * 1024 * 1024 * 1024);
let wb = Workbook::open_with_options("large.xlsx", &opts)?;
```

다음 기본값은 1.0과 같습니다: 입력 128 MiB, ZIP entry 4,096개, entry 하나와 XML part 하나에 각각 256 MiB, 합계 512 MiB, 압축 비율 100. 이제 Node.js에서도 이 값을 각각 지정할 수 있습니다([새 Node.js 열기 옵션](#새-node-js-열기-옵션) 참고).

다음 값은 바꿀 수 없습니다: 목록 내용을 건너뛰는 동안 버퍼에 담는 XML 이벤트 4,194,304개(trusted 워크북에서는 해제), EOCD 레코드 검색 범위 65,557바이트, [XML 구조 제한](#xml-구조-제한)의 값. trusted 열기에서는 기본 열기 제한을 해제하지만, untrusted 기본값과 다른 명시적 제한과 `maxZipEntries`/`max_zip_entries`, `maxUnzipSize`/`max_unzip_size`는 그대로 적용됩니다. [신뢰 수준](#신뢰-수준)을 참고하세요.

### 수식 계산

`FormulaLimits`는 Node.js의 `calculateAll`, `evaluateFormula`, `setCellFormula`, `fillFormula`와 Rust의 `calculate_all_with_limits`, `evaluate_formula_with_limits`, `set_cell_formula_with_limits`, `fill_formula_with_limits`에 적용됩니다. Node.js 필드 이름은 Rust 이름의 camelCase입니다(예: `operation_read_bytes` → `operationReadBytes`). `per_formula_*` 필드는 수식 하나에, `operation_*` 필드는 작업 하나 전체에 누적으로 적용됩니다.

기본값은 큰 정상 워크북을 처리할 수 있게 정했습니다. 예를 들어 노드 16개 안팎의 수식 1,000,000개, 10,000행 범위를 대상으로 한 `SUMIF` 수식 10,000개, 수천 행을 대상으로 한 `VLOOKUP`, `COUNTIF`, `INDEX`/`MATCH`, 30바이트 수식을 200,000행에 채우는 `fillFormula`가 기본값 안에서 동작합니다.

| 필드 | untrusted 기본값 | untrusted 상한 | 설명 |
| --- | --- | --- | --- |
| `per_formula_input_bytes` | 32,768 | 65,536 | 수식 하나의 텍스트 길이(변경 없음) |
| `per_formula_nesting_depth` | 64 | 128 | 중첩 깊이. Excel 한도는 64입니다(변경 없음) |
| `per_formula_binary_chain_depth` | 512 | 4,096 | 이어진 이항 연산자 수(변경 없음) |
| `per_formula_tokens` | 16,384 | 65,536 | 수식 하나의 token 수(변경 없음) |
| `per_formula_ast_nodes` | 16,384 | 32,768 | 수식 하나의 구문 트리 노드 수(변경 없음) |
| `per_formula_read_bytes`(신규) | 256 MiB | 4 GiB | 수식 하나를 평가하는 동안 셀에서 복사해 보관하는 값의 메모리(펼친 범위 포함) |
| `per_formula_output_bytes`(신규) | 1 MiB | 64 MiB | 수식 하나가 만들 수 있는 가장 큰 텍스트 값. Excel 셀의 최대 길이(32,767자)가 약 10번 들어갑니다 |
| `operation_input_bytes` | 256 MiB(1.0: 4 MiB) | 4 GiB | 한 작업에서 읽는 수식 텍스트 전체 |
| `operation_tokens` | 268,435,456(1.0: 1,048,576) | 4,294,967,296 | 한 작업의 token 수 |
| `operation_ast_nodes` | 16,777,216(1.0: 1,048,576) | 67,108,864 | 한 계산 동안 보관하는 구문 트리 노드 수 |
| `operation_range_cells` | 268,435,456(1.0: 131,072) | 4,294,967,296 | 범위 참조가 방문하는 셀 수 |
| `operation_dependency_edges` | 67,108,864(1.0: 524,288) | 1,073,741,824 | 수식 셀 사이의 참조 수 |
| `operation_ready_queue_ops` | 8,388,608(1.0: 524,288) | 33,554,432 | 수식 하나당 2회. 파싱 전에 검사하므로 한 계산은 최대 4,194,304개의 수식을 다룹니다 |
| `operation_evaluation_steps` | 67,108,864(1.0: 1,048,576) | 1,073,741,824 | 평가 단계 수 |
| `operation_match_work` | 4,294,967,296(1.0: 1,048,576) | 68,719,476,736 | 와일드카드와 조건 비교 작업량 |
| `operation_output_bytes` | 1 GiB(1.0: 16 MiB) | 16 GiB | 한 작업이 만드는 모든 텍스트. 중간 값과 수식 편집 결과를 포함합니다 |
| `operation_read_bytes`(신규) | 4 GiB | 64 GiB | 한 작업에서 수식 계산을 위해 셀에서 복사하는 텍스트 전체 |

표에 대한 참고 사항은 다음과 같습니다.

- untrusted 기본 수식 제한에서는 새 필드 `per_formula_output_bytes` 때문에 1 MiB보다 큰 텍스트 값 하나를 만드는 수식이 실패합니다. trusted 워크북에는 기본 수식별 텍스트 출력 제한이 없습니다.
- `operation_dependency_edges`는 이제 수식 셀 사이의 참조만 셉니다. 값만 있는 셀을 가리키는 일반 범위는 셀마다 세지 않으므로, `SUM(B$1:B2)` 같은 누적 합계 수식이 늘어나도 사용량이 제곱으로 늘지 않습니다.
- 상한을 넘는 값을 지정하면 리소스 제한 오류로 거부됩니다.
- untrusted `per_formula_*` 필드의 상한은 1.0과 같습니다. untrusted `operation_*` 필드의 상한은 모두 1.0보다 높아졌으므로, 1.0에서 거부되던 값이 이제 받아들여질 수 있습니다. trusted 워크북에서는 스택 보호 상한인 `per_formula_nesting_depth`(128)와 `per_formula_binary_chain_depth`(4,096)만 적용됩니다.
- 표의 기본값은 untrusted 워크북의 값입니다. 새 워크북을 포함한 trusted 워크북은 수식 하나의 중첩 깊이를 128, 이항 연산자 연쇄를 4,096, token을 65,536, 구문 트리 노드를 32,768로 올리고, `per_formula_input_bytes`는 32,768로 유지하며, 나머지 필드는 모두 해제합니다.
- `_with_limits`가 없는 메서드는 워크북의 기본 제한을 사용합니다. 1.0은 항상 보안 기본값(`FormulaLimits::secure_default()`)을 사용했습니다.

제한을 넘으면 category, dimension, limit, observed, stage를 담은 리소스 제한 오류가 발생합니다. 새 필드의 dimension은 다음과 같습니다.

| 제한 | dimension |
| --- | --- |
| `per_formula_read_bytes` | `retained_bytes` |
| `per_formula_output_bytes`, `operation_read_bytes` | `output_bytes` |
| 수식 개수(수식당 ready queue 2회) | `operation_count`. 수식을 파싱하기 전에 발생합니다 |

```typescript
wb.calculateAll({ operationRangeCells: 1_048_576, operationReadBytes: 256 * 1024 * 1024 });
```

### 그 밖의 제한

1.1에서 추가된 다음 제한 가운데 `SheetData` 위치 배열 제한(`new SheetData(buffer, { maxPositionalCells })`로 설정 가능하며, trusted 워크북의 `toJSON`, `toCSV`, `toHTML`은 `Infinity`를 전달합니다)을 제외하면 모두 고정값입니다. 반복 데이터 getter와 스타일 테이블 제한은 untrusted 워크북에만 적용되며, 나머지는 trusted 워크북에도 적용됩니다.

| 대상 | 제한 |
| --- | --- |
| untrusted 워크북에서 반복 데이터를 복사하는 getter(그림, 메모, 스레드 댓글, 조건부 서식) | 호출당 256 MiB |
| 숫자 서식 코드 | 4,096바이트보다 길면 General로 표시 |
| `addStyle`, `setConditionalFormat`이 검사하는 스타일 테이블 | 130,860개 |
| 하이퍼링크 대상과 표시 텍스트 / 툴팁 | 2,084 / 255 UTF-16 code unit |
| `SheetData` 위치 배열 | 10,000,000과 값이 있는 셀 수의 4배 중 큰 값 |
| CLI 터미널 CSV 출력(escape 후) | 64 MiB |
| 오류 메시지에 되풀이되는 값 | 64자 |

## 옵션으로 켜는 기능

다음 기능은 1.1에서 추가되었으며 기본 동작을 바꾸지 않습니다.

| 기능 | Rust | Node.js |
| --- | --- | --- |
| JSON 가져오기의 수식 객체 처리 | 해당 없음 | `fromJSON`의 `formulas: 'reject' \| 'text'`(기본값 `'allow'`) |
| 하이퍼링크 scheme allowlist | `HyperlinkPolicy::check`(예: `HyperlinkPolicy::web()`)로 쓰기 전에 검사 | `setCellHyperlink`의 네 번째 인수 `{ allowedSchemes }` |
| 인증된 암호화만 허용 | `OpenOptions::require_authenticated_encryption` | `requireAuthenticatedEncryption` |
| symbolic link 거부 | `SaveSymlinkPolicy::Refuse` | `followSymlinks: false` |
| v2 버퍼의 문자열 참조 | `TraversalOptions::with_string_references` | `stringReferences` |
| StreamWriter의 임시 파일 즉시 해제 | `StreamWriter`를 drop | `newStreamWriter`가 반환한 writer의 `close()` 또는 `using` 선언 |

`fromJSON`은 `"=1+1"` 같은 일반 문자열을 항상 텍스트로 저장합니다. `formulas` 옵션은 `{ type: 'formula', formula }` 객체를 실제 수식으로 쓸지(`'allow'`), 오류로 거부할지(`'reject'`), 수식 원문을 텍스트로 저장할지(`'text'`) 정합니다. 각 기능의 자세한 내용은 [데이터 기능](../api-reference/data-features.md)(JSON, 하이퍼링크), [고급 기능](../api-reference/advanced.md#파일-암호화)(암호화, StreamWriter), [워크북](../api-reference/workbook.md)(저장, 버퍼) 레퍼런스에 있습니다.

## 신뢰할 수 없는 파일 다루기

1.1의 수식 제한 기본값은 큰 정상 워크북에 맞춰져 있습니다. 이 기본값으로 악의적인 파일에 `calculateAll`을 실행하면 제한에 걸리기 전까지 약 5 GB의 메모리를 추가로 쓰고 CPU를 수십 초 동안 사용할 수 있습니다. 메모리가 적은 환경에서 신뢰할 수 없는 파일의 수식을 계산하는 서비스는 더 낮은 제한을 지정하세요.

이 기본값은 여는 파일에 적용됩니다. 여는 파일은 trusted로 열거나 나중에 `set_trust` / `setTrust('trusted')`로 신뢰 수준을 높이지 않으면 기본적으로 untrusted입니다. `Workbook::new()`나 `new Workbook()`으로 만든 새 워크북은 trusted이며 대부분의 수량 제한을 해제하므로, 신뢰할 수 없는 데이터로 새 워크북을 만들 때는 작업마다 명시적인 제한을 지정하세요.

위 표의 1.0 기본값이 보수적인 기준이 됩니다. 다만 이 값으로는 평범한 워크북도 상당수 거부되므로 실제 파일로 먼저 시험해 보세요. 1.1에서 추가된 세 필드는 지정하지 않으면 기본값을 그대로 씁니다.

```rust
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
```

```typescript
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
```

그 밖에 다음 설정도 함께 검토하세요.

- 하이퍼링크 대상이 외부 입력에서 온다면 scheme allowlist를 적용하세요.
- JSON을 가져올 때는 `formulas: 'reject'` 또는 `'text'`를 지정하세요.
- 무결성 검사가 필요한 암호화 파일에는 `requireAuthenticatedEncryption`을 켜세요.
- 다른 사용자가 쓸 수 있는 디렉터리에 저장할 때는 `followSymlinks: false`를 지정하세요.
- 열기 제한(`maxOuterInputBytes`, `maxParsedElementBytes` 등)은 처리할 파일 크기에 맞게 낮출 수 있습니다.

## 성능

다음 변경은 반환하는 결과가 아니라 입력 크기에 따라 작업량이 늘어나는 방식을 바꿉니다.

- **워크시트 읽기:** [일반 경로로 읽는 워크시트](#xml-1-1-워크시트와-sheetdata-앞의-conditionalformatting)를 제외하면, 행과 셀을 quick-xml의 serde 계층 대신 전용 reader로 읽습니다.
- **워크시트 저장:** 행과 셀을 archive에 바로 쓰므로, 저장할 때 워크시트 전체의 XML을 먼저 메모리에 만들지 않습니다.
- **암호화 워크북:** trusted 워크북의 암호화 저장과 열기는 package를 메모리에 여러 벌 두지 않고 임시 파일을 거쳐 스트림으로 처리합니다.

Apple Silicon Mac 한 대에서 1.1과 1.0.1의 release 빌드를 비교한 결과는 다음과 같습니다.

- **열기:** Rust에서 큰 파일의 package와 shared strings를 읽는 시간은 0.58배, 워크시트를 읽는 시간은 0.86배입니다. Node.js에서는 파일을 여는 시간이 벤치마크 fixture 전체의 중앙값 기준 33% 줄었습니다. 암호화 파일 열기는 파일 한 개로 측정했으며, 소요 시간이 64% 줄었습니다.
- **파일로 저장:** Rust에서 메모리에 생성한 50,000행 x 20열 워크북을 파일로 저장하는 시간은 0.42배입니다.
- **메모리:** Rust에서 큰 파일을 열고, 생성한 50,000행 x 20열 워크북을 만든 뒤 파일로 5번 저장하는 프로세스의 최대 메모리가 506 MB에서 229 MB로 줄었습니다.
- **수식 계산:** Node.js에서 수식 하나를 계산하는 시간이 중앙값 기준 8%, fixture와 실행에 따라 6%~11% 줄었습니다.
- **작은 파일:** Node.js에서 일부 아주 작은 파일은 1.0.1보다 여는 데 약 9~18마이크로초 더 걸립니다. 예를 들어 `formulas.xlsx`는 8~11% 늘었습니다. 약 1,000행 이상인 파일은 더 빨리 열립니다.

이 수치는 한 머신에서 측정한 값일 뿐 보장이 아닙니다. 전체 표와 주의 사항은 [1.1과 1.0.1 비교](../performance.md#v1-1-vs-1-0-1)에, 그 밖의 벤치마크 수치는 [성능](../performance.md)에 있습니다.
