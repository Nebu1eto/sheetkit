# SheetKit 아키텍처

## 개요

SheetKit은 Rust와 TypeScript를 위한 고성능 SpreadsheetML 라이브러리로, Excel (.xlsx) 파일을 읽고 쓰기 위해 설계되었습니다. .xlsx 형식은 XML 파트를 포함하는 ZIP 아카이브인 OOXML (Office Open XML)입니다. SheetKit은 ZIP을 읽고, 각 XML 파트를 타입이 지정된 Rust 구조체로 역직렬화하며, 조작을 위한 고수준 API를 제공하고, 저장 시 모든 것을 유효한 .xlsx 파일로 직렬화합니다.

## 크레이트 구조

```mermaid
flowchart TD
  workspace["SheetKit 워크스페이스"]
  workspace --> crates["crates/"]
  crates --> xml["sheetkit-xml<br/>XML 스키마 타입 (serde 기반)"]
  crates --> core["sheetkit-core<br/>비즈니스 로직"]
  crates --> facade["sheetkit<br/>공개 facade (재내보내기)"]
  workspace --> packages["packages/"]
  packages --> node["sheetkit<br/>Node.js 바인딩 (napi-rs)"]
  packages --> wasmpkg["wasm<br/>바인딩의 WebAssembly build"]
  packages --> browserpkg["browser<br/>브라우저 패키지 (공유 wrapper)"]
```

### sheetkit-xml

OOXML 스키마에 매핑되는 저수준 XML 데이터 구조체입니다. 각 파일은 주요 OOXML 파트에 대응됩니다:

| 파일 | OOXML 파트 |
| --- | --- |
| `worksheet.rs` | Worksheet (시트 데이터, 셀 병합, 조건부 서식, 유효성 검사) |
| `shared_strings.rs` | SharedStrings (SST) |
| `styles.rs` | Stylesheet (글꼴, 채우기, 테두리, 숫자 형식, XF 레코드, DXF 레코드) |
| `workbook.rs` | Workbook (시트, 정의된 이름, 계산 속성, 피벗 캐시) |
| `content_types.rs` | `[Content_Types].xml` |
| `relationships.rs` | `.rels` 관계 파일 |
| `chart.rs` | 차트 정의 (DrawingML 차트) |
| `drawing.rs` | DrawingML (앵커, 도형, 이미지 참조) |
| `comments.rs` | 코멘트 데이터 및 작성자 |
| `doc_props.rs` | Core, App, Custom 문서 속성 |
| `pivot_table.rs` | 피벗 테이블 정의 |
| `pivot_cache.rs` | 피벗 캐시 정의 및 레코드 |
| `namespaces.rs` | OOXML 네임스페이스 상수 |

모든 타입은 XML 요소/속성 매핑을 위해 `quick-xml` 속성과 함께 `serde::Deserialize` 및 `serde::Serialize` 파생 매크로를 사용합니다.

### sheetkit-core

모든 비즈니스 로직이 이 크레이트에 위치합니다. 중심 타입은 `workbook.rs`의 `Workbook`으로, 역직렬화된 XML 상태를 소유하고 공개 API를 제공합니다.

**핵심 모듈:**

| 모듈 | 책임 |
| --- | --- |
| `workbook.rs` | ZIP 열기, XML 파트 역직렬화, 가변 상태 관리, 직렬화 및 저장 |
| `cell.rs` | `CellValue` 열거형 (String, Number, Bool, Empty, Date, Formula, Error), 공개 Rust 날짜 시리얼 변환 (SheetKit의 `date_serial.rs` 연산 위에 `jiff::civil::Date`/`DateTime` 경계 제공) |
| `sst.rs` | O(1) 문자열 중복 제거를 위한 HashMap 기반 공유 문자열 테이블 런타임 |
| `sheet.rs` | 시트 관리: 생성, 삭제, 이름 변경, 복사, 활성 시트 설정, 틀 고정/분할, 시트 속성, 시트 보호 |
| `row.rs` | 행 작업: 삽입, 삭제, 복제, 높이 설정, 가시성, 아웃라인 수준, 행 스타일, 반복자 |
| `col.rs` | 열 작업: 너비 설정, 가시성, 삽입, 삭제, 아웃라인 수준, 열 스타일 |
| `style.rs` | 스타일 시스템: 글꼴, 채우기, 테두리, 정렬, 숫자 형식, 셀 보호. 자동 XF 중복 제거를 포함한 StyleBuilder API |
| `conditional.rs` | 조건부 서식: DXF 레코드를 사용하는 17가지 규칙 유형 (셀 값, 색상 스케일, 데이터 막대, 상위/하위, 평균 이상/이하, 중복, 빈 셀, 에러, 텍스트 매칭 등) |
| `chart.rs` | 43가지 차트 유형 생성 (bar, line, pie, area, scatter, radar, stock, surface, doughnut, combo, 3D 변형). DrawingML 앵커 및 관계 관리 |
| `image.rs` | 이미지 삽입 (11가지 형식: PNG, JPEG, GIF, BMP, ICO, TIFF, SVG, EMF, EMZ, WMF, WMZ), DrawingML의 두 셀 앵커 사용 |
| `validation.rs` | 데이터 유효성 검사 규칙 (드롭다운, 정수, 소수, 텍스트 길이, 날짜, 시간, 사용자 정의 수식) |
| `comment.rs` | VML 드로잉 형식을 사용하는 셀 코멘트 |
| `table.rs` | 테이블 및 자동 필터 지원 |
| `hyperlink.rs` | 하이퍼링크: 외부 및 이메일은 워크시트 .rels 사용, 내부 (시트 간)는 location 속성만 사용 |
| `merge.rs` | 셀 범위 병합 및 해제 |
| `doc_props.rs` | Core (dc:, dcterms:, cp:), App, Custom 문서 속성. DC 네임스페이스는 수동 quick-xml Writer/Reader 필요 |
| `protection.rs` | 레거시 비밀번호 해시를 사용한 워크북 수준 보호 |
| `page_layout.rs` | 페이지 여백, 페이지 설정, 인쇄 옵션, 머리글/바닥글 |
| `defined_names.rs` | 이름이 지정된 범위 (워크북 범위 및 시트 범위) |
| `pivot.rs` | 피벗 테이블: 캐시 정의, 캐시 레코드, 테이블 정의, 워크북 피벗 캐시 컬렉션 |
| `stream.rs` | StreamWriter: 전체 시트를 메모리에 보관하지 않고 대용량 파일을 생성하기 위한 전방 전용 XML 작성기. SST 병합, 틀 고정, 행 옵션, 열 스타일/가시성/아웃라인 지원 |
| `error.rs` | thiserror를 사용한 에러 타입 |

**수식 서브시스템** (`formula/`):

| 파일 | 책임 |
| --- | --- |
| `parser.rs` | AST를 생성하는 수식 파서. nom 조합자로 리터럴, 참조, 함수 이름을 읽고, 중첩된 식은 명시적인 heap stack에 두므로 네이티브 stack에서 재귀하지 않습니다. 연산자 우선순위, 셀 참조, 범위 참조, 함수 호출, 문자열/숫자/불리언 리터럴 처리 |
| `ast.rs` | AST 노드 타입 (BinaryOp, UnaryOp, FunctionCall, CellRef, RangeRef, Literal 등) |
| `eval.rs` | 수식 평가기. 워크북 데이터 접근을 위한 `CellDataProvider` trait 사용, `CellSnapshot` (HashMap)은 워크북과 독립된 provider입니다. `calculate_all()`은 의존성 그래프를 구축하고 Kahn 알고리즘으로 위상 정렬 수행 |
| `functions/mod.rs` | 함수 이름을 구현에 매핑하는 함수 디스패치 테이블 |
| `functions/math.rs` | 수학 함수 (SUM, AVERAGE, ABS, ROUND 등) |
| `functions/statistical.rs` | 통계 함수 (COUNT, COUNTA, MAX, MIN, STDEV 등) |
| `functions/text.rs` | 텍스트 함수 (CONCATENATE, LEFT, RIGHT, MID, LEN, TRIM 등) |
| `functions/logical.rs` | 논리 함수 (IF, AND, OR, NOT, IFERROR 등) |
| `functions/information.rs` | 정보 함수 (ISBLANK, ISERROR, ISNUMBER, TYPE 등) |
| `functions/date_time.rs` | 날짜/시간 함수 (DATE, TODAY, NOW, YEAR, MONTH, DAY 등) |
| `functions/lookup.rs` | 조회 함수 (VLOOKUP, HLOOKUP, INDEX, MATCH 등) |

**유틸리티** (`utils/`):

| 파일 | 책임 |
| --- | --- |
| `cell_ref.rs` | 셀 참조 파싱: "A1"에서 (row, col)로 변환, 열 문자 변환, 범위 파싱 |
| `constants.rs` | 공유 상수 |

### sheetkit (facade)

얇은 재내보내기 크레이트입니다. `lib.rs`에 `pub use sheetkit_core::*;`가 포함되어 있어 최종 사용자는 `sheetkit`에 의존하면 전체 공개 API를 사용할 수 있습니다.

### sheetkit-node (packages/sheetkit)

napi-rs (v3, compat-mode 없음)를 통한 Node.js 바인딩입니다.

- `src/lib.rs` -- 모든 바인딩을 포함하는 단일 파일입니다. `#[napi]` `Workbook` 클래스는 `sheetkit_core::workbook::Workbook`을 `inner` 필드로 래핑합니다. 메서드는 `inner`에 위임하고 Rust 타입과 napi 호환 타입 간 변환을 수행합니다.
- `#[napi(object)]` 구조체는 JS 친화적 데이터 전송 타입을 정의합니다 (예: `JsStyle`, `JsChartConfig`, `JsPivotTableOption`).
- napi v3의 `Either` 열거형은 다형 값을 처리합니다 (예: 문자열, 숫자 또는 불리언이 될 수 있는 셀 값).
- `binding.js` / `binding.d.ts` -- `napi build --esm`으로 생성된 저수준 네이티브 애드온 내보내기입니다.
- `index.ts` -- 네이티브 바인딩에 위임하는 공개 `Workbook` 래퍼 클래스를 제공하는 TypeScript 소스입니다. 모든 타입도 재내보내기합니다.
- `buffer-codec.ts` -- Rust에서 JS로의 효율적 행 데이터 전송을 위한 바이너리 버퍼 디코더입니다.
- `sheet-data.ts` -- 바이너리 버퍼에서 시트 셀 데이터에 지연 접근하는 `SheetData` 클래스입니다.
- `open-options.ts` -- 공개 open 옵션을 바인딩 형식으로 변환합니다.
- `platform.ts` -- platform seam입니다. wrapper의 런타임별 호출(UTF-8 길이 계산과 디코딩, 복사 없는 바이트 view, Proxy 감지, assertion)은 모두 이 모듈을 거칩니다. Node.js 구현은 `Buffer`, `node:buffer`, `node:util/types`, `node:assert`를 사용합니다.
- 생성된 `.js`와 `.d.ts` 파일은 gitignore 처리됩니다. tsdown이 트랜스파일과 선언 파일 생성을 모두 처리합니다.

### 브라우저 패키지 (packages/wasm, packages/browser)

브라우저 build는 두 번째 바인딩을 만들지 않고 `@sheetkit/node`의 두 부분을 그대로 다시 사용합니다. Rust 바인딩 크레이트 하나와 wrapper 소스 한 벌에서 npm 패키지 세 개가 나옵니다.

```mermaid
flowchart LR
  crate["packages/sheetkit/src<br/>바인딩 크레이트 sheetkit-node"]
  wrapper["packages/sheetkit<br/>index.ts, buffer-codec.ts,<br/>sheet-data.ts, open-options.ts"]
  crate -->|"napi build"| native["네이티브 애드온<br/>binding.js, binding.d.ts"]
  crate -->|"cargo build --target wasm32-wasip1"| wasm["@sheetkit/wasm<br/>sheetkit.wasm, emnapi loader"]
  wrapper -->|"platform.ts (Node.js)와 함께"| node["@sheetkit/node"]
  native --> node
  wrapper -->|"복사 후 src/platform.ts (web)와 함께"| browser["@sheetkit/browser"]
  wasm --> browser
```

- **`@sheetkit/wasm`** -- `scripts/build-wasm.ts`가 `sheetkit-node` 크레이트를 `wasm32-wasip1` 대상 release 모드로 build하고, emnapi의 스레드 없는 WASI archive를 링크한 뒤 결과를 `dist/sheetkit.wasm`으로 복사합니다. `dist/binding.d.ts`는 네이티브 `binding.d.ts`에서 `Buffer`를 `Uint8Array`로 바꿔 만듭니다. `loader.ts`(`instantiate`)는 모듈을 컴파일하고, 64 MiB로 시작해 4 GiB까지 늘어나는 linear memory, 지정한 파일 시스템(기본값은 새 메모리 파일 시스템) 위의 WASI 환경, `TZ`로 전달한 host 시간대를 붙여 worker thread 없이 emnapi로 인스턴스를 만듭니다. `open-flags.ts`는 WASI가 `openSync`에 넘기는 open flag를 파일 시스템이 받는 값으로 변환하고, `override.ts`는 변환된 `openSync`를 가진 파일 시스템 view를 만듭니다. `guard.ts`는 trap latch를 가지고 모든 생성자, 메서드, accessor, static을 감싸서 trap 뒤의 모든 호출이 오류를 던지게 합니다. loader는 emnapi가 스스로 호출하는 진입점인 모듈의 function table, export, emnapi가 예약하는 callback도 막으므로, finalizer가 trap이 난 모듈에 들어가지 않고 finalizer 안에서 난 trap도 latch됩니다. 모듈에 스레드가 하나뿐이므로 `guard.ts`는 promise를 반환하는 메서드도 동기 메서드를 호출하는 버전으로 바꿉니다. 패키지 entry는 top-level `await`로 기본 인스턴스를 로드하며, `configure`는 그 전에 옵션을 정하고 `files`는 그 파일 시스템을 노출합니다. `dist/binding.d.ts`는 `napi build`가 다시 생성하는 `binding.d.ts`에서 만들어지므로 `@sheetkit/wasm`은 `@sheetkit/node`에 dev dependency를 두며, `pnpm -r build`는 `@sheetkit/node`, `@sheetkit/wasm`, `@sheetkit/browser`, `examples/web` 순서로 build합니다.
- **`@sheetkit/browser`** -- `scripts/copy-wrapper.ts`가 `packages/sheetkit`의 `index.ts`, `buffer-codec.ts`, `sheet-data.ts`, `open-options.ts`를 `src/`로 복사하고 `./binding.js` import를 `@sheetkit/wasm`으로 바꿉니다. `src/platform.ts`는 web API(`TextDecoder`, `Uint8Array`)로 platform seam을 구현합니다. 브라우저는 Proxy를 감지할 수 없으므로 이 구현의 `isProxy`는 항상 false를 반환합니다. entry는 wrapper와 `files`를 재내보내기합니다. API가 같은지는 `packages/sheetkit/__test__/declarations/consumer.ts`를 브라우저 선언 파일에 대해 컴파일해(`typecheck:declarations`) 확인합니다.

`sheetkit-core`는 `wasm32-wasip1`용으로 컴파일되지만, 이 대상에서는 `std::env::temp_dir`가 panic을 일으키므로 임시 파일에 spool하는 작업이 trap을 일으킵니다. 바인딩은 모듈 로드 시 한 번 `TMPDIR`(없으면 `/tmp`)로 `tempfile::env::override_temp_dir`를 호출합니다. WASI를 직접 대상으로 하는 Rust 프로그램도 처음 spool하는 작업 전에 같은 호출을 해야 합니다.

WebAssembly에서 네이티브 재귀는 모듈이 크기를 정할 수 없는 JavaScript engine의 call stack에서 실행됩니다. 수식 parser와 연산자 chain 평가는 모든 target에서 반복문으로 동작하며, `target_family = "wasm"`에서는 평가기가 재귀 frame에 들어갈 때마다 가중치를 더하고(`formula/eval.rs`의 `NATIVE_RECURSION_LIMIT`, 2,600) stack을 소진하기 전에 `nesting_depth` 리소스 제한 오류로 실패합니다. [알려진 제한 사항](./guide/known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)을 참고하세요.

## 주요 설계 결정

### XML 처리

대부분의 XML 파트는 `quick-xml`과 함께 `serde` 파생 매크로로 처리됩니다. 그러나 일부 OOXML 파트는 serde가 올바르게 처리할 수 없는 네임스페이스 접두사를 사용합니다:

- **DC 네임스페이스** (코어 속성의 `dc:`, `dcterms:`, `cp:`) -- 수동 quick-xml Writer/Reader로 직렬화 및 역직렬화합니다.
- **vt: 네임스페이스** (사용자 정의 속성의 변형 타입) -- 마찬가지로 수동 처리합니다.

XML 선언 `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`은 ZIP에 쓰기 전에 각 직렬화된 XML 파트 앞에 수동으로 추가됩니다.

### ZIP 아카이브 처리

`zip` 크레이트가 .xlsx 아카이브의 읽기와 쓰기를 담당합니다. 모든 ZIP 항목은 `SimpleFileOptions::default().compression_method(CompressionMethod::Deflated)`를 사용합니다. `open()` 시 모든 XML 파트가 메모리로 읽혀 역직렬화됩니다. `save()` 시 모든 파트가 재직렬화되어 같은 디렉터리의 임시 파일에 새 ZIP 아카이브로 기록되고, 이 임시 파일이 대상 파일 위로 rename됩니다. Rename 덕분에 교체는 원자적이지만, 파일과 디렉터리는 `SaveOptions::durable`을 설정한 경우에만 storage에 flush됩니다.

### SharedStrings (SST)

공유 문자열 테이블은 .xlsx 파일에서 선택 사항입니다. 아카이브에 `sharedStrings.xml`이 없으면 `Sst::default()`가 사용됩니다. 런타임에 SST는 O(1) 중복 제거를 위해 `HashMap<String, usize>`를 유지합니다: 문자열 셀 값이 설정되면, SST는 문자열이 이미 존재하는 경우 기존 인덱스를 반환하고, 없으면 삽입 후 새 인덱스를 반환합니다.

### 스타일 중복 제거

`add_style()`이 호출되면, 스타일 구성 요소 (글꼴, 채우기, 테두리, 정렬, 숫자 형식, 보호)가 각각 기존 레코드와 비교됩니다. 모든 구성 요소가 기존 XF (셀 형식) 레코드와 일치하면, 중복을 생성하지 않고 해당 레코드의 인덱스가 반환됩니다. 이를 통해 styles.xml을 간결하게 유지합니다.

### CellValue와 날짜 감지

`CellValue`는 String, Number, Bool, Empty, Date, Formula, Error 변형을 가진 열거형입니다.

읽기 시 기본값(`DateInterpretation::NumFmt`, Node.js에서는 `dateInterpretation: 'numFmt'`)에서는 날짜 서식 승격이 적용됩니다. 숫자 셀(`t="n"` 또는 타입 없음)에 적용된 숫자 형식을 검사하여, 형식 ID가 알려진 날짜 형식 범위(내장 ID 14-22 및 45-47)에 해당하거나 사용자 정의 형식 문자열이 날짜/시간 패턴을 포함하면 `CellValue::Number` 대신 `CellValue::Date(serial_number)`로 반환합니다. `DateInterpretation::CellType`(Node.js에서는 `dateInterpretation: 'cellType'`)을 지정하면 숫자 형식과 관계없이 숫자 셀은 `CellValue::Number`로 유지되며 `t="d"` 셀만 `CellValue::Date`로 반환됩니다. Excel 시리얼 넘버 연산은 SheetKit의 `date_serial.rs` 모듈이 직접 처리하며, `jiff` civil 타입은 공개 Rust 변환 경계(`date_to_serial`, `datetime_to_serial`, `serial_to_date`, `serial_to_datetime`)와 시스템 시계 및 시간대 처리에 사용됩니다.

### 수식 시스템

수식 시스템은 두 가지 독립적인 부분으로 구성됩니다:

1. **파서**: 수식 문자열을 AST로 파싱합니다. 리터럴, 참조, 함수 이름은 nom 조합자로 읽고, 중첩된 괄호와 함수 호출은 네이티브 재귀 대신 명시적인 heap stack에 두므로 깊이 중첩되어도 네이티브 stack이 늘어나지 않습니다. 파서는 연산자 우선순위, 중첩 함수 호출, 절대/상대 셀 참조, 범위 참조 및 모든 리터럴 타입을 포함하는 Excel 수식 구문을 처리합니다.

2. **평가기**: AST를 순회하며 결과를 계산합니다. `CellDataProvider` trait가 워크북 데이터 접근을 추상화하여 평가기가 워크북을 직접 대여하지 않습니다. 워크북의 provider는 정렬된 행과 셀을 이진 탐색하여 참조된 셀만 필요할 때 읽습니다. `calculate_all()`은 계산된 결과를 별도 맵에 보관했다가 평가가 끝난 뒤 셀에 기록하므로 워크북 전체를 복사하지 않습니다.

   `calculate_all()`은 워크북의 모든 수식 셀을 의존성 순서대로 평가합니다. 셀 의존성의 방향 그래프를 구축하고, Kahn 알고리즘으로 위상 정렬을 수행하여 리프에서 루트 순서로 셀을 평가합니다. 순환 참조는 감지되어 에러로 보고됩니다.

### 조건부 서식

조건부 서식 규칙은 전체 XF 레코드가 아닌 styles.xml의 DXF (Differential Formatting) 레코드를 참조합니다. DXF 레코드는 셀의 기본 스타일과 다른 서식 속성만 포함합니다. SheetKit은 셀 값 비교, 색상 스케일, 데이터 막대, 상위/하위 N, 평균 이상/이하, 중복, 고유 값, 빈 셀, 에러, 텍스트 매칭, 수식 기반 규칙을 포함하는 17가지 규칙 유형을 지원합니다.

### 피벗 테이블

OOXML의 피벗 테이블은 4개의 상호 연결된 파트로 구성됩니다:

1. **pivotTable 정의** (`pivotTable{n}.xml`) -- 필드 레이아웃, 행/열/데이터/페이지 필드
2. **pivotCacheDefinition** (`pivotCacheDefinition{n}.xml`) -- 소스 범위, 필드 정의
3. **pivotCacheRecords** (`pivotCacheRecords{n}.xml`) -- 캐시된 소스 데이터
4. **워크북 피벗 캐시** -- workbook.xml에서 캐시 ID를 정의에 연결하는 컬렉션

각 피벗 테이블은 전용 캐시를 갖습니다. 캐시 정의는 소스 데이터 범위를 지정하고, 캐시 레코드는 해당 데이터의 스냅샷을 저장합니다.

### StreamWriter

`StreamWriter`는 대용량 .xlsx 파일을 생성하는 전방 전용 API를 제공합니다. `StreamWriter`는 모든 행을 메모리에 보관하지 않고 완료된 행 XML을 임시 파일에 스풀하며, 현재 행은 버퍼링하고 열 설정과 병합 범위 같은 시트 메타데이터는 메모리에 유지합니다. 각 `write_row()` 호출은 행을 XML로 serialize하여 `BufWriter`를 통해 임시 파일에 기록합니다. 스트림을 워크북에 적용하면 버퍼가 플러시되고 `StreamedSheetData` 핸들(임시 파일과 `<sheetViews>`, `<cols>`, `<mergeCells>`에 대한 사전 빌드된 XML 조각 포함)이 워크북에 저장됩니다. 저장할 때마다 워크시트 XML은 헤더 작성, 임시 파일에서 기록된 행 바이트를 ZIP 엔트리로 스트리밍, 푸터 추가의 순서로 구성되며, 전체 시트 XML이 메모리에 한꺼번에 존재하지 않습니다.

주요 설계 결정:

- **인라인 문자열 (`t="inlineStr"`)** 을 공유 문자열 테이블(SST) 대신 사용합니다. 이를 통해 SST 인덱스 재매핑이 불필요하며 각 행을 독립적으로 serialize할 수 있습니다.
- **임시 파일 버퍼링**: 행은 사용자 공간의 `BufWriter`를 통해 `tempfile::tempfile()`로 만든 임시 파일에 기록됩니다. 워크북에 적용하지 않은 라이터를 해제하면 파일이 닫히고, 라이터를 적용하면 버퍼를 플러시하고 파일을 워크북으로 이전하여 이후 저장할 때마다 읽습니다.
- **스트리밍된 시트의 셀 값은 저장 전에 읽을 수 없습니다.** 워크북은 시트 관리를 위해 빈 placeholder `WorksheetXml`을 저장하며, 실제 데이터는 임시 파일에만 존재합니다. 셀을 읽으려면 저장 후 다시 열어야 합니다.

제약 사항:

- 행은 오름차순으로 작성해야 합니다 (임의 접근 불가).
- 열 너비, 스타일, 가시성, 아웃라인 수준, 틀 고정은 행을 쓰기 전에 설정해야 합니다.
- 틀 고정, 행 옵션 (높이, 가시성, 아웃라인), 열 수준 스타일/가시성/아웃라인을 지원합니다.

### napi 바인딩 설계

Node.js 바인딩은 `inner` 필드 패턴을 따릅니다: napi `Workbook` 클래스는 `sheetkit_core::workbook::Workbook`을 `inner` 필드로 포함합니다. 각 napi 메서드는 JS 타입에서 인수를 언래핑하고, `inner`의 해당 메서드를 호출하며, 결과를 JS 호환 타입으로 다시 변환합니다.

napi v3의 `Either` 타입은 `JsUnknown` 대신 다형 값에 사용되어 Rust와 TypeScript 양쪽에서 타입 안전성을 제공합니다.

### 신뢰 수준

각 `Workbook`은 신뢰 수준에 맞게 확정한 제한 한 벌을 가집니다. 열기, 암호화, VBA, 저장, 스트림, 순회, 수식, 출력 제한과 건너뛴 XML 이벤트 한도가 여기에 들어갑니다. 파일을 열 때는 `OpenOptions`에서 이 값을 정합니다. `Trust::Trusted`이면 열기, 암호화, VBA 제한 가운데 untrusted 기본값 그대로인 것은 제한 없음이 되고, 다른 값으로 지정한 제한은 유지됩니다. `Workbook::new()`는 trusted로 시작합니다. `set_trust`는 열 때 요청한 제한에서 다시 값을 정하므로, 신뢰 수준을 올려도 명시적인 값은 남습니다. 작업은 시작할 때 이 제한을 읽으므로, 신뢰 수준을 올린 뒤에 lazy 방식으로 읽는 시트와 보조 part는 새 제한을 사용합니다. 리소스 제한 오류는 만들어질 때 그 limit이 trusted가 해제하는 untrusted 기본값인지 기록하며, 이 표시에 따라 안내 문구가 붙습니다. [신뢰 수준](./guide/trust-levels.md)을 참고하세요.

### 워크시트 읽기

워크시트 part는 quick-xml의 저수준 이벤트 reader로 한 번에 읽습니다. `sheetData` 안의 행과 셀은 바로 타입이 있는 모델로 만듭니다. `sheetData` 앞의 요소는 작은 head 문서로, 뒤의 요소는 tail 문서로 모아 quick-xml의 serde 역직렬화기로 파싱합니다. 전용 reader가 조각으로 넘기는 일부 특이한 셀(fallback 셀)도 같은 방식으로 파싱합니다. 전용 reader는 XML 1.0의 텍스트와 속성 정규화, 그리고 `conditionalFormatting`이 `sheetData` 뒤에 오는 Excel의 스키마 순서를 구현합니다.

XML 1.1 워크시트와 `conditionalFormatting`이 `sheetData` 앞에 있는 워크시트는 serde 경로로 읽습니다. 이 경로는 `sheetData`를 임시 파일에 옮겨 별도 문서로 파싱하고, 워크시트의 나머지를 또 하나의 문서로 파싱합니다. 전용 reader가 요소, 속성, 텍스트마다 serde의 처리를 그대로 재현하므로 두 경로는 같은 모델과 같은 파싱 오류를 만들며, differential test가 두 경로를 비교합니다. 차이는 두 가지입니다. serde 경로는 더 느리고, 쓰기 가능한 임시 디렉터리가 필요합니다. 임시 파일을 만들거나 쓸 수 없으면 워크시트를 읽을 때 I/O 오류로 실패합니다. 1.0은 이런 워크시트를 임시 파일 없이 읽었습니다.

문서에 오류가 여러 개 있으면 전용 reader는 문서 순서대로 보고합니다. 다만 `sheetData` 앞의 요소는 `sheetData`가 시작될 때 파싱하므로, 그 부분의 구문 오류가 더 앞에 있는 값 오류보다 먼저 발견됩니다. serde 경로는 `sheetData`를 그 끝에서, 워크시트의 나머지를 마지막에 파싱하므로 여러 오류 가운데 다른 것을 보고할 수 있습니다. 이 경로에서는 타입 요소 한도 오류의 observed 값도 다를 수 있습니다.

#### 건너뛴 XML 이벤트 한도

quick-xml의 serde 역직렬화기는 잠시 미뤄 두어야 하는 XML 이벤트를 버퍼에 담습니다. 예를 들어 어떤 요소의 목록이 시작된 뒤에 나오는 그 요소의 다른 자식이 그렇습니다. SheetKit은 이 버퍼를 범위마다 제한합니다. 워크시트에는 두 범위가 있습니다. 행 수 제한을 적용한 뒤의 `sheetData`, 그리고 `sheetData`를 빈 요소로 바꾼 나머지 워크시트입니다. shared strings part와 그 밖의 타입 part는 각각 하나의 범위입니다.

시작 태그, 끝 태그, 텍스트가 이벤트로 세어지며, 공백 텍스트, 주석, 처리 명령은 세지 않습니다. 한 요소 안에서 목록 필드의 첫 항목을 읽은 뒤에는, 그 목록의 항목이 아닌 이후 자식을 요소가 끝날 때까지 모두 미뤄 두며, 요소가 끝나면 버퍼가 다시 줄어듭니다. 이미 한도만큼 찬 버퍼에 이벤트를 더 넣으려 하면 `deserializer buffered 4194304 events, limit exceeded` 오류(끝에 [안내 문구](./guide/trust-levels.md#제한-오류의-안내-문구)가 붙습니다)가 납니다. 한도는 untrusted 워크북에서 4,194,304개이고 trusted 워크북에는 없습니다.

모든 읽기 경로가 정확히 같은 방식으로 세므로, 같은 문서는 전용 reader와 serde 경로에서 똑같이 통과하거나 실패합니다. `sheetData`가 별도 범위이므로, 큰 `sheetData` 앞에 `conditionalFormatting`이 있는 워크시트도 이제 열립니다. 이전에는 문서 전체를 한 번에 파싱하면서 `sheetData`의 모든 이벤트를 미뤄 두었습니다.

### 워크시트 쓰기

저장할 때 `sheetData`는 직접 씁니다. 행과 셀을 버퍼에 서식화하고, 버퍼가 커지면 ZIP entry로 내보냅니다. 그 밖의 워크시트 요소와 서식 있는 인라인 텍스트가 든 셀은 quick-xml의 serializer로 스키마 순서에 따라 필드마다 씁니다. 직접 쓴 결과는 같은 모델을 quick-xml의 serializer로 쓴 결과와 정확히 같으며, differential test와 fuzz target이 이를 바이트 단위로 확인합니다.

`sheetData`의 문자는 한 번에 처리합니다. 값을 escape하고, XML 1.0에 담을 수 없는 문자는 쓰는 동안 제거합니다. 다른 요소의 직렬화 결과는 이전과 같이 저장 시 문자 필터를 거칩니다. part 크기 제한은 바이트를 쓰는 동안 검사하므로, 너무 큰 워크시트는 제한에 이른 시점에 멈춥니다. trusted 제한에서 ZIP32 범위를 넘어선 part는 ZIP64로 다시 씁니다. StreamWriter는 자체 행 형식을 유지합니다.

### 암호화 package

암호화 저장과 열기는 Agile과 Standard 복호화, Agile 암호화를 하나의 스트림 구현으로 처리합니다. trusted 워크북을 저장할 때는 암호화하지 않은 package를 임시 파일(작으면 메모리)에 쓰고, 4 KiB 단위로 암호화해 대상 위치의 임시 파일에 쓴 뒤, 그 둘레에 compound file 컨테이너를 쓰고 마지막으로 암호화 정보와 HMAC을 채웁니다. trusted 워크북을 열 때는 256 MiB까지 메모리에, 그보다 크면 임시 파일에 복호화합니다. Agile package는 암호화된 stream 전체에 대한 HMAC을 평문을 파싱하기 전에 검증합니다. untrusted 워크북도 같은 코드를 쓰지만, 유한한 제한 안에서 메모리 버퍼만 사용합니다.

### 수식 범위 읽기

범위를 읽을 때는 먼저 범위 넓이로 수식 제한의 사용량을 셉니다. 빈 셀을 포함해 셀마다 `operation_range_cells` 1과 `per_formula_read_bytes`의 `CellValue` 한 칸입니다. 그런 다음 `CellDataProvider`의 `occupied_cells`로 범위 안의 값이 있는 셀을 요청합니다. 워크북의 provider는 정렬된 행과 셀을 이진 탐색해 답합니다. 작은 범위는 목록을 만들지 않고 한 칸씩 읽습니다. 값은 함수가 고른 sink로 갑니다. 조건 함수와 조회 함수는 sparse view, `SUM` 계열 함수는 숫자 목록, `COUNT`는 counter, 하나의 값이 필요한 자리는 그 셀 하나를 받습니다.

provider 계약에 따라 목록에 없는 위치는 빈 값으로 읽히고 수식을 담지 않으므로, 그 위치를 건너뛰어도 모든 칸을 읽을 때와 결과가 같습니다. 사용량은 두 경우 모두 셀을 읽기 전에 셉니다. 따라서 결과와 오류는 모든 칸을 읽을 때와 같으며, differential test가 여러 제한 조합에서 dense 참조 구현과 비교해 이를 확인합니다.

## 데이터 흐름

### .xlsx 파일 읽기

```mermaid
flowchart TD
  file[".xlsx 파일 (ZIP 아카이브)"] --> archive["zip::ZipArchive::new(reader)"]
  archive --> iterate["알려진 XML 파트 경로 순회<br/>(예: xl/workbook.xml, xl/worksheets/sheet1.xml)"]
  iterate --> raw["zip_archive.by_name(path)<br/>raw XML bytes"]
  raw --> parse["quick_xml::de::from_str() 또는 수동 Reader<br/>sheetkit-xml typed struct"]
  parse --> wb["Workbook 상태 조립<br/>(sheets, styles, SST, relationships, drawings, charts)"]
```

### 데이터 조작

```mermaid
flowchart TD
  call["사용자 코드에서 Workbook API 호출<br/>wb.set_cell_value('Sheet1', 'A1', CellValue::String('Hello'))"] --> locate["Workbook이 대상 워크시트 해석<br/>(시트 이름에서 인덱스)"]
  locate --> sst["SST.get_or_insert('Hello')<br/>O(1)으로 문자열 인덱스 반환"]
  sst --> update["워크시트 row/cell 상태를<br/>SST 인덱스 참조로 갱신"]
```

### .xlsx 파일 쓰기

```mermaid
flowchart TD
  save["Workbook.save_as('output.xlsx')"] --> parts["각 XML 파트 순회"]
  parts --> serialize["quick_xml::se::to_string() 또는 수동 Writer<br/>XML 직렬화 후 선언문 추가"]
  serialize --> write["zip::ZipWriter::start_file(path, options)<br/>writer.write_all(xml_bytes)"]
  write --> finish["zip::ZipWriter::finish()<br/>.xlsx 파일 생성"]
```

## 테스트 전략

- **단위 테스트**: `#[cfg(test)]` 인라인 테스트 블록을 사용하여 모듈과 함께 배치됩니다. 각 모듈은 자체 기능을 독립적으로 테스트합니다.
- **Rust 테스트 규모**: 현재 워크스페이스 기준으로 `sheetkit-core`, `sheetkit-xml`, facade/integration crate를 합쳐 2,000개 이상의 Rust 테스트가 실행됩니다.
- **Node.js 테스트 구조**: Vitest 스위트는 `packages/sheetkit/__test__/` 아래 여러 파일로 구성됩니다 (예: `index.spec.ts`, `image-formats.spec.ts`, `sparkline.spec.ts`, `vml-comments.spec.ts`, `defined-names-sheet-protection.spec.ts`, `open-options-defaults.spec.ts`, `api-behavior.spec.ts`, `vba.spec.ts`).
- **Node.js 테스트 규모**: 현재 Node.js 테스트 스위트는 540개 테스트를 실행합니다.
- **벤치마크 기준 문서**: 성능 관련 설명은 `benchmarks/rust/RESULTS.md`, `benchmarks/rust-comparison/RESULTS.md`, `benchmarks/node/RESULTS.md`의 최신 수치와 함께 관리해야 합니다.
- **테스트 출력 파일**: 테스트 중 생성된 `.xlsx` 파일은 저장소를 깨끗하게 유지하기 위해 gitignore 처리됩니다.

## Buffer 기반 FFI 전송

### 문제

Node.js 바인딩을 통해 50,000행 x 20열 시트를 읽을 때, 기존 `getRows()` 구현은 1,000,000개 이상의 개별 `JsRowCell` napi 객체를 생성했습니다. 각 객체 생성은 Rust/JS FFI 경계를 넘고 V8 힙 메모리를 할당합니다. 메모리에 남아 있는 Rust 측 워크북 데이터와 합치면, 실제 셀 데이터는 약 50MB에 불과한 시나리오에서 약 400MB의 메모리를 사용하게 됩니다.

근본 원인은 napi 객체 생성이 확장되지 않는다는 것입니다: 오버헤드는 데이터 크기가 아닌 셀 수에 비례합니다. 100만 셀 시트의 경우, napi 오버헤드만으로 200MB 이상의 V8 힙 할당이 발생하고, 셀 참조, 타입 문자열, 값 문자열에 대한 300만 건 이상의 개별 힙 할당으로 인해 Rust 측 시스템 할당자 오버헤드가 약 72MB 추가됩니다.

### 해결 방법

SheetKit은 Buffer 기반 FFI 전송 전략을 사용합니다. 셀 하나마다 JS 객체를 생성하는 대신, Rust 측에서 시트의 전체 셀 데이터를 단일 압축 바이너리 `Buffer`로 직렬화합니다. 이 Buffer는 한 번의 호출로 FFI 경계를 넘습니다. JavaScript 측에서는 코덱 레이어가 Buffer를 호출자가 필요로 하는 형태로 디코딩합니다.

```mermaid
flowchart TD
  rust["Rust Workbook (native)"] --> encode["sheet_to_raw_buffer()<br/>셀 데이터를 바이너리로 직렬화"]
  encode --> buffer["Buffer (단일 FFI 전송)"]
  buffer --> js["JS Workbook wrapper"]
  js --> rows["getRows()<br/>Buffer를 JsRowData[]로 디코딩 (하위 호환)"]
  js --> raw["getRowsBuffer()<br/>고급 사용을 위한 raw Buffer 반환"]
  js --> sheetdata["SheetData class<br/>Buffer 기반 O(1) 임의 접근"]
```

결정 규칙은 단순합니다: payload가 셀 수에 비례하여 증가하면 Buffer 전송을 사용합니다. payload가 고정 크기이거나 작은 경우 (단일 셀 값, 스타일 설정, 시트 속성)에는 직접 napi 호출을 사용합니다.

### 바이너리 Buffer 형식

모든 다중 바이트 값은 리틀 엔디안입니다. Buffer는 네 개의 섹션으로 구성됩니다.

**헤더** (16바이트):

| offset | 크기 | 필드 | 설명 |
| -------- | ------ | ------ | ------ |
| 0 | 4 | magic | `0x534B5244` ("SKRD") |
| 4 | 2 | version | 프로토콜 버전 (현재 1) |
| 6 | 4 | row_count | Buffer 내 행 수 |
| 10 | 2 | col_count | 열 수 (경계 사각형 너비) |
| 12 | 4 | flags | 비트 0: sparse 플래그. 비트 16-31: min_col offset |

**행 인덱스** (row_count * 8바이트):

각 행 항목은 8바이트입니다: `u32` 행 번호와 `u32` 셀 데이터 섹션 내 바이트 offset. 빈 행은 센티넬 offset `0xFFFFFFFF`를 사용합니다.

**문자열 테이블**:

| 필드 | 크기 | 설명 |
| ------ | ------ | ------ |
| count | 4 | 문자열 수 |
| blob_size | 4 | UTF-8 blob의 총 크기 (바이트) |
| offsets | count * 4 | blob 내 각 문자열의 바이트 offset |
| blob | blob_size | 연결된 UTF-8 문자열 데이터 |

문자열은 셀 payload에서 인덱스로 참조됩니다. JavaScript 측에서는 `TextDecoder`를 사용하여 Buffer에서 직접 UTF-8 슬라이스를 복사 없이 디코딩합니다.

**셀 데이터**:

각 셀은 1바이트 타입 태그와 8바이트 payload로 인코딩됩니다. 타입 태그는 다음과 같습니다:

| 태그 | 타입 | payload |
| ------ | ------ | ---------- |
| 0x00 | Empty | 미사용 (8바이트 0) |
| 0x01 | Number | f64 IEEE 754 |
| 0x02 | String | u32 문자열 테이블 인덱스 + 4바이트 패딩 |
| 0x03 | Bool | u8 (0 또는 1) + 7바이트 패딩 |
| 0x04 | Date | f64 Excel 시리얼 넘버 |
| 0x05 | Error | u32 문자열 테이블 인덱스 + 4바이트 패딩 |
| 0x06 | Formula | u32 문자열 테이블 인덱스 (캐시된 표시 값) + 4바이트 패딩 |
| 0x07 | RichString | u32 문자열 테이블 인덱스 (일반 텍스트) + 4바이트 패딩 |

셀당 9바이트 고정 스트라이드는 dense 모드에서 O(1) 임의 접근을 가능하게 합니다: (row, col) 위치의 셀 offset은 `cell_data_start + row_offset + col * 9`입니다.

### Dense와 Sparse 레이아웃

레이아웃은 traversal 모드가 정합니다. 기본값은 sparse이고, dense는 `mode: 'dense'`(Rust: `TraversalMode::Dense`)로 요청합니다.

- **Sparse 레이아웃**(기본값): 각 행은 `u16` 셀 수와 가변 길이 항목을 저장합니다. 각 항목은 11바이트입니다: `u16` 열 인덱스 + `u8` 타입 + 8바이트 payload. 비어 있지 않은 셀만 저장하므로 멀리 떨어진 셀 몇 개 때문에 버퍼가 커지지 않습니다.

- **Dense 레이아웃**: 셀 데이터 섹션은 `row_count * col_count * 9` 바이트의 평면 그리드입니다. 빈 셀을 포함하여 경계 사각형의 모든 위치에 9바이트 슬롯이 있습니다. 이를 통해 O(1) 직접 offset 주소 지정이 가능합니다: `offset = row_index_offset + col * 9`.

sparse 플래그는 헤더의 flags 필드 비트 0에 인코딩됩니다. JavaScript 디코더는 이 플래그를 읽고 디코딩 전략을 전환합니다.

### 인라인 문자열 형식 (v2)

`getRowsBufferV2`와 Node.js 행 읽기 API(`getRows`, `getRowsRaw`, `getRowsIterator`, `toJSON`, `toCSV`, `toHTML`)는 기본 sparse 모드에서 magic `0x534B5232`("SKR2")를 쓰는 두 번째 레이아웃을 사용합니다. 이 레이아웃은 항상 sparse이며 문자열 테이블이 없습니다. 각 셀은 `u16` 열 + `u8` 타입 + 가변 길이 payload로 구성되고, 문자열, 오류, 수식, rich string 셀은 `u32` 길이와 UTF-8 바이트를 인라인으로 저장합니다.

기본값에서는 모든 문자열을 셀마다 인라인으로 저장하며 헤더 버전은 2입니다. 문자열 참조를 켜면(Node.js `stringReferences: true`, Rust `TraversalOptions::with_string_references(true)`) 반복되는 shared string은 첫 번째 셀에만 인라인으로 저장됩니다. 같은 shared string 인덱스를 가진 이후 셀은 타입 `0x08`과 `u32` payload를 사용합니다. 이 payload는 텍스트를 담은 앞쪽 `0x02` 또는 `0x07` 셀 레코드의 셀 데이터 섹션 내 offset입니다. 참조하는 셀은 그 레코드의 타입과 텍스트를 가지며, 디코더는 텍스트를 한 번만 디코딩하여 재사용합니다. 참조가 하나 이상 있는 버퍼의 헤더 버전은 3입니다. 옵션을 켜도 반복되는 문자열이 없으면 버전 2로 저장되므로 바이트가 바뀌지 않습니다. 디코더는 버전 2 버퍼의 타입 `0x08`과, 앞쪽 문자열 레코드를 가리키지 않는 참조를 거부합니다. SheetKit 1.0의 디코더는 버전 3 버퍼를 거부합니다.

Node.js 행 읽기 API는 SheetKit 자체 디코더를 쓰므로 내부적으로 항상 문자열 참조를 켭니다. `getRowsBufferV2`를 직접 호출하면 옵션을 지정하지 않는 한 버전 2 버퍼를 받습니다.

### 내부 최적화

Rust XML 레이어의 세 가지 최적화가 Buffer 직렬화 이전의 파싱 단계에서 메모리 할당을 줄입니다.

**CellTypeTag enum**: `<c>` 요소의 XML `t` 속성 (셀 타입을 나타냄: `s`는 공유 문자열, `n`은 숫자, `b`는 불리언 등)은 이전에 `Option<String>`으로 저장되었습니다. 이는 모든 셀마다 힙 `String`을 할당했습니다. 현재는 `None`, `SharedString`, `Number`, `Boolean`, `Error`, `Str`, `Date`, `InlineString` variant를 가진 1바이트 `CellTypeTag` enum입니다. 100만 셀 기준 약 24MB의 힙 할당을 제거합니다.

**CompactCellRef**: `<c>` 요소의 XML `r` 속성 (셀 참조, 예: "A1", "B2", "AA100")은 이전에 힙 할당 `String`이었습니다. 현재는 `[u8; 10]` 인라인 바이트 배열과 `u8` 길이 필드를 포함하는 `CompactCellRef` 구조체입니다. 셀 참조는 10자를 초과하지 않으므로 (최대값은 "XFD1048576"로 10바이트), 전체가 스택이나 `Cell` 구조체 내부에 인라인으로 위치하여, 100만 셀당 약 28MB의 힙 할당을 제거합니다.

**u32 열 번호**: `get_rows()` 내부 경로는 이전에 Rust 레이어 내에서 열 번호를 열 이름 문자열로 변환했습니다 (예: 1을 "A"로, 27을 "AA"로). 셀마다 `String`을 할당했습니다. 현재 열 번호는 내부적으로 `u32` 값으로 반환되며, 이름 변환은 필요한 경우에만 JavaScript 디코더에서 수행됩니다. 이를 통해 100만 셀당 약 5MB의 문자열 할당을 제거합니다.
