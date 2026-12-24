SheetKit 아키텍처
=================

개요
----

SheetKit은 Excel(`.xlsx`) 파일을 읽고 쓰는 Rust 및 TypeScript용 SpreadsheetML
라이브러리입니다. `.xlsx` 파일은 여러 XML 파트를 담은 OOXML(Office Open XML)
ZIP 아카이브입니다. SheetKit은 아카이브를 읽어 XML 파트를 타입이 지정된 Rust
구조체로 파싱하고, 워크북을 읽고 편집하기 위한 공통 API를 제공하며, 저장 시
유효한 `.xlsx` 파일로 다시 기록합니다.


크레이트 구조
-------------

워크스페이스는 `crates/`와 `packages/` 아래에서 XML 스키마 정의, 핵심 워크북
로직, Rust 파사드 크레이트, JavaScript/WebAssembly 바인딩을 분리하여 관리합니다.

~~~~ mermaid
flowchart TD
  workspace["SheetKit 워크스페이스"]
  workspace --> crates["crates/"]
  crates --> xml["sheetkit-xml<br/>XML 스키마 타입 및 직접 I/O"]
  crates --> core["sheetkit-core<br/>비즈니스 로직"]
  crates --> facade["sheetkit<br/>공개 파사드(재내보내기)"]
  workspace --> packages["packages/"]
  packages --> node["sheetkit<br/>Node.js 바인딩(napi-rs)"]
  packages --> wasmpkg["wasm<br/>바인딩의 WebAssembly 빌드"]
  packages --> browserpkg["browser<br/>브라우저 패키지(공유 래퍼)"]
~~~~

### sheetkit-xml

`sheetkit-xml`은 31개 모듈에 걸쳐 저수준 XML 스키마 구조체와 직접 스트리밍
리더/라이터를 제공합니다. 주요 OOXML 파트와 XML 보조 모듈은 다음과 같습니다.

| 모듈                                                                                                                           | 역할                                                                                    |
| ------------------------------------------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------- |
| `worksheet.rs`                                                                                                                 | 워크시트 모델(`sheetData`, 병합 셀, 조건부 서식, 데이터 유효성 검사)                    |
| `sheet_reader.rs`, `sheet_writer.rs`                                                                                           | 이벤트 기반 직접 워크시트 리더 및 직접 `sheetData` 라이터                               |
| `shared_strings.rs`, `sst_reader.rs`, `sst_writer.rs`                                                                          | 공유 문자열 테이블(SST) 스키마 및 스트리밍 리더/라이터 보조 모듈                        |
| `styles.rs`                                                                                                                    | 스타일시트(글꼴, 채우기, 테두리, 숫자 서식, XF 및 DXF 레코드)                           |
| `workbook.rs`                                                                                                                  | 워크북(`xl/workbook.xml`: 시트, 정의된 이름, 계산 속성, 피벗 캐시)                      |
| `content_types.rs`, `relationships.rs`                                                                                         | 패키지 매니페스트(`[Content_Types].xml`) 및 `.rels` 관계 파일                           |
| `chart.rs`, `drawing.rs`, `theme.rs`                                                                                           | DrawingML 차트, 고정 위치(앵커), 도형, 이미지 참조, 테마 색상                           |
| `comments.rs`, `threaded_comment.rs`, `doc_props.rs`                                                                           | 기존 셀 메모, 스레드 댓글, Core/App/Custom 문서 속성                                    |
| `pivot_table.rs`, `pivot_cache.rs`, `table.rs`, `slicer.rs`, `sparkline.rs`, `control.rs`                                      | 피벗 테이블, 피벗 캐시, 테이블, 슬라이서, 스파크라인, 양식 컨트롤                       |
| `raw.rs`, `worksheet_capture.rs`                                                                                               | 범용 XML 조각, 보관된 파트 텍스트, 모델에 없는 워크시트 내용 수집                       |
| `namespaces.rs`, `namespace_resolver.rs`, `element_budget.rs`, `serde_emulation.rs`, `boolean.rs`, `cell_ref.rs`, `xstring.rs` | OOXML 네임스페이스 상수, 건너뛴 이벤트 한도, XML 정규화, 셀 참조 파싱, 문자열 보조 함수 |

대부분의 스키마 구조체는 XML 요소와 속성 매핑을 위해 `quick-xml` 속성과 함께
`serde::Deserialize` 및 `serde::Serialize` 파생 매크로를 사용하며, 성능이
중요하거나 네임스페이스 처리가 까다로운 경로는 수동 `quick-xml` 리더와 라이터를
사용합니다.

### sheetkit-core

모든 스프레드시트 로직은 `sheetkit-core`에 있으며, 6개의 모듈
디렉터리(`workbook/`, `formula/`, `numfmt/`, `crypt/`, `output/`, `utils/`)와
46개의 최상위 `.rs` 모듈로 구성됩니다. 중심이 되는 `Workbook` 타입은
`workbook/` 디렉터리에 구현되어 있습니다.

다음 표는 모듈 디렉터리와 주요 모듈 그룹을 요약한 것입니다.

| 모듈 / 디렉터리                                                                                                                                              | 역할                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------ | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `workbook/`                                                                                                                                                  | `Workbook` 상태, 패키지 I/O(`io.rs`와 `io/open/`, `io/save/`), `open_options.rs`, 리소스 한도(`budget.rs`), 지연 보조 파트 로드(`aux_parts.rs`), 패키지 소스 추적(`source.rs`, `package_reader.rs`), 시트 및 구조 편집(`sheet_ops/`), 참조 순회(`ref_holders/`), 드로잉 문서(`drawing_doc.rs`), 차트 참조(`raw_chart.rs`), `data/`(계산, 속성, 피벗, 슬라이서, 스파크라인), `features/`(메모, 링크, 레이아웃, 이름, 보호, 테이블, 규칙, 컨트롤) |
| `cell.rs`, `date_serial.rs`, `cell_ref_shift.rs`, `sst.rs`                                                                                                   | `CellValue` 열거형, `jiff::civil::Date`/`DateTime` 경계를 포함한 Excel 날짜 시리얼 번호 연산, 셀 참조 이동, `HashMap` 기반 O(1) SST 중복 제거                                                                                                                                                                                                                                                                                                   |
| `sheet.rs`, `row.rs`, `col.rs`, `merge.rs`, `workbook_paths.rs`                                                                                              | 시트 관리, 행/열 연산 및 반복자, 병합 셀 범위, OOXML 파트 경로 해석                                                                                                                                                                                                                                                                                                                                                                             |
| `style.rs`, `color.rs`, `numfmt.rs`(`numfmt/` 포함), `rich_text.rs`, `theme.rs`, `conditional.rs`                                                            | 자동 XF 중복 제거를 포함한 스타일 시스템, 색상 파싱, 숫자 서식 토크나이저와 렌더러, 서식 있는 텍스트 런, 테마 색상, DXF 레코드를 사용하는 17가지 조건부 서식 규칙                                                                                                                                                                                                                                                                               |
| `chart.rs`, `image.rs`, `shape.rs`, `sparkline.rs`, `slicer.rs`, `control.rs`                                                                                | 57가지 차트 유형, DrawingML 고정 위치를 사용하는 11가지 이미지 형식, 도형, 스파크라인, 슬라이서, 양식 컨트롤                                                                                                                                                                                                                                                                                                                                    |
| `comment.rs`, `threaded_comment.rs`, `vml.rs`, `table.rs`, `validation.rs`, `hyperlink.rs`, `defined_names.rs`, `doc_props.rs`, `page_layout.rs`, `pivot.rs` | VML 기반 기존 메모, 스레드 댓글, 테이블 및 자동 필터, 데이터 유효성 검사, 하이퍼링크, 정의된 이름, 문서 속성, 페이지 레이아웃, 피벗 테이블                                                                                                                                                                                                                                                                                                      |
| `stream.rs`, `stream_reader.rs`, `raw_transfer.rs`, `raw_transfer_v2.rs`, `raw_transfer_common.rs`, `raw_transfer_write.rs`, `traversal.rs`, `render.rs`     | 순방향 `StreamWriter`, 제한된 메모리로 동작하는 `SheetStreamReader`, 시트 스캔 코드를 공유하는 바이너리 FFI 버퍼 코덱(SKRD v1 및 SKR2 v2/v3), 시트 순회 제한, SVG 렌더링                                                                                                                                                                                                                                                                        |
| `protection.rs`, `crypt/`, `cfb_util.rs`, `vba.rs`, `trust.rs`, `resource.rs`, `save.rs`, `error.rs`                                                         | 워크북/시트 보호, Agile/Standard 암호화(`encryption` 기능 활성화 시 `crypt/`), 복합 파일 검사, VBA 추출, 신뢰 수준 프로필, `ResourceLimitError` 검사, 저장 옵션/제한, `Error` 열거형                                                                                                                                                                                                                                                            |
| `output/`, `utils/`                                                                                                                                          | CSV 내보내기(`output/csv.rs`), 출력 한도(`output/budget.rs`), 셀 참조 보조 함수(`utils/cell_ref.rs`), 십진수 반올림(`utils/decimal.rs`), 텍스트 길이 제한(`utils/text_limits.rs`), 공유 상수, XML 문자 필터링(`utils/xml_output.rs`)                                                                                                                                                                                                            |

`formula/` 디렉터리는 다음 모듈들에 걸쳐 수식 파싱, 사용량 제한, 계산을
구현합니다.

| 파일 / 디렉터리                      | 역할                                                                                                                                             |
| ------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------ |
| `parser.rs`                          | AST를 생성하는 `nom` 기반 수식 파서(네이티브 재귀 대신 명시적인 힙 스택으로 중첩 식 처리)                                                        |
| `ast.rs`                             | AST 노드 타입(`BinaryOp`, `UnaryOp`, `FunctionCall`, `CellRef`, `RangeRef`, `Literal` 등)                                                        |
| `eval.rs`                            | `CellDataProvider` 트레이트를 사용하는 수식 계산기(`calculate_all()`은 의존성 그래프를 구축해 Kahn 알고리즘으로 위상 정렬 순서대로 계산)         |
| `value.rs`                           | 배열 값, 그리고 수식이 범위를 읽는 두 방식(셀 하나 또는 모든 요소)                                                                               |
| `names.rs`                           | 정의된 이름, 테이블, 여러 시트에 걸친 참조                                                                                                       |
| `stored_names.rs`                    | 호출자가 쓰는 수식을 `_xlfn.` 접두사처럼 Excel이 저장하는 형태로 변환                                                                            |
| `shared.rs`                          | 공유 수식: 시트에 있는 그룹의 인덱스, 각 멤버의 텍스트, 일반 수식으로의 변환                                                                     |
| `budget.rs`, `range_differential.rs` | 수식 범위 읽기 한도 및 희소/밀집 계산 결과를 비교하는 차분 테스트                                                                                |
| `functions/`                         | 함수마다 하나씩 있는 테이블 항목(`table.rs`와 함수군별 `lookup`)과 함수 본문: 480개 함수. 테이블 항목은 각 인수가 범위와 배열을 받는 방식을 지정 |

### sheetkit(파사드)

`sheetkit`은 공개 파사드 크레이트입니다. `lib.rs`는 `sheetkit-core`에서
지원하는 타입과 함수를 이름으로 지정해 재내보냅니다. `sheetkit-core`와
`sheetkit-xml`의 그 밖의 항목은 이 문서에서 언급하지 않는 한 내부용입니다.

### sheetkit-node (packages/sheetkit)

Node.js 바인딩은 `compat-mode` 없는 napi-rs v3을 사용하며, Rust 네이티브
내보내기와 TypeScript 래퍼를 함께 제공합니다.

 -  **`src/`(`lib.rs`, `conversions.rs`, `error.rs`, `stream.rs`,
    `types.rs`)**: Rust 바인딩 구현입니다. `#[napi]` `Workbook` 클래스는
    `sheetkit_core::workbook::Workbook`을 `inner` 필드로 감싸 메서드를
    위임하고, 보조 모듈들은 `#[napi(object)]` 구조체, `Either` 다형 값,
    `JsStreamWriter`, `ResourceLimitError` 매핑을 처리합니다.
 -  **`binding.js` / `binding.d.ts`**: `napi build --esm`으로 생성되는 저수준
    네이티브 애드온 내보내기입니다.
 -  **`index.ts`**: 네이티브 바인딩에 위임하고 공개 TypeScript 타입을
    재내보내는 공개 `Workbook` 래퍼 클래스입니다.
 -  **`buffer-codec.ts`**: Rust에서 JavaScript로 시트 셀 데이터를 전송하기 위한
    바이너리 버퍼 디코더입니다.
 -  **`sheet-data.ts`**: 바이너리 셀 버퍼 위에서 지연 접근 및 복사 없는 조회를
    제공하는 `SheetData` 클래스입니다.
 -  **`open-options.ts`**: 공개 `OpenOptions`를 바인딩 내부 표현으로
    정규화합니다.
 -  **`export-json.ts`, `export-csv.ts`, `export-html.ts`, `export-common.ts`,
    `import-json.ts`, `column-names.ts`**: `toJSON`, `toCSV`, `toHTML`,
    `fromJSON`의 구현 코드입니다. 이 모듈들은 내부용입니다.
 -  **`platform.ts`**: 런타임별 호출(UTF-8 길이 계산과 디코딩, 복사 없는 바이트
    뷰, `Proxy` 감지, 어설션)을 `Buffer`, `node:buffer`, `node:util/types`,
    `node:assert`로 연결하는 플랫폼 경계 모듈입니다.
 -  **생성된 빌드 산출물**: 컴파일된 `.js`와 `.d.ts` 파일은 gitignore 대상이며
    `tsdown`이 생성합니다.

### 브라우저 패키지 (packages/wasm, packages/browser)

브라우저 빌드는 별도의 두 번째 바인딩을 유지하지 않고 `@sheetkit/node`의 양쪽
구성을 그대로 재사용합니다. 하나의 Rust 바인딩 크레이트와 하나의 TypeScript
래퍼 소스에서 세 개의 npm 패키지가 생성됩니다.

~~~~ mermaid
flowchart LR
  crate["packages/sheetkit/src<br/>바인딩 크레이트 sheetkit-node"]
  wrapper["packages/sheetkit<br/>index.ts, buffer-codec.ts,<br/>sheet-data.ts, open-options.ts"]
  crate -->|"napi build"| native["네이티브 애드온<br/>binding.js, binding.d.ts"]
  crate -->|"cargo build --target wasm32-wasip1"| wasm["@sheetkit/wasm<br/>sheetkit.wasm, emnapi loader"]
  wrapper -->|"platform.ts(Node.js)와 결합"| node["@sheetkit/node"]
  native --> node
  wrapper -->|"복사 후 src/platform.ts(웹)와 결합"| browser["@sheetkit/browser"]
  wasm --> browser
~~~~

 -  **`@sheetkit/wasm`**: 다섯 부분으로 구성되어 WebAssembly 모듈을 빌드하고
    보호합니다.
     -  **빌드(`scripts/build-wasm.ts`)**: `sheetkit-node` 크레이트를
        `wasm32-wasip1` 대상 release 모드로 빌드하고 emnapi의 스레드 없는 WASI
        아카이브를 링크한 뒤 결과를 `dist/sheetkit.wasm`으로 복사합니다.
        `dist/binding.d.ts`는 네이티브 `binding.d.ts`에서 `Buffer`를
        `Uint8Array`로 치환해 생성합니다. `dist/binding.d.ts`가 `napi build`
        결과물에 의존하므로 `@sheetkit/wasm`은 `@sheetkit/node`를
        devDependency로 두며, `pnpm -r build`는 `@sheetkit/node`,
        `@sheetkit/wasm`, `@sheetkit/browser`, `examples/web` 순서로 빌드합니다.
     -  **인스턴스화(`loader.ts`)**: 64 MiB에서 최대 4 GiB까지 확장되는 선형
        메모리, 지정된 파일 시스템(기본값은 새 메모리 내 파일 시스템) 위의 WASI
        환경, `TZ` 환경 변수로 전달한 호스트 시간대를 붙여 워커 스레드 없이
        emnapi로 모듈을 인스턴스화합니다.
     -  **열기 플래그 변환(`open-flags.ts`, `override.ts`)**: `open-flags.ts`는
        WASI가 `openSync`에 전달하는 열기 플래그를 대상 파일 시스템이 받는
        값으로 변환하고, `override.ts`는 변환된 `openSync`를 제공하는 파일
        시스템 뷰를 구성합니다.
     -  **트랩 래치(`guard.ts`)**: 모든 생성자, 메서드, 접근자, 정적 멤버를
        감싸 한 번 트랩이 발생하면 이후 모든 호출에서 오류를 던지도록 막습니다.
        로더는 emnapi가 직접 호출하는 모듈의 함수 테이블, 내보내기, 예약 콜백도
        감싸므로, 종료자(finalizer)가 트랩이 발생한 모듈에 진입하지 않고 종료자
        내부의 트랩도 인스턴스를 잠급니다. 모듈이 단일 스레드로 동작하므로
        `guard.ts`는 Promise를 반환하는 메서드를 동기 메서드를 호출하는 형태로
        대체합니다.
     -  **패키지 진입점**: 최상위 `await`로 기본 인스턴스를 로드하며, 로드 전
        `configure`로 옵션을 설정하고 `files`로 파일 시스템에 접근할 수
        있습니다.
 -  **`@sheetkit/browser`**: `scripts/copy-wrapper.ts`가 `packages/sheetkit`의
    `index.ts`와 `platform.ts`를 제외한 나머지 래퍼 모듈을 `src/`로 복사하고
    `./binding.js` 임포트를 `@sheetkit/wasm`으로 바꿉니다. `src/platform.ts`는
    웹 API(`TextDecoder`, `Uint8Array`)로 플랫폼 경계 모듈을 구현하며,
    브라우저는 프록시를 검사할 수 없으므로 `isProxy`는 항상 `false`를
    반환합니다. TypeScript 선언 일치 여부는
    `packages/sheetkit/__test__/declarations/consumer.ts`를 브라우저 선언
    파일에 대해 컴파일하여(`typecheck:declarations`) 검증합니다.

`sheetkit-core`는 `wasm32-wasip1` 대상으로 컴파일되지만, 해당 대상에서는
`std::env::temp_dir`가 패닉을 일으키므로 임시 파일 스풀이 필요한 작업에서
트랩이 발생합니다. 바인딩은 모듈 로드 시 한 번 `TMPDIR`(없으면 `/tmp`)로
`tempfile::env::override_temp_dir`를 호출합니다. WASI를 직접 대상으로 하는 Rust
프로그램도 스풀이 일어나는 첫 작업 전에 동일한 호출을 수행해야 합니다.

WebAssembly에서 네이티브 재귀는 모듈이 크기를 조절할 수 없는 JavaScript 엔진의
호출 스택 위에서 실행됩니다. 수식 파서와 연산자 체인 계산은 모든 대상에서
반복문으로 동작하며, `target_family = "wasm"`에서는 계산기가 재귀 프레임에
진입할 때마다 가중치를 합산해(`formula/eval.rs`의 `NATIVE_RECURSION_LIMIT`,
2,600) 스택을 소진하기 전에 `nesting_depth` 리소스 제한 오류로 실패합니다.
자세한 내용은
[알려진 제한 사항](./guide/known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)을
참고하세요.


핵심 설계 결정
--------------

### XML 처리

대부분의 XML 파트는 `quick-xml`과 함께 `serde` 파생 매크로로 처리됩니다. 다만
일부 OOXML 네임스페이스 접두사는 `serde`가 깔끔하게 매핑하지 못하므로 수동
`quick-xml` 리더와 라이터로 처리합니다.

 -  **DC 네임스페이스**(Core 문서 속성의 `dc:`, `dcterms:`, `cp:`)
 -  **`vt:` 네임스페이스**(Custom 문서 속성의 변형 타입)

직렬화된 각 XML 파트 앞에는 ZIP 아카이브에 쓰기 전에 선언문
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`을 수동으로 붙입니다.

### ZIP 아카이브 처리

`.xlsx` 아카이브의 읽기와 쓰기는 `zip` 크레이트가 담당하며, 모든 항목은
`SimpleFileOptions::default().compression_method(CompressionMethod::Deflated)`를
사용합니다.

`open()` 시 SheetKit은 `[Content_Types].xml`, `.rels` 파일, `xl/workbook.xml`,
`xl/styles.xml`, 선택적인 `xl/sharedStrings.xml`, `xl/theme/theme1.xml`을
읽습니다. 기본값인 `ReadMode::Lazy`와 `AuxParts::Deferred`에서는 선택된
워크시트를 처음 접근할 때까지 패키지 백업 상태로 유지하고 보조 파트는
`DeferredAuxParts`에 지연 보관합니다. `ReadMode::Eager`에서는 여는 시점에
선택된 워크시트를 즉시 파싱합니다.

`save()` 시에는 먼저 저장 계획(`io/save/plan.rs`)을 만듭니다. 워크시트, 스타일,
메모, 드로잉, 피벗 테이블 등 각 파트 계열이 자신의 파트를 계획에 추가합니다.
모든 파트 경로, 콘텐츠 타입, 관계를 저장 계획이 관리하므로 두 파트가 같은
경로를 차지할 수 없고, 존재하는 파트에 대해서만 관계를 기록하며, 같은 내용을 두
번 저장하면 같은 바이트가 나옵니다. 그런 다음 계획된 파트를 대상과 같은
디렉터리의 임시 파일에 쓰고 대상 파일 위로 원자적으로 이름을 바꿔 덮어씁니다.
변경되지 않은 파트는 원본 패키지에서 복사하고, 수정된 시트는 `sheet_writer`로,
스트리밍된 시트는 임시 파일의 행 바이트를 복사해 기록합니다. 파일과 디렉터리의
저장소 플러시는 `SaveOptions::durable`을 설정한 경우에만 수행합니다.

### 모델에 없는 내용 유지

타입 모델은 OOXML 스키마의 일부만 다룹니다. 나머지는 다음 네 가지 방식으로
유지합니다.

 -  **XML 조각**(`sheetkit_xml::raw::XmlFragment`)은 요소 하나의 하위 트리를
    이름, 속성, 텍스트와 함께 저장합니다. 모델은 확장 목록처럼 해석하지 않는
    요소를 조각으로 보관합니다. 조각에 필요한 네임스페이스 접두사는 조각 자체에
    선언하므로 새 위치에서도 유효합니다. 조각은 최대 128단계까지 중첩할 수
    있으며 파싱 요소 제한에 포함됩니다.
 -  **파트 소스**(`raw::PartSource`)는 파싱한 모델과 함께 파트의 원본 텍스트를
    보관합니다. 저장할 때 모델을 원래 상태와 비교해 바뀐 것이 없으면 원본
    텍스트를 기록합니다.
 -  **워크시트 수집과 오버레이**: `worksheet_capture`는 워크시트 모델에 없는
    요소를 스키마 순서상의 위치와 함께 수집합니다. 저장할 때
    `WorksheetOverlay`는 시트에서 SheetKit이 다른 곳에서 관리하는 부분(메모
    드로잉, 테이블, 컨트롤, 확장 목록)만 교체합니다.
 -  **드로잉 문서**(`workbook/drawing_doc.rs`)는 모델에서 드로잉을 다시 만들지
    않습니다. `DrawingDoc`은 파트의 텍스트와 앵커 인덱스를 보관합니다. 편집은
    개별 구간을 삽입, 제거, 변경할 뿐 다른 바이트는 건드리지 않습니다.

### 참조와 구조 편집

행과 열을 삽입하거나 제거하고 시트 이름을 바꾸거나 시트를 삭제하면, 셀이나
시트를 가리키는 모든 곳이 바뀝니다. 이 위치들을 순회하는 코드는
`workbook/ref_holders.rs` 한 곳에 있으며 수식, 정의된 이름, 규칙, 링크, 메모,
드로잉, 차트, 양식 컨트롤, 조각으로 보관된 요소를 다룹니다. 각 작업은 참조마다
유지, 교체, 제거 중 무엇을 할지 답하는 visitor를 제공합니다. 순회는 두 번
실행됩니다. 처음에는 아무것도 바꾸지 않고 검사만 하고, 그다음에 결과를
적용하므로 편집이 실패해도 워크북은 바뀌지 않습니다. 셀 주소를 저장하는 위치를
새로 만들면 이 순회에 추가해야 합니다. 피벗 테이블과 개별 행, 셀, 규칙의 확장은
대상에 포함되지 않습니다.

### SharedStrings(SST)

`.xlsx` 파일에서 `xl/sharedStrings.xml`은 선택 사항이며, 파일이 없으면
`Sst::default()`로 초기화합니다. 런타임에 `SharedStringTable`은 O(1) 중복
제거를 위해 `HashMap<String, usize>`를 유지합니다. 문자열 셀 값을 설정할 때
이미 등록된 문자열이면 기존 인덱스를 반환하고, 없으면 삽입한 뒤 새 인덱스를
반환합니다.

### 스타일 중복 제거

`add_style()`이 호출되면 스타일 구성 요소(글꼴, 채우기, 테두리, 정렬, 숫자
서식, 보호)를 각각 기존 레코드와 대조하며, `Style`로 표현할 수 없는 속성도
비교합니다. 모든 구성 요소가 기존 XF(셀 서식) 레코드와 일치하면 중복 레코드를
만들지 않고 기존 인덱스를 반환하여 `styles.xml`을 간결하게 유지합니다.

### CellValue와 날짜 감지

`CellValue`는 `String`, `Number`, `Bool`, `Empty`, `Date`, `Formula`, `Error`
배리언트를 가진 열거형입니다.

읽기 시에는 기본적으로 날짜 서식 승격(`DateInterpretation::NumFmt`,
TypeScript에서는 `dateInterpretation: 'numFmt'`)이 활성화됩니다. 숫자
셀(`t="n"` 또는 타입 미지정)의 스타일이 내장 날짜 서식 ID(`14..=22`,
`45..=47`)나 날짜/시간 토큰이 포함된 사용자 지정 서식을 참조하면
`CellValue::Date(serial_number)`로 반환합니다. 시리얼은 모든 워크북에서
1900년부터 셉니다. 1904 워크북의 셀은 읽고 쓸 때 변환하며, 수식은 저장된
시리얼을 그대로 사용합니다.
`DateInterpretation::CellType`(`dateInterpretation: 'cellType'`)을 지정하면
숫자 셀은 서식과 무관하게 `CellValue::Number`로 유지되고 `t="d"` 셀만
`CellValue::Date`로 반환됩니다. Excel 날짜 시리얼 번호 연산은
`date_serial.rs`가 직접 처리하며, `jiff` civil 타입은 공개 Rust 변환
경계(`date_to_serial`, `datetime_to_serial`, `serial_to_date`,
`serial_to_datetime`)와 시간대 처리에 사용됩니다.

### 수식 시스템

수식 엔진은 파싱과 계산을 두 개의 독립적인 단계로 분리합니다.

1.  **파서**: 수식 문자열을 AST로 변환합니다. `nom` 콤비네이터로 리터럴, 참조,
    함수 이름을 읽고, 중첩된 괄호와 함수 호출은 네이티브 호출 스택 대신
    명시적인 힙 스택에 저장해 깊이 중첩되어도 스택이 늘어나지 않습니다.
2.  **계산기**: `CellDataProvider` 트레이트를 통해 AST를 계산하므로 계산기가
    워크북을 직접 참조(borrow)하지 않습니다. 워크북의 데이터 공급자는 정렬된
    행과 셀을 이진 탐색해 참조된 셀만 필요할 때 읽습니다. `calculate_all()`은
    계산된 값을 별도 맵에 모아 두었다가 계산이 끝난 뒤 기록하므로 워크북 전체를
    복제하지 않습니다.

`calculate_all()`은 모든 수식 셀의 방향 의존성 그래프를 구축하고 Kahn
알고리즘으로 위상 정렬한 뒤 리프에서 루트 순서로 계산하며, 순환 참조를 감지하면
오류로 보고합니다. 계산기가 지원하지 않는 구문이 있는 수식은 저장된 결과가
있으면 평가하지 않습니다. `evaluate_formula()`는 참조된 각 수식을 필요할 때 한
번씩, 깊은 재귀 없이 평가하므로 긴 셀 체인도 네이티브 스택을 소진하지 않습니다.

Excel이 셀에 표시하는 실패는 `CellValue::Error` 값으로 전달됩니다. `Err`는
제한, 순환 참조, 구문 오류에만 사용하므로 `IFERROR`가 이를 숨길 수 없습니다.

### 조건부 서식

조건부 서식 규칙은 전체 XF 레코드가 아니라 `styles.xml`의 차등 서식(DXF)
레코드를 참조하여 셀 기본 스타일에서 달라지는 속성만 저장합니다. SheetKit은 셀
값 비교, 색조, 데이터 막대, 상위/하위 N, 평균 이상/이하, 중복/고유 값, 빈 셀,
오류, 텍스트 일치, 수식 식을 비롯한 17가지 규칙 유형을 지원합니다.

### 피벗 테이블

OOXML의 피벗 테이블은 서로 연결된 네 가지 파트로 구성됩니다.

1.  **`pivotTable` 정의**(`pivotTable{n}.xml`): 필드 레이아웃과
    행/열/데이터/페이지 필드
2.  **`pivotCacheDefinition`**(`pivotCacheDefinition{n}.xml`): 원본 범위와 필드
    정의
3.  **`pivotCacheRecords`**(`pivotCacheRecords{n}.xml`): 캐시된 원본 데이터
    스냅샷
4.  **워크북 피벗 캐시**: `xl/workbook.xml`에서 캐시 ID와 정의를 연결하는 컬렉션

각 피벗 테이블은 전용 캐시 정의와 레코드 스냅샷을 소유합니다.

### StreamWriter

`StreamWriter`는 모든 행을 메모리에 보관하지 않고 대용량 `.xlsx` 파일을
생성하기 위한 순방향 스트리밍 API입니다. `write_row()`를 호출할 때마다 행을
XML로 직렬화해 `BufWriter`를 통해 `tempfile::tempfile()`이 만든 익명 임시
파일에 기록하며, 열 메타데이터와 병합 범위만 메모리에 유지합니다. 라이터를
워크북에 적용하면 버퍼가 플러시되고 임시 파일과 `<sheetViews>`, `<cols>`,
`<mergeCells>`용 사전 생성 XML 조각을 담은 `StreamedSheetData` 핸들이 워크북에
저장됩니다. 저장 시 워크시트 XML은 헤더를 쓴 뒤 임시 파일의 행 바이트를 ZIP
항목으로 스트리밍하고 푸터를 붙여 완성됩니다.

주요 제약 사항과 동작 방식은 다음과 같습니다.

 -  **인라인 문자열(`t="inlineStr"`)**: SST 인덱스 재매핑을 없애 각 행을
    독립적으로 직렬화할 수 있습니다.
 -  **저장 전 읽기 불가**: 워크북은 시트 관리를 위해 빈 `WorksheetXml`
    플레이스홀더만 보관하므로, 저장 후 다시 열기 전에는 스트리밍된 시트의 셀
    값을 읽을 수 없습니다.
 -  **순차 작성 규칙**: 행은 오름차순으로 작성해야 하며, 열 너비, 스타일,
    가시성, 아웃라인 수준, 틀 고정은 첫 행을 쓰기 전에 설정해야 합니다.

### napi 바인딩 설계

Node.js 바인딩은 napi `Workbook` 클래스의 `inner` 필드에
`sheetkit_core::workbook::Workbook`을 보관합니다. 각 메서드는 JS 인수를 Rust
타입으로 변환해 `inner`를 호출하고 반환값을 JS 타입으로 변환합니다. 다형적인 셀
값과 설정 값에는 `JsUnknown` 대신 napi v3 `Either` 타입을 사용하여 Rust와
TypeScript 양쪽에서 정적 타입 안전성을 유지합니다.

### 신뢰 수준

각 `Workbook`은 신뢰 수준에 맞게 해석된 제한 한 벌을 유지하며, 여기에는 열기,
암호화, VBA, 저장, 스트림, 순회, 수식, 출력 제한과 건너뛴 XML 이벤트 한도가
포함됩니다. `OpenOptions`는 열 때 이 값을 확정합니다. `Trust::Trusted`에서는
신뢰하지 않은 기본값 그대로인 열기, 암호화, VBA 제한이 무제한으로 풀리고
명시적으로 지정한 값은 유지됩니다. `Workbook::new()`는 신뢰 상태로 시작합니다.
`set_trust`를 호출하면 열 때 요청한 제한을 기준으로 다시 계산해 명시적 설정을
유지하며, 이후 지연 로드되는 시트와 보조 파트는 새 제한을 따릅니다. 리소스 제한
오류는 해당 제한이 신뢰 수준 상승으로 해제되는 기본값인지 기록합니다. 자세한
내용은 [신뢰 수준](./guide/trust-levels.md)을 참고하세요.

### 워크시트 읽기

워크시트 파트는 `quick-xml`의 저수준 이벤트 리더(`sheet_reader`)로 한 번의
패스로 읽습니다. `sheetData` 내부의 행과 셀은 타입이 지정된 모델로 직접
변환하고, `sheetData` 앞(head)과 뒤(tail) 요소 및 예외적인 폴백 셀은
`quick-xml`의 `serde` 역직렬화기로 파싱합니다. 모델에 없는 요소가 있는 파트는
두 번째 패스에서 그 요소들을 조각으로 수집합니다. 직접 리더는 XML 1.0의
텍스트/속성 정규화와 `conditionalFormatting`이 `sheetData` 뒤에 오는 Excel 표준
스키마 순서를 구현합니다.

XML 1.1 워크시트나 `conditionalFormatting`이 `sheetData` 앞에 있는 워크시트는
`serde` 폴백 경로를 탑니다. 이 경로에서는 `sheetData`를 임시 파일에 스풀해 별도
문서로 파싱하고, 워크시트의 나머지 부분을 또 하나의 문서로 파싱합니다. 차분
테스트로 검증된 대로 두 경로는 동일한 모델과 파싱 오류를 반환하지만, `serde`
경로는 더 느리고 쓰기 가능한 임시 디렉터리가 필요합니다.

문서에 오류가 여러 개 있을 때 직접 리더는 문서 순서대로 오류를 보고합니다. 다만
`sheetData` 앞의 요소는 `sheetData`가 시작될 때 파싱하므로, 그 구간의 구문
오류가 더 앞에 있는 값 오류보다 먼저 보고됩니다. `serde` 경로는 `sheetData`가
끝날 때 본문을 파싱하고 나머지 요소를 마지막에 파싱하므로, 여러 오류 중 다른
오류가 먼저 보고되거나 타입 요소 한도 오류의 실측값이 다르게 나올 수 있습니다.

#### 건너뛴 XML 이벤트 한도

`quick-xml`의 `serde` 역직렬화기는 목록 필드가 시작된 뒤 나타나는 다른 자식
요소처럼 잠시 보류해야 하는 XML 이벤트를 버퍼에 저장합니다. SheetKit은 이
버퍼를 범위별로 제한합니다. 워크시트는 두 범위(행 수 제한을 적용한 뒤의
`sheetData`와, `sheetData`를 빈 요소로 치환한 나머지 워크시트)로 나뉘며,
`sharedStrings.xml`과 다른 모든 타입 파트는 각각 하나의 범위를 가집니다.

시작 태그, 끝 태그, 텍스트 런은 이벤트 수에 포함되지만 공백 텍스트, 주석, 처리
명령은 제외됩니다. 이미 한도에 도달한 버퍼에 이벤트를 추가하려 하면
`deserializer buffered 4194304 events, limit exceeded`
오류([안내 문구](./guide/trust-levels.md#제한-오류의-안내-문구) 포함)가
발생합니다. 한도는 신뢰하지 않은 워크북에서 4,194,304개이고 신뢰된 워크북에서는
제한이 없습니다. `sheetData`가 독립된 범위이므로 큰 `sheetData` 앞에
`conditionalFormatting`이 있는 워크시트도 전체 `sheetData` 이벤트를 버퍼링하지
않고 열 수 있습니다.

### 워크시트 쓰기

저장 시 `sheet_writer`는 `sheetData`의 각 행과 셀을 버퍼에 직접 서식화해
채워지는 대로 ZIP 항목으로 내보냅니다. 나머지 워크시트 요소와 서식 있는 인라인
텍스트 셀은 `quick-xml` 직렬화기를 통해 스키마 순서대로 필드마다 기록하며, 차분
테스트와 퍼즈 테스트가 전체 `serde` 직렬화 결과와 바이트 단위로 일치함을
검증합니다.

`sheetData`에서는 XML 이스케이프와 XML 1.0 유효하지 않은 문자 제거를 한 패스로
처리하고, 다른 요소는 저장 시 문자 필터를 거칩니다. XML 파트 크기 제한은
바이트를 쓰는 동안 계속 검사하며, 신뢰 상태에서 ZIP32 범위를 넘는 파트는
ZIP64로 다시 씁니다. `StreamWriter`는 자체 행 형식을 유지합니다.

### 암호화 패키지

암호화된 파일의 저장과 열기는 Agile/Standard 복호화와 Agile 암호화를 지원하는
하나의 스트리밍 구현을 공유합니다. 신뢰된 워크북을 저장할 때는 암호화하지 않은
패키지를 임시 파일에 스풀한 뒤 4 KiB 세그먼트로 암호화하여 대상 위치의 임시
파일에 쓰고, OLE/CFB 복합 파일 컨테이너로 감싼 다음 암호화 정보와 HMAC을
기록합니다. 신뢰된 워크북을 열 때는 256 MiB까지 메모리에서 복호화하고 그 이상은
임시 파일에 복호화하며, Agile 패키지는 평문을 파싱하기 전에 암호화된 스트림
전체의 HMAC을 먼저 검증합니다. 신뢰하지 않은 워크북은 동일한 코드를 유한한
메모리 버퍼 한도 안에서 실행합니다.

### 수식 범위 읽기

범위 읽기는 먼저 수식 한도를 차감합니다. 집계 대상 셀마다
`operation_range_cells` 1단위와 `per_formula_read_bytes`의 `CellValue` 슬롯
하나를 계산합니다. 셀이 65,536개 이하인 범위는 빈 셀을 포함한 면적으로, 더 큰
범위는 사용 중인 셀로 셉니다. 이후 `CellDataProvider::occupied_cells`로 채워진
셀을 요청하며, 워크북 공급자는 정렬된 행과 셀을 이진 탐색해 응답합니다(작은
범위는 한 칸씩 순회합니다). 반환된 값은 함수가 선택한 결과 수집기(조건 및 조회
함수용 희소 뷰, `SUM` 계열용 숫자 목록, `COUNT`용 카운터, 스칼라 인수용 단일
셀)로 전달됩니다. 생략된 위치는 수식이 없는 빈 셀로 정의되고 한도는 읽기 전에
차감되므로, 결과와 오류는 전체 밀집 순회와 동일합니다.


데이터 흐름
-----------

### .xlsx 파일 읽기

아래 다이어그램은 기본 지연 모드에서 `Workbook::open()` / `Workbook.open()`이
핵심 파트를 먼저 읽고 워크시트와 보조 파트를 지연 로드하는 과정을 보여 줍니다.

~~~~ mermaid
flowchart TD
  file[".xlsx 파일(ZIP 아카이브)"] --> archive["zip::ZipArchive::new(reader)"]
  archive --> core["핵심 파트 파싱<br/>([Content_Types].xml, .rels, workbook.xml, styles.xml, sharedStrings.xml, theme1.xml)"]
  core --> mode{"ReadMode"}
  mode -->|"Lazy(기본값)"| defer["워크시트를 패키지 백업 상태로 유지(OnceLock)<br/>보조 파트는 DeferredAuxParts에 지연 보관"]
  defer --> hydrate["시트 첫 접근 시:<br/>sheet_reader(직접 이벤트 리더 + serde head/tail)"]
  mode -->|"Eager"| eager["선택된 시트를 즉시 파싱<br/>(sheet_reader 사용)"]
  hydrate --> wb["로드된 Workbook 상태"]
  eager --> wb
~~~~

### 데이터 조작

셀을 편집하면 대상 워크시트를 찾고(지연 상태라면 이때 로드), 공유 문자열
테이블에서 문자열을 중복 제거한 뒤 메모리 내 워크시트 상태를 갱신합니다.

~~~~ mermaid
flowchart TD
  call["호출자가 셀 쓰기 API 실행<br/>wb.set_cell_value('Sheet1', 'A1', CellValue::String('Hello'))"] --> locate["Workbook이 대상 워크시트 탐색<br/>(지연 시트면 필요 시 로드)"]
  locate --> sst["SST.get_or_insert('Hello')<br/>O(1)로 문자열 인덱스 반환"]
  sst --> update["SST 인덱스 참조로<br/>워크시트 행/셀 상태 갱신"]
~~~~

### .xlsx 파일 쓰기

저장 시에는 같은 디렉터리에 임시 ZIP 아카이브를 만들고, 각 파트의 상태에 맞는
라이터 또는 패스스루 경로로 기록한 뒤, 원자적으로 이름을 바꿔 대상 파일을
교체합니다.

~~~~ mermaid
flowchart TD
  save["Workbook::save('output.xlsx') / wb.save('output.xlsx')"] --> temp["같은 디렉터리에 임시 파일 생성 후<br/>zip::ZipWriter 열기"]
  temp --> route{"파트 상태"}
  route -->|"변경 없는 지연/원본 파트"| copy["패키지 소스에서 압축 항목<br/>그대로 복사"]
  route -->|"스트리밍 시트"| stream["헤더 쓰기 + 임시 스풀 파일에서<br/>행 바이트 복사 + 푸터 쓰기"]
  route -->|"수정/신규 워크시트"| writer["sheet_writer::write_worksheet()<br/>(직접 sheetData + quick-xml 직렬화)"]
  route -->|"기타 XML 파트"| serde["quick-xml 직렬화기 또는 수동 Writer<br/>(XML 선언문 추가)"]
  copy --> finish["ZipWriter::finish()"]
  stream --> finish
  writer --> finish
  serde --> finish
  finish --> rename["output.xlsx 위로 원자적 이름 변경 덮어쓰기<br/>(SaveOptions::durable 시 저장소 플러시)"]
~~~~


테스트 전략
-----------

SheetKit은 Rust, Node.js, WebAssembly, 실제 브라우저 환경에 걸쳐 동작을
검증합니다.

 -  **Rust 단위 및 통합 테스트**: `sheetkit-xml`과 `sheetkit-core` 모듈 내부에
    배치된 `#[cfg(test)]` 테스트와 `crates/sheetkit/` 통합 테스트를
    `cargo test --workspace --features sheetkit-core/encryption`으로 실행합니다.
 -  **차분 및 퍼즈 테스트**: `workbook/io/reader_differential.rs`,
    `workbook/io/writer_differential.rs`, `formula/range_differential.rs`가
    직접 경로와 `serde` XML 경로 간 일치 여부 및 희소/밀집 범위 계산 일치
    여부를 검증합니다.
 -  **패키지 보존 테스트**: `crates/sheetkit-core/tests/package_fidelity.rs`는
    SheetKit이 모델링하지 않는 내용으로 채운 워크북을 편집하고, 저장 과정에서
    하나라도 사라지면 실패합니다.
 -  **Node.js Vitest 스위트**: `packages/sheetkit/__test__/` 아래 여러 스펙
    파일이 핵심 워크북 API, 스타일, 차트, 스트리밍, 버퍼 코덱, 신뢰 수준 제한,
    암호화, 보안 불변식을 검증합니다(`pnpm test`).
 -  **WebAssembly 및 브라우저 스위트**: `packages/wasm/__test__/`의 로더 및
    런타임 테스트(`pnpm test:wasm`, `pnpm --filter @sheetkit/wasm test`)와
    Playwright로 Chromium, Firefox, WebKit에서 실행하는 `@sheetkit/browser`
    테스트(`pnpm test:browser`)를 운영합니다.
 -  **벤치마크 기준**: 성능 측정 결과는 `benchmarks/rust/RESULTS.md`,
    `benchmarks/rust-comparison/RESULTS.md`, `benchmarks/node/RESULTS.md`에
    기록합니다.
 -  **테스트 산출물**: 테스트 중 생성된 `.xlsx` 파일은 `fixtures/` 아래를
    제외하고 gitignore 처리됩니다.


Buffer 기반 FFI 전송
--------------------

### 문제

Node.js 바인딩으로 50,000행 x 20열 시트를 읽을 때 셀마다 개별 `JsRowCell` napi
객체를 만들면 1,000,000개가 넘는 객체가 생성됩니다. 각 객체는 Rust/JS FFI
경계를 넘고 V8 힙 메모리를 할당하므로, 메모리에 유지되는 Rust 측 워크북
데이터까지 합치면 실제 셀 데이터는 약 50 MB에 불과한데도 약 400 MB의 메모리를
사용하게 됩니다.

napi 객체 생성은 셀 수에 비례해 비용이 커지므로 성능이 선형적으로 확장되지
않습니다. 100만 셀 시트에서는 V8 힙 할당만 200 MB를 넘고, 셀 참조·타입
문자열·값 문자열을 위한 300만 건 이상의 개별 할당으로 인해 Rust 측 할당자
오버헤드도 약 72 MB 추가됩니다.

### 해결 방법

SheetKit은 셀마다 JS 객체를 생성하는 대신 단일 콤팩트 바이너리 버퍼로 대량 시트
데이터를 전송합니다. Rust 측에서 시트의 셀 데이터를 하나의
`Buffer`(WebAssembly에서는 `Uint8Array`)로 직렬화해 단 한 번의 호출로 FFI
경계를 넘기고, JavaScript 측에서 지연 디코딩합니다.

~~~~ mermaid
flowchart TD
  rust["Rust Workbook(네이티브)"] --> encode["sheet_to_raw_buffer()<br/>셀 데이터를 콤팩트 바이너리로 직렬화"]
  encode --> buffer["Buffer(단일 FFI 전송)"]
  buffer --> js["JS Workbook 래퍼"]
  js --> rows["getRows()<br/>Buffer를 JsRowData[]로 디코딩"]
  js --> raw["getRowsBuffer()<br/>원시 Buffer 반환"]
  js --> sheetdata["SheetData 클래스<br/>버퍼 기반 O(1) 임의 접근"]
~~~~

셀 수에 비례해 커지는 페이로드는 바이너리 버퍼 전송을 사용하고, 단일 셀 값이나
스타일 설정, 시트 속성처럼 크기가 작고 고정된 페이로드는 직접 napi 호출을
사용합니다. 자세한 내용은
[스트리밍 및 성능](./guide/streaming-and-performance.md)과
[스트리밍 및 전송 API 레퍼런스](./api-reference/streaming-and-transfer.md)를
참고하세요.

### 바이너리 Buffer 형식

모든 다중 바이트 정수와 부동소수점 값은 리틀 엔디안입니다. v1(`SKRD`) 버퍼는 네
개의 섹션으로 구성됩니다.

**헤더**(16바이트):

| 오프셋 | 크기 | 필드        | 설명                                                |
| ------ | ---- | ----------- | --------------------------------------------------- |
| 0      | 4    | `magic`     | `0x534B5244`(`"SKRD"`)                              |
| 4      | 2    | `version`   | 프로토콜 버전(`1`)                                  |
| 6      | 4    | `row_count` | 버퍼 내 행 수                                       |
| 10     | 2    | `col_count` | 열 수(경계 사각형 너비)                             |
| 12     | 4    | `flags`     | 비트 0: sparse 플래그, 비트 16-31: `min_col` 오프셋 |

**행 인덱스**(`row_count * 8`바이트):

각 행 항목은 8바이트입니다(`u32` 행 번호 + `u32` 셀 데이터 섹션 내 바이트
오프셋). 빈 행은 센티넬 오프셋 `0xFFFFFFFF`를 사용합니다.

**문자열 테이블**:

| 필드        | 크기        | 설명                              |
| ----------- | ----------- | --------------------------------- |
| `count`     | 4           | 문자열 개수                       |
| `blob_size` | 4           | UTF-8 blob의 전체 바이트 크기     |
| `offsets`   | `count * 4` | blob 내 각 문자열의 바이트 오프셋 |
| `blob`      | `blob_size` | 연결된 UTF-8 문자열 데이터        |

셀 페이로드는 문자열을 테이블 인덱스로 참조하며, JavaScript에서는
`TextDecoder`로 UTF-8 슬라이스를 중간 복사 없이 직접 디코딩합니다.

**셀 데이터**:

v1의 각 셀은 1바이트 타입 태그와 8바이트 페이로드로 인코딩됩니다.

| 태그   | 타입         | 페이로드                                                  |
| ------ | ------------ | --------------------------------------------------------- |
| `0x00` | `Empty`      | 미사용(0으로 채운 8바이트)                                |
| `0x01` | `Number`     | `f64` IEEE 754                                            |
| `0x02` | `String`     | `u32` 문자열 테이블 인덱스 + 4바이트 패딩                 |
| `0x03` | `Bool`       | `u8`(0 또는 1) + 7바이트 패딩                             |
| `0x04` | `Date`       | `f64` Excel 날짜 시리얼 번호                              |
| `0x05` | `Error`      | `u32` 문자열 테이블 인덱스 + 4바이트 패딩                 |
| `0x06` | `Formula`    | `u32` 문자열 테이블 인덱스(캐시된 표시 값) + 4바이트 패딩 |
| `0x07` | `RichString` | `u32` 문자열 테이블 인덱스(일반 텍스트) + 4바이트 패딩    |

셀당 9바이트 고정 간격 덕분에 dense 모드에서는
`offset = cell_data_start + row_offset + col * 9` 계산으로 O(1) 임의 접근을
지원합니다.

### Dense와 Sparse 레이아웃

레이아웃은 순회 모드가 결정합니다. 기본값은 sparse이며, dense는
`mode: 'dense'`(Rust: `TraversalMode::Dense`)로 지정합니다.

 -  **Sparse 레이아웃(기본값)**: 각 행이 `u16` 셀 개수에 이어 11바이트
    항목(`u16` 열 인덱스 + `u8` 타입 + 8바이트 페이로드)을 저장합니다. 빈 셀을
    생략하므로 희소한 시트에서도 버퍼 크기가 작게 유지됩니다.
 -  **Dense 레이아웃**: 셀 데이터 섹션이 경계 사각형 내 모든 좌표마다 9바이트
    슬롯을 두는 `row_count * col_count * 9`바이트 평면 그리드로 구성되어
    `offset = row_index_offset + col * 9`로 O(1) 직접 오프셋 접근이 가능합니다.

헤더 `flags` 필드의 비트 0이 활성 레이아웃을 표시하므로 JavaScript 디코더는 이
비트를 보고 디코딩 전략을 선택합니다.

### 인라인 문자열 형식 (v2)

`getRowsBufferV2`와 Node.js 행 읽기 API(`getRows`, `getRowsRaw`,
`getRowsIterator`, `toJSON`, `toCSV`, `toHTML`)의 기본 sparse 경로는 매직 넘버
`0x534B5232`(`"SKR2"`)를 쓰는 두 번째 레이아웃을 사용합니다. 이 레이아웃은 항상
sparse이며 전역 문자열 테이블이 없습니다. 각 셀은 `u16` 열 + `u8` 타입 + 가변
길이 페이로드로 구성되고, `String`, `Error`, `Formula`, `RichString` 셀은 `u32`
바이트 길이와 UTF-8 바이트를 인라인으로 담습니다.

문자열 참조를 켜면(TypeScript: `stringReferences: true`, Rust:
`TraversalOptions::with_string_references(true)`) 반복되는 공유 문자열은 첫
번째 셀에만 인라인으로 기록됩니다. 같은 SST 인덱스를 공유하는 이후 셀은 타입
`0x08`과 `u32` 페이로드를 기록하며, 이 페이로드는 셀 데이터 섹션 안에서 앞선
`0x02` 또는 `0x07` 레코드의 바이트 오프셋을 가리킵니다. 디코더는 참조된
문자열을 한 번만 디코딩해 재사용합니다. 참조가 하나 이상 포함된 버퍼는 헤더
버전이 `3`이며, 참조가 없으면 버전 `2`를 유지합니다. 디코더는 버전 2 버퍼의
타입 `0x08`과 앞쪽 문자열 레코드를 가리키지 않는 참조를 거부합니다.

`getRowsBufferV2`는 기본값에서 문자열 참조를 비활성화하여 SheetKit 1.0 디코더와
호환되는 버전 2 버퍼를 반환합니다. 내장 Node.js 행 읽기 API는 자체 디코더로
버퍼를 해석하므로 항상 문자열 참조를 활성화합니다.

### 내부 최적화

XML 계층의 세 가지 최적화는 버퍼 직렬화가 시작되기 전 파싱 단계에서 메모리
할당을 줄입니다.

 -  **`CellTypeTag` 열거형**: `<c>` 요소의 `t` 속성을 `Option<String>` 대신
    1바이트 열거형(`None`, `SharedString`, `Number`, `Boolean`, `Error`, `Str`,
    `Date`, `InlineString`)으로 저장해 100만 셀당 약 24 MB의 힙 할당을 줄입니다.
 -  **`CompactCellRef`**: 힙에 할당하던 `String` 셀 참조(`"A1"`,
    `"XFD1048576"`)를 `Cell` 내부의 인라인 `[u8; 10]` 배열과 `u8` 길이 필드로
    대체해 100만 셀당 약 28 MB의 힙 할당을 줄입니다.
 -  **`u32` 열 번호**: 내부 행 순회 경로가 Rust에서 열 문자 `String`(`"A"`,
    `"AA"`)을 할당하지 않고 `u32` 열 인덱스를 그대로 전달하며, 필요할 때만
    JavaScript에서 열 이름으로 변환해 100만 셀당 약 5 MB의 할당을 절약합니다.
