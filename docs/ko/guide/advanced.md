고급 기능
=========

SheetKit의 고급 기능은 주제별 가이드로 나누어 정리되어 있습니다. 이 문서는 각
가이드로 이동하는 안내 페이지이자, 유틸리티 함수와 저장소 예제 프로젝트를
소개하는 허브 역할을 합니다.


기능별 가이드
-------------

필요한 작업에 따라 아래 가이드를 확인하세요.

 -  [레이아웃과 보기 설정](./layout-and-views.md) — 틀 고정과 분할, 페이지
    레이아웃, 시트 보기 옵션, 시트 표시 여부, 정의된 이름, 문서 속성.
 -  [수식과 데이터 분석](./formulas-and-analytics.md) — 수식 평가, 열 전체/행
    전체 참조, 빈 셀 처리 규칙, 피벗 테이블.
 -  [스트리밍과 성능](./streaming-and-performance.md) — `StreamWriter`,
    `SheetStreamReader`, 바이너리 버퍼 전송(`SheetData`, `getRowsBufferV2`,
    `setSheetDataBuffer`), 메모리 비교.
 -  [보안과 상호운용성](./security-and-interop.md) — 워크북 및 시트 보호, 파일
    암호화, 저장 후 다시 열기(라운드트립) 충실도, VBA 프로젝트 추출.

테마 색상과 서식 있는 텍스트는 [스타일](./styling.md)을, 스파크라인, 메모,
스레드 댓글, 데이터 유효성 검사, 자동 필터는
[데이터 기능](./data-features.md)을 참고하세요.


유틸리티 함수
-------------

Rust 크레이트는 A1 셀 참조와 Excel 날짜 시리얼 번호를 변환하는 도우미 함수를
제공합니다.

### 셀 참조 변환

`sheetkit::utils::cell_ref` 모듈을 사용하면 A1 형식의 셀 참조, 1부터 시작하는
`(col, row)` 좌표, 열 알파벳 이름 간에 변환할 수 있습니다. TypeScript API에서는
`"B3"` 같은 A1 참조 문자열을 직접 전달합니다.

~~~~ rust
use sheetkit::utils::cell_ref;

// 셀 참조를 1부터 시작하는 (col, row) 좌표로 변환
let (col, row) = cell_ref::cell_name_to_coordinates("B3")?;
assert_eq!((col, row), (2, 3));

// 1부터 시작하는 좌표를 셀 참조 문자열로 변환
let name = cell_ref::coordinates_to_cell_name(2, 3)?;
assert_eq!(name, "B3");

// 열 이름과 1부터 시작하는 열 번호 간 변환
let num = cell_ref::column_name_to_number("AA")?;
assert_eq!(num, 27);

let col_name = cell_ref::column_number_to_name(27)?;
assert_eq!(col_name, "AA");
~~~~

### 날짜 변환

`jiff::civil::Date` / `jiff::civil::DateTime` 값과 Excel 날짜 시리얼 번호를
서로 변환하거나, 숫자 서식 ID 및 서식 코드 문자열이 날짜 형식인지 판별합니다.
이 함수들은 1900년 3월 1일이 시리얼 번호 `61`이 되는 Excel의 1900년 윤년 보정을
반영합니다. 1904 날짜 체계를 사용하는 워크북에서도 항상 1900 시리얼을
사용합니다.

~~~~ rust
use sheetkit::cell::{
    date_to_serial, is_date_format_code, is_date_num_fmt, serial_to_date,
};

let date = jiff::civil::date(2025, 6, 15);
let serial = date_to_serial(date);
assert_eq!(serial_to_date(serial), Some(date));

assert!(is_date_num_fmt(14));
assert!(is_date_format_code("yyyy-mm-dd"));
~~~~

`date_to_serial`과 `datetime_to_serial`은 `-9999`년~`9999`년 범위를 받으며,
`serial_to_date`와 `serial_to_datetime`은 시리얼
`1`~`2,958,465`(`1900-01-01`~`9999-12-31`)를 변환합니다. 전체 시그니처와
TypeScript `DateValue` 설명은
[날짜 변환 함수](../api-reference/advanced.md#날짜-변환-함수-rust-전용)와
[셀 API 레퍼런스](../api-reference/cell.md)를 참고하세요.


예제 프로젝트
-------------

저장소에는 Rust, Node.js, 브라우저 환경에서 SheetKit을 바로 실행해 볼 수 있는
예제 프로젝트가 포함되어 있습니다.

 -  **Rust** (`examples/rust/`): 독립된 Cargo 프로젝트입니다. 해당 디렉터리에서
    `cargo run`으로 실행합니다.
 -  **Node.js** (`examples/node/`): TypeScript 프로젝트입니다. 네이티브 모듈을
    먼저 빌드한 뒤 `npx tsx index.ts`로 실행합니다.
 -  **Web** (`examples/web/`): 모듈 Web Worker 안에서 `@sheetkit/browser`를
    실행하는 Vite 앱입니다. `pnpm -r build`로 워크스페이스 패키지를 빌드한 뒤
    `pnpm --filter @sheetkit/example-web dev`로 실행합니다.

Rust와 Node.js 예제는 워크북 생성 및 저장, 셀 값 읽기/쓰기, 시트 관리, 행/열
크기 조절 및 삽입, 스타일 적용, 차트와 이미지, 데이터 유효성 검사, 메모, 자동
필터, `StreamWriter`, 문서 속성, 워크북 보호, 비밀번호 암호화를 차례대로
시연합니다. Web 예제는 Web Worker에서 `.xlsx` 파일을 열어 시트 목록과 행
미리보기를 표시하거나 새 워크북을 생성해 다운로드합니다.
