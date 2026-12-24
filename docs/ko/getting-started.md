SheetKit 시작 가이드
====================

SheetKit은 Rust와 TypeScript에서 Excel(`.xlsx`) 파일을 읽고 쓰는
라이브러리입니다. 하나의 Rust 코어가 모든 SpreadsheetML 처리를 담당하며,
Node.js에서는 napi-rs 바인딩으로, 브라우저에서는 WebAssembly 빌드로 실행됩니다.


SheetKit의 특징
---------------

SheetKit은 지원하는 모든 런타임에서 동일한 Rust 코어를 공유합니다.

 -  **Rust 기반 실행**: 단일 코어가 Rust, Node.js, WebAssembly 환경 전반의
    파싱, 수식 계산, 직렬화를 처리합니다.
 -  **대용량 버퍼 전송**: Raw 버퍼 전송으로 셀 단위 FFI 호출 없이 시트 행
    데이터를 Rust와 JavaScript 사이에서 전달합니다.
 -  **정적 타입 API**: Rust 타입과 TypeScript 타입 정의가 동일한 기본값과 오류
    규칙을 따릅니다.
 -  **폭넓은 SpreadsheetML 지원**: 480개 수식 함수, 57종 차트, 스타일, 피벗
    테이블, 파일 암호화, 스트리밍 입출력을 지원합니다.


설치
----

### Rust 라이브러리

`cargo add` 명령으로 SheetKit을 추가하는 방법을 권장합니다.

~~~~ bash
cargo add sheetkit
~~~~

또는 `Cargo.toml` 파일에 의존성을 직접 작성합니다.

~~~~ toml
[dependencies]
sheetkit = { version = "1.2.0" }
~~~~

비밀번호로 보호된 `.xlsx` 파일을 다루려면 `encryption` 피처 플래그를
활성화하세요.

~~~~ bash
cargo add sheetkit --features encryption
~~~~

[crates.io에서 보기]

[crates.io에서 보기]: https://crates.io/crates/sheetkit

### Node.js 라이브러리

사용 중인 패키지 매니저로 `@sheetkit/node`를 설치합니다.

~~~~ bash
# npm
npm install @sheetkit/node

# yarn
yarn add @sheetkit/node

# pnpm
pnpm add @sheetkit/node
~~~~

Node.js 24 이상이 필요합니다. 주요 플랫폼에는 사전 빌드 바이너리가 함께
배포되므로, 소스에서 직접 빌드하거나 미지원 플랫폼을 대상으로 할 때만 Rust
툴체인이 필요합니다.

[npm에서 보기]

[npm에서 보기]: https://www.npmjs.com/package/@sheetkit/node

### 브라우저(WebAssembly)

웹 페이지와 모듈 Web Worker에서 WebAssembly 기반으로 SheetKit을 실행하려면
`@sheetkit/browser`를 설치합니다.

~~~~ bash
npm install @sheetkit/browser
~~~~

번들러 설정, 인메모리 파일 헬퍼, Web Worker 예제는
[브라우저와 Web Worker 가이드](./guide/browser.md)에서 확인하세요.

### Deno와 Bun

`@sheetkit/node`는 [napi-rs]를 사용하므로 Node-API를 지원하는 다른 JavaScript
런타임에서도 동작합니다.

**Deno**

Deno에서는 [`--allow-ffi`] 권한을 허용하면 napi-rs 네이티브 애드온을 실행할 수
있습니다. `npm:` 지정자로 `@sheetkit/node`를 임포트하거나 `deno.json`에 매핑한
뒤 `--allow-ffi` 플래그와 함께 실행하세요.

~~~~ bash
deno run --allow-ffi main.ts
~~~~

다음 코드를 `main.ts`로 저장해 Deno 실행 환경을 확인합니다.

~~~~ typescript
import { Workbook } from "npm:@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Hello from Deno");
await wb.save("output.xlsx");
~~~~

**Bun**

Bun은 [Node-API를 기본으로 지원합니다]. Node.js와 같은 방식으로
`@sheetkit/node`를 설치합니다.

~~~~ bash
bun add @sheetkit/node
~~~~

동일한 TypeScript API로 Bun에서 워크북을 생성합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Hello from Bun");
await wb.save("output.xlsx");
~~~~

[napi-rs]: https://napi.rs/
[`--allow-ffi`]: https://docs.deno.com/runtime/fundamentals/security/#ffi-(foreign-function-interface)
[Node-API를 기본으로 지원합니다]: https://bun.com/docs/runtime/node-api

### CLI 도구

커맨드 라인에서 시트를 검사하고 셀을 읽거나 CSV로 변환하려면 CLI 도구를
설치합니다.

~~~~ bash
cargo install sheetkit --features cli
~~~~

사용 가능한 하위 명령과 플래그는 [CLI 가이드](./guide/cli.md)에서 확인할 수
있습니다.


빠른 시작
---------

### 워크북 생성 및 셀 쓰기

빈 워크북을 만들고 타입이 지정된 셀 값을 채운 뒤, 값을 다시 읽고 디스크에
저장합니다.

**Rust**

Rust에서는 값을 `CellValue`로 감싸 쓰고 `wb.save`로 저장합니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // 다양한 타입의 값 쓰기
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Name".into()))?;
    wb.set_cell_value("Sheet1", "B1", CellValue::Number(42.0))?;
    wb.set_cell_value("Sheet1", "C1", CellValue::Bool(true))?;
    wb.set_cell_value("Sheet1", "D1", CellValue::Empty)?;

    // 셀 값 읽기
    let val = wb.get_cell_value("Sheet1", "A1")?;
    println!("A1 = {:?}", val); // CellValue::String("Name")

    // 파일로 저장
    wb.save("output.xlsx")?;
    Ok(())
}
~~~~

**TypeScript**

TypeScript에서는 JavaScript 기본 값을 바로 전달하고 비동기 `save` 호출에
`await`를 붙입니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// 다양한 타입의 값 쓰기
wb.setCellValue("Sheet1", "A1", "Name");
wb.setCellValue("Sheet1", "B1", 42);
wb.setCellValue("Sheet1", "C1", true);
wb.setCellValue("Sheet1", "D1", null); // 셀 비우기

// 셀 값 읽기
const val = wb.getCellValue("Sheet1", "A1");
console.log("A1 =", val); // "Name"

// 파일로 저장
await wb.save("output.xlsx");
~~~~

### 기존 파일 열기

기존 `.xlsx` 파일을 열어 시트 이름 목록을 확인하고 첫 번째 시트의 `A1` 셀을
읽습니다.

**Rust**

`Workbook::open`으로 워크북을 열고 첫 번째 시트 이름을 `get_cell_value`에
전달합니다.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("input.xlsx")?;

    // 모든 시트 이름 조회
    let names = wb.sheet_names();
    println!("Sheets: {:?}", names);

    // 첫 번째 시트의 셀 읽기
    let val = wb.get_cell_value(&names[0], "A1")?;
    println!("A1 = {:?}", val);

    Ok(())
}
~~~~

**TypeScript**

`Workbook.open`을 `await`로 호출한 뒤 `wb.sheetNames`와 `getCellValue`를
사용합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("input.xlsx");

// 모든 시트 이름 조회
console.log("Sheets:", wb.sheetNames);

// 첫 번째 시트의 셀 읽기
const val = wb.getCellValue(wb.sheetNames[0], "A1");
console.log("A1 =", val);
~~~~


핵심 개념
---------

### CellValue 타입

SheetKit은 정적 타입 기반의 셀 값 모델을 사용합니다. 모든 셀은 일곱 가지 값
타입 중 하나를 가집니다.

| 타입    | Rust                                  | TypeScript                                       |
| ------- | ------------------------------------- | ------------------------------------------------ |
| String  | `CellValue::String(String)`           | `string`                                         |
| Number  | `CellValue::Number(f64)`              | `number`                                         |
| Bool    | `CellValue::Bool(bool)`               | `boolean`                                        |
| Empty   | `CellValue::Empty`                    | `null`                                           |
| Date    | `CellValue::Date(f64)`                | `DateValue`(읽기) / `DateValueInput`(쓰기)       |
| Formula | `CellValue::Formula { expr, result }` | `FormulaValue`(읽기) / `FormulaValueInput`(쓰기) |
| Error   | `CellValue::Error(String)`            | `string` *(읽기 전용)*                           |

TypeScript에서는 호출하는 읽기 API에 따라 수식 셀의 반환 형태가 달라집니다.

 -  `getCellValue`는 수식 표현식과 캐시된 계산 결과를 담은 `FormulaValue`
    객체를 반환합니다.
 -  `getRows`는 수식 셀에 `formula` 필드를 추가합니다.
 -  `SheetData`는 수식 표현식을 셀 값으로 반환합니다.
 -  `getRowsRaw`는 수식 표현식을 `cellStringValues`에 저장합니다.
 -  쓰기 API는 `FormulaValueInput`을 받습니다.

전체 타입 정의는 [셀 작업](./api-reference/cell.md)을 참고하세요.

### 날짜 값

날짜는 Excel 날짜 시리얼 번호로 저장됩니다. 시리얼 `1`은 `1900-01-01`이고
시리얼 `61`은 `1900-03-01`입니다(실제로 존재하지 않는 `1900-02-29`를 시리얼
`60`으로 두는 Excel의 1900년 윤년 버그를 따릅니다).

날짜와 시각을 함께 나타내는 시리얼 번호는 정수 날짜 시리얼에 자정부터 경과한
하루의 비율(정오는 `0.5`)을 더한 값입니다. 기준일 이전 날짜는 음수가 될 수
있지만(예: `1899-12-30T12:00:00`은 `-0.5`), 역방향 날짜 변환은 `1` 미만의
시리얼을 거부합니다.

`set_cell_value` / `setCellValue`로 일반 날짜 값을 쓰면 기본 날짜 숫자 서식이
자동으로 적용됩니다. 셀에 이미 날짜나 시각 서식이 있으면 그 서식을 유지합니다.

**Rust**

`CellValue::Date`로 날짜 셀을 씁니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();

// Excel 날짜 시리얼 번호 45292 = 2024-01-01
wb.set_cell_value("Sheet1", "A1", CellValue::Date(45292.0))?;
~~~~

**TypeScript**

`type: "date"`와 `serial` 숫자를 가진 객체를 전달해 날짜 셀을 씁니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// Excel 날짜 시리얼 번호 45292 = 2024-01-01
wb.setCellValue("Sheet1", "A1", { type: "date", serial: 45292 });
~~~~

TypeScript에서 읽기 API(`getCellValue`, `evaluateFormula`, `SheetData`,
`toJSON`)가 반환하는 모든 `DateValue`는 세 가지 속성을 가집니다.

 -  `type`: 항상 `'date'`입니다.
 -  `serial`: 숫자로 된 Excel 날짜 시리얼 번호입니다.
 -  `iso`: `"2024-01-01"`, `"2024-01-01T12:00:00"`,
    `"+10000-01-01"`~`"+262142-12-31"` 같은 ISO-8601 문자열이거나, 변환에
    실패하면 `null`입니다.

`iso` 필드는 유한하지 않은 시리얼, `1` 미만 시리얼, `95051806` 이상 시리얼,
또는 반올림한 시각이 `24:00:00`에 도달하는 값에서 `null`이 됩니다. 쓰기 API는
`iso`가 선택 사항이고 무시되는 `DateValueInput`을 받습니다. 셀에 잘못된
데이터가 저장되어 있으면 변환 전에 읽기가 실패할 수 있습니다. 자세한 내용은
[DateValue (TypeScript)](./api-reference/cell.md#datevalue-typescript)를
참고하세요.

### 셀 참조

셀 참조는 열 문자 뒤에 1 기반 행 번호를 붙이는 A1 표기법을 사용합니다.

 -  `"A1"`: A열, 1행입니다.
 -  `"B2"`: B열, 2행입니다.
 -  `"AA100"`: AA열(27번째 열), 100행입니다.

### 시트 이름

시트 이름은 API 호출에서는 대소문자를 구분하는 문자열이지만, 수식에서는
대소문자와 관계없이 일치합니다. 새 워크북은 `"Sheet1"`이라는 단일 시트로
시작합니다.

### 1 기반과 0 기반 인덱싱

SheetKit은 행과 열에 1 기반 인덱스를 사용하고 시트에는 0 기반 인덱스를
사용합니다.

 -  **행**: 1 기반(첫 번째 행이 1행)
 -  **열 번호**: 1 기반(1열은 `"A"`)
 -  **시트 인덱스**: 0 기반(첫 번째 시트의 인덱스는 `0`)

### 스타일 시스템

스타일은 워크북에 먼저 등록한 뒤 반환된 ID를 셀에 적용하는 방식으로 동작합니다.

1.  글꼴, 채우기, 테두리, 정렬, 숫자 서식 옵션으로 `Style` 구조체 또는 객체를
    정의합니다.
2.  `add_style` / `addStyle`을 호출해 스타일을 등록하고 숫자 스타일 ID를
    받습니다.
3.  받은 스타일 ID를 셀, 행 또는 열에 적용합니다.

동일한 스타일을 두 번 등록하면 같은 ID를 반환하므로 스타일 중복이 자동으로
제거됩니다.


스타일 사용하기
---------------

재사용할 스타일을 한 번만 등록하고 반환된 스타일 ID를 대상 셀에 적용합니다.
스타일 ID를 재사용하면 `styles.xml`에 중복 스타일 레코드가 쌓이지 않습니다.

**Rust**

`Style` 구조체를 정의해 `add_style`로 등록한 뒤 반환된 ID를 `A1` 셀에
적용합니다.

~~~~ rust
use sheetkit::{
    CellValue, FillStyle, FontStyle, PatternType, Style, StyleColor, Workbook,
};

let mut wb = Workbook::new();
wb.set_cell_value("Sheet1", "A1", CellValue::String("Styled".into()))?;

let style_id = wb.add_style(&Style {
    font: Some(FontStyle {
        bold: true,
        size: Some(14.0),
        color: Some(StyleColor::Rgb("#FFFFFF".into())),
        ..Default::default()
    }),
    fill: Some(FillStyle {
        pattern: PatternType::Solid,
        fg_color: Some(StyleColor::Rgb("#4472C4".into())),
        bg_color: None,
        gradient: None,
    }),
    ..Default::default()
})?;

wb.set_cell_style("Sheet1", "A1", style_id)?;
wb.save("styled.xlsx")?;
~~~~

**TypeScript**

`addStyle`로 스타일 객체를 등록하고 `setCellStyle`로 적용한 뒤 `save`를
`await`로 호출합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Styled");

const styleId = wb.addStyle({
  font: { bold: true, size: 14, color: "#FFFFFF" },
  fill: { pattern: "solid", fgColor: "#4472C4" },
});

wb.setCellStyle("Sheet1", "A1", styleId);
await wb.save("styled.xlsx");
~~~~


차트 사용하기
-------------

차트를 배치할 셀 범위(왼쪽 상단과 오른쪽 하단 셀), 차트 유형, 데이터 시리즈를
지정해 차트를 추가합니다. 배치 셀은 시트에서 차트가 놓일 영역을 정하고,
`categories`와 `values`는 그래프에 그릴 데이터 범위를 지정합니다. 범주 범위와
값 범위의 길이가 일치해야 차트가 올바르게 그려집니다.

**Rust**

매출 예시 데이터를 채우고 `D1`부터 `K15` 영역에 세로 막대형 차트를 배치합니다.

~~~~ rust
use sheetkit::{CellValue, ChartConfig, ChartSeries, ChartType, Workbook};

let mut wb = Workbook::new();

// 데이터 준비
wb.set_cell_value("Sheet1", "A1", CellValue::String("Q1".into()))?;
wb.set_cell_value("Sheet1", "A2", CellValue::String("Q2".into()))?;
wb.set_cell_value("Sheet1", "A3", CellValue::String("Q3".into()))?;
wb.set_cell_value("Sheet1", "B1", CellValue::Number(1500.0))?;
wb.set_cell_value("Sheet1", "B2", CellValue::Number(2300.0))?;
wb.set_cell_value("Sheet1", "B3", CellValue::Number(1800.0))?;

// 세로 막대형 차트 추가
wb.add_chart(
    "Sheet1",
    "D1",   // 왼쪽 상단 배치 셀
    "K15",  // 오른쪽 하단 배치 셀
    &ChartConfig {
        chart_type: ChartType::Col,
        title: Some("Quarterly Revenue".into()),
        series: vec![ChartSeries {
            name: "Revenue".into(),
            categories: "Sheet1!$A$1:$A$3".into(),
            values: "Sheet1!$B$1:$B$3".into(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: true,
        view_3d: None,
    },
)?;

wb.save("chart.xlsx")?;
~~~~

**TypeScript**

TypeScript에서도 동일한 매출 데이터와 세로 막대형 차트를 생성합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// 데이터 준비
wb.setCellValue("Sheet1", "A1", "Q1");
wb.setCellValue("Sheet1", "A2", "Q2");
wb.setCellValue("Sheet1", "A3", "Q3");
wb.setCellValue("Sheet1", "B1", 1500);
wb.setCellValue("Sheet1", "B2", 2300);
wb.setCellValue("Sheet1", "B3", 1800);

// 세로 막대형 차트 추가
wb.addChart("Sheet1", "D1", "K15", {
  chartType: "col",
  title: "Quarterly Revenue",
  series: [
    {
      name: "Revenue",
      categories: "Sheet1!$A$1:$A$3",
      values: "Sheet1!$B$1:$B$3",
    },
  ],
  showLegend: true,
});

await wb.save("chart.xlsx");
~~~~


대용량 파일을 위한 StreamWriter
-------------------------------

`StreamWriter`는 완성된 행의 XML을 메모리에 쌓아 두지 않고 임시 파일에
순차적으로 기록합니다. 현재 작성 중인 행만 버퍼에 담고, 열 설정이나 병합 범위
같은 시트 메타데이터만 메모리에 유지합니다. `write_row()`를 호출할 때마다 행이
XML로 직렬화되어 버퍼를 거쳐 임시 파일에 쓰이며, 워크북을 저장할 때 이 데이터가
임시 파일에서 ZIP 아카이브로 바로 복사됩니다.

행은 오름차순으로 추가해야 하며, 열 너비는 행을 쓰기 전에 먼저 지정해야 합니다.
`apply_stream_writer`를 호출한 뒤에는 해당 시트의 셀 값을 바로 조회할 수
없으므로, 데이터를 읽으려면 워크북을 저장한 후 다시 열어야 합니다.

배치 내보내기나 ETL 파이프라인처럼 행 데이터를 점진적으로 생성하는 작업에
적합합니다.

**Rust**

`LargeSheet`에 10,000개 행을 스트리밍으로 기록하고 저장 전에 라이터를 워크북에
적용합니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
let mut sw = wb.new_stream_writer("LargeSheet")?;

// 열 너비 설정
sw.set_col_width(1, 20.0)?;
sw.set_col_width(2, 15.0)?;

// 헤더 행 쓰기
sw.write_row(1, &[
    CellValue::String("Item".into()),
    CellValue::String("Value".into()),
])?;

// 10,000개 데이터 행 쓰기
for i in 2..=10_001 {
    sw.write_row(i, &[
        CellValue::String(format!("Item_{}", i - 1)),
        CellValue::Number(i as f64 * 1.5),
    ])?;
}

// StreamWriter 결과를 워크북에 적용
wb.apply_stream_writer(sw)?;
wb.save("large.xlsx")?;
~~~~

**TypeScript**

TypeScript에서 동일한 스트리밍 쓰기 루프를 실행하고 `save`를 `await`로
호출합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("LargeSheet");

// 열 너비 설정
sw.setColWidth(1, 20);
sw.setColWidth(2, 15);

// 헤더 행 쓰기
sw.writeRow(1, ["Item", "Value"]);

// 10,000개 데이터 행 쓰기
for (let i = 2; i <= 10_001; i++) {
  sw.writeRow(i, [`Item_${i - 1}`, i * 1.5]);
}

// StreamWriter 결과를 워크북에 적용
wb.applyStreamWriter(sw);
await wb.save("large.xlsx");
~~~~


암호화된 파일 다루기
--------------------

SheetKit은 비밀번호로 보호된 `.xlsx` 파일의 읽기/쓰기를 지원합니다. Rust에서는
`encryption` 피처를 활성화해야 하며, Node.js 바인딩에는 암호화 기능이 기본으로
포함됩니다.

이 기능은 OOXML 패키지 전체를 암호화하므로 비밀번호 없이는 파일을 열 수
없습니다. 운영 환경에 적용할 때는 비밀번호 관리 및 복구 정책을 미리 마련해
두세요.

**Rust**

`save_with_password`로 워크북을 저장하고 `open_with_password`로 다시 엽니다.

~~~~ rust
use sheetkit::Workbook;

// 비밀번호로 저장
let wb = Workbook::new();
wb.save_with_password("encrypted.xlsx", "secret")?;

// 비밀번호로 열기
let wb2 = Workbook::open_with_password("encrypted.xlsx", "secret")?;
~~~~

**TypeScript**

`saveWithPassword`와 `Workbook.openWithPassword` 모두 `await`로
호출합니다(동기식 `*Sync` 메서드도 제공됩니다).

~~~~ typescript
import { Workbook } from "@sheetkit/node";

// 비밀번호로 저장
const wb = new Workbook();
await wb.saveWithPassword("encrypted.xlsx", "secret");

// 비밀번호로 열기
const wb2 = await Workbook.openWithPassword("encrypted.xlsx", "secret");
~~~~


다음 단계
---------

세부 API 사양과 내부 설계는 다음 문서에서 확인할 수 있습니다.

 -  [API 레퍼런스](./api-reference/index.md): Rust와 TypeScript의 메서드
    시그니처, 옵션, 오류 타입을 설명합니다.
 -  [아키텍처](./architecture.md): 내부 크레이트 구성, XML 파싱 방식, 메모리
    모델을 다룹니다.
 -  [기여 가이드](./contributing.md): 로컬 빌드 환경 설정, 테스트 스위트 실행
    방법, PR 검증 절차를 안내합니다.
