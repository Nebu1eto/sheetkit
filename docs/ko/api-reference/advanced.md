고급 기능
=========

이 페이지에서는 워크북 메타데이터, 피벗 테이블, 스파크라인, 테마 색상, 서식
있는 텍스트, 스레드 댓글, VBA 프로젝트 추출, 그리고 Rust 유틸리티 함수를
다룹니다.

이 문서에 포함되어 있던 일부 주제는 전용 레퍼런스 페이지로 분리되었습니다.

 -  **[수식](./formula.md)**: 수식 평가, 전체 열/행 참조, 빈 셀 처리,
    `FormulaLimits`, `CellDataProvider`, 지원 함수 164개를 다룹니다.
 -  **[스트리밍 및 대량 전송](./streaming-and-transfer.md)**: `StreamWriter`,
    `SheetStreamReader`, 대량 행 버퍼 전송, `SheetData`를 다룹니다.
 -  **[보안 및 보호](./security-and-protection.md)**: 암호 기반 파일 암호화 및
    워크북/시트 보호를 다룹니다.
 -  **[레이아웃 및 보기](./layout-and-views.md)**: 틀 고정 및 분할, 페이지
    레이아웃, 시트 보기 옵션, 시트 표시 여부를 다룹니다.
 -  **[오류 및 제한](./errors.md)**: Rust `Error` 50개 배리언트,
    `ResourceLimitError`, TypeScript 오류 처리를 다룹니다.
 -  **[스타일](./style.md)**: 셀 스타일 기본 요소와 그라데이션
    채우기(`GradientFillStyle`, `GradientStop`, `GradientType`)를 다룹니다.


정의된 이름
-----------

정의된 이름(명명된 범위)은 셀 참조나 수식에 상징적인 이름을 연결합니다. 모든
시트에서 참조할 수 있는 워크북 범위와 특정 시트에서만 유효한 시트 범위로
구분됩니다.

### `set_defined_name(name, value, scope, comment)` / `setDefinedName(config)`

정의된 이름을 추가하거나 수정합니다. 같은 이름과 범위를 가진 항목이 이미 있으면
값과 설명이 제자리에서 갱신됩니다.

정의된 이름은 다음 규칙을 따라야 하며, 위반하면 `InvalidDefinedName` 오류가
반환됩니다.

 -  `name`은 유니코드 스칼라 문자 1~255자여야 하며 앞뒤에 공백을 둘 수 없습니다.
 -  `name`은 문자, `_` 또는 `\`로 시작해야 하고 나머지 문자는 문자, 숫자, `_`,
    `.`, `\`만 허용됩니다(`/`, `?`, `*`, `[`, `]` 문자는 사용할 수 없습니다).
 -  `name`에는 대소문자 구분 없이 `R` 또는 `C`, A1 셀 참조, R1C1 참조(`RC`,
    `R1C`, `RC2` 같은 생략형 포함)를 지정할 수 없습니다.
 -  `name`은 대소문자와 범위를 무시하고 워크북 내 테이블 이름이나 테이블 표시
    이름과 겹칠 수 없습니다.
 -  `value`는 비어 있거나 공백으로만 구성될 수 없습니다. 다만 기존 파일의
    `<definedName>` 요소에 텍스트가 비어 있어도 파일은 정상적으로 열리며
    `value`는 `""`로 읽힙니다.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();

// 워크북 범위 이름을 설정합니다.
wb.set_defined_name("SalesTotal", "Sheet1!$B$10", None, None)?;

// 설명이 포함된 시트 범위 이름을 설정합니다.
wb.set_defined_name(
    "LocalRange",
    "Sheet1!$A$1:$D$10",
    Some("Sheet1"),
    Some("Local data range"),
)?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// 워크북 범위 이름을 설정합니다.
wb.setDefinedName({ name: "SalesTotal", value: "Sheet1!$B$10" });

// 설명이 포함된 시트 범위 이름을 설정합니다.
wb.setDefinedName({
    name: "LocalRange",
    value: "Sheet1!$A$1:$D$10",
    scope: "Sheet1",
    comment: "Local data range",
});
~~~~

### `get_defined_name(name, scope)` / `getDefinedName(name, scope?)`

이름과 선택적 시트 범위로 정의된 이름을 조회합니다. 일치하는 항목이 없으면
Rust에서는 `None`, TypeScript에서는 `null`을 반환합니다.

**Rust:**

~~~~ rust
// 워크북 범위 이름을 조회합니다.
if let Some(info) = wb.get_defined_name("SalesTotal", None)? {
    println!("Refers to: {}", info.value);
}

// 시트 범위 이름을 조회합니다.
if let Some(info) = wb.get_defined_name("LocalRange", Some("Sheet1"))? {
    println!("Sheet-scoped: {}", info.value);
}
~~~~

**TypeScript:**

~~~~ typescript
// 워크북 범위 이름을 조회합니다.
const info = wb.getDefinedName("SalesTotal");
if (info) {
    console.log(`Refers to: ${info.value}`);
}

// 시트 범위 이름을 조회합니다.
const local = wb.getDefinedName("LocalRange", "Sheet1");
~~~~

### `get_all_defined_names()` / `getDefinedNames()`

워크북에 등록된 모든 정의된 이름을 가져옵니다.

**Rust:**

~~~~ rust
let names = wb.get_all_defined_names();
for dn in &names {
    println!("{}: {} (scope: {:?})", dn.name, dn.value, dn.scope);
}
~~~~

**TypeScript:**

~~~~ typescript
const names = wb.getDefinedNames();
for (const dn of names) {
    console.log(`${dn.name}: ${dn.value} (scope: ${dn.scope ?? "workbook"})`);
}
~~~~

### `delete_defined_name(name, scope)` / `deleteDefinedName(name, scope?)`

이름과 선택적 시트 범위로 정의된 이름을 삭제합니다. 해당 이름이 없으면 오류를
반환합니다.

**Rust:**

~~~~ rust
wb.delete_defined_name("SalesTotal", None)?;
wb.delete_defined_name("LocalRange", Some("Sheet1"))?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteDefinedName("SalesTotal");
wb.deleteDefinedName("LocalRange", "Sheet1");
~~~~

### `DefinedNameInfo` / `JsDefinedNameInfo`

반환되는 각 항목은 다음 필드를 포함합니다.

| 필드 (Rust / TS) | Rust 타입          | TS 타입   | 설명                                                                                                     |
| ---------------- | ------------------ | --------- | -------------------------------------------------------------------------------------------------------- |
| `name`           | `String`           | `string`  | 정의된 이름                                                                                              |
| `value`          | `String`           | `string`  | 셀 참조 또는 수식                                                                                        |
| `scope`          | `DefinedNameScope` | `string?` | 시트 범위일 때 시트 이름, 워크북 범위일 때 Rust `DefinedNameScope::Workbook` 또는 TypeScript `undefined` |
| `comment`        | `Option<String>`   | `string?` | 선택적 설명                                                                                              |


문서 속성
---------

문서 속성은 워크북 패키지에 핵심 속성, 애플리케이션 속성, 사용자 정의
메타데이터를 저장합니다.

### 핵심 속성

핵심 속성은 제목, 작성자, 타임스탬프 같은 표준 문서
메타데이터(`docProps/core.xml`)를 저장합니다.

#### `set_doc_props(props)` / `setDocProps(props)`

핵심 문서 속성을 설정합니다. 호출할 때마다 `DocProperties`의 모든 필드를
교체하므로 생략한 필드는 제거됩니다. `lastPrinted`, `language`, `version`처럼
대응하는 필드가 없는 속성은 유지됩니다.

**Rust:**

~~~~ rust
use sheetkit::doc_props::DocProperties;
use sheetkit::Workbook;

let mut wb = Workbook::new();
wb.set_doc_props(DocProperties {
    title: Some("Annual Report".to_string()),
    creator: Some("Finance Team".to_string()),
    subject: Some("Financial Summary".to_string()),
    ..Default::default()
});
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setDocProps({
    title: "Annual Report",
    creator: "Finance Team",
    subject: "Financial Summary",
});
~~~~

#### `get_doc_props()` / `getDocProps()`

워크북에서 핵심 문서 속성을 조회합니다.

**Rust:**

~~~~ rust
let props = wb.get_doc_props();
println!("Title: {:?}", props.title);
~~~~

**TypeScript:**

~~~~ typescript
const props = wb.getDocProps();
console.log(props.title);
~~~~

#### `DocProperties` / `JsDocProperties`

핵심 속성은 다음 필드를 지원합니다.

| 필드 (Rust / TS)                      | Rust 타입        | TS 타입   | 설명                             |
| ------------------------------------- | ---------------- | --------- | -------------------------------- |
| `title`                               | `Option<String>` | `string?` | 문서 제목                        |
| `subject`                             | `Option<String>` | `string?` | 문서 주제                        |
| `creator`                             | `Option<String>` | `string?` | 최초 작성자 이름                 |
| `keywords`                            | `Option<String>` | `string?` | 검색 키워드                      |
| `description`                         | `Option<String>` | `string?` | 요약 또는 설명                   |
| `last_modified_by` / `lastModifiedBy` | `Option<String>` | `string?` | 마지막 수정자 이름               |
| `revision`                            | `Option<String>` | `string?` | 수정 번호                        |
| `created`                             | `Option<String>` | `string?` | 생성 타임스탬프(ISO 8601)        |
| `modified`                            | `Option<String>` | `string?` | 마지막 수정 타임스탬프(ISO 8601) |
| `category`                            | `Option<String>` | `string?` | 문서 범주                        |
| `content_status` / `contentStatus`    | `Option<String>` | `string?` | 콘텐츠 상태(예: `"Final"`)       |

### 애플리케이션 속성

애플리케이션 속성은 생성 도구와 조직 메타데이터(`docProps/app.xml`)를
저장합니다.

#### `set_app_props(props)` / `setAppProps(props)`

애플리케이션 속성을 설정합니다. 호출할 때마다 `AppProperties`의 모든 필드를
교체하므로 생략한 필드는 제거됩니다. `HyperlinkBase`, `ScaleCrop`, 시트 제목
목록처럼 대응하는 필드가 없는 속성은 유지됩니다.

**Rust:**

~~~~ rust
use sheetkit::doc_props::AppProperties;

wb.set_app_props(AppProperties {
    application: Some("SheetKit".to_string()),
    company: Some("Acme Corp".to_string()),
    ..Default::default()
});
~~~~

**TypeScript:**

~~~~ typescript
wb.setAppProps({
    application: "SheetKit",
    company: "Acme Corp",
});
~~~~

#### `get_app_props()` / `getAppProps()`

워크북에서 애플리케이션 속성을 조회합니다.

**Rust:**

~~~~ rust
let app_props = wb.get_app_props();
println!("Company: {:?}", app_props.company);
~~~~

**TypeScript:**

~~~~ typescript
const appProps = wb.getAppProps();
console.log(appProps.company);
~~~~

#### `AppProperties` / `JsAppProperties`

애플리케이션 속성은 다음 필드를 지원합니다.

| 필드 (Rust / TS)               | Rust 타입        | TS 타입   | 설명                     |
| ------------------------------ | ---------------- | --------- | ------------------------ |
| `application`                  | `Option<String>` | `string?` | 애플리케이션 이름        |
| `doc_security` / `docSecurity` | `Option<u32>`    | `number?` | 문서 보안 플래그         |
| `company`                      | `Option<String>` | `string?` | 회사 이름                |
| `app_version` / `appVersion`   | `Option<String>` | `string?` | 애플리케이션 버전 문자열 |
| `manager`                      | `Option<String>` | `string?` | 관리자 이름              |
| `template`                     | `Option<String>` | `string?` | 서식 파일 이름           |

### 사용자 정의 속성

사용자 정의 속성은 임의의 키-값 메타데이터(`docProps/custom.xml`)를 저장합니다.

#### `set_custom_property(name, value)` / `setCustomProperty(name, value)`

사용자 정의 속성을 추가하거나 덮어씁니다. Rust의 `CustomPropertyValue`는
`String(String)`, `Int(i32)`, `Float(f64)`, `Bool(bool)`, `DateTime(String)`을
지원합니다. TypeScript에서는 32비트 부호 있는 정수(`i32`) 범위 안의 유한한
정수를 `Int`로, 그 외의 숫자를 `Float`로 저장합니다.

속성을 설정해도 `CustomPropertyValue`로 표현할 수 없는 타입을 포함해 파일의
다른 속성은 모두 유지됩니다. 정의된 이름에 연결되어 있던 속성을 설정하면 연결이
해제됩니다. 연결이 남아 있으면 값이 워크북 내용을 따라 다시 바뀌기 때문입니다.

숫자는 유한해야 합니다. `setCustomProperty`는 `NaN`과 무한대에 대해 오류를
던집니다. Rust에서 `try_set_custom_property`는 `InvalidArgument`를 반환하고
`set_custom_property`는 오류를 무시하며, 두 경우 모두 이전 값이 그대로 남습니다.

**Rust:**

~~~~ rust
use sheetkit::doc_props::CustomPropertyValue;

wb.try_set_custom_property(
    "Department",
    CustomPropertyValue::String("Engineering".to_string()),
)?;
wb.try_set_custom_property("Version", CustomPropertyValue::Int(3))?;
wb.try_set_custom_property("Approved", CustomPropertyValue::Bool(true))?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setCustomProperty("Department", "Engineering");
wb.setCustomProperty("Version", 3);
wb.setCustomProperty("Approved", true);
~~~~

#### `get_custom_property(name)` / `getCustomProperty(name)`

이름으로 사용자 정의 속성을 조회합니다. 해당 속성이 없거나
`CustomPropertyValue`로 표현할 수 없는 타입이면 Rust에서는 `None`,
TypeScript에서는 `null`을 반환합니다.

**Rust:**

~~~~ rust
if let Some(value) = wb.get_custom_property("Department") {
    println!("Department: {:?}", value);
}
~~~~

**TypeScript:**

~~~~ typescript
const value = wb.getCustomProperty("Department");
// value: string | number | boolean | null
~~~~

#### `delete_custom_property(name)` / `deleteCustomProperty(name)`

이름으로 사용자 정의 속성을 삭제합니다. 속성이 실제로 제거되면 `true`를
반환합니다.

**Rust:**

~~~~ rust
let existed: bool = wb.delete_custom_property("Department");
~~~~

**TypeScript:**

~~~~ typescript
const existed: boolean = wb.deleteCustomProperty("Department");
~~~~


피벗 테이블
-----------

피벗 테이블은 원본 셀 범위의 표 데이터를 대상 시트에 구조화된 요약 보고서로
집계합니다.

### `add_pivot_table(config)` / `addPivotTable(config, options?)`

워크북에 피벗 테이블을 추가합니다. Rust에서 순회 한도를 직접 지정하려면
`add_pivot_table_with_limits(config, limits)`를 사용하고, TypeScript에서는 두
번째 인수로 선택적 `TraversalOptions` 객체를 전달하세요.

**Rust:**

~~~~ rust
use sheetkit::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};

let config = PivotTableConfig {
    name: "SalesPivot".to_string(),
    source_sheet: "Data".to_string(),
    source_range: "A1:D100".to_string(),
    target_sheet: "PivotSheet".to_string(),
    target_cell: "A1".to_string(),
    rows: vec![PivotField {
        name: "Region".to_string(),
    }],
    columns: vec![PivotField {
        name: "Quarter".to_string(),
    }],
    data: vec![PivotDataField {
        name: "Revenue".to_string(),
        function: AggregateFunction::Sum,
        display_name: Some("Total Revenue".to_string()),
    }],
};
wb.add_pivot_table(&config)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.addPivotTable({
    name: "SalesPivot",
    sourceSheet: "Data",
    sourceRange: "A1:D100",
    targetSheet: "PivotSheet",
    targetCell: "A1",
    rows: [{ name: "Region" }],
    columns: [{ name: "Quarter" }],
    data: [
        {
            name: "Revenue",
            function: "sum",
            displayName: "Total Revenue",
        },
    ],
});
~~~~

### `get_pivot_tables()` / `getPivotTables()`

워크북에 있는 모든 피벗 테이블을 조회합니다.

**Rust:**

~~~~ rust
let tables = wb.get_pivot_tables();
for t in &tables {
    println!("{}: {}!{} -> {}!{}", t.name, t.source_sheet, t.source_range, t.target_sheet, t.location);
}
~~~~

**TypeScript:**

~~~~ typescript
const tables = wb.getPivotTables();
for (const t of tables) {
    console.log(`${t.name}: ${t.sourceSheet}!${t.sourceRange} -> ${t.targetSheet}!${t.location}`);
}
~~~~

### `delete_pivot_table(name)` / `deletePivotTable(name)`

이름으로 피벗 테이블을 삭제합니다. 이 피벗 테이블의 차트는 일반 차트로 남고,
조건부 서식은 일반 규칙이 됩니다. 다른 피벗 테이블도 필터링하는 슬라이서나 시간
표시 막대에서는 이 피벗 테이블과의 연결만 제거됩니다.

해당 피벗 테이블이 없으면 오류를 반환합니다. 이 피벗 테이블만 필터링하는
슬라이서나 시간 표시 막대가 있으면 아무것도 변경하지 않고 `InvalidArgument`를
반환하며, 메시지에 그 이름이 표시됩니다. 슬라이서는 `delete_slicer` /
`deleteSlicer`로 먼저 삭제하세요. 시간 표시 막대는 SheetKit으로 삭제할 수
없으므로 Excel에서 제거하세요.

**Rust:**

~~~~ rust
wb.delete_pivot_table("SalesPivot")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deletePivotTable("SalesPivot");
~~~~

### `PivotTableConfig` / `JsPivotTableConfig`

`PivotTableConfig`는 피벗 테이블의 원본 데이터와 배치를 정의합니다. `rows`와
`columns`의 각 요소는 `name` 필드(`String` / `string`)만 갖는
`PivotField`(`JsPivotField`)입니다.

| 필드 (Rust / TS)               | Rust 타입             | TS 타입              | 설명                          |
| ------------------------------ | --------------------- | -------------------- | ----------------------------- |
| `name`                         | `String`              | `string`             | 고유 피벗 테이블 이름         |
| `source_sheet` / `sourceSheet` | `String`              | `string`             | 원본 데이터 시트 이름         |
| `source_range` / `sourceRange` | `String`              | `string`             | 원본 셀 범위(예: `"A1:D100"`) |
| `target_sheet` / `targetSheet` | `String`              | `string`             | 대상 시트 이름                |
| `target_cell` / `targetCell`   | `String`              | `string`             | 피벗 테이블의 왼쪽 위 시작 셀 |
| `rows`                         | `Vec<PivotField>`     | `JsPivotField[]`     | 행 축 필드 목록               |
| `columns`                      | `Vec<PivotField>`     | `JsPivotField[]`     | 열 축 필드 목록               |
| `data`                         | `Vec<PivotDataField>` | `JsPivotDataField[]` | 값 필드와 집계 함수 목록      |

### `PivotDataField` / `JsPivotDataField`

`data`의 각 항목은 원본 열 머리글과 적용할 집계 함수를 지정합니다.

| 필드 (Rust / TS)               | Rust 타입           | TS 타입   | 설명                              |
| ------------------------------ | ------------------- | --------- | --------------------------------- |
| `name`                         | `String`            | `string`  | 원본 범위 머리글 행의 열 이름     |
| `function`                     | `AggregateFunction` | `string`  | 값에 적용할 집계 함수             |
| `display_name` / `displayName` | `Option<String>`    | `string?` | 집계 필드의 사용자 지정 표시 이름 |

### `PivotTableInfo` / `JsPivotTableInfo`

`get_pivot_tables`와 `getPivotTables`는 각 피벗 테이블의 메타데이터를
반환합니다.

| 필드 (Rust / TS)               | Rust 타입 | TS 타입  | 설명                              |
| ------------------------------ | --------- | -------- | --------------------------------- |
| `name`                         | `String`  | `string` | 피벗 테이블 이름                  |
| `source_sheet` / `sourceSheet` | `String`  | `string` | 원본 데이터 시트 이름             |
| `source_range` / `sourceRange` | `String`  | `string` | 원본 셀 범위                      |
| `target_sheet` / `targetSheet` | `String`  | `string` | 대상 시트 이름                    |
| `location`                     | `String`  | `string` | 피벗 테이블이 배치된 출력 셀 범위 |

### `AggregateFunction`

SheetKit은 11가지 집계 함수를 지원합니다. TypeScript에서는 대소문자를 구분하지
않고 함수 문자열을 해석하며, 지원하지 않는 값이 들어오면 오류를 발생시킵니다.

| Rust 배리언트                  | TypeScript 값                  | 설명            |
| ------------------------------ | ------------------------------ | --------------- |
| `AggregateFunction::Sum`       | `"sum"`                        | 값의 합계       |
| `AggregateFunction::Count`     | `"count"`                      | 항목 개수       |
| `AggregateFunction::Average`   | `"average"`                    | 산술 평균       |
| `AggregateFunction::Max`       | `"max"`                        | 최댓값          |
| `AggregateFunction::Min`       | `"min"`                        | 최솟값          |
| `AggregateFunction::Product`   | `"product"`                    | 값의 곱         |
| `AggregateFunction::CountNums` | `"countNums"`                  | 숫자 값 개수    |
| `AggregateFunction::StdDev`    | `"stdDev"`                     | 표본 표준편차   |
| `AggregateFunction::StdDevP`   | `"stdDevP"` (또는 `"stdDevp"`) | 모집단 표준편차 |
| `AggregateFunction::Var`       | `"var"`                        | 표본 분산       |
| `AggregateFunction::VarP`      | `"varP"` (또는 `"varp"`)       | 모집단 분산     |


스파크라인
----------

스파크라인은 `x14` 워크시트 확장을 사용해 셀 안에 삽입하는 미니 차트입니다.
SheetKit은 세 가지 스파크라인 유형과 36가지 내장 스타일 프리셋(`0`~`35`)을
지원합니다.

### `add_sparkline(sheet, config)` / `addSparkline(sheet, config)`

워크시트에 스파크라인을 추가합니다.

**Rust:**

~~~~ rust
use sheetkit::{SparklineConfig, SparklineType, Workbook};

let mut wb = Workbook::new();

let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
config.sparkline_type = SparklineType::Column;
config.markers = true;
config.high_point = true;

wb.add_sparkline("Sheet1", &config)?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.addSparkline("Sheet1", {
    dataRange: "Sheet1!A1:A10",
    location: "B1",
    sparklineType: "column",
    markers: true,
    highPoint: true,
});
~~~~

### `get_sparklines(sheet)` / `getSparklines(sheet)`

워크시트에 등록된 모든 스파크라인을 가져옵니다. `style`은 스파크라인 그룹의
색상이 프리셋과 정확히 일치할 때만 설정됩니다. 그 밖의 사용자 지정 색상은
반환되지 않지만, 다른 스파크라인을 추가하거나 제거해도 파일에 그대로 남습니다.

**Rust:**

~~~~ rust
let sparklines = wb.get_sparklines("Sheet1")?;
for s in &sparklines {
    println!("{} -> {}", s.data_range, s.location);
}
~~~~

**TypeScript:**

~~~~ typescript
const sparklines = wb.getSparklines("Sheet1");
for (const s of sparklines) {
    console.log(`${s.dataRange} -> ${s.location}`);
}
~~~~

### `remove_sparkline(sheet, location)` / `removeSparkline(sheet, location)`

대상 셀 참조로 워크시트에서 스파크라인을 제거합니다.

**Rust:**

~~~~ rust
wb.remove_sparkline("Sheet1", "B1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeSparkline("Sheet1", "B1");
~~~~

### `SparklineConfig` / `JsSparklineConfig`

스파크라인 생성과 조회에 사용하는 설정
필드입니다(`SparklineConfig::new(data_range, location)`은 선택적 불리언을
`false`, `sparkline_type`을 `SparklineType::Line`, 선택적 숫자를 `None`으로
초기화합니다).

| 필드 (Rust / TS)                     | Rust 타입       | TS 타입    | 설명                                                                                                                  |
| ------------------------------------ | --------------- | ---------- | --------------------------------------------------------------------------------------------------------------------- |
| `data_range` / `dataRange`           | `String`        | `string`   | 원본 범위, 또는 행 전체나 열 전체. 시트 이름은 수식과 같은 방식으로 표기(예: `"Sheet1!A1:A10"`, `"'My Data'!A1:A10"`) |
| `location`                           | `String`        | `string`   | 대상 셀(예: `"B1"`)                                                                                                   |
| `sparkline_type` / `sparklineType`   | `SparklineType` | `string?`  | 차트 유형(기본값 `Line` / `"line"`)                                                                                   |
| `markers`                            | `bool`          | `boolean?` | 데이터 마커 표시 여부(기본값 `false`)                                                                                 |
| `high_point` / `highPoint`           | `bool`          | `boolean?` | 최댓값 지점 강조 여부(기본값 `false`)                                                                                 |
| `low_point` / `lowPoint`             | `bool`          | `boolean?` | 최솟값 지점 강조 여부(기본값 `false`)                                                                                 |
| `first_point` / `firstPoint`         | `bool`          | `boolean?` | 첫 번째 지점 강조 여부(기본값 `false`)                                                                                |
| `last_point` / `lastPoint`           | `bool`          | `boolean?` | 마지막 지점 강조 여부(기본값 `false`)                                                                                 |
| `negative_points` / `negativePoints` | `bool`          | `boolean?` | 음수 값 강조 여부(기본값 `false`)                                                                                     |
| `show_axis` / `showAxis`             | `bool`          | `boolean?` | 가로축 표시 여부(기본값 `false`)                                                                                      |
| `line_weight` / `lineWeight`         | `Option<f64>`   | `number?`  | 선 두께(포인트 단위)                                                                                                  |
| `style`                              | `Option<u32>`   | `number?`  | 스파크라인 색상 7개를 지정하는 스타일 프리셋(`0`~`35`). 지정하지 않으면 색상을 기록하지 않음                          |

### `SparklineType`

지원되는 스파크라인 배리언트와 OOXML 표현 값입니다.

| 값          | Rust 배리언트            | TypeScript 값                | OOXML 값       |
| ----------- | ------------------------ | ---------------------------- | -------------- |
| 꺾은선형    | `SparklineType::Line`    | `"line"`                     | `기본값(생략)` |
| 세로 막대형 | `SparklineType::Column`  | `"column"`                   | `"column"`     |
| 승패형      | `SparklineType::WinLoss` | `"winloss"` 또는 `"stacked"` | `"stacked"`    |

### 유효성 검사

`add_sparkline`은 전달된 `SparklineConfig`를 검사하며, 다음 조건을 모두
만족하지 않으면 `InvalidArgument`를 반환합니다.

 -  `location`은 단일 셀이어야 합니다.
 -  `data_range`는 셀, 범위, 행 전체, 열 전체 중 하나여야 하며 시트 이름은 선택
    사항입니다. 여러 범위의 합집합, 정의된 이름, 다른 워크북, 여러 시트에 걸친
    범위는 거부됩니다.
 -  `line_weight`를 지정할 때는 유한한 양수여야 합니다.
 -  `style`을 지정할 때는 `0..=35` 범위여야 합니다.

연 파일에 이미 있는 스파크라인은 검사하지 않습니다.

**Rust:**

~~~~ rust
use sheetkit::{SparklineConfig, Workbook};

let mut wb = Workbook::new();
let mut config = SparklineConfig::new("'My Data'!A1:A10", "B1");
config.style = Some(5);
wb.add_sparkline("Sheet1", &config)?;

// 단일 셀이 아니므로 Error::InvalidArgument를 반환합니다.
let invalid = SparklineConfig::new("Sheet1!A1:A10", "B1:B2");
assert!(wb.add_sparkline("Sheet1", &invalid).is_err());
~~~~


테마 색상
---------

SpreadsheetML 테마 색상 슬롯(`0`~`11`)을 선택적 틴트(tint) 보정과 함께 8자리
ARGB 16진수 문자열로 변환합니다. 그라데이션 채우기(`GradientFillStyle`,
`GradientStop`, `GradientType`)는 [스타일](./style.md) 페이지를 참고하세요.

### `get_theme_color(index, tint)` / `getThemeColor(index, tint?)`

SpreadsheetML 인덱스(`0`~`11`)와 선택적 틴트 값으로 테마 색상을 조회합니다.
양수 틴트는 흰색 쪽으로 밝게, 음수 틴트는 검은색 쪽으로 어둡게 조정합니다.
`index`가 범위를 벗어나면 Rust에서는 `None`, TypeScript에서는 `null`을
반환합니다.

| 매개변수 | Rust 타입     | TS 타입                       | 설명                                     |
| -------- | ------------- | ----------------------------- | ---------------------------------------- |
| `index`  | `u32`         | `number`                      | SpreadsheetML 테마 색상 인덱스(`0`~`11`) |
| `tint`   | `Option<f64>` | `number \| null \| undefined` | 선택적 틴트 값(`-1.0..=1.0`)             |

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::new();

// 틴트 없이 accent1 색상을 조회합니다.
let accent = wb.get_theme_color(4, None); // Some("FF4472C4")

// dk1(검은색)을 50% 밝게 조정합니다.
let lightened = wb.get_theme_color(1, Some(0.5)); // Some("FF808080")

// lt1(흰색)을 50% 어둡게 조정합니다.
let darkened = wb.get_theme_color(0, Some(-0.5)); // Some("FF808080")

// 범위를 벗어난 인덱스는 None을 반환합니다.
let invalid = wb.get_theme_color(99, None); // None
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// 틴트 없이 accent1 색상을 조회합니다.
const accent = wb.getThemeColor(4, null); // "FF4472C4"

// dk1(검은색)을 50% 밝게 조정합니다.
const lightened = wb.getThemeColor(1, 0.5); // "FF808080"

// lt1(흰색)을 50% 어둡게 조정합니다.
const darkened = wb.getThemeColor(0, -0.5); // "FF808080"

// 범위를 벗어난 인덱스는 null을 반환합니다.
const invalid = wb.getThemeColor(99, null); // null
~~~~

#### 테마 색상 인덱스

SpreadsheetML 스타일 인덱스는 `lt1`(`0`), `dk1`(`1`), `lt2`(`2`), `dk2`(`3`)
순서 뒤에 `accent1`~`accent6`, `hlink`, `folHlink`를 배치합니다.

| 인덱스 | 슬롯 이름  | 기본 ARGB 색상 |
| ------ | ---------- | -------------- |
| `0`    | `lt1`      | `FFFFFFFF`     |
| `1`    | `dk1`      | `FF000000`     |
| `2`    | `lt2`      | `FFE7E6E6`     |
| `3`    | `dk2`      | `FF44546A`     |
| `4`    | `accent1`  | `FF4472C4`     |
| `5`    | `accent2`  | `FFED7D31`     |
| `6`    | `accent3`  | `FFA5A5A5`     |
| `7`    | `accent4`  | `FFFFC000`     |
| `8`    | `accent5`  | `FF5B9BD5`     |
| `9`    | `accent6`  | `FF70AD47`     |
| `10`   | `hlink`    | `FF0563C1`     |
| `11`   | `folHlink` | `FF954F72`     |


서식 있는 텍스트
----------------

서식 있는 텍스트를 사용하면 한 셀 안에 글꼴, 크기, 굵게, 기울임, 색상이 서로
다른 여러 텍스트 조각(run)을 함께 저장할 수 있습니다.

### `set_cell_rich_text(sheet, cell, runs)` / `setCellRichText(sheet, cell, runs)`

서식이 적용된 텍스트 조각 배열을 셀에 기록합니다. `size`를 지정할 때는 `0`보다
큰 유한한 수여야 하며, `color`는 16진수 색상이어야 하고 대문자
8자리(`FFFF0000`)로 저장됩니다. 그 밖의 색상 텍스트는 `InvalidArgument`를
반환하고 아무것도 변경하지 않습니다. 파일에서 읽은 run에 잘못된 색상이 있을
때도 마찬가지이므로, 다시 쓰기 전에 `color`를 바꾸거나 지우세요.

**Rust:**

~~~~ rust
use sheetkit::{RichTextRun, Workbook};

let mut wb = Workbook::new();
let runs = vec![
    RichTextRun {
        text: "Bold text".to_string(),
        font: Some("Arial".to_string()),
        size: Some(14.0),
        bold: true,
        italic: false,
        color: Some("#FF0000".to_string()),
    },
    RichTextRun {
        text: " normal text".to_string(),
        font: None,
        size: None,
        bold: false,
        italic: false,
        color: None,
    },
];
wb.set_cell_rich_text("Sheet1", "A1", runs)?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellRichText("Sheet1", "A1", [
    { text: "Bold text", font: "Arial", size: 14, bold: true, color: "#FF0000" },
    { text: " normal text" },
]);
~~~~

### `get_cell_rich_text(sheet, cell)` / `getCellRichText(sheet, cell)`

셀에 저장된 서식 있는 텍스트 조각을 조회합니다. 셀에 서식 있는 텍스트가 들어
있지 않으면 Rust에서는 `None`, TypeScript에서는 `null`을 반환합니다.

**Rust:**

~~~~ rust
if let Some(runs) = wb.get_cell_rich_text("Sheet1", "A1")? {
    for run in &runs {
        println!("Text: {:?}, Bold: {}", run.text, run.bold);
    }
}
~~~~

**TypeScript:**

~~~~ typescript
const runs = wb.getCellRichText("Sheet1", "A1");
if (runs) {
    for (const run of runs) {
        console.log(`Text: ${run.text}, Bold: ${run.bold ?? false}`);
    }
}
~~~~

### `RichTextRun` / `JsRichTextRun`

각 요소는 텍스트 한 구간과 서식 속성을 나타냅니다.

| 필드 (Rust / TS) | Rust 타입        | TS 타입    | 설명                                                                                          |
| ---------------- | ---------------- | ---------- | --------------------------------------------------------------------------------------------- |
| `text`           | `String`         | `string`   | 이 구간의 일반 텍스트 내용                                                                    |
| `font`           | `Option<String>` | `string?`  | 글꼴 이름(예: `"Arial"`)                                                                      |
| `size`           | `Option<f64>`    | `number?`  | 글꼴 크기(포인트, 유한한 양수)                                                                |
| `bold`           | `bool`           | `boolean?` | 굵게 표시 여부                                                                                |
| `italic`         | `bool`           | `boolean?` | 기울임꼴 표시 여부                                                                            |
| `color`          | `Option<String>` | `string?`  | `RRGGBB` 또는 `AARRGGBB` 16진수 색상. `#`은 생략 가능(예: `"#FF0000"`). `"FFFF0000"`으로 읽힘 |

### `CellValue::RichString` (Rust 전용)

서식 있는 텍스트 셀은 `CellValue::RichString(Vec<RichTextRun>)` 배리언트를
사용합니다. `Display`로 변환하거나 서식을 적용하면 모든 조각의 텍스트가 이어
붙은 일반 문자열이 반환됩니다.

~~~~ rust
use sheetkit::CellValue;

if let CellValue::RichString(runs) = wb.get_cell_value("Sheet1", "A1")? {
    println!("Rich text with {} runs", runs.len());
}
~~~~

### `rich_text_to_plain(runs)` (Rust 전용)

슬라이스에 포함된 모든 텍스트 조각을 하나의 일반 문자열로 합칩니다.

~~~~ rust
use sheetkit::rich_text_to_plain;

let plain = rich_text_to_plain(&runs);
~~~~


스레드 댓글
-----------

스레드 댓글(Excel 2019+)은 답글, 공유 작성자 목록(`Person`) 기반의 작성자 추적,
해결 상태를 지원하는 대화형 스레드입니다. 기존 메모와는 별도로
`xl/threadedComments/threadedComment{N}.xml`에 저장되며 Excel 호환용 자리
표시자 메모가 함께 유지됩니다. 한 셀에는 일반 메모와 스레드 댓글 중 하나만 둘
수 있으므로, 이미 일반 메모가 있는 셀에 스레드 댓글을 추가하면 오류를
반환합니다.

각 셀에는 스레드를 하나만, 즉 루트 댓글 하나와 그 답글만 둘 수 있습니다. 셀
인수로는 `"b2"`나 `"$B$2"`처럼 모든 A1 표기를 사용할 수 있습니다.

> **개인정보:** 댓글 작성자의 이름과 계정 식별자는 워크북의 작성자 목록에
> 저장됩니다. 댓글이나 댓글이 있는 시트를 삭제해도 이 정보는 파일에 남습니다.

### `add_threaded_comment(sheet, cell, input)` / `addThreadedComment(sheet, cell, input)`

셀에 스레드 댓글이나 답글을 추가하고 생성된 댓글 ID를 반환합니다. `author`가
작성자 목록에 없으면 자동으로 등록됩니다.

셀에 두 번째 루트 댓글을 추가하거나 다른 셀에 있는 댓글을 부모로 답글을
추가하면 `InvalidArgument`를 반환합니다. 답글에 대한 답글은 스레드의 루트
댓글에 연결됩니다.

**Rust:**

~~~~ rust
use sheetkit::{ThreadedCommentInput, Workbook};

let mut wb = Workbook::new();
let comment_id = wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Alice".into(),
        text: "Review this value.".into(),
        parent_id: None,
    },
)?;

// 기존 댓글에 답글을 추가합니다.
wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Bob".into(),
        text: "Looks correct.".into(),
        parent_id: Some(comment_id.clone()),
    },
)?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const commentId = wb.addThreadedComment("Sheet1", "A1", {
    author: "Alice",
    text: "Review this value.",
});

// 기존 댓글에 답글을 추가합니다.
wb.addThreadedComment("Sheet1", "A1", {
    author: "Bob",
    text: "Looks correct.",
    parentId: commentId,
});
~~~~

### `get_threaded_comments(sheet)` / `getThreadedComments(sheet)`

시트의 모든 스레드 댓글을 조회합니다.

반환되는 댓글마다 참조된 작성자 항목의 표시 이름이 복사됩니다. 신뢰할 수 없는
워크북에서는 한 번의 호출에서 같은 작성자 항목을 처음 참조한 뒤 추가로 복사할
때마다 호출당 256 MiB 출력 한도에 포함되며, 이 한도를 넘기면 데이터를 복사하기
전에 `resource_limit_exceeded` 오류(operation `data_traverse`, category
`output`, dimension `output_bytes`)로 실패합니다.

**Rust:**

~~~~ rust
let comments = wb.get_threaded_comments("Sheet1")?;
for c in &comments {
    println!("{}: {} (by {})", c.cell_ref, c.text, c.author);
}
~~~~

**TypeScript:**

~~~~ typescript
const comments = wb.getThreadedComments("Sheet1");
for (const c of comments) {
    console.log(`${c.cellRef}: ${c.text} (by ${c.author})`);
}
~~~~

### `get_threaded_comments_by_cell(sheet, cell)` / `getThreadedCommentsByCell(sheet, cell)`

특정 셀의 스레드 댓글을 조회합니다. 신뢰할 수 없는 워크북에는 동일한 호출당 256
MiB 출력 한도가 적용됩니다.

**Rust:**

~~~~ rust
let comments = wb.get_threaded_comments_by_cell("Sheet1", "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
const comments = wb.getThreadedCommentsByCell("Sheet1", "A1");
~~~~

### `delete_threaded_comment(sheet, comment_id)` / `deleteThreadedComment(sheet, commentId)`

댓글 ID로 스레드 댓글과 그에 달린 모든 답글을 삭제합니다. 해당 ID가 없으면
오류를 반환합니다.

**Rust:**

~~~~ rust
wb.delete_threaded_comment("Sheet1", &comment_id)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteThreadedComment("Sheet1", commentId);
~~~~

### `resolve_threaded_comment(sheet, comment_id, done)` / `resolveThreadedComment(sheet, commentId, done)`

스레드 댓글의 해결(`done`) 상태를 설정합니다. 해당 ID가 없으면 오류를
반환합니다.

**Rust:**

~~~~ rust
wb.resolve_threaded_comment("Sheet1", &comment_id, true)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.resolveThreadedComment("Sheet1", commentId, true);
~~~~

### `try_add_person(input)` / `addPerson(input)`

공유 작성자 목록에 작성자(`Person`)를 추가하고 ID를 반환합니다. 동일한
`display_name` / `displayName`을 가진 작성자가 연 파일에 있던 작성자를 포함해
이미 있으면 기존 ID를 반환합니다. 워크북에 스레드가 없어도 목록은 저장됩니다.

연 파일의 작성자 목록을 읽을 수 없으면 실패합니다. Rust의 `add_person`은 같은
작업을 하지만 이 오류를 반환하지 않습니다. 이 경우 저장할 때 기존 목록이
유지되고 추가한 작성자는 기록되지 않습니다.

**Rust:**

~~~~ rust
use sheetkit::PersonInput;

let person_id = wb.try_add_person(&PersonInput {
    display_name: "Alice".into(),
    user_id: Some("alice@example.com".into()),
    provider_id: Some("ADAL".into()),
})?;
~~~~

**TypeScript:**

~~~~ typescript
const personId = wb.addPerson({
    displayName: "Alice",
    userId: "alice@example.com",
    providerId: "ADAL",
});
~~~~

### `get_persons()` / `getPersons()`

워크북의 공유 작성자 목록에 등록된 모든 작성자(`Person`)를 반환합니다.

**Rust:**

~~~~ rust
let persons = wb.get_persons();
~~~~

**TypeScript:**

~~~~ typescript
const persons = wb.getPersons();
~~~~

### `ThreadedCommentInput` / `JsThreadedCommentInput`

스레드 댓글이나 답글을 추가할 때 전달하는 입력 구조입니다.

| 필드 (Rust / TS)         | Rust 타입        | TS 타입   | 설명                                      |
| ------------------------ | ---------------- | --------- | ----------------------------------------- |
| `author`                 | `String`         | `string`  | 작성자 표시 이름(목록에 없으면 자동 추가) |
| `text`                   | `String`         | `string`  | 댓글 본문 텍스트                          |
| `parent_id` / `parentId` | `Option<String>` | `string?` | 답글일 때 부모 댓글 ID                    |

### `ThreadedCommentData` / `JsThreadedCommentData`

각 스레드 댓글에 대해 반환되는 출력 구조입니다.

| 필드 (Rust / TS)         | Rust 타입        | TS 타입   | 설명                    |
| ------------------------ | ---------------- | --------- | ----------------------- |
| `id`                     | `String`         | `string`  | 고유 댓글 ID            |
| `cell_ref` / `cellRef`   | `String`         | `string`  | 셀 참조(예: `"A1"`)     |
| `text`                   | `String`         | `string`  | 댓글 본문 텍스트        |
| `author`                 | `String`         | `string`  | 작성자 표시 이름        |
| `person_id` / `personId` | `String`         | `string`  | 참조된 작성자 ID        |
| `date_time` / `dateTime` | `String`         | `string`  | ISO 8601 UTC 타임스탬프 |
| `parent_id` / `parentId` | `Option<String>` | `string?` | 답글일 때 부모 댓글 ID  |
| `done`                   | `bool`           | `boolean` | 해결 상태               |

### `PersonInput` / `JsPersonInput`

작성자(`Person`)를 등록할 때 전달하는 입력 구조입니다.

| 필드 (Rust / TS)               | Rust 타입        | TS 타입   | 설명                           |
| ------------------------------ | ---------------- | --------- | ------------------------------ |
| `display_name` / `displayName` | `String`         | `string`  | 작성자 표시 이름               |
| `user_id` / `userId`           | `Option<String>` | `string?` | 사용자 식별자(예: 이메일 주소) |
| `provider_id` / `providerId`   | `Option<String>` | `string?` | 인증 공급자 ID                 |

### `PersonData` / `JsPersonData`

각 작성자(`Person`) 항목에 대해 반환되는 출력 구조입니다.

| 필드 (Rust / TS)               | Rust 타입        | TS 타입   | 설명             |
| ------------------------------ | ---------------- | --------- | ---------------- |
| `id`                           | `String`         | `string`  | 고유 작성자 ID   |
| `display_name` / `displayName` | `String`         | `string`  | 작성자 표시 이름 |
| `user_id` / `userId`           | `Option<String>` | `string?` | 사용자 식별자    |
| `provider_id` / `providerId`   | `Option<String>` | `string?` | 인증 공급자 ID   |


VBA 프로젝트 추출
-----------------

`.xlsm` 워크북 내부(`xl/vbaProject.bin`)에 저장된 VBA 매크로를 읽기 전용으로
조회할 수 있습니다.

### `get_vba_project()` / `getVbaProject()`

`xl/vbaProject.bin`의 원시 바이너리 데이터를 반환합니다. VBA 프로젝트가 없는
워크북이면 Rust에서는 `None`, TypeScript에서는 `null`을 반환합니다. TypeScript
반환 타입은 Node.js에서 `Buffer | null`, 브라우저에서 `Uint8Array | null`입니다.

**Rust:**

~~~~ rust
let raw: Option<&[u8]> = wb.get_vba_project();
~~~~

**TypeScript:**

~~~~ typescript
const raw = wb.getVbaProject();
~~~~

### `get_vba_modules()` / `getVbaModules(limits?)`

`xl/vbaProject.bin`의 OLE/CFB 컨테이너를 파싱하고 각 모듈의 소스 코드 압축을
해제해, 추출된 모듈과 치명적이지 않은 경고를 담은
`VbaProject`(`JsVbaProject`)를 반환합니다. VBA 프로젝트가 없으면
`None`/`null`을 반환하며, 컨테이너가 손상되었거나 리소스 한도를 초과하면 오류를
반환합니다. Rust에서는 `get_vba_modules_with_limits(limits)`로 `VbaLimits`를
직접 지정할 수 있습니다.

코드 페이지 1252(Windows-1252)와 65001(UTF-8) 소스는 손실 없이 디코딩됩니다.
반면 CP932, CP949, CP936 소스는 손실 디코딩으로 처리됩니다. ASCII
문자(CP932에서는 반각 가타카나 포함)는 그대로 유지되고, 그 밖의 더블바이트
문자는 `U+FFFD`로 대체되며 영향받은 모듈별 치환 횟수가 `warnings`에 기록됩니다.
지원되지 않는 코드 페이지는 경고를 남긴 뒤 손실 UTF-8 방식으로 디코딩됩니다.
모듈 이름은 유니코드 스트림 이름 레코드가 있으면 그 값을 우선 사용합니다. 모듈
유형은 모듈 이름이 아니라 프로젝트의 모듈 목록에서 가져오므로 현지화된
파일에서도 올바르게 판별됩니다.

**Rust:**

~~~~ rust
if let Some(project) = wb.get_vba_modules()? {
    for m in &project.modules {
        println!("{}: {:?}", m.name, m.module_type);
        println!("{}", m.source_code);
    }
    for warning in &project.warnings {
        eprintln!("VBA warning: {warning}");
    }
}
~~~~

**TypeScript:**

~~~~ typescript
const project = wb.getVbaModules();
if (project) {
    for (const m of project.modules) {
        console.log(`${m.name}: ${m.moduleType}`);
        console.log(m.sourceCode);
    }
    for (const warning of project.warnings) {
        console.warn(`VBA warning: ${warning}`);
    }
}
~~~~

### `VbaProject` / `JsVbaProject`

`get_vba_modules`와 `getVbaModules`는 다음 컨테이너 객체를 반환합니다.

| 필드 (Rust / TS) | Rust 타입        | TS 타입         | 설명                              |
| ---------------- | ---------------- | --------------- | --------------------------------- |
| `modules`        | `Vec<VbaModule>` | `JsVbaModule[]` | 추출된 VBA 모듈 목록              |
| `warnings`       | `Vec<String>`    | `string[]`      | 추출 중 기록된 비치명적 경고 목록 |

### `VbaModule` / `JsVbaModule`

추출된 각 모듈은 다음 필드를 포함합니다.

| 필드 (Rust / TS)             | Rust 타입       | TS 타입  | 설명                                                                                                                          |
| ---------------------------- | --------------- | -------- | ----------------------------------------------------------------------------------------------------------------------------- |
| `name`                       | `String`        | `string` | 모듈 이름(예: `"Module1"`)                                                                                                    |
| `source_code` / `sourceCode` | `String`        | `string` | 압축 해제된 VBA 소스 코드                                                                                                     |
| `module_type` / `moduleType` | `VbaModuleType` | `string` | `Standard`/`"standard"`, `Class`/`"class"`, `Form`/`"form"`, `Document`/`"document"`, `ThisWorkbook`/`"thisWorkbook"` 중 하나 |


유틸리티 함수
-------------

이 섹션의 보조 함수는 Rust 크레이트(`sheetkit::utils::cell_ref` 및
`sheetkit::cell`)에서만 제공됩니다.

### 셀 참조 유틸리티 (Rust 전용)

#### `cell_name_to_coordinates(cell)`

A1 형식의 셀 참조를 1부터 시작하는 `(col, row)` 좌표로 변환합니다. 파싱
과정에서 절대 참조 기호(`$`)는 제거됩니다.

~~~~ rust
use sheetkit::utils::cell_ref::cell_name_to_coordinates;

let (col, row) = cell_name_to_coordinates("B3")?;
assert_eq!((col, row), (2, 3));

// 절대 참조 기호($)도 지원합니다.
let (col, row) = cell_name_to_coordinates("$AA$100")?;
assert_eq!((col, row), (27, 100));
~~~~

#### `coordinates_to_cell_name(col, row)`

1부터 시작하는 `(col, row)` 좌표를 A1 형식의 셀 참조로 변환합니다.

~~~~ rust
use sheetkit::utils::cell_ref::coordinates_to_cell_name;

let name = coordinates_to_cell_name(2, 3)?;
assert_eq!(name, "B3");
~~~~

#### `column_name_to_number(name)`

열 문자(`"A"`~`"XFD"`)를 1부터 시작하는 열 번호(`1..=16_384`)로 변환합니다.

~~~~ rust
use sheetkit::utils::cell_ref::column_name_to_number;

assert_eq!(column_name_to_number("A")?, 1);
assert_eq!(column_name_to_number("Z")?, 26);
assert_eq!(column_name_to_number("AA")?, 27);
assert_eq!(column_name_to_number("XFD")?, 16_384);
~~~~

#### `column_number_to_name(num)`

1부터 시작하는 열 번호(`1..=16_384`)를 열 문자로 변환합니다.

~~~~ rust
use sheetkit::utils::cell_ref::column_number_to_name;

assert_eq!(column_number_to_name(1)?, "A");
assert_eq!(column_number_to_name(26)?, "Z");
assert_eq!(column_number_to_name(27)?, "AA");
assert_eq!(column_number_to_name(16_384)?, "XFD");
~~~~

### 날짜 변환 함수 (Rust 전용)

`sheetkit::cell`에 정의되어 있으며 `sheetkit` 크레이트 루트에서도 다시
내보냅니다.

 -  `date_to_serial(jiff::civil::Date) -> f64`: `jiff::civil::Date`를 Excel
    날짜 시리얼 번호로 변환합니다.
 -  `datetime_to_serial(jiff::civil::DateTime) -> f64`:
    `jiff::civil::DateTime`을 시각 소수부가 포함된 Excel 날짜 시리얼 번호로
    변환합니다(초 미만 정밀도는 무시됩니다).
 -  `serial_to_date(f64) -> Option<jiff::civil::Date>`: 날짜 시리얼 번호를 정수
    일수로 내림해 `jiff::civil::Date`를 반환합니다.
    `1..=2,958,465`(`1900-01-01`~`9999-12-31`) 범위를 지원합니다.
 -  `serial_to_datetime(f64) -> Option<jiff::civil::DateTime>`:
    `1..=2,958,465`(`1900-01-01`~`9999-12-31`) 범위의 날짜 시리얼 번호를 시각
    소수부를 가장 가까운 초로 반올림한 `jiff::civil::DateTime`으로 변환합니다.

`CellValue`는 `From<jiff::civil::Date>`와 `From<jiff::civil::DateTime>`을
구현하며, `jiff::civil::Date`와 `jiff::civil::DateTime`은 모두 serde 직렬화를
지원합니다.

~~~~ rust
use sheetkit::cell::{date_to_serial, serial_to_date};

let date = jiff::civil::date(2025, 6, 15);
let serial = date_to_serial(date);
assert_eq!(serial_to_date(serial), Some(date));
~~~~

Excel의 1900 날짜 체계는 실제로 존재하지 않는 1900년 2월 29일을 윤일로
취급합니다. 이 함수들은 그 오차를 반영해 1900년 3월 1일을 시리얼 번호 `61`로
계산하며, `serial_to_date`와 `serial_to_datetime`은 시리얼 번호 `60`을
`1900-02-28`로 매핑합니다. 이 함수들은 항상 1900 체계를 사용합니다. 파일이 1904
체계를 사용하더라도 `CellValue::Date`는 모든 워크북에서 1900 시리얼입니다.
[1904 날짜 체계](./cell.md#_1904-날짜-체계)를 참고하세요.

날짜 변환 경계 규칙은 다음과 같습니다.

 -  `date_to_serial`, `datetime_to_serial`, `CellValue::from`은
    `-9999..=9999`년 범위의 `jiff::civil::Date`와 `jiff::civil::DateTime` 값을
    받습니다.
 -  `serial_to_date`와 `serial_to_datetime`은 유한하지 않은 값, `1` 미만인 값,
    내림 결과가 `2,958,466` 이상인 값(`2,958,465.5`는 여전히 `9999-12-31`로
    변환됩니다)에 대해 `None`을 반환합니다. `serial_to_datetime`은 반올림된
    시각이 `24:00:00`에 도달할 때도 `None`을 반환합니다.
 -  새로 기록되는 `StreamWriter` 날짜 셀과 캐시된 수식 날짜 결과는
    `1900..=9999`년 범위에서 반올림 시각이 `24:00:00` 미만인
    `YYYY-MM-DDTHH:MM:SS`로 변환될 때만 `t="d"`로 저장됩니다. 기존 워크북에서
    읽어 들인 변경되지 않은 `t="d"` 셀은 저장 시 그대로 유지됩니다.
 -  `DATE` 수식 함수는 시리얼 번호 `0` 이전의 날짜에 대해 `#NUM!`을 반환합니다.
    TypeScript 날짜 범위는
    [DateValue (TypeScript)](./cell.md#datevalue-typescript)을 참고하세요.

### 날짜 서식 판별 함수 (Rust 전용)

#### `is_date_num_fmt(num_fmt_id)`

내장 숫자 서식 ID가 날짜 또는 시간 서식(`14..=22`, `45..=47`)이면 `true`를
반환합니다.

~~~~ rust
use sheetkit::is_date_num_fmt;

assert!(is_date_num_fmt(14));   // m/d/yyyy
assert!(is_date_num_fmt(22));   // m/d/yyyy h:mm
assert!(!is_date_num_fmt(0));   // General
assert!(!is_date_num_fmt(49));  // @
~~~~

#### `is_date_format_code(code)`

사용자 지정 숫자 서식 문자열의 첫 두 섹션 중 하나에 날짜/시간 토큰(`y`, `m`,
`d`, `h`, `s`)이 포함되어 있으면 `true`를 반환합니다. 따옴표로 묶인 리터럴,
이스케이프 문자와 채움 문자, 경과 시간(`[h]`, `[m]`, `[s]`)을 제외한 대괄호
부분은 무시합니다. 4,096바이트보다 긴 서식 코드는 날짜로 취급하지 않습니다.

~~~~ rust
use sheetkit::is_date_format_code;

assert!(is_date_format_code("yyyy-mm-dd"));
assert!(is_date_format_code("h:mm:ss AM/PM"));
assert!(!is_date_format_code("#,##0.00"));
assert!(!is_date_format_code("\"year\" 0"));
~~~~
