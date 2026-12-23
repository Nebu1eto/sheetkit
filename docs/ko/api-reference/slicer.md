슬라이서
========

슬라이서는 사용자가 Excel 테이블 데이터를 대화형으로 필터링할 수 있는 시각적
필터 컨트롤입니다. SheetKit은 Excel 2010에서 도입된 테이블 기반 슬라이서의
추가, 조회, 삭제를 지원합니다.


슬라이서 작업
-------------

### `add_slicer(sheet, config)` / `addSlicer(sheet, config)`

테이블 열을 필터링하는 슬라이서를 워크시트에 추가합니다.

`add_slicer`와 `addSlicer`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입       | TS 타입          | 설명                             |
| -------------------- | --------------- | ---------------- | -------------------------------- |
| `sheet`              | `&str`          | `string`         | 대상 워크시트 이름               |
| `config`             | `&SlicerConfig` | `JsSlicerConfig` | 테이블 열과 연결할 슬라이서 설정 |

Rust에서 `"Table1"`의 `"Status"` 열을 필터링하는 슬라이서를 `"F1"` 셀에
추가하는 예제입니다.

~~~~ rust
use sheetkit::{SlicerConfig, Workbook};

let mut wb = Workbook::new();
let config = SlicerConfig {
    name: "StatusFilter".to_string(),
    cell: "F1".to_string(),
    table_name: "Table1".to_string(),
    column_name: "Status".to_string(),
    caption: Some("Status".to_string()),
    style: Some("SlicerStyleLight1".to_string()),
    width: Some(200),
    height: Some(200),
    show_caption: Some(true),
    column_count: None,
};
wb.add_slicer("Sheet1", &config)?;
~~~~

TypeScript에서 같은 슬라이서를 추가하는 예제입니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.addSlicer("Sheet1", {
    name: "StatusFilter",
    cell: "F1",
    tableName: "Table1",
    columnName: "Status",
    caption: "Status",
    style: "SlicerStyleLight1",
    width: 200,
    height: 200,
    showCaption: true,
});
~~~~

`sheet`가 없으면 `SheetNotFound`를, `cell`이 잘못되었으면
`InvalidCellReference`를 반환합니다. `name`, `cell`, `table_name`,
`column_name` 중 하나라도 비어 있으면 `InvalidArgument`를 반환합니다. 캐시
이름은 `Slicer_` 뒤에 공백을 `_`로 바꾼 슬라이서 이름을 붙인 것이며, 대소문자와
관계없이 같은 이름의 워크북 범위 정의된 이름이나 테이블이 있어도
`InvalidArgument`를 반환합니다. 같은 `name`의 슬라이서가 이미 있으면
`SlicerAlreadyExists`, `table_name`에 해당하는 테이블이 없으면 `TableNotFound`,
해당 테이블에 `column_name` 열이 없으면 `TableColumnNotFound`를 반환합니다.

### `get_slicers(sheet)` / `getSlicers(sheet)`

워크시트의 모든 슬라이서를 조회합니다. Rust에서는 `Vec<SlicerInfo>`를,
TypeScript에서는 `JsSlicerInfo[]`를 반환합니다.

`get_slicers`와 `getSlicers`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입 | TS 타입  | 설명               |
| -------------------- | --------- | -------- | ------------------ |
| `sheet`              | `&str`    | `string` | 대상 워크시트 이름 |

Rust에서 `Sheet1`의 슬라이서 목록을 조회하는 예제입니다.

~~~~ rust
let slicers = wb.get_slicers("Sheet1")?;
for s in &slicers {
    println!("{}: filtering column '{}'", s.name, s.column_name);
}
~~~~

TypeScript에서 `Sheet1`의 슬라이서 목록을 조회하는 예제입니다.

~~~~ typescript
const slicers = wb.getSlicers("Sheet1");
for (const s of slicers) {
    console.log(`${s.name}: filtering column '${s.columnName}'`);
}
~~~~

`sheet`가 없으면 `SheetNotFound`를 반환합니다.

### `delete_slicer(sheet, name)` / `deleteSlicer(sheet, name)`

워크시트에서 이름으로 슬라이서를 삭제합니다. 슬라이서 정의, 캐시, 콘텐츠 타입
재정의, 드로잉 배치, 관계 항목을 모두 제거합니다. `add_slicer`가 캐시용으로 만든
정의된 이름도 제거하지만, 값을 직접 바꾼 이름과 특정 시트에 속한 이름은
유지합니다.

`delete_slicer`와 `deleteSlicer`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입 | TS 타입  | 설명                      |
| -------------------- | --------- | -------- | ------------------------- |
| `sheet`              | `&str`    | `string` | 대상 워크시트 이름        |
| `name`               | `&str`    | `string` | 삭제할 슬라이서 고유 이름 |

Rust에서 `Sheet1`의 `"StatusFilter"` 슬라이서를 삭제하는 예제입니다.

~~~~ rust
wb.delete_slicer("Sheet1", "StatusFilter")?;
~~~~

TypeScript에서 같은 슬라이서를 삭제하는 예제입니다.

~~~~ typescript
wb.deleteSlicer("Sheet1", "StatusFilter");
~~~~

`sheet`가 없으면 `SheetNotFound`를, `sheet`에 해당 이름의 슬라이서가 없으면
`SlicerNotFound`를 반환합니다.


설정 및 반환 타입
-----------------

### `SlicerConfig`

`SlicerConfig` 구조체(TypeScript에서는 `JsSlicerConfig`)는 슬라이서가 연결될
테이블 열, 위치, 크기, 표시 옵션을 정의합니다.

| 필드 (Rust / TS)               | Rust 타입        | TS 타입    | 설명                                                                    |
| ------------------------------ | ---------------- | ---------- | ----------------------------------------------------------------------- |
| `name`                         | `String`         | `string`   | 슬라이서 고유 이름                                                      |
| `cell`                         | `String`         | `string`   | 왼쪽 위 배치 셀(예: `"F1"`)                                             |
| `table_name` / `tableName`     | `String`         | `string`   | 원본 테이블 이름                                                        |
| `column_name` / `columnName`   | `String`         | `string`   | 필터링할 테이블 열 이름                                                 |
| `caption`                      | `Option<String>` | `string?`  | 캡션 헤더 텍스트(기본값: `column_name` / `columnName`)                  |
| `style`                        | `Option<String>` | `string?`  | 기본 제공 스타일 이름(예: `"SlicerStyleLight1"`)                        |
| `width`                        | `Option<u32>`    | `number?`  | 너비(픽셀 단위, 기본값: `200`)                                          |
| `height`                       | `Option<u32>`    | `number?`  | 높이(픽셀 단위, 기본값: `200`)                                          |
| `show_caption` / `showCaption` | `Option<bool>`   | `boolean?` | 캡션 헤더 표시 여부(미지정 시 XML에서 생략되며 Excel 기본값은 `true`)   |
| `column_count` / `columnCount` | `Option<u32>`    | `number?`  | 슬라이서 항목 표시 열 수(미지정 시 XML에서 생략되며 Excel 기본값은 `1`) |

### `SlicerInfo`

`SlicerInfo` 구조체(TypeScript에서는 `JsSlicerInfo`)는 `get_slicers`나
`getSlicers`가 반환하는 슬라이서 정보를 담습니다.

| 필드 (Rust / TS)             | Rust 타입        | TS 타입   | 설명                      |
| ---------------------------- | ---------------- | --------- | ------------------------- |
| `name`                       | `String`         | `string`  | 슬라이서 이름             |
| `caption`                    | `String`         | `string`  | 표시 캡션                 |
| `table_name` / `tableName`   | `String`         | `string`  | 원본 테이블 이름          |
| `column_name` / `columnName` | `String`         | `string`  | 필터링 중인 열 이름       |
| `style`                      | `Option<String>` | `string?` | 설정된 시각적 스타일 이름 |


슬라이서 스타일
---------------

Excel은 기본 슬라이서 스타일을 제공합니다. `style` 필드에 다음 스타일 이름 중
하나를 전달하세요.

 -  `SlicerStyleLight1` ~ `SlicerStyleLight6`
 -  `SlicerStyleDark1` ~ `SlicerStyleDark6`
 -  `SlicerStyleOther1` ~ `SlicerStyleOther2`


동작 참고 사항
--------------

슬라이서는 Excel 2010 이상의 XML 확장을 사용하며 저장 후 다시 열어도 유지됩니다.

 -  슬라이서가 포함된 파일은 Excel 2010 이전 버전의 스프레드시트
    애플리케이션에서 올바르게 표시되지 않을 수 있습니다.
 -  SheetKit은 각 슬라이서를 `xl/slicers/`와 `xl/slicerCaches/` 파트로 저장하고
    콘텐츠 타입 재정의와 관계를 설정합니다.
 -  동일한 워크시트에 여러 슬라이서를 추가해 각각 다른 테이블 열을 필터링할 수
    있습니다.
 -  슬라이서가 사용 중인 테이블은 삭제할 수 없습니다. 슬라이서를 먼저
    삭제하세요.
 -  연 파일에 있는 피벗 테이블 슬라이서는 테이블 이름이 빈 상태로 조회되며 변경
    없이 저장됩니다.
