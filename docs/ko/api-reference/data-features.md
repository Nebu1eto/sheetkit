데이터 기능
===========

이 문서는 Rust와 TypeScript에서 사용하는 셀 병합, 하이퍼링크, 데이터 유효성
검사, 메모, 자동 필터, 조건부 서식, Excel 테이블, 데이터 변환 유틸리티 API를
다룹니다.

시각 요소와 대화형 워크시트 요소는 다음 개별 문서를 참고하세요.

 -  [차트](./chart.md)
 -  [이미지](./image.md)
 -  [도형](./shape.md)
 -  [슬라이서](./slicer.md)
 -  [양식 컨트롤](./form-control.md)


셀 병합
-------

셀 병합은 직사각형 셀 범위를 하나의 시각적 셀로 합칩니다.

### `merge_cells(sheet, top_left, bottom_right)` / `mergeCells(sheet, topLeft, bottomRight)`

왼쪽 위 셀과 오른쪽 아래 셀로 지정한 범위를 병합합니다. 지정한 범위가 기존 병합
영역과 겹치면 오류를 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::open("report.xlsx")?;
wb.merge_cells("Sheet1", "A1", "C3")?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx");
wb.mergeCells("Sheet1", "A1", "C3");
~~~~

### `unmerge_cell(sheet, reference)` / `unmergeCell(sheet, reference)`

병합된 셀 범위를 해제합니다. `reference` 인수는 병합된 정확한 범위 문자열(예:
`"A1:C3"`)과 일치해야 합니다.

**Rust:**

~~~~ rust
wb.unmerge_cell("Sheet1", "A1:C3")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.unmergeCell("Sheet1", "A1:C3");
~~~~

### `get_merge_cells(sheet)` / `getMergeCells(sheet)`

시트의 모든 병합 셀 범위를 문자열 목록으로 반환합니다.

**Rust:**

~~~~ rust
let ranges: Vec<String> = wb.get_merge_cells("Sheet1")?;
// 예: ["A1:C3", "E5:F6"]
~~~~

**TypeScript:**

~~~~ typescript
const ranges: string[] = wb.getMergeCells("Sheet1");
~~~~


하이퍼링크
----------

하이퍼링크는 셀을 외부 URL, 내부 시트 참조, 이메일 주소에 연결합니다.

### `set_cell_hyperlink(sheet, cell, link, display, tooltip)` / `setCellHyperlink(sheet, cell, opts, policy?)`

셀이나 범위에 하이퍼링크를 설정합니다.

**Rust:**

~~~~ rust
use sheetkit::hyperlink::HyperlinkType;

// 외부 URL
wb.set_cell_hyperlink(
    "Sheet1",
    "A1",
    HyperlinkType::External("https://example.com".into()),
    Some("Example"),
    Some("Click to visit"),
)?;

// 내부 시트 참조
wb.set_cell_hyperlink(
    "Sheet1",
    "B1",
    HyperlinkType::Internal("Sheet2!A1".into()),
    None,
    None,
)?;

// 이메일
wb.set_cell_hyperlink(
    "Sheet1",
    "C1",
    HyperlinkType::Email("mailto:user@example.com".into()),
    None,
    None,
)?;
~~~~

**TypeScript:**

~~~~ typescript
// 외부 URL
wb.setCellHyperlink("Sheet1", "A1", {
    linkType: "external",
    target: "https://example.com",
    display: "Example",
    tooltip: "Click to visit",
});

// 내부 시트 참조
wb.setCellHyperlink("Sheet1", "B1", {
    linkType: "internal",
    target: "Sheet2!A1",
});

// 이메일
wb.setCellHyperlink("Sheet1", "C1", {
    linkType: "email",
    target: "mailto:user@example.com",
});
~~~~

하이퍼링크 입력은 다음 규칙을 따릅니다.

 -  **셀 참조:** `cell`은 `"b2"`, `"$B$2"`, `"$b2:c$3"`처럼 어떤 A1 표기의 단일
    셀이나 왼쪽 위에서 오른쪽 아래로 이어지는 범위를 모두 허용합니다.
    SheetKit은 이를 표준 형태(`"B2"`, `"B2:C3"`)로 정규화해 저장하며, 이전
    표기와 관계없이 같은 대상의 기존 링크를 교체합니다. 모서리 순서가
    잘못되었거나 문법이 틀리면 `InvalidCellReference` 오류를 반환합니다.
 -  **길이 및 문자 제한:** 대상과 내부 위치는 비어 있지 않아야 하며 최대 2,084
    UTF-16 코드 유닛, 표시 텍스트는 최대 2,084, 툴팁은 최대 255 코드 유닛까지
    허용됩니다(Office 기준 한도). 이메일 대상은 `mailto:`로 시작해야 하며, 외부
    또는 이메일 대상에는 `TAB`을 포함한 제어 문자가 들어갈 수 없습니다. 그 밖의
    잘못된 값은 `InvalidArgument` 오류를 반환합니다.
 -  **XML 저장 방식:** 외부 URL과 이메일 링크는 워크시트 `.rels` 파일에
    `TargetMode="External"`로 저장되며, 내부 시트 링크는 `location` 속성만
    사용합니다.

> **보안:** SheetKit은 호출자의 의도를 알 수 없으므로 기본적으로 모든 URI
> 스킴을 그대로 기록합니다. `file:` URL이나 `\\host\share\x.xlsx` 같은 UNC
> 경로는 링크를 클릭할 때 Windows 자격 증명을 해당 호스트로 전송할 수 있고,
> `ms-excel:`, `search-ms:` 같은 사용자 지정 스킴은 로컬 프로그램을 실행합니다.
> 신뢰할 수 없는 입력에는 `HyperlinkPolicy`(Rust) 또는 `policy`
> 인수(TypeScript)로 스킴 허용 목록을 적용해, 허용되지 않은 스킴과 다른
> 워크북을 가리키는 내부 위치를 거부하세요.

신뢰할 수 없는 대상을 쓸 때는 다음과 같이 허용 목록을 적용하세요.

**Rust:**

~~~~ rust
use sheetkit::hyperlink::{HyperlinkPolicy, HyperlinkType};

let user_url = "https://example.com/".to_string();
let link = HyperlinkType::External(user_url);
HyperlinkPolicy::web().check(&link)?; // http, https, mailto 허용
wb.set_cell_hyperlink("Sheet1", "A1", link, None, None)?;
~~~~

**TypeScript:**

~~~~ typescript
const userUrl = "https://example.com/";
wb.setCellHyperlink(
    "Sheet1",
    "A1",
    { linkType: "external", target: userUrl },
    { allowedSchemes: ["http", "https", "mailto"] },
);
~~~~

### `set_cell_hyperlinks(sheet, links)` / `setCellHyperlinks(sheet, links, policy?)`

한 번의 호출로 하이퍼링크 여러 개를 설정합니다. 결과는 각 항목에 대해
`set_cell_hyperlink`를 순서대로 호출한 것과 같지만, 기존 링크를 많이 교체할
때는 한 번에 호출하는 편이 비용이 적게 듭니다. 모든 항목을 먼저 검사하며,
잘못된 항목이 있으면 해당 오류를 반환하고 시트를 변경하지 않습니다.

Rust에서 각 항목은 셀, `HyperlinkType`, 선택적 표시 텍스트, 선택적 툴팁으로
이루어진 튜플입니다. TypeScript에서 각 항목은 `cell`과
[`JsHyperlinkOptions`](#jshyperlinkoptions-typescript)의 필드를 가진
`JsCellHyperlink` 객체이며, `policy`는 모든 항목에 적용됩니다.

**Rust:**

~~~~ rust
use sheetkit::{HyperlinkType, Workbook};

let mut wb = Workbook::new();
wb.set_cell_hyperlinks(
    "Sheet1",
    &[
        ("A1", HyperlinkType::External("https://example.com".into()), Some("Example"), None),
        ("A2", HyperlinkType::Internal("Sheet1!C5".into()), None, Some("Go to C5")),
    ],
)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setCellHyperlinks("Sheet1", [
  { cell: "A1", linkType: "external", target: "https://example.com", display: "Example" },
  { cell: "A2", linkType: "internal", target: "Sheet1!C5", tooltip: "Go to C5" },
]);
~~~~

### `get_cell_hyperlink(sheet, cell)` / `getCellHyperlink(sheet, cell)`

셀의 하이퍼링크 정보를 가져옵니다. 하이퍼링크가 없으면 `None` / `null`을
반환합니다. `cell`은 어떤 A1 표기로 지정해도 되므로 `"b2"`나 `"$B$2"`로도
`"B2"`에 저장된 링크를 조회할 수 있습니다. 파일에 위치가 따로 저장된 외부
링크는 `target#location` 형태로 반환됩니다. 이 위치는 다른 파일에 속하므로 시트
이름을 바꾸거나 행과 열을 편집해도 바뀌지 않습니다. `mailto:`는 대소문자와
관계없이 이메일 링크로 인식합니다.

**Rust:**

~~~~ rust
if let Some(info) = wb.get_cell_hyperlink("Sheet1", "A1")? {
    // info.link_type, info.display, info.tooltip
}
~~~~

**TypeScript:**

~~~~ typescript
const info = wb.getCellHyperlink("Sheet1", "A1");
if (info) {
    // info.linkType, info.target, info.display, info.tooltip
}
~~~~

### `delete_cell_hyperlink(sheet, cell)` / `deleteCellHyperlink(sheet, cell)`

셀에서 하이퍼링크를 삭제합니다. `cell`은 어떤 A1 표기로 지정해도 되며, 해당
셀이나 범위에 저장된 모든 링크를 제거합니다.

**Rust:**

~~~~ rust
wb.delete_cell_hyperlink("Sheet1", "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteCellHyperlink("Sheet1", "A1");
~~~~

### `JsHyperlinkOptions` (TypeScript)

Rust에서는 `HyperlinkType`(`External(String)`, `Internal(String)`,
`Email(String)`)과 함께 `display`, `tooltip` 인수를 따로 전달합니다.
TypeScript에서는 다음 필드를 가진 `JsHyperlinkOptions` 객체를 전달합니다.

| 필드 (Rust / TS)             | Rust 타입                     | TS 타입   | 설명                                             |
| ---------------------------- | ----------------------------- | --------- | ------------------------------------------------ |
| `HyperlinkType` / `linkType` | `HyperlinkType`               | `string`  | 링크 유형(`"external"`, `"internal"`, `"email"`) |
| — / `target`                 | — (`HyperlinkType` 내부 포함) | `string`  | 대상 URL, 내부 시트 참조 또는 `mailto:` 주소     |
| `display` / `display`        | `Option<&str>`                | `string?` | 선택적 표시 텍스트                               |
| `tooltip` / `tooltip`        | `Option<&str>`                | `string?` | 선택적 툴팁 텍스트                               |

### `HyperlinkPolicy` / `JsHyperlinkPolicy`

신뢰할 수 없는 외부 링크나 이메일 링크의 URI 스킴을 제한하고 다른 워크북을
가리키는 내부 링크를 차단할 때 사용합니다.

| 필드 (Rust / TS)                     | Rust 타입     | TS 타입    | 설명                                                       |
| ------------------------------------ | ------------- | ---------- | ---------------------------------------------------------- |
| `allowed_schemes` / `allowedSchemes` | `Vec<String>` | `string[]` | 콜론(`:`)을 제외한 허용 URI 스킴 목록(ASCII 대소문자 무관) |

### `HyperlinkInfo` / `JsHyperlinkInfo`

셀에 하이퍼링크가 있을 때 `get_cell_hyperlink` / `getCellHyperlink`가 반환하는
구조체입니다.

| 필드 (Rust / TS)         | Rust 타입                 | TS 타입   | 설명                                                                                                   |
| ------------------------ | ------------------------- | --------- | ------------------------------------------------------------------------------------------------------ |
| `link_type` / `linkType` | `HyperlinkType`           | `string`  | TS에서는 `"external"`, `"internal"`, `"email"`, Rust에서는 대상 문자열을 담은 `HyperlinkType` 배리언트 |
| — / `target`             | — (`link_type` 내부 포함) | `string`  | 대상 URL, 시트 참조 또는 이메일 주소(TS 전용)                                                          |
| `display` / `display`    | `Option<String>`          | `string?` | 선택적 표시 텍스트                                                                                     |
| `tooltip` / `tooltip`    | `Option<String>`          | `string?` | 선택적 툴팁 텍스트                                                                                     |


데이터 유효성 검사
------------------

데이터 유효성 검사는 워크시트 셀에 입력할 수 있는 값을 제한합니다.

### `add_data_validation(sheet, config)` / `addDataValidation(sheet, config)`

셀 범위에 유효성 검사 규칙을 추가합니다.

**Rust:**

~~~~ rust
use sheetkit::validation::*;

// 드롭다운 목록
let list_config = DataValidationConfig {
    sqref: "B2:B100".to_string(),
    validation_type: ValidationType::List,
    operator: None,
    formula1: Some("\"Red,Green,Blue\"".to_string()),
    formula2: None,
    allow_blank: true,
    error_style: Some(ErrorStyle::Stop),
    error_title: Some("Invalid color".to_string()),
    error_message: Some("Select a value from the list.".to_string()),
    prompt_title: Some("Color".to_string()),
    prompt_message: Some("Choose a color.".to_string()),
    show_input_message: true,
    show_error_message: true,
};
wb.add_data_validation("Sheet1", &list_config)?;

// 정수 범위
let range_config = DataValidationConfig {
    sqref: "C2:C100".to_string(),
    validation_type: ValidationType::Whole,
    operator: Some(ValidationOperator::Between),
    formula1: Some("1".to_string()),
    formula2: Some("100".to_string()),
    allow_blank: true,
    error_style: Some(ErrorStyle::Stop),
    error_title: None,
    error_message: Some("Enter a number between 1 and 100.".to_string()),
    prompt_title: None,
    prompt_message: None,
    show_input_message: false,
    show_error_message: true,
};
wb.add_data_validation("Sheet1", &range_config)?;
~~~~

**TypeScript:**

~~~~ typescript
// 드롭다운 목록
wb.addDataValidation("Sheet1", {
    sqref: "B2:B100",
    validationType: "list",
    formula1: '"Red,Green,Blue"',
    allowBlank: true,
    errorStyle: "stop",
    errorTitle: "Invalid color",
    errorMessage: "Select a value from the list.",
    promptTitle: "Color",
    promptMessage: "Choose a color.",
    showInputMessage: true,
    showErrorMessage: true,
});

// 정수 범위
wb.addDataValidation("Sheet1", {
    sqref: "C2:C100",
    validationType: "whole",
    operator: "between",
    formula1: "1",
    formula2: "100",
    errorMessage: "Enter a number between 1 and 100.",
    showErrorMessage: true,
});
~~~~

유효성 검사 규칙은 다음 조건을 만족해야 합니다.

 -  TypeScript에서 `validationType`은 `none`, `list`, `whole`, `decimal`,
    `date`, `time`, `textLength`, `custom` 중 하나여야 합니다.
    `validationType`, `operator`, `errorStyle`에 알 수 없는 값을 지정하면
    오류를 던집니다.
 -  `sqref`는
    [조건부 서식 범위](#set-conditional-format-sheet-sqref-rules-setconditionalformat-sheet-sqref-rules)의
    규칙을 따릅니다. 하나 이상의 셀이나 범위를 지정할 수 있고, 열 전체와 행
    전체는 `A1:A1048576`이나 `A2:XFD5` 형태로 저장됩니다. 그 밖의 텍스트는
    `InvalidReference`를 반환합니다.
 -  `none` 이외의 유형에는 `formula1`이 필수입니다.
 -  `between`과 `notBetween` 연산자에는 `formula2`도 필수입니다.

### `get_data_validations(sheet)` / `getDataValidations(sheet)`

시트에 설정된 모든 데이터 유효성 검사 규칙을 가져옵니다. 비교 규칙인데 파일에
연산자가 없으면 `between`으로 반환합니다.

**Rust:**

~~~~ rust
let validations = wb.get_data_validations("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const validations = wb.getDataValidations("Sheet1");
~~~~

### `remove_data_validation(sheet, sqref)` / `removeDataValidation(sheet, sqref)`

`sqref` 범위로 지정한 데이터 유효성 검사 규칙을 삭제합니다. 설정할 때 쓴 형태와
저장된 형태를 모두 사용할 수 있습니다.

**Rust:**

~~~~ rust
wb.remove_data_validation("Sheet1", "B2:B100")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeDataValidation("Sheet1", "B2:B100");
~~~~

### `DataValidationConfig` / `JsDataValidationConfig`

유효성 검사 제약 조건, 입력 프롬프트, 오류 알림을 다음 필드로 구성합니다.

| 필드 (Rust / TS)                          | Rust 타입                    | TS 타입    | 설명                                                          |
| ----------------------------------------- | ---------------------------- | ---------- | ------------------------------------------------------------- |
| `sqref` / `sqref`                         | `String`                     | `string`   | 대상 셀 범위(예: `"B2:B100"`)                                 |
| `validation_type` / `validationType`      | `ValidationType`             | `string`   | 유효성 검사 규칙 유형                                         |
| `operator` / `operator`                   | `Option<ValidationOperator>` | `string?`  | 비교 연산자(`list`에서는 사용하지 않음)                       |
| `formula1` / `formula1`                   | `Option<String>`             | `string?`  | 첫 번째 수식 또는 제한 값                                     |
| `formula2` / `formula2`                   | `Option<String>`             | `string?`  | 두 번째 수식 또는 값(`between` / `notBetween`)                |
| `allow_blank` / `allowBlank`              | `bool`                       | `boolean?` | 빈 셀 허용 여부(TS 기본값: `false`)                           |
| `error_style` / `errorStyle`              | `Option<ErrorStyle>`         | `string?`  | 오류 대화 상자 스타일(`"stop"`, `"warning"`, `"information"`) |
| `error_title` / `errorTitle`              | `Option<String>`             | `string?`  | 오류 대화 상자 제목                                           |
| `error_message` / `errorMessage`          | `Option<String>`             | `string?`  | 오류 대화 상자 메시지                                         |
| `prompt_title` / `promptTitle`            | `Option<String>`             | `string?`  | 입력 프롬프트 제목                                            |
| `prompt_message` / `promptMessage`        | `Option<String>`             | `string?`  | 입력 프롬프트 메시지                                          |
| `show_input_message` / `showInputMessage` | `bool`                       | `boolean?` | 셀 선택 시 프롬프트 표시 여부(TS 기본값: `false`)             |
| `show_error_message` / `showErrorMessage` | `bool`                       | `boolean?` | 잘못된 입력 시 오류 알림 표시 여부(TS 기본값: `false`)        |

### 유효성 검사 유형

SheetKit은 여덟 가지 유효성 검사 유형을 지원합니다.

| Rust                         | TypeScript     | 설명                                 |
| ---------------------------- | -------------- | ------------------------------------ |
| `ValidationType::None`       | `"none"`       | 제한 없음(프롬프트 및 메시지만 표시) |
| `ValidationType::Whole`      | `"whole"`      | 정수                                 |
| `ValidationType::Decimal`    | `"decimal"`    | 소수                                 |
| `ValidationType::List`       | `"list"`       | 드롭다운 목록                        |
| `ValidationType::Date`       | `"date"`       | 날짜 값                              |
| `ValidationType::Time`       | `"time"`       | 시각 값                              |
| `ValidationType::TextLength` | `"textLength"` | 텍스트 길이 제한                     |
| `ValidationType::Custom`     | `"custom"`     | 사용자 정의 수식                     |

### 유효성 검사 연산자

`Whole`, `Decimal`, `Date`, `Time`, `TextLength` 규칙에서 사용하는
연산자입니다. TypeScript 입력은 대소문자를 구분하지 않으며, 출력은 OOXML 규격의
camelCase 문자열을 반환합니다.

| Rust                                     | TypeScript             | 설명                            |
| ---------------------------------------- | ---------------------- | ------------------------------- |
| `ValidationOperator::Between`            | `"between"`            | `formula1`과 `formula2` 사이    |
| `ValidationOperator::NotBetween`         | `"notBetween"`         | `formula1`과 `formula2` 범위 밖 |
| `ValidationOperator::Equal`              | `"equal"`              | `formula1`과 같음               |
| `ValidationOperator::NotEqual`           | `"notEqual"`           | `formula1`과 같지 않음          |
| `ValidationOperator::LessThan`           | `"lessThan"`           | `formula1` 미만                 |
| `ValidationOperator::LessThanOrEqual`    | `"lessThanOrEqual"`    | `formula1` 이하                 |
| `ValidationOperator::GreaterThan`        | `"greaterThan"`        | `formula1` 초과                 |
| `ValidationOperator::GreaterThanOrEqual` | `"greaterThanOrEqual"` | `formula1` 이상                 |

### 오류 스타일

규칙에 어긋난 값을 입력했을 때 Excel의 동작 방식을 지정합니다.

| Rust                      | TypeScript      | 설명                   |
| ------------------------- | --------------- | ---------------------- |
| `ErrorStyle::Stop`        | `"stop"`        | 잘못된 입력 차단       |
| `ErrorStyle::Warning`     | `"warning"`     | 경고 표시 후 입력 허용 |
| `ErrorStyle::Information` | `"information"` | 차단 없이 정보만 안내  |


메모
----

레거시 메모는 개별 셀에 일반 텍스트 주석을 붙입니다. Excel 2019 이상의 답글
스레드와 작성자 추적 기능은 [스레드 댓글](./advanced.md#스레드-댓글)을
참고하세요.

메모를 추가하면 SheetKit이 자동으로 VML 드로잉
파트(`xl/drawings/vmlDrawingN.vml`)와 워크시트 XML의 `<legacyDrawing>` 참조를
생성해 Excel에서 메모 팝업 상자가 올바르게 표시됩니다. 기존 VML 파트는 저장 후
다시 열 때도 보존됩니다. 메모를 추가하거나 제거해도 다른 메모 상자의 크기,
위치, 모양은 바뀌지 않습니다. 메모 드로잉은 시트의 마지막 메모와 양식 컨트롤이
제거될 때 함께 제거됩니다.

### `add_comment(sheet, config)` / `addComment(sheet, config)`

셀에 레거시 메모를 추가합니다. `cell`에는 `"b2"`나 `"$B$2"`처럼 모든 A1 표기를
사용할 수 있으며 `"B2"`로 저장됩니다. 단일 셀이 아닌 텍스트는
`InvalidCellReference`를 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::comment::CommentConfig;

wb.add_comment("Sheet1", &CommentConfig {
    cell: "A1".to_string(),
    author: "Alice".to_string(),
    text: "Verify this value.".to_string(),
})?;
~~~~

**TypeScript:**

~~~~ typescript
wb.addComment("Sheet1", {
    cell: "A1",
    author: "Alice",
    text: "Verify this value.",
});
~~~~

### `get_comments(sheet)` / `getComments(sheet)`

시트의 모든 레거시 메모를 가져옵니다.

반환되는 메모마다 참조하는 작성자 이름이 복사됩니다. `untrusted` 워크북에서는
한 호출에서 작성자 항목을 처음 참조한 뒤 같은 항목의 작성자 이름을 반복
복사하는 분량이 호출당 256 MiB 한도에 포함되며, 이 한도를 넘으면 아무것도
복사하기 전에 `resource_limit_exceeded` 오류(operation `data_traverse`,
category `output`, dimension `output_bytes`)로 실패합니다.

**Rust:**

~~~~ rust
let comments = wb.get_comments("Sheet1")?;
for c in &comments {
    println!("{}: {} - {}", c.cell, c.author, c.text);
}
~~~~

**TypeScript:**

~~~~ typescript
const comments = wb.getComments("Sheet1");
for (const c of comments) {
    console.log(`${c.cell}: ${c.author} - ${c.text}`);
}
~~~~

### `remove_comment(sheet, cell)` / `removeComment(sheet, cell)`

셀에서 메모를 삭제합니다.

**Rust:**

~~~~ rust
wb.remove_comment("Sheet1", "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeComment("Sheet1", "A1");
~~~~

### `CommentConfig` / `JsCommentConfig`

메모 추가와 조회 모두 같은 구조체를 사용합니다.

| 필드 (Rust / TS)    | Rust 타입 | TS 타입  | 설명                  |
| ------------------- | --------- | -------- | --------------------- |
| `cell` / `cell`     | `String`  | `string` | 셀 참조(예: `"A1"`)   |
| `author` / `author` | `String`  | `string` | 메모 작성자 이름      |
| `text` / `text`     | `String`  | `string` | 일반 텍스트 메모 본문 |

### VML 호환성

Excel은 레거시 메모 상자를 렌더링할 때 VML(Vector Markup Language)을
사용합니다. SheetKit은 추가 API 호출 없이 다음 작업을 사용자가 별도로 처리하지
않아도 자동으로 처리합니다.

 -  새 메모를 만들 때 최소한의 VML 드로잉 파트 생성
 -  디스크에서 연 워크북의 기존 VML 파트 보존
 -  워크시트 XML에 `<legacyDrawing>` 관계 참조 연결
 -  VML 파트에 필요한 콘텐츠 타입 항목 추가
 -  시트의 모든 메모를 삭제할 때 VML 파트와 관계 정리


자동 필터
---------

자동 필터는 셀 범위의 첫 번째 행에 드롭다운 필터 컨트롤을 추가합니다.

### `set_auto_filter(sheet, range)` / `setAutoFilter(sheet, range)`

셀 범위에 자동 필터를 설정합니다. 범위의 첫 번째 행이 필터 헤더가 됩니다.

**Rust:**

~~~~ rust
wb.set_auto_filter("Sheet1", "A1:D100")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setAutoFilter("Sheet1", "A1:D100");
~~~~

### `remove_auto_filter(sheet)` / `removeAutoFilter(sheet)`

시트의 자동 필터를 제거합니다.

**Rust:**

~~~~ rust
wb.remove_auto_filter("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeAutoFilter("Sheet1");
~~~~


조건부 서식
-----------

조건부 서식은 셀 값이나 수식에 따라 셀 모양을 동적으로 바꾸는 17가지 규칙
유형을 지원합니다.

### `set_conditional_format(sheet, sqref, rules)` / `setConditionalFormat(sheet, sqref, rules)`

대상 범위(`sqref`)에 하나 이상의 조건부 서식 규칙을 적용합니다. 색상이
잘못되었거나 색조 또는 데이터 막대에 색상이 빠져 있으면 `InvalidArgument`를
반환합니다. `apply_stream_writer`로 연결한 시트는 `StreamedSheetMutation`을
반환합니다.

`sqref` 정규화는 다음 규칙을 따릅니다.

 -  **허용 형식:** 공백으로 구분한 하나 이상의 항목이며, 각 항목은 셀(`D1`), 셀
    범위(`A1:B10`), 열 전체 범위(`A:C`), 행 전체 범위(`2:5`) 중 하나입니다(`$`
    표시 허용).
 -  **저장 형태:** 셀과 두 셀 범위는 입력한 그대로 저장합니다. 열 전체 범위와
    행 전체 범위는 `$` 표시를 빼고 오름차순 셀 범위로 정규화하며, 여러 항목은
    공백 하나로 이어 저장합니다.
 -  **거부 형식:** 시트 이름이 붙은 참조(`Sheet1!A1`), 단독 열이나 행(`A`,
    `1`), 열과 행을 섞은 범위(`A:1`), 시트 범위를 벗어난 인덱스(`0:0`,
    `1048577:1048577`, `XFE:XFE`), `A1;B2`, `=A1`, 빈 문자열은
    `InvalidReference` 오류를 반환합니다.

다음 표는 `sqref` 입력이 저장될 때 정규화되는 방식을 보여줍니다.

| 입력        | 저장되는 형태 |
| ----------- | ------------- |
| `A:A`       | `A1:A1048576` |
| `$C:A`      | `A1:C1048576` |
| `1:1`       | `A1:XFD1`     |
| `5:2`       | `A2:XFD5`     |
| `A1:B10 D1` | `A1:B10 D1`   |

`untrusted` 워크북에서 사용자 지정 숫자 서식을 포함한 규칙은 스타일시트의 숫자
서식, 셀 스타일 서식, 차등 서식 중 하나라도 이미 130,860개를 넘으면 워크북을
변경하지 않고 `CellStylesExceeded` 오류로 실패합니다.

**Rust:**

~~~~ rust
use sheetkit::{
    CfOperator, ConditionalFormatRule, ConditionalFormatType, ConditionalStyle, FillStyle,
    FontStyle, PatternType, StyleColor,
};

// 100보다 큰 셀을 빨간색으로 강조
let rules = vec![ConditionalFormatRule {
    rule_type: ConditionalFormatType::CellIs {
        operator: CfOperator::GreaterThan,
        formula: "100".to_string(),
        formula2: None,
    },
    format: Some(ConditionalStyle {
        font: Some(FontStyle {
            color: Some(StyleColor::Rgb("#FF0000".to_string())),
            ..Default::default()
        }),
        fill: Some(FillStyle {
            pattern: PatternType::Solid,
            fg_color: Some(StyleColor::Rgb("#FFCCCC".to_string())),
            bg_color: None,
            gradient: None,
        }),
        border: None,
        num_fmt: None,
    }),
    priority: Some(1),
    stop_if_true: false,
}];
wb.set_conditional_format("Sheet1", "A1:A100", &rules)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setConditionalFormat("Sheet1", "A1:A100", [{
    ruleType: "cellIs",
    operator: "greaterThan",
    formula: "100",
    format: {
        font: { color: "#FF0000" },
        fill: { pattern: "solid", fgColor: "#FFCCCC" },
    },
    priority: 1,
}]);
~~~~

### `get_conditional_formats(sheet)` / `getConditionalFormats(sheet)`

시트의 모든 조건부 서식 규칙을 가져옵니다. 각 `sqref`는 저장된 형태로
반환되므로 `"A:A"`로 설정한 규칙은 `"A1:A1048576"`을 반환합니다. 색상은 대문자
16진수 8자리로 반환됩니다.

반환되는 규칙마다 참조하는 차등 서식(`dxf`)이 복사됩니다. `untrusted`
워크북에서는 같은 차등 서식을 처음 참조한 뒤 반복 복사하는 분량이 호출당 256
MiB 한도에 포함되며, 이 한도를 넘으면 아무것도 복사하기 전에
`resource_limit_exceeded` 오류(operation `data_traverse`, category `output`,
dimension `output_bytes`)로 실패합니다.

**Rust:**

~~~~ rust
let formats = wb.get_conditional_formats("Sheet1")?;
// Vec<(String, Vec<ConditionalFormatRule>)>
~~~~

**TypeScript:**

~~~~ typescript
const formats = wb.getConditionalFormats("Sheet1");
// JsConditionalFormatEntry[]: { sqref: string, rules: JsConditionalFormatRule[] }[]
for (const entry of formats) {
    console.log(`Range: ${entry.sqref}, Rules: ${entry.rules.length}`);
}
~~~~

### `delete_conditional_format(sheet, sqref)` / `deleteConditionalFormat(sheet, sqref)`

지정한 범위의 조건부 서식을 삭제합니다. 저장된 `sqref`가 인수와 정확히 같거나
두 값을 정규화한 결과가 같으면 블록이 삭제되므로, `"A:A"`로 `A1:A1048576`을
삭제할 수 있고 그 반대도 가능합니다. 일치하는 항목이 없어도 오류로 처리되지
않습니다.

**Rust:**

~~~~ rust
wb.delete_conditional_format("Sheet1", "A1:A100")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteConditionalFormat("Sheet1", "A1:A100");
~~~~

### `ConditionalFormatRule` 및 `ConditionalStyle`

모든 조건부 서식 규칙은 `ConditionalFormatRule`(Rust)과
`JsConditionalFormatRule`(TypeScript)에서 다음 공통 필드를 받습니다.

| 필드 (Rust / TS)              | Rust 타입                  | TS 타입               | 설명                                                          |
| ----------------------------- | -------------------------- | --------------------- | ------------------------------------------------------------- |
| `rule_type` / `ruleType`      | `ConditionalFormatType`    | `string`              | 규칙 유형 배리언트 또는 문자열(아래 표 참고)                  |
| `format` / `format`           | `Option<ConditionalStyle>` | `JsConditionalStyle?` | 조건 일치 시 적용할 차등 스타일                               |
| `priority` / `priority`       | `Option<u32>`              | `number?`             | 평가 우선순위(낮은 숫자일수록 우선 적용)                      |
| `stop_if_true` / `stopIfTrue` | `bool`                     | `boolean?`            | 조건 일치 시 하위 우선순위 규칙 평가 중단(TS 기본값: `false`) |

`ConditionalStyle` / `JsConditionalStyle`은 조건 일치 시 적용할 차등
서식(`dxf`)을 정의합니다.

| 필드 (Rust / TS)           | Rust 타입             | TS 타입          | 설명                                                                                                      |
| -------------------------- | --------------------- | ---------------- | --------------------------------------------------------------------------------------------------------- |
| `font` / `font`            | `Option<FontStyle>`   | `JsFontStyle?`   | 글꼴 재정의                                                                                               |
| `fill` / `fill`            | `Option<FillStyle>`   | `JsFillStyle?`   | 채우기 재정의. `fg_color` / `fgColor`만 지정한 단색 채우기는 다시 읽을 때 같은 색상이 배경색으로도 반환됨 |
| `border` / `border`        | `Option<BorderStyle>` | `JsBorderStyle?` | 테두리 재정의                                                                                             |
| `num_fmt` / `customNumFmt` | `Option<NumFmtStyle>` | `string?`        | 사용자 지정 숫자 서식 재정의                                                                              |

### 규칙 유형 (17종)

Rust에서는 `ConditionalFormatType` 열거형 배리언트 내부에 규칙별 필드가
포함됩니다. TypeScript에서는 해당 필드가 `JsConditionalFormatRule` 객체에 직접
위치합니다.

| Rust 배리언트       | TS `ruleType`         | 필드 (Rust / TS)                                                                                                                                                                                                                   | 설명                                  |
| ------------------- | --------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------- |
| `CellIs`            | `"cellIs"`            | `operator`, `formula`, `formula2`                                                                                                                                                                                                  | 셀 값을 수식과 비교                   |
| `Expression`        | `"expression"`        | `formula`                                                                                                                                                                                                                          | 참·거짓으로 평가되는 사용자 지정 수식 |
| `ColorScale`        | `"colorScale"`        | `min_type` / `minType`, `min_value` / `minValue`, `min_color` / `minColor`, `mid_type` / `midType`, `mid_value` / `midValue`, `mid_color` / `midColor`, `max_type` / `maxType`, `max_value` / `maxValue`, `max_color` / `maxColor` | 2색 또는 3색 그라데이션 색상 스케일   |
| `DataBar`           | `"dataBar"`           | `min_type` / `minType`, `min_value` / `minValue`, `max_type` / `maxType`, `max_value` / `maxValue`, `color` / `barColor`, `show_value` / `showValue`                                                                               | 셀 값에 비례하는 데이터 막대          |
| `DuplicateValues`   | `"duplicateValues"`   | —                                                                                                                                                                                                                                  | 중복 값 강조                          |
| `UniqueValues`      | `"uniqueValues"`      | —                                                                                                                                                                                                                                  | 고유 값 강조                          |
| `Top10`             | `"top10"`             | `rank`, `percent`                                                                                                                                                                                                                  | 상위 N개 또는 상위 N% 값              |
| `Bottom10`          | `"bottom10"`          | `rank`, `percent`                                                                                                                                                                                                                  | 하위 N개 또는 하위 N% 값              |
| `AboveAverage`      | `"aboveAverage"`      | `above`, `equal_average` / `equalAverage`                                                                                                                                                                                          | 평균 이상 또는 이하 값                |
| `ContainsBlanks`    | `"containsBlanks"`    | —                                                                                                                                                                                                                                  | 빈 셀                                 |
| `NotContainsBlanks` | `"notContainsBlanks"` | —                                                                                                                                                                                                                                  | 비어 있지 않은 셀                     |
| `ContainsErrors`    | `"containsErrors"`    | —                                                                                                                                                                                                                                  | 오류가 포함된 셀                      |
| `NotContainsErrors` | `"notContainsErrors"` | —                                                                                                                                                                                                                                  | 오류가 없는 셀                        |
| `ContainsText`      | `"containsText"`      | `text`                                                                                                                                                                                                                             | 특정 텍스트가 포함된 셀               |
| `NotContainsText`   | `"notContainsText"`   | `text`                                                                                                                                                                                                                             | 특정 텍스트가 포함되지 않은 셀        |
| `BeginsWith`        | `"beginsWith"`        | `text`                                                                                                                                                                                                                             | 특정 텍스트로 시작하는 셀             |
| `EndsWith`          | `"endsWith"`          | `text`                                                                                                                                                                                                                             | 특정 텍스트로 끝나는 셀               |

### `CfOperator` 값

`cellIs` 규칙에서 셀 값을 비교할 때 사용하는 연산자입니다.

| Rust                             | TypeScript             | 설명                           |
| -------------------------------- | ---------------------- | ------------------------------ |
| `CfOperator::LessThan`           | `"lessThan"`           | `formula` 미만                 |
| `CfOperator::LessThanOrEqual`    | `"lessThanOrEqual"`    | `formula` 이하                 |
| `CfOperator::Equal`              | `"equal"`              | `formula`와 같음               |
| `CfOperator::NotEqual`           | `"notEqual"`           | `formula`와 같지 않음          |
| `CfOperator::GreaterThanOrEqual` | `"greaterThanOrEqual"` | `formula` 이상                 |
| `CfOperator::GreaterThan`        | `"greaterThan"`        | `formula` 초과                 |
| `CfOperator::Between`            | `"between"`            | `formula`와 `formula2` 사이    |
| `CfOperator::NotBetween`         | `"notBetween"`         | `formula`와 `formula2` 범위 밖 |

### `CfValueType` 값

`colorScale`과 `dataBar`에서 `min`, `mid`, `max` 임계값을 지정할 때 사용합니다.

| Rust                      | TypeScript     | 설명             |
| ------------------------- | -------------- | ---------------- |
| `CfValueType::Num`        | `"num"`        | 숫자 상수        |
| `CfValueType::Percent`    | `"percent"`    | 범위 내 백분율   |
| `CfValueType::Min`        | `"min"`        | 범위 내 최솟값   |
| `CfValueType::Max`        | `"max"`        | 범위 내 최댓값   |
| `CfValueType::Percentile` | `"percentile"` | 범위 내 백분위수 |
| `CfValueType::Formula`    | `"formula"`    | 수식 표현식      |

### 예제

다음 TypeScript 예제는 색상 스케일, 데이터 막대, 텍스트 규칙 설정 방법을
보여줍니다.

**색상 스케일(빨간색에서 노란색을 거쳐 녹색으로):**

~~~~ typescript
wb.setConditionalFormat("Sheet1", "B2:B50", [{
    ruleType: "colorScale",
    minType: "min",
    minColor: "FFF8696B",
    midType: "percentile",
    midValue: "50",
    midColor: "FFFFEB84",
    maxType: "max",
    maxColor: "FF63BE7B",
}]);
~~~~

**데이터 막대:**

~~~~ typescript
wb.setConditionalFormat("Sheet1", "C2:C50", [{
    ruleType: "dataBar",
    barColor: "FF638EC6",
    showValue: true,
}]);
~~~~

**텍스트 포함:**

~~~~ typescript
wb.setConditionalFormat("Sheet1", "D2:D100", [{
    ruleType: "containsText",
    text: "urgent",
    format: {
        font: { bold: true, color: "#FF0000" },
    },
}]);
~~~~


테이블
------

테이블은 헤더, 스타일, 선택적 자동 필터를 갖춘 구조화된 데이터 범위입니다. 각
테이블은 별도의 OOXML 파트(`xl/tables/tableN.xml`)로 저장되며 관계 및 콘텐츠
타입이 자동으로 연결됩니다.

### `add_table(sheet, config)` / `addTable(sheet, config)`

시트에 테이블을 생성합니다.

테이블을 생성할 때는 다음 규칙이 적용됩니다.

 -  **이름 문법:** 테이블 이름과 표시 이름은 1~255자여야 하며, 문자, `_`, `\`로
    시작하고 그 뒤에는 문자, 숫자, `.`, `_`만 사용할 수 있습니다. `A1`,
    `R1C1`처럼 A1 또는 R1C1 셀 참조로 해석되는 이름은 거부됩니다.
    `display_name` / `displayName`이 비어 있으면 `name`을 사용합니다.
 -  **워크북 전체 고유성:** 고유성은 워크북 전체의 테이블 이름, 표시 이름,
    정의된 이름을 대상으로 대소문자 구분 없이 검사합니다. 다른 테이블과 겹치면
    `TableAlreadyExists`, 잘못된 이름이거나 정의된 이름과 겹치면
    `InvalidArgument` 오류를 반환합니다.
 -  **합계 행:** 열에 하나라도 `totals_row_function` / `totalsRowFunction`이나
    `totals_row_label` / `totalsRowLabel`을 지정하면 테이블에 합계 행이
    추가됩니다. 이때 `range`는 헤더와 최소 한 개의 데이터 행 뒤에 오는 합계
    행을 마지막 행으로 포함해야 합니다. 자동 필터는 합계 행을 제외한 범위에
    적용되며, `add_table`은 합계 행 셀에 레이블 또는 함수별 `SUBTOTAL` 수식을
    기록합니다. 지원하는 함수는 `sum`, `min`, `max`, `average`, `count`,
    `countNums`, `stdDev`, `var`, `none`이며, 그 밖의 값은 `InvalidArgument`
    오류를 반환합니다.
 -  **열:** 열 이름은 비어 있거나 대소문자 구분 없이 중복되어서는 안 됩니다.
    범위는 시트의 다른 테이블과 겹칠 수 없습니다. 두 경우 모두
    `InvalidArgument`를 반환합니다.
 -  **기존 수식 보존:** 기존 파일의 `calculatedColumnFormula`와
    `totalsRowFormula`는 저장 후 다시 열 때도 보존되지만, 아직 `TableConfig`로
    직접 설정할 수는 없습니다.

**Rust:**

~~~~ rust
use sheetkit::table::{TableColumn, TableConfig};

let config = TableConfig {
    name: "Sales".to_string(),
    display_name: "Sales".to_string(),
    range: "A1:C10".to_string(),
    columns: vec![
        TableColumn { name: "Product".to_string(), totals_row_function: None, totals_row_label: None },
        TableColumn { name: "Quantity".to_string(), totals_row_function: None, totals_row_label: None },
        TableColumn { name: "Price".to_string(), totals_row_function: None, totals_row_label: None },
    ],
    show_header_row: true,
    style_name: Some("TableStyleMedium2".to_string()),
    auto_filter: true,
    ..TableConfig::default()
};
wb.add_table("Sheet1", &config)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.addTable("Sheet1", {
    name: "Sales",
    displayName: "Sales",
    range: "A1:C10",
    columns: [
        { name: "Product" },
        { name: "Quantity" },
        { name: "Price" },
    ],
    showHeaderRow: true,
    styleName: "TableStyleMedium2",
    autoFilter: true,
});
~~~~

### `get_tables(sheet)` / `getTables(sheet)`

시트의 모든 테이블 목록을 가져옵니다.

**Rust:**

~~~~ rust
let tables = wb.get_tables("Sheet1")?;
for t in &tables {
    println!("{}: {} ({})", t.name, t.range, t.columns.join(", "));
}
~~~~

**TypeScript:**

~~~~ typescript
const tables = wb.getTables("Sheet1");
for (const t of tables) {
    console.log(`${t.name}: ${t.range}`);
}
~~~~

### `delete_table(sheet, name)` / `deleteTable(sheet, name)`

시트에서 이름으로 테이블을 삭제합니다. 해당 시트에 테이블이 없거나 슬라이서가
아직 사용 중이면 오류를 반환합니다. 이 경우 슬라이서를 먼저 삭제하세요.

**Rust:**

~~~~ rust
wb.delete_table("Sheet1", "Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteTable("Sheet1", "Sales");
~~~~

### `TableConfig` / `JsTableConfig`

테이블 이름, 범위, 열 정의, 스타일 옵션을 설정합니다.

| 필드 (Rust / TS)                            | Rust 타입          | TS 타입           | 설명                                          |
| ------------------------------------------- | ------------------ | ----------------- | --------------------------------------------- |
| `name` / `name`                             | `String`           | `string`          | 내부 테이블 이름(워크북 내 고유)              |
| `display_name` / `displayName`              | `String`           | `string`          | UI에 표시되는 이름                            |
| `range` / `range`                           | `String`           | `string`          | 셀 범위(예: `"A1:C10"`)                       |
| `columns` / `columns`                       | `Vec<TableColumn>` | `JsTableColumn[]` | 열 정의 목록                                  |
| `show_header_row` / `showHeaderRow`         | `bool`             | `boolean?`        | 헤더 행 표시 여부(기본값: `true`)             |
| `style_name` / `styleName`                  | `Option<String>`   | `string?`         | 테이블 스타일 이름(예: `"TableStyleMedium2"`) |
| `auto_filter` / `autoFilter`                | `bool`             | `boolean?`        | 자동 필터 사용 여부(기본값: `true`)           |
| `show_first_column` / `showFirstColumn`     | `bool`             | `boolean?`        | 첫 번째 열 강조 여부(기본값: `false`)         |
| `show_last_column` / `showLastColumn`       | `bool`             | `boolean?`        | 마지막 열 강조 여부(기본값: `false`)          |
| `show_row_stripes` / `showRowStripes`       | `bool`             | `boolean?`        | 행 줄무늬 표시 여부(기본값: `true`)           |
| `show_column_stripes` / `showColumnStripes` | `bool`             | `boolean?`        | 열 줄무늬 표시 여부(기본값: `false`)          |

### `TableColumn` / `JsTableColumn`

각 열의 헤더 이름과 선택적 합계 행 동작을 정의합니다.

| 필드 (Rust / TS)                            | Rust 타입        | TS 타입   | 설명                                                |
| ------------------------------------------- | ---------------- | --------- | --------------------------------------------------- |
| `name` / `name`                             | `String`         | `string`  | 열 헤더 이름                                        |
| `totals_row_function` / `totalsRowFunction` | `Option<String>` | `string?` | 합계 행 함수(예: `"sum"`, `"count"`, `"average"`)   |
| `totals_row_label` / `totalsRowLabel`       | `Option<String>` | `string?` | 합계 행 레이블(`totals_row_function`보다 우선 적용) |

### `TableInfo` / `JsTableInfo`

`get_tables` / `getTables`가 반환하는 메타데이터 구조체입니다.

| 필드 (Rust / TS)                    | Rust 타입        | TS 타입    | 설명                |
| ----------------------------------- | ---------------- | ---------- | ------------------- |
| `name` / `name`                     | `String`         | `string`   | 테이블 이름         |
| `display_name` / `displayName`      | `String`         | `string`   | 표시 이름           |
| `range` / `range`                   | `String`         | `string`   | 셀 범위             |
| `show_header_row` / `showHeaderRow` | `bool`           | `boolean`  | 헤더 행 표시 여부   |
| `auto_filter` / `autoFilter`        | `bool`           | `boolean`  | 자동 필터 사용 여부 |
| `columns` / `columns`               | `Vec<String>`    | `string[]` | 열 헤더 이름 목록   |
| `style_name` / `styleName`          | `Option<String>` | `string?`  | 테이블 스타일 이름  |

> **참고:** 테이블 이름은 단일 시트가 아니라 워크북 전체에서 고유해야 합니다.
> 시트를 삭제하면 해당 시트의 모든 테이블도 자동으로 제거됩니다.


데이터 변환 유틸리티
--------------------

TypeScript 바인딩은 워크시트 데이터를 일반 형식으로 변환하는 `toJSON`, `toCSV`,
`toHTML`, `fromJSON` 메서드를 제공합니다. Rust에서 독립 실행형 CSV 직렬화를
사용하려면 [Rust CSV 직렬화](#rust-csv-직렬화)를 참고하세요.

### `toJSON(sheet, options?)`

시트를 객체 배열로 변환합니다. 기본적으로 첫 번째 행의 열 헤더를 객체 키로, 각
행의 셀 값을 속성 값으로 매핑합니다.

첫 번째 행을 헤더로 사용할 때 빈 헤더 셀의 키는 해당 열 문자가 되고, 앞선
열에서 이미 사용한 헤더에는 `_2`, `_3` 같은 접미사가 붙으며 이미 사용 중인
이름은 건너뜁니다. 예를 들어 헤더가 `x`, `x`이고 C열이 빈 셀이면 키는 `x`,
`x_2`, `C`가 됩니다. 두 순회 모드 모두 이 규칙을 따릅니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const records = wb.toJSON("Sheet1");
// [{ Name: "Alice", Age: 30, City: "Seoul" }, ...]

// 사용자 지정 키 사용
const records2 = wb.toJSON("Sheet1", { header: ["name", "age", "city"] });
~~~~

### `toCSV(sheet, options?)`

시트를 CSV 문자열로 변환합니다. 필요한 값은 따옴표로 감싸고 쉼표로 구분합니다.

모든 레코드는 1열부터 사용된 마지막 열까지 이어지며, 값이 없는 열마다 빈 필드가
들어가 모든 값이 해당 헤더 아래에 정렬됩니다. 출력은 Rust `serialize_csv` 및
CLI와 바이트 단위로 같습니다.

`untrusted` 워크북의 CSV 출력은 `64 MiB`(`MAX_CSV_OUTPUT_BYTES`)로 제한되며, 더
큰 `limits.maxOutputBytes`를 지정해도 `64 MiB`를 넘지 않습니다. `trusted`
워크북에는 기본 CSV 제한이 없으며 전달한 `maxOutputBytes`를 그대로 적용합니다.

~~~~ typescript
const csv = wb.toCSV("Sheet1");
// "Name,Age,City\nAlice,30,Seoul\n..."

// 사용자 지정 구분자 사용
const tsv = wb.toCSV("Sheet1", { delimiter: "\t" });
~~~~

### `toHTML(sheet, options?)`

시트를 HTML `<table>` 문자열로 변환합니다. 모든 텍스트 내용은 HTML 이스케이프
처리되어 XSS로부터 안전합니다.

각 행의 값은 자신의 열 위치에 배치됩니다. 기본 `sparse` 모드에서는 빈 구간마다
빈 `<td>` 하나(두 열 이상을 덮으면 `colspan` 적용)가 들어가 출력 크기가 값이
있는 셀 수에 비례합니다. `limits.maxOutputBytes`는 행이나 셀을 추가하기 전에
확인합니다.

`limits.maxOutputBytes`를 지정하지 않으면 HTML 출력은 `untrusted` 워크북에서
`512 MiB`로 제한되고 `trusted` 워크북에서는 제한이 없습니다.

~~~~ typescript
const html = wb.toHTML("Sheet1");
// "<table><tr><td>Name</td>..."

// CSS 클래스 지정
const html2 = wb.toHTML("Sheet1", { className: "data-table" });
~~~~

### `fromJSON(sheet, data, options?)`

객체 배열을 시트에 씁니다. 기본적으로 객체의 키가 헤더 행을 구성하고 속성 값이
데이터 행을 채웁니다. 속성 값은 `DateValueInput`(`iso?: string | null` 선택
사항 포함)과 `FormulaValueInput`을 포함한 `CellValueInput`을 받습니다. 자세한
내용은 [DateValue (TypeScript)](./cell.md#datevalue-typescript)를 참고하세요.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.fromJSON("Sheet1", [
    { Name: "Alice", Age: 30, City: "Seoul" },
    { Name: "Bob", Age: 25, City: "Busan" },
]);
await wb.save("output.xlsx");

// 옵션 사용
wb.fromJSON("Sheet1", data, { startCell: "B2", header: false });
~~~~

> **보안:** 데이터에 포함된 `{ type: "formula", formula }` 객체는 실제 수식으로
> 기록되며, `JSON.parse` 결과에도 이런 객체가 들어 있을 수 있습니다. 전송자가
> 무해해 보이는 캐시 결과와 함께 `DDE`, `WEBSERVICE`, `HYPERLINK` 수식을 심을
> 수 있습니다. SheetKit은 `WEBSERVICE`를 Excel이 파일에 쓰는 이름으로
> 저장하므로, Windows용 Excel이 이 수식을 실행한다고 가정하세요. 신뢰할 수
> 없는 JSON에는 `formulas: "reject"`(아무것도 쓰기 전에 `TypeError` 발생) 또는
> `formulas: "text"`(수식 원문을 일반 텍스트로 저장)를 전달하세요. `"=1+1"` 같은
> 일반 문자열은 항상 텍스트로 저장됩니다. `setCellValue`, `setCellValues`,
> `setRowValues`, `setSheetData`도 수식 객체를 실제 수식으로 기록하므로 신뢰할
> 수 없는 값은 전달 전에 검증하세요.

### Rust CSV 직렬화

Rust에서는 독립 함수 `serialize_csv`, `serialize_csv_with_policy`,
`serialize_csv_with_limit`를 사용해 타입이 지정된 희소 행을 RFC 4180 CSV
바이트로 직렬화합니다.

 -  `serialize_csv(rows)`: `CsvFormulaPolicy::SpreadsheetSafe`와
    `64 MiB`(`MAX_CSV_OUTPUT_BYTES`) 제한으로 직렬화합니다.
 -  `serialize_csv_with_policy(rows, formula_policy)`: `64 MiB` 제한을 유지한
    채 `CsvFormulaPolicy::SpreadsheetSafe` 또는
    `CsvFormulaPolicy::RawExchange`를 선택합니다.
 -  `serialize_csv_with_limit(rows, formula_policy, limit)`:
    `MAX_CSV_OUTPUT_BYTES` 대신 명시적 바이트 상한을 적용합니다. `trusted`
    입력에는 `u64::MAX`를 전달하세요.

~~~~ rust
use sheetkit::{serialize_csv_with_limit, CellValue, CsvFormulaPolicy};

let rows = vec![
    (1, vec![(1, CellValue::String("Name".into())), (2, CellValue::String("Score".into()))]),
    (2, vec![(1, CellValue::String("Alice".into())), (2, CellValue::Number(95.0))]),
];
let csv_bytes = serialize_csv_with_limit(&rows, CsvFormulaPolicy::SpreadsheetSafe, u64::MAX)?;
~~~~

### 변환 옵션

`ToJsonOptions`, `ToCsvOptions`, `ToHtmlOptions`는 `TraversalOptions`를 확장해
`mode`와 `limits` 옵션을 함께 받습니다. `limits`에서 생략한 필드는 워크북의
[신뢰 수준](../guide/trust-levels.md)에 따른 기본값을 사용합니다.

#### `ToJsonOptions`

JSON 내보내기 시 헤더 매핑과 워크시트 순회 방식을 설정합니다.

| 필드     | 타입                  | 기본값        | 설명                                                                                                         |
| -------- | --------------------- | ------------- | ------------------------------------------------------------------------------------------------------------ |
| `header` | `boolean \| string[]` | `true`        | `true`는 첫 행을 키로 사용, `false`는 열 문자 사용, 배열은 사용자 지정 키로 사용하고 모든 행을 데이터로 처리 |
| `mode`   | `TraversalMode?`      | `'sparse'`    | 워크시트 순회 방식(`'sparse'` 또는 `'dense'`)                                                                |
| `limits` | `TraversalLimits?`    | 워크북 기본값 | 순회 행, 열, 셀 수 및 출력 바이트 제한                                                                       |

#### `ToCsvOptions`

CSV 구문, 수식 무력화, 순회 제한을 설정합니다.

| 필드            | 타입                                   | 기본값               | 설명                                                                 |
| --------------- | -------------------------------------- | -------------------- | -------------------------------------------------------------------- |
| `delimiter`     | `string`                               | `","`                | 필드 구분자 문자                                                     |
| `quote`         | `string`                               | `"\""`               | 따옴표 문자                                                          |
| `lineEnding`    | `string`                               | `"\n"`               | 줄 바꿈 문자(`"\n"` 또는 `"\r\n"`)                                   |
| `formulaPolicy` | `'spreadsheet-safe' \| 'raw-exchange'` | `'spreadsheet-safe'` | 수식 무력화 및 구분자 안전 따옴표 정책                               |
| `mode`          | `TraversalMode?`                       | `'sparse'`           | 워크시트 순회 방식(`'sparse'` 또는 `'dense'`)                        |
| `limits`        | `TraversalLimits?`                     | 워크북 기본값        | 순회 제한(`untrusted` 워크북에서 `maxOutputBytes` 기본값은 `64 MiB`) |

`'spreadsheet-safe'`에서는 수식으로 해석될 수 있는 텍스트를 무력화하고,
`delimiter` 설정과 관계없이 `,`, `;`, `TAB`이 들어 있는 필드를 따옴표로 감싸
다른 목록 구분자를 쓰는 스프레드시트에서도 하나의 필드로 읽히도록 합니다. 원문
그대로 교환해야 하는 비스프레드시트 소비자에는 `'raw-exchange'`를 명시적으로
선택하세요. `untrusted` 워크북에서는 `limits.maxOutputBytes`가
`64 MiB`(`MAX_CSV_OUTPUT_BYTES`)를 넘을 수 없습니다.

#### `ToHtmlOptions`

HTML 테이블 스타일과 순회 제한을 설정합니다.

| 필드        | 타입               | 기본값        | 설명                                                                  |
| ----------- | ------------------ | ------------- | --------------------------------------------------------------------- |
| `className` | `string?`          | `undefined`   | `<table>` 요소의 CSS 클래스                                           |
| `mode`      | `TraversalMode?`   | `'sparse'`    | 워크시트 순회 방식(`'sparse'` 또는 `'dense'`)                         |
| `limits`    | `TraversalLimits?` | 워크북 기본값 | 순회 제한(`untrusted` 워크북에서 `maxOutputBytes` 기본값은 `512 MiB`) |

`trusted` 워크북에서는 `limits.maxOutputBytes`를 생략하면 `toHTML` 출력 크기에
기본 제한이 적용되지 않습니다.

#### `FromJsonOptions`

쓰기 시작 위치, 헤더 기록 방식, 가져오기 제한, 수식 객체 처리 방식을 설정합니다.

| 필드        | 타입                            | 기본값             | 설명                                                                                                                                    |
| ----------- | ------------------------------- | ------------------ | --------------------------------------------------------------------------------------------------------------------------------------- |
| `startCell` | `string`                        | `"A1"`             | 쓰기를 시작할 왼쪽 위 셀                                                                                                                |
| `header`    | `boolean \| string[]`           | `true`             | `true`는 객체 키를 헤더 행으로 기록, `false`는 데이터만 기록, 배열은 헤더 이름과 열 순서 지정(배열에 없는 키가 있으면 `TypeError` 발생) |
| `limits`    | `FromJsonLimits?`               | 유한한 보안 기본값 | 한 번의 가져오기에서 허용하는 행, 열, 셀 수 및 보관 바이트 상한                                                                         |
| `formulas`  | `'allow' \| 'reject' \| 'text'` | `'allow'`          | `{ type: 'formula' }` 객체 처리 방식(수식으로 기록, `TypeError` 발생, 원문 텍스트로 저장)                                               |
