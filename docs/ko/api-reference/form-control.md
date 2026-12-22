양식 컨트롤
===========

워크시트에 양식 컨트롤을 삽입합니다. SheetKit은 워크시트 컨트롤 메타데이터와
컨트롤 속성 파트를 VML(Vector Markup Language) 폴백과 함께 기록하며, 버튼, 체크
박스, 옵션 버튼, 스핀 버튼, 스크롤 바, 그룹 박스, 레이블을 지원합니다.


지원 컨트롤 타입
----------------

SheetKit은 7가지 양식 컨트롤 타입을 지원합니다. TypeScript의 타입 문자열(및
Rust의 `FormControlType::parse`)은 대소문자를 구분하지 않습니다.

| 타입 문자열    | Rust 배리언트                   | 설명              |
| -------------- | ------------------------------- | ----------------- |
| `button`       | `FormControlType::Button`       | 명령 버튼         |
| `checkbox`     | `FormControlType::CheckBox`     | 체크 박스         |
| `optionButton` | `FormControlType::OptionButton` | 옵션(라디오) 버튼 |
| `spinButton`   | `FormControlType::SpinButton`   | 스핀 버튼         |
| `scrollBar`    | `FormControlType::ScrollBar`    | 스크롤 바         |
| `groupBox`     | `FormControlType::GroupBox`     | 그룹 박스         |
| `label`        | `FormControlType::Label`        | 레이블            |

`"checkbox"`의 별칭 `"check_box"`·`"check"`, `"optionButton"`의 별칭
`"option_button"`·`"radio"`·`"radioButton"`·`"radio_button"`, `"spinButton"`의
별칭 `"spin_button"`·`"spin"`·`"spinner"`, `"scrollBar"`의 별칭
`"scroll_bar"`·`"scroll"`, `"groupBox"`의 별칭 `"group_box"`·`"group"`도 함께
허용됩니다.


양식 컨트롤 작업
----------------

### `add_form_control(sheet, config)` / `addFormControl(sheet, config)`

`cell`에 고정된 양식 컨트롤을 워크시트에 추가합니다. Rust에서는
`FormControlConfig`의 편의 생성자 `button`, `checkbox`, `spin_button`,
`scroll_bar`도 사용할 수 있습니다.

`add_form_control`과 `addFormControl`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입           | TS 타입               | 설명                                  |
| -------------------- | ------------------- | --------------------- | ------------------------------------- |
| `sheet`              | `&str`              | `string`              | 대상 워크시트 이름                    |
| `config`             | `FormControlConfig` | `JsFormControlConfig` | 컨트롤 타입, 배치 셀, 크기, 동작 옵션 |

Rust에서 버튼, 셀 연결 체크 박스, 스핀 버튼, 스크롤 바를 추가하는 예제입니다.

~~~~ rust
use sheetkit::{FormControlConfig, Workbook};

let mut wb = Workbook::new();

// 버튼
let config = FormControlConfig::button("B2", "Click Me");
wb.add_form_control("Sheet1", config)?;

// 셀 연결이 포함된 체크 박스
let mut config = FormControlConfig::checkbox("B4", "Enable Feature");
config.cell_link = Some("$D$4".to_string());
config.checked = Some(true);
wb.add_form_control("Sheet1", config)?;

// 스핀 버튼
let config = FormControlConfig::spin_button("E2", 0, 100);
wb.add_form_control("Sheet1", config)?;

// 스크롤 바
let config = FormControlConfig::scroll_bar("F2", 0, 200);
wb.add_form_control("Sheet1", config)?;
~~~~

TypeScript에서 같은 양식 컨트롤을 추가하는 예제입니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// 버튼
wb.addFormControl("Sheet1", {
    controlType: "button",
    cell: "B2",
    text: "Click Me",
});

// 셀 연결이 포함된 체크 박스
wb.addFormControl("Sheet1", {
    controlType: "checkbox",
    cell: "B4",
    text: "Enable Feature",
    cellLink: "$D$4",
    checked: true,
});

// 스핀 버튼
wb.addFormControl("Sheet1", {
    controlType: "spinButton",
    cell: "E2",
    minValue: 0,
    maxValue: 100,
    increment: 5,
    currentValue: 50,
});

// 스크롤 바
wb.addFormControl("Sheet1", {
    controlType: "scrollBar",
    cell: "F2",
    minValue: 0,
    maxValue: 200,
    pageIncrement: 10,
});
~~~~

`sheet`가 없으면 `SheetNotFound`를, `cell`이나 `cell_link`가 잘못되었으면
`InvalidCellReference`를 반환합니다. 알 수 없는 `controlType`을 전달하거나,
`text` 또는 `macro_name`에 XML 1.0에서 허용되지 않는 문자가 들어 있거나,
`width`·`height`가 `0` 이하이거나 유한하지 않거나 워크시트 범위를 넘으면
`InvalidArgument`를 반환합니다. `min_value`가 `max_value`보다 크거나, 숫자
범위·증감값이 Excel 상한인 `30000`을 넘거나, `increment`·`page_increment`가
`0`일 때도 `InvalidArgument`를 반환합니다.

### `get_form_controls(sheet)` / `getFormControls(sheet)`

`sheet`의 모든 양식 컨트롤을 조회합니다. Rust에서는 `Vec<FormControlInfo>`를,
TypeScript에서는 `JsFormControlInfo[]`를 반환합니다.

`get_form_controls`와 `getFormControls`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입 | TS 타입  | 설명               |
| -------------------- | --------- | -------- | ------------------ |
| `sheet`              | `&str`    | `string` | 대상 워크시트 이름 |

Rust에서 `Sheet1`의 모든 양식 컨트롤을 조회하는 예제입니다.

~~~~ rust
let controls = wb.get_form_controls("Sheet1")?;
for ctrl in &controls {
    println!("{:?}: {}", ctrl.control_type, ctrl.cell);
}
~~~~

TypeScript에서 `Sheet1`의 모든 양식 컨트롤을 조회하는 예제입니다.

~~~~ typescript
const controls = wb.getFormControls("Sheet1");
for (const ctrl of controls) {
    console.log(`${ctrl.controlType}: ${ctrl.cell}`);
}
~~~~

`sheet`가 없으면 `SheetNotFound`를 반환합니다.

### `delete_form_control(sheet, index)` / `deleteFormControl(sheet, index)`

워크시트의 컨트롤 목록에서 0부터 시작하는 인덱스로 양식 컨트롤을 삭제합니다.
시트의 다른 컨트롤과 메모는 그대로 유지됩니다.

`delete_form_control`과 `deleteFormControl`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입 | TS 타입  | 설명                          |
| -------------------- | --------- | -------- | ----------------------------- |
| `sheet`              | `&str`    | `string` | 대상 워크시트 이름            |
| `index`              | `usize`   | `number` | 삭제할 컨트롤의 0 기반 인덱스 |

Rust에서 `Sheet1`의 첫 번째 양식 컨트롤을 삭제하는 예제입니다.

~~~~ rust
wb.delete_form_control("Sheet1", 0)?;
~~~~

TypeScript에서 `Sheet1`의 첫 번째 양식 컨트롤을 삭제하는 예제입니다.

~~~~ typescript
wb.deleteFormControl("Sheet1", 0);
~~~~

`sheet`가 없으면 `SheetNotFound`를 반환하며, `index`가 `sheet`의 컨트롤 수
이상이거나 TypeScript에서 음수 또는 정수가 아닌 값이면 `InvalidArgument`를
반환합니다.


설정 및 반환 타입
-----------------

### `FormControlConfig`

`FormControlConfig` 구조체(TypeScript에서는 `JsFormControlConfig`)는 워크시트에
추가할 양식 컨트롤의 설정을 정의합니다.

| 필드 (Rust / TS)                   | Rust 타입         | TS 타입    | 설명                                                                    |
| ---------------------------------- | ----------------- | ---------- | ----------------------------------------------------------------------- |
| `control_type` / `controlType`     | `FormControlType` | `string`   | 컨트롤 타입(필수, [지원 컨트롤 타입](#지원-컨트롤-타입) 참고)           |
| `cell`                             | `String`          | `string`   | 왼쪽 위 배치 셀(예: `"B2"`, 필수)                                       |
| `width`                            | `Option<f64>`     | `number?`  | 너비(포인트 단위, 미지정 시 컨트롤 타입별 기본값 적용)                  |
| `height`                           | `Option<f64>`     | `number?`  | 높이(포인트 단위, 미지정 시 컨트롤 타입별 기본값 적용)                  |
| `text`                             | `Option<String>`  | `string?`  | Button, CheckBox, OptionButton, GroupBox, Label의 표시 텍스트(선택)     |
| `macro_name` / `macroName`         | `Option<String>`  | `string?`  | Button 전용 VBA 매크로 이름(선택)                                       |
| `cell_link` / `cellLink`           | `Option<String>`  | `string?`  | CheckBox, OptionButton, SpinButton, ScrollBar의 값 바인딩 연결 셀(선택) |
| `checked`                          | `Option<bool>`    | `boolean?` | CheckBox와 OptionButton의 초기 선택 상태(선택)                          |
| `min_value` / `minValue`           | `Option<u32>`     | `number?`  | SpinButton과 ScrollBar의 최솟값(`0`~`30000`, 선택)                      |
| `max_value` / `maxValue`           | `Option<u32>`     | `number?`  | SpinButton과 ScrollBar의 최댓값(`0`~`30000`, 선택)                      |
| `increment`                        | `Option<u32>`     | `number?`  | SpinButton과 ScrollBar의 단계별 증감값(`1`~`30000`, 선택)               |
| `page_increment` / `pageIncrement` | `Option<u32>`     | `number?`  | ScrollBar 전용 페이지 단위 증감값(`1`~`30000`, 선택)                    |
| `current_value` / `currentValue`   | `Option<u32>`     | `number?`  | SpinButton과 ScrollBar의 현재 값(선택)                                  |
| `three_d` / `threeD`               | `Option<bool>`    | `boolean?` | 3D 음영 사용 여부(선택, 기본값: `true`)                                 |

### `FormControlInfo`

`FormControlInfo` 구조체(TypeScript에서는 `JsFormControlInfo`)는
`get_form_controls`나 `getFormControls`가 반환하는 양식 컨트롤 정보를 담습니다.

| 필드 (Rust / TS)                   | Rust 타입         | TS 타입    | 설명               |
| ---------------------------------- | ----------------- | ---------- | ------------------ |
| `control_type` / `controlType`     | `FormControlType` | `string`   | 컨트롤 타입        |
| `cell`                             | `String`          | `string`   | 배치 셀 참조       |
| `text`                             | `Option<String>`  | `string?`  | 표시 텍스트        |
| `macro_name` / `macroName`         | `Option<String>`  | `string?`  | VBA 매크로 이름    |
| `cell_link` / `cellLink`           | `Option<String>`  | `string?`  | 연결 셀 참조       |
| `checked`                          | `Option<bool>`    | `boolean?` | 선택 상태          |
| `current_value` / `currentValue`   | `Option<u32>`     | `number?`  | 현재 값            |
| `min_value` / `minValue`           | `Option<u32>`     | `number?`  | 최솟값             |
| `max_value` / `maxValue`           | `Option<u32>`     | `number?`  | 최댓값             |
| `increment`                        | `Option<u32>`     | `number?`  | 단계별 증감값      |
| `page_increment` / `pageIncrement` | `Option<u32>`     | `number?`  | 페이지 단위 증감값 |


동작 참고 사항
--------------

양식 컨트롤은 DrawingML 대신 워크시트 컨트롤 메타데이터, `xl/ctrlProps/` 파트,
그리고 VML 폴백(`xl/drawings/vmlDrawingN.vml`)을 사용합니다.

 -  양식 컨트롤은 같은 시트의 메모와 공존할 수 있으며, 두 요소가 함께 있으면
    하나의 VML 파일로 병합됩니다.
 -  양식 컨트롤은 같은 시트의 차트, 이미지, 도형과도 함께 사용할 수 있습니다.
 -  `cell_link`(TypeScript에서는 `cellLink`) 필드는 컨트롤의 값을 시트 셀에
    바인딩하며, 체크 박스와 옵션 버튼은 `TRUE`/`FALSE`를, 스핀 버튼과 스크롤
    바는 숫자 값을 기록합니다.
 -  컨트롤을 추가하거나 삭제해도 나머지 컨트롤은 바뀌지 않습니다. 드롭다운,
    목록 상자, ActiveX 컨트롤처럼 SheetKit이 만들 수 없는 종류도 마찬가지입니다.
 -  행이나 열을 편집하면 컨트롤이 연결된 셀, 목록 범위와 함께 이동하고, 시트
    이름을 바꾸면 이 참조들도 갱신됩니다. 연결된 셀이 삭제되면 링크는 `#REF!`가
    됩니다.
 -  버튼 컨트롤은 `macro_name`(TypeScript에서는 `macroName`) 필드로 VBA
    매크로를 연결합니다.
 -  `width`나 `height`를 지정하지 않으면 컨트롤 타입별 기본 크기가 자동으로
    적용됩니다.
