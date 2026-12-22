도형
====

워크시트에 프리셋 도형을 삽입합니다. 도형은 두 셀(왼쪽 위와 오른쪽 아래 모서리)
사이에 배치되며 텍스트, 채우기 색상, 선 스타일을 지정할 수 있습니다.


지원 도형 타입
--------------

SheetKit은 28가지 프리셋 도형을 지원합니다. 아래 표에서 **Rust**는 `ShapeType`
열거형 배리언트, **TypeScript**는 기본 `shapeType` 문자열, **OOXML 프리셋**은
드로잉 XML의 `a:prstGeom/@prst`에 기록되는 프리셋 이름을 나타냅니다.

| Rust                             | TypeScript              | OOXML 프리셋            | 설명                 |
| -------------------------------- | ----------------------- | ----------------------- | -------------------- |
| `ShapeType::Rect`                | `"rect"`                | `rect`                  | 직사각형             |
| `ShapeType::RoundRect`           | `"roundRect"`           | `roundRect`             | 둥근 직사각형        |
| `ShapeType::Ellipse`             | `"ellipse"`             | `ellipse`               | 타원 / 원            |
| `ShapeType::Triangle`            | `"triangle"`            | `triangle`              | 삼각형               |
| `ShapeType::Diamond`             | `"diamond"`             | `diamond`               | 다이아몬드           |
| `ShapeType::Pentagon`            | `"pentagon"`            | `pentagon`              | 오각형               |
| `ShapeType::Hexagon`             | `"hexagon"`             | `hexagon`               | 육각형               |
| `ShapeType::Octagon`             | `"octagon"`             | `octagon`               | 팔각형               |
| `ShapeType::RightArrow`          | `"rightArrow"`          | `rightArrow`            | 오른쪽 화살표        |
| `ShapeType::LeftArrow`           | `"leftArrow"`           | `leftArrow`             | 왼쪽 화살표          |
| `ShapeType::UpArrow`             | `"upArrow"`             | `upArrow`               | 위쪽 화살표          |
| `ShapeType::DownArrow`           | `"downArrow"`           | `downArrow`             | 아래쪽 화살표        |
| `ShapeType::LeftRightArrow`      | `"leftRightArrow"`      | `leftRightArrow`        | 좌우 화살표          |
| `ShapeType::UpDownArrow`         | `"upDownArrow"`         | `upDownArrow`           | 상하 화살표          |
| `ShapeType::Star4`               | `"star4"`               | `star4`                 | 4각 별               |
| `ShapeType::Star5`               | `"star5"`               | `star5`                 | 5각 별               |
| `ShapeType::Star6`               | `"star6"`               | `star6`                 | 6각 별               |
| `ShapeType::FlowchartProcess`    | `"flowChartProcess"`    | `flowChartProcess`      | 순서도 프로세스      |
| `ShapeType::FlowchartDecision`   | `"flowChartDecision"`   | `flowChartDecision`     | 순서도 판단          |
| `ShapeType::FlowchartTerminator` | `"flowChartTerminator"` | `flowChartTerminator`   | 순서도 종료          |
| `ShapeType::FlowchartData`       | `"flowChartData"`       | `flowChartInputOutput`  | 순서도 데이터(I/O)   |
| `ShapeType::Heart`               | `"heart"`               | `heart`                 | 하트                 |
| `ShapeType::Lightning`           | `"lightning"`           | `lightningBolt`         | 번개                 |
| `ShapeType::Plus`                | `"plus"`                | `mathPlus`              | 더하기               |
| `ShapeType::Minus`               | `"minus"`               | `mathMinus`             | 빼기                 |
| `ShapeType::Cloud`               | `"cloud"`               | `cloud`                 | 구름                 |
| `ShapeType::Callout1`            | `"callout1"`            | `wedgeRectCallout`      | 직사각형 말풍선      |
| `ShapeType::Callout2`            | `"callout2"`            | `wedgeRoundRectCallout` | 둥근 직사각형 말풍선 |

TypeScript의 도형 타입 문자열(및 Rust의 `ShapeType::parse`)은 대소문자를
구분하지 않습니다. `"rect"`의 별칭 `"rectangle"`, `"roundRect"`의 별칭
`"roundedRectangle"`, `"ellipse"`의 별칭 `"circle"`·`"oval"`, 그리고
`"lightningBolt"`, `"mathPlus"`, `"mathMinus"`, `"wedgeRectCallout"`,
`"wedgeRoundRectCallout"` 같은 OOXML 프리셋 이름도 함께 허용됩니다.


도형 작업
---------

### `add_shape(sheet, config)` / `addShape(sheet, config)`

`from_cell`과 `to_cell` 사이에 배치되는 도형을 워크시트에 추가합니다.

`add_shape`와 `addShape`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입      | TS 타입         | 설명                                    |
| -------------------- | -------------- | --------------- | --------------------------------------- |
| `sheet`              | `&str`         | `string`        | 대상 워크시트 이름                      |
| `config`             | `&ShapeConfig` | `JsShapeConfig` | 도형 타입, 배치 셀, 텍스트, 스타일 설정 |

Rust에서 `"B2"`부터 `"F10"`까지 걸치는 스타일 적용 둥근 직사각형을 추가하는
예제입니다.

~~~~ rust
use sheetkit::{ShapeConfig, ShapeType, Workbook};

let mut wb = Workbook::new();
let config = ShapeConfig {
    shape_type: ShapeType::RoundRect,
    from_cell: "B2".to_string(),
    to_cell: "F10".to_string(),
    text: Some("Hello World".to_string()),
    fill_color: Some("4472C4".to_string()),
    line_color: Some("2F528F".to_string()),
    line_width: Some(1.5),
};
wb.add_shape("Sheet1", &config)?;
~~~~

TypeScript에서 같은 도형을 추가하는 예제입니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.addShape("Sheet1", {
    shapeType: "roundRect",
    fromCell: "B2",
    toCell: "F10",
    text: "Hello World",
    fillColor: "4472C4",
    lineColor: "2F528F",
    lineWidth: 1.5,
});
~~~~

`sheet`가 없으면 `SheetNotFound`를, `from_cell`이나 `to_cell`이 잘못되었으면
`InvalidCellReference`를, 색상이 16진수 텍스트가 아니거나(메시지에 채우기인지
선인지 표시됩니다) `line_width`가 유한하지 않거나 `0.0..=1584.0` 포인트 범위를
벗어나면 `InvalidArgument`를 반환합니다. TypeScript의 `addShape`(또는 Rust의
`ShapeType::parse`)에 알 수 없는 도형 타입 문자열을 전달하면 오류(Rust에서는
`Error::Internal`)를 반환합니다.


설정 타입
---------

### `ShapeConfig`

`ShapeConfig` 구조체(TypeScript에서는 `JsShapeConfig`)는 도형의 종류, 배치
범위, 선택적 텍스트와 스타일을 정의합니다.

| 필드 (Rust / TS)           | Rust 타입        | TS 타입   | 설명                                                                               |
| -------------------------- | ---------------- | --------- | ---------------------------------------------------------------------------------- |
| `shape_type` / `shapeType` | `ShapeType`      | `string`  | 프리셋 도형 타입(필수, [지원 도형 타입](#지원-도형-타입) 참고)                     |
| `from_cell` / `fromCell`   | `String`         | `string`  | 왼쪽 위 배치 셀(예: `"B2"`, 필수)                                                  |
| `to_cell` / `toCell`       | `String`         | `string`  | 오른쪽 아래 배치 셀(예: `"F10"`, 필수)                                             |
| `text`                     | `Option<String>` | `string?` | 도형 내부에 표시할 텍스트(선택)                                                    |
| `fill_color` / `fillColor` | `Option<String>` | `string?` | `RRGGBB` 또는 `AARRGGBB` 16진수 채우기 색상. `#`은 생략 가능(예: `"4472C4"`, 선택) |
| `line_color` / `lineColor` | `Option<String>` | `string?` | 같은 형식의 선 색상(예: `"2F528F"`, 선택)                                          |
| `line_width` / `lineWidth` | `Option<f64>`    | `number?` | 선 너비(포인트 단위, `0`~`1584`, 선택)                                             |


동작 참고 사항
--------------

도형은 드로잉 XML에 직접 내장되므로 차트나 이미지와 달리 외부 관계 항목이
필요하지 않습니다.

 -  각 도형은 `<xdr:twoCellAnchor>` 내부의 `<xdr:sp>` 요소로 기록됩니다.
 -  채우기 색상과 선 색상은 아무것도 변경하기 전에 검사합니다. `FF`가 아닌 알파
    값은 채우기나 선의 투명도로 기록됩니다.
 -  선 너비는 내부적으로 포인트에서 EMU로 변환됩니다(`1`포인트 = `12,700` EMU).
 -  같은 워크시트에 여러 도형을 추가할 수 있으며 차트나 이미지와 함께 사용할 수
    있습니다.
