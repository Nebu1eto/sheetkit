차트
====

차트는 셀 범위의 데이터를 57가지 차트 유형으로 시각화하며, 두 셀(차트 영역의
왼쪽 위와 오른쪽 아래 모서리) 사이에 배치됩니다.


차트 작업
---------

### `add_chart(sheet, from_cell, to_cell, config)` / `addChart(sheet, fromCell, toCell, config)`

`from_cell`과 `to_cell` 사이에 배치되는 차트를 워크시트에 추가합니다.

`add_chart`와 `addChart`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS)     | Rust 타입      | TS 타입         | 설명                             |
| ------------------------ | -------------- | --------------- | -------------------------------- |
| `sheet`                  | `&str`         | `string`        | 대상 워크시트 이름               |
| `from_cell` / `fromCell` | `&str`         | `string`        | 왼쪽 위 배치 셀(예: `"D1"`)      |
| `to_cell` / `toCell`     | `&str`         | `string`        | 오른쪽 아래 배치 셀(예: `"K15"`) |
| `config`                 | `&ChartConfig` | `JsChartConfig` | 차트 설정                        |

Rust에서 `Sheet1`에 세로 막대 차트를 추가하는 예제입니다.

~~~~ rust
use sheetkit::{ChartConfig, ChartSeries, ChartType, Workbook};

let mut wb = Workbook::new();
let config = ChartConfig {
    chart_type: ChartType::Col,
    title: Some("Quarterly Sales".to_string()),
    series: vec![ChartSeries {
        name: "Revenue".to_string(),
        categories: "Sheet1!$A$2:$A$5".to_string(),
        values: "Sheet1!$B$2:$B$5".to_string(),
        x_values: None,
        bubble_sizes: None,
    }],
    show_legend: true,
    view_3d: None,
};
wb.add_chart("Sheet1", "D1", "K15", &config)?;
~~~~

TypeScript에서 같은 차트를 추가하는 예제입니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.addChart("Sheet1", "D1", "K15", {
    chartType: "col",
    title: "Quarterly Sales",
    series: [{
        name: "Revenue",
        categories: "Sheet1!$A$2:$A$5",
        values: "Sheet1!$B$2:$B$5",
    }],
    showLegend: true,
});
~~~~

`sheet`가 없으면 `SheetNotFound`를, `from_cell`이나 `to_cell`이 잘못되었으면
`InvalidCellReference`를, 주식 차트의 계열 수가 맞지 않으면 `InvalidArgument`를
반환합니다. Node.js에서는 지원되는 `chartType` 값만 허용하며, 알 수 없는
문자열이나 범위를 벗어난 `view3D` 정수를 전달하면 오류를 반환합니다.

### `delete_chart(sheet, cell)` / `deleteChart(sheet, cell)`

`cell`에 배치된 차트를 삭제합니다. 차트 데이터, 드로잉 배치, 관계 항목, 콘텐츠
타입 재정의를 모두 제거합니다. 다른 드로잉이 같은 차트 파트를 계속 참조하면
해당 배치와 관계만 제거하고 차트 파트는 유지합니다.

`delete_chart`와 `deleteChart`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입 | TS 타입  | 설명                         |
| -------------------- | --------- | -------- | ---------------------------- |
| `sheet`              | `&str`    | `string` | 대상 워크시트 이름           |
| `cell`               | `&str`    | `string` | 차트가 배치된 셀(예: `"D1"`) |

Rust에서 `"D1"`에 배치된 차트를 삭제하는 예제입니다.

~~~~ rust
wb.delete_chart("Sheet1", "D1")?;
~~~~

TypeScript에서 같은 차트를 삭제하는 예제입니다.

~~~~ typescript
wb.deleteChart("Sheet1", "D1");
~~~~

`sheet`가 없으면 `SheetNotFound`를, `cell`에 차트가 없으면 `ChartNotFound`를
반환합니다.

### 행, 열, 시트 편집 시 차트 동작

행이나 열을 삽입, 삭제, 복제하면 편집한 시트를 가리키는 모든 차트의 계열 참조가
이동하며, 시트 이름을 바꾸거나 시트를 삭제할 때도 참조가 함께 바뀝니다. 갱신
대상에는 계열 이름, 항목, 값, X 값, Y 값, 거품 크기가 포함됩니다.

이 동작은 `add_chart`로 추가한 차트와 파일에서 불러온 차트 모두에 적용됩니다.
파일에서 불러온 차트는 해당 참조 문자열만 수정되며, 차트 파트의 나머지 XML은
읽은 바이트 그대로 저장됩니다. 편집한 시트를 참조하지 않는 차트는 변경되지
않습니다. 차트 파트를 읽거나 다시 쓸 수 없으면 워크북을 변경하지 않고 편집이
실패합니다.

차트 제목 참조, 다단계 항목 참조, 데이터 레이블 범위, 오차 막대 범위, Excel
2013 확장 참조는 갱신되지 않습니다. 계열의 항목 열 전체를 삭제하면 해당 항목
참조에 `#REF!`가 기록됩니다. 자세한 내용은
[알려진 제한 사항](../guide/known-limitations.md#구조-편집)을 참고하세요.

새로 직렬화하는 차트 파트는 `c:chartSpace` 루트 요소로, 드로잉 파트는
`xdr:wsDr` 루트 요소로 저장합니다. 원본 XML을 그대로 유지해 저장하는 파트는
접두사 없는 기존 루트 요소를 포함해 원래 루트 요소를 보존할 수 있으며,
SheetKit은 두 형태를 모두 읽습니다.


설정 레퍼런스
-------------

### `ChartConfig`

`ChartConfig` 구조체(TypeScript에서는 `JsChartConfig`)는 차트 유형, 제목, 계열
목록, 범례 표시 여부, 선택적 3D 시점 설정을 정의합니다.

| 필드 (Rust / TS)             | Rust 타입              | TS 타입           | 설명                                                        |
| ---------------------------- | ---------------------- | ----------------- | ----------------------------------------------------------- |
| `chart_type` / `chartType`   | `ChartType`            | `string`          | 차트 유형([지원 차트 유형 57종](#지원-차트-유형-57종) 참고) |
| `title`                      | `Option<String>`       | `string?`         | 선택적 차트 제목                                            |
| `series`                     | `Vec<ChartSeries>`     | `JsChartSeries[]` | 데이터 계열 목록                                            |
| `show_legend` / `showLegend` | `bool`                 | `boolean?`        | 범례 표시 여부(TypeScript 기본값: `true`)                   |
| `view_3d` / `view3D`         | `Option<View3DConfig>` | `JsView3DConfig?` | 선택적 3D 회전 및 원근 설정                                 |

### `ChartSeries`

`ChartSeries` 구조체(TypeScript에서는 `JsChartSeries`)는 차트에 포함할 단일
데이터 계열을 정의합니다.

| 필드 (Rust / TS)               | Rust 타입        | TS 타입   | 설명                                                |
| ------------------------------ | ---------------- | --------- | --------------------------------------------------- |
| `name`                         | `String`         | `string`  | 계열 이름 또는 셀 참조(필수)                        |
| `categories`                   | `String`         | `string`  | 항목 축 데이터 범위(예: `"Sheet1!$A$2:$A$5"`, 필수) |
| `values`                       | `String`         | `string`  | 값 축 데이터 범위(예: `"Sheet1!$B$2:$B$5"`, 필수)   |
| `x_values` / `xValues`         | `Option<String>` | `string?` | 분산형 및 거품형 차트용 X축 값(선택)                |
| `bubble_sizes` / `bubbleSizes` | `Option<String>` | `string?` | 거품형 차트용 거품 크기 범위(선택)                  |

### `View3DConfig`

`View3DConfig` 구조체(TypeScript에서는 `JsView3DConfig`)는 3D 차트의 회전
각도와 원근감을 설정합니다. 3D 차트 유형에서 생략하면 Excel 호환 기본값이
자동으로 채워집니다.

등고선 차트는 표면형 차트를 위에서 본 것입니다. `contour`와
`wireframeContour`에서는 지정하지 않은 필드가 이 시점을 유지하며, `rot_x` /
`rotX`를 다른 값으로 바꾸면 3D 표면형 차트가 됩니다.

| 필드 (Rust / TS)                      | Rust 타입      | TS 타입    | 설명                                   |
| ------------------------------------- | -------------- | ---------- | -------------------------------------- |
| `rot_x` / `rotX`                      | `Option<i32>`  | `number?`  | X축 회전 각도(도 단위)                 |
| `rot_y` / `rotY`                      | `Option<i32>`  | `number?`  | Y축 회전 각도(도 단위)                 |
| `depth_percent` / `depthPercent`      | `Option<u32>`  | `number?`  | 차트 너비 대비 깊이 비율(`100` = 기본) |
| `right_angle_axes` / `rightAngleAxes` | `Option<bool>` | `boolean?` | 직각 축 사용 여부                      |
| `perspective`                         | `Option<u32>`  | `number?`  | 원근 시야각(도 단위)                   |

### 지원 차트 유형 57종

SheetKit은 아래 계열별로 57가지 차트 유형을 지원합니다. TypeScript에서는 차트
유형 문자열을 대소문자 구분 없이 비교하며, `"scatterLine"`의 별칭
`"scatterStraight"`, `"contour"`의 별칭 `"surfaceTop"`, `"wireframeContour"`의
별칭 `"surfaceTopWireframe"`도 함께 허용합니다.

#### 세로 막대 차트

다음 표는 15가지 세로 막대 차트 유형입니다.

| Rust                                     | TypeScript                      | 설명                                 |
| ---------------------------------------- | ------------------------------- | ------------------------------------ |
| `ChartType::Col`                         | `"col"`                         | 묶은 세로 막대                       |
| `ChartType::ColStacked`                  | `"colStacked"`                  | 누적 세로 막대                       |
| `ChartType::ColPercentStacked`           | `"colPercentStacked"`           | 100% 기준 누적 세로 막대             |
| `ChartType::Col3D`                       | `"col3D"`                       | 3D 묶은 세로 막대                    |
| `ChartType::Col3DStacked`                | `"col3DStacked"`                | 3D 누적 세로 막대                    |
| `ChartType::Col3DPercentStacked`         | `"col3DPercentStacked"`         | 3D 100% 기준 누적 세로 막대          |
| `ChartType::Col3DCone`                   | `"col3DCone"`                   | 3D 원뿔 세로 막대                    |
| `ChartType::Col3DConeStacked`            | `"col3DConeStacked"`            | 3D 누적 원뿔 세로 막대               |
| `ChartType::Col3DConePercentStacked`     | `"col3DConePercentStacked"`     | 3D 100% 기준 누적 원뿔 세로 막대     |
| `ChartType::Col3DPyramid`                | `"col3DPyramid"`                | 3D 피라미드 세로 막대                |
| `ChartType::Col3DPyramidStacked`         | `"col3DPyramidStacked"`         | 3D 누적 피라미드 세로 막대           |
| `ChartType::Col3DPyramidPercentStacked`  | `"col3DPyramidPercentStacked"`  | 3D 100% 기준 누적 피라미드 세로 막대 |
| `ChartType::Col3DCylinder`               | `"col3DCylinder"`               | 3D 원통 세로 막대                    |
| `ChartType::Col3DCylinderStacked`        | `"col3DCylinderStacked"`        | 3D 누적 원통 세로 막대               |
| `ChartType::Col3DCylinderPercentStacked` | `"col3DCylinderPercentStacked"` | 3D 100% 기준 누적 원통 세로 막대     |

#### 가로 막대 차트

다음 표는 6가지 가로 막대 차트 유형입니다.

| Rust                             | TypeScript              | 설명                        |
| -------------------------------- | ----------------------- | --------------------------- |
| `ChartType::Bar`                 | `"bar"`                 | 묶은 가로 막대              |
| `ChartType::BarStacked`          | `"barStacked"`          | 누적 가로 막대              |
| `ChartType::BarPercentStacked`   | `"barPercentStacked"`   | 100% 기준 누적 가로 막대    |
| `ChartType::Bar3D`               | `"bar3D"`               | 3D 묶은 가로 막대           |
| `ChartType::Bar3DStacked`        | `"bar3DStacked"`        | 3D 누적 가로 막대           |
| `ChartType::Bar3DPercentStacked` | `"bar3DPercentStacked"` | 3D 100% 기준 누적 가로 막대 |

#### 꺾은선 차트

다음 표는 4가지 꺾은선 차트 유형입니다.

| Rust                            | TypeScript             | 설명                  |
| ------------------------------- | ---------------------- | --------------------- |
| `ChartType::Line`               | `"line"`               | 꺾은선                |
| `ChartType::LineStacked`        | `"lineStacked"`        | 누적 꺾은선           |
| `ChartType::LinePercentStacked` | `"linePercentStacked"` | 100% 기준 누적 꺾은선 |
| `ChartType::Line3D`             | `"line3D"`             | 3D 꺾은선             |

#### 원형 차트

다음 표는 4가지 원형 차트 유형입니다.

| Rust                  | TypeScript   | 설명              |
| --------------------- | ------------ | ----------------- |
| `ChartType::Pie`      | `"pie"`      | 원형              |
| `ChartType::Pie3D`    | `"pie3D"`    | 3D 원형           |
| `ChartType::PieOfPie` | `"pieOfPie"` | 원형 대 원형      |
| `ChartType::BarOfPie` | `"barOfPie"` | 원형 대 가로 막대 |

#### 영역 차트

다음 표는 6가지 영역 차트 유형입니다.

| Rust                              | TypeScript               | 설명                   |
| --------------------------------- | ------------------------ | ---------------------- |
| `ChartType::Area`                 | `"area"`                 | 영역                   |
| `ChartType::AreaStacked`          | `"areaStacked"`          | 누적 영역              |
| `ChartType::AreaPercentStacked`   | `"areaPercentStacked"`   | 100% 기준 누적 영역    |
| `ChartType::Area3D`               | `"area3D"`               | 3D 영역                |
| `ChartType::Area3DStacked`        | `"area3DStacked"`        | 3D 누적 영역           |
| `ChartType::Area3DPercentStacked` | `"area3DPercentStacked"` | 3D 100% 기준 누적 영역 |

#### 분산형 차트

다음 표는 3가지 분산형 차트 유형입니다.

| Rust                       | TypeScript        | 설명               |
| -------------------------- | ----------------- | ------------------ |
| `ChartType::Scatter`       | `"scatter"`       | 선 없이 표식만     |
| `ChartType::ScatterSmooth` | `"scatterSmooth"` | 부드러운 선과 표식 |
| `ChartType::ScatterLine`   | `"scatterLine"`   | 표식 없는 직선     |

#### 방사형 차트

다음 표는 3가지 방사형 차트 유형입니다.

| Rust                     | TypeScript      | 설명               |
| ------------------------ | --------------- | ------------------ |
| `ChartType::Radar`       | `"radar"`       | 방사형             |
| `ChartType::RadarFilled` | `"radarFilled"` | 채워진 방사형      |
| `ChartType::RadarMarker` | `"radarMarker"` | 표식이 있는 방사형 |

#### 주식 차트

다음 표는 4가지 주식 차트 유형입니다.

| Rust                    | TypeScript     | 설명                       |
| ----------------------- | -------------- | -------------------------- |
| `ChartType::StockHLC`   | `"stockHLC"`   | 고가-저가-종가             |
| `ChartType::StockOHLC`  | `"stockOHLC"`  | 시가-고가-저가-종가        |
| `ChartType::StockVHLC`  | `"stockVHLC"`  | 거래량-고가-저가-종가      |
| `ChartType::StockVOHLC` | `"stockVOHLC"` | 거래량-시가-고가-저가-종가 |

주식 차트는 차트 유형 이름에 적힌 순서대로 계열을 전달해야 합니다. `stockHLC`,
`stockOHLC`, `stockVHLC`, `stockVOHLC`는 각각 정확히 3개, 4개, 4개, 5개의
계열이 필요하며, 다른 개수를 전달하면 `add_chart`와 `addChart`가
`InvalidArgument` 오류를 반환합니다.

#### 표면형 및 등고선 차트

다음 표는 6가지 표면형 및 등고선 차트 유형입니다.

| Rust                            | TypeScript             | 설명                                  |
| ------------------------------- | ---------------------- | ------------------------------------- |
| `ChartType::Surface`            | `"surface"`            | 3D 표면형                             |
| `ChartType::Surface3D`          | `"surface3D"`          | 3D 표면형(`Surface`와 같음)           |
| `ChartType::SurfaceWireframe`   | `"surfaceWireframe"`   | 와이어프레임 표면형                   |
| `ChartType::SurfaceWireframe3D` | `"surfaceWireframe3D"` | `SurfaceWireframe`과 같음             |
| `ChartType::Contour`            | `"contour"`            | 등고선형(위에서 본 표면형)            |
| `ChartType::WireframeContour`   | `"wireframeContour"`   | 와이어프레임 등고선형(위에서 본 모습) |

#### 기타 차트

다음 표는 도넛형 및 거품형 차트 유형입니다.

| Rust                  | TypeScript   | 설명      |
| --------------------- | ------------ | --------- |
| `ChartType::Doughnut` | `"doughnut"` | 도넛형    |
| `ChartType::Bubble`   | `"bubble"`   | 거품형    |
| `ChartType::Bubble3D` | `"bubble3D"` | 3D 거품형 |

#### 콤보 차트

다음 표는 3가지 콤보 차트 유형입니다.

| Rust                               | TypeScript                | 설명                              |
| ---------------------------------- | ------------------------- | --------------------------------- |
| `ChartType::ColLine`               | `"colLine"`               | 세로 막대 + 꺾은선                |
| `ChartType::ColLineStacked`        | `"colLineStacked"`        | 누적 세로 막대 + 꺾은선           |
| `ChartType::ColLinePercentStacked` | `"colLinePercentStacked"` | 100% 기준 누적 세로 막대 + 꺾은선 |
