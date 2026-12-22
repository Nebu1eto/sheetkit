데이터 기능
===========

워크시트에서 시각 요소, 셀 규칙, 테이블, 메모와 댓글, 데이터 형식 변환을 다루는
방법을 안내합니다.


차트
----

워크시트에 차트를 추가해 셀 범위의 데이터를 시각화할 수 있습니다. 각 차트는
좌상단 셀과 우하단 셀 사이에 배치됩니다.

SheetKit은 57가지 차트 유형을 지원합니다. TypeScript에서는 `chartType` 문자열의
대소문자를 구분하지 않습니다. 표준 문자열로는 `"scatterLine"`, `"surface3D"`,
`"surfaceWireframe3D"`를 사용합니다(별칭인 `"scatterStraight"`, `"surfaceTop"`,
`"surfaceTopWireframe"`도 함께 허용됩니다).

57가지 차트 유형 전체 목록과 `ChartConfig`, `ChartSeries`, `View3DConfig`
필드는 [차트 API 레퍼런스](../api-reference/chart.md)를 참고하세요.

### Rust

~~~~ rust
use sheetkit::{CellValue, ChartConfig, ChartSeries, ChartType, Workbook};

let mut wb = Workbook::new();

// 분기별 매출 데이터를 채웁니다
let quarters = [("Q1", 1500.0), ("Q2", 2100.0), ("Q3", 1850.0), ("Q4", 2400.0)];
for (idx, (quarter, revenue)) in quarters.iter().enumerate() {
    let row = idx + 1;
    wb.set_cell_value("Sheet1", &format!("A{row}"), CellValue::String((*quarter).into()))?;
    wb.set_cell_value("Sheet1", &format!("B{row}"), CellValue::Number(*revenue))?;
}

// D1부터 K15 영역에 세로 막대형 차트를 배치합니다
wb.add_chart(
    "Sheet1",
    "D1",
    "K15",
    &ChartConfig {
        chart_type: ChartType::Col,
        title: Some("Quarterly Revenue".into()),
        series: vec![ChartSeries {
            name: "Revenue".into(),
            categories: "Sheet1!$A$1:$A$4".into(),
            values: "Sheet1!$B$1:$B$4".into(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: true,
        view_3d: None,
    },
)?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

const quarters: Array<[string, number]> = [
    ['Q1', 1500],
    ['Q2', 2100],
    ['Q3', 1850],
    ['Q4', 2400],
];
for (const [idx, [quarter, revenue]] of quarters.entries()) {
    const row = idx + 1;
    wb.setCellValue('Sheet1', `A${row}`, quarter);
    wb.setCellValue('Sheet1', `B${row}`, revenue);
}

wb.addChart('Sheet1', 'D1', 'K15', {
    chartType: 'col',
    title: 'Quarterly Revenue',
    series: [
        {
            name: 'Revenue',
            categories: 'Sheet1!$A$1:$A$4',
            values: 'Sheet1!$B$1:$B$4',
        },
    ],
    showLegend: true,
});
~~~~


이미지
------

워크시트의 지정한 셀에 픽셀 크기를 명시해 이미지를 삽입할 수 있습니다. PNG,
JPEG, GIF, BMP, ICO, TIFF, SVG, EMF, EMZ, WMF, WMZ 등 11가지 형식을 지원합니다.
TypeScript에서는 형식 문자열의 대소문자를 구분하지 않으며 `"jpg"`와 `"tif"`도
허용합니다.

`ImageConfig`, `PictureInfo`, 신뢰할 수 없는 워크북에서의 복사 제한은
[이미지 API 레퍼런스](../api-reference/image.md)를 참고하세요.

### Rust

~~~~ rust
use sheetkit::{ImageConfig, ImageFormat, Workbook};

let mut wb = Workbook::new();

let image_bytes = std::fs::read("logo.png")?;

wb.add_image(
    "Sheet1",
    &ImageConfig {
        data: image_bytes,
        format: ImageFormat::Png,
        from_cell: "B2".into(),
        width_px: 200,
        height_px: 100,
    },
)?;

let pictures = wb.get_pictures("Sheet1", "B2")?;
wb.delete_picture("Sheet1", "B2")?;
~~~~

### TypeScript

~~~~ typescript
import { readFileSync } from 'node:fs';
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
const imageData = readFileSync('logo.png');

wb.addImage('Sheet1', {
    data: imageData,
    format: 'png',
    fromCell: 'B2',
    widthPx: 200,
    heightPx: 100,
});

const pictures = wb.getPictures('Sheet1', 'B2');
wb.deletePicture('Sheet1', 'B2');
~~~~


도형, 슬라이서, 양식 컨트롤, 스파크라인
---------------------------------------

워크시트에 도형, 테이블 슬라이서, 대화형 양식 컨트롤, 셀 내 스파크라인을 추가할
수 있습니다.

### 도형

좌상단 셀과 우하단 셀 사이에 기본 도형을 배치합니다. 도형에는 텍스트, 16진수
채우기/선 색상(`"4472C4"` 또는 `"#4472C4"`), 포인트 단위의 선 두께를 설정할 수
있습니다.

지원하는 도형 유형 전체 목록과 `ShapeConfig` 옵션은
[도형 API 레퍼런스](../api-reference/shape.md)를 참고하세요.

#### Rust

~~~~ rust
use sheetkit::{ShapeConfig, ShapeType, Workbook};

let mut wb = Workbook::new();

wb.add_shape(
    "Sheet1",
    &ShapeConfig {
        shape_type: ShapeType::RoundRect,
        from_cell: "B2".into(),
        to_cell: "F10".into(),
        text: Some("Status: On Track".into()),
        fill_color: Some("4472C4".into()),
        line_color: Some("2F528F".into()),
        line_width: Some(1.5),
    },
)?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.addShape('Sheet1', {
    shapeType: 'roundRect',
    fromCell: 'B2',
    toCell: 'F10',
    text: 'Status: On Track',
    fillColor: '4472C4',
    lineColor: '2F528F',
    lineWidth: 1.5,
});
~~~~

### 슬라이서

테이블 열을 대상으로 대화형 필터 컨트롤을 추가합니다(Excel 2010 이상). 각
슬라이서는 이름으로 기존 테이블과 연결되며 지정한 열의 값을 필터링합니다.
테이블을 삭제하려면 슬라이서를 먼저 삭제하세요.

`SlicerConfig`, `SlicerInfo`, 기본 제공 슬라이서 스타일 이름은
[슬라이서 API 레퍼런스](../api-reference/slicer.md)를 참고하세요.

#### Rust

~~~~ rust
use sheetkit::{SlicerConfig, Workbook};

let mut wb = Workbook::new();
// "Sheet1"에 "Status" 열을 포함한 "Table1" 테이블이 있다고 가정합니다

wb.add_slicer(
    "Sheet1",
    &SlicerConfig {
        name: "StatusFilter".into(),
        cell: "F1".into(),
        table_name: "Table1".into(),
        column_name: "Status".into(),
        caption: Some("Status".into()),
        style: Some("SlicerStyleLight1".into()),
        width: Some(200),
        height: Some(200),
        show_caption: Some(true),
        column_count: None,
    },
)?;

let slicers = wb.get_slicers("Sheet1")?;
wb.delete_slicer("Sheet1", "StatusFilter")?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
// "Sheet1"에 "Status" 열을 포함한 "Table1" 테이블이 있다고 가정합니다

wb.addSlicer('Sheet1', {
    name: 'StatusFilter',
    cell: 'F1',
    tableName: 'Table1',
    columnName: 'Status',
    caption: 'Status',
    style: 'SlicerStyleLight1',
    width: 200,
    height: 200,
    showCaption: true,
});

const slicers = wb.getSlicers('Sheet1');
wb.deleteSlicer('Sheet1', 'StatusFilter');
~~~~

### 양식 컨트롤

워크시트 컨트롤 메타데이터와 VML 폴백으로 구성된 클래식 Excel 양식
컨트롤(`button`, `checkbox`, `optionButton`, `spinButton`, `scrollBar`,
`groupBox`, `label`)을 삽입합니다. 확인란, 옵션 버튼, 스핀 버튼, 스크롤 막대는
`cell_link`/`cellLink`로 상태나 숫자를 워크시트 셀에 바인딩할 수 있습니다.

모든 컨트롤 유형, 별칭, `FormControlConfig`, `FormControlInfo`는
[양식 컨트롤 API 레퍼런스](../api-reference/form-control.md)를 참고하세요.

#### Rust

~~~~ rust
use sheetkit::{FormControlConfig, Workbook};

let mut wb = Workbook::new();

let mut checkbox = FormControlConfig::checkbox("B4", "Enable Feature");
checkbox.cell_link = Some("$D$4".into());
checkbox.checked = Some(true);
wb.add_form_control("Sheet1", checkbox)?;

let controls = wb.get_form_controls("Sheet1")?;
wb.delete_form_control("Sheet1", 0)?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.addFormControl('Sheet1', {
    controlType: 'checkbox',
    cell: 'B4',
    text: 'Enable Feature',
    cellLink: '$D$4',
    checked: true,
});

const controls = wb.getFormControls('Sheet1');
wb.deleteFormControl('Sheet1', 0);
~~~~

### 스파크라인

개별 셀 안에 미니 차트를 렌더링합니다. SheetKit은 세 가지 스파크라인
유형(`"line"`, `"column"`, 승패형인 `"stacked"`)과 `0`부터 `35`까지의 Excel
스타일 프리셋을 지원합니다.

#### Rust

~~~~ rust
use sheetkit::{CellValue, SparklineConfig, SparklineType, Workbook};

let mut wb = Workbook::new();

for i in 1..=10 {
    wb.set_cell_value("Sheet1", &format!("A{i}"), CellValue::from(i as f64 * 1.5))?;
}

let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
config.sparkline_type = SparklineType::Column;
config.high_point = true;
config.low_point = true;
config.style = Some(5);

wb.add_sparkline("Sheet1", &config)?;

let sparklines = wb.get_sparklines("Sheet1")?;
wb.remove_sparkline("Sheet1", "B1")?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

for (let i = 1; i <= 10; i++) {
    wb.setCellValue('Sheet1', `A${i}`, i * 1.5);
}

wb.addSparkline('Sheet1', {
    dataRange: 'Sheet1!A1:A10',
    location: 'B1',
    sparklineType: 'column',
    highPoint: true,
    lowPoint: true,
    style: 5,
});

const sparklines = wb.getSparklines('Sheet1');
wb.removeSparkline('Sheet1', 'B1');
~~~~

`SparklineConfig` 옵션의 Rust와 TypeScript 필드 대응은 아래 표와 같습니다.

| 필드 (Rust / TS)                     | Rust 타입       | TS 타입    | 설명                                                          |
| ------------------------------------ | --------------- | ---------- | ------------------------------------------------------------- |
| `data_range` / `dataRange`           | `String`        | `string`   | 데이터 소스 범위(예: `"Sheet1!A1:A10"`, `"'My Data'!A1:A10"`) |
| `location`                           | `String`        | `string`   | 스파크라인을 렌더링할 단일 대상 셀                            |
| `sparkline_type` / `sparklineType`   | `SparklineType` | `string?`  | `"line"`, `"column"`, `"stacked"`(승패)                       |
| `markers`                            | `bool`          | `boolean?` | 꺾은선 스파크라인의 데이터 표식 표시                          |
| `high_point` / `highPoint`           | `bool`          | `boolean?` | 최댓값 강조                                                   |
| `low_point` / `lowPoint`             | `bool`          | `boolean?` | 최솟값 강조                                                   |
| `first_point` / `firstPoint`         | `bool`          | `boolean?` | 첫 번째 포인트 강조                                           |
| `last_point` / `lastPoint`           | `bool`          | `boolean?` | 마지막 포인트 강조                                            |
| `negative_points` / `negativePoints` | `bool`          | `boolean?` | 음수 값 강조                                                  |
| `show_axis` / `showAxis`             | `bool`          | `boolean?` | 가로축 표시                                                   |
| `line_weight` / `lineWeight`         | `Option<f64>`   | `number?`  | 포인트 단위 선 두께                                           |
| `style`                              | `Option<u32>`   | `number?`  | 색상을 지정하는 기본 제공 스타일 프리셋(`0`~`35`)             |

유효성 검사 규칙과 추가 예제는 API 레퍼런스의
[스파크라인](../api-reference/advanced.md#스파크라인)을 참고하세요.


데이터 유효성 검사
------------------

셀 범위에 데이터 유효성 검사 규칙을 추가해 사용자가 입력할 수 있는 값을
제한하거나 입력 안내를 표시할 수 있습니다.

### 유효성 검사 유형

아래 표는 SheetKit이 지원하는 여덟 가지 유효성 검사 유형을 정리한 것입니다.

| Rust 배리언트                | TS 문자열      | 설명                            |
| ---------------------------- | -------------- | ------------------------------- |
| `ValidationType::None`       | `"none"`       | 제한 없음(입력 프롬프트만 표시) |
| `ValidationType::Whole`      | `"whole"`      | 정수 제약                       |
| `ValidationType::Decimal`    | `"decimal"`    | 소수 제약                       |
| `ValidationType::List`       | `"list"`       | 드롭다운 목록                   |
| `ValidationType::Date`       | `"date"`       | 날짜 제약                       |
| `ValidationType::Time`       | `"time"`       | 시간 제약                       |
| `ValidationType::TextLength` | `"textLength"` | 텍스트 길이 제약                |
| `ValidationType::Custom`     | `"custom"`     | 사용자 정의 수식 제약           |

### 연산자와 오류 스타일

`sqref`에는 대상 셀 범위 참조(예: `"C2:C100"` 또는 열 전체 `"C:C"`)를
지정합니다. `none` 이외의 유효성 검사 유형에서는 `formula1`이 필수이며,
`between`이나 `notBetween` 연산자를 사용할 때는 `formula2`도 필수입니다.

 -  **비교 연산자**: `Between`, `NotBetween`, `Equal`, `NotEqual`, `LessThan`,
    `LessThanOrEqual`, `GreaterThan`, `GreaterThanOrEqual`을 지원합니다.
    TypeScript 입력은 대소문자를 구분하지 않으며, 출력에서는 `"between"`,
    `"notBetween"`, `"lessThan"` 같은 camelCase 문자열을 반환합니다.
 -  **오류 스타일**: `Stop`, `Warning`, `Information`(TypeScript에서는
    `"stop"`, `"warning"`, `"information"`)은 잘못된 값을 입력했을 때 표시되는
    경고 대화 상자의 심각도를 제어합니다.

### Rust

~~~~ rust
use sheetkit::{DataValidationConfig, ErrorStyle, ValidationType, Workbook};

let mut wb = Workbook::new();

// 드롭다운 목록 유효성 검사를 설정합니다
wb.add_data_validation(
    "Sheet1",
    &DataValidationConfig {
        sqref: "C2:C100".into(),
        validation_type: ValidationType::List,
        operator: None,
        formula1: Some("\"Achieved,Not Achieved,In Progress\"".into()),
        formula2: None,
        allow_blank: true,
        show_input_message: true,
        prompt_title: Some("Select Status".into()),
        prompt_message: Some("Choose from the dropdown".into()),
        show_error_message: true,
        error_style: Some(ErrorStyle::Stop),
        error_title: Some("Invalid".into()),
        error_message: Some("Select a value from the list".into()),
    },
)?;

let validations = wb.get_data_validations("Sheet1")?;
wb.remove_data_validation("Sheet1", "C2:C100")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 드롭다운 목록 유효성 검사를 설정합니다
wb.addDataValidation('Sheet1', {
    sqref: 'C2:C100',
    validationType: 'list',
    formula1: '"Achieved,Not Achieved,In Progress"',
    allowBlank: true,
    showInputMessage: true,
    promptTitle: 'Select Status',
    promptMessage: 'Choose from the dropdown',
    showErrorMessage: true,
    errorStyle: 'stop',
    errorTitle: 'Invalid',
    errorMessage: 'Select a value from the list',
});

const validations = wb.getDataValidations('Sheet1');
wb.removeDataValidation('Sheet1', 'C2:C100');
~~~~

연산자와 전체 설정 옵션은
[데이터 유효성 검사 API 레퍼런스](../api-reference/data-features.md#데이터-유효성-검사)를
참고하세요.


조건부 서식
-----------

셀 값이나 수식에 따라 셀 모양을 동적으로 변경합니다. SheetKit은 값 비교, 색상
스케일, 데이터 막대, 상위/하위 N개, 평균, 중복 값, 빈 셀, 오류 셀, 텍스트
일치를 포함한 17가지 규칙 유형을 지원합니다.

대상 범위 문자열에는 공백으로 구분한 여러 셀과 범위를 나열할 수 있으며, 열
전체(`A:C`)나 행 전체(`2:5`)도 지정할 수 있습니다. SheetKit은 Excel의 저장
방식에 맞춰 열 전체와 행 전체 참조를 확장하므로, `A:A`를 지정하면
`get_conditional_formats`/`getConditionalFormats`에서 `A1:A1048576`으로
반환됩니다.

### Rust

~~~~ rust
use sheetkit::{
    CfOperator, CfValueType, ConditionalFormatRule, ConditionalFormatType,
    ConditionalStyle, FillStyle, FontStyle, PatternType, StyleColor, Workbook,
};

let mut wb = Workbook::new();

// 100보다 큰 셀을 강조합니다
let cell_is_rules = vec![ConditionalFormatRule {
    rule_type: ConditionalFormatType::CellIs {
        operator: CfOperator::GreaterThan,
        formula: "100".into(),
        formula2: None,
    },
    format: Some(ConditionalStyle {
        font: Some(FontStyle {
            color: Some(StyleColor::Rgb("#FF0000".into())),
            ..Default::default()
        }),
        fill: Some(FillStyle {
            pattern: PatternType::Solid,
            fg_color: Some(StyleColor::Rgb("#FFCCCC".into())),
            bg_color: None,
            gradient: None,
        }),
        border: None,
        num_fmt: None,
    }),
    priority: Some(1),
    stop_if_true: false,
}];
wb.set_conditional_format("Sheet1", "A1:A100", &cell_is_rules)?;

// 데이터 막대를 적용합니다
let data_bar_rules = vec![ConditionalFormatRule {
    rule_type: ConditionalFormatType::DataBar {
        min_type: CfValueType::Min,
        min_value: None,
        max_type: CfValueType::Max,
        max_value: None,
        color: "#638EC6".into(),
        show_value: true,
    },
    format: None,
    priority: None,
    stop_if_true: false,
}];
wb.set_conditional_format("Sheet1", "C2:C50", &data_bar_rules)?;

let formats = wb.get_conditional_formats("Sheet1")?;
wb.delete_conditional_format("Sheet1", "A1:A100")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 100보다 큰 셀을 강조합니다
wb.setConditionalFormat('Sheet1', 'A1:A100', [
    {
        ruleType: 'cellIs',
        operator: 'greaterThan',
        formula: '100',
        format: {
            font: { color: '#FF0000' },
            fill: { pattern: 'solid', fgColor: '#FFCCCC' },
        },
        priority: 1,
    },
]);

// 색상 스케일(초록에서 빨강)을 적용합니다
wb.setConditionalFormat('Sheet1', 'B2:B50', [
    {
        ruleType: 'colorScale',
        minType: 'min',
        minColor: '#63BE7B',
        maxType: 'max',
        maxColor: '#F8696B',
    },
]);

// 데이터 막대를 적용합니다
wb.setConditionalFormat('Sheet1', 'C2:C50', [
    {
        ruleType: 'dataBar',
        barColor: '#638EC6',
        showValue: true,
    },
]);

const formats = wb.getConditionalFormats('Sheet1');
wb.deleteConditionalFormat('Sheet1', 'A1:A100');
~~~~

17가지 규칙 유형과 상세 옵션은
[조건부 서식 API 레퍼런스](../api-reference/data-features.md#조건부-서식)를
참고하세요.


셀 병합
-------

직사각형 셀 범위를 하나의 시각적 셀로 병합합니다. 병합된 영역에는 좌상단 셀의
값이 표시됩니다.

### Rust

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();

wb.set_cell_value("Sheet1", "A1", CellValue::from("Report Header"))?;
wb.merge_cells("Sheet1", "A1", "C1")?;

let merged = wb.get_merge_cells("Sheet1")?;
wb.unmerge_cell("Sheet1", "A1:C1")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.setCellValue('Sheet1', 'A1', 'Report Header');
wb.mergeCells('Sheet1', 'A1', 'C1');

const merged: string[] = wb.getMergeCells('Sheet1');
wb.unmergeCell('Sheet1', 'A1:C1');
~~~~

자세한 내용은
[셀 병합 API 레퍼런스](../api-reference/data-features.md#셀-병합)를 참고하세요.


하이퍼링크
----------

셀에 외부 URL, 내부 시트 참조, 이메일 주소를 하이퍼링크로 연결할 수 있습니다.

셀 참조는 `b2`나 `$B$2`처럼 어떤 A1 표기로 지정해도 됩니다. SheetKit은 이를
표준 형태(`B2`)로 저장하므로 `b2`에 링크를 설정하면 기존 `B2`의 링크가
교체됩니다. 대상과 텍스트의 길이 제한 및 URI 스킴 허용 목록은
[하이퍼링크 API 레퍼런스](../api-reference/data-features.md#하이퍼링크)를
참고하세요.

### Rust

~~~~ rust
use sheetkit::{HyperlinkType, Workbook};

let mut wb = Workbook::new();

// 외부 URL을 연결합니다
wb.set_cell_hyperlink(
    "Sheet1",
    "A1",
    HyperlinkType::External("https://example.com".into()),
    Some("Example"),
    Some("Visit example.com"),
)?;

// 내부 시트 참조를 연결합니다
wb.set_cell_hyperlink(
    "Sheet1",
    "A2",
    HyperlinkType::Internal("Sheet2!A1".into()),
    None,
    None,
)?;

// 이메일 주소를 연결합니다
wb.set_cell_hyperlink(
    "Sheet1",
    "A3",
    HyperlinkType::Email("mailto:user@example.com".into()),
    None,
    None,
)?;

let info = wb.get_cell_hyperlink("Sheet1", "A1")?;
wb.delete_cell_hyperlink("Sheet1", "A1")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 외부 URL을 연결합니다
wb.setCellHyperlink('Sheet1', 'A1', {
    linkType: 'external',
    target: 'https://example.com',
    display: 'Example',
    tooltip: 'Visit example.com',
});

// 내부 시트 참조를 연결합니다
wb.setCellHyperlink('Sheet1', 'A2', {
    linkType: 'internal',
    target: 'Sheet2!A1',
});

// 이메일 주소를 연결합니다
wb.setCellHyperlink('Sheet1', 'A3', {
    linkType: 'email',
    target: 'mailto:user@example.com',
});

const info = wb.getCellHyperlink('Sheet1', 'A1');
wb.deleteCellHyperlink('Sheet1', 'A1');
~~~~


테이블
------

열 헤더, 기본 제공 스타일, 선택적 요약 행, 자동 필터를 포함한 구조화된 데이터
범위를 정의합니다. 테이블은 별도의 OOXML 파트로 저장되며 저장 후 다시 열 때도
그대로 유지됩니다. 테이블 이름은 워크북 전체에서 고유해야 합니다.

### Rust

~~~~ rust
use sheetkit::table::{TableColumn, TableConfig};
use sheetkit::Workbook;

let mut wb = Workbook::new();

let config = TableConfig {
    name: "EmployeeList".to_string(),
    display_name: "EmployeeList".to_string(),
    range: "A1:C5".to_string(),
    columns: vec![
        TableColumn { name: "Name".to_string(), totals_row_function: None, totals_row_label: None },
        TableColumn { name: "Department".to_string(), totals_row_function: None, totals_row_label: None },
        TableColumn { name: "Salary".to_string(), totals_row_function: None, totals_row_label: None },
    ],
    style_name: Some("TableStyleMedium2".to_string()),
    ..TableConfig::default()
};
wb.add_table("Sheet1", &config)?;

let tables = wb.get_tables("Sheet1")?;
wb.delete_table("Sheet1", "EmployeeList")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.addTable('Sheet1', {
    name: 'EmployeeList',
    displayName: 'EmployeeList',
    range: 'A1:C5',
    columns: [
        { name: 'Name' },
        { name: 'Department' },
        { name: 'Salary' },
    ],
    styleName: 'TableStyleMedium2',
});

const tables = wb.getTables('Sheet1');
wb.deleteTable('Sheet1', 'EmployeeList');
~~~~

`TableConfig`, `TableColumn`, `TableInfo`의 모든 필드는
[테이블 API 레퍼런스](../api-reference/data-features.md#테이블)를 참고하세요.


자동 필터
---------

셀 범위에 자동 필터 드롭다운 컨트롤을 적용하거나 제거합니다. 지정한 범위의 첫
번째 행이 필터 헤더가 됩니다.

### Rust

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();

wb.set_auto_filter("Sheet1", "A1:D100")?;
wb.remove_auto_filter("Sheet1")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.setAutoFilter('Sheet1', 'A1:D100');
wb.removeAutoFilter('Sheet1');
~~~~

자세한 API 설명은
[자동 필터 API 레퍼런스](../api-reference/data-features.md#자동-필터)를
참고하세요.


메모와 스레드 댓글
------------------

SheetKit은 기존 셀 메모와 Excel 2019+ 스레드 댓글을 모두 지원합니다. 두 형식은
별도의 OOXML 파트로 저장되며 같은 시트에서 함께 사용할 수 있습니다.

### 메모

개별 셀에 일반 텍스트 메모를 추가합니다. Excel에서 메모가 팝업 상자로
표시되도록 SheetKit이 필요한 VML 레거시 드로잉 파트를 자동으로 생성하고
정리합니다.

#### Rust

~~~~ rust
use sheetkit::{CommentConfig, Workbook};

let mut wb = Workbook::new();

wb.add_comment(
    "Sheet1",
    &CommentConfig {
        cell: "A1".into(),
        author: "Admin".into(),
        text: "This cell contains the project name.".into(),
    },
)?;

let comments: Vec<CommentConfig> = wb.get_comments("Sheet1")?;
wb.remove_comment("Sheet1", "A1")?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.addComment('Sheet1', {
    cell: 'A1',
    author: 'Admin',
    text: 'This cell contains the project name.',
});

const comments = wb.getComments('Sheet1');
wb.removeComment('Sheet1', 'A1');
~~~~

VML 처리 세부 사항과 신뢰할 수 없는 워크북에서의 제한은
[메모 API 레퍼런스](../api-reference/data-features.md#메모)를 참고하세요.

### 스레드 댓글

스레드 댓글(Excel 2019+)은 대화형 스레드, 답글, 공유 작성자(`Person`) 목록을
통한 작성자 추적, 해결 상태를 지원합니다. 작성자 정보는 댓글을 삭제한 뒤에도
파일에 남습니다.
[알려진 제한 사항](./known-limitations.md#댓글을-삭제해도-작성자-정보는-파일에-남습니다)을
참고하세요. 각 `ThreadedCommentData` 항목에는 `id`, `cellRef`(Rust에서는
`cell_ref`), `text`, `author`, `personId`(`person_id`),
`dateTime`(`date_time`), `parentId`(`parent_id`), `done` 필드가 포함됩니다.
스레드 댓글은 저장 후 다시 열 때도 그대로 유지됩니다.

#### Rust

~~~~ rust
use sheetkit::{PersonInput, ThreadedCommentInput, Workbook};

let mut wb = Workbook::new();

// 댓글을 추가하면 작성자가 작성자 목록에 자동으로 등록됩니다
let comment_id = wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Alice".into(),
        text: "Verify this total.".into(),
        parent_id: None,
    },
)?;

// 기존 댓글에 답글을 답니다
wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Bob".into(),
        text: "Confirmed against the ledger.".into(),
        parent_id: Some(comment_id.clone()),
    },
)?;

// 스레드를 해결됨 상태로 표시합니다
wb.resolve_threaded_comment("Sheet1", &comment_id, true)?;

let comments = wb.get_threaded_comments("Sheet1")?;
let cell_comments = wb.get_threaded_comments_by_cell("Sheet1", "A1")?;
wb.delete_threaded_comment("Sheet1", &comment_id)?;

// 작성자를 직접 등록하고 조회합니다
let person_id = wb.add_person(&PersonInput {
    display_name: "Alice".into(),
    user_id: Some("alice@example.com".into()),
    provider_id: Some("ADAL".into()),
});
let persons = wb.get_persons();
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 댓글을 추가하면 작성자가 작성자 목록에 자동으로 등록됩니다
const commentId = wb.addThreadedComment('Sheet1', 'A1', {
    author: 'Alice',
    text: 'Verify this total.',
});

// 기존 댓글에 답글을 답니다
wb.addThreadedComment('Sheet1', 'A1', {
    author: 'Bob',
    text: 'Confirmed against the ledger.',
    parentId: commentId,
});

// 스레드를 해결됨 상태로 표시합니다
wb.resolveThreadedComment('Sheet1', commentId, true);

const comments = wb.getThreadedComments('Sheet1');
const cellComments = wb.getThreadedCommentsByCell('Sheet1', 'A1');
wb.deleteThreadedComment('Sheet1', commentId);

// 작성자를 직접 등록하고 조회합니다
const personId = wb.addPerson({
    displayName: 'Alice',
    userId: 'alice@example.com',
    providerId: 'ADAL',
});
const persons = wb.getPersons();
~~~~

전체 타입 정의는
[스레드 댓글 API 레퍼런스](../api-reference/advanced.md#스레드-댓글)를
참고하세요.


데이터 변환 유틸리티 (Node.js 전용)
-----------------------------------

TypeScript/Node.js 바인딩에서는 워크시트 데이터를 JSON, CSV, HTML 형식으로
내보내거나 JSON 데이터를 시트에 쓸 수 있습니다.

### JSON 변환

`toJSON`으로 시트를 행 객체 배열로 읽거나, `fromJSON`으로 객체 배열을 시트에
씁니다. 빈 헤더 셀의 키는 해당 열 문자가 되고, 반복된 헤더에는 `_2`, `_3` 같은
접미사가 붙습니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// 첫 번째 행을 키로 사용하여 시트 행을 객체 배열로 읽습니다
const wb = await Workbook.open('data.xlsx');
const records = wb.toJSON('Sheet1');

// 객체 배열을 시트에 씁니다
const wb2 = new Workbook();
wb2.fromJSON('Sheet1', [
    { Name: 'Alice', Age: 30, City: 'Seoul' },
    { Name: 'Bob', Age: 25, City: 'Busan' },
]);
await wb2.save('output.xlsx');
~~~~

### CSV 내보내기

기본 쉼표 구분자나 `"\t"` 같은 사용자 지정 구분자로 시트를 CSV 문자열로
내보냅니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('data.xlsx');
const csv = wb.toCSV('Sheet1');
const tsv = wb.toCSV('Sheet1', { delimiter: '\t' });
~~~~

### HTML 내보내기

HTML 이스케이프가 적용된 셀 내용과 선택적 CSS 클래스를 포함한 HTML `<table>`
문자열로 시트를 내보냅니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('data.xlsx');
const html = wb.toHTML('Sheet1');
const styledHtml = wb.toHTML('Sheet1', { className: 'data-table' });
~~~~

모든 변환 옵션, 출력 크기 제한, CSV 수식 정책, `fromJSON` 보안 제어는
[데이터 변환 유틸리티 API 레퍼런스](../api-reference/data-features.md#데이터-변환-유틸리티)를
참고하세요.
