스타일
======

셀, 행, 열에 글꼴, 채우기, 그라데이션, 테두리, 정렬, 숫자 서식, 셀 보호를
적용하는 API를 설명합니다.


스타일 등록 및 적용
-------------------

스타일은 `add_style` / `addStyle`로 한 번 등록해 숫자 스타일 ID를 발급받은 뒤,
셀·행·열 스타일 메서드에 해당 ID를 전달해 적용합니다.

### `add_style(style)` / `addStyle(style)`

스타일 정의를 등록하고 숫자 스타일 ID(Rust에서는 `u32`, TypeScript에서는
`number`)를 반환합니다. 동일한 스타일을 다시 등록하면 중복을 제거해 기존 ID를
반환합니다. 연 파일의 글꼴이나 테두리는 위 첨자나 테마 글꼴처럼 `Style`로
표현할 수 없는 속성이 없을 때만 재사용합니다.

색상이 아닌 텍스트, SheetKit이 알지 못하고 워크북에도 정의되지 않은 내장 숫자
서식 ID, 범위를 벗어난 텍스트 회전이나 들여쓰기를 지정하면 아무것도 변경하지
않고 `InvalidArgument`를 반환합니다.

SheetKit은 중복 여부를 확인하기 위해 해당 스타일이 사용하는 스타일시트 테이블을
검사합니다. 신뢰할 수 없는(untrusted) 워크북에서 글꼴, 채우기, 테두리
테이블이나(사용자 지정 숫자 서식이 포함된 경우) 숫자 서식, 셀 스타일 서식, 차등
서식 테이블 중 하나라도 항목이 `130,860`개를 넘으면 워크북을 변경하지 않고
`CellStylesExceeded`(`cell styles exceeded`) 오류로 실패합니다.

**Rust:**

~~~~ rust
use sheetkit::{style::*, Workbook};

let mut wb = Workbook::open("report.xlsx")?;
let style = Style {
    font: Some(FontStyle {
        name: Some("Arial".to_string()),
        size: Some(12.0),
        bold: true,
        color: Some(StyleColor::Rgb("#FF0000".to_string())),
        ..Default::default()
    }),
    fill: Some(FillStyle {
        pattern: PatternType::Solid,
        fg_color: Some(StyleColor::Rgb("#FFFF00".to_string())),
        bg_color: None,
        gradient: None,
    }),
    num_fmt: Some(NumFmtStyle::Custom("#,##0.00".to_string())),
    ..Default::default()
};
let style_id: u32 = wb.add_style(&style)?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx");
const styleId = wb.addStyle({
    font: {
        name: "Arial",
        size: 12,
        bold: true,
        color: "#FF0000",
    },
    fill: {
        pattern: "solid",
        fgColor: "#FFFF00",
    },
    customNumFmt: "#,##0.00",
});
~~~~

### `set_cell_style` / `get_cell_style` (`setCellStyle` / `getCellStyle`)

단일 셀에 스타일 ID를 적용하거나 현재 적용된 스타일 ID를 조회합니다. 셀이 기본
스타일을 사용하면 Rust에서는 `None`, TypeScript에서는 `null`을 반환합니다.

**Rust:**

~~~~ rust
wb.set_cell_style("Sheet1", "A1", style_id)?;
let current: Option<u32> = wb.get_cell_style("Sheet1", "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setCellStyle("Sheet1", "A1", styleId);
const current: number | null = wb.getCellStyle("Sheet1", "A1");
~~~~


스타일 구성 요소
----------------

### `FontStyle`

`FontStyle`(TypeScript에서는 `JsFontStyle`)로 글꼴 이름, 크기, 색상, 텍스트
꾸밈을 설정합니다.

| 필드 (Rust / TS) | Rust 타입            | TS 타입    | 설명                                          |
| ---------------- | -------------------- | ---------- | --------------------------------------------- |
| `name`           | `Option<String>`     | `string?`  | 글꼴 이름(예: `"Calibri"`, `"Arial"`)         |
| `size`           | `Option<f64>`        | `number?`  | 포인트 단위 글꼴 크기(유한하고 `0`보다 큰 값) |
| `bold`           | `bool`               | `boolean?` | 굵게                                          |
| `italic`         | `bool`               | `boolean?` | 기울임꼴                                      |
| `underline`      | `bool`               | `boolean?` | 밑줄                                          |
| `strikethrough`  | `bool`               | `boolean?` | 취소선                                        |
| `color`          | `Option<StyleColor>` | `string?`  | 글꼴 색상                                     |

색상은 Rust에서는 `StyleColor`로, TypeScript에서는 형식화된 색상 문자열로
지정합니다.

 -  **Rust (`StyleColor`)**: `StyleColor::Rgb("FF0000FF".into())`(또는
    `"#FF0000"`), `StyleColor::Theme(1)`, `StyleColor::Indexed(8)`
 -  **TypeScript**: `"#FF0000"` 또는 `"FF0000"`(RGB 16진수), `"FFFF0000"` 또는
    `"#FFFF0000"`(ARGB 16진수), `"theme:1"`(테마 인덱스), `"indexed:8"`(인덱스
    색상)

16진수 색상은 대문자 8자리로 저장되고, 알파 값을 지정하지 않으면 `FF`를
사용하며, getter도 이 형태로 반환합니다. `"red"`나 `"#FFF"` 같은 그 밖의
텍스트는 `invalid colour '...': expected RRGGBB or AARRGGBB hex` 오류를
반환합니다. 잘못된 색상이 있는 파일도 열 수 있고 그 색상도 유지되지만, 이런
스타일을 `add_style`에 다시 전달하면 오류가 발생합니다.

### `FillStyle`

`FillStyle`(TypeScript에서는 `JsFillStyle`)로 패턴 채우기나 그라데이션 채우기를
설정합니다.

| 필드 (Rust / TS)       | Rust 타입                   | TS 타입   | 설명                                                        |
| ---------------------- | --------------------------- | --------- | ----------------------------------------------------------- |
| `pattern`              | `PatternType`               | `string?` | 채우기 패턴 종류(TypeScript 기본값: `"none"`)               |
| `fg_color` / `fgColor` | `Option<StyleColor>`        | `string?` | 전경색                                                      |
| `bg_color` / `bgColor` | `Option<StyleColor>`        | `string?` | 배경색                                                      |
| `gradient`             | `Option<GradientFillStyle>` | —         | 그라데이션 채우기(Rust 전용, 설정 시 패턴 채우기 대신 적용) |

다음 표는 지원하는 모든 `PatternType` 값을 보여 줍니다.

| Rust 배리언트             | TS 값          | 설명        |
| ------------------------- | -------------- | ----------- |
| `PatternType::None`       | `"none"`       | 채우기 없음 |
| `PatternType::Solid`      | `"solid"`      | 단색 채우기 |
| `PatternType::Gray125`    | `"gray125"`    | 12.5% 회색  |
| `PatternType::DarkGray`   | `"darkGray"`   | 진한 회색   |
| `PatternType::MediumGray` | `"mediumGray"` | 중간 회색   |
| `PatternType::LightGray`  | `"lightGray"`  | 연한 회색   |

### 그라데이션 채우기 (Rust 전용)

Rust의 `FillStyle`은 `gradient` 필드로 선형 및 경로 그라데이션 채우기를
지원합니다. TypeScript의 `JsFillStyle` 바인딩에서는 아직 그라데이션 채우기를
노출하지 않습니다.

#### `GradientFillStyle`

`GradientFillStyle`로 그라데이션 형태와 색상 정지점을 정의합니다.

| 필드 (Rust / TS) | Rust 타입           | TS 타입 | 설명                                     |
| ---------------- | ------------------- | ------- | ---------------------------------------- |
| `gradient_type`  | `GradientType`      | —       | 그라데이션 종류(`Linear` 또는 `Path`)    |
| `degree`         | `Option<f64>`       | —       | 선형 그라데이션 회전 각도(도)            |
| `left`           | `Option<f64>`       | —       | 경로 그라데이션 왼쪽 좌표(`0.0`–`1.0`)   |
| `right`          | `Option<f64>`       | —       | 경로 그라데이션 오른쪽 좌표(`0.0`–`1.0`) |
| `top`            | `Option<f64>`       | —       | 경로 그라데이션 위쪽 좌표(`0.0`–`1.0`)   |
| `bottom`         | `Option<f64>`       | —       | 경로 그라데이션 아래쪽 좌표(`0.0`–`1.0`) |
| `stops`          | `Vec<GradientStop>` | —       | 그라데이션 색상 전환 지점 목록           |

#### `GradientStop`과 `GradientType`

`stops`의 각 항목은 정규화된 위치와 색상을 지정하며, `GradientType`은
그라데이션 방식(`GradientType::Linear` 또는 `GradientType::Path`)을 선택합니다.

| 필드 (Rust / TS) | Rust 타입    | TS 타입 | 설명                     |
| ---------------- | ------------ | ------- | ------------------------ |
| `position`       | `f64`        | —       | 정지점 위치(`0.0`–`1.0`) |
| `color`          | `StyleColor` | —       | 해당 지점의 색상         |

다음 Rust 예제는 수직(`90.0`도) 선형 그라데이션 채우기를 등록합니다.

~~~~ rust
use sheetkit::style::*;
use sheetkit::Workbook;

let mut wb = Workbook::new();
let style_id = wb.add_style(&Style {
    fill: Some(FillStyle {
        pattern: PatternType::None,
        fg_color: None,
        bg_color: None,
        gradient: Some(GradientFillStyle {
            gradient_type: GradientType::Linear,
            degree: Some(90.0),
            left: None,
            right: None,
            top: None,
            bottom: None,
            stops: vec![
                GradientStop {
                    position: 0.0,
                    color: StyleColor::Rgb("FFFFFFFF".to_string()),
                },
                GradientStop {
                    position: 1.0,
                    color: StyleColor::Rgb("FF4472C4".to_string()),
                },
            ],
        }),
    }),
    ..Style::default()
})?;
~~~~

### `BorderStyle`

`BorderStyle`(TypeScript에서는 `JsBorderStyle`)로 셀의 각 변에 테두리를
설정합니다.

| 필드 (Rust / TS) | Rust 타입                 | TS 타입              | 설명                            |
| ---------------- | ------------------------- | -------------------- | ------------------------------- |
| `left`           | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | 왼쪽 테두리                     |
| `right`          | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | 오른쪽 테두리                   |
| `top`            | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | 위쪽 테두리                     |
| `bottom`         | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | 아래쪽 테두리                   |
| `diagonal`       | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | 양방향으로 그리는 대각선 테두리 |

#### `BorderSideStyle`

각 테두리 변은 선 스타일과 선택적 색상을 담는
`BorderSideStyle`(TypeScript에서는 `JsBorderSideStyle`)을 받습니다.

| 필드 (Rust / TS) | Rust 타입            | TS 타입   | 설명             |
| ---------------- | -------------------- | --------- | ---------------- |
| `style`          | `BorderLineStyle`    | `string?` | 테두리 선 스타일 |
| `color`          | `Option<StyleColor>` | `string?` | 테두리 색상      |

다음 표는 지원하는 모든 `BorderLineStyle` 값을 보여 줍니다.

| Rust 배리언트                       | TS 값                | 설명              |
| ----------------------------------- | -------------------- | ----------------- |
| `BorderLineStyle::Thin`             | `"thin"`             | 가는 선           |
| `BorderLineStyle::Medium`           | `"medium"`           | 중간 선           |
| `BorderLineStyle::Thick`            | `"thick"`            | 굵은 선           |
| `BorderLineStyle::Dashed`           | `"dashed"`           | 파선              |
| `BorderLineStyle::Dotted`           | `"dotted"`           | 점선              |
| `BorderLineStyle::Double`           | `"double"`           | 이중선            |
| `BorderLineStyle::Hair`             | `"hair"`             | 극세선            |
| `BorderLineStyle::MediumDashed`     | `"mediumDashed"`     | 중간 파선         |
| `BorderLineStyle::DashDot`          | `"dashDot"`          | 일점쇄선          |
| `BorderLineStyle::MediumDashDot`    | `"mediumDashDot"`    | 중간 일점쇄선     |
| `BorderLineStyle::DashDotDot`       | `"dashDotDot"`       | 이점쇄선          |
| `BorderLineStyle::MediumDashDotDot` | `"mediumDashDotDot"` | 중간 이점쇄선     |
| `BorderLineStyle::SlantDashDot`     | `"slantDashDot"`     | 기울어진 일점쇄선 |

**Rust:**

~~~~ rust
use sheetkit::style::*;

let style = Style {
    border: Some(BorderStyle {
        top: Some(BorderSideStyle {
            style: BorderLineStyle::Thin,
            color: Some(StyleColor::Rgb("#000000".to_string())),
        }),
        bottom: Some(BorderSideStyle {
            style: BorderLineStyle::Double,
            color: Some(StyleColor::Rgb("#0000FF".to_string())),
        }),
        ..Default::default()
    }),
    ..Default::default()
};
~~~~

**TypeScript:**

~~~~ typescript
const styleId = wb.addStyle({
    border: {
        top: { style: "thin", color: "#000000" },
        bottom: { style: "double", color: "#0000FF" },
    },
});
~~~~

### `AlignmentStyle`

`AlignmentStyle`(TypeScript에서는 `JsAlignmentStyle`)로 가로/세로 정렬, 줄바꿈,
회전, 들여쓰기를 제어합니다.

| 필드 (Rust / TS)                 | Rust 타입                 | TS 타입    | 설명                                                   |
| -------------------------------- | ------------------------- | ---------- | ------------------------------------------------------ |
| `horizontal`                     | `Option<HorizontalAlign>` | `string?`  | 가로 정렬                                              |
| `vertical`                       | `Option<VerticalAlign>`   | `string?`  | 세로 정렬                                              |
| `wrap_text` / `wrapText`         | `bool`                    | `boolean?` | 셀 안에서 텍스트 줄바꿈                                |
| `text_rotation` / `textRotation` | `Option<u32>`             | `number?`  | `0`~`180` 범위의 회전 각도, 세로로 쌓은 텍스트는 `255` |
| `indent`                         | `Option<u32>`             | `number?`  | 들여쓰기 수준(최대 `250`)                              |
| `shrink_to_fit` / `shrinkToFit`  | `bool`                    | `boolean?` | 열 너비에 맞춰 글자 크기 축소                          |

`HorizontalAlign` 열거형(TypeScript에서는 `horizontal`)은 다음 값을 받습니다.

 -  `HorizontalAlign::General` / `"general"`
 -  `HorizontalAlign::Left` / `"left"`
 -  `HorizontalAlign::Center` / `"center"`
 -  `HorizontalAlign::Right` / `"right"`
 -  `HorizontalAlign::Fill` / `"fill"`
 -  `HorizontalAlign::Justify` / `"justify"`
 -  `HorizontalAlign::CenterContinuous` / `"centerContinuous"`
 -  `HorizontalAlign::Distributed` / `"distributed"`

`VerticalAlign` 열거형(TypeScript에서는 `vertical`)은 다음 값을 받습니다.

 -  `VerticalAlign::Top` / `"top"`
 -  `VerticalAlign::Center` / `"center"`
 -  `VerticalAlign::Bottom` / `"bottom"`
 -  `VerticalAlign::Justify` / `"justify"`
 -  `VerticalAlign::Distributed` / `"distributed"`

### `NumFmtStyle`

숫자 서식은 셀에서 숫자와 날짜 값을 화면에 표시하는 방식을 결정합니다.

| 필드 (Rust / TS)           | Rust 타입             | TS 타입   | 설명                                                                                                      |
| -------------------------- | --------------------- | --------- | --------------------------------------------------------------------------------------------------------- |
| `num_fmt` / `numFmtId`     | `Option<NumFmtStyle>` | `number?` | Rust `NumFmtStyle` 열거형 또는 TypeScript 내장 서식 ID                                                    |
| `num_fmt` / `customNumFmt` | `Option<NumFmtStyle>` | `string?` | 사용자 지정 서식 코드 문자열. Excel이 열 수 없는 코드는 거부하며, TypeScript에서 `numFmtId`보다 우선 적용 |

**Rust:**

~~~~ rust
use sheetkit::style::NumFmtStyle;

// 내장 서식 ID 사용
let pct = NumFmtStyle::Builtin(9); // 0%

// 사용자 지정 서식 문자열 사용
let decimal = NumFmtStyle::Custom("#,##0.00".to_string());
~~~~

**TypeScript:**

~~~~ typescript
// 내장 서식
wb.addStyle({ numFmtId: 9 }); // 0%

// 사용자 지정 서식 (numFmtId와 함께 지정하면 이 값이 우선 적용됨)
wb.addStyle({ customNumFmt: "#,##0.00" });
~~~~

다음 표는 자주 사용하는 내장 숫자 서식 ID를 정리한 것입니다.

| ID   | 서식 코드       | 설명                                |
| ---- | --------------- | ----------------------------------- |
| `0`  | `General`       | 일반                                |
| `1`  | `0`             | 정수                                |
| `2`  | `0.00`          | 소수 둘째 자리                      |
| `3`  | `#,##0`         | 천 단위 구분 기호                   |
| `4`  | `#,##0.00`      | 천 단위 구분 기호 및 소수 둘째 자리 |
| `9`  | `0%`            | 백분율                              |
| `10` | `0.00%`         | 소수 둘째 자리 백분율               |
| `11` | `0.00E+00`      | 지수 표기                           |
| `14` | `m/d/yyyy`      | 날짜                                |
| `15` | `d-mmm-yy`      | 날짜                                |
| `20` | `h:mm`          | 시각                                |
| `21` | `h:mm:ss`       | 시각(초 포함)                       |
| `22` | `m/d/yyyy h:mm` | 날짜와 시각                         |
| `49` | `@`             | 텍스트                              |

### `ProtectionStyle`

`ProtectionStyle`(TypeScript에서는 `JsProtectionStyle`)로 셀 편집 잠금과 수식
숨김 여부를 설정합니다.

| 필드 (Rust / TS) | Rust 타입 | TS 타입    | 설명                                              |
| ---------------- | --------- | ---------- | ------------------------------------------------- |
| `locked`         | `bool`    | `boolean?` | 셀 잠금(TypeScript 기본값: `true`)                |
| `hidden`         | `bool`    | `boolean?` | 보호된 시트 보기에서 수식 숨기기(기본값: `false`) |

> 셀 보호는 워크시트에 시트 보호가 활성화되어 있을 때만 적용됩니다.
