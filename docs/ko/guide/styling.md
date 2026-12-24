스타일
======

스타일로 셀의 서식과 화면 표시 방식을 지정합니다. 스타일 정의를 등록하면 숫자
스타일 ID가 반환되며, 이 ID를 셀, 행, 열에 적용합니다. 동일한 스타일 정의는
자동으로 중복 제거됩니다.

`Style` 구조체(TypeScript에서는 `JsStyle` 객체)에는 글꼴, 채우기, 테두리, 정렬,
숫자 서식, 보호 설정 중 원하는 조합을 담을 수 있습니다. 전체 필드 표와 기본
제공 숫자 서식 ID는 [Style API 레퍼런스](../api-reference/style.md)를
참고하세요.


스타일 등록 및 중복 제거
------------------------

`add_style`(TypeScript에서는 `addStyle`)로 스타일 정의를 등록한 뒤, 반환된 ID를
`set_cell_style`(`setCellStyle`), `set_row_style`, `set_col_style`에 전달합니다.

### Rust

`Style` 구조체로 스타일을 등록하고 `A1` 셀에 적용합니다.

~~~~ rust
use sheetkit::{
    AlignmentStyle, BorderLineStyle, BorderSideStyle, BorderStyle, FillStyle, FontStyle,
    HorizontalAlign, PatternType, Style, StyleColor, VerticalAlign, Workbook,
};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // 스타일 등록
    let style_id = wb.add_style(&Style {
        font: Some(FontStyle {
            name: Some("Arial".into()),
            size: Some(14.0),
            bold: true,
            color: Some(StyleColor::Rgb("#FFFFFF".into())),
            ..Default::default()
        }),
        fill: Some(FillStyle {
            pattern: PatternType::Solid,
            fg_color: Some(StyleColor::Rgb("#4472C4".into())),
            bg_color: None,
            gradient: None,
        }),
        border: Some(BorderStyle {
            bottom: Some(BorderSideStyle {
                style: BorderLineStyle::Thin,
                color: Some(StyleColor::Rgb("#000000".into())),
            }),
            ..Default::default()
        }),
        alignment: Some(AlignmentStyle {
            horizontal: Some(HorizontalAlign::Center),
            vertical: Some(VerticalAlign::Center),
            wrap_text: true,
            ..Default::default()
        }),
        ..Default::default()
    })?;

    // 셀에 스타일 적용
    wb.set_cell_style("Sheet1", "A1", style_id)?;

    // 셀의 스타일 ID 조회 (기본 스타일이면 None)
    let current_style: Option<u32> = wb.get_cell_style("Sheet1", "A1")?;
    println!("Style ID: {:?}", current_style);

    Ok(())
}
~~~~

### TypeScript

`addStyle`에 일반 `JsStyle` 객체를 전달하고 반환된 숫자 ID를 `setCellStyle`에
넘깁니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 스타일 등록
const styleId = wb.addStyle({
  font: {
    name: 'Arial',
    size: 14,
    bold: true,
    color: '#FFFFFF',
  },
  fill: {
    pattern: 'solid',
    fgColor: '#4472C4',
  },
  border: {
    bottom: { style: 'thin', color: '#000000' },
  },
  alignment: {
    horizontal: 'center',
    vertical: 'center',
    wrapText: true,
  },
});

// 셀에 스타일 적용
wb.setCellStyle('Sheet1', 'A1', styleId);

// 셀의 스타일 ID 조회 (기본 스타일이면 null)
const currentStyle: number | null = wb.getCellStyle('Sheet1', 'A1');
console.log('Style ID:', currentStyle);
~~~~


글꼴
----

`FontStyle`(TypeScript에서는 `JsFontStyle`)로 글꼴 이름(`name`), 포인트
크기(`size`), 불리언 속성(`bold`, `italic`, `underline`, `strikethrough`),
색상(`color`)을 설정합니다.

색상은 두 언어 모두에서 세 가지 형식을 지원합니다.

 -  **RGB 16진수**: Rust에서는 `StyleColor::Rgb("#FF0000".into())`,
    TypeScript에서는 `"#FF0000"`을 사용합니다. `#`이 있거나 없는 16진수 6자리
    또는 8자리(`RRGGBB`, `AARRGGBB`)를 받으며, getter는 대문자
    8자리(`"FFFF0000"`)를 반환합니다. 그 밖의 텍스트는 오류가 됩니다.
 -  **테마 인덱스**: Rust에서는 `StyleColor::Theme(1)`, TypeScript에서는
    `"theme:1"`을 사용합니다.
 -  **인덱스 색상**: Rust에서는 `StyleColor::Indexed(8)`, TypeScript에서는
    `"indexed:8"`을 사용합니다.


채우기
------

셀에는 단색 또는 패턴 채우기(`FillStyle`)와 다중 정지점 그래디언트
채우기(`GradientFillStyle`)를 지정할 수 있습니다.

### 패턴 채우기

`FillStyle`(TypeScript에서는 `JsFillStyle`)은 패턴 유형(`pattern`),
전경색(`fg_color` / `fgColor`), 배경색(`bg_color` / `bgColor`)을 설정합니다.

 -  **Rust `PatternType` 배리언트**: `None`, `Solid`, `Gray125`, `DarkGray`,
    `MediumGray`, `LightGray`를 사용합니다.
 -  **TypeScript camelCase 문자열**: `"none"`, `"solid"`, `"gray125"`,
    `"darkGray"`, `"mediumGray"`, `"lightGray"`를 사용합니다.

### 그래디언트 채우기

Rust에서는 `FillStyle::gradient` 필드에 `GradientFillStyle`을 지정해 선형 또는
경로 그래디언트 채우기를 설정할 수 있습니다. `pattern`을
`PatternType::None`으로 두고, `0.0`~`1.0` 위치 값을 갖는 `stops`를 전달합니다.

~~~~ rust
use sheetkit::{
    FillStyle, GradientFillStyle, GradientStop, GradientType, PatternType, Style, StyleColor,
    Workbook,
};

fn main() -> sheetkit::Result<()> {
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
                        color: StyleColor::Rgb("FFFFFFFF".into()),
                    },
                    GradientStop {
                        position: 1.0,
                        color: StyleColor::Rgb("FF4472C4".into()),
                    },
                ],
            }),
        }),
        ..Default::default()
    })?;

    wb.set_cell_style("Sheet1", "A1", style_id)?;
    Ok(())
}
~~~~

경로 그래디언트 좌표(`left`, `right`, `top`, `bottom`)는
[Style API 레퍼런스](../api-reference/style.md)와
[그래디언트 채우기 레퍼런스](../api-reference/style.md#그라데이션-채우기-rust-전용)를
참고하세요.


테두리
------

`BorderStyle`(TypeScript에서는 `JsBorderStyle`)은 `left`, `right`, `top`,
`bottom`, `diagonal` 다섯 방향을 설정합니다. 각 방향에는 선 스타일(`style`)과
선택적 색상(`color`)을 담은 `BorderSideStyle`을 지정합니다.

 -  **Rust `BorderLineStyle` 배리언트**: `Thin`, `Medium`, `Thick`, `Dashed`,
    `Dotted`, `Double`, `Hair`, `MediumDashed`, `DashDot`, `MediumDashDot`,
    `DashDotDot`, `MediumDashDotDot`, `SlantDashDot`을 사용합니다.
 -  **TypeScript camelCase 문자열**: `"thin"`, `"medium"`, `"thick"`,
    `"dashed"`, `"dotted"`, `"double"`, `"hair"`, `"mediumDashed"`,
    `"dashDot"`, `"mediumDashDot"`, `"dashDotDot"`, `"mediumDashDotDot"`,
    `"slantDashDot"`을 사용합니다.


정렬
----

`AlignmentStyle`(TypeScript에서는 `JsAlignmentStyle`)로 텍스트
맞춤(`horizontal`, `vertical`), 줄 바꿈(`wrap_text` / `wrapText`),
회전(`text_rotation` / `textRotation`, 0~180도 또는 세로로 쌓은 텍스트는 255),
들여쓰기(`indent`, 최대 250), 셀 맞춤 축소(`shrink_to_fit` / `shrinkToFit`)를
제어합니다.

 -  **가로 정렬 값**: `General`, `Left`, `Center`, `Right`, `Fill`, `Justify`,
    `CenterContinuous`, `Distributed`를 지원하며, TypeScript에서는
    `"centerContinuous"` 같은 camelCase 문자열을 사용합니다.
 -  **세로 정렬 값**: `Top`, `Center`, `Bottom`, `Justify`, `Distributed`를
    지원하며, TypeScript에서는 `"center"` 같은 camelCase 문자열을 사용합니다.


숫자 서식
---------

숫자 서식은 셀에 저장된 원본 값은 바꾸지 않고 숫자와 날짜가 화면에 표시되는
형식만 제어합니다.

### Rust

표준 Excel 서식 ID를 쓸 때는 `NumFmtStyle::Builtin`, 사용자 지정 서식 문자열을
쓸 때는 `NumFmtStyle::Custom`을 사용합니다. Excel이 열 수 없는 사용자 지정
코드는 오류입니다.
[Excel에서 열 수 없는 서식 코드](../api-reference/cell.md#excel에서-열-수-없는-서식-코드)를
참고하세요.

~~~~ rust
use sheetkit::style::NumFmtStyle;
use sheetkit::{Style, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // 기본 제공 서식 (9 = 0%)
    let pct_style = wb.add_style(&Style {
        num_fmt: Some(NumFmtStyle::Builtin(9)),
        ..Default::default()
    })?;

    // 사용자 지정 서식 문자열
    let currency_style = wb.add_style(&Style {
        num_fmt: Some(NumFmtStyle::Custom("#,##0.00".into())),
        ..Default::default()
    })?;

    wb.set_cell_style("Sheet1", "A1", pct_style)?;
    wb.set_cell_style("Sheet1", "B1", currency_style)?;
    Ok(())
}
~~~~

### TypeScript

스타일 객체에 기본 제공 서식 ID(`numFmtId`) 또는 사용자 지정 서식
문자열(`customNumFmt`)을 지정합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 기본 제공 서식 (9 = 0%)
const pctStyle = wb.addStyle({ numFmtId: 9 });

// 사용자 지정 서식 문자열
const currencyStyle = wb.addStyle({ customNumFmt: '#,##0.00' });

wb.setCellStyle('Sheet1', 'A1', pctStyle);
wb.setCellStyle('Sheet1', 'B1', currencyStyle);
~~~~

주요 기본 제공 숫자 서식 ID 표는
[Style API 레퍼런스](../api-reference/style.md)에서 확인할 수 있습니다.


보호
----

`ProtectionStyle`(TypeScript에서는 `JsProtectionStyle`)로 셀 잠금(`locked`,
기본값 `true`)과 수식 숨김(`hidden`)을 설정합니다. 이 플래그는 시트 보호를 켰을
때만 동작하며, 시트 보호 설정 방법은
[보안 및 상호 운용성 가이드](./security-and-interop.md)에서 확인할 수 있습니다.


테마 색상
---------

워크북의 테마 색상 슬롯(`0`~`11`)을 선택적 틴트 값(`-1.0`~`1.0`, 양수는 밝게,
음수는 어둡게)과 함께 조회합니다.

테마 색상 인덱스는 12개 표준 슬롯에 대응합니다. `0`(`lt1`), `1`(`dk1`),
`2`(`lt2`), `3`(`dk2`), `4`~`9`(`accent1`~`accent6`), `10`(`hlink`),
`11`(`folHlink`) 순입니다.

### Rust

`get_theme_color`는 8자리 ARGB 16진수 문자열을 `Option<String>`으로 반환하며,
인덱스가 범위를 벗어나면 `None`을 반환합니다.

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::new();

// accent1 색상 가져오기 (틴트 없음)
let color = wb.get_theme_color(4, None); // Some("FF4472C4")

// 검정(인덱스 0)을 50% 밝게
let lightened = wb.get_theme_color(0, Some(0.5)); // Some("FF7F7F7F")

// 범위 밖이면 None 반환
let invalid = wb.get_theme_color(99, None); // None
~~~~

### TypeScript

`getThemeColor`는 ARGB 16진수 문자열을 반환하며, 인덱스가 범위를 벗어나면
`null`을 반환합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// accent1 색상 가져오기 (틴트 없음)
const color = wb.getThemeColor(4, null); // "FF4472C4"

// 검정을 50% 밝게
const lightened = wb.getThemeColor(0, 0.5); // "FF7F7F7F"

// 흰색을 50% 어둡게
const darkened = wb.getThemeColor(1, -0.5); // "FF7F7F7F"

// 범위 밖이면 null 반환
const invalid = wb.getThemeColor(99, null); // null
~~~~

기본 슬롯 색상 표는 고급 API 레퍼런스의
[테마 색상](../api-reference/advanced.md#테마-색상)을 참고하세요.


서식 있는 텍스트
----------------

서식 있는 텍스트를 사용하면 한 셀 안에 각기 다른 서식을 가진 여러 텍스트
구간(run)을 넣을 수 있습니다.

### Rust

`set_cell_rich_text`에 `Vec<RichTextRun>`을 전달하고 `get_cell_rich_text`로
다시 읽습니다. 서식 있는 텍스트 셀은 `get_cell_value`에서
`CellValue::RichString`으로 반환되며, `rich_text_to_plain` 함수로 일반 문자열을
추출할 수 있습니다.

~~~~ rust
use sheetkit::{RichTextRun, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    wb.set_cell_rich_text(
        "Sheet1",
        "A1",
        vec![
            RichTextRun {
                text: "Bold red".to_string(),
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
        ],
    )?;

    if let Some(runs) = wb.get_cell_rich_text("Sheet1", "A1")? {
        for run in &runs {
            println!("Text: {:?}, Bold: {}", run.text, run.bold);
        }
    }

    Ok(())
}
~~~~

### TypeScript

`setCellRichText`에 `JsRichTextRun` 배열을 전달하고 `getCellRichText`로
읽어옵니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.setCellRichText('Sheet1', 'A1', [
  { text: 'Bold red', font: 'Arial', size: 14, bold: true, color: '#FF0000' },
  { text: ' normal text' },
]);

const runs = wb.getCellRichText('Sheet1', 'A1');
if (runs) {
  for (const run of runs) {
    console.log(`Text: ${run.text}, Bold: ${run.bold ?? false}`);
  }
}
~~~~

`RichTextRun` 필드 정의와 `rich_text_to_plain` 설명은 고급 API 레퍼런스의
[서식 있는 텍스트](../api-reference/advanced.md#서식-있는-텍스트)를 참고하세요.
