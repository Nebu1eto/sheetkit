레이아웃과 보기 설정
====================

틀 고정, 페이지 레이아웃, 시트 보기 옵션, 시트 탭 표시 여부를 설정합니다.


틀 고정
-------

틀 고정은 스크롤할 때도 앞쪽 행과 열이 화면에 고정되어 보이도록 합니다.
(`unset_panes`와 `unsetPanes`는 파일에서 불러온 기존 창 나누기 설정도 함께
제거합니다.)

### `wb.set_panes(sheet, cell)` / `wb.setPanes(sheet, cell)`

`sheet`에 틀 고정을 설정합니다. `cell` 인수는 스크롤 가능한 영역의 왼쪽 위 셀을
지정합니다.

 -  `"A2"`는 1행을 고정합니다.
 -  `"B1"`은 A열을 고정합니다.
 -  `"B2"`는 1행과 A열을 함께 고정합니다.
 -  `"C3"`은 1–2행과 A–B열을 함께 고정합니다.

`"A1"`은 고정할 행이나 열이 없으므로 `InvalidCellReference` 오류를 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_panes("Sheet1", "B2")?; // 1행과 A열 고정
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setPanes("Sheet1", "B2"); // 1행과 A열 고정
~~~~

### `wb.unset_panes(sheet)` / `wb.unsetPanes(sheet)`

`sheet`에 설정된 틀 고정 또는 창 나누기 설정을 제거합니다.

**Rust:**

~~~~ rust
wb.unset_panes("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.unsetPanes("Sheet1");
~~~~

### `wb.get_panes(sheet)` / `wb.getPanes(sheet)`

현재 틀 고정 셀 참조를 반환하며, 설정된 틀 고정이 없으면
`None`(TypeScript에서는 `null`)을 반환합니다.

**Rust:**

~~~~ rust
let pane: Option<String> = wb.get_panes("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const pane: string | null = wb.getPanes("Sheet1");
~~~~


페이지 레이아웃
---------------

페이지 레이아웃 설정은 여백, 용지 크기, 방향, 배율, 인쇄 옵션, 머리글/바닥글,
행 페이지 나누기 등 워크시트 인쇄 방식을 제어합니다.

### `wb.set_page_margins(sheet, margins)` / `wb.setPageMargins(sheet, margins)`

페이지 여백을 인치 단위로 설정합니다. 모든 여백은 `0` 이상의 유한한 숫자여야
하며, 그렇지 않으면 `InvalidArgument` 오류를 반환하고 워크시트는 변경되지
않습니다.

**Rust:**

~~~~ rust
use sheetkit::page_layout::PageMarginsConfig;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_page_margins("Sheet1", &PageMarginsConfig {
        left: 0.7,
        right: 0.7,
        top: 0.75,
        bottom: 0.75,
        header: 0.3,
        footer: 0.3,
    })?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setPageMargins("Sheet1", {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
});
~~~~

#### `PageMarginsConfig`

아래 표는 `PageMarginsConfig`(TypeScript에서는 `JsPageMargins`)의 모든 필드와
인치 단위 기본값을 정리한 목록입니다.

| 필드 (Rust / TS)    | Rust 타입 | TS 타입  | 설명                             |
| ------------------- | --------- | -------- | -------------------------------- |
| `left` / `left`     | `f64`     | `number` | 왼쪽 여백(인치, 기본값 `0.7`)    |
| `right` / `right`   | `f64`     | `number` | 오른쪽 여백(인치, 기본값 `0.7`)  |
| `top` / `top`       | `f64`     | `number` | 위쪽 여백(인치, 기본값 `0.75`)   |
| `bottom` / `bottom` | `f64`     | `number` | 아래쪽 여백(인치, 기본값 `0.75`) |
| `header` / `header` | `f64`     | `number` | 머리글 여백(인치, 기본값 `0.3`)  |
| `footer` / `footer` | `f64`     | `number` | 바닥글 여백(인치, 기본값 `0.3`)  |

### `wb.get_page_margins(sheet)` / `wb.getPageMargins(sheet)`

`sheet`의 페이지 여백을 반환하며, 명시적으로 설정하지 않았으면 Excel 기본값을
반환합니다.

**Rust:**

~~~~ rust
let margins = wb.get_page_margins("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const margins = wb.getPageMargins("Sheet1");
~~~~

### `wb.set_page_setup(sheet, orientation, paper_size, scale, fit_to_width, fit_to_height)` / `wb.setPageSetup(sheet, setup)`

용지 크기, 방향, 인쇄 배율, 페이지 맞춤 옵션을 설정합니다.
`None`(`undefined`)이 아닌 필드만 반영되며 생략한 필드의 기존 설정은 유지됩니다.

맞춤 페이지 수를 설정하면 페이지에 맞춤이 켜지고, 이때 `scale`은 함께
전달하더라도 인쇄할 때 무시됩니다. 페이지 수 `0`은 필요한 만큼의 페이지를,
설정하지 않은 페이지 수는 1을 뜻합니다. 두 값을 모두 `0`으로 설정하거나 페이지
수 없이 `scale`만 설정하면 페이지에 맞춤이 다시 꺼집니다. 저장된 페이지 수는
남아 있다가 이후 호출에서 페이지 수를 설정하면 다시 적용됩니다.
TypeScript에서는 알 수 없는 용지 방향이나 용지 크기를 지정하면 오류를 던집니다.

**Rust:**

~~~~ rust
use sheetkit::page_layout::{Orientation, PaperSize};
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_page_setup(
        "Sheet1",
        Some(Orientation::Landscape),
        Some(PaperSize::A4),
        Some(100),
        Some(1),
        Some(1),
    )?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setPageSetup("Sheet1", {
    paperSize: "a4",
    orientation: "landscape",
    scale: 100,
    fitToWidth: 1,
    fitToHeight: 1,
});
~~~~

#### `PageSetup` 옵션

아래 표는 `set_page_setup`과 `JsPageSetup`이 받는 모든 필드를 정리한 목록입니다.

| 필드 (Rust / TS)                | Rust 타입             | TS 타입   | 설명                                                                    |
| ------------------------------- | --------------------- | --------- | ----------------------------------------------------------------------- |
| `orientation` / `orientation`   | `Option<Orientation>` | `string?` | 용지 방향(`"portrait"` 또는 `"landscape"`)                              |
| `paper_size` / `paperSize`      | `Option<PaperSize>`   | `string?` | 용지 크기 식별자                                                        |
| `scale` / `scale`               | `Option<u32>`         | `number?` | `10`~`400` 범위의 인쇄 배율 백분율. 그 밖의 값은 `InvalidArgument` 반환 |
| `fit_to_width` / `fitToWidth`   | `Option<u32>`         | `number?` | 너비 방향 페이지 수. `0`이면 필요한 만큼 사용                           |
| `fit_to_height` / `fitToHeight` | `Option<u32>`         | `number?` | 높이 방향 페이지 수. `0`이면 필요한 만큼 사용                           |

#### `Orientation`과 `PaperSize`

지원되는 용지 방향과 용지 크기 값의 Rust 열거형 및 TypeScript 문자열 매핑은
다음과 같습니다.

| Rust                     | TypeScript    | 설명                      |
| ------------------------ | ------------- | ------------------------- |
| `Orientation::Portrait`  | `"portrait"`  | 세로 방향                 |
| `Orientation::Landscape` | `"landscape"` | 가로 방향                 |
| `PaperSize::Letter`      | `"letter"`    | US Letter(OOXML 코드 `1`) |
| `PaperSize::Tabloid`     | `"tabloid"`   | Tabloid(OOXML 코드 `3`)   |
| `PaperSize::Legal`       | `"legal"`     | US Legal(OOXML 코드 `5`)  |
| `PaperSize::A3`          | `"a3"`        | ISO A3(OOXML 코드 `8`)    |
| `PaperSize::A4`          | `"a4"`        | ISO A4(OOXML 코드 `9`)    |
| `PaperSize::A5`          | `"a5"`        | ISO A5(OOXML 코드 `11`)   |
| `PaperSize::B4`          | `"b4"`        | JIS B4(OOXML 코드 `12`)   |
| `PaperSize::B5`          | `"b5"`        | JIS B5(OOXML 코드 `13`)   |

### `wb.get_orientation` / `wb.get_paper_size` / `wb.get_page_setup_details` / `wb.getPageSetup(sheet)`

`sheet`의 현재 페이지 설정 값을 조회합니다. Rust는 세 개의
게터(`get_orientation`, `get_paper_size`, `get_page_setup_details`)를 제공하며,
TypeScript는 `getPageSetup`으로 단일 `JsPageSetup` 객체를 반환합니다.

**Rust:**

~~~~ rust
let orientation = wb.get_orientation("Sheet1")?;
let paper_size = wb.get_paper_size("Sheet1")?;
let (scale, fit_to_width, fit_to_height) = wb.get_page_setup_details("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const setup = wb.getPageSetup("Sheet1");
console.log(setup.paperSize, setup.orientation, setup.scale);
~~~~

### `wb.set_print_options(sheet, grid_lines, headings, h_centered, v_centered)` / `wb.setPrintOptions(sheet, opts)`

눈금선, 행/열 머리글, 페이지 가운데 정렬 등 인쇄 옵션을 설정합니다.
`None`(`undefined`)이 아닌 필드만 적용됩니다.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_print_options("Sheet1", Some(true), Some(false), Some(true), Some(false))?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setPrintOptions("Sheet1", {
    gridLines: true,
    headings: false,
    horizontalCentered: true,
    verticalCentered: false,
});
~~~~

#### `PrintOptions`

아래 표는 인쇄 옵션 필드(TypeScript에서는 `JsPrintOptions`)를 정리한 목록입니다.

| 필드 (Rust / TS)                    | Rust 타입      | TS 타입    | 설명                                  |
| ----------------------------------- | -------------- | ---------- | ------------------------------------- |
| `grid_lines` / `gridLines`          | `Option<bool>` | `boolean?` | 워크시트 눈금선 인쇄                  |
| `headings` / `headings`             | `Option<bool>` | `boolean?` | 행과 열 머리글 인쇄                   |
| `h_centered` / `horizontalCentered` | `Option<bool>` | `boolean?` | 인쇄 내용을 페이지 가로 가운데에 배치 |
| `v_centered` / `verticalCentered`   | `Option<bool>` | `boolean?` | 인쇄 내용을 페이지 세로 가운데에 배치 |

### `wb.get_print_options(sheet)` / `wb.getPrintOptions(sheet)`

`sheet`의 인쇄 옵션을 반환합니다. Rust는
`(Option<bool>, Option<bool>, Option<bool>, Option<bool>)`을, TypeScript는
`JsPrintOptions`를 반환합니다.

**Rust:**

~~~~ rust
let (grid_lines, headings, h_centered, v_centered) = wb.get_print_options("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const opts = wb.getPrintOptions("Sheet1");
~~~~

### `wb.set_header_footer(sheet, header, footer)` / `wb.setHeaderFooter(sheet, header?, footer?)`

인쇄 시 사용할 머리글과 바닥글 텍스트를 설정합니다. `None`(TypeScript에서는
`undefined` 또는 `null`)을 전달하면 해당 필드를 변경하지 않고 유지합니다.

머리글과 바닥글 문자열에서는 다음과 같은 표준 Excel 서식 코드를 사용할 수
있습니다.

 -  `&L` 왼쪽 구역
 -  `&C` 가운데 구역
 -  `&R` 오른쪽 구역
 -  `&P` 현재 페이지 번호
 -  `&N` 전체 페이지 수
 -  `&D` 현재 날짜
 -  `&T` 현재 시각
 -  `&F` 워크북 파일 이름
 -  `&A` 워크시트 탭 이름

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_header_footer(
        "Sheet1",
        Some("&C&A - Monthly Report"),
        Some("&LPage &P of &N&R&D"),
    )?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setHeaderFooter(
    "Sheet1",
    "&C&A - Monthly Report",
    "&LPage &P of &N&R&D",
);
~~~~

### `wb.get_header_footer(sheet)` / `wb.getHeaderFooter(sheet)`

`sheet`의 머리글과 바닥글 문자열을 반환합니다.

**Rust:**

~~~~ rust
let (header, footer) = wb.get_header_footer("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const result = wb.getHeaderFooter("Sheet1");
console.log(result.header, result.footer);
~~~~

### `wb.insert_page_break(sheet, row)` / `wb.insertPageBreak(sheet, row)`

1 기반 `row` 앞에 가로 페이지 나누기를 삽입합니다. 해당 행에 이미 페이지
나누기가 있으면 아무 동작도 하지 않습니다.

**Rust:**

~~~~ rust
wb.insert_page_break("Sheet1", 20)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.insertPageBreak("Sheet1", 20);
~~~~

### `wb.get_page_breaks(sheet)` / `wb.getPageBreaks(sheet)`

`sheet`에 설정된 모든 1 기반 행 페이지 나누기 위치를 반환합니다.

**Rust:**

~~~~ rust
let breaks: Vec<u32> = wb.get_page_breaks("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const breaks: number[] = wb.getPageBreaks("Sheet1");
~~~~

### `wb.remove_page_break(sheet, row)` / `wb.removePageBreak(sheet, row)`

1 기반 `row`에 설정된 가로 페이지 나누기를 제거합니다. 해당 행에 페이지
나누기가 없으면 아무 동작도 하지 않습니다.

**Rust:**

~~~~ rust
wb.remove_page_break("Sheet1", 20)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removePageBreak("Sheet1", 20);
~~~~


시트 보기 옵션
--------------

시트 보기 옵션은 눈금선, 수식 표시, 행/열 머리글, 확대/축소 비율, 보기 모드,
왼쪽 위 스크롤 셀 등 Excel UI에서 워크시트가 표시되는 방식을 제어합니다. 보기
옵션을 변경해도 기존 틀 고정 설정에는 영향을 주지 않습니다.

### `wb.set_sheet_view_options(sheet, options)` / `wb.setSheetViewOptions(sheet, options)`

`sheet`에 표시 옵션을 적용합니다. `None`(`undefined`)이 아닌 필드만 반영되며
생략한 필드의 기존 값은 유지됩니다. 확대/축소 비율이 `10`–`400` 범위를 벗어나면
`InvalidArgument` 오류를 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::sheet::{SheetViewOptions, ViewMode};
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_sheet_view_options("Sheet1", &SheetViewOptions {
        show_gridlines: Some(false),
        show_formulas: Some(true),
        zoom_scale: Some(150),
        view_mode: Some(ViewMode::PageBreak),
        top_left_cell: Some("C10".to_string()),
        ..Default::default()
    })?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setSheetViewOptions("Sheet1", {
    showGridlines: false,
    showFormulas: true,
    zoomScale: 150,
    viewMode: "pageBreak",
    topLeftCell: "C10",
});
~~~~

### `wb.get_sheet_view_options(sheet)` / `wb.getSheetViewOptions(sheet)`

`sheet`의 현재 보기 옵션을 반환합니다.

**Rust:**

~~~~ rust
let opts = wb.get_sheet_view_options("Sheet1")?;
println!("Zoom: {:?}", opts.zoom_scale);
~~~~

**TypeScript:**

~~~~ typescript
const opts = wb.getSheetViewOptions("Sheet1");
console.log("Zoom:", opts.zoomScale);
~~~~

### `SheetViewOptions`

아래 표는 `SheetViewOptions`(TypeScript에서는 `JsSheetViewOptions`)의 모든
필드를 정리한 목록입니다.

| 필드 (Rust / TS)                             | Rust 타입          | TS 타입    | 설명                                                |
| -------------------------------------------- | ------------------ | ---------- | --------------------------------------------------- |
| `show_gridlines` / `showGridlines`           | `Option<bool>`     | `boolean?` | 워크시트 눈금선 표시 여부(기본값 `true`)            |
| `show_formulas` / `showFormulas`             | `Option<bool>`     | `boolean?` | 계산 결과 대신 수식 표시 여부(기본값 `false`)       |
| `show_row_col_headers` / `showRowColHeaders` | `Option<bool>`     | `boolean?` | 행과 열 머리글 표시 여부(기본값 `true`)             |
| `zoom_scale` / `zoomScale`                   | `Option<u32>`      | `number?`  | `10`부터 `400`까지의 확대/축소 백분율(기본값 `100`) |
| `view_mode` / `viewMode`                     | `Option<ViewMode>` | `string?`  | 워크시트 보기 모드                                  |
| `top_left_cell` / `topLeftCell`              | `Option<String>`   | `string?`  | 화면 왼쪽 위에 표시할 셀 좌표(예: `"A1"`)           |

### `ViewMode`

아래 표는 Rust와 TypeScript의 보기 모드 값을 정리한 목록입니다. TypeScript에서
알 수 없는 문자열을 지정하면 오류를 던집니다.

| Rust                   | TypeScript     | 설명                    |
| ---------------------- | -------------- | ----------------------- |
| `ViewMode::Normal`     | `"normal"`     | 일반 편집 보기(기본값)  |
| `ViewMode::PageBreak`  | `"pageBreak"`  | 페이지 나누기 미리 보기 |
| `ViewMode::PageLayout` | `"pageLayout"` | 페이지 레이아웃 보기    |


시트 표시 여부
--------------

시트 표시 여부는 Excel UI에서 시트 탭의 표시 상태를 제어합니다. 워크북에는 항상
최소 하나의 표시 가능한 시트가 남아 있어야 합니다.

### `wb.set_sheet_visibility(sheet, visibility)` / `wb.setSheetVisibility(sheet, visibility)`

`sheet`의 표시 상태를 설정합니다. `sheet`를 숨길 때 워크북에 표시 가능한 시트가
하나도 남지 않으면 `InvalidArgument` 오류를 반환합니다. 차트, 대화 상자, 매크로
시트도 숨길 수 있으며 표시된 시트로 셉니다.

활성 시트를 숨기면 다음에 있는 표시된 시트가 활성 시트가 되고, 뒤에 표시된
시트가 없으면 앞쪽에서 가장 가까운 표시된 시트가 활성 시트가 됩니다. 숨긴
시트를 다시 표시해도 활성 시트로 돌아오지 않습니다.

**Rust:**

~~~~ rust
use sheetkit::sheet::SheetVisibility;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.new_sheet("Hidden")?;
    wb.set_sheet_visibility("Hidden", SheetVisibility::Hidden)?;

    wb.new_sheet("Secret")?;
    wb.set_sheet_visibility("Secret", SheetVisibility::VeryHidden)?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.newSheet("Hidden");
wb.setSheetVisibility("Hidden", "hidden");

wb.newSheet("Secret");
wb.setSheetVisibility("Secret", "veryHidden");
~~~~

### `wb.get_sheet_visibility(sheet)` / `wb.getSheetVisibility(sheet)`

`sheet`의 현재 표시 상태를 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::sheet::SheetVisibility;

let vis = wb.get_sheet_visibility("Hidden")?;
assert_eq!(vis, SheetVisibility::Hidden);
~~~~

**TypeScript:**

~~~~ typescript
const vis = wb.getSheetVisibility("Hidden"); // "hidden"
~~~~

### `SheetVisibility`

아래 표는 시트 표시 상태 값을 정리한 목록입니다.

| Rust                          | TypeScript     | 설명                                                     |
| ----------------------------- | -------------- | -------------------------------------------------------- |
| `SheetVisibility::Visible`    | `"visible"`    | 표시 상태의 시트 탭(기본값)                              |
| `SheetVisibility::Hidden`     | `"hidden"`     | 숨김 상태의 시트 탭(편집기 UI에서 숨김 해제 가능)        |
| `SheetVisibility::VeryHidden` | `"veryHidden"` | 매우 숨김 상태의 시트 탭(코드를 통해서만 숨김 해제 가능) |
