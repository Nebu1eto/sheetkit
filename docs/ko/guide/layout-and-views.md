레이아웃과 보기 설정
====================

워크시트의 스크롤 고정, 인쇄 레이아웃, 화면 보기 옵션, 시트 표시 상태, 정의된
이름, 문서 메타데이터를 설정하는 방법을 안내합니다.


틀 고정과 분할
--------------

특정 행과 열을 고정하면 스크롤할 때도 해당 영역이 화면에 남습니다. 틀 고정에
지정하는 셀은 스크롤 가능한 영역의 좌상단 셀을 가리킵니다. 예를 들어 `"A2"`는
1행을 고정하고, `"B1"`은 A열을 고정하며, `"B2"`는 1행과 A열을 함께 고정합니다.

### Rust

`set_panes`, `get_panes`, `unset_panes` 메서드로 시트의 틀 고정을 설정하고
관리합니다.

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();

// 첫 번째 행 고정
wb.set_panes("Sheet1", "A2")?;

// 첫 번째 열 고정
wb.set_panes("Sheet1", "B1")?;

// 첫 번째 행과 첫 번째 열을 함께 고정
wb.set_panes("Sheet1", "B2")?;

// 현재 틀 고정 설정 조회
let pane: Option<String> = wb.get_panes("Sheet1")?;

// 틀 고정 해제
wb.unset_panes("Sheet1")?;
~~~~

### TypeScript

`Workbook` 인스턴스의 `setPanes`, `getPanes`, `unsetPanes` 메서드를 사용합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 첫 번째 행 고정
wb.setPanes('Sheet1', 'A2');

// 첫 번째 열 고정
wb.setPanes('Sheet1', 'B1');

// 첫 번째 행과 첫 번째 열을 함께 고정
wb.setPanes('Sheet1', 'B2');

// 현재 틀 고정 설정 조회
const pane: string | null = wb.getPanes('Sheet1');

// 틀 고정 해제
wb.unsetPanes('Sheet1');
~~~~


페이지 레이아웃
---------------

여백, 용지 크기, 용지 방향, 인쇄 옵션, 머리글과 바닥글, 행 페이지 나누기를
설정해 인쇄 시 시트가 배치되는 방식을 제어합니다.

시트를 지정한 페이지 수에 맞추려면 `fit_to_width`나
`fit_to_height`(`fitToWidth`, `fitToHeight`)를 설정하세요. 페이지 수 `0`은
필요한 만큼의 페이지를 뜻합니다. 그러면 이후 호출에서 페이지 수 없이 `scale`을
설정할 때까지 `scale`이 인쇄에 적용되지 않습니다.

### Rust

`sheetkit::page_layout`의 설정 타입과 워크북의 레이아웃 메서드를 사용해 인쇄
설정을 구성합니다.

~~~~ rust
use sheetkit::page_layout::{Orientation, PageMarginsConfig, PaperSize};
use sheetkit::Workbook;

let mut wb = Workbook::new();

// 여백 설정 (인치 단위)
wb.set_page_margins("Sheet1", &PageMarginsConfig {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
})?;

// 용지 크기, 방향, 배율 설정
wb.set_page_setup(
    "Sheet1",
    Some(Orientation::Landscape),
    Some(PaperSize::A4),
    Some(100),
    None,
    None,
)?;

// 인쇄 옵션 설정 (눈금선, 행/열 머리글, 가로/세로 가운데 맞춤)
wb.set_print_options("Sheet1", Some(true), Some(false), Some(true), Some(false))?;
let (grid_lines, headings, h_centered, v_centered) = wb.get_print_options("Sheet1")?;

// 머리글과 바닥글 설정
wb.set_header_footer("Sheet1", Some("&CMonthly Report"), Some("&LPage &P of &N"))?;

// 가로 페이지 나누기 관리 (1부터 시작하는 행 번호)
wb.insert_page_break("Sheet1", 20)?;
let breaks: Vec<u32> = wb.get_page_breaks("Sheet1")?;
wb.remove_page_break("Sheet1", 20)?;
~~~~

### TypeScript

TypeScript에서는 옵션 객체를 전달해 같은 페이지 레이아웃 설정을 적용합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 여백 설정 (인치 단위)
wb.setPageMargins('Sheet1', {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
});

// 용지 크기, 방향, 배율 설정
wb.setPageSetup('Sheet1', {
    paperSize: 'a4',
    orientation: 'landscape',
    scale: 100,
});

// 인쇄 옵션 설정
wb.setPrintOptions('Sheet1', {
    gridLines: true,
    headings: false,
    horizontalCentered: true,
    verticalCentered: false,
});
const printOpts = wb.getPrintOptions('Sheet1');

// 머리글과 바닥글 설정
wb.setHeaderFooter('Sheet1', '&CMonthly Report', '&LPage &P of &N');

// 가로 페이지 나누기 관리 (1부터 시작하는 행 번호)
wb.insertPageBreak('Sheet1', 20);
const breaks: number[] = wb.getPageBreaks('Sheet1');
wb.removePageBreak('Sheet1', 20);
~~~~


시트 보기 옵션
--------------

시트 보기 옵션은 눈금선 표시, 수식 표시, 확대/축소 비율(10~400), 보기
모드(`"normal"`, `"pageBreak"`, `"pageLayout"`), 좌상단 표시 셀 등 워크시트의
화면 표시 방식을 제어합니다. 보기 옵션을 변경해도 기존 틀 고정 설정에는 영향을
주지 않습니다.

`SheetViewOptions`와 `ViewMode`의 전체 필드는
[레이아웃과 보기 API 레퍼런스](../api-reference/layout-and-views.md)를
참고하세요.

### Rust

`SheetViewOptions`와 `ViewMode`를 사용해 화면 표시 설정을 읽거나 변경합니다.

~~~~ rust
use sheetkit::sheet::{SheetViewOptions, ViewMode};
use sheetkit::Workbook;

let mut wb = Workbook::new();

// 눈금선을 숨기고 확대/축소 비율을 150%로 설정
wb.set_sheet_view_options("Sheet1", &SheetViewOptions {
    show_gridlines: Some(false),
    zoom_scale: Some(150),
    ..Default::default()
})?;

// 페이지 나누기 미리 보기로 전환
wb.set_sheet_view_options("Sheet1", &SheetViewOptions {
    view_mode: Some(ViewMode::PageBreak),
    ..Default::default()
})?;

// 현재 보기 설정 조회
let opts = wb.get_sheet_view_options("Sheet1")?;
~~~~

### TypeScript

`setSheetViewOptions`에 `JsSheetViewOptions` 객체를 전달하고
`getSheetViewOptions`로 현재 설정을 조회합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 눈금선을 숨기고 확대/축소 비율을 150%로 설정
wb.setSheetViewOptions('Sheet1', {
    showGridlines: false,
    zoomScale: 150,
});

// 페이지 나누기 미리 보기로 전환
wb.setSheetViewOptions('Sheet1', {
    viewMode: 'pageBreak',
});

// 현재 보기 설정 조회
const opts = wb.getSheetViewOptions('Sheet1');
~~~~


시트 표시 여부
--------------

스프레드시트 애플리케이션의 시트 탭 표시 상태를 제어합니다. 각 시트는
`Visible`(기본값), `Hidden`(사용자가 UI에서 숨김 해제 가능),
`VeryHidden`(코드로만 숨김 해제 가능) 중 하나의 상태를 가집니다. 워크북에는
최소 하나의 표시 가능한 시트가 항상 남아 있어야 합니다.

전체 시그니처와 오류 동작은
[레이아웃과 보기 API 레퍼런스](../api-reference/layout-and-views.md)를
참고하세요.

### Rust

`SheetVisibility`와 `set_sheet_visibility`, `get_sheet_visibility` 메서드를
사용합니다.

~~~~ rust
use sheetkit::sheet::SheetVisibility;
use sheetkit::Workbook;

let mut wb = Workbook::new();
wb.new_sheet("Config")?;
wb.new_sheet("Internal")?;

// Config 시트 숨기기 (Excel UI에서 숨김 해제 가능)
wb.set_sheet_visibility("Config", SheetVisibility::Hidden)?;

// Internal 시트를 매우 숨김으로 설정 (코드로만 숨김 해제 가능)
wb.set_sheet_visibility("Internal", SheetVisibility::VeryHidden)?;

// 표시 상태 확인
let vis = wb.get_sheet_visibility("Config")?;
assert_eq!(vis, SheetVisibility::Hidden);

// 다시 표시 상태로 변경
wb.set_sheet_visibility("Config", SheetVisibility::Visible)?;
~~~~

### TypeScript

`setSheetVisibility`에 `'visible'`, `'hidden'`, `'veryHidden'` 중 하나를
전달합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.newSheet('Config');
wb.newSheet('Internal');

// 시트 숨기기
wb.setSheetVisibility('Config', 'hidden');
wb.setSheetVisibility('Internal', 'veryHidden');

// 표시 상태 확인
const vis = wb.getSheetVisibility('Config'); // 'hidden'

// 다시 표시 상태로 변경
wb.setSheetVisibility('Config', 'visible');
~~~~


정의된 이름
-----------

정의된 이름은 셀 범위나 수식에 읽기 쉬운 식별자를 부여합니다. 워크북 전체에서
사용하는 워크북 범위와 특정 시트에서만 사용하는 시트 범위를 모두 지원합니다.

이름 검증 규칙과 구조체 세부 사항은
[정의된 이름 API 레퍼런스](../api-reference/advanced.md#정의된-이름)를
참고하세요.

### Rust

`set_defined_name`, `get_defined_name`, `get_all_defined_names`,
`delete_defined_name` 메서드로 정의된 이름을 관리합니다.

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();

// 워크북 범위 이름 설정
wb.set_defined_name("SalesTotal", "Sheet1!$B$10", None, None)?;

// 설명을 포함한 시트 범위 이름 설정
wb.set_defined_name(
    "LocalRange",
    "Sheet1!$A$1:$D$10",
    Some("Sheet1"),
    Some("Local data range"),
)?;

// 정의된 이름 조회
if let Some(info) = wb.get_defined_name("SalesTotal", None)? {
    println!("Value: {}", info.value);
}

// 모든 정의된 이름 목록 조회
let names = wb.get_all_defined_names();

// 정의된 이름 삭제
wb.delete_defined_name("SalesTotal", None)?;
~~~~

### TypeScript

`setDefinedName`에 설정 객체를 전달하고, 워크북 범위 조회나 삭제 시에는 범위
인수를 생략하거나 `null`을 전달합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 워크북 범위 이름 설정
wb.setDefinedName({
    name: 'SalesTotal',
    value: 'Sheet1!$B$10',
});

// 설명을 포함한 시트 범위 이름 설정
wb.setDefinedName({
    name: 'LocalRange',
    value: 'Sheet1!$A$1:$D$10',
    scope: 'Sheet1',
    comment: 'Local data range',
});

// 정의된 이름 조회 (null = 워크북 범위)
const info = wb.getDefinedName('SalesTotal', null);

// 모든 정의된 이름 목록 조회
const names = wb.getDefinedNames();

// 정의된 이름 삭제
wb.deleteDefinedName('SalesTotal', null);
~~~~


문서 속성
---------

핵심 속성(제목, 작성자, 생성/수정 시각), 애플리케이션 속성(애플리케이션 이름,
회사, 버전), 사용자 정의 키-값 속성 등 세 가지 범주의 워크북 메타데이터를 읽고
씁니다.

전체 타입 정보는
[문서 속성 API 레퍼런스](../api-reference/advanced.md#문서-속성)를 참고하세요.

### Rust

`DocProperties`, `AppProperties`, `CustomPropertyValue`를 사용해 메타데이터를
설정하고 조회합니다.

~~~~ rust
use sheetkit::{AppProperties, CustomPropertyValue, DocProperties, Workbook};

let mut wb = Workbook::new();

// 핵심 문서 속성 설정
wb.set_doc_props(DocProperties {
    title: Some("Annual Report".into()),
    creator: Some("SheetKit".into()),
    description: Some("Financial data for 2025".into()),
    ..Default::default()
});
let props = wb.get_doc_props();

// 애플리케이션 속성 설정
wb.set_app_props(AppProperties {
    application: Some("SheetKit".into()),
    company: Some("Acme Corp".into()),
    ..Default::default()
});
let app_props = wb.get_app_props();

// 사용자 정의 속성 설정 (문자열, 정수, 실수, 불리언, 날짜/시각)
wb.set_custom_property("Project", CustomPropertyValue::String("SheetKit".into()));
wb.set_custom_property("Version", CustomPropertyValue::Int(1));
wb.set_custom_property("Released", CustomPropertyValue::Bool(false));

let val = wb.get_custom_property("Project");
let deleted = wb.delete_custom_property("Version");
~~~~

### TypeScript

핵심 속성과 애플리케이션 속성은 일반 객체로 전달하고, `setCustomProperty`에는
문자열, 숫자, 불리언 값을 직접 전달합니다. 숫자는 유한해야 합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 핵심 문서 속성 설정
wb.setDocProps({
    title: 'Annual Report',
    creator: 'SheetKit',
    description: 'Financial data for 2025',
});
const props = wb.getDocProps();

// 애플리케이션 속성 설정
wb.setAppProps({
    application: 'SheetKit',
    company: 'Acme Corp',
});
const appProps = wb.getAppProps();

// 사용자 정의 속성 설정 (문자열, 숫자, 불리언)
wb.setCustomProperty('Project', 'SheetKit');
wb.setCustomProperty('Version', 1);
wb.setCustomProperty('Released', false);

const val = wb.getCustomProperty('Project');       // string | number | boolean | null
const deleted: boolean = wb.deleteCustomProperty('Version');
~~~~

### 핵심 속성 필드

다음 표는 `DocProperties` / `JsDocProperties`의 모든 필드를 정리한 것입니다.

| 필드 (Rust / TS)                      | Rust 타입        | TS 타입   | 설명                     |
| ------------------------------------- | ---------------- | --------- | ------------------------ |
| `title`                               | `Option<String>` | `string?` | 문서 제목                |
| `subject`                             | `Option<String>` | `string?` | 문서 주제                |
| `creator`                             | `Option<String>` | `string?` | 작성자 이름              |
| `keywords`                            | `Option<String>` | `string?` | 검색 키워드              |
| `description`                         | `Option<String>` | `string?` | 문서 설명                |
| `last_modified_by` / `lastModifiedBy` | `Option<String>` | `string?` | 마지막 수정자            |
| `revision`                            | `Option<String>` | `string?` | 수정 번호                |
| `created`                             | `Option<String>` | `string?` | 생성 일시(ISO 8601)      |
| `modified`                            | `Option<String>` | `string?` | 최종 수정 일시(ISO 8601) |
| `category`                            | `Option<String>` | `string?` | 문서 분류                |
| `content_status` / `contentStatus`    | `Option<String>` | `string?` | 콘텐츠 상태              |

### 애플리케이션 속성 필드

다음 표는 `AppProperties` / `JsAppProperties`의 모든 필드를 정리한 것입니다.

| 필드 (Rust / TS)               | Rust 타입        | TS 타입   | 설명              |
| ------------------------------ | ---------------- | --------- | ----------------- |
| `application`                  | `Option<String>` | `string?` | 애플리케이션 이름 |
| `doc_security` / `docSecurity` | `Option<u32>`    | `number?` | 문서 보안 수준    |
| `company`                      | `Option<String>` | `string?` | 회사 이름         |
| `app_version` / `appVersion`   | `Option<String>` | `string?` | 애플리케이션 버전 |
| `manager`                      | `Option<String>` | `string?` | 관리자 이름       |
| `template`                     | `Option<String>` | `string?` | 템플릿 이름       |
