SVG 렌더링
==========

SheetKit은 시각적 미리보기, 썸네일 생성, 웹 페이지 삽입을 위해 워크시트를
독립적인 SVG 문자열로 렌더링합니다. 렌더러는 워크시트의 셀 값, 스타일, 열 너비,
행 높이를 바탕으로 SVG를 생성합니다.


기본 사용법
-----------

워크북을 열고 `RenderOptions`(TypeScript에서는 `JsRenderOptions`)를
`render_to_svg`(`renderToSvg`)에 전달한 뒤 반환된 SVG 문자열을 파일로
저장합니다.

### Rust

`wb.render_to_svg`에 `RenderOptions`를 전달하고 오류는 `?` 연산자로 전파합니다.

~~~~ rust
use std::fs;
use sheetkit::{RenderOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("report.xlsx")?;
    let svg = wb.render_to_svg(&RenderOptions {
        sheet_name: "Sheet1".to_string(),
        ..RenderOptions::default()
    })?;

    fs::write("preview.svg", svg)?;
    Ok(())
}
~~~~

### TypeScript

파일 상단에 모든 임포트 구문을 배치하고, `await Workbook.open`으로 워크북을 연
뒤 `wb.renderToSvg`에 `JsRenderOptions`를 전달합니다.

~~~~ typescript
import { writeFileSync } from 'node:fs';
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('report.xlsx');
const svg = wb.renderToSvg({ sheetName: 'Sheet1' });

writeFileSync('preview.svg', svg);
~~~~


렌더링 옵션
-----------

아래 표는 Rust `RenderOptions`와 TypeScript `JsRenderOptions`의 전체 필드를
정리한 것입니다.

| 필드 (Rust / TS)                            | Rust 타입        | TS 타입    | 설명                                                                         |
| ------------------------------------------- | ---------------- | ---------- | ---------------------------------------------------------------------------- |
| `sheet_name` / `sheetName`                  | `String`         | `string`   | 렌더링할 시트 이름(필수)                                                     |
| `range`                                     | `Option<String>` | `string?`  | 렌더링할 셀 범위(예: `"A1:F20"`). 생략하거나 `None`이면 사용된 범위를 렌더링 |
| `show_gridlines` / `showGridlines`          | `bool`           | `boolean?` | 셀 사이에 눈금선을 그릴지 여부(기본값: `true`)                               |
| `show_headers` / `showHeaders`              | `bool`           | `boolean?` | 행과 열 헤더(`A`, `B`, `1`, `2`)를 그릴지 여부(기본값: `true`)               |
| `scale`                                     | `f64`            | `number?`  | 출력 배율(`2.0`은 2배 크기)(기본값: `1.0`)                                   |
| `default_font_family` / `defaultFontFamily` | `String`         | `string?`  | 셀 텍스트의 기본 글꼴 이름(기본값: `"Arial"`)                                |
| `default_font_size` / `defaultFontSize`     | `f64`            | `number?`  | 기본 글꼴 크기(포인트)(기본값: `11.0`)                                       |

렌더링은 밀집 순회 제한을 사용하며 신뢰할 수 없는 워크북에는 `64 MiB` SVG 출력
크기 제한이 적용됩니다. 순회 제한을 직접 지정하려면 Rust에서는
`wb.render_to_svg_with_limits`를 호출하고, TypeScript에서는
`wb.renderToSvg(options, traversal)`의 두 번째 인수로 `TraversalOptions`를
전달하세요.


부분 범위 렌더링
----------------

`range` 옵션을 설정하면 전체 사용 범위 대신 특정 사각 영역만 렌더링합니다.

### Rust

`RenderOptions`의 `range` 필드에 `Some("A1:D10".to_string())`을 지정합니다.

~~~~ rust
use sheetkit::{RenderOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("report.xlsx")?;
    let _svg = wb.render_to_svg(&RenderOptions {
        sheet_name: "Sheet1".to_string(),
        range: Some("A1:D10".to_string()),
        ..RenderOptions::default()
    })?;
    Ok(())
}
~~~~

### TypeScript

옵션 객체에 `range: 'A1:D10'`을 전달합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('report.xlsx');
const svg = wb.renderToSvg({
  sheetName: 'Sheet1',
  range: 'A1:D10',
});
~~~~


시각적 출력 제어
----------------

헤더와 눈금선 표시 여부를 전환하거나 `scale`을 조정해 고해상도로 렌더링할 수
있습니다.

### Rust

`RenderOptions`에서 헤더와 눈금선을 끄거나 출력 배율을 2배로 설정합니다.

~~~~ rust
use sheetkit::{RenderOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("report.xlsx")?;

    // 헤더와 눈금선 없이 최소 구성으로 렌더링
    let _minimal = wb.render_to_svg(&RenderOptions {
        sheet_name: "Sheet1".to_string(),
        show_gridlines: false,
        show_headers: false,
        ..RenderOptions::default()
    })?;

    // 고해상도 렌더링 (2배 배율)
    let _svg_2x = wb.render_to_svg(&RenderOptions {
        sheet_name: "Sheet1".to_string(),
        scale: 2.0,
        ..RenderOptions::default()
    })?;

    Ok(())
}
~~~~

### TypeScript

`JsRenderOptions`에 `showGridlines`, `showHeaders`, `scale`을 전달합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('report.xlsx');

// 헤더와 눈금선 없이 최소 구성으로 렌더링
const minimal = wb.renderToSvg({
  sheetName: 'Sheet1',
  showGridlines: false,
  showHeaders: false,
});

// 고해상도 렌더링 (2배 배율)
const svg2x = wb.renderToSvg({
  sheetName: 'Sheet1',
  scale: 2,
});
~~~~


저수준 렌더링 함수
------------------

Rust에서 `Workbook` 인스턴스 없이 `WorksheetXml`, `SharedStringTable`,
`StyleSheet` 참조만으로 렌더링하려면
`sheetkit_core::render::render_to_svg`(또는 `render_to_svg_with_limits`) 함수를
직접 호출할 수 있습니다.


지원 기능
---------

SVG 렌더러는 다음 워크시트 요소와 스타일을 지원합니다.

 -  셀 텍스트 값(문자열, 숫자, 불리언, 날짜, 수식의 캐시된 계산 결과)
 -  열 너비 및 행 높이(명시적 설정 및 기본값)
 -  글꼴 스타일(굵게, 기울임꼴, 밑줄, 취소선, 글꼴 색상, 글꼴 이름, 글꼴 크기)
 -  글꼴, 채우기, 테두리의 테마 색상과 tint
 -  단색 패턴 셀 채우기
 -  셀 테두리(왼쪽, 오른쪽, 위쪽, 아래쪽)의 선 스타일과 색상
 -  텍스트 정렬(가로: 왼쪽, 가운데, 오른쪽 / 세로: 위쪽, 가운데, 아래쪽)
 -  배경 음영이 포함된 행과 열 헤더
 -  눈금선 표시 여부 설정
 -  `scale` 옵션으로 출력 크기 배율 조정
 -  `range` 옵션으로 부분 범위 렌더링


알려진 제한 사항
----------------

다음 워크시트 기능은 아직 SVG 렌더러에서 지원하지 않습니다.

 -  병합된 셀(개별 셀로 렌더링됩니다)
 -  조건부 서식(규칙에 따른 색상이 적용되지 않습니다)
 -  이미지 및 차트
 -  서식 있는 텍스트(셀 내부의 run별 개별 서식)
 -  그래디언트 채우기
 -  인덱스 색상(검은색으로 렌더링됩니다)과 RGB 색상의 tint(무시됩니다)
 -  숫자 서식 표시(서식을 적용하지 않은 원본 값이 표시되므로 날짜는 시리얼
    번호로 나타납니다)
 -  텍스트 줄 바꿈 및 오버플로우
 -  대각선 테두리
 -  숨겨진 행과 열
 -  접힌 아웃라인(그룹) 수준
