<h1>
  <img src="https://raw.githubusercontent.com/Nebu1eto/sheetkit/main/logo.svg" alt="SheetKit 로고" width="40" height="40" align="absmiddle" />
  SheetKit
</h1>

[![crates.io](https://img.shields.io/crates/v/sheetkit?logo=rust)](https://crates.io/crates/sheetkit)
[![npm](https://img.shields.io/npm/v/%40sheetkit%2Fnode?logo=npm)](https://www.npmjs.com/package/@sheetkit/node)
[![Docs](https://img.shields.io/badge/docs-vitepress-059669)](https://sheetkit.dev/ko/)
[![CI](https://github.com/Nebu1eto/sheetkit/actions/workflows/ci.yml/badge.svg)](https://github.com/Nebu1eto/sheetkit/actions/workflows/ci.yml)
[![License: MIT OR Apache-2.0](https://img.shields.io/badge/license-MIT%20OR%20Apache--2.0-blue.svg)](#라이선스)

Rust, Node.js(napi-rs), 브라우저 및 Web Worker(`@sheetkit/browser`,
`@sheetkit/wasm`)에서 Excel(`.xlsx`) 파일을 읽고 쓸 수 있는 라이브러리입니다.

English documentation is available in [README.md].

SheetKit은 유의적 버전 규칙(SemVer)을 따릅니다. v0.5.1에서 업그레이드하려면
[1.0 마이그레이션 가이드]를, 1.0에서 업그레이드하려면
[1.1 마이그레이션 가이드]와 [1.3 마이그레이션 가이드]를 차례로 확인하세요.

[README.md]: https://github.com/Nebu1eto/sheetkit/blob/main/README.md
[1.0 마이그레이션 가이드]: https://sheetkit.dev/ko/guide/migration-v1
[1.1 마이그레이션 가이드]: https://sheetkit.dev/ko/guide/migration-v1-1
[1.3 마이그레이션 가이드]: https://sheetkit.dev/ko/guide/migration-v1-3


주요 기능
---------

SheetKit은 주요 SpreadsheetML 작업과 워크북 기능을 지원합니다.

 -  `.xlsx` 파일 읽기 및 쓰기
 -  Rust 코어, napi-rs 기반 Node.js 바인딩(Deno 및 Bun 호환), 브라우저용
    WebAssembly 빌드
 -  셀 작업(문자열, 숫자, 불리언, 날짜, 수식)
 -  시트 관리(생성, 삭제, 이름 변경, 복사, 활성 시트 설정)
 -  행 및 열 작업(삽입, 삭제, 크기 조정, 숨기기, 아웃라인)
 -  스타일 시스템(글꼴, 채우기, 테두리, 정렬, 숫자 서식, 보호)
 -  3D를 포함한 57가지 차트 유형
 -  11가지 이미지 형식(PNG, JPEG, GIF, BMP, ICO, TIFF, SVG, EMF, EMZ, WMF, WMZ)
 -  조건부 서식(17가지 규칙 유형)
 -  데이터 유효성 검사, 메모, 자동 필터
 -  수식 계산(480개 함수)
 -  대용량 데이터 처리를 위한 스트리밍 라이터 및 리더
 -  셀 병합, 하이퍼링크, 틀 고정 및 분할
 -  페이지 레이아웃 및 인쇄 설정
 -  문서 속성, 워크북 및 시트 보호
 -  피벗 테이블
 -  정의된 이름(명명된 범위)


빠른 시작
---------

Rust에서 새 워크북을 만들고 셀에 값을 기록하는 예제입니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".into()))?;
    wb.set_cell_value("Sheet1", "B1", CellValue::Number(42.0))?;
    wb.save("output.xlsx")?;
    Ok(())
}
~~~~

TypeScript에서 `@sheetkit/node`로 같은 워크북을 만드는 예제입니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Hello");
wb.setCellValue("Sheet1", "B1", 42);
await wb.save("output.xlsx");
~~~~


설치
----

Rust에서는 `cargo add` 명령으로 설치하는 방법을 권장합니다.

~~~~ bash
cargo add sheetkit
~~~~

직접 지정하려면 `Cargo.toml`에 `sheetkit`을 추가하세요.

~~~~ toml
[dependencies]
sheetkit = "1.2.0"
~~~~

자세한 정보는 [crates.io]에서 확인할 수 있습니다.

Node.js 환경에서는 사용하는 패키지 매니저로 `@sheetkit/node`를
설치하세요(Node.js 24 이상 필요).

~~~~ bash
# npm
npm install @sheetkit/node

# yarn
yarn add @sheetkit/node

# pnpm
pnpm add @sheetkit/node
~~~~

패키지 상세 정보는 [npm]에서 확인할 수 있습니다.

브라우저와 Web Worker 환경에서는 WebAssembly 기반으로 동일한 API를 실행하는
`@sheetkit/browser`를 설치하세요.

~~~~ bash
npm install @sheetkit/browser
~~~~

설정과 번들러 구성 방법은 [브라우저 가이드]를 참고하세요.

[crates.io]: https://crates.io/crates/sheetkit
[npm]: https://www.npmjs.com/package/@sheetkit/node
[브라우저 가이드]: https://sheetkit.dev/ko/guide/browser

### Deno / Bun

SheetKit의 Node.js 바인딩은 [napi-rs]로 구현되어 있어 Node-API를 지원하는 다른
JavaScript 런타임에서도 실행됩니다.

 -  **Deno**: [`--allow-ffi`] 권한 플래그를 지정하면 napi-rs 네이티브 애드온을
    사용할 수 있습니다.
 -  **Bun**: Node-API를 기본 지원하므로 대부분의 napi-rs 모듈이
    [별도 설정 없이 동작합니다].

[napi-rs]: https://napi.rs/
[`--allow-ffi`]: https://docs.deno.com/runtime/fundamentals/security/#ffi-(foreign-function-interface)
[별도 설정 없이 동작합니다]: https://bun.com/docs/runtime/node-api


문서
----

**[문서 사이트]** | [English]

문서 소스 파일은 [`docs/ko/`] 디렉터리에 있습니다.

[문서 사이트]: https://sheetkit.dev/ko/
[English]: https://sheetkit.dev/
[`docs/ko/`]: https://github.com/Nebu1eto/sheetkit/tree/main/docs/ko


감사의 글
---------

SheetKit은 Go 기반 Excel 라이브러리인 [Excelize]에서 영감을 받아
구현되었습니다. Excelize 메인테이너와 기여자들의 노고에 감사드립니다.

[Excelize]: https://github.com/qax-os/excelize


라이선스
--------

MIT OR Apache-2.0
