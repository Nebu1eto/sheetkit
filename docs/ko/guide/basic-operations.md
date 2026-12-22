기본 작업
=========

이 가이드에서는 SheetKit 설치, 워크북 열기와 저장, 시트 관리, 셀 값 읽기와
쓰기, 행과 열 조작 방법을 다룹니다.


설치
----

사용하는 런타임에 맞는 패키지를 설치합니다.

### Rust

`cargo add` 명령으로 `sheetkit`을 추가하거나 `Cargo.toml`에 직접 선언합니다.

~~~~ bash
cargo add sheetkit
~~~~

~~~~ toml
[dependencies]
sheetkit = "1.2.0"
~~~~

### Node.js

npm, yarn, pnpm 중 하나를 사용해 Node.js 패키지를 설치합니다.

~~~~ bash
npm install @sheetkit/node
~~~~

`@sheetkit/node`는 Node.js 24 이상에서 지원되는 OS와 아키텍처에 대해 사전
빌드된 네이티브 바이너리를 배포합니다. 미지원 환경에서 소스 빌드를 해야 할 때만
Rust 툴체인(`rustc`, `cargo`)이 필요합니다.

### 브라우저(WebAssembly)

웹 페이지와 모듈 Web Worker에서 WebAssembly 기반으로 SheetKit을 실행하려면
`@sheetkit/browser`를 설치합니다.

~~~~ bash
npm install @sheetkit/browser
~~~~

번들러 설정과 Worker 예제는 [브라우저와 Web Worker 가이드](./browser.md)에서
확인할 수 있습니다.


빠른 시작
---------

다음 예제는 새 워크북을 만들고 셀 값을 쓰고 읽은 뒤 파일로 저장하고 다시 엽니다.

### Rust

셀 값은 `CellValue`로 감싸 전달하고 오류는 `?` 연산자로 전파합니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    // 새 워크북 생성 (기본적으로 "Sheet1" 포함)
    let mut wb = Workbook::new();

    // 셀 값 쓰기
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Name".into()))?;
    wb.set_cell_value("Sheet1", "B1", CellValue::String("Age".into()))?;
    wb.set_cell_value("Sheet1", "A2", CellValue::String("Alice".into()))?;
    wb.set_cell_value("Sheet1", "B2", CellValue::Number(30.0))?;

    // 셀 값 읽기
    let val = wb.get_cell_value("Sheet1", "A1")?;
    println!("A1 = {:?}", val);

    // 디스크에 저장
    wb.save("output.xlsx")?;

    // 기존 파일 열기
    let wb2 = Workbook::open("output.xlsx")?;
    println!("Sheets: {:?}", wb2.sheet_names());

    Ok(())
}
~~~~

### TypeScript

JavaScript 기본 값을 그대로 전달하고, `wb.save`와 `Workbook.open` 같은 비동기
I/O 메서드에는 `await`를 사용합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// 새 워크북 생성 (기본적으로 "Sheet1" 포함)
const wb = new Workbook();

// 셀 값 쓰기
wb.setCellValue('Sheet1', 'A1', 'Name');
wb.setCellValue('Sheet1', 'B1', 'Age');
wb.setCellValue('Sheet1', 'A2', 'Alice');
wb.setCellValue('Sheet1', 'B2', 30);

// 셀 값 읽기
const val = wb.getCellValue('Sheet1', 'A1');
console.log('A1 =', val);

// 디스크에 저장
await wb.save('output.xlsx');

// 기존 파일 열기
const wb2 = await Workbook.open('output.xlsx');
console.log('Sheets:', wb2.sheetNames);
~~~~


워크북 I/O
----------

`Workbook` 메서드로 빈 워크북을 생성하고, 기존 파일을 열며, 변경 사항을
저장하고 시트 이름 목록을 조회합니다.

### Rust

`Workbook::new`는 `"Sheet1"` 하나가 포함된 빈 워크북을 만들고,
`Workbook::open`은 디스크에 있는 `.xlsx` 파일을 엽니다.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    // "Sheet1"이 포함된 빈 워크북 생성
    let mut wb = Workbook::new();

    // 파일로 저장
    wb.save("output.xlsx")?;

    // 기존 .xlsx 파일 열기
    let wb2 = Workbook::open("output.xlsx")?;

    // 모든 시트 이름 조회
    let names: Vec<&str> = wb2.sheet_names();
    println!("Sheets: {:?}", names);

    Ok(())
}
~~~~

### TypeScript

`Workbook.open`과 `wb.save`는 Promise를 반환하며, 동기 버전인 `openSync`와
`saveSync`도 사용할 수 있습니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// "Sheet1"이 포함된 빈 워크북 생성
const wb = new Workbook();

// 파일로 저장
await wb.save('output.xlsx');

// 기존 .xlsx 파일 열기
const wb2 = await Workbook.open('output.xlsx');

// 모든 시트 이름 조회
const names: string[] = wb2.sheetNames;
console.log('Sheets:', names);
~~~~

### 메모리 버퍼 I/O

파일 시스템을 거치지 않고 메모리 내 바이트 버퍼로 워크북을 읽고 쓸 수 있습니다.

#### Rust

`save_to_buffer`로 워크북을 바이트 벡터로 직렬화하고
`Workbook::open_from_buffer`로 바이트 슬라이스에서 엽니다.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::new();

    // 버퍼로 저장
    let buf: Vec<u8> = wb.save_to_buffer()?;

    // 버퍼에서 열기
    let wb2 = Workbook::open_from_buffer(&buf)?;
    println!("Sheets: {:?}", wb2.sheet_names());

    Ok(())
}
~~~~

#### TypeScript

비동기 버퍼 입출력에는 `writeBuffer`와 `Workbook.openBuffer`를, 동기 호출에는
`writeBufferSync`와 `Workbook.openBufferSync`를 사용합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 비동기 버퍼 I/O
const buf: Buffer = await wb.writeBuffer();
const wb2 = await Workbook.openBuffer(buf);

// 동기 버퍼 I/O
const bufSync: Buffer = wb.writeBufferSync();
const wb3 = Workbook.openBufferSync(bufSync);
~~~~

### 지원 형식과 VBA 보존

SheetKit은 파일을 열 때 패키지 콘텐츠 타입을 읽어 형식을 자동 감지하고, 저장할
때는 파일 확장자를 기준으로 형식을 결정합니다.

아래 표에서 지원하는 모든 OOXML 워크북 확장자를 확인할 수 있습니다.

| 확장자  | 설명                      |
| ------- | ------------------------- |
| `.xlsx` | 표준 스프레드시트(기본값) |
| `.xlsm` | 매크로 사용 스프레드시트  |
| `.xltx` | 서식 파일                 |
| `.xltm` | 매크로 사용 서식 파일     |
| `.xlam` | 매크로 사용 추가 기능     |

#### Rust

`wb.format()`으로 현재 형식을 조회하거나, 버퍼로 저장하기 전에
`wb.set_format`으로 형식을 명시할 수 있습니다.

~~~~ rust
use sheetkit::{Workbook, WorkbookFormat};

fn main() -> sheetkit::Result<()> {
    // 열 때 형식을 자동으로 감지
    let wb = Workbook::open("macros.xlsm")?;
    assert_eq!(wb.format(), WorkbookFormat::Xlsm);

    // 저장 시 확장자에서 형식을 유추
    let wb2 = Workbook::new();
    wb2.save("template.xltx")?;

    // 버퍼 출력용 형식 명시
    let mut wb3 = Workbook::new();
    wb3.set_format(WorkbookFormat::Xlsm);
    let _buf = wb3.save_to_buffer()?;

    Ok(())
}
~~~~

#### TypeScript

`"xlsx"`, `"xlsm"` 같은 소문자 문자열로 `wb.format`을 읽거나 지정합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// 열 때 형식을 자동으로 감지
const wb = await Workbook.open('macros.xlsm');
console.log(wb.format); // "xlsm"

// 저장 시 확장자에서 형식을 유추
const wb2 = new Workbook();
await wb2.save('template.xltx');

// 버퍼 출력용 형식 명시
const wb3 = new Workbook();
wb3.format = 'xlsm';
const buf = await wb3.writeBuffer();
~~~~

매크로 사용 파일(`.xlsm`, `.xltm`)을 열어 편집하고 다시 저장하면 VBA 프로젝트가
자동으로 유지됩니다. SheetKit이 VBA 바이너리 파트를 메모리에 보관했다가 저장 시
그대로 기록합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('with_macros.xlsm');
wb.setCellValue('Sheet1', 'A1', 'Updated');
await wb.save('with_macros.xlsm');
~~~~

열기, 저장, 버퍼 옵션 전체 목록은
[Workbook API 레퍼런스](../api-reference/workbook.md)를 참고하세요.


시트 관리
---------

시트 이름으로 새 시트를 만들고 삭제하거나, 이름을 바꾸고 복사하며 활성 시트를
전환합니다. 시트 이름을 바꾸면 그 시트를 가리키는 모든 참조가 갱신되고, 시트를
삭제하면 참조가 `#REF!`로 바뀝니다.

### Rust

시트 인덱스는 0부터 시작합니다. 대상 시트가 없거나 새 시트 이름이 규칙에 맞지
않으면 오류를 반환합니다. 차트, 대화 상자, 매크로 시트도 목록에 나오지만, 이
시트의 셀을 읽거나 편집하면 오류가 발생합니다.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // 새 시트 생성 (0부터 시작하는 인덱스 반환)
    let _sales_idx: usize = wb.new_sheet("Sales")?;

    // 시트 삭제
    wb.delete_sheet("Sales")?;

    // 시트 이름 변경
    wb.set_sheet_name("Sheet1", "Main")?;

    // 시트 복사 (새 시트의 0부터 시작하는 인덱스 반환)
    let _copy_idx: usize = wb.copy_sheet("Main", "Main_Copy")?;

    // 시트 인덱스 조회 (없으면 None)
    let _idx: Option<usize> = wb.get_sheet_index("Main");

    // 활성 시트 조회 및 설정
    let active: &str = wb.get_active_sheet();
    println!("Active sheet: {active}");
    wb.set_active_sheet("Main")?;

    Ok(())
}
~~~~

### TypeScript

`getSheetIndex`는 일치하는 시트 이름이 없으면 `null`을 반환합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 새 시트 생성 (0부터 시작하는 인덱스 반환)
const salesIdx: number = wb.newSheet('Sales');

// 시트 삭제
wb.deleteSheet('Sales');

// 시트 이름 변경
wb.setSheetName('Sheet1', 'Main');

// 시트 복사 (새 시트의 0부터 시작하는 인덱스 반환)
const copyIdx: number = wb.copySheet('Main', 'Main_Copy');

// 시트 인덱스 조회 (없으면 null)
const sheetIdx: number | null = wb.getSheetIndex('Main');

// 활성 시트 조회 및 설정
const active: string = wb.getActiveSheet();
console.log('Active sheet:', active);
wb.setActiveSheet('Main');
~~~~

시트 이름 규칙과 유효성 검사 오류는
[Sheet API 레퍼런스](../api-reference/sheet.md)에서 확인할 수 있습니다.


셀 조작
-------

시트 이름과 `"A1"`, `"AA100"` 같은 A1 형식 참조로 개별 셀 값을 읽고 씁니다.

### CellValue 타입

아래 표는 Rust `CellValue` 배리언트와 TypeScript 대응 타입을 정리한 것입니다.

| Rust 배리언트                             | TypeScript 타입                      | 설명                                                 |
| ----------------------------------------- | ------------------------------------ | ---------------------------------------------------- |
| `CellValue::String(String)`               | `string`                             | 문자열 값                                            |
| `CellValue::Number(f64)`                  | `number`                             | `f64`로 저장되는 숫자 값                             |
| `CellValue::Bool(bool)`                   | `boolean`                            | 불리언 값                                            |
| `CellValue::Empty`                        | `null`                               | 빈 셀 또는 지워진 값                                 |
| `CellValue::Date(f64)`                    | `DateValue` / `DateValueInput`       | Excel 날짜 시리얼 번호                               |
| `CellValue::Formula { expr, result }`     | `FormulaValue` / `FormulaValueInput` | 수식 표현식과 선택적 캐시 결과                       |
| `CellValue::Error(String)`                | `string` *(읽기 전용)*               | `#DIV/0!` 같은 오류 값                               |
| `CellValue::RichString(Vec<RichTextRun>)` | `JsRichTextRun[]`                    | 서식 있는 텍스트 run 목록(서식 있는 텍스트 API 사용) |

TypeScript에서는 호출하는 API에 따라 수식 셀의 표현 형태가 달라집니다.

 -  `getCellValue`는 `formula`와 선택적 `result`가 담긴 `FormulaValue` 객체를
    반환합니다.
 -  `getRows`는 수식 셀에 `formula` 필드를 추가합니다.
 -  `SheetData`는 수식 표현식 문자열을 셀 값으로 반환합니다.
 -  `getRowsRaw`는 수식 표현식을 `cellStringValues`에 저장합니다.
 -  쓰기 메서드(`setCellValue`, `setRowValues`, `setSheetData`)는
    `FormulaValueInput`을 받습니다.

### Rust

`CellValue` 배리언트를 직접 생성하거나 `CellValue::from`으로 Rust 기본 타입을
변환합니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // 다양한 타입의 값 설정
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".into()))?;
    wb.set_cell_value("Sheet1", "B1", CellValue::Number(42.0))?;
    wb.set_cell_value("Sheet1", "C1", CellValue::Bool(true))?;
    wb.set_cell_value("Sheet1", "D1", CellValue::Empty)?;

    // From 트레이트 변환 활용
    wb.set_cell_value("Sheet1", "A2", CellValue::from("Text"))?;
    wb.set_cell_value("Sheet1", "B2", CellValue::from(100i32))?;
    wb.set_cell_value("Sheet1", "C2", CellValue::from(3.14))?;

    // 셀 값 읽기
    let val = wb.get_cell_value("Sheet1", "A1")?;
    match val {
        CellValue::String(s) => println!("String: {s}"),
        CellValue::Number(n) => println!("Number: {n}"),
        CellValue::Bool(b) => println!("Bool: {b}"),
        CellValue::Empty => println!("(empty)"),
        _ => {}
    }

    Ok(())
}
~~~~

### TypeScript

`setCellValue`는 전달한 JavaScript 값의 타입으로 셀 타입을 결정하며,
`getCellValue`는
`CellValue`(`string | number | boolean | DateValue | FormulaValue | null`)를
반환합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 값 설정 (전달한 JavaScript 값의 타입에 따라 결정)
wb.setCellValue('Sheet1', 'A1', 'Hello'); // string
wb.setCellValue('Sheet1', 'B1', 42); // number
wb.setCellValue('Sheet1', 'C1', true); // boolean
wb.setCellValue('Sheet1', 'D1', null); // 셀 비우기

// 셀 값 읽기 (string | number | boolean | DateValue | FormulaValue | null)
const val = wb.getCellValue('Sheet1', 'A1');
console.log(val);
~~~~

일괄 셀 쓰기, 날짜 값, 서식이 적용된 표시 값 조회는
[Cell API 레퍼런스](../api-reference/cell.md)를 참고하세요.


행과 열 조작
------------

행과 열 전체를 삽입, 삭제, 크기 조절, 숨김, 순회, 그룹화하고 스타일을 적용할 수
있습니다.

### 행과 열 삽입, 삭제, 크기 설정

행은 1부터 시작하는 행 번호를 사용하고, 열은 `"A"`, `"B"`, `"AA"` 같은 열
문자를 사용합니다.

#### Rust

워크시트의 행 높이, 열 너비, 표시 여부, 행/열 삽입과 삭제를 설정합니다.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // 행 (1부터 시작하는 행 번호)
    wb.insert_rows("Sheet1", 2, 3)?;
    wb.remove_row("Sheet1", 5)?;
    wb.duplicate_row("Sheet1", 1)?;
    wb.set_row_height("Sheet1", 1, 25.0)?;
    let _height: Option<f64> = wb.get_row_height("Sheet1", 1)?;
    wb.set_row_visible("Sheet1", 3, false)?;

    // 열 (문자 기반, 예: "A", "B", "AA")
    wb.set_col_width("Sheet1", "A", 20.0)?;
    let _width: Option<f64> = wb.get_col_width("Sheet1", "A")?;
    wb.set_col_visible("Sheet1", "B", false)?;
    wb.insert_cols("Sheet1", "C", 2)?;
    wb.remove_col("Sheet1", "D")?;

    Ok(())
}
~~~~

#### TypeScript

TypeScript API도 동일한 행과 열 작업을 camelCase 메서드로 제공합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 행 (1부터 시작하는 행 번호)
wb.insertRows('Sheet1', 2, 3);
wb.removeRow('Sheet1', 5);
wb.duplicateRow('Sheet1', 1);
wb.setRowHeight('Sheet1', 1, 25);
const height: number | null = wb.getRowHeight('Sheet1', 1);
wb.setRowVisible('Sheet1', 3, false);

// 열 (문자 기반)
wb.setColWidth('Sheet1', 'A', 20);
const width: number | null = wb.getColWidth('Sheet1', 'A');
wb.setColVisible('Sheet1', 'B', false);
wb.insertCols('Sheet1', 'C', 2);
wb.removeCol('Sheet1', 'D');
~~~~

### 행과 열 반복자

시트에서 데이터가 있는 모든 행 또는 열을 읽어옵니다. 빈 행과 빈 열은
제외됩니다. 대용량 시트를 메모리에 한꺼번에 올리지 않고 제한된 메모리로
읽으려면 [스트리밍 및 성능 가이드](./streaming-and-performance.md)를 참고하세요.

#### Rust

`get_rows`는 1부터 시작하는 열 번호를 포함한
`(row_number, Vec<(col_number, CellValue)>)` 쌍을 반환하고, `get_cols`는
`(col_name, Vec<(row_number, CellValue)>)` 쌍을 반환합니다.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("data.xlsx")?;

    let rows = wb.get_rows("Sheet1")?;
    for (row_num, cells) in &rows {
        for (col_num, value) in cells {
            println!("Row {row_num}, Col {col_num}: {value}");
        }
    }

    let cols = wb.get_cols("Sheet1")?;
    for (col_name, cells) in &cols {
        for (row_num, value) in cells {
            println!("Col {col_name}, Row {row_num}: {value}");
        }
    }

    Ok(())
}
~~~~

#### TypeScript

TypeScript에서 `getRows`는 `row`와 `cells`(각 셀의 `column`, `valueType`,
타입별 값 필드를 포함) 객체를 반환하고, `getCols`는 열 단위로 묶인 객체를
반환합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('data.xlsx');

const rows = wb.getRows('Sheet1');
for (const row of rows) {
  for (const cell of row.cells) {
    console.log(`${cell.column}${row.row}: ${cell.value ?? cell.numberValue ?? cell.boolValue}`);
  }
}

const cols = wb.getCols('Sheet1');
console.log('Populated columns:', cols.length);
~~~~

### 아웃라인 수준과 행/열 스타일

행과 열에 접을 수 있는 아웃라인 수준(`0`~`7`)을 설정하거나, 등록된 스타일 ID를
행 또는 열 전체에 적용할 수 있습니다.

#### Rust

`add_style`로 스타일을 등록한 뒤 반환된 스타일 ID를 `set_row_style`이나
`set_col_style`에 전달합니다.

~~~~ rust
use sheetkit::{FontStyle, Style, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // 아웃라인 수준 (0-7)
    wb.set_row_outline_level("Sheet1", 3, 1)?;
    let _level: u8 = wb.get_row_outline_level("Sheet1", 3)?;

    wb.set_col_outline_level("Sheet1", "B", 2)?;
    let _col_level: u8 = wb.get_col_outline_level("Sheet1", "B")?;

    // 행 및 열 스타일
    let style_id = wb.add_style(&Style {
        font: Some(FontStyle {
            bold: true,
            ..Default::default()
        }),
        ..Default::default()
    })?;
    wb.set_row_style("Sheet1", 1, style_id)?;
    let _row_style: u32 = wb.get_row_style("Sheet1", 1)?;

    wb.set_col_style("Sheet1", "A", style_id)?;
    let _col_style: u32 = wb.get_col_style("Sheet1", "A")?;

    Ok(())
}
~~~~

#### TypeScript

아웃라인 수준이 설정되지 않은 경우 `getRowOutlineLevel`과
`getColOutlineLevel`은 `0`을 반환하고, 기본 스타일인 경우 `getRowStyle`과
`getColStyle`은 `0`을 반환합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 아웃라인 수준 (0-7)
wb.setRowOutlineLevel('Sheet1', 3, 1);
const level: number = wb.getRowOutlineLevel('Sheet1', 3);

wb.setColOutlineLevel('Sheet1', 'B', 2);
const colLevel: number = wb.getColOutlineLevel('Sheet1', 'B');

// 행 및 열 스타일
const styleId = wb.addStyle({ font: { bold: true } });
wb.setRowStyle('Sheet1', 1, styleId);
const rowStyle: number = wb.getRowStyle('Sheet1', 1);

wb.setColStyle('Sheet1', 'A', styleId);
const colStyle: number = wb.getColStyle('Sheet1', 'A');
~~~~

행, 열, 반복자 전체 메서드는
[Row & Column API 레퍼런스](../api-reference/row-column.md)를 참고하세요.
