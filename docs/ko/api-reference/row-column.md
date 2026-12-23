행과 열 작업
============

워크시트에서 행과 열을 삽입, 삭제, 복제하고 스타일을 적용하거나 데이터를
순회하는 API를 설명합니다.


행 작업
-------

모든 행 번호는 1부터 시작합니다.

### `insert_rows(sheet, start_row, count)` / `insertRows(sheet, startRow, count)`

`start_row` 위치부터 빈 행을 `count`개 삽입하고, 해당 행과 그 아래의 기존 행을
아래로 이동합니다. 이동한 셀을 가리키는 참조는 모든 시트에서 함께 이동합니다.
자세한 내용은 [행과 열 편집 시 갱신되는 항목](#행과-열-편집-시-갱신되는-항목)을
참고하세요. 셀이나 메모, 또는 테이블, 병합 범위, 필터, 규칙, 인쇄 영역의 일부가
마지막 행을 벗어나게 되면 워크북을 변경하지 않고 오류를 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::open("report.xlsx")?;
wb.insert_rows("Sheet1", 3, 2)?; // 3행부터 빈 행 2개 삽입
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx");
wb.insertRows("Sheet1", 3, 2);
~~~~

### `remove_row(sheet, row)` / `removeRow(sheet, row)`

단일 행을 삭제하고 아래쪽 행을 한 칸씩 위로 이동합니다.
[`remove_rows`](#remove-rows-sheet-start-row-count-removerows-sheet-startrow-count)를
개수 1로 호출한 것과 같습니다.

**Rust:**

~~~~ rust
wb.remove_row("Sheet1", 5)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeRow("Sheet1", 5);
~~~~

### `remove_rows(sheet, start_row, count)` / `removeRows(sheet, startRow, count)`

`start_row`부터 `count`개 행을 삭제하고 아래쪽 행을 위로 이동합니다. 삭제된
행을 가리키는 수식 참조는 `#REF!`로 바뀌며, 삭제된 행을 일부 포함하던 범위는
축소됩니다. 셀 병합, 데이터 유효성 검사, 조건부 서식, 하이퍼링크, 스파크라인,
메모, 페이지 나누기도 같은 방식으로 축소되고, 삭제된 행에만 걸쳐 있던 항목은
제거됩니다.

 -  마지막 행을 넘어가는 부분은 무시하며, 개수가 `0`이면 아무것도 변경하지
    않습니다. `start_row`가 `0`이면 `InvalidRowNumber`를 반환합니다.
 -  테이블의 머리글 행, 요약 행, 또는 데이터 행 전체를 삭제하면 워크북을
    변경하지 않고 오류를 반환합니다.
 -  한 번의 호출로 `remove_row`를 반복 호출한 것과 같은 결과를 얻으며 훨씬
    빠릅니다.

**Rust:**

~~~~ rust
wb.remove_rows("Sheet1", 5, 10)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeRows("Sheet1", 5, 10);
~~~~

### `duplicate_row(sheet, row)` / `duplicateRow(sheet, row)`

지정한 행을 복사해 원본 행 바로 아래에 삽입하고, 그 아래에 있던 기존 행을
아래로 이동합니다. 시트의 공유 수식은 일반 수식으로 기록됩니다. 데이터 표에
속한 셀을 복사하면 값만 남습니다.

**Rust:**

~~~~ rust
wb.duplicate_row("Sheet1", 2)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.duplicateRow("Sheet1", 2);
~~~~

### `set_row_height` / `get_row_height` (`setRowHeight` / `getRowHeight`)

행 높이를 포인트 단위로 설정하거나 조회합니다. 유효 범위는 `0.0`~`409.0`입니다.
명시적으로 설정된 높이가 없으면 Rust에서는 `None`, TypeScript에서는 `null`을
반환합니다.

**Rust:**

~~~~ rust
wb.set_row_height("Sheet1", 1, 30.0)?;
let height: Option<f64> = wb.get_row_height("Sheet1", 1)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setRowHeight("Sheet1", 1, 30.0);
const height: number | null = wb.getRowHeight("Sheet1", 1);
~~~~

### `set_row_visible` / `get_row_visible` (`setRowVisible` / `getRowVisible`)

행의 표시 여부를 설정하거나 조회합니다. 행의 기본값은 표시(`true`)입니다.

**Rust:**

~~~~ rust
wb.set_row_visible("Sheet1", 3, false)?; // 3행 숨기기
let visible: bool = wb.get_row_visible("Sheet1", 3)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setRowVisible("Sheet1", 3, false);
const visible: boolean = wb.getRowVisible("Sheet1", 3);
~~~~

### `set_row_outline_level` / `get_row_outline_level` (`setRowOutlineLevel` / `getRowOutlineLevel`)

행의 아웃라인(그룹) 수준을 설정하거나 조회합니다. 유효 범위는 `0`~`7`이며,
설정되지 않은 경우 `0`을 반환합니다.

**Rust:**

~~~~ rust
wb.set_row_outline_level("Sheet1", 5, 1)?;
let level: u8 = wb.get_row_outline_level("Sheet1", 5)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setRowOutlineLevel("Sheet1", 5, 1);
const level: number = wb.getRowOutlineLevel("Sheet1", 5);
~~~~

### `set_row_style` / `get_row_style` (`setRowStyle` / `getRowStyle`)

행 전체에 스타일 ID를 적용하거나 현재 행 스타일 ID를 조회합니다(설정되지 않은
경우 `0` 반환).

**Rust:**

~~~~ rust
use sheetkit::{NumFmtStyle, Style};

let style_id = wb.add_style(&Style {
    num_fmt: Some(NumFmtStyle::Builtin(9)), // 0%
    ..Default::default()
})?;
wb.set_row_style("Sheet1", 1, style_id)?;
let current: u32 = wb.get_row_style("Sheet1", 1)?;
~~~~

**TypeScript:**

~~~~ typescript
const styleId = wb.addStyle({ numFmtId: 9 }); // 0%
wb.setRowStyle("Sheet1", 1, styleId);
const current: number = wb.getRowStyle("Sheet1", 1);
~~~~


열 작업
-------

열은 문자열 이름(예: `"A"`, `"B"`, `"AA"`)으로 지정합니다.

### `set_col_width` / `get_col_width` (`setColWidth` / `getColWidth`)

열 너비를 문자 단위로 설정하거나 조회합니다. 유효 범위는 `0.0`~`255.0`입니다.
명시적으로 설정된 너비가 없으면 Rust에서는 `None`, TypeScript에서는 `null`을
반환합니다.

**Rust:**

~~~~ rust
wb.set_col_width("Sheet1", "B", 20.0)?;
let width: Option<f64> = wb.get_col_width("Sheet1", "B")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setColWidth("Sheet1", "B", 20.0);
const width: number | null = wb.getColWidth("Sheet1", "B");
~~~~

### `set_col_visible` / `get_col_visible` (`setColVisible` / `getColVisible`)

열의 표시 여부를 설정하거나 조회합니다. 열의 기본값은 표시(`true`)입니다.

**Rust:**

~~~~ rust
wb.set_col_visible("Sheet1", "C", false)?;
let visible: bool = wb.get_col_visible("Sheet1", "C")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setColVisible("Sheet1", "C", false);
const visible: boolean = wb.getColVisible("Sheet1", "C");
~~~~

### `insert_cols(sheet, col, count)` / `insertCols(sheet, col, count)`

`col` 위치부터 빈 열을 `count`개 삽입하고, 해당 열과 오른쪽의 기존 열을
오른쪽으로 이동합니다. 이동한 셀을 가리키는 참조는 모든 시트에서 함께
이동합니다. 셀이나 메모, 또는 테이블, 병합 범위, 필터, 규칙, 인쇄 영역의 일부가
마지막 열을 벗어나게 되면 워크북을 변경하지 않고 오류를 반환합니다.

**Rust:**

~~~~ rust
wb.insert_cols("Sheet1", "B", 3)?; // B열부터 빈 열 3개 삽입
~~~~

**TypeScript:**

~~~~ typescript
wb.insertCols("Sheet1", "B", 3);
~~~~

### `remove_col(sheet, col)` / `removeCol(sheet, col)`

단일 열을 삭제하고 오른쪽 열을 한 칸씩 왼쪽으로 이동합니다. `remove_cols`를
개수 1로 호출한 것과 같습니다.

**Rust:**

~~~~ rust
wb.remove_col("Sheet1", "D")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeCol("Sheet1", "D");
~~~~

### `remove_cols(sheet, col, count)` / `removeCols(sheet, col, count)`

`col`부터 `count`개 열을 삭제하고 오른쪽 열을 왼쪽으로 이동합니다. 참조는
`remove_rows`와 같은 방식으로 바뀝니다. 마지막 열을 넘어가는 부분은 무시하며,
개수가 `0`이면 아무것도 변경하지 않습니다. 테이블에 속한 열을 삭제하면
테이블에서도 해당 열이 제거되고, 테이블의 모든 열을 삭제하면 워크북을 변경하지
않고 오류를 반환합니다.

**Rust:**

~~~~ rust
wb.remove_cols("Sheet1", "C", 2)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeCols("Sheet1", "C", 2);
~~~~

### `set_col_outline_level` / `get_col_outline_level` (`setColOutlineLevel` / `getColOutlineLevel`)

열의 아웃라인(그룹) 수준을 설정하거나 조회합니다. 유효 범위는 `0`~`7`이며,
설정되지 않은 경우 `0`을 반환합니다.

**Rust:**

~~~~ rust
wb.set_col_outline_level("Sheet1", "B", 2)?;
let level: u8 = wb.get_col_outline_level("Sheet1", "B")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setColOutlineLevel("Sheet1", "B", 2);
const level: number = wb.getColOutlineLevel("Sheet1", "B");
~~~~

### `set_col_style` / `get_col_style` (`setColStyle` / `getColStyle`)

열 전체에 스타일 ID를 적용하거나 현재 열 스타일 ID를 조회합니다(설정되지 않은
경우 `0` 반환).

**Rust:**

~~~~ rust
wb.set_col_style("Sheet1", "A", style_id)?;
let current: u32 = wb.get_col_style("Sheet1", "A")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setColStyle("Sheet1", "A", styleId);
const current: number = wb.getColStyle("Sheet1", "A");
~~~~


행과 열 편집 시 갱신되는 항목
-----------------------------

행이나 열을 삽입, 삭제, 복제하면 워크북에서 셀을 가리키는 모든 곳이 함께
이동합니다. 대상은 수식, 정의된 이름, 셀 병합, 데이터 유효성 검사, 조건부 서식,
하이퍼링크, 메모, 스레드 댓글, 테이블, 필터, 정렬 상태, 차트, 스파크라인,
드로잉, 양식 컨트롤과 연결된 셀, 페이지 나누기, 보호된 범위, 시나리오,
보기입니다. 규칙은 다음과 같습니다.

 -  마지막 행이나 열에서 끝나는 범위는 그 끝을 유지합니다. 예를 들어
    `SUM(A2:A1048576)` 위에 행을 하나 삽입하면 `SUM(A3:A1048576)`이 됩니다.
 -  그 밖의 저장된 범위가 잘리게 되는 삽입은 실패합니다. 테이블, 병합 범위,
    필터, 데이터 유효성 검사, 조건부 서식, 보호된 범위, 링크, 인쇄 영역, 인쇄
    제목이 해당합니다. 이미 가장자리에서 끝나는 범위라도 네 가지 경우에는
    삽입이 실패합니다. 마지막 열이 `XFD`인 테이블, `XFD`에 조건이 있는 필터,
    요약 행이 마지막 행에 있는 테이블, 셀 하나만 남게 되는 병합 범위입니다.
    수식, 정의된 이름, 차트, 스파크라인의 범위는 실패하지 않고 가장자리에서
    잘립니다.
 -  시트 범위를 벗어난 단일 셀 수식 참조는 `#REF!`가 됩니다. 선택 영역, 고정된
    틀, 보기의 첫 번째 표시 셀, 링크 대상, 드로잉은 시트 가장자리에 머무릅니다.
 -  `other.xlsx#Sheet1!A5`처럼 다른 파일을 가리키는 링크 뒤의 텍스트는 바뀌지
    않습니다.
 -  드로잉은 저장된 설정을 따릅니다. 셀과 함께 이동하고 크기를
    조정하거나(기본값), 이동만 하거나, 둘 다 하지 않습니다.
 -  편집한 시트의 공유 수식과, 다른 시트에서 편집한 시트를 참조하는 공유 수식은
    일반 수식으로 기록됩니다.
 -  피벗 테이블과 일부 차트 참조는 갱신되지 않습니다.
    [알려진 제한 사항](../guide/known-limitations.md#구조-편집)을 참고하세요.
 -  `sheet_rows` / `sheetRows`를 지정해 연 워크북이나 `StreamWriter`로 만든
    시트가 있는 워크북에서는 이러한 편집이 `InvalidArgument` 오류로 거부됩니다.

편집이 실패하면 아무것도 변경되지 않습니다.


행과 열 반복자
--------------

한 번의 호출로 데이터가 있는 모든 행 또는 열을 조회합니다. 빈 행과 빈 열은
결과에서 제외됩니다.

### `get_rows(sheet)` / `getRows(sheet, options?)`

셀이 하나 이상 들어 있는 모든 행을 반환합니다. 희소 반환 방식이므로 빈 행은
제외됩니다.

**Rust:**

~~~~ rust
let rows = wb.get_rows("Sheet1")?;
// Vec<(row_number: u32, cells: Vec<(col_number: u32, CellValue)>)> (1부터 시작하는 열 번호)
for (row_num, cells) in &rows {
    for (col_num, value) in cells {
        println!("Row {row_num}, Col {col_num}: {value}");
    }
}
~~~~

**TypeScript:**

~~~~ typescript
const rows = wb.getRows("Sheet1");
// JsRowData[]
for (const row of rows) {
    console.log(`Row ${row.row}:`);
    for (const cell of row.cells) {
        console.log(`  ${cell.column}: ${cell.value} (${cell.valueType})`);
    }
}
~~~~

### `get_cols(sheet)` / `getCols(sheet, options?)`

데이터가 있는 모든 열을 행 데이터의 열 기준 전치 형태로 반환합니다. 희소 반환
방식이므로 빈 열은 제외됩니다.

**Rust:**

~~~~ rust
let cols = wb.get_cols("Sheet1")?;
// Vec<(column_name: String, cells: Vec<(row_number: u32, CellValue)>)>
for (col_name, cells) in &cols {
    for (row_num, value) in cells {
        println!("Col {col_name}, Row {row_num}: {value}");
    }
}
~~~~

**TypeScript:**

~~~~ typescript
const cols = wb.getCols("Sheet1");
// JsColData[]
for (const col of cols) {
    console.log(`Column ${col.column}:`);
    for (const cell of col.cells) {
        console.log(`  Row ${cell.row}: ${cell.value} (${cell.valueType})`);
    }
}
~~~~

### TypeScript 셀 타입

행과 열 반복자는 타입이 지정된 셀 항목을 담은 `JsRowData`와 `JsColData` 구조를
반환합니다.

~~~~ typescript
interface JsRowData {
    row: number;            // 1부터 시작하는 행 번호
    cells: JsRowCell[];
}

interface JsRowCell {
    column: string;         // 열 이름 (예: "A", "B", "AA")
    valueType: string;      // "string" | "number" | "boolean" | "date" | "empty" | "error" | "formula"
    value?: string;         // 문자열, 오류, 수식(표현식) 셀의 텍스트
    numberValue?: number;   // 숫자 셀 값 또는 날짜 셀의 Excel 시리얼 번호
    boolValue?: boolean;    // 불리언 셀 값
    formula?: FormulaValue; // 수식 셀의 표현식과 캐시된 결과
}

interface JsColData {
    column: string;         // 열 이름 (예: "A", "B", "AA")
    cells: JsColCell[];
}

interface JsColCell {
    row: number;            // 1부터 시작하는 행 번호
    valueType: string;      // JsRowCell과 동일한 타입
    value?: string;         // 문자열, 오류, 수식(표현식) 셀의 텍스트; getCols에서는 ISO 날짜 문자열 포함
    numberValue?: number;   // 숫자 셀 값 또는 날짜 셀의 Excel 시리얼 번호
    boolValue?: boolean;    // 불리언 셀 값
    formula?: FormulaValue; // 수식 셀의 표현식과 캐시된 결과
}
~~~~

일반 날짜 셀의 경우 `getCols`와 `openSheetReader`는 `numberValue`에 시리얼
번호를 담아 반환하고 네이티브 ISO 변환에 성공한 경우에만 `value`를 설정합니다.
`getRows`와 `getRowsIterator`는 숫자, 불리언, 날짜 셀에 `value`를 설정하지
않으며, 일반 날짜 셀에서도 서식 문자열 없이 `numberValue`만 반환합니다.

시트에 수식 셀이 있으면 `getRows`와 `getRowsIterator`는 `formula` 객체를 행
버퍼와 함께 `limits.maxOutputBytes` 제한에 합산해 계산합니다.
