행과 열 작업
============

워크시트에서 행과 열을 삽입, 삭제, 복제하고 스타일을 적용하거나 데이터를
순회하는 API를 설명합니다.


행 작업
-------

모든 행 번호는 1부터 시작합니다.

### `insert_rows(sheet, start_row, count)` / `insertRows(sheet, startRow, count)`

`start_row` 위치부터 빈 행을 `count`개 삽입하고, 해당 행과 그 아래의 기존 행을
아래로 이동합니다. 이동한 행의 셀 참조는 자동으로 갱신됩니다. 메모가 마지막
행을 벗어나게 되면 워크북을 변경하지 않고 오류를 반환합니다.

**Rust:**

~~~~ rust
wb.insert_rows("Sheet1", 3, 2)?; // 3행부터 빈 행 2개 삽입
~~~~

**TypeScript:**

~~~~ typescript
wb.insertRows("Sheet1", 3, 2);
~~~~

### `remove_row(sheet, row)` / `removeRow(sheet, row)`

단일 행을 삭제하고 아래쪽 행을 한 칸씩 위로 이동합니다. 삭제된 행을 가리키는
수식 참조는 `#REF!`로 바뀌며, 해당 행을 포함하던 범위는 축소됩니다. 셀 병합,
데이터 유효성 검사, 조건부 서식, 하이퍼링크, 메모, 페이지 나누기도 같은
방식으로 축소되거나 제거됩니다. 테이블의 머리글 행, 요약 행, 또는 마지막 데이터
행을 삭제하면 워크북을 변경하지 않고 오류를 반환합니다.

**Rust:**

~~~~ rust
wb.remove_row("Sheet1", 5)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeRow("Sheet1", 5);
~~~~

### `duplicate_row(sheet, row)` / `duplicateRow(sheet, row)`

지정한 행을 복사해 원본 행 바로 아래에 삽입하고, 그 아래에 있던 기존 행을
아래로 이동합니다. 복사된 행의 공유 수식은 일반 수식으로 기록됩니다.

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
let style_id = wb.add_style(&style)?;
wb.set_row_style("Sheet1", 1, style_id)?;
let current: u32 = wb.get_row_style("Sheet1", 1)?;
~~~~

**TypeScript:**

~~~~ typescript
const styleId = wb.addStyle(style);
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
오른쪽으로 이동합니다. 셀 참조는 자동으로 갱신됩니다. 메모가 마지막 열을
벗어나게 되면 워크북을 변경하지 않고 오류를 반환합니다.

**Rust:**

~~~~ rust
wb.insert_cols("Sheet1", "B", 3)?; // B열부터 빈 열 3개 삽입
~~~~

**TypeScript:**

~~~~ typescript
wb.insertCols("Sheet1", "B", 3);
~~~~

### `remove_col(sheet, col)` / `removeCol(sheet, col)`

단일 열을 삭제하고 오른쪽 열을 한 칸씩 왼쪽으로 이동합니다. `remove_row`와
마찬가지로 삭제된 열을 가리키는 수식 참조는 `#REF!`로 바뀌며, 해당 열을
포함하던 범위는 축소됩니다. 테이블 내부의 열을 삭제하면 테이블에서도 해당 열이
제거되며, 테이블의 마지막 열을 삭제하면 워크북을 변경하지 않고 오류를
반환합니다.

**Rust:**

~~~~ rust
wb.remove_col("Sheet1", "D")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeCol("Sheet1", "D");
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
