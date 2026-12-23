스트리밍과 대량 데이터 전송
===========================

`StreamWriter`, `SheetStreamReader`, 바이너리 버퍼 전송 API를 사용해 제한된
메모리 안에서 대용량 워크시트를 읽고 쓸 수 있습니다.


StreamWriter
------------

`StreamWriter`는 모든 행을 메모리에 올리지 않고 대용량 시트를 쓰는 순방향 전용
스트리밍 API입니다.

 -  `write_row` 또는 `writeRow`를 호출할 때마다 행을 인라인 문자열 기반 XML로
    직렬화하고, `BufWriter`를 거쳐 `tempfile::tempfile()`로 생성한 익명 임시
    파일에 기록합니다.
 -  메모리에는 현재 처리 중인 행 버퍼와 시트 메타데이터(열 설정, 틀 고정, 병합
    범위)만 유지합니다.
 -  워크북에 적용하지 않은 라이터를 해제하면 임시 파일이 닫히고 삭제됩니다.
 -  Unix에서는 지원되는 경우 디렉터리 항목 없이 익명 파일을 만들고, 그렇지
    않으면 이름으로 생성한 뒤 즉시 연결을 해제(unlink)합니다. Windows에서는
    핸들이 닫힐 때 삭제되도록 표시합니다.
 -  `apply_stream_writer` 또는 `applyStreamWriter`를 호출하면 버퍼를 플러시하고
    파일 핸들을 워크북으로 넘기며, 이후 저장할 때마다 전체 시트를 메모리에
    적재하지 않고 기록된 행 바이트를 ZIP 아카이브로 복사합니다.

행은 반드시 1부터 시작하는 오름차순으로 써야 합니다. 스트리밍 시트는 인라인
문자열을 사용하므로 shared string 테이블(SST) 인덱스를 다시 매핑하지 않습니다.
`apply_stream_writer` 또는 `applyStreamWriter` 이후에는 스트리밍된 시트의 셀
값을 직접 읽을 수 없으며, 데이터를 읽으려면 워크북을 저장한 뒤 다시 열어야
합니다.

`apply_stream_writer`와 `applyStreamWriter`는 스타일시트에 아직 등록되지 않은
셀, 행, 열 스타일 ID도 받아들이므로, 스트리밍 이후에 `add_style` 또는
`addStyle`로 스타일을 등록할 수 있습니다. 모든 저장 메서드(`save`,
`save_to_buffer`, 비밀번호 저장, Node.js 동기/비동기 저장)는 출력을 쓰기 전에
스타일 ID를 검사합니다. 스트리밍된 셀, 행, 열 중 하나라도 워크북 스타일시트에
없는 스타일 ID를 참조하면 `StyleNotFound`(`style not found: <id>`, 누락된 ID 중
최댓값 표시) 오류로 실패하며 기존 대상 파일은 변경되지 않습니다. 파일에서
불러온 기존 워크시트의 스타일 인덱스는 검사하지 않고 그대로 다시 씁니다.

### 기본 사용 흐름

스트리밍 시트를 작성하고 워크북에 연결하는 절차는 다음과 같습니다.

1.  워크북에서 `StreamWriter`를 생성합니다.
2.  행을 쓰기 전에 열 너비, 열 스타일, 열 표시 여부, 열 아웃라인 수준, 틀
    고정을 설정합니다.
3.  1부터 시작하는 오름차순 행 번호로 데이터를 씁니다.
4.  라이터를 워크북에 적용하고 저장합니다.

다음 Rust 예제는 스트리밍 시트를 만들고 열 너비를 설정한 뒤 1,000개 행을 기록해
저장합니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("LargeSheet")?;

    // 행을 쓰기 전에 열 너비 설정
    sw.set_col_width(1, 20.0)?;
    sw.set_col_width(2, 15.0)?;

    // 헤더 행 쓰기
    sw.write_row(1, &[
        CellValue::from("Name"),
        CellValue::from("Score"),
    ])?;

    // 오름차순으로 데이터 행 쓰기
    for i in 2..=1000 {
        sw.write_row(i, &[
            CellValue::from(format!("Item {}", i - 1)),
            CellValue::from(i as f64 * 1.5),
        ])?;
    }

    let _sheet_index = wb.apply_stream_writer(sw)?;
    wb.save("large_output.xlsx")?;
    Ok(())
}
~~~~

다음 TypeScript 예제는 Node.js에서 동일한 작업을 수행합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("LargeSheet");

// 행을 쓰기 전에 열 너비 설정
sw.setColWidth(1, 20.0);
sw.setColWidth(2, 15.0);

// 헤더 행 쓰기
sw.writeRow(1, ["Name", "Score"]);

// 오름차순으로 데이터 행 쓰기
for (let i = 2; i <= 1000; i++) {
    sw.writeRow(i, [`Item ${i - 1}`, i * 1.5]);
}

const sheetIndex = wb.applyStreamWriter(sw);
await wb.save("large_output.xlsx");
~~~~

### 라이터 생성과 적용

워크북의 현재 제한 설정으로 라이터를 생성하고, 작성이 끝나면 워크북에
적용합니다.

#### `wb.new_stream_writer(sheet_name)` / `wb.newStreamWriter(sheetName, limits?)`

워크북의 기본 `StreamLimits`를 적용해 새 시트용 `StreamWriter`를 생성합니다.
Rust에서는 `wb.new_stream_writer_with_limits(sheet_name, limits)`로 명시적인
`StreamLimits`를 지정할 수 있습니다. TypeScript에서는 선택적 두 번째 인수로
`limits`를 전달하세요.

#### `wb.apply_stream_writer(writer)` / `wb.applyStreamWriter(writer)`

라이터의 임시 파일 버퍼를 플러시하고 스트리밍 시트를 워크북에 연결한 뒤 0 기반
시트 인덱스를 반환합니다. 이 호출 후 라이터는 소비(consumed) 상태가 되며,
Node.js에서 이후 라이터 메서드를 호출하면 `"StreamWriter already consumed"`
오류가 발생합니다(단, `close()`는 아무 동작도 하지 않습니다).

### StreamWriter 메서드와 멤버

`StreamWriter`는 Rust에서 17개의 공개 메서드를, Node.js의 `JsStreamWriter`는
13개의 멤버를 제공합니다.

| Rust 메서드                                             | TypeScript 멤버                           | 용도                                                         |
| ------------------------------------------------------- | ----------------------------------------- | ------------------------------------------------------------ |
| `StreamWriter::new(sheet_name)`                         | —                                         | 기본 `StreamLimits`로 라이터 생성(첫 쓰기 시 임시 파일 열기) |
| `StreamWriter::try_new(sheet_name)`                     | —                                         | 기본 `StreamLimits`로 라이터 생성 및 즉시 임시 파일 열기     |
| `StreamWriter::new_with_limits(sheet_name, limits)`     | —                                         | 검증된 `StreamLimits`로 라이터 생성                          |
| `StreamWriter::try_new_with_limits(sheet_name, limits)` | —                                         | 검증된 `StreamLimits`로 라이터 생성 및 즉시 임시 파일 열기   |
| `sheet_name()`                                          | `sheetName` (게터)                        | 대상 시트 이름 조회                                          |
| `set_col_width(col, width)`                             | `setColWidth(col, width)`                 | 단일 1 기반 열의 너비 설정(0–255)                            |
| `set_col_width_range(min_col, max_col, width)`          | `setColWidthRange(minCol, maxCol, width)` | 1 기반 열 범위의 너비 설정                                   |
| `set_col_style(col, style_id)`                          | `setColStyle(col, styleId)`               | 1 기반 열의 기본 스타일 ID 설정                              |
| `set_col_visible(col, visible)`                         | `setColVisible(col, visible)`             | 1 기반 열의 표시 여부 설정                                   |
| `set_col_outline_level(col, level)`                     | `setColOutlineLevel(col, level)`          | 1 기반 열의 아웃라인 수준 설정(0–7)                          |
| `set_freeze_panes(top_left_cell)`                       | `setFreezePanes(topLeftCell)`             | 틀 고정 설정(예: `"A2"`)                                     |
| `write_row_with_options(row, values, options)`          | —                                         | `StreamRowOptions`와 함께 행 쓰기                            |
| `write_row(row, values)`                                | `writeRow(row, values)`                   | 1 기반 행 번호에 행 데이터 쓰기                              |
| `write_rows(start_row, rows)`                           | `writeRows(startRow, rows)`               | `start_row`부터 연속된 여러 행 한 번에 쓰기                  |
| `write_row_with_style(row, values, style_id)`           | `writeRowWithStyle(row, values, styleId)` | 모든 셀에 `style_id`를 적용해 행 쓰기                        |
| `add_merge_cell(reference)`                             | `addMergeCell(reference)`                 | 병합 셀 범위 등록(예: `"A1:C1"`)                             |
| `into_streamed_data()`                                  | —                                         | 라이터를 소비하고 `(String, StreamedSheetData)` 반환         |
| —                                                       | `close()`                                 | 적용하지 않은 라이터를 버리고 임시 파일을 즉시 해제          |
| —                                                       | `[Symbol.dispose]()`                      | `using` 선언을 지원하는 `close()` 별칭                       |

#### `StreamWriter::new` / `try_new` / `new_with_limits` / `try_new_with_limits` (Rust 전용)

Rust에서 `Workbook` 외부에서 독립적으로 `StreamWriter`를 생성합니다. `new`와
`new_with_limits`는 첫 행을 쓸 때 임시 파일을 열고, `try_new`와
`try_new_with_limits`는 생성 시 즉시 임시 파일을 열어 파일 생성 실패 시 `Err`를
반환합니다.

#### `sheet_name()` / `sheetName`

라이터를 생성할 때 지정한 시트 이름을 반환합니다.

#### `set_col_width(col, width)` / `setColWidth(col, width)`

1부터 시작하는 단일 열의 너비를 설정합니다. 너비는 `Workbook::set_col_width`와
마찬가지로 `0`에서 `255` 사이여야 하며, 범위를 벗어나면 `ColumnWidthExceeded`
오류를 반환합니다.

#### `set_col_width_range(min_col, max_col, width)` / `setColWidthRange(minCol, maxCol, width)`

1부터 시작하는 열 범위(`min_col..=max_col`)의 너비를 설정합니다. 너비 검증
규칙은 `set_col_width`와 같습니다. 끝 열이 시작 열보다 앞서는 범위는
`InvalidArgument`를 반환합니다. 범위가 겹치면 마지막 호출이 우선합니다. 한 열의
너비, 스타일, 표시 여부, 아웃라인 수준은 하나로 합쳐 기록됩니다.

#### `set_col_style(col, style_id)` / `setColStyle(col, styleId)`

1부터 시작하는 열의 기본 스타일 ID를 설정합니다.

#### `set_col_visible(col, visible)` / `setColVisible(col, visible)`

1부터 시작하는 열의 표시 여부(`true`는 표시, `false`는 숨김)를 설정합니다.

#### `set_col_outline_level(col, level)` / `setColOutlineLevel(col, level)`

1부터 시작하는 열의 아웃라인(그룹화) 수준(`0`–`7`)을 설정합니다.

#### `set_freeze_panes(top_left_cell)` / `setFreezePanes(topLeftCell)`

스트리밍 시트의 틀 고정을 설정합니다. `top_left_cell`은 스크롤 가능한 영역의
왼쪽 위 셀을 지정합니다(예: `"A2"`는 1행 고정, `"B2"`는 1행과 A열 고정).
`"A1"`을 전달하면 `InvalidCellReference` 오류를 반환합니다.

> **중요:** 열 너비, 열 스타일, 열 표시 여부, 열 아웃라인 수준, 틀 고정은
> 반드시 첫 번째 `write_row` 또는 `writeRow` 호출 전에 설정해야 합니다. 행을
> 하나라도 쓴 뒤에 호출하면 오류(`StreamColumnsAfterRows`)가 반환됩니다.

#### `write_row(row, values)` / `writeRow(row, values)`

1부터 시작하는 행 번호에 셀 값 목록을 오름차순으로 씁니다. Node.js에서
`writeRow`, `writeRows`, `writeRowWithStyle`은
`CellValueInput`(`iso?: string | null`이 선택 사항인 `DateValueInput`과
`FormulaValueInput` 포함)을 받으며 `iso: null`도 직접 허용합니다. `Workbook`에
쓸 때와 마찬가지로 값 객체의 자체 속성만 읽습니다.

텍스트는 서식 있는 텍스트의 run과 캐시된 수식 텍스트를 포함해 셀당 32,767
UTF-16 코드 유닛으로 제한됩니다(`CellValueTooLong`). 이 오류가 발생한 뒤에도
writer를 계속 사용할 수 있습니다. `trusted` 워크북에서 만든 writer에는 수식
전체 길이의 제한이 없습니다. 제한은 writer를 만들 때 정해집니다.

`CellValue::Date`(또는 수식의 캐시된 `CellValue::Date`)는 `floor(serial)`이
`1..=2958465`(`1900..=9999`년)이면서 60이 아니고, 가장 가까운 초로 반올림한
시각이 `24:00:00` 미만일 때만 `t="d"`(`YYYY-MM-DDTHH:MM:SS`)로 기록됩니다. 그
밖의 유한한 날짜 시리얼 번호는 `t` 속성 없이 숫자 셀로 기록되며 기존
스타일(`s`)과 수식(`<f>`)을 유지하므로, 날짜 숫자 서식 스타일이 없거나
`DateInterpretation::CellType`으로 열면 숫자 또는 숫자 캐시 수식 결과로
읽힙니다. 유한하지 않은 날짜 시리얼(수식의 캐시된 날짜 결과 포함)은 쓰기 전에
`StreamNonFiniteValue` 오류로 거부됩니다.

#### `write_rows(start_row, rows)` / `writeRows(startRow, rows)`

`start_row`부터 시작해 연속된 여러 행을 한 번에 씁니다. 각 요소가 오름차순으로
한 행씩 기록됩니다. Node.js에서는 행마다 FFI 경계를 넘지 않고 한 번의 호출로
전달하므로 루프 호출보다 빠릅니다.

#### `write_row_with_style(row, values, style_id)` / `writeRowWithStyle(row, values, styleId)`

해당 행의 모든 셀에 `style_id`를 적용해 행을 씁니다.

다음 Rust 예제는 틀 고정, 열 숨김, 열 스타일을 설정한 뒤 스타일이 적용된 헤더
행을 기록합니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("StyledStream")?;
    let style_id = 1;

    sw.set_freeze_panes("A2")?;
    sw.set_col_visible(3, false)?;
    sw.set_col_style(1, style_id)?;

    sw.write_row_with_style(
        1,
        &[CellValue::from("Name"), CellValue::from("Score")],
        style_id,
    )?;

    wb.apply_stream_writer(sw)?;
    Ok(())
}
~~~~

다음 TypeScript 예제는 동일한 설정을 구성하고 스타일이 적용된 헤더 행을
기록합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("StyledStream");
const styleId = 1;

sw.setFreezePanes("A2");
sw.setColVisible(3, false);
sw.setColStyle(1, styleId);

sw.writeRowWithStyle(1, ["Name", "Score"], styleId);

wb.applyStreamWriter(sw);
~~~~

#### `write_row_with_options(row, values, options)` (Rust 전용)

`StreamRowOptions`를 사용해 행 높이, 표시 여부, 아웃라인 수준, 행 스타일을
지정하여 행을 씁니다.

다음 Rust 예제는 2행에 사용자 지정 높이, 표시 여부, 아웃라인 수준, 스타일 ID를
설정합니다.

~~~~ rust
use sheetkit::stream::StreamRowOptions;
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("DetailedStream")?;
    let style_id = 1;

    sw.write_row_with_options(
        2,
        &[CellValue::from("Alice"), CellValue::from(98.5)],
        &StreamRowOptions {
            height: Some(25.0),
            visible: Some(true),
            outline_level: Some(1),
            style_id: Some(style_id),
        },
    )?;

    wb.apply_stream_writer(sw)?;
    Ok(())
}
~~~~

#### `add_merge_cell(reference)` / `addMergeCell(reference)`

`"A1:C1"`과 같은 병합 셀 범위를 등록합니다. 범위는 `$` 기호를 제거하고 열
문자를 대문자로 바꾸며 뒤집힌 끝점을 정렬한 정규 형식으로 저장됩니다. 동일한
범위를 다시 추가하면 아무 동작도 하지 않으며, 기존 범위와 겹치는 다른 범위를
추가하면 `MergeCellOverlap` 오류를 반환합니다.

다음 Rust 예제는 병합된 헤더 범위를 등록합니다.

~~~~ rust
sw.add_merge_cell("A1:C1")?;
~~~~

다음 TypeScript 예제는 동일한 병합 범위를 등록합니다.

~~~~ typescript
sw.addMergeCell("A1:C1");
~~~~

#### `into_streamed_data()` (Rust 전용)

라이터를 소비하고 워크시트 헤더/푸터 XML 조각(`sheetViews`, `cols`,
`mergeCells`)을 생성한 뒤 `(String, StreamedSheetData)`를 반환합니다.

#### `close()` / `[Symbol.dispose]()` (TypeScript 전용)

적용하지 않을 라이터를 버리고 가비지 컬렉션을 기다리지 않고 임시 파일을 즉시
해제합니다. 다시 호출하거나 `applyStreamWriter` 이후에 호출하면 아무 동작도
하지 않으며, 이후 다른 메서드를 호출하면 `"StreamWriter already consumed"`
오류를 던집니다. `using sw = wb.newStreamWriter("Draft")`로 선언하면 블록이
끝날 때 `[Symbol.dispose]()`가 자동으로 호출됩니다. Rust에서는 `StreamWriter`가
드롭될 때 파일이 해제됩니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("Draft");
try {
    sw.writeRow(1, ["value"]);
    wb.applyStreamWriter(sw);
} finally {
    sw.close(); // 적용이 성공한 뒤에는 아무 동작도 하지 않습니다
}
~~~~

### StreamRowOptions (Rust 전용)

`write_row_with_options`와 함께 `StreamRowOptions`를 사용해 행 단위 서식과
아웃라인 메타데이터를 설정합니다.

~~~~ rust
pub struct StreamRowOptions {
    pub height: Option<f64>,
    pub visible: Option<bool>,
    pub outline_level: Option<u8>,
    pub style_id: Option<u32>,
}
~~~~

아래 표는 `StreamRowOptions`의 모든 필드를 정리한 목록입니다.

| 필드 (Rust / TS)    | Rust 타입      | TS 타입 | 설명                              |
| ------------------- | -------------- | ------- | --------------------------------- |
| `height` / —        | `Option<f64>`  | —       | 사용자 지정 행 높이(포인트 단위)  |
| `visible` / —       | `Option<bool>` | —       | 행 표시 여부(`false`이면 행 숨김) |
| `outline_level` / — | `Option<u8>`   | —       | 행 아웃라인 그룹 수준(`0`–`7`)    |
| `style_id` / —      | `Option<u32>`  | —       | 행에 적용할 기본 스타일 ID        |


SheetStreamReader
-----------------

`SheetStreamReader`는 전체 워크시트 DOM을 메모리에 올리지 않고 워크시트 XML을
배치 단위로 순방향 읽기합니다.

### `wb.open_sheet_reader(sheet)` / `wb.open_sheet_reader_owned(sheet)` (Rust)

지정한 시트에 대한 순방향 스트리밍 리더를 생성합니다.

 -  `open_sheet_reader(sheet)`는 워크북 수명을 빌리는
    `SheetStreamReader<'_, SheetReaderInput<'_>>`를 반환합니다.
 -  `open_sheet_reader_owned(sheet)`는 워크북을 빌리지 않고 디스크 기반 스풀과
    copy-on-write 방식의 shared string 테이블 스냅샷을 소유하는
    `OwnedSheetStreamReader`를 반환합니다.

두 리더 타입 모두 동일한 메서드를 제공합니다.

 -  `row_limit(limit)` — 읽을 최대 행 수를 제한합니다(기본값은 `None`이며,
    워크북에서 열 때는 워크북의 `sheet_rows` 제한을 상속합니다).
 -  `date_promotion(interpretation, style_is_date)` — 날짜 형식 승격 방식을
    설정합니다(`Workbook::open_sheet_reader*` 호출 시 자동으로 설정됩니다).
 -  `date_system(system)` — 1904 워크북에 저장된 시리얼을 변환합니다(마찬가지로
    자동으로 설정되며, 직접 만든 리더는 1900을 사용합니다).
 -  `next_batch(batch_size)` — `Result<Vec<StreamRow>>`를 반환합니다. 각
    `StreamRow`는 `row_number: u32`와 `cells: Vec<(u32, CellValue)>`(1 기반 열
    인덱스와 값)를 포함하며, 더 이상 행이 없으면 빈 `Vec`을 반환합니다.
 -  `has_more()` — 읽을 행이 남아 있을 수 있으면 `true`를 반환합니다.
 -  `close(self)` — 리더를 닫고 자원을 해제합니다.

리더는 `sheetData`의 직계 자식인 행만 반환하며, 루트 요소 뒤의 내용은
무시합니다. 또한 루트 요소가 닫히기 전에 끝나는 XML, 잘못되거나 중복된 속성,
비정규 셀 참조, 다른 행을 가리키는 셀 참조를 오류로 거부합니다.

다음 Rust 예제는 1,000행 단위로 시트를 스트리밍 읽기합니다.

~~~~ rust
use sheetkit::{OpenOptions, ReadMode, Workbook};

fn main() -> sheetkit::Result<()> {
    let opts = OpenOptions::new().read_mode(ReadMode::Stream);
    let wb = Workbook::open_with_options("large.xlsx", &opts)?;
    let mut reader = wb.open_sheet_reader("Sheet1")?;

    while reader.has_more() {
        let batch = reader.next_batch(1000)?;
        if batch.is_empty() {
            break;
        }
        for row in batch {
            println!("Row {}: {} cells", row.row_number, row.cells.len());
        }
    }

    reader.close();
    Ok(())
}
~~~~

### `wb.openSheetReader(sheet, opts?)` (TypeScript, 비동기)

Node.js에서 비동기 순방향 `SheetStreamReader`를 엽니다. `opts.batchSize`로 기본
배치 크기를 지정할 수 있습니다(기본값 `1000`).

`SheetStreamReader`는 세 가지 비동기 멤버를 제공합니다.

 -  `await reader.next(batchSize?)` — `Promise<RowData[] | null>`을 반환하며,
    끝에 도달하면 `null`을 반환합니다.
 -  `await reader.close()` — 리더를 닫고 네이티브 스풀 핸들을 해제합니다.
 -  `[Symbol.asyncIterator]()` — `RowData[]` 배치를 yield하는 비동기 반복자로,
    반복이 끝나거나 조기 종료될 때 리더를 자동으로 닫습니다.

다음 TypeScript 예제는 `"stream"` 모드로 워크북을 연 뒤 `for await`로 배치를
순회합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("large.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Sheet1", { batchSize: 500 });

for await (const batch of reader) {
    for (const row of batch) {
        console.log(row.row, row.cells.length);
    }
}
~~~~


대량 데이터 전송
----------------

SheetKit은 FFI 경계를 넘어 시트 셀 데이터를 효율적으로 전달하기 위해 바이너리
버퍼 전송 형식을 사용합니다.

### `wb.getRows(sheet, options?)` (TypeScript 전용)

바이너리 전송 버퍼를 열 이름, 값 타입, 값이 담긴 `JsRowData[]` 객체 배열로
디코딩합니다. 셀마다 FFI 호출을 반복하지 않지만, 모든 셀에 대해 JavaScript
객체를 생성합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const rows = wb.getRows("Sheet1");
for (const row of rows) {
    for (const cell of row.cells) {
        console.log(`${cell.column}: ${cell.value ?? cell.numberValue ?? cell.boolValue}`);
    }
}
~~~~

### `sheet_to_raw_buffer` / `wb.getRowsBuffer(sheet, options?)`

시트의 셀 데이터를 전역 문자열 테이블이 포함된 v1 바이너리 버퍼(`SKRD` 형식)로
직렬화합니다.

 -  Rust에서는 `sheetkit_core::raw_transfer::sheet_to_raw_buffer(ws, sst)` 또는
    `sheet_to_raw_buffer_with_options(ws, sst, options)`를 호출해 `Vec<u8>`을
    생성합니다. 1904 워크북에는
    `TraversalOptions::default().with_date_system(wb.date_system())`을
    전달하세요.
 -  TypeScript에서는 `wb.getRowsBuffer(sheet, options?)`를 호출해 `Buffer`를
    받습니다. `options`(`mode: "sparse" | "dense"`, `limits`)로 레이아웃과 순회
    제한을 지정할 수 있습니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const buf = wb.getRowsBuffer("Sheet1");
~~~~

v1 바이너리 구조는 [아키텍처](../architecture.md#buffer-기반-ffi-전송) 문서에서
확인할 수 있습니다.

### `sheet_to_raw_buffer_v2` / `wb.getRowsBufferV2(sheet, options?)`

전역 문자열 테이블 대신 인라인 문자열을 사용하는 v2 바이너리 버퍼로 시트 셀
데이터를 직렬화합니다. 모든 문자열을 먼저 구체화하지 않고 행 단위로 점진적
디코딩을 수행할 수 있습니다.

 -  Rust에서는
    `sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2(ws, sst)` 또는
    `sheet_to_raw_buffer_v2_with_options(ws, sst, options)`를 호출합니다. 중복
    문자열 참조가 포함된 버전 3 버퍼를 생성하려면
    `TraversalOptions::default().with_string_references(true)`를 전달하세요.
 -  TypeScript에서는 `wb.getRowsBufferV2(sheet, options?)`를 호출합니다.
    기본값에서는 모든 문자열을 인라인으로 저장하며(버퍼 버전 2),
    `stringReferences: true`를 지정하면 반복되는 shared string을 한 번만
    저장하고 이후 셀에는 4바이트 참조(셀 타입 `0x08`)를 기록합니다(참조가
    포함되면 버퍼 버전 3, 없으면 버전 2).

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const bufV2 = wb.getRowsBufferV2("Sheet1");
const compact = wb.getRowsBufferV2("Sheet1", { stringReferences: true });
~~~~

v2 및 v3 버퍼 구조는 [아키텍처](../architecture.md#인라인-문자열-형식-v2)
문서에서 확인할 수 있습니다.

### `SheetData` (TypeScript 전용)

`SheetData`는 v1, v2, v3 raw 행 버퍼를 래핑해 시트 전체를 디코딩하지 않고도
O(1) 임의 접근과 지연 반복자를 제공합니다. `@sheetkit/node/sheet-data`에서
임포트하세요.

~~~~ typescript
import { Workbook } from "@sheetkit/node";
import { SheetData } from "@sheetkit/node/sheet-data";

const wb = await Workbook.open("data.xlsx");
const buf = wb.getRowsBuffer("Sheet1");
const sheet = new SheetData(buf);
~~~~

`null`을 전달하면 빈 `SheetData`가 생성됩니다. 길이가 0이거나 형식이 잘못된
버퍼는 오류를 던집니다. 생성자의 두 번째 인수 `options`(`SheetDataOptions`)로
sparse 버퍼의 위치 기반 디코딩 한도를 설정할 수 있습니다.

~~~~ typescript
const sheet = new SheetData(buf, { maxPositionalCells: Infinity });
~~~~

#### `SheetDataOptions`

아래 표는 `SheetData` 생성자 옵션을 정리한 목록입니다.

| 필드 (Rust / TS)         | Rust 타입 | TS 타입   | 설명                                                                                                                                                                                                                      |
| ------------------------ | --------- | --------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| — / `maxPositionalCells` | —         | `number?` | sparse 버퍼에서 `toArray()`와 `rows()`가 생성할 수 있는 최대 위치 기반 셀 수(`Infinity`로 제한 해제; 양의 안전한 정수 또는 `Infinity`만 허용하며 그 외에는 `TypeError` 발생; 기본값 `max(10_000_000, 4 * occupiedCells)`) |

#### 게터

`SheetData`는 버퍼가 나타내는 영역을 설명하는 6개의 읽기 전용 속성을 제공합니다.

| 속성       | 타입     | 설명                                                                       |
| ---------- | -------- | -------------------------------------------------------------------------- |
| `rowCount` | `number` | 버퍼에 포함된 비어 있지 않은 행 수                                         |
| `colCount` | `number` | 버퍼 경계 사각형의 열 너비                                                 |
| `minRow`   | `number` | 버퍼에 포함된 첫 번째 1 기반 워크시트 행(비어 있으면 `0`)                  |
| `maxRow`   | `number` | 버퍼에 포함된 마지막 1 기반 워크시트 행(비어 있으면 `0`)                   |
| `rowSpan`  | `number` | 첫 행과 마지막 행 사이의 포괄 거리(`maxRow - minRow + 1`, 비어 있으면 `0`) |
| `minCol`   | `number` | 버퍼의 첫 번째 열이 나타내는 1 기반 워크시트 열(비어 있으면 `1`)           |

#### `getCell(row, col)`

1 기반 행과 열 좌표에 있는 셀의 디코딩된 값을 반환하며, 비어 있으면 `null`을
반환합니다. 숫자 셀은 `number`, 문자열/오류/수식 셀은 `string`, 불리언 셀은
`boolean`, 날짜 셀은 `DateValue`(`{ type: "date", serial, iso }`)를 반환합니다.

`iso` 문자열은 날짜만 있을 때 `YYYY-MM-DD`, 소수점 시각이 있을 때
`YYYY-MM-DDTHH:MM:SS` 형식을 따르며, 날짜 시리얼 번호 `1`(`1900-01-01`)부터
`95,051,805`(`262142-12-31`)까지 지원합니다. `9999`년을 초과하는
연도(`10000`~`262142`) 앞에는 `+`가 붙습니다. 시리얼이 유한하지 않거나 `1`
미만, `95,051,805` 초과이거나 시각이 `24:00:00`으로 반올림되면 `iso`는 `null`이
됩니다. 자세한 내용은
[DateValue (TypeScript)](./cell.md#datevalue-typescript)를 참고하세요.

~~~~ typescript
const value = sheet.getCell(1, 1); // 1행 1열 (A1)
const price = sheet.getCell(5, 3); // 5행 3열 (C5)
~~~~

#### `getCellType(row, col)`

셀의 타입 이름을 문자열(`"empty"`, `"number"`, `"string"`, `"boolean"`,
`"date"`, `"error"`, `"formula"`)로 반환합니다. 서식 있는 텍스트는 `"string"`을
반환합니다.

~~~~ typescript
const cellType = sheet.getCellType(1, 1);
if (cellType === "number") {
    const val = sheet.getCell(1, 1);
}
~~~~

#### `getRow(rowNum)`

1 기반 `rowNum` 행의 디코딩된 값 배열을 반환하며, 해당 행이 없으면 `[]`를
반환합니다. 열 `c`의 값은 인덱스 `c - minCol`에 위치하고 빈 셀은 `null`로
채워집니다. dense 버퍼는 `colCount`만큼 모든 슬롯을 반환하고, sparse 버퍼는
해당 행의 마지막 값이 있는 열에서 배열이 끝납니다.

~~~~ typescript
const row = sheet.getRow(1);
~~~~

#### `toArray()`

버퍼의 모든 행을 2차원 배열로 디코딩합니다. 각 요소는 `getRow`와 같은 형태이며,
빈 행은 `[]`입니다. sparse 버퍼에는 값이 있는 행만 포함되므로 행 번호가 필요할
때는 `rows()`를 사용하세요.

sparse 버퍼에서 위치 기반 배열을 생성할 때 `maxPositionalCells`(기본값
`max(10_000_000, 4 * occupiedCells)`)를 초과하면 `toArray()`와 `rows()`는
`ResourceLimitError`(`dimension: "cell_count"`)를 던집니다. 기본 제한으로
실패하면 오류 메시지 끝에
[신뢰 수준 안내 문구](../guide/trust-levels.md#제한-오류의-안내-문구)가
붙습니다. 열 간격이 매우 넓은 sparse 시트에서는 `occupiedRows()`를 사용하거나
`{ maxPositionalCells: Infinity }`를 지정하세요(또는 명시적 제한과 함께 dense
버퍼를 요청하세요).

~~~~ typescript
const data = sheet.toArray();
for (const row of data) {
    console.log(row);
}
~~~~

#### `rows()`

버퍼의 각 행에 대해 `{ row: number, values: CellValue[] }` 객체를 yield하는
제너레이터입니다. `values` 형태는 `getRow`와 같으며, `toArray()`와 동일한
`maxPositionalCells` 제한을 적용합니다.

~~~~ typescript
for (const { row, values } of sheet.rows()) {
    console.log(`Row ${row}:`, values);
}
~~~~

#### `occupiedRows()`

비어 있지 않은 행에 대해서만 `{ row: number, cells: OccupiedCell[] }` 객체를
yield하는 제너레이터입니다. 각 `OccupiedCell`은 절대 1 기반 열 번호를 담은
`{ column: number, value: CellValue }` 형태입니다. `toArray()`나 `rows()`와
달리 빈 열 간격을 채우기 위한 배열을 할당하지 않습니다.

~~~~ typescript
for (const { row, cells } of sheet.occupiedRows()) {
    for (const cell of cells) {
        console.log(row, cell.column, cell.value);
    }
}
~~~~

#### `typedOccupiedRows()`

비어 있지 않은 행에 대해서만 `{ row: number, cells: TypedOccupiedCell[] }`
객체를 yield하는 제너레이터입니다. 각 `TypedOccupiedCell`에는
`cellType: CellTypeName`이 포함되어(`{ column, value, cellType }`), 별도로
`getCellType`을 호출하지 않아도 셀 타입을 함께 읽을 수 있습니다.

~~~~ typescript
for (const { row, cells } of sheet.typedOccupiedRows()) {
    for (const cell of cells) {
        console.log(row, cell.column, cell.cellType, cell.value);
    }
}
~~~~

#### `columnName(colIndex)`

`minCol` 기준 0 기반 열 오프셋을 Excel 열 이름으로 변환합니다.

~~~~ typescript
sheet.columnName(0);  // minCol이 1이면 "A"
sheet.columnName(25); // minCol이 1이면 "Z"
~~~~

### 읽기 API 선택 기준

작업 특성에 맞는 대량 읽기 API를 선택하려면 아래 표를 참고하세요.

| API                                                   | 메모리 사용량                   | 디코딩 시점                      | 적합한 용도                                 |
| ----------------------------------------------------- | ------------------------------- | -------------------------------- | ------------------------------------------- |
| `getRows()`                                           | 중간(모든 셀의 JS 객체 생성)    | 호출 시 전체 디코딩              | 기존 코드 호환, 전체 셀 순회                |
| `getRowsBuffer()` / `getRowsBufferV2()` + `SheetData` | 낮음(버퍼와 필요한 셀만 디코딩) | 접근하는 셀 또는 행 단위         | 대용량 시트, 임의 접근, sparse 순회         |
| `getRowsRaw()`                                        | 낮음(병렬 타입 배열)            | 호출 시 평탄 배열로 디코딩       | GC 부담이 적은 숫자/열 중심 스캔            |
| `getRowsIterator()`                                   | 낮음(한 번에 한 행만 디코딩)    | 메모리 내 버퍼에서 점진적 디코딩 | 이미 열린 워크북의 행 단위 순회             |
| `openSheetReader()`                                   | `batchSize`에 비례해 제한됨     | XML 스트림에서 점진적 디코딩     | `readMode: "stream"`으로 연 초대용량 워크북 |

### `set_sheet_data_buffer(sheet, buf, start_cell)` / `setSheetDataBuffer(sheet, buf, startCell?)`

v1, v2 또는 v3 raw 행 버퍼를 디코딩해 버퍼의 첫 번째 셀이 `start_cell`(Node.js
기본값 `"A1"`)에 놓이도록 `sheet`에 씁니다. 디코딩에는 워크북의 순회 및 수식
제한이 적용되므로, trusted 워크북은 untrusted 기본 제한을 넘는 버퍼도
받아들입니다. 오류가 발생하면 시트는 변경되지 않습니다.

**Rust:**

~~~~ rust
let buf = std::fs::read("rows.bin")?; // written with getRowsBufferV2()
wb.set_sheet_data_buffer("Sheet2", &buf, "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
const buf = wb.getRowsBufferV2("Sheet1");
wb.setSheetDataBuffer("Sheet2", buf, "A1");
~~~~
