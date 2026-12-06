스트리밍과 성능 최적화
======================

대용량 스프레드시트를 제한된 메모리 안에서 처리하려면 SheetKit의 스트리밍 API와
대량 데이터 전송 API를 사용하세요. 벤치마크 결과와 내부 버퍼 구조는
[성능](../performance.md)과
[스트리밍 및 전송 API](../api-reference/streaming-and-transfer.md)에서 확인할
수 있습니다.


StreamWriter
------------

`StreamWriter`는 대용량 시트를 순방향으로 작성하는 스트리밍 API입니다. 인라인
문자열을 사용해 각 행을 XML로 직렬화한 뒤 버퍼를 거쳐 익명 임시
파일(`tempfile::tempfile()`)에 바로 기록하며, 메모리에는 현재 작성 중인 행
버퍼와 시트 메타데이터(열 설정, 틀 고정, 병합 범위)만 유지합니다.

워크북에 적용하지 않은 라이터를 해제하면 임시 파일은 즉시 닫히고 삭제됩니다.
`apply_stream_writer()` 또는 `applyStreamWriter()`를 호출하면 버퍼가 플러시되고
파일 핸들이 워크북으로 이전되며, 이후 저장할 때마다 워크북은 전체 시트를
메모리에 올리지 않고 기록된 행 바이트를 ZIP 아카이브로 바로 복사합니다.

`StreamWriter`를 사용할 때는 다음 규칙을 지켜야 합니다.

 -  행 번호는 1부터 시작하며 반드시 오름차순으로 작성해야 합니다.
 -  열 너비, 열 스타일, 열 표시 여부, 열 아웃라인 수준, 틀 고정은 첫 행을 쓰기
    전에 먼저 설정해야 합니다.
 -  `apply_stream_writer()` 또는 `applyStreamWriter()` 호출 후에는 스트리밍으로
    쓴 시트의 셀 값을 `get_cell_value` / `getCellValue`나 행 리더로 직접 읽을
    수 없습니다. 기록한 데이터를 읽으려면 워크북을 저장한 뒤 다시 여세요.
 -  라이터에서 참조하는 스타일 ID는 `apply_stream_writer()` /
    `applyStreamWriter()` 전후 어느 때든 `add_style` / `addStyle`로 등록할 수
    있으며, 저장 시점에만 존재하면 됩니다. 스트리밍으로 쓴 셀, 행, 열 가운데
    워크북에 없는 스타일 ID를 참조하는 항목이 하나라도 있으면 저장은 출력
    파일을 쓰기 전에 `style not found` 오류로 실패합니다.

다음 Rust 예제는 `StreamWriter`로 새 시트를 만들고 열 너비 설정, 10,000행 쓰기,
셀 병합 추가 후 워크북을 저장합니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // 새 시트를 위한 스트림 라이터를 생성합니다.
    let mut sw = wb.new_stream_writer("LargeSheet")?;

    // 행을 쓰기 전에 열 너비를 설정합니다.
    sw.set_col_width(1, 20.0)?;
    sw.set_col_width(2, 15.0)?;

    // 1부터 시작하는 행 번호를 오름차순으로 작성합니다.
    sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Score")])?;
    for i in 2..=10_000 {
        sw.write_row(
            i,
            &[
                CellValue::from(format!("User_{}", i - 1)),
                CellValue::from(i as f64 * 1.5),
            ],
        )?;
    }

    sw.add_merge_cell("A1:B1")?;
    wb.apply_stream_writer(sw)?;
    wb.save("large_file.xlsx")?;
    Ok(())
}
~~~~

다음 TypeScript 예제는 Node.js에서 동일한 스트리밍 쓰기를 수행합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 새 시트를 위한 스트림 라이터를 생성합니다.
const sw = wb.newStreamWriter('LargeSheet');

// 행을 쓰기 전에 열 너비를 설정합니다.
sw.setColWidth(1, 20);
sw.setColWidth(2, 15);

// 1부터 시작하는 행 번호를 오름차순으로 작성합니다.
sw.writeRow(1, ['Name', 'Score']);
for (let i = 2; i <= 10_000; i++) {
  sw.writeRow(i, [`User_${i - 1}`, i * 1.5]);
}

sw.addMergeCell('A1:B1');
wb.applyStreamWriter(sw);
await wb.save('large_file.xlsx');
~~~~

### StreamWriter API 요약

아래 표는 Rust `StreamWriter`의 공개 메서드 17개와 Node.js `JsStreamWriter`의
멤버 13개를 함께 정리한 목록입니다. `Workbook`에서 라이터를 만들 때는
`new_stream_writer` / `newStreamWriter`를, 완성된 라이터를 워크북에 연결할 때는
`apply_stream_writer` / `applyStreamWriter`를 호출하세요.

| Rust 메서드                                    | TypeScript 멤버                           | 설명                                                                              |
| ---------------------------------------------- | ----------------------------------------- | --------------------------------------------------------------------------------- |
| `new(sheet_name)`                              | —                                         | 기본 제한으로 라이터 생성(첫 행 작성 시 스풀 파일 열기)                           |
| `try_new(sheet_name)`                          | —                                         | 기본 제한으로 라이터 생성 및 스풀 파일 즉시 초기화                                |
| `new_with_limits(sheet_name, limits)`          | —                                         | 명시적 `StreamLimits`를 적용한 라이터 생성                                        |
| `try_new_with_limits(sheet_name, limits)`      | —                                         | 명시적 `StreamLimits`를 적용한 라이터 생성 및 스풀 파일 즉시 초기화               |
| `sheet_name()`                                 | `sheetName` (getter)                      | 대상 시트 이름 반환                                                               |
| `set_col_width(col, width)`                    | `setColWidth(col, width)`                 | 행 작성 전 단일 열(1부터 시작) 너비 설정                                          |
| `set_col_width_range(min_col, max_col, width)` | `setColWidthRange(minCol, maxCol, width)` | 행 작성 전 열 범위(1부터 시작) 너비 설정                                          |
| `set_col_style(col, style_id)`                 | `setColStyle(col, styleId)`               | 행 작성 전 단일 열(1부터 시작) 기본 스타일 ID 설정                                |
| `set_col_visible(col, visible)`                | `setColVisible(col, visible)`             | 행 작성 전 단일 열(1부터 시작) 표시 여부 설정                                     |
| `set_col_outline_level(col, level)`            | `setColOutlineLevel(col, level)`          | 행 작성 전 단일 열(1부터 시작) 아웃라인 수준(`0`–`7`) 설정                        |
| `set_freeze_panes(top_left_cell)`              | `setFreezePanes(topLeftCell)`             | 행 작성 전 틀 고정 설정(예: `"A2"`)                                               |
| `write_row(row, values)`                       | `writeRow(row, values)`                   | 오름차순 1부터 시작하는 행 번호에 셀 값 배열 쓰기                                 |
| `write_rows(start_row, rows)`                  | `writeRows(startRow, rows)`               | `start_row`부터 연속된 여러 행을 한 번에 쓰기                                     |
| `write_row_with_style(row, values, style_id)`  | `writeRowWithStyle(row, values, styleId)` | 모든 셀에 `style_id`를 적용해 행 쓰기                                             |
| `write_row_with_options(row, values, options)` | —                                         | `StreamRowOptions`(행 높이, 표시 여부, 아웃라인 수준, 스타일 ID)를 지정해 행 쓰기 |
| `add_merge_cell(reference)`                    | `addMergeCell(reference)`                 | 병합 셀 범위 추가(예: `"A1:C3"`)                                                  |
| `into_streamed_data()`                         | —                                         | 라이터를 소비해 `(String, StreamedSheetData)` 반환                                |
| —                                              | `close()`                                 | 적용하지 않은 행을 버리고 스풀 파일 즉시 해제                                     |
| —                                              | `[Symbol.dispose]()`                      | `using` 선언에서 자원을 정리하는 `close()` 별칭                                   |


SheetStreamReader
-----------------

`open_sheet_reader` / `openSheetReader`는 워크시트 전체 DOM을 메모리에 올리지
않고 XML을 배치 단위로 파싱하는 순방향 스트리밍 리더(`SheetStreamReader`)를
생성합니다. 메모리 사용량은 배치 크기에 비례하는 수준으로 일정하게 유지됩니다.

Rust에서는 워크북을 빌려 쓰는 `wb.open_sheet_reader(sheet)`를 호출하거나,
워크북의 수명과 분리된 리더가 필요할 때 `wb.open_sheet_reader_owned(sheet)`를
사용하세요. `next_batch(batch_size)`는 `Vec<StreamRow>`를 반환하며, 각
`StreamRow`는 `row_number`와 `(열 번호, CellValue)` 쌍 목록인 `cells`를 담고
있습니다.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("large.xlsx")?;
    let mut reader = wb.open_sheet_reader("Sheet1")?;

    while reader.has_more() {
        let batch = reader.next_batch(1000)?;
        if batch.is_empty() {
            break;
        }
        for row in &batch {
            println!("Row {} has {} cells", row.row_number, row.cells.len());
        }
    }

    reader.close();
    Ok(())
}
~~~~

Node.js에서는 `Workbook.open`에 `readMode: 'stream'`을 지정해 열기 시점의 즉시
파싱을 건너뛰고 `await wb.openSheetReader(sheet, { batchSize? })`와 함께
사용하세요. `for await...of`로 배치를 순회하거나
`await reader.next(batchSize?)`로 직접 배치를 가져올 수 있습니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', { readMode: 'stream' });
const reader = await wb.openSheetReader('Sheet1', { batchSize: 1000 });

for await (const batch of reader) {
  for (const row of batch) {
    // 한 번에 하나의 배치만 메모리에 유지합니다.
    processRow(row);
  }
}

// 배치를 수동으로 제어할 수도 있습니다.
// const batch = await reader.next(500);
// await reader.close();
~~~~


대량 데이터 전송과 읽기 API 선택
--------------------------------

SheetKit은 Node.js와 Rust 사이의 FFI 경계를 넘을 때 셀마다 JavaScript 객체를
만들지 않고 압축된 바이너리 버퍼로 시트 데이터를 전송합니다. 접근 패턴과 메모리
예산에 맞춰 읽기 API를 선택하세요.

 -  **`getCellValue(sheet, cell)` / `get_cell_value`**: 워크북을 연 뒤 개별 셀
    값만 조회할 때 사용합니다.
 -  **`getRows(sheet, options?)`**: 시트 전체를 열 문자와 수식이 포함된
    `JsRowData[]` 객체 배열로 디코딩합니다. 모든 행을 표준 JavaScript 객체로
    순회할 때 가장 간단합니다.
 -  **`getRowsBufferV2(sheet, options?)` + `SheetData`**: 셀 데이터를 v2
    바이너리 버퍼(인라인 문자열 사용, `stringReferences: true` 지정 시 중복
    문자열을 참조로 줄인 v3 포맷)로 직렬화한 뒤 `SheetData`로 감싸 필요한
    셀이나 행만 온디맨드로 디코딩합니다(`getCell`, `getCellType`, `getRow`,
    `rows`, `occupiedRows`, `typedOccupiedRows`, `toArray`). 버퍼 하나만
    메모리에 유지하므로 읽지 않는 셀에 대한 객체 생성 비용이 없습니다.
 -  **`getRowsIterator(sheet, options?)`**: 동기 제너레이터로 `JsRowData` 행을
    하나씩 반환합니다. 최대 JavaScript 객체 수는 줄어들지만, 내부적으로 행 버퍼
    전체를 먼저 메모리에 올립니다.
 -  **`openSheetReader(sheet, opts?)`**: 전체 시트를 Rust나 JavaScript 메모리에
    올리지 않고 워크시트 XML을 배치 단위로 순방향 스트리밍합니다. 대용량 파일을
    순차 처리할 때 적합합니다.

다음 예제는 `getRowsBufferV2`와 `SheetData`로 임의 접근과 지연 순회를 수행하고,
`setSheetDataBuffer`로 내보낸 버퍼를 다른 시트에 한 번에 적용합니다.

~~~~ typescript
import { SheetData, Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx');

// v2/v3 바이너리 버퍼로 직렬화합니다.
const buf = wb.getRowsBufferV2('Sheet1', { stringReferences: true });
const sheet = new SheetData(buf);

// 1부터 시작하는 좌표로 특정 행이나 셀을 온디맨드 조회합니다.
const headers = sheet.getRow(1);
const revenue = sheet.getCell(1000, 5);

if (sheet.getCellType(1000, 5) === 'number') {
  console.log('Header:', headers[0], 'Revenue:', revenue);
}

// 값이 있는 행만 지연 순회합니다.
for (const { row, cells } of sheet.occupiedRows()) {
  processCells(row, cells);
}

// 원시 버퍼를 네이티브 호출 한 번으로 다른 시트에 기록합니다.
const target = new Workbook();
target.setSheetDataBuffer('Sheet1', buf, 'A1');
~~~~


메모리 비교와 쓰기 성능
-----------------------

다음 표는 다양한 데이터 타입이 섞인 50,000행 x 20열 시트를 읽을 때의 대략적인
Node.js 메모리 사용량을 비교한 수치입니다.

| API                                                | 예상 메모리 사용량 | 참고                                 |
| -------------------------------------------------- | ------------------ | ------------------------------------ |
| `getRows()` (버퍼 전송 도입 전)                    | ~400 MB            | 100만 개 napi 객체와 Rust 데이터     |
| `getRows()` (버퍼 전송 적용)                       | ~80 MB             | 버퍼를 JavaScript 객체로 디코딩      |
| `getRowsBuffer()` + `SheetData` (전체 `toArray()`) | ~60 MB             | 버퍼와 디코딩된 배열                 |
| `getRowsBuffer()` + `SheetData` (임의 접근)        | ~15 MB             | 버퍼만 유지, 셀 단위 온디맨드 디코딩 |
| `getRowsBuffer()` (원시 버퍼, 디코딩 없음)         | ~10 MB             | 바이너리 버퍼만 유지                 |

버퍼 전송 방식을 쓰면 셀 개수와 무관하게 FFI 경계를 단 한 번만 넘습니다. 나머지
메모리 비용은 JavaScript 측 표현에서 발생하므로, `SheetData`로 필요한 셀만 임의
접근하면 읽지 않는 셀의 객체 생성을 피할 수 있습니다.

### 쓰기 성능

메모리에 이미 2차원 배열이 준비되어 있다면 `setSheetData()`로 블록 전체를
Rust로 한 번에 전송할 수 있습니다. 기존 바이너리 전송 버퍼(v1, v2, v3)를 바로
쓸 때는 `setSheetDataBuffer()`를 사용하세요.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
const data: Array<[string, number, boolean, string]> = [];

for (let i = 0; i < 50_000; i++) {
  data.push([`Name ${i}`, i * 1.5, i % 2 === 0, `Region ${i % 4}`]);
}

wb.setSheetData('Sheet1', data, 'A1');
await wb.save('bulk_write.xlsx');
~~~~

행을 점진적으로 생성하면서 Rust와 JavaScript 양쪽의 메모리 사용량을 일정하게
유지하려면 `StreamWriter`를 사용하세요.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
const sw = wb.newStreamWriter('LargeSheet');
sw.setColWidth(1, 20);

for (let i = 1; i <= 100_000; i++) {
  sw.writeRow(i, [`Row ${i}`, i * 0.5]);
}

wb.applyStreamWriter(sw);
await wb.save('streamed_write.xlsx');
~~~~

세부 벤치마크 수치와 API 사양은 [성능](../performance.md)과
[스트리밍 및 전송 API](../api-reference/streaming-and-transfer.md)를 참고하세요.
