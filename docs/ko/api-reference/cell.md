셀 작업
=======

시트의 개별 셀 값을 읽고 쓰고 서식을 지정하는 API를 설명합니다.


셀 읽기 및 쓰기
---------------

### `get_cell_value(sheet, cell)` / `getCellValue(sheet, cell)`

단일 셀의 타입이 지정된 값을 읽습니다. 셀이 없거나 비어 있으면 Rust에서는
`CellValue::Empty`, TypeScript에서는 `null`을 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::{CellValue, Workbook};

let wb = Workbook::open("data.xlsx")?;
let value: CellValue = wb.get_cell_value("Sheet1", "B3")?;

match value {
    CellValue::String(s) => println!("String: {s}"),
    CellValue::Number(n) => println!("Number: {n}"),
    CellValue::Bool(b) => println!("Bool: {b}"),
    CellValue::Date(serial) => println!("Date serial: {serial}"),
    CellValue::Formula { expr, .. } => println!("Formula: ={expr}"),
    CellValue::Error(e) => println!("Error: {e}"),
    CellValue::RichString(runs) => println!("Rich text with {} runs", runs.len()),
    CellValue::Empty => println!("Empty"),
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const value = wb.getCellValue("Sheet1", "B3");
// value: string | number | boolean | DateValue | FormulaValue | null
// 수식 셀은 캐시된 결과와 함께 { type: "formula", formula, result? }를 반환합니다.
~~~~

#### 저장된 값 읽기 규칙

`get_cell_value`, `get_rows`, `get_cols`, 스트리밍 리더, 그리고 `getRows`,
`toJSON`, `toCSV`가 사용하는 행 버퍼는 모두 동일한 분류 규칙을 따릅니다. 따라서
어떤 API로 읽어도 같은 셀은 같은 값을 반환합니다.

 -  숫자 셀(`t="n"`, `t` 속성 없음, 또는 알 수 없는 타입)에는 유한한 숫자가
    들어 있어야 합니다. `NaN`, 무한대, `1e999`처럼 범위를 넘는 리터럴, 숫자가
    아닌 텍스트는 `invalid number` 오류로 실패합니다. XML 앞뒤 공백은
    무시됩니다.
 -  공유 문자열 셀(`t="s"`)에는 공유 문자열 테이블의 유효한 인덱스가 들어
    있어야 합니다. 잘못되었거나 범위를 벗어난 인덱스는 오류가 됩니다.
 -  오류 셀(`t="e"`)의 텍스트가 `#N/A` 같은 Excel 오류 토큰이 아니면 문자열로
    읽습니다.
 -  불리언 셀은 값이 `1`이거나 대소문자와 무관하게 `true`이면 `true`, 그 밖에는
    `false`로 읽습니다.
 -  인라인 문자열은 직접 텍스트 뒤에 모든 서식 있는 텍스트 run을 이어 붙인
    값으로 읽습니다. 윗주(phonetic) run은 포함되지 않으며, CDATA 구간과 문자
    참조는 일반 텍스트로 처리됩니다.
 -  수식의 캐시된 결과에도 같은 규칙이 적용됩니다. 이 규칙에서 거부되는 캐시
    값은 캐시된 결과가 없는 것으로 읽습니다.

이 규칙에 맞지 않는 값을 만나면 부분 값이나 빈 값을 반환하지 않고 읽기 작업
전체가 실패합니다.

### `set_cell_value(sheet, cell, value)` / `setCellValue(sheet, cell, value)`

셀에 값을 씁니다. 셀을 비우려면 Rust에서는 `CellValue::Empty`, TypeScript에서는
`null`을 전달하세요.

숫자, 날짜 시리얼 번호, 숫자 또는 날짜 형식의 수식 캐시 결과는 유한한 값이어야
합니다. `NaN`이나 무한대를 전달하면 `StreamWriter`와 같은
`Error::StreamNonFiniteValue`(`"streamed numeric values must be finite"`)
오류를 반환합니다. `set_cell_values`, `set_row_values`, `set_sheet_data`, 버퍼
전송에도 같은 검사가 적용됩니다. 서식 있는 텍스트 run의 글꼴 크기는 `0`보다 큰
유한한 값이어야 합니다.

Node.js에서 객체 값을 전달할 때는 자체 `type` 속성이 있어야 합니다.
`"date"`에는 자체 `serial`이, `"formula"`에는 자체 `formula`가 필요합니다. 그
밖의 `type`이나 프로토타입에서 상속된 `type`을 전달하면 날짜나 수식으로
기록되지 않고 오류가 발생합니다.

**Rust:**

~~~~ rust
use sheetkit::CellValue;

wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".into()))?;
wb.set_cell_value("Sheet1", "B1", CellValue::Number(42.0))?;
wb.set_cell_value("Sheet1", "C1", CellValue::Bool(true))?;
wb.set_cell_value("Sheet1", "D1", CellValue::Empty)?;

// jiff 타입으로 날짜 설정
let date = jiff::civil::date(2025, 1, 15);
wb.set_cell_value("Sheet1", "E1", CellValue::from(date))?;

// 수식 설정
wb.set_cell_value(
    "Sheet1",
    "F1",
    CellValue::Formula {
        expr: "SUM(A1:B1)".into(),
        result: None,
    },
)?;
~~~~

Rust에서 `CellValue`는 `From<jiff::civil::Date>`와
`From<jiff::civil::DateTime>`을 구현합니다. `date_to_serial`,
`datetime_to_serial`, `serial_to_date`, `serial_to_datetime`은
[날짜 변환 함수](./advanced.md#날짜-변환-함수-rust-전용)를 참고하세요.

**TypeScript:**

~~~~ typescript
wb.setCellValue("Sheet1", "A1", "Hello");
wb.setCellValue("Sheet1", "B1", 42);
wb.setCellValue("Sheet1", "C1", true);
wb.setCellValue("Sheet1", "D1", null); // 셀 비우기

// 날짜 값
wb.setCellValue("Sheet1", "E1", { type: "date", serial: 45000 });

// 수식 값
wb.setCellValue("Sheet1", "F1", { type: "formula", formula: "SUM(A1:B1)" });
~~~~

> Rust와 TypeScript 모두 시트 이름이 존재하지 않거나 셀 참조가 올바르지 않으면
> 오류가 발생합니다.


셀 값 타입 및 규칙
------------------

### `CellValue` 타입 매핑

다음 표는 SheetKit의 읽기와 쓰기 API에서 Rust `CellValue` 배리언트가 어떤
TypeScript 타입으로 대응되는지 보여 줍니다.

| Rust 배리언트                             | TypeScript 타입                      | 설명                                                                                                                                                                                 |
| ----------------------------------------- | ------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `CellValue::Empty`                        | `null`                               | 빈 셀                                                                                                                                                                                |
| `CellValue::String(String)`               | `string`                             | 텍스트 값                                                                                                                                                                            |
| `CellValue::Number(f64)`                  | `number`                             | 숫자 값(정수도 `f64`로 저장)                                                                                                                                                         |
| `CellValue::Bool(bool)`                   | `boolean`                            | 불리언 값                                                                                                                                                                            |
| `CellValue::Date(f64)`                    | `DateValue`                          | Excel 날짜 시리얼 번호                                                                                                                                                               |
| `CellValue::Formula { expr, result }`     | `FormulaValue` / `FormulaValueInput` | `getCellValue`는 `FormulaValue` 반환, `getRows`는 `formula` 필드 추가, `SheetData`는 수식 표현식 반환, `getRowsRaw`는 `cellStringValues`에 저장, 쓰기 API는 `FormulaValueInput` 허용 |
| `CellValue::Error(String)`                | `string`                             | `"#DIV/0!"` 같은 오류 토큰                                                                                                                                                           |
| `CellValue::RichString(Vec<RichTextRun>)` | `string`                             | 서식 있는 텍스트(TypeScript에서는 이어 붙인 일반 문자열로 반환)                                                                                                                      |

### 텍스트 및 오류 값 규칙

텍스트와 XML 직렬화에는 다음 제한과 이스케이프 규칙이 적용됩니다.

 -  **최대 텍스트 길이**: 32,767 UTF-16 코드 유닛(JavaScript `string.length`의
    단위)보다 긴 텍스트는 `CellValueTooLong`(TypeScript에서는
    `cell value too long`) 오류로 거부됩니다. 서식 있는 텍스트는 모든 run의
    길이를 합산합니다. 이 제한은 모든 쓰기 API와 `StreamWriter`, 캐시된 수식
    텍스트에 적용됩니다.
 -  **허용되는 오류 토큰**: 오류 값(`CellValue::Error` 또는
    `valueType: "error"`인 수식 결과)은 Excel 오류 토큰(`#NULL!`, `#DIV/0!`,
    `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A`, `#GETTING_DATA`, `#SPILL!`,
    `#CALC!`, `#FIELD!`, `#BLOCKED!`, `#UNKNOWN!`, `#CONNECT!`, `#BUSY!`,
    `#PYTHON!`) 중 하나여야 합니다. 그 밖의 값은 `set_cell_value`,
    `set_cell_values`, `set_sheet_data`, raw 버퍼 전송, `StreamWriter` 모두에서
    `InvalidArgument`로 거부됩니다. Excel은 `#SPILL!`, `#CALC!`, `#FIELD!`,
    `#BLOCKED!`, `#UNKNOWN!`, `#CONNECT!`, `#PYTHON!`이 들어 있는 파일을 열지
    못하므로, 이 값들은 `#VALUE!`로 저장합니다.
 -  **배열 수식의 셀**: 다른 셀에 있는 배열 수식(Ctrl+Shift+Enter)이 채우는 셀은
    따로 쓸 수 없습니다(`InvalidArgument`). 첫 번째 셀에 쓰면 수식이 교체되며,
    첫 번째 셀을 포함하는 일괄 쓰기도 할 수 있습니다. 동적 배열이 채우는 셀에는
    쓸 수 있지만, 그러면 배열이 막힙니다.
 -  **수식 텍스트**: 수식은 Excel이 저장하는 형태로 바뀝니다. 따라서
    `IFS(1,2)`는 `_xlfn.IFS(1,2)`로, `SUM (A1:A2)`는 `SUM(A1:A2)`로 읽힙니다.
    [파일에 저장되는 함수 이름](./formula.md#파일에-저장되는-함수-이름)을
    참고하세요.
 -  **XML 1.0 금지 문자**: XML 1.0은 TAB, LF, CR을 제외한 `U+0000`–`U+001F`,
    `U+FFFE`, `U+FFFF`, 그리고 단독 서로게이트(Rust 문자열에는 들어갈 수
    없음)를 허용하지 않습니다. SheetKit은 셀 문자열, 수식의 텍스트 결과, 기존
    메모 텍스트를 저장할 때 해당 문자를 Excel의 `_xHHHH_` 표기(예:
    `_x0001_`)로 이스케이프하고, 열 때 다시 디코딩합니다. 해당 필드에 이미 들어
    있는 리터럴 `_xHHHH_` 문자열은 Excel과 같이 `_x005F_xHHHH_`로 저장되며,
    Excel이 저장한 `_xHHHH_` 이스케이프도 열 때 디코딩됩니다. 그 밖의 생성되는
    XML 필드(스레드 댓글, 정의된 이름, 하이퍼링크, 문서 속성, 스타일, 차트
    등)에서는 저장할 때 금지 문자를 제거합니다.
 -  **공백 문자 보존**: 생성되는 XML에서 일반 문자 데이터의 캐리지 리턴은
    `&#13;`으로, 속성 값의 탭, 줄바꿈, 캐리지 리턴은 숫자 문자 참조로 기록하여
    외부 XML 리더도 저장된 문자를 그대로 읽을 수 있게 합니다. 주석, CDATA 구간,
    처리 명령은 금지 문자 제거 외에는 변경 없이 통과합니다.

### `DateValue` (TypeScript)

TypeScript는 날짜와 셀 입력을 위해 다음 타입을 내보냅니다.

~~~~ typescript
interface DateValue {
  type: "date";       // 항상 "date"
  serial: number;     // Excel 날짜 시리얼 번호 (1 = 1900-01-01, 60 = 1900-02-28)
  iso: string | null; // 변환된 ISO 8601 문자열, 실패 시 null
}

interface DateValueInput {
  type: "date";
  serial: number;
  iso?: string | null; // 선택 사항, 쓰기 시 무시됨
}

interface FormulaResultValueInput {
  valueType: "empty" | "string" | "number" | "boolean" | "date" | "error" | "formula";
  value?: string;
  numberValue?: number;
  boolValue?: boolean;
  date?: DateValueInput;
}

interface FormulaValueInput {
  type: "formula";
  formula: string;
  result?: FormulaResultValueInput;
}

type CellValueInput =
  | string
  | number
  | boolean
  | DateValueInput
  | FormulaValueInput
  | null;
~~~~

쓰기 API(`setCellValue`, `setCellValues`, `setRowValues`, `setSheetData`,
`fromJSON`, 그리고 `JsStreamWriter`의 `writeRow`, `writeRows`,
`writeRowWithStyle`)는 모두 `CellValueInput`을 받으므로 날짜를 쓸 때 `iso`를
생략할 수 있습니다.

~~~~ typescript
wb.setCellValue("Sheet1", "A1", { type: "date", serial: 45000 });
~~~~

> 날짜와 시각을 함께 나타내는 시리얼은 정수 날짜 시리얼에 자정 이후 경과한
> 하루의 비율을 더한 값입니다(예: 정오는 `0.5`). Excel의 1900년 윤년 버그로
> 1900년이 윤년으로 취급되므로 SheetKit은 시리얼 `60`을 `1900-02-28`로, 시리얼
> `61`을 `1900-03-01`로 매핑합니다. 서식이 적용된 텍스트와 날짜 함수는 Excel을
> 따르므로 시리얼 `60`은 `1900-02-29`, 시리얼 `0`은 `1900-01-00`입니다.

#### 수식 값 입력

네이티브 `JsStreamWriter` 메서드는 `type`과 `valueType`에 더 넓은 `string`
타입을 선언하며(`NativeDateValueInput`, `NativeFormulaValueInput`,
`NativeFormulaResultValueInput`으로 다시 내보냄), 모든 `CellValueInput`은
네이티브 라이터 입력에 구조적으로 호환됩니다. 런타임에서 `JsStreamWriter`와
`Workbook`의 셀 쓰기 메서드(`setCellValue`, `setCellValues`, `setRowValues`,
`setSheetData`)는 동일한 네이티브 변환 경로를 사용합니다.

 -  최상위 `type`과 캐시된 결과의 `valueType`을 검사합니다.
 -  `FormulaResultValueInput` 타입 선언에는 `valueType: "formula"`가 포함되어
    있지만, 쓰기 API는 중첩된 수식 결과와 알 수 없는 `valueType` 문자열을
    거부합니다.
 -  각 `valueType`은 대응하는 페이로드 필드가 필요합니다. `"empty"`는
    페이로드가 필요 없고, `"boolean"`은 `boolValue`, `"number"`는
    `numberValue`, `"date"`는 `date`, `"string"`과 `"error"`는 `value`가
    필요합니다.
 -  네이티브 셀 쓰기 API는 캐시된 수식 날짜에서 `date.type === "date"`를
    검사하지 않고 `date.serial`을 읽지만, `fromJSON`은 `formulas: "allow"`
    모드에서 `date.type === "date"`를 검사합니다.

#### 날짜 시리얼 및 ISO 형식

읽기에서 반환되는 모든 `DateValue`(`getCellValue`, `evaluateFormula`,
`SheetData`, `toJSON`, 그리고 `getRows`, `getRowsIterator`,
`SheetStreamReader`, `getCols`의 `formula.result.date`)에는 `type: "date"`,
`serial: number`, 그리고 자체 속성 `iso`(`string | null`)가 포함됩니다.
네이티브 읽기와 `SheetData`/`toJSON`은 같은 `iso` 문자열을 생성합니다.

 -  **문자열 형식**: 정수 시리얼은 `YYYY-MM-DD`로, 소수부가 있는 시리얼은 가장
    가까운 초로 반올림한 `YYYY-MM-DDTHH:MM:SS`로 변환됩니다. `10000`년부터
    `262142`년까지는 앞에 `+`가 붙습니다(예: `+10000-01-01`,
    `+262142-12-31T23:59:59`).
 -  **변환 실패(`iso: null`)**: 유한하지 않은 값, `1`(`1900-01-01`) 미만의
    시리얼, `95,051,806`(`262142-12-31` 이후) 이상의 시리얼, 시각이
    `24:00:00`으로 반올림되는 경우에는 변환에 실패하여 `iso: null`이 됩니다.
    저장된 셀 XML이 잘못되어 있으면 ISO 변환 전에 읽기 자체가 실패할 수
    있습니다.
 -  **열 반복자와 행 반복자 차이**: 일반 날짜 셀의 경우 `getCols`와
    `openSheetReader`는 `numberValue`에 시리얼을 담고, ISO 변환에 성공한
    경우에만 `value`를 설정합니다. `getRows`와 `getRowsIterator`는 `value` 없이
    `numberValue`만 반환합니다.
 -  **날짜 쓰기**: `serial`이 저장 값을 결정하며 `iso`는 선택 사항이고
    무시됩니다(`JsStreamWriter`는 `iso: null`도 허용). `set_cell_value` /
    `setCellValue`는 일반 날짜를 숫자 셀로 기록합니다. 이미 날짜나 시각 숫자
    서식이 있는 셀은 스타일을 그대로 유지하고, 그 밖의 셀은 글꼴, 채우기,
    테두리, 정렬을 유지한 채 숫자 서식 14(`m/d/yyyy`)를 적용합니다. 일괄
    쓰기(`set_cell_values`, `set_row_values`, `set_sheet_data`,
    `set_sheet_data_buffer`)는 스타일을 바꾸지 않으므로, 날짜 서식이 없는 셀에
    쓴 날짜는 숫자로 읽힙니다. 새로 쓰는 `StreamWriter` 날짜 셀과 캐시된 수식
    날짜 결과는 `floor(serial)`이 `1..=2,958,465`(`1900`년~`9999`년)이고,
    시리얼 60(Excel에만 있는 1900-02-29)이 아니며, 반올림된 시각이 `24:00:00`
    미만일 때만 `t="d"`(`YYYY-MM-DDTHH:MM:SS`)로 기록됩니다. 그 밖의 유한한
    날짜 시리얼은 스타일(`s`)과 수식(`<f>`)을 유지한 채 `t` 속성 없는 숫자 셀로
    기록됩니다.
 -  **기존 `t="d"` 셀 유지**: 연 워크북에 이미 들어 있던 변경되지 않은 `t="d"`
    셀은 저장할 때 숫자로 변환되지 않고 `t="d"`를 유지합니다. 유한하지 않은
    날짜 시리얼은 쓰기 전에 거부됩니다(`Error::StreamNonFiniteValue`,
    `fromJSON`에서는 `TypeError`).

#### 1904 날짜 체계

일부 워크북은 1904-01-01부터 날짜를 셉니다. 파일이 어떤 체계를 사용하는지는
워크북의 `date_system` / `dateSystem`으로 확인할 수 있습니다. API의 날짜 값은
모든 워크북에서 1900 시리얼입니다. SheetKit은 1904 워크북의 날짜 셀을 읽거나 쓸
때 1,462일을 더하거나 뺍니다. 일반 숫자는 변환하지 않으며, 수식은 Excel과
마찬가지로 저장된 시리얼을 그대로 사용합니다. 따라서 `0.5`로 저장된 날짜 없는
시각은 시리얼 `1462.5`로 읽힙니다.

#### `fromJSON` 날짜 처리

`fromJSON`은 선택한 `formulas` 옵션에 따라 `iso` 문자열과 수식 결과를
처리합니다.

 -  기본값인 `formulas: "allow"`에서는 캐시된 수식 결과를 검증합니다.
    `valueType`과 일치하지 않는 페이로드 필드(`value`, `numberValue`,
    `boolValue`, `date`)를 거부하며, `numberValue`와 `date.serial`은 유한한
    숫자여야 하고, 캐시된 날짜는 `date.type === "date"`, 문자열은 32,767 UTF-16
    코드 유닛 이하를 만족해야 합니다.
 -  `formulas: "text"`에서는 `result` 값을 검증하지 않고 수식 원문을 텍스트로
    저장합니다(단, `result`에 자체 accessor 속성이 있으면 여전히 거부합니다).
 -  `formulas: "reject"`에서는 수식 객체 자체를 거부합니다.
 -  `DateValueInput`에서 `fromJSON`은 생략되었거나 자체 `undefined` 또는
    `null`인 `iso`, 혹은 UTF-8 `64바이트` 이하 문자열을 허용하며, ISO 구문이나
    `serial`과의 일치 여부는 검사하지 않습니다. `fromJSON`은 `iso`를 저장하지
    않지만 전달된 `iso` 문자열은 `limits.maxRetainedBytes` 제한에 합산됩니다.

### 날짜 감지

내장 날짜 숫자 서식(ID 14–22, 45–47)이 적용된 셀은 Rust에서는
`CellValue::Date`, TypeScript에서는 `DateValue`로 자동 변환되어 읽힙니다.
첫 두 섹션 중 하나에 날짜/시간 토큰(`y`, `m`, `d`, `h`, `s`)이 있는 사용자 정의
숫자 서식도 날짜로 감지됩니다. 따옴표로 묶은 텍스트, 채움 문자, `[Red]`나
`[$USD]`처럼 대괄호로 묶은 부분은 제외하므로 `[Red]0.00` 서식의 금액은 숫자로
읽힙니다.


서식 지정 및 셀 조회
--------------------

### `get_cell_formatted_value(sheet, cell)` / `getCellFormattedValue(sheet, cell)`

셀의 숫자 서식을 적용한 표시 문자열을 반환합니다. 날짜, 백분율, 천 단위 구분
기호 등의 서식 스타일이 적용된 숫자 셀은 해당 서식 코드로 포맷한 결과를
반환합니다. 텍스트에는 서식 코드의 텍스트 섹션을 적용하며, 텍스트 섹션이 없으면
저장된 텍스트를 그대로 반환합니다. 빈 셀은 빈 문자열을 반환하고, 논리값과
오류에는 숫자 서식을 적용하지 않습니다. 1904 워크북의 날짜는 해당 날짜 체계에
따라 표시됩니다.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::open("data.xlsx")?;
let formatted: String = wb.get_cell_formatted_value("Sheet1", "A1")?;
// 예: "#,##0.00" 서식이 적용된 숫자는 "1,234.50"
// 예: "yyyy-mm-dd" 서식이 적용된 날짜 시리얼은 "2024-12-31"
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const text = wb.getCellFormattedValue("Sheet1", "A1");
// "1,234.50", "2024-12-31", "85.00%" 등
~~~~

### `format_number(value, format_code)` / `formatNumber(value, formatCode)`

워크북 인스턴스 없이 Excel 서식 코드 문자열로 숫자 값을 포맷하는 독립
유틸리티입니다. 날짜는 1900 시리얼로 해석합니다.

**Rust:**

~~~~ rust
use sheetkit::format_number;

assert_eq!(format_number(1234.5, "#,##0.00"), "1,234.50");
assert_eq!(format_number(0.85, "0.00%"), "85.00%");
assert_eq!(format_number(45657.0, "yyyy-mm-dd"), "2024-12-31");
assert_eq!(format_number(0.5, "h:mm AM/PM"), "12:00 PM");
~~~~

**TypeScript:**

~~~~ typescript
import { formatNumber } from "@sheetkit/node";

formatNumber(1234.5, "#,##0.00");   // "1,234.50"
formatNumber(0.85, "0.00%");        // "85.00%"
formatNumber(45657, "yyyy-mm-dd");  // "2024-12-31"
formatNumber(0.5, "h:mm AM/PM");    // "12:00 PM"
~~~~

다음 표는 `format_number` / `formatNumber`가 지원하는 Excel 서식 기능을 정리한
것입니다.

| 기능          | 예시                                 | 설명                                                  |
| ------------- | ------------------------------------ | ----------------------------------------------------- |
| General       | `General`                            | 기본 표시 서식                                        |
| 정수 / 소수   | `0`, `0.00`, `#,##0.00`              | 선택적 천 단위 구분 기호가 있는 숫자 자릿수 표시      |
| 백분율        | `0%`, `0.00%`                        | 100을 곱하고 `%` 기호 추가                            |
| 지수          | `0.00E+00`                           | 지수 표기법. 지수는 정수 자리 표시자 개수의 배수      |
| 날짜          | `m/d/yyyy`, `yyyy-mm-dd`, `d-mmm-yy` | Excel 시리얼 번호 기반 날짜 표시                      |
| 시간          | `h:mm`, `h:mm:ss`, `h:mm AM/PM`      | 소수부 기반 시각 표시                                 |
| 날짜 + 시간   | `m/d/yyyy h:mm`                      | 날짜와 시각 결합 표시                                 |
| 분수          | `# ?/?`, `# ??/??`                   | 분수 표기. 자리 표시자 너비에 맞춰 공백으로 채움      |
| 다중 섹션     | `pos;neg;zero;text`                  | `;`로 구분된 최대 4개 섹션                            |
| 색상 코드     | `[Red]0.00`, `[Color11]0`            | 색상 태그 파싱 및 제거                                |
| 통화 및 로캘  | `[$$-409]#,##0.00`                   | 통화 텍스트는 표시하고 로캘은 무시                    |
| 경과 시간     | `[h]:mm`, `[mm]:ss`                  | 하루 또는 한 시간을 넘는 시, 분, 초                   |
| 텍스트 섹션   | `0;-0;0;"<"@">"`, `"x: "@`           | 텍스트에 적용. `@`는 텍스트가 들어갈 자리             |
| 리터럴 텍스트 | `"text"`, `\x`                       | 원래 위치에 표시하는 따옴표 문자열 및 이스케이프 문자 |

텍스트 섹션은 네 번째 섹션이거나, `@`가 들어 있는 마지막 섹션입니다. `@`는
텍스트가 들어갈 자리를 나타냅니다. `"x: "@` 서식에서 `abc`는 `x: abc`로
표시되고, `0.00;;;` 서식에서는 표시되지 않습니다. 텍스트 섹션만 있는 서식에서
숫자는 숫자만 표시됩니다. 5에 `"x: "@`를 적용하면 `5`입니다. 내장 회계 서식
41~44는 텍스트 양쪽에 공백을 하나씩 넣습니다.

숫자는 오른쪽부터 자리 표시자를 채웁니다. `0`은 빈 자리를 0으로, `?`는 공백으로
채우고 `#`은 의미 없는 0을 표시하지 않습니다. 서식 코드의 소수점은 항상
표시되므로 `0.##` 서식의 1은 `1.`이 됩니다. 값은 유효 숫자 15자리로 반올림하며,
`General`은 최대 11자를 사용합니다. 동아시아 숫자 모양(`[DBNum1]`)과 연호는
해석하지 않으며, 월과 요일 이름은 영어로 표시합니다.

`4,096바이트`보다 긴 서식 코드는 해석하지 않고 `General` 서식으로 대체해
표시합니다. `get_cell_formatted_value` / `getCellFormattedValue`에도 같은
제한이 적용됩니다. `TEXT` 함수는 Excel과 마찬가지로 255 UTF-16 코드 유닛보다 긴
코드에 `#VALUE!`를 반환합니다.

#### Excel에서 열 수 없는 서식 코드

Excel은 읽을 수 없는 서식 코드가 들어 있는 워크북을 손상된 파일로 표시합니다.
`add_style` / `addStyle`과 조건부 서식의 스타일은 이런 코드에
`InvalidArgument`를 반환합니다. `format_number`, `TEXT`, 연 파일에서는 이런
코드를 허용합니다. Excel은 255 UTF-16 코드 유닛을 넘는 부분을 버리므로 코드의
처음 255 UTF-16 코드 유닛만 검사합니다. 검사 대상은 Excel 16.118이 거부한 다음
코드입니다.

 -  네 개를 넘는 섹션, 네 번째 섹션의 숫자 또는 날짜 자리 표시자, 두 번째 섹션
    뒤에 있는 조건
 -  마지막 섹션보다 앞에 있거나 다른 자리 표시자와 함께 쓴 `@`, 날짜 구성
    요소나 `General`과 함께 쓴 숫자 자리 표시자, 32개를 넘는 `@`
 -  두 숫자 사이에 있지 않은 `/`, 소수점이 있는 분수, 양쪽에 숫자 자리 표시자가
    없는 지수, 소수 자릿수가 세 자리를 넘는 초, 한 섹션에 있는 경과 시간 두 개
 -  닫히지 않은 따옴표나 대괄호, 대괄호 안의 알 수 없는 이름, 한 섹션에 있는
    색상 두 개, 따옴표로 묶지 않은 `n`
 -  너무 긴 리터럴 텍스트. Excel은 코드 길이가 아니라 텍스트 길이를 제한합니다.
    코드 하나에는 따옴표로 묶은 문자 122자 또는 `\`로 이스케이프한 문자 82자까지
    넣을 수 있으며, 숫자 자리 표시자는 1,000개도 허용됩니다.

### `builtin_format_code(id)` / `builtinFormatCode(id)`

내장 숫자 서식 ID(`0`–`49`)에 해당하는 서식 코드 문자열을 조회합니다. 인식되지
않는 ID는 Rust에서 `None`, TypeScript에서 `null`을 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::builtin_format_code;

assert_eq!(builtin_format_code(0), Some("General"));
assert_eq!(builtin_format_code(14), Some("m/d/yyyy"));
assert_eq!(builtin_format_code(100), None);
~~~~

**TypeScript:**

~~~~ typescript
import { builtinFormatCode } from "@sheetkit/node";

builtinFormatCode(0);   // "General"
builtinFormatCode(14);  // "m/d/yyyy"
builtinFormatCode(100); // null
~~~~

### `get_occupied_cells(sheet)` (Rust 전용)

시트에서 값이 있는 모든 셀의 `(col, row)` 좌표 쌍을 반환합니다. 두 좌표 모두
1부터 시작하므로 전체 그리드를 순회하지 않고 데이터가 들어 있는 셀만 처리할 수
있습니다.

~~~~ rust
let cells = wb.get_occupied_cells("Sheet1")?;
for (col, row) in &cells {
    println!("Cell at col {col}, row {row}");
}
~~~~
