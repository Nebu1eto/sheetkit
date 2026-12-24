수식 평가
=========

SheetKit은 nom 기반 파서로 수식을 구문 트리로 변환한 뒤, 워크북 데이터나 사용자
정의 `CellDataProvider`를 기준으로 수식을 평가합니다. 수식 엔진은 480개 Excel
함수, 정의된 이름, 테이블, 배열을 지원합니다.


수식 평가
---------

`set_cell_formula` / `setCellFormula`와 `fill_formula` / `fillFormula`로 셀에
수식을 저장하고, `evaluate_formula` / `evaluateFormula`로 단일 수식을 즉시
계산하며, `calculate_all` / `calculateAll`로 모든 수식 셀을 의존성 순서대로
재계산합니다.

### `set_cell_formula(sheet, cell, formula)` / `setCellFormula(sheet, cell, formula, limits?)`

단일 셀에 수식을 설정합니다. Rust에서 `FormulaLimits`를 직접 지정하려면
`set_cell_formula_with_limits`를 사용하세요.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();
wb.set_cell_formula("Sheet1", "C1", "SUM(A1:B1)")?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellFormula("Sheet1", "C1", "SUM(A1:B1)");
~~~~

### `fill_formula(sheet, range, formula)` / `fillFormula(sheet, range, formula, limits?)`

단일 열 범위에 수식을 채우며, 첫 번째 셀을 기준으로 행 오프셋에 맞춰 각 행의 행
참조를 자동으로 이동합니다. `$1` 같은 절대 행 참조는 고정됩니다. 행
전체(`3:3`)와 여러 시트에 걸친 참조(`Jan:Dec!A1`)도 이동합니다. 다중 열 범위나
내림차순 범위는 `InvalidCellReference` 오류를, 시트 범위를 벗어나게 되는 참조는
`InvalidRowNumber` 오류를 반환합니다.

Rust에서 `FormulaLimits`를 직접 지정하려면 `fill_formula_with_limits`를
사용하세요.

**Rust:**

~~~~ rust
// D2 = SUM(A2:C2), D3 = SUM(A3:C3), ..., D10 = SUM(A10:C10)을 설정합니다
wb.fill_formula("Sheet1", "D2:D10", "SUM(A2:C2)")?;

// 절대 참조는 고정됩니다. E2 = $A$1*B2, E3 = $A$1*B3, E4 = $A$1*B4
wb.fill_formula("Sheet1", "E2:E4", "$A$1*B2")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.fillFormula("Sheet1", "D2:D10", "SUM(A2:C2)");
wb.fillFormula("Sheet1", "E2:E4", "$A$1*B2");
~~~~

### `evaluate_formula(sheet, formula)` / `evaluateFormula(sheet, formula, limits?)`

지정한 시트를 기준으로 수식 문자열 하나를 즉시 평가합니다. 워크북의 셀은
수정하지 않습니다. Rust에서 `FormulaLimits`를 직접 지정하려면
`evaluate_formula_with_limits`를 사용하세요.

Excel이 셀에 표시하는 실패는 오류가 아니라 결과로 반환됩니다. Rust에서는
`Ok(CellValue::Error(code))`를, TypeScript에서는 오류 코드 문자열을 반환합니다.

| 결과      | 원인                                                         |
| --------- | ------------------------------------------------------------ |
| `#NAME?`  | 알 수 없는 함수나 이름                                       |
| `#VALUE!` | 잘못된 인수 개수, 또는 숫자가 필요한 자리에 있는 텍스트      |
| `#REF!`   | 존재하지 않는 시트나 시트 범위를 벗어난 셀에 대한 참조       |
| `#NUM!`   | 유한한 숫자가 아닌 결과, 또는 함수의 정의역을 벗어난 인수    |
| `#CALC!`  | 일치하는 항목이 없는 `FILTER` 같은 빈 배열, 또는 함수인 결과 |
| 모든 코드 | 수식이 읽은 오류 셀이나 오류 인수                            |

구문 오류, 순환 참조, 제한 초과, 그리고 SheetKit이
[계산하지 않는](../guide/known-limitations.md#일부-수식은-파일에-저장된-결과를-그대로-유지합니다)
수식은 Rust에서 `Err`를 반환하고 TypeScript에서 오류를 던집니다. `IFERROR`와
`IFNA`는 표의 결과를 처리하지만 이러한 실패는 처리하지 않습니다.

수식 문자열은 일반 수식으로 계산되며 값 하나를 반환합니다. 결과가 배열이면 첫
번째 요소를 반환합니다. 모든 요소가 필요하면
[`evaluate_formula_array`](#evaluate-formula-array-sheet-formula-evaluateformulaarray-sheet-formula-limits)를
사용하세요. 평가 대상이 참조하는 각 수식은 한 번씩 평가됩니다. 단,
[`calculate_all`](#calculate-all-calculateall-limits)이 재계산하지 않는 수식은
저장된 결과로 읽습니다. 1904 워크북에서 날짜 결과는 API의 다른 날짜 값과
마찬가지로 1900 시리얼이지만, `A1+0`처럼 날짜로 계산한 숫자는 저장된 1904
숫자입니다.

**Rust:**

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
wb.set_cell_value("Sheet1", "A1", CellValue::Number(10.0))?;
wb.set_cell_value("Sheet1", "A2", CellValue::Number(20.0))?;

let result: CellValue = wb.evaluate_formula("Sheet1", "SUM(A1:A2)")?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", 10);
wb.setCellValue("Sheet1", "A2", 20);

const result = wb.evaluateFormula("Sheet1", "SUM(A1:A2)");
// 반환값: string | number | boolean | DateValue | null
~~~~

### `evaluate_formula_array(sheet, formula)` / `evaluateFormulaArray(sheet, formula, limits?)`

수식을 배열 수식으로 평가하고 결과의 모든 요소를 행 단위로 반환합니다. 반환
타입은 Rust에서 `Vec<Vec<CellValue>>`, TypeScript에서 `CellValue[][]`입니다.
값이 하나이면 요소가 하나인 행 하나를 반환합니다. 빈 요소는 `CellValue::Empty`
또는 `null`입니다. 오류는 `evaluate_formula`와 같으며, 결과의 요소가
2,097,152개를 넘어도 오류입니다. Rust에서 `FormulaLimits`를 직접 지정하려면
`evaluate_formula_array_with_limits`를 사용하세요.

같은 수식이라도 일반 수식일 때와 배열 수식일 때 값이 다를 수 있으며, 이는
Excel에서도 마찬가지입니다. `A1:A3`에 1, 2, 3이 있으면 여기에서
`SUM(A1:A3*2)`는 12입니다. 일반 수식은 자기 행에 있는 셀만 곱합니다. 행이 없는
`evaluate_formula`는 첫 번째 셀을 사용해 2를 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
for (row, value) in [(1, 1), (2, 2), (3, 3)] {
    wb.set_cell_value("Sheet1", &format!("A{row}"), CellValue::from(value))?;
}

let doubled = wb.evaluate_formula_array("Sheet1", "A1:A3*2")?;
assert_eq!(doubled.len(), 3);
assert_eq!(doubled[2][0], CellValue::Number(6.0));
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setSheetData("Sheet1", [[1], [2], [3]]);

const doubled = wb.evaluateFormulaArray("Sheet1", "A1:A3*2");
// [[2], [4], [6]]
~~~~

### `calculate_all()` / `calculateAll(limits?)`

모든 시트의 수식 셀을 재계산하고 계산된 결과를 각 셀에 기록합니다. 의존성
그래프를 구성한 뒤 Kahn 알고리즘으로 위상 정렬하여 참조 순서대로 계산합니다.
Rust에서 `FormulaLimits`를 직접 지정하려면 `calculate_all_with_limits`를
사용하세요.

SheetKit이 계산할 수 없는 수식은 파일에 저장된 결과를 유지하고, 다른 수식은 그
결과를 읽습니다. 알 수 없는 함수, 다른 워크북에 대한 참조, 데이터 표가 여기에
해당합니다. 유지된 결과는 최신이 아닐 수 있으며, SheetKit은 어떤 셀의 결과를
유지했는지 알려 주지 않습니다. 저장된 결과가 없으면 알 수 없는 함수나 이름은
`#NAME?`, 그 밖의 이런 수식은 `#VALUE!`가 됩니다. 전체 목록은
[알려진 제한 사항](../guide/known-limitations.md#일부-수식은-파일에-저장된-결과를-그대로-유지합니다)을
참고하세요. 채우기로 공유된 수식을 사용하는 셀은 다른 수식과 똑같이 계산됩니다.

여러 셀에 걸친 배열 수식은 한 번 계산하여 모든 셀에 값을 채웁니다. 결과가 행
하나나 열 하나이면 반복하고, 대응하는 요소가 없는 셀은 `#N/A`가 되며, 남는
요소는 버립니다. Excel에서 Ctrl+Shift+Enter로 입력한 이런 수식에 속한 셀은 따로
쓸 수 없습니다. `set_cell_value` / `setCellValue`를 비롯한 setter는 첫 번째 셀도
함께 쓰지 않으면 `InvalidArgument`를 반환합니다. 첫 번째 셀에 쓰면 수식이
교체됩니다.

Excel은 `#CALC!`, `#SPILL!`, `#FIELD!`, `#BLOCKED!`, `#UNKNOWN!`, `#CONNECT!`,
`#PYTHON!`이 있는 셀이 들어 있는 파일을 열지 못합니다. 이런 결과가 나온 수식
셀에는 `#VALUE!`를 저장하지만, 다른 수식은 여전히 실제 코드를 읽습니다.

`FILTER`나 `SORT`처럼 Excel이 결과를 채운 셀(spill)과 함께 저장한 동적 배열은
현재 크기로 재계산합니다. 새로 포함된 셀에는 값이 들어가고, 결과에서 빠진 셀은
빈 셀이 됩니다. 이 셀들을 읽는 수식도 같은 호출에서 계산됩니다. 결과가 여러
셀일 때 채울 자리에 내용이 있는 셀(빈 텍스트 포함), 테이블, 다른 배열이 있거나
결과가 시트 가장자리를 넘으면 배열이 막힙니다. 파일에 저장된 배열 범위 밖에
병합된 셀이 있어도 막힙니다. 스타일만 있는 셀은 막지 않습니다. 배열이 막히면 첫
번째 셀을 읽는 수식은 `#SPILL!`을 읽고, 셀에는 `#VALUE!`가 저장됩니다.
`SEQUENCE(RANDBETWEEN(2,60))`처럼 크기가 난수로 정해지는 배열은 저장된 셀을
유지합니다. 동적 배열이 채우는 셀에는 Excel과 마찬가지로 쓸 수 있습니다. 그러면
그 셀을 비우고 워크북을 다시 계산할 때까지 배열이 막힙니다. 배열이 채운 셀을
비워도 아무것도 바뀌지 않습니다. 첫 번째 셀에 쓰면 수식이 교체되고 나머지 셀은
비워집니다. 자기가 채우는 셀을 읽는 동적 배열은 순환 참조입니다. 서로 의존하는
배열의 결과가 16번 안에 안정되지 않으면, 워크북의 모든 동적 배열이 저장된
결과를 유지합니다. 드물게는 최종 크기에서 순환이 없는데도 이런 배열 때문에
계산이 순환 참조 오류로 끝납니다.

**Rust:**

~~~~ rust
wb.calculate_all()?;
~~~~

**TypeScript:**

~~~~ typescript
wb.calculateAll();
~~~~

순환 참조가 있으면
`Error::CircularReference`(`circular reference detected at ...`)가 반환됩니다.
`calculate_all` / `calculateAll`은 모든 분기의 참조를 세므로 `A1`에 있는
`IF(FALSE,A1,1)`도 순환 참조입니다. `SUM` 같은 함수가 `INDEX`로 범위를 받을
때 행과 열 번호가 상수이면 선택된 범위를 직접 쓴 것과 같이 처리합니다. 번호를
계산해서 구하면 실제로 읽는 셀만 순환 참조를 만들 수 있습니다. `ROW`, `ROWS`,
`COLUMN`, `COLUMNS`는 참조하는 셀의 값에 의존하지 않습니다. 수식 셀이 이어지는
체인의 길이에는 제한이 없지만, 수식 하나 안에서 평가 재귀 깊이는 최대
1,024단계로 제한됩니다. WebAssembly에서는 가중치 기반 스택 상한도 적용됩니다.
자세한 내용은
[WebAssembly에서는 수식 평가 깊이에 상한이 있습니다](../guide/known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)를
참고하세요.


비교 및 변환 규칙
-----------------

 -  숫자는 유효 숫자 15자리로 비교하므로 `0.1+0.2=0.3`은 `TRUE`입니다. 비교
    연산자, `SWITCH`, 조건식이 이 규칙을 사용합니다. 조회 함수, `MODE`,
    `RANK`는 값을 그대로 비교하므로 `MATCH(0.1+0.2,A1:A9,0)`은 0.3이 있는 셀을
    찾지 못합니다.
 -  수식의 마지막 `+`나 `-`에서 반올림 오차만 남으면 결과는 0입니다.
    `0.1+0.2-0.3`은 0이지만 `(0.1+0.2-0.3)`은 5.55E-17입니다. `SUM`과
    `AVERAGE`도 마지막 덧셈을 같은 방식으로 처리합니다.
 -  수식에 쓴 숫자에서 15번째 자리 뒤의 숫자는 0으로 취급합니다.
 -  텍스트는 모든 문자 체계에서 대소문자를 구분하지 않고 비교하며, `"ß"`는
    `"ss"`와 같습니다.
 -  숫자가 필요한 자리에서는 `"12%"`, `"1,234"`, `"(5)"`, `"$5"`, `"12:30"`,
    `"2024-01-02"`, `"1/2/2024"`(1월 2일), `"2 Jan 2024"` 같은 텍스트를
    변환합니다. 모든 컴퓨터에서 같은 형식을 읽습니다.
    [지역 설정에 따라 달라지는 결과](../guide/excel-compatibility.md#지역-설정에-따라-달라지는-결과)를
    참고하세요. `SUM(A1:A9)`처럼 범위에 있는 셀의 텍스트는 변환하지 않습니다.
    `"nan"`이나 `"inf"` 같은 텍스트는 숫자가 아닙니다.
 -  텍스트의 위치와 길이는 UTF-16 코드 유닛 단위로 셉니다. `LEN("😀")`은
    2입니다. `LEFT`와 `RIGHT`는 이런 문자를 1로 셉니다.
 -  텍스트에 연결한 숫자는 유효 숫자를 최대 15자리까지 사용합니다. `1E20&""`는
    `1E+20`입니다. 길이가 20자 이하인 숫자는 지수 표기 없이 씁니다. `&`와
    `CONCATENATE`는 결과를 32,767 코드 유닛에서 자르며, `CONCAT`과 `REPT` 같은
    함수는 더 긴 텍스트에 `#VALUE!`를 반환합니다.
 -  `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`는 유효 숫자 15자리의 값을 기준으로
    계산하므로 `ROUND(1.005,2)`는 `1.01`, `INT(4.1*100)`은 `410`입니다. `MOD`는
    원래 값을 그대로 사용합니다.
 -  인수가 정수여야 하는 자리에서는 소수부를 버립니다. `LEFT`, `RIGHT`,
    `INDEX`, `VLOOKUP`, `ROUND`, `DATE`를 비롯한 많은 함수는 그 전에, 정수보다
    작지만 차이가 2.4E-7 이하인 숫자를 그 정수로 취급합니다. 따라서
    `LEFT("abcdef",3-1E-9)`는 `abc`입니다. `MID`, `CHOOSE`, `OFFSET`,
    `ROUNDUP`, `TRUNC`, `EDATE`는 그렇게 하지 않으므로
    `CHOOSE(3-1E-9,"a","b","c")`는 `b`입니다. `LARGE`는 위치를 올림하고
    `SMALL`은 내림합니다.
 -  함수는 인수 중 첫 번째 오류를 반환합니다. `IF`, `IFS`, `CHOOSE`, `SWITCH`,
    `IFERROR`가 선택하지 않은 분기는 평가하지 않습니다.
 -  `AND`, `OR`, `XOR`는 빈 셀과, `"TRUE"`나 `"FALSE"`가 아닌 텍스트를
    무시합니다. 남은 논리값이 없으면 `#VALUE!`를 반환합니다. 모든 인수를
    평가하므로 `OR(TRUE,1/0)`은 `#DIV/0!`입니다.
 -  `<`, `<=`, `>`, `>=`를 사용한 조건식은 피연산자와 타입이 같은 셀에만
    일치합니다. `"<5"`는 숫자에, `"<b"`는 텍스트에 일치합니다. `"*"`는
    텍스트에만 일치합니다. `">=2/1/2024"` 같은 조건식은 날짜를 비교합니다.
 -  날짜는 Excel의 1900 달력을 따릅니다. `DAY(0)`은 `0`이고
    `DATE(1900,2,29)`는 `60`입니다. 날짜 체계를 벗어난 숫자는 `#NUM!`입니다.
    날짜 함수는 값을 가장 가까운 초로 반올림한 뒤 날짜와 시각을 나눕니다. 날짜
    함수와 조건식은 워크북의 날짜 체계를 사용합니다.
 -  텍스트 값을 정확히 일치로 찾는 `MATCH`, `VLOOKUP`, `HLOOKUP`은 와일드카드
    `*`와 `?`를 지원합니다. 이 문자 자체를 찾으려면 `~*`, `~?`, `~~`로 쓰세요.
 -  근사 조회는 이진 탐색으로 찾고 타입이 같은 값만 비교하므로, 목록이 정렬되어
    있어야 합니다.
 -  `SUMIF`와 `AVERAGEIF`는 마지막 범위의 왼쪽 위 셀부터 첫 번째 범위와 같은
    모양을 적용합니다. `calculate_all` / `calculateAll`은 선택되지 않은 분기의
    호출도 포함해 그 모양 안의 모든 수식 셀을 `operation_dependency_edges`에
    더합니다. 따라서 `SUMIF(C1:C10000,1,B1)`의 `B1`처럼 마지막 범위를 짧게 써도
    비용은 `B1:B10000`과 같습니다. `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`의 범위는
    모양이 모두 같아야 합니다.
 -  시트 이름은 대소문자를 구분하지 않습니다.


이름, 테이블, 배열 구문
-----------------------

수식에서는 함수, 셀, 범위 외에 다음 구문을 사용할 수 있습니다.

| 구문                           | 예시                                     |
| ------------------------------ | ---------------------------------------- |
| 배열 상수                      | `SUM({1,2;3,4})`                         |
| 워크북 또는 시트에 정의된 이름 | `Rate*2`, `Jan!Rate`                     |
| 구조적 참조                    | `SUM(Sales[Qty])`, `[@Qty]*2`            |
| 여러 시트에 걸친 참조          | `SUM(Jan:Mar!A1)`                        |
| 교집합과 합집합                | `SUM(A1:B2 B2:C3)`, `SUM((A1:A2,C1:C2))` |
| 계산된 참조로 만든 범위        | `SUM(A1:INDEX(A:A,5))`                   |
| 함수 값 호출                   | `LAMBDA(x,x+1)(4)`                       |
| 범위나 배열의 값 하나          | `@A1:A3`                                 |
| D1의 배열이 채우는 셀          | `SUM(D1#)`                               |

값 하나가 필요한 자리에 범위가 있으면, 셀에 있는 일반 수식은 동적 배열이
도입되기 전의 Excel처럼 수식의 행이나 열에 있는 셀을 사용합니다. 따라서 2행의
`SUM(A1:A3*2)`는 `A2*2`입니다. `SUMPRODUCT`, `LOOKUP`, `INDEX`, `MMULT` 같은
함수는 일반 수식에서도 배열 인수의 모든 요소를 계산하며, 배열 상수는 항상 모든
요소를 계산합니다.

`TAKE`, `DROP`, `XLOOKUP`, `IFS`, `SWITCH`, `A1#`은 여러 셀을 선택할 수
있습니다. 일반 수식 전체가 이 중 하나이면 수식의 행이나 열에 있는 셀을
반환합니다. 여러 값을 받는 인수 안에서는 모든 셀을 사용합니다.
`SUM(SWITCH(1,1,A1:A2)*2)`는 셀 두 개를 모두 사용합니다.

`@`는 범위에서는 수식의 행이나 열에 있는 셀을, 배열에서는 첫 번째 요소를
선택합니다. 같은 행이나 열에 셀이 없거나, 범위에 행과 열이 여러 개이거나,
합집합이면 `#VALUE!`입니다.

`A1#`은 `A1`의 동적 배열이 현재 채우는 셀을 가리킵니다. Ctrl+Shift+Enter로
입력한 배열 수식에서는 `A1`이 첫 번째 셀이면 전체 범위를, 일반 수식에서는 셀
자체를 가리킵니다. 상수, 빈 셀, 배열의 다른 셀, 범위, 합집합에 사용하면
`#REF!`입니다. `INDIRECT("A1#")`은 동적 배열에서만 동작합니다. 수식에 두
연산자를 모두 쓸 수 있습니다. Excel에서 저장한 파일과 마찬가지로 `@A1:A3`은
`_xlfn.SINGLE(A1:A3)`으로, `A1#`은 `_xlfn.ANCHORARRAY(A1)`로 저장되고 읽힙니다.

테이블의 현재 행을 가리키는 참조도 Excel이 저장하는 형태로 바뀝니다.
`Sales[@Qty]`는 `Sales[[#This Row],[Qty]]`가 됩니다. 테이블 안의 셀에서만 쓸 수
있는 `[@Qty]`와 `[Qty]`에는 테이블 이름도 붙습니다. 스트림 라이터는 워크북의
테이블을 알지 못해 `[@Qty]`를 입력한 그대로 저장하므로, 스트림에는 테이블
이름을 함께 쓰세요.

### 파일에 저장되는 함수 이름

Excel은 Excel 2007 이후에 추가된 함수에 `_xlfn.IFS`처럼 접두사를 붙여 저장하며,
접두사가 없는 이름은 `#NAME?`으로 표시합니다. SheetKit은 셀, 스트림, 정의된
이름, 데이터 유효성 검사, 조건부 서식에 수식을 쓸 때 접두사를 붙입니다. 따라서
`IFS(1,2)`를 설정하면 `get_cell_value` / `getCellValue`는 `_xlfn.IFS(1,2)`를
반환합니다. 두 형태의 계산 결과는 같습니다. 파일에 원래 있던 수식은 바꾸지
않습니다.

함수 이름과 괄호 사이의 공백도 이때 제거합니다. Excel은 파일에 있는
`SUM (A1:A2)`를 `#NAME?`으로 읽고, `SUBTOTAL (9,A1:A2)`가 있는 파일은 열지
못하기 때문입니다. 참조 사이의 공백은 `A1:B2 (B1:C3)`에서처럼 교집합을 뜻하므로
유지합니다. `LOG10`은 셀 주소이기도 하므로 `LOG10 (A1)`도 그대로 둡니다.

`1E308`처럼 지수가 -309~307을 벗어난 숫자가 있는 수식은 `InvalidArgument`로
거부합니다. Excel이 이런 수식이 있는 파일을 손상된 파일로 표시하기 때문입니다.
`evaluate_formula` / `evaluateFormula`는 이런 숫자를 허용합니다.


열 전체와 행 전체 참조
----------------------

수식에서 열 전체 참조(`A:A`, `$A:$C`, `b:a`, `Sheet1!A:B`,
`'My Sheet'!$B:$B`)와 행 전체 참조(`1:1`, `$2:3`, `Sheet1!1:3`)를 사용할 수
있습니다. 열 범위는 1행부터 1,048,576행까지, 행 범위는 `A`열부터 `XFD`열까지를
가리키므로 `ROWS(A:A)`는 1,048,576, `COLUMNS(1:1)`은 16,384를 반환합니다.

`XFD`를 넘는 열(`XFE:XFE`), `0`행, 1,048,576을 넘는 행, `A:B1`, `A:1`, `1:2A`
같은 혼합 형태는 파싱 오류로 실패합니다.

**Rust:**

~~~~ rust
let total = wb.evaluate_formula("Sheet1", "SUM(A:A)")?;
let hits = wb.evaluate_formula("Sheet1", "COUNTIF(Data!B:B,\">100\")")?;
~~~~

**TypeScript:**

~~~~ typescript
const total = wb.evaluateFormula("Sheet1", "SUM(A:A)");
const hits = wb.evaluateFormula("Sheet1", 'COUNTIF(Data!B:B,">100")');
~~~~

신뢰 수준과 관계없이 평가기는 범위 안에서 실제로 값이 들어 있는 셀만
방문합니다. `FormulaLimits`는 셀이 65,536개를 넘는 범위를 사용 중인 셀로 셉니다.
자세한 규칙은 [수식 리소스 제한](#수식-리소스-제한-formulalimits)을 참고하세요.


수식의 빈 셀 처리
-----------------

수식 평가기는 조건 함수, 조회 함수, 비교 연산, 암시적 교집합에서 Excel의 빈 셀
규칙을 따릅니다.

 -  **조건 함수**: `""`는 빈 셀과 빈 텍스트에 일치하고, `"="`은 빈 셀에만,
    `"<>"`는 비어 있지 않은 모든 셀에 일치합니다. 피연산자가 함께 있는
    조건에서는 빈 셀이 `<>`에만 일치합니다.
 -  **조회 함수**: 빈 조회 값은 `0`으로 평가되며, 조회 함수는 조회 범위에서 빈
    셀을 건너뜁니다.
 -  **수식 결과와 비교 연산**: 결과가 빈 값인 수식은 `0`을 저장하며, 비교
    연산에서는 상대 피연산자에 따라 빈 셀을 `0`, `""`, 또는 `FALSE`로
    취급합니다.
 -  **단일 값이 필요한 위치의 범위**: `=A1:A5*2`처럼 단일 값이 기대되는 자리에
    저장된 수식이 범위를 쓰면, `calculate_all` / `calculateAll`은 수식이 위치한
    행이나 열(사각형이면 둘 다)과 겹치는 셀을 선택하고 교집합이 없으면
    `#VALUE!`를 반환합니다. `evaluate_formula` / `evaluateFormula`는 수식이
    위치한 셀이 없으므로 범위의 첫 번째 셀을 읽습니다.

검증된 사례 목록은
[1.1 마이그레이션 가이드의 빈 셀 처리](../guide/migration-v1-1.md#빈-셀-처리)를
참고하세요.


수식 리소스 제한 (FormulaLimits)               {#수식-리소스-제한-formulalimits}
--------------------------------------------------------------------------------

모든 수식 파싱, 편집, 계산 작업은 `FormulaLimits` 예산 안에서 실행됩니다.

 -  **Rust**: `set_cell_formula_with_limits`, `fill_formula_with_limits`,
    `evaluate_formula_with_limits`, `evaluate_formula_array_with_limits`,
    `calculate_all_with_limits`는 마지막 인수로
    `FormulaLimits`를 받습니다. `_with_limits`가 없는 메서드는 워크북의
    [신뢰 수준](../guide/trust-levels.md)에 맞는
    `wb.default_formula_limits()`를 사용합니다.
    `FormulaLimits::secure_default()`와 `FormulaLimits::default()`는
    `untrusted` 기본값을, `FormulaLimits::for_trust(trust)`는 지정한 `Trust`에
    해당하는 프로필을 반환합니다.
 -  **TypeScript**: `setCellFormula`, `fillFormula`, `evaluateFormula`,
    `evaluateFormulaArray`, `calculateAll`은 마지막 인수로 선택적
    `FormulaLimits` 객체를 받으며, 생략한
    필드는 워크북의 기본값을 따릅니다. 지정하는 모든 값은 음수가 아닌 안전한
    정수여야 합니다.

`per_formula_*` 제한은 수식 하나에 적용되고, `operation_*` 제한은 작업 한
번(`calculate_all` / `calculateAll` 전체, `evaluate_formula` /
`evaluateFormula` 호출 한 번, 또는 수식 편집 한 번)에 누적으로 적용됩니다.
`untrusted` 워크북에서 상한을 넘는 값을 지정하면 작업을 시작하기 전에 리소스
제한 오류로 거부됩니다. `trusted` 워크북에서는 `per_formula_nesting_depth`(최대
128)와 `per_formula_binary_chain_depth`(최대 4,096)를 제외하면 상한 없이 명시한
값이 그대로 적용됩니다.

### `FormulaLimits` 필드

`FormulaLimits`의 모든 필드와 Rust 및 TypeScript 타입은 다음과 같습니다.

| 필드 (Rust / TS)                                                | Rust 타입 | TS 타입   | 설명                                                                        |
| --------------------------------------------------------------- | --------- | --------- | --------------------------------------------------------------------------- |
| `per_formula_input_bytes` / `perFormulaInputBytes`              | `u64`     | `number?` | 수식 하나의 UTF-8 텍스트 바이트 수                                          |
| `per_formula_nesting_depth` / `perFormulaNestingDepth`          | `u64`     | `number?` | 수식 하나의 중첩 함수, 괄호, 단항 연산자 깊이                               |
| `per_formula_binary_chain_depth` / `perFormulaBinaryChainDepth` | `u64`     | `number?` | 수식 하나에 연쇄된 이항 연산자 수                                           |
| `per_formula_tokens` / `perFormulaTokens`                       | `u64`     | `number?` | 수식 하나의 토큰 수                                                         |
| `per_formula_ast_nodes` / `perFormulaAstNodes`                  | `u64`     | `number?` | 수식 하나의 파싱된 구문 트리 노드 수                                        |
| `per_formula_read_bytes` / `perFormulaReadBytes`                | `u64`     | `number?` | 수식 하나가 셀 읽기에서 보관할 수 있는 메모리                               |
| `per_formula_output_bytes` / `perFormulaOutputBytes`            | `u64`     | `number?` | 수식 하나가 생성하는 문자열 값 하나의 UTF-8 바이트 수                       |
| `operation_input_bytes` / `operationInputBytes`                 | `u64`     | `number?` | 파싱하거나 검사하는 전체 수식 텍스트 바이트 수                              |
| `operation_tokens` / `operationTokens`                          | `u64`     | `number?` | 파싱된 모든 수식의 전체 토큰 수                                             |
| `operation_ast_nodes` / `operationAstNodes`                     | `u64`     | `number?` | 한 번의 계산 동안 유지하는 전체 구문 트리 노드 수                           |
| `operation_range_cells` / `operationRangeCells`                 | `u64`     | `number?` | 읽은 범위의 전체 셀 수 또는 수식 편집 대상 셀 수                            |
| `operation_dependency_edges` / `operationDependencyEdges`       | `u64`     | `number?` | 계산 순서 정렬 시 수식 셀 간 의존성 그래프 작업량                           |
| `operation_ready_queue_ops` / `operationReadyQueueOps`          | `u64`     | `number?` | 수식 정렬 중 준비 큐 push/pop 횟수(수식당 2회)                              |
| `operation_evaluation_steps` / `operationEvaluationSteps`       | `u64`     | `number?` | 평가한 구문 트리 노드와 함수 내부 반복 단계 수                              |
| `operation_match_work` / `operationMatchWork`                   | `u64`     | `number?` | 비교 횟수, 배열 함수가 만드는 요소 수, 통계 함수의 계산 단계 수             |
| `operation_output_bytes` / `operationOutputBytes`               | `u64`     | `number?` | 평가가 생성하거나 수식 편집이 쓰는 전체 문자열 바이트 수                    |
| `operation_read_bytes` / `operationReadBytes`                   | `u64`     | `number?` | 셀에서 복사하는 전체 텍스트 바이트 수(`operation_output_bytes`와 별도 집계) |

### 기본값, 신뢰 프로필 및 상한

각 필드의 `untrusted` 기본값(`FormulaLimits::secure_default()`), `trusted`
기본값(`FormulaLimits::for_trust(Trust::Trusted)`), `untrusted` 상한은 다음과
같습니다.

| 필드 (Rust / TS)                                                | 기본값 (`untrusted`) | `trusted` | `untrusted` 상한 |
| --------------------------------------------------------------- | -------------------- | --------- | ---------------- |
| `per_formula_input_bytes` / `perFormulaInputBytes`              | 32,768               | 32,768    | 65,536           |
| `per_formula_nesting_depth` / `perFormulaNestingDepth`          | 64                   | 128       | 128              |
| `per_formula_binary_chain_depth` / `perFormulaBinaryChainDepth` | 512                  | 4,096     | 4,096            |
| `per_formula_tokens` / `perFormulaTokens`                       | 16,384               | 65,536    | 65,536           |
| `per_formula_ast_nodes` / `perFormulaAstNodes`                  | 16,384               | 32,768    | 32,768           |
| `per_formula_read_bytes` / `perFormulaReadBytes`                | 256 MiB              | 제한 없음 | 4 GiB            |
| `per_formula_output_bytes` / `perFormulaOutputBytes`            | 1 MiB                | 제한 없음 | 64 MiB           |
| `operation_input_bytes` / `operationInputBytes`                 | 256 MiB              | 제한 없음 | 4 GiB            |
| `operation_tokens` / `operationTokens`                          | 268,435,456          | 제한 없음 | 4,294,967,296    |
| `operation_ast_nodes` / `operationAstNodes`                     | 16,777,216           | 제한 없음 | 67,108,864       |
| `operation_range_cells` / `operationRangeCells`                 | 268,435,456          | 제한 없음 | 4,294,967,296    |
| `operation_dependency_edges` / `operationDependencyEdges`       | 67,108,864           | 제한 없음 | 1,073,741,824    |
| `operation_ready_queue_ops` / `operationReadyQueueOps`          | 8,388,608            | 제한 없음 | 33,554,432       |
| `operation_evaluation_steps` / `operationEvaluationSteps`       | 67,108,864           | 제한 없음 | 1,073,741,824    |
| `operation_match_work` / `operationMatchWork`                   | 4,294,967,296        | 제한 없음 | 68,719,476,736   |
| `operation_output_bytes` / `operationOutputBytes`               | 1 GiB                | 제한 없음 | 16 GiB           |
| `operation_read_bytes` / `operationReadBytes`                   | 4 GiB                | 제한 없음 | 64 GiB           |

### 예산 집계와 실패 동작

수식 예산은 다음 규칙에 따라 집계되고 실패 시 처리됩니다.

 -  **수식 개수 사전 검사**: `calculate_all`은 수식을 파싱하기 전에 수식 셀
    개수를 세고 수식마다 `operation_ready_queue_ops` 2회를 검사합니다.
    `untrusted` 기본값에서는 계산 한 번에 최대 4,194,304개의 수식을 처리합니다.
 -  **범위 셀 수 기준 계산**: 범위를 읽기 전에 `operation_range_cells`를
    차감하고, 집계 대상 셀마다 `per_formula_read_bytes`에서 `CellValue` 슬롯
    1개(64비트 빌드 기준 32바이트)를 차감합니다. 셀이 65,536개 이하인 범위는 빈
    셀을 포함한 전체 넓이로 셉니다. `A:D`처럼 더 큰 범위는 사용 중인 셀 수에, 이
    범위에 사용 중인 셀이 없는 저장된 행의 수와 읽기 자체에 대한 64를 더해
    셉니다. 따라서 `untrusted` 기본값에서는 계산 한 번에 행이 1,000개이고 열이
    네 개인 표를 `A:D`로 약 65,000번 읽을 수 있습니다.
 -  **배열**: 배열 하나의 요소는 `trusted` 워크북에서도 최대 2,097,152개입니다.
    계산이 생성하는 요소는 `operation_output_bytes`에 더하며, 배열에 있는
    텍스트는 한 번에 이 제한의 4분의 1까지 사용할 수 있습니다. 함수 하나는
    배열에서 숫자를 최대 16,777,216개까지 받습니다. 셀 범위는 이 개수에
    포함하지 않습니다.
 -  **정의된 이름**: 이름을 사용할 때마다 그 이름의 수식 텍스트를
    `operation_input_bytes`에, 노드를 `per_formula_ast_nodes`에 더합니다.
 -  **재귀 깊이 제한**: 네이티브 Rust와 Node.js에서는 수식 하나 안의 평가 재귀
    깊이가 `1,024`단계로 제한됩니다. WebAssembly에서는 JavaScript 엔진 스택을
    넘기기 전에 중단되도록 활성 재귀 프레임에 가중치 합계 `2,600` 상한이 추가로
    적용됩니다. 자세한 내용은
    [WebAssembly에서는 수식 평가 깊이에 상한이 있습니다](../guide/known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)를
    참고하세요.
 -  **오류 디멘션**: 제한을 넘으면 Rust에서는 `Error::ResourceLimitExceeded`,
    TypeScript에서는 `ResourceLimitError`(`isResourceLimitError`로 판별)가
    발생합니다. `per_formula_read_bytes` 초과는 `retained_bytes`를,
    `per_formula_output_bytes`·`operation_output_bytes`·`operation_read_bytes`
    초과는 `output_bytes`를, 수식 개수 초과는 `operation_count`를 보고합니다.
    실패한 작업은 어떤 셀도 변경하지 않습니다.
 -  **신뢰 안내 문구**: 초과한 제한이 `untrusted` 기본값과 같으면 오류 메시지
    끝에 [안내 문구](../guide/trust-levels.md#제한-오류의-안내-문구)가 붙습니다.

### 계산 한 번에 걸리는 시간

제한은 시간이 아니라 작업량을 셉니다. `untrusted` 기본값에서는 계산 한 번에 CPU
시간이 약 30초까지 걸릴 수 있습니다. 확인한 수식 가운데 가장 느린 것은 배열에
대한 정확히 일치 조회입니다. 요소 1,000,000개에서 값 4,000개를 찾는 `XMATCH`는
Apple M 시리즈 컴퓨터에서 약 25초 뒤에 제한 오류로 끝났습니다. 더 일찍
중단하려면 `operation_match_work` / `operationMatchWork`를 낮추세요. 많은
범위를 더하는 계산이라면 `operation_range_cells` / `operationRangeCells`도
낮추세요. `trusted` 워크북에는 두 제한이 모두 없습니다.

`untrusted` 기본값은 대용량 워크북을 허용하도록 설정되어 있으므로, 신뢰할 수
없는 파일을 평가할 때는 더 낮은 제한을 전달하세요. 보수적인 제한 예시는
[신뢰할 수 없는 파일 다루기](../guide/migration-v1-1.md#신뢰할-수-없는-파일-다루기)를
참고하세요.

**Rust:**

~~~~ rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_range_cells: 1_000_000,
    operation_output_bytes: 64 * 1024 * 1024,
    ..wb.default_formula_limits()
};
wb.calculate_all_with_limits(limits)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.calculateAll({
  operationRangeCells: 1_000_000,
  operationOutputBytes: 64 * 1024 * 1024,
});
~~~~


사용자 정의 셀 데이터 제공자
----------------------------

Rust에서 수식 평가기는 `sheetkit_core::formula::CellDataProvider` 트레이트를
통해 셀을 읽습니다. 워크북 메서드는 내장 구현을 사용하며, 직접 관리하는
데이터로 수식을 계산하려면 이 트레이트를 구현한 뒤
`sheetkit_core::formula::evaluate`를 호출하세요.

`occupied_cells`를 구현하면 평가기가 큰 범위에서 값이 있는 셀만 읽을 수
있습니다.

~~~~ rust
fn occupied_cells(
    &self,
    sheet: &str,
    area: CellArea,
    out: &mut Vec<(u32, u32)>,
) -> Result<OccupiedCells>;
~~~~

구현체는 1부터 시작하는 포함 범위인 `area`(`CellArea`) 안에서
`CellValue::Empty`가 아닌 값으로 읽힐 수 있는 모든 셀의 `(col, row)` 좌표를 행
우선 순서(행, 그다음 열)로 `out`에 추가하고 `OccupiedCells::Listed`를 반환해야
합니다. 추가하지 않은 위치는 `Empty`로 읽혀야 하며 수식을 포함해서는 안 됩니다.
불필요한 좌표를 추가로 넣는 것은 허용됩니다. `out`은 `try_reserve`로 확장하고
할당에 실패하면 오류를 반환하세요.

기본 구현은 `OccupiedCells::Unsupported`를 반환하며, 이 경우 평가기는 범위 안의
모든 좌표마다 `get_cell`을 호출합니다(시트 전체 범위 하나에 17,179,869,184회
호출). 수식에 큰 범위나 열 전체 참조가 포함된다면 `occupied_cells`를 구현하세요.

일부 저수준 공개 도우미(`Evaluator::expand_range`,
`Evaluator::flatten_args_to_values`,
`functions::collect_criteria_range_values`, `build_dependency_graph`,
`build_dependency_graph_from_parsed`)는 여전히 범위의 모든 좌표를 조회합니다.
내장 수식 함수와 `calculate_all`은 이 도우미들을 사용하지 않습니다.
`flatten_args_to_values`와 `collect_criteria_range_values`는 1.3부터 deprecated
상태이며, 두 그래프 함수는 2.0에서 제거될 예정입니다.

사용자 정의 제공자는 1900 날짜 체계로 평가합니다. 1904 체계를 사용하려면
`Evaluator::with_date_system`을 호출하세요. 양 끝이 서로 다른 시트를 가리키는
범위는 `#REF!`입니다.


지원 함수
---------

SheetKit은 480개 함수를 계산합니다. 함수 이름은 대소문자를 구분하지 않으며, 알
수 없는 이름은 `#NAME?`으로 평가됩니다. 인수와 결과는 Excel과 같습니다. 결과가
다른 경우는
[Excel 호환성](../guide/excel-compatibility.md#excel-16-118과-비교해-확인한-차이)에,
SheetKit에 없는 Excel 함수는
[알려진 제한 사항](../guide/known-limitations.md#일부-수식은-파일에-저장된-결과를-그대로-유지합니다)에
정리되어 있습니다.

### 수학 및 삼각 함수

`ABS`, `ACOS`, `ACOSH`, `ACOT`, `ACOTH`, `AGGREGATE`, `ARABIC`, `ASIN`, `ASINH`,
`ATAN`, `ATAN2`, `ATANH`, `BASE`, `CEILING`, `CEILING.MATH`, `CEILING.PRECISE`,
`COMBIN`, `COMBINA`, `COS`, `COSH`, `COT`, `COTH`, `CSC`, `CSCH`, `DECIMAL`,
`DEGREES`, `EVEN`, `EXP`, `FACT`, `FACTDOUBLE`, `FLOOR`, `FLOOR.MATH`,
`FLOOR.PRECISE`, `GCD`, `INT`, `ISO.CEILING`, `LCM`, `LN`, `LOG`, `LOG10`,
`MDETERM`, `MINVERSE`, `MMULT`, `MOD`, `MROUND`, `MULTINOMIAL`, `MUNIT`, `ODD`,
`PERCENTOF`, `PI`, `POWER`, `PRODUCT`, `QUOTIENT`, `RADIANS`, `RAND`,
`RANDARRAY`, `RANDBETWEEN`, `ROMAN`, `ROUND`, `ROUNDDOWN`, `ROUNDUP`, `SEC`,
`SECH`, `SEQUENCE`, `SERIESSUM`, `SIGN`, `SIN`, `SINH`, `SQRT`, `SQRTPI`,
`SUBTOTAL`, `SUM`, `SUMIF`, `SUMIFS`, `SUMPRODUCT`, `SUMSQ`, `SUMX2MY2`,
`SUMX2PY2`, `SUMXMY2`, `TAN`, `TANH`, `TRUNC`

### 통계 함수

`AVEDEV`, `AVERAGE`, `AVERAGEA`, `AVERAGEIF`, `AVERAGEIFS`, `BETA.DIST`,
`BETA.INV`, `BETADIST`, `BETAINV`, `BINOM.DIST`, `BINOM.DIST.RANGE`,
`BINOM.INV`, `BINOMDIST`, `CHIDIST`, `CHIINV`, `CHISQ.DIST`, `CHISQ.DIST.RT`,
`CHISQ.INV`, `CHISQ.INV.RT`, `CHISQ.TEST`, `CHITEST`, `CONFIDENCE`,
`CONFIDENCE.NORM`, `CONFIDENCE.T`, `CORREL`, `COUNT`, `COUNTA`, `COUNTBLANK`,
`COUNTIF`, `COUNTIFS`, `COVAR`, `COVARIANCE.P`, `COVARIANCE.S`, `CRITBINOM`,
`DEVSQ`, `EXPON.DIST`, `EXPONDIST`, `F.DIST`, `F.DIST.RT`, `F.INV`, `F.INV.RT`,
`F.TEST`, `FDIST`, `FINV`, `FISHER`, `FISHERINV`, `FORECAST`, `FORECAST.LINEAR`,
`FREQUENCY`, `FTEST`, `GAMMA`, `GAMMA.DIST`, `GAMMA.INV`, `GAMMADIST`,
`GAMMAINV`, `GAMMALN`, `GAMMALN.PRECISE`, `GAUSS`, `GEOMEAN`, `GROWTH`,
`HARMEAN`, `HYPGEOM.DIST`, `HYPGEOMDIST`, `INTERCEPT`, `KURT`, `LARGE`,
`LINEST`, `LOGEST`, `LOGINV`, `LOGNORM.DIST`, `LOGNORM.INV`, `LOGNORMDIST`,
`MAX`, `MAXA`, `MAXIFS`, `MEDIAN`, `MIN`, `MINA`, `MINIFS`, `MODE`, `MODE.MULT`,
`MODE.SNGL`, `NEGBINOM.DIST`, `NEGBINOMDIST`, `NORM.DIST`, `NORM.INV`,
`NORM.S.DIST`, `NORM.S.INV`, `NORMDIST`, `NORMINV`, `NORMSDIST`, `NORMSINV`,
`PEARSON`, `PERCENTILE`, `PERCENTILE.EXC`, `PERCENTILE.INC`, `PERCENTRANK`,
`PERCENTRANK.EXC`, `PERCENTRANK.INC`, `PERMUT`, `PERMUTATIONA`, `PHI`,
`POISSON`, `POISSON.DIST`, `PROB`, `QUARTILE`, `QUARTILE.EXC`, `QUARTILE.INC`,
`RANK`, `RANK.AVG`, `RANK.EQ`, `RSQ`, `SKEW`, `SKEW.P`, `SLOPE`, `SMALL`,
`STANDARDIZE`, `STDEV`, `STDEV.P`, `STDEV.S`, `STDEVA`, `STDEVP`, `STDEVPA`,
`STEYX`, `T.DIST`, `T.DIST.2T`, `T.DIST.RT`, `T.INV`, `T.INV.2T`, `T.TEST`,
`TDIST`, `TINV`, `TREND`, `TRIMMEAN`, `TTEST`, `VAR`, `VAR.P`, `VAR.S`, `VARA`,
`VARP`, `VARPA`, `WEIBULL`, `WEIBULL.DIST`, `Z.TEST`, `ZTEST`

### 논리 함수와 LAMBDA

`AND`, `BYCOL`, `BYROW`, `FALSE`, `IF`, `IFERROR`, `IFNA`, `IFS`, `LAMBDA`,
`LET`, `MAKEARRAY`, `MAP`, `NOT`, `OR`, `REDUCE`, `SCAN`, `SWITCH`, `TRUE`,
`XOR`

### 찾기, 참조, 배열 함수

`ADDRESS`, `AREAS`, `CHOOSE`, `CHOOSECOLS`, `CHOOSEROWS`, `COLUMN`, `COLUMNS`,
`DROP`, `EXPAND`, `FILTER`, `FORMULATEXT`, `HLOOKUP`, `HSTACK`, `HYPERLINK`,
`INDEX`, `INDIRECT`, `LOOKUP`, `MATCH`, `OFFSET`, `ROW`, `ROWS`, `SORT`,
`SORTBY`, `TAKE`, `TOCOL`, `TOROW`, `TRANSPOSE`, `TRIMRANGE`, `UNIQUE`,
`VLOOKUP`, `VSTACK`, `WRAPCOLS`, `WRAPROWS`, `XLOOKUP`, `XMATCH`

### 텍스트 함수

`ARRAYTOTEXT`, `BAHTTEXT`, `CHAR`, `CLEAN`, `CODE`, `CONCAT`, `CONCATENATE`,
`EXACT`, `FIND`, `FIXED`, `LEFT`, `LEN`, `LOWER`, `MID`, `NUMBERVALUE`,
`PROPER`, `REPLACE`, `REPT`, `RIGHT`, `SEARCH`, `SUBSTITUTE`, `T`, `TEXT`,
`TEXTAFTER`, `TEXTBEFORE`, `TEXTJOIN`, `TEXTSPLIT`, `TRIM`, `UNICHAR`,
`UNICODE`, `UPPER`, `VALUE`, `VALUETOTEXT`

### 날짜 및 시각 함수

`DATE`, `DATEDIF`, `DATEVALUE`, `DAY`, `DAYS`, `DAYS360`, `EDATE`, `EOMONTH`,
`HOUR`, `ISOWEEKNUM`, `MINUTE`, `MONTH`, `NETWORKDAYS`, `NETWORKDAYS.INTL`,
`NOW`, `SECOND`, `TIME`, `TIMEVALUE`, `TODAY`, `WEEKDAY`, `WEEKNUM`, `WORKDAY`,
`WORKDAY.INTL`, `YEAR`, `YEARFRAC`

### 정보 함수

`CELL`, `ERROR.TYPE`, `ISBLANK`, `ISERR`, `ISERROR`, `ISEVEN`, `ISFORMULA`,
`ISLOGICAL`, `ISNA`, `ISNONTEXT`, `ISNUMBER`, `ISODD`, `ISOMITTED`, `ISREF`,
`ISTEXT`, `N`, `NA`, `SHEET`, `SHEETS`, `TYPE`

### 재무 함수

`ACCRINT`, `ACCRINTM`, `AMORDEGRC`, `AMORLINC`, `COUPDAYBS`, `COUPDAYS`,
`COUPDAYSNC`, `COUPNCD`, `COUPNUM`, `COUPPCD`, `CUMIPMT`, `CUMPRINC`, `DB`,
`DDB`, `DISC`, `DOLLARDE`, `DOLLARFR`, `DURATION`, `EFFECT`, `FV`, `FVSCHEDULE`,
`INTRATE`, `IPMT`, `IRR`, `ISPMT`, `MDURATION`, `MIRR`, `NOMINAL`, `NPER`,
`NPV`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `PDURATION`, `PMT`,
`PPMT`, `PRICE`, `PRICEDISC`, `PRICEMAT`, `PV`, `RATE`, `RECEIVED`, `RRI`,
`SLN`, `SYD`, `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `VDB`, `XIRR`, `XNPV`,
`YIELD`, `YIELDDISC`, `YIELDMAT`

### 공학 함수

`BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`, `BIN2DEC`, `BIN2HEX`, `BIN2OCT`,
`BITAND`, `BITLSHIFT`, `BITOR`, `BITRSHIFT`, `BITXOR`, `COMPLEX`, `CONVERT`,
`DEC2BIN`, `DEC2HEX`, `DEC2OCT`, `DELTA`, `ERF`, `ERF.PRECISE`, `ERFC`,
`ERFC.PRECISE`, `GESTEP`, `HEX2BIN`, `HEX2DEC`, `HEX2OCT`, `IMABS`, `IMAGINARY`,
`IMARGUMENT`, `IMCONJUGATE`, `IMCOS`, `IMCOSH`, `IMCOT`, `IMCSC`, `IMCSCH`,
`IMDIV`, `IMEXP`, `IMLN`, `IMLOG10`, `IMLOG2`, `IMPOWER`, `IMPRODUCT`, `IMREAL`,
`IMSEC`, `IMSECH`, `IMSIN`, `IMSINH`, `IMSQRT`, `IMSUB`, `IMSUM`, `IMTAN`,
`OCT2BIN`, `OCT2DEC`, `OCT2HEX`

### 데이터베이스 함수

`DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`,
`DSTDEVP`, `DSUM`, `DVAR`, `DVARP`

### 개별 함수 참고 사항

 -  `CELL`은 `address`, `col`, `row`, `contents`, `type` 유형을 지원합니다.
    `address`는 같은 시트의 셀에만 사용할 수 있습니다.
 -  `DATE`는 결과 날짜가 `1899-12-31`(시리얼 `0`) 이전이거나 `9999-12-31`
    이후일 때, 그리고 월이 1900년 1월보다 앞설 때 `#NUM!`을 반환합니다.
    `DATE(1900, 1, 0)`은 `0`을 반환합니다. 소수부가 있는 음수 월과 일은 작은
    쪽 정수로 내림합니다. Excel과 마찬가지로 -32768~32767을 벗어난 일(day)은
    32767로 취급합니다.
 -  `LAMBDA`는 정의된 이름을 통해 자기 자신을 최대 5,001단계까지 호출할 수
    있습니다.
 -  `RAND`, `RANDBETWEEN`, `RANDARRAY`는 계산할 때마다 새 값을 반환합니다.
 -  `PMT`, `PV`, `FV`, `NPER`, `RATE`, `IPMT`, `PPMT`에서 0이 아닌 납입 시점
    유형은 모두 기간 초 납입을 뜻합니다.
 -  `TEXT`는 255 UTF-16 코드 유닛보다 긴 서식 코드에 `#VALUE!`를 반환합니다.
 -  `XMATCH`와 `XLOOKUP`은 일치 모드 3(정규식)을 지원하지 않습니다.

### `TODAY`와 `NOW`

`TODAY()`와 `NOW()`는 `jiff::tz::TimeZone::system()`으로 로컬 시간대를
조회합니다.

 -  **5분 캐시**: 성공한 시간대 조회 결과는 최대 5분 동안 캐시됩니다. 이전에
    캐시된 시간대를 재사용하지 않으려면 프로세스를 시작하기 전에 `TZ` 환경
    변수를 설정하세요.
 -  **조회 순서**: 캐시가 비어 있거나 만료되면 `jiff`는 Windows를 포함한 모든
    플랫폼에서 `TZ`를 먼저 확인한 뒤 플랫폼 설정을 조회하며, 선택된 시간대
    데이터베이스(번들 포함 가능)에서 시간대 이름을 해석합니다.
 -  **대체 동작**: 해석할 수 없는 `TZ` 값이나 실패한 플랫폼 조회는 캐시되지
    않으며, UTC처럼 동작하는 `Etc/Unknown`으로 처리됩니다.
 -  **플랫폼 참고 사항**: Windows에서는 `jiff`가 Windows 시간대 키를 IANA
    시간대로 매핑하며, Windows의 자동 일광 절약 시간제(DST) 조정을 끈 상태의
    동작은 검증되지 않았습니다.
 -  **시계 범위**: 1970년 이전이거나 `jiff`의 instant
    범위(`-009999-01-02T01:59:59Z`~`9999-12-30T22:00:00.999999999Z`)를 벗어난
    시스템 시계는 `#NUM!`을 반환합니다.
