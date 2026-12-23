수식 평가
=========

SheetKit은 nom 기반 파서로 수식을 구문 트리로 변환한 뒤, 워크북 데이터나 사용자
정의 `CellDataProvider`를 기준으로 수식을 평가합니다. 수식 엔진은 9개 범주에
걸쳐 164개 Excel 함수를 지원합니다.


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

| 결과      | 원인                                                                                                    |
| --------- | ------------------------------------------------------------------------------------------------------- |
| `#NAME?`  | 알 수 없는 함수나 이름. 정의된 이름은 해석하지 않으며, `Rate1`처럼 셀을 가리키지 않는 텍스트도 마찬가지 |
| `#VALUE!` | 잘못된 인수 개수, 또는 숫자가 필요한 자리에 있는 텍스트                                                 |
| `#REF!`   | 존재하지 않는 시트나 시트 범위를 벗어난 셀에 대한 참조                                                  |
| `#NUM!`   | 유한한 숫자가 아닌 결과, 또는 함수의 정의역을 벗어난 인수                                               |
| 모든 코드 | 수식이 읽은 오류 셀이나 오류 인수                                                                       |

구문 오류, 순환 참조, 제한 초과는 Rust에서 `Err`를 반환하고 TypeScript에서
오류를 던집니다. `IFERROR`와 `IFNA`는 표의 결과를 처리하지만 이러한 실패는
처리하지 않습니다.

평가 대상이 참조하는 각 수식은 한 번씩 평가됩니다. 단,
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

### `calculate_all()` / `calculateAll(limits?)`

모든 시트의 수식 셀을 재계산하고 계산된 결과를 각 셀에 기록합니다. 의존성
그래프를 구성한 뒤 Kahn 알고리즘으로 위상 정렬하여 참조 순서대로 계산합니다.
Rust에서 `FormulaLimits`를 직접 지정하려면 `calculate_all_with_limits`를
사용하세요.

SheetKit이 계산할 수 없는 수식은 파일에 저장된 결과를 유지하고, 다른 수식은 그
결과를 읽습니다. 알 수 없는 함수, 정의된 이름, 구조적 참조, 배열 상수, 다른
워크북 참조, 배열 평가가 필요한 수식이 여기에 해당합니다. 유지된 결과는 최신이
아닐 수 있으며, SheetKit은 어떤 셀의 결과를 유지했는지 알려 주지 않습니다. 전체
목록은
[알려진 제한 사항](../guide/known-limitations.md#일부-수식은-파일에-저장된-결과를-그대로-유지합니다)을
참고하세요. 채우기로 공유된 수식을 사용하는 셀은 다른 수식과 똑같이 계산됩니다.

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
 -  텍스트는 모든 문자 체계에서 대소문자를 구분하지 않고 비교합니다.
 -  텍스트에 연결한 숫자는 유효 숫자를 최대 15자리까지 사용합니다. `1E20&""`는
    `1E+20`입니다. 길이가 20자 이하인 숫자는 지수 표기 없이 씁니다.
 -  `"nan"`이나 `"inf"` 같은 텍스트는 숫자가 아닙니다.
 -  `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `FLOOR`, `CEILING`, `INT`는 유효 숫자
    15자리의 값을 기준으로 계산하므로 `ROUND(1.005,2)`는 `1.01`,
    `INT(4.1*100)`은 `410`입니다. `MOD`는 원래 값을 그대로 사용합니다.
 -  함수는 인수 중 첫 번째 오류를 반환합니다. `IF`, `IFS`, `CHOOSE`, `SWITCH`,
    `IFERROR`가 선택하지 않은 분기는 평가하지 않습니다.
 -  `AND`, `OR`, `XOR`는 빈 셀과, `"TRUE"`나 `"FALSE"`가 아닌 텍스트를
    무시합니다. 남은 논리값이 없으면 `#VALUE!`를 반환합니다. 모든 인수를
    평가하므로 `OR(TRUE,1/0)`은 `#DIV/0!`입니다.
 -  `<`, `<=`, `>`, `>=`를 사용한 조건식은 피연산자와 타입이 같은 셀에만
    일치합니다. `"<5"`는 숫자에, `"<b"`는 텍스트에 일치합니다. `"*"`는
    텍스트에만 일치합니다.
 -  날짜는 Excel의 1900 달력을 따릅니다. `DAY(0)`은 `0`이고
    `DATE(1900,2,29)`는 `60`입니다. 날짜 체계를 벗어난 숫자는 `#NUM!`입니다.
    날짜 함수는 값을 가장 가까운 초로 반올림한 뒤 날짜와 시각을 나눕니다.
 -  텍스트 값을 정확히 일치로 찾는 `MATCH`, `VLOOKUP`, `HLOOKUP`은 와일드카드
    `*`와 `?`를 지원합니다. 이 문자 자체를 찾으려면 `~*`, `~?`, `~~`로 쓰세요.
 -  `SUMIF`와 `AVERAGEIF`는 마지막 범위의 왼쪽 위 셀부터 첫 번째 범위와 같은
    모양을 적용합니다. `calculate_all` / `calculateAll`은 선택되지 않은 분기의
    호출도 포함해 그 모양 안의 모든 수식 셀을 `operation_dependency_edges`에
    더합니다. 따라서 `SUMIF(C1:C10000,1,B1)`의 `B1`처럼 마지막 범위를 짧게 써도
    비용은 `B1:B10000`과 같습니다.
 -  `">=2/1/2024"` 같은 조건식은 날짜를 비교합니다. `YYYY-MM-DD`와 `MM/DD/YYYY`
    형식을 인식합니다.
 -  시트 이름은 대소문자를 구분하지 않습니다. 함수 접두사 `_xlfn.`과 `_xlws.`는
    무시합니다.
 -  날짜 함수와 조건식은 워크북의 날짜 체계를 사용합니다.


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
방문합니다. 다만 `FormulaLimits`는 셀을 읽기 전에 사각형 범위의 전체 셀 수로
사용량을 계산합니다. 자세한 규칙은
[수식 리소스 제한](#수식-리소스-제한-formulalimits)을 참고하세요.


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
    `evaluate_formula_with_limits`, `calculate_all_with_limits`는 마지막 인수로
    `FormulaLimits`를 받습니다. `_with_limits`가 없는 메서드는 워크북의
    [신뢰 수준](../guide/trust-levels.md)에 맞는
    `wb.default_formula_limits()`를 사용합니다.
    `FormulaLimits::secure_default()`와 `FormulaLimits::default()`는
    `untrusted` 기본값을, `FormulaLimits::for_trust(trust)`는 지정한 `Trust`에
    해당하는 프로필을 반환합니다.
 -  **TypeScript**: `setCellFormula`, `fillFormula`, `evaluateFormula`,
    `calculateAll`은 마지막 인수로 선택적 `FormulaLimits` 객체를 받으며, 생략한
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
| `per_formula_read_bytes` / `perFormulaReadBytes`                | `u64`     | `number?` | 수식 하나가 셀 읽기에서 보관하는 메모리(범위 넓이 기준)                     |
| `per_formula_output_bytes` / `perFormulaOutputBytes`            | `u64`     | `number?` | 수식 하나가 생성하는 문자열 값 하나의 UTF-8 바이트 수                       |
| `operation_input_bytes` / `operationInputBytes`                 | `u64`     | `number?` | 파싱하거나 검사하는 전체 수식 텍스트 바이트 수                              |
| `operation_tokens` / `operationTokens`                          | `u64`     | `number?` | 파싱된 모든 수식의 전체 토큰 수                                             |
| `operation_ast_nodes` / `operationAstNodes`                     | `u64`     | `number?` | 한 번의 계산 동안 유지하는 전체 구문 트리 노드 수                           |
| `operation_range_cells` / `operationRangeCells`                 | `u64`     | `number?` | 읽은 범위 넓이의 전체 셀 수 또는 수식 편집 대상 셀 수                       |
| `operation_dependency_edges` / `operationDependencyEdges`       | `u64`     | `number?` | 계산 순서 정렬 시 수식 셀 간 의존성 그래프 작업량                           |
| `operation_ready_queue_ops` / `operationReadyQueueOps`          | `u64`     | `number?` | 수식 정렬 중 준비 큐 push/pop 횟수(수식당 2회)                              |
| `operation_evaluation_steps` / `operationEvaluationSteps`       | `u64`     | `number?` | 평가한 구문 트리 노드와 함수 내부 반복 단계 수                              |
| `operation_match_work` / `operationMatchWork`                   | `u64`     | `number?` | 와일드카드와 조건 비교 작업량                                               |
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
 -  **범위 넓이 기준 계산**: 범위를 읽기 전에 빈 셀을 포함하여 사각형 안의
    셀마다 `operation_range_cells` 1칸과 `per_formula_read_bytes`의 `CellValue`
    슬롯 1개(64비트 빌드 기준 32바이트)를 차감합니다. `untrusted` 워크북에서 열
    전체 참조 하나(`1,048,576`개 셀)는 `1,048,576` 범위 셀과 `32 MiB`의
    `per_formula_read_bytes`를 사용합니다. 기본값에서는 수식 하나당 열 전체
    참조 약 8개, 계산 한 번당 약 256개를 읽을 수 있으며, 시트 전체
    범위(`A1:XFD1048576`)는 셀을 읽기 전에 거부됩니다. 행 전체 참조 하나는
    `16,384`칸을 사용합니다.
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


지원 함수 (164개)
-----------------

함수 이름은 대소문자를 구분하지 않으며, 지원하지 않는 함수 이름은 `#NAME?`으로
평가됩니다. 함수 호출 외에도 셀 참조(`A1`, `$B$2`), 범위 참조(`A1:C10`), 열
전체 및 행 전체 참조(`A:A`, `1:1`), 다른 시트 참조(`Sheet2!A1`), 표준
연산자(`+`, `-`, `*`, `/`, `^`, `&`, 비교 연산자)를 지원합니다.

### 수학 함수 (24개)

| 함수          | 설명                        |
| ------------- | --------------------------- |
| `SUM`         | 값의 합계                   |
| `ABS`         | 절댓값                      |
| `INT`         | 가장 가까운 정수로 내림     |
| `ROUND`       | 지정한 자릿수로 반올림      |
| `MOD`         | 나눗셈의 나머지             |
| `POWER`       | 거듭제곱                    |
| `SQRT`        | 양의 제곱근                 |
| `SUMIF`       | 조건부 합계                 |
| `SUMIFS`      | 다중 조건부 합계            |
| `ROUNDUP`     | 0에서 먼 방향으로 올림      |
| `ROUNDDOWN`   | 0에 가까운 방향으로 내림    |
| `CEILING`     | 지정한 배수로 올림          |
| `FLOOR`       | 지정한 배수로 내림          |
| `SIGN`        | 숫자의 부호(`-1`, `0`, `1`) |
| `RAND`        | `0`과 `1` 사이의 난수       |
| `RANDBETWEEN` | 두 경계 사이의 정수 난수    |
| `PI`          | 원주율                      |
| `LOG`         | 지정한 밑의 로그            |
| `LOG10`       | 상용 로그                   |
| `LN`          | 자연 로그                   |
| `EXP`         | `e`의 거듭제곱              |
| `PRODUCT`     | 값의 곱                     |
| `QUOTIENT`    | 나눗셈의 정수 몫            |
| `FACT`        | 팩토리얼(`171`부터 `#NUM!`) |

### 통계 함수 (15개)

| 함수         | 설명                   |
| ------------ | ---------------------- |
| `AVERAGE`    | 산술 평균              |
| `COUNT`      | 숫자 셀 개수           |
| `COUNTA`     | 비어 있지 않은 셀 개수 |
| `MIN`        | 최솟값                 |
| `MAX`        | 최댓값                 |
| `AVERAGEIF`  | 조건부 산술 평균       |
| `AVERAGEIFS` | 다중 조건부 산술 평균  |
| `COUNTBLANK` | 빈 셀 개수             |
| `COUNTIF`    | 조건부 셀 개수         |
| `COUNTIFS`   | 다중 조건부 셀 개수    |
| `MEDIAN`     | 중앙값                 |
| `MODE`       | 최빈값                 |
| `LARGE`      | N번째 큰 값            |
| `SMALL`      | N번째 작은 값          |
| `RANK`       | 목록에서의 순위        |

### 논리 함수 (11개)

| 함수      | 설명                        |
| --------- | --------------------------- |
| `IF`      | 조건 분기                   |
| `AND`     | 논리곱                      |
| `OR`      | 논리합                      |
| `NOT`     | 논리 부정                   |
| `TRUE`    | `TRUE` 논리 상수            |
| `FALSE`   | `FALSE` 논리 상수           |
| `IFERROR` | 수식 오류 시 대체값 반환    |
| `IFNA`    | `#N/A` 오류 시 대체값 반환  |
| `IFS`     | 다중 조건 분기              |
| `SWITCH`  | 값 일치 기반 다중 분기 선택 |
| `XOR`     | 배타적 논리합               |

### 텍스트 및 변환 함수 (19개)

| 함수          | 설명                                                                                          |
| ------------- | --------------------------------------------------------------------------------------------- |
| `LEN`         | 문자열 길이                                                                                   |
| `LOWER`       | 소문자 변환                                                                                   |
| `UPPER`       | 대문자 변환                                                                                   |
| `TRIM`        | 앞뒤 공백과 반복된 공백 제거(공백 문자만 해당)                                                |
| `LEFT`        | 왼쪽에서 지정한 수만큼 문자 추출                                                              |
| `RIGHT`       | 오른쪽에서 지정한 수만큼 문자 추출                                                            |
| `MID`         | 지정한 위치에서 부분 문자열 추출                                                              |
| `CONCATENATE` | 문자열 연결                                                                                   |
| `CONCAT`      | 문자열 및 범위 연결                                                                           |
| `FIND`        | 대소문자를 구분해 부분 문자열 찾기                                                            |
| `SEARCH`      | 대소문자를 구분하지 않고 부분 문자열 찾기                                                     |
| `SUBSTITUTE`  | 일치하는 문자열 치환                                                                          |
| `REPLACE`     | 위치 기반 문자 교체                                                                           |
| `REPT`        | 문자열 지정 횟수만큼 반복                                                                     |
| `EXACT`       | 대소문자 구분 완전 일치 비교                                                                  |
| `T`           | 텍스트 값 또는 빈 문자열 반환                                                                 |
| `PROPER`      | 각 단어의 첫 글자를 대문자로 변환                                                             |
| `VALUE`       | 숫자 형식 텍스트를 숫자로 변환                                                                |
| `TEXT`        | 서식 문자열로 숫자를 표시. 텍스트에는 텍스트 섹션을 적용하고 논리값은 `TRUE`나 `FALSE`로 반환 |

### 정보 함수 (13개)

| 함수         | 설명                                |
| ------------ | ----------------------------------- |
| `ISNUMBER`   | 숫자 여부 확인                      |
| `ISTEXT`     | 텍스트 여부 확인                    |
| `ISBLANK`    | 빈 셀 여부 확인                     |
| `ISERROR`    | `#N/A`를 포함한 모든 오류 여부 확인 |
| `ISERR`      | `#N/A`를 제외한 오류 여부 확인      |
| `ISNA`       | `#N/A` 여부 확인                    |
| `ISLOGICAL`  | 불리언 값 여부 확인                 |
| `ISEVEN`     | 짝수 여부 확인                      |
| `ISODD`      | 홀수 여부 확인                      |
| `TYPE`       | 값 유형의 숫자 코드 반환            |
| `N`          | 값을 숫자로 변환                    |
| `NA`         | `#N/A` 오류 반환                    |
| `ERROR.TYPE` | 오류 값에 해당하는 숫자 코드 반환   |

### 날짜 및 시각 함수 (17개)

| 함수          | 설명                                      |
| ------------- | ----------------------------------------- |
| `DATE`        | 연, 월, 일로 날짜 시리얼 번호 생성        |
| `TODAY`       | 현재 로컬 날짜                            |
| `NOW`         | 현재 로컬 날짜 및 시각                    |
| `YEAR`        | 날짜의 연도 추출                          |
| `MONTH`       | 날짜의 월 추출                            |
| `DAY`         | 날짜의 일 추출                            |
| `HOUR`        | 시각의 시 추출                            |
| `MINUTE`      | 시각의 분 추출                            |
| `SECOND`      | 시각의 초 추출                            |
| `DATEDIF`     | 두 날짜 사이의 차이 계산                  |
| `EDATE`       | 지정한 개월 수만큼 이동한 날짜            |
| `EOMONTH`     | 지정한 개월 수만큼 이동한 달의 말일       |
| `DATEVALUE`   | 날짜 문자열을 날짜 시리얼 번호로 변환     |
| `WEEKDAY`     | 요일 번호(반환 유형 1~3 및 11~17)         |
| `WEEKNUM`     | 연중 주차 번호(반환 유형 1, 2, 11~17, 21) |
| `NETWORKDAYS` | 두 날짜 사이의 근무일 수 계산             |
| `WORKDAY`     | 근무일 기준 이동한 날짜                   |

`DATE`는 결과 날짜가 `1899-12-31`(시리얼 `0`) 이전이거나 `9999-12-31` 이후이면
`#NUM!`을 반환하며, `DATE(1900, 1, 0)`은 `0`을 반환합니다.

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

### 찾기 및 참조 함수 (11개)

| 함수      | 설명                                                            |
| --------- | --------------------------------------------------------------- |
| `VLOOKUP` | 세로 방향 테이블 조회                                           |
| `HLOOKUP` | 가로 방향 테이블 조회                                           |
| `INDEX`   | 행과 열 오프셋으로 값 추출. 오프셋이 0이면 열 또는 행 전체 선택 |
| `MATCH`   | 일치하는 항목의 상대 위치 찾기                                  |
| `LOOKUP`  | 벡터 또는 배열 조회                                             |
| `ROW`     | 참조의 행 번호                                                  |
| `COLUMN`  | 참조의 열 번호                                                  |
| `ROWS`    | 참조의 행 수                                                    |
| `COLUMNS` | 참조의 열 수                                                    |
| `CHOOSE`  | 인덱스로 인수 목록에서 값 선택                                  |
| `ADDRESS` | 행과 열 번호로 셀 주소 문자열 생성                              |

### 재무 함수 (21개)

| 함수       | 설명                          |
| ---------- | ----------------------------- |
| `FV`       | 투자의 미래 가치              |
| `PV`       | 투자의 현재 가치              |
| `NPV`      | 정기 현금 흐름의 순현재가치   |
| `IRR`      | 정기 현금 흐름의 내부수익률   |
| `PMT`      | 정기 대출 상환액              |
| `IPMT`     | 정기 상환액의 이자 부분       |
| `PPMT`     | 정기 상환액의 원금 부분       |
| `RATE`     | 기간당 이자율                 |
| `NPER`     | 납입 기간 횟수                |
| `DB`       | 정률법 감가상각               |
| `DDB`      | 이중 체감법 감가상각          |
| `SLN`      | 정액법 감가상각               |
| `SYD`      | 연수합계법 감가상각           |
| `EFFECT`   | 연간 실효 이자율              |
| `NOMINAL`  | 연간 명목 이자율              |
| `DOLLARDE` | 분수 표기 가격을 소수로 변환  |
| `DOLLARFR` | 소수 표기 가격을 분수로 변환  |
| `CUMIPMT`  | 두 기간 사이의 누적 이자      |
| `CUMPRINC` | 두 기간 사이의 누적 원금      |
| `XNPV`     | 비정기 현금 흐름의 순현재가치 |
| `XIRR`     | 비정기 현금 흐름의 내부수익률 |

### 공학 함수 (33개)

| 함수          | 설명                          |
| ------------- | ----------------------------- |
| `BIN2DEC`     | 2진수를 10진수로 변환         |
| `BIN2HEX`     | 2진수를 16진수로 변환         |
| `BIN2OCT`     | 2진수를 8진수로 변환          |
| `DEC2BIN`     | 10진수를 2진수로 변환         |
| `DEC2HEX`     | 10진수를 16진수로 변환        |
| `DEC2OCT`     | 10진수를 8진수로 변환         |
| `HEX2BIN`     | 16진수를 2진수로 변환         |
| `HEX2DEC`     | 16진수를 10진수로 변환        |
| `HEX2OCT`     | 16진수를 8진수로 변환         |
| `OCT2BIN`     | 8진수를 2진수로 변환          |
| `OCT2DEC`     | 8진수를 10진수로 변환         |
| `OCT2HEX`     | 8진수를 16진수로 변환         |
| `DELTA`       | 두 값이 같은지 확인           |
| `GESTEP`      | 숫자가 임계값 이상인지 확인   |
| `ERF`         | 오차 함수                     |
| `ERFC`        | 여오차 함수                   |
| `COMPLEX`     | 실수부와 허수부로 복소수 생성 |
| `IMREAL`      | 복소수의 실수 계수            |
| `IMAGINARY`   | 복소수의 허수 계수            |
| `IMABS`       | 복소수의 절댓값               |
| `IMARGUMENT`  | 복소수의 편각                 |
| `IMCONJUGATE` | 켤레 복소수                   |
| `IMSUM`       | 복소수의 합                   |
| `IMSUB`       | 두 복소수의 차                |
| `IMPRODUCT`   | 복소수의 곱                   |
| `IMDIV`       | 두 복소수의 나눗셈            |
| `IMPOWER`     | 복소수의 거듭제곱             |
| `IMSQRT`      | 복소수의 제곱근               |
| `CONVERT`     | 측정 단위 변환                |
| `BESSELI`     | 수정 Bessel 함수 `In(x)`      |
| `BESSELJ`     | Bessel 함수 `Jn(x)`           |
| `BESSELK`     | 수정 Bessel 함수 `Kn(x)`      |
| `BESSELY`     | Bessel 함수 `Yn(x)`           |
