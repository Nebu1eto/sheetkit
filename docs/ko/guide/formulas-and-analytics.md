수식과 데이터 분석
==================

워크북 데이터를 바탕으로 Excel 수식을 계산하고, 피벗 테이블을 만들어 시트
범위의 데이터를 요약하는 방법을 안내합니다.


수식 계산
---------

단일 수식을 즉시 계산할 때는 `evaluate_formula` / `evaluateFormula`를 사용하고,
워크북의 모든 수식 셀을 의존성 순서에 따라 재계산할 때는 `calculate_all` /
`calculateAll`을 사용합니다. 수식 엔진은 480개 Excel 함수, 정의된 이름, 테이블
참조, 배열 상수, 배열 수식을 지원합니다. 계산 결과는 Excel과 비교하며, 비교
방법과 차이는 [Excel 호환성](./excel-compatibility.md)에서 설명합니다.

지원 함수 목록, 사용자 정의 `CellDataProvider` 구현, `FormulaLimits` 설정 방법은
[수식 API 레퍼런스](../api-reference/formula.md)를 참고하세요.

`#DIV/0!`나 `#NAME?`처럼 Excel이 셀에 표시하는 실패는 평가 결과입니다.
Rust에서는 `CellValue::Error`, TypeScript에서는 오류 텍스트로 반환됩니다. 구문
오류, 순환 참조, 제한 초과는 오류로 반환하거나 던집니다. `calculate_all` /
`calculateAll`은 다른 워크북에 대한 참조처럼 SheetKit이 계산할 수 없는 수식의
저장된 결과를 유지합니다.
[알려진 제한 사항](./known-limitations.md#일부-수식은-파일에-저장된-결과를-그대로-유지합니다)을
참고하세요.

### Rust

셀 값을 입력한 뒤 단일 수식을 평가하고, 셀에 저장된 수식을 일괄 재계산합니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();

wb.set_cell_value("Sheet1", "A1", CellValue::from(10))?;
wb.set_cell_value("Sheet1", "A2", CellValue::from(20))?;
wb.set_cell_value("Sheet1", "A3", CellValue::from(30))?;

// 셀에 저장하지 않고 단일 수식 평가
let result = wb.evaluate_formula("Sheet1", "SUM(A1:A3)")?;

// A4 셀에 수식을 저장한 뒤 모든 수식 셀 재계산
wb.set_cell_value(
    "Sheet1",
    "A4",
    CellValue::Formula {
        expr: "SUM(A1:A3)".into(),
        result: None,
    },
)?;
wb.calculate_all()?;
~~~~

### TypeScript

값을 입력한 뒤 수식 문자열을 바로 계산하거나 저장된 모든 수식을 의존성 순서대로
재계산합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.setCellValue('Sheet1', 'A1', 10);
wb.setCellValue('Sheet1', 'A2', 20);
wb.setCellValue('Sheet1', 'A3', 30);

// 셀에 저장하지 않고 단일 수식 평가
const result = wb.evaluateFormula('Sheet1', 'SUM(A1:A3)');

// A4 셀에 수식을 저장한 뒤 모든 수식 셀 재계산
wb.setCellFormula('Sheet1', 'A4', 'SUM(A1:A3)');
wb.calculateAll();
~~~~


배열 결과
---------

`evaluate_formula` / `evaluateFormula`는 값 하나를 반환합니다.
`evaluate_formula_array` / `evaluateFormulaArray`는 `FILTER`, `SORT`, `MMULT`
같은 함수의 모든 요소를 반환합니다.

### Rust

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
for (row, value) in [(1, 30), (2, 10), (3, 20)] {
    wb.set_cell_value("Sheet1", &format!("A{row}"), CellValue::from(value))?;
}

let sorted = wb.evaluate_formula_array("Sheet1", "SORT(A1:A3)")?;
assert_eq!(sorted[0][0], CellValue::Number(10.0));
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.setSheetData('Sheet1', [[30], [10], [20]]);

const sorted = wb.evaluateFormulaArray('Sheet1', 'SORT(A1:A3)');
// [[10], [20], [30]]
~~~~

`set_cell_formula` / `setCellFormula`로 설정한 수식은 일반 수식이며 자기 셀만
채웁니다.
[알려진 제한 사항](./known-limitations.md#동적-배열-수식은-만들-수-없습니다)을
참고하세요. 파일에 이미 있는 배열 수식은 모든 셀을 함께 계산합니다. 동적 배열은
결과에 따라 커지고 작아지며, `SUM(D1#)`은 `D1`의 동적 배열이 채우는 셀을
더합니다. 채울 자리에 내용이 있는 셀이 있으면 배열이 막힙니다.
[`calculate_all`](../api-reference/formula.md#calculate-all-calculateall-limits)을
참고하세요.


열 전체와 행 전체 참조
----------------------

수식에서 열 전체(`A:A`, `$B:$D`, `Sheet2!C:C`)와 행 전체(`1:1`, `Sheet2!2:5`)
참조를 사용할 수 있습니다. 워크북의 신뢰 수준과 관계없이 평가기는 범위 안에서
실제로 값이 있는 셀만 방문합니다.

`FormulaLimits`는 셀이 65,536개를 넘는 범위를 사용 중인 셀로 세므로, 작은 표에
열 전체 참조를 써도 비용이 적습니다. `untrusted` 기본값에서는 계산 한 번에 셀을
약 2억 6,800만 개까지 읽을 수 있습니다. 새로 만든 워크북을 비롯한 `trusted`
워크북에는 이 제한이 없습니다. 많은 수식이 긴 범위를 읽는다면, 신뢰할 수 있는
출처의 대용량 파일은 `trusted`로 여세요.

### Rust

열 전체나 행 전체 참조를 계산하려면 `OpenOptions`로 파일을 `Trusted` 수준으로
여세요.

~~~~ rust
use sheetkit::{OpenOptions, Trust, Workbook};

let opts = OpenOptions::new().trust(Trust::Trusted);
let wb = Workbook::open_with_options("sales.xlsx", &opts)?;

let col_total = wb.evaluate_formula("Sheet1", "SUM(A:A)")?;
let row_total = wb.evaluate_formula("Sheet1", "SUM(1:1)")?;
~~~~

### TypeScript

열 전체 참조를 사용하는 대용량 워크북을 열 때는 `Workbook.open`에
`{ trust: 'trusted' }`를 전달하세요.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('sales.xlsx', { trust: 'trusted' });

const colTotal = wb.evaluateFormula('Sheet1', 'SUM(A:A)');
const rowTotal = wb.evaluateFormula('Sheet1', 'SUM(1:1)');
~~~~

신뢰 수준별 동작과 수식 리소스 예산에 대한 자세한 내용은
[신뢰 수준](./trust-levels.md)과
[수식 API 레퍼런스](../api-reference/formula.md)를 참고하세요.


수식의 빈 셀 처리
-----------------

수식 평가기는 빈 셀을 Excel 규칙에 따라 처리합니다.

 -  **조건 함수**(`COUNTIF`, `SUMIF`, `AVERAGEIF`, `*IFS`): `""`는 빈 셀과 빈
    텍스트에 일치하고, `"="`은 빈 셀에만, `"<>"`는 비어 있지 않은 모든 셀에
    일치합니다. 피연산자가 붙은 조건에서는 빈 셀이 `<>`에만 일치합니다.
 -  **조회 함수**(`VLOOKUP`, `HLOOKUP`, `MATCH`, `LOOKUP`): 빈 조회 값은
    `0`으로 평가되며, 조회 범위의 빈 셀은 일치하지 않고 근사 조회에서는 빈 셀을
    건너뜁니다.
 -  **수식 결과와 비교 연산**: 결과가 빈 값인 수식은 `0`을 저장하며, 비교
    연산에서는 상대 피연산자에 따라 빈 셀을 `0`, `""`, 또는 `FALSE`로
    취급합니다.
 -  **단일 값이 필요한 위치의 범위**: `=A1:A5*2`처럼 단일 값이 기대되는 자리에
    저장된 수식이 범위를 사용하면, `calculate_all` / `calculateAll`은 Excel의
    암시적 교집합 규칙을 적용해 수식이 놓인 행이나 열에 해당하는 셀을 선택하고
    교집합이 없으면 `#VALUE!`를 반환합니다. 반면 `evaluate_formula` /
    `evaluateFormula`는 수식이 위치한 셀이 없으므로 범위의 첫 번째 셀을
    읽습니다.

빈 셀 처리의 세부 규칙과 검증된 사례는
[수식 API 레퍼런스](../api-reference/formula.md)와
[1.1 마이그레이션 가이드](./migration-v1-1.md#빈-셀-처리)에서 확인할 수
있습니다.


피벗 테이블
-----------

피벗 테이블은 원본 셀 범위의 데이터를 행 필드, 열 필드, 집계 데이터 필드로
구성된 요약 보고서로 만듭니다. `add_pivot_table` / `addPivotTable`을 호출하기
전에 원본 시트와 대상 시트가 모두 워크북에 존재해야 합니다.

전체 설정 구조체와 `PivotTableInfo` 필드는
[피벗 테이블 API 레퍼런스](../api-reference/advanced.md#피벗-테이블)를
참고하세요.

### Rust

원본 시트와 대상 시트를 먼저 생성하고 데이터를 채운 뒤 `PivotTableConfig`로
피벗 테이블을 추가합니다.

~~~~ rust
use sheetkit::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
wb.new_sheet("Data")?;
wb.new_sheet("PivotSheet")?;

// "Data" 시트에 원본 데이터 입력
wb.set_cell_value("Data", "A1", CellValue::from("Region"))?;
wb.set_cell_value("Data", "B1", CellValue::from("Revenue"))?;
wb.set_cell_value("Data", "A2", CellValue::from("East"))?;
wb.set_cell_value("Data", "B2", CellValue::from(1000))?;
wb.set_cell_value("Data", "A3", CellValue::from("West"))?;
wb.set_cell_value("Data", "B3", CellValue::from(2000))?;

wb.add_pivot_table(&PivotTableConfig {
    name: "SalesPivot".into(),
    source_sheet: "Data".into(),
    source_range: "A1:B3".into(),
    target_sheet: "PivotSheet".into(),
    target_cell: "A1".into(),
    rows: vec![PivotField { name: "Region".into() }],
    columns: vec![],
    data: vec![PivotDataField {
        name: "Revenue".into(),
        function: AggregateFunction::Sum,
        display_name: Some("Total Revenue".into()),
    }],
})?;

let tables = wb.get_pivot_tables();
wb.delete_pivot_table("SalesPivot")?;
~~~~

### TypeScript

`JsPivotTableConfig` 형식의 설정 객체를 `addPivotTable`에 전달합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.newSheet('Data');
wb.newSheet('PivotSheet');

// "Data" 시트에 원본 데이터 입력
wb.setCellValue('Data', 'A1', 'Region');
wb.setCellValue('Data', 'B1', 'Revenue');
wb.setCellValue('Data', 'A2', 'East');
wb.setCellValue('Data', 'B2', 1000);
wb.setCellValue('Data', 'A3', 'West');
wb.setCellValue('Data', 'B3', 2000);

wb.addPivotTable({
    name: 'SalesPivot',
    sourceSheet: 'Data',
    sourceRange: 'A1:B3',
    targetSheet: 'PivotSheet',
    targetCell: 'A1',
    rows: [{ name: 'Region' }],
    columns: [],
    data: [{
        name: 'Revenue',
        function: 'sum',
        displayName: 'Total Revenue',
    }],
});

const tables = wb.getPivotTables();
wb.deletePivotTable('SalesPivot');
~~~~

### 지원하는 집계 함수

피벗 데이터 필드는 11가지 집계 함수를 지원합니다. TypeScript에서는 함수 이름의
대소문자를 구분하지 않습니다.

| Rust 배리언트                  | TypeScript 문자열              | 설명            |
| ------------------------------ | ------------------------------ | --------------- |
| `AggregateFunction::Sum`       | `"sum"`                        | 값의 합계       |
| `AggregateFunction::Count`     | `"count"`                      | 항목 개수       |
| `AggregateFunction::Average`   | `"average"`                    | 산술 평균       |
| `AggregateFunction::Max`       | `"max"`                        | 최댓값          |
| `AggregateFunction::Min`       | `"min"`                        | 최솟값          |
| `AggregateFunction::Product`   | `"product"`                    | 값의 곱         |
| `AggregateFunction::CountNums` | `"countNums"`                  | 숫자 값 개수    |
| `AggregateFunction::StdDev`    | `"stdDev"`                     | 표본 표준편차   |
| `AggregateFunction::StdDevP`   | `"stdDevP"` (또는 `"stdDevp"`) | 모집단 표준편차 |
| `AggregateFunction::Var`       | `"var"`                        | 표본 분산       |
| `AggregateFunction::VarP`      | `"varP"` (또는 `"varp"`)       | 모집단 분산     |
