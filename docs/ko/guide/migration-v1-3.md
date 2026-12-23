1.3으로 마이그레이션
====================

SheetKit 1.3은 파일을 열어 편집하고 저장할 때 내용이 사라지거나 계산 결과가
Excel과 달랐던 문제를 수정합니다. 그중 일부는 기존 코드에서 관찰할 수 있는
결과, 기본값, 오류를 바꿉니다. 이 가이드는 1.2.0 이후의 변경 사항과 영향 범위,
그리고 Rust 크레이트, `@sheetkit/node`, `@sheetkit/browser`, CLI에서 수정해야
할 사항을 설명합니다.

1.0.x에서 업그레이드한다면 [1.1 마이그레이션](./migration-v1-1.md)을 먼저
읽으세요.


먼저 확인할 사항
----------------

 -  **시트 보호 플래그가 이제 허용을 뜻합니다.** 권한을 `true`로 설정하면 해당
    작업이 허용됩니다. 이전에는 반대로 기록되었습니다. 모든 `protect_sheet` /
    `protectSheet` 호출을 검토하고 기존 파일은 다시 보호하세요.
    [시트 보호](#시트-보호)를 참고하세요.
 -  **수식 실패는 값입니다.** `evaluate_formula` / `evaluateFormula`가 실패하는
    대신 `#NAME?`, `#VALUE!` 같은 결과를 반환합니다.
    [수식 오류는 값입니다](#수식-오류는-값입니다)를 참고하세요.
 -  **`calculate_all` / `calculateAll`은 재계산할 수 없는 결과를 유지합니다.**
    지원하지 않는 구문이나 함수가 있는 수식은 파일에 저장된 값을 유지합니다.
    [SheetKit이 재계산할 수 없는 캐시된 결과](#sheetkit이-재계산할-수-없는-캐시된-결과)를
    참고하세요.
 -  **색상과 옵션 문자열을 검사합니다.** 16진수 색상이 아닌 텍스트는 모든
    곳에서 거부되며, Node.js에서는 알 수 없는 옵션 문자열에 오류를 던집니다.
    [색상](#색상)과 [알 수 없는 옵션 문자열](#알-수-없는-옵션-문자열)을
    참고하세요.
 -  **서식이 적용된 텍스트가 달라집니다.** 숫자 서식이 Excel 문서에 설명된
    방식대로 자리 표시자를 채우므로, 서식이 적용된 텍스트의 스냅샷이 달라질 수
    있습니다. [숫자 서식 출력](#숫자-서식-출력)을 참고하세요.
 -  **시트 이름을 바꾸거나 삭제하면 참조가 갱신됩니다.** 워크북 전체의 참조에
    적용됩니다. [시트 이름 변경과 삭제](#시트-이름-변경과-삭제)를 참고하세요.
 -  **`sheet_names` / `sheetNames`에 셀이 없는 시트가 포함될 수 있습니다.**
    차트, 대화 상자, 매크로 시트가 있는 워크북이 이제 열리며, 이런 시트의 셀을
    읽으면 오류가 발생합니다.
    [차트, 대화 상자, 매크로 시트](#차트-대화-상자-매크로-시트)를 참고하세요.
 -  **`toJSON` 키가 바뀌었습니다.** 빈 헤더와 반복된 헤더에 적용됩니다.
    [`toJSON` 키](#tojson-키)를 참고하세요.
 -  **Rust 구조체 리터럴이 변경되었습니다.** 많은 `sheetkit-xml` 구조체에 새
    필드가 추가되고 사용하지 않는 보조 함수가 제거되었습니다.
    [Rust API](#rust-api)를 참고하세요.


시트 보호
---------

파일의 `sheetProtection` 속성은 “잠김”을 뜻합니다. SheetKit 1.2는 `true`로
설정한 권한을 그대로 `true`로 기록했기 때문에 플래그가 아무것도 허용하지
못했고, `select_locked_cells: true`는 오히려 선택을 막았습니다. 1.3에서는
문서에 설명된 대로 `true`로 설정한 권한이 해당 작업을 허용합니다.

`select_locked_cells`와 `select_unlocked_cells`(`selectLockedCells`,
`selectUnlockedCells`)의 기본값은 이제 Excel과 같은 `true`입니다. 그 밖의
권한은 여전히 `false`가 기본값입니다. 기본값은
`SheetProtectionConfig::default()`와 Node.js에서 생략한 필드에 적용됩니다.

**영향 범위:** 권한을 지정해 보호한 모든 시트가 해당합니다. 플래그를 뒤집어 이전
동작을 우회하던 코드는 반대 결과를 얻습니다. 이전 릴리스로 저장한 파일은 기존
속성을 유지합니다.

**대응:** 허용할 플래그를 `true`로 설정하고 뒤집는 코드를 제거하세요. 셀 선택을
금지할 때만 선택 플래그 두 개를 `false`로 설정하세요. 기존 파일을 바로잡으려면
`protect_sheet` / `protectSheet`를 다시 호출하세요.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// 정렬, 필터, 셀 선택을 허용하고 나머지는 모두 잠급니다.
wb.protectSheet('Sheet1', { sort: true, autoFilter: true });

// 셀 선택을 전혀 허용하지 않습니다.
wb.protectSheet('Sheet1', { selectLockedCells: false, selectUnlockedCells: false });
~~~~


수식
----

### 수식 오류는 값입니다

Excel이 셀에 표시하는 실패는 이제 평가 결과가 됩니다. Rust의
`evaluate_formula`는 `Ok(CellValue::Error(code))`를 반환합니다. Node.js의
`evaluateFormula`는 오류 코드를 문자열로 반환하며, 이는 `getCellValue`가 오류
셀을 반환하는 형태와 같습니다.

| 실패                               | 1.2               | 1.3            |
| ---------------------------------- | ----------------- | -------------- |
| 알 수 없는 함수, 정의된 이름       | 오류              | `#NAME?`       |
| 잘못된 인수 개수                   | 오류              | `#VALUE!`      |
| `SUM("x")`처럼 숫자가 아닌 텍스트  | 오류              | `#VALUE!`      |
| 오류 셀이 포함된 집계              | 오류              | 해당 셀의 오류 |
| 존재하지 않는 시트에 대한 참조     | 빈 셀로 읽음      | `#REF!`        |
| `EXP(1000)`처럼 유한하지 않은 결과 | 파일에 `inf` 기록 | `#NUM!`        |

리소스 제한, 순환 참조, `1+` 같은 구문 오류는 여전히 `Err`를 반환하거나 오류를
던집니다. `IFERROR`와 `IFNA`는 더 이상 이런 실패를 숨기지 않습니다. untrusted
제한에서 `IFERROR(SUM(A1:XFD1048576),0)`은 이제 `0`을 반환하지 않고 실패합니다.

**영향 범위:** 예외를 잡거나 `Error::UnknownFunction`, `Error::WrongArgCount`,
`Error::FormulaError`를 매칭해 수식 오류를 감지하는 코드가 해당합니다.

**대응:** 반환값을 확인하세요.

~~~~ rust
use sheetkit::{CellValue, Workbook};

let wb = Workbook::new();
match wb.evaluate_formula("Sheet1", "1/0")? {
    CellValue::Error(code) => println!("formula error {code}"),
    value => println!("result {value}"),
}
~~~~

Node.js에서 수식 결과가 오류 코드처럼 보이는 일반 텍스트일 수 있다면 수식을
감싸세요. `ISERROR(...)`는 불리언으로 평가됩니다.

### SheetKit이 재계산할 수 없는 캐시된 결과

1.2의 `calculate_all` / `calculateAll`은 이해하지 못하는 수식의 저장된 결과를
`#NAME?`, `#VALUE!`, `0`으로 바꿨습니다. 이제는 저장된 결과를 유지하고 다른
수식이 그 값을 읽습니다. 다음 수식이 해당합니다.

 -  알 수 없는 함수, 정의된 이름, 구조적 참조, 배열 상수
 -  다른 워크북, 여러 시트, 시트 범위를 벗어난 위치에 대한 참조
 -  데이터 표와 배열 수식. 단, 셀 하나만 채우고 범위를 읽는 함수에 범위를 직접
    전달하는 배열 수식은 제외합니다.
 -  `LOOKUP(2,1/(A1:A9="x"),B1:B9)`처럼 Excel이 배열로 계산하는 일반 수식

이런 수식에 저장된 결과가 없으면 여전히 평가해 나온 오류가 기록되며, 파싱할 수
없으면 `#VALUE!`가 기록됩니다.

**영향 범위:** 유지된 결과는 바뀐 입력을 반영하지 않으며, SheetKit은 어떤 셀의
결과를 유지했는지 알려 주지 않습니다.

**대응:** 코드에서 이런 수식의 입력을 바꾼다면, 결과를 사용하기 전에 Excel에서
워크북을 재계산하세요. 전체 목록은
[알려진 제한 사항](./known-limitations.md#일부-수식은-파일에-저장된-결과를-그대로-유지합니다)에
있습니다.

### 공유 수식

Excel은 아래로 채운 수식을 한 번만 저장하고 다른 셀이 이를 공유하게 합니다.
이제 이런 셀도 재계산되며 다른 수식에서 읽을 수 있습니다. 1.2에서는 오래된 값이
남아 있었고, 이 셀을 읽는 수식은 “empty formula” 오류로 실패했습니다. 공유
텍스트가 있는 셀을 바꾸거나 비우거나, 행이나 열을 삽입하거나 제거하면 나머지
셀이 먼저 일반 수식으로 변환됩니다. 이전에는 수식을 잃거나 잘못된 셀을
가리켰습니다. 파일 크기는 수식 텍스트만큼 늘어납니다.

이제 공유 수식과 `fill_formula` / `fillFormula`에서 행 전체와 열 전체 참조도
수식과 함께 이동합니다. `SUM(3:3)`을 한 행 아래로 채우면 `SUM(4:4)`가 됩니다.
`Jan:Dec!A1`처럼 여러 시트에 걸친 참조도 마찬가지입니다. 1.2에서는 첫 번째 셀의
참조가 그대로 남았습니다. 이런 참조가 시트 범위를 벗어나게 되면
`fill_formula`는 `InvalidRowNumber`를 반환합니다.

### 참조와 이름

 -  수식의 시트 이름은 대소문자를 구분하지 않습니다. `Data.2024!A1`에는
    따옴표가 필요 없습니다.
 -  시트의 셀을 가리키지 않는 텍스트는 참조가 아니라 이름입니다. `Rate1`,
    `A1048577`, `Tax_Rate`는 `#NAME?`으로 평가됩니다. 1.2에서는 `#REF!`나 구문
    오류가 나왔습니다.
 -  `A1:Other!B2`와 `Jan:Feb!A1`은 계산하지 않습니다. 1.2에서는 양 끝이 서로
    다른 시트를 가리키는 범위에서 첫 번째 시트만 읽었습니다.
 -  `ROW`, `ROWS`, `COLUMN`, `COLUMNS`는 참조의 위치만 사용하므로 `A5`에 있는
    `=ROWS(A$1:A5)`는 5입니다. 1.2에서는 `calculate_all` / `calculateAll`이
    순환 참조 오류를 보고하고 아무것도 계산하지 않았습니다. 참조는 `INDEX`의
    결과여도 됩니다. `ROW(INDEX(A1:A2,2))`는 2이며, 1.2에서는 `#VALUE!`였습니다.
 -  다른 함수에 전달할 범위를 `INDEX`로 선택하면 표의 나머지 셀에는 더 이상
    의존하지 않습니다. `D4`에 있는 `SUM(INDEX(D1:D9,1))`은 이제 계산됩니다.
    1.2에서는 `calculate_all` / `calculateAll`이 순환 참조 오류를 보고했습니다.
 -  함수 접두사 `_xlfn.`과 `_xlws.`는 무시합니다.
 -  `evaluate_formula`는 참조된 모든 수식을 한 번씩 평가하며, 수식 셀 체인은
    WebAssembly에서도 길이에 제한이 없습니다.

### 함수 결과

| 함수                                          | 1.2                                          | 1.3                                                                                |
| --------------------------------------------- | -------------------------------------------- | ---------------------------------------------------------------------------------- |
| `ROUND`, `ROUNDUP`, `ROUNDDOWN`               | 이진 값을 반올림: `ROUND(1.005,2)`는 1       | 15자리 값을 반올림: 1.01                                                           |
| `FLOOR`, `CEILING`, `LOG`                     | `FLOOR(0.3,0.1)`은 0.2. `LOG(2,1)`은 `#NUM!` | 0.3. `LOG(1000)`은 정확히 3. `LOG(2,1)`은 `#DIV/0!`                                |
| `FACT`                                        | 매우 큰 인수에서 패닉 또는 제한 오류         | 171부터 `#NUM!`                                                                    |
| `ERF`, `ERFC`                                 | 약 1E-7까지 정확                             | 약 1E-15까지 정확                                                                  |
| `INDEX`                                       | 행 벡터, 0 인덱스, 음수 인덱스에서 `#REF!`   | 행을 따라 셈. 0은 행 또는 열 전체를 선택. 음수 인덱스는 `#VALUE!`                  |
| 정확히 일치하는 `MATCH`, `VLOOKUP`, `HLOOKUP` | `*`, `?`, `~`를 문자 그대로 취급             | 텍스트 조회에서 와일드카드 사용. `~`로 이스케이프                                  |
| `SUMIF`, `AVERAGEIF`                          | 합계 범위를 지정한 그대로 사용               | 합계 범위가 첫 번째 범위와 같은 모양이 됨                                          |
| `SUMIF(S)`, `AVERAGEIF(S)`                    | 오류 셀을 건너뜀                             | 일치하는 셀 중 첫 번째 오류를 반환                                                 |
| `COUNTIF`와 그 밖의 조건식                    | `"<0"`과 `"*"`가 오류 셀을 셈                | 오류 셀은 자신의 코드에만 일치. `">=2/1/2024"`는 날짜를 비교                       |
| `AND`, `OR`, `XOR`                            | 범위 안의 텍스트에서 `#VALUE!`               | 범위 안의 텍스트와 빈 셀을 무시. 모든 인수를 검사하므로 `OR(TRUE,"x")`는 `#VALUE!` |
| `TRIM`                                        | 탭, 줄바꿈, 줄 바꿈 없는 공백도 제거         | 공백 문자만 제거                                                                   |
| `TEXT`                                        | 텍스트에 `#VALUE!`. `TEXT(TRUE,"0")`은 `1`   | 텍스트에 서식 코드의 텍스트 섹션을 적용. 논리값은 `TRUE`나 `FALSE`                 |
| `WEEKDAY`, `WEEKNUM`                          | 유형 11~17에서 `#NUM!`                       | 지원하며, `WEEKNUM`은 유형 21도 지원                                               |
| `ADDRESS`                                     | 시트 이름에 따옴표 없음                      | 필요한 이름은 따옴표로 묶음. 시트 범위를 벗어나면 `#VALUE!`                        |
| `0^0`, `POWER(0,0)`                           | 1                                            | `#NUM!`                                                                            |
| `ROUND(-0.4,0)`처럼 결과가 -0인 수식          | -0                                           | 0                                                                                  |
| `YEAR(1/0)` 같은 오류 인수                    | 대부분 `#VALUE!`                             | 오류 자체인 `#DIV/0!`                                                              |

비교, 조회, 조건식은 숫자를 유효 숫자 15자리로 비교하고(`0.1+0.2=0.3`은
`TRUE`), 텍스트는 모든 문자 체계에서 대소문자를 구분하지 않고 비교합니다.
텍스트에 연결한 숫자는 최대 15자리를 사용하므로 `(1/3)&""`는
`0.333333333333333`이고 `1E20&""`는 `1E+20`입니다.

**대응:** `calculate_all` / `calculateAll`로 재계산하고 애플리케이션이 사용하는
결과를 비교하세요. 조회 값에서 문자 그대로 쓰는 `*`와 `?`는 이스케이프하세요.


셀, 날짜, 숫자 서식
-------------------

### 숫자 서식 출력

`format_number` / `formatNumber`, `get_cell_formatted_value` /
`getCellFormattedValue`, `TEXT`는 파일 형식 표준의 자리 표시자 규칙을 따르는 새
포매터를 함께 사용합니다.

| 값과 서식 코드                | 1.2              | 1.3                                          |
| ----------------------------- | ---------------- | -------------------------------------------- |
| 1234, `00000`                 | `1234`           | `01234`                                      |
| 5551234567, `(000) 000-0000`  | `(5551234567) -` | `(555) 123-4567`                             |
| 0, `#,###`                    | `0`              | 빈 텍스트                                    |
| 1, `0.##`                     | `1`              | `1.`                                         |
| 0.5, `.00`                    | `0.50`           | `.50`                                        |
| 0.333, `# ??/??`              | `1/3`            | 앞에 공백 두 개, 뒤에 공백 하나가 있는 `1/3` |
| 1234.5, `[$$-409]#,##0.00`    | `1,234.50`       | `$1,234.50`                                  |
| -5, `$0.00`                   | `$-5.00`         | `-$5.00`                                     |
| 0.285, `0%`                   | `28%`            | `29%`                                        |
| 123456789012, `General`       | `123456789012`   | `1.23457E+11`                                |
| 0.00001, `General`            | `1.000000E-5`    | `1E-05`                                      |
| 시각 16:30, `h"h"mm`          | `16h01`          | `16h30`                                      |
| 1.5시간, `[hh]:mm`            | `1:30`           | `01:30`                                      |
| 1월의 모든 날짜, `mmmmm`      | `01`             | `J`                                          |
| 텍스트 `abc`, `0.00;;;`       | `abc`            | 빈 텍스트                                    |
| 텍스트 `abc`, `"x: "@`        | `abc`            | `x: abc`                                     |
| 텍스트 `abc`, 회계 서식 41~44 | `abc`            | 양쪽에 공백이 하나씩 있는 `abc`              |

**대응:** 서식이 적용된 텍스트의 스냅샷을 갱신하세요. 분수나 `?`로 채워진
공백이 필요 없으면 결과의 앞뒤 공백을 제거하세요.

### 날짜 감지

숫자를 날짜로 볼지는 서식 코드의 첫 두 섹션만으로 판단하며, 색상, 통화, 채움
부분은 무시합니다. `[Red]0.00`, `#,##0.00;[Red]-#,##0.00`, `[$USD] #,##0` 같은
서식의 금액은 이제 숫자로 읽힙니다. 1.2에서는 날짜로 읽혔습니다.

### 날짜를 써도 셀 서식이 유지됩니다

`set_cell_value` / `setCellValue`로 날짜를 쓸 때 이미 날짜나 시각 서식이 있는
셀은 그대로 둡니다. 그 밖의 셀은 글꼴, 채우기, 테두리, 정렬을 유지하고 숫자
서식 14를 적용합니다. 1.2에서는 날짜를 쓸 때마다 서식을 교체했습니다. 일괄
쓰기(`set_cell_values`, `set_row_values`, `set_sheet_data`,
`set_sheet_data_buffer`와 대응하는 Node.js 메서드)는 여전히 스타일을 바꾸지
않으므로, 서식이 없는 셀에 쓴 날짜는 숫자로 읽힙니다.

**대응:** 쓸 때마다 날짜 스타일을 다시 적용하는 코드를 제거하세요.

### 1904 날짜 체계를 사용하는 워크북

워크북은 1900년이 아니라 1904-01-01부터 날짜를 셀 수 있습니다. SheetKit 1.2는
이 설정을 무시했으므로 읽기와 쓰기 모두 날짜가 1,462일씩 어긋났습니다. 이제
API는 모든 워크북에서 날짜에 1900 시리얼을 사용하며, 셀, 스트림, 행 버퍼를 읽고
쓸 때 변환합니다. 수식은 Excel과 마찬가지로 저장된 시리얼을 사용하므로 `A1+0`은
1904 숫자입니다.

워크북이 사용하는 체계는 `Workbook::date_system()` / `wb.dateSystem`으로 확인할
수 있습니다.

**영향 범위:** 1904 체계를 사용하는 워크북만 해당합니다.

**대응:** 코드에서 1,462일을 보정하는 부분을 제거하세요. Rust에서 행 버퍼
함수를 호출하거나 `SheetStreamReader`나 `Evaluator`를 직접 만드는 코드는 날짜
체계를 전달해야 합니다. [새 API](#새-api)를 참고하세요.

### 셀 텍스트

 -  32,767자 제한은 JavaScript의 `string.length`처럼 UTF-16 코드 유닛 단위로
    셉니다. SheetKit 1.2는 UTF-8 바이트로 세어 비ASCII 텍스트를 제한보다 훨씬
    짧은 길이에서 거부했습니다. 이제 `StreamWriter`도 이 제한을 검사합니다.
 -  캐시된 수식 텍스트의 앞뒤 공백을 유지합니다.
 -  맨 앞의 U+FEFF 문자를 모든 Node.js 리더가 유지합니다.
 -  `r` 속성이 없는 행과 셀은 위치에 따라 읽습니다. 1.2에서는 이런 시트를 열지
    못했습니다.

### `sheet_rows`와 변경 작업

`OpenOptions::sheet_rows` / `sheetRows`를 지정해 연 워크북에서 시트를 변경하고
저장하면 제한을 넘는 행이 사라졌습니다. 이제 시트를 변경할 수 있는 첫 작업에서
모든 행을 로드하며, 이후 그 시트를 읽으면 모든 행이 반환됩니다. 시트의 이름을
바꾸거나 삭제할 때는 그 시트를 참조하는 시트마다 모든 행을 로드합니다. 이런
워크북에서 행이나 열을 삽입, 삭제, 복제하는 작업은 여전히 거부됩니다.


스타일과 색상
-------------

### 색상

글꼴, 채우기, 테두리, 그래디언트 중지점, 조건부 서식, 도형, 서식 있는 텍스트의
run은 대소문자와 관계없이 `#`이 있거나 없는 `RRGGBB` 또는 `AARRGGBB` 16진수를
받습니다. 값은 대문자 8자리로 저장되므로 getter는 `#638EC6`에 대해 `FF638EC6`을
반환합니다. Node.js의 스타일에서는 `theme:N`과 `indexed:N`도 계속 사용할 수
있습니다. `red`, `#FFF`, 빈 문자열 같은 그 밖의 텍스트는 `InvalidArgument`이며
아무것도 변경하지 않습니다. 1.2에서 Rust 크레이트는 이런 텍스트를 파일에 그대로
기록했고, Node.js는 해당 색상을 빼고 스타일을 만들었습니다.

도형 색상의 알파 값은 채우기나 선의 투명도가 됩니다. 색상이 없는 색조와 데이터
막대는 오류입니다.

잘못된 색상이 있는 파일도 계속 열리며, 변경하지 않는 동안 값이 그대로
유지됩니다. 이 값을 setter에 다시 전달하면 오류가 발생합니다. 읽어서 편집한 뒤
다시 쓰는 서식 있는 텍스트의 run도 마찬가지이므로 `color`를 먼저 바꾸거나
지우세요. 1.2가 앞에 `#`을 붙여 기록한 서식 있는 텍스트 색상은 허용됩니다.

**대응:** 색상 이름과 3자리 형식을 6자리로 바꾸세요. 색상을 비교할 때는 저장된
형태를 사용하세요.

### 스타일 ID

`add_style` / `addStyle`은 위 첨자나 테마 글꼴처럼 `Style`로 표현할 수 없는
속성이 다른 글꼴이나 테두리를 더 이상 재사용하지 않습니다. 파일의 글꼴 수가
늘어날 수 있고 ID가 1.2와 다를 수 있습니다.

`add_style`은 존재하지 않는 내장 숫자 서식 ID, 0~180과 255를 벗어난 텍스트
회전, 250을 넘는 들여쓰기도 거부합니다. 대각선 테두리는 이제 그려집니다.

### 조건부 서식

차등 서식은 배경색을 표시하므로 단색 채우기는 색상을 배경색과 전경색에 모두
기록합니다. 따라서 `fg_color`만 설정한 규칙도 다시 읽으면 `bg_color`가 함께
반환됩니다. 서식이 같은 규칙은 항목 하나를 공유하며, Rust에서는 그래디언트
채우기를 쓰고 읽을 수 있습니다.


시트
----

### 시트 이름 변경과 삭제

`set_sheet_name` / `setSheetName`은 시트에 대한 모든 참조를 갱신합니다. 수식,
정의된 이름, 데이터 유효성 검사, 조건부 서식, 링크, 스파크라인, 테이블,
차트(트리맵 같은 확장 차트 포함), 양식 컨트롤, 피벗 원본, 피벗 차트가
해당합니다. `delete_sheet` / `deleteSheet`는 이 참조를 `#REF!`로 바꾸며, 피벗
원본에는 이전 이름이 남습니다. 1.2에서는 참조에 이전 이름이 남아 있었고 다음
계산에서 빈 셀을 읽었습니다.

`INDIRECT("Data!A1")`처럼 문자열 리터럴 안에 있는 텍스트는 그대로 둡니다.
캐시된 결과는 다음 계산까지 유지됩니다. 마지막으로 표시된 시트를 삭제하면
오류가 발생하며, `StreamWriter`로 쓴 행에서 이름을 사용하는 시트의 이름을
바꾸거나 삭제할 때도 오류가 발생합니다. 시간 표시 막대가 있는 시트는 더 이상
삭제할 수 없으므로 Excel에서 시간 표시 막대를 제거하세요. 두 작업 모두 지연
모드로 연 워크북의 모든 시트를 한 번씩 읽고 손상된 시트가 있으면 오류를
보고합니다.

활성 시트를 삭제하거나 숨기면 다음에 있는 표시된 시트나, 없으면 앞쪽에서 가장
가까운 표시된 시트가 활성 시트가 됩니다. 1.2에서는 숨겨진 시트가 활성 시트가
되거나 활성 상태로 남을 수 있었습니다. 머리글의 그림처럼 삭제한 시트만 사용하던
파트는 파일에서 제거됩니다.

**대응:** 이름을 바꾼 뒤 수식을 다시 쓰는 코드를 제거하세요.

### 시트 복사와 활성화

`copy_sheet` / `copySheet`는 인쇄 영역처럼 시트에 속한 이름도 복사하며, 프린터
설정, 양식 컨트롤, 확장 차트, SmartArt, Excel이 기록한 메모가 있는 시트에서 더
이상 실패하지 않습니다. 복사한 차트는 스타일과 포함된 워크북을, 복사한 양식
컨트롤은 모든 설정을 유지합니다. 드로잉, 차트, 메모가 파일에 없는 파트를
사용하면 복사는 `InvalidArgument`로 실패합니다. `set_active_sheet` /
`setActiveSheet`는 탭 선택도 옮깁니다. 1.2에서는 이전 탭이 선택된 채 남아
파일에 두 탭이 선택된 것으로 표시되었습니다.

### 차트, 대화 상자, 매크로 시트

1.2에서는 이런 시트가 있는 워크북을 열지 못했습니다. 이제는 열 수 있고,
`sheet_names` / `sheetNames`에 시트가 나타나며, 저장할 때 내용이 변경 없이
복사됩니다. 이름을 바꾸거나 숨기거나 활성화할 수 있습니다. 내용을 읽거나
편집하는 작업과 시트 삭제, 복사는 `InvalidArgument`를 반환합니다.

~~~~ text
invalid argument: sheet 'Chart1' is a chart sheet and cannot be read or edited
~~~~

**대응:** 모든 시트 이름을 순회하는 코드에서는 외부 파일에 대비해 이 오류를
처리하세요.


행과 열 편집
------------

행이나 열을 삽입, 삭제, 복제하면 이제 모든 시트에서 셀을 가리키는 모든 곳이
함께 이동합니다. 1.3에서는 양식 컨트롤과 연결된 셀, 연 파일의 드로잉과
스파크라인, 보호된 범위, 시나리오, 정렬 상태, 사용자 지정 보기, 확장 규칙이
추가되었습니다. 피벗 테이블은 여전히 갱신되지 않습니다.

 -  마지막 행이나 열에서 끝나는 범위는 그 끝을 유지합니다. `SUM(A2:A1048576)`은
    `SUM(A3:A1048576)`이 됩니다. 1.2에서는 삽입이 실패했습니다.
 -  따옴표로 묶은 시트 이름, 테이블 이름, 정의된 이름에 셀 주소처럼 보이는
    텍스트가 있어도 더 이상 바뀌지 않습니다. 위에 행을 하나 삽입하면
    `'Sales Q1'!Rate*A5`는 `'Sales Q1'!Rate*A6`이 됩니다. 1.2에서는
    `'Sales Q2'!Rate*A6`으로 바뀌었습니다.
 -  시트 범위를 벗어난 단일 셀 참조는 `#REF!`가 됩니다. 셀이나 메모가 시트
    범위를 벗어나게 되거나 테이블, 병합 범위, 필터, 규칙, 인쇄 영역의 일부가
    잘리게 되는 편집은 이전처럼 실패하며 아무것도 변경하지 않습니다. 이미
    가장자리에서 끝나는 범위의 예외는
    [행과 열 편집 시 갱신되는 항목](../api-reference/row-column.md#행과-열-편집-시-갱신되는-항목)에
    있습니다.
 -  파일에 저장된 보기의 첫 번째 표시 셀(`topLeftCell`)은 해당 행이나 열과 함께
    이동합니다. 1.2에서는 같은 주소에 머물렀습니다. 저장된 셀이 없는 보기는 편집
    전후 모두 `A1`에서 시작합니다.
 -  `other.xlsx#Sheet1!A5`처럼 다른 파일을 가리키는 링크의 위치는 그대로
    유지됩니다. 1.2에서는 편집한 시트를 따라 이동했습니다.
 -  셀이 모두 제거된 항목은 스파크라인을 포함해 함께 제거됩니다.
 -  메모는 상자의 크기와 모양을 유지합니다. 드로잉은 파일에 저장된 “위치와 크기
    변함” 설정을 따릅니다.
 -  Excel이 대부분의 차트에 기록하는 스타일과 색상 파트가 있는 워크북에서도
    편집할 수 있습니다.

연속된 여러 행이나 열을 제거할 때는 새 `remove_rows` / `removeRows`와
`remove_cols` / `removeCols`를 사용하세요. 한 번의 호출로 하나씩 반복해 제거한
것과 같은 결과를 얻으며 훨씬 빠릅니다.


메모, 댓글, 작성자
------------------

 -  메모를 추가하거나 제거해도 다른 메모와 상자는 바뀌지 않습니다. `a1`,
    `$A$1`, `A1`은 같은 셀을 가리키며, 셀이 아닌 텍스트는
    `InvalidCellReference`입니다.
 -  셀에는 스레드를 하나만 둘 수 있습니다. 한 셀에 두 번째 루트 댓글을
    추가하거나 부모와 다른 셀에 답글을 추가하면 `InvalidArgument`를 반환합니다.
    답글에 대한 답글은 루트에 연결되고, 댓글을 삭제하면 모든 답글도 삭제됩니다.
 -  작성자 목록에 한 명이라도 있으면 항상 저장합니다. 작성자의 이름과 ID는
    **댓글을 삭제한 뒤에도 파일에 남으며**, 이를 제거하는 API는 없습니다.
 -  Node.js의 `addPerson`은 저장된 작성자 목록을 읽을 수 없으면 오류를
    던집니다. Rust의 `try_add_person`은 이 오류를 반환하고 `add_person`은
    무시합니다.


데이터 기능과 페이지 설정
-------------------------

 -  **테이블.** `add_table`은 빈 열 이름, 대소문자 구분 없이 중복되는 이름,
    다른 테이블과 겹치는 범위를 거부합니다. 슬라이서가 테이블을 사용하는 동안
    `delete_table`은 실패하므로 슬라이서를 먼저 삭제하세요.
 -  **스파크라인.** `style`이 이제 프리셋의 색상을 설정합니다.
    `get_sparklines`는 모든 색상이 일치하면 프리셋을 반환하므로, Excel 기본
    색상을 사용하는 그룹은 스타일 0으로 읽힙니다. 스파크라인을 추가하거나
    제거해도 나머지 스파크라인의 색상과 축은 유지됩니다. `location`은 단일 셀,
    `data_range`는 범위여야 합니다. 시트 이름은 수식에서처럼
    `'My Data'!A1:A9`와 같이 따옴표로 묶으세요.
 -  **데이터 유효성 검사.** 열 전체와 행 전체를 지정할 수 있으며
    `A1:A1048576`이나 `A2:XFD5`로 읽힙니다. 범위가 아닌 텍스트는
    `InvalidReference`입니다. 파일에 연산자가 없는 규칙은 `between`으로
    읽힙니다.
 -  **페이지 설정.** `fit_to_width`나 `fit_to_height`를 설정하면 페이지에
    맞춤이 켜지므로 페이지 수가 적용되고 인쇄할 때 `scale`은 무시됩니다. 0은
    필요한 만큼의 페이지를 뜻합니다. 페이지 수 없이 `scale`을 설정하면 페이지에
    맞춤이 다시 꺼집니다. 10~400을 벗어난 `scale`은 오류입니다.
 -  **피벗 테이블.** 이 피벗 테이블만 필터링하는 슬라이서나 시간 표시 막대가
    있으면 `delete_pivot_table` / `deletePivotTable`이 `InvalidArgument`를
    반환합니다. 슬라이서는 먼저 삭제하고, 시간 표시 막대는 Excel에서만 제거할
    수 있습니다. 삭제한 피벗 테이블의 차트는 일반 차트가 됩니다.
 -  **양식 컨트롤.** 컨트롤을 추가하거나 삭제해도 SheetKit이 만들 수 없는
    종류를 포함한 나머지 컨트롤과 설정이 유지됩니다. 1.2에서는 매크로 같은
    설정이 사라지거나 컨트롤이 삭제될 수 있었습니다. `get_form_controls`는 다른
    프로그램이 기록한 컨트롤도 찾으므로 인덱스가 1.2와 다를 수 있습니다.
 -  **조건부 서식.** 우선순위가 음수인 규칙이 있어도 시트를 읽을 수 있습니다.
    우선순위는 0으로 읽히고 파일에서는 원래 숫자를 유지합니다.
 -  **스트리밍된 시트.** `StreamWriter`로 만든 시트에 조건부 서식이나
    하이퍼링크를 설정하면 `StreamedSheetMutation`을 반환합니다. 1.2에서는
    스트리밍한 행이 사라졌습니다.
 -  **차트.** 누적형 2D 가로 막대와 세로 막대를 완전히 겹치도록 기록합니다.
 -  **문서 속성.** `set_doc_props`와 `set_app_props`는 `lastPrinted`나
    `HyperlinkBase`처럼 대응하는 필드가 없는 속성을 유지합니다. 생략한 필드는
    이전과 마찬가지로 제거됩니다.
 -  **사용자 정의 속성.** 속성 하나를 설정해도 SheetKit이 모델링하지 않는
    타입을 포함해 다른 속성이 유지됩니다. 연결된 속성은 값을 설정하면 연결이
    해제됩니다. NaN과 무한대는 거부됩니다. Node.js는 오류를 던지고, Rust에서는
    `try_set_custom_property`가 오류를 반환하며 `set_custom_property`는
    아무것도 변경하지 않습니다.
 -  **SVG.** 테마 색상의 tint가 적용됩니다.


열기와 저장
-----------

시트, 스타일시트, 드로잉, 워크북 파트를 편집해도 SheetKit이 모델링하지 않는
내용은 유지되며, 변경되지 않은 파트는 원본 바이트로 기록됩니다. 유지되는 내용은
[라운드트립 보존](./security-and-interop.md#라운드트립-보존)에서 설명합니다.

 -  시트가 바뀌면 `xl/calcChain.xml`을 제거합니다. 이 파트는 선택 사항입니다.
 -  ZIP 파일 안의 파트 순서가 바뀌었으며, 같은 내용을 두 번 저장하면 같은
    바이트가 나옵니다.
 -  `max_parsed_element_bytes` / `maxParsedElementBytes`는 모델 없이 보관하는
    XML도 합산합니다. 직접 지정한 제한에 가까운 파일은 이제 거부될 수 있습니다.
    기본값 1 GiB는 그대로입니다.
 -  필수 파트가 없으면
    `missing part 'xl/styles.xml' referenced by 'xl/workbook.xml'`처럼 오류에
    파트 이름이 표시됩니다. 스타일 파트가 전혀 없는 패키지는 열립니다.
 -  메모, 작성자 목록, 차트, 사용자 정의 속성과 핵심 속성은 관계를 따라
    찾으므로 다른 프로그램이 정한 파트 이름도 인식합니다. 1.2에서는 일부가 없는
    것으로 읽혔고 편집하면 사라질 수 있었습니다.
 -  레거시 `.xls` 파일과 손상된 복합 파일은 `FileEncrypted` 대신 `Zip`
    오류(“not an OOXML package”)를 반환합니다.
 -  `encryption` feature 없이 빌드하면 암호화된 파일은
    `UnsupportedEncryption`을 반환합니다.
 -  예약된 헤더 필드가 0이 아닌 Standard Encryption 파일과 버전 2.2 파일도
    열립니다.

**대응:** `FileEncrypted`에서 비밀번호 입력을 요청한다면 `Zip` 오류에는 다른
메시지를 표시하세요. 아카이브 전체를 비교하는 테스트를 갱신하세요.


VBA 모듈
--------

모듈 유형은 영어 모듈 이름이 아니라 프로젝트 자체의 목록에서 가져옵니다.
`DieseArbeitsmappe`처럼 현지화된 파일의 워크북 모듈은 이제 `ThisWorkbook`이고,
이름을 바꾼 시트 모듈은 `Document`, 사용자 폼은 `Form`(`"form"`)입니다.
1.2에서는 `Form` 유형이 반환된 적이 없습니다.


Stream writer
-------------

 -  한 열에 대한 여러 설정을 항목 하나로 합칩니다. 1.2에서는 리더가 너비만
    인식했습니다. 너비 범위가 겹치면 마지막 호출이 우선합니다.
 -  `set_col_width_range(9, 7, w)`는 `InvalidArgument`를 반환합니다.
 -  trusted 워크북에서 만든 writer에는 수식 텍스트의 전체 길이 제한이 없습니다.
 -  틀이 고정된 스트리밍 시트는 더 이상 선택된 상태로 표시되지 않습니다.


Node.js와 브라우저
------------------

### 알 수 없는 옵션 문자열

용지 방향, 용지 크기, 유효성 검사 연산자, 오류 스타일, 보기 모드, 스파크라인
유형에 알 수 없는 문자열을 지정하면 오류를 던지며, 메시지에 허용되는 값이
표시됩니다. 1.2에서는 값을 무시하거나 기본값으로 바꿨습니다.

### `toJSON` 키

첫 번째 행을 헤더로 사용할 때 빈 헤더 셀의 키는 해당 열 문자가 되고, 반복된
헤더에는 `_2`, `_3` 같은 접미사가 붙습니다. 1.2에서는 반복된 헤더가 앞선 열을
덮어썼고, 빈 헤더는 모드에 따라 제외되거나 빈 키가 되었습니다. 직접 전달한 헤더
배열은 그대로 사용합니다.

### 비동기 저장 중 호출

`@sheetkit/node`에서는 `save`, `writeBuffer`, `saveWithPassword`의 Promise가
완료되지 않은 동안 워크북을 변경하는 모든 메서드가
`workbook has an async save operation in progress` 오류를 던집니다.
`getComments`와 `getFormControls`도 같은 오류를 던집니다. 그 밖의 읽기는
동작합니다.

`@sheetkit/browser`와 `@sheetkit/wasm`은 저장을 끝낸 뒤에 Promise를 반환합니다.
따라서 이 오류가 발생하지 않으며, Promise가 완료되기 전에 변경한 내용은 저장된
파일에 들어가지 않습니다.

### 타입

`JsStreamWriter`는 이제 private 필드가 있는 TypeScript 클래스이므로 같은 모양의
객체 리터럴을 할당할 수 없습니다. `getFormat()`은 `string` 대신 유니언 타입
`WorkbookFormat`을 반환합니다.

### 셀 값과 배열

셀을 쓰는 `Workbook`과 스트림 라이터의 메서드는 값 객체의 자체 속성만 읽으며,
상속된 getter를 실행하지 않습니다. 1.2에서는 스트림 라이터가 상속된 속성도
사용했고, 워크북 메서드는 상속된 `type`을 읽은 다음에 객체를 거부했습니다.

이 메서드들은 배열을 인덱스로 읽습니다. 1.2에서는 `setCellValues`,
`setRowValues`, `setSheetData`가 배열의 `map` 메서드를 호출했으므로 재정의한
`map`이 값을 바꿀 수 있었고, 자체 `map` 메서드가 있는 객체도 받았습니다. 이제
배열이 아닌 값은 `TypeError`를 던집니다. 타입 배열과 빠진 요소가 있는 배열은
이전처럼 실패하지만 메시지가 달라졌습니다.


CLI
---

 -  `sheetkit set`은 음수를 받으며 `NaN`, `inf`, `1e999`를 텍스트로 저장합니다.
    `-`로 시작하는 그 밖의 값에는 여전히 `--`가 필요합니다.
 -  `sheetkit convert`는 입력 파일을 덮어쓰지 않으며, 기존 출력 파일의 권한을
    유지하고, 새 파일에는 umask에 따른 권한을 적용하며, 확장자가 같은 파일을
    가리키는 심볼릭 링크를 따라갑니다.
 -  `sheetkit read big.xlsx | head`처럼 파이프가 닫혀도 오류로 처리하지
    않습니다.
 -  명령줄 사용법이 잘못되면 코드 2로 종료합니다. 새로운 동작은 아니지만
    이전에는 문서에 없었습니다.


Rust API
--------

### `sheetkit-xml` 구조체의 새 필드

`worksheet`, `workbook`, `styles`, `shared_strings`, `comments`,
`threaded_comment`, `pivot_table`, `pivot_cache`, `slicer` 모듈의 공개 구조체
대부분과 `chart::BarChart`, `drawing::SrgbClr`, 그리고 `doc_props`의
`CoreProperties`, `ExtendedProperties`, `CustomProperty`에 새 공개 필드가
추가되었습니다. 모든 필드를 나열한 리터럴은 더 이상 컴파일되지 않습니다.

**대응:** `Default`를 구현하는 타입은 리터럴 끝에 `..Default::default()`를
추가하세요. 새 필드가 `source`뿐이면 `source: Default::default()`를 설정하세요.
`SrgbClr`에는 `alpha: None`을 추가하세요.

두 타입이 변경되었습니다.

 -  `comments::CommentRunProperties`는 이제 `shared_strings::RPr`이며, 유닛 값
    `BoldFlag`는 `BoldFlag { val: None }`입니다.
 -  `worksheet::Row.spans`가 제거되었습니다. 이 필드는 읽거나 쓴 적이 없습니다.

`sheetkit_core::formula::ast::Expr`에는 정의된 이름을 나타내는 새 배리언트
`Name`이 있습니다. 모든 배리언트를 나열한 `match`에는 이 배리언트를 추가하세요.

### Deprecated 항목

다음 항목은 계속 동작하지만 컴파일러 경고가 발생합니다.

| 항목                                                                                       | 대체 항목                                  |
| ------------------------------------------------------------------------------------------ | ------------------------------------------ |
| `image::build_drawing_with_image`, `image::add_image_to_drawing`                           | `Workbook::add_image`                      |
| `chart::build_drawing_with_chart`, `chart::build_drawing_with_chart_id`                    | `Workbook::add_chart`                      |
| `Evaluator::flatten_args_to_values`, `functions::collect_criteria_range_values`            | 대체 항목 없음. SheetKit에서 사용하지 않음 |
| `utils::constants::{MAX_CELL_STYLES, MAX_FONT_SIZE, DEFAULT_COL_WIDTH, STREAM_CHUNK_SIZE}` | 대체 항목 없음. 사용되지 않는 값           |

`format_with_builtin`, `build_dependency_graph`,
`build_dependency_graph_from_parsed`, `ResourceStage::Replace`는 경고가
발생하지 않지만 2.0에서 제거될 예정입니다. Node.js의
`NativeSheetStreamReader.hasMore`는 deprecated 상태이므로 `nextBatch`가
`null`을 반환할 때까지 읽으세요.

### 제거된 보조 항목

`sheetkit-core`와 `sheetkit-xml`의 다음 공개 항목은 `sheetkit`에서 내보내지
않았고, Node.js 패키지에서 사용하지 않았으며, API로 문서화되지도 않았습니다.

| 모듈                         | 제거된 항목                                                                                                                                                     | 대체 항목                                     |
| ---------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------- |
| `sheetkit_core::sheet`       | `add_sheet`, `copy_sheet`                                                                                                                                       | `Workbook::new_sheet`, `Workbook::copy_sheet` |
| `sheetkit_core::sheet`       | `set_tab_color`, `get_tab_color`, `set_default_row_height`, `get_default_row_height`, `set_default_col_width`, `get_default_col_width`                          | `sheetkit_xml::worksheet` 필드                |
| `sheetkit_core::row`         | `resolve_sst_value`, `parse_cell_type_value`, `duplicate_row_to`                                                                                                | `try_parse_cell_type_value`, `duplicate_row`  |
| `sheetkit_core::style`       | `StyleBuilder`                                                                                                                                                  | `Style` 구조체                                |
| `sheetkit_core::page_layout` | `insert_column_page_break`, `remove_column_page_break`, `get_column_page_breaks`                                                                                | 없음                                          |
| `sheetkit_core::doc_props`   | `WorkbookSettings`, `CalcSettings`                                                                                                                              | 없음                                          |
| `sheetkit_core::pivot`       | `build_pivot_table_xml`, `build_pivot_cache_definition`                                                                                                         | `Workbook::add_pivot_table`                   |
| `sheetkit_core::formula`     | `topological_sort`, `Evaluator::eval_arg`, `functions::lookup_function`, `functions::matches_criteria`                                                          | 없음                                          |
| 그 밖의 `sheetkit_core` 모듈 | `crypt::EncryptionInfo`, `control::{count_vml_shapes, strip_form_control_shapes_from_vml}`, `sparkline::SparklineGroupConfig`, `vml::extract_vml_comment_cells` | 없음                                          |
| `sheetkit_xml`               | `doc_props::ExtendedProperties::with_defaults`, `relationships::rel_types::{EXTERNAL_LINK, CHARTSHEET}`                                                         | 없음                                          |


새 API
------

| Rust                                                                                       | Node.js                    | 용도                                                                             |
| ------------------------------------------------------------------------------------------ | -------------------------- | -------------------------------------------------------------------------------- |
| `Workbook::remove_rows`, `Workbook::remove_cols`                                           | `removeRows`, `removeCols` | [연속된 행이나 열 제거](../api-reference/row-column.md)                          |
| `Workbook::set_cell_hyperlinks`                                                            | `setCellHyperlinks`        | [한 번의 호출로 링크 여러 개 설정](../api-reference/data-features.md#하이퍼링크) |
| `Workbook::date_system`, `DateSystem`                                                      | `dateSystem`               | [워크북의 날짜 체계](../api-reference/workbook.md)                               |
| `Workbook::try_set_custom_property`                                                        | `setCustomProperty`        | 저장할 수 없는 값을 오류로 보고                                                  |
| `Workbook::try_add_person`                                                                 | `addPerson`                | 읽을 수 없는 작성자 목록을 오류로 보고                                           |
| 기존 제공: `format`, `set_format`                                                          | `format`(읽기 및 쓰기)     | [워크북 형식](../api-reference/workbook.md)                                      |
| `sheetkit_core::save::write_file_atomic`                                                   | 제공하지 않음              | 경로 저장과 같은 방식으로 임의의 파일 쓰기                                       |
| `sheetkit_core::color::parse_argb`                                                         | 제공하지 않음              | 16진수 색상 검사 및 정규화                                                       |
| `TraversalOptions`와 `Evaluator`의 `with_date_system`, `SheetStreamReader`의 `date_system` | 바인딩에서 적용            | 저수준 읽기의 날짜 체계                                                          |


Excel에서 확인하지 않은 내용
----------------------------

이 페이지에서 설명한 동작은 자동화된 테스트로 검증하지만, 1.3의 출력을
Excel에서 열어 보지는 않았습니다. Excel을 따른다고 설명한 결과는 Excel 문서와
파일 형식 표준을 근거로 합니다. 가정 목록은
[Excel 호환성](./excel-compatibility.md#excel에서-확인하지-않은-가정)에
있습니다.
