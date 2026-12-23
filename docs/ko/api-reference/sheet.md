시트 관리
=========

워크북에서 시트를 생성, 삭제, 이름 변경, 복사, 조회, 활성화하는 API를 다룹니다.

### `new_sheet(name)` / `newSheet(name)`

빈 시트를 생성하고 0부터 시작하는 인덱스를 반환합니다. 이름이 Excel 시트 이름
규칙에 어긋나거나 이미 존재하면(대소문자 구분 없음) 오류가 발생합니다.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::open("report.xlsx")?;
let index: usize = wb.new_sheet("Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx");
const index: number = wb.newSheet("Sales");
~~~~

### `delete_sheet(name)` / `deleteSheet(name)`

이름으로 시트를 삭제합니다. 수식, 정의된 이름, 데이터 유효성 검사, 조건부 서식,
링크, 스파크라인, 테이블, 차트, 양식 컨트롤에서 이 시트를 가리키던 참조는
`#REF!`가 됩니다. `Jan:Mar!A1`처럼 이 시트로 시작하거나 끝나는 3차원 범위는
남은 시트로 축소됩니다. 이 시트에 속한 정의된 이름과, 이 시트만 사용하는 메모,
그림, 차트, 테이블 등의 파트도 함께 삭제됩니다.

활성 시트를 삭제하면 다음에 있는 표시된 시트가 활성 시트가 되고, 뒤에 표시된
시트가 없으면 앞쪽에서 가장 가까운 표시된 시트가 활성 시트가 됩니다.

다음 경우에는 아무것도 변경하지 않고 오류를 반환합니다. 시트가 존재하지 않는
경우, 마지막 시트이거나 마지막으로 표시된 시트인 경우,
[차트, 대화 상자, 매크로 시트](#차트-대화-상자-매크로-시트)인 경우, 피벗
테이블, 슬라이서, 시간 표시 막대가 있는 경우, `StreamWriter`로 쓴 행에서 이
시트의 이름을 사용하는 경우입니다. 피벗 테이블과 슬라이서는 먼저 삭제하세요.
시간 표시 막대는 SheetKit으로 삭제할 수 없으므로 Excel에서 제거하세요.

**Rust:**

~~~~ rust
wb.delete_sheet("Sheet2")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteSheet("Sheet2");
~~~~

### `set_sheet_name(old, new)` / `setSheetName(old, new)`

기존 시트의 이름을 변경하고 그 이름을 사용하는 모든 곳을 갱신합니다. 대상은
수식, 정의된 이름, 데이터 유효성 검사, 조건부 서식, 링크, 스파크라인, 테이블,
차트(트리맵 같은 확장 차트 포함), 양식 컨트롤, 피벗 테이블의 원본, 피벗 차트가
가리키는 피벗 테이블입니다. 수식 문법상 필요한 곳에서는 이름을 따옴표로
묶습니다. 문자열 리터럴 안의 텍스트와 다른 워크북을 가리키는 참조는 그대로
둡니다. 이전 이름이 남는 곳은
[알려진 제한 사항](../guide/known-limitations.md#시트-이름을-바꿔도-이전-이름이-몇-곳에-남습니다)에
정리되어 있습니다.

`old`가 존재하지 않거나, `new`가 시트 이름 규칙에 어긋나거나 이미 존재하거나,
`StreamWriter`로 쓴 행에서 이 시트의 이름을 사용하면(`StreamedSheetMutation`)
아무것도 변경하지 않고 오류를 반환합니다.

지연 모드로 연 워크북에서 이름을 변경하거나 시트를 삭제하면 모든 시트를 한 번씩
읽습니다. 캐시된 수식 결과는 다음 `calculate_all` / `calculateAll`까지
유지됩니다.

**Rust:**

~~~~ rust
wb.set_sheet_name("Sheet1", "Summary")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setSheetName("Sheet1", "Summary");
~~~~

### `copy_sheet(src, dst)` / `copySheet(src, dst)`

기존 시트 `src`를 복사해 `dst`라는 새 시트를 만들고, 새 시트의 0부터 시작하는
인덱스를 반환합니다. 메모, 스레드 댓글, 테이블, 차트와 그 스타일 및 포함된
워크북, 이미지, 모든 설정을 포함한 양식 컨트롤, 그리고 인쇄 영역처럼 시트에
속한 이름도 함께 복사하며, 원본을 가리키던 참조는 복사본을 가리키도록 바꿉니다.
원본 시트의 이름을 명시한 수식, 차트, 양식 컨트롤의 연결된 셀은 계속 원본을
참조합니다.

`src`가 존재하지 않거나, `dst`가 시트 이름 규칙에 어긋나거나 이미 존재하거나,
`src`에 복사할 수 없는 내용(피벗 테이블, 슬라이서, 포함된 개체, ActiveX 컨트롤,
자체 그림이 있는 양식 컨트롤, 배경 그림, 머리글이나 바닥글의 이미지)이 있으면
오류를 반환합니다. 차트, 드로잉, 메모가 파일에 없는 파트를 사용할 때도 오류를
반환합니다.

**Rust:**

~~~~ rust
let index: usize = wb.copy_sheet("Sheet1", "Sheet1_Copy")?;
~~~~

**TypeScript:**

~~~~ typescript
const index: number = wb.copySheet("Sheet1", "Sheet1_Copy");
~~~~

### `get_sheet_index(name)` / `getSheetIndex(name)`

이름으로 시트의 0부터 시작하는 인덱스를 조회합니다. 찾지 못하면 `None` /
`null`을 반환합니다.

**Rust:**

~~~~ rust
let idx: Option<usize> = wb.get_sheet_index("Sales");
~~~~

**TypeScript:**

~~~~ typescript
const idx: number | null = wb.getSheetIndex("Sales");
~~~~

### `get_active_sheet()` / `getActiveSheet()`

현재 활성 시트의 이름을 반환합니다.

**Rust:**

~~~~ rust
let name: &str = wb.get_active_sheet();
~~~~

**TypeScript:**

~~~~ typescript
const name: string = wb.getActiveSheet();
~~~~

### `set_active_sheet(name)` / `setActiveSheet(name)`

이름으로 활성 시트를 지정하고 해당 탭만 선택된 상태로 만듭니다. 시트가 존재하지
않으면 오류가 발생합니다. 숨겨진 시트도 지정할 수 있으며 숨겨진 상태는 바뀌지
않습니다. 워크북 창이 여러 개 저장된 파일에서는 첫 번째 창만 변경됩니다.

**Rust:**

~~~~ rust
wb.set_active_sheet("Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setActiveSheet("Sales");
~~~~

### 차트, 대화 상자, 매크로 시트

워크북에는 셀이 없는 시트도 들어 있을 수 있습니다. 차트 시트, 대화 상자 시트,
Excel 4 매크로 시트가 여기에 해당합니다. `sheet_names` / `sheetNames`는 이
시트들도 반환합니다. 이름을 바꾸거나 숨기거나 활성화할 수 있으며, 저장할 때
내용은 변경 없이 복사됩니다. 내용을 다루는 모든 작업과 시트 삭제, 복사는
`sheet '<name>' is a chart sheet and cannot be read or edited`(또는
`dialog sheet`, `macro sheet`) 메시지와 함께 `InvalidArgument`를 반환합니다.

### 시트 이름 규칙

모든 시트 이름은 다음 Excel 규칙을 따라야 합니다.

 -  빈 문자열이 아니어야 합니다.
 -  최대 31자 이하여야 합니다.
 -  `: \ / ? * [ ]` 문자나 XML 제어 문자를 포함할 수 없습니다.
 -  작은따옴표(`'`)로 시작하거나 끝날 수 없습니다.
