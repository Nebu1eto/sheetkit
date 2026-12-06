시트 관리
=========

워크북에서 시트를 생성, 삭제, 이름 변경, 복사, 조회, 활성화하는 API를 다룹니다.

### `new_sheet(name)` / `newSheet(name)`

빈 시트를 생성하고 0부터 시작하는 인덱스를 반환합니다. 이름이 Excel 시트 이름
규칙에 어긋나거나 이미 존재하면(대소문자 구분 없음) 오류가 발생합니다.

**Rust:**

~~~~ rust
let index: usize = wb.new_sheet("Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
const index: number = wb.newSheet("Sales");
~~~~

### `delete_sheet(name)` / `deleteSheet(name)`

이름으로 시트를 삭제합니다. 시트가 존재하지 않거나, 워크북에 남은 마지막
시트이거나(워크북에는 항상 시트가 하나 이상 있어야 합니다), 시트에 피벗 테이블
또는 슬라이서 관계가 있으면 오류가 발생합니다.

**Rust:**

~~~~ rust
wb.delete_sheet("Sheet2")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteSheet("Sheet2");
~~~~

### `set_sheet_name(old, new)` / `setSheetName(old, new)`

기존 시트의 이름을 변경합니다. `old` 시트가 존재하지 않거나, `new` 이름이 시트
이름 규칙에 어긋나거나 이미 존재하면 오류가 발생합니다.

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
인덱스를 반환합니다. `src`가 존재하지 않거나, `dst`가 시트 이름 규칙에
어긋나거나 이미 존재하면 오류가 발생합니다.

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

이름으로 활성 시트를 지정합니다. 시트가 존재하지 않으면 오류가 발생합니다.

**Rust:**

~~~~ rust
wb.set_active_sheet("Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setActiveSheet("Sales");
~~~~

### 시트 이름 규칙

모든 시트 이름은 다음 Excel 규칙을 따라야 합니다.

 -  빈 문자열이 아니어야 합니다.
 -  최대 31자 이하여야 합니다.
 -  `: \ / ? * [ ]` 문자나 XML 제어 문자를 포함할 수 없습니다.
 -  작은따옴표(`'`)로 시작하거나 끝날 수 없습니다.
