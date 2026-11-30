## 틀 고정

특정 행/열을 고정하여 스크롤 시에도 보이도록 하는 기능을 다룹니다.

### `set_panes(sheet, cell)` / `setPanes(sheet, cell)`

틀 고정을 설정합니다. 셀 참조는 스크롤 가능한 영역의 왼쪽 상단 셀을 나타냅니다.

**Rust:**

```rust
// Freeze first row
wb.set_panes("Sheet1", "A2")?;

// Freeze first column
wb.set_panes("Sheet1", "B1")?;

// Freeze first row and first column
wb.set_panes("Sheet1", "B2")?;
```

**TypeScript:**

```typescript
wb.setPanes("Sheet1", "A2");  // freeze row 1
wb.setPanes("Sheet1", "B1");  // freeze column A
wb.setPanes("Sheet1", "B2");  // freeze row 1 + column A
```

### `unset_panes(sheet)` / `unsetPanes(sheet)`

틀 고정을 제거합니다.

**Rust:**

```rust
wb.unset_panes("Sheet1")?;
```

**TypeScript:**

```typescript
wb.unsetPanes("Sheet1");
```

### `get_panes(sheet)` / `getPanes(sheet)`

현재 틀 고정 설정을 조회합니다. 설정이 없으면 None / null을 반환합니다.

**Rust:**

```rust
if let Some(cell) = wb.get_panes("Sheet1")? {
    println!("Frozen at: {}", cell);  // e.g., "B2"
}
```

**TypeScript:**

```typescript
const pane = wb.getPanes("Sheet1");
if (pane) {
    console.log(`Frozen at: ${pane}`);
}
```

---

## 페이지 레이아웃

인쇄 관련 설정을 다룹니다. 여백, 용지 크기, 방향, 배율, 머리글/바닥글, 인쇄 옵션, 페이지 나누기를 포함합니다.

### 여백 (Margins)

`set_page_margins` / `get_page_margins`로 페이지 여백을 인치 단위로 설정하거나 조회합니다. 모든 여백은 0 이상의 유한한 값이어야 하며, 그렇지 않으면 `InvalidArgument` 오류를 반환합니다.

**Rust:**

```rust
use sheetkit::page_layout::PageMarginsConfig;

wb.set_page_margins("Sheet1", &PageMarginsConfig {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
})?;

let margins = wb.get_page_margins("Sheet1")?;
```

**TypeScript:**

```typescript
wb.setPageMargins("Sheet1", {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
});

const margins = wb.getPageMargins("Sheet1");
```

### 페이지 설정 (Page Setup)

용지 크기, 방향, 배율, 페이지 맞춤 설정을 다룹니다.

**TypeScript:**

```typescript
wb.setPageSetup("Sheet1", {
    paperSize: "a4",
    orientation: "landscape",
    scale: 80,
    fitToWidth: 1,
    fitToHeight: 0,
});

const setup = wb.getPageSetup("Sheet1");
```

**용지 크기 값:** `letter`, `tabloid`, `legal`, `a3`, `a4`, `a5`, `b4`, `b5`

**방향 값:** `portrait` (세로), `landscape` (가로)

### 인쇄 옵션 (Print Options)

**TypeScript:**

```typescript
wb.setPrintOptions("Sheet1", {
    gridLines: true,
    headings: true,
    horizontalCentered: true,
    verticalCentered: false,
});

const opts = wb.getPrintOptions("Sheet1");
```

| 속성 | 타입 | 설명 |
| ------ | ------ | ------ |
| `grid_lines` / `gridLines` | `bool?` / `boolean?` | 눈금선 인쇄 |
| `headings` | `bool?` / `boolean?` | 행/열 머리글 인쇄 |
| `horizontal_centered` / `horizontalCentered` | `bool?` / `boolean?` | 가로 가운데 정렬 |
| `vertical_centered` / `verticalCentered` | `bool?` / `boolean?` | 세로 가운데 정렬 |

### 머리글/바닥글 (Header/Footer)

```typescript
wb.setHeaderFooter("Sheet1", "&LLeft Text&CCenter Text&RRight Text", "&CPage &P of &N");

const hf = wb.getHeaderFooter("Sheet1");
// hf.header, hf.footer
```

> Excel 서식 코드: `&L` (왼쪽), `&C` (가운데), `&R` (오른쪽), `&P` (현재 페이지), `&N` (총 페이지 수)

### 페이지 나누기 (Page Breaks)

```typescript
wb.insertPageBreak("Sheet1", 20);  // insert break before row 20
wb.insertPageBreak("Sheet1", 40);

const breaks: number[] = wb.getPageBreaks("Sheet1");
// [20, 40]

wb.removePageBreak("Sheet1", 20);
```

**Rust:**

```rust
wb.insert_page_break("Sheet1", 20)?;
let breaks: Vec<u32> = wb.get_page_breaks("Sheet1")?;
wb.remove_page_break("Sheet1", 20)?;
```

---

## 정의된 이름

워크북 내에서 셀 범위에 이름을 부여하는 기능을 다룹니다. 워크북 범위(모든 시트에서 사용 가능) 또는 시트 범위(특정 시트에서만 사용 가능)로 정의할 수 있습니다.

### `set_defined_name` / `setDefinedName`

정의된 이름을 추가하거나 업데이트합니다. 동일한 이름과 범위를 가진 항목이 이미 존재하면 값과 주석이 업데이트됩니다(중복 생성 없음).

값은 비어 있거나 공백만으로 이루어질 수 없습니다. 이름은 A1 또는 R1C1 참조일 수 없으며, `RC`, `R1C`, `RC2`처럼 일부가 생략된 형태도 포함됩니다. 또한 대소문자와 범위에 관계없이 표 이름이나 표시 이름과 같을 수 없습니다. 이 경우 `InvalidDefinedName`을 반환합니다. `definedName` 요소에 텍스트가 없는 워크북 파일도 열 수 있으며, 값은 빈 문자열로 읽힙니다.

**Rust:**

```rust
// Workbook-scoped name
wb.set_defined_name("SalesTotal", "Sheet1!$B$10", None, None)?;

// Sheet-scoped name with comment
wb.set_defined_name("LocalRange", "Sheet1!$A$1:$D$10", Some("Sheet1"), Some("Local data range"))?;
```

**TypeScript:**

```typescript
// Workbook-scoped name
wb.setDefinedName({ name: "SalesTotal", value: "Sheet1!$B$10" });

// Sheet-scoped name with comment
wb.setDefinedName({
    name: "LocalRange",
    value: "Sheet1!$A$1:$D$10",
    scope: "Sheet1",
    comment: "Local data range",
});
```

### `get_defined_name` / `getDefinedName`

이름과 선택적 범위로 정의된 이름을 조회합니다. 없으면 `None`/`null`을 반환합니다.

**Rust:**

```rust
if let Some(info) = wb.get_defined_name("SalesTotal", None)? {
    println!("Refers to: {}", info.value);
}

// Sheet-scoped name
if let Some(info) = wb.get_defined_name("LocalRange", Some("Sheet1"))? {
    println!("Sheet-scoped: {}", info.value);
}
```

**TypeScript:**

```typescript
const info = wb.getDefinedName("SalesTotal");
if (info) {
    console.log(`Refers to: ${info.value}`);
}

const local = wb.getDefinedName("LocalRange", "Sheet1");
```

### `get_all_defined_names` / `getDefinedNames`

워크북의 모든 정의된 이름을 반환합니다.

**Rust:**

```rust
let names = wb.get_all_defined_names();
for dn in &names {
    println!("{}: {} (scope: {:?})", dn.name, dn.value, dn.scope);
}
```

**TypeScript:**

```typescript
const names = wb.getDefinedNames();
for (const dn of names) {
    console.log(`${dn.name}: ${dn.value} (scope: ${dn.scope ?? "workbook"})`);
}
```

### `delete_defined_name` / `deleteDefinedName`

이름과 선택적 범위로 정의된 이름을 삭제합니다. 해당 이름이 없으면 오류를 반환합니다.

**Rust:**

```rust
wb.delete_defined_name("SalesTotal", None)?;
wb.delete_defined_name("LocalRange", Some("Sheet1"))?;
```

**TypeScript:**

```typescript
wb.deleteDefinedName("SalesTotal");
wb.deleteDefinedName("LocalRange", "Sheet1");
```

### DefinedNameInfo

| 속성 | Rust 타입 | TypeScript 타입 | 설명 |
| ------ | ----------- | ----------------- | ------ |
| `name` | `String` | `string` | 정의된 이름 |
| `value` | `String` | `string` | 참조 또는 수식 |
| `scope` | `DefinedNameScope` | `string?` | 시트 이름(시트 범위) 또는 `None`/`undefined`(워크북 범위) |
| `comment` | `Option<String>` | `string?` | 선택적 주석 |

> 정의된 이름에는 `\ / ? * [ ]` 문자를 사용할 수 없으며, 앞뒤 공백도 허용되지 않습니다.

---

## 문서 속성

워크북의 메타데이터를 설정하고 조회하는 기능을 다룹니다. 핵심 속성, 앱 속성, 사용자 정의 속성의 세 가지 유형이 있습니다.

### 핵심 속성 (Core Properties)

제목, 작성자 등 표준 문서 메타데이터를 다룹니다.

**Rust:**

```rust
use sheetkit::doc_props::DocProperties;

wb.set_doc_props(DocProperties {
    title: Some("Annual Report".into()),
    subject: Some("Financial Data".into()),
    creator: Some("Finance Team".into()),
    keywords: Some("finance, annual, 2024".into()),
    description: Some("Annual financial report".into()),
    last_modified_by: Some("Admin".into()),
    revision: Some("3".into()),
    created: Some("2024-01-01T00:00:00Z".into()),
    modified: Some("2024-06-15T10:30:00Z".into()),
    category: Some("Reports".into()),
    content_status: Some("Final".into()),
});

let props = wb.get_doc_props();
```

**TypeScript:**

```typescript
wb.setDocProps({
    title: "Annual Report",
    subject: "Financial Data",
    creator: "Finance Team",
    keywords: "finance, annual, 2024",
    description: "Annual financial report",
    lastModifiedBy: "Admin",
    revision: "3",
    created: "2024-01-01T00:00:00Z",
    modified: "2024-06-15T10:30:00Z",
    category: "Reports",
    contentStatus: "Final",
});

const props = wb.getDocProps();
```

**DocProperties 속성:**

| 속성 | 타입 | 설명 |
| ------ | ------ | ------ |
| `title` | `string?` | 제목 |
| `subject` | `string?` | 주제 |
| `creator` | `string?` | 작성자 |
| `keywords` | `string?` | 키워드 |
| `description` | `string?` | 설명 |
| `last_modified_by` / `lastModifiedBy` | `string?` | 마지막 수정자 |
| `revision` | `string?` | 수정 번호 |
| `created` | `string?` | 생성 날짜 (ISO 8601) |
| `modified` | `string?` | 수정 날짜 (ISO 8601) |
| `category` | `string?` | 분류 |
| `content_status` / `contentStatus` | `string?` | 콘텐츠 상태 |

### 앱 속성 (App Properties)

애플리케이션 관련 메타데이터를 다룹니다.

**Rust:**

```rust
use sheetkit::doc_props::AppProperties;

wb.set_app_props(AppProperties {
    application: Some("SheetKit".into()),
    doc_security: Some(0),
    company: Some("ACME Corp".into()),
    app_version: Some("1.0".into()),
    manager: Some("Department Lead".into()),
    template: None,
});

let app_props = wb.get_app_props();
```

**TypeScript:**

```typescript
wb.setAppProps({
    application: "SheetKit",
    docSecurity: 0,
    company: "ACME Corp",
    appVersion: "1.0",
    manager: "Department Lead",
});

const appProps = wb.getAppProps();
```

**AppProperties 속성:**

| 속성 | 타입 | 설명 |
| ------ | ------ | ------ |
| `application` | `string?` | 애플리케이션 이름 |
| `doc_security` / `docSecurity` | `u32?` / `number?` | 보안 수준 |
| `company` | `string?` | 회사 이름 |
| `app_version` / `appVersion` | `string?` | 앱 버전 |
| `manager` | `string?` | 관리자 |
| `template` | `string?` | 템플릿 |

### 사용자 정의 속성 (Custom Properties)

키-값 쌍으로 사용자 정의 메타데이터를 저장합니다. 값은 문자열, 숫자, 불리언 타입을 지원합니다.

**Rust:**

```rust
use sheetkit::doc_props::CustomPropertyValue;

wb.set_custom_property("Department", CustomPropertyValue::String("Engineering".into()));
wb.set_custom_property("Version", CustomPropertyValue::Int(3));
wb.set_custom_property("Approved", CustomPropertyValue::Bool(true));
wb.set_custom_property("Rating", CustomPropertyValue::Float(4.5));

let val = wb.get_custom_property("Department");
// Some(CustomPropertyValue::String("Engineering"))

let deleted = wb.delete_custom_property("Deprecated");
// true if existed
```

**TypeScript:**

```typescript
wb.setCustomProperty("Department", "Engineering");
wb.setCustomProperty("Version", 3);
wb.setCustomProperty("Approved", true);
wb.setCustomProperty("Rating", 4.5);

const val = wb.getCustomProperty("Department");
// "Engineering"

const deleted: boolean = wb.deleteCustomProperty("Deprecated");
```

> TypeScript에서 정수 값은 자동으로 Int로 변환되고, 소수점이 있는 숫자는 Float으로 저장됩니다.

---

## 워크북 보호

워크북 구조(시트 추가/삭제/이름 변경)와 창 위치를 보호하는 기능을 다룹니다. 선택적으로 비밀번호를 설정할 수 있습니다.

### `protect_workbook(config)` / `protectWorkbook(config)`

워크북 보호를 설정합니다.

**Rust:**

```rust
use sheetkit::protection::WorkbookProtectionConfig;

wb.protect_workbook(WorkbookProtectionConfig {
    password: Some("secret123".into()),
    lock_structure: true,
    lock_windows: false,
    lock_revision: false,
});
```

**TypeScript:**

```typescript
wb.protectWorkbook({
    password: "secret123",
    lockStructure: true,
    lockWindows: false,
    lockRevision: false,
});
```

### `unprotect_workbook()` / `unprotectWorkbook()`

워크북 보호를 해제합니다.

**Rust:**

```rust
wb.unprotect_workbook();
```

**TypeScript:**

```typescript
wb.unprotectWorkbook();
```

### `is_workbook_protected()` / `isWorkbookProtected()`

워크북이 보호되어 있는지 확인합니다.

**Rust:**

```rust
let protected: bool = wb.is_workbook_protected();
```

**TypeScript:**

```typescript
const isProtected: boolean = wb.isWorkbookProtected();
```

### WorkbookProtectionConfig 속성

| 속성 | 타입 | 기본값 | 설명 |
| ------ | ------ | -------- | ------ |
| `password` | `string?` | `None` | 보호 비밀번호 (레거시 해시로 저장) |
| `lock_structure` / `lockStructure` | `bool` / `boolean?` | `false` | 시트 추가/삭제/이름 변경 차단 |
| `lock_windows` / `lockWindows` | `bool` / `boolean?` | `false` | 창 위치/크기 변경 차단 |
| `lock_revision` / `lockRevision` | `bool` / `boolean?` | `false` | 수정 추적 잠금 |

> 비밀번호는 Excel의 레거시 16비트 해시 알고리즘으로 저장됩니다. 이 해시는 암호학적으로 안전하지 않습니다.

---

## 시트 보호

개별 시트의 편집을 제한하는 기능을 다룹니다. 선택적으로 비밀번호를 설정하고 특정 작업을 허용할 수 있습니다.

### `protect_sheet` / `protectSheet`

시트를 보호합니다. 모든 권한 불리언 값은 기본적으로 `false`(금지)이며, `true`로 설정하면 보호 상태에서도 해당 작업이 허용됩니다.

**Rust:**

```rust
use sheetkit::sheet::SheetProtectionConfig;

wb.protect_sheet("Sheet1", &SheetProtectionConfig {
    password: Some("mypass".to_string()),
    format_cells: true,
    insert_rows: true,
    sort: true,
    ..SheetProtectionConfig::default()
})?;
```

**TypeScript:**

```typescript
wb.protectSheet("Sheet1", {
    password: "mypass",
    formatCells: true,
    insertRows: true,
    sort: true,
});

// Protect with defaults (all actions forbidden, no password)
wb.protectSheet("Sheet1");
```

### `unprotect_sheet` / `unprotectSheet`

시트 보호를 해제합니다.

**Rust:**

```rust
wb.unprotect_sheet("Sheet1")?;
```

**TypeScript:**

```typescript
wb.unprotectSheet("Sheet1");
```

### `is_sheet_protected` / `isSheetProtected`

시트가 보호되어 있는지 확인합니다.

**Rust:**

```rust
let protected: bool = wb.is_sheet_protected("Sheet1")?;
```

**TypeScript:**

```typescript
const isProtected: boolean = wb.isSheetProtected("Sheet1");
```

### SheetProtectionConfig 속성

| 속성 | Rust 타입 | TypeScript 타입 | 기본값 | 설명 |
| ------ | ----------- | ----------------- | -------- | ------ |
| `password` | `Option<String>` | `string?` | `None` | 보호 비밀번호 (레거시 해시로 저장) |
| `select_locked_cells` / `selectLockedCells` | `bool` | `boolean?` | `false` | 잠긴 셀 선택 허용 |
| `select_unlocked_cells` / `selectUnlockedCells` | `bool` | `boolean?` | `false` | 잠기지 않은 셀 선택 허용 |
| `format_cells` / `formatCells` | `bool` | `boolean?` | `false` | 셀 서식 변경 허용 |
| `format_columns` / `formatColumns` | `bool` | `boolean?` | `false` | 열 서식 변경 허용 |
| `format_rows` / `formatRows` | `bool` | `boolean?` | `false` | 행 서식 변경 허용 |
| `insert_columns` / `insertColumns` | `bool` | `boolean?` | `false` | 열 삽입 허용 |
| `insert_rows` / `insertRows` | `bool` | `boolean?` | `false` | 행 삽입 허용 |
| `insert_hyperlinks` / `insertHyperlinks` | `bool` | `boolean?` | `false` | 하이퍼링크 삽입 허용 |
| `delete_columns` / `deleteColumns` | `bool` | `boolean?` | `false` | 열 삭제 허용 |
| `delete_rows` / `deleteRows` | `bool` | `boolean?` | `false` | 행 삭제 허용 |
| `sort` | `bool` | `boolean?` | `false` | 정렬 허용 |
| `auto_filter` / `autoFilter` | `bool` | `boolean?` | `false` | 자동 필터 사용 허용 |
| `pivot_tables` / `pivotTables` | `bool` | `boolean?` | `false` | 피벗 테이블 사용 허용 |

> 비밀번호는 Excel의 레거시 16비트 해시 알고리즘으로 저장됩니다. 이 해시는 암호학적으로 안전하지 않습니다.

---

## 수식 평가

셀 수식을 파싱하고 실행하는 기능을 다룹니다. nom 파서로 수식을 AST로 변환한 후 평가 엔진이 결과를 계산합니다.

### `set_cell_formula` / `setCellFormula`

단일 셀에 수식을 설정합니다.

**Rust:**

```rust
wb.set_cell_formula("Sheet1", "C1", "SUM(A1:B1)")?;
```

**TypeScript:**

```typescript
wb.setCellFormula("Sheet1", "C1", "SUM(A1:B1)");
```

### `fill_formula` / `fillFormula`

단일 열 범위에 수식을 채우며, 각 행에 맞게 행 참조를 자동으로 조정합니다. 절대 행 참조(`$1`)는 조정되지 않습니다. 범위의 첫 번째 셀은 수식을 그대로 받고, 이후 셀들은 행 오프셋만큼 행 참조가 이동됩니다.

**Rust:**

```rust
// D2 = SUM(A2:C2), D3 = SUM(A3:C3), ..., D10 = SUM(A10:C10)으로 설정
wb.fill_formula("Sheet1", "D2:D10", "SUM(A2:C2)")?;

// 절대 참조는 보존된다:
// E2 = $A$1*B2, E3 = $A$1*B3, E4 = $A$1*B4
wb.fill_formula("Sheet1", "E2:E4", "$A$1*B2")?;
```

**TypeScript:**

```typescript
wb.fillFormula("Sheet1", "D2:D10", "SUM(A2:C2)");
wb.fillFormula("Sheet1", "E2:E4", "$A$1*B2");
```

> 단일 열 범위만 지원됩니다 (예: `"D2:D10"`). 다중 열 범위는 오류를 반환합니다.

### `evaluate_formula(sheet, formula)` / `evaluateFormula(sheet, formula)`

주어진 시트 컨텍스트에서 수식 문자열을 평가하여 결과를 반환합니다. 워크북의 현재 셀 데이터를 참조할 수 있습니다.

**Rust:**

```rust
wb.set_cell_value("Sheet1", "A1", CellValue::Number(10.0))?;
wb.set_cell_value("Sheet1", "A2", CellValue::Number(20.0))?;

let result = wb.evaluate_formula("Sheet1", "SUM(A1:A2)")?;
// CellValue::Number(30.0)
```

**TypeScript:**

```typescript
wb.setCellValue("Sheet1", "A1", 10);
wb.setCellValue("Sheet1", "A2", 20);

const result = wb.evaluateFormula("Sheet1", "SUM(A1:A2)");
// 30
```

### `calculate_all()` / `calculateAll()`

워크북의 모든 수식 셀을 재계산합니다. 의존성 그래프를 구축하고 위상 정렬을 수행하여 올바른 순서로 평가합니다.

**Rust:**

```rust
wb.calculate_all()?;
```

**TypeScript:**

```typescript
wb.calculateAll();
```

> 순환 참조가 발견되면 오류가 발생합니다. 최대 재귀 깊이는 1,024입니다. WebAssembly에서는 네이티브 재귀의 가중치 상한도 적용됩니다([알려진 제한 사항](../guide/known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)).

### 수식 리소스 제한 (`FormulaLimits`)

수식 파싱, 수식 편집, 계산은 작업마다 `FormulaLimits` 하나를 사용합니다. Rust에서는 `set_cell_formula_with_limits`, `fill_formula_with_limits`, `evaluate_formula_with_limits`, `calculate_all_with_limits`의 마지막 인수로 전달하고, `_with_limits`가 없는 메서드는 워크북의 신뢰 수준에 맞는 `wb.default_formula_limits()`를 사용합니다. Node.js에서는 `setCellFormula`, `fillFormula`, `evaluateFormula`, `calculateAll`의 마지막 `limits` 인수로 전달하며, 지정하지 않은 필드는 워크북의 기본 제한을 따릅니다. `FormulaLimits::secure_default()`와 `FormulaLimits::default()`는 untrusted 기본값을 반환합니다.

`per_formula_*`는 수식 하나에, `operation_*`은 `calculateAll` 한 번, `evaluateFormula` 한 번, 또는 수식 편집 한 번 전체에 누적으로 적용됩니다. Node.js 필드 이름은 Rust 이름의 camelCase입니다. 각 값은 음수가 아닌 안전한 정수여야 하고 상한 이하여야 합니다. 상한을 넘는 값은 작업을 시작하기 전에 리소스 제한 오류로 거부됩니다. 표의 상한은 untrusted 워크북의 상한입니다. trusted 워크북에는 `per_formula_nesting_depth`(128)와 `per_formula_binary_chain_depth`(4,096)를 제외하면 상한이 없습니다.

| Rust / Node.js | 기본값 | Trusted | 상한 | 설명 |
| --- | --- | --- | --- | --- |
| `per_formula_input_bytes` / `perFormulaInputBytes` | 32,768 | 32,768 | 65,536 | 수식 하나의 UTF-8 텍스트 바이트 |
| `per_formula_nesting_depth` / `perFormulaNestingDepth` | 64 | 128 | 128 | 중첩된 함수, 괄호, 단항 연산자 깊이 |
| `per_formula_binary_chain_depth` / `perFormulaBinaryChainDepth` | 512 | 4,096 | 4,096 | 이어진 이항 연산자 수 |
| `per_formula_tokens` / `perFormulaTokens` | 16,384 | 65,536 | 65,536 | 수식 하나의 token 수 |
| `per_formula_ast_nodes` / `perFormulaAstNodes` | 16,384 | 32,768 | 32,768 | 수식 하나의 구문 트리 노드 수 |
| `per_formula_read_bytes` / `perFormulaReadBytes` | 256 MiB | 제한 없음 | 4 GiB | 수식 하나를 평가하는 동안 셀에서 복사해 보관하는 값의 메모리(펼친 범위 포함). 범위는 넓이로 셉니다. 넘으면 dimension `retained_bytes` |
| `per_formula_output_bytes` / `perFormulaOutputBytes` | 1 MiB | 제한 없음 | 64 MiB | 수식 하나가 만드는 텍스트 값 하나의 UTF-8 바이트(`&`, `CONCAT`, `REPT`, `SUBSTITUTE`, `TEXT` 등). 넘으면 dimension `output_bytes` |
| `operation_input_bytes` / `operationInputBytes` | 256 MiB | 제한 없음 | 4 GiB | 파싱하거나 검사하는 수식 텍스트 바이트 |
| `operation_tokens` / `operationTokens` | 268,435,456 | 제한 없음 | 4,294,967,296 | 모든 수식의 token 수 |
| `operation_ast_nodes` / `operationAstNodes` | 16,777,216 | 제한 없음 | 67,108,864 | 한 계산 동안 보관하는 구문 트리 노드 수 |
| `operation_range_cells` / `operationRangeCells` | 268,435,456 | 제한 없음 | 4,294,967,296 | 범위 참조가 방문하거나 수식 편집이 대상으로 하는 셀 수. 범위는 넓이로 셉니다 |
| `operation_dependency_edges` / `operationDependencyEdges` | 67,108,864 | 제한 없음 | 1,073,741,824 | 계산 순서를 정할 때 세는 수식 셀 사이의 참조 수. 값만 있는 셀을 가리키는 범위는 셀마다 세지 않습니다 |
| `operation_ready_queue_ops` / `operationReadyQueueOps` | 8,388,608 | 제한 없음 | 33,554,432 | 수식당 2회. 파싱 전에 검사하므로 한 계산이 다루는 수식 수도 제한합니다 |
| `operation_evaluation_steps` / `operationEvaluationSteps` | 67,108,864 | 제한 없음 | 1,073,741,824 | 평가한 구문 트리 노드와 함수 내부 반복 작업 |
| `operation_match_work` / `operationMatchWork` | 4,294,967,296 | 제한 없음 | 68,719,476,736 | 와일드카드와 조건 비교 작업량 |
| `operation_output_bytes` / `operationOutputBytes` | 1 GiB | 제한 없음 | 16 GiB | 평가가 만드는 모든 텍스트의 바이트. 중간 값, 그리고 수식 편집이 쓰는 수식 텍스트와 결과를 포함합니다 |
| `operation_read_bytes` / `operationReadBytes` | 4 GiB | 제한 없음 | 64 GiB | 평가를 위해 셀에서 복사하는 텍스트 바이트. `operationOutputBytes`와 따로 셉니다. 넘으면 dimension `output_bytes` |

기본값 열은 untrusted 워크북, Trusted 열은 trusted 워크북이 제한을 지정하지 않았을 때 쓰는 값입니다. 명시적으로 지정한 값은 신뢰 수준과 관계없이 그대로 적용됩니다.

`calculate_all`은 수식을 파싱하기 전에 수식 셀 수를 세고 수식마다 ready queue 작업 2회를 검사합니다. 따라서 기본값에서 한 계산은 최대 4,194,304개의 수식을 다룹니다.

제한을 넘으면 category, dimension, limit, observed, stage를 담은 리소스 제한 오류가 발생합니다. Rust에서는 `Error::ResourceLimitExceeded`이고, Node.js에서는 `isResourceLimitError`로 판별합니다. `per_formula_read_bytes`는 dimension `retained_bytes`를, `per_formula_output_bytes`, `operation_read_bytes`, `operation_output_bytes`는 `output_bytes`를 보고하고, 수식이 너무 많으면 `operation_count`를 보고합니다. 실패한 작업은 셀을 하나도 바꾸지 않습니다.

넘은 제한이 untrusted 기본값이면 메시지 끝에 [안내 문구](../guide/trust-levels.md#제한-오류의-안내-문구)가 붙습니다.

기본값은 큰 워크북을 처리할 수 있게 정했으므로, 악의적인 파일을 이 값으로 계산하면 제한에 걸리기 전까지 수 GB의 메모리와 수십 초의 CPU를 쓸 수 있습니다. 신뢰할 수 없는 파일에는 더 낮은 값을 지정하세요. [1.1 마이그레이션](../guide/migration-v1-1.md#신뢰할-수-없는-파일-다루기)에 보수적인 설정 예가 있습니다.

**Rust:**

```rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_range_cells: 1 << 20,
    operation_read_bytes: 256 * 1024 * 1024,
    ..wb.default_formula_limits()
};
wb.calculate_all_with_limits(limits)?;
```

**TypeScript:**

```typescript
wb.calculateAll({ operationRangeCells: 1_048_576, operationReadBytes: 256 * 1024 * 1024 });
```

### 열 전체와 행 전체 참조

수식에 `A:A`, `$A:$C`, `b:a`, `Sheet1!A:B`, `'My Sheet'!$B:$B` 같은 열 전체 참조와 `1:1`, `$2:3`, `Sheet1!1:3` 같은 행 전체 참조를 쓸 수 있습니다. 열 범위는 1행부터 1,048,576행까지, 행 범위는 `A`열부터 `XFD`열까지이므로 `ROWS(A:A)`는 1,048,576이고 `COLUMNS(1:1)`은 16,384입니다. `XFD`를 넘는 열(`XFE:XFE`), 0행(`0:0`), 1,048,576을 넘는 행, `A:B1`, `A:1`, `1:2A` 같은 혼합 형태는 parse 오류입니다.

**Rust:**

```rust
let total = wb.evaluate_formula("Sheet1", "SUM(A:A)")?;
let hits = wb.evaluate_formula("Sheet1", "COUNTIF(Data!B:B,\">100\")")?;
```

**TypeScript:**

```typescript
const total = wb.evaluateFormula("Sheet1", "SUM(A:A)");
const hits = wb.evaluateFormula("Sheet1", 'COUNTIF(Data!B:B,">100")');
```

범위를 읽을 때 평가기는 신뢰 수준과 관계없이 범위 안에서 값이 있는 셀만 방문합니다. 결과는 범위의 모든 칸을 읽을 때와 같습니다.

다만 수식 제한은 셀을 읽기 전에 범위 넓이로 사용량을 셉니다. 빈 셀을 포함해 사각형 안의 셀마다 `operation_range_cells` 1칸과 `per_formula_read_bytes`의 `CellValue` 한 칸(64비트 빌드에서 32바이트)을 씁니다. untrusted 기본값에서 열 전체 참조 하나는 `operation_range_cells`의 1,048,576칸과 `per_formula_read_bytes`의 32 MiB를 쓰므로, 수식 하나에 약 8개, 계산 한 번 전체에 약 256개까지 들어갑니다. `A1:XFD1048576` 같은 시트 전체 범위는 셀을 읽기 전에 거부됩니다. 행 전체 참조 하나는 16,384칸입니다. trusted 워크북에는 이 제한이 없습니다.

### 빈 셀과 하나의 값이 필요한 자리의 범위

빈 셀은 Excel의 규칙을 따릅니다. 조건에서 `""`는 빈 셀과 빈 텍스트에, `"="`는 빈 셀에만, `"<>"`는 비어 있지 않은 모든 셀에 맞습니다. 피연산자가 있으면 빈 셀은 `<>` 조건에만 맞습니다. 빈 조회 값은 0이며, 조회는 빈 셀을 건너뜁니다. 결과가 빈 값인 수식은 0을 저장하고, 비교에서 빈 셀은 상대 피연산자에 따라 0, `""`, `FALSE`로 봅니다.

`=A1:A5*2`처럼 셀 수식이 하나의 값이 필요한 자리에 범위를 쓰면, `calculate_all`은 Excel의 암시적 교집합처럼 수식이 있는 행이나 열(사각형이면 둘 다)과 겹치는 셀을 사용하고, 겹치는 셀이 없으면 `#VALUE!`를 반환합니다. `evaluate_formula`는 수식이 놓인 셀이 없으므로 범위의 첫 셀을 읽습니다. 확인한 경우는 [1.1 마이그레이션](../guide/migration-v1-1.md#빈-셀-처리)에 있습니다.

### 사용자 정의 셀 데이터 provider

평가기는 `sheetkit_core::formula`의 `CellDataProvider` trait을 통해 셀을 읽습니다. 워크북 메서드는 내장 provider를 사용합니다. 직접 가진 데이터로 수식을 계산하려면 이 trait을 구현하고 `sheetkit_core::formula::evaluate`를 호출하세요.

`occupied_cells`를 구현하면 평가기가 큰 범위를 값이 있는 셀만 읽을 수 있습니다.

```rust
fn occupied_cells(
    &self,
    sheet: &str,
    area: CellArea,
    out: &mut Vec<(u32, u32)>,
) -> Result<OccupiedCells>;
```

이 메서드는 `area`(1부터 시작하는 `min_col`, `min_row`, `max_col`, `max_row`를 양 끝 포함으로 갖는 `CellArea`) 안에서 `CellValue::Empty`가 아닌 값으로 읽힐 수 있는 모든 셀의 `(col, row)`를 행 우선 순서(행, 그다음 열)로 `out`에 추가하고 `OccupiedCells::Listed`를 반환해야 합니다. 추가하지 않은 위치는 `Empty`로 읽혀야 하고 수식을 담아서는 안 됩니다. 필요 없는 위치를 더 넣는 것은 허용됩니다. `out`은 `try_reserve`로 늘리고 할당에 실패하면 오류를 반환하세요.

기본 구현은 `OccupiedCells::Unsupported`를 반환하며, 이때 평가기는 이전처럼 범위의 모든 위치를 `get_cell`로 읽습니다. 기존 구현은 그대로 컴파일되고 동작도 같지만, 시트 전체 범위 하나에 `get_cell`을 17,179,869,184번 호출합니다. 수식에 큰 범위나 열 전체 범위를 쓴다면 `occupied_cells`를 구현하세요.

일부 공개 helper는 여전히 범위의 모든 위치를 읽습니다. `Evaluator::expand_range`, `Evaluator::flatten_args_to_values`, `functions::collect_criteria_range_values`는 범위의 모든 칸에 값을 만들고, `build_dependency_graph`와 `build_dependency_graph_from_parsed`는 범위의 셀마다 untrusted 기본 dependency edge 제한에 사용량을 셉니다. 평가기 자체의 함수와 `calculate_all`은 이 helper를 쓰지 않습니다.

### 지원 함수 목록 (164개, 10개 카테고리)

#### 수학 함수 (Math) -- 20개

| 함수 | 설명 |
| ------ | ------ |
| `SUM` | 합계 |
| `PRODUCT` | 곱 |
| `ABS` | 절대값 |
| `INT` | 정수 변환 (내림) |
| `MOD` | 나머지 |
| `POWER` | 거듭제곱 |
| `SQRT` | 제곱근 |
| `ROUND` | 반올림 |
| `ROUNDUP` | 올림 |
| `ROUNDDOWN` | 내림 |
| `CEILING` | 올림 (배수) |
| `FLOOR` | 내림 (배수) |
| `SIGN` | 부호 |
| `RAND` | 난수 (0-1) |
| `RANDBETWEEN` | 정수 난수 (범위) |
| `PI` | 원주율 |
| `LOG` | 로그 |
| `LOG10` | 상용 로그 |
| `LN` | 자연 로그 |
| `EXP` | 지수 함수 |
| `QUOTIENT` | 정수 몫 |
| `FACT` | 팩토리얼 |
| `SUMIF` | 조건부 합계 |
| `SUMIFS` | 다중 조건부 합계 |

#### 통계 함수 (Statistical) -- 16개

| 함수 | 설명 |
| ------ | ------ |
| `AVERAGE` | 평균 |
| `COUNT` | 숫자 셀 개수 |
| `COUNTA` | 비어 있지 않은 셀 개수 |
| `COUNTBLANK` | 빈 셀 개수 |
| `COUNTIF` | 조건부 개수 |
| `COUNTIFS` | 다중 조건부 개수 |
| `MIN` | 최소값 |
| `MAX` | 최대값 |
| `MEDIAN` | 중앙값 |
| `MODE` | 최빈값 |
| `LARGE` | N번째 큰 값 |
| `SMALL` | N번째 작은 값 |
| `RANK` | 순위 |
| `AVERAGEIF` | 조건부 평균 |
| `AVERAGEIFS` | 다중 조건부 평균 |

#### 논리 함수 (Logical) -- 10개

| 함수 | 설명 |
| ------ | ------ |
| `IF` | 조건 분기 |
| `AND` | 논리곱 |
| `OR` | 논리합 |
| `NOT` | 부정 |
| `XOR` | 배타적 논리합 |
| `TRUE` | TRUE 상수 |
| `FALSE` | FALSE 상수 |
| `IFERROR` | 오류 시 대체값 |
| `IFNA` | #N/A 시 대체값 |
| `IFS` | 다중 조건 분기 |
| `SWITCH` | 값 기반 분기 |

#### 텍스트 함수 (Text) -- 15개

| 함수 | 설명 |
| ------ | ------ |
| `LEN` | 문자열 길이 |
| `LOWER` | 소문자 변환 |
| `UPPER` | 대문자 변환 |
| `TRIM` | 공백 제거 |
| `LEFT` | 왼쪽 문자 추출 |
| `RIGHT` | 오른쪽 문자 추출 |
| `MID` | 중간 문자 추출 |
| `CONCATENATE` | 문자열 연결 |
| `CONCAT` | 문자열 연결 (최신) |
| `FIND` | 문자열 찾기 (대소문자 구분) |
| `SEARCH` | 문자열 찾기 (대소문자 무시) |
| `SUBSTITUTE` | 문자열 치환 |
| `REPLACE` | 위치 기반 문자열 교체 |
| `REPT` | 문자열 반복 |
| `EXACT` | 완전 일치 비교 |
| `T` | 텍스트 변환 |
| `PROPER` | 단어 첫 글자 대문자 |

#### 정보 함수 (Information) -- 11개

| 함수 | 설명 |
| ------ | ------ |
| `ISNUMBER` | 숫자 여부 |
| `ISTEXT` | 텍스트 여부 |
| `ISBLANK` | 빈 셀 여부 |
| `ISERROR` | 오류 여부 (#N/A 포함) |
| `ISERR` | 오류 여부 (#N/A 제외) |
| `ISNA` | #N/A 여부 |
| `ISLOGICAL` | 논리값 여부 |
| `ISEVEN` | 짝수 여부 |
| `ISODD` | 홀수 여부 |
| `TYPE` | 값 유형 번호 |
| `N` | 숫자 변환 |
| `NA` | #N/A 생성 |
| `ERROR.TYPE` | 오류 유형 번호 |

#### 변환 함수 (Conversion) -- 2개

| 함수 | 설명 |
|------|------|
| `VALUE` | 텍스트를 숫자로 변환 |
| `TEXT` | 값을 서식 문자열로 변환 |

#### 날짜/시각 함수 (Date/Time) -- 17개

| 함수 | 설명 |
| ------ | ------ |
| `DATE` | 연/월/일로 날짜 생성 |
| `TODAY` | 오늘 날짜 |
| `NOW` | 현재 날짜 및 시각 |
| `YEAR` | 연도 추출 |
| `MONTH` | 월 추출 |
| `DAY` | 일 추출 |
| `HOUR` | 시 추출 |
| `MINUTE` | 분 추출 |
| `SECOND` | 초 추출 |
| `DATEDIF` | 날짜 차이 계산 |
| `EDATE` | N개월 후 날짜 |
| `EOMONTH` | N개월 후 월말 |
| `DATEVALUE` | 텍스트를 날짜로 변환 |
| `WEEKDAY` | 요일 번호 |
| `WEEKNUM` | 주차 번호 |
| `NETWORKDAYS` | 근무일수 계산 |
| `WORKDAY` | N 근무일 후 날짜 |

`DATE`는 결과 날짜가 `1899-12-31`(시리얼 `0`) 이전이거나 `9999-12-31` 이후이면 `#NUM!`을 반환합니다(`DATE(1900,1,0)`은 `0`을 반환합니다).

`TODAY()`와 `NOW()`는 `jiff::tz::TimeZone::system()`으로 로컬 시간대를 결정합니다. 먼저 성공적으로 조회한 시간대 캐시를 최대 5분간 재사용하며, 캐시가 비었거나 만료된 경우 `TZ` 환경 변수가 설정되어 있으면 Windows를 포함해 그 값을 플랫폼 설정보다 먼저 확인하고, 그렇지 않으면 플랫폼 설정을 사용합니다. jiff는 선택한 시간대 데이터베이스에서 시간대 이름을 조회하며, 이 데이터베이스는 번들에 포함된 것일 수 있습니다. 이전에 캐시한 시간대를 재사용하지 않도록 프로세스를 시작하기 전에 `TZ`를 설정하세요. 설정된 `TZ`를 해석할 수 없거나 플랫폼 조회에 실패하면 캐시되지 않고 UTC처럼 동작하는 `Etc/Unknown`을 사용합니다. Windows에서는 jiff가 Windows 시간대 키를 IANA 시간대로 매핑하며, Windows의 자동 일광 절약 시간제(DST) 조정을 끈 상태의 동작은 검증되지 않았습니다. 1970년 이전이거나 jiff의 범위(`-009999-01-02T01:59:59Z`~`9999-12-30T22:00:00.999999999Z`)를 벗어난 시계 값은 더 이상 panic을 일으키지 않으며(1.0.1은 1970년 이전 시계에서 panic했습니다), 범위 밖의 시계에서는 `#NUM!`을 반환합니다.

#### 찾기/참조 함수 (Lookup) -- 11개

| 함수 | 설명 |
| ------ | ------ |
| `VLOOKUP` | 세로 방향 조회 |
| `HLOOKUP` | 가로 방향 조회 |
| `INDEX` | 범위에서 값 추출 |
| `MATCH` | 위치 찾기 |
| `LOOKUP` | 벡터 조회 |
| `ROW` | 행 번호 |
| `COLUMN` | 열 번호 |
| `ROWS` | 범위의 행 수 |
| `COLUMNS` | 범위의 열 수 |
| `CHOOSE` | 인덱스로 값 선택 |
| `ADDRESS` | 셀 주소 문자열 생성 |

#### 재무 함수 (Financial) -- 21개

| 함수 | 설명 |
| ------ | ------ |
| `FV` | 미래 가치 |
| `PV` | 현재 가치 |
| `NPV` | 순현재가치 |
| `IRR` | 내부수익률 |
| `PMT` | 정기 납입금 |
| `IPMT` | 이자 부분 |
| `PPMT` | 원금 부분 |
| `RATE` | 이자율 |
| `NPER` | 납입 횟수 |
| `DB` | 정률법 감가상각 |
| `DDB` | 이중 체감법 감가상각 |
| `SLN` | 정액법 감가상각 |
| `SYD` | 연수합계법 감가상각 |
| `EFFECT` | 실효 이자율 |
| `NOMINAL` | 명목 이자율 |
| `DOLLARDE` | 분수 가격을 소수로 변환 |
| `DOLLARFR` | 소수 가격을 분수로 변환 |
| `CUMIPMT` | 누적 이자 |
| `CUMPRINC` | 누적 원금 |
| `XNPV` | 비정기 순현재가치 |
| `XIRR` | 비정기 내부수익률 |

#### 공학 함수 (Engineering) -- 33개

| 함수 | 설명 |
| ------ | ------ |
| `BIN2DEC` | 2진수를 10진수로 변환 |
| `BIN2HEX` | 2진수를 16진수로 변환 |
| `BIN2OCT` | 2진수를 8진수로 변환 |
| `DEC2BIN` | 10진수를 2진수로 변환 |
| `DEC2HEX` | 10진수를 16진수로 변환 |
| `DEC2OCT` | 10진수를 8진수로 변환 |
| `HEX2BIN` | 16진수를 2진수로 변환 |
| `HEX2DEC` | 16진수를 10진수로 변환 |
| `HEX2OCT` | 16진수를 8진수로 변환 |
| `OCT2BIN` | 8진수를 2진수로 변환 |
| `OCT2DEC` | 8진수를 10진수로 변환 |
| `OCT2HEX` | 8진수를 16진수로 변환 |
| `DELTA` | 두 값이 같은지 확인 |
| `GESTEP` | 값이 임계값 이상인지 확인 |
| `ERF` | 오차 함수 |
| `ERFC` | 여오차 함수 |
| `COMPLEX` | 복소수 생성 |
| `IMREAL` | 복소수의 실수부 |
| `IMAGINARY` | 복소수의 허수부 |
| `IMABS` | 복소수의 절대값 |
| `IMARGUMENT` | 복소수의 편각 |
| `IMCONJUGATE` | 복소수의 켤레 |
| `IMSUM` | 복소수 합 |
| `IMSUB` | 복소수 차 |
| `IMPRODUCT` | 복소수 곱 |
| `IMDIV` | 복소수 나눗셈 |
| `IMPOWER` | 복소수 거듭제곱 |
| `IMSQRT` | 복소수 제곱근 |
| `CONVERT` | 단위 변환 |
| `BESSELI` | 수정 Bessel 함수 I |
| `BESSELJ` | Bessel 함수 J |
| `BESSELK` | 수정 Bessel 함수 K |
| `BESSELY` | Bessel 함수 Y |

> 참고: 함수 이름은 대소문자를 구분하지 않으며, 지원하지 않는 함수는 오류를 반환합니다. 평가기는 셀 참조(A1, $B$2), 범위 참조(A1:C10), 열 전체와 행 전체 참조(A:A, 1:1), 다른 시트 참조(Sheet2!A1), 표준 연산자(+, -, *, /, ^, &, 비교 연산자)를 지원합니다.

---

## 피벗 테이블

피벗 테이블을 생성, 조회, 삭제하는 기능을 다룹니다. 소스 데이터 범위로부터 행/열/데이터 필드를 지정하여 피벗 테이블을 구성합니다.

### `add_pivot_table(config)` / `addPivotTable(config)`

피벗 테이블을 추가합니다.

**Rust:**

```rust
use sheetkit::pivot::*;

wb.add_pivot_table(&PivotTableConfig {
    name: "SalesPivot".into(),
    source_sheet: "RawData".into(),
    source_range: "A1:D100".into(),
    target_sheet: "PivotSheet".into(),
    target_cell: "A3".into(),
    rows: vec![
        PivotField { name: "Region".into() },
        PivotField { name: "Product".into() },
    ],
    columns: vec![
        PivotField { name: "Quarter".into() },
    ],
    data: vec![
        PivotDataField {
            name: "Revenue".into(),
            function: AggregateFunction::Sum,
            display_name: Some("Total Revenue".into()),
        },
        PivotDataField {
            name: "Quantity".into(),
            function: AggregateFunction::Count,
            display_name: None,
        },
    ],
})?;
```

**TypeScript:**

```typescript
wb.addPivotTable({
    name: "SalesPivot",
    sourceSheet: "RawData",
    sourceRange: "A1:D100",
    targetSheet: "PivotSheet",
    targetCell: "A3",
    rows: [
        { name: "Region" },
        { name: "Product" },
    ],
    columns: [
        { name: "Quarter" },
    ],
    data: [
        { name: "Revenue", function: "sum", displayName: "Total Revenue" },
        { name: "Quantity", function: "count" },
    ],
});
```

> Node.js에서 `data[].function`은 지원되는 집계 함수(`sum`, `count`, `average`, `max`, `min`, `product`, `countNums`, `stdDev`, `stdDevP`, `var`, `varP`)만 허용되며, 지원되지 않는 값은 오류를 반환합니다.

### `get_pivot_tables()` / `getPivotTables()`

워크북의 모든 피벗 테이블 정보를 반환합니다.

**Rust:**

```rust
let tables = wb.get_pivot_tables();
for t in &tables {
    println!("{}: {}!{} -> {}!{}", t.name, t.source_sheet, t.source_range, t.target_sheet, t.location);
}
```

**TypeScript:**

```typescript
const tables = wb.getPivotTables();
for (const t of tables) {
    console.log(`${t.name}: ${t.sourceSheet}!${t.sourceRange} -> ${t.targetSheet}!${t.location}`);
}
```

**PivotTableInfo 구조:**

| 속성 | 타입 | 설명 |
| ------ | ------ | ------ |
| `name` | `string` | 피벗 테이블 이름 |
| `source_sheet` / `sourceSheet` | `string` | 소스 데이터 시트 이름 |
| `source_range` / `sourceRange` | `string` | 소스 데이터 범위 |
| `target_sheet` / `targetSheet` | `string` | 대상 시트 이름 |
| `location` | `string` | 피벗 테이블 위치 |

### `delete_pivot_table(name)` / `deletePivotTable(name)`

이름으로 피벗 테이블을 삭제합니다.

**Rust:**

```rust
wb.delete_pivot_table("SalesPivot")?;
```

**TypeScript:**

```typescript
wb.deletePivotTable("SalesPivot");
```

### PivotTableConfig 구조

| 속성 | 타입 | 설명 |
| ------ | ------ | ------ |
| `name` | `string` | 피벗 테이블 이름 |
| `source_sheet` / `sourceSheet` | `string` | 소스 데이터가 있는 시트 |
| `source_range` / `sourceRange` | `string` | 소스 데이터 범위 (예: "A1:D100") |
| `target_sheet` / `targetSheet` | `string` | 피벗 테이블을 배치할 시트 |
| `target_cell` / `targetCell` | `string` | 피벗 테이블 시작 셀 |
| `rows` | `PivotField[]` | 행 필드 |
| `columns` | `PivotField[]` | 열 필드 |
| `data` | `PivotDataField[]` | 데이터(값) 필드 |

### AggregateFunction (집계 함수)

| 값 | 설명 |
| ---- | ------ |
| `sum` | 합계 |
| `count` | 개수 |
| `average` | 평균 |
| `max` | 최대값 |
| `min` | 최소값 |
| `product` | 곱 |
| `countNums` | 숫자 개수 |
| `stdDev` | 표준편차 |
| `stdDevP` | 모표준편차 |
| `var` | 분산 |
| `varP` | 모분산 |

---

## 스트림 라이터

대용량 시트를 쓰기 위한 순방향 전용 스트리밍 API입니다. `StreamWriter`는 모든 행을 메모리에 보관하지 않고 완료된 행 XML을 임시 파일에 스풀합니다. 현재 행은 버퍼링하고 열 설정과 병합 범위 같은 시트 메타데이터는 메모리에 유지합니다. 각 `write_row()` 호출은 행을 XML로 직렬화하여 `BufWriter`를 통해 `tempfile::tempfile()`로 만든 임시 파일에 기록합니다. 워크북에 적용하지 않은 라이터를 해제하면 해당 파일이 닫히며, 라이터를 적용하면 버퍼를 플러시하고 파일을 워크북으로 이전합니다. 이후 저장할 때마다 워크북은 전체 시트를 메모리에 올리지 않고 해당 파일에서 기록된 행 바이트를 읽어 ZIP 아카이브로 스트리밍합니다. Unix에서는 `tempfile::tempfile()`이 지원되는 경우 디렉터리 항목 없이 파일을 만들고, 그렇지 않으면 이름을 붙여 만든 뒤 즉시 unlink를 시도합니다. Windows에서는 닫힐 때 삭제되도록 표시합니다.

행은 오름차순으로만 쓸 수 있습니다. 스트리밍된 시트는 인라인 문자열을 사용하므로 shared string 테이블(SST) 인덱스를 재매핑할 필요가 없습니다. `apply_stream_writer` 이후 스트리밍된 시트의 셀 값은 직접 읽을 수 없으며, 데이터를 읽으려면 저장 후 다시 열어야 합니다.

`apply_stream_writer`는 아직 등록되지 않은 스타일 ID를 쓴 라이터도 받아들입니다. 스타일 ID는 저장할 때 검사합니다. 라이터로 기록한 셀, 행, 열 가운데 하나라도 워크북 스타일시트에 없는 스타일 ID를 쓰고 있으면, 모든 저장 메서드(경로 저장, 버퍼 저장, 동기와 비동기, 비밀번호 저장 포함)가 아무것도 쓰기 전에 `StyleNotFound`(`style not found: <id>`) 오류로 실패하며, 대상 경로의 기존 파일은 바뀌지 않습니다. 오류에는 빠진 ID 가운데 가장 큰 값이 들어갑니다. 스타일을 `add_style`로 등록한 뒤 저장하세요. 불러온 파일에 원래 있던 스타일 인덱스는 검사하지 않고 그대로 다시 씁니다.

### 사용 흐름

1. `new_stream_writer`로 스트림 라이터 생성
2. 열 너비, 셀 병합 등 설정
3. `write_row`로 행 데이터를 순서대로 기록
4. `apply_stream_writer`로 워크북에 적용

**Rust:**

```rust
use sheetkit::cell::CellValue;

let mut sw = wb.new_stream_writer("LargeData")?;

// Set column widths
sw.set_col_width(1, 15.0)?;   // Column A
sw.set_col_width(2, 20.0)?;   // Column B

// Add merge cells
sw.add_merge_cell("A1:B1")?;

// Write header row
sw.write_row(1, &[
    CellValue::from("Name"),
    CellValue::from("Value"),
])?;

// Write data rows (must be in ascending order)
for i in 2..=10000 {
    sw.write_row(i, &[
        CellValue::from(format!("Item {}", i - 1)),
        CellValue::Number(i as f64 * 1.5),
    ])?;
}

// Apply to workbook
let sheet_index = wb.apply_stream_writer(sw)?;
wb.save("large_data.xlsx")?;
```

**TypeScript:**

```typescript
const sw = wb.newStreamWriter("LargeData");

// Set column widths
sw.setColWidth(1, 15);   // Column A
sw.setColWidth(2, 20);   // Column B

// Set width for a range of columns
sw.setColWidthRange(3, 10, 12);  // Columns C-J

// Add merge cells
sw.addMergeCell("A1:B1");

// Write header row
sw.writeRow(1, ["Name", "Value"]);

// Write data rows
for (let i = 2; i <= 10000; i++) {
    sw.writeRow(i, [`Item ${i - 1}`, i * 1.5]);
}

// Apply to workbook
const sheetIndex: number = wb.applyStreamWriter(sw);
await wb.save("large_data.xlsx");
```

### StreamWriter API

#### `new_stream_writer(sheet_name)` / `newStreamWriter(sheetName)`

새 시트를 위한 스트림 라이터를 생성합니다.

#### `write_row(row, values)` / `writeRow(row, values)`

행 데이터를 기록합니다. 행 번호는 1부터 시작하며 반드시 오름차순이어야 합니다. Node.js에서 `writeRow`, `writeRows`, `writeRowWithStyle`은 `CellValueInput`(`iso?: string | null`이 선택 사항인 `DateValueInput`과 `FormulaValueInput` 포함)을 받으며 `iso: null`도 직접 허용합니다.

`StreamWriter`로 쓰는 `CellValue::Date`(또는 수식의 캐시된 `CellValue::Date`)는 `floor(serial)`이 `1..=2958465`(`1900..=9999`년)이고 반올림된 시각이 `24:00:00` 미만일 때만 `t="d"`(`YYYY-MM-DDTHH:MM:SS`, 가장 가까운 초로 반올림)로 기록됩니다. 그 밖의 유한한 날짜 시리얼은 `t` 속성 없이 숫자 셀로 기록되며 기존 스타일(`s`)과 수식(`<f>`)은 유지되므로, 날짜 숫자 서식 스타일이 없거나 `DateInterpretation::CellType`으로 열면 숫자 또는 숫자 캐시 수식 결과로 다시 읽힙니다. 유한하지 않은 날짜 시리얼(수식의 캐시된 날짜 결과 포함)은 쓰기 전에 `StreamNonFiniteValue` 오류로 거부됩니다.

#### `set_col_width(col, width)` / `setColWidth(col, width)`

열 너비를 설정합니다. `col`은 1부터 시작하는 열 번호입니다. 너비는 `Workbook::set_col_width`와 같이 0부터 255까지여야 하며, 그렇지 않으면 `ColumnWidthExceeded`를 반환합니다. `set_col_width_range`에도 같은 규칙이 적용됩니다.

#### `set_col_width_range(min_col, max_col, width)` / `setColWidthRange(minCol, maxCol, width)`

열 범위의 너비를 한 번에 설정합니다.

#### `add_merge_cell(reference)` / `addMergeCell(reference)`

셀 병합을 추가합니다 (예: "A1:C3"). Range는 canonical 형태로 저장됩니다. `$` 표시는 제거되고 문자는 대문자로 바뀌며, 뒤집힌 끝점은 순서가 정렬됩니다. 같은 range를 다시 추가하면 아무 작업도 하지 않으며, 이미 등록된 다른 range와 겹치면 `MergeCellOverlap`을 반환합니다.

#### `apply_stream_writer(writer)` / `applyStreamWriter(writer)`

스트리밍된 데이터를 워크북에 적용합니다. 시트 인덱스를 반환합니다. 적용 후 스트림 라이터는 소비(consumed)되어 더 이상 사용할 수 없습니다. 스트리밍된 시트의 셀 값은 저장 전에 읽을 수 없습니다.

#### `set_freeze_panes(cell)` / `setFreezePanes(cell)`

스트리밍 시트의 틀 고정을 설정합니다. 행을 쓰기 전에 호출해야 합니다.

#### `set_col_style(col, style_id)` / `setColStyle(col, styleId)`

열 스타일을 설정합니다. 행을 쓰기 전에 호출해야 합니다.

#### `set_col_visible(col, visible)` / `setColVisible(col, visible)`

열 가시성을 설정합니다. 행을 쓰기 전에 호출해야 합니다.

#### `set_col_outline_level(col, level)` / `setColOutlineLevel(col, level)`

열 아웃라인 수준을 설정합니다 (0-7). 행을 쓰기 전에 호출해야 합니다.

#### `write_row_with_style(row, values, style_id)` / `writeRowWithStyle(row, values, styleId)`

특정 스타일 ID를 모든 셀에 적용하여 행을 기록합니다.

#### `close()` / `[Symbol.dispose]()` (Node.js 전용)

적용하지 않을 라이터를 버리고, 가비지 컬렉션을 기다리지 않고 임시 파일을 바로 해제합니다. 다시 호출하면 아무 작업도 하지 않으며, 이후 다른 메서드는 `StreamWriter already consumed` 오류를 던집니다. `using sw = wb.newStreamWriter("Draft")`로 선언하면 블록이 끝날 때 자동으로 호출됩니다. Rust에서는 `StreamWriter`를 drop하면 파일이 해제됩니다.

```typescript
const sw = wb.newStreamWriter("Draft");
try {
    sw.writeRow(1, ["value"]);
    wb.applyStreamWriter(sw);
} finally {
    sw.close(); // apply가 성공한 뒤에는 아무 작업도 하지 않음
}
```

### StreamRowOptions (Rust 전용)

Rust에서는 `write_row_with_options`를 사용하여 행별 옵션을 지정할 수 있습니다.

| 속성 | 타입 | 설명 |
| ------ | ------ | ------ |
| `height` | `Option<f64>` | 행 높이 (포인트) |
| `visible` | `Option<bool>` | 행 표시 여부 |
| `outline_level` | `Option<u8>` | 아웃라인 수준 (0-7) |
| `style_id` | `Option<u32>` | 행 스타일 ID |

---

## 유틸리티 함수

셀 참조 변환에 사용되는 유틸리티 함수들입니다. Rust에서는 `sheetkit_core::utils::cell_ref` 모듈에서 제공합니다.

### `cell_name_to_coordinates`

A1 형식의 셀 참조를 (열, 행) 좌표로 변환합니다. 열과 행 모두 1부터 시작합니다.

**Rust:**

```rust
use sheetkit_core::utils::cell_ref::cell_name_to_coordinates;

let (col, row) = cell_name_to_coordinates("B3")?;
// col = 2, row = 3

let (col, row) = cell_name_to_coordinates("$AB$100")?;
// col = 28, row = 100 (absolute references are supported)
```

### `coordinates_to_cell_name`

(열, 행) 좌표를 A1 형식의 셀 참조로 변환합니다.

**Rust:**

```rust
use sheetkit_core::utils::cell_ref::coordinates_to_cell_name;

let name = coordinates_to_cell_name(2, 3)?;
// "B3"

let name = coordinates_to_cell_name(28, 100)?;
// "AB100"
```

### `column_name_to_number`

열 이름을 1부터 시작하는 열 번호로 변환합니다.

**Rust:**

```rust
use sheetkit_core::utils::cell_ref::column_name_to_number;

assert_eq!(column_name_to_number("A")?, 1);
assert_eq!(column_name_to_number("Z")?, 26);
assert_eq!(column_name_to_number("AA")?, 27);
assert_eq!(column_name_to_number("XFD")?, 16384);  // maximum column
```

### `column_number_to_name`

1부터 시작하는 열 번호를 열 이름으로 변환합니다.

**Rust:**

```rust
use sheetkit_core::utils::cell_ref::column_number_to_name;

assert_eq!(column_number_to_name(1)?, "A");
assert_eq!(column_number_to_name(26)?, "Z");
assert_eq!(column_number_to_name(27)?, "AA");
assert_eq!(column_number_to_name(16384)?, "XFD");
```

> 이 셀 참조 유틸리티는 Rust 전용입니다. TypeScript에서는 `A1`과 같은 셀 참조 문자열을 직접 넘기세요.

### 날짜 변환 함수 (Rust 전용)

`sheetkit_core::cell`에 정의되어 있으며, `sheetkit` 루트와 `sheetkit::cell`에서도 re-export합니다.

- `date_to_serial(jiff::civil::Date) -> f64` -- `jiff::civil::Date`(`-9999`년~`9999`년 범위)를 Excel 시리얼 번호로 변환합니다.
- `datetime_to_serial(jiff::civil::DateTime) -> f64` -- `jiff::civil::DateTime`(`-9999`년~`9999`년 범위)을 시각 소수부가 포함된 Excel 시리얼 번호로 변환합니다(초 미만 정밀도는 무시됩니다).
- `serial_to_date(f64) -> Option<jiff::civil::Date>` -- Excel 시리얼 번호를 정수 날짜로 내림(floor)하여 날짜로 변환합니다. 유한하지 않은 값, 1 미만, 그리고 `floor(serial) >= 2958466`(9999-12-31 이후; `2958465.5`는 여전히 `9999-12-31`로 변환됩니다)에는 `None`을 반환합니다.
- `serial_to_datetime(f64) -> Option<jiff::civil::DateTime>` -- Excel 시리얼 번호를 시각 소수부를 가장 가까운 초로 반올림한 날짜/시각으로 변환합니다. `serial_to_date`가 `None`을 반환하거나 반올림된 시각이 24:00:00에 도달하면 `None`을 반환합니다.

`CellValue`도 `From<jiff::civil::Date>`와 `From<jiff::civil::DateTime>`을 구현합니다.

```rust
use sheetkit_core::cell::{date_to_serial, serial_to_date};

let date = jiff::civil::date(2025, 6, 15);
let serial = date_to_serial(date);
let roundtrip = serial_to_date(serial).unwrap();
assert_eq!(date, roundtrip);
```

> 참고: Excel의 1900 날짜 체계는 실제로 존재하지 않는 1900년 2월 29일을 포함하는 윤년 버그가 있습니다. 이 함수들은 이 차이를 반영하여 1900년 3월 1일 이후 날짜를 시리얼 번호 61부터 계산하며, `serial_to_date`와 `serial_to_datetime`은 시리얼 번호 60을 1900년 2월 28일로 매핑합니다.

`sheetkit-core`에서 `jiff`의 `serde` feature가 켜져 있으므로 `jiff::civil::Date`와 `jiff::civil::DateTime`은 serde로 직렬화할 수 있습니다.

`-9999..=9999` 연도 범위는 공개 Rust `jiff` 변환 경계에 적용됩니다. `date_to_serial`, `datetime_to_serial`, `CellValue::from`은 `-9999`년~`9999`년 범위의 `jiff::civil::Date` / `jiff::civil::DateTime`만 받으며(1.0.1의 `chrono` 타입은 `-262143`~`262142`년을 허용했습니다), `serial_to_date`와 `serial_to_datetime`은 `9999-12-31` 이후에 `None`을 반환합니다(1.0.1은 `262142-12-31`까지 변환했습니다). 이와 별도로, 새로 쓰는 값에서 `StreamWriter` 날짜 셀과 쓰기 API로 설정하는 수식의 캐시된 날짜 결과는 `1900..=9999`년 범위에서 반올림 시각이 `24:00:00` 미만인 `YYYY-MM-DDTHH:MM:SS`로 변환될 때만 `t="d"`로 기록되며(연 워크북에 이미 들어 있던 변경되지 않은 `t="d"` 셀은 저장 시 숫자로 변환되지 않습니다), `DATE`는 시리얼 `0` 이전 결과에 `#NUM!`을 반환합니다. 자세한 내용은 [DateValue (TypeScript)](./cell.md#datevalue-typescript)와 [1.0에서 1.1로 마이그레이션](../guide/migration-v1-1.md)을 참고하세요.

### `is_date_num_fmt(num_fmt_id)` (Rust 전용)

내장 숫자 서식 ID가 날짜/시간 서식인지 확인합니다. ID 14-22 및 45-47에 대해 `true`를 반환합니다.

```rust
use sheetkit::is_date_num_fmt;

assert!(is_date_num_fmt(14));   // m/d/yyyy
assert!(is_date_num_fmt(22));   // m/d/yyyy h:mm
assert!(!is_date_num_fmt(0));   // General
assert!(!is_date_num_fmt(49));  // @
```

### `is_date_format_code(code)` (Rust 전용)

사용자 정의 숫자 서식 문자열이 날짜/시간 서식인지 확인합니다. 따옴표로 감싸진 문자열과 이스케이프된 문자를 제외하고, 서식 코드에 날짜/시간 토큰(y, m, d, h, s)이 포함되어 있으면 `true`를 반환합니다.

```rust
use sheetkit::is_date_format_code;

assert!(is_date_format_code("yyyy-mm-dd"));
assert!(is_date_format_code("h:mm:ss AM/PM"));
assert!(!is_date_format_code("#,##0.00"));
assert!(!is_date_format_code("0%"));
```

---

## 부록: 제한 사항

| 항목 | 제한 |
| ------ | ------ |
| 최대 열 수 | 16,384 (XFD) |
| 최대 행 수 | 1,048,576 |
| 최대 셀 문자 수 | 32,767 |
| 최대 행 높이 | 409 포인트 |
| 최대 아웃라인 수준 | 7 |
| 최대 스타일 XF 수 | 65,430 |
| 수식 최대 재귀 깊이 | 1,024 (WebAssembly에서는 가중치 상한 2,600이 추가로 적용됩니다) |
| 지원 수식 함수 수 | 164 / 456 |

---

## 스파크라인

스파크라인은 워크시트 셀에 삽입되는 미니 차트입니다. SheetKit은 Line, Column, Win/Loss 세 가지 스파크라인 유형을 지원합니다. Excel은 36가지 스타일 프리셋(인덱스 0-35)을 정의합니다.

스파크라인은 OOXML 패키지의 x14 워크시트 확장으로 저장되며 저장/열기 라운드트립을 통해 보존됩니다.

### 타입

#### `SparklineType` (Rust) / `sparklineType` (TypeScript)

| 값 | Rust | TypeScript | OOXML |
| ------ | ------ | ------------ | ------- |
| Line | `SparklineType::Line` | `"line"` | (default, omitted) |
| Column | `SparklineType::Column` | `"column"` | `"column"` |
| Win/Loss | `SparklineType::WinLoss` | `"winloss"` or `"stacked"` | `"stacked"` |

#### `SparklineConfig` (Rust)

```rust
use sheetkit::SparklineConfig;

let config = SparklineConfig::new("Sheet1!A1:A10", "B1");
```

필드:

| 필드 | 타입 | 기본값 | 설명 |
| ------ | ------ | -------- | ------ |
| `data_range` | `String` | (필수) | 데이터 소스 범위 (예: `"Sheet1!A1:A10"`) |
| `location` | `String` | (필수) | 스파크라인이 렌더링되는 셀 (예: `"B1"`) |
| `sparkline_type` | `SparklineType` | `Line` | 스파크라인 차트 유형 |
| `markers` | `bool` | `false` | 데이터 마커 표시 |
| `high_point` | `bool` | `false` | 최고점 강조 |
| `low_point` | `bool` | `false` | 최저점 강조 |
| `first_point` | `bool` | `false` | 첫 번째 점 강조 |
| `last_point` | `bool` | `false` | 마지막 점 강조 |
| `negative_points` | `bool` | `false` | 음수 값 강조 |
| `show_axis` | `bool` | `false` | 가로축 표시 |
| `line_weight` | `Option<f64>` | `None` | 선 두께 (포인트) |
| `style` | `Option<u32>` | `None` | 스타일 프리셋 인덱스 (0-35) |

#### `JsSparklineConfig` (TypeScript)

```typescript
const config = {
  dataRange: 'Sheet1!A1:A10',
  location: 'B1',
  sparklineType: 'line',    // "line" | "column" | "winloss" | "stacked"
  markers: true,
  highPoint: false,
  lowPoint: false,
  firstPoint: false,
  lastPoint: false,
  negativePoints: false,
  showAxis: false,
  lineWeight: 0.75,
  style: 1,
};
```

### Workbook.addSparkline / Workbook::add_sparkline

워크시트에 스파크라인을 추가합니다.

**Rust:**

```rust
use sheetkit::{Workbook, SparklineConfig, SparklineType};

let mut wb = Workbook::new();

let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
config.sparkline_type = SparklineType::Column;
config.markers = true;
config.high_point = true;

wb.add_sparkline("Sheet1", &config).unwrap();
```

**TypeScript:**

```typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.addSparkline('Sheet1', {
  dataRange: 'Sheet1!A1:A10',
  location: 'B1',
  sparklineType: 'column',
  markers: true,
  highPoint: true,
});
```

### Workbook.getSparklines / Workbook::get_sparklines

워크시트의 모든 스파크라인을 조회합니다.

**Rust:**

```rust
let sparklines = wb.get_sparklines("Sheet1").unwrap();
for s in &sparklines {
    println!("{} -> {}", s.data_range, s.location);
}
```

**TypeScript:**

```typescript
const sparklines = wb.getSparklines('Sheet1');
for (const s of sparklines) {
  console.log(`${s.dataRange} -> ${s.location}`);
}
```

### Workbook.removeSparkline / Workbook::remove_sparkline

위치 셀 참조로 스파크라인을 제거합니다.

**Rust:**

```rust
wb.remove_sparkline("Sheet1", "B1").unwrap();
```

**TypeScript:**

```typescript
wb.removeSparkline('Sheet1', 'B1');
```

### 유효성 검사

`validate_sparkline_config` 함수(Rust)는 다음을 확인합니다:

- `data_range`가 비어 있지 않음
- `location`이 비어 있지 않음
- `line_weight`(설정된 경우) 유한한 양수 여부
- `style`(설정된 경우) 0-35 범위 내 여부

`add_sparkline` 호출 시 유효성 검사가 자동으로 적용됩니다.

```rust
use sheetkit_core::sparkline::{SparklineConfig, validate_sparkline_config};

let config = SparklineConfig::new("Sheet1!A1:A10", "B1");
validate_sparkline_config(&config).unwrap(); // Ok
```

## 테마 색상

테마 색상 슬롯(dk1, lt1, dk2, lt2, accent1-6, hlink, folHlink)을 선택적 틴트 값과 함께 조회합니다.

### Workbook.getThemeColor (Node.js) / Workbook::get_theme_color (Rust)

| Parameter | Type              | Description                                      |
| --------- | ----------------- | ------------------------------------------------ |
| index     | `u32` / `number`  | Theme color index (0-11)                         |
| tint      | `Option<f64>` / `number \| null` | Tint value: positive lightens, negative darkens |

**Returns:** ARGB hex string (e.g. `"FF4472C4"`) or `None`/`null` if out of range.

**Theme Color Indices:**

| Index | Slot Name | Default Color |
| ----- | --------- | ------------- |
| 0     | dk1       | FF000000      |
| 1     | lt1       | FFFFFFFF      |
| 2     | dk2       | FF44546A      |
| 3     | lt2       | FFE7E6E6      |
| 4     | accent1   | FF4472C4      |
| 5     | accent2   | FFED7D31      |
| 6     | accent3   | FFA5A5A5      |
| 7     | accent4   | FFFFC000      |
| 8     | accent5   | FF5B9BD5      |
| 9     | accent6   | FF70AD47      |
| 10    | hlink     | FF0563C1      |
| 11    | folHlink  | FF954F72      |

#### Node.js

```javascript
const wb = new Workbook();

// Get accent1 color (no tint)
const color = wb.getThemeColor(4, null); // "FF4472C4"

// Lighten black by 50%
const lightened = wb.getThemeColor(0, 0.5); // "FF7F7F7F"

// Darken white by 50%
const darkened = wb.getThemeColor(1, -0.5); // "FF7F7F7F"

// Out of range returns null
const invalid = wb.getThemeColor(99, null); // null
```

#### Rust

```rust
let wb = Workbook::new();

// Get accent1 color (no tint)
let color = wb.get_theme_color(4, None); // Some("FF4472C4")

// Apply tint
let tinted = wb.get_theme_color(0, Some(0.5)); // Some("FF7F7F7F")
```

### Gradient Fill

`FillStyle` type supports gradient fills via the `gradient` field.

#### Types

```rust
pub struct GradientFillStyle {
    pub gradient_type: GradientType, // Linear or Path
    pub degree: Option<f64>,         // Rotation angle for linear gradients
    pub left: Option<f64>,           // Path gradient coordinates (0.0-1.0)
    pub right: Option<f64>,
    pub top: Option<f64>,
    pub bottom: Option<f64>,
    pub stops: Vec<GradientStop>,    // Color stops
}

pub struct GradientStop {
    pub position: f64,     // Position (0.0-1.0)
    pub color: StyleColor, // Color at this stop
}

pub enum GradientType {
    Linear,
    Path,
}
```

#### Rust Example

```rust
use sheetkit::*;

let mut wb = Workbook::new();
let style_id = wb.add_style(&Style {
    fill: Some(FillStyle {
        pattern: PatternType::None,
        fg_color: None,
        bg_color: None,
        gradient: Some(GradientFillStyle {
            gradient_type: GradientType::Linear,
            degree: Some(90.0),
            left: None,
            right: None,
            top: None,
            bottom: None,
            stops: vec![
                GradientStop {
                    position: 0.0,
                    color: StyleColor::Rgb("FFFFFFFF".to_string()),
                },
                GradientStop {
                    position: 1.0,
                    color: StyleColor::Rgb("FF4472C4".to_string()),
                },
            ],
        }),
    }),
    ..Style::default()
})?;
```

---

## 서식 있는 텍스트

서식 있는 텍스트(Rich Text)를 사용하면 하나의 셀에 글꼴, 크기, 굵게, 기울임, 색상 등 서로 다른 서식을 가진 여러 텍스트 조각(run)을 넣을 수 있습니다.

### `RichTextRun` 타입

각 run은 `RichTextRun`으로 기술됩니다.

**Rust:**

```rust
pub struct RichTextRun {
    pub text: String,
    pub font: Option<String>,
    pub size: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub color: Option<String>,
}
```

**TypeScript:**

```typescript
interface RichTextRun {
  text: string;
  font?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;  // RGB hex string, e.g. "#FF0000"
}
```

### `set_cell_rich_text` / `setCellRichText`

셀에 여러 서식 run으로 구성된 서식 있는 텍스트를 설정합니다.

**Rust:**

```rust
use sheetkit::{Workbook, RichTextRun};

let mut wb = Workbook::new();
let runs = vec![
    RichTextRun {
        text: "Bold text".to_string(),
        font: Some("Arial".to_string()),
        size: Some(14.0),
        bold: true,
        italic: false,
        color: Some("#FF0000".to_string()),
    },
    RichTextRun {
        text: " normal text".to_string(),
        font: None,
        size: None,
        bold: false,
        italic: false,
        color: None,
    },
];
wb.set_cell_rich_text("Sheet1", "A1", runs)?;
```

**TypeScript:**

```typescript
const wb = new Workbook();
wb.setCellRichText("Sheet1", "A1", [
  { text: "Bold text", font: "Arial", size: 14, bold: true, color: "#FF0000" },
  { text: " normal text" },
]);
```

### `get_cell_rich_text` / `getCellRichText`

셀의 서식 있는 텍스트 run을 가져옵니다. 서식 있는 텍스트가 아닌 셀은 `None`/`null`을 반환합니다.

**Rust:**

```rust
let runs = wb.get_cell_rich_text("Sheet1", "A1")?;
if let Some(runs) = runs {
    for run in &runs {
        println!("Text: {:?}, Bold: {}", run.text, run.bold);
    }
}
```

**TypeScript:**

```typescript
const runs = wb.getCellRichText("Sheet1", "A1");
if (runs) {
  for (const run of runs) {
    console.log(`Text: ${run.text}, Bold: ${run.bold ?? false}`);
  }
}
```

### `CellValue::RichString` (Rust 전용)

서식 있는 텍스트 셀은 `CellValue::RichString(Vec<RichTextRun>)` variant를 사용합니다. `get_cell_value`로 읽으면 모든 run의 텍스트가 연결된 문자열로 표시됩니다.

```rust
match wb.get_cell_value("Sheet1", "A1")? {
    CellValue::RichString(runs) => {
        println!("Rich text with {} runs", runs.len());
    }
    _ => {}
}
```

### `rich_text_to_plain`

서식 있는 텍스트 run 슬라이스에서 연결된 일반 텍스트를 추출하는 유틸리티 함수입니다.

**Rust:**

```rust
use sheetkit::rich_text_to_plain;

let plain = rich_text_to_plain(&runs);
```

---

## 파일 암호화

파일 수준 암호화는 전체 .xlsx 파일을 비밀번호로 보호합니다. 암호화된 파일은 일반 ZIP 아카이브가 아닌 OLE/CFB 복합 컨테이너를 사용합니다. SheetKit은 다음을 지원합니다:

- **복호화**: Standard Encryption (Office 2007, AES-128/192/256-ECB + SHA-1, 무결성 검사 없음) 및 Agile Encryption (Office 2010+, AES-CBC + SHA-1/SHA-2, HMAC 검증)
- **암호화**: Agile Encryption (AES-256-CBC + SHA-512, 100,000회 반복)

> Rust에서는 `encryption` feature가 필요합니다: `sheetkit = { features = ["encryption"] }`. Node.js 바인딩에는 항상 암호화 지원이 포함됩니다.

### `open_with_password(path, password)` / `openWithPasswordSync(path, password)`

주어진 비밀번호로 암호화된 .xlsx 파일을 엽니다. 비밀번호가 틀리거나 지원하지 않는 암호화 방식이면 에러를 반환합니다.

**Rust:**

```rust
let wb = Workbook::open_with_password("encrypted.xlsx", "secret")?;
```

**TypeScript:**

```typescript
// 동기
const wb = Workbook.openWithPasswordSync("encrypted.xlsx", "secret");

// 비동기
const wb2 = await Workbook.openWithPassword("encrypted.xlsx", "secret");
```

### 암호화 방식과 인증된 열기

Standard Encryption에는 무결성 검사가 없습니다. 전송이나 저장 중에 수정된 파일도 복호화되어 바뀐 내용 그대로 열릴 수 있습니다. Agile 파일은 HMAC이 일치하지 않으면 파싱 전에 거부됩니다. 이 차이는 두 API로 확인할 수 있습니다.

- `Workbook::encryption_type()` / `wb.encryptionType`은 워크북을 연 컨테이너의 방식을 반환합니다: `Some(EncryptionType::Standard)` / `'standard'`, `Some(EncryptionType::Agile)` / `'agile'`, 비밀번호로 열지 않았다면 `None` / `null`입니다. 암호화 저장은 항상 Agile Encryption을 사용하며, 저장해도 이 값은 바뀌지 않습니다.
- `OpenOptions::require_authenticated_encryption` / `requireAuthenticatedEncryption` (기본값 `false`)은 비밀번호가 맞는지와 관계없이 비밀번호 키 유도 전에 Standard Encryption을 `Error::UnsupportedEncryption`으로 거부합니다.

**Rust:**

```rust
let opts = OpenOptions::new().require_authenticated_encryption(true);
let wb = Workbook::open_with_password_with_options("encrypted.xlsx", "secret", &opts)?;
assert_eq!(wb.encryption_type(), Some(sheetkit::EncryptionType::Agile));
```

**TypeScript:**

```typescript
const wb = Workbook.openWithPasswordSync("encrypted.xlsx", "secret", {
  requireAuthenticatedEncryption: true,
});
wb.encryptionType; // 'agile'
```

### `save_with_password(path, password)` / `saveWithPassword(path, password)`

Agile Encryption을 사용하여 워크북을 암호화된 .xlsx 파일로 저장합니다.

**Rust:**

```rust
wb.save_with_password("encrypted.xlsx", "secret")?;
```

**TypeScript:**

```typescript
// 동기
wb.saveWithPasswordSync("encrypted.xlsx", "secret");

// 비동기
await wb.saveWithPassword("encrypted.xlsx", "secret");
```

일반 path 저장과 마찬가지로 암호화 저장도 대상 파일을 원자적으로 교체하지만, 기본값에서는 storage flush를 요청하지 않습니다. 파일을 flush하고 디렉터리를 sync하려면 Rust에서는 `SaveOptions { durable: true }`와 함께 `save_with_password_with_options`를 사용하고, Node.js에서는 네 번째 인수로 `{ durable: true }`를 전달하세요. 자세한 내용은 [opt-in 저장 durability](../guide/migration-v1.md#opt-in-save-durability)를 참고하세요.

암호화 저장은 워크북의 `default_crypt_limits()`와 `default_save_limits()`를 사용합니다. untrusted 워크북은 package를 메모리에서 처리하며 암호화된 package를 기본 128 MiB, 상한 2 GiB로 제한합니다. trusted 워크북에서는 `CryptLimits`와 `SaveLimits`의 기본 제한이 모두 해제됩니다.

### 큰 암호화 파일

trusted 워크북은 암호화된 package가 4 GiB를 넘는 파일도 저장하고 다시 엽니다. untrusted 워크북의 동작은 바뀌지 않습니다.

- **저장:** 암호화하지 않은 package를 256 MiB까지는 메모리에, 그보다 크면 임시 파일에 씁니다. 그런 다음 package를 4 KiB 단위로 암호화해 대상 위치의 임시 파일에 쓰고, 완성된 컨테이너의 크기로 출력 제한을 검사한 뒤 대상 파일을 교체합니다. 실패하면 임시 파일을 지웁니다. package 크기의 약 두 배만큼 임시 디스크 공간이 필요합니다.
- **열기:** 파일이나 버퍼의 컨테이너를 제자리에서 읽으며 스트림으로 복호화합니다. 복호화한 package가 256 MiB를 넘으면 임시 파일에 보관하므로 package 크기만큼 임시 디스크 공간이 필요합니다. 이렇게 연 워크북은 part를 원본 파일이 아니라 그 임시 파일에서 읽습니다. Agile 파일은 전체 stream의 HMAC 검증이 끝난 뒤에만 파싱합니다. Standard Encryption에는 무결성 검사가 없습니다.
- **명시적 제한:** 명시적으로 지정한 암호화 제한(`crypt_limits` / `cryptLimits`)과 `require_authenticated_encryption`은 두 신뢰 수준 모두에 적용됩니다.
- **ZIP64:** 내부 package에서 ZIP64가 필요한 entry에만 ZIP64 필드를 씁니다.

Node.js의 `openBufferWithPassword`는 런타임이 허용하는 가장 큰 `Buffer` 크기의 제한도 받습니다. 2026-11-18에 Microsoft Excel 16.115 for Mac에서 SheetKit으로 저장한 4.94 GB의 워크북을 암호 없이 한 번, 암호를 지정해 한 번 열었고, 첫 셀과 마지막 셀의 값이 저장한 값과 같았습니다. 다른 애플리케이션에서는 확인하지 않았습니다.

### 에러 타입

| 에러 | Rust | TypeScript | 설명 |
| ------ | ------ | ----------- | ------ |
| 파일 암호화됨 | `Error::FileEncrypted` | 에러 메시지: `"file is encrypted, password required"` | `open()`으로 암호화된 파일을 열 때 반환 |
| 잘못된 비밀번호 | `Error::IncorrectPassword` | 에러 메시지: `"incorrect password"` | `open_with_password()`에 잘못된 비밀번호 전달 시 반환 |
| 미지원 방식 | `Error::UnsupportedEncryption(String)` | 에러 메시지: `"unsupported encryption method: ..."` | 지원하지 않는 암호화 버전 |
| 인증되지 않는 방식 거부 | `Error::UnsupportedEncryption(String)` | 에러 메시지: `"unsupported encryption method: Standard Encryption has no integrity check and authenticated encryption is required"` | `require_authenticated_encryption`을 설정하고 Standard Encryption 파일을 열 때 반환 |
| 잘못된 형식의 비밀번호 (Node.js) | 해당 없음 (Rust `&str`은 담을 수 없음) | 에러 메시지: `"invalid argument: password contains an unpaired UTF-16 surrogate"` | 짝이 없는 UTF-16 서로게이트가 든 비밀번호로 열거나 저장할 때 반환 |

### 암호화된 파일 감지

`open()`이 암호화된 파일을 만나면 파싱을 시도하지 않고 `Error::FileEncrypted`를 반환합니다. 이런 파일을 열려면 `open_with_password()`를 사용합니다.

**Rust:**

```rust
match Workbook::open("file.xlsx") {
    Ok(wb) => { /* 암호화되지 않은 파일 */ }
    Err(sheetkit::Error::FileEncrypted) => {
        let wb = Workbook::open_with_password("file.xlsx", "password")?;
    }
    Err(e) => return Err(e),
}
```

**TypeScript:**

```typescript
try {
  const wb = Workbook.openSync("file.xlsx");
} catch (e) {
  if (e instanceof Error && e.message.includes("encrypted")) {
    const wb = Workbook.openWithPasswordSync("file.xlsx", "password");
  }
}
```

### 암호화 상세 사양

| 항목 | 값 |
| ------ | ------ |
| 알고리즘 | AES-256-CBC |
| 해시 | SHA-512 |
| 키 유도 반복 횟수 | 100,000 |
| 세그먼트 크기 | 4,096 bytes |
| 데이터 무결성 | HMAC-SHA512 |
| 컨테이너 형식 | OLE/CFB (Compound File Binary) |

---

## 대량 데이터 전송

SheetKit은 Node.js 바인딩에서 시트 데이터를 읽기 위한 세 가지 접근 방식을 제공하며, 각각 메모리와 성능 특성이 다릅니다. 세 가지 모두 내부적으로 동일한 바이너리 Buffer 프로토콜을 사용합니다.

### `getRows(sheet)` (TypeScript 전용)

셀 데이터를 기존 `JsRowData[]` 형식으로 반환합니다. 바이너리 Buffer가 투명하게 디코딩되므로 반환 타입은 이전 버전과 하위 호환됩니다. 각 행은 열 이름, 타입, 값을 가진 셀 객체 배열을 포함합니다.

```typescript
const rows = wb.getRows('Sheet1');
for (const row of rows) {
  for (const cell of row.cells) {
    console.log(`${cell.column}: ${cell.value ?? cell.numberValue ?? cell.boolValue}`);
  }
}
```

가장 단순한 API로 기존 코드를 변경할 필요가 없습니다. Buffer 전송은 이전의 셀별 napi 객체 생성에 따른 FFI 오버헤드를 제거하지만, 디코더가 여전히 모든 셀에 대해 JS 객체를 생성합니다.

### `getRowsBuffer(sheet)` (TypeScript 전용)

Rust에서 생성된 raw 바이너리 `Buffer`를 반환합니다. 가장 저수준 API이며, 커스텀 디코더에 데이터를 전달하거나, 네트워크로 전송하거나, `SheetData` 클래스와 함께 지연 접근에 사용할 때 유용합니다.

```typescript
const buf: Buffer = wb.getRowsBuffer('Sheet1');
```

Buffer는 [아키텍처](../architecture.md#buffer-기반-ffi-전송) 문서에 기술된 SKRD 바이너리 형식을 따릅니다.

### `SheetData` 클래스 (TypeScript 전용)

`SheetData` 클래스는 raw Buffer를 래핑하여 전체 시트를 디코딩하지 않고도 개별 셀이나 행에 O(1) 임의 접근을 제공합니다. `@sheetkit/node/sheet-data`에서 임포트합니다.

```typescript
import { SheetData } from '@sheetkit/node/sheet-data';

const buf = wb.getRowsBuffer('Sheet1');
const sheet = new SheetData(buf);
```

`new SheetData(null)`은 빈 시트입니다. 길이가 0이거나 형식이 잘못된 버퍼는 Rust 디코더와 마찬가지로 예외를 던집니다. 버전 2와 버전 3(문자열 참조 포함) v2 버퍼를 모두 읽습니다.

두 번째 인수 `SheetDataOptions`의 `maxPositionalCells`는 `toArray()`와 `rows()`가 sparse 버퍼에서 만드는 위치 배열의 칸 수를 제한합니다. 양의 안전한 정수나 `Infinity`(제한 없음)를 받고, 다른 값은 `TypeError`를 던집니다. 기본값은 10,000,000과 값이 있는 셀 수의 4배 중 큰 값입니다. trusted 워크북의 `toJSON`, `toCSV`, `toHTML`은 이 제한 없이 디코딩합니다.

```typescript
const sheet = new SheetData(buf, { maxPositionalCells: Infinity });
```

**속성:**

| 속성 | 타입 | 설명 |
|------|------|------|
| `rowCount` | `number` | Buffer 내 행 수 |
| `colCount` | `number` | 열 수 (경계 사각형 너비) |

**메서드:**

#### `getCell(row, col)`

단일 셀의 디코딩된 값을 반환하며, 비어 있으면 `null`을 반환합니다. 행과 열은 1부터 시작합니다. 반환 타입은 셀 타입에 따라 달라집니다. 숫자 셀은 `number`, 날짜 셀은 `DateValue`(`{ type: 'date', serial, iso }`), 문자열/에러/수식 셀은 `string`, 불리언 셀은 `boolean`입니다. `iso`는 네이티브 형식과 동일합니다(`YYYY-MM-DD` 또는 `YYYY-MM-DDTHH:MM:SS`, `10000`~`262142`년은 앞에 `+`가 붙으며, 유한하지 않은 값·`1` 미만 시리얼·`95051806` 이상 시리얼·`24:00:00`으로 반올림되는 시각에서는 `null`입니다). [DateValue (TypeScript)](./cell.md#datevalue-typescript)를 참고하세요.

```typescript
const value = sheet.getCell(1, 1);   // 1행, 1열 (A1)
const price = sheet.getCell(5, 3);   // 5행, 3열 (C5)
```

#### `getCellType(row, col)`

셀의 타입 이름을 문자열로 반환합니다: `'empty'`, `'number'`, `'string'`, `'boolean'`, `'date'`, `'error'`, `'formula'`, 또는 `'string'` (서식 있는 텍스트).

```typescript
const type = sheet.getCellType(1, 1);  // 'string'
if (type === 'number') {
  const val = sheet.getCell(1, 1);
}
```

#### `getRow(rowNum)`

단일 행의 디코딩된 값 배열을 반환합니다. 열 `c`의 값은 인덱스 `c - minCol`에 있고 빈 셀은 `null`이므로, 값이 항상 해당 헤더 아래에 놓입니다. dense 버퍼에서는 모든 열을 반환하고, sparse 버퍼(기본값)에서는 그 행의 마지막 값이 있는 열에서 배열이 끝납니다. 행 번호는 1부터 시작합니다.

```typescript
const row = sheet.getRow(1);  // [value, value, null, value, ...]
```

#### `toArray()`

모든 행을 디코딩하여 2차원 배열을 반환합니다. 각 요소는 `getRow`가 반환하는 형태이며, 빈 행이면 `[]`입니다. sparse 버퍼에는 값이 있는 행만 들어 있으므로, 행 번호가 필요하면 `rows()`를 사용하세요.

sparse 버퍼에서 만들 위치 기반 배열의 칸 수가 10,000,000과 값이 있는 셀 수의 4배 중 큰 값을 넘으면 `toArray()`와 `rows()`는 `ResourceLimitError`(`dimension: 'cell_count'`)를 던집니다. 멀리 떨어진 셀 몇 개 때문에 큰 배열이 만들어지지 않게 하기 위해서입니다. 이런 시트에는 `occupiedRows()`를 사용하거나, 제한을 명시해 dense 버퍼를 요청하세요.

```typescript
const data = sheet.toArray();
for (const row of data) {
  console.log(row);
}
```

#### `rows()` (제너레이터)

버퍼의 각 행에 대해 `{ row: number, values: Array }` 객체를 yield합니다. `values`는 `getRow`가 반환하는 형태입니다. 스트리밍 방식의 반복에 유용합니다.

```typescript
for (const { row, values } of sheet.rows()) {
  console.log(`Row ${row}:`, values);
}
```

#### `columnName(colIndex)`

0 기반 열 인덱스 (Buffer의 경계 사각형 기준)를 Excel 열 이름으로 변환합니다.

```typescript
sheet.columnName(0);   // 'A' (데이터가 A열에서 시작하는 경우)
sheet.columnName(25);  // 'Z'
```

### API 사용 시기

| API | 메모리 | 지연 시간 | 적합한 경우 |
| ----- | -------- | ----------- | ------------- |
| `getRows()` | 중간 (모든 셀을 객체로 디코딩) | 전체를 한 번에 | 하위 호환성, 모든 셀 순회 |
| `getRowsBuffer()` + `SheetData` | 낮음 (Buffer + 필요 시 디코딩) | 접근 시마다 | 대용량 시트, 임의 접근, 셀 일부만 읽기 |
| `getRowsBuffer()` (raw) | 최소 (Buffer만) | 없음 | 커스텀 디코더, 네트워크 전송, 캐싱 |

---

## 시트 보기 옵션

시트 보기 옵션은 Excel UI에서 워크시트가 표시되는 방식을 제어합니다. 눈금선, 수식 표시, 확대/축소 수준, 보기 모드, 스크롤 위치 등을 포함합니다.

### `set_sheet_view_options(sheet, options)` / `setSheetViewOptions(sheet, options)`

시트의 표시 옵션을 설정합니다. `None`/`undefined`가 아닌 필드만 적용되며 나머지 설정은 보존됩니다.

**Rust:**

```rust
use sheetkit::sheet::{SheetViewOptions, ViewMode};

wb.set_sheet_view_options("Sheet1", &SheetViewOptions {
    show_gridlines: Some(false),
    show_formulas: Some(true),
    zoom_scale: Some(150),
    view_mode: Some(ViewMode::PageBreak),
    top_left_cell: Some("C10".to_string()),
    ..Default::default()
})?;
```

**TypeScript:**

```typescript
wb.setSheetViewOptions("Sheet1", {
    showGridlines: false,
    showFormulas: true,
    zoomScale: 150,
    viewMode: "pageBreak",
    topLeftCell: "C10",
});
```

### `get_sheet_view_options(sheet)` / `getSheetViewOptions(sheet)`

현재 시트 보기 표시 옵션을 반환합니다.

**Rust:**

```rust
let opts = wb.get_sheet_view_options("Sheet1")?;
println!("Zoom: {:?}", opts.zoom_scale);
```

**TypeScript:**

```typescript
const opts = wb.getSheetViewOptions("Sheet1");
console.log("Zoom:", opts.zoomScale);
```

### SheetViewOptions

| 필드 | Rust 타입 | TS 타입 | 설명 |
| ------ | ----------- | --------- | ------ |
| `show_gridlines` / `showGridlines` | `Option<bool>` | `boolean?` | 눈금선 표시 (기본값: true) |
| `show_formulas` / `showFormulas` | `Option<bool>` | `boolean?` | 결과 대신 수식 표시 (기본값: false) |
| `show_row_col_headers` / `showRowColHeaders` | `Option<bool>` | `boolean?` | 행/열 헤더 표시 (기본값: true) |
| `zoom_scale` / `zoomScale` | `Option<u32>` | `number?` | 확대/축소 비율, 10-400 (기본값: 100) |
| `view_mode` / `viewMode` | `Option<ViewMode>` | `string?` | 보기 모드 |
| `top_left_cell` / `topLeftCell` | `Option<String>` | `string?` | 표시되는 왼쪽 상단 셀 (예: "A1") |

### ViewMode

| Rust | TypeScript | 설명 |
| --- | --- | --- |
| `ViewMode::Normal` | `"normal"` | 일반 편집 보기 (기본값) |
| `ViewMode::PageBreak` | `"pageBreak"` | 페이지 나누기 미리 보기 |
| `ViewMode::PageLayout` | `"pageLayout"` | 페이지 레이아웃 보기 |

> 확대/축소 값이 10-400 범위 밖이면 오류를 반환합니다. 보기 옵션을 설정해도 기존 틀 고정 설정에는 영향을 주지 않습니다.

---

## 시트 표시 여부

시트 표시 여부는 Excel UI에서 시트 탭이 보이는지를 제어합니다. 세 가지 상태가 있습니다: 표시(기본값), 숨김(사용자가 UI를 통해 숨김 해제 가능), 매우 숨김(코드를 통해서만 숨김 해제 가능).

### `set_sheet_visibility(sheet, visibility)` / `setSheetVisibility(sheet, visibility)`

시트의 표시 상태를 설정합니다. 최소 하나의 시트는 항상 표시 상태여야 합니다. 이 시트를 숨기면 표시 가능한 시트가 없게 되는 경우 오류를 반환합니다.

**Rust:**

```rust
use sheetkit::sheet::SheetVisibility;

wb.new_sheet("Hidden")?;
wb.set_sheet_visibility("Hidden", SheetVisibility::Hidden)?;

wb.new_sheet("Secret")?;
wb.set_sheet_visibility("Secret", SheetVisibility::VeryHidden)?;
```

**TypeScript:**

```typescript
wb.newSheet("Hidden");
wb.setSheetVisibility("Hidden", "hidden");

wb.newSheet("Secret");
wb.setSheetVisibility("Secret", "veryHidden");
```

### `get_sheet_visibility(sheet)` / `getSheetVisibility(sheet)`

시트의 현재 표시 상태를 반환합니다.

**Rust:**

```rust
let vis = wb.get_sheet_visibility("Hidden")?;
assert_eq!(vis, SheetVisibility::Hidden);
```

**TypeScript:**

```typescript
const vis = wb.getSheetVisibility("Hidden"); // "hidden"
```

### SheetVisibility

| Rust | TypeScript | 설명 |
| --- | --- | --- |
| `SheetVisibility::Visible` | `"visible"` | 시트 탭이 표시됩니다 (기본값) |
| `SheetVisibility::Hidden` | `"hidden"` | 숨김 상태이며 사용자가 UI를 통해 숨김 해제할 수 있습니다 |
| `SheetVisibility::VeryHidden` | `"veryHidden"` | 숨김 상태이며 코드를 통해서만 숨김 해제할 수 있습니다 |

> 마지막으로 남은 표시 가능한 시트는 숨길 수 없습니다. 유일하게 표시된 시트를 숨기려고 하면 오류가 반환됩니다.

---

## VBA 프로젝트 추출

`.xlsm` 파일에 저장된 VBA 매크로에 대한 읽기 전용 접근을 제공합니다.

### `get_vba_project()` / `getVbaProject()`

`xl/vbaProject.bin`의 raw 바이너리 내용을 반환합니다. VBA 프로젝트가 없는 워크북의 경우 `None`/`null`을 반환합니다.

**Rust:**

```rust
let raw: Option<&[u8]> = wb.get_vba_project();
```

**TypeScript:**

```typescript
const raw: Buffer | null = wb.getVbaProject();
```

### `get_vba_modules()` / `getVbaModules()`

VBA 프로젝트 바이너리를 파싱하고, 모듈 소스 코드를 압축 해제하여 모듈 배열을 반환합니다. VBA 프로젝트가 없으면 `None`/`null`을 반환합니다. VBA 프로젝트가 손상된 경우 에러를 발생시킵니다.

Codepage 1252와 65001(UTF-8) source는 완전히 decode됩니다. CP932, CP949, CP936 source는 lossy하게 decode됩니다. ASCII와 CP932의 반각 가타카나는 유지되며, 그 밖의 double-byte 문자는 U+FFFD로 바뀌고 project의 `warnings` 목록에 module별 치환 개수가 기록됩니다. Module 이름은 Unicode stream-name record가 있으면 이를 우선 사용합니다.

**Rust:**

```rust
use sheetkit::vba::{VbaModule, VbaModuleType};

if let Some(modules) = wb.get_vba_modules()? {
    for m in &modules {
        println!("{}: {:?}", m.name, m.module_type);
        println!("{}", m.source_code);
    }
}
```

**TypeScript:**

```typescript
const modules = wb.getVbaModules();
if (modules) {
  for (const m of modules) {
    console.log(`${m.name}: ${m.moduleType}`);
    console.log(m.sourceCode);
  }
}
```

### VbaModule / JsVbaModule

| 필드 | Rust 타입 | TypeScript 타입 | 설명 |
| ------ | ----------- | ---------------- | ------ |
| `name` | `String` | `string` | 모듈 이름 |
| `source_code` / `sourceCode` | `String` | `string` | 압축 해제된 VBA 소스 코드 |
| `module_type` / `moduleType` | `VbaModuleType` | `string` | `standard`, `class`, `form`, `document`, `thisWorkbook` 중 하나 |

---

## Threaded Comments

Threaded comments(Excel 2019+)는 대화형 댓글 스레드를 지원합니다. 답글, 공유 person list를 통한 작성자 추적, 해결(done) 상태를 지원합니다. 레거시 댓글과 별도로 `xl/threadedComments/threadedComment{N}.xml` 파트에 저장됩니다.

### `add_threaded_comment` / `addThreadedComment`

셀에 threaded comment를 추가합니다. 작성자가 person list에 없으면 자동으로 추가됩니다. 생성된 댓글 ID를 반환합니다.

**Rust:**

```rust
use sheetkit::ThreadedCommentInput;

let comment_id = wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Alice".into(),
        text: "Please review this value.".into(),
        parent_id: None,
    },
)?;

// Reply to an existing comment
wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Bob".into(),
        text: "Looks correct to me.".into(),
        parent_id: Some(comment_id.clone()),
    },
)?;
```

**TypeScript:**

```typescript
const commentId = wb.addThreadedComment("Sheet1", "A1", {
    author: "Alice",
    text: "Please review this value.",
});

// Reply to an existing comment
wb.addThreadedComment("Sheet1", "A1", {
    author: "Bob",
    text: "Looks correct to me.",
    parentId: commentId,
});
```

### `get_threaded_comments` / `getThreadedComments`

시트의 모든 threaded comment를 반환합니다.

반환되는 comment마다 참조하는 사용자 항목의 표시 이름이 복사됩니다. untrusted 워크북에서는 한 호출에서 사용자 항목을 처음 참조한 뒤에는 같은 항목의 표시 이름을 복사할 때마다 호출당 256 MiB 한도에 포함되며, 이 한도를 넘는 파일은 아무것도 복사하기 전에 `resource_limit_exceeded` 오류(operation `data_traverse`, category `output`, dimension `output_bytes`)로 실패합니다.

**Rust:**

```rust
let comments = wb.get_threaded_comments("Sheet1")?;
for c in &comments {
    println!("{}: {} (by {})", c.cell_ref, c.text, c.author);
}
```

**TypeScript:**

```typescript
const comments = wb.getThreadedComments("Sheet1");
```

### `get_threaded_comments_by_cell` / `getThreadedCommentsByCell`

특정 셀의 threaded comment를 반환합니다.

해당 셀의 comment에도 같은 한도가 적용됩니다.

**Rust:**

```rust
let comments = wb.get_threaded_comments_by_cell("Sheet1", "A1")?;
```

**TypeScript:**

```typescript
const comments = wb.getThreadedCommentsByCell("Sheet1", "A1");
```

### `delete_threaded_comment` / `deleteThreadedComment`

댓글 ID로 threaded comment를 삭제합니다. 댓글을 찾을 수 없으면 오류를 반환합니다.

**Rust:**

```rust
wb.delete_threaded_comment("Sheet1", &comment_id)?;
```

**TypeScript:**

```typescript
wb.deleteThreadedComment("Sheet1", commentId);
```

### `resolve_threaded_comment` / `resolveThreadedComment`

threaded comment의 해결(done) 상태를 설정합니다.

**Rust:**

```rust
wb.resolve_threaded_comment("Sheet1", &comment_id, true)?;
```

**TypeScript:**

```typescript
wb.resolveThreadedComment("Sheet1", commentId, true);
```

### `add_person` / `addPerson`

공유 person list에 사람을 추가합니다. 같은 표시 이름의 사람이 이미 있으면 기존 ID를 반환합니다.

**Rust:**

```rust
use sheetkit::PersonInput;

let person_id = wb.add_person(&PersonInput {
    display_name: "Alice".into(),
    user_id: Some("alice@example.com".into()),
    provider_id: Some("ADAL".into()),
});
```

**TypeScript:**

```typescript
const personId = wb.addPerson({
    displayName: "Alice",
    userId: "alice@example.com",
    providerId: "ADAL",
});
```

### `get_persons` / `getPersons`

person list의 모든 사람을 반환합니다.

**Rust:**

```rust
let persons = wb.get_persons();
```

**TypeScript:**

```typescript
const persons = wb.getPersons();
```

### ThreadedCommentInput / JsThreadedCommentInput

| 필드 | Rust 타입 | TypeScript 타입 | 설명 |
| ------ | ----------- | ---------------- | ------ |
| `author` | `String` | `string` | 작성자 표시 이름 (person list에 자동 추가) |
| `text` | `String` | `string` | 댓글 텍스트 |
| `parent_id` / `parentId` | `Option<String>` | `string?` | 답글 시 부모 댓글 ID |

### ThreadedCommentData / JsThreadedCommentData

| 필드 | Rust 타입 | TypeScript 타입 | 설명 |
| ------ | ----------- | ---------------- | ------ |
| `id` | `String` | `string` | 고유 댓글 ID |
| `cell_ref` / `cellRef` | `String` | `string` | 셀 참조 (예: "A1") |
| `text` | `String` | `string` | 댓글 텍스트 |
| `author` | `String` | `string` | 작성자 표시 이름 |
| `person_id` / `personId` | `String` | `string` | person list의 사람 ID |
| `date_time` / `dateTime` | `String` | `string` | ISO 8601 타임스탬프 |
| `parent_id` / `parentId` | `Option<String>` | `string?` | 부모 댓글 ID (답글인 경우) |
| `done` | `bool` | `boolean` | 해결(done) 상태 |

### PersonInput / JsPersonInput

| 필드 | Rust 타입 | TypeScript 타입 | 설명 |
| ------ | ----------- | ---------------- | ------ |
| `display_name` / `displayName` | `String` | `string` | 사람 표시 이름 |
| `user_id` / `userId` | `Option<String>` | `string?` | 사용자 식별자 (예: 이메일) |
| `provider_id` / `providerId` | `Option<String>` | `string?` | ID 공급자 식별자 |

### PersonData / JsPersonData

| 필드 | Rust 타입 | TypeScript 타입 | 설명 |
| ------ | ----------- | ---------------- | ------ |
| `id` | `String` | `string` | 고유 사람 ID |
| `display_name` / `displayName` | `String` | `string` | 사람 표시 이름 |
| `user_id` / `userId` | `Option<String>` | `string?` | 사용자 식별자 |
| `provider_id` / `providerId` | `Option<String>` | `string?` | ID 공급자 식별자 |

---

## 에러 타입

실패할 수 있는 모든 작업은 Rust에서 `Result<T, Error>`를 반환합니다. TypeScript에서는 Rust 에러 메시지를 포함한 JavaScript `Error` 객체가 throw됩니다.

### Error Enum 레퍼런스

#### 셀 및 참조 에러

| Variant | 메시지 | 설명 |
| --------- | -------- | ------ |
| `InvalidCellReference(String)` | `invalid cell reference: {0}` | 유효하지 않은 A1 스타일 참조 |
| `InvalidRowNumber(u32)` | `invalid row number: {0}` | 행 번호가 1..=1,048,576 범위 밖 |
| `InvalidColumnNumber(u32)` | `invalid column number: {0}` | 열 번호가 1..=16,384 범위 밖 |
| `InvalidReference { reference }` | `invalid reference: {reference}` | 유효하지 않은 셀 범위(sqref) |
| `InvalidMergeCellReference(String)` | `invalid merge cell reference: {0}` | 잘못된 형식의 병합 범위 |
| `CellValueTooLong { length, max }` | `cell value too long: {length} characters (max {max})` | 값이 32,767자 제한을 초과 |

#### 시트 에러

| Variant | 메시지 | 설명 |
| --------- | -------- | ------ |
| `SheetNotFound { name }` | `sheet '{name}' does not exist` | 해당 이름의 시트가 워크북에 없음 |
| `SheetAlreadyExists { name }` | `sheet '{name}' already exists` | 중복된 시트 이름 |
| `InvalidSheetName(String)` | `invalid sheet name: {0}` | Excel 이름 규칙을 위반 |

#### 스타일 에러

| Variant | 메시지 | 설명 |
| --------- | -------- | ------ |
| `StyleNotFound { id }` | `style not found: {id}` | 스타일 ID가 스타일시트에 없음 |
| `CellStylesExceeded { max }` | `cell styles exceeded maximum ({max})` | 등록된 스타일 수가 너무 많거나, untrusted 워크북에서 `add_style`이나 `set_conditional_format`이 검사하는 스타일 테이블의 항목이 130,860개를 넘습니다 |
| `ColumnWidthExceeded { width, max }` | `column width {width} exceeds maximum {max}` | 열 너비가 `0.0..=255.0` 범위를 벗어납니다(`NaN`, 음수, 무한대 포함). |
| `RowHeightExceeded { height, max }` | `row height {height} exceeds maximum {max}` | 행 높이 > 409 |
| `OutlineLevelExceeded { level, max }` | `outline level {level} exceeds maximum {max}` | 개요 수준 > 7 |

#### 병합 셀 에러

| Variant | 메시지 | 설명 |
|---------|--------|------|
| `MergeCellOverlap { new, existing }` | `merge cell range '{new}' overlaps with existing range '{existing}'` | 병합 범위가 겹침 |
| `MergeCellNotFound(String)` | `merge cell range '{0}' not found` | 병합 범위가 존재하지 않음 |

#### 수식 에러

| Variant | 메시지 | 설명 |
| --------- | -------- | ------ |
| `CircularReference { cell }` | `circular reference detected at {cell}` | 수식에서 순환 참조 감지 |
| `UnknownFunction { name }` | `unknown function: {name}` | 인식할 수 없는 함수 이름 |
| `WrongArgCount { name, expected, got }` | `function {name} expects {expected} arguments, got {got}` | 잘못된 인수 개수 |
| `FormulaError(String)` | `formula evaluation error: {0}` | 일반적인 수식 평가 실패 |

#### 이름 정의 에러

| Variant | 메시지 | 설명 |
|---------|--------|------|
| `InvalidDefinedName(String)` | `invalid defined name: {0}` | 이름에 금지된 문자 포함 |
| `DefinedNameNotFound { name }` | `defined name '{name}' not found` | 정의된 이름이 존재하지 않음 |

#### 기능별 에러

| Variant | 메시지 | 설명 |
| --------- | -------- | ------ |
| `PivotTableNotFound { name }` | `pivot table '{name}' not found` | 피벗 테이블이 존재하지 않음 |
| `PivotTableAlreadyExists { name }` | `pivot table '{name}' already exists` | 중복된 피벗 테이블 이름 |
| `TableNotFound { name }` | `table '{name}' not found` | 테이블이 존재하지 않음 |
| `TableAlreadyExists { name }` | `table '{name}' already exists` | 중복된 테이블 이름 |
| `TableColumnNotFound { table, column }` | `column '{column}' not found in table '{table}'` | 테이블에 열이 없음 |
| `InvalidSourceRange(String)` | `invalid source range: {0}` | 피벗 테이블 소스 범위가 유효하지 않음 |
| `SlicerNotFound { name }` | `slicer '{name}' not found` | 슬라이서가 존재하지 않음 |
| `SlicerAlreadyExists { name }` | `slicer '{name}' already exists` | 중복된 슬라이서 이름 |
| `ThreadedCommentNotFound { id }` | `threaded comment '{id}' not found` | 댓글 ID가 존재하지 않음 |
| `ChartNotFound { sheet, cell }` | `no chart found at cell '{cell}' on sheet '{sheet}'` | 해당 위치에 차트가 없음 |
| `PictureNotFound { sheet, cell }` | `no picture found at cell '{cell}' on sheet '{sheet}'` | 해당 위치에 이미지가 없음 |
| `UnsupportedImageFormat { format }` | `unsupported image format: {format}` | 지원하지 않는 이미지 형식 |

#### StreamWriter 에러

| Variant | 메시지 | 설명 |
| --------- | -------- | ------ |
| `StreamRowAlreadyWritten { row }` | `row {row} has already been written` | 행은 오름차순으로 작성해야 합니다 |
| `StreamAlreadyFinished` | `stream writer already finished` | Writer가 이미 완료됨 |
| `StreamColumnsAfterRows` | `cannot set column width after rows have been written` | 열 설정은 행 작성 전에 해야 합니다 |

#### 파일 I/O 및 ZIP 에러

| Variant | 메시지 | 설명 |
| --------- | -------- | ------ |
| `Io(std::io::Error)` | `I/O error: {0}` | OS 수준의 I/O 에러 |
| `Zip(String)` | `ZIP error: {0}` | ZIP 아카이브 읽기/쓰기 에러 |
| `XmlParse(String)` | `XML parse error: {0}` | 잘못된 형식의 XML |
| `XmlDeserialize(String)` | `XML deserialization error: {0}` | XML이 예상 스키마와 일치하지 않음 |
| `UnsupportedFileExtension(String)` | `unsupported file extension: {0}` | .xlsx/.xlsm/.xltx/.xltm/.xlam이 아님 |
| `ZipSizeExceeded { size, limit }` | `ZIP decompressed size {size} bytes exceeds limit of {limit} bytes` | 압축 해제 크기 안전 제한 초과 |
| `ZipEntryCountExceeded { count, limit }` | `ZIP entry count {count} exceeds limit of {limit}` | 항목 수 안전 제한 초과 |

#### 암호화 에러

| Variant | 메시지 | 설명 |
| --------- | -------- | ------ |
| `FileEncrypted` | `file is encrypted, password required` | 파일에 비밀번호가 필요합니다 |
| `IncorrectPassword` | `incorrect password` | 잘못된 복호화 비밀번호 |
| `UnsupportedEncryption(String)` | `unsupported encryption method: {0}` | 알 수 없는 암호화 알고리즘 |

#### 기타

| Variant | 메시지 | 설명 |
| --------- | -------- | ------ |
| `InvalidArgument(String)` | `invalid argument: {0}` | 일반적인 유효하지 않은 매개변수 |
| `ResourceLimitExceeded(ResourceLimitError)` | `resource limit exceeded: operation=... category=... dimension=... limit=... observed=...` | 크기, 개수, 작업량 제한을 넘었습니다. 제한이 untrusted 기본값이면 메시지 끝에 [안내 문구](../guide/trust-levels.md#제한-오류의-안내-문구)가 붙고 `ResourceLimitError::suggests_trust()`가 `true`를 반환합니다. |
| `Internal(String)` | `internal error: {0}` | 분류되지 않은 내부 에러 |

### TypeScript 에러 처리

TypeScript에서 모든 에러는 표준 `Error` 객체로 throw됩니다. 메시지 문자열로 에러를 매칭할 수 있습니다:

```typescript
try {
    wb.getCellValue("NonExistent", "A1");
} catch (e) {
    if (e instanceof Error && e.message.includes("does not exist")) {
        console.log("Sheet not found");
    }
}
```
