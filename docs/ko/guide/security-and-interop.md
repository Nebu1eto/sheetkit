보안과 호환성
=============

SheetKit은 워크북 및 시트 보호, ECMA-376 파일 암호화, 저장 후 다시 열기 시 알
수 없는 ZIP 항목 보존, 읽기 전용 VBA 매크로 추출 기능을 지원합니다. 전체 메서드
시그니처와 리소스 제한은
[보안 및 보호 API](../api-reference/security-and-protection.md)와
[신뢰 수준](./trust-levels.md)을 참고하세요.


워크북 보호
-----------

워크북 보호는 사용자가 시트를 추가하거나 삭제하거나 이름을 바꾸지 못하도록
구조를 잠그며(`lock_structure` / `lockStructure`), 창 레이아웃이나 변경 내용
추적도 선택적으로 잠글 수 있습니다.

선택적으로 지정하는 비밀번호는 Excel의 레거시 16비트 XOR
해시(`legacy_password_hash`)를 사용합니다. 이 방식은 UI에서 실수로 편집하는
것을 막기 위한 용도일 뿐 암호학적 기밀성을 보장하지 않으므로, 파일 내용을
보호해야 한다면 [파일 암호화](#파일-암호화)를 사용하세요.

다음 Rust 예제는 워크북 구조를 잠그고 보호 상태를 확인한 뒤 보호를 해제합니다.

~~~~ rust
use sheetkit::{Workbook, WorkbookProtectionConfig};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // 워크북 구조를 보호합니다.
    wb.protect_workbook(WorkbookProtectionConfig {
        password: Some("secret".into()),
        lock_structure: true,
        lock_windows: false,
        lock_revision: false,
    });

    let is_protected: bool = wb.is_workbook_protected();
    assert!(is_protected);

    wb.unprotect_workbook();
    wb.save("protected_workbook.xlsx")?;
    Ok(())
}
~~~~

다음 TypeScript 예제는 Node.js에서 동일한 워크북 보호 설정을 적용합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.protectWorkbook({
  password: 'secret',
  lockStructure: true,
  lockWindows: false,
  lockRevision: false,
});

const isProtected: boolean = wb.isWorkbookProtected();
console.log('Protected:', isProtected);

wb.unprotectWorkbook();
await wb.save('protected_workbook.xlsx');
~~~~


시트 보호
---------

시트 보호는 개별 워크시트에서 셀 서식 지정, 행/열 삽입 및 삭제, 정렬, 자동
필터, 피벗 테이블 사용 등 셀 단위 편집 작업을 제한합니다. 워크북 보호와
마찬가지로 선택적 비밀번호는 암호학적 보안이 아닌 레거시 Excel 해시를
사용합니다.

다음 Rust 예제는 정렬과 자동 필터만 허용한 채 `"Sheet1"`을 보호합니다.

~~~~ rust
use sheetkit::sheet::SheetProtectionConfig;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    wb.protect_sheet(
        "Sheet1",
        SheetProtectionConfig {
            password: Some("secret".into()),
            sort: true,
            auto_filter: true,
            ..Default::default()
        },
    )?;

    let is_protected: bool = wb.is_sheet_protected("Sheet1")?;
    assert!(is_protected);

    wb.unprotect_sheet("Sheet1")?;
    Ok(())
}
~~~~

다음 TypeScript 예제는 Node.js에서 동일한 시트 권한을 설정합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.protectSheet('Sheet1', {
  password: 'secret',
  sort: true,
  autoFilter: true,
});

const isProtected: boolean = wb.isSheetProtected('Sheet1');
console.log('Sheet protected:', isProtected);

wb.unprotectSheet('Sheet1');
~~~~

### `SheetProtectionConfig` 필드

생략한 불리언 권한 플래그는 모두 `false`가 기본값입니다.

| 필드 (Rust / TS)                                | Rust 타입        | TS 타입    | 설명                               |
| ----------------------------------------------- | ---------------- | ---------- | ---------------------------------- |
| `password`                                      | `Option<String>` | `string?`  | 선택적 비밀번호(레거시 Excel 해시) |
| `select_locked_cells` / `selectLockedCells`     | `bool`           | `boolean?` | 잠긴 셀 선택 허용                  |
| `select_unlocked_cells` / `selectUnlockedCells` | `bool`           | `boolean?` | 잠기지 않은 셀 선택 허용           |
| `format_cells` / `formatCells`                  | `bool`           | `boolean?` | 셀 서식 지정 허용                  |
| `format_columns` / `formatColumns`              | `bool`           | `boolean?` | 열 서식 지정 허용                  |
| `format_rows` / `formatRows`                    | `bool`           | `boolean?` | 행 서식 지정 허용                  |
| `insert_columns` / `insertColumns`              | `bool`           | `boolean?` | 열 삽입 허용                       |
| `insert_rows` / `insertRows`                    | `bool`           | `boolean?` | 행 삽입 허용                       |
| `insert_hyperlinks` / `insertHyperlinks`        | `bool`           | `boolean?` | 하이퍼링크 삽입 허용               |
| `delete_columns` / `deleteColumns`              | `bool`           | `boolean?` | 열 삭제 허용                       |
| `delete_rows` / `deleteRows`                    | `bool`           | `boolean?` | 행 삭제 허용                       |
| `sort`                                          | `bool`           | `boolean?` | 정렬 허용                          |
| `auto_filter` / `autoFilter`                    | `bool`           | `boolean?` | 자동 필터 사용 허용                |
| `pivot_tables` / `pivotTables`                  | `bool`           | `boolean?` | 피벗 테이블 사용 허용              |


파일 암호화
-----------

SheetKit은 `.xlsx`와 `.xlsm` 파일에 대한 ECMA-376 표준 파일 수준 암호화를
지원합니다. 암호화된 패키지는 일반 ZIP 아카이브가 아니라 OLE/CFB 복합
컨테이너에 저장됩니다.

 -  **읽기**: Standard Encryption(Office 2007, SHA-1 기반
    AES-128/192/256-ECB)과 Agile Encryption(Office 2010+, SHA-1/SHA-2 기반
    AES-CBC 및 패키지 HMAC)을 모두 지원합니다.
 -  **쓰기**: 항상 Agile Encryption(AES-256-CBC, SHA-512, 키 유도 100,000회
    반복)을 사용합니다.

> **경고:** Standard Encryption에는 무결성 검사가 없습니다. 파일을 수정할 수
> 있는 사람은 비밀번호 없이도 암호문 블록을 바꾸거나 순서를 바꿀 수 있으며,
> 수정된 파일도 그대로 열립니다. 반면 Agile 패키지는 HMAC 검증에 실패하면
> 거부됩니다. 파일을 연 뒤 `encryption_type()` / `encryptionType`을 확인하거나,
> 열기 옵션에 `require_authenticated_encryption` /
> `requireAuthenticatedEncryption`을 설정해 키를 유도하거나 비밀번호를 검증하기
> 전에 Standard Encryption을 거부하세요.

워크북 및 시트 보호와 달리 파일 암호화는 올바른 비밀번호 없이는 패키지 자체를
열 수 없도록 차단합니다. Rust에서는 `encryption`
feature(`sheetkit = { features = ["encryption"] }`)를 활성화해야 하며, Node.js
바인딩에는 암호화 지원이 기본으로 포함됩니다.

다음 Rust 예제는 워크북을 암호화해 저장하고, Agile Encryption을 필수로 지정해
다시 연 뒤, 비밀번호 없이 열 때 발생하는 `Error::FileEncrypted`를 처리합니다.

~~~~ rust
use sheetkit::{CellValue, EncryptionType, Error, OpenOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::from("Confidential"))?;

    // 비밀번호로 저장합니다(Agile Encryption).
    wb.save_with_password("encrypted.xlsx", "mypassword")?;

    // 암호화된 파일을 엽니다.
    let wb2 = Workbook::open_with_password("encrypted.xlsx", "mypassword")?;
    let val = wb2.get_cell_value("Sheet1", "A1")?;
    println!("A1 = {:?}", val);

    // 인증되지 않는 Standard Encryption을 거부합니다.
    let opts = OpenOptions::new().require_authenticated_encryption(true);
    let wb3 = Workbook::open_with_password_with_options("encrypted.xlsx", "mypassword", &opts)?;
    assert_eq!(wb3.encryption_type(), Some(EncryptionType::Agile));

    // 비밀번호 없이 열면 Error::FileEncrypted가 반환됩니다.
    match Workbook::open("encrypted.xlsx") {
        Err(Error::FileEncrypted) => println!("Password required"),
        Err(e) => return Err(e),
        Ok(_) => {}
    }

    Ok(())
}
~~~~

다음 TypeScript 예제는 비동기 메서드로 암호화된 워크북을 저장하고 엽니다(동기
메서드 `openWithPasswordSync`, `saveWithPasswordSync`도 지원합니다).

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.setCellValue('Sheet1', 'A1', 'Confidential');

// 비밀번호로 저장합니다(Agile Encryption).
await wb.saveWithPassword('encrypted.xlsx', 'mypassword');

// 암호화된 파일을 비동기로 엽니다.
const wb2 = await Workbook.openWithPassword('encrypted.xlsx', 'mypassword');
console.log('A1 =', wb2.getCellValue('Sheet1', 'A1'));

// 인증되지 않는 Standard Encryption을 거부합니다. encryptionType은 'standard', 'agile', null 중 하나입니다.
const wb3 = await Workbook.openWithPassword('encrypted.xlsx', 'mypassword', {
  requireAuthenticatedEncryption: true,
});
console.log('Encryption type:', wb3.encryptionType); // 'agile'

// 동기 메서드도 사용할 수 있습니다.
// wb.saveWithPasswordSync('encrypted.xlsx', 'mypassword');
// const wbSync = Workbook.openWithPasswordSync('encrypted.xlsx', 'mypassword');
~~~~

> **참고:** Node.js에서는 짝이 없는 UTF-16 서로게이트가 포함된 비밀번호
> 문자열을 열기와 저장 모두에서
> `invalid argument: password contains an unpaired UTF-16 surrogate` 오류로
> 거부합니다. Rust 문자열은 이러한 값을 담을 수 없으므로 두 API가 허용하는
> 비밀번호 집합은 동일합니다.

`trusted` 워크북은 4 KiB 단위로 임시 파일을 거쳐 암호화와 복호화를
스트리밍하므로 패키지가 4 GiB를 넘는 암호화 파일도 저장하고 다시 열 수
있습니다. 반면 `untrusted` 워크북에는 유한한 메모리 제한이 적용됩니다. 자세한
내용은 [큰 암호화 파일](./trust-levels.md#큰-암호화-파일)과
[보안 및 보호 API](../api-reference/security-and-protection.md)를 참고하세요.


라운드트립 보존
---------------

SheetKit은 파일을 열었다가 다시 저장할 때 직접 파싱한 SpreadsheetML 구조와
파싱하지 않은 패키지 항목을 함께 보존합니다.

 -  SheetKit이 기본 지원하는 워크시트 데이터, 스타일, 공유 문자열, 수식,
    드로잉, 차트, 이미지, 피벗 테이블, 테이블, 관계 정보
 -  변경되지 않은 경우 원시 바이트 그대로 유지되는 테마
    XML(`xl/theme/theme1.xml`)
 -  기존 파일에 포함된 경우 원시 바이트로 유지되는 레거시 메모 및 양식 컨트롤용
    VML 드로잉
 -  타입 파싱이 다루지 않는 변형 차트의 원시 차트 XML
 -  **알 수 없는 ZIP 항목**: `customXml/`, `xl/printerSettings/`, 애드인 파트,
    커스텀 OPC 파트처럼 SheetKit이 명시적으로 처리하지 않는 모든 ZIP 항목은 열
    때 원시 바이트로 보관했다가 저장 시 다시 기록합니다.

`open()` / `open_from_buffer()`를 실행하면 SheetKit은 파싱했거나 지연 로드
대상으로 등록한 모든 ZIP 항목 경로를 기록한 뒤, 나머지 항목을 `(경로, 바이트)`
쌍으로 저장합니다. 이후 `save()` / `save_to_buffer()` 시 이 항목들을 알려진
파트와 함께 출력 아카이브에 다시 기록합니다.

다음 Rust와 TypeScript 예제는 커스텀 파트가 들어 있는 워크북을 열어 셀 하나를
수정한 뒤 알 수 없는 항목을 유지한 채 저장합니다.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::open("complex.xlsx")?;
    wb.set_cell_value("Sheet1", "A1", CellValue::from("Updated"))?;
    wb.save("complex_updated.xlsx")?;
    Ok(())
}
~~~~

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('complex.xlsx');
wb.setCellValue('Sheet1', 'A1', 'Updated');
await wb.save('complex_updated.xlsx');
~~~~

보존된 알 수 없는 항목에는 다음 제한 사항이 적용됩니다.

 -  알 수 없는 항목은 내용을 해석하거나 검증하지 않은 채 원시 바이너리 데이터로
    저장합니다.
 -  알 수 없는 항목의 경로가 SheetKit이 저장 시 생성하는 소유 파트 경로와
    충돌하면 어느 한쪽을 조용히 덮어쓰지 않고 `InvalidArgument` 오류로 저장에
    실패합니다.
 -  알 수 없는 파트를 가리키는 기존 `[Content_Types].xml` 항목은 파일 저장 후
    다시 열기 과정에서 유지되지만, 원래 목록에 없던 알 수 없는 파트에 대해 새
    콘텐츠 타입 항목을 자동으로 추가하지는 않습니다.


VBA 프로젝트 추출
-----------------

SheetKit은 매크로 사용 파일(`.xlsm`, `.xltm`, `.xlam`)에 포함된 VBA 매크로
프로젝트(`xl/vbaProject.bin`, OLE/CFB 복합 파일)를 읽기 전용으로 추출합니다.
VBA 프로젝트를 새로 만들거나 수정하는 기능은 지원하지 않습니다.

매크로 사용 워크북을 열었다가 다시 저장할 때 `xl/vbaProject.bin`이 자동으로
보존되는 동작은
[워크북 형식 및 VBA 보존](./basic-operations.md#지원-형식과-vba-보존)을
참고하세요.

원시 `xl/vbaProject.bin` 바이트를 가져오려면 `get_vba_project()` /
`getVbaProject()`를, CFB 컨테이너를 파싱해 각 모듈의 소스 코드를 추출하려면
`get_vba_modules()` / `getVbaModules()`를 호출하세요.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("macros.xlsm")?;

    if let Some(raw_bytes) = wb.get_vba_project() {
        println!("VBA project size: {} bytes", raw_bytes.len());
    }

    if let Some(project) = wb.get_vba_modules()? {
        for module in &project.modules {
            println!("Module: {} (type: {:?})", module.name, module.module_type);
            println!("Source:\n{}", module.source_code);
        }
        for warning in &project.warnings {
            eprintln!("Warning: {}", warning);
        }
    }

    Ok(())
}
~~~~

다음 TypeScript 예제는 Node.js에서 원시 바이너리와 추출된 모듈을 읽습니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('macros.xlsm');

const rawProject: Buffer | null = wb.getVbaProject();
if (rawProject) {
  console.log(`VBA project size: ${rawProject.length} bytes`);
}

const project = wb.getVbaModules();
if (project) {
  for (const m of project.modules) {
    console.log(`Module: ${m.name} (type: ${m.moduleType})`);
    console.log(`Source:\n${m.sourceCode}`);
  }
  for (const warning of project.warnings) {
    console.warn('Warning:', warning);
  }
}
~~~~

### 모듈 유형

추출된 각 모듈에는 `module_type` / `moduleType` 분류가 포함됩니다.

| Rust 배리언트                 | TypeScript 문자열 | 설명                              |
| ----------------------------- | ----------------- | --------------------------------- |
| `VbaModuleType::Standard`     | `"standard"`      | 표준 코드 모듈(`.bas`)            |
| `VbaModuleType::Class`        | `"class"`         | 클래스 모듈(`.cls`)               |
| `VbaModuleType::Form`         | `"form"`          | UserForm 모듈                     |
| `VbaModuleType::Document`     | `"document"`      | 문서 모듈(예: 워크시트 코드 모듈) |
| `VbaModuleType::ThisWorkbook` | `"thisWorkbook"`  | `ThisWorkbook` 모듈               |

### 코드 페이지 디코딩과 경고

모듈 소스 바이트는 VBA 프로젝트에 기록된 코드 페이지에 따라 디코딩됩니다.

 -  코드 페이지 `1252`(서유럽)와 `65001`(UTF-8)은 손실 없이 디코딩됩니다.
 -  코드 페이지 `932`(Shift-JIS), `949`(한국어), `936`(GBK)은 손실 디코딩으로
    처리됩니다. ASCII 문자(코드 페이지 `932`에서는 반각 가타카나 포함)는
    유지되지만, 2바이트 문자 시퀀스는 `U+FFFD`로 치환되며 모듈별 치환 횟수가
    `project.warnings`에 기록됩니다.
 -  지원하지 않는 코드 페이지는 손실 UTF-8 디코딩으로 대체되며
    `project.warnings`에 경고가 추가됩니다.
