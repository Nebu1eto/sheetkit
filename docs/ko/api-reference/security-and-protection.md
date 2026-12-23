보안과 보호 설정
================

파일 수준 암호화로 `.xlsx` 파일 전체를 비밀번호로 보호하거나, 워크북 및 시트
보호 설정으로 스프레드시트 편집기에서 구조 변경과 셀 편집을 제한할 수 있습니다.


파일 암호화
-----------

파일 수준 암호화는 일반 ZIP 아카이브 대신 OLE/CFB 복합 컨테이너로 워크북 전체를
감싸 보호합니다.

 -  **복호화**: Standard Encryption(Office 2007, AES-128/192/256-ECB + SHA-1,
    무결성 검사 없음) 및 Agile Encryption(Office 2010 이상, AES-CBC +
    SHA-1/SHA-2, HMAC 검증).
 -  **암호화**: Agile Encryption(AES-256-CBC + SHA-512, 100,000회 반복).

> **참고:** Rust에서는 `encryption` 피처를 활성화해야
> 합니다(`sheetkit = { features = ["encryption"] }`). Node.js 바인딩에는 항상
> 암호화 지원이 포함됩니다.

### `Workbook::open_with_password(path, password)` / `Workbook.openWithPassword(path, password)`

주어진 비밀번호로 디스크의 암호화된 `.xlsx` 파일을 엽니다. 비밀번호가 틀리거나
지원하지 않는 암호화 방식이면 오류를 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open_with_password("encrypted.xlsx", "secret")?;
    println!("{:?}", wb.sheet_names());
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

// 비동기(권장)
const wb = await Workbook.openWithPassword("encrypted.xlsx", "secret");

// 동기
const wbSync = Workbook.openWithPasswordSync("encrypted.xlsx", "secret");
~~~~

### `Workbook::open_from_buffer_with_password(data, password)` / `Workbook.openBufferWithPassword(data, password)`

메모리 내 OLE/CFB 버퍼에서 암호화된 `.xlsx` 파일을 엽니다. Node.js에서는
`await Workbook.openBufferWithPassword(data, password)` 또는
`Workbook.openBufferWithPasswordSync(data, password)`를 사용하세요.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let bytes = std::fs::read("encrypted.xlsx")?;
    let wb = Workbook::open_from_buffer_with_password(&bytes, "secret")?;
    println!("{:?}", wb.sheet_names());
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { readFile } from "node:fs/promises";
import { Workbook } from "@sheetkit/node";

const data = await readFile("encrypted.xlsx");
const wb = await Workbook.openBufferWithPassword(data, "secret");
const wbSync = Workbook.openBufferWithPasswordSync(data, "secret");
~~~~

### 암호화 방식과 인증된 열기

Standard Encryption에는 무결성 검사가 없으므로 전송 중이나 저장 중에 변조된
파일도 복호화되어 바뀐 내용으로 열릴 수 있습니다. 반면 Agile Encryption은 파싱
전에 HMAC을 검증합니다. 두 API로 이 차이를 확인하고 제어할 수 있습니다.

 -  `wb.encryption_type()` / `wb.encryptionType`은 워크북을 연 컨테이너의
    암호화 방식을 반환합니다(`Some(EncryptionType::Standard)` / `"standard"`,
    `Some(EncryptionType::Agile)` / `"agile"`, 비밀번호로 열지 않았다면 `None`
    / `null`). 암호화 저장은 항상 Agile Encryption을 사용하며, 저장해도 이 값은
    바뀌지 않습니다.
 -  `OpenOptions::require_authenticated_encryption` /
    `requireAuthenticatedEncryption`(기본값 `false`)을 활성화하면 비밀번호 일치
    여부와 관계없이 키 유도 전에 Standard Encryption을
    `Error::UnsupportedEncryption`으로 거부합니다.

Rust에서는 `open_with_password_with_options` 또는
`open_from_buffer_with_password_with_options`에, Node.js에서는 세 번째 인수에
이 옵션을 전달하세요.

**Rust:**

~~~~ rust
use sheetkit::{EncryptionType, OpenOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let opts = OpenOptions::new().require_authenticated_encryption(true);
    let wb = Workbook::open_with_password_with_options("encrypted.xlsx", "secret", &opts)?;
    assert_eq!(wb.encryption_type(), Some(EncryptionType::Agile));
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.openWithPassword("encrypted.xlsx", "secret", {
    requireAuthenticatedEncryption: true,
});
console.log(wb.encryptionType); // "agile"
~~~~

### `wb.save_with_password(path, password)` / `wb.saveWithPassword(path, password)`

Agile Encryption을 사용해 워크북을 암호화된 `.xlsx` 파일로 저장합니다.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::new();
    wb.save_with_password("encrypted.xlsx", "secret")?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// 비동기(권장)
await wb.saveWithPassword("encrypted.xlsx", "secret");

// 동기
wb.saveWithPasswordSync("encrypted.xlsx", "secret");
~~~~

Rust에서는 `save_with_password_with_limits(path, password, limits)`로 기본 저장
제한을 유지한 채 `CryptLimits`만 명시적으로 지정할 수 있습니다. 일반 파일 경로
저장과 마찬가지로 암호화 저장도 대상 파일을 원자적으로 교체하지만, 기본
설정에서는 디스크 동기화를 수행하지 않습니다. 파일을 디스크에 플러시하고
디렉터리 항목까지 동기화하려면 Rust에서는 `SaveOptions { durable: true }`와
함께 `save_with_password_with_options`를 호출하고, Node.js에서는 네 번째 인수로
`{ durable: true }`를 전달하세요. 자세한 내용은
[디스크 동기화(durable) 저장](../guide/migration-v1.md#디스크-동기화-durable-저장)을
참고하세요.

### 대용량 암호화 워크북

암호화 열기와 저장에는 워크북의 [신뢰 수준](../guide/trust-levels.md)에 따른
암호화 제한이 적용됩니다. `untrusted` 워크북은 패키지를 메모리 안에서 처리하며
기본 `128 MiB`, 상한 `2 GiB` 제한을 따릅니다. `trusted` 워크북은 기본 제한을
해제하고 스트리밍 방식으로 처리하므로 ZIP64 내부 아카이브와 `4 GiB`를 넘는
암호화 컨테이너도 저장하고 다시 열 수 있습니다.

 -  **신뢰된 저장**: 암호화 전 아카이브를 `256 MiB`까지는 메모리에, 그보다 크면
    익명 임시 파일에 기록한 뒤 대상 경로 옆의 임시 파일로 `4 KiB` 세그먼트
    단위로 암호화합니다. 출력 제한을 검사한 다음 대상 파일을 교체하며, 아카이브
    크기의 약 2배에 해당하는 임시 디스크 공간이 필요합니다. 실패 시 임시 파일은
    삭제됩니다.
 -  **신뢰된 열기**: 파일 경로나 버퍼에서 읽으며 `256 MiB`까지는 메모리에,
    그보다 크면 익명 임시 파일(아카이브 크기만큼의 디스크 공간 사용)에
    복호화합니다. Agile 아카이브는 XML을 파싱하기 전에 HMAC을 검증하며,
    워크시트는 원본이 아닌 임시 파일에서 읽습니다.
 -  **명시적 제한**: 명시적으로 지정한 `crypt_limits` / `cryptLimits`와
    `require_authenticated_encryption` / `requireAuthenticatedEncryption`은 두
    신뢰 수준 모두에 적용됩니다.

Node.js에서 `openBufferWithPassword`와 `openBufferWithPasswordSync`는 런타임이
허용하는 최대 `Buffer` 크기의 제한도 함께 받습니다.

### 암호화된 파일 감지

`open`이 암호화된 파일을 만나면 컨테이너를 파싱하지 않고
`Error::FileEncrypted`를 반환합니다. 이 오류를 받아 `open_with_password` 또는
`openWithPassword`로 다시 여세요.

**Rust:**

~~~~ rust
use sheetkit::{Error, Workbook};

fn main() -> sheetkit::Result<()> {
    let wb = match Workbook::open("file.xlsx") {
        Ok(wb) => wb,
        Err(Error::FileEncrypted) => Workbook::open_with_password("file.xlsx", "password")?,
        Err(e) => return Err(e),
    };
    let _ = wb;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

let wb: Workbook;
try {
    wb = await Workbook.open("file.xlsx");
} catch (e) {
    if (e instanceof Error && e.message.includes("encrypted")) {
        wb = await Workbook.openWithPassword("file.xlsx", "password");
    } else {
        throw e;
    }
}
~~~~

### 암호화 오류 타입

아래 표는 암호화 열기와 저장 과정에서 반환되거나 던져지는 오류 목록입니다.

| 상황                            | Rust                                   | TypeScript 오류 메시지                                                                                                 | 발생 조건                                                                                        |
| ------------------------------- | -------------------------------------- | ---------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------ |
| 파일 암호화됨                   | `Error::FileEncrypted`                 | `"file is encrypted, password required"`                                                                               | 암호화된 파일을 `open`으로 열 때                                                                 |
| 잘못된 비밀번호                 | `Error::IncorrectPassword`             | `"incorrect password"`                                                                                                 | 비밀번호가 일치하지 않을 때                                                                      |
| 미지원 암호화 방식              | `Error::UnsupportedEncryption(String)` | `"unsupported encryption method: ..."`                                                                                 | 지원하지 않는 암호화 버전이거나, `encryption` feature 없이 빌드한 Rust에서 암호화된 파일을 열 때 |
| OOXML 파일이 아님               | `Error::Zip(String)`                   | `"ZIP error: not an OOXML package: ..."`                                                                               | 레거시 `.xls` 파일이나 손상된 복합 파일을 열 때                                                  |
| 비인증 방식 거부                | `Error::UnsupportedEncryption(String)` | `"unsupported encryption method: Standard Encryption has no integrity check and authenticated encryption is required"` | `require_authenticated_encryption` 활성화 상태에서 Standard Encryption 파일을 열 때              |
| 잘못된 비밀번호 문자열(Node.js) | —                                      | `"invalid argument: password contains an unpaired UTF-16 surrogate"`                                                   | 열기 또는 저장 시 짝이 없는 UTF-16 서로게이트가 포함된 비밀번호를 전달할 때                      |

### 암호화 상세 사양

SheetKit은 암호화된 `.xlsx` 파일을 저장할 때 다음 암호화 매개변수를 사용합니다.

| 항목              | 값                             |
| ----------------- | ------------------------------ |
| 알고리즘          | AES-256-CBC                    |
| 해시              | SHA-512                        |
| 키 유도 반복 횟수 | 100,000                        |
| 세그먼트 크기     | 4,096 bytes                    |
| 데이터 무결성     | HMAC-SHA512                    |
| 컨테이너 형식     | OLE/CFB (Compound File Binary) |


워크북 보호
-----------

워크북 보호는 스프레드시트 편집기에서 시트 추가, 삭제, 이름 변경 같은 구조
변경과 창 크기 조절 및 이동을 제한합니다.

### `wb.protect_workbook(config)` / `wb.protectWorkbook(config)`

선택적 비밀번호와 잠금 설정으로 워크북을 보호합니다.

**Rust:**

~~~~ rust
use sheetkit::protection::WorkbookProtectionConfig;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.protect_workbook(WorkbookProtectionConfig {
        password: Some("secret".to_string()),
        lock_structure: true,
        lock_windows: false,
        lock_revision: false,
    });
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.protectWorkbook({
    password: "secret",
    lockStructure: true,
    lockWindows: false,
    lockRevision: false,
});
~~~~

### `wb.unprotect_workbook()` / `wb.unprotectWorkbook()`

워크북 보호를 해제합니다.

**Rust:**

~~~~ rust
wb.unprotect_workbook();
~~~~

**TypeScript:**

~~~~ typescript
wb.unprotectWorkbook();
~~~~

### `wb.is_workbook_protected()` / `wb.isWorkbookProtected()`

워크북 보호가 활성화되어 있으면 `true`를 반환합니다.

**Rust:**

~~~~ rust
let protected: bool = wb.is_workbook_protected();
~~~~

**TypeScript:**

~~~~ typescript
const isProtected: boolean = wb.isWorkbookProtected();
~~~~

### `WorkbookProtectionConfig`

아래 표는 `WorkbookProtectionConfig`(TypeScript에서는
`JsWorkbookProtectionConfig`)의 모든 필드를 정리한 목록입니다.

| 필드 (Rust / TS)                   | Rust 타입        | TS 타입    | 설명                                                         |
| ---------------------------------- | ---------------- | ---------- | ------------------------------------------------------------ |
| `password` / `password`            | `Option<String>` | `string?`  | 레거시 Excel 해시 알고리즘으로 해싱되는 선택적 보호 비밀번호 |
| `lock_structure` / `lockStructure` | `bool`           | `boolean?` | 시트 추가, 삭제, 이름 변경 차단(기본값 `false`)              |
| `lock_windows` / `lockWindows`     | `bool`           | `boolean?` | 워크북 창 이동 및 크기 변경 차단(기본값 `false`)             |
| `lock_revision` / `lockRevision`   | `bool`           | `boolean?` | 수정 내용 추적 잠금(기본값 `false`)                          |

> **참고:** 워크북 보호 비밀번호는 Excel의 레거시 16비트 해시 알고리즘을
> 사용하므로 암호학적으로 안전하지 않으며 편집기 UI 수준의 제한만 제공합니다.
> 기밀 보호가 필요하면 [파일 암호화](#파일-암호화)를 사용하세요.


시트 보호
---------

시트 보호는 단일 워크시트 내 셀 편집을 제한합니다. 선택적으로 비밀번호를
지정하고 편집기에서 허용할 개별 작업을 설정할 수 있습니다.

### `wb.protect_sheet(sheet, config)` / `wb.protectSheet(sheet, config?)`

선택적 비밀번호와 세부 작업 권한으로 `sheet`를 보호합니다. 플래그를 `true`로
설정하면 보호 상태에서 해당 작업을 허용하고, `false`로 설정하면 금지합니다.
잠긴 셀과 잠기지 않은 셀의 선택은 Excel과 마찬가지로 기본적으로 허용되며, 그
밖의 모든 작업은 기본적으로 금지됩니다. TypeScript에서 `config`를 생략하면
비밀번호 없이 이 기본값으로 시트를 보호합니다.

> **참고:** 1.3 이전의 SheetKit은 플래그를 반대로 기록했습니다. 이전 버전으로
> 보호한 파일을 바로잡으려면 이 메서드를 다시 호출하세요.
> [1.3 마이그레이션](../guide/migration-v1-3.md#시트-보호)을 참고하세요.

**Rust:**

~~~~ rust
use sheetkit::sheet::SheetProtectionConfig;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.protect_sheet("Sheet1", &SheetProtectionConfig {
        password: Some("mypass".to_string()),
        format_cells: true,
        insert_rows: true,
        sort: true,
        ..SheetProtectionConfig::default()
    })?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.protectSheet("Sheet1", {
    password: "mypass",
    formatCells: true,
    insertRows: true,
    sort: true,
});

// 기본값으로 보호(비밀번호 없음)
wb.protectSheet("Sheet1");
~~~~

### `wb.unprotect_sheet(sheet)` / `wb.unprotectSheet(sheet)`

`sheet`의 시트 보호를 해제합니다.

**Rust:**

~~~~ rust
wb.unprotect_sheet("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.unprotectSheet("Sheet1");
~~~~

### `wb.is_sheet_protected(sheet)` / `wb.isSheetProtected(sheet)`

`sheet`가 보호되어 있으면 `true`를 반환합니다.

**Rust:**

~~~~ rust
let protected: bool = wb.is_sheet_protected("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const isProtected: boolean = wb.isSheetProtected("Sheet1");
~~~~

### `SheetProtectionConfig`

아래 표는 모든 필드를 정리한 목록입니다. 기본값은 TypeScript에서 생략한 필드와
Rust의 `SheetProtectionConfig::default()`에 적용됩니다.

| 필드 (Rust / TS)                                | Rust 타입        | TS 타입    | 설명                                                         |
| ----------------------------------------------- | ---------------- | ---------- | ------------------------------------------------------------ |
| `password` / `password`                         | `Option<String>` | `string?`  | 레거시 Excel 해시 알고리즘으로 해싱되는 선택적 보호 비밀번호 |
| `select_locked_cells` / `selectLockedCells`     | `bool`           | `boolean?` | 잠긴 셀 선택 허용(기본값 `true`)                             |
| `select_unlocked_cells` / `selectUnlockedCells` | `bool`           | `boolean?` | 잠기지 않은 셀 선택 허용(기본값 `true`)                      |
| `format_cells` / `formatCells`                  | `bool`           | `boolean?` | 셀 서식 변경 허용(기본값 `false`)                            |
| `format_columns` / `formatColumns`              | `bool`           | `boolean?` | 열 서식 변경 허용(기본값 `false`)                            |
| `format_rows` / `formatRows`                    | `bool`           | `boolean?` | 행 서식 변경 허용(기본값 `false`)                            |
| `insert_columns` / `insertColumns`              | `bool`           | `boolean?` | 열 삽입 허용(기본값 `false`)                                 |
| `insert_rows` / `insertRows`                    | `bool`           | `boolean?` | 행 삽입 허용(기본값 `false`)                                 |
| `insert_hyperlinks` / `insertHyperlinks`        | `bool`           | `boolean?` | 하이퍼링크 삽입 허용(기본값 `false`)                         |
| `delete_columns` / `deleteColumns`              | `bool`           | `boolean?` | 열 삭제 허용(기본값 `false`)                                 |
| `delete_rows` / `deleteRows`                    | `bool`           | `boolean?` | 행 삭제 허용(기본값 `false`)                                 |
| `sort` / `sort`                                 | `bool`           | `boolean?` | 정렬 허용(기본값 `false`)                                    |
| `auto_filter` / `autoFilter`                    | `bool`           | `boolean?` | 자동 필터 사용 허용(기본값 `false`)                          |
| `pivot_tables` / `pivotTables`                  | `bool`           | `boolean?` | 피벗 테이블 사용 허용(기본값 `false`)                        |

> **참고:** 시트 보호 비밀번호는 Excel의 레거시 16비트 해시 알고리즘을
> 사용하므로 암호학적으로 안전하지 않습니다. 기밀 보호가 필요하면
> [파일 암호화](#파일-암호화)를 사용하세요.
