워크북
======

`Workbook`은 메모리 내 `.xlsx` 패키지를 나타내는 핵심 타입으로, 파일 읽기와
저장, 신뢰 수준 설정, 워크시트 데이터 스트리밍 메서드를 포함합니다.


워크북 입출력
-------------

### `Workbook::new()` / `new Workbook()`

`"Sheet1"` 시트 하나가 포함된 빈 워크북을 생성합니다.

새 워크북의 신뢰 수준은 `trusted`입니다. SheetKit의 비신뢰 수량 제한 없이 저장,
계산, 출력이 실행되므로, 외부에서 받은 데이터로 워크북을 채운다면 작업마다
제한을 지정하세요. [신뢰 수준](../guide/trust-levels.md)을 참고하세요.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::new();
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
~~~~

### `Workbook::open(path)` / `Workbook.open(path)`

디스크에서 기존 `.xlsx` 파일을 엽니다. 파일을 읽을 수 없거나 유효한 `.xlsx`
아카이브가 아니면 오류가 발생합니다. 연 워크북의 기본 신뢰 수준은
`untrusted`이며 유한한 리소스 제한이 적용됩니다.

**Rust:**

~~~~ rust
let wb = Workbook::open("report.xlsx")?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("report.xlsx");
~~~~

> **참고(Node.js):** `Workbook.open(path)`는 비동기이며 `Promise<Workbook>`을
> 반환합니다. 동기 실행이 필요하면 `Workbook.openSync(path)`를 사용하세요.

### `wb.save(path)` / `wb.save(path)`

워크북을 디스크의 `.xlsx` 파일로 저장합니다. 대상 파일이 이미 있으면 덮어쓰며,
ZIP 엔트리는 Deflate 방식으로 압축합니다.

**Rust:**

~~~~ rust
wb.save("output.xlsx")?;
~~~~

**TypeScript:**

~~~~ typescript
await wb.save("output.xlsx");
~~~~

> **참고(Node.js):** `wb.save(path)`는 비동기이며 `Promise<void>`를 반환합니다.
> 동기 실행이 필요하면 `wb.saveSync(path)`를 사용하세요.

`@sheetkit/node`에서는 워크북의 비동기 저장이 진행 중일 때 워크북을 변경하는
메서드를 호출하면 `workbook has an async save operation in progress` 오류를
던집니다. `getComments`와 `getFormControls`도 워크북에 파트를 로드할 수 있으므로
같은 오류를 던집니다. 그 밖의 getter와 추가 저장은 정상적으로 동작합니다.
`@sheetkit/browser`와 `@sheetkit/wasm`은 저장을 끝낸 뒤에 Promise를 반환하므로
이 오류가 발생하지 않습니다.

### `wb.save_with_options(path, limits, options)` / `wb.save(path, limits?, options?)`

경로 기반 저장은 대상 디렉터리에 `.sheetkit-*` 임시 파일을 먼저 쓴 뒤 대상
파일로 이름을 바꿔 덮어씁니다. 저장이 실패하거나 이름을 바꾸기 전에 프로세스가
종료되면 기존 파일이 그대로 남으며, 강제 종료 시에는 `.sheetkit-*` 임시 파일이
남을 수 있습니다.

기본값에서는 운영체제에 저장 장치 플러시를 요청하지 않습니다. 따라서 저장 직후
전원이 끊기거나 OS가 비정상 종료되면 이전 버전이나 새 버전이 남거나, 파일
시스템과 마운트 옵션에 따라 비어 있거나 불완전한 파일이 남을 수 있습니다.

전원이 끊겨도 저장 결과가 남아야 한다면 `durable: true`를 전달하세요. 이 경우
이름을 바꾸기 전에 임시 파일을 저장 장치에 플러시하고, Unix에서는 이후 상위
디렉터리를 동기화합니다. macOS에서는 `F_FULLFSYNC`를 사용해 저장마다 수
밀리초가 추가되며, Windows에는 디렉터리 동기화가 없어 파일만 플러시합니다.
디렉터리 동기화가 실패하면 새 파일이 이미 대상 위치에 있다는 내용의 오류가
발생하며, 네트워크 파일 시스템이나 플러시 요청을 무시하는 드라이브에서는 두
보장 모두 약해질 수 있습니다.

Rust에서는 `wb.default_save_limits()`로 워크북 신뢰 수준에 맞는 기본 제한을
적용하며, Node.js에서는 `limits`에 `undefined`를 넘기면 워크북 기본 제한을
사용합니다.

**Rust:**

~~~~ rust
use sheetkit::SaveOptions;

wb.save_with_options("output.xlsx", wb.default_save_limits(), SaveOptions { durable: true })?;
~~~~

**TypeScript:**

~~~~ typescript
// 비동기
await wb.save("output.xlsx", undefined, { durable: true });

// 동기
wb.saveSync("output.xlsx", undefined, { durable: true });
~~~~

암호화 저장에서도 같은 옵션을 사용할 수 있습니다. Rust에서는
`save_with_password_with_options`를, Node.js에서는 `saveWithPassword`와
`saveWithPasswordSync`의 마지막 `options` 인수를 사용하세요.

#### 심볼릭 링크와 대상 디렉터리

저장 대상이 심볼릭 링크이면 링크 자체는 유지하고 링크가 가리키는 파일을
교체합니다. 최종 대상의 확장자는 전달한 경로와 같은 워크북 형식이어야
하며(`report.xlsx`는 `2024/report.XLSX`를 가리킬 수 있지만 `report.xlsm`,
`.profile`, 확장자 없는 이름은 불가), 형식이 다르면 아무것도 쓰기 전에 I/O
오류로 실패합니다. 디렉터리나 FIFO처럼 일반 파일이 아닌 기존 대상도 마찬가지로
거부됩니다.

링크를 따라간다는 것은 대상 디렉터리에 파일을 만들 수 있는 사람이 저장이 덮어쓸
같은 형식의 파일을 결정할 수 있음을 뜻합니다. SheetKit은 기본적으로 대상
디렉터리를 신뢰합니다. 공유 내보내기 폴더나 `/tmp`처럼 다른 사용자가 쓸 수 있는
디렉터리에 저장할 때는 심볼릭 링크를 거부하세요. 그러면 대상이 링크일 때 저장이
실패하고, 검사 이후에 만들어진 링크는 따라가지 않고 새 파일로 교체됩니다.

**Rust:**

~~~~ rust
use sheetkit::{SaveOptions, SaveSymlinkPolicy};

wb.save_with_symlink_policy(
    "/srv/shared/report.xlsx",
    wb.default_save_limits(),
    SaveOptions::default(),
    SaveSymlinkPolicy::Refuse,
)?;
~~~~

**TypeScript:**

~~~~ typescript
await wb.save("/srv/shared/report.xlsx", undefined, { followSymlinks: false });
~~~~

암호화 저장에서도 같은 정책을 지원합니다. Rust에서는
`save_with_password_with_symlink_policy`를, Node.js에서는 `saveWithPassword`와
`saveWithPasswordSync`의 `options` 인수에 `followSymlinks`를 전달하세요.

### `Workbook::open_from_buffer(data)` / `Workbook.openBuffer(data)`

파일 경로 대신 메모리 내 바이트 버퍼에서 워크북을 엽니다. 업로드된 파일이나
네트워크로 수신한 데이터를 처리할 때 사용합니다.

**Rust:**

~~~~ rust
let data: Vec<u8> = std::fs::read("report.xlsx")?;
let wb = Workbook::open_from_buffer(&data)?;
~~~~

**TypeScript:**

~~~~ typescript
const data: Buffer = fs.readFileSync("report.xlsx");

// 비동기
const wb = await Workbook.openBuffer(data);

// 동기
const wb2 = Workbook.openBufferSync(data);
~~~~

> **참고(Node.js):** `Workbook.openBuffer(data)`는 비동기이며
> `Promise<Workbook>`을 반환합니다. 동기 실행이 필요하면
> `Workbook.openBufferSync(data)`를 사용하세요.

### `wb.save_to_buffer()` / `wb.writeBuffer(limits?)`

디스크에 쓰지 않고 워크북을 메모리 내 바이트 버퍼로 직렬화합니다. HTTP 응답으로
파일을 전송하거나 서비스 간 데이터를 전달할 때 사용합니다.

**Rust:**

~~~~ rust
let buf: Vec<u8> = wb.save_to_buffer()?;
// buf에 유효한 .xlsx 데이터가 담겨 있습니다
~~~~

**TypeScript:**

~~~~ typescript
// 비동기
const buf: Buffer = await wb.writeBuffer();

// 동기
const buf2: Buffer = wb.writeBufferSync();
~~~~

> **참고(Node.js):** `wb.writeBuffer(limits?)`는 비동기이며 `Promise<Buffer>`를
> 반환합니다. 동기 실행이 필요하면 `wb.writeBufferSync(limits?)`를 사용하세요.

### `wb.sheet_names()` / `wb.sheetNames`

워크북에 포함된 모든 시트의 이름을 워크북 순서대로 반환합니다. 차트, 대화 상자,
매크로 시트도 포함되지만 내용을 읽거나 편집할 수는 없습니다.
[시트 관리](./sheet.md#차트-대화-상자-매크로-시트)를 참고하세요.

**Rust:**

~~~~ rust
let names: Vec<&str> = wb.sheet_names();
~~~~

**TypeScript:**

~~~~ typescript
const names: string[] = wb.sheetNames;
~~~~

> **참고(TypeScript):** `sheetNames`는 메서드가 아니라 읽기 전용 getter
> 프로퍼티입니다.

### `wb.format()` / `wb.format`

감지되거나 지정된 워크북 형식을 반환합니다. 이 형식은 저장 시
`xl/workbook.xml`에 기록되는 OOXML 콘텐츠 타입을 결정하며, 파일에서 연 경우에는
패키지의 콘텐츠 타입에서 자동으로 감지됩니다. TypeScript의 `wb.getFormat()`도
같은 값을 반환합니다.

**Rust:**

~~~~ rust
use sheetkit::{Workbook, WorkbookFormat};

let wb = Workbook::open("report.xlsm")?;
let fmt: WorkbookFormat = wb.format();
assert_eq!(fmt, WorkbookFormat::Xlsm);
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("report.xlsm");
const fmt: WorkbookFormat = wb.format; // "xlsm"
~~~~

### `wb.set_format(format)` / `wb.format = ...`

워크북 형식을 명시적으로 지정합니다. 자동 감지된 형식을 덮어쓰고 저장 시
출력되는 콘텐츠 타입을 제어합니다. TypeScript에서는
[`WorkbookFormat`](#workbookformat) 표의 이름을 대소문자 구분 없이 받으며, 그
밖의 값에는 오류를 던집니다.

**Rust:**

~~~~ rust
use sheetkit::{Workbook, WorkbookFormat};

let mut wb = Workbook::new();
wb.set_format(WorkbookFormat::Xlsm);
wb.save("macros.xlsm")?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = new Workbook();
wb.format = "xlsm";
await wb.save("macros.xlsm");
~~~~

### `wb.date_system()` / `wb.dateSystem`

워크북의 날짜 체계를 반환합니다. 1904-01-01부터 날짜를 세는 파일은
`DateSystem::V1904` / `"1904"`, 그 밖의 모든 파일은 `DateSystem::V1900` /
`"1900"`입니다. API가 반환하고 받는 날짜 값은 두 체계 모두에서 1900
시리얼입니다. [1904 날짜 체계](./cell.md#_1904-날짜-체계)를 참고하세요. 파일의
날짜 체계는 변경할 수 없습니다.

**Rust:**

~~~~ rust
use sheetkit::{DateSystem, Workbook};

let wb = Workbook::new();
assert_eq!(wb.date_system(), DateSystem::V1900);
~~~~

**TypeScript:**

~~~~ typescript
const wb = new Workbook();
console.log(wb.dateSystem); // "1900"
~~~~

### `wb.trust()` / `wb.trust`

워크북의 신뢰 수준을 반환합니다. `OpenOptions`에서 달리 지정하지 않으면 연
파일은 `untrusted`이고, `Workbook::new()` / `new Workbook()`으로 만든 워크북은
`trusted`입니다. 신뢰 수준은 모든 작업의 기본 제한을 결정합니다.
[신뢰 수준](../guide/trust-levels.md)을 참고하세요.

**Rust:**

~~~~ rust
use sheetkit::{OpenOptions, Trust, Workbook};

let wb = Workbook::open_with_options("report.xlsx", &OpenOptions::new().trust(Trust::Trusted))?;
assert_eq!(wb.trust(), Trust::Trusted);
assert_eq!(Workbook::new().trust(), Trust::Trusted);
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("report.xlsx", { trust: "trusted" });
wb.trust; // "trusted"
new Workbook().trust; // "trusted"
~~~~

> **참고(TypeScript):** `trust`는 `TrustLevel`(`'trusted' | 'untrusted'`)
> 타입의 읽기 전용 getter입니다. 수준을 변경하려면 `setTrust`를 사용하세요.

### `wb.set_trust(level)` / `wb.setTrust(level)`

신뢰 수준을 올립니다. 이후 시작하는 작업(지연 로드되는 시트와 보조 파트
포함)에는 새 수준의 제한이 적용됩니다. 열 때 명시적으로 지정한 제한은 그대로
유지되며, 열기 시 이미 완료된 검사는 바뀌지 않습니다. 현재와 같은 수준을
지정하면 아무 동작도 하지 않습니다.

신뢰 수준을 낮추려고 하면
`workbook trust cannot be lowered from trusted to untrusted` 오류(Rust:
`Error::InvalidArgument`, Node.js: `invalid argument:`로 시작하는 오류)가
발생하고 워크북은 변경되지 않습니다. Node.js에서는 `'trusted'`나
`'untrusted'`가 아닌 값을 전달하거나 비동기 저장이 진행 중일 때 호출해도 오류가
발생합니다.

**Rust:**

~~~~ rust
use sheetkit::{Trust, Workbook};

let mut wb = Workbook::open("upload.xlsx")?;
wb.set_trust(Trust::Trusted)?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("upload.xlsx");
wb.setTrust("trusted");
~~~~

### 기본 제한 (Rust)

별도 제한을 받지 않는 메서드가 사용하는 기본 제한을 워크북 신뢰 수준에 맞게
반환합니다. Rust에서는 구조체 갱신 문법으로 일부 필드만 바꿔 시작점으로 사용할
수 있습니다. Node.js에서는 작업별로 전달한 제한 객체에서 생략한 필드를 이
기본값으로 채웁니다.

다음 표는 각 도우미 메서드, 반환 타입, 사용하는 작업을 정리한 것입니다.

| 메서드                       | 반환 타입         | 사용하는 작업                                          |
| ---------------------------- | ----------------- | ------------------------------------------------------ |
| `default_open_limits()`      | `OpenLimits`      | 열기 이후 지연 로드되는 파트                           |
| `default_crypt_limits()`     | `CryptLimits`     | 암호화 저장(`encryption` feature 필요)                 |
| `default_vba_limits()`       | `VbaLimits`       | `get_vba_modules`                                      |
| `default_save_limits()`      | `SaveLimits`      | 제한을 받지 않는 저장                                  |
| `default_stream_limits()`    | `StreamLimits`    | 제한 없이 생성한 `StreamWriter`                        |
| `default_traversal_limits()` | `TraversalLimits` | 제한 없이 실행하는 순회(`get_rows`, 원시 버퍼, 렌더링) |
| `default_formula_limits()`   | `FormulaLimits`   | 제한 없이 실행하는 수식 파싱, 편집, 계산               |

다음 Rust 예제는 나머지 저장 제한은 워크북 기본값을 유지한 채 `output_bytes`만
재정의합니다.

**Rust:**

~~~~ rust
use sheetkit::SaveLimits;

let limits = SaveLimits {
    output_bytes: 256 * 1024 * 1024,
    ..wb.default_save_limits()
};
wb.save_with_limits("output.xlsx", limits)?;
~~~~

### `WorkbookFormat`

다음 표는 Rust와 TypeScript에서 지원하는 OOXML 워크북 형식을 정리한 것입니다.

| Rust                   | TypeScript | 확장자  | 설명                      |
| ---------------------- | ---------- | ------- | ------------------------- |
| `WorkbookFormat::Xlsx` | `"xlsx"`   | `.xlsx` | 표준 스프레드시트(기본값) |
| `WorkbookFormat::Xlsm` | `"xlsm"`   | `.xlsm` | 매크로 사용 스프레드시트  |
| `WorkbookFormat::Xltx` | `"xltx"`   | `.xltx` | 템플릿                    |
| `WorkbookFormat::Xltm` | `"xltm"`   | `.xltm` | 매크로 사용 템플릿        |
| `WorkbookFormat::Xlam` | `"xlam"`   | `.xlam` | 매크로 사용 추가 기능     |

### 확장자 기반 저장

파일 경로로 저장할 때는 파일 확장자에서 대상 형식을 자동으로 추론합니다.
인식되는 확장자(`.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlam`)가 있으면 쓰기 전에
워크북 형식을 업데이트하며, 인식되지 않는 확장자는 오류가 발생합니다.

**Rust:**

~~~~ rust
let wb = Workbook::new();
// ".xlsm" 확장자에서 형식이 추론됩니다
wb.save("output.xlsm")?;
assert_eq!(wb.format(), WorkbookFormat::Xlsm);
~~~~

**TypeScript:**

~~~~ typescript
const wb = new Workbook();
await wb.save("output.xlsm"); // 형식이 자동으로 "xlsm"으로 설정됩니다
~~~~

`save_to_buffer()` / `writeBuffer()`로 버퍼에 저장할 때는 파일 확장자가
없으므로 현재 설정된 형식이 그대로 사용됩니다. 버퍼 저장 전에 `set_format()`
또는 `wb.format`으로 형식을 미리 지정하세요.

### VBA 보존

매크로 사용 워크북(`.xlsm`, `.xltm`)에는 VBA 프로젝트
바이너리(`xl/vbaProject.bin`)가 들어 있습니다. 이러한 파일을 열고 다시 저장하면
별도 API 호출 없이도 메모리 내 바이너리 데이터가 자동으로 보존되어 함께
저장됩니다.

**Rust:**

~~~~ rust
// 매크로 사용 파일을 열고 데이터를 수정한 뒤 저장하면 VBA 매크로가 보존됩니다
let mut wb = Workbook::open("with_macros.xlsm")?;
wb.set_cell_value("Sheet1", "A1", CellValue::String("Updated".into()))?;
wb.save("with_macros.xlsm")?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("with_macros.xlsm");
wb.setCellValue("Sheet1", "A1", "Updated");
await wb.save("with_macros.xlsm"); // VBA가 보존됩니다
~~~~

### `OpenOptions`

워크북을 열고 파싱하는 방식을 제어하는 옵션입니다. 모든 필드는 선택 사항이며,
표의 기본값은 `untrusted` 워크북 기준입니다. `trust`가 `'trusted'`이면 지정하지
않았거나 untrusted 기본값과 같은 제한은 모두 해제되지만, `maxUnzipSize`와
`maxZipEntries`는 지정한 값이 항상 그대로 적용되고
`compressionRatioFloorBytes`도 값을 유지합니다.
[신뢰 수준](../guide/trust-levels.md)을 참고하세요.

Rust에서는 각 `limits.*` 필드에 대응하는 `OpenOptions` 빌더
메서드(`OpenOptions::trust`, `OpenOptions::max_entry_declared_bytes`,
`OpenOptions::max_parsed_element_bytes` 등)도 제공합니다.

| 필드 (Rust / TS)                                                      | Rust 타입             | TS 타입                          | 기본값        | 설명                                                                                                                                      |
| --------------------------------------------------------------------- | --------------------- | -------------------------------- | ------------- | ----------------------------------------------------------------------------------------------------------------------------------------- |
| `trust`                                                               | `Trust`               | `'trusted' \| 'untrusted'?`      | `'untrusted'` | 연 워크북의 신뢰 수준                                                                                                                     |
| `read_mode` / `readMode`                                              | `ReadMode`            | `'lazy' \| 'eager' \| 'stream'?` | `'lazy'`      | 열기 시 파일 파싱 범위 제어                                                                                                               |
| `aux_parts` / `auxParts`                                              | `AuxParts`            | `'deferred' \| 'eager'?`         | `'deferred'`  | 보조 파트(메모, 차트, 이미지)의 파싱 시점 제어                                                                                            |
| `sheet_rows` / `sheetRows`                                            | `Option<u32>`         | `number?`                        | 행 제한 없음  | 시트당 읽을 최대 행 수(생략해도 유한한 열기 제한은 적용됨). 시트를 변경할 수 있는 첫 작업에서 모든 행을 로드함(아래 참고)                 |
| `sheets`                                                              | `Option<Vec<String>>` | `string[]?`                      | 전체          | 이 목록에 있는 시트만 파싱(나머지 시트는 빈 상태로 유지됨)                                                                                |
| `max_unzip_size` / `maxUnzipSize`                                     | `Option<u64>`         | `number?`                        | 512 MiB       | 선언된 전체 ZIP 크기와 실제 크기 합계 제한의 호환성 재정의                                                                                |
| `max_zip_entries` / `maxZipEntries`                                   | `Option<usize>`       | `number?`                        | 4,096         | ZIP 아카이브 최대 엔트리 수(엔트리당 중앙 디렉터리 1 KiB 상한)                                                                            |
| `limits`                                                              | `OpenLimits`          | 해당 없음                        | 유한한 기본값 | Rust 전용. 입력, 엔트리, XML, 압축률, 보관 바이트, 파싱 요소의 개별 제한                                                                  |
| `limits.outer_input_bytes` / `maxOuterInputBytes`                     | `u64`                 | `number?`                        | 128 MiB       | 바깥쪽 ZIP 또는 암호화 컨테이너에서 허용하는 바이트 수                                                                                    |
| `limits.entry_declared_bytes` / `maxEntryDeclaredBytes`               | `u64`                 | `number?`                        | 256 MiB       | 단일 아카이브 엔트리가 선언할 수 있는 크기(untrusted 상한 1 GiB)                                                                          |
| `limits.entry_actual_bytes` / `maxEntryActualBytes`                   | `u64`                 | `number?`                        | 256 MiB       | 단일 아카이브 엔트리에서 실제로 읽는 바이트 수(untrusted 상한 1 GiB)                                                                      |
| `limits.aggregate_declared_bytes` / `maxAggregateDeclaredBytes`       | `u64`                 | `number?`                        | 512 MiB       | 모든 엔트리가 선언한 크기 합계(untrusted 상한 4 GiB, `maxUnzipSize` 우선)                                                                 |
| `limits.aggregate_actual_bytes` / `maxAggregateActualBytes`           | `u64`                 | `number?`                        | 512 MiB       | 모든 엔트리에서 실제로 읽는 바이트 합계(untrusted 상한 4 GiB, `maxUnzipSize` 우선)                                                        |
| `limits.compression_ratio` / `maxCompressionRatio`                    | `u64`                 | `number?`                        | 100           | 기준 크기 초과 엔트리의 최대 압축 해제 비율(untrusted 상한 1,000)                                                                         |
| `limits.compression_ratio_floor_bytes` / `compressionRatioFloorBytes` | `u64`                 | `number?`                        | 8 MiB         | 압축 비율 검사를 건너뛰는 압축 해제 크기 기준(`0`이면 전체 검사, untrusted 상한 1 GiB)                                                    |
| `limits.retained_package_bytes` / `maxRetainedPackageBytes`           | `u64`                 | `number?`                        | 512 MiB       | 연 워크북이 보관하는 원본 패키지 바이트 수(untrusted 상한 2 GiB)                                                                          |
| `limits.xml_bytes` / `maxXmlPartBytes`                                | `u64`                 | `number?`                        | 256 MiB       | 단일 XML 파트에서 읽는 바이트 수(지연 로드 파트 포함)                                                                                     |
| `limits.parsed_element_bytes` / `maxParsedElementBytes`               | `u64`                 | `number?`                        | 1 GiB         | 열기 또는 지연 시트 로드 중 XML에서 파싱해 보관하는 목록 요소의 고정 크기                                                                 |
| `date_interpretation` / `dateInterpretation`                          | `DateInterpretation`  | `'cellType' \| 'numFmt'?`        | `'numFmt'`    | 날짜 서식이 적용된 숫자 셀의 해석 방식                                                                                                    |
| `require_authenticated_encryption` / `requireAuthenticatedEncryption` | `bool`                | `boolean?`                       | `false`       | 무결성 검사가 없는 Standard Encryption 파일 거부(Rust `encryption` feature). [파일 암호화](./security-and-protection.md#파일-암호화) 참고 |

`sheet_rows` / `sheetRows`는 읽기만 제한합니다. 시트를 변경할 수 있는 작업은
먼저 시트 전체를 로드하므로, 저장할 때 모든 행이 유지되고 이후 그 시트를 읽으면
모든 행이 반환됩니다. `calculate_all`, `copy_sheet`, 다른 시트에서 참조하는
시트의 이름 변경이나 삭제도 시트 전체를 로드하고, `add_pivot_table`은 원본 시트
전체를 로드합니다. 이런 워크북에서 행이나 열을 삽입, 삭제, 복제하면
`InvalidArgument`를 반환합니다.

`limits.parsed_element_bytes` / `maxParsedElementBytes`와
`compressionRatioFloorBytes`의 세부 동작은 다음과 같습니다.

 -  `parsed_element_bytes`는 공유 문자열과 run, 스타일 레코드,
    관계(relationships) 등 보관되는 목록 요소의 고정 구조체 크기를 합산하며, 이
    요소들의 힙 할당 데이터와 할당 오버헤드, 워크시트 행과 셀은 포함하지
    않습니다. 확장 목록처럼 모델 없이 보관하는 XML도 합산합니다. 요소, 속성,
    텍스트마다 48바이트에 이름과 텍스트의 길이를 더하며, 바깥 요소에서 복사한
    네임스페이스 선언도 포함합니다.
 -  `untrusted`에서는 1바이트부터 4 GiB까지 지정할 수 있습니다. `trusted`에서는
    생략하거나 1 GiB를 지정하면 제한이 해제되며, 그 밖의 양의 값(Node.js에서는
    양의 안전한 정수)을 지정하면 4 GiB를 넘더라도 그대로 적용됩니다.
 -  `parsed_element_bytes`를 초과하면 `xml` 범주의 `retained_bytes` 리소스 제한
    오류가 발생합니다.
 -  `compression_ratio_floor_bytes`는 `trusted` 워크북에서 압축 비율을 명시하지
    않으면 영향을 주지 않으며, 비어 있지 않은데 압축 크기가 0인 엔트리는 항상
    거부됩니다.

#### `ReadMode`

다음 표는 워크북을 열 때 사용할 수 있는 읽기 모드를 설명합니다.

| 값         | 설명                                                                                                                                                       |
| ---------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `'lazy'`   | ZIP 인덱스와 메타데이터만 파싱하고 시트 XML은 첫 접근 시 파싱(기본값)                                                                                      |
| `'eager'`  | 열기 시 모든 시트와 보조 파트를 즉시 파싱                                                                                                                  |
| `'stream'` | 현재 Rust 구현에서는 `'lazy'`와 같은 열기 경로로 동작(시트 XML 지연 파싱 및 보조 파트 즉시 파싱 생략). 순방향 스트리밍에는 `openSheetReader()`와 함께 사용 |

#### `AuxParts`

다음 표는 메모, 차트, 이미지 같은 보조 파트의 파싱 시점 옵션을 설명합니다.

| 값           | 설명                              |
| ------------ | --------------------------------- |
| `'deferred'` | 첫 접근 시 보조 파트 로드(기본값) |
| `'eager'`    | 열기 시 모든 보조 파트 즉시 파싱  |

#### `DateInterpretation`

OOXML은 날짜를 `t="n"` 숫자 셀과 날짜 숫자 서식의 조합으로 저장하므로 셀 타입
속성만으로는 날짜 여부를 판별할 수 없습니다. 모든 읽기 경로(`get_cell_value`,
`get_rows` / `get_cols`, 스트리밍 리더)는 이 옵션을 동일하게 따릅니다.

| 값           | 설명                                                                                                                                                                                |
| ------------ | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `'numFmt'`   | 기본값. 스타일이 기본 제공 날짜 서식(ID 14–22, 45–47)이나 날짜·시간 토큰(`y`, `m`, `d`, `h`, `s`)이 있는 사용자 정의 서식을 참조하는 `t="n"` 셀을 날짜 셀로 승격(Excel 동작과 일치) |
| `'cellType'` | 스펙 엄격 모드. `t="d"` 셀만 날짜로 처리하고 `t="n"` 셀은 서식과 무관하게 숫자로 유지. 원본 셀 타입(`t` 속성)을 기준으로 값을 해석해야 할 때 선택                                   |

다음 예제는 Rust와 TypeScript에서 `cellType` 해석 모드를 지정하는 방법을 보여
줍니다.

**Rust:**

~~~~ rust
use sheetkit::{DateInterpretation, OpenOptions, Workbook};

// 스펙 엄격 해석 선택(기본값은 NumFmt)
let opts = OpenOptions::new().date_interpretation(DateInterpretation::CellType);
let wb = Workbook::open_with_options("strict.xlsx", &opts)?;
~~~~

**TypeScript:**

~~~~ typescript
// 기본 동작은 Excel이 저장한 날짜 셀을 날짜로 승격합니다
const wb = await Workbook.open("excel_report.xlsx");

// 스펙 엄격 해석 선택
const strict = await Workbook.open("strict.xlsx", {
  dateInterpretation: "cellType",
});
~~~~

### `Workbook::open_with_options(path, options)` / `Workbook.open(path, options?)`

사용자 지정 파싱 옵션으로 `.xlsx` 파일을 엽니다. 기본 옵션을 사용하면
`Workbook::open`과 동일하게 동작합니다.

**Rust:**

~~~~ rust
use sheetkit::{OpenOptions, Workbook};

// "Sales" 시트의 처음 100행만 읽기
let opts = OpenOptions::new()
    .sheet_rows(100)
    .sheets(vec!["Sales".to_string()]);
let wb = Workbook::open_with_options("report.xlsx", &opts)?;
~~~~

**TypeScript:**

~~~~ typescript
// "Sales" 시트의 처음 100행만 읽기
const wb = await Workbook.open("report.xlsx", {
  sheetRows: 100,
  sheets: ["Sales"],
});

// ZIP 안전 제한 설정
const wb2 = await Workbook.open("untrusted.xlsx", {
  maxUnzipSize: 500_000_000, // 500 MB
  maxZipEntries: 5000,
});
~~~~

> **참고(Node.js):** 동기 실행이 필요하면 `Workbook.openSync(path, options?)`를
> 사용하세요.

### `Workbook::open_from_buffer_with_options(data, options)` / `Workbook.openBuffer(data, options?)`

메모리 내 버퍼에서 사용자 지정 파싱 옵션으로 워크북을 엽니다.

**Rust:**

~~~~ rust
use sheetkit::{OpenOptions, Workbook};

let data = std::fs::read("report.xlsx")?;
let opts = OpenOptions::new().sheet_rows(50);
let wb = Workbook::open_from_buffer_with_options(&data, &opts)?;
~~~~

**TypeScript:**

~~~~ typescript
const data = fs.readFileSync("report.xlsx");
const wb = await Workbook.openBuffer(data, { sheetRows: 50 });
~~~~

> **참고(Node.js):** 모든 열기 메서드에서 `options` 매개변수는 선택 사항입니다.
> 동기 실행이 필요하면 `Workbook.openBufferSync(data, options?)`를 사용하세요.

### `wb.openSheetReader(sheet, opts?)` (TypeScript 전용, 비동기)

지정한 시트에 대한 순방향 전용 스트리밍 리더를 엽니다. 전체 시트를 메모리에
로드하지 않고 배치 단위로 행을 읽으며, 대용량 워크북에서는
`readMode: "stream"`과 함께 사용하는 것이 좋습니다.

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("large.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Sheet1", { batchSize: 500 });

// JsRowData[] 배치를 순회하는 비동기 반복자
for await (const batch of reader) {
  for (const row of batch) {
    console.log(row);
  }
}
~~~~

다음 표는 `openSheetReader`에 전달할 수 있는 옵션을 정리한 것입니다.

| 필드        | 타입      | 기본값 | 설명         |
| ----------- | --------- | ------ | ------------ |
| `batchSize` | `number?` | `1000` | 배치당 행 수 |

**반환값:** `Promise<SheetStreamReader>`

### `wb.open_sheet_reader(sheet)` / `wb.open_sheet_reader_owned(sheet)` (Rust 전용)

Rust에서 순방향 전용 스트리밍 리더를 엽니다. 리더의 수명을 `wb`에 묶을 수 있는
경우에는 `open_sheet_reader`를, FFI처럼 독립적인 소유 객체가 필요한 경우에는
`open_sheet_reader_owned`를 사용하세요.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::open("large.xlsx")?;

// 빌린 리더(`wb` 수명에 종속)
let reader = wb.open_sheet_reader("Sheet1")?;

// 소유한 리더(FFI 친화적, `wb` 수명과 무관)
let owned_reader = wb.open_sheet_reader_owned("Sheet1")?;
~~~~

스트리밍 리더는 다른 읽기 API와 동일한 워크시트 XML 규칙을 적용합니다.

 -  `sheetData`의 직계 자식인 행만 반환하며 루트 요소 뒤의 내용은 무시합니다.
 -  루트 요소가 닫히기 전에 끝나는 워크시트 XML, 잘못되었거나 중복된 속성, 표준
    형식(`A1` 등)이 아닌 셀 참조, 다른 행을 가리키는 셀 참조를 만나면 오류가
    발생합니다.
 -  셀 값은 [저장된 값을 읽는 규칙](./cell.md#저장된-값-읽기-규칙)을 따릅니다.

### `SheetStreamReader`

`wb.openSheetReader()`로 생성되는 워크시트 데이터용 순방향 전용 스트리밍
리더입니다.

다음 표는 `SheetStreamReader`의 메서드를 정리한 것입니다.

| 메서드                     | 반환 타입                      | 설명                                       |
| -------------------------- | ------------------------------ | ------------------------------------------ |
| `next(batchSize?)`         | `Promise<JsRowData[] \| null>` | 다음 배치 읽기(끝나면 `null` 반환)         |
| `close()`                  | `Promise<void>`                | 리소스 해제(`for await` 종료 시 자동 호출) |
| `[Symbol.asyncIterator]()` | `AsyncGenerator<JsRowData[]>`  | 행 배치를 반환하는 비동기 반복자           |

### `wb.getRowsBufferV2(sheet, options?)` (TypeScript 전용)

시트의 셀 데이터를 인라인 문자열이 포함된 희소 v2 바이너리 버퍼로 직렬화합니다.
v1 형식(`getRowsBuffer`)과 달리 전역 문자열 테이블을 없애 행 단위로 점진적인
디코딩이 가능합니다. `options.limits`는 `getRows`와 동일하게 순회 한도를
제한합니다.

기본값에서는 모든 문자열을 인라인으로 기록하며 헤더 버전은 2(SheetKit 1.0
형식)입니다. `stringReferences: true`를 지정하면 여러 셀이 공유하는 문자열을 첫
번째 셀에 한 번만 저장하고, 이후 셀에는 그 셀을 가리키는 4바이트 참조(셀 타입
`0x08`)를 기록합니다.

문자열 참조가 포함된 버퍼의 헤더 버전은 3이며, 반복 문자열이 없으면 버전 2를
유지합니다. `SheetData`, 내장 디코더, `setSheetDataBuffer`는 두 버전을 모두
읽으며, 사용자 정의 디코더는 셀 타입 `0x08`을 처리하거나 버전 3을 거부해야
합니다(SheetKit 1.0 디코더는 버전 3을 거부합니다). 내장 읽기 API(`getRows`,
`getRowsRaw`, `getRowsIterator`, `toJSON`, `toCSV`, `toHTML`)는 내부적으로 항상
문자열 참조를 사용하며, v1 버퍼(`getRowsBuffer`)는 이 옵션을 무시합니다.

**TypeScript:**

~~~~ typescript
const bufV2 = wb.getRowsBufferV2("Sheet1");
const bufV3 = wb.getRowsBufferV2("Sheet1", { stringReferences: true });
~~~~

Rust에서는
`sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2_with_options`에
`TraversalOptions::default().with_string_references(true)`를 전달하세요.

바이너리 레이아웃 명세는 [아키텍처](../architecture.md#인라인-문자열-형식-v2)와
[스트리밍 및 대량 전송](./streaming-and-transfer.md)을 참고하세요.

**반환값:** `Buffer` (`Bytes`)

### `wb.set_sheet_data_buffer(sheet, buf, start_cell)` / `wb.setSheetDataBuffer(sheet, buf, startCell?)`

원시 전송 버퍼(`raw_transfer` v1 또는 `raw_transfer_v2` v2/v3 형식)를 디코딩해
`sheet`에 기록하며, 버퍼의 첫 셀을 `start_cell`(Rust에서는 필수,
TypeScript에서는 선택 사항이며 기본값 `"A1"`)에 배치합니다. 디코딩에는 워크북의
순회 제한과 수식 제한이 적용되므로 `trusted` 워크북은 untrusted 기본값보다 큰
버퍼도 처리할 수 있습니다. 오류가 발생하면 대상 시트는 변경되지 않습니다. 버퍼
전송 워크플로는 [스트리밍 및 대량 전송](./streaming-and-transfer.md)을
참고하세요.

**Rust:**

~~~~ rust
let buf = std::fs::read("rows.bin")?; // written with getRowsBufferV2()
wb.set_sheet_data_buffer("Sheet1", &buf, "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setSheetDataBuffer("Sheet1", buf, "A1");
~~~~
