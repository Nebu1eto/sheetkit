# 신뢰 수준

SheetKit 1.1부터 모든 워크북에는 신뢰 수준이 있습니다. SheetKit은 출처를 알 수 없는 파일을 크기, 개수, 작업량에 유한한 제한을 두고 열어, 악의적인 파일이 메모리나 CPU를 고갈시키지 못하게 합니다. 직접 만들었거나 믿을 수 있는 곳에서 받은 파일은 이 제한을 넘어도 정상일 수 있습니다. 신뢰 수준은 워크북의 출처를 얼마나 믿는지 나타내며, 입력 크기, 압축 해제 크기, 셀 수, 출력 크기, 수식 작업량 같은 수량 제한의 기본값을 정합니다.

- `untrusted`(신뢰하지 않음): SheetKit의 유한한 기본 제한을 모두 적용합니다. 연 파일의 기본값입니다.
- `trusted`(신뢰됨): SheetKit의 수량 제한을 해제합니다. Excel 사양 제한, 구조 검사와 안전 검사, stack을 보호하는 깊이 제한, 명시적으로 지정한 제한만 남으며, 메모리와 시간은 시스템이 허용하는 만큼 사용합니다. 새로 만든 워크북의 기본값입니다.

직접 만들었거나 사내 시스템이 생성한 파일처럼 신뢰할 수 있는 출처의 파일이 기본 제한에 걸리면 `trusted`로 여세요. 사용자가 업로드한 파일처럼 출처를 믿을 수 없는 파일은 기본값 그대로 여세요.

## 기본값

| 워크북 | 신뢰 수준 |
| --- | --- |
| `Workbook::open*` / `Workbook.open*`로 연 파일 | `untrusted`. 열기 옵션 `trust`로 바꿀 수 있습니다 |
| `Workbook::new()` / `new Workbook()` | `trusted` |
| CLI | `untrusted`. `--trusted`를 지정하면 `trusted`입니다 |

새 워크북이 `trusted`라는 것은 애플리케이션이 넣는 데이터를 신뢰한다는 뜻입니다. 외부에서 받은 데이터로 새 워크북을 채우고 저장하거나 계산한다면, 그 작업에 [명시적 제한](#명시적-제한)을 지정하세요. `fromJSON`의 `limits`는 신뢰 수준과 관계없이 같은 기본값을 사용합니다.

## 신뢰 수준 지정하기

**Rust:**

```rust
use sheetkit::{OpenOptions, Trust, Workbook};

let opts = OpenOptions::new().trust(Trust::Trusted);
let wb = Workbook::open_with_options("internal-report.xlsx", &opts)?;
assert_eq!(wb.trust(), Trust::Trusted);
```

`OpenOptions::trust`는 `OpenOptions`를 받는 모든 열기 함수(`open_with_options`, `open_from_buffer_with_options`, `open_with_password_with_options`, `open_from_buffer_with_password_with_options`)에 적용됩니다. `Trust`는 `"trusted"`와 `"untrusted"`를 `FromStr`로 파싱하고 `Display`로 출력합니다. 다른 문자열은 `Error::InvalidArgument`(`trust must be trusted or untrusted`)가 됩니다.

**TypeScript:**

```typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("internal-report.xlsx", { trust: "trusted" });
wb.trust; // 'trusted'
```

`trust` 옵션은 `open`, `openSync`, `openBuffer`, `openBufferSync`, `openWithPassword`, `openWithPasswordSync`, `openBufferWithPassword`, `openBufferWithPasswordSync`에서 모두 받습니다. `'trusted'`나 `'untrusted'`가 아닌 값은 `invalid argument: trust must be trusted or untrusted` 오류를 던집니다.

**CLI:**

```bash
sheetkit --trusted convert internal-report.xlsx -f csv -o report.csv
```

자세한 내용은 [CLI 도구](./cli.md#신뢰할-수-있는-파일-열기)에 있습니다.

## trusted가 해제하는 제한

다음 표는 제한을 지정하지 않았을 때 두 신뢰 수준이 사용하는 값입니다. "제한 없음"은 SheetKit이 그 수량을 세지 않는다는 뜻이며, [실행 환경의 한계](#trusted에서도-남는-실행-환경의-한계)는 그대로 남습니다.

| 분류 | 제한 | untrusted 기본값 | trusted |
| --- | --- | --- | --- |
| 열기 | 바깥쪽 입력(`maxOuterInputBytes`) | 128 MiB | 제한 없음 |
| 열기 | ZIP entry 수(`maxZipEntries`)와 central directory 크기 | 4,096개, 4 MiB | 제한 없음 |
| 열기 | entry 하나의 선언 크기와 실제 크기 | 256 MiB | 제한 없음 |
| 열기 | 모든 entry의 선언 크기 합계와 실제 크기 합계 | 512 MiB | 제한 없음 |
| 열기 | 압축 비율(`maxCompressionRatio`) | 100 | 제한 없음 |
| 열기 | XML part 하나(`maxXmlPartBytes`) | 256 MiB | 제한 없음 |
| 열기 | 보관하는 package 바이트(`maxRetainedPackageBytes`) | 512 MiB | 제한 없음 |
| 열기 | 파싱한 XML 요소(`maxParsedElementBytes`) | 1 GiB | 제한 없음 |
| 열기 | 건너뛴 XML 이벤트 한도 | 범위마다 4,194,304개 | 제한 없음 |
| 암호화 | `CryptLimits`: 컨테이너 입력 / stream 수 / stream 바이트 / 암호화된 package | 128 MiB / 256개 / 선언 512 MiB, 읽기 128 MiB / 128 MiB | 제한 없음 |
| 암호화 | `CryptLimits`: 키 유도 반복 횟수 | 한 번에 1,000,000회, 합계 3,000,000회 | 제한 없음 |
| VBA | `VbaLimits`의 13개 필드 | 유한한 기본값(입력 64 MiB 등) | 제한 없음 |
| 저장 | `SaveLimits`: 출력 / XML part / 행 / 셀 | 512 MiB / 128 MiB / 10,000,000 / 10,000,000 | 제한 없음 |
| 스트림 쓰기 | `StreamLimits`: 셀 / 행 XML / 출력 / 설정 개수 / 설정 바이트 | 10,000,000 / 16 MiB / 512 MiB / 100,000 / 16 MiB | 제한 없음 |
| 스트림 쓰기 | `StreamLimits`: 행 수 | 1,048,576 | 1,048,576(Excel 행 수) |
| 순회와 출력 | `TraversalLimits`: 셀 수 / 출력 바이트 | 10,000,000 / 512 MiB | 제한 없음 |
| 순회와 출력 | `TraversalLimits`: 행 수 / 열 수 | 1,048,576 / 16,384 | 같음(Excel 크기) |
| 순회와 출력 | CSV 출력(Node.js `toCSV`·CLI `convert` 기본값; Rust `serialize_csv`·`serialize_csv_with_policy`는 기존 64 MiB 상한 유지, 명시적 한도는 `serialize_csv_with_limit` 사용) / Node.js HTML 출력 / SVG 출력 | 64 MiB / 512 MiB / 64 MiB | 제한 없음(기본값) |
| 순회와 출력 | 반복 데이터를 복사하는 getter(그림, 메모, 스레드 댓글, 조건부 서식) | 호출당 256 MiB | 제한 없음 |
| 순회와 출력 | `addStyle`, `setConditionalFormat`이 검사하는 스타일 테이블 | 130,860개 | 제한 없음 |
| 순회와 출력 | Node.js `SheetData`의 위치 배열 | 10,000,000과 값이 있는 셀 수의 4배 중 큰 값 | 제한 없음 |
| 수식 | `per_formula_input_bytes` | 32,768 | 32,768 |
| 수식 | `per_formula_nesting_depth` / `per_formula_binary_chain_depth` | 64 / 512 | 128 / 4,096 |
| 수식 | `per_formula_tokens` / `per_formula_ast_nodes` | 16,384 / 16,384 | 65,536 / 32,768 |
| 수식 | `per_formula_read_bytes`, `per_formula_output_bytes`, 모든 `operation_*` 필드 | [수식 리소스 제한](../api-reference/advanced.md#수식-리소스-제한-formulalimits) 참고 | 제한 없음 |

압축 비율 하한(`compressionRatioFloorBytes`)은 두 수준 모두 8 MiB이며, trusted에서는 비율 제한이 없으므로 효과가 없습니다. 압축된 바이트가 없는데 내용이 있다고 선언한 entry는 trusted에서도 `archive entry declares {actual} bytes but holds no compressed data` ZIP 오류로 거부됩니다.

## 항상 유지되는 검사와 제한

신뢰 수준은 수량 제한만 바꿉니다. 다음 검사와 제한은 trusted에서도 그대로 적용됩니다.

- **구조와 안전 검사:** part 이름과 relationship 검사, ZIP 구조 검사(EOCD 검색 범위, 겹치는 entry, local header와 central directory의 일치, CRC와 선언 크기), 암호화 컨테이너의 CFB 검사와 Agile HMAC 검증, 저장 대상 검사(symbolic link 정책, 원자적 교체), XML escape와 저장 시 문자 필터, 쓰기 단계의 숫자, 참조, 이름 검사, 저장할 때의 스타일 ID 검사, Node.js 경계의 panic 처리
- **암호화 무결성:** Agile 파일은 내용을 파싱하기 전에 HMAC으로 검증합니다. `require_authenticated_encryption` / `requireAuthenticatedEncryption`을 켜면 Standard Encryption 파일은 계속 거부됩니다.
- **stack 깊이 제한:** table XML 깊이 128, 범위 안의 namespace 선언 128, 수식 중첩 128과 이항 연산자 연쇄 4,096(명시적 값의 상한이기도 합니다), 수식 평가 재귀 1,024(WebAssembly에서는 네이티브 재귀의 가중치 상한도 적용됩니다. [알려진 제한 사항](./known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다) 참고)
- **Excel 사양 제한:** 1,048,576행 × 16,384열, 셀 하나에 32,767자, 시트 이름 31자, 하이퍼링크 대상과 표시 텍스트 2,084자와 툴팁 255자, 셀 서식 65,430개. 스트림 writer의 행 수와 순회의 행 수, 열 수도 시트 크기로 유지됩니다.
- **숫자 서식:** 서식 코드가 4,096바이트보다 긴 값은 계속 `General`로 표시합니다.
- **수식 입력:** 수식 하나의 텍스트 기본값 32,768바이트. Excel은 수식 내용을 8,192자로 제한하며, 한 글자는 UTF-8로 최대 4바이트입니다. 더 긴 수식이 필요하면 `per_formula_input_bytes`를 명시적으로 지정하세요.
- **CLI 터미널 출력:** `read`와 `get`의 터미널 출력 64 MiB

행과 열 수, 셀 하나의 문자 수, 수식 길이(8,192자), 셀 서식 수는 Microsoft의 [Excel specifications and limits](https://support.microsoft.com/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3)에 나와 있습니다. SheetKit의 셀 서식 한도 65,430은 이 문서의 65,490보다 조금 낮습니다.

## 열고 나서 신뢰 수준 올리기

untrusted로 연 파일을 검사한 뒤 신뢰할 수 있다고 판단하면 신뢰 수준을 올릴 수 있습니다. 낮출 수는 없습니다.

```rust
use sheetkit::{Trust, Workbook};

let mut wb = Workbook::open("upload.xlsx")?;
// ... 시트 이름, 문서 속성 등을 확인합니다 ...
wb.set_trust(Trust::Trusted)?;
wb.calculate_all()?; // trusted 제한으로 계산합니다
```

```typescript
const wb = await Workbook.open("upload.xlsx");
// ... 시트 이름, 문서 속성 등을 확인합니다 ...
wb.setTrust("trusted");
wb.calculateAll();
```

- 같은 수준을 다시 지정하면 아무 일도 일어나지 않습니다.
- 낮추려고 하면 `invalid argument: workbook trust cannot be lowered from trusted to untrusted` 오류가 나고 워크북은 바뀌지 않습니다(Rust: `Error::InvalidArgument`).
- Node.js에서는 워크북을 비동기로 저장하는 동안 `setTrust`를 호출하면 오류가 납니다.
- 올린 뒤에 시작하는 모든 작업이 새 수준의 제한을 사용합니다. lazy 방식으로 나중에 읽는 시트와 보조 part, getter, 순회, CSV/HTML/SVG/JSON 출력, 수식 파싱과 계산, 저장(암호화 저장 포함), 새 스트림 writer, VBA 모듈 추출이 해당합니다.
- 열 때 명시적으로 지정한 열기 제한은 올린 뒤에도 유지됩니다.
- 열 때 이미 끝난 검사의 결과는 바뀌지 않습니다. 입력 크기, entry 수, 열 때 읽은 part의 크기와 압축 비율 같은 검사가 이에 해당합니다. untrusted로 열기에 실패한 파일은 신뢰 수준을 올려서 다시 시도할 수 없으므로 `trust: 'trusted'`로 다시 여세요.
- 이미 만든 스트림 reader와 스트림 writer는 만들 때의 제한을 유지합니다.

## 명시적 제한

명시적으로 지정한 제한은 신뢰 수준과 관계없이 그대로 적용됩니다. trusted 워크북에서도 한 작업만 낮은 제한으로 실행할 수 있습니다.

**상한:** untrusted 워크북은 각 제한의 상한(API 레퍼런스에 있습니다)을 넘는 명시적 값을 거부합니다. trusted 워크북에는 깊이 제한과 위에 나온 행 수, 열 수를 제외하면 상한이 없습니다.

**Rust:** `_with_limits` 메서드는 전달한 struct를 그대로 사용하고, 워크북의 신뢰 수준에 맞는 상한으로 검사합니다. `_with_limits`가 없는 메서드는 워크북의 기본 제한을 사용하며, 그 값은 `default_open_limits`, `default_crypt_limits`(`encryption` feature), `default_vba_limits`, `default_save_limits`, `default_stream_limits`, `default_traversal_limits`, `default_formula_limits`로 확인합니다. 필드 하나만 바꾸려면 워크북의 기본 제한에서 시작하세요.

```rust
use sheetkit::{FormulaLimits, SaveLimits};

let formula = FormulaLimits {
    operation_range_cells: 1 << 20,
    ..wb.default_formula_limits()
};
wb.calculate_all_with_limits(formula)?;

let save = SaveLimits {
    output_bytes: 256 * 1024 * 1024,
    ..wb.default_save_limits()
};
wb.save_with_limits("output.xlsx", save)?;
```

`SaveLimits::default()`, `FormulaLimits::secure_default()` 같은 생성자는 여전히 untrusted 기본값을 반환합니다. trusted 워크북에 이 값을 넘기면 untrusted 기본값을 명시적으로 지정한 것이 됩니다.

**TypeScript:** 작업마다 받는 제한 옵션(저장, 암호화, 스트림, VBA, 수식, 순회)은 일부 필드만 지정할 수 있으며, 지정하지 않은 필드는 워크북의 기본 제한을 따릅니다. `getRowsBuffer`, `getRowsBufferV2`, `getFormulaCells`도 워크북의 기본 제한에서 시작합니다.

```typescript
const wb = await Workbook.open("internal-report.xlsx", { trust: "trusted" });
wb.calculateAll({ operationRangeCells: 1_048_576 }); // 이 필드만 제한하고 나머지는 trusted 값을 씁니다
```

CSV 출력에서 Node.js `toCSV`와 CLI `convert`는 untrusted 워크북에서 64 MiB CSV 출력 한도를 기본값으로 사용하고, trusted 워크북에서는 기본 CSV 출력 한도를 두지 않습니다. Node.js `toCSV`는 trusted 워크북에서도 명시적으로 지정한 `maxOutputBytes`를 그대로 적용하며, untrusted 워크북에서는 명시적인 `maxOutputBytes`도 64 MiB로 제한합니다. Rust의 `serialize_csv`와 `serialize_csv_with_policy`는 기존 64 MiB 한도를 유지하며, 명시적 한도가 필요하면 `serialize_csv_with_limit(rows, policy, limit)`에 한도를 넘기세요(제한을 두지 않으려면 `u64::MAX`를 넘기세요).

**열기 제한:** 열기 옵션의 각 제한은 untrusted 기본값과 다른 값일 때만 명시적인 값으로 봅니다. trusted로 열면서 untrusted 기본값과 같은 값을 지정한 필드는 지정하지 않은 것처럼 해제됩니다. `maxZipEntries`/`max_zip_entries`와 `maxUnzipSize`/`max_unzip_size`는 값과 관계없이 항상 명시적인 값입니다.

## 제한 오류의 안내 문구

리소스 제한 오류가 untrusted 기본값 때문에 발생했고 trusted가 그 제한을 해제한다면, 오류 메시지 끝에 다음 문구가 붙습니다.

```text
; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
```

예를 들어 ZIP entry가 4,097개인 파일을 기본값으로 열면 다음 오류가 납니다.

```text
resource limit exceeded: operation=workbook_open category=archive dimension=entry_count limit=4096 observed=4097 stage=inspect; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
```

- 안내 문구는 오류가 만들어질 때 그 limit 값이 untrusted 기본값과 같은지로 정합니다. 명시적으로 untrusted 기본값과 같은 값을 지정한 제한에 대한 오류에도 이 안내가 붙습니다. 기본값과 다른 명시적 값으로 발생한 오류에는 붙지 않습니다.
- Excel 사양 제한(행, 열, 스트림 행 수)과 trusted에서도 유지되는 제한의 오류에는 붙지 않습니다.
- Rust에서는 `ResourceLimitError::suggests_trust()`로 확인합니다. Node.js의 `ResourceLimitError`에는 해당 필드가 없으므로 메시지로 확인하세요. Node.js가 직접 만드는 CSV, HTML, `SheetData` 위치 배열 오류에도 같은 규칙으로 문구가 붙습니다.
- 건너뛴 XML 이벤트 한도에 걸린 오류는 리소스 제한 오류가 아니라 XML 오류(`deserializer buffered 4194304 events, limit exceeded`)이며, 같은 문구가 붙습니다. 이 오류에는 `suggests_trust()`를 쓸 수 없습니다.

CLI는 `--trusted`로 다시 실행하면 해제되는 제한에 걸렸을 때 오류 다음 줄에 `hint: if the file comes from a trusted source, rerun with --trusted`를 출력합니다.

## trusted에서도 남는 실행 환경의 한계

trusted 워크북은 SheetKit이 세지 않는 대신 다음 한계에 걸릴 수 있습니다.

- 프로세스가 사용할 수 있는 메모리와 임시 디스크 공간
- Node.js의 문자열 최대 길이, 배열 최대 길이, `Buffer` 최대 크기. 넘으면 `RangeError`나 네이티브 오류가 발생합니다.
- 4 GiB offset을 쓰는 raw 행 버퍼 형식(`getRowsBuffer`, `getRowsBufferV2`와 Rust의 raw 전송 함수). 넘으면 `row buffer {what} exceeds the 4 GiB range of its format` 오류가 발생합니다.
- 키 유도 시간. 반복 횟수 제한이 없으므로 반복 횟수(spinCount)가 매우 큰 암호화 파일은 그만큼 오래 걸립니다.
- ZIP64. trusted 워크북을 저장할 때 4 GiB를 넘는 entry나 ZIP32 범위를 넘는 archive에는 ZIP64 필드를 씁니다. ZIP64를 지원하지 않는 도구는 이런 파일을 열지 못합니다. 2026-11-18에 Microsoft Excel 16.115 for Mac에서 이런 4.94 GB 파일이 열렸습니다. ZIP64가 필요 없는 파일은 이전과 똑같이 씁니다.

## 큰 암호화 파일

trusted 워크북은 암호화된 package가 4 GiB를 넘는 파일도 저장하고 다시 열 수 있습니다. 암호화와 복호화는 4 KiB 단위의 스트림으로 처리합니다.

- **저장:** 암호화하지 않은 package를 256 MiB까지는 메모리에, 그보다 크면 임시 파일에 씁니다. 그런 다음 package를 암호화해 대상 위치의 임시 파일에 쓰고, 완성된 컨테이너로 출력 제한을 검사한 뒤 대상 파일을 교체합니다. package 크기의 약 두 배만큼 임시 디스크 공간이 필요합니다.
- **열기:** 컨테이너를 제자리에서 읽으며 스트림으로 복호화합니다. 복호화한 package가 256 MiB보다 크면 메모리 대신 임시 파일에 보관하므로 package 크기만큼 임시 디스크 공간이 필요합니다. Agile 파일은 HMAC 검증이 끝나기 전에는 내용을 파싱하지 않습니다.
- **untrusted 워크북:** 이전과 같이 package를 메모리에서 처리하며, 기본 제한 128 MiB와 상한 2 GiB가 적용됩니다.
- **ZIP64:** 4 GiB를 넘는 part처럼 ZIP64가 필요한 entry와 archive에만 ZIP64 필드를 씁니다. ZIP64가 필요 없는 파일은 이전과 같이 ZIP32 형식으로 씁니다.

Standard Encryption 파일은 읽을 수만 있습니다. SheetKit은 항상 Agile Encryption으로 저장합니다. 2026-11-18에 Microsoft Excel 16.115 for Mac에서 SheetKit으로 저장한 4.94 GB의 암호화 워크북을 열었고, 첫 셀과 마지막 셀의 값이 저장한 값과 같았습니다. 다른 애플리케이션에서는 확인하지 않았습니다. 자세한 내용은 [알려진 제한 사항](./known-limitations.md#큰-암호화-워크북에는-임시-디스크-공간이-필요합니다)에 있습니다.
