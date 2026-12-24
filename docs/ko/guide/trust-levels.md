신뢰 수준
=========

SheetKit은 출처를 알 수 없는 파일을 열 때 크기, 개수, 작업량에 유한한 제한을
두어 악의적인 파일이 메모리나 CPU를 고갈시키지 않도록 보호합니다. 반면 직접
생성했거나 신뢰할 수 있는 시스템에서 받은 정상 파일은 이 제한을 넘을 수
있습니다. 모든 워크북은 신뢰 수준을 가지며, 이 값에 따라 적용할 제한 프로필이
결정됩니다.

 -  **`untrusted`**: SheetKit의 유한한 기본 수량 제한을 모두 적용합니다. 파일을
    열 때의 기본값입니다.
 -  **`trusted`**: SheetKit의 수량 제한을 해제하고 Excel 사양 제한, 구조·안전
    검사, 스택 깊이 제한, 명시적으로 지정한 제한만 유지합니다. 메모리, 디스크,
    실행 시간은 시스템 자원이 허용하는 만큼 사용합니다. 새로 만든 워크북의
    기본값입니다.

직접 만들었거나 사내 시스템에서 생성한 파일처럼 신뢰할 수 있는 파일이 기본
제한에 걸리면 `trusted`로 여세요. 사용자가 업로드한 파일처럼 출처를 신뢰할 수
없다면 기본 `untrusted` 상태를 유지하세요.


기본값
------

워크북을 열거나 만드는 방법에 따라 기본 신뢰 수준이 달라집니다.

| 출처                                                                     | 신뢰 수준                                               |
| ------------------------------------------------------------------------ | ------------------------------------------------------- |
| 파일이나 버퍼에서 열기(`open`, `openBuffer`, `openWithPassword` 및 변형) | `untrusted`(옵션에 `trust`를 `trusted`로 지정하면 변경) |
| `Workbook::new()` / `new Workbook()`                                     | `trusted`                                               |
| CLI                                                                      | `untrusted`(`--trusted` 플래그 지정 시 `trusted`)       |

새 워크북은 애플리케이션이 직접 데이터를 채운다고 가정하므로 `trusted`로
시작합니다. 외부에서 받은 신뢰할 수 없는 입력을 새 워크북에 채워 저장하거나
계산한다면 호출마다 [명시적 제한](#명시적-제한)을 지정하세요. `fromJSON`의 기본
제한은 신뢰 수준과 관계없이 동일합니다.


신뢰할 수 있는 파일로 열기
--------------------------

신뢰할 수 있는 출처의 파일이나 버퍼를 열 때는 Rust에서 `Trust::Trusted`,
TypeScript에서 `{ trust: "trusted" }`를 전달하세요.

**Rust:**

~~~~ rust
use sheetkit::{OpenOptions, Trust, Workbook};

let opts = OpenOptions::new().trust(Trust::Trusted);
let wb = Workbook::open_with_options("internal-report.xlsx", &opts)?;
assert_eq!(wb.trust(), Trust::Trusted);
~~~~

`OpenOptions::trust`는 `OpenOptions`를 받는 모든 열기 함수(`open_with_options`,
`open_from_buffer_with_options`, `open_with_password_with_options`,
`open_from_buffer_with_password_with_options`)에 적용됩니다. `Trust`는
`FromStr`로 `"trusted"`와 `"untrusted"`를 파싱하며, 다른 문자열은
`Error::InvalidArgument`(`trust must be trusted or untrusted`)를 반환합니다.

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("internal-report.xlsx", { trust: "trusted" });
wb.trust; // 'trusted'
~~~~

`trust` 옵션은 `open`, `openSync`, `openBuffer`, `openBufferSync`,
`openWithPassword`, `openWithPasswordSync`, `openBufferWithPassword`,
`openBufferWithPasswordSync`에서 모두 지원합니다. `'trusted'`나 `'untrusted'`
이외의 값은 `invalid argument: trust must be trusted or untrusted` 오류를
던집니다.


trusted가 해제하는 제한
-----------------------

다음 표의 모든 제한은 `untrusted` 워크북에서 유한한 기본값을 가지며,
`trusted`에서는 제한이 해제되거나(숫자가 표시된 경우) 상향됩니다.

| 분류        | 제한                                                              | untrusted 기본값                                                                    | trusted            |
| ----------- | ----------------------------------------------------------------- | ----------------------------------------------------------------------------------- | ------------------ |
| 열기        | 바깥쪽 입력(`maxOuterInputBytes`)                                 | `128 MiB`                                                                           | 제한 없음          |
| 열기        | ZIP 엔트리 수(`maxZipEntries`)와 중앙 디렉터리(엔트리당 1 KiB)    | `4,096`개(`4 MiB`)                                                                  | 제한 없음          |
| 열기        | 단일 엔트리의 선언 크기와 실제 크기                               | `256 MiB`                                                                           | 제한 없음          |
| 열기        | 전체 엔트리의 선언 크기 합계와 실제 크기 합계                     | `512 MiB`                                                                           | 제한 없음          |
| 열기        | 압축 비율(`maxCompressionRatio`)                                  | `100`                                                                               | 제한 없음          |
| 열기        | 단일 XML 파트(`maxXmlPartBytes`, 지연 시트 로드 포함)             | `256 MiB`                                                                           | 제한 없음          |
| 열기        | 보관하는 패키지 바이트(`maxRetainedPackageBytes`)                 | `512 MiB`                                                                           | 제한 없음          |
| 열기        | 파싱한 XML 목록 요소(`maxParsedElementBytes`)                     | `1 GiB`                                                                             | 제한 없음          |
| 열기        | 범위마다 건너뛴 XML 이벤트 버퍼 한도                              | `4,194,304`개                                                                       | 제한 없음          |
| 암호화      | 컨테이너 입력, 스트림 수, 선언/읽기 스트림 바이트, 패키지 바이트  | `128 MiB`, `256`개, `512 MiB` / `128 MiB`, `128 MiB`                                | 제한 없음          |
| 암호화      | 키 유도 반복 횟수                                                 | 패스당 `1,000,000`회, 총 `3,000,000`회                                              | 제한 없음          |
| VBA         | `VbaLimits`의 13개 필드 전체                                      | 유한한 기본값(입력 `64 MiB`)                                                        | 제한 없음          |
| 저장        | 출력 바이트, 단일 XML 파트, 행 수, 셀 수                          | `512 MiB`, `128 MiB`, `10,000,000`, `10,000,000`                                    | 제한 없음          |
| 스트림 쓰기 | 셀 수, 행 XML, 출력, 설정 항목 수, 설정 바이트                    | `10,000,000`, `16 MiB`, `512 MiB`, `100,000`, `16 MiB`                              | 제한 없음          |
| 순회        | 셀 수와 출력 바이트(`getRows`, 원시 버퍼, `toJSON`, 렌더링)       | `10,000,000`, `512 MiB`                                                             | 제한 없음          |
| 출력        | CSV 출력(Node.js `toCSV`와 CLI `convert` 기본값)                  | `64 MiB`                                                                            | 제한 없음          |
| 출력        | SVG 렌더링                                                        | `64 MiB`                                                                            | 제한 없음          |
| 출력        | HTML(`toHTML`)                                                    | `512 MiB`                                                                           | 제한 없음          |
| 출력        | `SheetData` 위치 셀 배열(`toArray`, `rows`)                       | `10,000,000` 또는 점유된 셀당 4                                                     | 제한 없음          |
| 조회        | 호출당 반복 페이로드 복사본(그림, 메모, 스레드 댓글, 조건부 서식) | `256 MiB`                                                                           | 제한 없음          |
| 스타일      | `addStyle`과 `setConditionalFormat`이 스캔하는 스타일 테이블 항목 | `130,860`개                                                                         | 제한 없음          |
| 수식        | 중첩 깊이와 이항 연산자 연쇄 깊이                                 | `64`, `512`                                                                         | `128`, `4,096`     |
| 수식        | 수식당 토큰 수와 구문 트리 노드 수                                | `16,384`, `16,384`                                                                  | `65,536`, `32,768` |
| 수식        | 해제되는 그 외 모든 `FormulaLimits` 필드                          | [수식 리소스 제한](../api-reference/formula.md#수식-리소스-제한-formulalimits) 참고 | 제한 없음          |

압축 비율 하한(`8 MiB`, `compressionRatioFloorBytes`)은 두 모드 모두에서 값이
유지되지만, `trusted`에서는 `maxCompressionRatio`가 무제한이므로 영향을 주지
않습니다. Rust의 `serialize_csv`와 `serialize_csv_with_policy`는 신뢰 수준과
무관하게 `64 MiB` 상한을 유지합니다([명시적 제한](#명시적-제한) 참고).


trusted에서도 유지되는 제한
---------------------------

신뢰 수준은 수량 제한만 바꿉니다. 다음 검사와 사양 제한은 두 모드 모두에서
그대로 유지됩니다.

 -  **패키지 구조**: ZIP 구조 검사(EOCD 검색 범위, 겹치는 엔트리, 로컬 헤더와
    중앙 디렉터리 일치 여부, CRC와 선언 크기), 파트 이름과 관계 검사, 암호화
    파일의 CFB 검사가 모두 실행됩니다. 압축 데이터가 비어 있는데 크기가 선언된
    엔트리는 `archive entry declares N bytes but holds no compressed data`
    오류로 거부됩니다.
 -  **암호화 무결성**: Agile 파일은 내용을 파싱하기 전에 HMAC을 검증합니다.
    `require_authenticated_encryption` / `requireAuthenticatedEncryption`을
    활성화하면 Standard Encryption은 계속 거부됩니다.
 -  **저장 안전성**: 심볼릭 링크 정책, 일반 파일이 아닌 대상 거부, 원자적 교체,
    XML 이스케이프, 저장 시 문자 필터가 유지됩니다.
 -  **깊이 제한**: XML 테이블 중첩(`128`), 범위 내 네임스페이스 선언(`128`),
    수식 중첩(`128`), 이항 연산자 연쇄(`4,096`), 수식 평가 재귀(`1,024`)가
    유지됩니다. WebAssembly에서는 네이티브 재귀에 대한 가중치 상한도 함께
    적용됩니다([알려진 제한 사항](./known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)
    참고).
 -  **수식 배열**: 수식의 배열 하나에는 요소가 최대 `2,097,152`개까지
    허용됩니다.
 -  **수식 입력 크기**: `per_formula_input_bytes`는 두 모드 모두 기본값이
    `32,768`바이트입니다(UTF-8 기준 Excel의 `8,192`자 한도를 수용). 더 긴
    수식이 필요하면 `FormulaLimits`에 값을 직접 지정하세요.
 -  **Excel 사양 제한**: `1,048,576`행 × `16,384`열(`StreamLimits` 행 수
    `1,048,576`과 `TraversalLimits` 행·열 수 `1,048,576` × `16,384`도 시트
    크기로 유지), 셀당 `32,767`자(UTF-16 코드 유닛), 시트 이름 `31`자,
    하이퍼링크 대상과 표시 텍스트 `2,084`자(툴팁 `255`자), 셀 스타일
    `65,430`개가 유지됩니다.
 -  **숫자 서식**: 서식 코드가 `4,096`바이트를 넘는 값은 계속 `General`로 서식
    지정됩니다.
 -  **입력 검증**: 숫자, 셀 참조, 정의된 이름, 스타일 ID는 쓰기와 저장 시
    동일하게 검증됩니다.
 -  **CLI 터미널 출력**: `read`와 `get`은 `64 MiB` 출력 상한을 유지합니다.

행·열 크기, 셀 문자 수, 수식 길이, 셀 서식 수는 Microsoft의
[Excel 사양 및 제한]을 따릅니다. SheetKit의 셀 스타일 한도(`65,430`개)는 Excel
공식 수치(`65,490`개)보다 약간 작습니다.

[Excel 사양 및 제한]: https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3


명시적 제한
-----------

직접 지정한 제한은 두 신뢰 수준 모두에서 항상 적용됩니다. `trusted`
워크북에서도 특정 작업에만 더 엄격한 상한을 둘 수 있습니다.

 -  **열기 옵션**: `untrusted` 기본값과 다른 값을 지정한 필드는 `trusted`에서도
    그 값이 유지되며, `untrusted` 기본값과 같은 값을 지정한 필드는 미지정으로
    간주해 해제됩니다. `max_unzip_size` / `maxUnzipSize`와 `max_zip_entries` /
    `maxZipEntries`는 값과 관계없이 항상 지정한 대로 적용됩니다.
 -  **하드 상한**: `untrusted` 워크북은 API 레퍼런스에 명시된 각 제한의 하드
    상한을 넘는 값을 거부합니다. `trusted` 워크북은 위의 깊이 제한과 시트
    크기를 제외하면 상한이 없습니다.
 -  **Node.js 작업별 제한**: 수식, 저장, 순회, 스트림, 암호화, VBA 작업의 제한
    옵션은 워크북의 기본값에서 시작하며, 전달한 필드만 덮어씁니다.
    `getRowsBuffer`, `getRowsBufferV2`, `getFormulaCells`도 워크북의 기본값을
    따릅니다.
 -  **Rust 작업별 제한**: `*_with_limits` 메서드는 전체 구조체를 받습니다.
    지정하지 않은 필드가 워크북의 신뢰 수준을 따르도록
    `wb.default_formula_limits()`, `wb.default_save_limits()`,
    `wb.default_stream_limits()`, `wb.default_traversal_limits()`,
    `wb.default_vba_limits()`, `wb.default_crypt_limits()`(`encryption` feature
    필요), `wb.default_open_limits()`를 기반으로 구조체를 만드세요.

Rust에서는 워크북의 기본 제한을 바탕으로 필요한 필드만 재정의합니다.

~~~~ rust
use sheetkit::{FormulaLimits, SaveLimits};

let formula = FormulaLimits {
    operation_range_cells: 1_000_000,
    ..wb.default_formula_limits()
};
wb.calculate_all_with_limits(formula)?;

let save = SaveLimits {
    output_bytes: 256 * 1024 * 1024,
    ..wb.default_save_limits()
};
wb.save_with_limits("output.xlsx", save)?;
~~~~

TypeScript에서는 재정의할 필드만 전달하면 됩니다.

~~~~ typescript
const wb = await Workbook.open("internal-report.xlsx", { trust: "trusted" });
wb.calculateAll({ operationRangeCells: 1_000_000 });
~~~~

명시적 제한을 받지 않는 메서드(`calculate_all`, `save`, `get_rows` 등)는
워크북의 기본 제한을 사용합니다. `FormulaLimits::secure_default()`나
`SaveLimits::default()` 같은 생성자는 `trusted` 워크북에 전달하더라도
`untrusted` 기본값을 반환합니다.

CSV 출력 제한은 런타임과 CLI 명령에 따라 다음과 같이 동작합니다.

| 런타임 / 명령                                      | untrusted 기본값 | trusted 기본값 | 명시적 제한 동작                                                                               |
| -------------------------------------------------- | ---------------- | -------------- | ---------------------------------------------------------------------------------------------- |
| Node.js `toCSV`                                    | `64 MiB`         | 제한 없음      | `trusted`에서는 `maxOutputBytes` 그대로 적용, `untrusted`에서는 `64 MiB`로 상한 제한           |
| CLI `convert`                                      | `64 MiB`         | 제한 없음      | `--trusted` 플래그로 제어                                                                      |
| Rust `serialize_csv` / `serialize_csv_with_policy` | `64 MiB`         | `64 MiB`       | 항상 `64 MiB` 적용(`serialize_csv_with_limit(rows, policy, limit)`에 `u64::MAX`를 넘기면 해제) |


열고 나서 신뢰 수준 올리기
--------------------------

파일을 먼저 `untrusted` 상태로 열어 메타데이터를 확인한 뒤, 검증이 끝나면 신뢰
수준을 올릴 수 있습니다.

**Rust:**

~~~~ rust
use sheetkit::{Trust, Workbook};

let mut wb = Workbook::open("upload.xlsx")?;
// 시트 이름, 문서 속성, 크기 등을 먼저 확인
wb.set_trust(Trust::Trusted)?;
wb.calculate_all()?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("upload.xlsx");
// 시트 이름, 문서 속성, 크기 등을 먼저 확인
wb.setTrust("trusted");
wb.calculateAll();
~~~~

신뢰 수준을 올릴 때는 다음 규칙이 적용됩니다.

 -  현재와 같은 신뢰 수준을 다시 설정하면 아무 변화도 일어나지 않습니다.
 -  신뢰 수준을 낮추려고 하면
    `workbook trust cannot be lowered from trusted to untrusted` 오류(Rust:
    `Error::InvalidArgument`, Node.js: `invalid argument: ...`)가 발생하며
    워크북은 변경되지 않습니다. Node.js에서는 워크북을 비동기로 저장하는 도중
    `setTrust`를 호출해도 오류가 발생합니다.
 -  신뢰 수준을 올린 뒤 시작하는 모든 작업(지연 시트 로드, 보조 파트 읽기, 조회
    메서드, 순회, CSV/HTML/SVG/JSON 출력, 수식 파싱 및 계산, 암호화 저장을
    포함한 저장, 새 `StreamWriter`, VBA 추출)에 새 제한이 적용됩니다.
 -  열 때 명시적으로 지정한 열기 제한은 신뢰 수준을 올린 뒤에도 유지됩니다.
 -  열기 단계에서 이미 끝난 검사(입력 크기, 엔트리 수, 선언 크기, 열 때 읽은
    파트)는 바뀌지 않습니다. `untrusted`로 열기에 실패한 파일은
    `Trust::Trusted` / `trust: 'trusted'`로 다시 열어야 합니다.
 -  이미 생성한 `StreamReader`와 `StreamWriter` 인스턴스는 생성 시점의 제한을
    유지합니다.


제한 오류의 안내 문구
---------------------

리소스 제한 오류가 `untrusted` 기본값 때문에 발생했고 `trusted`로 해제할 수
있는 제한이라면, 오류 메시지 끝에 다음 문구가 붙습니다.

~~~~ text
; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
~~~~

예를 들어 ZIP 엔트리가 `4,097`개인 파일을 기본 `untrusted` 상태로 열면 다음과
같은 오류가 발생합니다.

~~~~ text
resource limit exceeded: operation=workbook_open category=archive dimension=entry_count limit=4096 observed=4097 stage=inspect; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
~~~~

안내 문구 판별에는 다음 규칙이 적용됩니다.

 -  Rust와 Node.js 모두 실제 적용된 한도 값이 `untrusted` 기본값과 같을 때
    동일한 문구를 붙입니다(기본값과 같은 값을 명시적으로 전달한 경우도 포함).
    Excel 시트 크기처럼 `trusted`에서도 유지되는 제한에는 붙지 않습니다.
 -  Rust에서는 `ResourceLimitError::suggests_trust()`가 `true`를 반환하며,
    Node.js의 `ResourceLimitError`에는 이 메서드가 없으므로 오류 메시지를
    확인해야 합니다.
 -  XML 리더의 건너뛴 이벤트 한도
    오류(`deserializer buffered 4194304 events, limit exceeded`)는
    `ResourceLimitError`가 아닌 XML 오류이므로 같은 문구는 붙지만
    `suggests_trust()` 대상은 아닙니다.
 -  Node.js가 직접 발생시키는 CSV, HTML, `SheetData` 위치 배열 제한 오류도 유효
    한도가 `untrusted` 기본값과 같으면 이 문구를 포함합니다.


명령줄(CLI)
-----------

CLI는 하위 명령 앞이나 뒤에 전역 `--trusted` 플래그를 받아 모든 하위 명령에서
입력 파일을 `trusted`로 엽니다. 자세한 내용은
[CLI 도구](./cli.md#신뢰할-수-있는-파일-열기)를 참고하세요.


trusted에서도 남는 실행 환경의 한계
-----------------------------------

SheetKit의 수량 제한을 해제하더라도 실행 환경과 파일 형식의 한계는 그대로
남습니다.

 -  **메모리와 디스크**: `trusted` 워크북은 데이터 크기에 비례해 사용 가능한
    RAM과 임시 디스크 공간을 모두 소비할 수 있습니다.
 -  **키 유도 시간**: spinCount가 매우 큰 Agile 암호화 파일은 키 유도를 끝까지
    수행하므로 시간이 오래 걸릴 수 있습니다.
 -  **원시 행 버퍼**: `getRowsBuffer`, `getRowsBufferV2`와 Rust 원시 전송
    함수는 32비트 오프셋을 사용합니다. 직렬화된 버퍼가 `4 GiB`를 넘으면
    `row buffer <항목> exceeds the 4 GiB range of its format` 오류가 발생합니다.
 -  **JavaScript 한계**: V8의 최대 문자열·배열 길이와 Node.js의 최대 `Buffer`
    크기를 넘으면 `RangeError`나 네이티브 오류가 발생합니다.
 -  **ZIP64**: `trusted` 저장 시 `4 GiB`를 넘는 엔트리나 ZIP32 범위를 넘는
    아카이브에는 ZIP64 필드를 기록합니다. ZIP64를 지원하지 않는 도구는 이
    파일을 열 수 없습니다. 이 방식으로 저장한 4.94 GB 파일은 Microsoft Excel
    16.115 for Mac에서 정상적으로 열렸으며, ZIP32 범위 안의 파일은 이전과
    동일하게 저장됩니다.


큰 암호화 파일
--------------

`trusted` 워크북은 암호화된 패키지가 `4 GiB`를 넘는 파일도 비밀번호로 저장하고
다시 열 수 있습니다. 암호화와 복호화는 `4 KiB` 세그먼트 단위로 스트리밍
처리됩니다.

 -  **저장**: 암호화하지 않은 패키지를 `256 MiB`까지는 메모리에, 그보다 크면
    임시 파일에 기록한 뒤 대상 위치의 임시 파일로 암호화해 원본을 교체합니다.
    패키지 크기의 약 두 배에 해당하는 임시 디스크 여유 공간이 필요합니다.
 -  **열기**: 제자리에서 스트림으로 복호화하며 `256 MiB`까지는 메모리에, 그
    이상은 임시 파일에 저장합니다. 패키지 크기만큼의 임시 디스크 공간이
    필요하며, Agile 패키지는 파싱 전에 HMAC을 검증합니다.
 -  **untrusted 워크북**: 기존과 같이 메모리 내에서 `128 MiB` 기본값과 `2 GiB`
    상한으로 처리됩니다.

Standard Encryption 파일은 읽기만 지원하며, SheetKit은 항상 Agile
Encryption으로 저장합니다. SheetKit으로 저장한 4.94 GB 암호화 워크북은
Microsoft Excel 16.115 for Mac에서 첫 셀과 마지막 셀 값이 모두 일치하게
열렸으며, 다른 애플리케이션에서는 검증하지 않았습니다. 자세한 내용은
[알려진 제한 사항](./known-limitations.md#대용량-암호화-워크북에는-임시-디스크-공간이-필요합니다)을
참고하세요.
