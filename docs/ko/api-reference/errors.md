오류 레퍼런스
=============

실패할 수 있는 작업은 Rust에서 `sheetkit::Error`를 사용하는
`Result<T, Error>`를 반환합니다. TypeScript에서는 리소스 제한 초과 시
`isResourceLimitError`로 판별할 수 있는 `ResourceLimitError` 객체가 throw되며,
그 밖의 오류는 Rust 오류 메시지를 담은 표준 `Error` 객체가 throw됩니다.


Rust `Error` 열거형
-------------------

`sheetkit::Error`에는 50개 배리언트가 정의되어 있습니다. 오류 메시지에 포함되는
호출자 입력 문자열은 최대 64자(`MAX_ECHOED_CHARS`)로 잘리며, 제어 문자는
`\u{..}` 형태로 이스케이프됩니다.

`Error::code()`는 `ResourceLimitExceeded`에 대해 `"resource_limit_exceeded"`를,
나머지 모든 배리언트에 대해 `"sheetkit_error"`를 반환합니다.

### 셀 및 참조 오류

유효하지 않은 A1 좌표, 범위 구문, 병합 범위, 셀 텍스트 길이 제한 관련
배리언트입니다.

| 배리언트                             | 메시지                                                               | 설명                                    |
| ------------------------------------ | -------------------------------------------------------------------- | --------------------------------------- |
| `InvalidCellReference(String)`       | `invalid cell reference: {0}`                                        | 유효하지 않은 A1 형식 셀 참조           |
| `InvalidRowNumber(u32)`              | `invalid row number: {0}`                                            | `1..=1,048,576` 범위를 벗어난 행 번호   |
| `InvalidColumnNumber(u32)`           | `invalid column number: {0}`                                         | `1..=16,384` 범위를 벗어난 열 번호      |
| `InvalidReference { reference }`     | `invalid reference: {reference}`                                     | 유효하지 않은 셀 범위(`sqref`)          |
| `InvalidMergeCellReference(String)`  | `invalid merge cell reference: {0}`                                  | 잘못된 형식의 병합 범위 문자열          |
| `MergeCellOverlap { new, existing }` | `merge cell range '{new}' overlaps with existing range '{existing}'` | 기존 병합 범위와 겹치는 병합 범위       |
| `MergeCellNotFound(String)`          | `merge cell range '{0}' not found`                                   | 존재하지 않는 병합 범위                 |
| `CellValueTooLong { length, max }`   | `cell value too long: {length} characters (max {max})`               | 32,767 UTF-16 코드 유닛을 초과한 텍스트 |

### 시트 및 워크북 오류

시트 누락 또는 중복, 잘못된 시트 이름, 일반 인수 오류, 내부 오류 관련
배리언트입니다.

| 배리언트                      | 메시지                          | 설명                                                              |
| ----------------------------- | ------------------------------- | ----------------------------------------------------------------- |
| `SheetNotFound { name }`      | `sheet '{name}' does not exist` | 워크북에 해당 이름의 시트가 없음                                  |
| `SheetAlreadyExists { name }` | `sheet '{name}' already exists` | 이미 존재하는 시트 이름                                           |
| `InvalidSheetName(String)`    | `invalid sheet name: {0}`       | Excel 이름 규칙을 위반한 시트 이름                                |
| `InvalidArgument(String)`     | `invalid argument: {0}`         | 유효하지 않은 인수 또는 설정 값, 또는 시트에서 지원하지 않는 작업 |
| `Internal(String)`            | `internal error: {0}`           | 분류되지 않은 내부 오류                                           |

### I/O 및 XML 오류

파일 시스템, ZIP 컨테이너, XML 파싱 및 역직렬화, 파일 확장자 관련
배리언트입니다.

| 배리언트                           | 메시지                            | 설명                                                                                   |
| ---------------------------------- | --------------------------------- | -------------------------------------------------------------------------------------- |
| `Io(std::io::Error)`               | `I/O error: {0}`                  | OS 수준 I/O 실패                                                                       |
| `Zip(String)`                      | `ZIP error: {0}`                  | ZIP 아카이브 읽기 또는 쓰기 오류, 필수 파트 누락, OOXML 패키지가 아닌 파일(예: `.xls`) |
| `XmlParse(String)`                 | `XML parse error: {0}`            | 잘못된 형식의 XML 입력                                                                 |
| `XmlDeserialize(String)`           | `XML deserialization error: {0}`  | 스키마와 일치하지 않는 XML 역직렬화 오류                                               |
| `UnsupportedFileExtension(String)` | `unsupported file extension: {0}` | `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlam` 이외의 파일 확장자                         |

### 스타일 및 제한 오류

스타일시트 조회, 스타일 개수 상한, 행 높이, 열 너비, 개요 수준 제한 관련
배리언트입니다.

| 배리언트                              | 메시지                                        | 설명                                                                                 |
| ------------------------------------- | --------------------------------------------- | ------------------------------------------------------------------------------------ |
| `StyleNotFound { id }`                | `style not found: {id}`                       | 스타일시트에 존재하지 않는 스타일 ID                                                 |
| `CellStylesExceeded { max }`          | `cell styles exceeded maximum ({max})`        | 등록된 스타일 수 초과(또는 `untrusted` 워크북에서 스캔한 스타일 항목 130,860개 초과) |
| `ColumnWidthExceeded { width, max }`  | `column width {width} exceeds maximum {max}`  | `0.0..=255.0` 범위를 벗어난 열 너비(`NaN`, 음수, 무한대 포함)                        |
| `RowHeightExceeded { height, max }`   | `row height {height} exceeds maximum {max}`   | 409를 초과한 행 높이                                                                 |
| `OutlineLevelExceeded { level, max }` | `outline level {level} exceeds maximum {max}` | 7을 초과한 개요 수준                                                                 |

### 스트림 라이터 오류

`StreamWriter`의 행 작성 순서, 수명 주기 상태, 유한한 숫자 입력 검증 관련
배리언트입니다.

| 배리언트                          | 메시지                                                                    | 설명                                          |
| --------------------------------- | ------------------------------------------------------------------------- | --------------------------------------------- |
| `StreamRowAlreadyWritten { row }` | `row {row} has already been written (must write rows in ascending order)` | `StreamWriter`에 오름차순이 아닌 행 번호 전달 |
| `StreamAlreadyFinished`           | `stream writer already finished`                                          | 완료된 `StreamWriter`에 대한 후속 호출        |
| `StreamedSheetMutation { sheet }` | `cannot mutate streamed sheet '{sheet}' with random-access operations`    | 스트리밍된 시트에 대한 임의 접근 변경 시도    |
| `StreamNonFiniteValue`            | `streamed numeric values must be finite`                                  | `NaN`이나 무한대 숫자·날짜 시리얼 값 전달     |
| `StreamColumnsAfterRows`          | `cannot set column width after rows have been written`                    | 행을 쓴 이후에 호출된 열 너비 설정            |

### 수식 오류

수식 파싱, 순환 참조, 평가 실패 관련 배리언트입니다. 알 수 없는 함수나 잘못된
인수 개수처럼 Excel이 셀에 표시하는 실패는 `evaluate_formula`의 오류가 아니라
`CellValue::Error` 결과로 반환됩니다. 마지막 세 배리언트는 주로 수식 엔진을
직접 호출하는 코드에서 발생합니다.

| 배리언트                                | 메시지                                                    | 설명                              |
| --------------------------------------- | --------------------------------------------------------- | --------------------------------- |
| `CircularReference { cell }`            | `circular reference detected at {cell}`                   | `calculate_all` 중 순환 참조 감지 |
| `UnknownFunction { name }`              | `unknown function: {name}`                                | 인식할 수 없는 Excel 함수 이름    |
| `WrongArgCount { name, expected, got }` | `function {name} expects {expected} arguments, got {got}` | 함수 인수 개수 불일치             |
| `FormulaError(String)`                  | `formula evaluation error: {0}`                           | 일반 수식 파싱 또는 평가 오류     |

### 데이터 기능 오류

정의된 이름, 테이블, 피벗 테이블, 슬라이서, 스레드 댓글, 차트, 이미지 관련
배리언트입니다.

| 배리언트                                | 메시지                                                 | 설명                                 |
| --------------------------------------- | ------------------------------------------------------ | ------------------------------------ |
| `InvalidDefinedName(String)`            | `invalid defined name: {0}`                            | Excel 이름 규칙을 위반한 정의된 이름 |
| `DefinedNameNotFound { name }`          | `defined name '{name}' not found`                      | 존재하지 않는 정의된 이름            |
| `PivotTableNotFound { name }`           | `pivot table '{name}' not found`                       | 존재하지 않는 피벗 테이블            |
| `PivotTableAlreadyExists { name }`      | `pivot table '{name}' already exists`                  | 이미 존재하는 피벗 테이블 이름       |
| `TableNotFound { name }`                | `table '{name}' not found`                             | 존재하지 않는 테이블                 |
| `TableAlreadyExists { name }`           | `table '{name}' already exists`                        | 이미 존재하는 테이블 이름            |
| `TableColumnNotFound { table, column }` | `column '{column}' not found in table '{table}'`       | 대상 테이블에 없는 열 이름           |
| `InvalidSourceRange(String)`            | `invalid source range: {0}`                            | 유효하지 않은 피벗 테이블 원본 범위  |
| `SlicerNotFound { name }`               | `slicer '{name}' not found`                            | 존재하지 않는 슬라이서               |
| `SlicerAlreadyExists { name }`          | `slicer '{name}' already exists`                       | 이미 존재하는 슬라이서 이름          |
| `ThreadedCommentNotFound { id }`        | `threaded comment '{id}' not found`                    | 존재하지 않는 스레드 댓글 ID         |
| `ChartNotFound { sheet, cell }`         | `no chart found at cell '{cell}' on sheet '{sheet}'`   | 지정한 셀에 배치된 차트가 없음       |
| `PictureNotFound { sheet, cell }`       | `no picture found at cell '{cell}' on sheet '{sheet}'` | 지정한 셀에 배치된 이미지가 없음     |
| `UnsupportedImageFormat { format }`     | `unsupported image format: {format}`                   | 지원하지 않는 이미지 형식            |

### 암호화 오류

비밀번호로 보호되거나 암호화된 OOXML 패키지 처리 관련 배리언트입니다.

| 배리언트                        | 메시지                                 | 설명                                  |
| ------------------------------- | -------------------------------------- | ------------------------------------- |
| `FileEncrypted`                 | `file is encrypted, password required` | 비밀번호 없이 암호화된 파일 열기 시도 |
| `IncorrectPassword`             | `incorrect password`                   | 잘못된 복호화 비밀번호                |
| `UnsupportedEncryption(String)` | `unsupported encryption method: {0}`   | 지원하지 않는 암호화 방식             |

### 리소스 제한 오류

`ResourceLimitExceeded(ResourceLimitError)`는 아카이브, XML, 수식, 순회,
렌더링, 내보내기, 암호화, 매크로, 스트리밍에서 유한한 리소스 예산을 초과했을 때
반환됩니다.

| 배리언트                                    | 메시지                                                                                               | 설명                                                                  |
| ------------------------------------------- | ---------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------- |
| `ResourceLimitExceeded(ResourceLimitError)` | `resource limit exceeded: operation=... category=... dimension=... limit=... observed=... stage=...` | 유한 리소스 예산 초과(오류에 단계 정보가 없으면 `stage=...`는 생략됨) |

초과한 제한이 `Trust::Trusted`로 해제되는 `untrusted` 기본값과 같으면, 오류
메시지 끝에 [안내 문구](../guide/trust-levels.md#제한-오류의-안내-문구)가 붙고
Rust에서는 `ResourceLimitError::suggests_trust()`가 `true`를 반환합니다.

Rust에서는 `error.resource_metadata()`로 구조화된 필드를 조회할 수 있습니다.

~~~~ rust
use sheetkit::{Error, Workbook};

match Workbook::open("upload.xlsx") {
    Ok(wb) => {
        // 워크북 처리
    }
    Err(Error::ResourceLimitExceeded(details)) => {
        eprintln!(
            "Limit hit in {} ({}): {} > {} (suggests_trust={})",
            details.operation_code(),
            details.dimension_code(),
            details.observed(),
            details.limit(),
            details.suggests_trust(),
        );
    }
    Err(err) => return Err(err),
}
~~~~


TypeScript 오류 처리
--------------------

TypeScript에서는 리소스 제한 초과 시 타입이 지정된 `ResourceLimitError` 객체가
throw되며, 그 밖의 모든 실패는 Rust `Error` 메시지를 담은 표준 `Error` 객체로
throw됩니다.

### `ResourceLimitError`와 `isResourceLimitError`

동기 및 비동기 메서드 모두에서 리소스 소진 여부를 판별하려면 오류 문자열을
파싱하지 말고 `isResourceLimitError(error)` 타입 가드를 사용하세요.

| 속성        | 타입                        | 설명                                                                       |
| ----------- | --------------------------- | -------------------------------------------------------------------------- |
| `code`      | `'resource_limit_exceeded'` | 리소스 제한 오류를 식별하는 고정 코드                                      |
| `operation` | `ResourceOperation`         | 작업 코드(`'workbook_open'`, `'formula_calculate'`, `'export'` 등)         |
| `category`  | `ResourceCategory`          | 하위 시스템 코드(`'archive'`, `'xml'`, `'formula'`, `'output'` 등)         |
| `dimension` | `ResourceDimension`         | 초과된 측정 항목(`'entry_count'`, `'retained_bytes'`, `'output_bytes'` 등) |
| `limit`     | `bigint`                    | 설정된 제한 값(부호 없는 정수)                                             |
| `observed`  | `bigint`                    | `limit`을 초과한 관측 횟수 또는 바이트 크기                                |
| `stage`     | `ResourceStage \| null`     | 처리 단계(`'inspect'`, `'parse'`, `'calculate'` 등), 없으면 `null`         |

다음 예제는 `isResourceLimitError`로 `ResourceLimitError`를 처리하고, 나머지
`Error`는 메시지 문자열로 분기합니다.

~~~~ typescript
import { isResourceLimitError, Workbook } from "@sheetkit/node";

try {
  const wb = await Workbook.open("upload.xlsx");
  wb.getCellValue("Missing", "A1");
} catch (error) {
  if (isResourceLimitError(error)) {
    console.error(
      `Resource limit exceeded during ${error.operation} (${error.dimension}): ` +
        `${error.observed} > ${error.limit} (stage=${error.stage})`,
    );
  } else if (error instanceof Error && error.message.includes("does not exist")) {
    console.error("Sheet not found:", error.message);
  } else {
    throw error;
  }
}
~~~~
