# 1.0에서 1.1로 마이그레이션

SheetKit 1.1은 출처를 믿을 수 없는 파일을 읽고, 쓰고, 계산할 때 적용하는 검사를 강화했습니다. 동시에 크고 정상적인 워크북이 계속 처리되도록 기본 제한을 다시 정했습니다. 그 결과 일부 기본값과 동작이 바뀌었습니다. 이 문서는 1.0.x에서 업그레이드할 때 달라지는 동작을 모두 나열하고, 변경마다 영향을 받는 코드와 대응 방법을 설명합니다.

Rust crate(`sheetkit`, `sheetkit-core`), `@sheetkit/node` 패키지, CLI를 다룹니다. 0.5.1에서 업그레이드한다면 [1.0 마이그레이션](./migration-v1.md)을 먼저 읽으세요.

## 먼저 확인할 사항

대부분의 애플리케이션은 코드를 고치지 않고 업그레이드할 수 있습니다. 다음 항목에 해당하는지 먼저 확인하세요.

- **수식 제한 기본값.** 기본값이 크게 올라 `calculateAll` 같은 수식 작업이 훨씬 큰 워크북을 처리합니다. 신뢰할 수 없는 파일의 수식을 계산한다면 제한을 직접 낮추세요. [신뢰할 수 없는 파일 다루기](#신뢰할-수-없는-파일-다루기)를 참고하세요.
- **잘못된 셀 값.** shared string 인덱스가 범위를 벗어난 셀이나 유한한 숫자가 아닌 숫자 셀이 있으면 모든 읽기 API가 오류를 냅니다. 1.0의 일괄 읽기 API는 빈 문자열이나 `NaN`을 반환했습니다.
- **텍스트 공백.** shared string, 메모, 인라인 문자열, 수식 텍스트의 앞뒤 공백을 더 이상 잘라 내지 않습니다.
- **Node.js 행의 열 위치.** `SheetData` 행과 sparse 시트의 CSV, HTML 출력이 열 위치를 유지합니다. 빈 셀 자리는 각각 `null`, 빈 필드, 빈 셀로 채웁니다. 값만 앞으로 모은 배열을 기대하던 코드는 고쳐야 합니다.
- **스트림 쓰기의 스타일 ID.** 스트림으로 쓴 셀, 행, 열의 스타일 ID를 저장할 때 검사합니다. 존재하지 않는 ID가 남아 있으면 저장이 `style not found` 오류로 실패합니다.
- **하이퍼링크와 조건부 서식의 참조.** 하이퍼링크 셀 참조는 어떤 A1 표기든 받아 표준 형태로 저장합니다. 조건부 서식 범위는 검사를 거치며, `A:A` 같은 열 전체 참조는 Excel과 같이 `A1:A1048576`으로 저장합니다.
- **Rust struct literal.** `OpenLimits`, `FormulaLimits`, `OpenOptions`에 공개 필드가 추가되었습니다. `..Default::default()` 없이 모든 필드를 나열한 코드는 컴파일되지 않습니다.
- **더 엄격한 패키지 검사.** ZIP 구조, part 이름, 공유 part가 잘못된 파일 가운데 1.0에서 열리던 일부가 이제 열리지 않습니다.
- **CSV 인용.** 기본 CSV 출력은 `;`나 TAB이 들어 있는 필드도 따옴표로 감쌉니다.

## 파일 열기와 읽기

### XML 불리언 속성

1.1은 1.0과 같은 표기를 받아들입니다. 참은 `true`, `1`, `True`, `TRUE`, `t`, `Yes`, `YES`, `yes`, `y`이고, 거짓은 `false`, `0`, `False`, `FALSE`, `f`, `No`, `NO`, `no`, `n`입니다. 이제 값 앞뒤의 XML 공백도 허용하며, 비어 있는 선택적 불리언 속성은 설정되지 않은 것으로 읽습니다. 그 밖의 값은 여전히 열기 오류가 됩니다.

**영향 범위:** 실제로 달라지는 파일은 없습니다. 1.0에서 열리던 파일은 그대로 열리고, 공백이 붙은 값을 쓴 파일이 추가로 열립니다.

**대응:** 필요하지 않습니다.

### 텍스트의 공백과 줄 끝

텍스트를 파일에 적힌 그대로 읽습니다. `xml:space="preserve"`가 없는 shared string, 메모, 인라인 문자열, 수식 텍스트에서도 앞뒤 공백을 잘라 내지 않습니다. XML의 줄 끝 규칙에 따라 텍스트 안의 CRLF는 LF로 읽고, XML 속성 값 정규화 규칙에 따라 속성 값에 그대로 들어 있는 줄바꿈과 탭은 공백으로 읽습니다.

**영향 범위:** 앞뒤에 공백이 있는 텍스트를 담은 파일, 그리고 SheetKit이 공백을 잘라 준다고 가정한 코드입니다.

**대응:** 공백 제거가 필요하면 읽은 값에 직접 적용하세요. CRLF를 기대하던 테스트는 LF로 고치세요.

### 잘못된 셀 값은 읽기 오류가 됩니다

shared string 인덱스가 테이블 범위를 벗어난 셀, 값이 유한한 숫자가 아닌 숫자 셀이 있으면 이제 모든 읽기 경로가 오류를 냅니다. `getRows`/`get_rows`, `toJSON`, `toCSV`, `getRowsBuffer`를 비롯한 raw 버퍼, `getCellValue`, 행 스트림 reader가 모두 해당합니다. 1.0에서는 `getCellValue`만 실패하고 일괄 읽기 API는 빈 문자열이나 `NaN`을 반환했습니다. 이제 어떤 API로 읽어도 결과가 같습니다.

**영향 범위:** 손상되었거나 잘못 만들어진 파일을 일괄 읽기 API로 처리하던 코드입니다.

**대응:** 읽기 오류를 잡아서 처리하고, 원본 파일을 고치세요.

### 셀 값 해석 수정

다음 셀은 1.0과 다른 값으로 읽힙니다.

- 서식 있는 텍스트로 된 인라인 문자열을 읽습니다. 1.0은 빈 문자열을 반환했습니다.
- 값이 `true`인 불리언 셀은 `true`로 읽습니다. 1.0은 `false`로 읽었습니다.
- 오류 타입 셀의 값이 Excel 오류 코드가 아니면 문자열로 읽습니다.
- `getCellValue`는 비어 있는 `<v></v>`를 빈 값으로 읽습니다. 1.0은 오류를 냈습니다.
- 행 스트림 reader는 다른 읽기 API가 거부하는 잘못된 구조를 똑같이 거부합니다. 오류가 나면 스트림은 그 자리에서 끝납니다.

**영향 범위:** 이런 셀이 있는 파일과, 1.0의 결과를 기대값으로 쓰던 테스트입니다.

**대응:** 테스트 기대값을 갱신하세요. 자세한 규칙은 [저장된 값을 읽는 규칙](../api-reference/cell.md#저장된-값을-읽는-규칙)에 있습니다.

### `_xHHHH_` escape 해석

셀 텍스트와 메모 텍스트의 `_xHHHH_` escape를 Excel이 화면에 보여 주는 것과 같게 해석합니다. 예를 들어 `lit_x0041_`은 `litA`로 읽힙니다.

**영향 범위:** SheetKit 1.0이 escape 없이 저장한 텍스트 가운데 `_x0041_`처럼 `_x…_` 형태를 그대로 담은 값은 다르게 읽힙니다.

**대응:** 이런 값이 있는 파일은 읽은 결과를 확인하세요. 원래 텍스트가 중요하다면 1.1로 다시 저장하세요. 1.1은 이런 텍스트를 `_x005F_x0041_`처럼 저장하므로([저장되는 텍스트](#저장되는-텍스트)), 다시 읽어도 값이 바뀌지 않습니다.

### XML 구조 제한

다음 파일은 열리지 않습니다. 이 한도는 고정값이며 옵션으로 바꿀 수 없습니다. 일반적인 워크북은 이 한도에 한참 못 미칩니다.

- 한 요소에 적용되는 namespace 선언이 128개를 넘는 파일
- 요소 중첩이 65,535단계보다 깊은 파일
- table part의 중첩이 128단계보다 깊은 파일

### ZIP 구조 검사

열기 전에 ZIP 구조를 더 엄격하게 검사합니다.

- EOCD(end of central directory) 레코드는 그 레코드의 시작 위치부터 파일 끝까지가 65,557바이트(ZIP 주석의 최대 길이를 포함한 크기) 이하인 범위에서만 찾습니다. 파일 끝에 큰 데이터가 덧붙은 파일은 `Could not find EOCD` 오류로 열리지 않습니다.
- 서로 겹치거나 같은 데이터를 공유하는 entry가 있으면 열리지 않습니다.
- central directory가 `1 KiB × maxZipEntries`(기본값 4,096개에서는 4 MiB)보다 크면 열리지 않습니다.
- ZIP64 extra field가 둘 이상인 entry는 거부합니다.
- 선언된 크기보다 크게 압축이 풀리는 entry는 ZIP 오류로 실패합니다. 1.0은 리소스 제한 오류로 보고했습니다.
- 여러 archive를 이어 붙인 파일을 앞쪽 archive로 대신 열지 않습니다.

**영향 범위:** 손상되었거나 다른 데이터가 덧붙은 파일, 그리고 ZIP 압축 해제 실패를 리소스 제한 오류로 구분하던 코드입니다.

**대응:** central directory 한도는 `maxZipEntries`/`max_zip_entries`를 올리면 함께 커집니다. 이 옵션은 entry 수와 central directory 크기에만 영향을 주며, 나머지 검사는 끌 수 없습니다. 크기를 넘는 entry를 리소스 제한 오류로 판별하던 코드는 ZIP 오류로 판별하도록 고치세요. 자세한 내용은 [알려진 제한 사항](./known-limitations.md#zip-구조는-part를-읽기-전에-검사됩니다)에 있습니다.

### Part 이름

- ZIP entry 이름에 `:`, `\`, 제어 문자가 있거나, 이름이 `/`로 시작하거나, `.` 또는 `..` 경로 구간이 있으면 열리지 않습니다.
- workbook, styles, shared strings, theme에 대한 relationship이 원래 part가 아닌 다른 기존 part를 가리키면 열리지 않습니다.
- 다음 고정 part가 대소문자만 다른 이름으로 저장되어 있어도 이제 찾아서 읽습니다: `xl/sharedStrings.xml`, `xl/styles.xml`, `xl/theme/theme1.xml`, `xl/workbook.xml`, `docProps/core.xml`, `[Content_Types].xml`, `_rels/.rels`, `xl/_rels/workbook.xml.rels`, `docProps/app.xml`, `docProps/custom.xml`. 예를 들어 `xl/SharedStrings.xml`이나 `xl/Styles.xml`도 읽습니다. 1.0은 대소문자가 다른 shared strings part를 조용히 무시했기 때문에 그 문자열이 사라졌습니다. 저장할 때는 표준 이름으로 쓰고 참조도 함께 고칩니다.
- 이름이 대소문자만 다른 entry가 둘 있는 파일은 여전히 열리지 않습니다.

**영향 범위:** 다른 도구가 비표준 경로나 대소문자로 part를 쓴 파일입니다.

**대응:** 대소문자가 다른 고정 part는 별도 작업 없이 읽힙니다. 잘못된 이름이나 relationship이 있는 파일은 만든 도구에서 다시 저장해야 합니다.

### 여러 시트가 공유하는 메모 part

메모, VML drawing, threaded comment part를 여러 시트가 함께 참조하거나 한 part를 여러 relationship 타입으로 참조하면, 열기가 `shared by multiple owners` 오류로 실패합니다.

**영향 범위:** Excel은 시트마다 별도의 part를 쓰므로 다른 도구로 만든 일부 파일만 해당합니다.

**대응:** 시트마다 별도의 part를 쓰도록 파일을 다시 만드세요.

### 보조 part의 인코딩

메모, threaded comment, person list, table part를 엄격한 UTF-8 XML로 디코딩합니다. 디코딩할 수 없는 part가 있으면 관련된 getter와 편집 메서드가 오류를 던집니다. 문서 속성, 피벗, 그림 getter는 오류 대신 빈 결과를 반환합니다. 읽을 수 없는 part는 저장할 때 원래 바이트 그대로 다시 씁니다. 1.0은 이런 part를 저장 결과에서 빠뜨렸습니다.

**영향 범위:** UTF-16 등 다른 인코딩이나 형식이 잘못된 보조 part가 있는 파일입니다.

**대응:** 해당 part를 UTF-8로 변환한 뒤 여세요. 영향을 받는 메서드 목록은 [알려진 제한 사항](./known-limitations.md#보조-part는-utf-8이고-well-formed여야-합니다)에 있습니다.

### 암호화 파일과 VBA 프로젝트

- compound file의 한 storage 안에 이름이 같은 항목(대소문자 구분 없이 비교)이 있으면 실패합니다.
- 같은 FAT sector가 반복되면 실패합니다.
- storage 3단계보다 깊은 곳에 있는 VBA `dir` stream은 찾지 않습니다.
- Agile 암호화의 해시 알고리즘 이름은 Office가 정의한 이름과 정확히 같아야 합니다.

**영향 범위:** 손상되었거나 비표준 도구로 만든 암호화 파일과 매크로 파일입니다.

**대응:** Office에서 다시 저장한 파일을 사용하세요.

### 테마 색상

6자리 16진수가 아닌 테마 색상은 `getThemeColor`/`get_theme_color`에서 `null`/`None`으로 읽습니다. 1.0은 원래 텍스트를 그대로 반환했습니다.

### 양식 컨트롤

XML 주석이나 CDATA 구간 안에 있는 양식 컨트롤은 더 이상 반환하지 않습니다.

## 쓰기와 저장

### 하이퍼링크 셀 참조

`setCellHyperlink`/`set_cell_hyperlink`는 대소문자와 `$` 표시에 관계없이 셀이나 범위 참조를 받습니다(`b2`, `$B$2`, `$b2:c$3`). 저장할 때는 표준 형태인 `B2`, `B2:C3`으로 바꿉니다. `getCellHyperlink`와 `deleteCellHyperlink`도 어떤 표기든 받습니다. 1.0은 참조를 받은 그대로 저장하고 문자열이 정확히 같을 때만 같은 셀로 보았기 때문에, `B2`에 링크를 설정한 뒤 `b2`로 설정하면 링크가 두 개 생겼습니다. 1.1에서는 기존 링크가 교체됩니다.

```typescript
wb.setCellHyperlink('Sheet1', 'B2', { linkType: 'external', target: 'https://example.com/a' });
wb.setCellHyperlink('Sheet1', '$b$2', { linkType: 'external', target: 'https://example.com/b' });
wb.getCellHyperlink('Sheet1', 'B2'); // target은 'https://example.com/b'이고, 링크는 하나만 남습니다
```

1.0에서는 받아들였지만 이제 거부되는 입력은 다음과 같습니다.

- 비어 있는 대상
- 외부 대상이나 이메일 대상에 들어 있는 제어 문자(TAB 포함)
- `mailto:`로 시작하지 않는 이메일 대상
- 2,084 UTF-16 code unit보다 긴 대상이나 표시 텍스트, 255보다 긴 툴팁
- 첫 셀이 마지막 셀보다 아래나 오른쪽에 있는 범위
- `Sheet1!A1`처럼 셀이나 범위 참조가 아닌 값

**영향 범위:** 하이퍼링크 셀 참조를 직접 정규화하던 코드, 그리고 검증하지 않은 대상이나 텍스트를 넘기던 코드입니다.

**대응:** 정규화 코드는 지워도 됩니다. 입력이 거부될 수 있는 곳에서는 오류를 처리하세요.

### 조건부 서식 범위

`setConditionalFormat`/`set_conditional_format`은 범위(`sqref`)를 검사합니다. 1.0은 어떤 문자열이든 받아들였습니다. 열 전체 참조와 행 전체 참조도 받으며, Excel과 같은 형태로 바꿔 저장합니다. 셀과 셀 범위는 입력한 그대로 저장합니다.

| 입력 | 저장되는 형태 |
| --- | --- |
| `A:A` | `A1:A1048576` |
| `A:C`, `$A:$C` | `A1:C1048576` |
| `1:1` | `A1:XFD1` |
| `2:5` | `A2:XFD5` |
| `B5`, `A1:B10`, `A1:B10 D1` | 입력과 같음 |

`getConditionalFormats`는 저장된 형태를 반환합니다. `deleteConditionalFormat`은 두 형태 중 어느 쪽으로 지정해도 같은 규칙을 지웁니다.

다음과 같은 잘못된 참조는 invalid reference 오류로 실패합니다: `Sheet1!A1`, `A`, `1`, `A:1`, `0:0`, `1048577:1048577`, `XFE:XFE`, `A1;B2`, `=A1`, 빈 문자열.

**영향 범위:** 시트 이름이 붙은 범위처럼 잘못된 문자열을 넘기던 코드, 그리고 `getConditionalFormats` 결과를 입력 문자열과 비교하던 코드입니다.

**대응:** 범위를 위 규칙에 맞게 고치고, 결과를 비교할 때는 저장된 형태를 기준으로 하세요.

### 쓰기에서 거부되는 값

다음 값은 쓰기 단계에서 오류가 됩니다.

- 셀과 스트림에 쓰는 유한하지 않은 숫자(`NaN`, `Infinity`)
- Excel 오류 코드가 아닌 오류 값(예: `#FOO`)
- 모든 run의 UTF-8 길이를 합쳐 32,767바이트를 넘는 서식 있는 텍스트
- 0 이하의 글꼴 크기
- 음수 페이지 여백
- 1,584pt보다 굵은 도형 선
- 행이나 열 번호가 0인 `setSheetData` 입력

**영향 범위:** 이런 값을 검증 없이 넘기던 코드입니다.

**대응:** 쓰기 전에 값을 검사하거나 오류를 처리하세요.

### 정의된 이름

`setDefinedName`/`set_defined_name`은 빈 값, 표 이름과 같은 이름, R1C1 참조처럼 보이는 이름을 거부합니다. 자세한 규칙은 [정의된 이름](../api-reference/advanced.md#정의된-이름)을 참고하세요.

### 스트림 쓰기의 스타일 ID

1.0은 스트림으로 쓴 셀, 행, 열의 스타일 ID를 검사하지 않고 그대로 저장했습니다. 그래서 스타일시트에 없는 스타일을 가리키는 파일이 만들어질 수 있었습니다. 1.1은 이 ID를 저장할 때 검사합니다.

`applyStreamWriter`/`apply_stream_writer`는 아직 등록되지 않은 스타일 ID를 쓴 writer도 받아들입니다. 저장할 때 스트림으로 쓴 셀, 행, 열 가운데 하나라도 존재하지 않는 스타일 ID를 쓰고 있으면, 모든 저장 메서드(`save`, `writeBuffer`와 각각의 동기 버전, 비밀번호 저장 포함)가 아무것도 쓰기 전에 `style not found` 오류로 실패합니다. 대상 경로에 이미 있던 파일은 바뀌지 않습니다. 오류 메시지에는 빠진 ID 가운데 가장 큰 값이 들어갑니다.

```typescript
const writer = wb.newStreamWriter('Report');
writer.writeRowWithStyle(1, ['Total'], 1); // 스타일 1은 아직 없습니다
wb.applyStreamWriter(writer);              // 성공합니다

wb.addStyle({ font: { bold: true } });     // 스타일 1을 등록합니다
await wb.save('report.xlsx');              // 등록하지 않았다면 'style not found: 1'로 실패합니다
```

불러온 파일 안에 있는 스타일 인덱스는 1.0과 같이 그대로 다시 씁니다.

**영향 범위:** 스트림 쓰기에서 등록하지 않은 스타일 ID를 쓰던 코드입니다. 1.0에서는 저장이 성공했지만 1.1에서는 실패합니다.

**대응:** 스트림에 쓰는 스타일 ID를 모두 `addStyle`로 등록한 뒤 저장하세요.

### 저장되는 텍스트

- XML에 담을 수 없는 문자는 셀 텍스트와 메모 텍스트에서 `_x0001_` 형식의 escape로 저장하고, 그 밖의 필드에서는 제거합니다.
- `_x0041_`처럼 escape 형태를 띤 텍스트는 `_x005F_x0041_`로 저장하므로 다시 읽어도 바뀌지 않습니다.
- carriage return은 `&#13;`로 저장합니다.
- 스트림 쓰기는 제어 문자를 버리지 않고 escape해서 저장합니다.

SheetKit은 이렇게 저장한 값을 모두 원래 텍스트로 다시 읽습니다. 규칙은 [텍스트와 오류 값 규칙](../api-reference/cell.md#텍스트와-오류-값-규칙)에 있습니다.

### Symbolic link를 통한 저장

저장 경로가 symbolic link이면 link가 가리키는 대상도 같은 워크북 형식의 확장자를 가져야 합니다. 디렉터리처럼 일반 파일이 아닌 대상에는 저장하지 않습니다. 더 엄격하게 하려면 `followSymlinks: false`(Rust: `SaveSymlinkPolicy::Refuse`)를 지정하세요. 자세한 내용은 [Symbolic link와 대상 디렉터리](../api-reference/workbook.md#symbolic-link와-대상-디렉터리)에 있습니다.

**영향 범위:** 확장자가 다른 파일을 가리키는 link로 저장하던 코드입니다.

**대응:** link 대상의 확장자를 맞추거나 실제 경로로 저장하세요.

### 그 밖의 저장 변경

- lazy 방식으로 연 워크북의 원본 파일이 그 자리에서 다시 쓰였으면 다음 저장이 실패합니다.
- 중복된 content type 항목은 하나로 합칩니다.
- 이미지의 MIME 타입이 확장자의 기본 타입과 다르면 override 항목을 추가합니다.
- `deleteChart`는 다른 drawing이 아직 쓰고 있는 차트 part를 남겨 둡니다.
- 이름이 잘못된 메모 part와 VML part는 저장할 때 이름을 바꿉니다.

### 스타일 테이블 크기 제한

`addStyle`/`add_style`과 `setConditionalFormat`/`set_conditional_format`은 검사하는 스타일 테이블 중 하나라도 항목이 130,860개를 넘으면 `cell styles exceeded` 오류로 실패하고 워크북을 바꾸지 않습니다. 이 값은 SheetKit이 허용하는 셀 서식 최대 개수(65,430)의 두 배입니다. 검사하는 테이블은 [스타일](../api-reference/style.md)에 있습니다.

### ZIP 항목의 수정 시각

ZIP 항목의 수정 시각은 항상 1980-01-01 00:00입니다. 기본 빌드는 이미 이렇게 동작했습니다. zip crate의 `time` feature를 켠 빌드도 더 이상 현재 시각을 쓰지 않으므로, 같은 워크북을 두 번 저장하면 바이트가 같습니다.

## Node.js API

### `SheetData` 행의 열 위치

sparse 버퍼로 만든 `SheetData`의 `getRow`, `toArray`, `rows`는 열 위치를 유지하는 배열을 반환합니다. 열 `c`의 값은 인덱스 `c - minCol`에 있고, 빈 셀은 `null`입니다. 1.0은 값이 있는 셀만 앞으로 모아 반환했습니다.

```typescript
// A1 = 'a', C1 = 'c'
const sheet = new SheetData(wb.getRowsBuffer('Sheet1'));
sheet.getRow(1);
// 1.0: ['a', 'c']
// 1.1: ['a', null, 'c']
```

`toArray()`와 `rows()`는 결과 배열의 칸 수가 10,000,000과 값이 있는 셀 수의 4배 중 큰 값을 넘으면 리소스 제한 오류를 던집니다. 멀리 떨어진 셀 몇 개 때문에 큰 배열이 만들어지지 않게 하기 위해서입니다.

**영향 범위:** `SheetData` 행을 값 목록으로 다루던 코드입니다.

**대응:** 배열 인덱스를 열 번호로 해석하고 `null`을 건너뛰세요. 셀이 드문드문 있는 큰 시트에는 `occupiedRows()`를 사용하세요.

### CSV와 HTML의 열 위치

sparse 시트에서도 `toCSV`와 `toHTML`은 열 위치를 유지합니다. CSV는 빈 열마다 빈 필드를 쓰고, HTML은 빈 셀을 넣습니다.

```typescript
// A1 = 'a', C1 = 'c'
wb.toCSV('Sheet1');
// 1.0: 'a,c'
// 1.1: 'a,,c'
```

**영향 범위:** sparse CSV나 HTML 출력을 바이트 단위로 비교하던 테스트, 그리고 열 이동을 직접 보정하던 코드입니다.

**대응:** 기대값을 갱신하고 보정 코드를 지우세요.

### `getRowsBufferV2`와 문자열 참조

`getRowsBufferV2`는 기본적으로 1.0과 같은 버전 2 형식을 반환합니다. 새 옵션 `stringReferences: true`(Node.js `TraversalOptions`)나 `TraversalOptions::with_string_references(true)`(Rust)를 지정하면, 여러 셀이 쓰는 shared string을 한 번만 저장하고 이후 셀에는 4바이트 참조(셀 타입 `0x08`)를 저장합니다. 참조가 하나라도 있으면 헤더 버전이 3이 되고, 반복되는 문자열이 없으면 옵션을 켜도 버전 2로 저장됩니다.

```typescript
const bufV2 = wb.getRowsBufferV2('Sheet1');                              // 헤더 버전 2
const bufV3 = wb.getRowsBufferV2('Sheet1', { stringReferences: true }); // 반복 문자열이 있으면 버전 3
```

`SheetData`, SheetKit에 포함된 디코더, `setSheetDataBuffer`는 두 버전을 모두 읽습니다. SheetKit 자체 읽기 API(`getRows`, `getRowsIterator`, `toJSON`, `toCSV`, `toHTML`)는 내부적으로 문자열 참조를 사용하지만, 반환하는 값은 바뀌지 않습니다.

**영향 범위:** `getRowsBufferV2` 버퍼를 직접 작성한 디코더나 SheetKit 1.0의 디코더로 읽는 코드입니다. 기본값을 쓰면 영향이 없습니다.

**대응:** `stringReferences`를 켜려면 직접 작성한 디코더가 셀 타입 `0x08`을 처리하거나 버전 3을 거부하도록 고치세요. SheetKit 1.0의 디코더는 버전 3을 거부합니다. 형식은 [아키텍처](../architecture.md)에 있습니다.

### `setSheetDataBuffer`와 디코더

- sparse v1 버퍼의 빈 셀 레코드는 더 이상 셀을 지우지 않습니다. 모든 형식에서 빈 셀 레코드는 무시됩니다.
- 길이가 0인 버퍼, 0이나 1이 아닌 불리언 값, dense v1이나 v2 버퍼의 빈 행 표시는 오류가 됩니다.
- Rust 디코더와 TypeScript 디코더는 같은 버퍼를 받아들입니다. 문자열 테이블의 모든 항목은 올바른 UTF-8이어야 하며, 빈 버퍼는 16바이트 헤더만으로 만듭니다.
- `SharedArrayBuffer`를 사용하는 Buffer는 별도의 복사본에서 디코딩하므로, 호출 중에 Worker가 공유 메모리를 바꿔도 결과가 바뀌지 않습니다. 일반 Buffer는 지금처럼 복사 없이 디코딩합니다.

**영향 범위:** 버퍼를 직접 만들어 `setSheetDataBuffer`에 넘기거나, 빈 셀 레코드로 셀을 지우던 코드입니다.

**대응:** 셀을 지울 때는 `setCellValue`에 `null`을 넘기세요. 버퍼 생성 코드가 위 규칙을 지키는지 확인하세요.

### 인수와 오류

- 옵션, 제한, 셀 값 객체는 자체 속성만 읽습니다. 프로토타입에서 상속된 속성은 클래스의 getter를 포함해 무시합니다. 그래서 애플리케이션의 다른 곳에서 `Object.prototype`이 오염되어도 열기 옵션, 저장 제한, 스타일 필드, 캐시된 수식 결과가 바뀌지 않습니다. 자체 속성의 getter는 네이티브 호출 전에 실행됩니다.
- Buffer 인수(`openBuffer*`, `addImage`, `setSheetDataBuffer`)는 다른 인수를 모두 읽은 뒤에 읽습니다. getter가 Buffer의 메모리를 detach, transfer하거나 줄이면 호출은 이미 해제된 메모리가 아니라 그 이후의 Buffer(대개 빈 Buffer)를 봅니다.
- `type` 필드가 나머지 필드와 맞지 않는 셀 값 객체는 오류를 던집니다.
- 짝이 없는 UTF-16 서로게이트가 든 비밀번호는 오류를 던집니다.
- 오류 메시지에 되풀이되는 값(시트 이름, 표 이름, enum 값, 수식 변환 오류의 셀 텍스트 등)은 앞 64자까지만 넣고 `...`를 붙이며, 제어 문자는 `\u{..}` 형식으로 escape합니다. Rust와 Node.js는 같은 메시지를 만듭니다.
- Rust 내부에서 panic이 일어나면 프로세스가 끝나지 않고 JavaScript 오류가 발생합니다. 이때 해당 인스턴스는 버리세요. 자세한 내용은 [알려진 제한 사항](./known-limitations.md#네이티브-panic은-javascript-오류가-되며-해당-인스턴스는-버려야-합니다)에 있습니다.

**영향 범위:** 클래스 인스턴스나 상속으로 옵션을 넘기던 코드, 오류 메시지 전체를 비교하던 코드입니다.

**대응:** 옵션은 일반 객체 리터럴로 넘기고, 오류는 메시지 전체 대신 오류 종류로 구분하세요.

## Rust API

새 공개 필드가 추가되었습니다.

- `OpenLimits::parsed_element_bytes`
- `FormulaLimits::per_formula_read_bytes`, `per_formula_output_bytes`, `operation_read_bytes`
- `OpenOptions::require_authenticated_encryption`(`encryption` feature)

모든 필드를 나열하고 `..Default::default()`를 쓰지 않은 struct literal은 컴파일되지 않습니다.

```rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_range_cells: 1 << 20,
    ..FormulaLimits::default()
};
wb.calculate_all_with_limits(limits)?;
```

`sheetkit-zip`을 직접 사용한다면 `ZipArchive::extract`를 쓸 때 `extract` feature를, AES로 암호화된 ZIP entry를 읽을 때 `aes-crypto` feature를 켜세요. `aes-crypto`는 더 이상 기본 feature가 아닙니다.

## CSV와 CLI 출력

### CSV 인용

기본 CSV 출력(spreadsheet-safe 수식 정책)은 Rust, CLI, Node.js 모두에서 `;`나 TAB이 들어 있는 필드도 따옴표로 감쌉니다. 목록 구분자로 `;`를 쓰는 스프레드시트에서도 필드가 나뉘지 않게 하기 위해서입니다. Node.js에서 쉼표가 아닌 구분자를 지정하면 `,`가 들어 있는 필드도 따옴표로 감쌉니다. 이전 동작이 필요하면 `CsvFormulaPolicy::RawExchange` 또는 `formulaPolicy: 'raw-exchange'`를 지정하세요. 이 정책은 수식 텍스트 중화도 함께 끄므로 신뢰할 수 있는 데이터에만 사용하세요.

### 큰 정수

2^53 이상의 정수는 CSV, CLI, SVG 출력에서 모든 자릿수를 표시합니다. 1.0은 i64 범위를 넘는 값을 모두 `9223372036854775807`로 출력했습니다.

### 터미널 출력

- stdout이 터미널이면 `read -f csv`는 제어 문자와 보이지 않는 서식 문자를 escape하고, escape한 출력이 64 MiB를 넘으면 오류로 멈춥니다. 파이프나 파일로 보내는 CSV는 바뀌지 않습니다.
- 사람이 읽는 출력과 `-f json` 출력은 출력 대상과 관계없이 양방향 제어 문자와 보이지 않는 서식 문자를 escape합니다. JSON은 이 문자를 `\uXXXX` escape로 쓰므로 파싱하면 원래 값과 같습니다. 자세한 내용은 [CLI](./cli.md#read)에 있습니다.

**영향 범위:** CLI 출력을 바이트 단위로 비교하던 스크립트입니다.

**대응:** 원래 바이트가 필요한 CSV는 파이프나 파일로 받으세요. JSON은 파싱한 값을 비교하세요.

## 새 옵션과 제한

Node.js는 옵션 숫자가 유한하고 음수가 아닌 안전한 정수인지 확인하고, 상한은 Rust가 검사합니다. 상한을 넘는 값은 리소스 제한 오류로 거부됩니다.

### 열기

| Rust | Node.js | 기본값 | 상한 | 설명 |
| --- | --- | --- | --- | --- |
| `OpenLimits::parsed_element_bytes`, `OpenOptions::max_parsed_element_bytes` | `maxParsedElementBytes` | 1 GiB | 4 GiB | XML에서 파싱한 목록 요소(shared strings, styles, relationships 등의 테이블)가 차지하는 메모리입니다. 워크시트의 행과 셀은 포함하지 않습니다. |

이 제한은 열기 한 번이나 lazy 시트 로드 한 번에 적용되며, 1바이트 이상이어야 합니다(0은 거부됩니다). 넘으면 category `xml`, dimension `retained_bytes`인 리소스 제한 오류가 발생합니다. 1.0에는 이 제한이 없었습니다. 1,048,576행 × 텍스트 열 8개가 모두 서로 다른 값인 시트(shared string 약 840만 개)는 이 한도 가운데 약 604 MB를 사용합니다.

```typescript
const wb = await Workbook.open('large.xlsx', { maxParsedElementBytes: 2 * 1024 ** 3 });
```

```rust
let opts = OpenOptions::new().max_parsed_element_bytes(2 * 1024 * 1024 * 1024);
let wb = Workbook::open_with_options("large.xlsx", &opts)?;
```

다음 기본값은 1.0과 같습니다: 입력 128 MiB, ZIP entry 4,096개, entry 하나와 XML part 하나에 각각 256 MiB, 합계 512 MiB, 압축 비율 100.

다음 값은 고정되어 있으며 바꿀 수 없습니다: 목록 내용을 건너뛰는 동안 버퍼에 담는 XML 이벤트 4,194,304개, EOCD 레코드 검색 범위 65,557바이트, [XML 구조 제한](#xml-구조-제한)의 값.

### 수식 계산

`FormulaLimits`는 Node.js의 `calculateAll`, `evaluateFormula`, `setCellFormula`, `fillFormula`와 Rust의 `calculate_all_with_limits`, `evaluate_formula_with_limits`, `set_cell_formula_with_limits`, `fill_formula_with_limits`에 적용됩니다. Node.js 필드 이름은 Rust 이름의 camelCase입니다(예: `operation_read_bytes` → `operationReadBytes`). `per_formula_*` 필드는 수식 하나에, `operation_*` 필드는 작업 하나 전체에 누적으로 적용됩니다.

기본값은 큰 정상 워크북을 처리할 수 있게 정했습니다. 예를 들어 노드 16개 안팎의 수식 1,000,000개, 10,000행 범위를 대상으로 한 `SUMIF` 수식 10,000개, 수천 행을 대상으로 한 `VLOOKUP`, `COUNTIF`, `INDEX`/`MATCH`, 30바이트 수식을 200,000행에 채우는 `fillFormula`가 기본값 안에서 동작합니다.

| 필드 | 기본값 | 상한 | 설명 |
| --- | --- | --- | --- |
| `per_formula_input_bytes` | 32,768 | 65,536 | 수식 하나의 텍스트 길이(변경 없음) |
| `per_formula_nesting_depth` | 64 | 128 | 중첩 깊이. Excel 한도는 64입니다(변경 없음) |
| `per_formula_binary_chain_depth` | 512 | 4,096 | 이어진 이항 연산자 수(변경 없음) |
| `per_formula_tokens` | 16,384 | 65,536 | 수식 하나의 token 수(변경 없음) |
| `per_formula_ast_nodes` | 16,384 | 32,768 | 수식 하나의 구문 트리 노드 수(변경 없음) |
| `per_formula_read_bytes`(신규) | 256 MiB | 4 GiB | 수식 하나를 평가하는 동안 셀에서 복사해 보관하는 값의 메모리(펼친 범위 포함) |
| `per_formula_output_bytes`(신규) | 1 MiB | 64 MiB | 수식 하나가 만들 수 있는 가장 큰 텍스트 값. Excel 셀의 최대 길이(32,767자)가 약 10번 들어갑니다 |
| `operation_input_bytes` | 256 MiB(1.0: 4 MiB) | 4 GiB | 한 작업에서 읽는 수식 텍스트 전체 |
| `operation_tokens` | 268,435,456(1.0: 1,048,576) | 4,294,967,296 | 한 작업의 token 수 |
| `operation_ast_nodes` | 16,777,216(1.0: 1,048,576) | 67,108,864 | 한 계산 동안 보관하는 구문 트리 노드 수 |
| `operation_range_cells` | 268,435,456(1.0: 131,072) | 4,294,967,296 | 범위 참조가 방문하는 셀 수 |
| `operation_dependency_edges` | 67,108,864(1.0: 524,288) | 1,073,741,824 | 수식 셀 사이의 참조 수 |
| `operation_ready_queue_ops` | 8,388,608(1.0: 524,288) | 33,554,432 | 수식 하나당 2회. 파싱 전에 검사하므로 한 계산은 최대 4,194,304개의 수식을 다룹니다 |
| `operation_evaluation_steps` | 67,108,864(1.0: 1,048,576) | 1,073,741,824 | 평가 단계 수 |
| `operation_match_work` | 4,294,967,296(1.0: 1,048,576) | 68,719,476,736 | 와일드카드와 조건 비교 작업량 |
| `operation_output_bytes` | 1 GiB(1.0: 16 MiB) | 16 GiB | 한 작업이 만드는 모든 텍스트. 중간 값과 수식 편집 결과를 포함합니다 |
| `operation_read_bytes`(신규) | 4 GiB | 64 GiB | 한 작업에서 수식 계산을 위해 셀에서 복사하는 텍스트 전체 |

표에 대한 참고 사항은 다음과 같습니다.

- 새 필드 `per_formula_output_bytes` 때문에 1 MiB보다 큰 텍스트 값 하나를 만드는 수식은 이제 실패합니다.
- `operation_dependency_edges`는 이제 수식 셀 사이의 참조만 셉니다. 값만 있는 셀을 가리키는 일반 범위는 셀마다 세지 않으므로, `SUM(B$1:B2)` 같은 누적 합계 수식이 늘어나도 사용량이 제곱으로 늘지 않습니다.
- 상한을 넘는 값을 지정하면 리소스 제한 오류로 거부됩니다.
- `per_formula_*` 필드의 상한은 1.0과 같습니다. `operation_*` 필드의 상한은 모두 1.0보다 높아졌으므로, 1.0에서 거부되던 값이 이제 받아들여질 수 있습니다.

제한을 넘으면 category, dimension, limit, observed, stage를 담은 리소스 제한 오류가 발생합니다. 새 필드의 dimension은 다음과 같습니다.

| 제한 | dimension |
| --- | --- |
| `per_formula_read_bytes` | `retained_bytes` |
| `per_formula_output_bytes`, `operation_read_bytes` | `output_bytes` |
| 수식 개수(수식당 ready queue 2회) | `operation_count`. 수식을 파싱하기 전에 발생합니다 |

```typescript
wb.calculateAll({ operationRangeCells: 1_048_576, operationReadBytes: 256 * 1024 * 1024 });
```

### 그 밖의 제한

1.1에서 추가된 다음 제한은 따로 표시한 것 외에는 고정값입니다.

| 대상 | 제한 |
| --- | --- |
| 반복 데이터를 복사하는 getter(그림, 메모, 조건부 서식) | 호출당 256 MiB |
| 숫자 서식 코드 | 4,096바이트보다 길면 General로 표시 |
| `addStyle`, `setConditionalFormat`이 검사하는 스타일 테이블 | 130,860개 |
| 하이퍼링크 대상과 표시 텍스트 / 툴팁 | 2,084 / 255 UTF-16 code unit |
| `SheetData` 위치 배열 | 10,000,000과 값이 있는 셀 수의 4배 중 큰 값 |
| CLI 터미널 CSV 출력(escape 후) | 64 MiB |
| 오류 메시지에 되풀이되는 값 | 64자 |

## 옵션으로 켜는 기능

다음 기능은 1.1에서 추가되었으며 기본 동작을 바꾸지 않습니다.

| 기능 | Rust | Node.js |
| --- | --- | --- |
| JSON 가져오기의 수식 객체 처리 | 해당 없음 | `fromJSON`의 `formulas: 'reject' \| 'text'`(기본값 `'allow'`) |
| 하이퍼링크 scheme allowlist | `HyperlinkPolicy::check`(예: `HyperlinkPolicy::web()`)로 쓰기 전에 검사 | `setCellHyperlink`의 네 번째 인수 `{ allowedSchemes }` |
| 인증된 암호화만 허용 | `OpenOptions::require_authenticated_encryption` | `requireAuthenticatedEncryption` |
| symbolic link 거부 | `SaveSymlinkPolicy::Refuse` | `followSymlinks: false` |
| v2 버퍼의 문자열 참조 | `TraversalOptions::with_string_references` | `stringReferences` |
| StreamWriter의 임시 파일 즉시 해제 | `StreamWriter`를 drop | `newStreamWriter`가 반환한 writer의 `close()` 또는 `using` 선언 |

`fromJSON`은 `"=1+1"` 같은 일반 문자열을 항상 텍스트로 저장합니다. `formulas` 옵션은 `{ type: 'formula', formula }` 객체를 실제 수식으로 쓸지(`'allow'`), 오류로 거부할지(`'reject'`), 수식 원문을 텍스트로 저장할지(`'text'`) 정합니다. 각 기능의 자세한 내용은 [데이터 기능](../api-reference/data-features.md)(JSON, 하이퍼링크), [고급 기능](../api-reference/advanced.md#파일-암호화)(암호화, StreamWriter), [워크북](../api-reference/workbook.md)(저장, 버퍼) 레퍼런스에 있습니다.

## 신뢰할 수 없는 파일 다루기

1.1의 수식 제한 기본값은 큰 정상 워크북에 맞춰져 있습니다. 이 기본값으로 악의적인 파일에 `calculateAll`을 실행하면 제한에 걸리기 전까지 약 5 GB의 메모리를 추가로 쓰고 CPU를 수십 초 동안 사용할 수 있습니다. 메모리가 적은 환경에서 신뢰할 수 없는 파일의 수식을 계산하는 서비스는 더 낮은 제한을 지정하세요.

위 표의 1.0 기본값이 보수적인 기준이 됩니다. 다만 이 값으로는 평범한 워크북도 상당수 거부되므로 실제 파일로 먼저 시험해 보세요. 1.1에서 추가된 세 필드는 지정하지 않으면 기본값을 그대로 씁니다.

```rust
use sheetkit::FormulaLimits;

let conservative = FormulaLimits {
    operation_input_bytes: 4 * 1024 * 1024,
    operation_tokens: 1_048_576,
    operation_ast_nodes: 1_048_576,
    operation_range_cells: 131_072,
    operation_dependency_edges: 524_288,
    operation_ready_queue_ops: 524_288,
    operation_evaluation_steps: 1_048_576,
    operation_match_work: 1_048_576,
    operation_output_bytes: 16 * 1024 * 1024,
    ..FormulaLimits::secure_default()
};
wb.calculate_all_with_limits(conservative)?;
```

```typescript
const conservative = {
  operationInputBytes: 4 * 1024 * 1024,
  operationTokens: 1_048_576,
  operationAstNodes: 1_048_576,
  operationRangeCells: 131_072,
  operationDependencyEdges: 524_288,
  operationReadyQueueOps: 524_288,
  operationEvaluationSteps: 1_048_576,
  operationMatchWork: 1_048_576,
  operationOutputBytes: 16 * 1024 * 1024,
};
wb.calculateAll(conservative);
```

그 밖에 다음 설정도 함께 검토하세요.

- 하이퍼링크 대상이 외부 입력에서 온다면 scheme allowlist를 적용하세요.
- JSON을 가져올 때는 `formulas: 'reject'` 또는 `'text'`를 지정하세요.
- 무결성 검사가 필요한 암호화 파일에는 `requireAuthenticatedEncryption`을 켜세요.
- 다른 사용자가 쓸 수 있는 디렉터리에 저장할 때는 `followSymlinks: false`를 지정하세요.
- 열기 제한(`maxOuterInputBytes`, `maxParsedElementBytes` 등)은 처리할 파일 크기에 맞게 낮출 수 있습니다.
