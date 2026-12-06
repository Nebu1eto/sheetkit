마이그레이션 가이드: Async-First Lazy-Open
==========================================

이 가이드는 Node.js(`@sheetkit/node`) 패키지의 async-first lazy-open
리팩터링에서 바뀐 동작과 새로 추가된 API를 다룹니다. Rust 크레이트 API는 영향을
받지 않습니다.

이 문서는 `0.5.0` 이전 버전에서 `0.5.0` 이상으로 업그레이드할 때 적용됩니다.
이후 메이저 버전 변경 사항은
[0.5.1에서 1.0으로 마이그레이션](./migration-v1.md)과
[1.0에서 1.1로 마이그레이션](./migration-v1-1.md)을 참고하세요.


변경 사항 요약
--------------

### 호환성이 깨지는 변경 사항

1.  **기본 읽기 모드 변경**: `Workbook.open()`의 기본값이 모든 시트를 즉시
    파싱하는 대신 `readMode: 'lazy'`로 바뀌었습니다.
2.  **보조 파트의 지연 로드 기본 적용**: 메모, 차트, 이미지 같은 보조 파트는
    열기 시점이 아니라 처음 접근할 때(`auxParts: 'deferred'`) 로드됩니다.
3.  **`parseMode` 지원 중단 예정(deprecated)**:
    `readMode`(`'eager' | 'lazy' | 'stream'`)가
    `parseMode`(`'full' | 'readfast'`)를 대체합니다. `readMode`를 생략하고
    `parseMode`를 전달하면 기존 모드에 맞게 자동 변환되지만, 새 코드에서는
    `readMode`를 사용하세요.

### 새로운 API

1.  `ReadMode`(`'eager' | 'lazy' | 'stream'`)와
    `AuxParts`(`'eager' | 'deferred'`) 타입
2.  `readMode`, `auxParts`, `sheets`, `sheetRows`를 포함하는 확장된
    `OpenOptions` 인터페이스
3.  `Workbook.openSheetReader(sheet, opts?)`: `getRowsIterator()`의 비동기
    순방향 스트리밍 대안으로, `for await...of`를 지원하는 `SheetStreamReader`를
    반환합니다.
4.  `getRowsBufferV2(sheet)`: 문자열을 인라인으로 저장해 점진적 디코딩에 적합한
    v2 raw 버퍼

`getRowsIterator()`는 제거되지 않고 기존처럼 동작합니다. `openSheetReader()`는
메모리를 일정량 이하로 유지하면서 순방향 스트리밍을 처리하는 새로운 대안입니다.


ReadMode 매핑
-------------

다음 표는 기존 `parseMode` 값과 새로운 `readMode` 값의 대응 관계 및 열기 동작을
정리한 것입니다.

| 이전 (`parseMode`) | 이후 (`readMode`) | 동작                                                                                                                                                                                    |
| ------------------ | ----------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `'full'`           | `'eager'`         | 열 때 모든 시트와 보조 파트를 파싱합니다. 이전 기본 동작과 같습니다.                                                                                                                    |
| `'readfast'`       | `'lazy'`          | 열 때는 ZIP 인덱스와 메타데이터만 파싱합니다. 시트 XML은 `getRows()` 등으로 처음 접근할 때 파싱합니다.                                                                                  |
| (해당 없음)        | `'stream'`        | 열기 단계에서는 `'lazy'`와 동일하게 동작하며(시트 로드를 지연하고 보조 파트의 즉시 파싱을 건너뜀), `openSheetReader()`와 함께 사용하면 메모리를 제한한 채 순방향 스트리밍으로 읽습니다. |

### 이전 (v0.4)

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', {
  parseMode: 'readfast',
  sheetRows: 1000,
});
~~~~

### 이후 (v0.5)

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', {
  readMode: 'lazy',
  sheetRows: 1000,
});
~~~~

이전에 `parseMode: 'full'`을 썼거나 `parseMode`를 생략했다면
`readMode: 'eager'`가 같은 동작을 합니다. 다만 열기 지연 시간과 메모리 사용량을
줄이려면 `readMode: 'lazy'`로 전환하는 편이 좋습니다. Lazy 모드는 필요한 시점에
시트를 자동으로 불러오므로, 기존 코드 대부분은 추가 수정 없이 그대로 동작합니다.


OpenOptions 변경 사항
---------------------

새로운 타입 인터페이스인 `OpenOptions`는 기존 필터링·아카이브 옵션에
`readMode`와 `auxParts`를 추가했습니다.

~~~~ typescript
interface OpenOptions {
  readMode?: 'lazy' | 'stream' | 'eager'; // 기본값: 'lazy'
  auxParts?: 'deferred' | 'eager';        // 기본값: 'deferred'
  sheets?: string[];
  sheetRows?: number;
  maxUnzipSize?: number;
  maxZipEntries?: number;
}
~~~~

기존 `JsOpenOptions`와의 주요 차이점은 다음과 같습니다.

 -  `parseMode`는 지원 중단 예정입니다. 대신 `readMode`를 사용하세요.
    `readMode`를 생략하면 `parseMode: 'full'`은 `'eager'`로,
    `parseMode: 'readfast'`는 `'lazy'`로 변환됩니다.
 -  `auxParts`가 새로 추가되었습니다. 메모, 차트, 이미지 같은 보조 파트를 열 때
    파싱할지(`'eager'`), 처음 접근할 때 자동으로 불러올지(`'deferred'`)
    제어합니다.
 -  기존 `JsOpenOptions` 필드(`sheets`, `sheetRows`, `maxUnzipSize`,
    `maxZipEntries`)는 변경 없이 그대로 지원됩니다.

### AuxParts 정책

`auxParts`가 기본값인 `'deferred'`이면 `open()`을 호출할 때 메모, 차트, 이미지,
피벗 테이블 같은 보조 파트를 파싱하지 않습니다. 대신 `getComments()`나
`getPivotTables()`처럼 해당 파트가 필요한 메서드를 처음 호출할 때 자동으로
불러옵니다.

셀 데이터만 읽는 워크로드에서는 이 방식으로 열기 지연 시간과 메모리 사용량을
줄일 수 있습니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// Deferred(기본값): open() 시 메모를 파싱하지 않습니다.
const wb = await Workbook.open('report.xlsx');
// 처음 접근할 때 메모를 불러옵니다.
const comments = wb.getComments('Sheet1');

// Eager: open() 시 모든 파트를 파싱합니다(이전 동작).
const wb2 = await Workbook.open('report.xlsx', { auxParts: 'eager' });
~~~~


스트리밍 리더 마이그레이션
--------------------------

### 기존 방식: `getRowsIterator()`

`getRowsIterator()`는 계속 지원되지만, 동기 제너레이터이므로 전체 시트 버퍼를
먼저 메모리에 만든 뒤 행을 하나씩 반환합니다. JavaScript 객체 수의 최댓값은
줄어들지만 Rust 측 최대 메모리 사용량은 줄어들지 않습니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = Workbook.openSync('large.xlsx');
for (const row of wb.getRowsIterator('Sheet1')) {
  process(row);
}
~~~~

### 새로운 대안: `openSheetReader()`

`openSheetReader()`가 반환하는 `SheetStreamReader`는 전체 시트를 메모리에
올리지 않고 ZIP 엔트리에서 행을 배치 단위로 직접 읽습니다. 메모리 사용량은 배치
크기에 비례하는 수준으로 제한됩니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', { readMode: 'stream' });
const reader = await wb.openSheetReader('Sheet1', { batchSize: 500 });

for await (const batch of reader) {
  for (const row of batch) {
    process(row);
  }
}
~~~~

`getRowsIterator()`와 달라진 점은 다음과 같습니다.

 -  `openSheetReader()`는 비동기 메서드이며 `SheetStreamReader`를 반환합니다.
 -  리더는 비동기 반복자 프로토콜(`for await...of`)을 구현합니다.
 -  반복할 때마다 단일 행이 아니라 행 배열(배치)을 반환합니다.
 -  한 번에 하나의 배치만 메모리에 유지하므로 메모리 사용량이 일정 범위로
    제한됩니다.
 -  리소스를 일찍 해제하려면 `await reader.close()`를 호출하세요. 끝까지 읽으면
    `for await` 루프가 자동으로 닫습니다.

### 수동 배치 제어

호출마다 배치 크기를 바꾸거나 `for await` 루프 밖에서 조기 종료해야 한다면
`reader.next()`를 사용하세요.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', { readMode: 'stream' });
const reader = await wb.openSheetReader('Sheet1');

while (true) {
  const batch = await reader.next(1000); // 호출당 배치 크기 지정
  if (batch === null) break;
  for (const row of batch) {
    process(row);
  }
}

await reader.close();
~~~~


Raw 버퍼 V2
-----------

`getRowsBufferV2()`는 별도의 전역 문자열 테이블을 두지 않고 문자열 데이터를
인라인으로 담은 v2 바이너리 버퍼를 만듭니다. 덕분에 커스텀 디코더가 모든
문자열을 미리 만들지 않고도 행 단위로 점진적으로 디코딩할 수 있습니다.

v1 형식(`getRowsBuffer()`)도 계속 사용할 수 있으며 그대로 지원됩니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('report.xlsx');

// V1(변경 없음)
const bufV1 = wb.getRowsBuffer('Sheet1');

// V2(신규): 점진적 디코더용 인라인 문자열 포함
const bufV2 = wb.getRowsBufferV2('Sheet1');
~~~~

커스텀 스트리밍 디코더를 구현하거나 행을 점진적으로 디코딩해야 할 때 v2를
사용하세요. 일반적인 상황에서는 상위 수준 API(`getRows()`, `getRowsRaw()`,
`SheetData`)가 형식을 자동으로 선택합니다.


Copy-on-Write 저장
------------------

`lazy` 모드로 연 워크북은 copy-on-write 저장 파이프라인을 사용합니다. 일부
시트만 수정하고 저장하면, 수정하지 않은 시트의 XML은 파싱하거나 다시 직렬화하지
않고 원본 ZIP 엔트리에서 그대로 복사합니다.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// 대용량 워크북을 열어 시트 하나만 수정한 뒤 저장합니다.
const wb = await Workbook.open('100-sheets.xlsx');
wb.setCellValue('Sheet1', 'A1', 'Updated');
await wb.save('output.xlsx');
// Sheet1만 다시 직렬화하고 나머지 99개 시트는 그대로 복사합니다.
~~~~

시트별 변경 여부 플래그가 수정 내역을 자동으로 추적하므로 별도의 코드 변경이
필요하지 않습니다.


전체 마이그레이션 체크리스트
----------------------------

1.  `parseMode: 'full'`을 `readMode: 'eager'`로 바꾸거나, 기본 `'lazy'` 모드를
    쓰려면 옵션을 제거하세요.
2.  `parseMode: 'readfast'`를 `readMode: 'lazy'`로 바꾸세요.
3.  메모리를 제한한 스트리밍이 필요하면 `getRowsIterator()`를
    `openSheetReader()`와 비동기 반복으로 전환하세요.
4.  연 직후 모든 보조 파트가 파싱되어 있어야 한다면 열기 옵션에
    `auxParts: 'eager'`를 추가하세요.
5.  Lazy 모드가 시트를 필요할 때 자동으로 불러오는 상태에서 셀 접근 메서드가
    기대대로 동작하는지 확인하세요.
6.  임의 셀 접근이 필요 없는 대용량 파일에는 `readMode: 'stream'`과
    `openSheetReader()` 조합을 검토하세요.


호환성 참고
-----------

 -  `sheetRows`, `sheets`, `maxUnzipSize`, `maxZipEntries` 필드를 포함한 기존
    `JsOpenOptions`는 모든 열기 메서드에서 계속 지원됩니다. `parseMode`는 지원
    중단 예정이며, `readMode`를 생략했을 때는 여전히 `'full'`이 `'eager'`로,
    `'readfast'`가 `'lazy'`로 자동 변환됩니다.
 -  `getRowsIterator()`는 여전히 존재하며 정상 동작합니다. 다만 메모리를
    제한하는 스트리밍이 필요할 때는 `openSheetReader()`를 권장합니다.
 -  `getRowsBuffer()`(v1)는 지원 중단되지 않으며 v1과 v2 형식이 함께 지원됩니다.
 -  모든 동기 메서드(`openSync`, `saveSync`, `openBufferSync`,
    `writeBufferSync`)는 변경 없이 계속 동작합니다.
