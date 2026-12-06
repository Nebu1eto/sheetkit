브라우저와 Web Worker
=====================

`@sheetkit/browser`는 웹 페이지와 모듈 Web Worker에서 SheetKit을 실행합니다.
`@sheetkit/node`와 동일한 TypeScript 래퍼 소스로 빌드하며, 같은 Rust 바인딩
크레이트를 WebAssembly(`wasm32-wasip1`)로 컴파일해 [emnapi]로 불러오므로 API가
동일합니다. WebAssembly 바이너리는 의존성으로 설치되는 `@sheetkit/wasm`
패키지가 제공합니다.

모듈은 단일 스레드로 동작하며, 교차 출처 격리(COOP/COEP 헤더)나
`SharedArrayBuffer`가 필요하지 않습니다.

[emnapi]: https://github.com/toyobayashi/emnapi


설치
----

npm으로 패키지를 설치하세요.

~~~~ bash
npm install @sheetkit/browser
~~~~

저장소의 `examples/web`은 모듈 워커에서 SheetKit을 실행하는 완전한 Vite 예제
애플리케이션입니다.


요구 사항과 브라우저 지원
-------------------------

`@sheetkit/browser`는 ESM 전용 패키지이며 최상위 `await`로 WebAssembly 모듈을
불러오므로, ES 모듈과 최상위 `await`, WebAssembly를 지원하는 브라우저가
필요합니다.

변경 사항마다 `pnpm test:browser`가 헤드리스 Chromium, Firefox,
WebKit(Playwright 기반)에서 교차 출처 격리 없이 일반 페이지와 모듈 Web Worker
양쪽의 브라우저 테스트를 실행합니다.

Playwright의 WebKit 빌드는 Safari와 다릅니다. macOS의 Safari와 iOS 시뮬레이터의
Mobile Safari에서도 페이지와 모듈 워커 수동 검사를 통과했지만 CI에는 포함되지
않았습니다. iOS 시뮬레이터는 Mac의 CPU와 엔진 빌드로 동작하므로 실제 기기의
동작을 보장하지 않습니다. 실제 iPhone·iPad, Android 브라우저, 다른 Safari
버전은 테스트하지 않았습니다.


기본 사용법
-----------

`Workbook`을 불러와 메모리에서 워크북을 읽고 씁니다.

~~~~ ts
import { Workbook } from '@sheetkit/browser';

const workbook = new Workbook();
workbook.setCellValue('Sheet1', 'A1', 'Name');
workbook.setCellValue('Sheet1', 'B1', 42);

const bytes: Uint8Array = workbook.writeBufferSync();
const reopened = Workbook.openBufferSync(bytes);
console.log(reopened.getCellValue('Sheet1', 'B1')); // 42
~~~~

`@sheetkit/browser`를 처음 import하면 `sheetkit.wasm`을 내려받아 컴파일하며, 이
패키지를 import하는 모든 모듈은 로드가 끝날 때까지 대기합니다. 버퍼만
디코딩하는 `SheetData`를 포함해 패키지에서 무엇을 import하든 모듈이 로드됩니다.


파일 열기와 다운로드
--------------------

브라우저에서는 주로 워크북을 바이트 배열로 읽고 내보냅니다. 사용자가
`<input type="file">`로 선택한 파일은 다음과 같이 읽습니다.

~~~~ ts
import { Workbook } from '@sheetkit/browser';

const input = document.querySelector<HTMLInputElement>('input[type=file]');

input?.addEventListener('change', async () => {
  const file = input.files?.[0];

  if (file === undefined) return;

  const workbook = Workbook.openBufferSync(new Uint8Array(await file.arrayBuffer()));
  console.log(workbook.sheetNames);
});
~~~~

HTTP 요청으로 워크북을 가져올 수도 있습니다.

~~~~ ts
const response = await fetch('/reports/sales.xlsx');
const workbook = Workbook.openBufferSync(new Uint8Array(await response.arrayBuffer()));
~~~~

워크북을 파일로 다운로드하게 하려면 바이트를 `Blob`으로 감싸 임시 링크를
클릭하세요.

~~~~ ts
const bytes = workbook.writeBufferSync();
const blob = new Blob([new Uint8Array(bytes)], {
  type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
});
const url = URL.createObjectURL(blob);
const link = document.createElement('a');

link.href = url;
link.download = 'report.xlsx';
link.click();
URL.revokeObjectURL(url);
~~~~

`new Uint8Array(bytes)`는 바이트를 새 `ArrayBuffer`에 복사합니다. TypeScript
DOM 타입이 `BlobPart`에 이러한 버퍼를 요구하기 때문입니다.


경로와 메모리 파일 시스템
-------------------------

브라우저에서는 로컬 디스크에 접근할 수 없습니다. `Workbook.openSync(path)`,
`Workbook.open(path)`, `workbook.saveSync(path)`처럼 경로를 받는 메서드는 모듈
내부의 메모리 파일 시스템에서 경로를 해석합니다. export된 `files` 객체로 이
파일 시스템에 바이트를 쓰고 읽으세요.

~~~~ ts
import { files, Workbook } from '@sheetkit/browser';

files.write('/input.xlsx', bytes);

const workbook = Workbook.openSync('/input.xlsx');
workbook.saveSync('/output.xlsx');

const output: Uint8Array = files.read('/output.xlsx');

console.log(files.exists('/output.xlsx'), files.list('/'));
files.remove('/input.xlsx');
~~~~

`files` 객체는 다음 다섯 가지 메서드를 제공합니다.

| 메서드                    | 동작                                      |
| ------------------------- | ----------------------------------------- |
| `files.write(path, data)` | `path`에 `data`로 파일 생성 또는 덮어쓰기 |
| `files.read(path)`        | `path` 파일 바이트의 복사본 반환          |
| `files.remove(path)`      | `path` 파일 삭제                          |
| `files.list(directory)`   | `directory` 내 항목 이름 목록 반환        |
| `files.exists(path)`      | `path` 존재 여부 반환                     |

파일은 삭제하기 전까지 메모리에 유지되므로 불필요해진 파일은 삭제하세요. 버퍼
메서드(`openBufferSync`, `openBuffer`, `writeBufferSync`, `writeBuffer`)는
메모리 파일 시스템을 사용하지 않습니다. `StreamWriter`처럼 임시 스풀 파일을
사용하는 기능은 이 파일 시스템의 `/tmp`에 임시 파일을 씁니다.


모듈 설정
---------

모듈 URL, `NOW()`와 `TODAY()`의 시간대, 메모리 상한 같은 옵션은 모듈을 불러올
때 고정됩니다. `@sheetkit/browser`를 처음 import하기 전에
`@sheetkit/browser/configure`의 `configure`를 호출하고, 패키지 로드는 동적
`import()`로 처리하세요.

~~~~ ts
import { configure } from '@sheetkit/browser/configure';

configure({
  wasm: new URL('/static/sheetkit.wasm', location.href),
  timeZone: 'Asia/Seoul',
});

const { Workbook } = await import('@sheetkit/browser');
~~~~

모듈 로드가 시작된 뒤에 `configure`를 호출하면 오류가 발생합니다. 모듈 그래프
어딘가에 `@sheetkit/browser`의 정적 `import`가 있으면 코드 실행 전에 기본값으로
모듈이 먼저 로드됩니다.

`configure`가 지원하는 옵션은 다음 표와 같습니다.

| 옵션                 | 기본값                                                                             | 의미                                                                                                                             |
| -------------------- | ---------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------- |
| `wasm`               | 패키지 진입점 옆의 `sheetkit.wasm`                                                 | 로드할 모듈(`URL`, `Response` 또는 그 Promise, 다른 realm을 포함한 `BufferSource`, 같은 realm에서 컴파일한 `WebAssembly.Module`) |
| `timeZone`           | `Intl.DateTimeFormat().resolvedOptions().timeZone`의 브라우저 시간대(없으면 `UTC`) | `NOW()`와 `TODAY()`가 사용하는 IANA 시간대                                                                                       |
| `maximumMemoryPages` | `65536`(4 GiB)                                                                     | 64 KiB 페이지 단위의 선형 메모리 상한                                                                                            |
| `debug`              | `false`                                                                            | 트랩 패닉 메시지를 `console.error`로 출력(파일 내용이 인용될 수 있음)                                                            |
| `fileSystem`         | 새 메모리 파일 시스템                                                              | 경로 인자를 해석할 동기 파일 시스템                                                                                              |
| `tempDirectory`      | `/tmp`                                                                             | 임시 스풀 파일 디렉터리(없으면 생성)                                                                                             |

`sheetkit.wasm`을 직접 호스팅하거나 CDN에서 제공하려면 해당 URL을 `wasm`으로
전달하세요. `.wasm` 파일의 `Content-Type` 헤더는 정확히 `application/wasm`으로
제공해야 브라우저가 다운로드와 동시에 모듈을 컴파일합니다. `; charset=binary`
같은 매개변수가 붙거나 다른 값이 설정되면 로더가 파일 전체를 받은 뒤에
컴파일합니다.


Web Worker에서 실행하기
-----------------------

Promise를 반환하는 메서드(`open`, `openBuffer`, `openWithPassword`,
`openBufferWithPassword`, `save`, `saveWithPassword`, `writeBuffer`)를 포함해
모든 SheetKit 호출은 호출한 스레드에서 끝까지 실행됩니다. 큰 워크북을 메인
스레드에서 열거나 저장하면 작업이 끝날 때까지 화면 렌더링이 멈춥니다. 페이지
응답성을 유지하려면 `@sheetkit/browser`를 모듈 Web Worker 안에서만 import하고,
페이지와는 바이트나 일반 데이터만 주고받으세요.

패키지는 워커 스크립트의 나머지 코드가 실행되기 전에 모듈 로드를 완료하며,
워커가 `onmessage`를 등록하기 전에 보낸 메시지는 유실됩니다. 워커가 준비 신호를
먼저 보내고, 메인 스레드는 그 신호를 받은 뒤 작업을 전달하세요.

~~~~ ts
// worker.ts
import { SheetData, Workbook } from '@sheetkit/browser';

self.onmessage = (event: MessageEvent<ArrayBuffer>) => {
  const workbook = Workbook.openBufferSync(new Uint8Array(event.data));
  const sheet = new SheetData(workbook.getRowsBufferV2(workbook.sheetNames[0]));

  self.postMessage({ rows: sheet.rowCount, firstRow: sheet.getRow(sheet.minRow) });
};

self.postMessage('ready');
~~~~

메인 스레드에서는 `'ready'` 메시지를 받은 뒤 `ArrayBuffer`의 소유권을
이전합니다.

~~~~ ts
// main.ts
const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });

worker.onmessage = async (event) => {
  if (event.data === 'ready') {
    const bytes = await (await fetch('/reports/sales.xlsx')).arrayBuffer();

    worker.postMessage(bytes, [bytes]);
  } else {
    console.log(event.data);
  }
};
~~~~

메인 스레드는 `@sheetkit/browser`를 전혀 import하지 않으므로 WebAssembly 모듈을
로드하지 않습니다. `postMessage`의 두 번째 인자로 `[bytes]`를 넘기면 복사 없이
`ArrayBuffer`가 워커로 전달됩니다.

WebKit과 Safari에서는 모듈 워커의 호출 스택이 일반 페이지보다 작아 재귀 수식
평가 깊이가 제한됩니다. Safari 모듈 워커에서는 허용된 가장 깊은 수식 체인이 이
스택의 최대 78%를 사용했지만, 일반 페이지에서는 같은 입력이 최대 약 6%만
사용했습니다. 자세한 내용은
[WebAssembly에서는 수식 평가 깊이에 상한이 있습니다](./known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)를
참고하세요.


번들러
------

`@sheetkit/browser`는 최상위 `await`를 쓰는 ESM 패키지이며
`new URL('./sheetkit.wasm', import.meta.url)`로 `sheetkit.wasm`을 찾습니다.
번들러는 최상위 `await`를 유지하고 참조된 `.wasm` 파일을 에셋으로 내보내야
합니다. 현재 확인한 번들러는 Vite 8뿐입니다.

Vite 8에서는 일반 페이지에 별도 설정이 필요하지 않지만, 워커의 기본 `iife`
형식이 최상위 `await`를 허용하지 않으므로 ES 워커 형식을 지정해야 합니다.

~~~~ js
// vite.config.js
export default {
  worker: { format: 'es' },
};
~~~~


Content Security Policy
-----------------------

`script-src`를 제한하는 Content Security Policy를 적용한 페이지에서는
`'wasm-unsafe-eval'`로 WebAssembly 컴파일을 허용해야 합니다.

~~~~ text
Content-Security-Policy: script-src 'self' 'wasm-unsafe-eval'
~~~~

이는 모든 WebAssembly 모듈에 필요한 브라우저 표준 설정이며, SheetKit을 별도의
CSP 환경에서 따로 테스트하지는 않았습니다.


크기와 성능
-----------

번들 크기는 릴리스마다 달라집니다. 아래 시간은 Apple M4 Pro 환경에서 헤드리스
Chromium의 WebAssembly 빌드와 Node.js의 네이티브 `@sheetkit/node`를 비교해
측정한 값입니다(워밍업 1회 후 4회 실행 중앙값). 대략적인 규모를 가늠하는
참고치로만 활용하세요. 하드웨어, 브라우저 엔진, 워크북 구조에 따라 실제 수치는
달라질 수 있습니다.

패키지 에셋 크기는 다음과 같습니다.

| 에셋                                                                 | 크기                                                  |
| -------------------------------------------------------------------- | ----------------------------------------------------- |
| `sheetkit.wasm`                                                      | 원본 11.4 MB, `gzip -9` 3.1 MB, `brotli -q 11` 1.6 MB |
| 패키지와 런타임 JavaScript(Vite 8로 빌드한 `examples/web` 워커 청크) | 원본 644 kB, `gzip -9` 167 kB                         |

숫자와 문자열로 채운 100,000행 8열 생성 워크북(4.4 MB)의 작업 시간은 다음과
같습니다.

| 작업                                 | WebAssembly | 네이티브 |
| ------------------------------------ | ----------- | -------- |
| `Workbook.openBufferSync`            | 24 ms       | 16 ms    |
| 첫 `getRowsBufferV2`(시트 파싱 포함) | 400 ms      | 240 ms   |
| 파싱된 시트의 `getRowsBufferV2`      | 19 ms       | 10 ms    |
| 파싱된 시트의 `getRows`              | 46 ms       | 40 ms    |
| `writeBufferSync`                    | 70 ms       | 55 ms    |

같은 장비의 Safari에서 100,000행 10열짜리 `scale-100k.xlsx` 벤치마크 파일(7.58
MB)을 단독 실행했을 때는 열기 72 ms, 첫 `getRowsBufferV2` 540 ms,
`writeBufferSync` 219 ms가 걸렸습니다.

기본값(`readMode: 'lazy'`)에서는 워크북을 열 때 시트를 파싱하지 않고 처음 읽을
때 파싱하므로, 두 빌드 모두 첫 읽기 비용이 가장 큽니다. `getRows`는
`getRowsBufferV2` 버퍼를 셀마다 JavaScript 객체 하나로 디코딩합니다. 큰 시트는
`getRowsBufferV2`로 읽고 `SheetData`로 감싸면 JavaScript 힙에 셀마다 객체를
할당하지 않고 필요한 셀만 버퍼에서 바로 읽을 수 있습니다.


메모리
------

모듈은 64 MiB로 시작해 최대 4 GiB까지 늘어나는 WebAssembly 선형 메모리를
사용합니다. `maximumMemoryPages`로 상한을 낮출 수 있습니다(1페이지는 64
KiB이므로 `16_384`페이지는 1 GiB입니다). 선형 메모리는 모듈이 로드된 동안
줄어들지 않으며, 브라우저가 상한에 도달하기 전에 메모리 확장을 거부할 수
있습니다.

작업 중 메모리가 부족하면 트랩이 발생해 모듈 인스턴스를 사용할 수 없게
됩니다(아래 참고). 워크북 바이트, 메모리 파일 시스템의 파일, 네이티브 작업
데이터는 모두 선형 메모리를 공유하며, `getRows` 등이 반환하는 JavaScript 객체는
JavaScript 힙에 할당됩니다.


`@sheetkit/node`와의 차이
-------------------------

브라우저 빌드는 `@sheetkit/node`와 다음 여덟 가지 점이 다릅니다.

 -  **단일 스레드:** Promise를 반환하는 메서드는 Promise가 결정되기 전에 호출한
    스레드에서 작업을 끝냅니다. 페이지 응답성을 유지하려면 Web Worker에서
    실행하세요.
 -  **바이트 타입은 `Uint8Array`:** 바이트를 받거나 반환하는 메서드는 `Buffer`
    대신 일반 `Uint8Array`를 사용합니다. export된 `Bytes` 타입은 브라우저
    빌드에서 `Uint8Array`, `@sheetkit/node`에서 `Buffer`입니다.
 -  **메모리 내 경로 해석:** `open(path)`, `save(path)` 등 경로를 받는 메서드는
    `files`가 노출하는 메모리 파일 시스템에서 경로를 해석합니다.
 -  **트랩 발생 시 모듈 비활성화:** WebAssembly에서는 Rust 패닉을 잡을 수 없어
    트랩이 발생합니다. 트랩이나 호출 스택 소진 이후에는 해당 모듈 인스턴스의
    모든 호출이 `code: 'GenericFailure'` 오류를 던집니다. 보유한 워크북을
    버리고 페이지나 워커를 다시 로드하세요. Node.js에서는 해당 호출 하나만
    오류로 끝납니다.
 -  **얕은 수식 평가 깊이:** 긴 수식 셀 체인에 `evaluateFormula`를 호출하면
    Node.js에서는 성공하는 경우에도 `nesting_depth` 리소스 제한 오류(한도
    2,600)로 멈춥니다. `calculateAll`은 영향을 받지 않습니다.
    [WebAssembly에서는 수식 평가 깊이에 상한이 있습니다](./known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)를
    참고하세요.
 -  **`Proxy` 미거부:** Node.js의 `fromJSON`은 행으로 전달된 `Proxy`를
    거부하지만, 브라우저는 `Proxy`를 감지할 수 없으므로 트랩을 거쳐 값을
    읽습니다.
 -  **시간대 처리:** `NOW()`와 `TODAY()`는 `TZ` 환경 변수와 운영체제 설정 대신
    `Intl`의 브라우저 시간대나 `configure`에 전달한 `timeZone`을 사용합니다.
 -  **메모리:** 위에서 설명한 것처럼 최대 4 GiB까지 확장되는 WebAssembly 선형
    메모리를 사용합니다.

이 차이점은
[알려진 제한 사항](./known-limitations.md#webassembly와-브라우저-빌드)에도
정리되어 있습니다.
