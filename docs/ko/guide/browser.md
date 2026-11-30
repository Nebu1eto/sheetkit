# 브라우저와 Web Worker

`@sheetkit/browser`는 웹 페이지와 module Web Worker에서 SheetKit을 실행합니다. API는 `@sheetkit/node`와 같습니다. 같은 TypeScript wrapper 소스로 build하고, 같은 Rust 바인딩 크레이트를 WebAssembly(`wasm32-wasip1`)로 컴파일해 [emnapi](https://github.com/toyobayashi/emnapi)로 불러오기 때문입니다. WebAssembly 모듈 자체는 `@sheetkit/wasm` 패키지로 배포되며, `@sheetkit/browser`가 의존성으로 설치합니다.

모듈은 단일 스레드로 동작합니다. cross-origin isolation(COOP/COEP 헤더)이나 `SharedArrayBuffer`가 필요하지 않습니다.

## 설치

```bash
npm install @sheetkit/browser
```

저장소의 `examples/web`은 SheetKit을 module worker에서 실행하는 완전한 Vite 페이지입니다.

## 요구 사항과 브라우저 지원

ES modules, top-level `await`, WebAssembly를 지원하는 브라우저가 필요합니다. 패키지는 ESM 전용이며, entry가 top-level `await`로 모듈을 불러옵니다.

자동 테스트 lane(`pnpm test:browser`, Playwright를 사용하는 Vitest browser mode)이 변경마다 headless Chromium 159, Firefox 159, WebKit 27.2에서 페이지와 module worker 양쪽을 cross-origin isolation 없이 실행합니다. WebKit 27.2는 Safari가 아니라 Playwright의 WebKit build입니다. macOS 27.2.1의 Safari 27.2와 iOS Simulator(iOS 27.2)의 Mobile Safari 27.2는 페이지와 module worker에서 한 번 수동으로 확인했으며 같은 검사를 통과했습니다. 이 확인은 CI에 포함되지 않으며, simulator는 Mac의 CPU와 engine build를 사용하므로 실제 기기에 대해서는 알려 주는 것이 없습니다. 실제 iPhone과 iPad, Android 브라우저, 다른 버전의 Safari는 테스트하지 않았습니다.

## 기본 사용법

```ts
import { Workbook } from '@sheetkit/browser';

const workbook = new Workbook();
workbook.setCellValue('Sheet1', 'A1', 'Name');
workbook.setCellValue('Sheet1', 'B1', 42);

const bytes: Uint8Array = workbook.writeBufferSync();
const reopened = Workbook.openBufferSync(bytes);
console.log(reopened.getCellValue('Sheet1', 'B1')); // 42
```

`@sheetkit/browser`를 처음 import하면 `sheetkit.wasm`을 내려받아 컴파일하며, 이 패키지를 import하는 모든 모듈은 모듈 로드가 끝날 때까지 기다립니다. 버퍼를 디코딩하기만 하는 `SheetData`를 포함해 패키지에서 무엇을 import하든 모듈이 로드됩니다.

## 파일 열기와 다운로드

브라우저에서는 워크북을 대개 바이트로 받고 바이트로 내보냅니다. 사용자가 `<input type="file">`로 고른 파일은 다음과 같이 읽습니다.

```ts
import { Workbook } from '@sheetkit/browser';

const input = document.querySelector<HTMLInputElement>('input[type=file]');

input?.addEventListener('change', async () => {
  const file = input.files?.[0];

  if (file === undefined) return;

  const workbook = Workbook.openBufferSync(new Uint8Array(await file.arrayBuffer()));
  console.log(workbook.sheetNames);
});
```

`fetch`로 가져올 수도 있습니다.

```ts
const response = await fetch('/reports/sales.xlsx');
const workbook = Workbook.openBufferSync(new Uint8Array(await response.arrayBuffer()));
```

워크북을 다운로드로 제공하려면 바이트를 `Blob`으로 감싸고 임시 링크를 클릭하세요.

```ts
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
```

`new Uint8Array(bytes)`는 바이트를 새 `ArrayBuffer`에 복사합니다. TypeScript DOM 타입은 `BlobPart`에 이런 버퍼를 요구합니다.

## 경로와 메모리 파일 시스템

디스크는 없습니다. `Workbook.openSync(path)`, `Workbook.open(path)`, `workbook.saveSync(path)` 같은 경로 인자는 모듈이 소유한 메모리 파일 시스템에서 해석됩니다. export된 `files` 객체로 이 파일 시스템에 바이트를 넣고 꺼냅니다.

```ts
import { files, Workbook } from '@sheetkit/browser';

files.write('/input.xlsx', bytes);

const workbook = Workbook.openSync('/input.xlsx');
workbook.saveSync('/output.xlsx');

const output: Uint8Array = files.read('/output.xlsx');

console.log(files.exists('/output.xlsx'), files.list('/'));
files.remove('/input.xlsx');
```

| 메서드 | 동작 |
| --- | --- |
| `files.write(path, data)` | `path`에 `data`로 파일을 만들거나 덮어씁니다 |
| `files.read(path)` | `path` 파일의 바이트 복사본을 반환합니다 |
| `files.remove(path)` | `path` 파일을 삭제합니다 |
| `files.list(directory)` | `directory` 안의 이름 목록을 반환합니다 |
| `files.exists(path)` | `path`가 있는지 반환합니다 |

파일은 삭제할 때까지 메모리에 남으므로 더 이상 필요 없는 파일은 삭제하세요. 버퍼 메서드(`openBufferSync`, `openBuffer`, `writeBufferSync`, `writeBuffer`)에는 경로가 필요하지 않습니다. 스트림 writer 같은 기능이 만드는 임시 spool 파일도 이 파일 시스템의 `/tmp`에 기록됩니다.

## 모듈 설정

모듈 URL, `NOW()`와 `TODAY()`의 시간대, 메모리 상한 같은 옵션은 모듈을 불러올 때 정해집니다. `@sheetkit/browser`를 처음 import하기 전에 `@sheetkit/browser/configure`의 `configure`로 설정하세요. 이때 첫 import는 동적 `import()`여야 합니다.

```ts
import { configure } from '@sheetkit/browser/configure';

configure({
  wasm: new URL('/static/sheetkit.wasm', location.href),
  timeZone: 'Asia/Seoul',
});

const { Workbook } = await import('@sheetkit/browser');
```

모듈 로드가 시작된 뒤에 `configure`를 호출하면 오류가 발생합니다. 모듈 그래프 어딘가에 `@sheetkit/browser`의 정적 `import`가 있으면 그 import가 코드보다 먼저 평가되어 기본 옵션으로 모듈이 로드됩니다.

| 옵션 | 기본값 | 의미 |
| --- | --- | --- |
| `wasm` | 패키지 entry 옆의 `sheetkit.wasm` | 불러올 모듈입니다. `URL`, `Response` 또는 그 promise(`fetch(...)` 등), 바이트를 담은 `BufferSource`(iframe 같은 다른 realm에서 만든 것도 됩니다), 같은 realm에서 컴파일한 `WebAssembly.Module` 중 하나입니다 |
| `timeZone` | `Intl.DateTimeFormat().resolvedOptions().timeZone`이 알려 주는 브라우저 시간대이며, 없으면 UTC입니다 | `NOW()`와 `TODAY()`를 계산할 IANA 시간대입니다 |
| `maximumMemoryPages` | `65536` (4 GiB) | 64 KiB page 단위의 linear memory 상한입니다 |
| `debug` | `false` | trap의 panic 메시지를 `console.error`로 출력합니다. 메시지에 파일 내용이 인용될 수 있습니다 |
| `fileSystem` | 새 메모리 파일 시스템 | 경로를 해석할 동기 파일 시스템입니다 |
| `tempDirectory` | `/tmp` | 임시 spool 파일 디렉터리입니다. 없으면 만듭니다 |

모듈을 직접 호스팅하거나 CDN에서 불러오려면 그 URL을 `wasm`으로 넘기세요. `.wasm` 파일은 `Content-Type`을 정확히 `application/wasm`으로 제공하세요. 그러면 브라우저가 내려받는 동안 컴파일합니다. `; charset=binary` 같은 parameter가 붙은 값을 포함해 다른 값이면 loader가 파일 전체를 받은 뒤에 컴파일합니다.

## Web Worker에서 실행하기

promise를 반환하는 메서드(`open`, `openBuffer`, `openWithPassword`, `openBufferWithPassword`, `save`, `saveWithPassword`, `writeBuffer`)를 포함해 모든 호출은 호출한 스레드에서 끝까지 실행됩니다. 큰 워크북을 main thread에서 열거나 저장하면 그동안 렌더링이 멈춥니다. 페이지의 응답성을 유지하려면 SheetKit은 module worker에서만 import하고, 페이지와는 바이트와 일반 데이터만 주고받으세요.

패키지는 worker 스크립트의 나머지 부분이 실행되기 전에 모듈 로드를 끝내며, worker가 `onmessage`를 설정하기 전에 보낸 메시지는 사라집니다. worker가 준비되었음을 알리게 하고, 그 뒤에 작업을 보내세요.

```ts
// worker.ts
import { SheetData, Workbook } from '@sheetkit/browser';

self.onmessage = (event: MessageEvent<ArrayBuffer>) => {
  const workbook = Workbook.openBufferSync(new Uint8Array(event.data));
  const sheet = new SheetData(workbook.getRowsBufferV2(workbook.sheetNames[0]));

  self.postMessage({ rows: sheet.rowCount, firstRow: sheet.getRow(sheet.minRow) });
};

self.postMessage('ready');
```

```ts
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
```

main thread는 `@sheetkit/browser`를 전혀 import하지 않으므로 모듈을 로드하지 않습니다. 입력 `ArrayBuffer`를 transfer하면(`postMessage`의 두 번째 인자) 복사 없이 worker에 넘어갑니다.

module worker는 측정한 환경 중 WebKit과 Safari의 engine call stack이 가장 작은 곳이기도 하며, 이 stack이 수식 평가 깊이를 제한합니다. Safari module worker에서는 측정한 허용 입력 중 가장 비용이 큰 입력이 이 stack의 최대 78%를 사용했고, 페이지에서는 같은 입력이 최대 약 6%를 사용했습니다. [WebAssembly에서는 수식 평가 깊이에 상한이 있습니다](./known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)를 참고하세요.

## 번들러

패키지는 top-level `await`를 쓰는 ESM이며, `new URL('./sheetkit.wasm', import.meta.url)`로 `sheetkit.wasm`을 찾습니다. 번들러는 top-level `await`를 유지하고 참조된 파일을 asset으로 내보내야 합니다. 확인한 번들러는 Vite 8뿐이며, 다른 번들러는 테스트하지 않았습니다.

Vite 8에서는 페이지에 별도 설정이 필요하지 않습니다. 기본 `iife` worker 형식은 top-level `await`를 거부하므로 worker에는 ES worker 형식이 필요합니다.

```js
// vite.config.js
export default {
  worker: { format: 'es' },
};
```

## Content Security Policy

Content Security Policy로 `script-src`를 제한하는 페이지는 WebAssembly 컴파일을 허용해야 합니다. 브라우저는 이를 `'wasm-unsafe-eval'` source expression으로 허용합니다.

```text
Content-Security-Policy: script-src 'self' 'wasm-unsafe-eval'
```

이는 모든 WebAssembly 모듈에 적용되는 플랫폼의 표준 요구 사항이며, SheetKit을 CSP 환경에서 따로 테스트하지는 않았습니다.

## 크기와 성능

크기는 한 번의 build에서 잰 값이며 릴리스마다 달라집니다. 시간은 한 대의 머신(Apple M4 Pro)에서 WebAssembly는 headless Chromium 156으로, 네이티브는 Node.js 26의 `@sheetkit/node`로 측정했습니다. 각 값은 warm-up 한 번 뒤 네 번 실행한 값의 중앙값입니다. 둘 다 benchmark가 아니므로 대략적인 규모를 판단하는 용도로만 사용하고, 머신, engine, 워크북이 다르면 값도 다르다고 보세요.

| Asset | 크기 |
| --- | --- |
| `sheetkit.wasm` | 원본 11.4 MB, `gzip -9` 3.1 MB, `brotli -q 11` 1.6 MB |
| 패키지와 runtime의 JavaScript(Vite 8로 build한 `examples/web`의 worker chunk) | 원본 644 kB, `gzip -9` 167 kB |

숫자와 문자열로 된 100,000행 8열짜리 생성 워크북(4.4 MB) 기준입니다.

| 작업 | WebAssembly | 네이티브 |
| --- | --- | --- |
| `Workbook.openBufferSync` | 24 ms | 16 ms |
| 시트를 파싱하는 첫 `getRowsBufferV2` | 400 ms | 240 ms |
| 파싱된 시트의 `getRowsBufferV2` | 19 ms | 10 ms |
| 파싱된 시트의 `getRows` | 46 ms | 40 ms |
| `writeBufferSync` | 70 ms | 55 ms |

같은 머신의 Safari 27.2에서 다른 워크북(`benchmarks/FIXTURES.md`에 설명된 benchmark fixture 중 100,000행 10열짜리 `scale-100k.xlsx`, 7.58 MB)으로 한 번씩 측정하면 열기 72 ms, 첫 `getRowsBufferV2` 540 ms, `writeBufferSync` 219 ms였습니다.

기본값(`readMode: 'lazy'`)에서는 워크북을 열 때 시트를 파싱하지 않고, 시트를 처음 읽을 때 파싱합니다. 두 build 모두 이 단계의 비용이 가장 큽니다. `getRows`는 `getRowsBufferV2`가 만드는 버퍼를 셀마다 JavaScript 객체 하나로 디코딩합니다. 큰 시트는 `getRowsBufferV2`로 읽고 `SheetData`로 디코딩하세요. `SheetData`는 셀마다 객체를 JavaScript heap에 두지 않고 필요한 셀을 버퍼에서 바로 읽습니다.

## 메모리

모듈은 WebAssembly linear memory를 사용합니다. 이 메모리는 64 MiB로 시작해 필요에 따라 최대 4 GiB까지 늘어납니다. `maximumMemoryPages`로 상한을 낮출 수 있습니다(page 하나는 64 KiB이므로 `16_384` page는 1 GiB입니다). linear memory는 모듈이 로드되어 있는 동안 줄어들지 않으며, 브라우저가 상한에 닿기 전에 메모리 확장을 거부할 수도 있습니다. 메모리가 부족한 작업은 trap을 일으키고, trap은 모듈 인스턴스를 사용할 수 없게 만듭니다(아래 참고). 워크북 바이트, 메모리 파일 시스템의 파일, 모듈의 작업 데이터는 모두 이 메모리를 함께 씁니다. `getRows` 같은 메서드가 반환하는 JavaScript 객체는 JavaScript heap에 따로 할당됩니다.

## `@sheetkit/node`와의 차이

- **단일 스레드입니다.** promise를 반환하는 메서드는 promise가 settle되기 전에 호출한 스레드에서 작업을 끝냅니다. 페이지의 응답성을 유지하려면 Web Worker를 사용하세요.
- **바이트는 `Uint8Array`입니다.** 바이트를 받거나 반환하는 메서드는 `Buffer` 대신 일반 `Uint8Array`를 사용합니다. export된 `Bytes` 타입은 여기서는 `Uint8Array`이고 `@sheetkit/node`에서는 `Buffer`입니다.
- **경로는 메모리 안에 있습니다.** `open(path)`, `save(path)` 등 경로를 받는 메서드는 `files`가 노출하는 메모리 파일 시스템에서 경로를 해석합니다.
- **trap이 나면 모듈을 쓸 수 없습니다.** WebAssembly에서는 Rust panic을 잡을 수 없고 trap이 됩니다. trap이나 engine call stack 소진 뒤에는 그 모듈 인스턴스에 대한 모든 호출이 `code: 'GenericFailure'`인 고정된 오류를 던집니다. 모듈이 가진 워크북을 버리고 페이지나 worker를 다시 로드하세요. Node.js에서는 panic이 해당 호출 하나의 오류로 끝납니다.
- **수식 평가 깊이가 얕습니다.** 긴 수식 셀 chain에 `evaluateFormula`를 호출하면 Node.js에서는 값이 나오는 경우에도 `nesting_depth` 리소스 제한 오류(limit 2,600)로 멈춥니다. `calculateAll`은 영향을 받지 않습니다. [WebAssembly에서는 수식 평가 깊이에 상한이 있습니다](./known-limitations.md#webassembly에서는-수식-평가-깊이에-상한이-있습니다)를 참고하세요.
- **Proxy를 거부하지 않습니다.** Node.js의 `fromJSON`은 행으로 전달된 `Proxy`를 거부하지만, 브라우저는 Proxy를 감지할 수 없으므로 browser build는 trap을 거쳐 값을 읽습니다.
- **시간대가 다릅니다.** `NOW()`와 `TODAY()`는 `TZ`와 시스템 설정 대신 `Intl`이 알려 주는 브라우저 시간대나 `configure`에 넘긴 `timeZone`을 사용합니다.
- **메모리가 다릅니다.** 메모리는 위에서 설명한, 상한이 4 GiB인 WebAssembly linear memory입니다.

이 차이는 [알려진 제한 사항](./known-limitations.md#webassembly와-브라우저-build)에도 정리되어 있습니다.
