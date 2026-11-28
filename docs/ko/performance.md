# 성능

SheetKit은 Rust와 TypeScript 애플리케이션 모두에 네이티브 Rust 성능을 제공합니다. 이 페이지에서는 SheetKit이 얼마나 빠른지, 그리고 이를 가능하게 하는 최적화 기법들을 설명합니다.

## 1.1과 1.0.1 비교 {#v1-1-vs-1-0-1}

이 수치는 Apple Silicon Mac 한 대에서 1.0.1과 1.1의 release 빌드를 비교한 결과입니다. 두 버전을 번갈아 실행했고, 실행하는 동안 1분 load average는 항상 3.0 미만이었습니다. 한 머신에서 측정한 값일 뿐 보장이 아니며, 하드웨어나 데이터가 다르면 수치도 달라집니다. 이 페이지 아래쪽의 표는 따로 측정한 결과이므로 이 수치와 직접 비교할 수 없습니다.

### Rust: 열기, 읽기, 쓰기, 저장

단계마다 작업 대상이 다릅니다. 열기, Hydrate, 행 읽기는 Node.js 벤치마크 fixture 중 하나인 `large-data.xlsx`를 읽습니다. 빌드와 두 저장 단계는 이 파일을 쓰지 않고, 메모리에서 생성한 50,000행 x 20열 워크북(셀 1,000,000개, 숫자와 짧은 문자열)을 다룹니다. 빌드는 `set_cell_value`로 이 워크북을 만드는 시간이고, 두 저장 단계는 이 워크북을 버퍼나 파일로 저장하는 시간입니다. 두 버전을 번갈아 5번씩 실행했고, 실행마다 15회 반복했습니다. 표의 값은 중앙값(ms)이며, 비율이 1보다 작으면 1.1이 더 빠릅니다.

| 단계 | 대상 | 1.0.1 (ms) | 1.1 (ms) | 1.1 / 1.0.1 |
| --- | --- | --- | --- | --- |
| 열기 (package와 shared strings 읽기) | `large-data.xlsx` | 70.94 | 41.14 | 0.58 |
| Hydrate (워크시트를 모델로 읽기) | `large-data.xlsx` | 415.36 | 357.43 | 0.86 |
| 행 읽기 (시트 전체를 `get_rows`로 읽기) | `large-data.xlsx` | 16.05 | 16.21 | 1.01 |
| 빌드 (셀 쓰기) | 생성한 워크북 | 224.18 | 204.99 | 0.91 |
| 버퍼로 저장 (`save_to_buffer`) | 생성한 워크북 | 770.42 | 653.39 | 0.85 |
| 파일로 저장 | 생성한 워크북 | 199.14 | 83.87 | 0.42 |

행 읽기의 차이는 실행 간 편차 범위 안에 있습니다. 1.0.1은 15.87~16.62 ms, 1.1은 15.89~16.60 ms였습니다.

`large-data.xlsx`를 열고, 생성한 워크북을 만든 뒤 파일로 5번 저장하는 프로세스 전체의 최대 메모리(resident set size)는 1.0.1의 506 MB에서 1.1의 229 MB로 줄었습니다. 저장 단계만 따로 잰 값은 아닙니다.

Rust 벤치마크 스위트의 42개 시나리오(번갈아 3회 실행, 중앙값의 중앙값)에서 1.1 / 1.0.1 시간 비율의 중앙값은 0.86이고 가장 낮은 값은 0.63입니다. 1.00을 넘는 시나리오는 50,000행 스트리밍 쓰기 하나뿐이며 1.03입니다.

### Node.js

각 작업을 fixture 12개에서 30회씩 측정했고, 전체 측정을 2번 실행했습니다. fixture와 실행마다 중앙값 시간이 1.0.1과 얼마나 차이 나는지를 변화율로 구했습니다. 중앙값은 이 변화율의 중앙값이고, 범위는 가장 낮은 값과 가장 높은 값입니다. 음수이면 1.1이 더 빠릅니다.

| 작업 | 중앙값 | 범위 |
| --- | --- | --- |
| 열기 (`ordinary-open`) | -33% | -46% ~ +11% |
| 암호화 파일 열기 (`encrypted-open`) | -64% | -65% ~ -64% |
| 수식 하나 계산 (`scalar-calculation`) | -8% | -11% ~ -6% |
| Dense traversal (`dense-traversal`) | -3% | -15% ~ +5% |
| `StreamWriter`로 스트리밍 쓰기 (`streaming`) | -7% | -11% ~ -4% |
| CSV 출력 (`output-csv`) | -25% | -48% ~ +3% |
| JSON 출력 (`output-json`) | -49% | -70% ~ -2% |
| HTML 출력 (`output-html`) | -27% | -43% ~ -12% |
| SVG 출력 (`output-svg`) | -15% | -22% ~ -5% |

- **열기:** 가장 크게 늘어난 값은 일부 아주 작은 파일에서 나옵니다. 예를 들어 `formulas.xlsx`는 +11%입니다(첫 번째 실행에서 0.166 ms에서 0.184 ms). [작은 파일 열기](#small-file-open)를 참조하세요.
- **암호화 파일 열기:** 모든 fixture의 측정이 같은 파일, 즉 첫 번째 fixture를 암호화한 사본을 엽니다.
- **Dense traversal:** 변화 방향이 실행마다 다릅니다.
- **SVG 출력:** 큰 fixture 두 개는 두 버전 모두 untrusted 워크북의 64 MiB SVG 제한을 넘으므로 비교에서 제외했습니다.

### 작은 파일 열기 {#small-file-open}

Node.js에서 일부 아주 작은 파일은 1.0.1보다 여는 데 측정에 따라 약 9~18마이크로초 더 걸립니다. 위의 리비전 비교에서 `formulas.xlsx`는 0.166 ms에서 0.184 ms로 11% 늘었습니다. 파일 열기만 별도 프로세스에서 따로 측정했을 때는 104.5마이크로초에서 113.3마이크로초로 8% 늘었습니다. 역시 작은 파일인 `merged-cells.xlsx`는 130.3마이크로초에서 130.8마이크로초로 거의 차이가 없었습니다. 이 비용은 quick-xml 0.42가 XML 이벤트마다 UTF-8을 검사하고, 1.1이 package를 열 때 검사를 추가했기 때문에 생깁니다. 파일마다 드는 고정 비용이며, 모든 package에 있는 작은 part(styles, relationships, workbook, theme)에 나뉘어 듭니다. 약 1,000행 이상인 파일은 1.0.1보다 빨리 열립니다. 검사를 약하게 만들어 이 비용을 없애는 대신 그대로 두기로 했습니다.

### 비교 다시 실행하기

Node.js 비교는 리비전 비교 스크립트로 하며, 1.1 checkout에서 실행합니다. `SHEETKIT_COMPARE_PASSWORD`를 지정하면 `encrypted-open`도 측정합니다. `benchmarks/node/fixtures`가 비어 있으면 먼저 `pnpm generate`로 fixture를 만드세요. 옵션과 보고서 읽는 법은 [`benchmarks/COMPARISON.md`](https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/COMPARISON.md#comparing-revisions)를 참조하세요.

```bash
cd benchmarks/node
SHEETKIT_COMPARE_BASE=v1.0.1 SHEETKIT_COMPARE_SAMPLES=30 \
SHEETKIT_COMPARE_PASSWORD=<password> pnpm bench:compare
```

Rust 스위트는 버전마다 해당 checkout의 `benchmarks/rust`에서 `cargo run --release`로 실행합니다. 단계별 표를 만든 스크립트는 리포지토리에 없습니다.

## SheetKit은 얼마나 빠른가요?

### ExcelJS, SheetJS와의 비교 (Node.js)

기존 Node.js 벤치마크 스위트(`benchmarks/node/RESULTS.md`) 기준으로, SheetKit은 대표적인 읽기/쓰기 시나리오에서 ExcelJS와 SheetJS보다 일관되게 빠르게 동작합니다.

| 시나리오 | SheetKit | ExcelJS | SheetJS |
| --------- | ---------- | --------- | --------- |
| 대용량 읽기 (50k 행 x 20 열) | 455ms | 2.80s | 1.82s |
| 대용량 쓰기 (50k 행 x 20 열) | 474ms | 2.68s | 1.15s |
| 버퍼 왕복 (10k 행) | 122ms | 511ms | 196ms |
| 랜덤 접근 읽기 (50k 행 파일에서 1k 셀) | 415ms | 2.87s | 1.62s |

### Rust Excel 라이브러리와의 비교

Rust 라이브러리 중 SheetKit은 가장 빠른 writer입니다. 읽기의 경우 비교 가능한 전체 읽기 작업 기준에서 calamine(읽기 전용)이 더 빠르며, `edit-xlsx`의 읽기 결과는 비교 가능성 검증이 필요합니다.

| 시나리오 | SheetKit | calamine | rust_xlsxwriter | edit-xlsx |
| --------- | ---------- | ---------- | ----------------- | ----------- |
| 대용량 읽기 (50k 행) | 416ms | 236ms | N/A | 333ms* |
| 대용량 쓰기 (50k 행 x 20 열) | 472ms | N/A | 491ms | 577ms |
| 스트리밍 쓰기 (50k 행) | 161ms | N/A | 495ms | N/A |
| 수정 (50k 행 파일에서 1k 셀) | 637ms | N/A | N/A | 439ms |

\* `edit-xlsx`에서 `*`가 표시된 값은 작업량 카운트 또는 값 프로브가 일치하지 않아 Winner 계산에서 제외된 결과입니다.

#### `edit-xlsx` 읽기 이상치 원인

SpreadsheetML에서 `workbook.xml`의 `fileVersion`, `workbookPr`, `bookViews`는 선택 요소(옵션)입니다.  
하지만 `edit-xlsx` 0.4.x는 일부 파일에서 이 요소들을 역직렬화 시 필수처럼 처리할 수 있습니다. 이때 파싱이 실패하면 기본 워크북/워크시트 구조로 fallback되어 런타임은 매우 짧게 측정되지만 `rows=0`, `cells=0`이 되는 경우가 발생합니다.

공정한 비교를 위해 Rust 비교 벤치마크는 다음 조건을 만족한 결과만 비교합니다.

- 라이브러리 간 행/셀 작업량 카운트 일치
- 동일 좌표 샘플에 대한 값 프로브 일치

이 조건을 만족하지 못한 결과는 non-comparable로 표시하고 Winner 계산에서 제외합니다.

### Rust vs Node.js 오버헤드

SheetKit의 Node.js 바인딩은 네이티브 Rust와 매우 가까운 성능을 유지합니다:

| 작업 | 오버헤드 |
| ------ | ---------- |
| **읽기 작업 (sync)** | 약 1.03배 (일반적으로 약 3% 느림) |
| **읽기 작업 (async)** | 약 1.01배 (일반적으로 약 1% 느림) |
| **값 위주 대량 쓰기** | 약 1.0배 (0.95-1.05배) |
| **스타일/수식 쓰기** | 약 1.6배 (5k 스타일 행, 10k 수식 행) |
| **스트리밍 쓰기** | 1.93배 (93% 느림) |
| **버퍼 왕복** | 약 1.13배 (13% 느림) |

대부분의 실제 워크로드에서 Node.js 성능은 네이티브 Rust와 매우 유사합니다.

### 읽기 성능 비교

| 시나리오 | Rust | Node.js | 오버헤드 |
| --------- | ------ | --------- | ---------- |
| 대용량 데이터 (50k 행 x 20 열) | 450ms | 455ms | +1% |
| 많은 스타일 (5k 행, 서식 적용) | 24ms | 24ms | 0% |
| 다중 시트 (10개 시트 x 5k 행) | 262ms | 263ms | 0% |
| 수식 (10k 행) | 27ms | 29ms | +7% |
| 문자열 (20k 행 텍스트 중심) | 97ms | 102ms | +5% |

### 쓰기 성능 비교

| 시나리오 | Rust | Node.js | 오버헤드 |
| --------- | ------ | --------- | ---------- |
| 50k 행 x 20 열 | 461ms | 474ms | +3% |
| 5k 스타일 적용 행 | 24ms | 38ms | +58% |
| 10k 행 (수식 포함) | 21ms | 34ms | +62% |
| 20k 텍스트 중심 행 | 92ms | 87ms | -5% (더 빠름) |

참고: 텍스트 중심 쓰기 시나리오에서는 Node.js가 Rust보다 약간 더 빠릅니다. 1k 행 시나리오는 1ms 단위 반올림 때문에 비율 차이가 크게 보입니다.

### 확장성 성능

읽기 성능은 다양한 파일 크기에서 일관성을 유지합니다:

| 행 수 | Rust | Node.js | 오버헤드 |
| ------ | ------ | --------- | ---------- |
| 1k | 4ms | 5ms | +25% |
| 10k | 45ms | 45ms | 0% |
| 100k | 457ms | 470ms | +3% |

쓰기 성능은 선형적으로 확장됩니다:

| 행 수 | Rust | Node.js | 오버헤드 |
| ------ | ------ | --------- | ---------- |
| 1k | 4ms | 5ms | +25% |
| 10k | 43ms | 45ms | +5% |
| 50k | 224ms | 225ms | 0% |
| 100k | 461ms | 502ms | +9% |

## Raw Buffer 전송과 메모리 동작

SheetKit은 셀별 JavaScript 객체 대신 Raw Buffer로 시트 데이터를 전달하여 Node.js-Rust 경계 비용을 줄입니다. 이 전송 모델은 FFI 경계를 큰 단위로 유지하여 객체 마샬링 오버헤드를 낮추고, 읽기 중심 경로에서 GC 부담을 줄입니다.

## 주요 최적화 기법

### 버퍼 기반 FFI 전송

각 셀에 대해 개별 JavaScript 객체를 생성하는 대신, SheetKit은 전체 시트를 컴팩트한 바이너리 버퍼로 직렬화하여 단일 작업으로 FFI 경계를 넘습니다.

**최적화 전**: 셀 단위 객체를 FFI 경계로 개별 전송
**최적화 후**: 시트 단위 페이로드를 Raw Buffer로 단일 전송

이 최적화는:

- 읽기 경로의 FFI 오버헤드를 줄입니다
- 셀 단위 객체 생성으로 인한 할당 및 GC 부담을 줄입니다
- 완전한 타입 안전성을 유지합니다

### 내부 데이터 구조 최적화

SheetKit의 내부 표현은 할당을 최소화합니다:

- **CompactCellRef**: 셀 참조를 heap `String` 대신 inline `[u8;10]` 배열로 저장합니다
- **CellTypeTag**: 셀 타입을 `Option<String>` 대신 1바이트 enum으로 저장합니다
- **Sparse-to-dense 변환**: 최적화된 행 반복으로 중간 할당을 방지합니다

이러한 최적화는 Rust와 Node.js 모두의 성능에 도움이 됩니다.

### Sparse와 Dense 인코딩

버퍼 레이아웃은 traversal 모드를 따릅니다. 기본 sparse 레이아웃은 값이 있는 셀만 저장하므로 크기가 경계 사각형이 아니라 실제 데이터에 비례합니다. dense 레이아웃은 사각형 안의 모든 셀에 자리를 두며, `mode: 'dense'`로 요청할 때만 사용합니다.

### 워크시트 읽기 경로

워크시트는 두 가지 경로로 읽습니다. 전용 reader는 Excel과 SheetKit이 쓰는 형태, 즉 스키마 순서를 따르는 XML 1.0 워크시트의 `sheetData`를 quick-xml의 저수준 reader로 읽어 행과 셀을 바로 만듭니다. 워크시트의 나머지 요소는 작은 문서로 나눠 quick-xml의 serde 역직렬화기로 파싱합니다. shared strings part도 같은 방식의 전용 reader로 읽으며, 전용 reader가 처리하지 않는 형태는 serde 역직렬화기로 다시 읽습니다.

XML 1.1로 선언된 워크시트와 `conditionalFormatting`이 `sheetData`보다 앞에 있는 워크시트는 serde 역직렬화기로 `sheetData`와 나머지 부분을 따로 파싱합니다. 이때 `sheetData`는 임시 파일에 옮겨 별도 문서로 파싱합니다. 두 경로는 같은 값과 같은 파싱 오류를 반환합니다. serde 경로는 더 느리고, 임시 디렉터리에 쓸 수 없으면 I/O 오류로 실패합니다. 오류가 여러 개 있는 문서는 경로에 따라 다른 오류를 먼저 보고할 수 있습니다([알려진 제한 사항](./guide/known-limitations.md#xml-1-1-워크시트와-sheetdata-앞에-conditionalformatting이-있는-워크시트는-더-느리게-열립니다)).

### 워크시트 쓰기 경로

저장할 때 `sheetData`의 행과 셀은 직접 쓰고, 나머지 워크시트 요소는 quick-xml의 serializer로 씁니다. 값의 escape와 XML 1.0에 담을 수 없는 문자의 제거를 한 번에 처리합니다. 결과는 serializer만 쓴 경우와 바이트 단위로 동일하며, 같은 빌드에서 같은 워크북을 저장하면 같은 파일이 나옵니다. 압축된 바이트는 애플리케이션의 의존성 그래프가 고른 deflate backend에 따라 달라질 수 있습니다. 행과 셀은 쓰는 대로 ZIP entry에 흘려보내므로, 저장할 때 워크시트 전체의 XML을 먼저 메모리에 만들지 않습니다. XML part 하나의 저장 제한도 바이트를 쓰는 동안 검사합니다. StreamWriter는 이와 별도로 자체 형식으로 씁니다.

### SVG 렌더링

SVG 렌더링 비용은 범위의 넓이가 아니라 실제로 그리는 셀과 출력 크기를 따릅니다. 채우기, 테두리, 텍스트는 값이나 그리는 스타일이 있는 행과 셀만 방문하고, 행 높이는 기본 높이가 아닌 행만 저장합니다. 그래서 trusted 워크북에서 `A1:XFD1048576` 같은 범위를 렌더링해도 데이터가 적으면 작업량이 적습니다. 머리글과 눈금선을 켜면 행과 열마다 출력이 생기므로 비용은 그 출력 크기에 비례합니다. 결과 SVG는 이전과 바이트 단위로 같습니다.

### 큰 암호화 파일

trusted 워크북의 암호화 저장과 열기는 package 전체를 메모리에 두지 않고 스트림으로 처리합니다. 256 MiB를 넘는 package는 임시 파일에 보관하므로 메모리 사용량은 package 크기와 거의 관계없습니다. 대신 저장할 때는 package 크기의 약 두 배, 열 때는 약 한 배의 임시 디스크 공간을 씁니다. 자세한 내용은 [신뢰 수준](./guide/trust-levels.md#큰-암호화-파일)에 있습니다.

## 벤치마크 환경

이 페이지의 라이브러리 비교 표와 오버헤드 표는 다음 환경에서 측정했습니다:

| 구성 요소 | 버전 |
| --------- | ------ |
| **CPU** | Apple M4 Pro |
| **RAM** | 24 GB |
| **OS** | macOS arm64 (Apple Silicon) |
| **Node.js** | v26.12.0 |
| **Rust** | rustc 1.99.1 |

결과는 시나리오당 1회 워밍업 실행 후 5회 실행의 중앙값입니다. 최신 결과는 다른 프로세스로 인해 load average 4-6인 상태에서 측정했으므로, 유휴 상태의 머신보다 절대 시간이 약간 느릴 수 있습니다. 한 스위트 안의 모든 라이브러리는 같은 세션에서 측정하므로 라이브러리 간 비교는 공정합니다.

## 벤치마크 범위와 데이터

이 페이지의 수치는 리포지토리 내부의 SheetKit Rust/Node.js 벤치마크 스위트에서 측정한 결과입니다. 단, [1.1과 1.0.1 비교](#v1-1-vs-1-0-1)의 단계별 표는 리포지토리에 포함되지 않은 스크립트로 측정했습니다. 실제 결과는 데이터 형태, 사용 기능, 런타임 환경에 따라 달라집니다.

벤치마크 방법론과 원시 데이터는 리포지토리의 [`benchmarks/COMPARISON.md`](https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/COMPARISON.md)를 참조하세요.

## 성능 팁

### 읽기 모드 선택

SheetKit은 `open()` 시 파싱 범위를 제어하는 세 가지 읽기 모드를 지원합니다:

| 읽기 모드 | Open 비용 | Open 시 메모리 | 적합한 용도 |
| ----------- | ----------- | -------------- | ----------- |
| `lazy` (기본값) | 낮음 -- ZIP 인덱스 + 메타데이터만 | 최소 | 대부분의 워크로드. 시트는 첫 접근 시 파싱됩니다. |
| `eager` | 높음 -- 모든 시트 파싱 | 전체 워크북 | open 직후 모든 시트가 필요한 경우. |
| `stream` | 현재 lazy와 동일 | 현재 lazy와 동일 | 향후 호환성 모드이며 Rust 코어에서는 현재 lazy와 동일하게 동작합니다. |

```typescript
// Lazy open (기본값): 가장 빠른 open, 시트를 필요시 파싱
const wb = await Workbook.open("huge.xlsx");
const rows = wb.getRows("Sheet1"); // Sheet1이 여기서 파싱됨

// Eager open: open 시 모든 시트 파싱
const wb2 = await Workbook.open("huge.xlsx", { readMode: "eager" });

// Stream 모드: 메모리 제한 순방향 읽기
const wb3 = await Workbook.open("huge.xlsx", { readMode: "stream" });
const reader = await wb3.openSheetReader("Sheet1", { batchSize: 500 });
for await (const batch of reader) {
  for (const row of batch) {
    process(row);
  }
}
```

### 보조 파트 지연 로드

기본적으로 보조 파트(comments, charts, images, pivot table)는 open 시 파싱되지 않습니다. 해당 파트가 필요한 메서드를 처음 호출할 때 로드됩니다. 모든 파트를 즉시 사용해야 하는 경우 `auxParts: 'eager'`를 설정합니다:

```typescript
const wb = await Workbook.open("report.xlsx", { auxParts: "eager" });
```

### 읽기 위주 워크로드

`OpenOptions`를 사용하여 필요한 부분만 로드합니다:

```typescript
const wb = await Workbook.open("huge.xlsx", {
  readMode: "lazy",
  sheetRows: 1000,      // 시트당 첫 1000행만 읽기
  sheets: ["Sheet1"],   // Sheet1만 파싱
  maxUnzipSize: 100_000_000  // 압축 해제 크기 제한
});
```

### SheetStreamReader를 사용한 스트리밍 읽기

랜덤 셀 접근이 필요 없는 대용량 파일의 경우, `openSheetReader()`를 사용하여 메모리 제한 순방향 반복을 수행합니다:

```typescript
const wb = await Workbook.open("huge.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Sheet1", { batchSize: 1000 });

for await (const batch of reader) {
  for (const row of batch) {
    // 각 행 처리 -- 한 번에 하나의 배치만 메모리에 존재
  }
}
```

### Raw Buffer V2 전송

`getRowsBufferV2()`는 전역 문자열 테이블을 미리 만들지 않고 행 단위로 점진적으로 디코딩할 수 있는, 인라인 문자열을 담은 v2 바이너리 버퍼를 생성합니다.

```typescript
const bufV2 = wb.getRowsBufferV2("Sheet1");
```

같은 shared string이 여러 셀에 반복되는 시트라면 `stringReferences: true`를 지정하세요. 반복되는 문자열을 한 번만 저장하고 이후 셀에는 4바이트 참조를 쓰므로 버퍼가 작아지고 디코딩할 문자열도 줄어듭니다. 참조가 하나라도 있으면 헤더 버전이 3이 되며, 이 버퍼를 읽으려면 SheetKit 1.1 이상의 디코더가 필요합니다. `getRows`, `getRowsIterator`, `toJSON` 같은 SheetKit 자체 읽기 API는 이 방식을 항상 사용합니다.

```typescript
const bufV3 = wb.getRowsBufferV2("Sheet1", { stringReferences: true });
```

### Copy-on-Write 저장

`lazy` 모드로 열린 워크북을 저장할 때, 변경되지 않은 시트는 파싱-직렬화 왕복 없이 원본 ZIP 엔트리에서 직접 기록됩니다. 이는 대용량 워크북에서 일부 시트만 수정하는 워크로드의 저장 지연 시간을 크게 줄여줍니다.

### 저장 내구성

`save()`는 같은 디렉터리의 임시 파일을 통해 대상 파일을 원자적으로 교체하며, 저장 장치로 flush하지 않습니다. 덕분에 작은 저장이 빠르게 유지됩니다(벤치마크 머신에서 1k x 10 워크북 기준 약 1.6ms). 임시 파일과 rename은 제자리 덮어쓰기보다 저장당 약 0.2-0.4ms가 더 듭니다. 정전 후에도 파일이 남아 있어야 한다면 Node.js에서는 `durable: true`, Rust에서는 `SaveOptions { durable: true }`를 전달하세요. macOS 벤치마크 머신에서는 저장당 약 7ms가 추가됩니다. 각 모드의 보장 범위는 [Workbook API](./api-reference/workbook.md)를 참조하세요.

### 쓰기 위주 워크로드

순차적 행 쓰기에는 `StreamWriter`를 사용합니다. `StreamWriter`는 모든 행을 메모리에 보관하지 않고 완료된 행 XML을 임시 파일에 스풀하며, 현재 행은 버퍼링하고 열 설정과 병합 범위 같은 시트 메타데이터는 메모리에 유지합니다:

```typescript
const wb = new Workbook();
const sw = wb.newStreamWriter("LargeSheet");

for (let i = 1; i <= 100_000; i++) {
  sw.writeRow(i, [`Item_${i}`, i * 1.5]);
}

wb.applyStreamWriter(sw);
await wb.save("output.xlsx");
```

### 대용량 파일

Lazy open과 `StreamWriter`를 결합합니다:

```typescript
// Lazy open -- 메타데이터만 파싱됨
const wb = await Workbook.open("input.xlsx");

// 스트리밍으로 처리
const sw = wb.newStreamWriter("ProcessedData");
// ... 데이터 처리 ...
wb.applyStreamWriter(sw);
```

> **참고:** 스트리밍된 시트의 셀 값은 `applyStreamWriter` 이후 직접 읽을 수 없습니다. 데이터를 읽으려면 워크북을 저장한 후 다시 열어야 합니다.

신뢰할 수 있는 출처의 큰 파일이 기본 제한에 걸리면 `trust: 'trusted'`로 여세요. trusted 워크북은 SheetKit의 수량 제한 없이 동작하며, 메모리와 디스크 같은 실행 환경의 한계만 남습니다. [신뢰 수준](./guide/trust-levels.md)을 참고하세요.

## 다음 단계

- [시작 가이드](./getting-started.md) - 기본 사항 학습
- [아키텍처](./architecture.md) - 내부 설계 이해
- [API 레퍼런스](./api-reference/) - 사용 가능한 모든 메서드 보기
