성능
====

SheetKit은 Rust와 Node.js 애플리케이션 모두에서 네이티브 Rust 성능으로
동작합니다. 이 문서에서는 SheetKit 1.0.1 및 다른 라이브러리와의 벤치마크 비교
결과, 성능을 뒷받침하는 최적화 기법, 대용량 워크북 처리 요령을 다룹니다.


1.1과 1.0.1 비교                                                {#v1-1-vs-1-0-1}
--------------------------------------------------------------------------------

이 수치는 Apple Silicon Mac 한 대에서 1.0.1과 1.1의 릴리스 빌드를 비교한
결과입니다. 두 버전을 번갈아 실행했고, 모든 실행 동안 1분 평균 부하(load
average)는 3.0 미만으로 유지되었습니다. 단일 머신에서 측정한 값이므로
하드웨어나 데이터에 따라 수치는 달라질 수 있습니다. 이 페이지 아래쪽에 나오는
표는 별도 세션에서 측정한 결과이므로 여기 수치와 직접 비교할 수 없습니다.

### Rust: 대용량 파일 읽기와 생성된 워크북 쓰기

열기, Hydrate, 행 읽기 단계에서는 Node.js 벤치마크 픽스처인 `large-data.xlsx`를
읽었습니다. 빌드와 두 저장 단계에서는 이 파일을 쓰지 않고, 메모리에서 숫자와
짧은 문자열로 채운 50,000행 x 20열 워크북을 새로 생성해 다룹니다. 빌드는
`set_cell_value`로 워크북을 채우는 시간이며, 두 저장 단계는 이를 버퍼나 파일로
쓰는 시간입니다. 각 단계는 두 버전을 번갈아 5쌍씩, 쌍마다 15회 반복해
측정했습니다. 표의 수치는 중앙값(ms)이며, 비율이 1보다 작으면 1.1이 더 빠릅니다.

| 단계                                   | 작업 대상                 | 1.0.1 (ms) | 1.1 (ms) | 1.1 / 1.0.1 |
| -------------------------------------- | ------------------------- | ---------- | -------- | ----------- |
| 열기(패키지와 공유 문자열 읽기)        | `large-data.xlsx`         | 70.94      | 41.14    | 0.58        |
| Hydrate(워크시트를 모델로 읽기)        | `large-data.xlsx`         | 415.36     | 357.43   | 0.86        |
| 행 읽기(시트 전체를 `get_rows`로 읽기) | `large-data.xlsx`         | 16.05      | 16.21    | 1.01        |
| 빌드(워크북 생성)                      | 생성한 50,000 x 20 워크북 | 224.18     | 204.99   | 0.91        |
| 버퍼로 저장(`save_to_buffer`)          | 생성한 50,000 x 20 워크북 | 770.42     | 653.39   | 0.85        |
| 파일로 저장                            | 생성한 50,000 x 20 워크북 | 199.14     | 83.87    | 0.42        |

행 읽기 단계의 차이는 실행 간 편차 범위 안에 있습니다. 1.0.1은 15.87~16.62 ms,
1.1은 15.89~16.60 ms였습니다.

`large-data.xlsx`를 열고, 생성한 워크북을 만든 뒤 파일로 다섯 번 저장하는
프로세스 전체의 최대 메모리(resident set size)는 1.0.1의 506 MB에서 1.1의 229
MB로 줄었습니다. 저장 단계만 따로 잰 값이 아니라 프로세스 전체 기준입니다.

Rust 벤치마크 스위트의 42개 시나리오(번갈아 3회 실행, 중앙값의 중앙값)에서 1.1
/ 1.0.1 시간 비율의 중앙값은 0.86, 최솟값은 0.63입니다. 1.00을 넘은 시나리오는
50,000행 스트리밍 쓰기 하나뿐이며 1.03입니다.

### Node.js

각 작업은 픽스처 12개에서 30회씩, 총 2회 실행으로 측정했습니다. 픽스처와
실행마다 1.0.1 대비 중앙값 변화율을 구했으며, 표의 중앙값은 그 변화율의 중앙값,
범위는 최솟값과 최댓값입니다. 음수이면 1.1이 더 빠릅니다.

| 작업                                      | 중앙값 | 범위      |
| ----------------------------------------- | ------ | --------- |
| 열기(`ordinary-open`)                     | -33%   | -46%~+11% |
| 암호화 파일 열기(`encrypted-open`)        | -64%   | -65%~-64% |
| 수식 하나 계산(`scalar-calculation`)      | -8%    | -11%~-6%  |
| Dense 순회(`dense-traversal`)             | -3%    | -15%~+5%  |
| `StreamWriter` 스트리밍 쓰기(`streaming`) | -7%    | -11%~-4%  |
| CSV 출력(`output-csv`)                    | -25%   | -48%~+3%  |
| JSON 출력(`output-json`)                  | -49%   | -70%~-2%  |
| HTML 출력(`output-html`)                  | -27%   | -43%~-12% |
| SVG 출력(`output-svg`)                    | -15%   | -22%~-5%  |

 -  **열기**: 가장 크게 늘어난 수치는 `formulas.xlsx` 같은 아주 작은 파일에서
    나옵니다(첫 번째 실행 기준 +11%, 0.166 ms에서 0.184 ms). 자세한 내용은
    [작은 파일 열기](#small-file-open)를 참고하세요.
 -  **암호화 파일 열기**: 모든 픽스처 측정에서 첫 번째 픽스처를 암호화한 동일한
    사본 파일을 엽니다.
 -  **Dense 순회**: 실행에 따라 증감 방향이 달라집니다.
 -  **SVG 출력**: 큰 픽스처 두 개는 두 버전 모두 `untrusted` 워크북의 64 MiB
    SVG 제한을 넘으므로 비교에서 제외했습니다.

### 작은 파일 열기                                            {#small-file-open}

Node.js에서 아주 작은 파일 몇 개는 1.0.1보다 여는 데 약 9~18마이크로초 더
걸립니다. 앞선 리비전 비교에서 `formulas.xlsx`는 0.166 ms에서 0.184 ms로 11%
늘었습니다. 파일 열기만 별도 프로세스에서 따로 측정했을 때는
104.5마이크로초에서 113.3마이크로초로 8% 늘었고, 마찬가지로 작은
`merged-cells.xlsx`는 130.3마이크로초에서 130.8마이크로초로 거의 같았습니다.

이 비용은 `quick-xml` 0.42가 모든 XML 이벤트마다 UTF-8 유효성을 검사하고, 1.1이
패키지를 열 때 검증 항목을 추가하면서 발생합니다. 스타일, 관계(relationships),
워크북, 테마처럼 모든 패키지에 들어 있는 작은 파트들에 나뉘어 드는 파일당 고정
비용입니다. 약 1,000행 이상의 파일부터는 1.0.1보다 더 빨리 열립니다. 검사를
약화해 비용을 없애기보다 안전성 검증을 유지하기로 했습니다.

### 비교 재현하기

Node.js 수치는 리비전 비교 스크립트로 측정했습니다. 옵션과 보고서 해석 방법은
[`benchmarks/COMPARISON.md`]에서 확인할 수 있습니다. 1.1 체크아웃에서 실행해야
하며, `SHEETKIT_COMPARE_PASSWORD`를 지정하면 `encrypted-open`도 측정합니다.
`benchmarks/node/fixtures`가 비어 있으면 `pnpm generate`로 픽스처를 먼저
생성하세요.

~~~~ bash
cd benchmarks/node
SHEETKIT_COMPARE_BASE=v1.0.1 SHEETKIT_COMPARE_SAMPLES=30 \
SHEETKIT_COMPARE_PASSWORD=<password> pnpm bench:compare
~~~~

Rust 스위트 수치는 각 버전 체크아웃의 `benchmarks/rust`에서
`cargo run --release`를 실행해 얻었습니다. 위 단계별 표를 생성하는 독립
스크립트는 저장소에 없습니다.

[`benchmarks/COMPARISON.md`]: https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/COMPARISON.md#comparing-revisions


벤치마크 결과
-------------

### ExcelJS 및 SheetJS와의 비교 (Node.js)

Node.js 벤치마크 스위트(`benchmarks/node/RESULTS.md`)에서 SheetKit은 대표적인
읽기·쓰기 워크로드 모두 ExcelJS와 SheetJS보다 빠르게 완료했습니다.

| 시나리오                              | SheetKit | ExcelJS | SheetJS |
| ------------------------------------- | -------- | ------- | ------- |
| 대용량 데이터 읽기(50k 행 x 20 열)    | 455 ms   | 2.80 s  | 1.82 s  |
| 50k 행 x 20 열 쓰기                   | 474 ms   | 2.68 s  | 1.15 s  |
| 버퍼 왕복(10k 행)                     | 122 ms   | 511 ms  | 196 ms  |
| 임의 접근 읽기(50k 행 파일에서 1k 셀) | 415 ms   | 2.87 s  | 1.62 s  |

### Rust Excel 라이브러리와의 비교

테스트한 순수 Rust 라이브러리 가운데 쓰기 작업에서는 SheetKit이 가장 빠릅니다.
읽기 전용 라이브러리인 calamine은 비교 가능한 전체 읽기 작업에서 더 빠르며,
`edit-xlsx`의 읽기 수치는 비교 가능성 검증이 필요합니다.

| 시나리오                   | SheetKit | calamine | rust\_xlsxwriter | edit-xlsx |
| -------------------------- | -------- | -------- | ---------------- | --------- |
| 대용량 데이터 읽기(50k 행) | 416 ms   | 236 ms   | N/A              | 333 ms\*  |
| 50k 행 x 20 열 쓰기        | 472 ms   | N/A      | 491 ms           | 577 ms    |
| 스트리밍 쓰기(50k 행)      | 161 ms   | N/A      | 495 ms           | N/A       |
| 50k 행 파일에서 1k 셀 수정 | 637 ms   | N/A      | N/A              | 439 ms    |

\* `*`가 표시된 결과는 행·셀 작업량이나 샘플 값 검증이 일치하지 않아 비교에서
제외했습니다.

#### `edit-xlsx` 읽기 결과가 비정상적으로 빠른 이유

SpreadsheetML에서 `workbook.xml`의 `fileVersion`, `workbookPr`, `bookViews`는
선택 요소입니다. 하지만 `edit-xlsx` 0.4.x는 일부 파일에서 역직렬화 시 이
요소들을 필수처럼 다룰 수 있습니다. 이때 파싱이 실패하면 기본 워크북·워크시트
구조로 넘어가면서 `rows=0`, `cells=0`인 채로 매우 짧은 실행 시간을 보고합니다.

공정한 비교를 위해 Rust 비교 벤치마크는 두 가지 조건을 모두 요구합니다.

 -  라이브러리 간 행·셀 작업량 일치
 -  동일 좌표에서 추출한 샘플 값 일치

이 조건을 통과하지 못한 결과는 비교 불가로 표시하고 비교 대상에서 제외합니다.

### Rust와 Node.js 간 오버헤드

SheetKit의 Node.js 바인딩은 일반적인 연산에서 네이티브 Rust에 가까운 속도를
유지합니다.

| 작업              | 오버헤드                            |
| ----------------- | ----------------------------------- |
| 읽기 작업(동기)   | 약 1.03배(일반적으로 약 3% 느림)    |
| 읽기 작업(비동기) | 약 1.01배(일반적으로 약 1% 느림)    |
| 대량 값 쓰기      | 약 1.0배(0.95배~1.05배)             |
| 스타일·수식 쓰기  | 약 1.6배(5k 스타일 행, 10k 수식 행) |
| 스트리밍 쓰기     | 1.93배(93% 느림)                    |
| 버퍼 왕복         | 약 1.13배(13% 느림)                 |

### 읽기 성능 비교

아래 표는 다섯 가지 픽스처 형태에서 네이티브 Rust와 Node.js 바인딩의 읽기
시간을 비교한 결과입니다.

| 시나리오                      | Rust   | Node.js | 오버헤드 |
| ----------------------------- | ------ | ------- | -------- |
| 대용량 데이터(50k 행 x 20 열) | 450 ms | 455 ms  | +1%      |
| 많은 스타일(5k 행, 서식 적용) | 24 ms  | 24 ms   | 0%       |
| 다중 시트(10개 시트 x 5k 행)  | 262 ms | 263 ms  | 0%       |
| 수식(10k 행)                  | 27 ms  | 29 ms   | +7%      |
| 문자열(20k 행 텍스트 중심)    | 97 ms  | 102 ms  | +5%      |

### 쓰기 성능 비교

아래 표는 네이티브 Rust와 Node.js 바인딩의 쓰기 시간을 비교한 결과입니다.

| 시나리오           | Rust   | Node.js | 오버헤드     |
| ------------------ | ------ | ------- | ------------ |
| 50k 행 x 20 열     | 461 ms | 474 ms  | +3%          |
| 5k 스타일 적용 행  | 24 ms  | 38 ms   | +58%         |
| 수식 포함 10k 행   | 21 ms  | 34 ms   | +62%         |
| 20k 텍스트 중심 행 | 92 ms  | 87 ms   | -5%(더 빠름) |

텍스트 중심 쓰기 시나리오에서는 Node.js가 Rust보다 약간 빠릅니다. 작은
시나리오의 비율이 크게 보이는 이유는 시간을 1 ms 단위로 반올림하기 때문입니다.

### 규모별 확장성

읽기 성능은 파일 크기에 비례해 일관되게 확장됩니다.

| 행 수 | Rust   | Node.js | 오버헤드 |
| ----- | ------ | ------- | -------- |
| 1k    | 4 ms   | 5 ms    | +25%     |
| 10k   | 45 ms  | 45 ms   | 0%       |
| 100k  | 457 ms | 470 ms  | +3%      |

쓰기 성능은 행 수에 따라 선형적으로 확장됩니다.

| 행 수 | Rust   | Node.js | 오버헤드 |
| ----- | ------ | ------- | -------- |
| 1k    | 4 ms   | 5 ms    | +25%     |
| 10k   | 43 ms  | 45 ms   | +5%      |
| 50k   | 224 ms | 225 ms  | 0%       |
| 100k  | 461 ms | 502 ms  | +9%      |


최적화 기법
-----------

### Raw Buffer 기반 FFI 전송

SheetKit은 셀마다 JavaScript 객체를 만들지 않고, 시트 전체를 압축된 바이너리
버퍼로 직렬화해 Node.js와 Rust 사이의 FFI 경계를 한 번에 넘깁니다. FFI 경계를
큰 단위로 유지하면 객체 마샬링 비용과 메모리 할당량이 줄어들어 읽기 중심
워크로드의 GC 부담이 낮아지며, TypeScript 타입 안전성도 그대로 유지됩니다.

이 전송 방식에는 세 가지 이점이 있습니다.

 -  시트 읽기 시 FFI 경계 호출 횟수 감소
 -  셀 단위 객체 생성에 따른 메모리 할당과 GC 부담 완화
 -  타입이 지정된 디코딩을 통한 TypeScript 타입 안전성 유지

### 내부 데이터 구조

SheetKit의 내부 표현은 힙 할당을 최소화하도록 설계되어 있습니다.

 -  **CompactCellRef**: 셀 참조를 힙 `String` 대신 인라인 `[u8; 10]` 배열에
    저장합니다.
 -  **CellTypeTag**: 셀 타입을 `Option<String>` 대신 1바이트 열거형으로
    저장합니다.
 -  **Sparse-to-dense 변환**: 최적화된 행 순회로 중간 할당을 피합니다.

이 데이터 구조는 Rust와 Node.js 양쪽의 성능을 함께 높입니다.

### Sparse 및 Dense 인코딩

버퍼 레이아웃은 순회 모드를 따릅니다. 기본 sparse 레이아웃은 값이 있는 셀만
저장하므로 버퍼 크기가 경계 사각형이 아니라 실제 데이터 크기에 비례합니다.
dense 레이아웃은 사각형 안의 모든 셀 자리를 예약하며 `mode: 'dense'`를 지정할
때만 사용합니다.

### 워크시트 읽기 경로

워크시트의 행과 셀은 serde를 거치지 않고 `quick-xml`의 저수준 이벤트 리더 위에
구축한 전용 리더로 읽습니다. Excel과 SheetKit이 기록하는 형태, 즉 스키마 순서를
따르는 XML 1.0 워크시트를 이 경로로 처리하며, 나머지 워크시트 요소는 작은 별도
문서로 나누어 serde로 파싱합니다. 공유 문자열 파트도 같은 전용 리더 방식을
쓰며, 처리할 수 없는 형태만 serde로 다시 읽습니다.

두 가지 워크시트 형태는 `quick-xml`의 serde 역직렬화기로 전체를 처리합니다. 줄
끝 정규화 규칙이 다른 XML 1.1 문서와, `sheetData`보다 앞에
`conditionalFormatting`이 나오는 워크시트가 여기에 해당합니다. 이 경로에서는
`sheetData`를 임시 파일에 저장한 뒤 별도 문서로 파싱합니다. 두 경로 모두 같은
값과 파싱 오류를 반환하지만, 대체 경로는 속도가 느리고 임시 디렉터리에 쓸 수
없으면 I/O 오류로 실패합니다. 자세한 내용은
[아키텍처](./architecture.md#워크시트-읽기)와
[알려진 제한 사항](./guide/known-limitations.md#일부-워크시트는-더-느린-일반-리더를-사용합니다)을
참고하세요.

### 워크시트 쓰기 경로

저장할 때는 `sheetData`의 행과 셀을 직접 쓰고, 나머지 워크시트 요소는
`quick-xml` 직렬화기로 기록합니다. 이때 XML 이스케이프와 XML 1.0에서 허용되지
않는 문자 제거를 한 번에 처리합니다. 출력은 직렬화기만 사용했을 때와 바이트
단위로 동일하며, 같은 빌드에서 같은 워크북을 저장하면 항상 동일한 XML 바이트가
생성됩니다(압축된 바이트는 애플리케이션 의존성 그래프가 선택한 deflate 백엔드에
따라 달라질 수 있습니다). 행과 셀은 쓰는 즉시 ZIP 엔트리에 스트리밍하므로
워크시트 전체 XML을 메모리에 먼저 조립하지 않으며, 파트별 저장 크기 제한도 쓰는
동안 검사합니다. `StreamWriter`는 이와 별도의 스트리밍 형식을 사용합니다.

### SVG 렌더링

SVG 렌더링은 값이나 그려지는 스타일(채우기, 테두리, 텍스트)이 있는 행과 셀만
방문하고, 행 높이도 기본값과 다른 행만 저장합니다. 작업량이 범위 넓이가 아니라
실제로 그리는 셀 수와 출력 크기를 따르므로, `trusted` 워크북에서 데이터가 적은
`A1:XFD1048576` 범위를 렌더링해도 빠르게 동작합니다. 머리글이나 눈금선을 켜면
모든 행과 열에 대한 출력이 생성되므로 비용이 출력 크기에 비례합니다. 생성되는
SVG 바이트는 기존과 동일합니다.

### 암호화 워크북

`trusted` 워크북의 암호화 저장과 열기는 패키지의 여러 사본을 메모리에 올리지
않고 4 KiB 단위로 스트리밍합니다. 256 MiB를 넘는 패키지는 임시 파일에
기록하므로 메모리 사용량은 일정하게 유지되며, 대신 임시 디스크 공간을
사용합니다(저장 시 패키지 크기의 약 2배, 열기 시 패키지 크기만큼). `untrusted`
암호화 워크북은 기존처럼 메모리 내에서 처리되며 유한 제한(`128 MiB` 기본값,
`2 GiB` 상한)이 적용됩니다. 자세한 내용은
[큰 암호화 파일](./guide/trust-levels.md#큰-암호화-파일)을 참고하세요.


벤치마크 환경
-------------

이 페이지의 라이브러리 비교 표와 오버헤드 표는 다음 환경에서 측정했습니다.

| 구성 요소 | 버전                        |
| --------- | --------------------------- |
| CPU       | Apple M4 Pro                |
| RAM       | 24 GB                       |
| OS        | macOS arm64 (Apple Silicon) |
| Node.js   | v26.12.0                    |
| Rust      | rustc 1.99.1                |

모든 수치는 시나리오당 1회 워밍업 후 5회 실행한 중앙값입니다. 최신 측정은
백그라운드 프로세스로 평균 부하가 4~6인 상태에서 진행되었으므로 유휴 머신보다
절대 시간이 약간 길 수 있습니다. 같은 스위트의 모든 라이브러리는 동일 세션에서
실행해 상대 비교의 공정성을 유지했습니다.


벤치마크 범위와 데이터
----------------------

이 페이지의 수치는 저장소에 포함된 SheetKit Rust 및 Node.js 벤치마크 스위트에서
얻었습니다. 단, [1.1과 1.0.1 비교](#v1-1-vs-1-0-1)의 단계별 표는 저장소에 독립
스크립트가 없습니다. 실제 수치는 데이터 형태, 활성화한 기능, 실행 환경에 따라
달라집니다.

벤치마크 방법론과 원시 결과는 저장소의
[`benchmarks/COMPARISON.md`][`benchmarks/COMPARISON.md` 2]에서 확인할 수
있습니다.

[`benchmarks/COMPARISON.md` 2]: https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/COMPARISON.md


성능 최적화 팁
--------------

### 읽기 모드 선택

SheetKit은 `open()` 호출 시 파싱 범위를 제어하는 세 가지 읽기 모드를 지원합니다.

| 읽기 모드       | 열기 비용                            | 열기 시 메모리          | 적합한 용도                                              |
| --------------- | ------------------------------------ | ----------------------- | -------------------------------------------------------- |
| `lazy` (기본값) | 낮음: ZIP 인덱스와 메타데이터만 파싱 | 최소                    | 대부분의 워크로드(첫 접근 시 시트 파싱)                  |
| `eager`         | 높음: 모든 시트 파싱                 | 전체 워크북 메모리 적재 | 연 직후 모든 시트가 필요한 작업                          |
| `stream`        | 현재 `lazy`와 동일                   | 현재 `lazy`와 동일      | 향후 확장용 모드(현재 코어에서는 `lazy`와 동일하게 동작) |

시트를 읽는 방식에 맞게 `Workbook.open`에 `readMode`를 지정하세요.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

// Lazy open(기본값): 가장 빠르게 열고 시트는 필요할 때 파싱합니다.
const wb = await Workbook.open("huge.xlsx");
const rows = wb.getRows("Sheet1"); // Sheet1이 여기서 파싱됩니다.

// Eager open: open 시 모든 시트를 파싱합니다.
const wb2 = await Workbook.open("huge.xlsx", { readMode: "eager" });

// Stream 모드: 제한된 메모리로 순방향 읽기를 수행합니다.
const wb3 = await Workbook.open("huge.xlsx", { readMode: "stream" });
const reader = await wb3.openSheetReader("Sheet1", { batchSize: 500 });
for await (const batch of reader) {
  for (const row of batch) {
    // 행 배치 처리
  }
}
~~~~

### 보조 파트 지연 로드

기본적으로 메모, 차트, 이미지, 피벗 테이블 같은 보조 파트는 `open()` 시
파싱하지 않고 해당 파트를 읽는 메서드를 처음 호출할 때 로드합니다. 모든 파트를
처음부터 파싱하려면 `auxParts: "eager"`를 전달하세요.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx", { auxParts: "eager" });
~~~~

### 읽기 중심 워크로드

`OpenOptions`를 지정해 필요한 시트와 행만 파싱하세요. 행 제한은 읽기만 할 때
효과가 있습니다. 시트를 처음 변경하는 순간 그 시트의 모든 행을 로드하기
때문입니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("huge.xlsx", {
  readMode: "lazy",
  sheetRows: 1000, // 시트당 처음 1,000행만 읽기
  sheets: ["Sheet1"], // Sheet1만 파싱
  maxUnzipSize: 100_000_000, // 압축 해제 크기 상한 지정
});
~~~~

### `SheetStreamReader`를 사용한 스트리밍 읽기

임의 셀 접근이 필요 없는 대용량 워크북에는 `openSheetReader()`로 메모리
사용량을 제한한 순방향 반복을 사용하세요. 자세한 내용은
[스트리밍과 성능](./guide/streaming-and-performance.md)과
[스트리밍 및 전송 API](./api-reference/streaming-and-transfer.md)를 참고하세요.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("huge.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Sheet1", { batchSize: 1000 });

for await (const batch of reader) {
  for (const row of batch) {
    // 한 번에 하나의 배치만 메모리에 올립니다.
  }
}
~~~~

### Raw Buffer V2 전송

`getRowsBufferV2()`는 전역 문자열 테이블을 미리 만들지 않고 행 단위로 점진적
디코딩이 가능한 인라인 문자열 포함 v2 바이너리 버퍼를 반환합니다.

~~~~ typescript
const bufV2 = wb.getRowsBufferV2("Sheet1");
~~~~

반복되는 문자열이 많은 시트라면 `stringReferences: true`를 전달하세요. 반복되는
공유 문자열은 한 번만 저장하고 이후 셀에는 4바이트 참조만 기록하며, 디코더도
문자열을 한 번만 디코딩합니다. 참조가 하나라도 포함된 버퍼는 헤더 버전이 3으로
설정되므로 SheetKit 1.1 이상 디코더가 필요합니다. `getRows`, `getRowsIterator`,
`toJSON`, `toCSV`, `toHTML`은 내부적으로 항상 참조를 사용합니다.

~~~~ typescript
const compact = wb.getRowsBufferV2("Sheet1", { stringReferences: true });
~~~~

### Copy-on-Write 저장

`lazy` 모드로 연 워크북을 저장할 때 변경되지 않은 시트는 파싱·직렬화 과정 없이
원본 ZIP 엔트리에서 바로 복사합니다. 변경되지 않은 스타일, 공유 문자열, 피벗
테이블, 슬라이서도 마찬가지입니다. 대용량 워크북에서 일부 시트만 수정할 때 저장
지연 시간이 줄어듭니다.

### 저장 내구성

`save()`는 같은 디렉터리의 임시 파일을 거쳐 대상 파일을 원자적으로 교체하되
스토리지 플러시는 생략하므로 작은 파일 저장이 빠릅니다(벤치마크 머신에서 1k x
10 워크북 기준 약 1.6 ms). 제자리 덮어쓰기보다 임시 파일 생성과 이름 변경에
저장당 약 0.2~0.4 ms가 추가됩니다. 정전 상황에서도 파일 손실을 막아야 한다면
Node.js에서는 `durable: true`를, Rust에서는 `SaveOptions { durable: true }`를
전달하세요. macOS 벤치마크 머신에서는 저장당 약 7 ms가 추가됩니다. 각 모드의
보장 범위는 [Workbook API](./api-reference/workbook.md)를 참고하세요.

### 쓰기 중심 워크로드

순차 행 쓰기에는 `StreamWriter`를 사용하세요. `StreamWriter`는 모든 행을
메모리에 쌓아 두지 않고 완성된 행 XML을 임시 파일로 내보내며, 현재 작성 중인
행과 열 설정·병합 범위 같은 시트 메타데이터만 메모리에 유지합니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("LargeSheet");

for (let i = 1; i <= 100_000; i++) {
  sw.writeRow(i, [`Item_${i}`, i * 1.5]);
}

wb.applyStreamWriter(sw);
await wb.save("output.xlsx");
~~~~

### 대용량 파일

`openSheetReader`와 `StreamWriter`를 함께 사용하면 입력 시트나 출력 시트 전체를
메모리에 올리지 않고 대용량 워크북을 변환할 수 있습니다.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("input.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Source", { batchSize: 1000 });
const sw = wb.newStreamWriter("ProcessedData");

let rowNum = 1;
for await (const batch of reader) {
  for (const row of batch) {
    sw.writeRow(
      rowNum++,
      row.cells.map((cell) => cell.numberValue ?? cell.boolValue ?? cell.value ?? null),
    );
  }
}

wb.applyStreamWriter(sw);
await wb.save("output.xlsx");
~~~~

> **참고:** `applyStreamWriter` 호출 후에는 스트리밍으로 쓴 시트의 셀 값을 바로
> 읽을 수 없습니다. 셀 값을 읽으려면 워크북을 저장한 뒤 다시 여세요.

### 신뢰할 수 있는 출처의 대용량 파일

파일을 열 때 기본 신뢰 수준은 `untrusted`이므로 정상적인 대용량 파일도 기본
크기·개수 제한에 걸릴 수 있습니다. 신뢰할 수 있는 출처의 파일이라면 Node.js에서
`trust: "trusted"`, Rust에서 `OpenOptions::new().trust(Trust::Trusted)`를
지정해 크기·개수·작업량 제한 없이 여세요. 자세한 내용은
[신뢰 수준](./guide/trust-levels.md)을 참고하세요.


다음 단계
---------

 -  [시작 가이드](./getting-started.md): 워크북 읽기와 쓰기의 기본을 익힙니다.
 -  [스트리밍과 성능](./guide/streaming-and-performance.md): Eager, Lazy,
    스트리밍 API 선택 기준을 확인합니다.
 -  [아키텍처](./architecture.md): 내부 XML, ZIP, 버퍼 설계를 살펴봅니다.
 -  [API 레퍼런스](./api-reference/): Rust와 TypeScript 메서드를 모두
    확인합니다.

CI 벤치마크 회귀 기준과 베이스라인 측정 절차는 저장소의 [`benchmarks/KPI.md`]와
[기여 가이드](./contributing.md)를 참고하세요.

[`benchmarks/KPI.md`]: https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/KPI.md
