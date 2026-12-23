SheetKit 기여 가이드
====================

사전 요구 사항
--------------

SheetKit을 빌드하고 테스트하려면 다음 도구가 필요합니다.

 -  **[mise] 2026.9.2 이상**: `mise.toml` 설정에 따라 고정된
    Node.js(`.node-version`), pnpm, 안정 버전 Rust, [Mr Boxington]을 함께
    설치합니다. mise가 활성화된 셸이나 `mise exec -- cargo ...`로 실행하는
    Cargo 명령은 Mr Boxington 빌드 캐시를 사용합니다.
 -  **mise 없이 직접 설치하는 경우**: `wasm32-wasip1`
    타겟(`rustup target add wasm32-wasip1`)을 포함한 최신 안정 **Rust
    툴체인**(`rustc`, `cargo`), **Node.js** 24 이상, `package.json`의
    `packageManager`에 명시된 **pnpm** 버전이 필요합니다. `wasm32-wasip1`
    타겟은 `pnpm -r build`가 WebAssembly 패키지를 빌드할 때 사용합니다.

[mise]: https://mise.jdx.dev/
[Mr Boxington]: https://mr-boxington.jdx.dev/


저장소 설정
-----------

저장소를 클론한 뒤 툴체인과 JavaScript 의존성을 설치하고 Rust 워크스페이스를
빌드하세요.

~~~~ bash
git clone https://github.com/Nebu1eto/sheetkit.git
cd sheetkit
mise install
pnpm install
cargo build --workspace
~~~~

초기 빌드가 끝나면 모든 Rust 테스트, 린트, 포매팅 검사가 통과하는지 확인하세요.

~~~~ bash
cargo test --workspace --features sheetkit-core/encryption
cargo clippy --workspace -- -D warnings
cargo fmt --check
~~~~


프로젝트 구조
-------------

저장소는 XML 스키마 타입, 핵심 스프레드시트 로직, 언어 바인딩, 예제, 문서를
다음과 같이 나누어 관리합니다.

~~~~ text
sheetkit/
  crates/
    sheetkit-xml/      # XML 스키마 타입 (serde 기반 OOXML 매핑)
    sheetkit-core/     # 핵심 비즈니스 로직 (모든 기능이 이 크레이트에 구현됨)
    sheetkit/          # 공개 파사드 크레이트 (sheetkit-core 항목 재내보내기)
  packages/
    sheetkit/          # napi-rs 기반 Node.js 바인딩
    wasm/              # 바인딩의 WebAssembly 빌드 (@sheetkit/wasm)
    browser/           # WebAssembly 빌드 위에서 동작하는 브라우저 패키지 (@sheetkit/browser)
  examples/
    rust/              # Rust 사용 예제
    node/              # Node.js 사용 예제
    web/               # 모듈 워커에서 @sheetkit/browser를 실행하는 Vite 페이지
  docs/                # 문서
~~~~


빌드 명령어
-----------

### Rust 워크스페이스

저장소 루트에서 다음 명령을 실행해 Rust 크레이트를 빌드하고 테스트, 린트,
포매팅 검사를 수행하세요.

~~~~ bash
cargo build --workspace                                 # 모든 크레이트 빌드
cargo test --workspace --features sheetkit-core/encryption  # 모든 Rust 테스트 실행
cargo clippy --workspace -- -D warnings                 # 린트 검사(경고 0개 유지)
cargo fmt --check                                       # 포매팅 검사
~~~~

### Node.js 바인딩

`packages/sheetkit` 디렉터리에서 `pnpm build`와 `pnpm test`를 실행해 네이티브
바인딩을 컴파일하고 Node.js 테스트 스위트를 실행하세요.

~~~~ bash
cd packages/sheetkit

# 전체 빌드: napi (Rust cdylib) -> typecheck -> tsdown (트랜스파일 + 선언 파일 생성)
pnpm build

# Node.js 테스트 스위트 실행
pnpm test
~~~~

`pnpm build` 파이프라인은 세 단계를 순서대로 실행합니다.

1.  `build:napi`가 Rust 코드를 컴파일하고 `binding.js`와 `binding.d.ts`를
    생성합니다.
2.  `typecheck`가 `tsc --noEmit`을 실행합니다.
3.  `build:ts`가 `tsdown`으로 `.ts` 파일을 `.js`로 트랜스파일하고 `.d.ts` 선언
    파일을 생성합니다.

TypeScript 소스 파일(`index.ts`, `buffer-codec.ts`, `sheet-data.ts`,
`open-options.ts`, `platform.ts`, 내보내기와 가져오기 모듈)과 생성된
`binding.js`/`binding.d.ts`는 Git에 커밋하며, `tsdown`이 출력하는 `.js`와
`.d.ts` 파일은 gitignore 처리됩니다. CI가 `binding.d.ts`를 다시 생성해 차이가
나면 실패하고 `@sheetkit/wasm`의 선언 파일도 여기서 파생되므로, 바인딩을 바꿀
때는 다시 생성된 `binding.d.ts`를 반드시 함께 커밋하세요.

### WebAssembly와 브라우저 패키지

저장소 루트에서 `pnpm -r build`를 실행하면 `@sheetkit/node`, `@sheetkit/wasm`,
`@sheetkit/browser`, `examples/web` 순서로 모든 패키지를 빌드합니다. 개별
패키지만 빌드하거나 테스트하려면 아래 명령을 사용하세요.

~~~~ bash
pnpm --filter @sheetkit/wasm build      # wasm32-wasip1용 cargo build -> typecheck -> tsdown
pnpm --filter @sheetkit/wasm test       # 로더 테스트
pnpm --filter @sheetkit/browser build   # 래퍼 복사 -> typecheck -> tsdown
pnpm --filter @sheetkit/browser test    # 브라우저 패키지 테스트
pnpm --filter @sheetkit/browser typecheck:declarations   # @sheetkit/node와의 API 일치 검증
~~~~

`@sheetkit/wasm`은 `packages/sheetkit/binding.d.ts`에서 선언 파일을 만들고,
`@sheetkit/browser`는 빌드된 `@sheetkit/wasm`을 기준으로 컴파일됩니다. 따라서
`@sheetkit/node`와 `@sheetkit/wasm`을 먼저 빌드하거나 `pnpm -r build`를
실행하세요. 패키지 연결 구조는
[아키텍처](./architecture.md#브라우저-패키지-packages-wasm-packages-browser)에서
확인할 수 있습니다. `dist/sheetkit.wasm`이 `.github/workflows/ci.yml`의 크기
예산 `WASM_SIZE_BUDGET`(13 MiB)을 넘으면 CI가 실패하므로, 예산은 의도적인
변경일 때만 올리세요.

`pnpm -r build` 후 저장소 루트에서 두 가지 테스트 스위트를 추가로 실행할 수
있습니다.

~~~~ bash
pnpm test:wasm      # Node.js 환경에서 WebAssembly 바인딩으로 전체 Node.js 테스트 실행
pnpm test:browser   # 헤드리스 Chromium, Firefox, WebKit에서 Vitest 브라우저 모드 실행
~~~~

`test:wasm`은 먼저 `packages/sheetkit/__test__/wasm`의 바인딩 어댑터를 타입
검사합니다. 진행 중인 저장 상태가 필요한 테스트 1건은 단일 스레드 모듈에서
재현되지 않으므로 `pnpm test`보다 테스트 1건을 의도적으로 건너뜁니다.
`test:browser`는 Playwright로 브라우저를 구동하므로 처음 실행하기 전에
브라우저를 설치해야 합니다.

~~~~ bash
pnpm --filter @sheetkit/browser exec playwright install chromium firefox webkit
~~~~


대용량 테스트
-------------

4 GiB를 넘는 워크시트나 암호화 패키지처럼 수 GiB 규모의 입력을 만드는 테스트는
시간이 오래 걸리고 디스크를 많이 쓰므로 CI나 기본 검증 게이트에 포함되지
않습니다. 대용량 입력 경로를 수정했다면 저장소 루트에서
`SHEETKIT_HEAVY_TESTS=1`을 켜고 직접 실행하세요.

~~~~ bash
pnpm test:heavy        # Rust 대용량 테스트 후 Node.js 대용량 테스트 실행
pnpm test:heavy:rust   # Rust 대용량 테스트만 실행
pnpm test:heavy:node   # 바인딩 빌드 후 Node.js 대용량 테스트 실행
~~~~

대용량 테스트의 구성과 실행 규칙은 다음과 같습니다.

 -  **활성화 조건**: Rust와 Node.js 대용량 테스트 스위트 모두
    `SHEETKIT_HEAVY_TESTS=1` 환경 변수를 확인합니다. 루트의 `pnpm test:heavy*`
    스크립트는 이 변수를 자동으로 설정합니다.
 -  **Rust**: 각 테스트는 `#[ignore = "heavy: ..."]`로 표시되어 있으며 첫
    줄에서 `SHEETKIT_HEAVY_TESTS=1`을 검사합니다. 환경 변수 없이 `--ignored`만
    넘겨 실행하면
    `heavy test: set SHEETKIT_HEAVY_TESTS=1 (see docs/contributing.md)` 오류와
    함께 즉시 실패합니다. 무시된 테스트도 `cargo test` 실행 시마다 컴파일되며,
    입력 크기가 크므로 `--release` 빌드가 필요합니다.
 -  **기타 무시된 Rust 테스트**: `pnpm test:heavy:rust`는
    `SHEETKIT_HEAVY_TESTS=1 cargo test --workspace --release --features sheetkit-core/encryption -- --ignored`를
    실행하므로
    `crates/sheetkit-core/tests/formula_default_limits_regression.rs`에 있는
    릴리스 전용 수식 워크로드 테스트도 함께 돕니다. 이 테스트들은 디버그
    빌드에서 너무 느려 `#[ignore]`로 표시되어 있으며 `SHEETKIT_HEAVY_TESTS`는
    확인하지 않습니다.
 -  **Node.js**: `__test__/*.heavy.spec.ts` 파일이
    `describe.skipIf(process.env.SHEETKIT_HEAVY_TESTS !== '1')`로 스위트를
    감쌉니다. 일반 `pnpm test` 실행 시에도 타입 검사는 수행되며 결과에는
    건너뜀으로 표시됩니다.
 -  **디스크 여유 공간 및 결과 보존**: 테스트는 시스템 임시 디렉터리에 입력
    파일을 씁니다(필요하다면 Unix에서 `TMPDIR`을 지정하세요). 전체 대용량
    테스트를 실행하려면 최소 40 GiB의 임시 디스크 여유 공간을 확보해야 하며
    실행 시간도 깁니다. `SHEETKIT_HEAVY_KEEP_DIR`을 지정하면
    `heavy_trusted_encrypted_round_trip_above_4_gib`가 생성한 암호화 워크북을
    삭제하지 않고 해당 디렉터리로 옮겨 다른 프로그램에서 열어 볼 수 있습니다.

추가 인자를 전달하면 특정 Rust 대용량 테스트 하나만 실행할 수 있습니다.

~~~~ bash
pnpm test:heavy:rust heavy_reader_event_limit_matrix --exact
SHEETKIT_HEAVY_TESTS=1 cargo test -p sheetkit-core --release --features encryption --test heavy_encryption_regression -- --ignored --exact heavy_trusted_encrypted_round_trip_above_4_gib
~~~~

대용량 테스트 목록은 다음과 같습니다.

| 테스트                                                                | 위치                                                            | 검증 내용                                                                 |
| --------------------------------------------------------------------- | --------------------------------------------------------------- | ------------------------------------------------------------------------- |
| `heavy_reader_event_limit_matrix`                                     | `crates/sheetkit-core/tests/heavy_reader_limits_regression.rs`  | 모든 워크시트 읽기 경로에서 건너뛴 XML 이벤트 예산 한도 경계              |
| `heavy_trusted_full_sheet_round_trip`                                 | `crates/sheetkit-core/tests/heavy_trust_regression.rs`          | `trusted` 시트 1,048,576행 저장 후 다시 열기                              |
| `heavy_trusted_part_above_4_gib_uses_zip64`                           | `crates/sheetkit-core/tests/heavy_trust_regression.rs`          | 4 GiB를 넘는 파트를 ZIP64로 저장                                          |
| `heavy_serialized_part_above_4_gib_is_written_again_with_zip64`       | `crates/sheetkit-core/src/workbook/trust_tests.rs`              | 직렬화 중 4 GiB를 넘은 파트를 ZIP64로 다시 쓰기                           |
| `heavy_agile_stream_above_4_gib`, `heavy_standard_stream_above_4_gib` | `crates/sheetkit-core/src/crypt/stream_tests.rs`                | 4 GiB를 넘는 스트리밍 암호화와 복호화                                     |
| `heavy_trusted_encrypted_round_trip_above_4_gib`                      | `crates/sheetkit-core/tests/heavy_encryption_regression.rs`     | 4 GiB를 넘는 `trusted` 암호화 저장·열기 및 `untrusted` 거부와 안내 문구   |
| `heavy_trusted_whole_column_workloads`                                | `crates/sheetkit-core/tests/heavy_formula_ranges_regression.rs` | `trusted` 워크북에서 가득 찬 열 전체를 대상으로 하는 열 전체 수식         |
| `heavy_trusted_stream_exceeds_default_formula_text`                   | `crates/sheetkit-core/tests/stream_writer_semantics.rs`         | `trusted` stream writer가 `untrusted` 기본값보다 긴 수식 텍스트 허용      |
| `trust-large-output.heavy.spec.ts`                                    | `packages/sheetkit/__test__/`                                   | `untrusted` 기본 한도를 넘는 Node.js 출력(64 MiB 초과 CSV 등)과 안내 문구 |


차분 테스트와 보존 테스트
-------------------------

`sheetkit-core`의 테스트 모듈 세 개는 생성된 입력으로 빠른 코드 경로를 단순한
기준 구현과 비교합니다. `workbook/io/reader_differential.rs`,
`workbook/io/writer_differential.rs`, `formula/range_differential.rs`이며,
기본적으로 각각 1,000개, 1,000개, 200개의 케이스를 실행합니다. 개수를 바꾸려면
`SHEETKIT_DIFF_CASES`를 설정하세요. 예를 들어 리더를 수정한 뒤 더 오래 탐색할
때 사용합니다.

~~~~ bash
SHEETKIT_DIFF_CASES=20000 cargo test --release -p sheetkit-core \
  --features encryption --lib differential
~~~~

매주 실행되는 Fuzz 워크플로는 `cargo-fuzz` 타깃과 함께 이 테스트들을 release
모드에서 문서 20,000개와 범위 케이스 2,000개로 실행합니다.

`crates/sheetkit-core/tests/package_fidelity.rs`는 연 파일의 내용이 유지되는지
검증합니다. 모든 읽기 모드에서 워크북에 각 편집 시나리오를 적용하고 전후의
파트를 비교합니다. 실패하면 사라진 요소나 속성을 시나리오, 모드, 파트, 위치와
함께 출력합니다. 검증하는 내용을 늘리려면 다음과 같이 하세요.

1.  표준의 요소 순서와 타입에 맞는 리터럴 XML로
    `tests/support/rich_fixture.rs`에 내용을 추가합니다.
2.  테스트를 실행합니다. 보고된 손실은 모두 수정해야 할 결함입니다.
3.  다시 계산되는 값처럼 내용이 사라지는 것이 올바른 경우에는 이유와 함께
    `tests/support/xml_inventory.rs`의 `ALLOWED`에 항목을 추가합니다.
4.  새로운 종류의 편집은 테스트의 `SCENARIOS`에 항목을 추가하고, 다시 열었을 때
    편집이 반영되었는지 확인하는 검사를 함께 작성합니다.


개발 워크플로우
---------------

SheetKit은 테스트 주도 개발(TDD) 방식을 따릅니다.

1.  **테스트를 먼저 작성**해 기대하는 동작을 정의합니다.
2.  모든 테스트가 통과할 때까지 **기능을 구현**합니다.
3.  작업을 마치기 전에 **검증 체크리스트를 모두 실행**합니다.

### 검증 체크리스트                                           {#검증-체크리스트}

변경 사항이 영향을 미치는 모든 게이트를 실행하세요. CI도 동일한 항목을
검사합니다.

 -  [ ] `cargo build --workspace`: 오류 없이 컴파일됩니다.
 -  [ ] `cargo clippy --workspace -- -D warnings`: 경고 없이 통과합니다.
 -  [ ] `cargo clippy -p sheetkit --features cli -- -D warnings`와
    `cargo clippy -p sheetkit-core --all-targets -- -D warnings`: CLI, 테스트,
    암호화를 제외한 빌드를 검사합니다.
 -  [ ] `cargo fmt --check`: 포매팅 검사를 통과합니다.
 -  [ ] `cargo test --workspace --features sheetkit-core/encryption`: CLI
    테스트를 제외한 모든 Rust 테스트를 통과합니다.
 -  [ ] `cargo test -p sheetkit --features cli`: CLI 테스트를 통과합니다.
 -  [ ] `RUSTDOCFLAGS="-D warnings" cargo doc --no-deps --workspace`: rustdoc이
    경고 없이 빌드됩니다.
 -  [ ] `pnpm check`: `oxlint`, `oxfmt --check`, `hongdown --check`와 린트
    규칙, `scripts`, `examples/node`, `benchmarks/node`, `docs/.vitepress`의
    타입 검사를 통과합니다.
 -  [ ] `pnpm check:snippets`: `README.md`와 영어 문서의 Rust 코드 조각을
    컴파일하며, 오류나 경고가 있으면 실패합니다. 코드 조각이나 공개 Rust API를
    바꿨을 때 실행하세요. `fn main`이 없는 블록은 같은 페이지의 앞선 블록에서
    정의한 값 가운데 스크립트의 `contextValues`에 있는 값을 사용할 수 있습니다.
    컴파일하지 않아야 하는 블록은 `rust,ignore`로 표시합니다.
 -  [ ] `pnpm lint:md`: Markdown 린트 및 포매팅 검사(`hongdown --check`)를
    통과합니다.
 -  [ ] `pnpm -r build`: 모든 패키지가 의존성 순서대로 빌드됩니다.
 -  [ ] `pnpm test`와 `pnpm --filter @sheetkit/node typecheck:declarations`:
    Node.js 테스트와 선언 파일 검사를 통과합니다.
 -  [ ] `pnpm --filter @sheetkit/wasm test`,
    `pnpm --filter @sheetkit/browser test`,
    `pnpm --filter @sheetkit/browser typecheck:declarations`, `pnpm test:wasm`,
    `pnpm test:browser`: WebAssembly와 브라우저 테스트를 통과합니다.
 -  [ ] `pnpm docs:build`: 문서가 경고 없이 빌드됩니다.

선택 사항(CI 게이트 아님): 신뢰 수준 제한, ZIP64, 암호화 스트리밍, 워크시트
리더·라이터처럼 대용량 입력 동작을 변경했다면 `pnpm test:heavy`를 실행하세요.
벤치마크 회귀 기준과 베이스라인 측정 절차는 저장소의 [`benchmarks/KPI.md`]를
참고하세요.

[`benchmarks/KPI.md`]: https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/KPI.md


코드 스타일
-----------

### Rust

 -  표준 Rust 관례를 따르며 자동 포매팅에 `cargo fmt`를 사용합니다.
 -  `cargo fmt`는 직접 수정하지 않은 크레이트의 파일도 재포매팅할 수 있으므로
    포매팅 후 `git diff`를 확인하고 변경된 파일을 커밋에 포함하세요.

### TypeScript와 JavaScript

 -  린팅에는 `oxlint`, 포매팅에는 `oxfmt`를 사용하며 `pnpm check`(또는 자동
    수정 시 `pnpm check:write`)로 검사합니다.
 -  모든 JavaScript와 TypeScript 코드는 ESM만 사용합니다.

### Markdown과 문서

 -  Markdown 파일은 `hongdown`으로 포매팅하고 검사합니다. 검사는
    `pnpm lint:md`(`hongdown --check`), 자동 포매팅은
    `pnpm format:md`(`hongdown --write`)를 사용하며 설정은 `.hongdown.toml`에
    있습니다.

### 일반 규칙

 -  **코드 내 모든 곳에 영어 사용**: 변수 이름, 문자열 리터럴, 주석, 테스트
    데이터는 모두 영어로 작성합니다(예: `"Name"`, `"Sales"`, `"Employee List"`).
 -  **문서 주석**: Rust에는 `///`, TypeScript에는 `/** */`를 사용해 입력, 동작,
    출력을 간결하게 적습니다.
 -  **인라인 주석**: 코드만 보고 바로 파악하기 어려운 로직에만 작성합니다.
 -  **장식용 주석 금지**: 주석 배너, 구분선, 이모지를 넣지 않습니다.


새 기능 추가
------------

Rust와 Node.js 전반에 새 기능을 구현할 때는 다음 단계를 따르세요.

### 1단계: XML 타입 (필요한 경우)

새 OOXML XML 구조가 필요하면 `crates/sheetkit-xml/src/`에 serde 기반 타입을
추가합니다. 다루는 OOXML 파트에 따라 새 모듈을 만들거나 기존 모듈을 확장하세요.

### 2단계: 핵심 비즈니스 로직

`crates/sheetkit-core/src/`에 기능을 구현합니다. 여러 기여자가 동시에 작업할 때
병합 충돌을 줄이기 위해 `crates/sheetkit-core/src/workbook/` 같은 큰 기존
모듈에 덧붙이지 말고 독립 모듈 파일(예: `feature_name.rs`)로 분리하세요.

핵심 동작을 검증하는 단위 테스트는 같은 파일 안의 `#[cfg(test)]` 모듈에
작성하고, 새 모듈을 `crates/sheetkit-core/src/lib.rs`에 등록하세요.

### 3단계: 파사드 재내보내기 (필요한 경우)

사용자가 직접 가져다 써야 하는 공개 타입을 추가했다면
`crates/sheetkit/src/lib.rs`에서 재내보내기하세요.

### 4단계: Node.js 바인딩

`packages/sheetkit/src/lib.rs`에 napi 바인딩을 추가합니다.

 -  핵심 구현에 위임하는 `#[napi]` 메서드를 `Workbook`에 추가합니다.
 -  새 설정이나 결과 타입에 `#[napi(object)]` 구조체를 정의합니다.
 -  다형 매개변수나 반환 값에는 `Either` 타입을 사용합니다.

이어서 `packages/sheetkit/index.ts`의 TypeScript 래퍼를 갱신합니다.

 -  `this.#native`에 위임하는 메서드를 `Workbook`에 추가합니다.
 -  napi가 생성한 `binding.d.ts` 시그니처에 맞춰 타입 어노테이션을 작성합니다.
 -  새 공개 타입을 `binding.js`에서 재내보내기합니다.

`pnpm -r build`를 실행하면 WebAssembly 선언 파일과 브라우저 래퍼가 이
파일들에서 자동으로 만들어지므로 `@sheetkit/wasm`이나 `@sheetkit/browser`에
중복 바인딩을 작성할 필요는 없습니다. 다만 `Buffer`, `node:*` 모듈 등
브라우저에 없는 런타임별 API는 반드시 `packages/sheetkit/platform.ts`를 거쳐
호출하고 `packages/browser/src/platform.ts`에 웹 구현을 추가해야 브라우저
빌드가 정상적으로 컴파일되고 동일하게 동작합니다.

### 5단계: Node.js 테스트

`packages/sheetkit/__test__/*.spec.ts` 아래에 기능별 테스트 파일(예:
`sparkline.spec.ts`, `vba.spec.ts`, `trust-level.spec.ts`)을 추가해 바인딩을
검증하세요. 일반적인 워크북 기능의 테스트는 `features/cells.spec.ts`처럼
`packages/sheetkit/__test__/features/<feature>.spec.ts`에 작성하세요.

### 6단계: 재빌드 및 검증

바인딩을 다시 빌드하고 [검증 체크리스트](#검증-체크리스트) 전체를 실행하세요.


워크스페이스 레이아웃
---------------------

### Cargo 워크스페이스

Cargo 워크스페이스는 다음 멤버로 구성됩니다.

 -  `crates/sheetkit-xml`
 -  `crates/sheetkit-core`
 -  `crates/sheetkit`
 -  `packages/sheetkit` (`Cargo.toml` 패키지 이름: `sheetkit-node`)
 -  `examples/rust`
 -  `benchmarks/rust` 및 `benchmarks/rust-comparison`
 -  `vendor/zip` (벤더링된 ZIP 포크)

### pnpm 워크스페이스

pnpm 워크스페이스는 다음 패키지 그룹을 포함합니다.

 -  `packages/*`
 -  `examples/*`
 -  `benchmarks/*`


의존성
------

아래 표는 Rust 워크스페이스 전반에서 사용하는 주요 크레이트 목록입니다.

| 크레이트               | 용도                                                               |
| ---------------------- | ------------------------------------------------------------------ |
| `quick-xml`            | XML 파싱 및 직렬화(`serialize`, `overlapped-lists` 기능 포함)      |
| `serde`                | XML 타입용 파생 기반 직렬화 및 역직렬화                            |
| `zip`                  | `.xlsx` 파일용 ZIP 아카이브 처리(`deflate` 기능 포함)              |
| `thiserror`            | 오류 타입 정의용 파생 매크로                                       |
| `nom`                  | 수식 문자열을 AST로 파싱                                           |
| `napi` / `napi-derive` | Node.js 네이티브 애드온 바인딩(v3, compat-mode 미사용)             |
| `jiff`                 | 공개 Rust civil 날짜·시각 타입과 시스템 시계·시간대 처리           |
| `tempfile`             | 임시 스풀 파일과 테스트용 임시 파일 생성(WASI에서는 `TMPDIR` 사용) |
| `pretty_assertions`    | 테스트에서 가독성 높은 어설션 diff 출력                            |


자주 발생하는 문제
------------------

### ZIP 압축 옵션

ZIP 엔트리를 기록할 때는 항상 Deflated 압축 방식을 지정하세요.

~~~~ rust
SimpleFileOptions::default().compression_method(CompressionMethod::Deflated)
~~~~

### 커밋 파일 스테이징

직접 수정한 파일만 지정해 스테이징하세요. `git add -A`나 `git add .`를 실행하면
생성된 산출물, 테스트 파일, 의도하지 않은 변경 사항이 함께 포함될 수 있습니다.

### 테스트 출력 파일

`fixtures/` 바깥에서 테스트가 생성한 `.xlsx` 파일은 gitignore 처리되므로
저장소에 커밋하지 마세요.

### 네임스페이스 접두사 처리

일부 OOXML 네임스페이스 접두사(`dc:`, `dcterms:`, `cp:`, `vt:`)는 `serde`가
자동으로 처리하지 못하므로 `quick-xml` 리더와 라이터를 직접 작성해야 합니다.

### 수식 파서

`crates/sheetkit-core/src/formula/parser.rs`의 수식 파서는 리터럴, 참조, 함수
이름을 `nom` 콤비네이터로 읽으며 `parse_expr`는 중첩 식을 재귀 호출 대신 명시적
힙 스택에서 처리합니다. WebAssembly에서는 네이티브 호출 스택이 JavaScript
엔진의 작은 스택을 사용하므로 새 수식 문법도 네이티브 스택을 쓰지 않도록
구현하세요.
