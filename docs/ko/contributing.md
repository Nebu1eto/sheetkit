# SheetKit 기여 가이드

## 사전 요구 사항

- **[mise](https://mise.jdx.dev/) 2026.9.2 이상** -- 고정된 Node.js(`.node-version`)와 함께 pnpm, 안정 버전 Rust, [Mr Boxington](https://mr-boxington.jdx.dev/)(`mise.toml`)을 설치합니다. mise가 활성화된 셸이나 `mise exec -- cargo ...`로 실행한 Cargo는 Mr Boxington 빌드 캐시를 거칩니다
- mise를 사용하지 않는 경우: `wasm32-wasip1` target(`rustup target add wasm32-wasip1`)을 포함한 최신 안정 **Rust 툴체인**(rustc, cargo), **Node.js** >= 24, `package.json`의 `packageManager`에 명시된 **pnpm** 버전이 필요합니다. mise는 `mise.toml`에 따라 이 target을 설치하며, `pnpm -r build`가 WebAssembly 패키지를 build할 때 필요합니다

## 저장소 설정

```bash
git clone <repo-url>
cd sheetkit
mise install
pnpm install
cargo build --workspace
```

클론 후 전체 워크스페이스가 빌드되고 모든 테스트가 통과하는지 확인합니다:

```bash
cargo test --workspace
cargo clippy --workspace
cargo fmt --check
```

## 프로젝트 구조

```
sheetkit/
  crates/
    sheetkit-xml/      # XML 스키마 타입 (serde 기반 OOXML 매핑)
    sheetkit-core/     # 핵심 비즈니스 로직 (모든 기능이 이 크레이트에 구현됨)
    sheetkit/          # 공개 파사드 크레이트 (sheetkit-core에서 재내보내기)
  packages/
    sheetkit/          # napi-rs를 통한 Node.js 바인딩
    wasm/              # 바인딩의 WebAssembly build (@sheetkit/wasm)
    browser/           # WebAssembly build 위의 브라우저 패키지 (@sheetkit/browser)
  examples/
    rust/              # Rust 사용 예제
    node/              # Node.js 사용 예제
    web/               # module worker에서 @sheetkit/browser를 실행하는 Vite 페이지
  docs/                # 문서
```

## 빌드 명령어

### Rust 워크스페이스

```bash
cargo build --workspace        # 모든 크레이트 빌드
cargo test --workspace         # 모든 Rust 테스트 실행
cargo clippy --workspace       # 린트 (경고가 없어야 함)
cargo fmt --check              # 포매팅 확인
```

### Node.js 바인딩

```bash
cd packages/sheetkit

# 전체 빌드: napi (Rust cdylib) -> typecheck -> tsdown (트랜스파일 + 선언 생성)
pnpm build

# Node.js 테스트 스위트 실행
pnpm test
```

`pnpm build` 파이프라인은 세 단계를 순서대로 실행합니다: `build:napi` (Rust 컴파일 및 `binding.js`/`binding.d.ts` 생성), `typecheck` (tsc --noEmit), `build:ts` (tsdown으로 `.ts`를 `.js`로 트랜스파일하고 `.d.ts` 선언 생성). tsdown이 생성하는 `.js`와 `.d.ts` 파일은 gitignore 처리됩니다. `binding.js`와 `binding.d.ts`도 `build:napi`가 생성하지만 커밋됩니다. CI가 `binding.d.ts`를 다시 생성해 다르면 실패하고 WebAssembly 선언 파일도 이 파일에서 만들어지므로, 바인딩을 바꿀 때마다 다시 생성된 `binding.d.ts`를 함께 커밋하세요.

### WebAssembly와 브라우저 패키지

저장소 루트에서 `pnpm -r build`를 실행하면 모든 패키지를 의존성 순서대로 build합니다. 순서는 `@sheetkit/node`, `@sheetkit/wasm`, `@sheetkit/browser`, `examples/web`입니다. 이 패키지만 build하거나 테스트하려면 다음 명령을 사용하세요.

```bash
pnpm --filter @sheetkit/wasm build      # wasm32-wasip1용 cargo build -> typecheck -> tsdown
pnpm --filter @sheetkit/wasm test       # loader 테스트
pnpm --filter @sheetkit/browser build   # wrapper 복사 -> typecheck -> tsdown
pnpm --filter @sheetkit/browser test    # 브라우저 패키지 테스트
pnpm --filter @sheetkit/browser typecheck:declarations   # @sheetkit/node와 API 일치 확인
```

`@sheetkit/wasm`은 생성된 `packages/sheetkit/binding.d.ts`에서 선언 파일을 만들고, `@sheetkit/browser`는 build된 `@sheetkit/wasm`을 기준으로 컴파일됩니다. 따라서 `@sheetkit/node`와 `@sheetkit/wasm`을 먼저 build하거나 `pnpm -r build`를 사용하세요. 패키지 간 관계는 [아키텍처](./architecture.md#브라우저-패키지-packages-wasm-packages-browser)에 설명되어 있습니다. `dist/sheetkit.wasm`이 `.github/workflows/ci.yml`의 크기 예산 `WASM_SIZE_BUDGET`(13 MiB)보다 크면 CI가 실패합니다. 예산은 의도한 경우에만 올리세요.

저장소 루트에서 실행하는 테스트 lane이 두 개 더 있으며, 둘 다 `pnpm -r build`를 먼저 실행해야 합니다.

```bash
pnpm test:wasm      # Node.js spec 전체를 Node.js에서 WebAssembly 바인딩으로 실행
pnpm test:browser   # 브라우저 lane: headless Chromium, Firefox, WebKit에서 Vitest browser mode 실행
```

`test:wasm`은 먼저 `packages/sheetkit/__test__/wasm`의 바인딩 shim을 typecheck합니다. 이 lane은 의도적으로 `pnpm test`보다 테스트 하나를 더 건너뜁니다. 그 테스트는 진행 중인 저장이 필요한데, 단일 스레드 모듈에는 그런 상태가 생기지 않습니다. `test:browser`는 Playwright로 브라우저를 실행하므로 처음 한 번 브라우저를 설치해야 합니다.

```bash
pnpm --filter @sheetkit/browser exec playwright install chromium firefox webkit
```

## 대용량 테스트

GiB 단위 입력을 만드는 테스트는 시간이 오래 걸리고 디스크를 많이 쓰므로 CI에서 실행하지 않습니다. 대용량 입력이 필요한 경로(4 GiB를 넘는 part와 암호화 파일, trusted 워크북의 큰 출력, 열 전체 수식 등)를 바꿨을 때 직접 실행하세요. 검증 게이트가 아닙니다.

```bash
pnpm test:heavy        # Rust와 Node.js 대용량 테스트를 차례로 실행
pnpm test:heavy:rust   # SHEETKIT_HEAVY_TESTS=1 cargo test --workspace --release --features sheetkit-core/encryption -- --ignored
pnpm test:heavy:node   # Node.js 바인딩을 빌드한 뒤 SHEETKIT_HEAVY_TESTS=1로 *.heavy.spec.ts만 실행
```

- 두 언어 모두 환경 변수 `SHEETKIT_HEAVY_TESTS=1`로 켭니다. 위 명령은 이 변수를 직접 설정합니다.
- Rust 대용량 테스트는 `#[ignore]`로 표시되어 있으므로 `--ignored`로 실행합니다. 입력이 크므로 `--release`로 빌드하세요. `SHEETKIT_HEAVY_TESTS=1` 없이 `--ignored`로 실행하면 테스트가 `heavy test: set SHEETKIT_HEAVY_TESTS=1 (see docs/contributing.md)` 메시지와 함께 바로 실패합니다.
- `#[ignore]`로 표시한 테스트도 `cargo test`를 실행할 때마다 컴파일됩니다.
- `pnpm test:heavy:rust`는 workspace의 `#[ignore]` 테스트를 모두 실행하므로 `crates/sheetkit-core/tests/formula_default_limits_regression.rs`의 수식 작업량 테스트도 함께 실행합니다. 이 테스트는 debug 빌드에서 너무 느려 항상 `#[ignore]`로 표시되어 있으며, `SHEETKIT_HEAVY_TESTS`는 확인하지 않습니다.
- Node.js 대용량 테스트는 `__test__/*.heavy.spec.ts` 파일이며, suite를 `describe.skipIf(process.env.SHEETKIT_HEAVY_TESTS !== '1')`로 감쌉니다. `pnpm test`는 이 파일의 타입을 검사하고 skipped로 표시합니다.
- 테스트는 입력을 직접 만들어 시스템 임시 디렉터리에 씁니다(필요하면 Unix에서 `TMPDIR`를 지정하세요). 전체 대용량 테스트를 실행하려면 임시 디스크에 40 GiB 이상의 여유 공간을 확보하세요.
- `SHEETKIT_HEAVY_KEEP_DIR`을 지정하면 `heavy_trusted_encrypted_round_trip_above_4_gib`가 만든 암호화 워크북을 지우지 않고 그 디렉터리로 옮깁니다.

테스트 하나만 실행하려면 테스트 이름을 넘기세요.

```bash
pnpm test:heavy:rust heavy_reader_event_limit_matrix --exact
SHEETKIT_HEAVY_TESTS=1 cargo test -p sheetkit-core --release --features encryption --test heavy_encryption_regression -- --ignored --exact heavy_trusted_encrypted_round_trip_above_4_gib
```

대용량 테스트 목록은 다음과 같습니다.

| 테스트 | 위치 | 내용 |
| --- | --- | --- |
| `heavy_reader_event_limit_matrix` | `crates/sheetkit-core/tests/heavy_reader_limits_regression.rs` | 모든 워크시트 읽기 경로에서 건너뛴 XML 이벤트 한도의 경계 |
| `heavy_trusted_full_sheet_round_trip`, `heavy_trusted_part_above_4_gib_uses_zip64` | `crates/sheetkit-core/tests/heavy_trust_regression.rs` | trusted 워크북의 전체 높이 시트와 4 GiB를 넘는 part(ZIP64) |
| `heavy_serialized_part_above_4_gib_is_written_again_with_zip64` | `crates/sheetkit-core/src/workbook/trust_tests.rs` | 크기를 미리 알 수 없는 part가 4 GiB를 넘을 때 ZIP64로 다시 쓰기 |
| `heavy_agile_stream_above_4_gib`, `heavy_standard_stream_above_4_gib` | `crates/sheetkit-core/src/crypt/stream_tests.rs` | 4 GiB를 넘는 스트림의 암호화와 복호화 |
| `heavy_trusted_encrypted_round_trip_above_4_gib` | `crates/sheetkit-core/tests/heavy_encryption_regression.rs` | 4 GiB를 넘는 암호화 워크북의 저장과 다시 열기 |
| `heavy_trusted_whole_column_workloads` | `crates/sheetkit-core/tests/heavy_formula_ranges_regression.rs` | trusted 워크북에서 값이 가득 찬 열에 대한 열 전체 수식 |
| `trust-large-output.heavy.spec.ts` | `packages/sheetkit/__test__/` | trusted 워크북의 64 MiB를 넘는 CSV 출력과 untrusted 오류의 안내 문구 |

## 개발 워크플로우

SheetKit은 TDD (테스트 주도 개발) 접근 방식을 따릅니다:

1. 기대하는 동작을 설명하는 **테스트를 먼저 작성**합니다.
2. 모든 테스트가 통과할 때까지 **기능을 구현**합니다.
3. 작업이 완료되기 전에 **전체 검증 체크리스트를 실행**합니다.

### 검증 체크리스트

변경 사항이 영향을 주는 게이트를 모두 실행하세요. CI는 이 게이트를 모두 실행합니다.

- [ ] `cargo build --workspace` -- 에러 없이 컴파일
- [ ] `cargo clippy --workspace -- -D warnings` -- 경고 없음
- [ ] `cargo fmt --check` -- 포매팅 올바름
- [ ] `cargo test --workspace --features sheetkit-core/encryption` -- 모든 테스트 통과
- [ ] `RUSTDOCFLAGS="-D warnings" cargo doc --no-deps --workspace` -- rustdoc 경고 없음
- [ ] `pnpm check` -- oxlint와 oxfmt 통과
- [ ] `pnpm -r build` -- 모든 패키지 build 성공
- [ ] `pnpm test`와 `pnpm --filter @sheetkit/node typecheck:declarations` -- Node.js 테스트와 선언 파일 통과
- [ ] `pnpm --filter @sheetkit/wasm test`, `pnpm --filter @sheetkit/browser test`, `pnpm --filter @sheetkit/browser typecheck:declarations`, `pnpm test:wasm`, `pnpm test:browser` -- WebAssembly와 브라우저 lane 통과
- [ ] `pnpm docs:build` -- 문서 build 성공

선택 사항이며 게이트가 아닙니다: 대용량 입력 경로를 바꿨다면 `pnpm test:heavy`를 실행하세요([대용량 테스트](#대용량-테스트)).

## 코드 스타일

### Rust

- 표준 Rust 관례를 따릅니다. 자동 포매팅에는 `cargo fmt`를 사용합니다.
- `cargo fmt`가 직접 수정하지 않은 크레이트의 파일을 재포매팅할 수 있다는 점에 유의합니다. 이러한 재포매팅된 파일도 커밋에 포함합니다.

### TypeScript / JavaScript

- 린팅에는 oxlint, 포매팅에는 oxfmt를 사용합니다 (`pnpm check`).
- 모든 JavaScript 및 TypeScript 코드에 ESM만 사용합니다.

### 일반 규칙

- **코드 내 모든 곳에서 영어 사용**: 모든 변수 이름, 문자열 리터럴, 주석, 예제 데이터 값은 영어여야 합니다. 데모나 테스트 데이터도 영어 문자열을 사용해야 합니다 (예: "Name", "Sales", "Employee List").
- **문서 주석**: Rust에는 `///`, TypeScript에는 `/** */`를 사용합니다. 입력, 동작, 출력을 간결하게 설명합니다.
- **인라인 주석**: 코드 자체에서 자명하지 않은 로직에만 사용합니다.
- **섹션 마커나 장식적 주석 금지**: 주석 배너, 구분선 또는 장식적 마커를 추가하지 않습니다.

## 새 기능 추가

새 기능을 구현할 때 다음 단계를 따릅니다:

### 1단계: XML 타입 (필요한 경우)

기능에 새로운 OOXML XML 구조가 필요한 경우 `crates/sheetkit-xml/src/`에 serde 기반 타입을 추가합니다. 관련된 OOXML 파트에 따라 새 파일을 만들거나 기존 파일을 확장합니다.

### 2단계: 핵심 비즈니스 로직

`crates/sheetkit-core/src/`에 기능을 구현합니다. 여러 기여자가 동시에 작업할 때 병합 충돌을 최소화하기 위해 로직을 자체 모듈 파일 (예: `feature_name.rs`)에 배치합니다.

같은 파일 내의 `#[cfg(test)]` 인라인 테스트 모듈에 테스트를 작성합니다. 테스트는 사소한 속성이 아닌 필수적인 동작을 검증해야 합니다.

`crates/sheetkit-core/src/lib.rs`에 새 모듈을 등록합니다.

### 3단계: facade 재내보내기 (필요한 경우)

최종 사용자가 접근해야 하는 새로운 공개 타입이 도입된 경우 `crates/sheetkit/src/lib.rs`를 통해 재내보내기되는지 확인합니다.

### 4단계: Node.js 바인딩

`packages/sheetkit/src/lib.rs`에 napi 바인딩을 추가합니다:

- 핵심 구현에 위임하는 `#[napi]` 메서드를 `Workbook` 클래스에 추가합니다.
- 새로운 설정이나 결과 타입에 대해 `#[napi(object)]` 구조체를 정의합니다.
- 다형 매개변수나 반환 값에 `Either` 타입을 사용합니다.

그런 다음 `packages/sheetkit/index.ts`의 TypeScript 래퍼를 업데이트합니다:

- `this.#native`에 위임하는 해당 메서드를 `Workbook` 클래스에 추가합니다.
- napi 생성 `binding.d.ts` 시그니처와 일치하는 타입 어노테이션을 추가합니다.
- 새로운 타입을 `binding.js`에서 재내보내기합니다.

WebAssembly 선언 파일과 브라우저 wrapper는 패키지를 build할 때 이 파일들에서 만들어지므로, 새 메서드를 위해 `@sheetkit/wasm`이나 `@sheetkit/browser`에 따로 작성할 것은 없습니다. 다만 wrapper에서 런타임별 API(`Buffer`, `node:*` 모듈 등 브라우저에 없는 API)가 필요하면 `packages/sheetkit/platform.ts`를 거쳐 사용하고, 브라우저 구현을 `packages/browser/src/platform.ts`에 추가하세요. 그렇지 않으면 브라우저 build가 컴파일되지 않거나 다르게 동작합니다.

### 5단계: Node.js 테스트

`packages/sheetkit/__test__/index.spec.ts`에 새 바인딩을 다루는 테스트 케이스를 추가합니다.

### 6단계: 재빌드 및 검증

napi 바인딩을 재빌드하고 전체 검증 체크리스트를 실행합니다 (5절 참조).

## 워크스페이스 레이아웃

### Cargo 워크스페이스

Cargo 워크스페이스에는 다음이 포함됩니다:

- `crates/sheetkit-xml`
- `crates/sheetkit-core`
- `crates/sheetkit`
- `packages/sheetkit` (napi-rs 크레이트, Cargo.toml에서 이름은 `sheetkit-node`)
- `examples/rust`
- `benchmarks/rust`와 `benchmarks/rust-comparison`
- `vendor/zip` (vendored ZIP fork)

### pnpm 워크스페이스

pnpm 워크스페이스에는 다음이 포함됩니다:

- `packages/*`
- `examples/*`
- `benchmarks/*`

## 주요 의존성

| 크레이트 | 용도 |
| --- | --- |
| `quick-xml` | XML 파싱 및 직렬화 (`serialize` 및 `overlapped-lists` 기능 포함) |
| `serde` | XML 타입을 위한 파생 기반 (역)직렬화 |
| `zip` | .xlsx 파일을 위한 ZIP 아카이브 처리 (`deflate` 기능 포함) |
| `thiserror` | 에러 타입 정의 |
| `nom` | 수식 문자열 파싱 (AST 생성) |
| `napi` / `napi-derive` | Node.js 네이티브 애드온 바인딩 (v3, compat-mode 없음) |
| `jiff` | 공개 Rust civil 날짜/시각 타입 및 시스템 시계·시간대 처리 |
| `tempfile` | 임시 spool 파일과 테스트의 임시 파일 생성. WASI에서는 바인딩이 `TMPDIR`을 사용하도록 설정합니다 |
| `pretty_assertions` | 테스트에서 개선된 어설션 diff 출력 |

## 자주 발생하는 문제

### cargo fmt 부작용

`cargo fmt`가 직접 변경하지 않은 크레이트의 파일을 재포매팅할 수 있습니다. 포매팅 후 항상 `git diff`를 확인하고 재포매팅된 파일을 커밋에 포함합니다.

### ZIP 압축 옵션

ZIP 항목을 쓸 때 항상 다음을 사용합니다:

```rust
SimpleFileOptions::default().compression_method(CompressionMethod::Deflated)
```

### 빌드 파이프라인

`pnpm build`는 세 단계를 실행합니다: `build:napi` (Rust + napi 코드 생성으로 `binding.js`/`binding.d.ts` 출력) -> `typecheck` (tsc --noEmit) -> `build:ts` (tsdown으로 `.ts`를 `.js`로 트랜스파일하고 `.d.ts` 생성). TypeScript 소스(`index.ts`, `buffer-codec.ts`, `sheet-data.ts`, `open-options.ts`, `platform.ts`)와 생성된 `binding.js`/`binding.d.ts`가 커밋되고, tsdown의 `.js`와 `.d.ts` 출력은 gitignore 처리됩니다.

### 파일 구성

새 기능은 기존의 큰 파일 (특히 `workbook.rs`)에 추가하지 말고 자체 소스 파일에 배치합니다. 이렇게 하면 여러 사람이 동시에 다른 기능을 작업할 때 병합 충돌이 줄어듭니다.

### 커밋을 위한 파일 스테이징

변경한 특정 파일만 스테이징합니다. `git add -A`나 `git add .`를 사용하지 않습니다. 이는 생성된 파일, 테스트 출력 또는 기타 의도하지 않은 변경 사항을 실수로 포함할 수 있습니다.

### 테스트 출력 파일

테스트에서 생성된 `.xlsx` 파일은 gitignore 처리되며 저장소에 커밋해서는 안 됩니다.

### 네임스페이스 접두사 처리

일부 OOXML 네임스페이스 접두사 (`dc:`, `dcterms:`, `cp:`, `vt:`)는 serde로 처리할 수 없으며 수동 quick-xml Writer/Reader 코드가 필요합니다. 기능이 문서 속성이나 유사한 네임스페이스 접두사 요소를 포함하는 경우 수동 직렬화/역직렬화 로직을 작성해야 합니다.

### 수식 파서

`crates/sheetkit-core/src/formula/parser.rs`의 수식 파서는 리터럴, 참조, 함수 이름을 `nom` 조합자로 읽고, `parse_expr`는 중첩된 식을 재귀 대신 명시적인 heap stack에 둡니다. 새 구문도 네이티브 stack을 쓰지 않게 하세요. WebAssembly에서는 이 stack이 JavaScript engine의 stack이며 작을 수 있습니다.
