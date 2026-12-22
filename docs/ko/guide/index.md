SheetKit 사용자 가이드
======================

SheetKit은 Rust와 TypeScript용 SpreadsheetML 라이브러리입니다. 단일 Rust 코어가
Excel(`.xlsx`) 파일을 처리하며, `napi-rs` 바인딩으로 Node.js와
WebAssembly에서도 동일한 기능을 사용할 수 있습니다.


시작하기
--------

Rust용 `sheetkit`, Node.js용 `@sheetkit/node`, WebAssembly용
`@sheetkit/browser` 설치 방법은 [시작 가이드](../getting-started.md)를
참고하세요. `@sheetkit/node`는 지원되는 OS와 아키텍처에 대해 사전 빌드된
바이너리를 제공하므로, 미지원 환경에서 소스 빌드를 진행할 때만 Rust 툴체인이
필요합니다.

전체 메서드 시그니처와 옵션 표는 [API 레퍼런스](../api-reference/index.md)에서
확인할 수 있습니다.


가이드 목록
-----------

가이드는 핵심 기능, 런타임과 도구, 신뢰 수준과 호환성, 버전 마이그레이션
영역으로 나뉘어 있습니다.

### 핵심 기능

 -  [기본 작업](./basic-operations.md): 설치, 워크북 입출력, 시트 관리, 셀
    조작, 행과 열 조작(반복자와 아웃라인 수준 포함)을 다룹니다.
 -  [스타일](./styling.md): 스타일 등록 및 중복 제거, 글꼴, 단색 및 그래디언트
    채우기, 테두리, 정렬, 숫자 서식, 보호, 테마 색상, 서식 있는 텍스트를
    다룹니다.
 -  [데이터 기능](./data-features.md): 차트, 이미지, 도형, 슬라이서, 양식
    컨트롤, 스파크라인, 데이터 유효성 검사, 조건부 서식, 셀 병합, 하이퍼링크,
    테이블, 자동 필터, 메모, 스레드 댓글, JSON/CSV/HTML 변환을 다룹니다.
 -  [레이아웃 및 보기](./layout-and-views.md): 틀 고정 및 분할, 페이지
    레이아웃, 시트 보기 옵션, 시트 표시 여부, 정의된 이름, 문서 속성을 다룹니다.
 -  [수식 및 분석](./formulas-and-analytics.md): 수식 계산, 전체 열/행 참조, 빈
    셀 처리, 수식 제한, 피벗 테이블을 다룹니다.
 -  [스트리밍 및 성능](./streaming-and-performance.md): `StreamWriter`,
    `SheetStreamReader`, 대용량 버퍼 전송(`SheetData`, `getRowsBufferV2`,
    `setSheetDataBuffer`), API 선택 기준, 메모리 최적화를 다룹니다.
 -  [보안 및 상호 운용성](./security-and-interop.md): 워크북 및 시트 보호, 파일
    암호화, 저장 후 다시 열기 호환성, VBA 프로젝트 추출을 다룹니다.
 -  [SVG 렌더링](./rendering.md): 워크시트를 SVG로 렌더링하는 방법, 렌더링
    옵션, 지원되는 시각 기능, 현재 제한 사항을 다룹니다.
 -  [고급 기능](./advanced.md): 고급 기능 개요, 셀 참조 및 날짜 유틸리티 함수,
    전체 동작 예제를 다룹니다.

### 런타임 및 도구

 -  [브라우저와 Web Worker](./browser.md): WebAssembly 기반
    `@sheetkit/browser`를 브라우저와 모듈 Web Worker에서 실행하는 방법을
    다룹니다.
 -  [CLI](./cli.md): 커맨드 라인에서 워크북 정보를 조회하고 셀을 읽거나 시트를
    CSV로 변환하는 방법을 다룹니다.

### 신뢰 수준 및 호환성

 -  [신뢰 수준](./trust-levels.md): `untrusted`와 `trusted` 워크북 기본값,
    리소스 제한, 작업별 재정의 방법을 다룹니다.
 -  [Excel 호환성](./excel-compatibility.md): 지원하는 OOXML 요소, 수식 함수,
    날짜 체계, Excel 상호 운용성 참고 사항을 정리합니다.
 -  [알려진 제한 사항](./known-limitations.md): 현재 미지원 기능, 형식 제약,
    런타임 제한 사항을 정리합니다.

### 마이그레이션

 -  [Async-First 마이그레이션(v0.5+)](./migration-async-first.md): `ReadMode`
    매핑, `OpenOptions` 변경 사항, 스트리밍 리더 이전, Raw 버퍼 V2,
    Copy-on-Write 저장을 다룹니다.
 -  [v0.5.1에서 1.0으로 마이그레이션](./migration-v1.md): 유한한 리소스 정책과
    구조화된 오류, 희소 순회 및 출력 정책, 수식/저장/암호화/매크로/OOXML 변경
    사항을 다룹니다.
 -  [1.1 마이그레이션](./migration-v1-1.md): 열기/읽기/쓰기/저장 변경 사항,
    Node.js/Rust/CSV/CLI 변경 내역, 새 옵션과 제한, 선택 기능 활성화, 신뢰할 수
    없는 입력 처리를 다룹니다.
 -  [1.3 마이그레이션](./migration-v1-3.md): 시트 보호, 수식 오류와 캐시된
    결과, 숫자 서식, 색상, 시트 이름 변경 등 달라진 결과와 추가되거나 제거된
    API를 다룹니다.


예제
----

실행 가능한 전체 예제 프로젝트는 저장소의 `examples/rust/`, `examples/node/`,
`examples/web/` 디렉터리에서 확인할 수 있습니다.
