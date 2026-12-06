SheetKit API 레퍼런스
=====================

이 레퍼런스는 `sheetkit` Rust 크레이트와 `@sheetkit/node` TypeScript 패키지의
모든 공개 메서드, 타입, 설정 옵션을 다룹니다. 각 섹션에서는 `**Rust:**`와
`**TypeScript:**` 제목 아래에 언어별 코드 예제를 제공합니다.

작업 중심의 단계별 안내가 필요하면 [사용자 가이드](../guide/index.md)를
참고하세요.


주제별 레퍼런스
---------------

API 레퍼런스는 기능 영역별로 묶인 17개 문서로 구성됩니다.

### 핵심 작업

워크북 수명 주기, 시트 관리, 셀 값, 행/열 조작 API를 다룹니다.

 -  **[워크북 입출력](./workbook.md)**: `.xlsx`, `.xlsm`, `.xltx`, `.xltm`,
    `.xlam` 파일의 생성·열기·저장, 버퍼 입출력, 신뢰 수준 및 리소스 제한 관리,
    `OpenOptions`와 `SaveOptions` 설정, `WorkbookFormat` 감지 및 지정, VBA
    프로젝트 보존을 다룹니다.
 -  **[시트 관리](./sheet.md)**: 시트 생성, 삭제, 이름 변경, 복사, 목록 조회,
    활성화 및 Excel 시트 이름 규칙을 설명합니다.
 -  **[셀 조작](./cell.md)**: 셀 값 읽기와 쓰기, `CellValue`와 `DateValue` 타입
    변환, 값 서식 지정, 날짜 감지 규칙을 다룹니다.
 -  **[행과 열 조작](./row-column.md)**: 행과 열의 삽입, 삭제, 복제, 크기 조정,
    숨기기, 그룹화, 스타일 적용 및 행/열 반복자를 다룹니다.

### 스타일링 및 서식

셀 스타일 요소와 그래디언트 채우기를 다룹니다.

 -  **[스타일](./style.md)**: 글꼴, 단색 및 그래디언트 채우기, 테두리, 맞춤,
    숫자 서식, 셀 보호를 정의하고 적용합니다.

### 콘텐츠 및 시각화

차트, 이미지, 도형, 슬라이서, 양식 컨트롤 API를 다룹니다.

 -  **[차트](./chart.md)**: 57가지 차트 타입(`ChartConfig`, `ChartSeries`,
    `View3DConfig`)을 생성하고 제목, 범례, 축, 3D 보기를 구성합니다.
 -  **[이미지](./image.md)**: 11가지 형식(PNG, JPEG, GIF, BMP, ICO, TIFF, SVG,
    EMF, EMZ, WMF, WMZ)의 이미지를 삽입하고 배치와 크기(`ImageConfig`)를
    조정하며 `PictureInfo` 메타데이터를 조회합니다.
 -  **[도형](./shape.md)**: `ShapeType`과 `ShapeConfig`로 위치, 크기, 채우기,
    테두리, 텍스트를 지정해 기본 도형을 추가합니다.
 -  **[슬라이서](./slicer.md)**: `SlicerConfig`로 Excel 테이블용 시각적 필터를
    추가하고 `SlicerInfo` 메타데이터와 항목 선택 상태를 조회합니다.
 -  **[양식 컨트롤](./form-control.md)**: 버튼, 체크 박스, 옵션 버튼, 스핀
    버튼, 스크롤 바, 그룹 박스, 레이블(`FormControlConfig`,
    `FormControlInfo`)을 셀 연결 및 매크로 바인딩과 함께 추가합니다.

### 데이터 기능 및 수식

워크시트 데이터 기능, 직렬화 유틸리티, 수식 평가 API를 다룹니다.

 -  **[데이터 기능](./data-features.md)**: 셀 병합, 하이퍼링크, 데이터 유효성
    검사, 조건부 서식, 메모, 자동 필터, Excel 테이블과 JSON·CSV·HTML 데이터
    변환을 다룹니다.
 -  **[수식](./formula.md)**: 164개 내장 함수의 수식 평가, `FormulaLimits`와
    `CellDataProvider` 구성, 전체 열/행 참조 및 빈 셀 처리 방식을 설명합니다.

### 스트리밍 및 대용량 파일

스트리밍 리더/라이터와 원시 바이너리 버퍼 전송 API를 다룹니다.

 -  **[스트리밍 및 대량 전송](./streaming-and-transfer.md)**: `StreamWriter`로
    대용량 시트를 생성하고, `SheetStreamReader`로 행을 순방향으로 읽으며,
    `getRowsBuffer`, `getRowsBufferV2`, `SheetData`, `setSheetDataBuffer`로 셀
    데이터를 일괄 전송합니다.

### 보안 및 레이아웃

파일 암호화, 보호 설정, 인쇄 레이아웃, 보기 옵션을 다룹니다.

 -  **[보안 및 보호](./security-and-protection.md)**: 암호 기반 파일 암호화 및
    복호화, 워크북 보호, 시트 보호 설정을 다룹니다.
 -  **[레이아웃 및 보기](./layout-and-views.md)**: 틀 고정 및 분할, 페이지
    레이아웃과 인쇄 설정, 시트 보기 옵션(눈금선, 확대/축소, 수식 표시), 시트
    표시 여부를 구성합니다.

### 오류 및 고급 기능

구조화된 오류 처리, 워크북 메타데이터, 피벗 테이블, 스파크라인, 유틸리티 함수를
다룹니다.

 -  **[오류 및 제한](./errors.md)**: Rust `Error` 열거형의 50개 배리언트와
    TypeScript의 `ResourceLimitError`, `isResourceLimitError` 처리 방법을
    정리합니다.
 -  **[고급 기능](./advanced.md)**: 정의된 이름, 문서 속성, 피벗 테이블,
    스파크라인, 테마 색상, 부분 서식이 적용된 서식 있는 텍스트, 스레드 댓글,
    VBA 프로젝트 추출, Rust 날짜 및 셀 참조 유틸리티 함수를 다룹니다.
