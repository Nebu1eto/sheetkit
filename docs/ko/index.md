---
layout: home

hero:
  name: SheetKit
  text: Rust와 TypeScript용 SpreadsheetML 라이브러리
  tagline: Rust, Node.js, 브라우저 환경에서 Excel(.xlsx) 파일을 읽고 씁니다.
  image: /logo.svg
  actions:
    - theme: brand
      text: 시작하기
      link: /ko/getting-started
    - theme: alt
      text: API 레퍼런스
      link: /ko/api-reference/
    - theme: alt
      text: GitHub
      link: https://github.com/Nebu1eto/sheetkit

features:
  - title: Rust 코어와 스트리밍 입출력
    details: Rust로 구현한 스트리밍 라이터, 순방향 XML 리더, raw 버퍼 전송으로 대용량 워크북에서도 메모리 사용량을 제한합니다.
  - title: 폭넓은 SpreadsheetML 기능
    details: 164개 수식 함수, 57종 차트, 스타일, 이미지, 도형, 피벗 테이블, 데이터 유효성 검사, 조건부 서식, 파일 암호화를 지원합니다.
  - title: Rust, Node.js, WebAssembly
    details: Rust와 TypeScript 모두에서 정적 타입 API를 사용할 수 있습니다. Node.js 바인딩은 napi-rs로 Rust 코어를 감싸며, 브라우저 빌드는 WebAssembly로 컴파일됩니다.
---

