---
layout: home

hero:
  name: SheetKit
  text: SpreadsheetML Library for Rust and TypeScript
  tagline: Read and write Excel (.xlsx) files from Rust, Node.js, and the browser.
  image: /logo.svg
  actions:
    - theme: brand
      text: Get Started
      link: /getting-started
    - theme: alt
      text: API Reference
      link: /api-reference/
    - theme: alt
      text: GitHub
      link: https://github.com/Nebu1eto/sheetkit

features:
  - title: Rust Core and Streaming I/O
    details: Built in Rust with a streaming writer, forward XML reader, and raw buffer transfer to keep memory bounded on large workbooks.
  - title: Broad SpreadsheetML Coverage
    details: Supports 164 formula functions, 57 chart types, styles, images, shapes, pivot tables, data validation, conditional formatting, and file encryption.
  - title: Rust, Node.js, and WebAssembly
    details: Exposes typed APIs in Rust and TypeScript. Node.js bindings wrap the Rust core with napi-rs, and browser builds compile to WebAssembly.
---

