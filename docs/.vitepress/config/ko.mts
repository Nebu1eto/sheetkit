import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { type DefaultTheme, defineConfig } from 'vitepress';
import { fixTypedocSidebarLinks } from './shared.mts';

export const ko = defineConfig({
  lang: 'ko',
  description: 'Rust, Node.js, WebAssembly를 위한 SpreadsheetML(.xlsx) 라이브러리',

  themeConfig: {
    nav: nav(),
    sidebar: {
      '/ko/guide/': sidebarGuide(),
      '/ko/api-reference/': sidebarApiReference(),
      '/typescript-api/': sidebarTypescriptApi(),
    },
    editLink: {
      pattern: 'https://github.com/Nebu1eto/sheetkit/edit/main/docs/:path',
      text: 'GitHub에서 이 페이지 편집하기',
    },
    footer: {
      message: 'MIT / Apache-2.0 라이선스로 배포됩니다.',
      copyright: 'Copyright 2025 Haze Lee',
    },
  },
});

function nav(): DefaultTheme.NavItem[] {
  return [
    {
      text: '가이드',
      items: [
        { text: '시작 가이드', link: '/ko/getting-started' },
        { text: '아키텍처', link: '/ko/architecture' },
        { text: '성능', link: '/ko/performance' },
        { text: '가이드 개요', link: '/ko/guide/' },
      ],
    },
    { text: 'API 레퍼런스', link: '/ko/api-reference/', activeMatch: '/ko/api-reference/' },
    {
      text: 'API 문서',
      items: [
        { text: 'Rust (rustdoc)', link: '/rustdoc/sheetkit/index.html', target: '_blank' },
        { text: 'TypeScript (TypeDoc)', link: '/typescript-api/' },
      ],
    },
  ];
}

function sidebarGuide(): DefaultTheme.SidebarItem[] {
  return [
    {
      text: '소개',
      items: [
        { text: '시작 가이드', link: '/ko/getting-started' },
        { text: '아키텍처', link: '/ko/architecture' },
        { text: '성능', link: '/ko/performance' },
      ],
    },
    {
      text: '가이드',
      items: [
        { text: '개요', link: '/ko/guide/' },
        { text: '기본 작업', link: '/ko/guide/basic-operations' },
        { text: '스타일', link: '/ko/guide/styling' },
        { text: '데이터 기능', link: '/ko/guide/data-features' },
        { text: '레이아웃과 보기 설정', link: '/ko/guide/layout-and-views' },
        { text: '수식과 데이터 분석', link: '/ko/guide/formulas-and-analytics' },
        { text: '스트리밍과 성능 최적화', link: '/ko/guide/streaming-and-performance' },
        { text: '보안과 호환성', link: '/ko/guide/security-and-interop' },
        { text: '렌더링', link: '/ko/guide/rendering' },
        { text: '고급 기능', link: '/ko/guide/advanced' },
        { text: '브라우저와 Web Worker', link: '/ko/guide/browser' },
        { text: 'CLI', link: '/ko/guide/cli' },
        { text: '신뢰 수준', link: '/ko/guide/trust-levels' },
        { text: 'Excel 호환성', link: '/ko/guide/excel-compatibility' },
        { text: '알려진 제한 사항', link: '/ko/guide/known-limitations' },
        { text: 'Async-First 마이그레이션 (v0.5+)', link: '/ko/guide/migration-async-first' },
        { text: '1.0 마이그레이션', link: '/ko/guide/migration-v1' },
        { text: '1.1 마이그레이션', link: '/ko/guide/migration-v1-1' },
        { text: '1.3 마이그레이션', link: '/ko/guide/migration-v1-3' },
      ],
    },
    {
      text: '커뮤니티',
      items: [
        { text: '기여 가이드', link: '/ko/contributing' },
        {
          text: 'Crates.io',
          link: 'https://crates.io/crates/sheetkit',
          target: '_blank',
        },
        {
          text: 'npm',
          link: 'https://www.npmjs.com/package/@sheetkit/node',
          target: '_blank',
        },
      ],
    },
  ];
}

function sidebarApiReference(): DefaultTheme.SidebarItem[] {
  return [
    {
      text: 'API 레퍼런스',
      items: [
        { text: '개요', link: '/ko/api-reference/' },
        { text: 'Workbook', link: '/ko/api-reference/workbook' },
        { text: 'Sheet', link: '/ko/api-reference/sheet' },
        { text: 'Cell', link: '/ko/api-reference/cell' },
        { text: 'Row & Column', link: '/ko/api-reference/row-column' },
        { text: 'Style', link: '/ko/api-reference/style' },
        { text: 'Chart', link: '/ko/api-reference/chart' },
        { text: 'Image', link: '/ko/api-reference/image' },
        { text: 'Shape', link: '/ko/api-reference/shape' },
        { text: 'Slicer', link: '/ko/api-reference/slicer' },
        { text: 'Form Control', link: '/ko/api-reference/form-control' },
        { text: 'Data Features', link: '/ko/api-reference/data-features' },
        { text: 'Formula', link: '/ko/api-reference/formula' },
        { text: 'Streaming & Transfer', link: '/ko/api-reference/streaming-and-transfer' },
        { text: 'Security & Protection', link: '/ko/api-reference/security-and-protection' },
        { text: 'Layout & Views', link: '/ko/api-reference/layout-and-views' },
        { text: 'Errors', link: '/ko/api-reference/errors' },
        { text: 'Advanced', link: '/ko/api-reference/advanced' },
      ],
    },
  ];
}

function sidebarTypescriptApi(): DefaultTheme.SidebarItem[] {
  try {
    const sidebarPath = resolve(import.meta.dirname, '../../typescript-api/typedoc-sidebar.json');
    const raw = JSON.parse(readFileSync(sidebarPath, 'utf-8'));

    return fixTypedocSidebarLinks(raw);
  } catch {
    return [{ text: 'TypeScript API', items: [{ text: 'Overview', link: '/typescript-api/' }] }];
  }
}
