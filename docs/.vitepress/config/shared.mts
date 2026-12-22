import { type DefaultTheme, defineConfig } from 'vitepress';

export const shared = defineConfig({
  title: 'SheetKit',
  description: 'SpreadsheetML (.xlsx) library for Rust, Node.js, and WebAssembly',

  lastUpdated: true,
  cleanUrls: true,

  markdown: {
    // The default slugify returns decomposed (NFD) Hangul, but Markdown links are
    // composed (NFC), and the client compares both as plain strings. A core rule is
    // used because markdown.anchor.slugify would replace the default slugify, which
    // VitePress does not export for wrapping. The outline and the search index are
    // derived from the ids and permalinks changed here.
    config(md) {
      md.core.ruler.push('nfc_heading_anchors', (state) => {
        for (const token of state.tokens) {
          if (token.type === 'heading_open') {
            normalizeAttr(token, 'id');
          }

          for (const child of token.children ?? []) {
            if (child.attrGet('class') === 'header-anchor') {
              normalizeAttr(child, 'href');
            }
          }
        }
      });
    },
  },

  head: [
    ['link', { rel: 'icon', type: 'image/svg+xml', href: '/sheetkit/logo.svg' }],
    [
      'link',
      { rel: 'icon', type: 'image/png', sizes: '32x32', href: '/sheetkit/favicon-32x32.png' },
    ],
    [
      'link',
      { rel: 'icon', type: 'image/png', sizes: '16x16', href: '/sheetkit/favicon-16x16.png' },
    ],
    ['link', { rel: 'apple-touch-icon', sizes: '180x180', href: '/sheetkit/apple-touch-icon.png' }],
  ],

  themeConfig: {
    logo: '/logo.svg',
    socialLinks: [
      { icon: 'github', link: 'https://github.com/Nebu1eto/sheetkit' },
      { icon: 'npm', link: 'https://www.npmjs.com/package/@sheetkit/node' },
      { icon: 'rust', link: 'https://crates.io/crates/sheetkit' },
    ],

    search: {
      provider: 'local',
    },
  },
});

interface AttributeToken {
  attrGet(name: string): string | null;
  attrSet(name: string, value: string): void;
}

/** Rewrites one attribute of a Markdown token in composed Unicode form (NFC). */
function normalizeAttr(token: AttributeToken, name: string): void {
  const value = token.attrGet(name);

  if (value !== null) {
    token.attrSet(name, value.normalize('NFC'));
  }
}

export function fixTypedocSidebarLinks(
  items: DefaultTheme.SidebarItem[],
): DefaultTheme.SidebarItem[] {
  return items.map((item) => ({
    ...item,
    link: item.link?.replace(/^\/docs\//, '/').replace(/\.md$/, ''),
    items: item.items ? fixTypedocSidebarLinks(item.items) : undefined,
  }));
}
