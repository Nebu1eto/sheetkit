import { playwright } from '@vitest/browser-playwright';
import { defineConfig } from 'vitest/config';

/** Zone of every page: off UTC and off whole hours, so a wrong zone cannot pass. */
const TIME_ZONE = 'Asia/Kathmandu';

/**
 * Run `__test__/browser-mode` in headless Chromium, Firefox, and WebKit. The
 * server sends no COOP/COEP headers, so pages are not cross-origin isolated.
 */
export default defineConfig({
  worker: { format: 'es' },
  test: {
    include: ['__test__/browser-mode/**/*.spec.ts'],
    browser: {
      enabled: true,
      headless: true,
      provider: playwright({ contextOptions: { timezoneId: TIME_ZONE } }),
      instances: [{ browser: 'chromium' }, { browser: 'firefox' }, { browser: 'webkit' }],
    },
  },
});
