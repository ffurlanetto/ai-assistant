import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    environment: 'jsdom',
    css: false,
    setupFiles: ['./tests/vitest.setup.ts'],
    include: ['tests/**/*.test.{ts,tsx}'],
    globals: true,
    passWithNoTests: true,
    coverage: {
      provider: 'v8',
      include: [
        'src/taskpane/office-mail.ts',
        'src/taskpane/ai-client.ts',
        'src/taskpane/settings.ts',
        'src/taskpane/history.ts',
        'src/taskpane/archive.ts',
        'src/taskpane/dashboard.ts',
        'src/taskpane/insights.ts',
        'src/taskpane/tasks.ts',
        'src/taskpane/data-classification.ts',
        'src/taskpane/suggestions.ts',
        'src/taskpane/telemetry.ts',
      ],
      thresholds: { branches: 80 },
    },
  },
});
