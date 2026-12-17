import { defineConfig } from 'vitest/config';

export default defineConfig({
  assetsInclude: ['**/*.xlsx'],
  test: {
    environment: 'jsdom', // needed for domparser to parse xml content
    globals: true,         // Enable global test methods like describe, it
    // harness borrowed from datencafe: plain jsdom instead of the former
    // webdriverio browser provider (no geckodriver needed, runs anywhere)
    coverage: {
      reporter: ['text', 'html'],
    },
  },
});


