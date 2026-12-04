import { defineConfig } from 'vitest/config';

// Unit tests for the file-format code (pure functions over XML and zip bytes).
// jsdom supplies DOMParser/XMLSerializer, which that code uses in the browser.
export default defineConfig({
  test: {
    environment: 'jsdom',
    include: ['src/**/*.test.ts'],
  },
});
