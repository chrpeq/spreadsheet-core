import { defineConfig } from 'vitest/config'

// Plain Node environment: the engine is headless, so tests need no DOM, no
// environment file, no request mocking and no database.
export default defineConfig({
  test: {
    environment: 'node',
    include: ['test/**/*.test.ts'],
    testTimeout: 10_000,
  },
})
