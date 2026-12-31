import { defineConfig } from "vitest/config";

export default defineConfig({
  resolve: { tsconfigPaths: true },
  test: {
    environment: "node",
    include: ["src/**/*.test.ts", "templates/**/*.test.ts"],
    testTimeout: 60_000,
    // Tests get their own database, never the development one.
    env: {
      TEMPLATE_ROWS: "120", // short tables: see templates/blocks.ts
      DATABASE_URL: process.env.TEST_DATABASE_URL ?? "postgres://store:store@127.0.0.1:5440/store_test",
      APP_URL: "http://localhost:3020",
      APP_SECRET: "test-secret-test-secret-test-secret",
      MPESA_ENV: "fake",
      MPESA_CALLBACK_SECRET: "test-callback-secret",
      CRON_SECRET: "test-cron-secret",
    },
  },
});
