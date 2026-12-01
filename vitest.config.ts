import { defineConfig } from "vitest/config";

export default defineConfig({
  test: {
    environment: "node",
    // Enabled for Milestone 1 foundation before domain unit tests are added in Milestone 2.
    passWithNoTests: true,
  },
});
