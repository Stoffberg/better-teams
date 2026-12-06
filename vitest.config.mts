import path from "node:path";
import tailwindcss from "@tailwindcss/vite";
import react from "@vitejs/plugin-react";
import { defineConfig } from "vitest/config";

export default defineConfig({
  plugins: [react(), tailwindcss()],
  resolve: {
    alias: {
      "@better-teams/app": path.resolve(
        import.meta.dirname,
        "./packages/app/src",
      ),
      "@better-teams/core": path.resolve(
        import.meta.dirname,
        "./packages/core/src",
      ),
      "@better-teams/desktop-electron/preload": path.resolve(
        import.meta.dirname,
        "./packages/desktop-electron/src/preload/contracts.ts",
      ),
      "@better-teams/ui": path.resolve(
        import.meta.dirname,
        "./packages/ui/src",
      ),
    },
  },
  test: {
    globals: true,
    environment: "happy-dom",
    setupFiles: ["./vitest.setup.ts"],
    include: ["packages/**/*.test.{ts,tsx}"],
  },
});
