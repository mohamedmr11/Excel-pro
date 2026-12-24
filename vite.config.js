import { defineConfig } from "vite";

export default defineConfig({
  base: "./",
  resolve: {
    alias: {
      exceljs: "exceljs/dist/exceljs.min.js",
    },
  },
  build: {
    target: "es2020",
    outDir: "dist",
    emptyOutDir: true,
    chunkSizeWarningLimit: 3000,
  },
  optimizeDeps: {
    include: ["hyperformula", "chart.js", "exceljs"],
  },
});
