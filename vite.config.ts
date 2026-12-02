import { defineConfig } from "vite";
import { viteSingleFile } from "vite-plugin-singlefile";

export default defineConfig({
  root: "src/web",
  plugins: [viteSingleFile()],
  build: {
    outDir: "../../dist",
    emptyOutDir: false,
    target: "es2022",
    assetsInlineLimit: 10_000_000,
    cssCodeSplit: false,
    rollupOptions: {
      input: "src/web/app.html"
    }
  }
});
