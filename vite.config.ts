import path from "node:path";
import { defineConfig, type Plugin } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";

const keepPptxTransitions = (): Plugin => ({
  name: "keep-pptx-transitions",
  enforce: "pre",
  transform(code, id) {
    if (!/pptx-react-viewer[\\/].*\.css/.test(id)) return null;
    const cleaned = code
      .replace(/@media \(prefers-reduced-motion:reduce\)\{\[data-pptx-viewer\] \*,[^}]*\}\}/g, "")
      .replace(/\.pptx-reduced-motion \*,[^{]*\{[^}]*\}/g, "");
    return { code: cleaned, map: null };
  },
});

export default defineConfig({
  base: "./",
  plugins: [keepPptxTransitions(), react(), tailwindcss()],
  resolve: {
    alias: { "@": path.resolve(import.meta.dirname, "client/src") },
  },
  root: path.resolve(import.meta.dirname, "client"),
  publicDir: path.resolve(import.meta.dirname, "client/public"),
  build: {
    outDir: path.resolve(import.meta.dirname, "dist"),
    emptyOutDir: true,
    chunkSizeWarningLimit: 2500,
  },
  server: { host: true, port: 3000 },
});
