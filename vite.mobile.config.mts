// Builds the editor for the Android app (npm run build:android). The page is the same as
// on Windows; src/mobile/boot.ts runs first and supplies the phone version of window.api.
import { defineConfig, type Plugin } from "vite";
import path from "node:path";
import pkg from "./package.json" with { type: "json" };

const mobile = (f: string) => path.resolve(import.meta.dirname, "src/mobile", f);

function androidPage(): Plugin {
  return {
    name: "asd-android",
    enforce: "pre",
    // The shared AI code (src/main/ai.ts) reads settings from the phone and calls the
    // Anthropic SDK through Android instead of Node.
    resolveId(source, importer) {
      if (source === "@anthropic-ai/sdk" && importer !== mobile("anthropic-sdk.ts")) return mobile("anthropic-sdk.ts");
      if (source === "./settings" && importer && path.normalize(importer).endsWith(path.join("src", "main", "ai.ts"))) return mobile("settings.ts");
      return null;
    },
    transformIndexHtml: {
      order: "pre",
      handler(html) {
        return html
          .replace('<meta charset="UTF-8" />', '<meta charset="UTF-8" />\n    <meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover, interactive-widget=resizes-content" />')
          .replace('<script type="module" src="./main.ts"></script>', '<script type="module" src="../mobile/boot.ts"></script>\n    <script type="module" src="./main.ts"></script>');
      },
    },
  };
}

export default defineConfig({
  root: "src/renderer",
  base: "./",
  define: { __APP_VERSION__: JSON.stringify(pkg.version) },
  plugins: [androidPage()],
  build: {
    outDir: "../../dist/mobile",
    emptyOutDir: true,
    chunkSizeWarningLimit: 6000,
    target: "chrome111",
  },
});
