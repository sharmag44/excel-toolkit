import { defineConfig } from "tsup";

export default defineConfig({
  entry: {
    index: "src/index.ts",
    "reader/index": "src/reader/index.ts",
    "writer/index": "src/writer/index.ts",
    "transformer/index": "src/transformer/index.ts",
    "validator/index": "src/validator/index.ts",
    "converter/index": "src/converter/index.ts",
    "streaming/index": "src/streaming/index.ts",
    "import/index": "src/import/index.ts",
    "generator/index": "src/generator/index.ts",
    "editor/index": "src/editor/index.ts",
    "template/index": "src/template/index.ts",
    "errors/index": "src/errors/index.ts",
  },
  format: ["esm", "cjs"],
  dts: true,
  sourcemap: true,
  clean: true,
  splitting: false,
  treeshake: true,
  target: "node18",
});
