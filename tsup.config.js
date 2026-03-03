/**
 * @type {import('tsup').Options}
 */
module.exports = {
  dts: true,
  minify: false,
  bundle: false,
  sourcemap: true,
  treeshake: true,
  splitting: true,
  clean: true,
  outDir: "dist",
  format: ["cjs", "esm"],
  entry: [
    "src/index.ts",
    "src/server/routes/admin.ts",
    "src/server/routes/prompts.ts",
    "src/server/data/*.ts",
    "src/server/sharepoint/*.ts",
    "src/data/taxonomy.ts",
    "src/Tab/data/promptsStore.ts",
    "src/Tab/data/promptsSeed.ts",
    "src/Tab/data/appCatalog.ts",
    "src/Tab/models/prompt.ts",
  ],
  tsconfig: "tsconfig.node.json",
};
