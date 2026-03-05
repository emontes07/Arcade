/**
 * @type {import('tsup').Options}
 */
module.exports = {
  dts: true,
  minify: false,
  bundle: false,
  sourcemap: true,
  treeshake: true,
  // Keep output layout stable for nodemon runtime requires.
  splitting: false,
  // Avoid intermittent clean-time unlink/race issues in watch mode.
  clean: false,
  outDir: "dist",
  format: ["cjs", "esm"],
  entry: [
    "src/index.ts",
    "src/server/auth/*.ts",
    "src/server/routes/admin.ts",
    "src/server/routes/agents.ts",
    "src/server/routes/prompts.ts",
    "src/server/routes/usecases.ts",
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
