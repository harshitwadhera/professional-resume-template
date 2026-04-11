import { build } from "esbuild";
import { mkdir, readFile, rm, writeFile } from "node:fs/promises";
import path from "node:path";

const srcDir = path.resolve("src");
const outDir = path.join(srcDir, "dist");

await rm(outDir, { recursive: true, force: true });
await mkdir(outDir, { recursive: true });

await build({
  entryPoints: [path.join(srcDir, "main.ts")],
  outfile: path.join(outDir, "app.js"),
  bundle: true,
  format: "esm",
  platform: "browser",
  target: ["es2022"],
  tsconfig: path.join(srcDir, "tsconfig.json"),
  loader: {
    ".css": "text",
    ".html": "text",
  },
});

await writeFile(
  path.join(outDir, "index.html"),
  await readFile(path.join(srcDir, "index.html"), "utf8"),
  "utf8",
);

await writeFile(
  path.join(outDir, "styles.css"),
  await readFile(path.join(srcDir, "styles.css"), "utf8"),
  "utf8",
);

console.log("Built local resume app.");
