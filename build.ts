import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";

const root = import.meta.dir;
const entry = resolve(root, "src/main.ts");
const cssPath = resolve(root, "src/styles.css");
const outFile = resolve(root, "docx-doctor.html");
const docsOutFile = resolve(root, "docs/index.html");

const result = await Bun.build({
  entrypoints: [entry],
  target: "browser",
  format: "iife",
  minify: false,
  sourcemap: "none",
});

if (!result.success) {
  for (const log of result.logs) {
    console.error(log);
  }
  process.exit(1);
}

const rawJs = await result.outputs[0].text();
// Safely escape any closing script tags inside JS string literals
const safeJs = rawJs.replace(/<\/script/gi, "<\\/script");
const css = readFileSync(cssPath, "utf8");

const html = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>docx-doctor — Forensic OOXML (.docx) Repair, Renderer &amp; Vector PDF Exporter</title>
<style>
${css}
</style>
</head>
<body>
<div id="app"></div>
<script>
${safeJs}
</script>
</body>
</html>
`;

writeFileSync(outFile, html, "utf8");
mkdirSync(resolve(root, "docs"), { recursive: true });
writeFileSync(docsOutFile, html, "utf8");

const kb = (Buffer.byteLength(html, "utf8") / 1024).toFixed(1);
console.log(`Built ${outFile} (${kb} KB) and ${docsOutFile}`);
