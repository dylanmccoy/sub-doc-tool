// Builds the whole tool into one HTML file: dist/sub-doc-tool.html
import { createHash } from "node:crypto";
import { mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { build } from "esbuild";

const read = async (path) => (await readFile(path, "utf8")).replaceAll("\r\n", "\n");
const hash = (text) => `'sha256-${createHash("sha256").update(text).digest("base64")}'`;

const { version } = JSON.parse(await read("package.json"));
const bundle = await build({
  entryPoints: ["src/page/page.ts"],
  bundle: true,
  minify: true,
  write: false,
  charset: "utf8",
  target: ["chrome109", "firefox115", "safari16"],
});
// Inside a script element, "<!--" can change where the browser thinks the script ends.
const js = bundle.outputFiles[0].text.trim().replaceAll("<!--", "<\\!--");
if (/<\/script/i.test(js)) throw new Error("The bundled script would close its own script element.");
const css = (await read("src/page/page.css")).trim();

// Nothing may load or connect; only the script and style in this file may run.
const csp = [
  "default-src 'none'",
  `script-src ${hash(js)}`,
  `style-src ${hash(css)}`,
  "base-uri 'none'",
  "form-action 'none'",
].join("; ");

const values = { csp, css, js, version };
const html = (await read("src/page/index.html")).replace(/\{\{(\w+)\}\}/g, (_, name) => values[name]);

await rm("dist", { recursive: true, force: true });
await mkdir("dist");
await writeFile("dist/sub-doc-tool.html", html);
console.log(`Built dist/sub-doc-tool.html (version ${version}, ${Math.round(html.length / 1024)} KB)`);
