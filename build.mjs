// Empaqueta el panel en docs/ (carpeta que publica GitHub Pages).
// Los archivos JS y CSS llevan un hash en el nombre para que el iPad no use una copia vieja.
import * as esbuild from "esbuild";
import { createHash } from "node:crypto";
import fs from "node:fs";
import path from "node:path";

const VERSION = JSON.parse(fs.readFileSync("package.json", "utf8")).version;
const SALIDA = "docs";

const huella = (contenido) => createHash("sha256").update(contenido).digest("hex").slice(0, 10);

const resultado = await esbuild.build({
  entryPoints: ["src/main.ts"],
  bundle: true,
  minify: true,
  format: "iife",
  target: ["safari16"],
  platform: "browser",
  write: false,
  // PACKAGE_VERSION: sin esto, MathJax usa eval("require") para leer su versión, y la CSP lo bloquea.
  define: { __VERSION__: JSON.stringify(VERSION), PACKAGE_VERSION: JSON.stringify("3.2.1") },
  legalComments: "none",
});
const js = resultado.outputFiles[0].contents;
const css = fs.readFileSync("public/estilos.css");

const nombreJs = `app-${huella(js)}.js`;
const nombreCss = `estilos-${huella(css)}.css`;

fs.rmSync(SALIDA, { recursive: true, force: true });
fs.mkdirSync(path.join(SALIDA, "assets"), { recursive: true });
fs.writeFileSync(path.join(SALIDA, "assets", nombreJs), js);
fs.writeFileSync(path.join(SALIDA, "assets", nombreCss), css);

const html = fs
  .readFileSync("public/index.html", "utf8")
  .replaceAll("__APP_JS__", `assets/${nombreJs}`)
  .replaceAll("__CSS__", `assets/${nombreCss}`)
  .replaceAll("__VERSION__", VERSION);
fs.writeFileSync(path.join(SALIDA, "index.html"), html);

fs.cpSync("public/iconos", path.join(SALIDA, "iconos"), { recursive: true });
fs.copyFileSync("manifest.xml", path.join(SALIDA, "manifest.xml"));
fs.writeFileSync(path.join(SALIDA, ".nojekyll"), "");
// El panel consulta este archivo al abrir para saber si hay una versión nueva.
fs.writeFileSync(path.join(SALIDA, "version.json"), JSON.stringify({ version: VERSION }));

console.log(`Listo: ${SALIDA}/ (versión ${VERSION}, ${nombreJs}, ${(js.length / 1024).toFixed(0)} KB)`);
