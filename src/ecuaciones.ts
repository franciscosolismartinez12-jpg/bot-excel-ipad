// Ecuaciones bonitas: LaTeX → SVG (MathJax) → PNG, para insertarlas como imagen en Excel.
// Excel no permite que un complemento cree objetos del editor de ecuaciones.

import { mathjax } from "mathjax-full/js/mathjax.js";
import { TeX } from "mathjax-full/js/input/tex.js";
import { SVG } from "mathjax-full/js/output/svg.js";
import { liteAdaptor } from "mathjax-full/js/adaptors/liteAdaptor.js";
import { RegisterHTMLHandler } from "mathjax-full/js/handlers/html.js";
import "mathjax-full/js/input/tex/base/BaseConfiguration.js";
import "mathjax-full/js/input/tex/ams/AmsConfiguration.js";
import "mathjax-full/js/input/tex/newcommand/NewcommandConfiguration.js";

const EX_PX = 8; // 1ex en píxeles al dibujar (≈ letra de 16 px)
const NITIDEZ = 2; // se dibuja al doble para que se vea nítida en la pantalla del iPad

let documento: any = null;
let adaptador: any = null;

function preparar() {
  if (documento) return;
  adaptador = liteAdaptor();
  RegisterHTMLHandler(adaptador);
  documento = mathjax.document("", {
    InputJax: new TeX({ packages: ["base", "ams", "newcommand"] }),
    OutputJax: new SVG({ fontCache: "none" }),
  });
}

/** Devuelve el SVG de la ecuación o lanza Error si el LaTeX tiene un error. */
export function latexASvg(latex: string): { svg: string; ancho: number; alto: number } {
  preparar();
  const nodo = documento.convert(latex, { display: true, em: EX_PX * 2, ex: EX_PX, containerWidth: 2000 });
  let svg: string = adaptador.innerHTML(nodo);
  const error = /data-mjx-error="([^"]*)"/.exec(svg);
  if (error) throw new Error(`LaTeX no válido: ${error[1]}`);
  const ex = (atributo: string) => Number(new RegExp(`${atributo}="([0-9.]+)ex"`).exec(svg)?.[1] ?? "0");
  const ancho = Math.max(1, Math.ceil(ex("width") * EX_PX));
  const alto = Math.max(1, Math.ceil(ex("height") * EX_PX));
  svg = svg
    .replace(/width="[0-9.]+ex"/, `width="${ancho}"`)
    .replace(/height="[0-9.]+ex"/, `height="${alto}"`)
    .replace(/currentColor/g, "#000000");
  if (!svg.includes("xmlns=")) svg = svg.replace("<svg", '<svg xmlns="http://www.w3.org/2000/svg"');
  return { svg, ancho, alto };
}

/** Dibuja la ecuación en PNG (base64 sin prefijo) con fondo transparente y un pequeño margen. */
export async function latexAPng(latex: string): Promise<{ png: string; anchoPx: number; altoPx: number }> {
  const { svg, ancho, alto } = latexASvg(latex);
  const margen = 4;
  const imagen = new Image();
  const cargada = new Promise<void>((resolver, rechazar) => {
    imagen.onload = () => resolver();
    imagen.onerror = () => rechazar(new Error("No se pudo dibujar la ecuación en el panel."));
  });
  imagen.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
  await cargada;
  const anchoPx = ancho + 2 * margen;
  const altoPx = alto + 2 * margen;
  const lienzo = document.createElement("canvas");
  lienzo.width = anchoPx * NITIDEZ;
  lienzo.height = altoPx * NITIDEZ;
  const dibujo = lienzo.getContext("2d");
  if (!dibujo) throw new Error("El navegador no permite dibujar la ecuación.");
  dibujo.scale(NITIDEZ, NITIDEZ);
  dibujo.drawImage(imagen, margen, margen, ancho, alto);
  const url = lienzo.toDataURL("image/png");
  return { png: url.slice(url.indexOf(",") + 1), anchoPx, altoPx };
}
