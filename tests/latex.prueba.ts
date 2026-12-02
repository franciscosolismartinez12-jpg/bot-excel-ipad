// Comprueba que MathJax acepta el LaTeX de los ejemplos de las instrucciones (sin navegador).
import { latexASvg } from "../src/ecuaciones.ts";

const ejemplos = [
  "\\begin{aligned}&\\textbf{Paso 3. Radio hidráulico}\\\\ &R_h=\\frac{A}{P}=\\frac{19.5389\\ \\text{m}^2}{12.0658\\ \\text{m}}=1.6194\\ \\text{m}\\end{aligned}",
  "\\begin{aligned}&\\textbf{Paso 2. Tirante crítico}\\\\ &y_c=\\sqrt[3]{\\frac{Q^2}{g\\,b^2}}=\\sqrt[3]{\\frac{(4.00)^2}{(9.81)(4.00)^2}}=1.1771\\ \\text{m}\\end{aligned}",
  "M=\\frac{Q^2}{gA}+\\frac{b\\,y^2}{2}+\\frac{k\\,y^3}{3}",
  "\\Delta x=\\frac{E_2-E_1}{S_0-\\bar{S}_f}",
];
let fallas = 0;
for (const e of ejemplos) {
  try {
    const { ancho, alto } = latexASvg(e);
    console.log(`OK ${ancho}×${alto}px  ${e.slice(0, 60)}`);
  } catch (err) {
    fallas++;
    console.log(`FALLA ${(err as Error).message}  ${e.slice(0, 60)}`);
  }
}
try {
  latexASvg("\\frac{1}{");
  console.log("FALLA: un LaTeX roto no se detectó");
  fallas++;
} catch (err) {
  console.log(`OK error detectado: ${(err as Error).message}`);
}
process.exit(fallas ? 1 : 0);
