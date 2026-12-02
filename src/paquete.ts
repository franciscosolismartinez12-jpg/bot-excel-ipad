// Paquete de conocimiento: instrucciones, equivalencias, índice y fichas.
// Se genera en la PC (herramientas/generar_paquete.py) y se carga una vez en el panel.

export interface EntradaIndice {
  nombre: string;
  resumen: string;
  prevalece: boolean;
}

export interface Paquete {
  version: string;
  instrucciones: string;
  equivalencias: string;
  indice: EntradaIndice[];
  fichas: Record<string, string>;
}

export const CABECERA = "PAQUETE-BOT-IPAD v";
export const FICHA_DE_ESTILO = "estilo-del-libro";
const MAX_CARACTERES = 400_000;

export function analizarPaquete(texto: string): Paquete {
  const limpio = texto.replace(/^﻿/, "").replace(/\r\n?/g, "\n");
  if (limpio.length > MAX_CARACTERES) throw new Error("El paquete es demasiado grande.");
  const primera = limpio.split("\n", 1)[0].trim();
  if (!primera.startsWith(CABECERA)) {
    throw new Error("No es un paquete del bot: la primera línea debe empezar con «PAQUETE-BOT-IPAD v».");
  }
  const bloques = new Map<string, string>();
  let actual: string | null = null;
  let lineas: string[] = [];
  const cerrar = () => {
    if (actual) bloques.set(actual, lineas.join("\n").trim());
  };
  for (const linea of limpio.split("\n").slice(1)) {
    const m = /^=== (.+) ===$/.exec(linea.trim());
    if (m) {
      cerrar();
      actual = m[1].trim();
      lineas = [];
    } else if (actual) {
      lineas.push(linea);
    }
  }
  cerrar();

  for (const fijo of ["INSTRUCCIONES", "EQUIVALENCIAS", "INDICE"]) {
    if (!bloques.get(fijo)) throw new Error(`Al paquete le falta el bloque «${fijo}».`);
  }
  const fichas: Record<string, string> = {};
  for (const [nombre, contenido] of bloques) {
    if (nombre.startsWith("FICHA ")) fichas[nombre.slice(6).trim()] = contenido;
  }
  const indice = bloques
    .get("INDICE")!
    .split("\n")
    .map((l) => l.trim())
    .filter(Boolean)
    .map((l) => {
      const [nombre, resumen = "", marca = ""] = l.split("|").map((p) => p.trim());
      return { nombre, resumen, prevalece: marca.toUpperCase() === "PREVALECE" };
    });
  for (const entrada of indice) {
    if (!fichas[entrada.nombre]) throw new Error(`El índice nombra la ficha «${entrada.nombre}», pero no viene en el paquete.`);
  }
  if (!fichas[FICHA_DE_ESTILO]) throw new Error(`Al paquete le falta la ficha «${FICHA_DE_ESTILO}».`);

  return {
    version: primera.slice(CABECERA.length - 1).trim(),
    instrucciones: bloques.get("INSTRUCCIONES")!,
    equivalencias: bloques.get("EQUIVALENCIAS")!,
    indice,
    fichas,
  };
}

/** Prompt de sistema: fijo durante toda la ejecución, para que funcione el caché. */
export function promptDeSistema(p: Paquete): string {
  const indice = p.indice
    .map((e) => `- ${e.nombre}${e.prevalece ? " (PREVALECE)" : ""}: ${e.resumen}`)
    .join("\n");
  return [
    p.instrucciones,
    "## EQUIVALENCIAS\n" + p.equivalencias,
    "## ÍNDICE DE FICHAS (pídelas con consultar_referencia)\n" + indice,
    `## FICHA ${FICHA_DE_ESTILO} (completa)\n` + p.fichas[FICHA_DE_ESTILO],
  ].join("\n\n");
}
