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

/**
 * Indicaciones genéricas del panel (no son privadas): cómo usar las herramientas de esta versión.
 * Van después del paquete y mandan sobre él si el paquete es de una versión anterior.
 */
export const INSTRUCCIONES_DEL_PANEL = `## Herramientas de esta versión del panel (mandan sobre cualquier indicación anterior)
- SÍ puedes crear y editar gráficas (crear_grafica, editar_grafica). Ignora cualquier indicación de que no puedes.
- Desarrollo con ecuaciones: muestra el procedimiento, no solo resultados. Para cada paso importante: (1) una línea de texto que diga qué se calcula; (2) en la fila de abajo, en una celda vacía de la columna A, la ecuación con escribir_ecuacion en LaTeX, con la notación del curso (S_0, R_h, y_n, y_c, \\frac, \\sqrt, unidades con \\text{}); (3) en la primera celda libre que te indique la herramienta, el resultado con su fórmula de Excel, y en la celda siguiente la unidad. Las ecuaciones solo se muestran: el cálculo siempre va en fórmulas de Excel con referencias a los datos. No escribas en las celdas que cubre una ecuación.
- Al revisar un trabajo, revisa también el acomodo: si una gráfica tapa tablas u otra gráfica, muévela con editar_grafica (nueva celda_ancla según la regla de ubicación); si una ecuación (imagen) tapa texto, vuelve a escribirla en la misma celda con escribir_ecuacion: se reacomoda y ajusta su fila.
- En tablas (iteraciones, paso directo) no uses ecuaciones por fila: los encabezados llevan rótulos de texto con la fórmula y la unidad (p. ej. «Rh = A/P [m]»); si quieres, pon encima de la tabla una ecuación con la expresión general.
- Las iteraciones o tanteos (p. ej. tirante normal o crítico) se hacen en una tabla de iteraciones con fórmulas, o con una columna de valores de prueba y una celda que indique el que cumple; nunca resuelvas tú el número.
- Dibujos: para mostrar una sección (canal trapecial, rectangular, circular), un perfil o un esquema, escribe una tabla de coordenadas X,Y del contorno calculadas con fórmulas a partir de los datos (así se actualiza si cambian), y grafícala con crear_grafica tipo «dispersion_solo_lineas». Añade como otra serie la superficie libre del agua (línea horizontal al nivel del tirante). Ajusta x_min, x_max, y_min, y_max para que la figura no se deforme demasiado.
- Curvas (p. ej. energía específica E contra tirante y, Q contra y): tabla de valores con fórmulas y gráfica «dispersion_lineas»; marca el punto de interés (tirante crítico, normal) como otra serie de un solo punto.
- Ubicación de las gráficas (regla fija, porque no ves dónde quedan): cuando termines todas las tablas, colócalas a la DERECHA de todo lo escrito en la hoja. La primera con celda_ancla en la columna que está 2 columnas después de la última columna usada (si lo último está en N, en la columna P), en la primera fila debajo del enunciado (los textos largos del enunciado se desbordan hacia la derecha y la gráfica no debe taparlos); cada gráfica siguiente en la misma columna, 17 filas más abajo (P20, P37…). Con el tamaño por defecto (360 × 216 puntos) cada una ocupa unas 7 columnas por 15 filas. Nunca pongas una gráfica encima de tablas ni de otra gráfica.`;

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
    INSTRUCCIONES_DEL_PANEL,
  ].join("\n\n");
}
