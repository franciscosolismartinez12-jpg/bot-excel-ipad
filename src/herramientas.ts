// Herramientas que Claude puede usar: definiciones (esquemas), validación y despacho.
// La ejecución sobre el libro la hace una implementación de `Manos` (Excel real o simulado).

import { analizarRango, tamano } from "./a1.ts";
import type { Paquete } from "./paquete.ts";

export type Celda = string | number | boolean | null;

export interface OpcionesFormato {
  formato_numero: string | null;
  negrita: boolean | null;
  cursiva: boolean | null;
  color_letra: string | null;
  relleno: string | null;
  fuente: string | null;
  tamano_letra: number | null;
  bordes: "ninguno" | "contorno" | "todos" | "inferior" | null;
  alineacion: "izquierda" | "centro" | "derecha" | null;
  ajustar_texto: boolean | null;
  ancho_columna: number | null;
  autoajustar_columnas: boolean | null;
  combinar: boolean | null;
}

export const TIPOS_GRAFICA = ["dispersion_puntos", "dispersion_lineas", "dispersion_solo_lineas", "lineas", "columnas", "barras"] as const;
export type TipoGrafica = (typeof TIPOS_GRAFICA)[number];

export interface SerieGrafica {
  nombre: string;
  /** Rango de valores X (puede llevar hoja: "Datos!A2:A20"); null en líneas/columnas usa 1, 2, 3… */
  rango_x: string | null;
  rango_y: string;
}

export interface OpcionesGrafica {
  titulo: string | null;
  titulo_eje_x: string | null;
  titulo_eje_y: string | null;
  series: SerieGrafica[] | null;
  celda_ancla: string | null;
  ancho: number | null;
  alto: number | null;
  x_min: number | null;
  x_max: number | null;
  y_min: number | null;
  y_max: number | null;
}

/** Lo que el bot puede hacer en el libro. */
export interface Manos {
  leerLibro(): Promise<string>;
  leerRango(hoja: string, rango: string): Promise<string>;
  escribirCeldas(hoja: string, rango: string, celdas: Celda[][]): Promise<string>;
  darFormato(hoja: string, rango: string, opciones: OpcionesFormato): Promise<string>;
  crearHoja(nombre: string): Promise<string>;
  crearGrafica(hoja: string, tipo: TipoGrafica, opciones: OpcionesGrafica): Promise<string>;
  editarGrafica(hoja: string, nombre: string, opciones: OpcionesGrafica): Promise<string>;
  escribirEcuacion(hoja: string, celda: string, latex: string): Promise<string>;
  borrarEcuacion(hoja: string, celda: string): Promise<string>;
}

export const LIMITES = { leer: 5000, escribir: 500, formato: 2000, series: 10 };
export const ESCRIBEN = new Set([
  "escribir_celdas", "dar_formato", "crear_hoja", "crear_grafica", "editar_grafica", "escribir_ecuacion", "borrar_ecuacion",
]);

const s = (description: string) => ({ type: "string", description });
/**
 * Opción que se puede omitir («no cambiar»). La API limita a 16 los parámetros con unión de tipos
 * (null incluido) en herramientas estrictas, así que las opciones van sin null y fuera de «required»;
 * esas herramientas no son estrictas y su entrada se valida aquí.
 */
const opc = (tipo: string, description: string) => ({ type: tipo, description });

export function definiciones(paquete: Paquete) {
  const objeto = (properties: Record<string, unknown>, requeridos: string[] = Object.keys(properties)) => ({
    type: "object",
    properties,
    required: requeridos,
    additionalProperties: false,
  });
  const serie = objeto(
    {
      nombre: s("Nombre de la serie para la leyenda."),
      rango_x: opc("string", 'Rango de X, p. ej. "Calculos!B5:B30" (omítelo en lineas/columnas/barras).'),
      rango_y: s('Rango de Y, p. ej. "Calculos!C5:C30".'),
    },
    ["nombre", "rango_y"],
  );
  return [
    {
      name: "leer_libro",
      description: "Devuelve el texto actual de todo el libro: por hoja, cada celda con su fórmula, valor y formato numérico, más gráficas y celdas combinadas.",
      input_schema: objeto({}),
    },
    {
      name: "leer_rango",
      description: `Devuelve el detalle de un rango de una hoja (máximo ${LIMITES.leer} celdas).`,
      input_schema: objeto({ hoja: s("Nombre exacto de la hoja."), rango: s("Rango en notación A1, p. ej. A1:F40.") }),
    },
    {
      name: "escribir_celdas",
      description:
        `Escribe valores o fórmulas en un rango (máximo ${LIMITES.escribir} celdas). Fórmulas en inglés con coma, empezando con "=". ` +
        "null deja la celda vacía. Devuelve los valores calculados y los errores de fórmula.",
      input_schema: objeto({
        hoja: s("Nombre exacto de la hoja."),
        rango: s("Rango en notación A1; su tamaño debe coincidir con la matriz."),
        celdas: {
          type: "array",
          description: "Matriz por filas: cada fila es una lista de celdas.",
          items: { type: "array", items: { type: ["string", "number", "boolean", "null"] } },
        },
      }),
    },
    {
      name: "dar_formato",
      description: `Da formato a un rango (máximo ${LIMITES.formato} celdas). Incluye solo las opciones que quieras cambiar.`,
      input_schema: objeto(
        {
          hoja: s("Nombre exacto de la hoja."),
          rango: s("Rango en notación A1."),
          formato_numero: opc("string", 'Código de formato invariante, p. ej. "0", "0.000", "@" para texto.'),
          negrita: opc("boolean", "Negrita."),
          cursiva: opc("boolean", "Cursiva."),
          color_letra: opc("string", "Color de letra en hexadecimal, p. ej. #1F3864."),
          relleno: opc("string", 'Color de relleno en hexadecimal, o "ninguno" para quitarlo.'),
          fuente: opc("string", "Nombre de la fuente, p. ej. Arial."),
          tamano_letra: opc("number", "Tamaño de letra en puntos."),
          bordes: { type: "string", enum: ["ninguno", "contorno", "todos", "inferior"], description: "Bordes." },
          alineacion: { type: "string", enum: ["izquierda", "centro", "derecha"], description: "Alineación horizontal." },
          ajustar_texto: opc("boolean", "Ajustar texto."),
          ancho_columna: opc("number", "Ancho de las columnas del rango, en puntos."),
          autoajustar_columnas: opc("boolean", "Autoajustar el ancho de las columnas."),
          combinar: opc("boolean", "true combina el rango; false lo separa."),
        },
        ["hoja", "rango"],
      ),
    },
    {
      name: "crear_grafica",
      description:
        "Crea una gráfica con series explícitas. Para dibujar figuras (sección de un canal, perfiles, esquemas) escribe antes una tabla de coordenadas X,Y " +
        "y usa «dispersion_solo_lineas». Lleva siempre título, títulos de ejes con unidades y leyenda; las líneas de cuadrícula se ponen solas.",
      input_schema: objeto(
        {
          hoja: s("Hoja donde se coloca la gráfica."),
          tipo: { type: "string", enum: [...TIPOS_GRAFICA], description: "dispersion_* para X numérico; lineas/columnas/barras para categorías." },
          series: { type: "array", description: `Series (máximo ${LIMITES.series}).`, items: serie },
          titulo: s("Título de la gráfica."),
          titulo_eje_x: opc("string", "Título del eje X con unidad, p. ej. «b [m]»."),
          titulo_eje_y: opc("string", "Título del eje Y con unidad."),
          celda_ancla: s("Celda donde va la esquina superior izquierda, p. ej. H3, sin tapar datos."),
          ancho: opc("number", "Ancho en puntos (por defecto 360)."),
          alto: opc("number", "Alto en puntos (por defecto 216)."),
          x_min: opc("number", "Mínimo del eje X (omítelo para automático)."),
          x_max: opc("number", "Máximo del eje X."),
          y_min: opc("number", "Mínimo del eje Y."),
          y_max: opc("number", "Máximo del eje Y."),
        },
        ["hoja", "tipo", "series", "titulo", "celda_ancla"],
      ),
    },
    {
      name: "editar_grafica",
      description: "Cambia una gráfica existente (por su nombre, que aparece en leer_libro). Incluye solo lo que quieras cambiar; «series» reemplaza todas.",
      input_schema: objeto(
        {
          hoja: s("Hoja de la gráfica."),
          nombre_grafica: s("Nombre de la gráfica."),
          titulo: opc("string", "Título."),
          titulo_eje_x: opc("string", "Título del eje X."),
          titulo_eje_y: opc("string", "Título del eje Y."),
          series: { type: "array", description: "Nuevas series (reemplazan todas).", items: serie },
          celda_ancla: opc("string", "Nueva posición."),
          ancho: opc("number", "Ancho en puntos."),
          alto: opc("number", "Alto en puntos."),
          x_min: opc("number", "Mínimo del eje X."),
          x_max: opc("number", "Máximo del eje X."),
          y_min: opc("number", "Mínimo del eje Y."),
          y_max: opc("number", "Máximo del eje Y."),
        },
        ["hoja", "nombre_grafica"],
      ),
    },
    {
      name: "escribir_ecuacion",
      description:
        "Inserta una ecuación con aspecto de editor de ecuaciones (fracciones, raíces, exponentes, subíndices, letras griegas) como imagen " +
        "anclada en una celda vacía. Escríbela en LaTeX (p. ej. Q=\\frac{1}{n}A R_h^{2/3} S_0^{1/2}). Ajusta el alto de la fila y devuelve " +
        "qué celdas cubre y cuál es la primera celda libre a su derecha, para poner ahí el resultado con su fórmula de Excel. " +
        "Si ya hay una ecuación en esa celda, la reemplaza.",
      input_schema: objeto({
        hoja: s("Nombre exacto de la hoja."),
        celda: s("Celda vacía donde va la esquina superior izquierda, p. ej. A20."),
        latex: s("Ecuación en LaTeX, sin $ ni \\[ \\]. Paquetes: base y ams."),
      }),
    },
    {
      name: "borrar_ecuacion",
      description: "Borra la ecuación (imagen) anclada en una celda. Para moverla: escríbela en la celda nueva y borra la anterior.",
      input_schema: objeto({ hoja: s("Nombre exacto de la hoja."), celda: s("Celda donde está anclada, p. ej. A20.") }),
    },
    {
      name: "crear_hoja",
      description: "Crea una hoja nueva con ese nombre. Si ya existe, avisa y no la duplica.",
      input_schema: objeto({ nombre: s("Nombre de la hoja (máx. 31 caracteres, sin : \\ / ? * [ ]).") }),
    },
    {
      name: "consultar_referencia",
      description: "Devuelve el texto completo de una ficha: un ejemplo resuelto por el dueño, con su método, fórmulas y formato.",
      input_schema: objeto({
        nombre: { type: "string", enum: paquete.indice.map((e) => e.nombre), description: "Nombre de la ficha del índice." },
      }),
    },
  ].map((h) => {
    // Estricta solo si no tiene opciones omitibles (las que sí, se validan con validar()).
    const esquema = h.input_schema as { properties: Record<string, unknown>; required: string[] };
    const estricta = esquema.required.length === Object.keys(esquema.properties).length;
    return estricta ? { ...h, strict: true } : h;
  });
}

// --- Validación (el flujo de entrada no garantiza el esquema) ---------------------------

const esTexto = (v: unknown): v is string => typeof v === "string" && v.trim() !== "";
const esCelda = (v: unknown) => v === null || ["string", "number", "boolean"].includes(typeof v);

function exigirHojaYRango(e: Record<string, unknown>, maximo: number): string | null {
  if (!esTexto(e.hoja)) return "Falta «hoja».";
  if (!esTexto(e.rango)) return "Falta «rango».";
  try {
    const t = tamano(analizarRango(e.rango));
    if (t.celdas > maximo) return `El rango tiene ${t.celdas} celdas; el máximo es ${maximo}. Divídelo.`;
  } catch (err) {
    return (err as Error).message;
  }
  return null;
}

function rangoValido(v: unknown): boolean {
  if (!esTexto(v)) return false;
  try {
    analizarRango(v);
    return true;
  } catch {
    return false;
  }
}

function validarAncla(v: unknown, obligatoria: boolean): string | null {
  if (v === null || v === undefined) return obligatoria ? "Falta «celda_ancla»." : null;
  if (!rangoValido(v) || tamano(analizarRango(v as string)).celdas !== 1) return `«celda_ancla» debe ser una sola celda, p. ej. H3 (recibí ${String(v)}).`;
  return null;
}

function validarSeries(v: unknown, obligatoria: boolean): string | null {
  if (!Array.isArray(v) || (obligatoria && v.length === 0)) return "«series» debe ser una lista con al menos una serie.";
  if (v.length > LIMITES.series) return `Máximo ${LIMITES.series} series por gráfica.`;
  for (const [i, s] of v.entries()) {
    const serie = s as Record<string, unknown>;
    if (!esTexto(serie?.nombre)) return `La serie ${i + 1} no tiene nombre.`;
    if (!rangoValido(serie.rango_y)) return `La serie «${serie.nombre}» tiene un rango_y no válido: ${String(serie.rango_y)}.`;
    if (serie.rango_x !== null && serie.rango_x !== undefined && !rangoValido(serie.rango_x)) {
      return `La serie «${serie.nombre}» tiene un rango_x no válido: ${String(serie.rango_x)}.`;
    }
  }
  return null;
}

/** Devuelve null si la entrada es válida, o el motivo del rechazo. */
export function validar(nombre: string, entrada: unknown, paquete: Paquete): string | null {
  if (typeof entrada !== "object" || entrada === null || Array.isArray(entrada)) return "La entrada debe ser un objeto.";
  const e = entrada as Record<string, unknown>;
  switch (nombre) {
    case "leer_libro":
      return null;
    case "leer_rango":
      return exigirHojaYRango(e, LIMITES.leer);
    case "escribir_celdas": {
      const error = exigirHojaYRango(e, LIMITES.escribir);
      if (error) return error;
      const t = tamano(analizarRango(e.rango as string));
      const m = e.celdas;
      if (!Array.isArray(m) || !m.every((f) => Array.isArray(f) && f.every(esCelda))) return "«celdas» debe ser una matriz de celdas.";
      if (m.length !== t.filas || m.some((f) => (f as unknown[]).length !== t.columnas)) {
        return `El rango ${e.rango} es de ${t.filas}×${t.columnas}, pero la matriz es de ${m.length}×${(m[0] as unknown[])?.length ?? 0}.`;
      }
      return null;
    }
    case "dar_formato":
      return exigirHojaYRango(e, LIMITES.formato);
    case "crear_grafica": {
      if (!esTexto(e.hoja)) return "Falta «hoja».";
      if (!TIPOS_GRAFICA.includes(e.tipo as TipoGrafica)) return `Tipo de gráfica no válido: ${String(e.tipo)}.`;
      if (!esTexto(e.titulo)) return "Falta «titulo».";
      const ancla = validarAncla(e.celda_ancla, true);
      if (ancla) return ancla;
      return validarSeries(e.series, true);
    }
    case "editar_grafica": {
      if (!esTexto(e.hoja)) return "Falta «hoja».";
      if (!esTexto(e.nombre_grafica)) return "Falta «nombre_grafica».";
      const ancla = validarAncla(e.celda_ancla, false);
      if (ancla) return ancla;
      return e.series === null || e.series === undefined ? null : validarSeries(e.series, true);
    }
    case "escribir_ecuacion": {
      if (!esTexto(e.hoja)) return "Falta «hoja».";
      if (!esTexto(e.latex)) return "Falta «latex».";
      if (e.latex.length > 1000) return "La ecuación es demasiado larga (máx. 1000 caracteres); divídela.";
      return validarAncla(e.celda, true)?.replace("celda_ancla", "celda") ?? null;
    }
    case "borrar_ecuacion":
      if (!esTexto(e.hoja)) return "Falta «hoja».";
      return validarAncla(e.celda, true)?.replace("celda_ancla", "celda") ?? null;
    case "crear_hoja":
      if (!esTexto(e.nombre)) return "Falta «nombre».";
      if (e.nombre.length > 31 || /[:\\/?*[\]]/.test(e.nombre)) return "Nombre de hoja no válido (máx. 31 caracteres, sin : \\ / ? * [ ]).";
      return null;
    case "consultar_referencia":
      return esTexto(e.nombre) && paquete.fichas[e.nombre] ? null : `No existe la ficha «${String(e.nombre)}».`;
    default:
      return `Herramienta desconocida: ${nombre}.`;
  }
}

const OPCIONES_FORMATO: (keyof OpcionesFormato)[] = [
  "formato_numero", "negrita", "cursiva", "color_letra", "relleno", "fuente", "tamano_letra",
  "bordes", "alineacion", "ajustar_texto", "ancho_columna", "autoajustar_columnas", "combinar",
];

function opcionesGrafica(e: Record<string, any>): OpcionesGrafica {
  const n = (v: unknown) => (typeof v === "number" && Number.isFinite(v) ? v : null);
  const t = (v: unknown) => (typeof v === "string" && v.trim() ? v : null);
  return {
    titulo: t(e.titulo),
    titulo_eje_x: t(e.titulo_eje_x),
    titulo_eje_y: t(e.titulo_eje_y),
    series: Array.isArray(e.series)
      ? e.series.map((s: any) => ({ nombre: String(s.nombre), rango_x: t(s.rango_x), rango_y: String(s.rango_y) }))
      : null,
    celda_ancla: t(e.celda_ancla),
    ancho: n(e.ancho),
    alto: n(e.alto),
    x_min: n(e.x_min),
    x_max: n(e.x_max),
    y_min: n(e.y_min),
    y_max: n(e.y_max),
  };
}

/** Ejecuta una herramienta ya validada. Lanza Error si falla (el mensaje se le devuelve a Claude). */
export async function despachar(nombre: string, entrada: unknown, manos: Manos, paquete: Paquete): Promise<string> {
  const motivo = validar(nombre, entrada, paquete);
  if (motivo) throw new Error(motivo);
  const e = entrada as Record<string, any>;
  switch (nombre) {
    case "leer_libro":
      return manos.leerLibro();
    case "leer_rango":
      return manos.leerRango(e.hoja, e.rango);
    case "escribir_celdas":
      return manos.escribirCeldas(e.hoja, e.rango, e.celdas);
    case "dar_formato": {
      const opciones = Object.fromEntries(OPCIONES_FORMATO.map((k) => [k, e[k] ?? null])) as unknown as OpcionesFormato;
      return manos.darFormato(e.hoja, e.rango, opciones);
    }
    case "crear_hoja":
      return manos.crearHoja(e.nombre.trim());
    case "crear_grafica":
      return manos.crearGrafica(e.hoja, e.tipo, opcionesGrafica(e));
    case "editar_grafica":
      return manos.editarGrafica(e.hoja, e.nombre_grafica, opcionesGrafica(e));
    case "escribir_ecuacion":
      return manos.escribirEcuacion(e.hoja, e.celda, e.latex);
    case "borrar_ecuacion":
      return manos.borrarEcuacion(e.hoja, e.celda);
    case "consultar_referencia":
      return paquete.fichas[e.nombre];
    default:
      throw new Error(`Herramienta desconocida: ${nombre}.`);
  }
}
