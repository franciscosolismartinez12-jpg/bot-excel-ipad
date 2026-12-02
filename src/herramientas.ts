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

/** Lo que el bot puede hacer en el libro. */
export interface Manos {
  leerLibro(): Promise<string>;
  leerRango(hoja: string, rango: string): Promise<string>;
  escribirCeldas(hoja: string, rango: string, celdas: Celda[][]): Promise<string>;
  darFormato(hoja: string, rango: string, opciones: OpcionesFormato): Promise<string>;
  crearHoja(nombre: string): Promise<string>;
}

export const LIMITES = { leer: 5000, escribir: 500, formato: 2000 };
export const ESCRIBEN = new Set(["escribir_celdas", "dar_formato", "crear_hoja"]);

const s = (description: string) => ({ type: "string", description });
const nulo = (tipo: string | string[], description: string) => ({
  type: Array.isArray(tipo) ? [...tipo, "null"] : [tipo, "null"],
  description,
});

export function definiciones(paquete: Paquete) {
  const objeto = (properties: Record<string, unknown>) => ({
    type: "object",
    properties,
    required: Object.keys(properties),
    additionalProperties: false,
  });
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
      description: `Da formato a un rango (máximo ${LIMITES.formato} celdas). Cada opción en null significa «no cambiar».`,
      input_schema: objeto({
        hoja: s("Nombre exacto de la hoja."),
        rango: s("Rango en notación A1."),
        formato_numero: nulo("string", 'Código de formato invariante, p. ej. "0", "0.000", "@" para texto.'),
        negrita: nulo("boolean", "Negrita."),
        cursiva: nulo("boolean", "Cursiva."),
        color_letra: nulo("string", "Color de letra en hexadecimal, p. ej. #1F3864."),
        relleno: nulo("string", 'Color de relleno en hexadecimal, o "ninguno" para quitarlo.'),
        fuente: nulo("string", "Nombre de la fuente, p. ej. Arial."),
        tamano_letra: nulo("number", "Tamaño de letra en puntos."),
        // La API no acepta «enum» junto con una lista de tipos: el null va como alternativa aparte.
        bordes: { anyOf: [{ type: "string", enum: ["ninguno", "contorno", "todos", "inferior"] }, { type: "null" }], description: "Bordes." },
        alineacion: { anyOf: [{ type: "string", enum: ["izquierda", "centro", "derecha"] }, { type: "null" }], description: "Alineación horizontal." },
        ajustar_texto: nulo("boolean", "Ajustar texto."),
        ancho_columna: nulo("number", "Ancho de las columnas del rango, en puntos."),
        autoajustar_columnas: nulo("boolean", "Autoajustar el ancho de las columnas."),
        combinar: nulo("boolean", "true combina el rango; false lo separa."),
      }),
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
  ].map((h) => ({ ...h, strict: true }));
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
    case "consultar_referencia":
      return paquete.fichas[e.nombre];
    default:
      throw new Error(`Herramienta desconocida: ${nombre}.`);
  }
}
