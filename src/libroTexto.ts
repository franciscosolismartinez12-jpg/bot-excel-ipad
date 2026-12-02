// Convierte lo leído del libro en texto compacto para Claude (sin Office: se puede probar en Node).

import { analizarRango, direccion, tamano } from "./a1.ts";

export interface DatosRango {
  hoja: string;
  /** Dirección del bloque leído, p. ej. "Datos!A1:F40"; vacía si la hoja está vacía. */
  direccion: string;
  formulas: unknown[][];
  valores: unknown[][];
  tipos: string[][];
  formatos: string[][];
}

export interface DatosHoja extends DatosRango {
  graficas: string[];
  combinadas: string[];
}

export const LIMITE_CELDAS_DETALLE = 20_000;
export const LIMITE_CARACTERES = 160_000;

function numeroCorto(n: number): string {
  if (Number.isInteger(n)) return String(n);
  return String(Number(n.toPrecision(10)));
}

function valorCorto(v: unknown): string {
  if (typeof v === "number") return numeroCorto(v);
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  const s = String(v ?? "");
  return JSON.stringify(s.length > 300 ? s.slice(0, 300) + "…" : s);
}

/** Una línea por celda no vacía: dirección, fórmula → valor, y formato numérico si no es General. */
export function textoDeRango(d: DatosRango): string {
  if (!d.direccion) return "(vacío)";
  const r = analizarRango(d.direccion);
  const lineas: string[] = [];
  for (let i = 0; i < d.formulas.length; i++) {
    for (let j = 0; j < (d.formulas[i]?.length ?? 0); j++) {
      const f = d.formulas[i][j];
      const v = d.valores[i]?.[j];
      const vacio = (f === "" || f === null || f === undefined) && (v === "" || v === null || v === undefined);
      if (vacio) continue;
      const celda = direccion(r.c1 + j, r.r1 + i);
      const formato = d.formatos[i]?.[j];
      const sufijo = formato && formato !== "General" ? ` [${formato}]` : "";
      const tipo = d.tipos[i]?.[j];
      if (typeof f === "string" && f.startsWith("=")) {
        const marca = tipo === "Error" ? " ⚠ERROR" : "";
        lineas.push(`${celda}: ${f} → ${valorCorto(v)}${marca}${sufijo}`);
      } else {
        lineas.push(`${celda}: ${valorCorto(v)}${sufijo}`);
      }
    }
  }
  return lineas.length ? lineas.join("\n") : "(vacío)";
}

/** Para hojas grandes: bloques separados por filas vacías, con sus primeras filas y conteos. */
export function resumenDeRango(d: DatosRango): string {
  if (!d.direccion) return "(vacío)";
  const r = analizarRango(d.direccion);
  const filaVacia = (i: number) => (d.valores[i] ?? []).every((v) => v === "" || v === null || v === undefined);
  const bloques: { desde: number; hasta: number }[] = [];
  let inicio = -1;
  for (let i = 0; i <= d.valores.length; i++) {
    const vacia = i === d.valores.length || filaVacia(i);
    if (!vacia && inicio < 0) inicio = i;
    if (vacia && inicio >= 0) {
      bloques.push({ desde: inicio, hasta: i - 1 });
      inicio = -1;
    }
  }
  const ultimaColumna = r.c1 + (d.valores[0]?.length ?? 1) - 1;
  return bloques
    .map((b) => {
      let numeros = 0;
      let formulas = 0;
      for (let i = b.desde; i <= b.hasta; i++) {
        for (let j = 0; j < (d.valores[i]?.length ?? 0); j++) {
          if (typeof d.valores[i][j] === "number") numeros++;
          const f = d.formulas[i]?.[j];
          if (typeof f === "string" && f.startsWith("=")) formulas++;
        }
      }
      const cabeza = [b.desde, b.desde + 1]
        .filter((i) => i <= b.hasta)
        .map((i) => (d.valores[i] ?? []).map(valorCorto).join(" | ").slice(0, 400))
        .join("\n    ");
      const rango = `${direccion(r.c1, r.r1 + b.desde)}:${direccion(ultimaColumna, r.r1 + b.hasta)}`;
      return `- Bloque ${rango}: ${b.hasta - b.desde + 1} filas, ${numeros} números, ${formulas} fórmulas. Primeras filas:\n    ${cabeza}`;
    })
    .join("\n");
}

export function textoDeHoja(d: DatosHoja): string {
  const encabezado = `=== Hoja «${d.hoja}»${d.direccion ? ` (rango usado ${d.direccion.split("!").pop()})` : " (vacía)"} ===`;
  const partes = [encabezado];
  const celdas = d.direccion ? tamano(analizarRango(d.direccion)).celdas : 0;
  if (celdas > LIMITE_CELDAS_DETALLE) {
    partes.push(`(Hoja grande: ${celdas} celdas. Resumen por bloques; pide detalle con leer_rango.)`, resumenDeRango(d));
  } else {
    partes.push(textoDeRango(d));
  }
  if (d.combinadas.length) partes.push(`Celdas combinadas: ${d.combinadas.join(", ")}`);
  if (d.graficas.length) partes.push("Gráficas:\n" + d.graficas.map((g) => `- ${g}`).join("\n"));
  return partes.join("\n");
}

export function textoDelLibro(hojas: DatosHoja[]): string {
  const completo = hojas.map(textoDeHoja).join("\n\n");
  if (completo.length <= LIMITE_CARACTERES) return completo;
  // Demasiado largo: todas las hojas en resumen.
  return (
    "(Libro grande: se muestra un resumen por hoja; pide detalle con leer_rango.)\n\n" +
    hojas
      .map((h) => `=== Hoja «${h.hoja}» (rango usado ${h.direccion.split("!").pop() || "vacía"}) ===\n${resumenDeRango(h)}`)
      .join("\n\n")
  );
}
