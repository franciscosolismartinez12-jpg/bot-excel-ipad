// Notación A1: conversión entre letras de columna y números, y tamaño de un rango.

export interface Rango {
  c1: number;
  r1: number;
  c2: number;
  r2: number;
}

export function letrasAColumna(letras: string): number {
  let n = 0;
  for (const ch of letras.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function columnaALetras(n: number): string {
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function direccion(columna: number, fila: number): string {
  return `${columnaALetras(columna)}${fila}`;
}

/** Acepta "B2", "A1:C3", "$A$1:$C$3" o "Hoja!A1:C3" (se ignora la hoja). */
export function analizarRango(texto: string): Rango {
  const sinHoja = texto.includes("!") ? texto.slice(texto.lastIndexOf("!") + 1) : texto;
  const limpio = sinHoja.replace(/\$/g, "").trim().toUpperCase();
  const partes = limpio.split(":");
  const celda = /^([A-Z]{1,3})([1-9][0-9]{0,6})$/;
  const a = celda.exec(partes[0] ?? "");
  const b = celda.exec(partes[1] ?? partes[0] ?? "");
  if (!a || !b || partes.length > 2) throw new Error(`Rango no válido: «${texto}». Usa notación A1, por ejemplo B2 o A1:C10.`);
  const c1 = letrasAColumna(a[1]);
  const r1 = Number(a[2]);
  const c2 = letrasAColumna(b[1]);
  const r2 = Number(b[2]);
  return { c1: Math.min(c1, c2), r1: Math.min(r1, r2), c2: Math.max(c1, c2), r2: Math.max(r1, r2) };
}

export function tamano(r: Rango): { filas: number; columnas: number; celdas: number } {
  const filas = r.r2 - r.r1 + 1;
  const columnas = r.c2 - r.c1 + 1;
  return { filas, columnas, celdas: filas * columnas };
}
