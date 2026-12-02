// Precios por millón de tokens (USD): entrada, salida, escritura de caché (5 min) y lectura de caché.
// Si responde un modelo que no está en la tabla (por ejemplo un respaldo), se usa el más caro.

export interface Uso {
  input_tokens?: number | null;
  output_tokens?: number | null;
  cache_creation_input_tokens?: number | null;
  cache_read_input_tokens?: number | null;
}

interface Precio {
  entrada: number;
  salida: number;
  escrituraCache: number;
  lecturaCache: number;
}

const TABLA: Record<string, Precio> = {
  "claude-opus-5-5": { entrada: 4, salida: 20, escrituraCache: 5, lecturaCache: 0.2 },
  "claude-opus-5": { entrada: 5, salida: 25, escrituraCache: 6.25, lecturaCache: 0.5 },
  "claude-opus-4-8": { entrada: 5, salida: 25, escrituraCache: 6.25, lecturaCache: 0.5 },
  "claude-sonnet-5-5": { entrada: 2, salida: 10, escrituraCache: 2.5, lecturaCache: 0.1 },
  "claude-fable-5-2": { entrada: 8, salida: 40, escrituraCache: 10, lecturaCache: 0.8 },
};

const MAS_CARO: Precio = Object.values(TABLA).reduce((a, b) => (b.salida > a.salida ? b : a));

export function precioDe(modelo: string): Precio {
  const base = Object.keys(TABLA).find((m) => modelo === m || modelo.startsWith(m + "-"));
  return base ? TABLA[base] : MAS_CARO;
}

export function costoUsd(uso: Uso, modelo: string): number {
  const p = precioDe(modelo);
  const m = 1_000_000;
  return (
    ((uso.input_tokens ?? 0) * p.entrada +
      (uso.output_tokens ?? 0) * p.salida +
      (uso.cache_creation_input_tokens ?? 0) * p.escrituraCache +
      (uso.cache_read_input_tokens ?? 0) * p.lecturaCache) /
    m
  );
}

export function tokensDeEntrada(uso: Uso): number {
  return (uso.input_tokens ?? 0) + (uso.cache_creation_input_tokens ?? 0) + (uso.cache_read_input_tokens ?? 0);
}
