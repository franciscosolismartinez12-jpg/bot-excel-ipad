// Prueba de integración con la API real y un libro simulado en memoria (cuesta unos centavos).
// Uso: $env:ANTHROPIC_API_KEY = '...'; node tests/integracion.ts
import fs from "node:fs";
import { analizarRango, direccion } from "../src/a1.ts";
import { ConscienciaClaude } from "../src/consciencia.ts";
import { despachar, type Celda, type Manos, type OpcionesFormato } from "../src/herramientas.ts";
import { textoDeRango, textoDelLibro, type DatosHoja } from "../src/libroTexto.ts";
import { Orquestador, TOPES_POR_DEFECTO, nuevaBitacora } from "../src/orquestador.ts";
import { analizarPaquete } from "../src/paquete.ts";
import { costoUsd } from "../src/precios.ts";

type Hoja = Map<string, Celda>;

class ManosSimuladas implements Manos {
  hojas = new Map<string, Hoja>();
  formatos: string[] = [];

  private datos(nombre: string, rango?: string): DatosHoja {
    const hoja = this.hojas.get(nombre);
    if (!hoja) throw new Error(`No existe la hoja «${nombre}».`);
    const celdas = [...hoja.keys()].map((k) => analizarRango(k));
    const r = rango
      ? analizarRango(rango)
      : celdas.reduce((a, c) => ({ c1: Math.min(a.c1, c.c1), r1: Math.min(a.r1, c.r1), c2: Math.max(a.c2, c.c2), r2: Math.max(a.r2, c.r2) }), { c1: 99, r1: 9999, c2: 1, r2: 1 });
    if (!celdas.length && !rango) return { hoja: nombre, direccion: "", formulas: [], valores: [], tipos: [], formatos: [], graficas: [], combinadas: [] };
    const formulas: unknown[][] = [];
    for (let f = r.r1; f <= r.r2; f++) {
      const fila: unknown[] = [];
      for (let c = r.c1; c <= r.c2; c++) fila.push(hoja.get(direccion(c, f)) ?? "");
      formulas.push(fila);
    }
    const valores = formulas.map((fila) => fila.map((v) => (typeof v === "string" && v.startsWith("=") ? "(sin calcular: simulación)" : v)));
    return {
      hoja: nombre,
      direccion: `${nombre}!${direccion(r.c1, r.r1)}:${direccion(r.c2, r.r2)}`,
      formulas,
      valores,
      tipos: valores.map((f) => f.map(() => "Double")),
      formatos: valores.map((f) => f.map(() => "General")),
      graficas: [],
      combinadas: [],
    };
  }
  async leerLibro() {
    return textoDelLibro([...this.hojas.keys()].map((n) => this.datos(n)));
  }
  async leerRango(hoja: string, rango: string) {
    return textoDeRango(this.datos(hoja, rango));
  }
  async escribirCeldas(nombre: string, rango: string, celdas: Celda[][]) {
    const hoja = this.hojas.get(nombre);
    if (!hoja) throw new Error(`No existe la hoja «${nombre}».`);
    const r = analizarRango(rango);
    celdas.forEach((fila, i) => fila.forEach((v, j) => hoja.set(direccion(r.c1 + j, r.r1 + i), v)));
    return `Escritas ${celdas.flat().length} celdas en ${nombre}!${rango} (simulación: las fórmulas no se calculan; da por buenos sus valores).\n` + (await this.leerRango(nombre, rango));
  }
  async darFormato(hoja: string, rango: string, o: OpcionesFormato) {
    this.formatos.push(`${hoja}!${rango} ${JSON.stringify(o)}`);
    return `Formato aplicado a ${hoja}!${rango}.`;
  }
  async crearHoja(nombre: string) {
    if (this.hojas.has(nombre)) return `La hoja «${nombre}» ya existe.`;
    this.hojas.set(nombre, new Map());
    return `Hoja «${nombre}» creada.`;
  }
}

const clave = process.env.ANTHROPIC_API_KEY;
if (!clave) throw new Error("Falta ANTHROPIC_API_KEY");
const paquete = analizarPaquete(fs.readFileSync(new URL("../../paquete-conocimiento.txt", import.meta.url), "utf8"));

const manos = new ManosSimuladas();
const tarea: Hoja = new Map<string, Celda>([
  ["A1", "Objetivos"],
  ["A2", "Calcula en E5 la suma de los gastos de B5:B9 y en E6 su promedio, con rótulos en D5 y D6."],
  ["A4", "Año"], ["B4", "Gasto [m3/s]"],
  ["A5", 2001], ["B5", 12.4], ["A6", 2002], ["B6", 15.1], ["A7", 2003], ["B7", 9.8], ["A8", 2004], ["B8", 20.3], ["A9", 2005], ["B9", 11.7],
]);
manos.hojas.set("Tarea", tarea);

const url = "https://d.docs.live.net/prueba/simulado.xlsx";
const b = nuevaBitacora(url, "", new Date().toISOString());
const conversacion = new ConscienciaClaude(clave, paquete, "low", (t) => console.log("AVISO:", t));
const orq = new Orquestador(
  {
    conversacion,
    ejecutar: (nombre, entrada) => despachar(nombre, entrada, manos, paquete),
    leerLibro: () => manos.leerLibro(),
    guardar: async () => {},
    urlLibro: () => url,
    ahora: () => Date.now(),
    dormir: (ms) => new Promise((r) => setTimeout(r, ms)),
    costo: costoUsd,
    alCambio: () => {},
  },
  { ...TOPES_POR_DEFECTO, llamadas: 12, costoUsd: 0.6 },
  b,
);

const final = await orq.ejecutar();
for (const e of final.eventos) console.log(`${e.tipo.padEnd(10)} ${e.texto}`);
console.log("\nCeldas de la hoja Tarea:");
for (const [k, v] of [...tarea.entries()].filter(([k]) => /^[B-F][2-7]$/.test(k))) console.log(`  ${k} = ${JSON.stringify(v)}`);
console.log(`\nEstado: ${final.estado} (${final.motivo}). Llamadas ${final.contadores.llamadas}, tokens entrada ${final.contadores.tokensEntrada}, salida ${final.contadores.tokensSalida}, costo ${final.contadores.costoUsd.toFixed(4)} USD.`);
const ok = final.estado === "terminado" && typeof tarea.get("E5") === "string" && /^=SUM\(B5:B9\)$/i.test(String(tarea.get("E5"))) && /^=AVERAGE\(B5:B9\)$/i.test(String(tarea.get("E6")));
console.log(ok ? "INTEGRACIÓN CORRECTA" : "INTEGRACIÓN CON DIFERENCIAS (revisar arriba)");
process.exit(ok ? 0 : 1);
