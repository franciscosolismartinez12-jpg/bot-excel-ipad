// Pruebas del núcleo sin Office ni API: node --test tests/
import assert from "node:assert/strict";
import fs from "node:fs";
import { describe, it } from "node:test";
import { analizarRango, columnaALetras, tamano } from "../src/a1.ts";
import { definiciones, validar } from "../src/herramientas.ts";
import { resumenDeRango, textoDeRango, textoDelLibro } from "../src/libroTexto.ts";
import { Orquestador, TOPES_POR_DEFECTO, inciertas, nuevaBitacora, type Dependencias } from "../src/orquestador.ts";
import { analizarPaquete, promptDeSistema } from "../src/paquete.ts";
import { costoUsd } from "../src/precios.ts";
import { ErrorApi, type Conversacion, type Respuesta, type ResultadoHerramienta } from "../src/tipos.ts";

const TEXTO_PAQUETE = fs.readFileSync(new URL("../../paquete-conocimiento.txt", import.meta.url), "utf8");
const paquete = analizarPaquete(TEXTO_PAQUETE);

describe("a1", () => {
  it("convierte columnas y rangos", () => {
    assert.equal(columnaALetras(1), "A");
    assert.equal(columnaALetras(28), "AB");
    assert.deepEqual(analizarRango("Datos!$B$2:$D$5"), { c1: 2, r1: 2, c2: 4, r2: 5 });
    assert.deepEqual(tamano(analizarRango("C3")), { filas: 1, columnas: 1, celdas: 1 });
    assert.throws(() => analizarRango("hola"));
  });
});

describe("paquete", () => {
  it("lee el paquete real con sus fichas e índice", () => {
    assert.match(paquete.version, /^v\d{4}-\d{2}-\d{2}-/);
    assert.ok(paquete.indice.length >= 5);
    assert.ok(paquete.indice.find((e) => e.nombre === "estilo-del-libro")?.prevalece);
    assert.ok(promptDeSistema(paquete).includes("FICHA estilo-del-libro"));
  });
  it("rechaza archivos que no son paquete", () => {
    assert.throws(() => analizarPaquete("hola\n=== INSTRUCCIONES ===\nx"), /primera línea/);
    assert.throws(() => analizarPaquete("PAQUETE-BOT-IPAD v1\n=== INSTRUCCIONES ===\nx"), /EQUIVALENCIAS/);
  });
});

describe("precios", () => {
  it("cobra cada tipo de token a su precio", () => {
    const c = costoUsd({ input_tokens: 1_000_000, output_tokens: 1_000_000, cache_read_input_tokens: 1_000_000 }, "claude-opus-5-5");
    assert.equal(Number(c.toFixed(4)), 24.2);
    assert.ok(costoUsd({ output_tokens: 1000 }, "modelo-desconocido") > costoUsd({ output_tokens: 1000 }, "claude-opus-5-5"));
  });
});

describe("libroTexto", () => {
  const datos = {
    hoja: "Datos",
    direccion: "Datos!A1:B2",
    formulas: [["Gasto", ""], [12.5, "=A2*2"]],
    valores: [["Gasto", ""], [12.5, 25]],
    tipos: [["String", "Empty"], ["Double", "Double"]],
    formatos: [["General", "General"], ["0.00", "General"]],
  };
  it("describe celdas con fórmula, valor y formato", () => {
    const t = textoDeRango(datos);
    assert.equal(t, 'A1: "Gasto"\nA2: 12.5 [0.00]\nB2: =A2*2 → 25');
  });
  it("resume por bloques", () => {
    assert.match(resumenDeRango(datos), /Bloque A1:B2: 2 filas, 2 números, 1 fórmulas/);
    assert.match(textoDelLibro([{ ...datos, graficas: [], combinadas: [] }]), /Hoja «Datos» \(rango usado A1:B2\)/);
  });
});

describe("herramientas", () => {
  it("los esquemas respetan los límites de la API", () => {
    // Error real del 1 dic 2026: máximo 16 parámetros con unión de tipos (null incluido).
    const uniones = (esquema: any): number => {
      if (!esquema || typeof esquema !== "object") return 0;
      const propio = Array.isArray(esquema.type) || esquema.anyOf ? 1 : 0;
      const hijos = [...Object.values(esquema.properties ?? {}), esquema.items, ...(esquema.anyOf ?? [])];
      return propio + hijos.reduce((n: number, h) => n + uniones(h), 0);
    };
    const total = (definiciones(paquete) as any[]).reduce((n, d) => n + uniones(d.input_schema), 0);
    assert.ok(total <= 16, `${total} parámetros con unión de tipos (máximo 16)`);
    for (const d of definiciones(paquete) as any[]) {
      if (d.strict) assert.deepEqual([...d.input_schema.required].sort(), Object.keys(d.input_schema.properties).sort());
      assert.equal(d.input_schema.additionalProperties, false);
      // La API rechaza «enum» junto a una lista de tipos (error real del 1 dic 2026).
      for (const [nombre, p] of Object.entries(d.input_schema.properties) as [string, any][]) {
        assert.ok(!(p.enum && Array.isArray(p.type)), `${d.name}.${nombre}: enum con lista de tipos`);
      }
    }
  });
  it("valida tamaños y límites", () => {
    assert.equal(validar("escribir_celdas", { hoja: "H", rango: "A1:B1", celdas: [[1, "=A1"]] }, paquete), null);
    assert.match(validar("escribir_celdas", { hoja: "H", rango: "A1:B2", celdas: [[1, 2]] }, paquete)!, /2×2/);
    assert.match(validar("escribir_celdas", { hoja: "H", rango: "A1:Z100", celdas: [] }, paquete)!, /máximo es 500/);
    assert.match(validar("consultar_referencia", { nombre: "no-existe" }, paquete)!, /No existe/);
    assert.match(validar("crear_hoja", { nombre: "a/b" }, paquete)!, /no válido/);
  });
  it("valida gráficas", () => {
    const base = {
      hoja: "Canal",
      tipo: "dispersion_solo_lineas",
      series: [{ nombre: "Sección", rango_x: "Canal!H5:H8", rango_y: "Canal!I5:I8" }],
      titulo: "Sección transversal",
      titulo_eje_x: "x [m]",
      titulo_eje_y: "y [m]",
      celda_ancla: "K3",
      ancho: null, alto: null, x_min: null, x_max: null, y_min: null, y_max: null,
    };
    assert.equal(validar("crear_grafica", base, paquete), null);
    assert.match(validar("crear_grafica", { ...base, tipo: "pastel" }, paquete)!, /no válido/);
    assert.match(validar("crear_grafica", { ...base, celda_ancla: "K3:L4" }, paquete)!, /una sola celda/);
    assert.match(validar("crear_grafica", { ...base, series: [] }, paquete)!, /al menos una serie/);
    assert.match(validar("crear_grafica", { ...base, series: [{ nombre: "x", rango_x: null, rango_y: "zz" }] }, paquete)!, /rango_y/);
    assert.equal(validar("editar_grafica", { hoja: "Canal", nombre_grafica: "Gráfico 1", series: null, celda_ancla: null }, paquete), null);
  });
  it("valida la memoria de cálculo", () => {
    assert.equal(validar("escribir_desarrollo", { latex: "y_c=\\sqrt[3]{q^2/g}" }, paquete), null);
    assert.match(validar("escribir_desarrollo", { latex: "" }, paquete)!, /latex/);
    assert.equal(validar("limpiar_desarrollo", {}, paquete), null);
    assert.match(validar("escribir_ecuacion", { hoja: "H", celda: "A1", latex: "x" }, paquete)!, /desconocida/);
  });
});

// --- Orquestador con conversación y Excel falsos --------------------------------------------

type Guion = (Respuesta | ErrorApi)[];

function respuesta(p: Partial<Respuesta>): Respuesta {
  return { herramientas: [], texto: "", razonamiento: "", parada: "end_turn", modelo: "claude-opus-5-5", uso: { input_tokens: 1000, output_tokens: 100 }, categoriaRechazo: null, ...p };
}

function armar(guion: Guion, opciones: { url?: () => string; alEjecutar?: (o: Orquestador) => void } = {}) {
  const resultados: ResultadoHerramienta[][] = [];
  const ejecutadas: string[] = [];
  let i = 0;
  const conversacion: Conversacion = {
    iniciar: () => {},
    llamar: async () => {
      const paso = guion[i++];
      if (!paso) throw new Error("guion agotado");
      if (paso instanceof ErrorApi) throw paso;
      return paso;
    },
    responder: (r) => resultados.push(r),
    recordar: () => {},
  };
  let reloj = 0;
  const b = nuevaBitacora("https://d.docs.live.net/x/libro.xlsx", "", "2026-12-01T00:00:00.000Z");
  let orq: Orquestador;
  const d: Dependencias = {
    conversacion,
    ejecutar: async (nombre) => {
      ejecutadas.push(nombre);
      opciones.alEjecutar?.(orq);
      return `ok ${nombre}`;
    },
    leerLibro: async () => "libro",
    guardar: async () => {},
    urlLibro: opciones.url ?? (() => "https://d.docs.live.net/x/libro.xlsx"),
    ahora: () => (reloj += 10),
    dormir: async () => {},
    costo: costoUsd,
    alCambio: () => {},
  };
  orq = new Orquestador(d, TOPES_POR_DEFECTO, b);
  return { orq, b, d, resultados, ejecutadas };
}

const h = (id: string, nombre: string, entrada: unknown = {}) => ({ id: `toolu_${id}`, nombre, entrada });

describe("orquestador", () => {
  it("ejecuta herramientas en orden y termina con TERMINADO", async () => {
    const { orq, resultados, ejecutadas } = armar([
      respuesta({ texto: "NOTA: leo y escribo", parada: "tool_use", herramientas: [h("a", "leer_libro"), h("b", "escribir_celdas", { hoja: "H", rango: "A1", celdas: [[1]] })] }),
      respuesta({ texto: "TERMINADO: listo en la hoja H" }),
    ]);
    const b = await orq.ejecutar();
    assert.equal(b.estado, "terminado");
    assert.equal(b.resumen, "listo en la hoja H");
    assert.deepEqual(ejecutadas, ["leer_libro", "escribir_celdas"]);
    assert.equal(b.contadores.escrituras, 1);
    assert.equal(b.contadores.llamadas, 2);
    assert.equal(resultados[0].length, 2);
    assert.ok(b.eventos.some((e) => e.tipo === "nota" && e.texto === "leo y escribo"));
    assert.deepEqual(inciertas(b), []);
  });

  it("revisa el acomodo al final y pide corregir lo medido", async () => {
    const { orq, b, d } = armar([
      respuesta({ texto: "TERMINADO: resolví todo" }),
      respuesta({ parada: "tool_use", herramientas: [h("a", "editar_grafica", { hoja: "H", nombre_grafica: "G" })] }),
      respuesta({ texto: "TERMINADO: moví la gráfica" }),
    ]);
    const rondas = [["la gráfica «G» tapa celdas con contenido: B3"], []];
    d.revisarAcomodo = async () => rondas.shift() ?? [];
    const final = await orq.ejecutar();
    assert.equal(final.estado, "terminado");
    assert.equal(final.contadores.llamadas, 3);
    assert.match(final.resumen, /resolví todo[\s\S]*Acomodo: moví la gráfica/);
    assert.ok(b.eventos.some((e) => /Revisión del acomodo: 1 problema/.test(e.texto)));
    assert.ok(b.eventos.some((e) => /Revisión del acomodo: sin problemas/.test(e.texto)));
  });

  it("no gasta otra llamada si el acomodo está bien", async () => {
    const { orq, d } = armar([respuesta({ texto: "TERMINADO: listo" })]);
    d.revisarAcomodo = async () => [];
    const final = await orq.ejecutar();
    assert.equal(final.contadores.llamadas, 1);
    assert.equal(final.resumen, "listo");
  });

  it("no ejecuta respuestas cortadas y falla si se repite", async () => {
    const { orq, ejecutadas, resultados } = armar([
      respuesta({ parada: "max_tokens", herramientas: [h("a", "escribir_celdas")] }),
      respuesta({ parada: "max_tokens" }),
    ]);
    const b = await orq.ejecutar();
    assert.equal(b.estado, "fallido");
    assert.deepEqual(ejecutadas, []);
    assert.equal(resultados[0][0].error, true);
  });

  it("reintenta errores de red y luego sigue", async () => {
    const { orq } = armar([new ErrorApi("red", "429"), new ErrorApi("red", "529"), respuesta({ texto: "TERMINADO: ok" })]);
    assert.equal((await orq.ejecutar()).estado, "terminado");
  });

  it("queda detenido (reanudable) si la red no vuelve", async () => {
    const red = () => new ErrorApi("red", "sin conexión");
    const { orq } = armar([red(), red(), red(), red()]);
    const b = await orq.ejecutar();
    assert.equal(b.estado, "detenido");
    assert.match(b.motivo, /sin conexión/);
  });

  it("la clave inválida termina en fallido", async () => {
    const { orq } = armar([new ErrorApi("clave", "la clave de la API no es válida")]);
    const b = await orq.ejecutar();
    assert.equal(b.estado, "fallido");
  });

  it("respeta el tope de costo", async () => {
    const cara = respuesta({ parada: "tool_use", herramientas: [h("a", "leer_libro")], uso: { output_tokens: 200_000 } });
    const { orq } = armar([cara, cara, cara]);
    const b = await orq.ejecutar();
    assert.equal(b.estado, "detenido");
    assert.equal(b.motivo, "tope de costo");
  });

  it("Detener a mitad de un lote no ejecuta el resto", async () => {
    const { orq, ejecutadas, resultados } = armar(
      [respuesta({ parada: "tool_use", herramientas: [h("a", "leer_libro"), h("b", "escribir_celdas"), h("c", "crear_hoja")] })],
      { alEjecutar: (o) => o.detener() },
    );
    const b = await orq.ejecutar();
    assert.equal(b.estado, "detenido");
    assert.deepEqual(ejecutadas, ["leer_libro"]);
    assert.equal(resultados[0].filter((r) => r.error).length, 2);
  });

  it("se detiene si cambia el libro", async () => {
    let url = "https://d.docs.live.net/x/libro.xlsx";
    const { orq, ejecutadas } = armar([respuesta({ parada: "tool_use", herramientas: [h("a", "leer_libro")] })], { url: () => url });
    url = "https://d.docs.live.net/x/otro.xlsx";
    const b = await orq.ejecutar();
    assert.equal(b.motivo, "cambiaste de libro");
    assert.deepEqual(ejecutadas, []);
  });

  it("detecta herramientas inciertas", () => {
    const b = nuevaBitacora("u", "", "2026-12-01T00:00:00.000Z");
    b.eventos.push({ t: "", tipo: "iniciada", texto: "[aaaa1111] escribir_celdas H!A1" });
    b.eventos.push({ t: "", tipo: "iniciada", texto: "[bbbb2222] crear_hoja X" });
    b.eventos.push({ t: "", tipo: "completada", texto: "[bbbb2222] crear_hoja X: ok" });
    assert.deepEqual(inciertas(b), ["[aaaa1111] escribir_celdas H!A1"]);
  });
});
