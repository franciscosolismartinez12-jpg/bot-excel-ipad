// Manos sobre el Excel real (Office.js). Nunca usa la hoja activa: siempre la hoja que se nombra.

import type { Celda, Manos, OpcionesFormato, OpcionesGrafica, SerieGrafica, TipoGrafica } from "./herramientas.ts";
import { textoDeRango, textoDelLibro, type DatosHoja } from "./libroTexto.ts";
import { latexAPng } from "./ecuaciones.ts";
import { columnaALetras } from "./a1.ts";

const LIMITE_MS = 20_000;
export const HOJA_DESARROLLO = "Desarrollo";
const MAX_VALORES_DEVUELTOS = 500;

function conLimite<T>(promesa: Promise<T>, que: string): Promise<T> {
  let reloj: ReturnType<typeof setTimeout>;
  const limite = new Promise<never>((_, rechazar) => {
    reloj = setTimeout(() => rechazar(new Error(`${que}: Excel no respondió en ${LIMITE_MS / 1000} s.`)), LIMITE_MS);
  });
  return Promise.race([promesa, limite]).finally(() => clearTimeout(reloj));
}

function describir(e: unknown): string {
  const oe = e as { code?: string; message?: string };
  return oe?.code ? `${oe.code}: ${oe.message ?? ""}` : e instanceof Error ? e.message : String(e);
}

async function hojaExistente(ctx: Excel.RequestContext, nombre: string): Promise<Excel.Worksheet> {
  const hoja = ctx.workbook.worksheets.getItemOrNullObject(nombre);
  await ctx.sync();
  if (hoja.isNullObject) {
    const hojas = ctx.workbook.worksheets.load("items/name");
    await ctx.sync();
    throw new Error(`No existe la hoja «${nombre}». Hojas del libro: ${hojas.items.map((h) => h.name).join(", ")}.`);
  }
  return hoja;
}

/** Rango que puede traer su hoja ("Datos!A1:A9"); si no, se toma de la hoja por defecto. */
function rangoDe(ctx: Excel.RequestContext, hojaPorDefecto: string, ref: string): Excel.Range {
  const i = ref.lastIndexOf("!");
  if (i < 0) return ctx.workbook.worksheets.getItem(hojaPorDefecto).getRange(ref);
  const hoja = ref.slice(0, i).replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
  return ctx.workbook.worksheets.getItem(hoja).getRange(ref.slice(i + 1));
}

// Valores de texto de Excel.ChartType: este archivo se evalúa antes de que cargue office.js,
// así que aquí no se puede tocar el objeto global Excel.
const TIPOS: Record<TipoGrafica, string> = {
  dispersion_puntos: "XYScatter",
  dispersion_lineas: "XYScatterLines",
  dispersion_solo_lineas: "XYScatterLinesNoMarkers",
  lineas: "Line",
  columnas: "ColumnClustered",
  barras: "BarClustered",
};

async function ponerSeries(ctx: Excel.RequestContext, grafica: Excel.Chart, hoja: string, series: SerieGrafica[]): Promise<void> {
  grafica.series.load("items");
  await ctx.sync();
  for (const s of [...grafica.series.items].reverse()) s.delete();
  await ctx.sync();
  for (const s of series) {
    const nueva = grafica.series.add(s.nombre);
    nueva.setValues(rangoDe(ctx, hoja, s.rango_y));
    if (s.rango_x) nueva.setXAxisValues(rangoDe(ctx, hoja, s.rango_x));
  }
  await ctx.sync();
}

function aplicarOpciones(grafica: Excel.Chart, hoja: Excel.Worksheet, o: OpcionesGrafica): void {
  if (o.titulo !== null) {
    grafica.title.text = o.titulo;
    grafica.title.visible = true;
  }
  const x = grafica.axes.categoryAxis;
  const y = grafica.axes.valueAxis;
  if (o.titulo_eje_x !== null) (x.title.text = o.titulo_eje_x), (x.title.visible = true);
  if (o.titulo_eje_y !== null) (y.title.text = o.titulo_eje_y), (y.title.visible = true);
  if (o.x_min !== null) x.minimum = o.x_min;
  if (o.x_max !== null) x.maximum = o.x_max;
  if (o.y_min !== null) y.minimum = o.y_min;
  if (o.y_max !== null) y.maximum = o.y_max;
  if (o.celda_ancla !== null) grafica.setPosition(hoja.getRange(o.celda_ancla));
  if (o.ancho !== null) grafica.width = o.ancho;
  if (o.alto !== null) grafica.height = o.alto;
}

/**
 * Vuelve a poner cada ecuación («ec <celda>») sobre su celda y con la fila a su medida.
 * Hace falta porque Excel reajusta el alto de las filas al cambiar la fuente o escribir, y las
 * imágenes no lo siguen: en la prueba del 1 dic 2026 quedaron varias filas más abajo, sobre las tablas.
 */
/** Alto con que se ve la ecuación: el mayor entre el que reporta Excel y el de la PNG en puntos 1:1. */
function altoVisible(f: Excel.Shape): number {
  const px = /px (\d+)x(\d+)/.exec(f.altTextTitle ?? "");
  return Math.max(f.height, px ? Number(px[2]) : 0);
}

function anchoVisible(f: Excel.Shape): number {
  const px = /px (\d+)x(\d+)/.exec(f.altTextTitle ?? "");
  return Math.max(f.width, px ? Number(px[1]) : 0);
}

async function reacomodar(ctx: Excel.RequestContext, hoja: Excel.Worksheet): Promise<number> {
  hoja.shapes.load("items/name,items/height,items/width,items/altTextTitle");
  await ctx.sync();
  const ecuaciones = hoja.shapes.items.filter((f) => f.name.startsWith("ec "));
  if (!ecuaciones.length) return 0;
  const celdas = ecuaciones.map((f) => {
    const r = hoja.getRange(f.name.slice(3));
    r.load("height");
    return r;
  });
  await ctx.sync();
  ecuaciones.forEach((f, i) => {
    const alto = altoVisible(f) + 6;
    if (celdas[i].height < alto) celdas[i].format.rowHeight = Math.min(409, alto);
  });
  await ctx.sync();
  for (const r of celdas) r.load(["top", "left"]);
  await ctx.sync();
  ecuaciones.forEach((f, i) => {
    f.top = celdas[i].top + 3;
    f.left = celdas[i].left + 2;
    try {
      f.placement = "OneCell" as Excel.Placement; // que se muevan con su celda (ExcelApi 1.10)
    } catch {
      /* versión sin placement: basta con el reacomodo */
    }
  });
  await ctx.sync();
  return ecuaciones.length;
}

function cargarDatos(r: Excel.Range) {
  r.load(["address", "formulas", "values", "valueTypes", "numberFormat"]);
}

export class ManosExcel implements Manos {
  async leerLibro(): Promise<string> {
    return conLimite(
      Excel.run(async (ctx) => {
        const hojas = ctx.workbook.worksheets;
        hojas.load("items/name");
        await ctx.sync();
        const usados = hojas.items.map((h) => ({ hoja: h, usado: h.getUsedRangeOrNullObject(), graficas: h.charts, formas: h.shapes }));
        for (const u of usados) {
          u.usado.load(["address", "cellCount"]);
          u.graficas.load("items/name,items/chartType,items/title/text");
          u.formas.load("items/name,items/altTextDescription");
        }
        await ctx.sync();
        // Solo se cargan celdas de hojas razonables; las enormes van en resumen con menos datos.
        for (const u of usados) if (!u.usado.isNullObject && u.usado.cellCount <= 60_000) cargarDatos(u.usado);
        await ctx.sync();
        const datos: DatosHoja[] = usados.map((u) => {
          const vacia = u.usado.isNullObject || u.usado.cellCount > 60_000;
          return {
            hoja: u.hoja.name,
            direccion: vacia ? "" : u.usado.address,
            formulas: vacia ? [] : u.usado.formulas,
            valores: vacia ? [] : u.usado.values,
            tipos: vacia ? [] : (u.usado.valueTypes as string[][]),
            formatos: vacia ? [] : (u.usado.numberFormat as string[][]),
            graficas: [
              ...u.graficas.items.map((g) => `${g.name}: ${g.chartType}, título «${g.title.text ?? ""}»`),
              ...u.formas.items
                .filter((f) => f.name.startsWith("ec "))
                .map((f) => `Ecuación (imagen) en ${f.name.slice(3)}: ${f.altTextDescription || "(LaTeX no guardado)"}`),
              ...u.formas.items
                .filter((f) => f.name.startsWith("dv "))
                .map((f) => `Paso ${Number(f.name.slice(3))} del desarrollo: ${f.altTextDescription || "(LaTeX no guardado)"}`),
            ],
            combinadas: [],
          };
        });
        return textoDelLibro(datos);
      }),
      "leer_libro",
    );
  }

  async leerRango(hoja: string, rango: string): Promise<string> {
    return conLimite(
      Excel.run(async (ctx) => {
        const r = (await hojaExistente(ctx, hoja)).getRange(rango);
        cargarDatos(r);
        await ctx.sync();
        return textoDeRango({
          hoja,
          direccion: r.address,
          formulas: r.formulas,
          valores: r.values,
          tipos: r.valueTypes as string[][],
          formatos: r.numberFormat as string[][],
        });
      }),
      "leer_rango",
    );
  }

  async escribirCeldas(hoja: string, rango: string, celdas: Celda[][]): Promise<string> {
    return conLimite(
      Excel.run(async (ctx) => {
        const r = (await hojaExistente(ctx, hoja)).getRange(rango);
        r.formulas = celdas.map((fila) => fila.map((c) => (c === null ? "" : c))) as any[][];
        await ctx.sync();
        r.load(["address", "values", "valueTypes", "formulas", "numberFormat"]);
        await ctx.sync();
        await reacomodar(ctx, ctx.workbook.worksheets.getItem(hoja)); // escribir puede reajustar filas
        const errores: string[] = [];
        const tipos = r.valueTypes as string[][];
        const base = textoDeRango({ hoja, direccion: r.address, formulas: r.formulas, valores: r.values, tipos, formatos: r.numberFormat as string[][] });
        tipos.forEach((fila, i) => fila.forEach((t, j) => t === "Error" && errores.push(`${i},${j}`)));
        const lineas = base.split("\n");
        const recorte = lineas.length > MAX_VALORES_DEVUELTOS ? `\n(… ${lineas.length - MAX_VALORES_DEVUELTOS} celdas más)` : "";
        return (
          `Escritas ${celdas.flat().length} celdas en ${r.address}. Errores de fórmula: ${errores.length}.\n` +
          lineas.slice(0, MAX_VALORES_DEVUELTOS).join("\n") +
          recorte
        );
      }),
      "escribir_celdas",
    );
  }

  async darFormato(hoja: string, rango: string, o: OpcionesFormato): Promise<string> {
    return conLimite(
      Excel.run(async (ctx) => {
        const r = (await hojaExistente(ctx, hoja)).getRange(rango);
        r.load(["address", "rowCount", "columnCount"]);
        await ctx.sync();
        const hechos: string[] = [];
        if (o.formato_numero !== null) {
          r.numberFormat = Array.from({ length: r.rowCount }, () => Array(r.columnCount).fill(o.formato_numero));
          hechos.push(`formato ${o.formato_numero}`);
        }
        const f = r.format;
        if (o.negrita !== null) (f.font.bold = o.negrita), hechos.push("negrita");
        if (o.cursiva !== null) (f.font.italic = o.cursiva), hechos.push("cursiva");
        if (o.color_letra !== null) (f.font.color = o.color_letra), hechos.push(`letra ${o.color_letra}`);
        if (o.fuente !== null) (f.font.name = o.fuente), hechos.push(`fuente ${o.fuente}`);
        if (o.tamano_letra !== null) (f.font.size = o.tamano_letra), hechos.push(`tamaño ${o.tamano_letra}`);
        if (o.relleno !== null) {
          if (o.relleno === "ninguno") f.fill.clear();
          else f.fill.color = o.relleno;
          hechos.push(`relleno ${o.relleno}`);
        }
        if (o.bordes !== null) {
          const bordes = (lados: Excel.BorderIndex[], estilo: Excel.BorderLineStyle) =>
            lados.forEach((l) => (f.borders.getItem(l).style = estilo));
          const exteriores: Excel.BorderIndex[] = [Excel.BorderIndex.edgeTop, Excel.BorderIndex.edgeBottom, Excel.BorderIndex.edgeLeft, Excel.BorderIndex.edgeRight];
          const interiores: Excel.BorderIndex[] = [
            ...(r.rowCount > 1 ? [Excel.BorderIndex.insideHorizontal] : []),
            ...(r.columnCount > 1 ? [Excel.BorderIndex.insideVertical] : []),
          ];
          if (o.bordes === "ninguno") bordes([...exteriores, ...interiores], Excel.BorderLineStyle.none);
          if (o.bordes === "contorno") bordes(exteriores, Excel.BorderLineStyle.continuous);
          if (o.bordes === "todos") bordes([...exteriores, ...interiores], Excel.BorderLineStyle.continuous);
          if (o.bordes === "inferior") bordes([Excel.BorderIndex.edgeBottom], Excel.BorderLineStyle.continuous);
          hechos.push(`bordes ${o.bordes}`);
        }
        if (o.alineacion !== null) {
          const mapa = { izquierda: Excel.HorizontalAlignment.left, centro: Excel.HorizontalAlignment.center, derecha: Excel.HorizontalAlignment.right };
          f.horizontalAlignment = mapa[o.alineacion];
          hechos.push(`alineación ${o.alineacion}`);
        }
        if (o.ajustar_texto !== null) (f.wrapText = o.ajustar_texto), hechos.push("ajuste de texto");
        if (o.ancho_columna !== null) (f.columnWidth = o.ancho_columna), hechos.push(`ancho ${o.ancho_columna}`);
        if (o.combinar !== null) {
          if (o.combinar) r.merge(false);
          else r.unmerge();
          hechos.push(o.combinar ? "combinado" : "separado");
        }
        await ctx.sync();
        if (o.autoajustar_columnas) {
          f.autofitColumns();
          await ctx.sync();
          hechos.push("columnas autoajustadas");
        }
        // El cambio de fuente o de tamaño reajusta filas: las ecuaciones se vuelven a poner en su celda.
        const reacomodadas = await reacomodar(ctx, ctx.workbook.worksheets.getItem(hoja));
        if (reacomodadas) hechos.push(`${reacomodadas} ecuación(es) reacomodadas`);
        return `Formato aplicado a ${r.address}: ${hechos.join(", ") || "nada (todas las opciones en null)"}.`;
      }),
      "dar_formato",
    );
  }

  async crearGrafica(nombreHoja: string, tipo: TipoGrafica, o: OpcionesGrafica): Promise<string> {
    return conLimite(
      Excel.run(async (ctx) => {
        const hoja = await hojaExistente(ctx, nombreHoja);
        const series = o.series ?? [];
        const grafica = hoja.charts.add(TIPOS[tipo] as Excel.ChartType, rangoDe(ctx, nombreHoja, series[0].rango_y), Excel.ChartSeriesBy.columns);
        await ctx.sync();
        await ponerSeries(ctx, grafica, nombreHoja, series);
        aplicarOpciones(grafica, hoja, { ...o, ancho: o.ancho ?? 360, alto: o.alto ?? 216 });
        grafica.legend.visible = true;
        grafica.legend.position = Excel.ChartLegendPosition.bottom;
        grafica.axes.valueAxis.majorGridlines.visible = true;
        if (tipo.startsWith("dispersion")) grafica.axes.categoryAxis.majorGridlines.visible = true;
        grafica.load("name");
        await ctx.sync();
        return `Gráfica «${grafica.name}» (${tipo}, ${series.length} serie(s)) creada en ${nombreHoja}!${o.celda_ancla}.`;
      }),
      "crear_grafica",
    );
  }

  async editarGrafica(nombreHoja: string, nombre: string, o: OpcionesGrafica): Promise<string> {
    return conLimite(
      Excel.run(async (ctx) => {
        const hoja = await hojaExistente(ctx, nombreHoja);
        // En el iPad la búsqueda directa por nombre falló aunque el nombre era el que daba leer_libro
        // (1 dic 2026): se busca en la lista, sin distinguir espacios ni mayúsculas, o por el título.
        hoja.charts.load("items/name,items/title/text");
        await ctx.sync();
        const limpio = (t: string | null | undefined) => (t ?? "").normalize("NFKC").replace(/\s+/g, " ").trim().toLowerCase();
        const buscado = limpio(nombre);
        const grafica =
          hoja.charts.items.find((g) => limpio(g.name) === buscado) ??
          hoja.charts.items.find((g) => limpio(g.title.text) === buscado) ??
          hoja.charts.items.find((g) => limpio(g.name).includes(buscado) || limpio(g.title.text).includes(buscado));
        if (!grafica) {
          throw new Error(
            `No hay gráfica «${nombre}» en ${nombreHoja}. Gráficas: ${hoja.charts.items.map((g) => `«${g.name}» (título «${g.title.text ?? ""}»)`).join(", ") || "ninguna"}.`,
          );
        }
        if (o.series) await ponerSeries(ctx, grafica, nombreHoja, o.series);
        aplicarOpciones(grafica, hoja, o);
        await ctx.sync();
        return `Gráfica «${grafica.name}» actualizada.`;
      }),
      "editar_grafica",
    );
  }

  async escribirEcuacion(nombreHoja: string, celda: string, latex: string): Promise<string> {
    const { png, anchoPx, altoPx } = await latexAPng(latex);
    const anchoPt = anchoPx * 0.75; // 1 px de pantalla = 0.75 pt
    const altoPt = altoPx * 0.75;
    return conLimite(
      Excel.run(async (ctx) => {
        const hoja = await hojaExistente(ctx, nombreHoja);
        const nombre = `ec ${celda.toUpperCase()}`;
        hoja.shapes.load("items/name");
        const ancla = hoja.getRange(celda);
        ancla.load(["left", "top", "height", "address"]);
        const columnas = Array.from({ length: 26 }, (_, i) => {
          const c = ancla.getOffsetRange(0, i);
          c.load(["width", "address"]);
          return c;
        });
        await ctx.sync();
        for (const previa of hoja.shapes.items.filter((s) => s.name === nombre)) previa.delete();

        const forma = hoja.shapes.addImage(png);
        forma.name = nombre;
        forma.altTextDescription = latex; // así leer_libro puede decir qué ecuación es
        forma.altTextTitle = `px ${anchoPx}x${altoPx}`; // tamaño lógico (sin el doble de nitidez), margen de seguridad para la fila
        await ctx.sync();
        // En el iPad la imagen entra con el tamaño de la PNG (dibujada al doble): se fija el tamaño
        // después de insertarla y se mide el real antes de ajustar la fila (prueba del 1 dic 2026).
        forma.lockAspectRatio = false;
        forma.width = anchoPt;
        forma.height = altoPt;
        forma.lockAspectRatio = true;
        forma.left = ancla.left + 2;
        forma.top = ancla.top + 3;
        await ctx.sync();
        forma.load(["width", "height", "altTextTitle"]);
        await ctx.sync();
        const anchoReal = anchoVisible(forma);
        const altoReal = altoVisible(forma);
        const altoFila = Math.min(409, Math.max(ancla.height, altoReal + 6));
        await reacomodar(ctx, hoja); // ajusta esta fila y vuelve a alinear todas las ecuaciones de la hoja

        let acumulado = 0;
        let cubiertas = 0;
        while (cubiertas < columnas.length && acumulado < anchoReal + 4) acumulado += columnas[cubiertas++].width;
        const ultima = columnas[Math.max(0, cubiertas - 1)].address.split("!").pop();
        const libre = columnas[Math.min(cubiertas, columnas.length - 1)].address.split("!").pop();
        const inicio = ancla.address.split("!").pop();
        return (
          `Ecuación insertada en ${nombreHoja}!${inicio} (${anchoReal.toFixed(0)}×${altoReal.toFixed(0)} pt); cubre ${inicio}:${ultima}; ` +
          `la fila quedó de ${altoFila.toFixed(0)} pt, así que la ecuación cabe en su propia fila. Primera celda libre a la derecha: ${libre}. ` +
          "No escribas en las celdas que cubre; el texto siguiente va en la fila de abajo."
        );
      }),
      "escribir_ecuacion",
    );
  }

  /**
   * Revisión del acomodo por geometría (la imagen de un rango no incluye gráficas ni ecuaciones,
   * prueba del 1 dic 2026): qué celdas con contenido tapa cada gráfica o ecuación, qué objetos se
   * enciman entre sí y qué celdas muestran «###» por columna angosta. Devuelve una línea por problema.
   */
  async revisarAcomodo(): Promise<string[]> {
    return conLimite(
      Excel.run(async (ctx) => {
        const hojas = ctx.workbook.worksheets;
        hojas.load("items/name");
        await ctx.sync();
        const datos = hojas.items.map((h) => {
          const usado = h.getUsedRangeOrNullObject();
          usado.load(["address", "rowIndex", "columnIndex", "rowCount", "columnCount", "text", "valueTypes"]);
          h.charts.load("items/name,items/left,items/top,items/width,items/height");
          h.shapes.load("items/name,items/left,items/top,items/width,items/height,items/altTextTitle");
          return { h, usado };
        });
        await ctx.sync();
        const problemas: string[] = [];
        for (const { h, usado } of datos) {
          if (usado.isNullObject) continue;
          // Celdas con «###»: número que no cabe en la columna.
          const angostas: string[] = [];
          usado.text.forEach((fila, i) =>
            fila.forEach((t, j) => {
              if (/^#+$/.test(String(t)) && usado.valueTypes[i][j] === "Double") angostas.push(`${columnaALetras(usado.columnIndex + j + 1)}${usado.rowIndex + i + 1}`);
            }),
          );
          if (angostas.length) problemas.push(`Hoja «${h.name}»: columna angosta, se ve «###» en ${angostas.slice(0, 10).join(", ")}${angostas.length > 10 ? "…" : ""}.`);

          type Objeto = { nombre: string; x1: number; y1: number; x2: number; y2: number; ancla?: string };
          const objetos: Objeto[] = [
            ...h.charts.items.map((g) => ({ nombre: `gráfica «${g.name}»`, x1: g.left, y1: g.top, x2: g.left + g.width, y2: g.top + g.height })),
            ...h.shapes.items
              .filter((f) => f.name.startsWith("ec "))
              .map((f) => ({
                nombre: `ecuación de ${f.name.slice(3)}`,
                x1: f.left,
                y1: f.top,
                x2: f.left + f.width,
                y2: f.top + f.height,
                ancla: f.name.slice(3),
              })),
          ];
          if (!objetos.length) continue;

          // Posición de columnas y filas para pasar de puntos a celdas.
          const nColumnas = Math.min(120, usado.columnIndex + usado.columnCount + 40);
          const nFilas = Math.min(600, usado.rowIndex + usado.rowCount + 80);
          const columnas = Array.from({ length: nColumnas }, (_, i) => h.getCell(0, i).load(["left", "width"]));
          const filas = Array.from({ length: nFilas }, (_, i) => h.getCell(i, 0).load(["top", "height"]));
          await ctx.sync();
          const indice = (lista: { inicio: number; fin: number }[], v: number) => {
            const i = lista.findIndex((c) => v < c.fin);
            return i < 0 ? lista.length - 1 : i;
          };
          const cols = columnas.map((c) => ({ inicio: c.left, fin: c.left + c.width }));
          const rows = filas.map((f) => ({ inicio: f.top, fin: f.top + f.height }));
          const cubiertos = objetos.map((o) => {
            const c1 = indice(cols, o.x1 + 1);
            const c2 = indice(cols, o.x2 - 1);
            const r1 = indice(rows, o.y1 + 1);
            const r2 = indice(rows, o.y2 - 1);
            const rango = h.getRangeByIndexes(r1, c1, r2 - r1 + 1, c2 - c1 + 1);
            rango.load(["address", "formulas", "rowIndex", "columnIndex"]);
            return rango;
          });
          await ctx.sync();
          objetos.forEach((o, k) => {
            const r = cubiertos[k];
            const ocupadas: string[] = [];
            r.formulas.forEach((fila, i) =>
              fila.forEach((v, j) => {
                const celda = `${columnaALetras(r.columnIndex + j + 1)}${r.rowIndex + i + 1}`;
                if (v !== "" && v !== null && celda !== o.ancla) ocupadas.push(celda);
              }),
            );
            if (ocupadas.length) {
              problemas.push(
                `Hoja «${h.name}»: la ${o.nombre} (sobre ${r.address.split("!").pop()}) tapa celdas con contenido: ${ocupadas.slice(0, 12).join(", ")}${ocupadas.length > 12 ? "…" : ""}.`,
              );
            }
          });
          for (let a = 0; a < objetos.length; a++) {
            for (let b = a + 1; b < objetos.length; b++) {
              const p = objetos[a];
              const q = objetos[b];
              if (p.x1 < q.x2 && q.x1 < p.x2 && p.y1 < q.y2 && q.y1 < p.y2) problemas.push(`Hoja «${h.name}»: la ${p.nombre} se encima con la ${q.nombre}.`);
            }
          }
        }
        return problemas;
      }),
      "revisar acomodo",
    );
  }

  /**
   * Memoria de cálculo: cada llamada agrega un paso (imagen de la ecuación) en la hoja «Desarrollo»,
   * debajo del anterior. Solo usa coordenadas de las propias imágenes: en el iPad las posiciones de
   * imágenes y celdas no coinciden (pruebas del 1 dic 2026), así que nada se ancla a una celda.
   */
  async agregarDesarrollo(latex: string): Promise<string> {
    const { png, anchoPx, altoPx } = await latexAPng(latex);
    return conLimite(
      Excel.run(async (ctx) => {
        let hoja = ctx.workbook.worksheets.getItemOrNullObject(HOJA_DESARROLLO);
        await ctx.sync();
        if (hoja.isNullObject) {
          hoja = ctx.workbook.worksheets.add(HOJA_DESARROLLO);
          await ctx.sync();
        }
        hoja.shapes.load("items/name,items/top,items/height");
        await ctx.sync();
        const pasos = hoja.shapes.items.filter((f) => f.name.startsWith("dv "));
        const fondo = pasos.reduce((m, f) => Math.max(m, f.top + f.height), 0);
        const n = pasos.length + 1;
        const forma = hoja.shapes.addImage(png);
        forma.name = `dv ${String(n).padStart(3, "0")}`;
        forma.altTextDescription = latex;
        await ctx.sync();
        forma.lockAspectRatio = false;
        forma.width = anchoPx * 0.75;
        forma.height = altoPx * 0.75;
        forma.lockAspectRatio = true;
        forma.left = 12;
        forma.top = fondo + (n === 1 ? 12 : 14);
        await ctx.sync();
        return `Paso ${n} agregado en la hoja «${HOJA_DESARROLLO}» (debajo del anterior).`;
      }),
      "escribir_desarrollo",
    );
  }

  /** Borra toda la memoria de cálculo de la hoja «Desarrollo» (para rehacerla). */
  async limpiarDesarrollo(): Promise<string> {
    return conLimite(
      Excel.run(async (ctx) => {
        const hoja = ctx.workbook.worksheets.getItemOrNullObject(HOJA_DESARROLLO);
        await ctx.sync();
        if (hoja.isNullObject) return "No había hoja Desarrollo.";
        hoja.shapes.load("items/name");
        await ctx.sync();
        const pasos = hoja.shapes.items.filter((f) => f.name.startsWith("dv "));
        pasos.forEach((f) => f.delete());
        await ctx.sync();
        return `Borrados ${pasos.length} pasos de la hoja «${HOJA_DESARROLLO}».`;
      }),
      "limpiar_desarrollo",
    );
  }

  async borrarEcuacion(nombreHoja: string, celda: string): Promise<string> {
    return conLimite(
      Excel.run(async (ctx) => {
        const hoja = await hojaExistente(ctx, nombreHoja);
        hoja.shapes.load("items/name");
        await ctx.sync();
        const nombre = `ec ${celda.toUpperCase()}`;
        const formas = hoja.shapes.items.filter((f) => f.name === nombre);
        formas.forEach((f) => f.delete());
        await ctx.sync();
        return formas.length ? `Ecuación de ${nombreHoja}!${celda} borrada.` : `No había ecuación en ${nombreHoja}!${celda}.`;
      }),
      "borrar_ecuacion",
    );
  }

  /** Al terminar una ejecución: realinea las ecuaciones de todas las hojas. */
  async reacomodarEcuaciones(): Promise<number> {
    return conLimite(
      Excel.run(async (ctx) => {
        const hojas = ctx.workbook.worksheets;
        hojas.load("items/name");
        await ctx.sync();
        let total = 0;
        for (const h of hojas.items) total += await reacomodar(ctx, h);
        return total;
      }),
      "reacomodar ecuaciones",
    );
  }

  async crearHoja(nombre: string): Promise<string> {
    return conLimite(
      Excel.run(async (ctx) => {
        const existente = ctx.workbook.worksheets.getItemOrNullObject(nombre);
        await ctx.sync();
        if (!existente.isNullObject) return `La hoja «${nombre}» ya existe; no se duplicó. Úsala.`;
        ctx.workbook.worksheets.add(nombre);
        await ctx.sync();
        return `Hoja «${nombre}» creada.`;
      }),
      "crear_hoja",
    );
  }
}

export { describir as describirErrorExcel };
