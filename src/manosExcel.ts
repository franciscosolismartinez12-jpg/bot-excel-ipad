// Manos sobre el Excel real (Office.js). Nunca usa la hoja activa: siempre la hoja que se nombra.

import type { Celda, Manos, OpcionesFormato } from "./herramientas.ts";
import { textoDeRango, textoDelLibro, type DatosHoja } from "./libroTexto.ts";

const LIMITE_MS = 20_000;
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
        const usados = hojas.items.map((h) => ({ hoja: h, usado: h.getUsedRangeOrNullObject(), graficas: h.charts }));
        for (const u of usados) {
          u.usado.load(["address", "cellCount"]);
          u.graficas.load("items/name,items/chartType,items/title/text");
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
            graficas: u.graficas.items.map((g) => `${g.name}: ${g.chartType}, título «${g.title.text ?? ""}»`),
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
        return `Formato aplicado a ${r.address}: ${hechos.join(", ") || "nada (todas las opciones en null)"}.`;
      }),
      "dar_formato",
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
