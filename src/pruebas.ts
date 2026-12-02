// Pruebas de plataforma de la fase F0 (sección 9 del diseño).
// Cada prueba anota su resultado en la consola para copiarlo al chat.

import { guardar, idbBorrar, idbLeer, idbPoner, leer, prefijo } from "./almacen";
import { aviso, error, info } from "./consola";

const HOJA = "F0-pruebas";
const segundos = (ms: number) => `${(ms / 1000).toFixed(2)} s`;
const esperar = (ms: number) => new Promise((r) => setTimeout(r, ms));

/** Detalle de un error de Office.js (código y ubicación) para la consola. */
export function describirError(e: unknown): string {
  const oe = e as { code?: string; message?: string; debugInfo?: { errorLocation?: string } };
  if (oe && oe.code) return `${oe.code}: ${oe.message ?? ""} ${oe.debugInfo?.errorLocation ? `(${oe.debugInfo.errorLocation})` : ""}`;
  return e instanceof Error ? `${e.name}: ${e.message}` : String(e);
}

async function hojaDePruebas(ctx: Excel.RequestContext): Promise<Excel.Worksheet> {
  const hoja = ctx.workbook.worksheets.getItemOrNullObject(HOJA);
  await ctx.sync();
  return hoja.isNullObject ? ctx.workbook.worksheets.add(HOJA) : hoja;
}

// --- Información de la plataforma ---------------------------------------------

export async function infoPlataforma(): Promise<void> {
  try {
    const d = Office.context.diagnostics;
    info(`Office: host ${d.host}, plataforma ${d.platform}, versión ${d.version}.`);
  } catch (e) {
    aviso("Sin diagnóstico de Office:", e);
  }
  try {
    const conjuntos = ["1.9", "1.13", "1.20", "1.21"].map(
      (v) => `ExcelApi ${v}: ${Office.context.requirements.isSetSupported("ExcelApi", v) ? "sí" : "no"}`,
    );
    info(conjuntos.join(" · "));
  } catch (e) {
    aviso("No se pudo consultar isSetSupported:", e);
  }
  info(`partitionKey: ${Office.context.partitionKey ? "definida" : "no definida"} (prefijo de almacén ${prefijo() ? "activo" : "vacío"}).`);
  try {
    const url = Office.context.document.url;
    info(`URL del libro: ${url || "(vacía: libro sin guardar o sin URL)"}`);
  } catch (e) {
    aviso("No se pudo leer document.url:", e);
  }
  info(`Navegador: ${navigator.userAgent}`);
  info(`Screen Wake Lock: ${"wakeLock" in navigator ? "existe" : "no existe"}. crypto.subtle: ${crypto?.subtle ? "sí" : "no"}.`);
  await estimarAlmacenamiento("Almacenamiento al abrir");
}

async function estimarAlmacenamiento(etiqueta: string): Promise<void> {
  try {
    if (!navigator.storage?.estimate) {
      info(`${etiqueta}: navigator.storage.estimate no existe.`);
      return;
    }
    const { usage, quota } = await navigator.storage.estimate();
    const mb = (n?: number) => (n === undefined ? "?" : `${(n / 1048576).toFixed(1)} MB`);
    info(`${etiqueta}: usado ${mb(usage)}, cuota ${mb(quota)}.`);
  } catch (e) {
    aviso(`${etiqueta}: estimate falló:`, e);
  }
}

// --- Excel ------------------------------------------------------------------------

export async function escribirA1(): Promise<void> {
  const t0 = performance.now();
  await Excel.run(async (ctx) => {
    const celda = ctx.workbook.worksheets.getActiveWorksheet().getRange("A1");
    celda.values = [["prueba"]];
    await ctx.sync();
  });
  info(`Escribió «prueba» en A1 de la hoja activa en ${segundos(performance.now() - t0)}.`);
}

export async function escribir500(): Promise<void> {
  const t0 = performance.now();
  let errores = 0;
  let muestra = "";
  await Excel.run(async (ctx) => {
    const hoja = await hojaDePruebas(ctx);
    const rango = hoja.getRange("A1:T25"); // 25 filas × 20 columnas = 500 celdas
    rango.formulas = Array.from({ length: 25 }, (_, f) =>
      Array.from({ length: 20 }, (_, c) => (c === 0 ? f + 1 : `=ROUND(SQRT(ROW()*COLUMN()),3)`)),
    );
    await ctx.sync();
    const t1 = performance.now();
    rango.load(["valueTypes", "values"]);
    await ctx.sync();
    errores = rango.valueTypes.flat().filter((t) => t === Excel.RangeValueType.error).length;
    muestra = `B2=${rango.values[1][1]}, T25=${rango.values[24][19]}`;
    info(`Escritura de 500 celdas (con fórmulas en inglés): ${segundos(t1 - t0)}; relectura: ${segundos(performance.now() - t1)}.`);
  });
  info(`Errores de fórmula: ${errores}. Valores calculados: ${muestra} (esperado B2=2, T25=22.361).`);
}

export async function propiedades5000(): Promise<void> {
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.9")) {
    error("ExcelApi 1.9 no está disponible: no hay getCellProperties/setCellProperties.");
    return;
  }
  await Excel.run(async (ctx) => {
    const hoja = await hojaDePruebas(ctx);
    const rango = hoja.getRange("A1:E1000"); // 5 000 celdas
    rango.format.fill.color = "#E2EFDA";
    rango.getRow(0).format.font.bold = true;
    await ctx.sync();

    const t0 = performance.now();
    const props = rango.getCellProperties({
      format: {
        fill: { color: true },
        font: { bold: true, italic: true, color: true },
        horizontalAlignment: true,
        wrapText: true,
        borders: { style: true, color: true, weight: true },
      },
    });
    await ctx.sync();
    const t1 = performance.now();
    const texto = JSON.stringify(props.value);
    info(`getCellProperties de 5 000 celdas: ${segundos(t1 - t0)}; tamaño ${(texto.length / 1024).toFixed(0)} KB de texto.`);

    rango.setCellProperties(props.value);
    await ctx.sync();
    info(`setCellProperties de 5 000 celdas: ${segundos(performance.now() - t1)}.`);
  });
}

/** El usuario entra a editar una celda durante la cuenta; se ve si Office.js falla o se queda esperando. */
export async function celdaEnEdicion(): Promise<void> {
  for (let s = 8; s > 0; s -= 2) {
    info(`Prueba de celda en edición: entra a editar una celda ahora… ${s} s`);
    await esperar(2000);
  }
  info("Intentando escribir en F0-pruebas!G1 con tiempo límite de 20 s…");
  const t0 = performance.now();
  const trabajo = Excel.run(async (ctx) => {
    const hoja = await hojaDePruebas(ctx);
    hoja.getRange("G1").values = [["edicion-ok"]];
    await ctx.sync();
  });
  const limite = esperar(20_000).then(() => "limite" as const);
  const resultado = await Promise.race([
    trabajo.then(
      () => "ok" as const,
      (e) => ({ fallo: describirError(e) }),
    ),
    limite,
  ]);
  const dt = segundos(performance.now() - t0);
  if (resultado === "ok") info(`Celda en edición: la escritura se completó en ${dt} (no falló).`);
  else if (resultado === "limite") {
    aviso(`Celda en edición: Office.js se QUEDÓ ESPERANDO (más de 20 s). Confirma la celda y mira si llega el aviso tardío.`);
    trabajo.then(
      () => info(`Celda en edición: la escritura pendiente terminó a los ${segundos(performance.now() - t0)}.`),
      (e) => info(`Celda en edición: la escritura pendiente falló a los ${segundos(performance.now() - t0)}: ${describirError(e)}`),
    );
  } else info(`Celda en edición: Office.js FALLÓ en ${dt}: ${resultado.fallo}`);
}

// --- Almacenamiento ------------------------------------------------------------------

export async function cuotaLocalStorage(): Promise<void> {
  const trozo = "x".repeat(256 * 1024); // 256 K caracteres (~512 KB en UTF-16)
  const p = prefijo() + "f0-cuota-";
  let n = 0;
  try {
    for (; n < 160; n++) localStorage.setItem(p + n, trozo);
    info(`localStorage aceptó al menos ${(n * 0.25).toFixed(1)} M caracteres sin llenarse (se detuvo la prueba).`);
  } catch (e) {
    info(`localStorage se llenó en ~${(n * 0.25).toFixed(2)} M caracteres (~${(n * 0.5).toFixed(1)} MB). Error: ${describirError(e)}`);
  } finally {
    for (let i = 0; i <= n; i++) localStorage.removeItem(p + i);
  }
}

/** Rechaza si la promesa no termina a tiempo: así una prueba trabada deja rastro en la consola. */
function conLimite<T>(promesa: Promise<T>, ms: number, que: string): Promise<T> {
  return Promise.race([
    promesa,
    esperar(ms).then(() => {
      throw new Error(`${que}: sin respuesta en ${ms / 1000} s (se quedó trabado)`);
    }),
  ]);
}

export async function cuotaIndexedDB(): Promise<void> {
  info(`IndexedDB: inicio de la prueba (existe: ${typeof indexedDB !== "undefined" ? "sí" : "no"}).`);
  await conLimite(estimarAlmacenamiento("Antes de la prueba de IndexedDB"), 5000, "storage.estimate").catch((e) =>
    aviso(describirError(e)),
  );

  info("IndexedDB: paso 1, escribir y leer un valor pequeño…");
  try {
    await conLimite(idbPoner("f0-prueba-chica", "hola"), 10_000, "escritura chica");
    const leido = await conLimite(idbLeer<string>("f0-prueba-chica"), 10_000, "lectura chica");
    info(`IndexedDB: paso 1 correcto (leyó «${leido}»).`);
  } catch (e) {
    error(`IndexedDB: paso 1 FALLÓ: ${describirError(e)}`);
    return;
  }

  info("IndexedDB: paso 2, llenar con bloques de 1 M caracteres (máx. 60)…");
  const trozo = "y".repeat(1024 * 1024);
  let n = 0;
  try {
    for (; n < 60; n++) {
      await conLimite(idbPoner(`f0-cuota-${n}`, trozo + n), 15_000, `bloque ${n + 1}`);
      if (n === 0 || (n + 1) % 10 === 0) info(`IndexedDB: ${n + 1} bloques guardados…`);
    }
    info(`IndexedDB aceptó al menos ${n} M caracteres sin llenarse (se detuvo la prueba).`);
  } catch (e) {
    info(`IndexedDB se detuvo en ~${n} M caracteres. Motivo: ${describirError(e)}`);
  }
  await conLimite(estimarAlmacenamiento("Con los datos de prueba"), 5000, "storage.estimate").catch(() => undefined);
  for (let i = 0; i <= n; i++) await conLimite(idbBorrar(`f0-cuota-${i}`), 10_000, "borrado").catch(() => undefined);
  await idbBorrar("f0-prueba-chica").catch(() => undefined);
  info("IndexedDB: datos de prueba borrados. Fin de la prueba.");
}

// --- Persistencia y segundo plano --------------------------------------------------------

export async function registrarCarga(): Promise<void> {
  const ahora = new Date().toISOString();
  const dias = (iso: string) => ((Date.now() - Date.parse(iso)) / 86_400_000).toFixed(1);

  const primeraLs = leer("f0-primera");
  if (primeraLs) info(`localStorage: primera carga registrada ${primeraLs} (hace ${dias(primeraLs)} días) — persiste.`);
  else {
    guardar("f0-primera", ahora);
    info("localStorage: primera vez que abre el panel (o se borró el almacén). Marca guardada.");
  }

  try {
    const primeraIdb = await idbLeer<string>("f0-primera");
    if (primeraIdb) info(`IndexedDB: primera carga registrada ${primeraIdb} (hace ${dias(primeraIdb)} días) — persiste.`);
    else {
      await idbPoner("f0-primera", ahora);
      info("IndexedDB: primera vez (o se borró). Marca guardada.");
    }
  } catch (e) {
    error("IndexedDB no funciona:", describirError(e));
  }

  let cargas: { t: string; url: string }[] = [];
  try {
    cargas = JSON.parse(leer("f0-cargas") ?? "[]");
  } catch {
    cargas = [];
  }
  const url = (() => {
    try {
      return Office.context.document.url || "";
    } catch {
      return "";
    }
  })();
  if (cargas.length) {
    const ultima = cargas[cargas.length - 1];
    info(`Cargas anteriores del panel: ${cargas.length}. La última: ${ultima.t} en ${ultima.url ? "un libro con URL" : "un libro sin URL"}${ultima.url && ultima.url !== url ? " (OTRO libro)" : ""}.`);
  }
  cargas.push({ t: ahora, url });
  guardar("f0-cargas", JSON.stringify(cargas.slice(-30)));
}

export function vigilarSegundoPlano(): void {
  let ultimoLatido = Date.now();
  setInterval(() => {
    const ahora = Date.now();
    if (ahora - ultimoLatido > 5000) {
      aviso(`El panel estuvo congelado ~${((ahora - ultimoLatido) / 1000).toFixed(0)} s (iOS lo suspendió) y siguió vivo, sin recargarse.`);
    }
    ultimoLatido = ahora;
  }, 1000);
  document.addEventListener("visibilitychange", () => info(`Visibilidad del panel: ${document.visibilityState}.`));
  window.addEventListener("pagehide", (e) => info(`pagehide (persisted=${e.persisted}).`));
  window.addEventListener("pageshow", (e) => info(`pageshow (persisted=${e.persisted}).`));
  window.addEventListener("online", () => info("Conexión a internet: vuelve."));
  window.addEventListener("offline", () => aviso("Conexión a internet: se perdió."));
}

// --- Archivos ----------------------------------------------------------------------------

export async function leerArchivo(archivo: File): Promise<void> {
  const texto = await archivo.text();
  const primera = texto.split(/\r?\n/, 1)[0] ?? "";
  info(`Selector de archivos funciona: «${archivo.name}», ${(archivo.size / 1024).toFixed(1)} KB, primera línea: «${primera.slice(0, 80)}».`);
}
