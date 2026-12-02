// Panel del bot. La consola se instala antes que nada para capturar cualquier fallo.

import * as consola from "./consola";
import { borrar, fijarPrefijo, guardar, idbBorrar, idbLeer, idbPoner, leer } from "./almacen";
import { probarLlamada } from "./api";
import * as pruebas from "./pruebas";
import { ConscienciaClaude, type Esfuerzo } from "./consciencia.ts";
import { despachar } from "./herramientas.ts";
import { ManosExcel } from "./manosExcel.ts";
import { Orquestador, TOPES_POR_DEFECTO, nuevaBitacora, type Bitacora, type Topes } from "./orquestador.ts";
import { analizarPaquete, type Paquete } from "./paquete.ts";
import { costoUsd } from "./precios.ts";
import { MAX_IMAGENES, reducirImagen } from "./imagenes.ts";
import { latexAPng } from "./ecuaciones.ts";
import type { Imagen } from "./tipos.ts";

declare const __VERSION__: string;

consola.instalarCapturas();
consola.info(`Panel versión ${__VERSION__} iniciando.`);
void buscarVersionNueva();

/**
 * El iPad guarda la página un rato en caché. Si hay una versión publicada más nueva,
 * se recarga con un parámetro distinto en la dirección, que obliga a pedirla de nuevo.
 */
async function buscarVersionNueva(): Promise<void> {
  try {
    const r = await fetch(`version.json?t=${Date.now()}`, { cache: "no-store" });
    const { version } = (await r.json()) as { version: string };
    const pedida = new URLSearchParams(location.search).get("v");
    if (version && version !== __VERSION__ && pedida !== version) {
      consola.info(`Hay una versión nueva (${version}); recargando…`);
      location.replace(`${location.pathname}?v=${encodeURIComponent(version)}`);
    }
  } catch (e) {
    consola.aviso("No se pudo comprobar si hay versión nueva:", e);
  }
}

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
let enExcel = false;
let paquete: Paquete | null = null;
let orquestador: Orquestador | null = null;
let bloqueo: { release(): Promise<void> } | null = null;
let imagenes: Imagen[] = [];

function mostrarImagenes(): void {
  $("lista-imagenes").replaceChildren(
    ...imagenes.map((im) => {
      const img = document.createElement("img");
      img.src = `data:${im.tipo};base64,${im.datos}`;
      img.alt = im.nombre;
      return img;
    }),
  );
  $("btn-quitar-imagenes").hidden = imagenes.length === 0;
}

// --- Ajustes ------------------------------------------------------------------------------

function topes(): Topes {
  const costo = Number(leer("tope-costo"));
  const llamadas = Number(leer("tope-llamadas"));
  return {
    ...TOPES_POR_DEFECTO,
    costoUsd: costo > 0 ? costo : TOPES_POR_DEFECTO.costoUsd,
    llamadas: llamadas > 0 ? llamadas : TOPES_POR_DEFECTO.llamadas,
  };
}

function esfuerzo(): Esfuerzo {
  const e = leer("esfuerzo");
  return e === "medium" || e === "high" ? e : "low";
}

function mostrarAjustes(): void {
  const t = topes();
  $<HTMLSelectElement>("esfuerzo").value = esfuerzo();
  $<HTMLInputElement>("tope-costo").value = String(t.costoUsd);
  $<HTMLInputElement>("tope-llamadas").value = String(t.llamadas);
}

function mostrarClave(): void {
  const clave = leer("clave-api");
  const fecha = leer("clave-fecha");
  $("clave-estado").textContent = clave
    ? `Clave guardada: …${clave.slice(-4)} (desde ${fecha ? new Date(fecha).toLocaleDateString() : "?"}).`
    : "Sin clave guardada.";
}

// --- Paquete ------------------------------------------------------------------------------

async function cargarPaquete(texto: string, origen: string): Promise<void> {
  try {
    const p = analizarPaquete(texto);
    await idbPoner("paquete-texto", texto);
    paquete = p;
    consola.info(`Paquete cargado desde ${origen}: versión ${p.version}, ${p.indice.length} fichas.`);
  } catch (e) {
    consola.error(`Paquete rechazado: ${(e as Error).message}`);
  }
  mostrarPaquete();
}

function mostrarPaquete(): void {
  $("paquete-estado").textContent = paquete
    ? `Paquete ${paquete.version}: ${paquete.indice.length} fichas.`
    : "Sin paquete cargado: cárgalo en Configuración antes de ejecutar.";
}

// --- Bitácora -----------------------------------------------------------------------------

const claveBitacora = (url: string) => `bitacora::${url}`;
const claveImagenes = (url: string) => `imagenes::${url}`;

function urlLibro(): string {
  try {
    return Office.context.document.url || "";
  } catch {
    return "";
  }
}

async function guardarBitacora(b: Bitacora): Promise<void> {
  await idbPoner(claveBitacora(b.url), b);
  // Se conservan solo los 3 libros usados más recientemente.
  let lista: string[] = [];
  try {
    lista = JSON.parse(leer("bitacoras") ?? "[]");
  } catch {
    lista = [];
  }
  lista = [b.url, ...lista.filter((u) => u !== b.url)];
  for (const viejo of lista.slice(3)) {
    await idbBorrar(claveBitacora(viejo)).catch(() => undefined);
    await idbBorrar(claveImagenes(viejo)).catch(() => undefined);
  }
  guardar("bitacoras", JSON.stringify(lista.slice(0, 3)));
}

function textoBitacora(b: Bitacora): string {
  const c = b.contadores;
  return [
    `Ejecución ${b.idEjecucion} · ${b.estado}${b.motivo ? ` (${b.motivo})` : ""}`,
    `Llamadas ${c.llamadas} · escrituras ${c.escrituras} · ${(c.ms / 60000).toFixed(1)} min · ${c.costoUsd.toFixed(3)} USD`,
    ...b.eventos.map((e) => `${e.t.slice(11, 19)} ${e.tipo.toUpperCase()} ${e.texto}`),
  ].join("\n");
}

function pintar(b: Bitacora): void {
  const c = b.contadores;
  const t = topes();
  $("contadores").textContent =
    `Llamadas ${c.llamadas}/${t.llamadas} · escrituras ${c.escrituras} · ` +
    `${(c.ms / 60000).toFixed(1)} min · ${c.costoUsd.toFixed(3)} de ${t.costoUsd.toFixed(2)} USD`;
  const ultimaNota = [...b.eventos].reverse().find((e) => e.tipo === "nota");
  $("nota").textContent = ultimaNota ? `«${ultimaNota.texto}»` : "";
  const caja = $("bitacora");
  caja.replaceChildren(
    ...b.eventos.slice(-150).map((e) => {
      const div = document.createElement("div");
      div.className = e.tipo === "aviso" ? "aviso" : "";
      div.textContent = `${e.t.slice(11, 19)} ${e.tipo} · ${e.texto}`;
      return div;
    }),
  );
  if (b.estado === "en_curso") {
    $("estado").textContent = "Trabajando… deja Excel al frente.";
    $("resultado").hidden = true;
  } else {
    const titulo = { terminado: "Terminado", fallido: "Fallido", detenido: "Detenido" }[b.estado];
    $("estado").textContent = `${titulo}: ${b.motivo}`;
    const r = $("resultado");
    r.hidden = false;
    r.className = `resultado ${b.estado}`;
    r.textContent = b.resumen || `${titulo}: ${b.motivo}`;
  }
}

async function revisarInconclusa(): Promise<void> {
  const url = urlLibro();
  if (!url) return;
  const b = await idbLeer<Bitacora>(claveBitacora(url)).catch(() => undefined);
  if (!b) return;
  pintar(b);
  $("btn-reanudar").hidden = !(b.estado === "en_curso" || b.estado === "detenido");
}

// --- Ejecución ----------------------------------------------------------------------------

function puedeEjecutar(): string | null {
  if (!enExcel) return "El panel no está dentro de Excel.";
  if (!leer("clave-api")) return "Falta la clave de la API (Configuración).";
  if (!paquete) return "Falta el paquete de conocimiento (Configuración).";
  if (!/^https:\/\/[^/]*(live\.net|sharepoint\.com|onedrive|office)/i.test(urlLibro())) {
    return "Guarda el libro en OneDrive antes de ejecutar.";
  }
  return null;
}

async function ejecutar(reanudar: boolean): Promise<void> {
  const problema = puedeEjecutar();
  if (problema) {
    $("estado").textContent = problema;
    consola.aviso(problema);
    return;
  }
  const url = urlLibro();
  let b: Bitacora | undefined;
  if (reanudar) b = await idbLeer<Bitacora>(claveBitacora(url)).catch(() => undefined);
  if (!b) {
    const previa = await idbLeer<Bitacora>(claveBitacora(url)).catch(() => undefined);
    if (previa && previa.estado !== "terminado" && previa.estado !== "fallido" && !confirm("Hay una ejecución sin terminar en este libro. ¿Empezar una nueva? (la anterior ya no se podrá reanudar)")) {
      return;
    }
    b = nuevaBitacora(url, $<HTMLTextAreaElement>("instruccion").value, new Date().toISOString());
    // Las fotos se guardan con la ejecución: si el panel se cierra, Reanudar las vuelve a mandar
    // (prueba del 1 dic 2026: sin esto, la reanudación se quedó sin enunciado).
    await idbPoner(claveImagenes(url), imagenes).catch((e) => consola.aviso("No se pudieron guardar las fotos para reanudar:", e));
  } else if (!imagenes.length) {
    const guardadas = await idbLeer<Imagen[]>(claveImagenes(url)).catch(() => undefined);
    if (guardadas?.length) {
      imagenes = guardadas;
      mostrarImagenes();
      consola.info(`Reanudación con ${guardadas.length} foto(s) guardada(s) de la ejecución anterior.`);
    }
  }

  const manos = new ManosExcel();
  const p = paquete!;
  const conversacion = new ConscienciaClaude(leer("clave-api")!, p, esfuerzo(), (t) => consola.aviso(t));
  orquestador = new Orquestador(
    {
      conversacion,
      ejecutar: (nombre, entrada) => despachar(nombre, entrada, manos, p),
      leerLibro: () => manos.leerLibro(),
      guardar: guardarBitacora,
      urlLibro,
      ahora: () => Date.now(),
      dormir: (ms, senal) =>
        new Promise((resolver, rechazar) => {
          const t = setTimeout(resolver, ms);
          senal.addEventListener("abort", () => (clearTimeout(t), rechazar(new Error("cancelada"))), { once: true });
        }),
      costo: costoUsd,
      alCambio: pintar,
      revisarAcomodo: async () => {
        await manos.reacomodarEcuaciones().catch(() => 0);
        const problemas = await manos.revisarAcomodo();
        consola.info(`Revisión del acomodo: ${problemas.length ? problemas.join(" | ") : "sin problemas"}.`);
        return problemas;
      },
    },
    topes(),
    b,
  );

  $<HTMLButtonElement>("btn-ejecutar").disabled = true;
  $<HTMLButtonElement>("btn-detener").disabled = false;
  $("btn-reanudar").hidden = true;
  try {
    bloqueo = await (navigator as any).wakeLock?.request("screen");
  } catch {
    bloqueo = null;
  }
  try {
    const final = await orquestador.ejecutar(reanudar, imagenes);
    consola.info(`Ejecución ${final.estado}: ${final.motivo}. Costo ${final.contadores.costoUsd.toFixed(3)} USD.`);
    $("btn-reanudar").hidden = final.estado !== "detenido";
  } catch (e) {
    consola.error("Fallo inesperado del bot:", e);
    $("estado").textContent = "Fallo inesperado; revisa la consola.";
  } finally {
    orquestador = null;
    await manos
      .reacomodarEcuaciones()
      .then((n) => n && consola.info(`${n} ecuación(es) realineadas con su celda.`))
      .catch((e) => consola.aviso("No se pudieron realinear las ecuaciones:", e));
    await bloqueo?.release().catch(() => undefined);
    bloqueo = null;
    $<HTMLButtonElement>("btn-ejecutar").disabled = false;
    $<HTMLButtonElement>("btn-detener").disabled = true;
  }
}

/** Si iOS congeló el panel con una llamada en curso, esa llamada se repite al volver. */
function vigilarCongelamiento(): void {
  let ultimo = Date.now();
  setInterval(() => {
    const ahora = Date.now();
    if (ahora - ultimo > 5000) {
      consola.aviso(`El panel estuvo congelado ~${Math.round((ahora - ultimo) / 1000)} s.`);
      orquestador?.repetirLlamada();
    }
    ultimo = ahora;
  }, 1000);
}

// --- Interfaz -----------------------------------------------------------------------------

function alPulsar(id: string, accion: () => Promise<void>, necesitaExcel = false): void {
  const boton = $<HTMLButtonElement>(id);
  boton.addEventListener("click", async () => {
    consola.info(`▶ Tocaste «${boton.textContent?.trim()}».`);
    if (necesitaExcel && !enExcel) {
      consola.aviso("Esto solo funciona dentro de Excel.");
      return;
    }
    boton.disabled = true;
    try {
      await accion();
    } catch (e) {
      consola.error(`Falló «${boton.textContent?.trim()}»: ${pruebas.describirError(e)}`);
    } finally {
      boton.disabled = false;
    }
  });
}

function prepararInterfaz(): void {
  consola.conectar($("consola"), $<HTMLTextAreaElement>("consola-texto"));

  $("btn-ejecutar").addEventListener("click", () => void ejecutar(false));
  $("btn-reanudar").addEventListener("click", () => void ejecutar(true));
  $("btn-detener").addEventListener("click", () => {
    consola.info("▶ Detener.");
    $("estado").textContent = "Deteniendo…";
    orquestador?.detener();
  });

  $("btn-guardar-clave").addEventListener("click", () => {
    const campo = $<HTMLInputElement>("clave");
    const clave = campo.value.trim();
    campo.value = "";
    if (!clave.startsWith("sk-ant-")) {
      consola.aviso("Eso no parece una clave de la API (debe empezar con sk-ant-). No se guardó.");
      return;
    }
    if (guardar("clave-api", clave) && guardar("clave-fecha", new Date().toISOString())) consola.info(`Clave guardada (…${clave.slice(-4)}).`);
    mostrarClave();
  });
  $("btn-borrar-clave").addEventListener("click", () => {
    borrar("clave-api");
    borrar("clave-fecha");
    consola.info("Clave borrada.");
    mostrarClave();
  });
  alPulsar("btn-probar-clave", async () => {
    const clave = leer("clave-api");
    if (!clave) return consola.aviso("Primero guarda la clave.");
    const salida = $("salida-api");
    salida.hidden = false;
    salida.textContent = "";
    await probarLlamada(clave, (t) => (salida.textContent += t));
  });

  const entradaImagenes = $<HTMLInputElement>("imagenes");
  entradaImagenes.addEventListener("change", async () => {
    const archivos = [...(entradaImagenes.files ?? [])];
    entradaImagenes.value = "";
    for (const archivo of archivos) {
      if (imagenes.length >= MAX_IMAGENES) {
        consola.aviso(`Máximo ${MAX_IMAGENES} fotos por ejecución.`);
        break;
      }
      try {
        const im = await reducirImagen(archivo);
        imagenes.push(im);
        consola.info(`Foto adjunta: «${im.nombre}» (${Math.round((im.datos.length * 0.75) / 1024)} KB tras reducirla).`);
      } catch (e) {
        consola.error(`No se pudo leer la foto «${archivo.name}»:`, e);
      }
    }
    mostrarImagenes();
  });
  $("btn-quitar-imagenes").addEventListener("click", () => {
    imagenes = [];
    mostrarImagenes();
    consola.info("Fotos quitadas.");
  });

  const entrada = $<HTMLInputElement>("archivo-paquete");
  entrada.addEventListener("change", async () => {
    const archivo = entrada.files?.[0];
    if (archivo) await cargarPaquete(await archivo.text(), `el archivo «${archivo.name}»`);
    entrada.value = "";
  });
  alPulsar("btn-cargar-pegado", async () => {
    const area = $<HTMLTextAreaElement>("paquete-pegado");
    await cargarPaquete(area.value, "el texto pegado");
    if (paquete) area.value = "";
  });

  $("btn-guardar-ajustes").addEventListener("click", () => {
    guardar("esfuerzo", $<HTMLSelectElement>("esfuerzo").value);
    guardar("tope-costo", $<HTMLInputElement>("tope-costo").value);
    guardar("tope-llamadas", $<HTMLInputElement>("tope-llamadas").value);
    consola.info(`Ajustes guardados: esfuerzo ${esfuerzo()}, tope ${topes().costoUsd} USD y ${topes().llamadas} llamadas.`);
    mostrarAjustes();
  });

  $("btn-copiar-bitacora").addEventListener("click", async () => {
    const b = await idbLeer<Bitacora>(claveBitacora(urlLibro())).catch(() => undefined);
    const texto = consola.taparClave(b ? textoBitacora(b) : "(sin bitácora)");
    try {
      await navigator.clipboard.writeText(texto);
      consola.info("Bitácora copiada.");
    } catch {
      consola.info("No se pudo copiar la bitácora; está en la consola:\n" + texto);
    }
  });
  $("btn-copiar").addEventListener("click", () => void consola.copiar());
  $("btn-limpiar").addEventListener("click", consola.limpiar);

  alPulsar("btn-a1", pruebas.escribirA1, true);
  alPulsar("btn-500", pruebas.escribir500, true);
  alPulsar("btn-prop", pruebas.propiedades5000, true);
  alPulsar("btn-edicion", pruebas.celdaEnEdicion, true);
  alPulsar("btn-cuota-ls", pruebas.cuotaLocalStorage);
  alPulsar("btn-cuota-idb", pruebas.cuotaIndexedDB);
  alPulsar("btn-ecuacion", async () => {
    const t0 = performance.now();
    const { png, anchoPx, altoPx } = await latexAPng("Q=\\frac{1}{n}\\,A\\,R_h^{2/3}\\,S_0^{1/2} \\qquad y_c=\\sqrt[3]{\\frac{q^2}{g}}");
    const img = document.createElement("img");
    img.src = `data:image/png;base64,${png}`;
    img.style.width = `${anchoPx}px`;
    img.style.height = `${altoPx}px`;
    img.style.background = "#fff";
    $("muestra-ecuacion").replaceChildren(img);
    consola.info(`Ecuación dibujada en ${((performance.now() - t0) / 1000).toFixed(2)} s (${anchoPx}×${altoPx} px).`);
  });

  vigilarCongelamiento();
}

async function iniciarOffice(): Promise<void> {
  if (typeof Office === "undefined") {
    $("estado").textContent = "office.js no cargó.";
    consola.error("office.js no cargó: revisa la consola por bloqueos de la política de seguridad o falta de internet.");
    return;
  }
  const datos = await Office.onReady();
  fijarPrefijo();
  enExcel = datos.host === Office.HostType.Excel;
  consola.info(`Office listo: host ${datos.host ?? "ninguno"}, plataforma ${datos.platform ?? "ninguna"}.`);
  mostrarClave();
  mostrarAjustes();
  const guardado = await idbLeer<string>("paquete-texto").catch(() => undefined);
  if (guardado) {
    try {
      paquete = analizarPaquete(guardado);
    } catch (e) {
      consola.aviso(`El paquete guardado no es válido: ${(e as Error).message}`);
    }
  }
  mostrarPaquete();
  await pruebas.registrarCarga();
  if (!enExcel) {
    $("estado").textContent = "Abierto fuera de Excel: solo sirve la configuración.";
    return;
  }
  const falta = puedeEjecutar();
  $("estado").textContent = falta ?? "Listo. Toca Ejecutar.";
  if (falta && !paquete) ($("config") as HTMLDetailsElement).open = true;
  await revisarInconclusa();
}

document.addEventListener("DOMContentLoaded", prepararInterfaz);
window.addEventListener("load", () => {
  iniciarOffice().catch((e) => consola.error("Fallo al iniciar Office:", pruebas.describirError(e)));
});
