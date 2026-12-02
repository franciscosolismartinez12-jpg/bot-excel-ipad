// Panel de la fase F0. La consola se instala antes que nada para capturar
// cualquier fallo, incluido que office.js no cargue.

import * as consola from "./consola";
import { borrar, fijarPrefijo, guardar, leer } from "./almacen";
import { cancelar, probarLlamada } from "./api";
import * as pruebas from "./pruebas";

declare const __VERSION__: string;

consola.instalarCapturas();
consola.info(`Panel versión ${__VERSION__} iniciando.`);

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
let enExcel = false;

/** Ejecuta una acción de un botón: lo desactiva mientras corre y anota cualquier error. */
function alPulsar(id: string, accion: () => Promise<void>, necesitaExcel = false): void {
  const boton = $<HTMLButtonElement>(id);
  boton.addEventListener("click", async () => {
    consola.info(`▶ Tocaste «${boton.textContent?.trim()}».`);
    if (necesitaExcel && !enExcel) {
      consola.aviso("Esta prueba solo funciona dentro de Excel.");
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

function mostrarClave(): void {
  const clave = leer("clave-api");
  const fecha = leer("clave-fecha");
  $("clave-estado").textContent = clave
    ? `Clave guardada: …${clave.slice(-4)} (desde ${fecha ? new Date(fecha).toLocaleString() : "?"}).`
    : "Sin clave guardada.";
}

function prepararInterfaz(): void {
  consola.conectar($("consola"), $<HTMLTextAreaElement>("consola-texto"));

  alPulsar("btn-a1", pruebas.escribirA1, true);
  alPulsar("btn-500", pruebas.escribir500, true);
  alPulsar("btn-prop", pruebas.propiedades5000, true);
  alPulsar("btn-edicion", pruebas.celdaEnEdicion, true);
  alPulsar("btn-cuota-ls", pruebas.cuotaLocalStorage);
  alPulsar("btn-cuota-idb", pruebas.cuotaIndexedDB);

  $("btn-guardar-clave").addEventListener("click", () => {
    const campo = $<HTMLInputElement>("clave");
    const clave = campo.value.trim();
    campo.value = "";
    if (!clave.startsWith("sk-ant-")) {
      consola.aviso("Eso no parece una clave de la API (debe empezar con sk-ant-). No se guardó.");
      return;
    }
    if (guardar("clave-api", clave) && guardar("clave-fecha", new Date().toISOString())) {
      consola.info(`Clave guardada (…${clave.slice(-4)}).`);
    }
    mostrarClave();
  });
  $("btn-borrar-clave").addEventListener("click", () => {
    borrar("clave-api");
    borrar("clave-fecha");
    consola.info("Clave borrada del panel.");
    mostrarClave();
  });

  const btnApi = $<HTMLButtonElement>("btn-api");
  const btnCancelar = $<HTMLButtonElement>("btn-cancelar");
  const salida = $("salida-api");
  btnApi.addEventListener("click", async () => {
    const clave = leer("clave-api");
    if (!clave) {
      consola.aviso("Primero guarda la clave de la API (sección 2).");
      return;
    }
    salida.textContent = "";
    btnApi.disabled = true;
    btnCancelar.disabled = false;
    try {
      await probarLlamada(clave, (texto) => {
        salida.textContent += texto;
        salida.scrollTop = salida.scrollHeight;
      });
    } finally {
      btnApi.disabled = false;
      btnCancelar.disabled = true;
    }
  });
  btnCancelar.addEventListener("click", cancelar);

  const entradaArchivo = $<HTMLInputElement>("archivo");
  entradaArchivo.addEventListener("click", () => consola.info("▶ Selector de archivos: se tocó; debería abrirse la app Archivos."));
  entradaArchivo.addEventListener("cancel", () => consola.aviso("Selector de archivos: se cerró sin elegir archivo."));
  entradaArchivo.addEventListener("change", async () => {
    const archivos = entradaArchivo.files;
    consola.info(`Selector de archivos: evento change con ${archivos?.length ?? 0} archivo(s).`);
    const archivo = archivos?.[0];
    if (!archivo) return;
    await pruebas.leerArchivo(archivo).catch((err) => consola.error("No se pudo leer el archivo:", err));
    entradaArchivo.value = ""; // permite elegir el mismo archivo otra vez
  });
  $("btn-archivo").addEventListener("click", () => {
    consola.info("▶ Tocaste «Elegir archivo (botón)».");
    entradaArchivo.click();
  });

  $("btn-copiar").addEventListener("click", () => void consola.copiar());
  $("btn-limpiar").addEventListener("click", consola.limpiar);

  pruebas.vigilarSegundoPlano();
}

async function iniciarOffice(): Promise<void> {
  const estado = $("estado-office");
  if (typeof Office === "undefined") {
    estado.textContent = "office.js no cargó.";
    consola.error("office.js no cargó: revisa la consola por bloqueos de la política de seguridad o falta de internet.");
    mostrarClave();
    return;
  }
  const datos = await Office.onReady();
  fijarPrefijo();
  enExcel = datos.host === Office.HostType.Excel;
  estado.textContent = enExcel ? `Conectado a Excel (${datos.platform}).` : "Abierto fuera de Excel: solo sirven clave, API y almacenamiento.";
  consola.info(`Office listo: host ${datos.host ?? "ninguno"}, plataforma ${datos.platform ?? "ninguna"}.`);
  if (enExcel) await pruebas.infoPlataforma();
  await pruebas.registrarCarga();
  mostrarClave();
}

document.addEventListener("DOMContentLoaded", prepararInterfaz);
window.addEventListener("load", () => {
  iniciarOffice().catch((e) => consola.error("Fallo al iniciar Office:", pruebas.describirError(e)));
});
