// Almacén local del panel: localStorage para lo pequeño, IndexedDB para lo grande.
// Las claves se prefijan con Office.context.partitionKey cuando existe (recomendación de Microsoft).

import { aviso } from "./consola";

let prefijoFijo = "";

/** Se llama una vez, cuando Office está listo; antes de eso el prefijo es vacío. */
export function fijarPrefijo(): void {
  try {
    const pk = typeof Office !== "undefined" ? Office.context?.partitionKey : undefined;
    prefijoFijo = pk ? `${pk}::` : "";
  } catch {
    prefijoFijo = "";
  }
}

export function prefijo(): string {
  return prefijoFijo;
}

export function leer(clave: string): string | null {
  try {
    return localStorage.getItem(prefijo() + clave);
  } catch (e) {
    aviso("localStorage no se pudo leer:", e);
    return null;
  }
}

export function guardar(clave: string, valor: string): boolean {
  try {
    localStorage.setItem(prefijo() + clave, valor);
    return true;
  } catch (e) {
    aviso("localStorage no se pudo escribir:", e);
    return false;
  }
}

export function borrar(clave: string): void {
  try {
    localStorage.removeItem(prefijo() + clave);
  } catch {
    /* sin efecto */
  }
}

// --- IndexedDB -------------------------------------------------------------

const ALMACEN = "datos";

function abrir(): Promise<IDBDatabase> {
  return new Promise((resolver, rechazar) => {
    if (typeof indexedDB === "undefined") {
      rechazar(new Error("indexedDB no existe en este navegador"));
      return;
    }
    const peticion = indexedDB.open(`${prefijo()}bot-excel-ipad`, 1);
    peticion.onupgradeneeded = () => peticion.result.createObjectStore(ALMACEN);
    peticion.onsuccess = () => resolver(peticion.result);
    peticion.onerror = () => rechazar(peticion.error ?? new Error("indexedDB.open falló sin detalle"));
    peticion.onblocked = () => rechazar(new Error("indexedDB.open bloqueado por otra conexión"));
  });
}

async function operar<T>(modo: IDBTransactionMode, accion: (s: IDBObjectStore) => IDBRequest): Promise<T> {
  const db = await abrir();
  try {
    return await new Promise<T>((resolver, rechazar) => {
      const tx = db.transaction(ALMACEN, modo);
      const peticion = accion(tx.objectStore(ALMACEN));
      tx.oncomplete = () => resolver(peticion.result as T);
      tx.onerror = () => rechazar(tx.error ?? peticion.error);
      tx.onabort = () => rechazar(tx.error ?? new Error("transacción abortada"));
    });
  } finally {
    db.close();
  }
}

export const idbPoner = (clave: string, valor: unknown) => operar<IDBValidKey>("readwrite", (s) => s.put(valor, clave));
export const idbLeer = <T>(clave: string) => operar<T | undefined>("readonly", (s) => s.get(clave));
export const idbBorrar = (clave: string) => operar<undefined>("readwrite", (s) => s.delete(clave));
