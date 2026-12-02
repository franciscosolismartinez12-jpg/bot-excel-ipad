// Tipos compartidos entre el orquestador (sin dependencias) y la conexión con Claude.

import type { Uso } from "./precios.ts";

export interface LlamadaHerramienta {
  id: string;
  nombre: string;
  entrada: unknown;
}

export interface Respuesta {
  herramientas: LlamadaHerramienta[];
  texto: string;
  /** Resumen del razonamiento (si lo hubo), para extraer la nota cuando no hay texto. */
  razonamiento: string;
  parada: string;
  modelo: string;
  uso: Uso;
  categoriaRechazo: string | null;
}

export interface ResultadoHerramienta {
  id: string;
  texto: string;
  error: boolean;
}

export type TipoErrorApi = "cancelada" | "red" | "clave" | "rechazada" | "otro";

// Sin propiedades de parámetro: así Node puede ejecutar este archivo en las pruebas.
export class ErrorApi extends Error {
  tipo: TipoErrorApi;
  constructor(tipo: TipoErrorApi, mensaje: string) {
    super(mensaje);
    this.name = "ErrorApi";
    this.tipo = tipo;
  }
}

/** Imagen adjunta (foto del problema), ya reducida, en base64 sin el prefijo data:. */
export interface Imagen {
  nombre: string;
  tipo: "image/jpeg" | "image/png";
  datos: string;
}

/** Una conversación con Claude. La implementa consciencia.ts (API real) o un simulador en pruebas. */
export interface Conversacion {
  iniciar(textoInicial: string, imagenes?: Imagen[]): void;
  llamar(senal: AbortSignal): Promise<Respuesta>;
  responder(resultados: ResultadoHerramienta[]): void;
  recordar(texto: string, imagenes?: Imagen[]): void;
}
