// Fotos del problema: se reducen en el iPad antes de enviarlas (menos tokens, envío más rápido).

import type { Imagen } from "./tipos.ts";

const LADO_MAXIMO = 1568; // por encima de esto la API la reduce igual
const CALIDAD_JPEG = 0.85;
export const MAX_IMAGENES = 5;

/** Reduce una imagen que ya viene en base64 (por ejemplo, la que devuelve Excel de un rango). */
export async function reducirBase64(datos: string, tipo: string, nombre: string): Promise<Imagen> {
  const binario = Uint8Array.from(atob(datos), (c) => c.charCodeAt(0));
  return reducirImagen(new File([binario], nombre, { type: tipo }));
}

export async function reducirImagen(archivo: File): Promise<Imagen> {
  const mapa = await createImageBitmap(archivo);
  const escala = Math.min(1, LADO_MAXIMO / Math.max(mapa.width, mapa.height));
  const ancho = Math.round(mapa.width * escala);
  const alto = Math.round(mapa.height * escala);
  const lienzo = document.createElement("canvas");
  lienzo.width = ancho;
  lienzo.height = alto;
  const dibujo = lienzo.getContext("2d");
  if (!dibujo) throw new Error("El navegador no permite procesar la imagen.");
  dibujo.fillStyle = "#ffffff"; // fondo blanco para PNG con transparencia
  dibujo.fillRect(0, 0, ancho, alto);
  dibujo.drawImage(mapa, 0, 0, ancho, alto);
  mapa.close();
  const url = lienzo.toDataURL("image/jpeg", CALIDAD_JPEG);
  return { nombre: archivo.name || "imagen", tipo: "image/jpeg", datos: url.slice(url.indexOf(",") + 1) };
}
