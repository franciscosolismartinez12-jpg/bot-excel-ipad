// Bucle del bot: llama a Claude, ejecuta sus herramientas en orden, cuida topes y bitácora.
// No depende de Office ni del SDK: todo llega inyectado, así se prueba en Node.

import { ESCRIBEN } from "./herramientas.ts";
import { tokensDeEntrada, type Uso } from "./precios.ts";
import { ErrorApi, type Conversacion, type Imagen, type Respuesta, type ResultadoHerramienta } from "./tipos.ts";

export interface Topes {
  llamadas: number;
  escrituras: number;
  minutos: number;
  costoUsd: number;
}

export const TOPES_POR_DEFECTO: Topes = { llamadas: 60, escrituras: 150, minutos: 30, costoUsd: 2.5 };

export type Estado = "en_curso" | "terminado" | "fallido" | "detenido";

export interface Contadores {
  llamadas: number;
  escrituras: number;
  ms: number;
  costoUsd: number;
  tokensEntrada: number;
  tokensSalida: number;
}

export interface Evento {
  t: string;
  tipo: "nota" | "iniciada" | "completada" | "aviso" | "fin";
  texto: string;
}

export interface Bitacora {
  formato: 1;
  idEjecucion: string;
  url: string;
  estado: Estado;
  motivo: string;
  resumen: string;
  inicio: string;
  instruccion: string;
  contadores: Contadores;
  eventos: Evento[];
}

export interface Dependencias {
  conversacion: Conversacion;
  ejecutar(nombre: string, entrada: unknown): Promise<string>;
  leerLibro(): Promise<string>;
  guardar(b: Bitacora): Promise<void>;
  urlLibro(): string;
  ahora(): number;
  dormir(ms: number, senal: AbortSignal): Promise<void>;
  costo(uso: Uso, modelo: string): number;
  alCambio(b: Bitacora): void;
  /** Problemas de acomodo medidos en el libro (gráficas o ecuaciones que tapan celdas, etc.). Opcional. */
  revisarAcomodo?(): Promise<string[]>;
}

export const MAX_RONDAS_ACOMODO = 2;

export function mensajeAcomodo(problemas: string[]): string {
  return (
    "Revisión del acomodo (medida por el panel con las posiciones reales en la hoja):\n" +
    problemas.map((p) => `- ${p}`).join("\n") +
    "\nCorrige SOLO el acomodo, sin cambiar cálculos: mueve gráficas con editar_grafica (otra celda_ancla según la regla de ubicación); " +
    "ensancha columnas con «###» con dar_formato (autoajustar_columnas). Al acabar responde TERMINADO: con una línea de lo que corregiste."
  );
}

const ESPERAS_REINTENTO = [2000, 5000, 15000];
const MAX_EVENTOS = 400;

export function nuevaBitacora(url: string, instruccion: string, ahoraIso: string): Bitacora {
  return {
    formato: 1,
    idEjecucion: ahoraIso.replace(/[^0-9]/g, "").slice(0, 14),
    url,
    estado: "en_curso",
    motivo: "",
    resumen: "",
    inicio: ahoraIso,
    instruccion,
    contadores: { llamadas: 0, escrituras: 0, ms: 0, costoUsd: 0, tokensEntrada: 0, tokensSalida: 0 },
    eventos: [],
  };
}

export function extraerNota(texto: string, razonamiento: string): string | null {
  const m = /^\s*NOTA\s*:\s*(.+)$/im.exec(texto);
  if (m) return m[1].trim();
  // El resumen de razonamiento puede venir en inglés: solo se usa si no hay ningún texto.
  const resumen = (texto || razonamiento).replace(/\s+/g, " ").trim();
  if (!texto.trim() && resumen) return `(razonamiento) ${resumen.slice(0, 200)}`;
  return resumen ? resumen.slice(0, 300) : null;
}

/** Herramientas iniciadas sin «completada»: pudieron ocurrir o no. */
export function inciertas(b: Bitacora): string[] {
  const abiertas = new Map<string, string>();
  for (const e of b.eventos) {
    const id = /^\[(\w+)\]/.exec(e.texto)?.[1];
    if (!id) continue;
    if (e.tipo === "iniciada") abiertas.set(id, e.texto);
    if (e.tipo === "completada") abiertas.delete(id);
  }
  return [...abiertas.values()];
}

function resumirEntrada(nombre: string, entrada: unknown): string {
  const e = (entrada ?? {}) as Record<string, unknown>;
  if (nombre === "escribir_celdas") {
    const n = Array.isArray(e.celdas) ? (e.celdas as unknown[][]).flat().length : 0;
    return `${nombre} ${e.hoja}!${e.rango} (${n} celdas)`;
  }
  const partes = ["hoja", "rango", "nombre"].filter((k) => e[k] !== undefined).map((k) => String(e[k]));
  return `${nombre} ${partes.join(" ")}`.trim();
}

export class Orquestador {
  private control: AbortController | null = null;
  private pedidoDetener = false;
  private pedidoRepetir = false;
  private marca = 0;
  private rondasAcomodo = 0;
  private resumenPrincipal = "";
  private d: Dependencias;
  private topes: Topes;
  readonly b: Bitacora;

  constructor(d: Dependencias, topes: Topes, b: Bitacora) {
    this.d = d;
    this.topes = topes;
    this.b = b;
  }

  /** Botón Detener: corta la llamada en curso y no inicia más herramientas. */
  detener(): void {
    this.pedidoDetener = true;
    this.control?.abort();
  }

  /** El panel estuvo congelado (Excel en segundo plano): se repite la llamada en curso. */
  repetirLlamada(): void {
    if (!this.control) return;
    this.pedidoRepetir = true;
    this.control.abort();
  }

  private evento(tipo: Evento["tipo"], texto: string): void {
    this.b.eventos.push({ t: new Date(this.d.ahora()).toISOString(), tipo, texto });
    if (this.b.eventos.length > MAX_EVENTOS) this.b.eventos.splice(0, this.b.eventos.length - MAX_EVENTOS);
  }

  private medirTiempo(): void {
    const ahora = this.d.ahora();
    this.b.contadores.ms += ahora - this.marca;
    this.marca = ahora;
  }

  private async guardar(): Promise<void> {
    this.medirTiempo();
    this.d.alCambio(this.b);
    await this.d.guardar(this.b);
  }

  private topeAlcanzado(): string | null {
    const c = this.b.contadores;
    if (c.llamadas >= this.topes.llamadas) return "llamadas";
    if (c.escrituras >= this.topes.escrituras) return "escrituras";
    if (c.ms >= this.topes.minutos * 60_000) return "tiempo";
    if (c.costoUsd >= this.topes.costoUsd) return "costo";
    return null;
  }

  private async fin(estado: Estado, motivo: string, resumen = ""): Promise<Bitacora> {
    this.b.estado = estado;
    this.b.motivo = motivo;
    this.b.resumen = resumen;
    this.evento("fin", `${estado}: ${motivo}${resumen ? ` — ${resumen}` : ""}`);
    await this.guardar();
    return this.b;
  }

  private mensajeInicial(textoLibro: string, reanudar: boolean, imagenes: number): string {
    const partes = ["Trabaja sobre el libro de Excel abierto siguiendo tus instrucciones (regla de modo)."];
    if (this.b.instruccion.trim()) partes.push(`Instrucción adicional del dueño:\n${this.b.instruccion.trim()}`);
    if (imagenes) {
      partes.push(
        `El dueño adjuntó ${imagenes} imagen(es) del problema (arriba). Es el enunciado: antes de resolver, transcribe al libro el enunciado ` +
          "y todos los datos con sus unidades (si el libro ya los tiene, no los dupliques), y resuélvelo según tus instrucciones.",
      );
    }
    if (reanudar) {
      const lineas = this.b.eventos
        .filter((e) => e.tipo !== "fin")
        .slice(-80)
        .map((e) => `- [${e.tipo}] ${e.texto}`);
      partes.push(
        "La ejecución anterior se interrumpió. Continúa sin repetir lo hecho. Bitácora de lo ya hecho:\n" + lineas.join("\n"),
      );
      const dudosas = inciertas(this.b);
      if (dudosas.length) {
        partes.push("Herramientas INCIERTAS (empezaron y no se confirmó si terminaron; relee esos rangos antes de seguir):\n" + dudosas.map((x) => `- ${x}`).join("\n"));
      }
    }
    partes.push("Texto actual del libro:\n" + textoLibro);
    return partes.join("\n\n");
  }

  private async llamarConReintentos(): Promise<Respuesta> {
    let intento = 0;
    for (;;) {
      this.control = new AbortController();
      try {
        return await this.d.conversacion.llamar(this.control.signal);
      } catch (e) {
        const err = e instanceof ErrorApi ? e : new ErrorApi("otro", String(e));
        if (err.tipo === "cancelada" && this.pedidoRepetir && !this.pedidoDetener) {
          this.pedidoRepetir = false;
          this.evento("aviso", "El panel estuvo congelado; se repite la llamada a Claude.");
          continue;
        }
        if (err.tipo !== "red" || intento >= ESPERAS_REINTENTO.length || this.pedidoDetener) throw err;
        this.evento("aviso", `Error temporal (${err.message}); reintento en ${ESPERAS_REINTENTO[intento] / 1000} s.`);
        this.d.alCambio(this.b);
        await this.d.dormir(ESPERAS_REINTENTO[intento], this.control.signal).catch(() => undefined);
        if (this.pedidoDetener) throw new ErrorApi("cancelada", "detenido");
        intento++;
      } finally {
        this.control = null;
      }
    }
  }

  async ejecutar(reanudar = false, imagenes: Imagen[] = []): Promise<Bitacora> {
    this.marca = this.d.ahora();
    this.b.estado = "en_curso";
    this.b.motivo = "";
    this.evento("aviso", `${reanudar ? "Reanudación" : "Inicio de la ejecución"}${imagenes.length ? ` con ${imagenes.length} imagen(es) adjunta(s)` : ""}.`);
    await this.guardar();

    let textoLibro: string;
    try {
      textoLibro = await this.d.leerLibro();
    } catch (e) {
      return this.fin("fallido", `no se pudo leer el libro: ${(e as Error).message}`);
    }
    this.d.conversacion.iniciar(this.mensajeInicial(textoLibro, reanudar, imagenes.length), imagenes);

    let cortadasSeguidas = 0;
    let sinCierre = 0;
    for (;;) {
      if (this.pedidoDetener) return this.fin("detenido", "lo pediste con el botón Detener");
      const tope = this.topeAlcanzado();
      if (tope) return this.fin("detenido", `tope de ${tope}`);

      let r: Respuesta;
      try {
        r = await this.llamarConReintentos();
      } catch (e) {
        const err = e as ErrorApi;
        if (this.pedidoDetener || err.tipo === "cancelada") return this.fin("detenido", "lo pediste con el botón Detener");
        if (err.tipo === "red") return this.fin("detenido", `sin conexión con la API (${err.message}); pulsa Reanudar`);
        return this.fin("fallido", err.message);
      }

      const c = this.b.contadores;
      c.llamadas++;
      c.costoUsd += this.d.costo(r.uso, r.modelo);
      c.tokensEntrada += tokensDeEntrada(r.uso);
      c.tokensSalida += r.uso.output_tokens ?? 0;

      if (r.parada === "refusal") {
        return this.fin("fallido", `la API rechazó la tarea${r.categoriaRechazo ? ` (${r.categoriaRechazo})` : ""}`);
      }
      const nota = extraerNota(r.texto, r.razonamiento);
      if (nota) this.evento("nota", nota);

      if (r.parada === "max_tokens") {
        cortadasSeguidas++;
        if (cortadasSeguidas >= 2) return this.fin("fallido", "respuestas demasiado largas (cortadas dos veces)");
        const aviso = "Tu respuesta se cortó por largo y no se ejecutó nada de ella. Divide el trabajo en pasos más pequeños.";
        if (r.herramientas.length) this.d.conversacion.responder(r.herramientas.map((h) => ({ id: h.id, texto: aviso, error: true })));
        else this.d.conversacion.recordar(aviso);
        await this.guardar();
        continue;
      }
      cortadasSeguidas = 0;

      if (!r.herramientas.length) {
        const terminado = /TERMINADO\s*:\s*([\s\S]*)/i.exec(r.texto);
        if (terminado && this.d.revisarAcomodo && this.rondasAcomodo < MAX_RONDAS_ACOMODO && !this.topeAlcanzado()) {
          if (!this.rondasAcomodo) this.resumenPrincipal = terminado[1].trim();
          this.rondasAcomodo++;
          const problemas = await this.d.revisarAcomodo().catch((e) => {
            this.evento("aviso", `No se pudo revisar el acomodo: ${(e as Error).message}`);
            return [] as string[];
          });
          if (problemas.length) {
            this.evento("aviso", `Revisión del acomodo: ${problemas.length} problema(s). ${problemas.join(" ")}`.slice(0, 600));
            this.d.conversacion.recordar(mensajeAcomodo(problemas));
            await this.guardar();
            continue;
          }
          this.evento("aviso", "Revisión del acomodo: sin problemas.");
        }
        if (terminado) {
          const ultimo = terminado[1].trim();
          const resumen = this.resumenPrincipal
            ? `${this.resumenPrincipal}${ultimo && ultimo !== this.resumenPrincipal ? `\n\nAcomodo: ${ultimo}` : ""}`
            : ultimo;
          return this.fin("terminado", "trabajo hecho", resumen);
        }
        const fallido = /FALLIDO\s*:\s*([\s\S]*)/i.exec(r.texto);
        if (fallido) return this.fin("fallido", fallido[1].trim() || "Claude no pudo cumplirlo");
        sinCierre++;
        if (sinCierre >= 2) return this.fin("fallido", "Claude no cerró el trabajo");
        this.d.conversacion.recordar("Si ya terminaste, responde con TERMINADO: y el resumen (o FALLIDO: y el motivo). Si no, sigue con las herramientas.");
        await this.guardar();
        continue;
      }
      sinCierre = 0;

      const resultados: ResultadoHerramienta[] = [];
      let paro: { estado: Estado; motivo: string } | null = null;
      for (const h of r.herramientas) {
        if (!paro && this.pedidoDetener) paro = { estado: "detenido", motivo: "lo pediste con el botón Detener" };
        if (!paro && ESCRIBEN.has(h.nombre)) {
          const tope = this.topeAlcanzado();
          if (tope) paro = { estado: "detenido", motivo: `tope de ${tope}` };
        }
        if (!paro && this.d.urlLibro() !== this.b.url) paro = { estado: "detenido", motivo: "cambiaste de libro" };
        if (paro) {
          resultados.push({ id: h.id, texto: "No ejecutada: la ejecución se detuvo.", error: true });
          continue;
        }
        const resumen = resumirEntrada(h.nombre, h.entrada);
        this.evento("iniciada", `[${h.id.slice(-8)}] ${resumen}`);
        await this.guardar();
        try {
          const texto = await this.d.ejecutar(h.nombre, h.entrada);
          if (ESCRIBEN.has(h.nombre)) this.b.contadores.escrituras++;
          this.evento("completada", `[${h.id.slice(-8)}] ${resumen}: ${texto.split("\n", 1)[0].slice(0, 160)}`);
          resultados.push({ id: h.id, texto, error: false });
        } catch (e) {
          const msg = (e as Error).message ?? String(e);
          this.evento("completada", `[${h.id.slice(-8)}] ${resumen}: ERROR ${msg.slice(0, 160)}`);
          resultados.push({ id: h.id, texto: `Error: ${msg}`, error: true });
        }
        await this.guardar();
      }
      this.d.conversacion.responder(resultados);
      if (paro) return this.fin(paro.estado, paro.motivo);
    }
  }
}
