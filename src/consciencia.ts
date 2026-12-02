// Conversación con Claude por la API (SDK oficial, llamadas directas desde el panel).

import Anthropic from "@anthropic-ai/sdk";
import { definiciones } from "./herramientas.ts";
import { promptDeSistema, type Paquete } from "./paquete.ts";
import { ErrorApi, type Conversacion, type Imagen, type Respuesta, type ResultadoHerramienta } from "./tipos.ts";

export const MODELO = "claude-opus-5-5";
const BETA_RESPALDO = "server-side-fallback-2026-07-01";
const MAX_TOKENS = 64_000;

export type Esfuerzo = "low" | "medium" | "high";

export class ConscienciaClaude implements Conversacion {
  private cliente: Anthropic;
  private mensajes: Anthropic.Beta.BetaMessageParam[] = [];
  private sistema: string;
  private herramientas: ReturnType<typeof definiciones>;
  private respaldo = true;
  private esfuerzo: Esfuerzo;
  private anotar: (texto: string) => void;

  constructor(clave: string, paquete: Paquete, esfuerzo: Esfuerzo, anotar: (texto: string) => void = () => {}) {
    this.esfuerzo = esfuerzo;
    this.anotar = anotar;
    this.cliente = new Anthropic({
      apiKey: clave,
      dangerouslyAllowBrowser: true, // riesgo aceptado: la clave es del usuario y vive solo en su iPad
      maxRetries: 0, // los reintentos los hace el orquestador, para poder detenerlos
      timeout: 10 * 60_000,
    });
    this.sistema = promptDeSistema(paquete);
    this.herramientas = definiciones(paquete);
  }

  iniciar(textoInicial: string, imagenes: Imagen[] = []): void {
    this.mensajes = [
      {
        role: "user",
        content: [
          ...imagenes.map((im) => ({
            type: "image" as const,
            source: { type: "base64" as const, media_type: im.tipo, data: im.datos },
          })),
          { type: "text" as const, text: textoInicial },
        ],
      },
    ];
  }

  responder(resultados: ResultadoHerramienta[]): void {
    this.mensajes.push({
      role: "user",
      content: resultados.map((r) => ({
        type: "tool_result" as const,
        tool_use_id: r.id,
        content: [{ type: "text" as const, text: r.texto || "(sin texto)" }],
        is_error: r.error || undefined,
      })),
    });
  }

  recordar(texto: string, imagenes: Imagen[] = []): void {
    this.mensajes.push({
      role: "user",
      content: [
        ...imagenes.map((im) => ({
          type: "image" as const,
          source: { type: "base64" as const, media_type: im.tipo, data: im.datos },
        })),
        { type: "text" as const, text: texto },
      ],
    });
  }

  private parametros() {
    return {
      model: MODELO,
      max_tokens: MAX_TOKENS,
      system: this.sistema,
      tools: this.herramientas as unknown as Anthropic.Beta.BetaToolUnion[],
      messages: this.mensajes,
      cache_control: { type: "ephemeral" as const },
      thinking: { type: "adaptive" as const, display: "summarized" as const },
      output_config: { effort: this.esfuerzo },
    };
  }

  async llamar(senal: AbortSignal): Promise<Respuesta> {
    let mensaje: Anthropic.Beta.BetaMessage;
    try {
      mensaje = await this.crear(senal);
    } catch (e) {
      // Solo se renuncia al respaldo si el rechazo es por el respaldo mismo, no por otra causa.
      if (this.respaldo && e instanceof Anthropic.BadRequestError && /fallback/i.test(e.message)) {
        this.respaldo = false;
        this.anotar(`La API no aceptó el respaldo ante rechazos (${e.message}); se sigue sin él.`);
        try {
          mensaje = await this.crear(senal);
        } catch (e2) {
          throw traducir(e2, senal);
        }
      } else {
        throw traducir(e, senal);
      }
    }
    // Se guarda tal cual: los bloques de razonamiento deben volver sin cambios.
    this.mensajes.push({ role: "assistant", content: mensaje.content as Anthropic.Beta.BetaContentBlockParam[] });

    const textos: string[] = [];
    const razonamientos: string[] = [];
    const herramientas: Respuesta["herramientas"] = [];
    for (const b of mensaje.content) {
      if (b.type === "text") textos.push(b.text);
      else if (b.type === "thinking" && b.thinking) razonamientos.push(b.thinking);
      else if (b.type === "tool_use") herramientas.push({ id: b.id, nombre: b.name, entrada: b.input });
      else if ((b.type as string) === "fallback") this.anotar("Un modelo de respaldo continuó tras un rechazo.");
    }
    const detalles = (mensaje as unknown as { stop_details?: { category?: string | null } | null }).stop_details;
    return {
      herramientas,
      texto: textos.join("\n").trim(),
      razonamiento: razonamientos.join("\n"),
      parada: mensaje.stop_reason ?? "end_turn",
      modelo: mensaje.model,
      uso: mensaje.usage,
      categoriaRechazo: detalles?.category ?? null,
    };
  }

  private async crear(senal: AbortSignal): Promise<Anthropic.Beta.BetaMessage> {
    const base = this.parametros();
    const params = this.respaldo
      ? { ...base, betas: [BETA_RESPALDO], fallbacks: "default" as const }
      : base;
    const flujo = this.cliente.beta.messages.stream(params as Anthropic.Beta.MessageCreateParamsStreaming, { signal: senal });
    return flujo.finalMessage();
  }
}

function traducir(e: unknown, senal: AbortSignal): ErrorApi {
  if (e instanceof ErrorApi) return e;
  if (senal.aborted || e instanceof Anthropic.APIUserAbortError) return new ErrorApi("cancelada", "llamada cancelada");
  if (e instanceof Anthropic.AuthenticationError) return new ErrorApi("clave", "la clave de la API no es válida");
  if (e instanceof Anthropic.PermissionDeniedError) return new ErrorApi("clave", "la clave no tiene permiso para este modelo");
  if (e instanceof Anthropic.RateLimitError) return new ErrorApi("red", "límite de uso de la API (429)");
  if (e instanceof Anthropic.InternalServerError) return new ErrorApi("red", `error del servidor de la API (${e.status})`);
  if (e instanceof Anthropic.APIConnectionError) return new ErrorApi("red", "sin conexión con la API");
  if (e instanceof Anthropic.BadRequestError) return new ErrorApi("rechazada", `la API rechazó la petición: ${e.message}`);
  if (e instanceof Anthropic.APIError) return new ErrorApi("otro", `error de la API (${e.status}): ${e.message}`);
  return new ErrorApi("otro", e instanceof Error ? e.message : String(e));
}
