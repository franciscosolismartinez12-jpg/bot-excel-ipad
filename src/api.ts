// Llamada mínima a Claude en flujo, cancelable. Sirve para probar en el iPad:
// llamadas directas desde el panel, la política de seguridad y la cancelación.

import Anthropic from "@anthropic-ai/sdk";
import { error, info } from "./consola";

const MODELO = "claude-opus-5-5";
let control: AbortController | null = null;

export function cancelar(): void {
  if (control) {
    control.abort();
    info("Cancelación pedida.");
  }
}

export async function probarLlamada(clave: string, alTexto: (texto: string) => void): Promise<void> {
  const cliente = new Anthropic({
    apiKey: clave,
    dangerouslyAllowBrowser: true, // riesgo aceptado: la clave es del usuario y vive solo en su iPad
    maxRetries: 0,
    timeout: 120_000,
  });
  control = new AbortController();
  const inicio = performance.now();
  let primerTexto: number | null = null;
  info(`Llamando a ${MODELO} en flujo…`);
  try {
    const flujo = cliente.messages.stream(
      {
        model: MODELO,
        max_tokens: 2000,
        output_config: { effort: "low" },
        messages: [
          {
            role: "user",
            content: "Escribe los números del 1 al 60 en palabras, en español, uno por línea, sin nada más.",
          },
        ],
      },
      { signal: control.signal },
    );
    flujo.on("text", (texto) => {
      if (primerTexto === null) {
        primerTexto = performance.now();
        info(`Primer texto a los ${((primerTexto - inicio) / 1000).toFixed(1)} s (el flujo funciona).`);
      }
      alTexto(texto);
    });
    const mensaje = await flujo.finalMessage();
    const u = mensaje.usage;
    info(
      `Llamada completa en ${((performance.now() - inicio) / 1000).toFixed(1)} s. ` +
        `Modelo: ${mensaje.model}. Parada: ${mensaje.stop_reason}. ` +
        `Tokens entrada ${u.input_tokens}, salida ${u.output_tokens}.`,
    );
  } catch (e) {
    if (e instanceof Anthropic.APIUserAbortError || control.signal.aborted) {
      info(`Llamada cancelada a los ${((performance.now() - inicio) / 1000).toFixed(1)} s (la cancelación funciona).`);
    } else if (e instanceof Anthropic.AuthenticationError) {
      error("La clave no es válida (401).");
    } else if (e instanceof Anthropic.APIConnectionError) {
      error("Sin conexión con la API (¿internet o política de seguridad?):", e);
    } else if (e instanceof Anthropic.APIError) {
      error(`La API respondió ${e.status}:`, e.message);
    } else {
      error("Fallo inesperado en la llamada:", e);
    }
  } finally {
    control = null;
  }
}
