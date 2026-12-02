// Consola interna: la única forma de ver errores en el iPad sin una Mac.
// Nunca muestra la clave: cualquier texto con forma de clave se tapa.

export type Nivel = "info" | "aviso" | "error";

const lineas: { hora: string; nivel: Nivel; texto: string }[] = [];
let caja: HTMLElement | null = null;
let area: HTMLTextAreaElement | null = null;
const MAX_LINEAS = 500;

const PATRON_CLAVE = /sk-ant-[A-Za-z0-9_\-]{6,}/g;

export function taparClave(texto: string): string {
  return texto.replace(PATRON_CLAVE, "[CLAVE OCULTA]");
}

function hora(): string {
  const d = new Date();
  const dosDigitos = (n: number) => String(n).padStart(2, "0");
  return `${dosDigitos(d.getHours())}:${dosDigitos(d.getMinutes())}:${dosDigitos(d.getSeconds())}.${String(d.getMilliseconds()).padStart(3, "0")}`;
}

function aTexto(valor: unknown): string {
  if (valor instanceof Error) return `${valor.name}: ${valor.message}`;
  if (typeof valor === "string") return valor;
  try {
    return JSON.stringify(valor);
  } catch {
    return String(valor);
  }
}

export function anotar(nivel: Nivel, ...partes: unknown[]): void {
  const texto = taparClave(partes.map(aTexto).join(" "));
  lineas.push({ hora: hora(), nivel, texto });
  if (lineas.length > MAX_LINEAS) lineas.shift();
  pintar();
}

export const info = (...p: unknown[]) => anotar("info", ...p);
export const aviso = (...p: unknown[]) => anotar("aviso", ...p);
export const error = (...p: unknown[]) => anotar("error", ...p);

export function textoCompleto(): string {
  return lineas.map((l) => `${l.hora} ${l.nivel.toUpperCase().padEnd(5)} ${l.texto}`).join("\n");
}

export function limpiar(): void {
  lineas.length = 0;
  pintar();
}

function pintar(): void {
  if (area) area.value = textoCompleto();
  if (!caja) return;
  caja.replaceChildren(
    ...lineas.slice(-200).map((l) => {
      const div = document.createElement("div");
      div.className = l.nivel;
      div.textContent = `${l.hora} ${l.texto}`;
      return div;
    }),
  );
  caja.scrollTop = caja.scrollHeight;
}

export function conectar(elementoCaja: HTMLElement, elementoArea: HTMLTextAreaElement): void {
  caja = elementoCaja;
  area = elementoArea;
  pintar();
}

/** Se llama antes que cualquier otra cosa: captura errores, promesas y violaciones de la CSP. */
export function instalarCapturas(): void {
  window.addEventListener("error", (e) => {
    anotar("error", `Error de script: ${e.message} (${e.filename || "?"}:${e.lineno || "?"})`);
  });
  window.addEventListener("unhandledrejection", (e) => {
    anotar("error", "Promesa rechazada sin atender:", e.reason);
  });
  document.addEventListener("securitypolicyviolation", (e) => {
    anotar("error", `CSP bloqueó ${e.blockedURI || "(en línea)"} por la regla ${e.violatedDirective}`);
  });
}

/** Copia al portapapeles; si el iPad no lo permite, deja el texto seleccionado para copiarlo a mano. */
export async function copiar(): Promise<void> {
  const texto = textoCompleto();
  try {
    await navigator.clipboard.writeText(texto);
    info("Consola copiada al portapapeles.");
    return;
  } catch (e) {
    aviso("navigator.clipboard no funcionó:", e);
  }
  if (area) {
    area.value = texto;
    area.focus();
    area.select();
    area.setSelectionRange(0, texto.length);
    const ok = document.execCommand("copy");
    info(ok ? "Consola copiada (método alterno)." : "No se pudo copiar solo: el texto quedó seleccionado en el cuadro; usa Copiar del menú.");
  }
}
