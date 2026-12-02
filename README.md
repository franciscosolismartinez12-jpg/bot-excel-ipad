# Bot Excel iPad

Complemento de Excel (panel lateral) de uso personal. Fase actual: **F0, prueba de plataforma**.

- `src/`: código TypeScript del panel.
- `public/`: plantilla HTML, estilos e íconos.
- `docs/`: versión compilada que publica GitHub Pages (`npm run build`).
- `manifest.xml`: manifiesto de solo complemento que se instala en el iPad.

Este repositorio no contiene claves ni datos personales: la clave de la API se escribe en el panel y vive solo en el dispositivo.

Compilar: `npm ci` y luego `npm run check`.
