# Libro Azul Taller · 2026-2027

Sitio web con tres pantallas:

- **Portada** (`index.html`)
- **Libro Azul** (`libro-azul.html`): las mismas tablas, columnas y nombres del Libro Azul del Excel, con filtros de Clase de coste, Categoria, Centro de coste, Coordinador/Jefe y Período.
- **Seguimiento** (`seguimiento.html`): R - F por Rubro Libro Azul (general) y por Centro de coste / Clase de coste (detalle). Positivo en rojo = sobregiro; negativo en verde = ahorro. Cada sobregiro se comenta en línea.

## Cómo se actualiza (automático)

1. En **Libro Azul.xlsm** › hoja Configuracion › botón **Actualizar base**.
2. La macro lee el Excel pesado, rehace la hoja Base y **publica sola** en este repositorio `data/base.csv`, `data/filtros.json` (filtros actuales del Libro Azul) y `data/meta.json` (corte y fecha).
3. Las páginas abiertas detectan los datos nuevos en máximo 2 minutos y se recargan solas.

Los comentarios se guardan en `data/comentarios.csv`. En Libro Azul.xlsm la hoja **Comentarios** los lee al abrir y cada 5 minutos.

## Configuración (una vez)

- Libro Azul.xlsm › Configuracion: **B13** = `usuario/repositorio`, **B14** = token de GitHub.
- GitHub › Settings › Pages › Deploy from a branch › `main` / root.
- Quienes comentan: Settings › Collaborators › Add people. Cada uno crea un token (Settings › Developer settings › Fine-grained tokens › este repositorio › *Contents: Read and write*) y lo registra en Seguimiento › **Mi usuario**.

> El repositorio es público: cualquiera con el enlace ve montos y comentarios.
