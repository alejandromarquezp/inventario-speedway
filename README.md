# Inventario Speedway

App web del inventario de Speedway. Los datos viven en la Google Sheet «Inventario Speedway»
(pestañas Productos y Movimientos). Cualquiera con el enlace de la app y la clave del equipo
puede consultar y registrar movimientos; no necesita cuenta de Google ni de Claude.

## Cómo funciona

- `index.html`: la app (productos, movimientos, fotos, exportar CSV).
- `config.js`: la URL del conector de Google (Apps Script).
- `apps-script/Code.gs`: el conector. Se pega dentro de la Google Sheet y es lo que lee y
  escribe en ella. La clave del equipo está ahí, no en este repositorio.
- `sheets/`: fotos de los 769 productos del inventario del 12/12/2026 (100 por archivo).
- Las fotos nuevas (de movimientos o de productos) se guardan en la carpeta de Drive
  «Inventario Speedway - fotos», compartidas como «cualquiera con el enlace puede ver».

## Instalar el conector (una vez)

1. Abre la Google Sheet > Extensiones > Apps Script.
2. Borra el contenido y pega `apps-script/Code.gs`.
3. Cambia `CLAVE_EQUIPO` por la clave del equipo. Guarda.
4. Elige la función `instalar` y pulsa Ejecutar. Acepta los permisos.
5. Implementar > Nueva implementación > Aplicación web.
   Ejecutar como: Yo. Quién tiene acceso: Cualquier persona. Implementar.
6. Copia la URL que termina en `/exec` y pégala en `config.js`.

Si cambias `Code.gs` más adelante: Implementar > Gestionar implementaciones > Editar >
Versión: Nueva versión. La URL no cambia.

## Publicar en GitHub Pages

Settings > Pages > Deploy from a branch > `main` / root. La app queda en
`https://<usuario>.github.io/<repositorio>/`.
