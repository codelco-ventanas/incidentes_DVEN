# Incidentes DVEN · Seguimiento de investigaciones y medidas correctivas

Página de la Dirección de Seguridad y Salud Ocupacional, División Ventanas. Reemplaza al Excel `Incidentes_DVEN_2026.xlsx`.
Es una página estática publicada en GitHub Pages; los datos se guardan en Supabase.

**Dirección:** https://codelco-ventanas.github.io/incidentes_DVEN/

## Acceso
- Se entra con el usuario y la clave del MUP, la misma cuenta del Reporte de Incidentes. Quien ya ingresó en uno de esos sitios entra directo.
- Solo entran las personas autorizadas (tabla `sso_acceso`), las mismas en Registro de Empresas. La base lo valida en cada operación: sin una cuenta autorizada no se puede leer ni cambiar nada.
- El nombre que queda en cada cambio es el de la cuenta conectada.
- Para dar o quitar acceso, ver `supabase.sql`.

## Qué se puede hacer
- **Inicio:** últimos eventos, cumplimiento por Dirección, medidas vencidas, fichas incompletas y verificaciones pendientes.
- **Lista de eventos:** búsqueda, filtros y orden por columna, con la columna CTP / STP / Incidente operacional.
- **Ficha de cada evento (Flash):** se edita todo lo que se completa a mano. Lo automático (plazo máximo del informe, situación del plazo de cada medida, resumen y estado de la ficha) se calcula solo.
- **Eventos nuevos:** no se agregan a mano; llegan solos desde el Informe Flash al aprobarse.
- **Panel de indicadores** y **Verificación de adherencia y calidad**, con filtros.
- **Últimas modificaciones:** quién cambió qué y cuándo.
- **Descargar Excel:** baja el mismo libro del equipo (`plantilla_incidentes.xlsx`: portada Eventos, Panel, fichas Flash, gráficos y fórmulas) con los datos de la página escritos en cada ficha. Excel lo recalcula al abrirlo. La plantilla no contiene datos; se arma con `herramientas/build_template.py` y `herramientas/postproceso.py` a partir del Excel del equipo.

Si dos personas editan el mismo evento a la vez, la página avisa antes de sobrescribir.

## Archivos
- `index.html`: estructura y estilos (mismo diseño del Mapa Único de Procesos DVEN).
- `app.js`: lógica de la página y listas (Direcciones, asesores, tipos de incidente, feriados).
- `supabase.sql`: referencia de la base de datos.
