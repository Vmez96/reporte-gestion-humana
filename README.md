# Reporte centralizado de Gestión Humana

Libro de **Google Sheets con Apps Script** que reúne en un solo lugar los registros de varias hojas de Gestión Humana (permisos, novedades de nómina, bitácora, ingresos y otros) y genera vistas por módulo y un dashboard filtrado por fechas.

## Problema

Cada proceso de Gestión Humana tenía su propia hoja. Para un informe semanal o mensual había que abrir cada archivo, filtrar por fechas y copiar los datos a mano.

## Qué hice

- **Conexión configurable:** una hoja `CONFIG` define el origen de cada módulo (ID, rango, columna de fecha y filas de encabezado). El script escribe las fórmulas `QUERY(IMPORTRANGE(...))` filtradas por el rango de fechas de `PARAMETROS`.
- **Vistas por módulo** (`RES_*`) con columnas seleccionadas y formato.
- **Dashboard** con conteos por módulo y tarjetas de resumen.
- **Modo coordinador y modo administrador** para mostrar u ocultar hojas técnicas.
- **Diagnóstico de conexiones** y espera con reintentos mientras `IMPORTRANGE` carga.
- **Novedades de nómina:** trigger de formulario que normaliza fechas y migración de fechas históricas.
- **Corrección en esta versión pública:** los valores de `CONFIG` se validan (ID, rango, columna y filas) antes de armar la fórmula, para evitar fórmulas inyectadas desde la hoja.

## Resultado

- El informe de un periodo se genera desde el menú, sin abrir cada hoja de origen.
- Agregar un módulo nuevo es agregar una fila en `CONFIG` y una entrada en `MODULE_REGISTRY`.

## Estructura

| Archivo | Rol |
|---|---|
| `src/Código.js` | Configuración, importación, vistas, dashboard, modos y diagnóstico |
| `src/novedades_fechas.js` | Trigger y migración de fechas de novedades de nómina |

## Configuración

1. Crea el libro central y ejecuta **Configuracion Inicial** desde el menú.
2. En `CONFIG`, registra cada hoja de origen: ID, rango (por ejemplo `'Respuestas'!A:Z`), hoja destino, columna de fecha y filas de encabezado.
3. Concede el acceso de `IMPORTRANGE` la primera vez y usa **Diagnosticar Conexiones**.
4. Define el rango de fechas en `PARAMETROS` y ejecuta **Generar Reporte Completo**.

Notas:

- El modo coordinador solo oculta hojas. No es un control de acceso: los permisos reales se manejan al compartir el libro.
- El repositorio no incluye datos ni IDs reales.

## Tecnologías

Google Apps Script · Google Sheets (`QUERY`, `IMPORTRANGE`) · Forms · clasp

Autor: [Victor Manuel Meza León](https://www.vm3z.com). Software propietario; ver [LICENSE](LICENSE).
