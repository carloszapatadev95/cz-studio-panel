# CZ Studio — Panel Interno

Panel administrativo **interno** para gestionar los clientes de **CZ Studio**, un servicio de creación de catálogos digitales desplegados en GitHub Pages con **Google Sheets** como backend.

Todo el panel vive en un único archivo: [`index.html`](./index.html). No requiere Node, bundlers ni pasos de build: se abre directamente en el navegador.

---

## Qué hace

- **Cartera de clientes:** alta, edición y eliminación de registros en memoria/localStorage.
- **Calculadora de precios:** al elegir plan y extras, recalcula automáticamente `precio_total_usd` y `saldo_pendiente_usd`.
- **Control de cobros:** estado de pago (`Pendiente`, `50% Inicial`, `Pagado`) y estado de proyecto (`Por iniciar`, `En montaje`, `Revisión`, `Entregado`).
- **Acciones rápidas:** abrir WhatsApp (con mensaje prellenado), catálogo en GitHub Pages y Google Sheet del cliente.
- **KPIs y filtros:** clientes activos, facturado, por cobrar, distribución por plan, búsqueda y píldoras de filtro.
- **Sincronización:**
  - Lectura desde una URL CSV publicada de Google Sheets (`SHEET_CSV_URL`).
  - Escritura opcional vía Google Apps Script (`APPS_SCRIPT_URL`).
  - Modo **Datos Demo** cuando no hay URL o falla la carga.
  - Importación de CSV local o desde URL puntual.
  - Exportación de respaldo CSV.
- **Responsive:** tabla en desktop (≥ 1024px) y tarjetas en móvil (< 1024px), nunca ambas a la vez.

---

## Uso rápido

1. Abre `index.html` en el navegador (doble clic o siérvelo con cualquier servidor estático).
2. Si aún no configuras una hoja, verás **Datos Demo** con 5 clientes de ejemplo.
3. Para conectar tu hoja real, pulsa **Fuente** y pega la URL CSV publicada de Google Sheets.
4. Opcionalmente pega también `APPS_SCRIPT_URL` para guardar cambios en la nube.
5. Pulsa **Guardar y cargar** (o **Usar datos demo** para volver al modo local).

> Para que el `fetch` del CSV funcione sin problemas de CORS, publica la hoja como CSV accesible públicamente.

---

## Configuración de Google Sheets

### 1. Publicar como CSV

En la hoja: **Archivo → Compartir → Publicar en la web → formato CSV**. Copia la URL resultante y pégala en **SHEET_CSV_URL**.

### 2. Encabezados exactos (Fila 1)

Pega esta fila en la Fila 1 de tu hoja (el panel también tiene el botón **Copiar encabezados CSV** en *Planes & Modelos*):

```csv
id,negocio,rubro,cliente_contacto,whatsapp,id_plan,cant_productos,extras_ids,precio_total_usd,monto_pagado_usd,saldo_pendiente_usd,estado_pago,estado_proyecto,url_catalogo,url_sheet_cliente,fecha_inicio,fecha_entrega,notas
```

Si la columna F1 se llama `plan` en lugar de `id_plan`, el panel la acepta como alias automáticamente.

---

## Modelos de datos

### `planes` (catálogo base)

| `id_plan` | `nombre` | Límite | Precio base | Optimización de fotos |
|---|---|---:|---:|---|
| `starter_25` | Starter (25 prod) | 25 | $50 | No |
| `negocio_50` | Negocio (50 prod) | 50 | $85 | Sí |
| `pro_100` | Catálogo Pro (100 prod) | 100 | $130 | Sí |

### `extras` (add-ons)

| `id_extra` | Nombre | Precio |
|---|---|---:|
| `fotos_unidad` | Foto editada/IA por unidad | $1.50 |
| `fotos_25` | Paquete 25 fotos estudio/IA | $20 |
| `fotos_50` | Paquete 50 fotos estudio/IA | $35 |
| `mayor_detal` | Lógica Mayor / Detal o Combos dinámicos | $30 |
| `dominio_com` | Configuración de Dominio propio .com | $15 |

### `clientes` (columnas del CSV)

| Columna | Descripción |
|---|---|
| `id` | Identificador, ej. `CZ-001` |
| `negocio` | Nombre del negocio |
| `rubro` | Bodega, Repuestos, Minimarket, Licorería, Taller, Tienda, etc. |
| `cliente_contacto` | Nombre de quien compró |
| `whatsapp` | Solo dígitos, formato internacional, ej. `584121234567` |
| `id_plan` | `starter_25` / `negocio_50` / `pro_100` (alias: `plan`) |
| `cant_productos` | Productos cargados vs. límite del plan |
| `extras_ids` | IDs separados por coma, ej. `fotos_25,mayor_detal` |
| `precio_total_usd` | Base + extras (editable en el modal) |
| `monto_pagado_usd` | Monto abonado |
| `saldo_pendiente_usd` | Calculado: total − pagado |
| `estado_pago` | `Pendiente` / `50% Inicial` / `Pagado` |
| `estado_proyecto` | `Por iniciar` / `En montaje` / `Revisión` / `Entregado` |
| `url_catalogo` | URL en GitHub Pages del cliente |
| `url_sheet_cliente` | URL de la hoja de Google Sheets del cliente |
| `fecha_inicio` | `YYYY-MM-DD` |
| `fecha_entrega` | `YYYY-MM-DD` |
| `notas` | Detalles técnicos internos |

> Los estados_proyecto se normalizan al importar: `revision`, `REVISIÓN`, ` Revisión `, etc. se convierten en `Revisión`.

---

## Apps Script (opcional)

El panel envía un `POST` JSON con `Content-Type: text/plain;charset=utf-8` y `mode: 'no-cors'`. El `doPost` debe esperar estos payloads:

**Crear / actualizar:**
```json
{ "action": "upsert", "data": { "...": "registro completo de clientes" }, "token": "opcional" }
```

**Eliminar:**
```json
{ "action": "delete", "id": "CZ-001", "token": "opcional" }
```

### Token de escritura (opcional)

- En el panel (modal **Fuente**) puedes guardar un **Token de escritura**. Se guarda solo en ese navegador (`localStorage`) y se envía como `token` en el JSON del POST.
- En Apps Script, define la propiedad de script `CZ_WRITE_TOKEN` (Proyecto → Configuración ⚙ → Propiedades de secuencia de comandos) con el mismo valor.
- Si `CZ_WRITE_TOKEN` está configurada, `doPost` rechaza requests sin token o con token inválido. Si no está configurada, acepta escrituras sin token (modo compatible).

Ejemplo mínimo de `Code.gs`:

```javascript
function doPost(e) {
  const payload = JSON.parse(e.postData.contents);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('clientes');

  if (payload.action === 'delete') {
    const data = sheet.getDataRange().getValues();
    for (let i = data.length - 1; i > 0; i--) {
      if (String(data[i][0]) === String(payload.id)) sheet.deleteRow(i + 1);
    }
  } else if (payload.action === 'upsert') {
    const r = payload.data;
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const row = headers.map(h => r[h] != null ? r[h] : '');
    const data = sheet.getDataRange().getValues();
    let found = 0;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(r.id)) found = i + 1;
    }
    if (found) sheet.getRange(found, 1, 1, row.length).setValues([row]);
    else sheet.appendRow(row);
  }

  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}
```

Publica el script como *Web app* con acceso para "Cualquier persona" y pega la URL en **APPS_SCRIPT_URL**.

---

## Comportamiento de carga de datos

| Situación | Resultado |
|---|---|
| Sin `SHEET_CSV_URL` | Modo Datos Demo (5 registros de ejemplo). |
| CSV con registros | Estado **Live CSV**, se muestran esos registros. |
| CSV conectado con solo encabezados | Estado **Live CSV**, 0 clientes (no se muestra error rojo). |
| Fetch falla (red/HTTP) | Intenta conservar datos previos; si no hay, usa Datos Demo y marca error. |
| Importación local / URL puntual | Reemplaza la vista actual, no guarda la URL como fuente permanente. |

Los cambios locales se guardan en `localStorage` (`czstudio_clientes_cache`, `czstudio_sheet_csv_url`, `czstudio_apps_script_url`).

---

## Diseño

- Fondo `#161A1D` (grafito), tarjetas `#2A3035` (pizarra), acento `#F5A623` (ámbar), texto `#F8FAFC`.
- Tipografías: **Akshar** (títulos/KPIs) e **Inter** (cuerpo y tablas), cargadas desde Google Fonts.
- Tailwind CSS vía CDN + JavaScript vanilla. Sin dependencias de build.

---

## Estructura

```
.
├── index.html   # Panel completo (HTML + Tailwind CDN + CSS + JS vanilla)
└── README.md    # Esta documentación
```
