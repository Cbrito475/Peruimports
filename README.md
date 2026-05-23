# Peru ImportStore — Refactor multi-tienda

Esta entrega arregla los dos problemas que reportaste y deja el sistema más limpio, más seguro y con mejor estilo.

---

## 1. Los problemas que arreglé

### A. **Las celdas eran editables a pesar del código de protección**

**Causa real (en tu código original):**

En `VENTAS_onOpen.gs` el trigger `onEditBloquear` — que es lo que de verdad revierte ediciones manuales — **sólo se instalaba la primera vez** que configurabas la tienda, dentro del bloque `if (!nombre)`. Si ya habías configurado la tienda antes de añadir esa función, el trigger nunca quedó instalado. La protección de hoja por sí sola no detiene al dueño (sólo a otros editores), entonces el dueño podía editar todo libremente.

**Cómo lo arreglé:**

- Moví `asegurarTriggerOnEdit_()` y `protegerHojasSistemaYDiarias_()` al cuerpo del `onOpen` para que **se ejecuten en cada apertura del Sheet**. Son idempotentes — si ya existe el trigger, no crea otro.
- Mejoré `onEditBloquear` para que también maneje ediciones multi-celda (pegado / drag), que en el original fallaban porque `e.oldValue` viene `undefined`.
- Eliminé la definición duplicada de `protegerTodo` (en el original aparecía dos veces).
- Agregué un ítem de menú **"Reinstalar bloqueo"** que limpia triggers viejos y reinstala todo desde cero.
- Agregué **"Diagnóstico"** que te muestra si el trigger está instalado y cuántas hojas tienen protección.

**Qué tienes que hacer para que funcione en tu instalación actual:**

1. Pega el nuevo `VENTAS_onOpen.gs` en cada tienda y guarda.
2. Recarga el Sheet (cierra y vuelve a abrir).
3. En el menú **Peru ImportStore → Reinstalar bloqueo**, ejecuta una vez.
4. Verifica en **Peru ImportStore → Diagnóstico** que diga `Trigger bloqueo: OK`.

Una vez instalado, si alguien (incluido tú) edita una celda directamente en una hoja protegida, el cambio se revierte automáticamente y aparece un toast "Edición bloqueada".

---

### B. **No se podía ver el inventario de las otras tiendas desde el módulo Inventario de una tienda**

**Cómo lo resolví:**

Agregué una nueva pestaña **🌐 Otras Tiendas** en `INVENTARIO_Local.html` (la app de inventario de cada tienda). Tiene tres funciones:

1. **Búsqueda global** de un producto en TODAS las tiendas conectadas al Dashboard, mostrando dónde hay stock y a qué precio.
2. **Vista del inventario completo** de cualquier tienda — seleccionas una tienda del selector y ves su catálogo entero con stock y precios.
3. **Lista de tiendas conectadas** con un badge que identifica la tuya.

En el backend (`VENTAS_Code.gs`) agregué tres funciones nuevas:

- `getOtrasTiendasInventario()` — lee la lista de tiendas del Dashboard usando `DASHBOARD_ID`.
- `getInventarioDeTienda(sheetId)` — lee el inventario de una tienda específica (con validación de que esté registrada).
- `buscarProductoEnTodasLasTiendas(query)` — busca un producto en todas las tiendas y agrupa resultados.

**Requisito:** la tienda tiene que estar conectada al Dashboard. Si no lo está, la pestaña muestra un banner explicando cómo hacerlo (menú **Peru ImportStore → Conectar con Dashboard**, pegar el ID del libro DASHBOARD).

---

## 2. Otros bugs que encontré y arreglé

| # | Bug | Dónde estaba |
|---|---|---|
| 1 | `renderDash360` estaba **definida dos veces** en el Admin HTML (líneas 531 y 584). La segunda sobreescribía a la primera y usaba `d.fecha` — que no existe en el backend (devuelve `d.label`) → el label de fecha mostraba `undefined`. | `INVENTARIO_Admin_v2.html` |
| 2 | `verDetalleVentas` leía `document.getElementById('sel-fecha')` — ese ID no existe. Debía respetar el modo seleccionado (hoy / exacta / rango). | `INVENTARIO_Admin_v2.html` línea 648 |
| 3 | `protegerTodo` definida dos veces en `VENTAS_onOpen.gs` (líneas 46 y 155). | `VENTAS_onOpen.gs` |
| 4 | Las hojas `DD-Mmm` se ordenaban alfabéticamente, no por fecha real → `01-May` aparecía antes de `15-Abr`. | `VENTAS_Code.gs`, `INVENTARIO_Code_v2.gs` |
| 5 | `onEditBloquear` fallaba en pegado multi-celda porque `e.oldValue` es `undefined`. | `VENTAS_onOpen.gs` |
| 6 | `menuConectarDashboard` no validaba que el ID realmente fuera accesible — guardaba cualquier cadena. | `VENTAS_onOpen.gs` |
| 7 | `registrarVenta` no validaba que el vendedor venga (sólo en cliente). | `VENTAS_Code.gs` |
| 8 | `registrarAbono` y `actualizarEstado` usaban comparación directa con 0 — vulnerable a errores de flotantes. Ahora usan tolerancia `+ 0.001`. | `VENTAS_Code.gs` |
| 9 | `agregarProductoLocal` y `agregarProductoAStore` no validaban duplicados case-insensitive. Si tenías "iPhone" y agregabas "iphone", quedaban los dos. | ambos `Code.gs` |
| 10 | `agregarVendedor` en `INVENTARIO_Code_v2.gs` tenía firma `(sheetId, nombreTienda, nombre)` donde `nombreTienda` no se usaba — confuso. Lo dejé como alias hacia `agregarVendedorAStore(sheetId, nombre)`. | `INVENTARIO_Code_v2.gs` |
| 11 | Selector de fechas en el Admin sólo usaba las hojas de la **primera** tienda → si una tienda tenía días que otra no, no aparecían. Ahora se hace UNION de todas las tiendas con `getHojasDeTodasLasTiendas()`. | `INVENTARIO_Admin_v2.html` |

---

## 3. Validaciones nuevas

### Server-side (en los `.gs`)

- **Productos**: nombre obligatorio, mínimo 2 caracteres, sin duplicados (case-insensitive), precio venta > 0, precio costo ≥ 0, stock inicial ≥ 0.
- **Vendedores**: nombre obligatorio, mínimo 2 caracteres, sin duplicados activos.
- **Tiendas**: nombre y ID obligatorios, nombre mínimo 2 caracteres, sin duplicados por ID ni por nombre, validación de acceso real al Sheet antes de registrar.
- **Reabastecer**: cantidad > 0.
- **Actualizar precios**: al menos uno de los dos, precio venta > 0, precio costo ≥ 0.
- **Registrar venta**: vendedor presente, cliente presente, productos no vacíos, cantidades > 0, precios > 0, teléfono opcional pero con formato `/^[\d +\-()]{5,20}$/` si viene, abono ≥ 0 y ≤ total (con tolerancia de flotantes).
- **Abonos**: monto > 0, no mayor al saldo (con tolerancia).
- **Conectar Dashboard**: intenta abrir el Sheet realmente antes de guardar el ID.

### Cliente (en los HTML)

- Toda validación server-side se replica en cliente para mejor UX.
- En la app vendedor, validación de stock contra `data-stock` del option antes de enviar.
- Validación de teléfono en vivo con mensaje inline.
- `maxlength` en campos de texto.
- `escapeHtml` y `escapeJs` para evitar romper strings o problemas con caracteres especiales.

---

## 4. Estilos modernos

Sistema de design tokens nuevo, aplicado en los tres HTML:

```
Fuente:   Inter + JetBrains Mono
Bg:       #f5f7fb (más limpio, menos azul)
Cards:    sombras suaves de 2 capas, border-radius 14px
Tabs:     sticky, con underline animado mostaza
Inputs:   focus ring sutil 0 0 0 3px rgba(26,79,160,.15)
Botones:  hover con shadow + transform, estados claros
Empty:    icono + texto, no sólo texto
Tablas:   header gris suave, hover de fila
Toast:    abajo centrado, animación translateY
Mobile:   media queries en las tres apps
```

Mantuve la paleta de marca (navy `#0f2c5c`, accent `#f5a623`) pero refresqué los grises, sombras y bordes.

---

## 5. Cómo aplicar los cambios

### Para el libro **DASHBOARD central**:

1. Abre el editor de Apps Script del libro DASHBOARD.
2. Reemplaza el contenido de:
   - `INVENTARIO_Code_v2.gs` (puede llamarse `Code.gs` en tu proyecto)
   - `INVENTARIO_onOpen_v2.gs` (puede llamarse `onOpen.gs`)
   - `Admin.html` ← contenido de `INVENTARIO_Admin_v2.html`
3. Guarda todo (Ctrl+S en cada archivo).
4. Recarga el Sheet (cierra y vuelve a abrir).
5. Ejecuta menú **Peru ImportStore → Reinstalar bloqueo**.

### Para cada libro de **TIENDA** (uno por tienda):

1. Abre el editor de Apps Script del libro de la tienda.
2. Reemplaza el contenido de:
   - `VENTAS_Code.gs` (puede llamarse `Code.gs`)
   - `VENTAS_onOpen.gs` (puede llamarse `onOpen.gs`)
   - `Vendedor.html` ← contenido de `VENTAS_Vendedor.html`
   - `Inventario.html` ← contenido de `INVENTARIO_Local.html`
3. Guarda todo.
4. Recarga el Sheet.
5. Ejecuta menú **Peru ImportStore → Reinstalar bloqueo**.
6. Si la tienda aún no está conectada al Dashboard: menú **Peru ImportStore → Conectar con Dashboard** y pega el ID del libro DASHBOARD.
7. Verifica en **Peru ImportStore → Diagnóstico** que diga `Trigger bloqueo: OK`.

---

## 6. Cómo usar la nueva pestaña "Otras Tiendas"

1. Desde una tienda, abre **Peru ImportStore → Gestionar Inventario**.
2. Ve a la pestaña **🌐 Otras Tiendas**.
3. Para buscar un producto en todas las tiendas: escribe el nombre arriba y presiona "Buscar en todas". Verás dónde hay stock y a qué precio.
4. Para ver el inventario completo de una tienda específica: usa el selector "Ver inventario completo de una tienda" o haz clic en una tarjeta de tienda de la lista.

La tarjeta de tu propia tienda tiene el badge "ESTA TIENDA" y no es clicable (ya estás dentro).

---

## 7. Archivos entregados

```
INVENTARIO_Admin_v2.html       — Panel admin del Dashboard, bugs arreglados + estilo nuevo
INVENTARIO_Code_v2.gs          — Backend del Dashboard, validaciones + ordenamiento por fecha
INVENTARIO_Local.html          — Inventario por tienda, NUEVA pestaña "Otras Tiendas" + estilo nuevo
INVENTARIO_onOpen_v2.gs        — onOpen del Dashboard, protección + diagnóstico
VENTAS_Code.gs                 — Backend de cada tienda, validaciones + funciones cross-tienda
VENTAS_Vendedor.html           — App vendedor, estilo nuevo + validación de stock/teléfono
VENTAS_onOpen.gs               — onOpen por tienda, trigger ahora siempre se instala
README.md                      — este archivo
```
