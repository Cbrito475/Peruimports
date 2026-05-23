# Manual de Administrador — Dashboard
## Peru ImportStore



URL INVENTARIO: 

---

## Arquitectura del sistema

```
DASHBOARD (Google Sheets + Apps Script)
  ├── Hoja TIENDAS       → lista de tiendas registradas
  ├── Hoja VENDEDORES    → vendedores por tienda
  ├── Hoja PRODUCTOS     → catálogo global compartido
  ├── Hojas DD-Mmm       → ventas diarias (ej: 21-May)
  ├── Hoja ABONOS        → registro de pagos
  └── Hoja CONFIG        → configuración general

Por cada tienda existe un archivo separado:
  VENTAS_NombreTienda (Google Sheets + Apps Script)
    └── El script se conecta al Dashboard via DASHBOARD_ID
```

Todos los datos (ventas, stock, abonos) viven en el **Dashboard central**. Los archivos de cada tienda son el punto de acceso de los vendedores.

---

## Configuración inicial (una sola vez)

### 1. Crear el Dashboard

1. Crea un Google Sheet en tu Drive — este será el Dashboard
2. Ve a **Extensiones → Apps Script**
3. Pega el contenido de `INVENTARIO_Code_v3.gs` (reemplaza todo)
4. Crea un nuevo archivo HTML en el editor y pega `INVENTARIO_Admin_v2.html`
5. Renombra ese archivo HTML como `Admin` (sin extensión)
6. Haz clic en **Implementar → Nueva implementación**
   - Tipo: **Aplicación web**
   - Ejecutar como: **Yo**
   - Acceso: **Cualquier persona con cuenta de Google**
7. Copia la URL del Dashboard — la usarás para acceder al panel

### 2. Registrar la primera tienda

Desde el Dashboard → pestaña **Tiendas** → formulario **Registrar Tienda**:
1. Escribe el nombre de la tienda
2. Haz clic en **Registrar Tienda**
3. El sistema crea automáticamente un archivo `VENTAS_NombreTienda` en tu Drive
4. Aparece un enlace **Abrir Sheet VENTAS** — ábrelo en otra pestaña

### 3. Instalar el script de ventas en cada tienda

Repite estos pasos para cada tienda creada:

1. Abre el archivo `VENTAS_NombreTienda` que se creó
2. Ve a **Extensiones → Apps Script**
3. Pega el contenido de `VENTAS_Code_v3.gs` (reemplaza todo)
4. Crea un nuevo archivo HTML → nómbralo `Vendedor` → pega `VENTAS_Vendedor.html`
5. Ve a **Configuración del proyecto** (ícono de engranaje) → **Propiedades del script**
6. Agrega la propiedad:
   - **Nombre:** `DASHBOARD_ID`
   - **Valor:** el ID del Dashboard (lo ves en el banner de la pestaña Tiendas)
7. Guarda
8. Haz clic en **Implementar → Nueva implementación**
   - Tipo: **Aplicación web**
   - Ejecutar como: **Yo**
   - Acceso: **Cualquier persona**
9. Copia la URL de la Web App
10. Regresa al Dashboard → pestaña **Tiendas** → en la fila de esa tienda pega la URL → **Guardar**

> El campo **DASHBOARD_ID** lo puedes copiar directamente desde el banner de instrucciones en la pestaña Tiendas del Dashboard.

---

## Pestaña: Dashboard 360

Vista general de todas las tiendas en tiempo real.

- **Filtro de fecha:** por defecto muestra el día de hoy; puedes cambiar el rango
- **Tarjeta por tienda:** muestra ventas totales, saldo pendiente, ventas pagadas, alertas de stock y top productos
- **Stock en alerta:** productos con 5 unidades o menos (inventario global)

---

## Pestaña: Tiendas

### Registrar una nueva tienda

1. Escribe el nombre en el campo **Nombre de la tienda**
2. Haz clic en **Registrar Tienda**
3. Se crea el archivo VENTAS automáticamente en tu Drive
4. Sigue los pasos de la sección "Instalar el script de ventas"

### Gestionar tiendas existentes

Cada tienda en la lista muestra:
- **Abrir Sheet VENTAS** — enlace directo al archivo de esa tienda
- **URL App** — campo para pegar y guardar la URL de la Web App del vendedor
- Botones **Guardar** y **Copiar** para la URL

### Cómo encontrar el Dashboard ID

Está visible en el banner de instrucciones de la pestaña Tiendas. Haz clic en **Copiar ID** para copiarlo al portapapeles.

---

## Pestaña: Vendedores

### Agregar un vendedor

1. Selecciona la tienda en el desplegable
2. Escribe el nombre del vendedor
3. Escribe su correo (opcional, solo para referencia)
4. Haz clic en **Agregar**

### Desactivar un vendedor

Haz clic en **Quitar** junto al vendedor. El vendedor queda inactivo y ya no aparece en la app de ventas.

> Los vendedores se listan en la app de ventas según la tienda. Asegúrate de asignarlos a la tienda correcta.

---

## Pestaña: Inventario

El inventario es **global** — todos los productos son compartidos por todas las tiendas. El stock se descuenta automáticamente cuando se registra una venta.

### Agregar un producto

1. Llena: Nombre, Categoría (opcional), Precio Costo, Precio Venta, Stock Inicial
2. Haz clic en **Agregar Producto**

### Actualizar precios

1. Selecciona el producto en el desplegable
2. Ingresa el nuevo precio de costo y/o venta
3. Haz clic en **Actualizar**

### Ver el inventario

La tabla muestra: ID, Nombre, Categoría, Precios, Stock Inicial, Reingresos, Vendido, **Stock Disponible**

Stock Disponible = Stock Inicial + Reingresos − Vendido

---

## Pestaña: Reabastecer

Cuando llega mercadería nueva:

1. Selecciona el producto
2. Ingresa la cantidad que ingresó
3. Haz clic en **Reabastecer**

El stock disponible se actualiza de inmediato.

---

## Pestaña: Reporte Ventas

Genera un reporte por vendedor en un rango de fechas.

1. Selecciona el rango de fechas (o deja vacío para hoy)
2. Filtra por tienda o selecciona **Todas**
3. Haz clic en **Generar Reporte**
4. Se crea una hoja en el Dashboard con totales por tienda y vendedor
5. Puedes abrirla o descargarla en Excel

---

## Pestaña: Cobros Pendientes

Lista de todas las ventas con saldo por cobrar.

1. Filtra por tienda y/o rango de fechas
2. Haz clic en **Generar**
3. La hoja resultante ordena por **días pendientes** (rojo si supera 30 días)

---

## Pestaña: Reporte Envíos

Lista consolidada de pedidos para despacho.

1. Filtra por tienda y/o fecha
2. Haz clic en **Generar Reporte de Envíos**
3. Cada fila representa un pedido completo con todos sus productos en una sola celda

---

## Datos en Google Sheets (estructura)

### Hoja TIENDAS
| Col | Contenido |
|-----|-----------|
| A | TiendaID (T001, T002...) |
| B | Nombre Tienda |
| C | VentasSheetID (ID del archivo VENTAS) |
| D | VendorAppURL (URL de la Web App del vendedor) |
| E | Fecha de registro |

### Hoja VENDEDORES
| Col | Contenido |
|-----|-----------|
| A | TiendaID |
| B | ID Vendedor (V0001...) |
| C | Nombre |
| D | Activo (TRUE/FALSE) |
| E | Correo |

### Hojas DD-Mmm (ventas diarias, ej: 21-May)
Cada venta registra 19 columnas: TiendaID, IDVenta, Fecha, Hora, Vendedor, Cliente, DNI, Teléfono, Departamento, Tipo Entrega, Info Adicional, Producto, Cantidad, Precio Unit., Total, Abono Pagado, Saldo Pendiente, Nro. Operación, Estado.

---

## Actualizar el script (nuevas versiones)

Cuando recibas una nueva versión del código:

1. Abre el archivo de script correspondiente (Dashboard o tienda)
2. Reemplaza el contenido del archivo .gs
3. Si es el HTML, reemplaza también el .html
4. Ve a **Implementar → Administrar implementaciones → Editar**
5. Cambia la versión a **Nueva versión** → Guardar

> Si cambias código que usa nuevos permisos de Google, el sistema puede pedir reautorización. Para forzarla: ejecuta manualmente cualquier función desde el editor y acepta los permisos.

---

## Resolución de problemas

**Error: "Esta hoja no está registrada como tienda"**
El archivo VENTAS no tiene su ID registrado en la hoja TIENDAS del Dashboard. Ve a Tiendas en el Dashboard y verifica que el VentasSheetID de esa tienda coincida con el ID del archivo.

**Error: "No se puede abrir el Dashboard"**
La propiedad `DASHBOARD_ID` del script VENTAS está vacía o incorrecta. Verifica en **Configuración del proyecto → Propiedades del script**.

**Los vendedores no aparecen en el desplegable de la app**
Verifica que estén registrados en la pestaña Vendedores del Dashboard y que estén activos (no desactivados).

**El stock no se descuenta al vender**
Verifica que el nombre del producto en la venta coincida exactamente con el nombre en PRODUCTOS (incluyendo mayúsculas y tildes).

**La Web App muestra error en blanco al abrir**
El script necesita reautorización. Abre el editor de Apps Script del archivo VENTAS, ejecuta cualquier función y acepta los permisos que solicite. Luego crea una nueva versión del deployment.

---

## Flujo completo — resumen

```
1. Admin crea tienda en Dashboard
        ↓
   Sistema crea archivo VENTAS_NombreTienda automáticamente
        ↓
2. Admin instala VENTAS_Code_v3.gs + Vendedor.html en ese archivo
   Agrega DASHBOARD_ID en propiedades del script
   Despliega como Web App
        ↓
3. Admin copia la URL de la Web App
   La pega en Dashboard → Tiendas → campo "URL App" → Guardar
        ↓
4. Admin comparte la URL con el vendedor de esa tienda
        ↓
5. Vendedor abre la URL y comienza a registrar ventas
        ↓
6. Ventas se guardan en el Dashboard (hojas DD-Mmm)
   y en copia local en el archivo VENTAS de la tienda
```

---

*Peru ImportStore — Sistema de Gestión de Inventario y Ventas*
