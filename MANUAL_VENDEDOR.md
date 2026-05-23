# Manual de Usuario — Vendedor
## Peru ImportStore

---

## ¿Qué es esta app?

Es la aplicación de ventas de tu tienda. Desde aquí puedes registrar ventas, buscar pedidos, registrar pagos y generar reportes. Solo necesitas el enlace (URL) que te dio el administrador.

> **No necesitas cuenta ni contraseña.** El link es exclusivo de tu tienda — guárdalo en favoritos o como acceso directo en tu celular.

---

## Cómo acceder

1. Abre el enlace de tu tienda en cualquier navegador (Chrome recomendado)
2. La app carga directamente — sin login
3. Si ves un error de conexión, avisa al administrador

---

## Pantalla principal

Al abrir la app verás pestañas en la parte superior:

| Pestaña | Para qué sirve |
|---------|---------------|
| **Registrar Venta** | Crear una nueva venta |
| **Buscar / Actualizar** | Buscar ventas y registrar abonos |
| **Reporte Envíos** | Generar lista de pedidos a despachar |
| **Cobros Pendientes** | Ver clientes con saldo por pagar |

---

## Registrar una venta

1. Ve a la pestaña **Registrar Venta**
2. Selecciona el **Vendedor** (tu nombre de la lista)
3. Escribe el **nombre del cliente**
4. Llena los campos opcionales: DNI, Teléfono, Departamento
5. Selecciona el **Tipo de Entrega** (Delivery / Tienda / Agencia)
6. En la sección de productos:
   - Selecciona el producto del desplegable
   - Ingresa la cantidad
   - El precio se llena solo (puedes cambiarlo si hay acuerdo)
   - Haz clic en **+ Agregar** para añadir más productos
7. Si el cliente paga algo al momento, llena el campo **Abono** y el Nro. de Operación
8. Si hay descuento, llena el campo **Descuento**
9. Haz clic en **Registrar Venta**

> Un producto en **rojo** o **agotado** significa que no hay stock disponible — avisa al administrador para reabastecer.

---

## Buscar ventas

1. Ve a la pestaña **Buscar / Actualizar**
2. Para buscar por fecha: selecciona la fecha en el campo **Desde** (y opcionalmente **Hasta**)
3. Para ver **todas las ventas** sin filtro de fecha: deja el campo Desde vacío
4. Escribe un término de búsqueda opcional (nombre del cliente, DNI, producto, etc.)
5. Haz clic en **Buscar**

Los resultados muestran cada venta con su estado:
- **Sin color** — Pendiente de pago
- **Verde** — Pagado (P)
- **Azul** — Enviado (E)
- **Amarillo** — Notificado (N)

---

## Registrar un abono (pago parcial o total)

1. Busca la venta del cliente
2. Haz clic en el botón **Abonar** de esa venta
3. Ingresa el monto del pago y el Nro. de Operación (transferencia o yape)
4. Haz clic en **Confirmar**

Si el pago cubre todo el saldo, la venta se marca automáticamente como **Pagada**.

---

## Actualizar el estado de una venta

1. Busca la venta
2. Haz clic en el botón de estado (**E** para Enviado, **N** para Notificado, **P** para Pagado)
3. Para marcar como **Pagado**, el saldo debe ser S/ 0.00 (si queda saldo, registra el abono primero)

---

## Reporte de envíos

Útil para preparar los paquetes del día.

1. Ve a la pestaña **Reporte Envíos**
2. Filtra por fecha si quieres
3. Haz clic en **Generar Reporte**
4. Se crea una hoja en tu archivo de ventas con todos los pedidos consolidados
5. Puedes abrirla o descargarla en Excel desde el enlace que aparece

---

## Cobros pendientes

Para ver los clientes que todavía deben.

1. Ve a la pestaña **Cobros Pendientes**
2. Filtra por fecha (o deja vacío para ver todos)
3. Haz clic en **Generar**
4. Se crea una hoja ordenada por días pendientes (los más antiguos primero, en rojo si pasan 30 días)

---

## Preguntas frecuentes

**¿Por qué no aparece un producto en la lista?**
El producto puede estar agotado o aún no fue registrado por el administrador.


**¿Qué pasa si registro una venta por error?**
Avisa al administrador — él puede revisar y corregir desde el Dashboard.

**¿La app funciona en celular?**
Sí, está diseñada para funcionar en móvil y computadora.

**¿Dónde se guardan las ventas?**
En el archivo de Google Sheets de tu tienda y también en el sistema central del administrador.

---

*Peru ImportStore — Sistema de Gestión de Ventas*
