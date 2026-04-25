Tipo de proyecto:
Mini ERP / sistema administrativo para sastrería.

# Sistema de Gestión para Sastrería (Google Sheets + Apps Script)

Proyecto desarrollado con Google Sheets, Google Apps Script y HTML para administrar una sastrería mediante automatización de recibos, gestión de clientes, control financiero y reportes.

## Funcionalidades principales

### Gestión de recibos
- Registro de clientes.
- Creación de recibos con múltiples prendas por orden.
- Cálculo de abonos, saldos pendientes y estados de pago.
- Edición y actualización de recibos.
- Cancelación de órdenes una vez pagadas.

### Gestión de clientes y órdenes
- Búsqueda de recibos por cliente, teléfono, fecha o código.
- Seguimiento de prendas pendientes por entregar.
- Avisos y envío de recibos por WhatsApp.
- Recordatorios a clientes para reclamar prendas listas.

### Gestión financiera
- Registro de ingresos.
- Registro de gastos operativos e insumos.
- Control de préstamos y gastos internos.
- Balance básico del dinero administrado.

### Reportes
- Gráficas diarias, semanales, mensuales y anuales.
- Visualización de ingresos, gastos y saldos pendientes.

## Arquitectura
Google Sheets funciona como base de datos.  
Apps Script gestiona la lógica del negocio.  
HTML Sidebar actúa como interfaz administrativa.

Flujo principal:

Cliente → Registro en Sheets → Recibo → PDF/WhatsApp → Seguimiento → Reportes