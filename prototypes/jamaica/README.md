# Prototipo de despachos · Jamaica y RD

Sirve el repositorio desde la raíz y abre `/prototypes/jamaica/`. Vista aislada con datos ficticios: no usa Supabase, no guarda archivos y no actualiza rutas ni inventarios reales.

Usa el Excel de pedidos SAP del TMS. **JM500** es Jamaica; solo tras confirmación se tratan los otros almacenes de la carga como RD. No se asigna país a filas sin almacén ni se acepta JM500_WH como si fuera JM500. Sin fecha de entrega se muestra Por programar; la columna Fecha genérica no se usa como fecha de entrega. Las filas se revisan antes de aplicarlas y la identidad incluye país y cliente.

El PDF de ejemplo conserva el formato de tabla explícita. Facturas, packing lists, recepciones y documentos de aduanas no se tratan como pedidos de despacho.

Antes de producción: validar un archivo real, mapear almacenes RD, aislar planificación, control e historiales por país y verificar que una carga de Jamaica no reemplaza el estado de RD. Importaciones es independiente.
