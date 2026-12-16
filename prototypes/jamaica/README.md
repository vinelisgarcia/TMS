# Prototipo de despachos · Jamaica y RD

Vista de revisión con datos ficticios, separada del TMS operativo. Sirve el repositorio desde su raíz y abre `/prototypes/jamaica/`. No requiere Supabase ni guarda los archivos que se carguen; la sesión se borra al recargar. El prototipo no actualiza rutas o inventarios reales.

Excel: usar `País de despacho` (JM o RD), o usar pestañas `Jamaica` / `RD`. PDF: usar una tabla de texto con encabezados repetidos por página; el PDF de ejemplo permite verificar el formato. Las facturas, packing lists, recepciones de almacén y documentos de aduanas no son órdenes de entrega al cliente.

Los lectores vendorizados mantienen exactamente el contenido de las versiones fijadas en el TMS y se conservan aquí las rutas relativas de la vista verificada. Esta rama no conecta módulos ni cambia el calendario actual. Antes de una integración se necesita una muestra de despacho a cliente final, validación del alcance por país y permisos, y pruebas con los datos separados.
