# Prototipo de despachos · Jamaica y RD

Vista de revisión con datos ficticios, separada del TMS operativo. Sirve el repositorio desde su raíz y abre `/prototypes/jamaica/`. No requiere Supabase ni guarda los archivos que se carguen; recargar borra la sesión. No actualiza rutas ni inventarios reales.

Excel: usa la columna `País de despacho` (JM o RD), o pestañas Jamaica / RD. PDF: usa una tabla de texto con encabezados repetidos por página; hay un PDF de ejemplo. Facturas, packing lists, recepciones y documentos de aduanas no se tratan como órdenes de entrega al cliente.

Los lectores incluidos son los mismos archivos que las versiones fijadas en el TMS. Esta rama no conecta módulos ni modifica el calendario existente. La integración necesita validar una muestra de despachos a clientes finales, el alcance de país y los permisos, y probar que no modifica las operaciones existentes.
