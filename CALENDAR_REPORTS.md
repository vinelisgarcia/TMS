# Informes ejecutivos del calendario

El botón **Informe ejecutivo** abre una vista previa y permite descargar Excel
o PDF desde el detalle de un cliente, una factura en tránsito, nota/evidencia,
mover un cliente, mover una selección, asignar pedidos de la cola y notas públicas
del día. Las confirmaciones de acciones y mensajes de error no generan informes.

Cada apertura resuelve los datos actuales de ese despacho y conserva una
instantánea con fecha de generación. Una factura exporta únicamente las líneas
afectadas de ese cliente en ese despacho; los indicadores se recalculan sobre
ese alcance. Una factura recibida, retirada o que ya no afecta al pedido no
puede exportarse desde una referencia obsoleta.

El valor es confirmado no entregado más entregado pendiente de facturar, en DOP.
Las cantidades no se suman entre artículos distintos. El tránsito se presenta
como coincidencia por material, sin considerarlo reserva ni sumar repetidamente
la misma cantidad de factura como disponibilidad asignada.

Excel incluye Resumen, Pedidos, Tránsito y Seguimiento, con formatos numéricos,
identificadores de texto, filtros, encabezados fijos y total DOP. PDF genera texto
seleccionable y tablas paginadas con encabezados repetidos y número de página.
Las notas, evidencias y propuestas sin guardar se identifican como borradores.
Las fotografías adjuntas se referencian por su nombre; no se incrustan.

Exportar no guarda, mueve, reserva ni modifica datos operativos. Los usuarios
con acceso de lectura al calendario pueden exportar; los permisos se comprueban
antes de abrir y antes de descargar. Los generadores se cargan bajo demanda
desde `vendor/`, con versiones fijas y licencias incluidas. Ningún dato del
informe se envía a otro servicio para convertirlo.

Pruebas sintéticas, sin peticiones al backend de producción:

```sh
node --test tests/calendar-reports.test.cjs
node tests/calendar-reports-ui.cjs
TMS_TEST_ENGINE=webkit node tests/calendar-reports-ui.cjs
node tests/calendar-dispatch-ui.cjs
node tests/reading-size-ui.cjs
```

### Entrega parcial desde el Control diario

La carga coteja las líneas programadas con el control SAP por cliente, pedido,
posición y material. Usa el saldo pendiente de servir (incluido el no cubierto
por stock), no la cantidad pendiente de facturar. El aviso de ruta se agrupa por
fecha, camión, ruta y salida. La ficha y su informe por material muestran el
saldo anterior, la cantidad entregada que el control permite determinar y el
saldo actual. El importe entregado pendiente de facturar puede respaldar que
hubo entrega, pero no se convierte en unidades. Una línea omitida, ambigua o
una reducción de saldo sin evidencia se muestra para verificación; no equivale
a entrega. Reimportar el mismo cierre no acumula cantidades. Los datos viajan
en los metadatos de la línea, sin migración.
