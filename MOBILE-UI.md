# Criterios de revisión móvil del TMS

Una solicitud de densidad o coherencia visual móvil se revisa en todo el sistema, no solo en la captura recibida. Aplicar el patrón común en `tms-mobile-density.css`; reservar los selectores específicos para layouts que realmente difieren. La vista de ordenador, impresión, exportaciones, cálculos, permisos y datos operativos no cambian.

- Encabezados de tamaño coherente, márgenes reducidos, fichas uniformes y acciones agrupadas. Mantener textos cuya omisión cambie el sentido o la seguridad de una acción.
- En móvil, los catálogos muestran fichas breves con código y descripción, cifras y acciones accesibles. En tablas anchas, desplazar dentro de la tabla, no toda la página; fijar la primera columna cuando sea una identidad útil, nunca un checkbox o un bloque ya convertido en tarjetas.
- Mantener cantidades, monedas, nombres largos, alertas, historial, botones y formularios legibles, sin solapamiento. No ocultar operaciones para ahorrar espacio. Respetar la selección de tamaño de letra del usuario y evitar zoom automático del navegador.
- Revisar Hoy y sus secciones; Rutas, Calendario, dashboard, prioridades, incidencias, SAP; Inventarios CT/AD y Showroom (todas sus pestañas y mapa); Importaciones, Tránsito, packing list, EUR.1 y documentos; Comercial; Facturación; Configuración, usuarios, auditoría y apariencia. Verificar países RD, JM y MX según permisos, incluidos marcos de Jamaica.
- Probar en 320, 375/390 y 430 px con datos sintéticos; repetir temas claro, oscuro y marca y confirmar escritorio a 1360 px. Comprobar estados llenos, vacíos, textos largos, formularios y scroll de tablas. No grabar datos de prueba en producción. Indicar pruebas que no se pudieron realizar (por ejemplo, Safari físico o un flujo sin datos de prueba) en el handoff.
- Si surgen nuevos módulos o vistas, incorporarlos a la misma revisión antes de publicar. Mantener el período de prueba y la publicación autorizada por Vinelis.

- Ayudas estáticas en móvil: presentar un botón o desplegable de información (texto íntegro accesible). Los avisos relevantes para decidir, como ciclo perteneciente a otro corte o criterio anterior, conservan un resumen visible y permiten expandir el detalle. Mantener a la vista errores, sincronización, datos, importes, advertencias de permisos y acciones obligatorias; no ocultarlos por un selector genérico.
- Priorizar información operativa y controles en el primer pantallazo; reducir scroll vertical innecesario con resumen, secciones plegables y datos bajo demanda. Evitar reducir texto hasta hacerlo ilegible.
