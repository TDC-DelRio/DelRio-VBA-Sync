# Del Río VBA Sync 0.3 · Guía rápida

1. **Exportar** al comenzar o después de editar el libro en Excel. Cierra Excel y usa una copia local de confianza. Mantén abierta la sesión. Conserva cualquier edición externa antes de volver a exportar.
2. **Revisar** antes de tocar el código. Abre Mapa, busca la rutina que falla, revisa quién la llama y las celdas afectadas. Copia el contexto para la IA. Los avisos son hipótesis. Edita solo Codigo/*.vba.
3. **Comparar y volver a Excel** después de cada corrección. Revisa las diferencias y pulsa Crear prueba con un sufijo nuevo. El original queda intacto.
4. **Probar** en la copia. Compila el proyecto en el editor VBA. Repite la acción que fallaba y verifica resultados, fórmulas y eventos. En Muros revisa Diseño, fila 19 y G24 cuando corresponda. Cierra sin guardar. Si falla, vuelve al paso 2 y usa otro sufijo.
5. **Publicar** solo después de validar. Reemplaza el libro completo tras confirmación y crea un respaldo. Para revertir, cierra Excel, renombra el libro actual y copia el respaldo con el nombre inicial. Vuelve a exportar la versión aprobada antes de documentarla o enviarla a GitHub.
## Respaldo conjunto de código · versión 0.3

1. Instala Git y GitHub CLI. Configura nombre y correo de Git y ejecuta `gh auth login --hostname github.com`. Comprueba la cuenta con `gh auth status`.
2. Cierra el libro y pulsa **Exportar**. Elige el XLSM de confianza. Para respaldar no hace falta pulsar Publicar.
3. Pulsa **Respaldar ambos**. Define un nombre estable sin espacios ni tildes, por ejemplo Muros. Selecciona una carpeta base dentro de tu bóveda, por ejemplo 05_Proyectos. Se recuerdan localmente la carpeta base y el nombre por ruta de libro. Para un archivo renombrado vuelve a indicar Muros.
4. Revisa la cuenta, el destino y los posibles secretos en tu código antes de confirmar. Se crea o actualiza un repositorio privado propio con ese nombre. El código va a VBA-Sync/ en la rama predeterminada. Si GitHub falla, revisa el mensaje y reintenta. El repositorio puede haberse creado vacío.
5. Tras el envío, se generan índice, fichas de rutinas detectadas y módulos completos en Muros/VBA-Sync dentro de la carpeta base. Si falla esta etapa, GitHub puede haber quedado actualizado. Repite la operación.

Solo se actualizan archivos gestionados por este flujo. No se migran las carpetas fechadas ni las ramas antiguas. Los cambios manuales incompatibles detienen la operación. Guarda tus notas propias en archivos separados. Las rutinas retiradas se conservan y figuran en retired de vba-sync.json. El índice muestra las actuales. Los botones individuales conservan el flujo anterior.

El respaldo conjunto guarda el texto VBA del libro exportado. Conserva por separado el XLSM y Originales para recuperar formularios, recursos, datos y fórmulas. No sincroniza en segundo plano. Las pruebas usaron Git local y una API simulada. Pendiente validar el ciclo en Windows.
