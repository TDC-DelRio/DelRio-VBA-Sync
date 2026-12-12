# Del Río VBA Sync 0.2 · Guía rápida

1. **Exportar** al comenzar o después de editar el libro en Excel. Cierra Excel y usa una copia local de confianza. Mantén abierta la sesión. Conserva cualquier edición externa antes de volver a exportar.
2. **Revisar** antes de tocar el código. Abre Mapa, busca la rutina que falla, revisa quién la llama y las celdas afectadas. Copia el contexto para la IA. Los avisos son hipótesis. Edita solo Codigo/*.vba.
3. **Comparar y volver a Excel** después de cada corrección. Revisa las diferencias y pulsa Crear prueba con un sufijo nuevo. El original queda intacto.
4. **Probar** en la copia. Compila el proyecto en el editor VBA. Repite la acción que fallaba y verifica resultados, fórmulas y eventos. En Muros revisa Diseño, fila 19 y G24 cuando corresponda. Cierra sin guardar. Si falla, vuelve al paso 2 y usa otro sufijo.
5. **Publicar** solo después de validar. Reemplaza el libro completo tras confirmación y crea un respaldo. Para revertir, cierra Excel, renombra el libro actual y copia el respaldo con el nombre inicial. Vuelve a exportar la versión aprobada antes de documentarla o enviarla a GitHub.
