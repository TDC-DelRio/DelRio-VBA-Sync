# Del Río VBA Sync 0.5 · Guía rápida

## Carpeta del proyecto en Obsidian · 0.5.2

Escribe un nombre estable para la herramienta. En **Destino en Obsidian**, pulsa **Buscar carpeta…** y elige la carpeta final, incluso si está dentro de varias subcarpetas. También puedes aceptar la ruta sugerida para un proyecto nuevo. Tras guardar, la aplicación recuerda esa carpeta para futuras revisiones con el mismo nombre. La configuración de la bóveda sigue apuntando a su raíz.

## Novedades de la 0.5.1

La ventana ordena las acciones en tres pestañas. Cada botón incluye una descripción visible. El estado indica la etapa en curso, con porcentaje y saldo por componentes de VBA o libros leídos cuando se conoce el total. Durante el inventario de un libro se identifica la hoja o el gráfico en curso. La apertura en Excel y el envío a GitHub muestran su etapa, ya que esas operaciones pueden tardar sin informar su avance interno.


## Novedades de la 0.5

- **Importar historial** reúne revisiones de una herramienta. Propone el orden por sufijo y permite corregirlo antes de confirmar. Cada revisión recibe una etiqueta en el repositorio privado del proyecto.
- **Inventario** documenta fórmulas, controles de formularios y hojas, macros asociadas y gráficos de Excel. Incluye imágenes cuando Excel permite exportarlas.
- **Mapa y auditoría** muestra relaciones potenciales entre controles, rutinas y celdas. **Iniciar diagnóstico** crea una copia instrumentada, con alcance general o selectivo, y **Finalizar diagnóstico** genera un informe Markdown y un mapa con las llamadas registradas.

Los vínculos estáticos son aproximados. El diagnóstico puede omitir ciertos procedimientos y requiere compilar y probar la copia. Las pruebas locales usaron datos sintéticos, Git local y una API simulada. Sigue pendiente la validación con Excel y Obsidian en Windows.

## Bóveda configurable · 0.4

1. Pulsa **Configurar bóveda** y selecciona la raíz que contiene .obsidian. La aplicación lista las carpetas del primer nivel y propone Proyectos y Biblioteca si reconoce una coincidencia única. Ajusta los nombres antes de guardar. El perfil activo queda en .delrio-vault.json en tu carpeta de usuario.
2. Pulsa **Exportar** y selecciona el XLSM cerrado. Elige **Notas a Obsidian** para trabajar sin GitHub o **Respaldar ambos** para actualizar también un repositorio privado. Ambas opciones documentan el último libro exportado. Si editaste el código, prueba y publica tu versión antes de volver a exportar.
3. Usa el mismo nombre estable para cada revisión. Revisa las rutas y confirma. Para Muros, comienza en 05_Proyectos/Muros/00_General/Muros--Indice.md. Se crean 00_General, 01_Modulos, 02_Formularios, 03_Clases, 04_Hojas (incluye ThisWorkbook), 05_Rutinas, 06_Dependencias, 07_Versiones y 08_Diagnostico. Las fichas contienen código, sin inventario visual de controles. El historial registra fechas y huellas del código.
4. Con la opción de coincidencias activa, consulta 04_Biblioteca/VBA-Sync/Catalogo.md. El catálogo enlaza procedimientos con el mismo texto, salvo espacios finales al término del bloque, en dos o más proyectos respaldados. Comprueba declaraciones, unidades y dependencias antes de reutilizarlos. No se modifica el código fuente. Desactivar la opción detiene futuras actualizaciones del catálogo y conserva su contenido anterior.

La versión 0.3 y sus notas quedan intactas. Cambiar nombres de carpetas crea destinos nuevos, sin trasladar las fichas antiguas. Mantén tus notas personales fuera de las fichas generadas. Las relaciones son estimaciones por nombre. Las pruebas usaron carpetas temporales, Git local y API simulada. Pendiente validar Excel COM, la interfaz de escritorio y la visualización en Obsidian en Windows.


1. **Exportar** al comenzar o después de editar el libro en Excel. Cierra Excel y usa una copia local de confianza. Mantén abierta la sesión. Conserva cualquier edición externa antes de volver a exportar.
2. **Revisar** antes de tocar el código. Abre Mapa, busca la rutina que falla, revisa quién la llama y las celdas afectadas. Copia el contexto para la IA. Los avisos son hipótesis. Edita solo Codigo/*.vba.
3. **Comparar y volver a Excel** después de cada corrección. Revisa las diferencias y pulsa Crear prueba con un sufijo nuevo. El original queda intacto.
4. **Probar** en la copia. Compila el proyecto en el editor VBA. Repite la acción que fallaba y verifica resultados, fórmulas y eventos. En Muros revisa Diseño, fila 19 y G24 cuando corresponda. Cierra sin guardar. Si falla, vuelve al paso 2 y usa otro sufijo.
5. **Publicar** solo después de validar. Reemplaza el libro completo tras confirmación y crea un respaldo. Para revertir, cierra Excel, renombra el libro actual y copia el respaldo con el nombre inicial. Vuelve a exportar la versión aprobada antes de documentarla o enviarla a GitHub.
## Respaldo conjunto de código · versión 0.4

1. Instala Git y GitHub CLI. Configura nombre y correo de Git y ejecuta `gh auth login --hostname github.com`. Comprueba la cuenta con `gh auth status`.
2. Cierra el libro y pulsa **Exportar**. Elige el XLSM de confianza. Para respaldar no hace falta pulsar Publicar.
3. Pulsa **Respaldar ambos**. Define un nombre estable sin espacios ni tildes, por ejemplo Muros. Configura la carpeta base de proyectos, por ejemplo 05_Proyectos. Se recuerdan localmente la carpeta base y el nombre por ruta de libro. Para un archivo renombrado vuelve a indicar Muros.
4. Revisa la cuenta, el destino y los posibles secretos en tu código antes de confirmar. Se crea o actualiza un repositorio privado propio con ese nombre. El código va a VBA-Sync/ en la rama predeterminada. Si GitHub falla, revisa el mensaje y reintenta. El repositorio puede haberse creado vacío.
5. Tras el envío, se generan índice, fichas de rutinas detectadas y módulos completos en Muros dentro de la carpeta base. Si falla esta etapa, GitHub puede haber quedado actualizado. Repite la operación.

Solo se actualizan archivos gestionados por este flujo. No se migran las carpetas fechadas ni las ramas antiguas. Los cambios manuales incompatibles detienen la operación. Guarda tus notas propias en archivos separados. Las rutinas retiradas se conservan y figuran en retired de vba-sync.json. El índice muestra las actuales. GitHub privado por separado conserva el flujo de ramas anterior.

El respaldo conjunto guarda el texto VBA del libro exportado. Conserva por separado el XLSM y Originales para recuperar formularios, recursos, datos y fórmulas. No sincroniza en segundo plano. Las pruebas usaron Git local y una API simulada. Pendiente validar el ciclo en Windows.
