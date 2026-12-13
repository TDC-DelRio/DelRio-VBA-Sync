# Del Río VBA Sync 0.5 · piloto Windows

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


Extrae la carpeta completa en una ubicación local permanente. Requiere Python 3.11 o 3.12 con lanzador py y Tk, Internet para instalar pywin32 y Excel de escritorio. Ejecuta Instalar.cmd. El acceso directo depende de esta carpeta.

En Excel, Archivo > Opciones > Centro de confianza > Configuración del Centro de confianza > Configuración de macros, habilita el acceso de confianza al modelo de objetos de proyectos VBA solo durante el uso. No habilites todas las macros. Usa únicamente libros propios de confianza sin protección de proyecto, sin firmas ni macros antiguas XLM. No uses archivos en edición compartida.

1. Empieza con una copia local desechable de Muros, cerrada. Mantén abierta la aplicación. Exportar crea una carpeta con fecha junto al libro.
2. Para la IA usa esta instrucción: «Consulta Notas/Indice.md y las fichas vinculadas al problema. Verifica las relaciones en Codigo. Edita solo los .vba existentes en UTF-8, conserva nombres y declaraciones y explica las pruebas». Originales guarda exportaciones nativas, incluidos recursos de formularios si existen. No compartas archivos con secretos.
3. Compara, elige un sufijo libre y crea la prueba. Se sustituye el texto completo de cada componente cambiado dentro de una copia. Se vuelve a leer el código guardado. No se editan diseños ni se crean componentes. Excel puede normalizar el texto y detener la verificación. Revisa atributos ocultos, atajos y eventos, que podrían cambiar. Las notas son instantáneas con enlaces por coincidencia de nombres, no trazas de ejecución. Se pueden copiar a la carpeta Biblioteca VBA de tu bóveda actual, separadas por proyecto. El botón Notas a Obsidian genera una instantánea nueva bajo la carpeta seleccionada.
4. Abre la prueba. En Alt+F11 usa Depuración > Compilar proyecto VBA. Comprueba formularios, eventos de Diseño, datos y fórmulas frente al original. Prueba cualquier integración externa con modelos de ensayo. Cierra sin guardar. Si cambian los bytes se bloquea la publicación. Para iterar usa otro sufijo.
5. Publicar pide confirmación, conserva un respaldo fechado y sustituye el libro entero. Si deseas hacerlo manualmente conserva la copia y omite Publicar. Al cerrar la aplicación termina la sesión. Para revertir, cierra Excel, renombra el libro actual y copia el respaldo con el nombre inicial.

## Novedades 0.2
Consulta Guia.md. Mapa y auditoría abre un HTML local, sin enviar el proyecto a internet. Busca una rutina o una celda y pulsa sus vecinos para navegar. El contexto incluye código de los vecinos directos. El análisis por nombres puede confundir variables, llamadas externas y homónimos, y omitir referencias indirectas, líneas continuadas, direcciones calculadas y llamadas implícitas. No ejecuta ni compila VBA. Compara diferencias de texto respecto a la exportación de la sesión.

Notas a Obsidian genera fichas por procedimiento con enlaces estimados. No incluye todas las declaraciones de módulo. GitHub privado requiere Git y GitHub CLI configurados en Windows, gh auth login y gh auth setup-git, identidad Git y repositorio privado inicializado. Envía los .vba de la carpeta Codigo a una nueva rama tras confirmar. No sube el libro, controles, recursos ni las notas. Revisa secretos antes de compartir. No equivale a un respaldo completo del libro. Si falta Git o gh puedes usar las demás funciones.

