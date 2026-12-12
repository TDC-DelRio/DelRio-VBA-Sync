# Del Río VBA Sync 0.3 · piloto Windows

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

## 0.2.1 · Configuración personal
Las integraciones son opcionales. En Obsidian selecciona la raíz de tu bóveda y luego la carpeta de destino que prefieras dentro de ella. La selección se hace en cada exportación. No se solicitan contraseñas de Obsidian.

Para GitHub ejecuta gh auth login --hostname github.com en tu terminal e inicia sesión en tu navegador. Comprueba gh auth status y usa gh auth switch si necesitas cambiar de usuario. Configura tu nombre y correo de Git en el equipo. En GitHub privado escribe tu_usuario/tu_repositorio. Esta edición solo acepta repositorios privados inicializados del usuario activo. Verifica cuenta y destino antes de confirmar. No pegues contraseñas ni tokens en la aplicación.
## Respaldo conjunto de código · versión 0.3

1. Instala Git y GitHub CLI. Configura nombre y correo de Git y ejecuta `gh auth login --hostname github.com`. Comprueba la cuenta con `gh auth status`.
2. Cierra el libro y pulsa **Exportar**. Elige el XLSM de confianza. Para respaldar no hace falta pulsar Publicar.
3. Pulsa **Respaldar ambos**. Define un nombre estable sin espacios ni tildes, por ejemplo Muros. Selecciona una carpeta base dentro de tu bóveda, por ejemplo 05_Proyectos. Se recuerdan localmente la carpeta base y el nombre por ruta de libro. Para un archivo renombrado vuelve a indicar Muros.
4. Revisa la cuenta, el destino y los posibles secretos en tu código antes de confirmar. Se crea o actualiza un repositorio privado propio con ese nombre. El código va a VBA-Sync/ en la rama predeterminada. Si GitHub falla, revisa el mensaje y reintenta. El repositorio puede haberse creado vacío.
5. Tras el envío, se generan índice, fichas de rutinas detectadas y módulos completos en Muros/VBA-Sync dentro de la carpeta base. Si falla esta etapa, GitHub puede haber quedado actualizado. Repite la operación.

Solo se actualizan archivos gestionados por este flujo. No se migran las carpetas fechadas ni las ramas antiguas. Los cambios manuales incompatibles detienen la operación. Guarda tus notas propias en archivos separados. Las rutinas retiradas se conservan y figuran en retired de vba-sync.json. El índice muestra las actuales. Los botones individuales conservan el flujo anterior.

El respaldo conjunto guarda el texto VBA del libro exportado. Conserva por separado el XLSM y Originales para recuperar formularios, recursos, datos y fórmulas. No sincroniza en segundo plano. Las pruebas usaron Git local y una API simulada. Pendiente validar el ciclo en Windows.
