# Del Río VBA Sync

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


**Versión piloto 0.5 · Windows · Excel de escritorio · Python**

Del Río VBA Sync permite editar y revisar las macros de un libro de Excel fuera del editor de VBA. Exporta el código a archivos de texto, muestra las diferencias y aplica los cambios en una copia del libro para que puedas probarla antes de reemplazar el original.
## Respaldo conjunto de código · versión 0.4

1. Instala Git y GitHub CLI. Configura nombre y correo de Git y ejecuta `gh auth login --hostname github.com`. Comprueba la cuenta con `gh auth status`.
2. Cierra el libro y pulsa **Exportar**. Elige el XLSM de confianza. Para respaldar no hace falta pulsar Publicar.
3. Pulsa **Respaldar ambos**. Define un nombre estable sin espacios ni tildes, por ejemplo Muros. Configura la carpeta base de proyectos, por ejemplo 05_Proyectos. Se recuerdan localmente la carpeta base y el nombre por ruta de libro. Para un archivo renombrado vuelve a indicar Muros.
4. Revisa la cuenta, el destino y los posibles secretos en tu código antes de confirmar. Se crea o actualiza un repositorio privado propio con ese nombre. El código va a VBA-Sync/ en la rama predeterminada. Si GitHub falla, revisa el mensaje y reintenta. El repositorio puede haberse creado vacío.
5. Tras el envío, se generan índice, fichas de rutinas detectadas y módulos completos en Muros dentro de la carpeta base. Si falla esta etapa, GitHub puede haber quedado actualizado. Repite la operación.

Solo se actualizan archivos gestionados por este flujo. No se migran las carpetas fechadas ni las ramas antiguas. Los cambios manuales incompatibles detienen la operación. Guarda tus notas propias en archivos separados. Las rutinas retiradas se conservan y figuran en retired de vba-sync.json. El índice muestra las actuales. GitHub privado por separado conserva el flujo de ramas anterior.

El respaldo conjunto guarda el texto VBA del libro exportado. Conserva por separado el XLSM y Originales para recuperar formularios, recursos, datos y fórmulas. No sincroniza en segundo plano. Las pruebas usaron Git local y una API simulada. Pendiente validar el ciclo en Windows.

Es útil cuando varias macros interactúan entre sí. Por ejemplo, si un formulario deja de responder después de actualizar una hoja, puedes buscar el evento correspondiente, ver qué rutinas podrían invocarlo y revisar dónde se desactivan los eventos de Excel.

## Qué puedes hacer

- Exportar módulos, clases, formularios y código de hojas y de ThisWorkbook. Los archivos editables se guardan en `Codigo` con extensión `.vba`. Las exportaciones nativas quedan en `Originales`.
- Explorar un mapa local de posibles llamadas, buscar celdas y detectar nombres repetidos, errores silenciados y cambios de estado sin restauración visible.
- Copiar una rutina y sus relaciones directas para consultar a un asistente de programación.
- Comparar el código editado con la exportación inicial y crear una copia con un sufijo configurable.
- Generar notas Markdown para Obsidian o enviar los archivos de código a una rama nueva de un repositorio privado.

## Instalación

1. Instala Python 3.11 o 3.12 con Tk y el lanzador `py`. Necesitas Excel de escritorio para Windows.
2. [Descarga el código ZIP](https://github.com/TDC-DelRio/DelRio-VBA-Sync/archive/refs/heads/main.zip) y extrae todos los archivos en una carpeta permanente.
3. Revisa y ejecuta `Instalar.cmd`. Crea un entorno virtual, instala pywin32 mediante Internet y agrega un acceso directo al escritorio.
4. En Excel abre **Archivo → Opciones → Centro de confianza → Configuración del Centro de confianza → Configuración de macros**. Habilita el acceso de confianza al modelo de objetos de proyectos VBA solo mientras lo necesites. No hace falta habilitar todas las macros.

## Primera prueba

Usa una copia local y cerrada de un archivo `.xlsm` de confianza con proyecto VBA desbloqueado. Mantén abierta la aplicación durante todo el proceso.

1. Pulsa **Exportar** y selecciona el libro.
2. Abre **Mapa y auditoría**. Busca una rutina y revisa sus posibles invocadores y destinos.
3. Edita únicamente los archivos existentes de `Codigo` en UTF-8. Conserva sus nombres.
4. Pulsa **Comparar**, revisa las diferencias y selecciona **Crear prueba** con un sufijo libre, por ejemplo `_Prueba_01`.
5. Abre la copia en Excel, compila el proyecto desde el editor VBA y comprueba formularios, cálculos y eventos. Cierra sin guardar para conservar la versión verificada por la aplicación.
6. Si todo funciona, **Publicar** reemplaza el libro original completo después de pedir confirmación y crear un respaldo. Si el original o la prueba han cambiado, la aplicación detiene la publicación.

## Privacidad y alcance

**Publicar** opera sobre el archivo local. Los botones de Obsidian y GitHub son opcionales. El repositorio público contiene la aplicación. El botón GitHub privado requiere Git, GitHub CLI y un repositorio privado inicializado para el envío individual. Revisa siempre el código antes de compartirlo, incluso con asistentes de IA.

El análisis es estático y puede omitir llamadas dinámicas o confundir nombres iguales. No ejecuta pruebas de las macros. Esta versión actualiza el texto de componentes existentes y no modifica el diseño de los formularios deliberadamente. Comprueba atributos, controles y atajos en la copia. Evita libros firmados, protegidos o con macros XLM.

**Estado del piloto**. Se probaron casos sintéticos del analizador, respaldos y conflictos de versiones. La validación integral con Excel en Windows sigue pendiente.

[Guía rápida](Guia.md) · [Requisitos, integraciones y recuperación](LEEME.md)
