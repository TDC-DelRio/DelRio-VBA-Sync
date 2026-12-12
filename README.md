# Del Río VBA Sync

**Versión piloto 0.2 · Windows · Excel de escritorio · Python**

Del Río VBA Sync permite editar y revisar las macros de un libro de Excel fuera del editor de VBA. Exporta el código a archivos de texto, muestra las diferencias y aplica los cambios en una copia del libro para que puedas probarla antes de reemplazar el original.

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

**Publicar** opera sobre el archivo local. Los botones de Obsidian y GitHub son opcionales. El repositorio público contiene la aplicación. El botón GitHub privado requiere Git, GitHub CLI y un repositorio privado inicializado. Revisa siempre el código antes de compartirlo, incluso con asistentes de IA.

El análisis es estático y puede omitir llamadas dinámicas o confundir nombres iguales. No ejecuta pruebas de las macros. Esta versión actualiza el texto de componentes existentes y no modifica el diseño de los formularios deliberadamente. Comprueba atributos, controles y atajos en la copia. Evita libros firmados, protegidos o con macros XLM.

**Estado del piloto**. Se probaron casos sintéticos del analizador, respaldos y conflictos de versiones. La validación integral con Excel en Windows sigue pendiente.

[Guía rápida](Guia.md) · [Requisitos, integraciones y recuperación](LEEME.md)
