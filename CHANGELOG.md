# Changelog

Todos los cambios notables en este proyecto serán documentados en este archivo.

El formato está basado en [Keep a Changelog](https://keepachangelog.com/es-ES/1.0.0/)
y este proyecto se adhiere a [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.0.0] - 2026-08-11

### Añadido
- Estructura base del proyecto con dependencias en `requirements.txt` y configuración en `.gitignore`.
- Backend de procesamiento en `src/main.py` con las siguientes características:
  - Generación de hoja consolidada `AUD-COMP`.
  - Generación de hoja de auditoría contable `AUD VS CONT`.
  - Limpieza de campos `Prefijo` y `Folio` con eliminación de decimales `.0` y relleno de ceros.
  - Conversión de fechas a formato descriptivo en español (`Mes-DD-AAAA`).
  - Formateo numérico en moneda colombiana (COP, `$#,##0`) para columnas de dinero.
  - Conversión de archivos antiguos `.xls` a `.xlsx` mediante pandas y xlrd.
- Interfaz gráfica en `src/gui.py` usando `tkinter` y `ttk`:
  - Diálogo interactivo de selección de hoja de origen si hay varias hojas en el archivo.
  - Tablas Treeview dinámicas independientes con scrollbars para vistas previas de hoja original, `AUD-COMP` y `AUD VS CONT`.
  - Panel superior para búsqueda y carga de archivos Excel.
  - Botón de guardado y ejecución con apertura automática en el visualizador del sistema operativo.
- Módulo `src/version.py` para la definición centralizada de la versión del software.
- Documentación del proyecto en `README.md` y este archivo `CHANGELOG.md`.
