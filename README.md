# Resumidor de Facturas y Procesador de Auditoría

Este proyecto es una herramienta de escritorio desarrollada en **Python** para automatizar el procesamiento, limpieza y consolidación de facturas electrónicas y documentos equivalentes a partir de archivos de Excel (formatos `.xlsx`, `.xlsm` y `.xls`). 

Genera de manera automática hojas de cálculo normalizadas y con formatos específicos de auditoría: **`AUD-COMP`** y **`AUD VS CONT`**.

---

## 🚀 Características Principales

- **Conversión de Formatos Heredados**: Detecta archivos en formato antiguo `.xls` y los convierte automáticamente a `.xlsx` para su procesamiento.
- **Normalización de Fechas**: Transforma fechas de emisión a un formato descriptivo y estandarizado en español (ej. `Enero-11-2026`).
- **Limpieza de Prefijos y Folios**: Combina el prefijo y el folio de forma inteligente, eliminando decimales no deseados (ej. `.0`) y rellenando con ceros a la izquierda cuando es necesario.
- **Formateo Monetario Automático**: Aplica formato de moneda COP (`$#,##0`) a columnas críticas como *Base*, *IVA* y *Total*.
- **Interfaz Gráfica Premium**:
  - Selector intuitivo de hojas de origen si el archivo cargado contiene múltiples pestañas.
  - Tablas visuales dinámicas (Treeview) para previsualizar los datos originales y procesados.
  - Botón directo **"Guardar y abrir"** que abre el archivo resultante en el lector de hojas de cálculo predeterminado del sistema (Excel, Numbers, LibreOffice).

---

## 📂 Estructura del Proyecto

```text
├── src/
│   ├── main.py          # Lógica de negocio (procesamiento y formato de datos con Pandas/Openpyxl)
│   ├── gui.py           # Interfaz gráfica de usuario con Tkinter y TTK
│   └── version.py       # Definición de la versión del software (Semantic Versioning)
├── facturas/            # Carpeta para almacenamiento de archivos (opcional)
├── requirements.txt     # Dependencias de Python requeridas
├── .gitignore           # Configuración de archivos excluidos en Git
├── CHANGELOG.md         # Historial de cambios del proyecto
└── README.md            # Documentación del proyecto (este archivo)
```

---

## 🛠️ Requisitos e Instalación

### 1. Entorno de Python
El proyecto requiere **Python 3.8 o superior**. Se recomienda el uso de un entorno virtual para gestionar las dependencias.

### 2. Activación del Entorno Virtual
Si ya tienes el entorno virtual inicializado en la carpeta `.venv`, actívalo con el comando correspondiente a tu sistema operativo:

- **Windows (PowerShell):**
  ```powershell
  .venv\Scripts\Activate.ps1
  ```
- **Windows (CMD):**
  ```cmd
  .venv\Scripts\activate.bat
  ```
- **macOS/Linux:**
  ```bash
  source .venv/bin/activate
  ```

### 3. Instalación de Dependencias
Instala los paquetes necesarios definidos en `requirements.txt`:
```bash
pip install -r requirements.txt
```

*Nota: Asegúrate de tener instalado `openpyxl`, `pandas` y `xlrd` (para la lectura de archivos `.xls`).*

---

## 💻 Instrucciones de Uso

Para iniciar la interfaz gráfica del programa, ejecuta el siguiente comando en tu terminal:

```bash
python src/gui.py
```

### Flujo de Trabajo en la Interfaz:
1. Haz clic en **"Buscar archivo Excel"** y selecciona el libro de facturas.
2. Si el archivo contiene más de una pestaña, la aplicación te pedirá elegir la hoja de origen que contiene la información de las facturas.
3. Configura el nombre de la hoja consolidada si lo deseas (por defecto es `AUD-COMP`).
4. Haz clic en **"Procesar y generar hoja"** para iniciar la auditoría.
5. Usa el botón **"Guardar y abrir"** para revisar los resultados con tu programa de hojas de cálculo habitual.

---

## 🛠️ Tecnologías Utilizadas

- **Python 3**
- **Tkinter / TTK**: Para la interfaz gráfica de escritorio.
- **Pandas**: Para la lectura, manipulación y reestructuración eficiente de las tablas de datos.
- **Openpyxl**: Para aplicar estilos, formatos numéricos de moneda y redimensionamiento automático de columnas a los libros de Excel generados.
- **Xlrd**: Para dar soporte y compatibilidad de conversión a archivos Excel del formato heredado 97-2003 (`.xls`).
