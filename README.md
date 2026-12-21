# Unir | Unificador de tablas Excel y CSV

[![Python](https://img.shields.io/badge/Python-3-blue?logo=python)](https://www.python.org/)
[![Licencia: Apache 2.0](https://img.shields.io/badge/Licencia-Apache%202.0-green.svg)](LICENSE)

**Unir** es una aplicación de escritorio con interfaz gráfica para combinar tablas de Excel y CSV, incluso cuando los encabezados no coinciden. Permite **apilar registros** (unir filas) o **cruzar tablas mediante una columna clave** (como BUSCARV o un `JOIN`), revisar el resultado y exportarlo a un libro Excel formateado.

No requiere conocimientos de programación para utilizar la interfaz.

## 📥 Descargar UnirExcel

https://img.shields.io/badge/⬇_Descargar-UnirExcel.exe-008000?style=for-the-badge&logo=windows](https://github.com/Javix01/Unir/releases/latest/download/UnirExcel.exe)

**Versión portable para Windows**

- ✅ No necesita instalación.
- ✅ No requiere tener Python instalado.
- ✅ Compatible con Windows de 64 bits.
- ✅ Interfaz gráfica sencilla.

https://github.com/Javix01/Unir/releases/latest/download/UnirExcel.exe

## Funcionalidades

- **Importación de múltiples archivos** `.xlsx`, `.xlsm`, `.xls` y `.csv`; selección de hojas de cada libro.
- **Encabezados configurables:** permite indicar en qué fila comienzan los nombres de columnas.
- **Apilar filas:** alinea columnas de distintas tablas, con mapeo manual y sugerencias automáticas por similitud de nombres. Puede añadir una columna `Origen`.
- **Cruzar por clave:** elige una columna identificadora distinta en cada tabla y el tipo de unión:
  - `INNER`: solo claves presentes en todas las tablas.
  - `LEFT`: conserva las claves de la primera tabla (tabla base).
  - `OUTER`: conserva las claves de cualquiera de las tablas.
- **Normalización opcional de claves como texto** para facilitar comparaciones entre valores como `123` y `123.0`.
- **Vista previa** de hasta 500 filas por tabla o resultado.
- **Eliminación opcional de filas duplicadas** del resultado.
- **Exportación a `.xlsx`** con encabezados destacados, autofiltros, primera fila inmovilizada y anchos ajustados. Incluye una hoja `Tablas de origen` con la procedencia de los datos.

## Requisitos

- Python 3 con `tkinter` disponible en el sistema.
- Dependencias declaradas en [`requirements.txt`](requirements.txt):
  - `pandas>=1.5`
  - `openpyxl>=3.0`
  - `xlrd>=2.0` (para archivos `.xls` antiguos)
- Entorno de escritorio con interfaz gráfica.

> **Nota:** `tkinter` forma parte de muchas instalaciones de Python, pero en algunas distribuciones Linux debe instalarse por separado (por ejemplo, el paquete `python3-tk` en Debian/Ubuntu).

## Instalación

1. Clona el repositorio y entra en su directorio:

   ```bash
   git clone https://github.com/Javix01/Unir.git
   cd Unir
   ```

2. (Recomendado) Crea un entorno virtual:

   **Windows (PowerShell):**

   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

   **Linux/macOS:**

   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```

3. Instala las dependencias:

   ```bash
   python -m pip install -r requirements.txt
   ```

   En sistemas donde el comando es `python3`, utilízalo en su lugar.

## Ejecución

Desde la carpeta del proyecto:

```bash
python unir_excel.py
```

Se abrirá la ventana **Unir tablas Excel**.

## Guía de uso

### Opción A: apilar filas

Útil cuando tienes varias listas de registros con columnas equivalentes, aunque se llamen de forma distinta.

1. Pulsa **Añadir archivos…** y selecciona al menos dos tablas (pueden ser hojas de un mismo libro).
2. Si procede, selecciona las hojas y ajusta la **fila de encabezados** antes de cargar.
3. Abre la pestaña **Apilar filas**.
4. Revisa las correspondencias propuestas. Puedes usar **Sugerir emparejamiento**, cambiar las columnas de origen, renombrar las de destino o añadir columnas.
5. Decide si quieres conservar la columna **Origen**.
6. Pulsa **Vista previa** y después **Exportar a Excel…**.

**Ejemplo:** un archivo tiene `Nº Cliente` y `Importe`; otro tiene `Num cliente` y `Importe`. Puedes asignar ambos identificadores a una misma columna de salida y apilar sus registros.

### Opción B: cruzar por columna clave

Útil para enriquecer una tabla con información de otra mediante un identificador compartido.

1. Añade al menos dos tablas.
2. Si utilizas `LEFT`, ordena las tablas con **▲/▼** para situar primero la tabla base.
3. Abre **Cruzar por columna clave** y selecciona la columna identificadora de cada tabla.
4. Elige qué filas conservar (`INNER`, `LEFT` u `OUTER`).
5. Mantén activada **Comparar claves como texto** si los tipos de identificador difieren.
6. Revisa la vista previa, los avisos y exporta.

**Ejemplo:** cruza una tabla `Clientes` (`ID`, `Nombre`) con otra `Pedidos` (`ID`, `Pedido`) por `ID`.

> **Atención:** si una clave aparece varias veces en ambas tablas, el cruce puede multiplicar las filas. La aplicación avisa de claves repetidas. Las filas sin clave se descartan en este modo.

## Archivo generado

La exportación crea un libro `.xlsx` con:

- **`Unión`**: tabla resultante, con filtros y formato de cabecera.
- **`Tablas de origen`**: nombre de tabla, ruta del archivo original, hoja, número de filas y columnas.

El nombre sugerido al guardar es `union.xlsx`; puedes cambiarlo.

## Consideraciones y limitaciones

- La aplicación combina **datos tabulares**, no preserva el formato original de las hojas de entrada ni sus fórmulas como fórmulas editables.
- La detección de columnas similares es una **sugerencia heurística**: revisa el mapeo antes de exportar.
- En CSV se prueban las codificaciones `utf-8-sig` y `latin-1`, con detección automática del separador.
- La vista previa se limita a **500 filas**; el archivo exportado puede contener más.
- Para identificadores con ceros iniciales, comprueba que los datos de origen estén almacenados como texto. La comparación como texto no puede recuperar ceros ya perdidos en el archivo.
- Las uniones grandes o con claves repetidas pueden consumir mucha memoria; revisa el tamaño final del resultado.
- La hoja de procedencia guarda **rutas de archivos locales**. Compruébalas antes de compartir el Excel exportado.

## Estructura del repositorio

```text
Unir/
├── unir_excel.py       # Lógica de unión e interfaz Tkinter
├── requirements.txt    # Dependencias Python
├── README.md           # Documentación del proyecto
└── LICENSE             # Apache License 2.0
```

## Contribuciones y problemas

Si encuentras un fallo o quieres proponer una mejora, abre una incidencia en [GitHub Issues](https://github.com/Javix01/Unir/issues) con los pasos para reproducirlo, tu sistema operativo, versión de Python y un ejemplo de datos **anonimizados**. No publiques información personal o confidencial en las incidencias.

Las propuestas de cambios pueden enviarse mediante *pull requests*.

## Autor y licencia

**Javier García Sánchez** · [@Javix01](https://github.com/Javix01)

Este proyecto se distribuye bajo la **Apache License, Version 2.0**. Consulta el archivo [LICENSE](LICENSE) para conocer los términos completos.

Copyright © 2026 Javier García Sánchez.
