# Convertidor de CSV a Excel (`.xlsx`)

Herramienta en Python que convierte archivos `.csv` individuales o carpetas completas a archivos Excel (`.xlsx`) listos para análisis. Detecta automáticamente el delimitador y la codificación del archivo de origen y aplica formato visual profesional al resultado.

## Características principales

* **Procesamiento individual o por lotes:** convierte un único archivo `.csv` o todos los `.csv` dentro de una carpeta de una sola vez.
* **Detección automática de formato:** reconoce delimitadores estándar y no estándar (`^`, `|`, `;`, `,`) así como codificaciones `UTF-8` y `Latin-1`.
* **Formato visual automático en Excel:**
  * Encabezados estilizados y resaltados.
  * Autoajuste del ancho de todas las columnas según su contenido.
  * Fila superior de encabezados inmovilizada.
  * Filtros automáticos activados en todas las columnas.

## Requisitos e instalación

1. Clona este repositorio o descarga los archivos en tu máquina:
   ```bash
   git clone https://github.com
   cd convertidor_csv_xlsx
   ```

2. Crea y activa un entorno virtual (opcional, recomendado):
   ```bash
   python -m venv .venv
   .venv\Scripts\activate
   ```

3. Instala las dependencias necesarias:
   ```bash
   pip install -r requirements.txt
   ```

## Uso desde Python

Ejecuta el script indicando la ruta de origen y la carpeta de destino mediante los parámetros `--origen` y `--destino`:

* **Convertir un archivo individual:**
  ```bash
  python convertidor_csv_xlsx.py --origen "ruta/al/archivo.csv" --destino "ruta/carpeta_salida"
  ```

* **Convertir una carpeta completa:**
  ```bash
  python convertidor_csv_xlsx.py --origen "ruta/carpeta_csv" --destino "ruta/carpeta_salida"
  ```

### Parámetros

| Parámetro | Descripción |
| :--- | :--- |
| `--origen` | Ruta al archivo `.csv` individual o a la carpeta que contiene los archivos `.csv`. |
| `--destino` | Ruta a la carpeta donde se guardarán los archivos `.xlsx` generados. |

## Cómo generar el ejecutable (`.exe`)

Si deseas compilar el script en un archivo ejecutable independiente para Windows:

1. Asegúrate de tener instalado PyInstaller en tu entorno:
   ```bash
   pip install pyinstaller
   ```

2. Genera el ejecutable único (puedes usar el archivo `.spec` incluido o el comando directo):
   ```bash
   pyinstaller --onefile --name "Convertidor_CSV_a_Excel" convertidor_csv_xlsx.py
   ```
   *(O bien: `pyinstaller Convertidor_CSV_a_Excel.spec`)*

3. Una vez finalizado el proceso, encontrarás el archivo **`Convertidor_CSV_a_Excel.exe`** dentro de la carpeta `dist/`.
