# Llenado de formato.xlsx desde respuestas.csv

Este proyecto toma un archivo `respuestas.csv` (exportado de tu formulario) y llena el `formato.xlsx` según las reglas definidas en `config.json`.

Soporta dos modos:
- Modo single (por defecto): escribe todos los postulantes en una misma hoja, uno debajo del otro, respetando la altura del bloque (entrevistado + familiares) y usando la siguiente fila disponible para el siguiente postulante.
- Modo files: genera un archivo Excel por cada fila del CSV, usando el `filename_template` de `config.json`.

## Requisitos

- Python 3.9+
- Paquetes del `requirements.txt`:
  - pandas
  - openpyxl
  - requests (no se usa directamente aquí, pero está en la base)
  - Pillow (no se usa directamente aquí)

## Archivos

- `config.json`: Configuración con:
  - `template_path`: ruta del template (e.g., `formato.xlsx`)
  - `sheet_name`: nombre de la hoja donde se escribe
  - `output_dir`: carpeta de salida
  - `normalize_headers`: si se normalizan cabeceras para el matching
  - `trim_values`: si se recortan valores (strip)
  - `filename_template`: plantilla de nombre en modo `files`
  - `mappings`: mapeo de columnas del CSV (claves) a celdas del Excel (valores)
  - `familiares`: arreglo (se usa el primer objeto) con claves con sufijo 1..N y sus celdas (hasta 4 en el ejemplo)

## Cómo funciona el offset por bloque

- Se calcula automáticamente a partir de las celdas definidas en `mappings` (fila del entrevistado) y `familiares` (filas subsiguientes).
- Altura del bloque = (fila_máxima - fila_mínima + 1). Para el ejemplo, si el entrevistado está en la fila 8 y los familiares en 9..12, la altura es 5.
- Cada nuevo postulante se escribe desplazando todas las celdas esa altura de filas.

## Uso (Windows bash)

Instala dependencias (opcional si ya las tienes):

```bash
python -m pip install -r requirements.txt
```

Ejecuta en modo "single" (un solo archivo con todos los postulantes):

```bash
python main.py --config config.json --csv respuestas.csv --mode single --limit 3 --output salida_formato.xlsx
```

Ejecuta en modo "files" (un archivo por postulante):

```bash
python main.py --config config.json --csv respuestas.csv --mode files --limit 3
```

Los archivos se guardan en la carpeta `salidas/`.

## Notas

- Es importante que las claves de `mappings` y `familiares` correspondan a los nombres de columnas del CSV. El script normaliza cabeceras (minúsculas y espacios colapsados) en ambos lados para ser tolerante a diferencias menores.
- Si una celda está definida como rango (e.g., `J8:K8`), se escribe en la celda topleft (`J8`). Si el rango está realmente combinado en el template, Excel mostrará el valor correctamente.
- Para el campo `PARENTESCO` de la fila del entrevistado, si no hay valor en el CSV, se usa `POSTULANTE` por defecto.
- El número de familiares escritos por postulante se deduce de las claves con sufijo numérico en `familiares` (p. ej., `...1`, `...2`, `...3`, `...4`). Si en el CSV no hay datos para alguno, se omite esa línea.

## Troubleshooting

- Si cambia el nombre de las columnas en el CSV, asegúrate de ajustar las claves en `config.json` o desactiva `normalize_headers` si necesitas matching exacto.
- Si el script indica que no puede calcular el bloque, revisa que las celdas en `mappings` y `familiares` tengan referencias A1 válidas (como `B8`, `J9:M9`, etc.).
