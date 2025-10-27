# Llenado de formato.xlsx desde respuestas.csv

Este proyecto toma un archivo `respuestas.csv` (exportado de tu formulario) y llena el `formato.xlsx` según las reglas definidas en `config.json`.

Soporta dos modos de salida:
- Modo single (por defecto): escribe todos los postulantes en una misma hoja, uno debajo del otro, respetando la altura del bloque (entrevistado + familiares) y usando la siguiente fila disponible para el siguiente postulante.
- Modo files: genera un archivo Excel por cada fila del CSV, usando el `filename_template` de `config.json`.

## Requisitos

- Python 3.9+
- Paquetes del `requirements.txt`:
  - pandas
  - openpyxl
  - pywin32 (solo si usas el motor "excel" para preservar validaciones)
  - requests (no se usa directamente aquí, pero está en la base)
  - Pillow (no se usa directamente aquí)
 - Para el motor "excel": Microsoft Excel instalado (Windows).

## Archivos

- `config.json`: Configuración con:
  - `template_path`: ruta del template (e.g., `formato.xlsx`)
  - `sheet_name`: nombre de la hoja donde se escribe
  - `output_dir`: carpeta de salida
  - `normalize_headers`: si se normalizan cabeceras para el matching
  - `trim_values`: si se recortan valores (strip)
  - `filename_template`: plantilla de nombre en modo `files`
  - `engine` (opcional): `openpyxl` (rápido) o `excel` (preserva validaciones)
  - `mappings`: mapeo de columnas del CSV (claves) a celdas del Excel (valores)
  - `familiares`: arreglo (se usa el primer objeto) con claves con sufijo 1..N y sus celdas (hasta 4 en el ejemplo)

## Cómo funciona el offset por bloque

- El alto del bloque se fija como: 1 (entrevistado) + N familiares (N es el máximo sufijo numérico encontrado en `familiares`, p. ej. 4).
- Siempre se reservan los N slots de familiares (aunque falten datos) para que el siguiente postulante inicie después del 4º familiar del anterior.
- El desplazamiento de cada bloque se calcula relativo a la fila mínima declarada en `config.json` (anclaje estable).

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

### Elegir motor de escritura

- Motor por defecto: `openpyxl`.
- Si necesitas preservar listas, validaciones y controles del template, usa el motor `excel` (requiere Microsoft Excel):

```bash
python main.py --config config.json --csv respuestas.csv --mode single --engine excel --output salida_formato.xlsx
```

También puedes fijarlo en `config.json` con: `"engine": "excel"`.

Los archivos se guardan en la carpeta `salidas/`.

## Notas

- Es importante que las claves de `mappings` y `familiares` correspondan a los nombres de columnas del CSV. El script normaliza cabeceras (minúsculas y espacios colapsados) en ambos lados para ser tolerante a diferencias menores.
- Si una celda está definida como rango (e.g., `J8:K8`), se escribe en la celda topleft (`J8`). Si el rango está realmente combinado en el template, Excel mostrará el valor correctamente.
- Para el campo `PARENTESCO` de la fila del entrevistado, si no hay valor en el CSV, se usa `POSTULANTE` por defecto.
- El número de familiares escritos por postulante se deduce de las claves con sufijo numérico en `familiares` (p. ej., `...1`, `...2`, `...3`, `...4`). Si en el CSV no hay datos para alguno, se omite esa línea.

### Reglas de transformación aplicadas

- Familiares: `NOMBRES Y APELLIDOS{i}` se divide y escribe como:
  - J: primer nombre, K: segundo nombre, L: primer apellido, M: segundo apellido.
  - Soporta partículas como: de, del, la, las, los, y, van, von, da, do, dos, das, san, santa, mac, mc, bin, ibn.
- Postulante y familiares: `TIPO DOCUMENTO` / `TIPO DOC{i}`
  - Se respeta: CC, CE, TI, RC.
  - “Registro civil de nacimiento” → RC.
  - Otros valores → OTRA.
- Familiares: `SEGURIDAD SOCIAL{i}`
  - Escribe “SI” solo si el valor es exactamente “1 Régimen Subsidiado (Sisbén)”; en otro caso “NO”.
- Familiares: `PARENTESCO{i}`
  - Si contiene alguna variante de “cónyuge” (sin tildes/mayúsculas), se escribe “CONYUGUE”; en otro caso “FAMILIAR”.
- Postulante: `¿SU HOGAR ESTA INSCRITO EN EL SISBÉN?`
  - “NO SABE” → “NO”. Se conserva “SI” como “SI”.

## Troubleshooting

- Si cambia el nombre de las columnas en el CSV, asegúrate de ajustar las claves en `config.json` o desactiva `normalize_headers` si necesitas matching exacto.
- Si el script indica que no puede calcular el bloque, revisa que las celdas en `mappings` y `familiares` tengan referencias A1 válidas (como `B8`, `J9:M9`, etc.).
- Con `openpyxl`, Excel puede perder validaciones al guardar. Usa `--engine excel` para preservarlas.
