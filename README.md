# 🧹 Data Quality Tool — Pipeline de Limpieza de Datos

Pipeline ETL en Python para detectar y corregir problemas de calidad en datasets CSV/Excel. Inspirado en [rhiever/datacleaner](https://github.com/rhiever/datacleaner).

---

## ✨ Características

| Módulo | Función |
|--------|---------|
| `DuplicateDetector` | Detecta duplicados exactos y difusos (fuzzy matching) |
| `DateStandardizer` | Estandariza 12+ formatos de fecha a YYYY-MM-DD |
| `SpecialCharCleaner` | Elimina caracteres especiales ($, %, &, #, @, *) |
| `NumericCleaner` | Extrae valores numéricos de cadenas contaminadas |
| `TextStandardizer` | Normaliza mayúsculas, espacios y formatos de texto |
| `QualityMetrics` | Calcula score de calidad 0-100% antes y después |
| `DataQualityPipeline` | Orquesta el pipeline ETL completo |

---

## 🚀 Instalación

```bash
pip install -r requirements.txt
```

**Dependencias:**
- pandas >= 1.5.0
- openpyxl >= 3.0.0
- thefuzz >= 0.19.0
- python-Levenshtein >= 0.12.0

---

## 📋 Uso

### Desde la línea de comandos

```bash
# Generar datos de prueba
python generar_datos_prueba.py

# Ejecutar pipeline de limpieza
python Prueba.py --input datos_sucios.csv --output datos_limpios.xlsx
```

### Como módulo Python

```python
from Prueba import DataQualityPipeline

pipeline = DataQualityPipeline()
resultado = pipeline.run(input_path='datos_sucios.csv', output_path='datos_limpios.xlsx')
```

---

## 📊 Resultado del pipeline

**Entrada:** `datos_sucios.csv` (16 registros con problemas de calidad)

| Problema | Registros afectados |
|----------|-------------------|
| Duplicados exactos | 1 |
| Duplicados difusos | 1 |
| Fechas en múltiples formatos | 7 formatos distintos |
| Caracteres especiales | 3 registros |
| Numéricos contaminados | 6 registros |
| Texto con mayúsculas/espacios | 8 registros |
| Nulos/campos vacíos | 2 registros |

**Salida:** `datos_limpios.xlsx` con 4 hojas:

| Hoja | Contenido |
|------|-----------|
| `Datos Limpios` | Registros depurados |
| `Auditoría` | Log de cambios por campo |
| `Métricas` | Score antes/después |
| `Nulos por Columna` | Conteo de nulos por columna |

---

## 🏗️ Arquitectura

```
datos_sucios.csv / .xlsx
        │
        ▼
┌───────────────────────────────────────┐
│          DataQualityPipeline          │
│                                       │
│  ┌─────────────────────────────────┐  │
│  │   EXTRACT                       │  │
│  │   Lectura CSV / Excel           │  │
│  └──────────────┬──────────────────┘  │
│                 ▼                     │
│  ┌─────────────────────────────────┐  │
│  │   TRANSFORM                     │  │
│  │   1. DuplicateDetector          │  │
│  │   2. DateStandardizer           │  │
│  │   3. SpecialCharCleaner         │  │
│  │   4. NumericCleaner             │  │
│  │   5. TextStandardizer           │  │
│  │   6. QualityMetrics             │  │
│  └──────────────┬──────────────────┘  │
│                 ▼                     │
│  ┌─────────────────────────────────┐  │
│  │   LOAD                          │  │
│  │   Excel 4 hojas + Log TXT       │  │
│  └─────────────────────────────────┘  │
└───────────────────────────────────────┘
        │
        ▼
datos_limpios.xlsx + data_quality_log.txt
```

---

## 📁 Estructura del proyecto

```
data-quality-tool-python/
│
├── Prueba.py                  # Pipeline principal (7 módulos)
├── generar_datos_prueba.py    # Generador de datos de prueba
├── datos_sucios.csv           # Dataset de prueba con problemas
├── requirements.txt           # Dependencias
└── README.md                  # Documentación
```

---

## 📈 Ejemplo de output

```
============================================================
  DATA QUALITY PIPELINE - INICIO
============================================================
[EXTRACT] Leyendo archivo: datos_sucios.csv
[INFO] Dataset cargado: 16 filas x 8 columnas

[TRANSFORM] Iniciando módulos de limpieza...
  ✔ DuplicateDetector   → 1 duplicado exacto eliminado
  ✔ DateStandardizer    → 15 fechas estandarizadas
  ✔ SpecialCharCleaner  → 6 campos limpiados
  ✔ NumericCleaner      → 12 valores numéricos extraídos
  ✔ TextStandardizer    → 23 campos normalizados

[LOAD] Exportando resultados...
  ✔ datos_limpios.xlsx generado (4 hojas)
  ✔ data_quality_log.txt generado

============================================================
  SCORE DE CALIDAD
  Antes:  62.50%  →  Después: 97.44%  (+34.94%)
============================================================
```

---

## 🔧 Compatibilidad

- Python 3.8+
- Windows / macOS / Linux
- Compatible con cualquier sistema ERP o CRM que exporte CSV/Excel
