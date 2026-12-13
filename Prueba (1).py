"""
Data Quality Tool - Pipeline ETL de Limpieza de Datos
======================================================
7 módulos para detectar y corregir problemas de calidad en datasets CSV/Excel.
"""

import sys
import os
import re
import logging
import argparse
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from thefuzz import fuzz

sys.stdout.reconfigure(encoding='utf-8')

# ─────────────────────────────────────────────
# MÓDULO 1: DuplicateDetector
# ─────────────────────────────────────────────
class DuplicateDetector:
    def __init__(self, fuzzy_threshold=85):
        self.fuzzy_threshold = fuzzy_threshold
        self.exact_removed = 0
        self.fuzzy_found = 0

    def remove_exact(self, df):
        before = len(df)
        df = df.drop_duplicates()
        self.exact_removed = before - len(df)
        return df

    def find_fuzzy(self, df, text_columns=None):
        if text_columns is None:
            text_columns = df.select_dtypes(include='object').columns.tolist()
        fuzzy_pairs = []
        values = df[text_columns[0]].fillna('').astype(str).tolist()
        for i in range(len(values)):
            for j in range(i + 1, len(values)):
                score = fuzz.token_sort_ratio(values[i], values[j])
                if score >= self.fuzzy_threshold and values[i] != values[j] and values[i] != '' and values[j] != '':
                    fuzzy_pairs.append({
                        'fila_1': i,
                        'fila_2': j,
                        'valor_1': values[i],
                        'valor_2': values[j],
                        'similitud': score
                    })
                    self.fuzzy_found += 1
        return fuzzy_pairs

    def run(self, df):
        df = self.remove_exact(df.copy())
        fuzzy = self.find_fuzzy(df)
        return df, fuzzy


# ─────────────────────────────────────────────
# MÓDULO 2: DateStandardizer
# ─────────────────────────────────────────────
class DateStandardizer:
    FORMATS = [
        '%d/%m/%Y', '%Y/%m/%d', '%d-%m-%Y', '%Y-%m-%d',
        '%d.%m.%Y', '%Y.%m.%d', '%Y%m%d',
        '%d %B %Y', '%B %d %Y', '%d %b %Y',
        '%d de %B de %Y'
    ]
    MONTHS_ES = {
        'enero': 'January', 'febrero': 'February', 'marzo': 'March',
        'abril': 'April', 'mayo': 'May', 'junio': 'June',
        'julio': 'July', 'agosto': 'August', 'septiembre': 'September',
        'octubre': 'October', 'noviembre': 'November', 'diciembre': 'December'
    }

    def __init__(self):
        self.converted = 0
        self.failed = 0

    def _translate(self, val):
        for es, en in self.MONTHS_ES.items():
            val = val.lower().replace(es, en)
        return val

    def _parse(self, val):
        val = str(val).strip()
        if not val or val in ('nan', 'NaT', ''):
            return None
        val_t = self._translate(val)
        for fmt in self.FORMATS:
            try:
                return datetime.strptime(val_t, fmt).strftime('%Y-%m-%d')
            except (ValueError, TypeError):
                continue
        return None

    def run(self, df):
        df = df.copy()
        for col in df.columns:
            if any(k in col.lower() for k in ['fecha', 'date', 'nacimiento', 'inicio', 'fin']):
                new_vals = []
                for v in df[col]:
                    parsed = self._parse(v)
                    if parsed:
                        self.converted += 1
                        new_vals.append(parsed)
                    else:
                        if str(v).strip() not in ('', 'nan'):
                            self.failed += 1
                        new_vals.append(v)
                df[col] = new_vals
        return df


# ─────────────────────────────────────────────
# MÓDULO 3: SpecialCharCleaner
# ─────────────────────────────────────────────
class SpecialCharCleaner:
    PATTERN = re.compile(r'[$%&#@*\x00-\x1f\x7f-\x9f]')

    def __init__(self):
        self.cleaned = 0

    def _clean(self, val):
        if not isinstance(val, str):
            return val
        new_val = self.PATTERN.sub('', val).strip()
        if new_val != val:
            self.cleaned += 1
        return new_val

    def run(self, df):
        df = df.copy()
        for col in df.select_dtypes(include='object').columns:
            df[col] = df[col].apply(self._clean)
        return df


# ─────────────────────────────────────────────
# MÓDULO 4: NumericCleaner
# ─────────────────────────────────────────────
class NumericCleaner:
    def __init__(self):
        self.converted = 0

    def _extract_number(self, val):
        if pd.isna(val) or str(val).strip() == '':
            return val
        s = str(val)
        # Si tiene punto como separador de miles (1.234.567) → quitar puntos
        if re.match(r'^\$?[\d.]+$', s.replace(',', '').replace('$', '').strip()):
            s = s.replace('.', '').replace('$', '').replace(',', '')
        else:
            s = s.replace('$', '').replace(',', '').replace('.', '')
        # Extraer solo dígitos y punto decimal
        match = re.search(r'[-+]?\d+\.?\d*', s)
        if match:
            try:
                result = float(match.group())
                self.converted += 1
                return result
            except ValueError:
                return val
        return val

    def run(self, df, numeric_cols=None):
        df = df.copy()
        if numeric_cols is None:
            numeric_cols = [c for c in df.columns if any(
                k in c.lower() for k in ['salario', 'salary', 'edad', 'age', 'monto', 'valor', 'precio']
            )]
        for col in numeric_cols:
            if col in df.columns:
                df[col] = df[col].apply(self._extract_number)
        return df


# ─────────────────────────────────────────────
# MÓDULO 5: TextStandardizer
# ─────────────────────────────────────────────
class TextStandardizer:
    def __init__(self, case='title', replace_map=None):
        self.case = case
        self.replace_map = replace_map or {}
        self.normalized = 0

    def _normalize(self, val):
        if not isinstance(val, str):
            return val
        original = val
        val = ' '.join(val.split())  # colapsar espacios múltiples
        for old, new in self.replace_map.items():
            val = val.replace(old, new)
        if self.case == 'title':
            val = val.title()
        elif self.case == 'upper':
            val = val.upper()
        elif self.case == 'lower':
            val = val.lower()
        if val != original:
            self.normalized += 1
        return val

    def run(self, df, text_cols=None):
        df = df.copy()
        if text_cols is None:
            text_cols = [c for c in df.select_dtypes(include='object').columns
                         if not any(k in c.lower() for k in ['email', 'correo', 'fecha', 'date'])]
        for col in text_cols:
            df[col] = df[col].apply(self._normalize)
        return df


# ─────────────────────────────────────────────
# MÓDULO 6: QualityMetrics
# ─────────────────────────────────────────────
class QualityMetrics:
    def score(self, df):
        total = df.shape[0] * df.shape[1]
        if total == 0:
            return 0.0
        nulls = df.isnull().sum().sum() + (df == '').sum().sum()
        return round((1 - nulls / total) * 100, 2)

    def nulls_by_column(self, df):
        result = {}
        for col in df.columns:
            n = df[col].isnull().sum() + (df[col] == '').sum()
            result[col] = int(n)
        return result

    def run(self, df_before, df_after):
        return {
            'score_antes': self.score(df_before),
            'score_despues': self.score(df_after),
            'filas_antes': len(df_before),
            'filas_despues': len(df_after),
            'nulos_antes': self.nulls_by_column(df_before),
            'nulos_despues': self.nulls_by_column(df_after)
        }


# ─────────────────────────────────────────────
# MÓDULO 7: DataQualityPipeline
# ─────────────────────────────────────────────
class DataQualityPipeline:
    def __init__(self):
        self.audit_log = []
        logging.basicConfig(
            filename=f'data_quality_log_{datetime.now().strftime("%Y%m%d_%H%M%S")}.txt',
            level=logging.INFO,
            format='%(asctime)s - %(message)s',
            encoding='utf-8'
        )

    def _log(self, msg):
        print(msg)
        logging.info(msg)
        self.audit_log.append(msg)

    def _read(self, path):
        if isinstance(path, pd.DataFrame):
            return path.copy()
        ext = os.path.splitext(str(path))[1].lower()
        if ext == '.csv':
            return pd.read_csv(path, encoding='utf-8', dtype=str)
        elif ext in ('.xlsx', '.xls'):
            return pd.read_excel(path, dtype=str)
        else:
            raise ValueError(f"Formato no soportado: {ext}")

    def _export(self, df_clean, metrics, fuzzy_pairs, output_path):
        wb = Workbook()

        # Hoja 1: Datos Limpios
        ws1 = wb.active
        ws1.title = 'Datos Limpios'
        header_fill = PatternFill('solid', fgColor='1F4E79')
        header_font = Font(bold=True, color='FFFFFF')
        for c_idx, col in enumerate(df_clean.columns, 1):
            cell = ws1.cell(row=1, column=c_idx, value=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')
        for r_idx, row in enumerate(df_clean.itertuples(index=False), 2):
            for c_idx, val in enumerate(row, 1):
                ws1.cell(row=r_idx, column=c_idx, value=val)

        # Hoja 2: Auditoría
        ws2 = wb.create_sheet('Auditoría')
        ws2.append(['Paso', 'Detalle'])
        for entry in self.audit_log:
            ws2.append(['Pipeline', entry])
        if fuzzy_pairs:
            ws2.append([''])
            ws2.append(['Duplicados Difusos Detectados', ''])
            ws2.append(['Fila 1', 'Fila 2', 'Valor 1', 'Valor 2', 'Similitud %'])
            for fp in fuzzy_pairs:
                ws2.append([fp['fila_1'], fp['fila_2'], fp['valor_1'], fp['valor_2'], fp['similitud']])

        # Hoja 3: Métricas
        ws3 = wb.create_sheet('Métricas')
        ws3.append(['Métrica', 'Valor'])
        ws3.append(['Score Calidad Antes', f"{metrics['score_antes']}%"])
        ws3.append(['Score Calidad Después', f"{metrics['score_despues']}%"])
        ws3.append(['Mejora', f"+{round(metrics['score_despues'] - metrics['score_antes'], 2)}%"])
        ws3.append(['Filas Antes', metrics['filas_antes']])
        ws3.append(['Filas Después', metrics['filas_despues']])
        ws3.append(['Registros Eliminados', metrics['filas_antes'] - metrics['filas_despues']])

        # Hoja 4: Nulos por Columna
        ws4 = wb.create_sheet('Nulos por Columna')
        ws4.append(['Columna', 'Nulos Antes', 'Nulos Después'])
        for col in df_clean.columns:
            ws4.append([
                col,
                metrics['nulos_antes'].get(col, 0),
                metrics['nulos_despues'].get(col, 0)
            ])

        wb.save(output_path)

    def run(self, input_path, output_path='datos_limpios.xlsx'):
        sep = '=' * 60
        self._log(sep)
        self._log('  DATA QUALITY PIPELINE - INICIO')
        self._log(sep)

        # EXTRACT
        self._log(f'[EXTRACT] Leyendo: {input_path}')
        df_original = self._read(input_path)
        df = df_original.copy()
        self._log(f'[INFO] Dataset: {len(df)} filas x {len(df.columns)} columnas')

        metrics_before = QualityMetrics().score(df)

        # TRANSFORM
        self._log('\n[TRANSFORM] Iniciando módulos...')

        m1 = DuplicateDetector()
        df, fuzzy_pairs = m1.run(df)
        self._log(f'  ✔ DuplicateDetector  → {m1.exact_removed} duplicados exactos eliminados | {m1.fuzzy_found} difusos detectados')

        m2 = DateStandardizer()
        df = m2.run(df)
        self._log(f'  ✔ DateStandardizer   → {m2.converted} fechas estandarizadas | {m2.failed} inválidas')

        m3 = SpecialCharCleaner()
        df = m3.run(df)
        self._log(f'  ✔ SpecialCharCleaner → {m3.cleaned} campos limpiados')

        m4 = NumericCleaner()
        df = m4.run(df)
        self._log(f'  ✔ NumericCleaner     → {m4.converted} valores numéricos extraídos')

        m5 = TextStandardizer(replace_map={'ACTIVO': 'Activo', 'activo': 'Activo'})
        df = m5.run(df)
        self._log(f'  ✔ TextStandardizer   → {m5.normalized} campos normalizados')

        # METRICS
        qm = QualityMetrics()
        metrics = qm.run(df_original, df)

        # LOAD
        self._log(f'\n[LOAD] Exportando → {output_path}')
        self._export(df, metrics, fuzzy_pairs, output_path)
        self._log(f'  ✔ {output_path} generado (4 hojas)')

        self._log(f'\n{sep}')
        self._log(f'  SCORE DE CALIDAD')
        self._log(f'  Antes:  {metrics["score_antes"]}%  →  Después: {metrics["score_despues"]}%  (+{round(metrics["score_despues"] - metrics["score_antes"], 2)}%)')
        self._log(f'{sep}\n')

        return df


# ─────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────
if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Data Quality Pipeline')
    parser.add_argument('--input', required=True, help='Archivo de entrada (CSV o Excel)')
    parser.add_argument('--output', default='datos_limpios.xlsx', help='Archivo de salida Excel')
    args = parser.parse_args()

    pipeline = DataQualityPipeline()
    pipeline.run(input_path=args.input, output_path=args.output)
