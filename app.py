"""
═══════════════════════════════════════════════════════════════════════════════
  CONCILIADOR BANCARIO SANTANDER — APP WEB
  Espacio de Innovación SRL
═══════════════════════════════════════════════════════════════════════════════
  Web app para conciliar el extracto del banco Santander contra el
  balance del sistema interno.

  Uso: streamlit run app.py
═══════════════════════════════════════════════════════════════════════════════
"""

import io
import re
from datetime import datetime, timedelta

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ════════════════════════════════════════════════════════════════════════════
# CONFIGURACIÓN
# ════════════════════════════════════════════════════════════════════════════

COLORES = {
    'CONCILIADO':           'C6EFCE',
    'CONCILIADO_FECHA_DIF': 'FFEB9C',
    'CONCILIADO_AGRUPADO':  'BDD7EE',
    'CONCILIADO_BLOQUE':    'D9E1F2',
    'SIN_CONCILIAR':        'FFC7CE',
}

HEADER_FILL = PatternFill('solid', start_color='1F4E79')
SUBHEADER_FILL = PatternFill('solid', start_color='2E75B6')
HEADER_FONT = Font(bold=True, color='FFFFFF', name='Arial', size=11)
THIN = Side(border_style='thin', color='B4B4B4')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CONT_FORMAT = '_-$ #,##0.00_-;[Red]-$ #,##0.00;_-$ "-"??_-'

PATRONES_IMPUESTOS = {
    'LEY_25413':      r'impuesto ley 25\.?413',
    'SIRCREB':        r'sircreb',
    'IIBB_TUCUMAN':   r'adel iibb tucuman|iibb tucuman',
    'IIBB_CABA':      r'percepcion ingresos brutos caba|iibb caba',
    'IVA_21':         r'iva 21%',
    'IVA_10_5':       r'iva 10[,.]5%',
    'SELLOS':         r'impuesto de sellos',
    'COMISION':       r'comision',
    'INTERES_DESC':   r'cobro de interes por descubierto|interes por descubierto',
}

NOMBRES_CAT = {
    'LEY_25413':    'Impuesto Ley 25.413 (IDC)',
    'SIRCREB':      'SIRCREB',
    'IIBB_TUCUMAN': 'IIBB Tucumán',
    'IIBB_CABA':    'Percepción IIBB CABA',
    'IVA_21':       'IVA 21%',
    'IVA_10_5':     'IVA 10,5%',
    'SELLOS':       'Impuesto de Sellos',
    'COMISION':     'Comisiones bancarias',
    'INTERES_DESC': 'Interés por descubierto',
}


# ════════════════════════════════════════════════════════════════════════════
# LECTURA DE ARCHIVOS
# ════════════════════════════════════════════════════════════════════════════

def _parsear_importe_arg(s):
    """Convierte '228.399,00' o '-2.949,45' (formato argentino) a float."""
    if pd.isna(s):
        return None
    s = str(s).strip()
    if s == '' or s.lower() == 'nan':
        return None
    # Formato argentino: punto miles + coma decimal
    s = s.replace('.', '').replace(',', '.')
    try:
        return float(s)
    except Exception:
        return None


def _detectar_formato(file_bytes):
    """Detecta si es xlsx real, xls binario antiguo, o TSV/HTML disfrazado de xls."""
    # XLSX real (zip que empieza con PK)
    if file_bytes[:2] == b'PK':
        return 'xlsx'
    # XLS binario antiguo
    if file_bytes[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        return 'xls_binario'
    # HTML disfrazado
    head = file_bytes[:200].lower()
    if b'<html' in head or b'<table' in head or b'<!doctype' in head:
        return 'html'
    # Si nada de lo anterior, asumimos texto plano (TSV/CSV)
    return 'tsv'


def leer_extracto_banco(file_bytes):
    """
    Lee el extracto del banco. Soporta tres formatos:
    1. Excel real (.xlsx) con headers en cualquier fila
    2. Archivo .xls binario antiguo
    3. Archivo .xls "falso" que es en realidad TSV (formato Santander Argentina online)
    """
    formato = _detectar_formato(file_bytes)

    # ── Formato TSV (caso típico Santander descarga rápida) ──
    if formato == 'tsv':
        # Probar varios encodings y números de filas a saltar
        for encoding in ['ISO-8859-1', 'utf-8', 'latin-1', 'cp1252']:
            for skip in range(0, 10):
                try:
                    df = pd.read_csv(
                        io.BytesIO(file_bytes),
                        sep='\t', encoding=encoding, skiprows=skip,
                        engine='python', on_bad_lines='skip'
                    )
                    df.columns = [str(c).strip() for c in df.columns]
                    if 'Fecha' in df.columns and 'Importe' in df.columns:
                        # Parsear importe formato argentino
                        df['Importe'] = df['Importe'].apply(_parsear_importe_arg)
                        # Parsear fecha (formato D/M/YYYY o DD/MM/YYYY)
                        df['Fecha'] = pd.to_datetime(df['Fecha'], dayfirst=True, errors='coerce')
                        df = df[df['Fecha'].notna() & df['Importe'].notna()].copy()
                        if 'Concepto' in df.columns:
                            df['Concepto'] = df['Concepto'].astype(str).str.strip()
                        else:
                            df['Concepto'] = ''
                        return df[['Fecha', 'Concepto', 'Importe']].reset_index(drop=True)
                except Exception:
                    continue
        raise ValueError(
            "El archivo parece ser TSV/CSV pero no se pudieron encontrar las columnas "
            "'Fecha' e 'Importe'. Verificá que el archivo descargado del banco esté completo."
        )

    # ── Formato HTML disfrazado ──
    if formato == 'html':
        try:
            tables = pd.read_html(io.BytesIO(file_bytes), encoding='ISO-8859-1', decimal=',', thousands='.')
            for df in tables:
                df.columns = [str(c).strip() for c in df.columns]
                if 'Fecha' in df.columns and 'Importe' in df.columns:
                    df['Importe'] = pd.to_numeric(df['Importe'], errors='coerce')
                    df['Fecha'] = pd.to_datetime(df['Fecha'], dayfirst=True, errors='coerce')
                    df = df[df['Fecha'].notna() & df['Importe'].notna()].copy()
                    df['Concepto'] = df.get('Concepto', '').astype(str).str.strip()
                    return df[['Fecha', 'Concepto', 'Importe']].reset_index(drop=True)
        except Exception as e:
            raise ValueError(f"No se pudo leer el archivo HTML del banco: {e}")
        raise ValueError("No se encontraron columnas 'Fecha' e 'Importe' en el HTML")

    # ── Formato Excel (xlsx o xls binario) ──
    for header_row in range(0, 15):
        try:
            df = pd.read_excel(io.BytesIO(file_bytes), header=header_row)
            df.columns = [str(c).strip() for c in df.columns]
            if 'Fecha' in df.columns and 'Importe' in df.columns:
                df = df[df['Fecha'].notna()].copy()
                df['Fecha'] = pd.to_datetime(df['Fecha'], errors='coerce')
                df = df[df['Fecha'].notna()].copy()
                df['Importe'] = pd.to_numeric(df['Importe'], errors='coerce')
                df = df[df['Importe'].notna()].copy()
                df['Concepto'] = df['Concepto'].astype(str).str.strip() if 'Concepto' in df.columns else ''
                return df[['Fecha', 'Concepto', 'Importe']].reset_index(drop=True)
        except Exception:
            continue

    raise ValueError(
        "No se encontraron columnas 'Fecha' e 'Importe' en el extracto bancario. "
        "Formatos soportados: .xlsx, .xls, archivos TSV con extensión .xls."
    )


def leer_balance_sistema(file_bytes):
    for header_row in range(0, 10):
        try:
            df = pd.read_excel(io.BytesIO(file_bytes), header=header_row)
            df.columns = [str(c).strip() for c in df.columns]
            if 'Fecha' in df.columns and ('Debe' in df.columns or 'Haber' in df.columns):
                break
        except Exception:
            continue
    else:
        raise ValueError("No se encontraron columnas 'Fecha' y 'Debe/Haber' en el balance")

    df['Fecha'] = pd.to_datetime(df['Fecha'], dayfirst=True, errors='coerce')
    df = df[df['Fecha'].notna()].copy()
    df['Debe'] = pd.to_numeric(df.get('Debe', 0), errors='coerce').fillna(0)
    df['Haber'] = pd.to_numeric(df.get('Haber', 0), errors='coerce').fillna(0)
    df['Importe'] = df['Debe'] - df['Haber']
    df['Concepto'] = df.get('Leyenda', '').astype(str).str.strip()
    df['Comprobante'] = df.get('Comprobante', '').fillna('').astype(str)
    return df[['Fecha', 'Concepto', 'Importe', 'Comprobante']].reset_index(drop=True)


def categorizar_impuesto(concepto):
    c = str(concepto).lower()
    for cat, pattern in PATRONES_IMPUESTOS.items():
        if re.search(pattern, c):
            return cat
    return None


# ════════════════════════════════════════════════════════════════════════════
# CONCILIACIÓN
# ════════════════════════════════════════════════════════════════════════════

def conciliar(banco, sistema):
    banco = banco.copy()
    sistema = sistema.copy()

    banco['matched_with'] = -1
    sistema['matched_with'] = -1
    banco['estado'] = 'SIN_CONCILIAR'
    sistema['estado'] = 'SIN_CONCILIAR'
    banco['dias_dif'] = None
    sistema['dias_dif'] = None
    banco['nota'] = ''
    sistema['nota'] = ''
    banco['categoria_impuesto'] = banco['Concepto'].apply(categorizar_impuesto)

    # Pasada 1: match exacto
    for i, b in banco.iterrows():
        if b['matched_with'] != -1:
            continue
        cand = sistema[(sistema['matched_with'] == -1) &
                       (sistema['Fecha'] == b['Fecha']) &
                       (sistema['Importe'].round(2) == round(b['Importe'], 2))]
        if len(cand) > 0:
            s_idx = cand.index[0]
            banco.at[i, 'matched_with'] = s_idx
            sistema.at[s_idx, 'matched_with'] = i
            banco.at[i, 'estado'] = 'CONCILIADO'
            sistema.at[s_idx, 'estado'] = 'CONCILIADO'
            banco.at[i, 'dias_dif'] = 0
            sistema.at[s_idx, 'dias_dif'] = 0

    # Pasada 2: ±3 días
    for i, b in banco.iterrows():
        if b['matched_with'] != -1:
            continue
        cand = sistema[(sistema['matched_with'] == -1) &
                       (sistema['Importe'].round(2) == round(b['Importe'], 2)) &
                       (sistema['Fecha'] >= b['Fecha'] - timedelta(days=3)) &
                       (sistema['Fecha'] <= b['Fecha'] + timedelta(days=3))]
        if len(cand) > 0:
            cand = cand.copy()
            cand['delta'] = (cand['Fecha'] - b['Fecha']).abs()
            cand = cand.sort_values('delta')
            s_idx = cand.index[0]
            dias = (sistema.at[s_idx, 'Fecha'] - b['Fecha']).days
            banco.at[i, 'matched_with'] = s_idx
            sistema.at[s_idx, 'matched_with'] = i
            banco.at[i, 'estado'] = 'CONCILIADO_FECHA_DIF'
            sistema.at[s_idx, 'estado'] = 'CONCILIADO_FECHA_DIF'
            banco.at[i, 'dias_dif'] = dias
            sistema.at[s_idx, 'dias_dif'] = dias
            banco.at[i, 'nota'] = f'Match con dif. de {dias} día(s)'
            sistema.at[s_idx, 'nota'] = f'Match con dif. de {dias} día(s)'

    # Pasada 2.5: importe único
    for i, b in banco.iterrows():
        if b['matched_with'] != -1:
            continue
        cand = sistema[(sistema['matched_with'] == -1) &
                       (sistema['Importe'].round(2) == round(b['Importe'], 2))]
        if len(cand) == 1:
            s_idx = cand.index[0]
            dias = (sistema.at[s_idx, 'Fecha'] - b['Fecha']).days
            banco.at[i, 'matched_with'] = s_idx
            sistema.at[s_idx, 'matched_with'] = i
            banco.at[i, 'estado'] = 'CONCILIADO_FECHA_DIF'
            sistema.at[s_idx, 'estado'] = 'CONCILIADO_FECHA_DIF'
            banco.at[i, 'dias_dif'] = dias
            sistema.at[s_idx, 'dias_dif'] = dias
            banco.at[i, 'nota'] = f'Match por monto único (dif. {dias} días)'
            sistema.at[s_idx, 'nota'] = f'Match por monto único (dif. {dias} días)'

    # Pasada 3a: SIRCREB
    sb_idx = banco[(banco['estado'] == 'SIN_CONCILIAR') &
                   (banco['Concepto'].str.contains('sircreb', case=False, na=False))].index
    ss_idx = sistema[(sistema['estado'] == 'SIN_CONCILIAR') &
                     (sistema['Concepto'].str.contains('sircreb', case=False, na=False))].index
    if len(ss_idx) == 1:
        s_idx = ss_idx[0]
        if abs(banco.loc[sb_idx, 'Importe'].sum() - sistema.at[s_idx, 'Importe']) < 0.5:
            for b_idx in sb_idx:
                banco.at[b_idx, 'estado'] = 'CONCILIADO_AGRUPADO'
                banco.at[b_idx, 'matched_with'] = s_idx
                banco.at[b_idx, 'nota'] = 'Agrupado en sistema como "Sircreb"'
            sistema.at[s_idx, 'estado'] = 'CONCILIADO_AGRUPADO'
            sistema.at[s_idx, 'nota'] = f'Agrupa {len(sb_idx)} retenciones SIRCREB del banco'

    # Pasada 3b: Sueldos
    sb_idx = banco[(banco['estado'] == 'SIN_CONCILIAR') &
                   (banco['Concepto'].str.contains(r'pago haberes|pago de haberes',
                                                    case=False, regex=True, na=False))].index
    ss_idx = sistema[(sistema['estado'] == 'SIN_CONCILIAR') &
                     (sistema['Concepto'].str.contains(r'sueldos|haberes',
                                                        case=False, regex=True, na=False))].index
    if len(ss_idx) == 1:
        s_idx = ss_idx[0]
        if abs(banco.loc[sb_idx, 'Importe'].sum() - sistema.at[s_idx, 'Importe']) < 0.5:
            for b_idx in sb_idx:
                banco.at[b_idx, 'estado'] = 'CONCILIADO_AGRUPADO'
                banco.at[b_idx, 'matched_with'] = s_idx
                banco.at[b_idx, 'nota'] = 'Agrupado en sistema como "Pago sueldos"'
            sistema.at[s_idx, 'estado'] = 'CONCILIADO_AGRUPADO'
            sistema.at[s_idx, 'nota'] = f'Agrupa {len(sb_idx)} pagos de haberes del banco'

    # Pasada 4: Bloque préstamos
    sin_b = banco[banco['estado'] == 'SIN_CONCILIAR']
    sin_s = sistema[sistema['estado'] == 'SIN_CONCILIAR']
    diff_bloque = sin_b['Importe'].sum() - sin_s['Importe'].sum()

    if abs(diff_bloque) < 1:
        for b_idx in sin_b.index:
            banco.at[b_idx, 'estado'] = 'CONCILIADO_BLOQUE'
            banco.at[b_idx, 'nota'] = 'Bloque préstamos+impuestos. Sistema agrupa como CUOTA + OTR.'
        for s_idx in sin_s.index:
            sistema.at[s_idx, 'estado'] = 'CONCILIADO_BLOQUE'
            sistema.at[s_idx, 'nota'] = 'Bloque préstamos+impuestos. Banco lo desglosa por cuota e impuesto.'

    return banco, sistema


# ════════════════════════════════════════════════════════════════════════════
# GENERACIÓN DEL EXCEL
# ════════════════════════════════════════════════════════════════════════════

def generar_excel(banco, sistema, periodo_str=''):
    wb = Workbook()

    ingresos_banco = banco[banco['Importe'] > 0]['Importe'].sum()
    egresos_banco = banco[banco['Importe'] < 0]['Importe'].sum()
    total_banco = banco['Importe'].sum()
    ingresos_sistema = sistema[sistema['Importe'] > 0]['Importe'].sum()
    egresos_sistema = sistema[sistema['Importe'] < 0]['Importe'].sum()
    total_sistema = sistema['Importe'].sum()

    # ── HOJA 1: RESUMEN ──
    ws = wb.active
    ws.title = 'RESUMEN'
    ws['A1'] = 'CONCILIACIÓN BANCARIA'
    ws['A1'].font = Font(bold=True, size=16, color='1F4E79', name='Arial')
    ws.merge_cells('A1:D1')
    ws['A2'] = 'ESPACIO DE INNOVACION SRL — Banco Santander'
    ws['A2'].font = Font(size=10, italic=True, name='Arial')
    ws.merge_cells('A2:D2')
    ws['A3'] = f'Período: {periodo_str} · Generado: {datetime.now().strftime("%d/%m/%Y %H:%M")}'
    ws['A3'].font = Font(size=9, italic=True, color='808080', name='Arial')
    ws.merge_cells('A3:D3')

    ws['A5'] = 'TOTALES POR FUENTE'
    ws['A5'].font = HEADER_FONT
    ws['A5'].fill = HEADER_FILL
    ws.merge_cells('A5:D5')

    for i, h in enumerate(['Concepto', 'Banco (extracto)', 'Sistema interno', 'Diferencia']):
        c = ws.cell(row=6, column=i+1, value=h)
        c.font = Font(bold=True, color='FFFFFF', name='Arial')
        c.fill = SUBHEADER_FILL
        c.alignment = Alignment(horizontal='center')
        c.border = BORDER

    filas = [
        ('Ingresos (créditos)', ingresos_banco, ingresos_sistema),
        ('Egresos (débitos)', egresos_banco, egresos_sistema),
        ('NETO del período', total_banco, total_sistema),
    ]
    for i, (lbl, vb, vs) in enumerate(filas):
        r = 7 + i
        es_neto = lbl == 'NETO del período'
        ws.cell(row=r, column=1, value=lbl).font = Font(bold=es_neto, name='Arial')
        ws.cell(row=r, column=2, value=vb).number_format = CONT_FORMAT
        ws.cell(row=r, column=3, value=vs).number_format = CONT_FORMAT
        ws.cell(row=r, column=4, value=f'=B{r}-C{r}').number_format = CONT_FORMAT
        for col in range(1, 5):
            ws.cell(row=r, column=col).border = BORDER
            if es_neto:
                ws.cell(row=r, column=col).fill = PatternFill('solid', start_color='F2F2F2')
                ws.cell(row=r, column=col).font = Font(bold=True, name='Arial')

    ws['A12'] = 'ESTADO DE CONCILIACIÓN'
    ws['A12'].font = HEADER_FONT
    ws['A12'].fill = HEADER_FILL
    ws.merge_cells('A12:D12')

    for i, h in enumerate(['Estado', 'Mov. Banco', 'Mov. Sistema', 'Descripción']):
        c = ws.cell(row=13, column=i+1, value=h)
        c.font = Font(bold=True, color='FFFFFF', name='Arial')
        c.fill = SUBHEADER_FILL
        c.alignment = Alignment(horizontal='center')
        c.border = BORDER

    estados_desc = [
        ('CONCILIADO', 'Match exacto fecha + monto'),
        ('CONCILIADO_FECHA_DIF', 'Mismo monto, fecha distinta (±3 días o monto único)'),
        ('CONCILIADO_AGRUPADO', 'Banco desglosa, sistema agrupa (SIRCREB, sueldos)'),
        ('CONCILIADO_BLOQUE', 'Bloque préstamos+impuestos'),
        ('SIN_CONCILIAR', 'Sin contraparte — REVISAR'),
    ]
    for i, (est, desc) in enumerate(estados_desc):
        r = 14 + i
        cb = (banco['estado'] == est).sum()
        cs = (sistema['estado'] == est).sum()
        ws.cell(row=r, column=1, value=est).font = Font(name='Arial')
        ws.cell(row=r, column=1).fill = PatternFill('solid', start_color=COLORES[est])
        ws.cell(row=r, column=2, value=cb).alignment = Alignment(horizontal='center')
        ws.cell(row=r, column=3, value=cs).alignment = Alignment(horizontal='center')
        ws.cell(row=r, column=4, value=desc).font = Font(name='Arial', size=9)
        for col in range(1, 5):
            ws.cell(row=r, column=col).border = BORDER

    r = 14 + len(estados_desc)
    ws.cell(row=r, column=1, value='TOTAL').font = Font(bold=True, name='Arial')
    ws.cell(row=r, column=2, value=f'=SUM(B14:B{r-1})').alignment = Alignment(horizontal='center')
    ws.cell(row=r, column=3, value=f'=SUM(C14:C{r-1})').alignment = Alignment(horizontal='center')
    for col in range(1, 5):
        ws.cell(row=r, column=col).fill = PatternFill('solid', start_color='F2F2F2')
        ws.cell(row=r, column=col).font = Font(bold=True, name='Arial')
        ws.cell(row=r, column=col).border = BORDER

    dif_neta = total_banco - total_sistema
    sin_concil_b = (banco['estado'] == 'SIN_CONCILIAR').sum()
    sin_concil_s = (sistema['estado'] == 'SIN_CONCILIAR').sum()

    ws['A22'] = 'CONCLUSIÓN'
    ws['A22'].font = HEADER_FONT
    ws['A22'].fill = HEADER_FILL
    ws.merge_cells('A22:D22')

    if abs(dif_neta) < 1 and sin_concil_b == 0 and sin_concil_s == 0:
        msg, color = '✓ CONCILIACIÓN OK — todo cuadra', '00B050'
    elif abs(dif_neta) < 1:
        msg, color = '⚠ NETO CUADRA pero hay partidas sin conciliar — revisar', 'B7791F'
    else:
        msg, color = '✗ HAY DIFERENCIAS — requiere revisión', 'C00000'

    ws['A23'] = msg
    ws['A23'].font = Font(bold=True, size=14, color=color, name='Arial')
    ws.merge_cells('A23:D23')
    ws['A24'] = (f'Diferencia neta: $ {dif_neta:,.2f}  |  '
                 f'Sin conciliar — Banco: {sin_concil_b}, Sistema: {sin_concil_s}')
    ws['A24'].font = Font(name='Arial')
    ws.merge_cells('A24:D24')

    for col_letter, w in [('A', 30), ('B', 22), ('C', 22), ('D', 50)]:
        ws.column_dimensions[col_letter].width = w

    # ── HOJA 2: SIN_CONCILIAR ──
    sin_b = banco[banco['estado'] == 'SIN_CONCILIAR'].copy()
    sin_b['fuente'] = 'BANCO'
    sin_s = sistema[sistema['estado'] == 'SIN_CONCILIAR'].copy()
    sin_s['fuente'] = 'SISTEMA'
    sin = pd.concat([
        sin_b[['fuente', 'Fecha', 'Concepto', 'Importe', 'nota']],
        sin_s[['fuente', 'Fecha', 'Concepto', 'Importe', 'nota']]
    ], ignore_index=True)

    ws = wb.create_sheet('SIN_CONCILIAR')
    if len(sin) == 0:
        ws['A1'] = '✓ NO HAY PARTIDAS SIN CONCILIAR'
        ws['A1'].font = Font(bold=True, size=14, color='00B050', name='Arial')
        ws.merge_cells('A1:F1')
    else:
        for i, h in enumerate(['Fuente', 'Fecha', 'Concepto', 'Importe', 'Notas']):
            c = ws.cell(row=1, column=i+1, value=h)
            c.font = HEADER_FONT
            c.fill = HEADER_FILL
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border = BORDER
        ws.row_dimensions[1].height = 28

        for r_idx, (_, row) in enumerate(sin.iterrows(), start=2):
            ws.cell(row=r_idx, column=1, value=row['fuente'])
            c = ws.cell(row=r_idx, column=2, value=row['Fecha'])
            c.number_format = 'DD/MM/YYYY'
            c.alignment = Alignment(horizontal='center')
            ws.cell(row=r_idx, column=3, value=row['Concepto']).alignment = Alignment(wrap_text=True, vertical='top')
            ws.cell(row=r_idx, column=4, value=row['Importe']).number_format = CONT_FORMAT
            ws.cell(row=r_idx, column=5, value=row['nota']).alignment = Alignment(wrap_text=True, vertical='top')
            for c_idx in range(1, 6):
                ws.cell(row=r_idx, column=c_idx).font = Font(name='Arial', size=10)
                ws.cell(row=r_idx, column=c_idx).border = BORDER
                ws.cell(row=r_idx, column=c_idx).fill = PatternFill('solid', start_color=COLORES['SIN_CONCILIAR'])

        ws.auto_filter.ref = f'A1:E{len(sin)+1}'
        ws.freeze_panes = 'A2'

    for col_letter, w in [('A', 12), ('B', 12), ('C', 60), ('D', 16), ('E', 30)]:
        ws.column_dimensions[col_letter].width = w

    # ── HOJA 3: IMPUESTOS_BANCO ──
    impuestos = banco[banco['categoria_impuesto'].notna()].copy()
    impuestos = impuestos.sort_values(['categoria_impuesto', 'Fecha'])

    ws = wb.create_sheet('IMPUESTOS_BANCO')
    ws['A1'] = 'IMPUESTOS Y COMISIONES IDENTIFICADOS EN EL EXTRACTO'
    ws['A1'].font = Font(bold=True, size=14, color='1F4E79', name='Arial')
    ws.merge_cells('A1:F1')
    ws['A2'] = ('Movimientos categorizados como impuestos, comisiones, percepciones e '
                'intereses por descubierto.')
    ws['A2'].font = Font(italic=True, size=10, name='Arial')
    ws.merge_cells('A2:F2')

    ws['A4'] = 'TOTAL POR CATEGORÍA'
    ws['A4'].font = HEADER_FONT
    ws['A4'].fill = HEADER_FILL
    ws.merge_cells('A4:C4')
    for i, h in enumerate(['Categoría', 'Cantidad', 'Total']):
        c = ws.cell(row=5, column=i+1, value=h)
        c.font = Font(bold=True, color='FFFFFF', name='Arial')
        c.fill = SUBHEADER_FILL
        c.alignment = Alignment(horizontal='center')
        c.border = BORDER

    if len(impuestos) > 0:
        resumen_cat = impuestos.groupby('categoria_impuesto').agg(
            cantidad=('Importe', 'count'), total=('Importe', 'sum')
        ).sort_values('total')
        for i, (cat, row) in enumerate(resumen_cat.iterrows(), start=6):
            ws.cell(row=i, column=1, value=NOMBRES_CAT.get(cat, cat))
            ws.cell(row=i, column=2, value=int(row['cantidad'])).alignment = Alignment(horizontal='center')
            ws.cell(row=i, column=3, value=row['total']).number_format = CONT_FORMAT
            for c in range(1, 4):
                ws.cell(row=i, column=c).border = BORDER

        total_row = 6 + len(resumen_cat)
        ws.cell(row=total_row, column=1, value='TOTAL').font = Font(bold=True, name='Arial')
        ws.cell(row=total_row, column=2, value=f'=SUM(B6:B{total_row-1})').alignment = Alignment(horizontal='center')
        c = ws.cell(row=total_row, column=3, value=f'=SUM(C6:C{total_row-1})')
        c.number_format = CONT_FORMAT
        c.font = Font(bold=True, name='Arial')
        for c_idx in range(1, 4):
            ws.cell(row=total_row, column=c_idx).fill = PatternFill('solid', start_color='F2F2F2')
            ws.cell(row=total_row, column=c_idx).border = BORDER
            ws.cell(row=total_row, column=c_idx).font = Font(bold=True, name='Arial')

        detalle_start = total_row + 3
        ws.cell(row=detalle_start, column=1, value='DETALLE COMPLETO').font = HEADER_FONT
        ws.cell(row=detalle_start, column=1).fill = HEADER_FILL
        ws.merge_cells(start_row=detalle_start, start_column=1,
                       end_row=detalle_start, end_column=6)

        for i, h in enumerate(['Categoría', 'Fecha', 'Concepto', 'Importe', 'Estado', 'Notas']):
            c = ws.cell(row=detalle_start+1, column=i+1, value=h)
            c.font = Font(bold=True, color='FFFFFF', name='Arial')
            c.fill = SUBHEADER_FILL
            c.alignment = Alignment(horizontal='center')
            c.border = BORDER

        for r_idx, (_, row) in enumerate(impuestos.iterrows(), start=detalle_start+2):
            ws.cell(row=r_idx, column=1, value=NOMBRES_CAT.get(row['categoria_impuesto'], row['categoria_impuesto']))
            ws.cell(row=r_idx, column=2, value=row['Fecha']).number_format = 'DD/MM/YYYY'
            ws.cell(row=r_idx, column=3, value=row['Concepto']).alignment = Alignment(wrap_text=True, vertical='top')
            ws.cell(row=r_idx, column=4, value=row['Importe']).number_format = CONT_FORMAT
            ws.cell(row=r_idx, column=5, value=row['estado'])
            ws.cell(row=r_idx, column=6, value=row['nota']).alignment = Alignment(wrap_text=True, vertical='top')
            fill = PatternFill('solid', start_color=COLORES.get(row['estado'], 'FFFFFF'))
            for c_idx in range(1, 7):
                ws.cell(row=r_idx, column=c_idx).font = Font(name='Arial', size=9)
                ws.cell(row=r_idx, column=c_idx).border = BORDER
                ws.cell(row=r_idx, column=c_idx).fill = fill

    for col_letter, w in [('A', 25), ('B', 12), ('C', 50), ('D', 16), ('E', 22), ('F', 35)]:
        ws.column_dimensions[col_letter].width = w

    # ── HOJA 4: CONCILIADOS ──
    matches = []
    for _, b in banco.iterrows():
        if b['estado'] in ('CONCILIADO', 'CONCILIADO_FECHA_DIF', 'CONCILIADO_AGRUPADO') and b['matched_with'] != -1:
            s = sistema.loc[b['matched_with']]
            matches.append({
                'fecha_banco': b['Fecha'], 'concepto_banco': b['Concepto'],
                'importe_banco': b['Importe'], 'fecha_sistema': s['Fecha'],
                'concepto_sistema': s['Concepto'], 'importe_sistema': s['Importe'],
                'diferencia': b['Importe'] - s['Importe'], 'estado': b['estado'],
                'nota': b['nota'],
            })
    df_match = pd.DataFrame(matches)
    if len(df_match) > 0:
        df_match = df_match.sort_values('fecha_banco').reset_index(drop=True)

    ws = wb.create_sheet('CONCILIADOS')
    headers = ['Fecha Banco', 'Concepto Banco', 'Importe Banco', 'Fecha Sistema',
               'Concepto Sistema', 'Importe Sistema', 'Diferencia', 'Estado', 'Notas']
    for i, h in enumerate(headers):
        c = ws.cell(row=1, column=i+1, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = BORDER
    ws.row_dimensions[1].height = 28

    for r_idx, (_, row) in enumerate(df_match.iterrows(), start=2):
        ws.cell(row=r_idx, column=1, value=row['fecha_banco']).number_format = 'DD/MM/YYYY'
        ws.cell(row=r_idx, column=2, value=row['concepto_banco']).alignment = Alignment(wrap_text=True, vertical='top')
        ws.cell(row=r_idx, column=3, value=row['importe_banco']).number_format = CONT_FORMAT
        ws.cell(row=r_idx, column=4, value=row['fecha_sistema']).number_format = 'DD/MM/YYYY'
        ws.cell(row=r_idx, column=5, value=row['concepto_sistema']).alignment = Alignment(wrap_text=True, vertical='top')
        ws.cell(row=r_idx, column=6, value=row['importe_sistema']).number_format = CONT_FORMAT
        ws.cell(row=r_idx, column=7, value=row['diferencia']).number_format = CONT_FORMAT
        ws.cell(row=r_idx, column=8, value=row['estado'])
        ws.cell(row=r_idx, column=9, value=row['nota']).alignment = Alignment(wrap_text=True, vertical='top')
        fill = PatternFill('solid', start_color=COLORES.get(row['estado'], 'FFFFFF'))
        for c_idx in range(1, 10):
            ws.cell(row=r_idx, column=c_idx).font = Font(name='Arial', size=9)
            ws.cell(row=r_idx, column=c_idx).border = BORDER
            ws.cell(row=r_idx, column=c_idx).fill = fill

    if len(df_match) > 0:
        ws.auto_filter.ref = f'A1:I{len(df_match)+1}'
        ws.freeze_panes = 'A2'

    for col_letter, w in [('A', 12), ('B', 50), ('C', 16), ('D', 12),
                            ('E', 50), ('F', 16), ('G', 14), ('H', 22), ('I', 35)]:
        ws.column_dimensions[col_letter].width = w

    # ── HOJA 5: BLOQUE_PRESTAMOS ──
    bloque_b = banco[banco['estado'] == 'CONCILIADO_BLOQUE'].copy().sort_values('Fecha')
    bloque_s = sistema[sistema['estado'] == 'CONCILIADO_BLOQUE'].copy().sort_values('Fecha')

    ws = wb.create_sheet('BLOQUE_PRESTAMOS')
    ws['A1'] = 'BLOQUE PRÉSTAMOS + IMPUESTOS'
    ws['A1'].font = Font(bold=True, size=14, color='1F4E79', name='Arial')
    ws.merge_cells('A1:H1')
    ws['A2'] = ('Sistema agrupa cada préstamo como CUOTA+OTR. Banco lo desglosa en cobros, '
                'intereses, IVA, sellos, percepciones e IIBB. Los totales cuadran.')
    ws['A2'].font = Font(italic=True, size=10, name='Arial')
    ws['A2'].alignment = Alignment(wrap_text=True, vertical='top')
    ws.merge_cells('A2:H2')
    ws.row_dimensions[2].height = 35

    ws['A4'] = 'BANCO (desglosado)'
    ws['A4'].font = Font(bold=True, color='FFFFFF', name='Arial')
    ws['A4'].fill = HEADER_FILL
    ws.merge_cells('A4:C4')
    ws['E4'] = 'SISTEMA (agrupado)'
    ws['E4'].font = Font(bold=True, color='FFFFFF', name='Arial')
    ws['E4'].fill = HEADER_FILL
    ws.merge_cells('E4:G4')

    for i, h in enumerate(['Fecha', 'Concepto', 'Importe']):
        for col_offset in [0, 4]:
            c = ws.cell(row=5, column=i+1+col_offset, value=h)
            c.font = Font(bold=True, color='FFFFFF', name='Arial')
            c.fill = SUBHEADER_FILL
            c.alignment = Alignment(horizontal='center')
            c.border = BORDER

    fill_bloque = PatternFill('solid', start_color=COLORES['CONCILIADO_BLOQUE'])
    for i, (_, row) in enumerate(bloque_b.iterrows(), start=6):
        ws.cell(row=i, column=1, value=row['Fecha']).number_format = 'DD/MM/YYYY'
        ws.cell(row=i, column=2, value=row['Concepto']).alignment = Alignment(wrap_text=True, vertical='top')
        ws.cell(row=i, column=3, value=row['Importe']).number_format = CONT_FORMAT
        for c in range(1, 4):
            ws.cell(row=i, column=c).font = Font(name='Arial', size=9)
            ws.cell(row=i, column=c).border = BORDER
            ws.cell(row=i, column=c).fill = fill_bloque

    for i, (_, row) in enumerate(bloque_s.iterrows(), start=6):
        ws.cell(row=i, column=5, value=row['Fecha']).number_format = 'DD/MM/YYYY'
        ws.cell(row=i, column=6, value=row['Concepto']).alignment = Alignment(wrap_text=True, vertical='top')
        ws.cell(row=i, column=7, value=row['Importe']).number_format = CONT_FORMAT
        for c in range(5, 8):
            ws.cell(row=i, column=c).font = Font(name='Arial', size=9)
            ws.cell(row=i, column=c).border = BORDER
            ws.cell(row=i, column=c).fill = fill_bloque

    if len(bloque_b) > 0 or len(bloque_s) > 0:
        total_row = 6 + max(len(bloque_b), len(bloque_s)) + 1
        if len(bloque_b) > 0:
            ws.cell(row=total_row, column=2, value='TOTAL BANCO:').font = Font(bold=True, name='Arial')
            c = ws.cell(row=total_row, column=3, value=f'=SUM(C6:C{6+len(bloque_b)-1})')
            c.number_format = CONT_FORMAT
            c.font = Font(bold=True, name='Arial')
        if len(bloque_s) > 0:
            ws.cell(row=total_row, column=6, value='TOTAL SIST:').font = Font(bold=True, name='Arial')
            c = ws.cell(row=total_row, column=7, value=f'=SUM(G6:G{6+len(bloque_s)-1})')
            c.number_format = CONT_FORMAT
            c.font = Font(bold=True, name='Arial')

    for col_letter, w in [('A', 12), ('B', 50), ('C', 16), ('D', 3),
                            ('E', 12), ('F', 50), ('G', 16)]:
        ws.column_dimensions[col_letter].width = w

    # ── HOJAS 6 y 7: DETALLE ──
    def hoja_detalle(name, df, columnas_extra=None):
        ws = wb.create_sheet(name)
        cols = ['Fecha', 'Concepto', 'Importe', 'Estado', 'Días Dif', 'Notas']
        if columnas_extra:
            cols += columnas_extra
        widths = [12, 55, 16, 22, 10, 35] + ([18] * len(columnas_extra or []))

        for i, h in enumerate(cols):
            c = ws.cell(row=1, column=i+1, value=h)
            c.font = HEADER_FONT
            c.fill = HEADER_FILL
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border = BORDER
        ws.row_dimensions[1].height = 28

        df_sorted = df.sort_values('Fecha').reset_index(drop=True)
        for r_idx, (_, row) in enumerate(df_sorted.iterrows(), start=2):
            ws.cell(row=r_idx, column=1, value=row['Fecha']).number_format = 'DD/MM/YYYY'
            ws.cell(row=r_idx, column=2, value=row['Concepto']).alignment = Alignment(wrap_text=True, vertical='top')
            ws.cell(row=r_idx, column=3, value=row['Importe']).number_format = CONT_FORMAT
            ws.cell(row=r_idx, column=4, value=row['estado'])
            dd = row.get('dias_dif', None)
            ws.cell(row=r_idx, column=5, value=dd if pd.notna(dd) else '').alignment = Alignment(horizontal='center')
            ws.cell(row=r_idx, column=6, value=row['nota']).alignment = Alignment(wrap_text=True, vertical='top')
            if columnas_extra:
                for j, ce in enumerate(columnas_extra):
                    val = row.get(ce.lower(), row.get(ce, ''))
                    if pd.isna(val):
                        val = ''
                    ws.cell(row=r_idx, column=7+j, value=val)

            fill = PatternFill('solid', start_color=COLORES.get(row['estado'], 'FFFFFF'))
            for c_idx in range(1, len(cols)+1):
                ws.cell(row=r_idx, column=c_idx).font = Font(name='Arial', size=9)
                ws.cell(row=r_idx, column=c_idx).border = BORDER
                ws.cell(row=r_idx, column=c_idx).fill = fill

        for i, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(i+1)].width = w

        if len(df_sorted) > 0:
            ws.auto_filter.ref = f'A1:{get_column_letter(len(cols))}{len(df_sorted)+1}'
            ws.freeze_panes = 'A2'

    hoja_detalle('DETALLE_BANCO', banco, columnas_extra=['Categoría'])
    hoja_detalle('DETALLE_SISTEMA', sistema, columnas_extra=['Comprobante'])

    orden = ['RESUMEN', 'SIN_CONCILIAR', 'IMPUESTOS_BANCO', 'CONCILIADOS',
             'BLOQUE_PRESTAMOS', 'DETALLE_BANCO', 'DETALLE_SISTEMA']
    wb._sheets = [wb[n] for n in orden if n in wb.sheetnames]

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ════════════════════════════════════════════════════════════════════════════
# INTERFAZ STREAMLIT
# ════════════════════════════════════════════════════════════════════════════

st.set_page_config(
    page_title="Conciliador Bancario Santander",
    page_icon="🏦",
    layout="wide",
)

# CSS custom
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(90deg, #1F4E79 0%, #2E75B6 100%);
        padding: 2rem;
        border-radius: 10px;
        color: white;
        margin-bottom: 2rem;
    }
    .main-header h1 {
        margin: 0;
        font-size: 2rem;
    }
    .main-header p {
        margin: 0.5rem 0 0 0;
        opacity: 0.9;
    }
    .metric-card {
        background: #F5F5F5;
        padding: 1rem;
        border-radius: 8px;
        border-left: 4px solid #1F4E79;
    }
    .stDownloadButton button {
        background-color: #1F4E79;
        color: white;
        font-weight: bold;
        padding: 0.75rem 2rem;
    }
</style>
""", unsafe_allow_html=True)

# Header
st.markdown("""
<div class="main-header">
    <h1>🏦 Conciliador Bancario Santander</h1>
    <p>Espacio de Innovación SRL · Cono Sur</p>
</div>
""", unsafe_allow_html=True)

# Instrucciones
with st.expander("ℹ️ Cómo usar esta app"):
    st.markdown("""
    **Paso 1:** Subí el extracto del banco Santander (Excel descargado del homebanking).

    **Paso 2:** Subí el balance general del sistema interno (cuenta Santander).

    **Paso 3:** Apretá **"Generar conciliación"** y descargá el Excel.

    El Excel incluye:
    - **RESUMEN** — Totales, ingresos, egresos, diferencia
    - **SIN_CONCILIAR** — Partidas que requieren atención (en rojo)
    - **IMPUESTOS_BANCO** — Todos los impuestos del banco categorizados (Ley 25.413, SIRCREB, IIBB, IVA, sellos, comisiones, intereses)
    - **CONCILIADOS** — Movimientos matcheados uno-a-uno
    - **BLOQUE_PRESTAMOS** — Cuotas desglosadas vs agrupadas
    - **DETALLE_BANCO / DETALLE_SISTEMA** — Vista completa coloreada
    """)

# Selectores
col1, col2 = st.columns(2)

with col1:
    st.subheader("1️⃣ Extracto del banco")
    file_banco = st.file_uploader(
        "Excel descargado del homebanking de Santander",
        type=['xlsx', 'xls'],
        key='banco'
    )
    if file_banco:
        st.success(f"✓ {file_banco.name}")

with col2:
    st.subheader("2️⃣ Balance del sistema interno")
    file_sistema = st.file_uploader(
        "Excel del balance general (cuenta Santander)",
        type=['xlsx', 'xls'],
        key='sistema'
    )
    if file_sistema:
        st.success(f"✓ {file_sistema.name}")

st.markdown("---")

# Botón ejecutar
if file_banco and file_sistema:
    if st.button("▶️ Generar conciliación", type='primary', use_container_width=True):
        try:
            with st.spinner("Procesando archivos..."):
                # Leer
                banco = leer_extracto_banco(file_banco.read())
                sistema = leer_balance_sistema(file_sistema.read())

                # Período
                fechas = pd.concat([banco['Fecha'], sistema['Fecha']])
                periodo = f"{fechas.min().strftime('%d/%m/%Y')} al {fechas.max().strftime('%d/%m/%Y')}"

                # Conciliar
                banco_c, sistema_c = conciliar(banco, sistema)

                # Generar Excel
                excel_bytes = generar_excel(banco_c, sistema_c, periodo_str=periodo)

            # Métricas
            st.success("✓ Conciliación generada exitosamente")

            col_a, col_b, col_c, col_d = st.columns(4)

            ingresos = banco_c[banco_c['Importe'] > 0]['Importe'].sum()
            egresos = banco_c[banco_c['Importe'] < 0]['Importe'].sum()
            neto = banco_c['Importe'].sum()
            dif = banco_c['Importe'].sum() - sistema_c['Importe'].sum()

            with col_a:
                st.metric("📈 Ingresos", f"$ {ingresos:,.0f}")
            with col_b:
                st.metric("📉 Egresos", f"$ {egresos:,.0f}")
            with col_c:
                st.metric("💰 Neto del período", f"$ {neto:,.0f}")
            with col_d:
                st.metric("⚖️ Diferencia banco vs sistema",
                          f"$ {dif:,.2f}",
                          delta="OK" if abs(dif) < 1 else "Revisar",
                          delta_color="normal" if abs(dif) < 1 else "inverse")

            # Estado
            sin_b = (banco_c['estado'] == 'SIN_CONCILIAR').sum()
            sin_s = (sistema_c['estado'] == 'SIN_CONCILIAR').sum()

            if abs(dif) < 1 and sin_b == 0 and sin_s == 0:
                st.success(f"🎯 **Período {periodo}** — Conciliación perfecta. "
                            f"Todos los movimientos cuadran al centavo.")
            elif abs(dif) < 1:
                st.warning(f"⚠️ Período {periodo} — Neto cuadra pero hay {sin_b + sin_s} "
                            f"partidas sin conciliar. Mirar la hoja SIN_CONCILIAR.")
            else:
                st.error(f"❌ Período {periodo} — Diferencia neta de $ {dif:,.2f}. "
                          f"Sin conciliar: Banco {sin_b}, Sistema {sin_s}.")

            # Distribución de matches
            st.subheader("Estado de los movimientos")
            col1, col2 = st.columns(2)

            with col1:
                st.markdown("**Banco (extracto)**")
                dist_b = banco_c['estado'].value_counts().reset_index()
                dist_b.columns = ['Estado', 'Cantidad']
                st.dataframe(dist_b, hide_index=True, use_container_width=True)

            with col2:
                st.markdown("**Sistema interno**")
                dist_s = sistema_c['estado'].value_counts().reset_index()
                dist_s.columns = ['Estado', 'Cantidad']
                st.dataframe(dist_s, hide_index=True, use_container_width=True)

            # Impuestos
            impuestos = banco_c[banco_c['categoria_impuesto'].notna()]
            if len(impuestos) > 0:
                st.subheader("💸 Impuestos y comisiones del banco")
                resumen = impuestos.groupby('categoria_impuesto').agg(
                    Cantidad=('Importe', 'count'),
                    Total=('Importe', 'sum')
                ).sort_values('Total').reset_index()
                resumen['categoria_impuesto'] = resumen['categoria_impuesto'].map(NOMBRES_CAT)
                resumen.columns = ['Categoría', 'Cantidad', 'Total ($)']
                resumen['Total ($)'] = resumen['Total ($)'].apply(lambda x: f"$ {x:,.2f}")
                st.dataframe(resumen, hide_index=True, use_container_width=True)

            # Descarga
            st.markdown("---")
            ts = datetime.now().strftime('%Y%m%d_%H%M')
            st.download_button(
                label="📥 Descargar Excel conciliado",
                data=excel_bytes,
                file_name=f'Conciliacion_Santander_{ts}.xlsx',
                mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                use_container_width=True,
            )

        except Exception as e:
            st.error(f"❌ Error procesando los archivos: {e}")
            st.exception(e)

else:
    st.info("👆 Subí los dos archivos para comenzar")

# Footer
st.markdown("---")
st.caption("Conciliador Bancario Santander v1.0 · Espacio de Innovación SRL")
