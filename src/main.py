import os
import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter

MESES_ES = {
    1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril', 5: 'Mayo', 6: 'Junio',
    7: 'Julio', 8: 'Agosto', 9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
}

COLUMNAS_MONEDA = ['IVA', 'Total', 'Base']
FORMATO_COP = '"$"#,##0'


def _procesar_prefijo_folio(fila):
    prefijo = str(fila['Prefijo']).strip() if pd.notnull(fila['Prefijo']) and str(fila['Prefijo']).strip() != 'nan' else ''
    folio = str(fila['Folio']).strip() if pd.notnull(fila['Folio']) and str(fila['Folio']).strip() != 'nan' else ''

    if prefijo.endswith('.0'):
        prefijo = prefijo[:-2]
    if folio.endswith('.0'):
        folio = folio[:-2]

    if not prefijo:
        return folio.zfill(10)
    return f"{prefijo}{folio}"


def es_formato_xls_antiguo(ruta_archivo):
    return ruta_archivo.lower().endswith('.xls')


def convertir_a_xlsx(ruta_xls):
    libro_origen = pd.ExcelFile(ruta_xls, engine='xlrd')

    base, _ = os.path.splitext(ruta_xls)
    ruta_xlsx = f"{base}_convertido.xlsx"

    with pd.ExcelWriter(ruta_xlsx, engine='openpyxl') as writer:
        for hoja in libro_origen.sheet_names:
            df = libro_origen.parse(hoja)
            df.to_excel(writer, sheet_name=hoja, index=False)

    return ruta_xlsx


def listar_hojas(ruta_archivo):
    workbook = openpyxl.load_workbook(ruta_archivo, read_only=True)
    hojas = workbook.sheetnames
    workbook.close()
    return hojas


def obtener_vista_previa(ruta_archivo, hoja, filas=20):
    df = pd.read_excel(ruta_archivo, sheet_name=hoja)
    return df.head(filas)


def generar_hoja_auditoria(ruta_archivo, hoja_origen, nombre_hoja_nueva):
    df_origen = pd.read_excel(ruta_archivo, sheet_name=hoja_origen)
    df_nuevo = pd.DataFrame()

    df_nuevo['Prefijo_Folio'] = df_origen.apply(_procesar_prefijo_folio, axis=1)

    fechas = pd.to_datetime(df_origen['Fecha Emisión'], dayfirst=True)
    df_nuevo['Fecha Emisión'] = fechas.apply(
        lambda x: f"{MESES_ES[x.month]}-{x.strftime('%d-%Y')}" if pd.notnull(x) else ''
    )

    df_nuevo['NIT Emisor'] = df_origen['NIT Emisor']
    df_nuevo['Tipo de documento'] = df_origen['Tipo de documento']
    df_nuevo['CUFE/CUDE'] = df_origen['CUFE/CUDE']
    df_nuevo['Folio'] = df_origen['Folio']
    df_nuevo['Prefijo'] = df_origen['Prefijo']
    df_nuevo['Divisa'] = df_origen['Nombre Receptor']
    df_nuevo['Terceros'] = df_origen['Nombre Emisor']

    df_nuevo['IVA'] = pd.to_numeric(df_origen['IVA'], errors='coerce').fillna(0)
    df_nuevo['Total'] = pd.to_numeric(df_origen['Total'], errors='coerce').fillna(0)
    df_nuevo['Base'] = df_nuevo['Total'] - df_nuevo['IVA']

    with pd.ExcelWriter(ruta_archivo, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        df_nuevo.to_excel(writer, sheet_name=nombre_hoja_nueva, index=False)

    _aplicar_formato(ruta_archivo, nombre_hoja_nueva)

    return df_nuevo


def _aplicar_formato(ruta_archivo, nombre_hoja_nueva):
    workbook = openpyxl.load_workbook(ruta_archivo)
    hoja = workbook[nombre_hoja_nueva]

    for col_num in range(1, hoja.max_column + 1):
        nombre_col = hoja.cell(row=1, column=col_num).value
        if nombre_col in COLUMNAS_MONEDA:
            for fila in range(2, hoja.max_row + 1):
                hoja.cell(row=fila, column=col_num).number_format = FORMATO_COP

    for columna in hoja.columns:
        max_longitud = 0
        letra_columna = get_column_letter(columna[0].column)

        for celda in columna:
            valor = str(celda.value or '')
            if celda.number_format == FORMATO_COP and celda.row > 1:
                valor = f"$ {valor}"
            if len(valor) > max_longitud:
                max_longitud = len(valor)

        hoja.column_dimensions[letra_columna].width = max(max_longitud + 4, 12)

    workbook.save(ruta_archivo)


NOMBRE_HOJA_AUD_COMP = 'AUD-COMP'
NOMBRE_HOJA_AUD_VS_CONT = 'AUD VS CONT'


def generar_hoja_aud_vs_cont(ruta_archivo, hoja_origen, df_aud_comp, nombre_hoja_nueva=NOMBRE_HOJA_AUD_VS_CONT):
    df_origen = pd.read_excel(ruta_archivo, sheet_name=hoja_origen)
    df_nuevo = pd.DataFrame()

    df_nuevo['Prefijo_Folio'] = df_origen.apply(_procesar_prefijo_folio, axis=1)

    fechas = pd.to_datetime(df_origen['Fecha Emisión'], dayfirst=True)
    df_nuevo['Fecha Emisión'] = fechas.apply(
        lambda x: f"{MESES_ES[x.month]}-{x.strftime('%d-%Y')}" if pd.notnull(x) else ''
    )

    df_nuevo['NIT Emisor'] = df_origen['NIT Emisor']
    df_nuevo['Tipo de documento'] = df_origen['Tipo de documento']
    df_nuevo['CUFE/CUDE'] = df_origen['CUFE/CUDE']
    df_nuevo['Folio'] = df_origen['Folio']
    df_nuevo['Prefijo'] = df_origen['Prefijo']
    df_nuevo['Divisa'] = df_origen['Nombre Receptor']
    df_nuevo['Terceros'] = df_origen['Nombre Emisor']

    df_nuevo['IVA'] = pd.to_numeric(df_origen['IVA'], errors='coerce').fillna(0)
    df_nuevo['Total'] = pd.to_numeric(df_origen['Total'], errors='coerce').fillna(0)
    df_nuevo['Base'] = df_nuevo['Total'] - df_nuevo['IVA']

    with pd.ExcelWriter(ruta_archivo, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        df_nuevo.to_excel(writer, sheet_name=nombre_hoja_nueva, index=False)

    _aplicar_formato(ruta_archivo, nombre_hoja_nueva)

    return df_nuevo


def ejecutar_flujo_completo(ruta_archivo, hoja_origen, nombre_hoja_aud_comp=NOMBRE_HOJA_AUD_COMP):
    df_aud_comp = generar_hoja_auditoria(ruta_archivo, hoja_origen, nombre_hoja_aud_comp)
    df_aud_vs_cont = generar_hoja_aud_vs_cont(ruta_archivo, hoja_origen, df_aud_comp)
    return df_aud_comp, df_aud_vs_cont