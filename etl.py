import pandas as pd
import os
import sys
import re
import unicodedata
import csv
import io
import json
import traceback

EMPRESA_MODELO_POR_DEFECTO = "EMPRESA_EJEMPLO_SPA"

CONFIGURACION_POR_DEFECTO = {
    "ruta_base": "C:/Ruta/A/Tus/Empresas",
    "empresa_modelo": EMPRESA_MODELO_POR_DEFECTO
}

PARAMETROS_EMPRESA_POR_DEFECTO = {
    "empresa": EMPRESA_MODELO_POR_DEFECTO,
    "cuenta_defecto": "3-01-05-01",
    "cuenta_iva": "1-01-12-01",
    "cuenta_proveedor": "2-01-04-07",
    "mapeo_tipo_doc": {
        "33": "01",
        "34": "04"
    },
    "rut_a_cuenta": {
        "76000000": "3-01-05-01"
    }
}


def obtener_directorio_ejecucion():
    """Obtiene la carpeta donde se encuentra el ejecutable (.exe) o el script .py."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def cargar_configuracion_general():
    """Carga únicamente la configuración global (ruta_base y empresa_modelo)."""
    ruta_config = os.path.join(obtener_directorio_ejecucion(), "config.json")
    if not os.path.exists(ruta_config):
        with open(ruta_config, "w", encoding="utf-8") as archivo:
            json.dump(CONFIGURACION_POR_DEFECTO, archivo, indent=4, ensure_ascii=False)
        print(f"Archivo de configuración creado en: {ruta_config}")
        return CONFIGURACION_POR_DEFECTO.copy()

    with open(ruta_config, "r", encoding="utf-8") as archivo:
        config_usuario = json.load(archivo)

    config_final = CONFIGURACION_POR_DEFECTO.copy()
    for clave in ["ruta_base", "empresa_modelo"]:
        if clave in config_usuario and str(config_usuario[clave]).strip():
            config_final[clave] = str(config_usuario[clave]).strip()

    return config_final


def cargar_base_empresa_modelo(ruta_base, nombre_empresa_modelo):
    """
    Carga los parámetros base desde el JSON de la empresa modelo configurada
    (ubicado en la carpeta Contable de esa empresa o junto al ejecutable),
    utilizando el diccionario genérico si el archivo aún no existe.
    """
    base = {
        "cuenta_defecto": PARAMETROS_EMPRESA_POR_DEFECTO["cuenta_defecto"],
        "cuenta_iva": PARAMETROS_EMPRESA_POR_DEFECTO["cuenta_iva"],
        "cuenta_proveedor": PARAMETROS_EMPRESA_POR_DEFECTO["cuenta_proveedor"],
        "mapeo_tipo_doc": dict(PARAMETROS_EMPRESA_POR_DEFECTO["mapeo_tipo_doc"]),
        "rut_a_cuenta": dict(PARAMETROS_EMPRESA_POR_DEFECTO["rut_a_cuenta"])
    }

    rutas_candidatas_modelo = [
        os.path.join(ruta_base, nombre_empresa_modelo, "Contable", f"{nombre_empresa_modelo}.json"),
        os.path.join(obtener_directorio_ejecucion(), f"{nombre_empresa_modelo}.json")
    ]

    for ruta_modelo in rutas_candidatas_modelo:
        if os.path.exists(ruta_modelo):
            with open(ruta_modelo, "r", encoding="utf-8") as archivo:
                datos_modelo = json.load(archivo)

            for clave in ["cuenta_defecto", "cuenta_iva", "cuenta_proveedor"]:
                if clave in datos_modelo and str(datos_modelo[clave]).strip():
                    base[clave] = str(datos_modelo[clave]).strip()

            if "mapeo_tipo_doc" in datos_modelo and isinstance(datos_modelo["mapeo_tipo_doc"], dict):
                base["mapeo_tipo_doc"].update(
                    {str(k): str(v) for k, v in datos_modelo["mapeo_tipo_doc"].items()}
                )

            if "rut_a_cuenta" in datos_modelo and isinstance(datos_modelo["rut_a_cuenta"], dict):
                for rut_clave, cuenta_valor in datos_modelo["rut_a_cuenta"].items():
                    rut_limpio = str(rut_clave).split('-')[0].strip()
                    if str(cuenta_valor).strip():
                        base["rut_a_cuenta"][rut_limpio] = str(cuenta_valor).strip()
            break

    return base


def localizar_archivo_json_empresa(nombre_empresa, ruta_directorio_contable):
    """
    Busca <NOMBRE_EMPRESA>.json en la carpeta Contable de la empresa o junto al ejecutable.
    Si no existe en ninguna ubicación, devuelve la ruta destino para crearlo automáticamente.
    """
    nombre_archivo = f"{nombre_empresa}.json"
    json_en_contable = os.path.join(ruta_directorio_contable, nombre_archivo)
    json_en_raiz_app = os.path.join(obtener_directorio_ejecucion(), nombre_archivo)

    if os.path.exists(json_en_contable):
        return json_en_contable, False
    if os.path.exists(json_en_raiz_app):
        return json_en_raiz_app, False

    return json_en_contable, True


def cargar_homologacion_empresa(nombre_empresa, ruta_directorio_contable, ruta_base, nombre_empresa_modelo):
    """
    Carga los parámetros contables de la empresa tomando como base la empresa modelo,
    complementando con la planilla Excel en Contable/ (si existe) y <NOMBRE_EMPRESA>.json.
    """
    parametros = cargar_base_empresa_modelo(ruta_base, nombre_empresa_modelo)

    # 1. Leer planilla Excel de cuentas en Contable/ (si existe)
    archivos_contables = [
        archivo for archivo in os.listdir(ruta_directorio_contable)
        if archivo.endswith(('.xlsx', '.xls'))
    ]
    if archivos_contables:
        ruta_archivo_contable = os.path.join(ruta_directorio_contable, archivos_contables[0])
        print(f"Leyendo archivo contable: {archivos_contables[0]}...")
        df_contable = pd.read_excel(ruta_archivo_contable)

        if 'RUT Fornecedor' in df_contable.columns and 'CUENTA CONTABLE' in df_contable.columns:
            df_contable['RUT_LIMPIO'] = (
                df_contable['RUT Fornecedor'].astype(str).str.split('-').str[0].str.strip()
            )
            for rut_clave, cuenta_valor in zip(df_contable['RUT_LIMPIO'], df_contable['CUENTA CONTABLE']):
                if pd.notnull(cuenta_valor) and str(cuenta_valor).strip() != '':
                    parametros["rut_a_cuenta"][rut_clave] = str(cuenta_valor).strip()
        else:
            print("Aviso: Las columnas 'RUT Fornecedor' o 'CUENTA CONTABLE' no fueron encontradas.")

    # 2. Buscar o crear <NOMBRE_EMPRESA>.json
    ruta_json_empresa, crear_nuevo = localizar_archivo_json_empresa(
        nombre_empresa, ruta_directorio_contable
    )

    if criar_nuevo := crear_nuevo:
        plantilla_empresa = {
            "empresa": nombre_empresa,
            "cuenta_defecto": parametros["cuenta_defecto"],
            "cuenta_iva": parametros["cuenta_iva"],
            "cuenta_proveedor": parametros["cuenta_proveedor"],
            "mapeo_tipo_doc": parametros["mapeo_tipo_doc"],
            "rut_a_cuenta": dict(parametros["rut_a_cuenta"])
        }
        with open(ruta_json_empresa, "w", encoding="utf-8") as archivo:
            json.dump(plantilla_empresa, archivo, indent=4, ensure_ascii=False)
        print(f"Archivo de empresa creado automáticamente: {ruta_json_empresa}")
    else:
        print(f"Cargando parámetros de la empresa desde: {ruta_json_empresa}")
        with open(ruta_json_empresa, "r", encoding="utf-8") as archivo:
            datos_empresa = json.load(archivo)

        for clave in ["cuenta_defecto", "cuenta_iva", "cuenta_proveedor"]:
            if clave in datos_empresa and str(datos_empresa[clave]).strip():
                parametros[clave] = str(datos_empresa[clave]).strip()

        if "mapeo_tipo_doc" in datos_empresa and isinstance(datos_empresa["mapeo_tipo_doc"], dict):
            parametros["mapeo_tipo_doc"].update(
                {str(k): str(v) for k, v in datos_empresa["mapeo_tipo_doc"].items()}
            )

        if "rut_a_cuenta" in datos_empresa and isinstance(datos_empresa["rut_a_cuenta"], dict):
            for rut_clave, cuenta_valor in datos_empresa["rut_a_cuenta"].items():
                rut_limpio = str(rut_clave).split('-')[0].strip()
                if str(cuenta_valor).strip():
                    parametros["rut_a_cuenta"][rut_limpio] = str(cuenta_valor).strip()

    return parametros


def limpiar_texto(texto):
    """Elimina acentos y caracteres especiales dejando solo letras, números y espacios."""
    if not isinstance(texto, str):
        texto = str(texto)
    texto_nfkd = unicodedata.normalize('NFKD', texto)
    sin_acentos = "".join([c for c in texto_nfkd if not unicodedata.combining(c)])
    return re.sub(r'[^a-zA-Z0-9\s]', '', sin_acentos).strip()


def sanitizar_ascii(valor):
    """Elimina acentos y caracteres no ASCII sin borrar separadores como '-' o '/'."""
    if pd.isna(valor):
        return ''
    cadena = str(valor)
    texto_nfkd = unicodedata.normalize('NFKD', cadena)
    sin_acentos = "".join([c for c in texto_nfkd if not unicodedata.combining(c)])
    return sin_acentos.encode('ascii', errors='ignore').decode('ascii')


def solicitar_ruta_trabajo(ruta_base):
    """Solicita al usuario la empresa, año, mes y tipo de libro, validando cada carpeta."""
    if not os.path.exists(ruta_base):
        print(f"Error: La ruta base configurada no existe:\n{ruta_base}")
        print("Ajuste 'ruta_base' en el archivo config.json.")
        return None, None, None

    while True:
        nombre_empresa = input("¿Cuál es el nombre de la empresa? ").strip().upper()
        ruta_empresa = os.path.join(ruta_base, nombre_empresa)
        if os.path.exists(ruta_empresa):
            break
        print(f"Error: La empresa '{nombre_empresa}' no existe. Intente de nuevo.")

    ruta_actual = os.path.join(ruta_empresa, "Contable")
    os.makedirs(ruta_actual, exist_ok=True)

    while True:
        anio = input("¿Cuál es el año? ").strip()
        if os.path.exists(os.path.join(ruta_actual, anio)):
            ruta_actual = os.path.join(ruta_actual, anio)
            break
        print(f"Error: El año '{anio}' no existe. Intente de nuevo.")

    while True:
        mes = input("¿Cuál es el mes (ej: 01.2026)? ").strip()
        if os.path.exists(os.path.join(ruta_actual, mes)):
            ruta_actual = os.path.join(ruta_actual, mes)
            break
        print(f"Error: El mes '{mes}' no existe. Intente de nuevo.")

    while True:
        tipo_libro = input("¿Compra o Venta? ").strip().capitalize()
        if os.path.exists(os.path.join(ruta_actual, tipo_libro)):
            ruta_final = os.path.join(ruta_actual, tipo_libro)
            return nombre_empresa, ruta_empresa, ruta_final
        print(f"Error: La carpeta '{tipo_libro}' no existe. Intente de nuevo.")


def leer_csv_sii(ruta_archivo_rcv):
    """Lee el archivo CSV descargado del SII detectando codificación UTF-8-SIG o Latin-1."""
    lineas = None
    for codificacion in ['utf-8-sig', 'latin-1']:
        try:
            with open(ruta_archivo_rcv, 'r', encoding=codificacion) as archivo:
                lineas = archivo.readlines()
            break
        except UnicodeDecodeError:
            continue

    if not lineas:
        raise ValueError("No fue posible leer el archivo RCV con las codificaciones soportadas.")

    return pd.read_csv(io.StringIO(''.join(lineas)), sep=';', index_col=False)


def procesar_planilla():
    """Ejecuta el flujo completo de extracción, transformación y exportación para Softland."""
    configuracion = cargar_configuracion_general()
    nombre_empresa, ruta_empresa, ruta_carpeta = solicitar_ruta_trabajo(configuracion["ruta_base"])
    if not ruta_empresa:
        return

    archivos_rcv = [
        archivo for archivo in os.listdir(ruta_carpeta)
        if archivo.startswith('RCV_') and archivo.endswith('.csv')
    ]
    if not archivos_rcv:
        print("Error: No se encontró ningún archivo RCV en la carpeta.")
        return
    ruta_archivo_rcv = os.path.join(ruta_carpeta, archivos_rcv[0])

    ruta_directorio_contable = os.path.join(ruta_empresa, "Contable")
    parametros = cargar_homologacion_empresa(
        nombre_empresa,
        ruta_directorio_contable,
        configuracion["ruta_base"],
        configuracion["empresa_modelo"]
    )

    rut_a_cuenta = parametros["rut_a_cuenta"]
    cuenta_defecto = parametros["cuenta_defecto"]
    cuenta_iva = parametros["cuenta_iva"]
    cuenta_proveedor = parametros["cuenta_proveedor"]
    mapa_tipo_doc = parametros["mapeo_tipo_doc"]

    print(f"Procesando RCV: {archivos_rcv[0]}...")
    df_origen = leer_csv_sii(ruta_archivo_rcv)

    columnas_softland = [
        'Código Plan de Cuenta', 'Monto al Debe Moneda Base', 'Monto al Haber Moneda Base',
        'Descripción Movimiento', 'Equivalencia Moneda', 'Monto al Debe Moneda Adicional',
        'Monto al Haber Moneda Adicional', 'Código Condición de Venta', 'Código Vendedor',
        'Código Ubicación', 'Código Concepto de Caja', 'Código Instrumento Financiero',
        'Cantidad Instrumento Financiero', 'Código Detalle de Gasto', 'Cantidad Concepto de Gasto',
        'Código Centro de Costo', 'Tipo Docto. Conciliación', 'Nro. Docto. Conciliación',
        'Código Auxiliar', 'Tipo Documento', 'Nro. Documento', 'Fecha Emisión Docto.(DD/MM/AAAA)',
        'Fecha Vencimiento Docto.(DD/MM/AAAA)', 'Tipo Docto. Referencia', 'Nro. Docto. Referencia',
        'Nro. Correlativo Interno', 'Monto 1 Detalle Libro', 'Monto 2 Detalle Libro',
        'Monto 3 Detalle Libro', 'Monto 4 Detalle Libro', 'Monto 5 Detalle Libro',
        'Monto 6 Detalle Libro', 'Monto 7 Detalle Libro', 'Monto 8 Detalle Libro',
        'Monto 9 Detalle Libro', 'Monto Suma Detalle Libro',
        'Número Documento Desde', 'Número Documento Hasta', 'Nro. agrupación en igual comprobante'
    ]

    filas_transformadas = []

    for _, fila in df_origen.iterrows():
        tipo_doc_origen = int(float(fila['Tipo Doc'])) if pd.notnull(fila['Tipo Doc']) else 0
        tipo_doc_crudo = mapa_tipo_doc.get(str(tipo_doc_origen), str(tipo_doc_origen))
        tipo_doc = (
            str(tipo_doc_crudo).strip().zfill(2)
            if pd.notnull(tipo_doc_crudo) and str(tipo_doc_crudo).strip() != ''
            else ''
        )

        rut = str(fila['RUT Proveedor']).split('-')[0].strip()
        cuenta_contable_cruda = rut_a_cuenta.get(rut, '')

        if pd.isnull(cuenta_contable_cruda) or str(cuenta_contable_cruda).strip() == '':
            cuenta_contable = cuenta_defecto
        else:
            cuenta_contable = str(cuenta_contable_cruda).strip()

        razon_social_limpia = limpiar_texto(fila['Razon Social'])

        monto_exento = 0
        if 'Monto Exento' in fila and pd.notnull(fila['Monto Exento']):
            try:
                monto_exento = int(float(fila['Monto Exento']))
            except ValueError:
                monto_exento = 0

        valor_otro_impuesto = 0
        if 'Valor Otro Impuesto' in fila and pd.notnull(fila['Valor Otro Impuesto']):
            try:
                valor_otro_impuesto = int(float(fila['Valor Otro Impuesto']))
            except ValueError:
                valor_otro_impuesto = 0

        monto_neto = int(float(fila['Monto Neto'])) if pd.notnull(fila['Monto Neto']) else 0
        monto_iva = int(float(fila['Monto IVA Recuperable'])) if pd.notnull(fila['Monto IVA Recuperable']) else 0
        monto_total = int(float(fila['Monto Total'])) if pd.notnull(fila['Monto Total']) else 0

        debe_linea_1 = monto_exento + monto_neto + valor_otro_impuesto

        def construir_fila_asiento(
            descripcion, debe, haber, auxiliar='', valor_tipo_doc='',
            nro_doc='', plan_cuenta='', es_linea_proveedor=False
        ):
            registro = {col: '' for col in columnas_softland}

            if es_linea_proveedor:
                correlativo = 1
                monto_1 = monto_neto
                monto_2 = monto_iva
                monto_4 = monto_exento
                monto_5 = valor_otro_impuesto
                monto_suma = monto_total
                fecha_emision = fila['Fecha Docto']
                fecha_vencimiento = fila['Fecha Docto']
            else:
                correlativo = ''
                monto_1 = 0
                monto_2 = 0
                monto_4 = 0
                monto_5 = 0
                monto_suma = 0
                fecha_emision = ''
                fecha_vencimiento = ''

            registro.update({
                'Código Plan de Cuenta': plan_cuenta,
                'Monto al Debe Moneda Base': debe,
                'Monto al Haber Moneda Base': haber,
                'Descripción Movimiento': descripcion,
                'Equivalencia Moneda': 0,
                'Monto al Debe Moneda Adicional': 0,
                'Monto al Haber Moneda Adicional': 0,
                'Cantidad Instrumento Financiero': 0,
                'Cantidad Concepto de Gasto': 0,
                'Código Auxiliar': auxiliar,
                'Tipo Documento': str(valor_tipo_doc).zfill(2) if valor_tipo_doc else '',
                'Nro. Documento': nro_doc,
                'Fecha Emisión Docto.(DD/MM/AAAA)': fecha_emision,
                'Fecha Vencimiento Docto.(DD/MM/AAAA)': fecha_vencimiento,
                'Tipo Docto. Referencia': str(valor_tipo_doc).zfill(2) if valor_tipo_doc else '',
                'Nro. Docto. Referencia': nro_doc,
                'Nro. Correlativo Interno': correlativo,
                'Monto 1 Detalle Libro': monto_1,
                'Monto 2 Detalle Libro': monto_2,
                'Monto 3 Detalle Libro': 0,
                'Monto 4 Detalle Libro': monto_4,
                'Monto 5 Detalle Libro': monto_5,
                'Monto 6 Detalle Libro': 0,
                'Monto 7 Detalle Libro': 0,
                'Monto 8 Detalle Libro': 0,
                'Monto 9 Detalle Libro': 0,
                'Monto Suma Detalle Libro': monto_suma,
                'Número Documento Desde': '',
                'Número Documento Hasta': '',
                'Nro. agrupación en igual comprobante': '1'
            })
            return registro

        # Línea 1: Cuenta de gasto / activo (Debe)
        filas_transformadas.append(
            construir_fila_asiento(
                f"FE {fila['Folio']} {razon_social_limpia}",
                debe_linea_1,
                0,
                plan_cuenta=cuenta_contable,
                es_linea_proveedor=False
            )
        )

        # Línea 2: Cuenta IVA Crédito Fiscal (Debe) si no es factura exenta (34)
        if tipo_doc_origen != 34:
            filas_transformadas.append(
                construir_fila_asiento(
                    "IVA CREDITO",
                    monto_iva,
                    0,
                    plan_cuenta=cuenta_iva,
                    es_linea_proveedor=False
                )
            )

        # Línea 3: Cuenta Proveedor (Haber) con datos auxiliares del documento
        filas_transformadas.append(
            construir_fila_asiento(
                f"FE {fila['Folio']} {razon_social_limpia}",
                0,
                monto_total,
                auxiliar=rut,
                valor_tipo_doc=tipo_doc,
                nro_doc=fila['Folio'],
                plan_cuenta=cuenta_proveedor,
                es_linea_proveedor=True
            )
        )

    df_final = pd.DataFrame(filas_transformadas)[columnas_softland]

    df_final['Tipo Documento'] = df_final['Tipo Documento'].apply(
        lambda x: str(x).zfill(2) if str(x).strip() != '' else ''
    )
    df_final['Tipo Docto. Referencia'] = df_final['Tipo Docto. Referencia'].apply(
        lambda x: str(x).zfill(2) if str(x).strip() != '' else ''
    )
    df_final['Número Documento Desde'] = df_final['Número Documento Desde'].astype(str)
    df_final['Número Documento Hasta'] = df_final['Número Documento Hasta'].astype(str)
    df_final['Nro. agrupación en igual comprobante'] = df_final['Nro. agrupación en igual comprobante'].astype(str)

    ruta_xlsx = os.path.join(ruta_carpeta, 'Padronizacion.xlsx')
    ruta_csv = os.path.join(ruta_carpeta, 'carregar_sistema.csv')

    try:
        with pd.ExcelWriter(ruta_xlsx, engine='openpyxl') as escritor:
            df_origen.to_excel(escritor, sheet_name='Origen SII', index=False)
            df_final.to_excel(escritor, sheet_name='Padronizacion', index=False)

        df_csv = df_final.copy()
        for col in df_csv.select_dtypes(include=['object', 'string']).columns:
            df_csv[col] = df_csv[col].apply(lambda x: sanitizar_ascii(x) if isinstance(x, str) else x)

        df_csv.to_csv(
            ruta_csv,
            index=False,
            header=False,
            sep=';',
            encoding='ascii',
            quoting=csv.QUOTE_NONNUMERIC
        )
    except PermissionError as error_permiso:
        raise PermissionError(
            f"No se pudo sobrescribir el archivo de salida ({error_permiso.filename}). "
            "Cierre 'Padronizacion.xlsx' o 'carregar_sistema.csv' si están abiertos en Excel u otro programa."
        ) from error_permiso

    print("¡Procesamiento completado con éxito!")


def ejecutar_bucle_principal():
    """Inicia la interfaz de consola en bucle continuo sin cerrar ante excepciones."""
    print("\n" + "=" * 60)
    print("IMPORTADOR SII -> SOFTLAND")
    print("|Desarrollado por Data Codex - <Ver. 1.0>|")
    print("=" * 60)

    while True:
        print()
        try:
            procesar_planilla()
        except KeyboardInterrupt:
            print("\nProceso interrumpido por el usuario.")
        except Exception as error:
            print("\n[ERROR] Ocurrió un problema durante el procesamiento:")
            print(str(error))
            print("\n--- Detalles técnicos ---")
            traceback.print_exc()

        print("\n" + "-" * 60)
        respuesta = input("¿Desea procesar otra carpeta/empresa? (S/N, Enter para continuar): ").strip().upper()
        if respuesta in ("N", "NO", "SALIR", "Q"):
            print("Cerrando el sistema...")
            break


if __name__ == "__main__":
    ejecutar_bucle_principal()