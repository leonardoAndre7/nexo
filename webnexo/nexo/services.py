# nexo/services.py
import os
import gspread
from datetime import datetime
from django.conf import settings
from .models import Asesor, Venta


def append_to_sheet(nombre_hoja, row):
    """Agrega una fila en la hoja correcta."""
    worksheet = get_sheet(nombre_hoja)
    worksheet.append_row(row)


def clean_decimal(value):
    """Convierte string vacío a None y valores numéricos a float/decimal."""
    if value is None:
        return None
    value = str(value).strip()

    if value == "":
        return None

    try:
        return float(value)
    except:
        return None


def parse_fecha(fecha_str):
    """Convierte un string a date o devuelve None si está vacío"""
    fecha_str = str(fecha_str).strip()
    if not fecha_str:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(fecha_str, fmt).date()
        except ValueError:
            continue
    return None


def get_sheet(nombre_hoja):
    ruta_json = os.path.join(settings.BASE_DIR, "nexo", "credentials", "nexo", "asesores-service.json")
    gc = gspread.service_account(filename=ruta_json)

    sh = gc.open("Asesores-Nexo")
    return sh.worksheet(nombre_hoja)  # ← Aquí carga la hoja correcta


# ================================================================
#   SYNC ASESORES
# ================================================================
def sync_asesores_from_sheet():
    worksheet = get_sheet("DATA DE ASESORES")  # ← usa la hoja correcta

    print("Encabezados Asesores:", worksheet.row_values(1))

    data = worksheet.get_all_records()

    for d in data:
        if not any(str(v).strip() for v in d.values()):
            continue

        Asesor.objects.update_or_create(
            dni=str(d.get('DNI', '')).strip(),
            defaults={
                "nombres_apellidos": str(d.get('NOMBRES Y APELLIDOS COMPLETOS', '')).strip(),
                "telefono": str(d.get('TELEFONO', '')).strip(),
                "correo": str(d.get('CORREO', '')).strip(),
                "ocupacion": str(d.get('OCUPACIÓN', '')).strip(),
                "voucher": str(d.get('SUBE POR FAVOR AQUÍ TU VOUCHER DE PAGO O FOTO DE LA TRANSFERENCIA', '')).strip(),
                "paquete": str(d.get('PAQUETE', '')).strip(),
                "lider": str(d.get('LIDER', '')).strip(),
                "ruc": str(d.get('SI DESEA FACTURA, DEJAR RUC', '')).strip(),
                "fecha_nacimiento": parse_fecha(d.get('FECHA DE NACIMIENTO', '')),
                "referido_nombre": str(d.get('ALQUIEN TE INVITO AL CURSO? \n DEJANOS SU NOMBRE Y NÚMERO', '')).strip(),
                "comentario": str(d.get('COMENTARIO', '')).strip(),
                "periodo": str(d.get('FECHA DE INGRESO', '')).strip(),
                "venta": str(d.get('VENTA', '')).strip(),
                "libro": str(d.get('LIBRO', '')).strip(),
                "kit": str(d.get('KIT', '')).strip(),
                "banco": str(d.get('BANCO', '')).strip(),
                "numero_cuenta": str(d.get('NUMERO DE CUENTA', '')).strip(),
                "cci": str(d.get('CCI / NUMERO DE CUENTA INTERBANCARIA', '')).strip(),
                "cuenta_titular": str(d.get('TITULAR DE CUENTA', '')).strip(),
                "nombre_titular": str(d.get('NOMBRE DEL TITULAR DE CUENTA', '')).strip(),
            }
        )


# ================================================================
#   SYNC VENTAS
# ================================================================
def sync_venta_from_sheet():
    worksheet = get_sheet("VENTAS")

    print("Encabezados Ventas:", worksheet.row_values(1))

    data = worksheet.get_all_records()

    for d in data:

        # Saltar fila totalmente vacía
        if not any(str(v).strip() for v in d.values()):
            continue

        Venta.objects.update_or_create(
            cod_venta=str(d.get('CODIGO', '')).strip(),
            defaults={
                "nombre_cliente": str(d.get('NOMBRE DEL CLIENTE', '')).strip(),
                "dni_cliente": str(d.get('DNI DEL CLIENTE', '')).strip(),
                "telefono_cliente": str(d.get('TELEFONO DEL CLIENTE', '')).strip(),

                "producto": str(d.get('PRODUCTO', '')).strip(),
                "tipo_pago": str(d.get('TIPO DE PAGO', '')).strip(),
                "lote": str(d.get('LOTE', '')).strip(),
                
                "manzana": str(d.get('MANZANA', '')).strip(),
                # No permitir M2 vacíos o texto
                "m2": clean_decimal(d.get('M2')) or 0,

                "precio_venta": clean_decimal(d.get('PRECIO DE VENTA')),
                "cuota_lote": clean_decimal(d.get('CUOTA DE LOTE')),
                "porcentaje": clean_decimal(d.get('PORCENTAJE(%)')),

                "observacion": str(d.get('OBSERVACION', '')).strip(),
                "comision_final": clean_decimal(d.get('COMISION FINAL')),
                "equipo": str(d.get('EQUIPO', '')).strip(),
                "vendedor": str(d.get('VENDEDOR', '')).strip(),
                "numero": str(d.get('NUMERO', '')).strip(),

                "periodo": parse_fecha(d.get('PERIODO', '')),
            }
        )
               
        
def actualizar_asesor_en_sheets(asesor):
    """
    Actualiza el registro del asesor en Google Sheets buscando por CODIGO.
    Si existe lo actualiza, si no existe lo inserta.
    """
    worksheet = get_sheet("DATA DE ASESORES")

    # --- Buscar columna CODIGO ---
    columnas = worksheet.row_values(1)
    try:
        cod_col_index = columnas.index("CODIGO") + 1
    except ValueError:
        raise Exception("ERROR: No existe la columna 'CODIGO' en la hoja.")

    # --- Buscar fila por CODIGO ---
    cod_list = worksheet.col_values(cod_col_index)

    fila_index = None
    for idx, val in enumerate(cod_list, start=1):
        if str(val).strip() == str(asesor.cod_asesor).strip():
            fila_index = idx
            break

    # --- Armar la fila en el orden de tus columnas ---
    row_values = []
    for col in columnas:
        col_lower = col.strip().upper()

        if "CODIGO" == col_lower:
            row_values.append(asesor.cod_asesor)

        elif "NOMBRES" in col_lower:
            row_values.append(asesor.nombres_apellidos or "")

        elif col_lower == "DNI / CARNET DE EXTRANJERIA":
            row_values.append(asesor.dni or "")

        elif "TELEFONO" in col_lower:
            row_values.append(asesor.telefono or "")

        elif "CORREO" in col_lower:
            row_values.append(asesor.correo or "")

        elif "OCUPACIÓN" in col_lower:
            row_values.append(asesor.ocupacion or "")

        elif "VOUCHER" in col_lower:
            row_values.append(asesor.voucher or "")

        elif "PAQUETE" in col_lower:
            row_values.append(asesor.paquete or "")

        elif col_lower == "LIDER":
            row_values.append(asesor.lider or "")

        elif col_lower == "SI DESEA FACTURA, DEJAR RUC":
            row_values.append(asesor.ruc or "")

        elif "FECHA DE NACIMIENTO" in col_lower:
            row_values.append(
                asesor.fecha_nacimiento.strftime("%d/%m/%Y") if asesor.fecha_nacimiento else ""
            )
            
        elif "ALQUIEN TE INVITO" in col_lower:
            row_values.append(asesor.referido_nombre or "")

        elif col_lower == "COMENTARIO":
            row_values.append(asesor.comentario or "")

        elif "PERIODO" in col_lower:
            row_values.append(asesor.periodo or "")

        elif col_lower == "VENTA":
            row_values.append(asesor.venta or "")

        elif col_lower == "LIBRO":
            row_values.append(asesor.libro or "")

        elif col_lower == "KIT":
            row_values.append(asesor.kit or "")

        elif "BANCO" == col_lower:
            row_values.append(asesor.banco or "")

        elif "NUMERO DE CUENTA" == col_lower:
            row_values.append(asesor.numero_cuenta or "")

        elif "CCI" in col_lower:
            row_values.append(asesor.cci or "")

        elif "TITULAR DE CUENTA" == col_lower:
            row_values.append("SI" if asesor.cuenta_titular else "NO")

        elif "NOMBRE DEL TITULAR" in col_lower:
            row_values.append(asesor.nombre_titular or "")

        else:
            row_values.append("")

    # --- Actualizar o insertar ---
    if fila_index:
        worksheet.update(f"A{fila_index}", [row_values])  # Actualiza
    else:
        worksheet.append_row(row_values)  # Inserta






def actualizar_venta_en_sheets(venta):
    sheet = get_sheet("VENTAS")

    columnas = sheet.row_values(1)

    # Buscar columna "CODIGO"
    try:
        cod_col_index = columnas.index("CODIGO") + 1
        columna_codigos = sheet.col_values(cod_col_index)

        fila = columna_codigos.index(venta.cod_venta) + 1
    except Exception:
        fila = None

    # Construcción exacta según encabezados
    row = []
    for col in columnas:
        col = col.strip().upper()

        if col == "CODIGO":
            row.append(venta.cod_venta)

        elif col == "NOMBRE DEL CLIENTE":
            row.append(venta.nombre_cliente or "")

        elif col == "DNI DEL CLIENTE":
            row.append(venta.dni_cliente or "")

        elif col == "TELEFONO DEL CLIENTE":
            row.append(venta.telefono_cliente or "")

        elif col == "PRODUCTO":
            row.append(venta.producto or "")

        elif col == "TIPO DE PAGO":
            row.append(venta.tipo_pago or "")

        elif col == "LOTE":
            row.append(venta.lote or "")

        elif col == "M2":
            row.append(venta.m2 or "")

        elif col == "PRECIO DE VENTA":
            row.append(venta.precio_venta or "")

        elif col == "CUOTA DE LOTE":
            row.append(venta.cuota_lote or "")

        elif col == "PORCENTAJE(%)":
            row.append(venta.porcentaje or "")

        elif col == "OBSERVACION":
            row.append(venta.observacion or "")

        elif col == "COMISION FINAL":
            row.append(venta.comision_final or "")

        elif col == "EQUIPO":
            row.append(venta.equipo or "")
            
        elif col == "VENDEDOR":
            row.append(venta.vendedor or "")

        elif col == "NUMERO":
            row.append(venta.numero or "")

        elif col == "PERIODO":
            row.append(venta.periodo.strftime("%Y-%m-%d") if venta.periodo else "")

        else:
            row.append("")

    # Actualizar fila existente
    if fila:
        sheet.update(f"A{fila}", [row])
        return True

    raise ValueError("❌ No se encontró la fila de la venta en Sheets")
