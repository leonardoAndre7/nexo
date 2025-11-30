from django.shortcuts import render, redirect, get_object_or_404
from django.contrib import messages
from .forms import AsesorForm
from .google_drive import subir_archivo_a_drive, obtener_servicio
from .models import Asesor, Venta
from django.utils import timezone
from .google_sheets import sheet
from django.contrib.auth import authenticate, login, logout
from datetime import datetime
import gspread
from google.oauth2.service_account import Credentials
from django.db import transaction
from django.db.models import F
from django.http import HttpResponse
from django.conf import settings
import os
import json
from django.db.models import Q
import uuid
from .services import sync_asesores_from_sheet, sync_venta_from_sheet, append_to_sheet, actualizar_asesor_en_sheets, actualizar_venta_en_sheets
from django.core.files.storage import default_storage
from django.core.files.base import ContentFile  
from .models import Equipo, Asesor, Venta
import openpyxl
from django.shortcuts import render, redirect
from django.contrib import messages
from openpyxl import Workbook
from django.http import HttpResponse
from django.http import HttpResponse
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet
 
def home(request):
    return render(request, 'nexo/home.html', {
    })
    
def menu(request):
    return render(request, 'nexo/menu.html', {
    })
 
def registrar_asesor(request):
    if request.method == 'POST':

        # --- guardar múltiples imágenes ---
        voucher_files = request.FILES.getlist('voucher')
        lista_vouchers = []

        for file in voucher_files:
            path = default_storage.save(f"vouchers/{file.name}", file)
            lista_vouchers.append(path)  # se guarda "vouchers/archivo.jpg"

        # dni, telefono solo números
        dni = request.POST.get('dni')
        telefono = request.POST.get('telefono')

        if not dni.isdigit():
            messages.error(request, "El DNI debe contener solo números.")
            return redirect('registro_asesor')

        if not telefono.isdigit():
            messages.error(request, "El teléfono debe contener solo números.")
            return redirect('registro_asesor')

        # titularidad bancaria
        cuenta_a_nombre_asesor = request.POST.get('cuenta_a_nombre_asesor')
        nombres_apellidos = request.POST.get('nombres_apellidos')

        if cuenta_a_nombre_asesor == "SI":
            cuenta_titular = "SI"
            nombre_titular = nombres_apellidos
        else:
            cuenta_titular = "NO"
            nombre_titular = request.POST.get('nombre_titular') or ''

        # periodo -> guardar solo mes-año
        periodo_raw = request.POST.get('periodo')
        periodo = ""
        if periodo_raw:
            try:
                fecha_obj = datetime.strptime(periodo_raw, "%Y-%m-%d")
                periodo = fecha_obj.strftime("%Y-%m")
            except:
                periodo = ""

        # crear asesor
        asesor = Asesor.objects.create(
            nombres_apellidos=nombres_apellidos,
            dni=dni,
            telefono=telefono,
            correo=request.POST.get('correo'),
            ocupacion=request.POST.get('ocupacion'),

            voucher=lista_vouchers,  # <<--- guarda como JSON

            paquete=request.POST.get('paquete'),
            referido_nombre=request.POST.get('referido_nombre') or '',
            ruc=request.POST.get('ruc') or '',
            fecha_nacimiento=request.POST.get('fecha_nacimiento') or None,
            lider=request.POST.get('lider') or '',
            comentario=request.POST.get('comentario') or '',
            periodo=periodo,
            venta=request.POST.get('venta'),
            libro=request.POST.get('libro'),
            kit=request.POST.get('kit'),
            banco=request.POST.get('banco'),
            numero_cuenta=request.POST.get('numero_cuenta'),
            cci=request.POST.get('cci'),
            cuenta_titular=cuenta_titular,
            nombre_titular=nombre_titular
        )

        messages.success(request, "¡Registro exitoso!")
        return redirect('registro_asesor')

    equipos = Equipo.objects.all().order_by('nombre')
    return render(request, 'nexo/registro.html', {"equipos": equipos})




#---------LOGIN--------}
def login_view(request):
    if request.method == 'POST':
        username = request.POST.get('username') # puede ser correo o usuario
        password = request.POST.get('password')
        
        user = authenticate(request, username=username, password=password)
        if user is not None:
            login(request, user)
            messages.success(request, '¡Bienvenido!')
            return redirect('menu') # redirigir a la pagina deseada
        else:
            messages.error(request, "Usuario o contraseña incorrectos.")
            
    return render(request, 'nexo/login.html')

# ---------- Lista de asesores ----------
def lista_asesores(request): 
    
    buscar = request.GET.get('buscar', '')
    asesores = Asesor.objects.all()
    
    if buscar:
        asesores = asesores.filter(
            Q(nombres_apellidos__icontains=buscar) | 
            Q(dni__icontains=buscar) |
            Q(correo__icontains=buscar) |
            Q(telefono__icontains=buscar)
        )
    
    return render(request, "nexo/lista_asesores.html", {"asesores": asesores})

def logout(request):
    messages.info(request, "Has cerrador sesion")
    return redirect('login')

def google_auth(request):
    obtener_servicio()
    return HttpResponse("Autenticacion completada, ya puedes subir archivos.")

def oauth_callback(request):
    return HttpResponse("Autenticacion completa")

def get_sheet_row_by_dni(sheet, dni):
    values = sheet.get_all_values()
    for idx, row in enumerate(values):
        if row and row[0] == dni:
            return idx + 1
    return None


def get_sheet(nombre_hoja):
    ruta_json = os.path.join(
        settings.BASE_DIR,
        "nexo",
        "credentials",
        "nexo",
        "asesores-service.json"
    )

    if not os.path.exists(ruta_json):
        raise FileNotFoundError(f"Credenciales no encontradas en: {ruta_json}")

    gc = gspread.service_account(filename=ruta_json)

    sh = gc.open("Asesores-Nexo")  # tu nombre de Google Sheet
    return sh.worksheet(nombre_hoja)




def editar_asesor(request, cod_asesor):
    asesor = get_object_or_404(Asesor, cod_asesor=cod_asesor)

    def links_to_list(voucher_field):
        if not voucher_field:
            return []
        return [x.strip() for x in str(voucher_field).split(",") if x.strip()]

    def parse_fecha(fecha_str):
        if not fecha_str:
            return None
        fecha_str = fecha_str.replace("“", "").replace("”", "").strip()
        formatos = ["%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y"]
        for fmt in formatos:
            try:
                return datetime.strptime(fecha_str, fmt).date()
            except ValueError:
                continue
        meses = {
            "ENERO":"01","FEBRERO":"02","MARZO":"03","ABRIL":"04",
            "MAYO":"05","JUNIO":"06","JULIO":"07","AGOSTO":"08",
            "SETIEMBRE":"09","OCTUBRE":"10","NOVIEMBRE":"11","DICIEMBRE":"12"
        }
        try:
            partes = fecha_str.upper().split("-")
            mes_nombre = ''.join(filter(str.isalpha, partes[0]))
            dia = partes[1]
            año = "20" + ''.join(filter(str.isdigit, partes[0]))
            return datetime.strptime(f"{año}-{meses[mes_nombre]}-{dia}", "%Y-%m-%d").date()
        except Exception:
            return None

    if request.method == "POST":
        print("POST recibido:", request.POST)
        print("FILES recibidos:", request.FILES)

        asesor.nombres_apellidos = request.POST.get('nombres_apellidos') or asesor.nombres_apellidos
        asesor.dni = request.POST.get('dni') or asesor.dni
        asesor.telefono = request.POST.get('telefono') or asesor.telefono
        asesor.correo = request.POST.get('correo') or asesor.correo
        asesor.ocupacion = request.POST.get('ocupacion') or asesor.ocupacion
        asesor.paquete = request.POST.get('paquete') or asesor.paquete
        asesor.referido_nombre = request.POST.get('referido_nombre') or asesor.referido_nombre
        asesor.ruc = request.POST.get('ruc') or asesor.ruc

        fecha_input = request.POST.get('fecha_nacimiento')
        if fecha_input:
            fecha_parsed = parse_fecha(fecha_input)
            print("Fecha parseada:", fecha_parsed)
            asesor.fecha_nacimiento = fecha_parsed or asesor.fecha_nacimiento

        asesor.lider = request.POST.get('lider') or asesor.lider
        asesor.comentario = request.POST.get('comentario') or asesor.comentario
        asesor.periodo = request.POST.get('periodo') or asesor.periodo
        asesor.venta = request.POST.get('venta') or asesor.venta
        asesor.libro = request.POST.get('libro') or asesor.libro
        asesor.kit = request.POST.get('kit') or asesor.kit

        asesor.banco = request.POST.get('banco') or asesor.banco
        asesor.numero_cuenta = request.POST.get('numero_cuenta') or asesor.numero_cuenta
        asesor.cci = request.POST.get('cci') or asesor.cci
        cuenta_a_nombre = request.POST.get('cuenta_a_nombre_asesor')
        asesor.cuenta_titular = True if cuenta_a_nombre == "SI" else False
        asesor.nombre_titular = request.POST.get('nombre_titular') or asesor.nombre_titular

        current_links = links_to_list(asesor.voucher)
        to_remove = request.POST.getlist('remove_link')
        if to_remove:
            current_links = [l for l in current_links if l not in to_remove]

        new_files = request.FILES.getlist('voucher')
        for f in new_files:
            saved_path = default_storage.save(f.name, f)
            full_path = default_storage.path(saved_path)
            service = obtener_servicio()
            folder_id = "1zWZpSYsL_e7vma4Khli1Evtx-P0WkqOX"
            try:
                fila_id, drive_link = subir_archivo_a_drive(full_path, f.name, folder_id)
            except Exception as e:
                print("Error subiendo a Drive:", e)
                drive_link = None
            if drive_link:
                current_links.append(drive_link)

        asesor.voucher = ", ".join(current_links) if current_links else ""

        asesor.save(update_fields=[
            'nombres_apellidos','dni','telefono','correo','ocupacion','paquete',
            'referido_nombre','ruc','fecha_nacimiento','lider','comentario',
            'periodo','venta','libro','kit','banco','numero_cuenta','cci',
            'cuenta_titular','nombre_titular','voucher'
        ])
        print("Asesor guardado en DB:", asesor)

        # actualización en Google Sheets
        try:
            actualizar_asesor_en_sheets(asesor)
            print("Se actualizó en Google Sheets:", asesor.cod_asesor)
        except Exception as e:
            print("Error actualizando Sheets:", e)
            messages.warning(request, f"No se pudo actualizar Google Sheets: {e}")

        messages.success(request, "Asesor actualizado correctamente.")
        return redirect('lista_asesores')

    existing_links = links_to_list(asesor.voucher)
    return render(request, "nexo/editar_asesor.html", {
        "asesor": asesor,
        "existing_links": existing_links
    })

#################################################
################################################
##### ELIMINAR_ASESOR ##########################
################################################
def eliminar_asesor(request, cod_asesor):
    # buscamos por cod_asesor
    asesor = get_object_or_404(Asesor, cod_asesor=cod_asesor)
    # intentamos eliminar en Google Sheets
    try:
        sheet = get_sheet("DATA DE ASESORES")
        fila_en_sheet = None

        # buscar por cod_asesor en la hoja
        try:
            cel = sheet.find(str(asesor.cod_asesor))
            fila_en_sheet = cel.row if cel else None
        except Exception:
            fila_en_sheet = None

        # si no se encontró por cod_asesor, buscamos por DNI
        if not fila_en_sheet and asesor.dni:
            try:
                cel = sheet.find(str(asesor.dni))
                fila_en_sheet = cel.row if cel else None
            except Exception:
                fila_en_sheet = None

        with transaction.atomic():
            # eliminar fila en Sheets si se encontró
            if fila_en_sheet:
                sheet.delete_rows(fila_en_sheet)
                # ajustar sheet_row de otros asesores si lo usas
                Asesor.objects.filter(sheet_row__gt=fila_en_sheet).update(
                    sheet_row=F("sheet_row") - 1
                )

            # eliminar en DB
            asesor.delete()

        if fila_en_sheet:
            messages.success(request, f"🗑 Asesor eliminado correctamente (fila {fila_en_sheet} en Sheets).")
        else:
            messages.warning(request, "Asesor eliminado localmente, pero no se encontró la fila en Google Sheets.")

    except Exception as e:
        messages.error(request, f"⚠ Error al intentar eliminar en Google Sheets: {e}")
        return redirect("lista_asesores")

    return redirect("lista_asesores")
###############################################
###############################################





def sync_sheets_to_db(request):
    # Ruta del JSON de credenciales
    ruta_json = os.path.join(settings.BASE_DIR, "nexo", "credentials", "nexo", "asesores-service.json")
    gc = gspread.service_account(filename=ruta_json)

    sh = gc.open("Asesores-Nexo")
    worksheet = sh.sheet1

    rows = worksheet.get_all_values()

    # Saltar cabecera
    rows = rows[1:]

    contador_nuevos = 0
    for index, row in enumerate(rows, start=2):  # start=2 porque fila 2 es el primer dato
        if len(row) < 16:
            continue

        dni = row[1].strip()
        if not dni:
            continue
        
        asesor, created = Asesor.objects.update_or_create(
            dni=dni,
            defaults={
                "nombres_apellidos": row[0].strip(),
                "telefono": row[2].strip(),
                "correo": row[3].strip(),
                "ocupacion": row[4].strip(),
                "voucher": row[5].strip(),
                "paquete": row[6].strip(),
                "referido_nombre": row[7].strip(),
                "ruc": row[8].strip(),
                "fecha_nacimiento": row[9].strip() or None,
                "lider": row[10].strip(),
                "comentario": row[11].strip(),
                "periodo": row[12].strip(),
                "venta": row[13].strip(),
                "libro": row[14].strip(),
                "kit": row[15].strip(),
                "sheet_row": index
            }
        )

        if created:
            contador_nuevos += 1

    messages.success(request, f"✔ Sincronización completa. Nuevos registros agregados: {contador_nuevos}")
    return redirect("lista_asesores")


def registrar_venta(request):
    if request.method == 'POST':

        sheet = get_sheet("VENTAS")
        
        #diccionario limpio sin repetir
        referidos = Asesor.objects.values_list("referido_nombre", "lider")
        
        relaciones = {}
        for referido, equipo in referidos:
            if referido and equipo:
                relaciones[referido] = equipo

        # === CLIENTES (listas) ===
        nombres = request.POST.getlist('nombre_cliente')
        dnis = request.POST.getlist('dni_cliente')
        telefonos = request.POST.getlist('telefono_cliente')

        # Filtrar vacíos
        nombres = [n for n in nombres if n.strip()]
        dnis = [d for d in dnis if d.strip()]
        telefonos = [t for t in telefonos if t.strip()]

        # === COMISION ===
        precio = float(request.POST.get("precio_venta") or 0)
        porcentaje = float(request.POST.get("porcentaje") or 0)
        comision_final = precio * (porcentaje / 100)

        # === FORMAS DE PAGO (lista) ===
        formas_pago = request.POST.getlist('tipo_pago')
        formas_pago = [p for p in formas_pago if p.strip()]

        # === GUARDAR EN BD ===
        venta = Venta.objects.create(
            nombre_cliente = nombres,
            dni_cliente = dnis,
            telefono_cliente = telefonos,

            producto = request.POST.get('producto'),
            tipo_pago = formas_pago,

            lote = request.POST.get('lote'),
            manzana = request.POST.get('manzana'),
            m2 = request.POST.get('m2') or None,

            precio_venta = precio,
            porcentaje = porcentaje,
            comision_final = comision_final,

            observacion = request.POST.get('observacion'),
            equipo = request.POST.get('equipo'),
            vendedor = request.POST.get('Vendedor'),
            numero = request.POST.get('numero'),
            periodo = request.POST.get('periodo') or None,
            cod_asesor = request.POST.get('cod_asesor') or None,

            fechahora_registro = datetime.now(),
        )

        # === GUARDAR EN GOOGLE SHEETS ===
        sheet.append_row([
            venta.cod_venta,
            ", ".join(venta.nombre_cliente),
            ", ".join(venta.dni_cliente),
            ", ".join(venta.telefono_cliente),
            venta.producto,
            ", ".join(venta.tipo_pago),
            venta.lote,
            venta.manzana,
            venta.m2,
            venta.precio_venta,
            venta.porcentaje,
            venta.observacion,
            venta.comision_final,
            venta.equipo,
            venta.vendedor,
            venta.numero,
            venta.periodo,
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ])

        # === GUARDAR sheet_row SI EXISTE ===
        try:
            found = sheet.find(venta.cod_venta)
            if found:
                venta.sheet_row = found.row
                venta.save(update_fields=["sheet_row"])
        except Exception as e:
            print("Error asignando sheet_row:", e)

        messages.success(request, "¡Venta registrada exitosamente!")
        return redirect('lista_ventas')

    return render(request, 'nexo/registro_venta.html')



def lista_ventas(request):
    
    ventas = Venta.objects.all()
    buscar = request.GET.get('buscar', '')
    
    if buscar:
        ventas = ventas.filter(
            Q(nombre_cliente__icontains=buscar) | 
            Q(dni_cliente__icontains=buscar) |
            Q(producto__icontains=buscar) |
            Q(lote__icontains=buscar)
        )
        
    return render(request, 'nexo/lista_ventas.html', {'ventas': ventas})


# EDITAR VENTA
def editar_venta(request, cod_venta):
    venta = get_object_or_404(Venta, cod_venta=cod_venta)

    if request.method == 'POST':

        # === LISTAS DINÁMICAS ===
        nombres = request.POST.getlist('nombre_cliente')
        dnis = request.POST.getlist('dni_cliente')
        telefonos = request.POST.getlist('telefono_cliente')

        formas_pago = request.POST.getlist('tipo_pago')

        # Filtrar vacíos
        nombres = [n for n in nombres if n.strip()]
        dnis = [d for d in dnis if d.strip()]
        telefonos = [t for t in telefonos if t.strip()]
        formas_pago = [p for p in formas_pago if p.strip()]

        venta.nombre_cliente = nombres
        venta.dni_cliente = dnis
        venta.telefono_cliente = telefonos
        venta.tipo_pago = formas_pago

        # === CAMPOS SIMPLES ===
        venta.producto = request.POST.get('producto') or venta.producto
        venta.lote = request.POST.get('lote') or None
        venta.manzana = request.POST.get('manzana') or None
        venta.m2 = request.POST.get('m2') or None

        # === CÁLCULOS ===
        precio = float(request.POST.get("precio_venta") or 0)
        porcentaje = float(request.POST.get("porcentaje") or 0)
        comision_final = precio * (porcentaje / 100)

        venta.precio_venta = precio
        venta.porcentaje = porcentaje
        venta.comision_final = comision_final

        venta.observacion = request.POST.get('observacion') or venta.observacion
        venta.equipo = request.POST.get('equipo') or venta.equipo
        venta.vendedor = request.POST.get('Vendedor') or venta.vendedor
        venta.numero = request.POST.get('numero') or venta.numero
        venta.periodo = request.POST.get('periodo') or venta.periodo

        # Fecha actualizada automáticamente
        venta.fecha_registro = timezone.now()

        venta.save()

        # === ACTUALIZAR GOOGLE SHEETS ===
        actualizar_venta_en_sheets(venta)

        messages.success(request, "¡Venta actualizada exitosamente!")
        return redirect('lista_ventas')

    return render(request, 'nexo/editar_venta.html', {'venta': venta})

 



def eliminar_venta(request, cod_venta):
    if request.method == "POST":
        venta = get_object_or_404(Venta, cod_venta=cod_venta)
        venta.delete()
        messages.success(request, "✅ Venta eliminada correctamente")
    return redirect('lista_ventas')  # Redirige a la lista de ventas


#==========================
#  LISTAR + CREAR_EQ
#==========================
def equipos_view(request):
    equipos = Equipo.objects.all()
    
    # crear equipo
    if request.method == 'POST':
        nombre = request.POST.get('nombre')
        lider = request.POST.get('lider')
        
        if not nombre:
            messages.error(request, "El nombre del equipo no puede estar vacío.")
            return redirect('equipos')
        
        Equipo.objects.create(nombre=nombre)
        Equipo.objects.create(lider=lider)
        
        messages.success(request, "¡Equipo creado exitosamente!")
        return redirect('equipos')
    
    return render(request, 'nexo/equipo.html', {'equipos': equipos})


#==========================
#  EDITAR EQUIPO
#==========================
def editar_equipo(request, cod_equipo):
    equipo = get_object_or_404(Equipo, cod_equipo=cod_equipo)

    if request.method == 'POST':
        nombre = request.POST.get('nombre')
        lider = request.POST.get('lider')

        if not nombre:
            messages.error(request, "El nombre del equipo no puede estar vacío.")
            return redirect('editar_equipo', cod_equipo=cod_equipo)

        equipo.nombre = nombre
        equipo.lider = lider
        
        equipo.save()
        messages.success(request, "¡Equipo actualizado exitosamente!")
        return redirect('equipos')

    # Renderiza en la MISMA plantilla
    return render(request, 'nexo/equipo.html', {
        "equipo": equipo,                 # <-- ESTE NOMBRE debe coincidir con tu HTML
        "equipos": Equipo.objects.all().order_by('-id')
    })
    
    
    
# ============================
# 📌 ELIMINAR EQUIPO
# ============================   
def eliminar_equipo(request, cod_equipo):
    equipo = get_object_or_404(Equipo, cod_equipo=cod_equipo)
    equipo.delete()
    messages.success(request, "✅ Equipo eliminado correctamente")
    return redirect('equipos')






###################################
# CARGA MASIVA DE EXCEL
###################################

def cargar_excel_asesores(request):
    """
    Función para procesar un archivo Excel de asesores y cargar sus datos en la base de datos.
    Si el asesor ya existe (por DNI), actualiza sus datos; si no, lo crea.
    Todos los campos de texto vacíos se guardan como "" en vez de None.
    """

    if request.method == "POST":

        archivo = request.FILES.get("archivo_excel")

        if not archivo:
            messages.error(request, "Por favor, selecciona un archivo Excel.")
            return redirect('cargar_excel_asesores')

        try:
            wb = openpyxl.load_workbook(archivo)
            hoja = wb.active
            filas = []

            # --- Leer todas las filas a partir de la fila 2 (ignorar encabezado) ---
            for fila in hoja.iter_rows(min_row=2, values_only=True):

                # NO OMITIR NINGUNA FILA
                if all(v is None for v in fila):
                    continue

                # Asegurar 21 columnas
                fila = list(fila) + [None] * (21 - len(fila))

                # Reemplazar None por cadena vacía para campos de texto
                fila = [
                    celda if celda is not None else ""
                    for celda in fila
                ]

                filas.append(fila)

            # --- ORDENAR LAS FILAS POR CÓDIGO ASR ---
            filas.sort(key=lambda f: str(f[0]).strip())  # f[0] = nombres


            # --- PROCESAR FILAS ORDENADAS ---
            for fila in filas:

                (
                    nombres, dni_excel, telefono, correo, ocupacion, paquete,
                    referido, ruc, fecha_nac, lider, comentario, periodo,
                    venta, libro, kit, banco, num_cuenta, cci, titular,
                    titular_nombre, equipo_nombre
                ) = fila[:21]


                # Asegurar que los campos de texto no queden None
                nombres = nombres or ""
                dni_excel = dni_excel or ""
                telefono = telefono or ""
                correo = correo or ""
                ocupacion = ocupacion or ""
                paquete = paquete or ""
                referido = referido or ""
                ruc = ruc or ""
                lider = lider or ""
                comentario = comentario or ""
                periodo = periodo or ""
                venta = venta or ""
                libro = libro or ""
                kit = kit or ""
                banco = banco or ""
                num_cuenta = num_cuenta or ""
                cci = cci or ""
                titular = titular or "SI"
                titular_nombre = titular_nombre or nombres
                equipo_nombre = equipo_nombre or ""

                # Buscar el equipo correspondiente
                equipo = Equipo.objects.filter(nombre__iexact=equipo_nombre).first() if equipo_nombre else None

                # Crear o actualizar el asesor
                Asesor.objects.update_or_create(
                    dni=dni_excel,
                    defaults={
                        "nombres_apellidos": nombres,
                        "telefono": telefono,
                        "correo": correo,
                        "ocupacion": ocupacion,
                        "paquete": paquete,
                        "referido_nombre": referido,
                        "ruc": ruc,
                        "fecha_nacimiento": fecha_nac if fecha_nac else None,
                        "lider": lider,
                        "comentario": comentario,
                        "periodo": periodo,
                        "venta": venta,
                        "libro": libro,
                        "kit": kit,
                        "banco": banco,
                        "numero_cuenta": num_cuenta,
                        "cci": cci,
                        "cuenta_titular": titular,
                        "nombre_titular": titular_nombre,
                        "cod_equipo": equipo,
                    }
                )

            messages.success(request, "✔ Carga masiva completada exitosamente.")

        except Exception as e:
            messages.error(request, f"⚠ Error al procesar el archivo: {e}")

        return redirect('lista_asesores')

    return redirect('lista_asesores')




###############################
## REPORTE EXCEL
################################

def reporte_excel_asesores(request):
    wb = Workbook()
    ws = wb.active
    ws.title = "Asesores"

    ws.append([
        "Código", "Nombres", "DNI", "Teléfono", "Correo", "Ocupación", "Voucher",
        "Paquete", "Referido", "RUC", "Fecha Nacimiento", "Líder", "Comentario",
        "Periodo", "Venta", "Libro", "Kit",
        "Banco", "Número Cuenta", "CCI",
        "Cuenta a Nombre Asesor", "Nombre Titular", "Equipo"
    ])

    for a in Asesor.objects.all().order_by("id"):
        ws.append([
            a.cod_asesor,
            a.nombres_apellidos,
            a.dni,
            a.telefono,
            a.correo,
            a.ocupacion,
            a.voucher,
            a.paquete,
            a.referido_nombre,
            a.ruc,
            a.fecha_nacimiento,
            a.lider,
            a.comentario,
            a.periodo,
            a.venta,
            a.libro,
            a.kit,
            a.banco,
            a.numero_cuenta,
            a.cci,
            a.cuenta_titular,
            a.nombre_titular,
            a.cod_equipo.nombre if a.cod_equipo else ""
        ])

    response = HttpResponse(
        content_type="application/ms-excel"
    )
    response["Content-Disposition"] = 'attachment; filename=\"reporte_asesores.xlsx\"'
    wb.save(response)
    return response
                        


###############################################
## REPORTE EN PDF   
###############################################
def reporte_pdf_asesores(request):
    
    response = HttpResponse(content_type='application/pdf')
    response['Content-Disposition'] = 'attachment; filename=\"reporte_asesores.pdf\"'

    doc = SimpleDocTemplate(response, pagesize=letter)
    elementos = []
    estilos = getSampleStyleSheet()

    titulo = Paragraph("Reporte Completo de Asesores", estilos["Title"])
    elementos.append(titulo)

    data = [[
        "Código", "Nombres", "DNI", "Teléfono", "Correo",
        "Paquete", "Venta", "Líder", "Equipo"
    ]]

    for a in Asesor.objects.all().order_by("id"):
        data.append([
            a.cod_asesor,
            a.nombres_apellidos,
            a.dni,
            a.telefono,
            a.correo,
            a.paquete,
            a.venta,
            a.lider,
            a.cod_equipo.nombre if a.cod_equipo else ""
        ])

    tabla = Table(data)
    tabla.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1e63ff")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.gray),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold")
    ]))

    elementos.append(tabla)
    doc.build(elementos)

    return response










