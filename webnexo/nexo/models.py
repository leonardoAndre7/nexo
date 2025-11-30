from django.db import models
from django.contrib.postgres.fields import ArrayField
from django.db.models import JSONField

class Equipo(models.Model):
    cod_equipo = models.CharField("Código del equipo", max_length=255, unique=True, editable=False)
    nombre = models.CharField("Nombre del equipo", max_length=255)
    lider = models.CharField("Líder del equipo", max_length=255, blank=True, null=True)
     
    def save(self, *args, **kwargs):
        if not self.cod_equipo:
            ultimo = Equipo.objects.all().order_by("-id").first()
            if ultimo and ultimo.cod_equipo:
                num = int(ultimo.cod_equipo.replace("EQU", "")) + 1
            else:
                num = 1
            self.cod_equipo = f"EQU{num:04d}"
        super().save(*args, **kwargs)

    def __str__(self):
        return self.nombre



class Asesor(models.Model):
    cod_asesor = models.CharField("Código", max_length=255, unique=True, editable=False)
    nombres_apellidos = models.CharField("Nombres y apellidos completos", max_length=255, blank=True, null=True)
    dni = models.CharField("DNI", max_length=20, blank=True, null=True)
    telefono = models.CharField("Teléfono", max_length=20, blank=True, null=True)
    correo = models.EmailField("Correo electrónico", blank=True, null=True)
    ocupacion = models.CharField("Ocupación", max_length=100, blank=True, null=True)
    voucher = JSONField(null=True, blank=True)
    paquete = models.CharField("Paquete", max_length=100, blank=True, null=True)
    
    referido_nombre = models.CharField("¿Alguien te invitó al curso? (Nombre)", max_length=255, blank=True, null=True)
    ruc = models.CharField("Si desea factura, dejar RUC", max_length=255, blank=True, null=True)
    fecha_nacimiento = models.DateField("Fecha de nacimiento", blank=True, null=True)
    lider = models.CharField("Lider", max_length=100, blank=True, null=True)
    comentario = models.TextField("Comentario", blank=True, null=True)
    periodo = models.CharField("Periodo", max_length=50, blank=True, null=True)
    venta = models.CharField("Venta", max_length=50, blank=True, null=True)
    libro = models.CharField("Libro", max_length=50, blank=True, null=True)
    kit = models.CharField("Kit", max_length=50, blank=True, null=True)
    
    # ==============================
    # 💳 Información Bancaria
    # ==============================
    banco = models.CharField("Banco", max_length=100, blank=True, null=True)
    numero_cuenta = models.CharField("Número de cuenta", max_length=100, blank=True, null=True)
    cci = models.CharField("CCI / Cuenta interbancaria", max_length=100, blank=True, null=True)

    cuenta_titular = models.CharField(
        "¿La cuenta está a nombre del asesor?",
        max_length=2,
        choices=[("SI", "Sí"), ("NO", "No")],
        default="SI", null=True, blank=True
    )
    nombre_titular = models.CharField(
        "Nombre del titular (solo si es NO)",
        max_length=255,
        blank=True,
        null=True
    )
           
    cod_equipo = models.ForeignKey(Equipo, on_delete=models.CASCADE, blank=True, null=True, related_name='asesores', db_column='cod_equipo')
    sheet_row = models.IntegerField("Fila en Google Sheets", blank=True, null=True)

    def save(self, *args, **kwargs):
        if not self.cod_asesor:
            ultimo = Asesor.objects.all().order_by("-id").first()
            if ultimo and ultimo.cod_asesor:
                num = int(ultimo.cod_asesor.replace("ASR", "")) + 1
            else:
                num = 1
            self.cod_asesor = f"ASR{num:04d}"

        # Si indicó que la cuenta es SI, el campo nombre_titular debe quedar vacío
        if self.cuenta_titular == "SI":
            self.nombre_titular = self.nombres_apellidos

        super().save(*args, **kwargs)

    def __str__(self):
        return f"{self.nombres_apellidos} ({self.dni})"


class Venta(models.Model):
    cod_venta = models.CharField("Código de Venta", max_length=255, unique=True, editable=False)
    nombre_cliente = ArrayField(
    models.CharField(max_length=255),
    blank=True,
    null=True
    )

    dni_cliente = ArrayField(
        models.CharField(max_length=20),
        blank=True,
        null=True
    )

    telefono_cliente = ArrayField(
        models.CharField(max_length=20),
        blank=True,
        null=True
    )

    tipo_pago = ArrayField(
        models.CharField(max_length=100),
        blank=True,
        null=True
    )
    producto = models.CharField("Producto", max_length=100, blank=True, null=True)
    tipo_pago = models.CharField("Tipo de Pago", max_length=100, blank=True, null=True)
    lote = models.CharField("Lote", max_length=100, blank=True, null=True)
    manzana = models.CharField(max_length=50, blank=True, null=True)
    m2 = models.CharField("Metros cuadrados", max_length=50, blank=True, null=True)
    precio_venta = models.DecimalField("Precio de Venta", max_digits=10, decimal_places=2, blank=True, null=True)
    cuota_lote = models.DecimalField("Cuota del Lote", max_digits=10, decimal_places=2, blank=True, null=True)
    porcentaje = models.DecimalField("Porcentaje", max_digits=5, decimal_places=2, blank=True, null=True)
    observacion = models.TextField("Observación", blank=True, null=True)    
    comision_final = models.DecimalField("Comisión Final", max_digits=10, decimal_places=2, blank=True, null=True)
    equipo = models.CharField("Equipo", max_length=100, blank=True, null=True)
    vendedor = models.CharField("Vendedor", max_length=100, blank=True, null=True)
    numero = models.CharField("Número", max_length=100, blank=True, null=True)
    periodo = models.CharField("Periodo", max_length=50, blank=True, null=True)
    fecha_registro = models.DateTimeField(null=True, blank=True)
    cod_aesesor = models.ForeignKey(Asesor, on_delete=models.CASCADE, blank=True, null=True, related_name='ventas', db_column='cod_asesor')
        
    sheet_row = models.IntegerField("Fila en Google Sheets", blank=True, null=True)
    
    def save(self, *args, **kwargs):
        if not self.cod_venta:  
            ultimo = Venta.objects.order_by('-id').first()

            if ultimo and ultimo.cod_venta:
                import re
                # Extraer solo números del código anterior (para evitar errores)
                numeros = re.sub(r'\D', '', ultimo.cod_venta)

                try:
                    num = int(numeros) + 1
                except:
                    num = 1
            else:
                num = 1

            # Generar código con 4 dígitos: VTA0001
            self.cod_venta = f"VTA{num:04d}"

        super().save(*args, **kwargs)
    def __str__(self):
        return f"{self.nombre_cliente} ({self.dni_cliente})"
    