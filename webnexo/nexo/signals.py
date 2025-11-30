from django.db.models.signals import post_save
from django.dispatch import receiver
from .models import Asesor, Equipo




@receiver(post_save, sender=Asesor)
def asignar_equipo_automatico(sender, instance, created, **kwargs):
    if not created:
        return

    referido_nombre = instance.referido_nombre

    # Si no tiene referente → no hacemos nada
    if not referido_nombre:
        return

    # Buscar asesor que lo invitó
    referido = Asesor.objects.filter(
        nombres_apellidos__iexact=referido_nombre
    ).first()

    if not referido:
        return

    # ===========================
    # A. Si el referente ya tiene equipo → usar ese mismo
    # ===========================
    if referido.cod_equipo:
        instance.cod_equipo = referido.cod_equipo
        instance.save()
        return

    # ===========================
    # B. Si el referente NO tiene equipo → crear uno automáticamente
    # ===========================
    nombre_equipo = f"Equipo de {referido.nombres_apellidos}"

    nuevo_equipo = Equipo.objects.create(
        nombre=nombre_equipo,
        lider=referido.nombres_apellidos
    )

    # Asignar el equipo al referente (líder)
    referido.cod_equipo = nuevo_equipo
    referido.save()

    # Asignar el equipo al asesor NUEVO
    instance.cod_equipo = nuevo_equipo
    instance.save()
 