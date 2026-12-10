import secrets
from django.conf import settings
from django.db import models
from django.utils import timezone


def generate_invite_code():
    return secrets.token_hex(4).upper()


class Carga(models.Model):
    archivo = models.CharField(max_length=200)
    fecha = models.DateTimeField(auto_now_add=True)
    subido_por = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
    )
    vigente = models.BooleanField(default=False)

    class Meta:
        ordering = ["-id"]

    def __str__(self):
        return f"{self.archivo} ({'Vigente' if self.vigente else 'Histórica'})"


class Tarifa(models.Model):
    carga = models.ForeignKey(Carga, on_delete=models.CASCADE, related_name="tarifas")
    origen = models.CharField(max_length=120)
    pais = models.CharField(max_length=120)
    destino = models.CharField(max_length=120)
    tipo = models.CharField(max_length=60)
    t20min = models.DecimalField(max_digits=12, decimal_places=2)
    t20max = models.DecimalField(max_digits=12, decimal_places=2)
    t40min = models.DecimalField(max_digits=12, decimal_places=2)
    t40max = models.DecimalField(max_digits=12, decimal_places=2)
    tmin = models.PositiveIntegerField()
    tmax = models.PositiveIntegerField()
    fuente = models.CharField(max_length=200, blank=True, default="")
    # Embarcador (forwarder) que ofrece la tarifa: una ruta puede tener varias ofertas
    embarcador = models.CharField(max_length=120, blank=True, default="")
    manual = models.BooleanField(default=False)

    class Meta:
        unique_together = ("carga", "origen", "destino", "embarcador")
        ordering = ["origen", "destino", "embarcador"]


class Cotizacion(models.Model):
    numero = models.PositiveIntegerField(unique=True)
    fecha = models.DateTimeField(auto_now_add=True)
    usuario = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
    )
    carga = models.ForeignKey(Carga, on_delete=models.SET_NULL, null=True, blank=True)
    origen = models.CharField(max_length=120)
    destino = models.CharField(max_length=120)
    modo = models.CharField(max_length=20)
    resumen = models.CharField(max_length=120)
    tc = models.DecimalField(max_digits=10, decimal_places=2)
    total_min = models.DecimalField(max_digits=14, decimal_places=2)
    total_max = models.DecimalField(max_digits=14, decimal_places=2)
    detalle = models.JSONField(default=dict)

    class Meta:
        ordering = ["-numero"]


ROLES = [
    ("jefatura", "Jefatura"),
    ("analista", "Analista"),
    ("consulta", "Solo consulta"),
]
# Jefatura y Analistas tienen acceso total de modificación (reunión 2, P10)
ROLES_ADMIN = ("jefatura", "analista")


class Perfil(models.Model):
    usuario = models.OneToOneField(settings.AUTH_USER_MODEL, on_delete=models.CASCADE, related_name="perfil")
    rol = models.CharField(max_length=20, choices=ROLES, default="consulta")

    def __str__(self):
        return f"{self.usuario} ({self.get_rol_display()})"


class InvitationCode(models.Model):
    email = models.EmailField(db_index=True)
    code = models.CharField(max_length=16, unique=True, default=generate_invite_code)
    created_at = models.DateTimeField(auto_now_add=True)
    expires_at = models.DateTimeField(null=True, blank=True)
    used = models.BooleanField(default=False)
    used_at = models.DateTimeField(null=True, blank=True)
    rol = models.CharField(max_length=20, choices=ROLES, default="analista")
    # Registro: qué administrador generó el código y qué usuario se creó con él
    creado_por = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="codigos_generados",
    )
    usuario = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="codigo_invitacion",
    )

    class Meta:
        ordering = ["-created_at"]

    def is_valid(self):
        if self.used:
            return False
        if self.expires_at and timezone.now() > self.expires_at:
            return False
        return True

    def __str__(self):
        estado = "Usado" if self.used else "Disponible"
        return f"{self.email} - {self.code} ({estado})"