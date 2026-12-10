from django.contrib import admin

from .models import Carga, Cotizacion, InvitationCode, Tarifa


@admin.register(InvitationCode)
class InvitationCodeAdmin(admin.ModelAdmin):
    list_display = ("email", "code", "created_at", "creado_por", "used", "usuario", "used_at", "expires_at")
    list_filter = ("used",)
    search_fields = ("email", "code")


@admin.register(Carga)
class CargaAdmin(admin.ModelAdmin):
    list_display = ("archivo", "fecha", "subido_por", "vigente")


@admin.register(Tarifa)
class TarifaAdmin(admin.ModelAdmin):
    list_display = ("origen", "destino", "tipo", "carga")
    list_filter = ("carga",)


@admin.register(Cotizacion)
class CotizacionAdmin(admin.ModelAdmin):
    list_display = ("numero", "fecha", "usuario", "origen", "destino", "total_min", "total_max")
