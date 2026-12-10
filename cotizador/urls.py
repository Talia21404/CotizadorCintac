from django.contrib.auth.views import LogoutView
from django.urls import path
from . import views

urlpatterns = [
    path("", views.cotizar_view, name="cotizar"),
    path("cotizar/", views.cotizar_view, name="cotizar"),
    path("historial/", views.historial_view, name="historial"),
    path("historial/exportar/", views.exportar_historial_view, name="exportar_historial"),
    path("plantillas/", views.plantilla_view, name="planillas"),
    path("plantillas/revisar/", views.revisar_view, name="revisar_planilla"),
    path("plantillas/exportar/", views.exportar_tarifas_view, name="exportar_tarifas"),
    path("plantillas/ejemplo/", views.descargar_plantilla_view, name="descargar_plantilla"),
    path("plantillas/<int:carga_id>/vigente/", views.hacer_vigente_view, name="hacer_vigente"),
    path("guardar/", views.guardar_view, name="guardar"),
    path("subir/", views.subir_view, name="subir"),
    path("login/", views.login_view, name="login"),
    path("logout/", LogoutView.as_view(next_page="login"), name="logout"),
    path("activar-cuenta/", views.activar_cuenta_view, name="activar_cuenta"),
    path("admin-codigos/generar/", views.generar_codigo_view, name="generar_codigo"),
]