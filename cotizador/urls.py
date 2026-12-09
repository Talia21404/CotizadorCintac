from django.urls import path
from . import views

urlpatterns = [
    path("", views.activar_cuenta_view, name="home"),
    path("admin-codigos/generar/", views.generar_codigo_view, name="generar_codigo"),
    path("activar-cuenta/", views.activar_cuenta_view, name="activar_cuenta"),
]