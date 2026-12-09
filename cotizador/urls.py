from django.contrib.auth.views import LogoutView
from django.shortcuts import redirect
from django.urls import path
from . import views

urlpatterns = [
    path("", views.login_view, name="login"),
    path("login/", views.login_view, name="login_page"),
    path("logout/", LogoutView.as_view(next_page="login"), name="logout"),
    path("activar-cuenta/", views.activar_cuenta_view, name="activar_cuenta"),
    path("admin-codigos/generar/", views.generar_codigo_view, name="generar_codigo"),
    path("cotizar/", lambda r: redirect("activar_cuenta"), name="cotizar"),
    path("historial/", lambda r: redirect("activar_cuenta"), name="historial"),
    path("planillas/", lambda r: redirect("generar_codigo"), name="planillas"),
    path("revisar/", lambda r: redirect("generar_codigo"), name="revisar"),
]