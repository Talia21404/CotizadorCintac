from django.contrib.auth.views import LogoutView
from django.urls import path
from . import views

urlpatterns = [
    path("", views.login_view, name="login"),
    path("login/", views.login_view, name="login_page"),
    path("logout/", LogoutView.as_view(next_page="login"), name="logout"),
    path("activar-cuenta/", views.activar_cuenta_view, name="activar_cuenta"),
    path("admin-codigos/generar/", views.generar_codigo_view, name="generar_codigo"),
]