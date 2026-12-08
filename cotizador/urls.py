from django.contrib.auth import views as auth_views
from django.urls import path

from . import views

urlpatterns = [
    path(
        "login/",
        auth_views.LoginView.as_view(
            template_name="cotizador/login.html",
            redirect_authenticated_user=True,
        ),
        name="login",
    ),
    path("logout/", auth_views.LogoutView.as_view(), name="logout"),
    path("", views.cotizar, name="cotizar"),
    path("guardar/", views.guardar, name="guardar"),
    path("historial/", views.historial, name="historial"),
    path("planillas/", views.planillas, name="planillas"),
    path("planillas/subir/", views.subir, name="subir"),
    path("planillas/revisar/", views.revisar, name="revisar"),
    path("planillas/<int:cid>/vigente/", views.hacer_vigente, name="hacer_vigente"),
    path("plantilla.xlsx", views.descargar_plantilla, name="descargar_plantilla"),
]