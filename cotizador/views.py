from django.contrib import messages
from django.contrib.auth import authenticate, login
from django.shortcuts import redirect, render


def login_view(request):
    if request.user.is_authenticated:
        return redirect("activar_cuenta")

    if request.method == "POST":
        identificador = request.POST.get("username", "").strip().lower()
        password = request.POST.get("password", "")

        user = authenticate(request, username=identificador, password=password)
        if user is not None:
            login(request, user)
            messages.success(request, "¡Sesión iniciada correctamente!")
            return redirect("activar_cuenta")
        else:
            messages.error(request, "Correo o contraseña incorrectos.")

    return render(request, "cotizador/login.html")