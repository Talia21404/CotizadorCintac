from django.contrib import messages
from django.contrib.auth import authenticate, login
from django.contrib.auth.models import User
from django.shortcuts import redirect, render


def login_view(request):
    if request.user.is_authenticated:
        return redirect("generar_codigo" if request.user.is_staff else "activar_cuenta")

    if request.method == "POST":
        dato = request.POST.get("username", "").strip()
        password = request.POST.get("password", "")

        # 1. Intenta autenticar directo con lo que escribió (ej: "Atalia")
        user = authenticate(request, username=dato, password=password)

        # 2. Si no encontró, busca si escribió un correo y toma su username real
        if user is None and "@" in dato:
            u_obj = User.objects.filter(email__iexact=dato).first()
            if u_obj:
                user = authenticate(request, username=u_obj.username, password=password)

        # 3. Si tampoco encontró, busca username sin importar mayúsculas/minúsculas
        if user is None:
            u_obj = User.objects.filter(username__iexact=dato).first()
            if u_obj:
                user = authenticate(request, username=u_obj.username, password=password)

        if user is not None:
            login(request, user)
            messages.success(request, "¡Sesión iniciada correctamente!")
            return redirect("generar_codigo" if user.is_staff else "activar_cuenta")

        messages.error(request, "Correo o contraseña incorrectos.")

    return render(request, "cotizador/login.html")