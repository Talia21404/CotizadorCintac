from django.contrib import messages
from django.contrib.auth import authenticate, login
from django.contrib.auth.decorators import login_required, user_passes_test
from django.contrib.auth.models import User
from django.db import transaction
from django.shortcuts import redirect, render
from django.utils import timezone

from .models import InvitationCode


def is_admin(user):
    return user.is_authenticated and user.is_staff


@login_required
@user_passes_test(is_admin)
def generar_codigo_view(request):
    codigo_creado = None

    if request.method == "POST":
        email = request.POST.get("email", "").strip().lower()

        if not email:
            messages.error(request, "Debes ingresar un correo válido.")
        elif User.objects.filter(email__iexact=email).exists():
            messages.warning(request, "Ya existe una cuenta registrada con ese correo.")
        else:
            # Opcional: invalidar códigos anteriores sin usar para ese mismo correo
            InvitationCode.objects.filter(email__iexact=email, used=False).update(used=True)

            codigo_creado = InvitationCode.objects.create(email=email)
            messages.success(
                request,
                f"Código generado para {email}: {codigo_creado.code}",
            )

    codigos = InvitationCode.objects.order_by("-created_at")[:20]
    return render(
        request,
        "cotizador/generar_codigo.html",
        {"codigo_creado": codigo_creado, "codigos": codigos},
    )


@transaction.atomic
def activar_cuenta_view(request):
    if request.method == "POST":
        email = request.POST.get("email", "").strip().lower()
        code = request.POST.get("code", "").strip().upper()
        password = request.POST.get("password", "")
        password2 = request.POST.get("password2", "")

        if not email or not code or not password:
            messages.error(request, "Completa el correo, el código y la contraseña.")
            return render(request, "cotizador/activar_cuenta.html", {"email": email, "code": code})

        if password != password2:
            messages.error(request, "Las contraseñas no coinciden.")
            return render(request, "cotizador/activar_cuenta.html", {"email": email, "code": code})

        if User.objects.filter(email__iexact=email).exists():
            messages.error(request, "Ese correo ya tiene una cuenta activa. Inicia sesión.")
            return redirect("login")

        invitacion = InvitationCode.objects.filter(email__iexact=email, code=code).first()
        if not invitacion or not invitacion.is_valid():
            messages.error(request, "El código es inválido, ya fue utilizado o expiró.")
            return render(request, "cotizador/activar_cuenta.html", {"email": email, "code": code})

        # Usamos el correo como username (o genera uno único si prefieres username separado)
        username = email
        user = User.objects.create_user(
            username=username,
            email=email,
            password=password,
        )

        invitacion.used = True
        invitacion.used_at = timezone.now()
        invitacion.save(update_fields=["used", "used_at"])

        authenticated_user = authenticate(request, username=username, password=password)
        if authenticated_user is not None:
            login(request, authenticated_user)
            messages.success(request, "¡Cuenta creada e iniciaste sesión correctamente!")
            return redirect("cotizar")  # Ajusta al nombre de tu ruta principal

    return render(request, "cotizador/activar_cuenta.html")