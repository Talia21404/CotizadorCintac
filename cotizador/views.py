import csv
from datetime import timedelta
from decimal import Decimal
import io

from django.contrib import messages
from django.contrib.auth import authenticate, login
from django.contrib.auth.decorators import login_required, user_passes_test
from django.contrib.auth.models import User
from django.contrib.auth.password_validation import validate_password
from django.core.exceptions import PermissionDenied, ValidationError
from django.core.validators import validate_email
from django.db import IntegrityError, transaction
from django.db.models import Count, Max
from django.http import HttpResponse, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.utils import timezone
from django.utils.http import url_has_allowed_host_and_scheme
from openpyxl import Workbook

from .informes import informe_cotizacion_pdf
from .models import ROLES, ROLES_ADMIN, Carga, Cotizacion, InvitationCode, Perfil, Tarifa
from .services import (
    CAP_20,
    CAP_40,
    MAX_MARGEN,
    MAX_PLANILLAS,
    NOMBRES,
    PlanillaError,
    TC_MAX,
    TC_MIN,
    TC_TOLERANCIA,
    a_decimal,
    calcular_cotizacion,
    carga_vigente,
    dolar_sugerido,
    leer_planilla,
    norm,
    plantilla_ejemplo,
    resumen_dolar,
    validar_fila,
)

MAX_MB = 5
DIAS_VIGENCIA_CODIGO = 7
SESSION_PEND_KEY = "pendiente_planilla"


def is_admin(user):
    return user.is_authenticated and user.is_staff


def admin_required(view_func):
    def _wrapped(request, *args, **kwargs):
        if not request.user.is_authenticated:
            return redirect("login")
        if not request.user.is_staff:
            raise PermissionDenied("Solo Jefatura y Analistas pueden acceder a esta sección.")
        return view_func(request, *args, **kwargs)

    return _wrapped


ROLES_TXT = dict(ROLES)


def rol_de(user):
    perfil = getattr(user, "perfil", None) if user.pk else None
    if perfil:
        return perfil.rol
    return "jefatura" if user.is_staff else "consulta"


def asignar_rol(user, rol):
    """Jefatura y Analista = acceso total (is_staff). Consulta = solo cotizar."""
    Perfil.objects.update_or_create(usuario=user, defaults={"rol": rol})
    es_admin = rol in ROLES_ADMIN
    if user.is_staff != es_admin and not user.is_superuser:
        user.is_staff = es_admin
        user.save(update_fields=["is_staff"])


def _authenticate_flexible(request, dato, password):
    user = authenticate(request, username=dato, password=password)
    if user is None and "@" in dato:
        u_obj = User.objects.filter(email__iexact=dato).first()
        if u_obj:
            user = authenticate(request, username=u_obj.username, password=password)
    if user is None:
        u_obj = User.objects.filter(username__iexact=dato).first()
        if u_obj:
            user = authenticate(request, username=u_obj.username, password=password)
    return user


def login_view(request):
    if request.user.is_authenticated:
        return redirect("inicio")

    if request.method == "POST":
        dato = request.POST.get("username", "").strip()
        password = request.POST.get("password", "")
        user = _authenticate_flexible(request, dato, password)

        if user is not None:
            login(request, user)
            messages.success(request, "¡Sesión iniciada correctamente!")
            # Vuelve a la página de origen (p. ej. la cotización hecha como invitado)
            destino = request.GET.get("next", "")
            if destino and url_has_allowed_host_and_scheme(destino, allowed_hosts={request.get_host()}):
                return redirect(destino)
            return redirect("inicio")

        messages.error(request, "Correo o contraseña incorrectos.")

    return render(request, "cotizador/login.html")


@login_required
@user_passes_test(is_admin)
def generar_codigo_view(request):
    codigo_creado = None

    if request.method == "POST":
        email = request.POST.get("email", "").strip().lower()
        rol = request.POST.get("rol", "analista")
        if rol not in ROLES_TXT:
            rol = "analista"

        try:
            validate_email(email)
        except ValidationError:
            email = ""

        if not email:
            messages.error(request, "Debes ingresar un correo válido.")
        elif User.objects.filter(email__iexact=email).exists():
            messages.warning(request, "Ya existe una cuenta registrada con ese correo.")
        else:
            with transaction.atomic():
                # Invalida códigos anteriores sin usar para ese correo
                InvitationCode.objects.filter(email__iexact=email, used=False).update(used=True)
                codigo_creado = InvitationCode.objects.create(
                    email=email,
                    rol=rol,
                    creado_por=request.user,
                    expires_at=timezone.now() + timedelta(days=DIAS_VIGENCIA_CODIGO),
                )
            messages.success(
                request,
                f"Código generado para {email} ({ROLES_TXT[rol]}): {codigo_creado.code}",
            )

    codigos = InvitationCode.objects.select_related("creado_por", "usuario").order_by("-created_at")[:50]
    usuarios = list(User.objects.select_related("perfil").order_by("-date_joined"))
    for u in usuarios:
        u.rol = rol_de(u)
        u.rol_txt = ROLES_TXT[u.rol]
    return render(
        request,
        "cotizador/generar_codigo.html",
        {
            "codigo_creado": codigo_creado,
            "codigos": codigos,
            "usuarios": usuarios,
            "dias_vigencia": DIAS_VIGENCIA_CODIGO,
            "roles": ROLES,
        },
    )


@login_required
@admin_required
def eliminar_usuario_view(request, user_id):
    if request.method != "POST":
        return redirect("generar_codigo")

    usuario = get_object_or_404(User, pk=user_id)

    if usuario.pk == request.user.pk:
        messages.error(request, "No puedes eliminar tu propia cuenta.")
    elif usuario.is_superuser and not request.user.is_superuser:
        messages.error(request, "Solo un superusuario puede eliminar a otro superusuario.")
    elif usuario.is_staff and User.objects.filter(is_staff=True, is_active=True).count() <= 1:
        messages.error(request, "No se puede eliminar al único usuario con acceso total.")
    else:
        nombre = usuario.username
        # Sus cotizaciones se conservan en el historial (usuario queda en blanco)
        usuario.delete()
        messages.success(request, f"Usuario «{nombre}» eliminado.")

    return redirect("generar_codigo")


@login_required
@admin_required
def cambiar_rol_view(request, user_id):
    if request.method != "POST":
        return redirect("generar_codigo")

    usuario = get_object_or_404(User, pk=user_id)
    rol = request.POST.get("rol", "")
    if rol not in ROLES_TXT:
        messages.error(request, "Rol no válido.")
    elif usuario.pk == request.user.pk and rol not in ROLES_ADMIN:
        messages.error(request, "No puedes quitarte a ti misma/o el acceso total.")
    elif (
        rol not in ROLES_ADMIN
        and usuario.is_staff
        and User.objects.filter(is_staff=True, is_active=True).count() <= 1
    ):
        messages.error(request, "Debe quedar al menos un usuario con acceso total.")
    elif usuario.is_superuser and rol not in ROLES_ADMIN:
        messages.error(request, "Un superusuario siempre mantiene acceso total.")
    else:
        asignar_rol(usuario, rol)
        messages.success(request, f"«{usuario.username}» ahora es {ROLES_TXT[rol]}.")

    return redirect("generar_codigo")


def activar_cuenta_view(request):
    if request.method == "POST":
        email = request.POST.get("email", "").strip().lower()
        code = request.POST.get("code", "").strip().upper()
        password = request.POST.get("password", "")
        password2 = request.POST.get("password2", "")
        ctx = {"email": email, "code": code}

        if not email or not code or not password:
            messages.error(request, "Completa el correo, el código y la contraseña.")
            return render(request, "cotizador/activar_cuenta.html", ctx)

        if password != password2:
            messages.error(request, "Las contraseñas no coinciden.")
            return render(request, "cotizador/activar_cuenta.html", ctx)

        if User.objects.filter(email__iexact=email).exists() or User.objects.filter(username__iexact=email).exists():
            messages.error(request, "Ese correo ya tiene una cuenta activa. Inicia sesión.")
            return redirect("login")

        invitacion = InvitationCode.objects.filter(email__iexact=email, code=code).first()
        if not invitacion or not invitacion.is_valid():
            messages.error(request, "El código es inválido, ya fue utilizado o expiró.")
            return render(request, "cotizador/activar_cuenta.html", ctx)

        # Aplica las reglas de AUTH_PASSWORD_VALIDATORS (create_user no las aplica solo)
        try:
            validate_password(password, user=User(username=email, email=email))
        except ValidationError as exc:
            for msg in exc.messages:
                messages.error(request, msg)
            return render(request, "cotizador/activar_cuenta.html", ctx)

        try:
            with transaction.atomic():
                # Bloquea la fila para que el mismo código no se use dos veces a la vez
                invitacion = InvitationCode.objects.select_for_update().get(pk=invitacion.pk)
                if not invitacion.is_valid():
                    raise IntegrityError("código ya utilizado")

                nuevo_usuario = User.objects.create_user(
                    username=email,
                    email=email,
                    password=password,
                )

                asignar_rol(nuevo_usuario, invitacion.rol)

                invitacion.used = True
                invitacion.used_at = timezone.now()
                invitacion.usuario = nuevo_usuario
                invitacion.save(update_fields=["used", "used_at", "usuario"])
        except IntegrityError:
            messages.error(request, "No se pudo crear la cuenta: el código ya fue utilizado o el correo ya está registrado.")
            return render(request, "cotizador/activar_cuenta.html", ctx)

        # El usuario ya quedó guardado; se inicia sesión directamente
        login(request, nuevo_usuario, backend="django.contrib.auth.backends.ModelBackend")
        messages.success(request, "¡Cuenta creada e iniciaste sesión correctamente!")
        return redirect("inicio")

    return render(request, "cotizador/activar_cuenta.html")


@login_required
def inicio_view(request):
    carga = carga_vigente()
    mis_cotizaciones = Cotizacion.objects.all() if request.user.is_staff else Cotizacion.objects.filter(usuario=request.user)
    return render(
        request,
        "cotizador/inicio.html",
        {
            "carga": carga,
            "n_rutas": carga.tarifas.count() if carga else 0,
            "n_cotizaciones": mis_cotizaciones.count(),
            "dolar": resumen_dolar(),
        },
    )


def dolar_api_view(request):
    """JSON con el dólar del día y su serie reciente (lo usa el widget de Inicio)."""
    return JsonResponse(resumen_dolar())


# Abierta sin iniciar sesión: el cliente pidió contraseña solo para actualizar datos (P21)
def cotizar_view(request):
    carga = carga_vigente()
    if not carga:
        return render(request, "cotizador/sin_planilla.html")

    tarifas = list(carga.tarifas.all())
    origenes = sorted({t.origen for t in tarifas})
    destinos = sorted({t.destino for t in tarifas})

    d = dict(request.GET.items())

    # Siempre se consulta el dólar del día para mostrarlo y compararlo
    dolar_hoy, fuente_tc, fecha_tc, nombre_tc = dolar_sugerido()
    if not d.get("tc") and dolar_hoy is not None:
        d["tc"] = str(dolar_hoy).replace(".", ",")

    if not d.get("origen") and origenes:
        d["origen"] = origenes[0]
    if not d.get("destino") and destinos:
        d["destino"] = destinos[0]
    if not d.get("modo"):
        d["modo"] = "peso"

    res = None
    err = {}

    aviso_tc = None
    if request.GET:
        res, err = calcular_cotizacion(carga, d)
        if res:
            # Enlaces para ver el detalle de cada embarcador y para el informe PDF
            for o in res["ofertas"]:
                q = request.GET.copy()
                q["emb"] = str(o["tarifa"].pk)
                o["url"] = "?" + q.urlencode()
            q = request.GET.copy()
            q["emb"] = str(res["tarifa"].pk)
            res["query_informe"] = q.urlencode()
        if res and dolar_hoy and abs(res["tc"] - dolar_hoy) / dolar_hoy > TC_TOLERANCIA:
            aviso_tc = (
                f"El tipo de cambio usado ({str(res['tc']).replace('.', ',')}) difiere más de "
                f"{int(TC_TOLERANCIA * 100)}% del dólar del día ({str(dolar_hoy).replace('.', ',')}). "
                "Revisa que sea correcto."
            )

    return render(
        request,
        "cotizador/cotizar.html",
        {
            "carga": carga,
            "origenes": origenes,
            "destinos": destinos,
            "d": d,
            "res": res,
            "err": err,
            "fuente_tc": fuente_tc,
            "fecha_tc": fecha_tc,
            "nombre_tc": nombre_tc,
            "dolar_hoy": dolar_hoy,
            "aviso_tc": aviso_tc,
            "tc_min": TC_MIN,
            "tc_max": TC_MAX,
            "cap_20": CAP_20 // 1000,
            "cap_40": CAP_40 // 1000,
            "max_margen": MAX_MARGEN,
        },
    )


# Abierta sin iniciar sesión: el cliente pidió contraseña solo para actualizar datos (P21)
def informe_view(request):
    """Informe PDF de la cotización calculada en pantalla (P11)."""
    carga = carga_vigente()
    if not carga:
        return render(request, "cotizador/sin_planilla.html")
    res, err = calcular_cotizacion(carga, dict(request.GET.items()))
    if err or not res:
        messages.error(request, "Revisa los datos de la cotización antes de generar el informe.")
        return redirect("cotizar")
    datos = datos_informe_desde_resultado(res, request.user)
    return _pdf_response(informe_cotizacion_pdf(datos), "informe_cotizacion.pdf")


@login_required
def informe_guardada_view(request, numero):
    """Informe PDF de una cotización del historial."""
    cot = get_object_or_404(Cotizacion.objects.select_related("usuario", "carga"), numero=numero)
    if not request.user.is_staff and cot.usuario_id != request.user.pk:
        raise PermissionDenied("No puedes ver cotizaciones de otros usuarios.")
    datos = datos_informe_desde_guardada(cot)
    return _pdf_response(informe_cotizacion_pdf(datos), f"cotizacion_{cot.numero}.pdf")


def _pdf_response(contenido, nombre):
    resp = HttpResponse(contenido, content_type="application/pdf")
    resp["Content-Disposition"] = f'attachment; filename="{nombre}"'
    return resp


def _oferta_resumen(o):
    m = o["mejor"]
    return {
        "embarcador": o["embarcador"],
        "tipo": o["tarifa"].tipo,
        "c20": m["c20"],
        "c40": m["c40"],
        "min": str(m["min"]),
        "max": str(m["max"]),
        "t_min": o["tarifa"].tmin,
        "t_max": o["tarifa"].tmax,
        "tm_min": o["transito"]["min"],
        "tm_max": o["transito"]["max"],
        "es_barata": o["es_barata"],
        "es_rapida": o["es_rapida"],
    }


def _detalle_desde_resultado(res):
    m = res["mejor"]
    tr = res["transito"]
    det = {
        "c20": m["c20"],
        "c40": m["c40"],
        "capacidad": m["capacidad"],
        "tlc": res["tlc"],
        "valor_merc": str(res["valor"]) if res["valor"] is not None else "",
        "embarcador": res["embarcador"],
        "tipo_ruta": res["tarifa"].tipo,
        "transito": [res["tarifa"].tmin, res["tarifa"].tmax],
        "margen": res["margen"],
        "transito_margen": [tr["min"], tr["max"]],
        "costo_local": str(res["costo_local"]),
        "ofertas": [_oferta_resumen(o) for o in res["ofertas"]],
    }
    if m.get("imp_min"):
        det["impuestos"] = {
            k: [str(m["imp_min"][k]), str(m["imp_max"][k])] for k in ("cif", "arancel", "iva", "total")
        }
    return det


def datos_informe_desde_resultado(res, usuario):
    return {
        "numero": None,
        "fecha": timezone.localtime(),
        "usuario": usuario.username if usuario.is_authenticated else "Invitado (sin sesión)",
        "origen": res["origen"],
        "destino": res["destino"],
        "resumen": res["resumen"],
        "tc": res["tc"],
        "planilla": res["carga"].archivo,
        "min": res["mejor"]["min"],
        "max": res["mejor"]["max"],
        "detalle": _detalle_desde_resultado(res),
    }


def datos_informe_desde_guardada(cot):
    return {
        "numero": cot.numero,
        "fecha": timezone.localtime(cot.fecha),
        "usuario": cot.usuario.username if cot.usuario else "",
        "origen": cot.origen,
        "destino": cot.destino,
        "resumen": cot.resumen,
        "tc": cot.tc,
        "planilla": cot.carga.archivo if cot.carga else "",
        "min": cot.total_min,
        "max": cot.total_max,
        "detalle": cot.detalle or {},
    }


@login_required
@transaction.atomic
def guardar_view(request):
    if request.method != "POST":
        return redirect("cotizar")

    carga = carga_vigente()
    if not carga:
        messages.error(request, "No hay una planilla vigente para guardar la cotización.")
        return redirect("cotizar")

    data = dict(request.POST.items())
    res, err = calcular_cotizacion(carga, data)
    if err or not res:
        messages.error(request, "No se pudo guardar: revisa los datos de la cotización.")
        return redirect("cotizar")

    ultimo_num = Cotizacion.objects.aggregate(m=Max("numero"))["m"] or 0
    mejor = res["mejor"]

    cotizacion = Cotizacion.objects.create(
        numero=ultimo_num + 1,
        usuario=request.user,
        carga=carga,
        origen=(data.get("origen") or "").strip(),
        destino=(data.get("destino") or "").strip(),
        modo=res["modo"],
        resumen=res["resumen"],
        tc=res["tc"],
        total_min=mejor["min"],
        total_max=mejor["max"],
        detalle=_detalle_desde_resultado(res),
    )

    messages.success(
        request,
        f"Cotización #{cotizacion.numero} guardada en el historial con {res['embarcador']}.",
    )
    return redirect("historial")


@login_required
def historial_view(request):
    qs = Cotizacion.objects.select_related("usuario", "carga").order_by("-numero")
    if not request.user.is_staff:
        qs = qs.filter(usuario=request.user)

    return render(request, "cotizador/historial.html", {"filas": qs})


@login_required
@admin_required
def plantilla_view(request):
    cargas = Carga.objects.annotate(n=Count("tarifas")).order_by("-id")[:MAX_PLANILLAS]
    return render(
        request,
        "cotizador/planillas.html",
        {
            "cargas": cargas,
            "maxmb": MAX_MB,
        },
    )


@login_required
@admin_required
def subir_view(request):
    if request.method != "POST":
        return redirect("planillas")

    archivo = request.FILES.get("archivo")
    if not archivo:
        messages.error(request, "Selecciona un archivo .xlsx para subir.")
        return redirect("planillas")

    if not archivo.name.lower().endswith(".xlsx"):
        messages.error(request, "Solo se admiten archivos con extensión .xlsx.")
        return redirect("planillas")

    if archivo.size > MAX_MB * 1024 * 1024:
        messages.error(request, f"El archivo supera el tamaño máximo de {MAX_MB} MB.")
        return redirect("planillas")

    try:
        filas = leer_planilla(archivo)
    except PlanillaError as exc:
        messages.error(request, str(exc))
        return redirect("planillas")

    request.session[SESSION_PEND_KEY] = {
        "archivo": archivo.name,
        "filas": filas,
    }
    return redirect("revisar_planilla")


def _construir_revision(pend, post_data=None, paso=1):
    filas = pend["filas"]
    invalidas_ctx = []
    filas_validas = []

    for idx_fila, r in enumerate(filas):
        num = r.get("fila", idx_fila + 2)
        limpia, errores = validar_fila(r)
        dec_name = f"dec_{idx_fila}"
        dec_actual = (post_data or {}).get(dec_name, "")

        if errores:
            campos = []
            for campo in ("origen", "pais", "destino", "tipo", "t20min", "t20max", "t40min", "t40max", "tmin", "tmax", "embarcador", "fuente"):
                val_input = (post_data or {}).get(f"f_{idx_fila}_{campo}", r.get(campo, ""))
                campos.append({
                    "label": NOMBRES.get(campo, campo),
                    "input_name": f"f_{idx_fila}_{campo}",
                    "valor": val_input,
                    "tiene_error": campo in errores,
                })

            lista_err = [
                {"label": NOMBRES.get(k, k), "msg": v}
                for k, v in errores.items()
            ]
            invalidas_ctx.append({
                "idx": idx_fila,
                "fila_num": num,
                "origen": r.get("origen", "—"),
                "destino": r.get("destino", "—"),
                "errores": lista_err,
                "dec_name": dec_name,
                "dec_actual": dec_actual,
                "campos": campos,
            })
        else:
            filas_validas.append({
                "idx": idx_fila,
                "manual": False,
                "datos": limpia,
            })

    if post_data and paso >= 2:
        nuevas_invalidas = []
        for item in invalidas_ctx:
            idx_fila = item["idx"]
            dec = post_data.get(f"dec_{idx_fila}", "")
            if dec == "ignorar":
                continue
            if dec == "corregir":
                candidata = {
                    "fila": item["fila_num"],
                    "clave": "",
                }
                for c_info in item["campos"]:
                    campo_key = c_info["input_name"].split(f"f_{idx_fila}_", 1)[1]
                    candidata[campo_key] = post_data.get(c_info["input_name"], "")
                limpia, errs = validar_fila(candidata)
                if errs:
                    item["errores"] = [{"label": NOMBRES.get(k, k), "msg": v} for k, v in errs.items()]
                    item["dec_actual"] = "corregir"
                    nuevas_invalidas.append(item)
                else:
                    filas_validas.append({
                        "idx": idx_fila,
                        "manual": True,
                        "datos": limpia,
                    })
            else:
                nuevas_invalidas.append(item)
        invalidas_ctx = nuevas_invalidas

    grupos_map = {}
    for fv in filas_validas:
        # Una misma ruta puede tener una oferta por embarcador (P8);
        # solo es "repetida" si se repite ruta + embarcador
        llave = (
            norm(fv["datos"]["origen"]),
            norm(fv["datos"]["destino"]),
            norm(fv["datos"].get("embarcador", "")),
        )
        grupos_map.setdefault(llave, []).append(fv)

    dup_ctx = []
    unicas = []
    for g_idx, (_llave, items) in enumerate(grupos_map.items()):
        if len(items) > 1:
            dup_ctx.append({
                "input_name": f"dup_{g_idx}",
                "origen": items[0]["datos"]["origen"],
                "destino": items[0]["datos"]["destino"],
                "embarcador": items[0]["datos"].get("embarcador", ""),
                "opciones": [
                    {"idx": it["idx"], "tarifa": it["datos"]}
                    for it in items
                ],
            })
        else:
            unicas.append(items[0])

    return invalidas_ctx, dup_ctx, unicas, grupos_map


@login_required
@admin_required
@transaction.atomic
def revisar_view(request):
    pend = request.session.get(SESSION_PEND_KEY)
    if not pend:
        messages.info(request, "No hay una importación pendiente de revisión.")
        return redirect("planillas")

    if request.method == "POST" and request.POST.get("accion") == "cancelar":
        request.session.pop(SESSION_PEND_KEY, None)
        messages.info(request, "Importación cancelada.")
        return redirect("planillas")

    paso = 2 if request.method == "POST" else 1
    post_data = request.POST if request.method == "POST" else None
    invalidas_ctx, dup_ctx, unicas, grupos_map = _construir_revision(pend, post_data=post_data, paso=paso)

    if request.method == "POST" and request.POST.get("accion") == "confirmar":
        if invalidas_ctx:
            messages.error(request, "Aún hay filas inválidas por resolver antes de confirmar.")
            return render(
                request,
                "cotizador/revisar.html",
                {
                    "pend": pend,
                    "paso": 1,
                    "form": request.POST,
                    "invalidas_ctx": invalidas_ctx,
                    "dup_ctx": dup_ctx,
                },
            )

        elegidas = list(unicas)
        for g_idx, grupo in enumerate(dup_ctx):
            # Se lee el mismo nombre que se usó en el formulario (antes se usaba el
            # índice de esta lista, que no coincidía y no dejaba confirmar)
            sel = request.POST.get(grupo["input_name"])
            if not sel:
                messages.error(request, f"Selecciona una opción para la ruta repetida {grupo['origen']} → {grupo['destino']}.")
                return render(
                    request,
                    "cotizador/revisar.html",
                    {
                        "pend": pend,
                        "paso": 2,
                        "form": request.POST,
                        "invalidas_ctx": invalidas_ctx,
                        "dup_ctx": dup_ctx,
                    },
                )
            opcion_elegida = next((op for op in grupo["opciones"] if str(op["idx"]) == str(sel)), None)
            if opcion_elegida:
                elegidas.append({
                    "idx": opcion_elegida["idx"],
                    "manual": False,
                    "datos": opcion_elegida["tarifa"],
                })

        if not elegidas:
            messages.error(request, "No quedan tarifas válidas para guardar.")
            return redirect("planillas")

        Carga.objects.filter(vigente=True).update(vigente=False)
        nueva_carga = Carga.objects.create(
            archivo=pend["archivo"],
            subido_por=request.user,
            vigente=True,
        )

        Tarifa.objects.bulk_create([
            Tarifa(
                carga=nueva_carga,
                origen=item["datos"]["origen"],
                pais=item["datos"]["pais"],
                destino=item["datos"]["destino"],
                tipo=item["datos"]["tipo"],
                t20min=Decimal(str(item["datos"]["t20min"])),
                t20max=Decimal(str(item["datos"]["t20max"])),
                t40min=Decimal(str(item["datos"]["t40min"])),
                t40max=Decimal(str(item["datos"]["t40max"])),
                tmin=int(item["datos"]["tmin"]),
                tmax=int(item["datos"]["tmax"]),
                fuente=item["datos"].get("fuente", ""),
                embarcador=item["datos"].get("embarcador", ""),
                manual=bool(item.get("manual", False)),
            )
            for item in elegidas
        ])

        # Mantener solo las últimas MAX_PLANILLAS cargas
        ids_conservar = list(Carga.objects.order_by("-id").values_list("id", flat=True)[:MAX_PLANILLAS])
        Carga.objects.exclude(id__in=ids_conservar).delete()

        request.session.pop(SESSION_PEND_KEY, None)
        messages.success(request, f"Planilla «{nueva_carga.archivo}» cargada y marcada como vigente.")
        return redirect("planillas")

    return render(
        request,
        "cotizador/revisar.html",
        {
            "pend": pend,
            "paso": paso,
            "form": request.POST if request.method == "POST" else {},
            "invalidas_ctx": invalidas_ctx,
            "dup_ctx": dup_ctx,
        },
    )


@login_required
@admin_required
@transaction.atomic
def hacer_vigente_view(request, carga_id):
    if request.method != "POST":
        return redirect("planillas")

    carga = get_object_or_404(Carga, pk=carga_id)
    Carga.objects.filter(vigente=True).update(vigente=False)
    carga.vigente = True
    carga.save(update_fields=["vigente"])
    messages.success(request, f"La planilla «{carga.archivo}» ahora es la vigente.")
    return redirect("planillas")


@login_required
@admin_required
@transaction.atomic
def eliminar_planillas_view(request):
    """Elimina una o varias planillas marcadas. La vigente no se puede eliminar."""
    if request.method != "POST":
        return redirect("planillas")

    ids = [i for i in request.POST.getlist("ids") if i.isdigit()]
    if not ids:
        messages.error(request, "Marca al menos una planilla para eliminar.")
        return redirect("planillas")

    seleccion = Carga.objects.filter(pk__in=ids)
    if seleccion.filter(vigente=True).exists():
        messages.error(
            request,
            "No se puede eliminar la planilla vigente. Primero selecciona otra como vigente.",
        )
        return redirect("planillas")

    nombres = list(seleccion.values_list("archivo", flat=True))
    # Las cotizaciones guardadas se conservan (quedan sin planilla asociada)
    seleccion.delete()
    if len(nombres) == 1:
        messages.success(request, f"Planilla «{nombres[0]}» eliminada.")
    else:
        messages.success(request, f"{len(nombres)} planillas eliminadas.")
    return redirect("planillas")


@login_required
@admin_required
def descargar_plantilla_view(request):
    buf = plantilla_ejemplo()
    resp = HttpResponse(
        buf.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp["Content-Disposition"] = 'attachment; filename="plantilla_tarifas_ejemplo.xlsx"'
    return resp


@login_required
@admin_required
def exportar_tarifas_view(request):
    carga = carga_vigente()
    if not carga:
        messages.error(request, "No hay una planilla vigente para exportar.")
        return redirect("planillas")

    wb = Workbook()
    ws = wb.active
    ws.title = "Tarifas"
    ws.append([
        "Clave",
        "Puerto origen",
        "País origen",
        "Puerto destino",
        "Tipo de ruta",
        "Tarifa 20' mín",
        "Tarifa 20' máx",
        "Tarifa 40' mín",
        "Tarifa 40' máx",
        "Tránsito mín",
        "Tránsito máx",
        "Embarcador",
        "Fuente",
    ])

    for t in carga.tarifas.all():
        ws.append([
            f"{t.origen}|{t.destino}",
            t.origen,
            t.pais,
            t.destino,
            t.tipo,
            float(t.t20min),
            float(t.t20max),
            float(t.t40min),
            float(t.t40max),
            t.tmin,
            t.tmax,
            t.embarcador,
            t.fuente,
        ])

    buf = io.BytesIO()
    wb.save(buf)
    resp = HttpResponse(
        buf.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp["Content-Disposition"] = f'attachment; filename="tarifas_vigentes_{carga.id}.xlsx"'
    return resp


FORMATOS_HISTORIAL = ("xlsx", "csv", "pdf")
COLUMNAS_HISTORIAL = [
    "Número",
    "Fecha",
    "Origen",
    "Destino",
    "Modo",
    "Carga",
    "Embarcador",
    "Tránsito con margen (días)",
    "Tipo de cambio (CLP)",
    "Total mín (US$)",
    "Total máx (US$)",
    "Usuario",
]


def _fila_historial(c):
    return [
        c.numero,
        timezone.localtime(c.fecha).strftime("%Y-%m-%d %H:%M") if c.fecha else "",
        c.origen,
        c.destino,
        c.modo,
        c.resumen,
        (c.detalle or {}).get("embarcador", ""),
        "–".join(str(x) for x in (c.detalle or {}).get("transito_margen", [])),
        float(c.tc),
        float(c.total_min),
        float(c.total_max),
        c.usuario.username if c.usuario else "",
    ]


def _historial_xlsx(filas):
    wb = Workbook()
    ws = wb.active
    ws.title = "Historial"
    ws.append(COLUMNAS_HISTORIAL)
    for f in filas:
        ws.append(f)
    buf = io.BytesIO()
    wb.save(buf)
    resp = HttpResponse(
        buf.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp["Content-Disposition"] = 'attachment; filename="historial_cotizaciones.xlsx"'
    return resp


def _historial_csv(filas):
    buf = io.StringIO()
    # Punto y coma: Excel en español (Chile) lo abre en columnas directamente
    writer = csv.writer(buf, delimiter=";")
    writer.writerow(COLUMNAS_HISTORIAL)
    for f in filas:
        writer.writerow([str(v).replace(".", ",") if isinstance(v, float) else v for v in f])
    # BOM para que Excel reconozca los tildes (UTF-8)
    resp = HttpResponse("\ufeff" + buf.getvalue(), content_type="text/csv; charset=utf-8")
    resp["Content-Disposition"] = 'attachment; filename="historial_cotizaciones.csv"'
    return resp


def _historial_pdf(filas, usuario):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    def num(x):
        return f"{x:,.0f}".replace(",", ".")

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=1.5 * cm,
        rightMargin=1.5 * cm,
        topMargin=1.5 * cm,
        bottomMargin=1.5 * cm,
        title="Historial de cotizaciones CINTAC",
    )
    estilos = getSampleStyleSheet()
    elementos = [
        Paragraph("CINTAC · Historial de cotizaciones de flete marítimo", estilos["Title"]),
        Paragraph(
            f"Generado el {timezone.localtime().strftime('%d-%m-%Y %H:%M')} por {usuario.username} · "
            f"{len(filas)} cotización(es). Valores referenciales.",
            estilos["Normal"],
        ),
        Spacer(1, 0.4 * cm),
    ]

    encabezado = ["N°", "Fecha", "Origen", "Destino", "Carga", "Embarcador", "Tránsito", "Dólar", "US$ mín", "US$ máx", "Usuario"]
    datos = [encabezado] + [
        [f[0], f[1], f[2], f[3], f[5], f[6] or "—", (f[7] + " días") if f[7] else "—",
         f"{f[8]:.2f}".replace(".", ","), num(f[9]), num(f[10]), f[11] or "—"]
        for f in filas
    ]
    tabla = Table(datos, repeatRows=1)
    tabla.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f2933")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8.5),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f4f1ee")]),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#ddd5cd")),
        ("ALIGN", (7, 1), (9, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LINEBELOW", (0, 0), (-1, 0), 1.5, colors.HexColor("#d9531e")),
    ]))
    elementos.append(tabla)
    doc.build(elementos)

    resp = HttpResponse(buf.getvalue(), content_type="application/pdf")
    resp["Content-Disposition"] = 'attachment; filename="historial_cotizaciones.pdf"'
    return resp


@login_required
def exportar_historial_view(request):
    qs = Cotizacion.objects.select_related("usuario").order_by("-numero")
    if not request.user.is_staff:
        qs = qs.filter(usuario=request.user)

    # Solo se exportan las cotizaciones marcadas (y que el usuario puede ver)
    ids = [i for i in request.GET.getlist("ids") if i.isdigit()]
    if not ids:
        messages.error(request, "Marca al menos una cotización para exportar.")
        return redirect("historial")
    qs = qs.filter(pk__in=ids)

    formato = request.GET.get("formato", "xlsx")
    if formato not in FORMATOS_HISTORIAL:
        formato = "xlsx"

    filas = [_fila_historial(c) for c in qs]
    if not filas:
        messages.error(request, "No se encontraron cotizaciones para exportar.")
        return redirect("historial")

    if formato == "csv":
        return _historial_csv(filas)
    if formato == "pdf":
        return _historial_pdf(filas, request.user)
    return _historial_xlsx(filas)
