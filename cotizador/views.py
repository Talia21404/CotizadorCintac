from decimal import Decimal
import io

from django.contrib import messages
from django.contrib.auth import authenticate, login
from django.contrib.auth.decorators import login_required, user_passes_test
from django.contrib.auth.models import User
from django.core.exceptions import PermissionDenied
from django.db import transaction
from django.db.models import Count, Max
from django.http import HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.utils import timezone
from openpyxl import Workbook

from .models import Carga, Cotizacion, InvitationCode, Tarifa
from .services import (
    MAX_PLANILLAS,
    NOMBRES,
    PlanillaError,
    a_decimal,
    calcular_cotizacion,
    carga_vigente,
    dolar_sugerido,
    leer_planilla,
    norm,
    plantilla_ejemplo,
    validar_fila,
)

MAX_MB = 5
SESSION_PEND_KEY = "pendiente_planilla"


def is_admin(user):
    return user.is_authenticated and user.is_staff


def admin_required(view_func):
    def _wrapped(request, *args, **kwargs):
        if not request.user.is_authenticated:
            return redirect("login")
        if not request.user.is_staff:
            raise PermissionDenied("Solo el administrador puede acceder a esta sección.")
        return view_func(request, *args, **kwargs)

    return _wrapped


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
        return redirect("cotizar")

    if request.method == "POST":
        dato = request.POST.get("username", "").strip()
        password = request.POST.get("password", "")
        user = _authenticate_flexible(request, dato, password)

        if user is not None:
            login(request, user)
            messages.success(request, "¡Sesión iniciada correctamente!")
            return redirect("cotizar")

        messages.error(request, "Correo o contraseña incorrectos.")

    return render(request, "cotizador/login.html")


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

        username = email
        User.objects.create_user(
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
            return redirect("cotizar")

    return render(request, "cotizador/activar_cuenta.html")


@login_required
def cotizar_view(request):
    carga = carga_vigente()
    if not carga:
        return render(request, "cotizador/sin_planillas.html")

    tarifas = list(carga.tarifas.all())
    origenes = sorted({t.origen for t in tarifas})
    destinos = sorted({t.destino for t in tarifas})

    d = dict(request.GET.items())
    fuente_tc = None

    if not d.get("tc"):
        val_tc, fuente_tc = dolar_sugerido()
        if val_tc is not None:
            d["tc"] = str(val_tc).replace(".", ",")

    if not d.get("origen") and origenes:
        d["origen"] = origenes[0]
    if not d.get("destino") and destinos:
        d["destino"] = destinos[0]
    if not d.get("modo"):
        d["modo"] = "peso"

    res = None
    err = {}

    if request.GET:
        res, err = calcular_cotizacion(carga, d)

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
        },
    )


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
        detalle={
            "c20": mejor["c20"],
            "c40": mejor["c40"],
            "capacidad": mejor["capacidad"],
            "tlc": res["tlc"],
            "valor_merc": str(res["valor"]) if res["valor"] is not None else "",
        },
    )

    messages.success(request, f"Cotización #{cotizacion.numero} guardada en el historial.")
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
            for campo in ("origen", "pais", "destino", "tipo", "t20min", "t20max", "t40min", "t40max", "tmin", "tmax", "fuente"):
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
        llave = (norm(fv["datos"]["origen"]), norm(fv["datos"]["destino"]))
        grupos_map.setdefault(llave, []).append(fv)

    dup_ctx = []
    unicas = []
    for g_idx, ((_o, _d), items) in enumerate(grupos_map.items()):
        if len(items) > 1:
            dup_ctx.append({
                "input_name": f"dup_{g_idx}",
                "origen": items[0]["datos"]["origen"],
                "destino": items[0]["datos"]["destino"],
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
            sel = request.POST.get(f"dup_{g_idx}")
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


@login_required
def exportar_historial_view(request):
    qs = Cotizacion.objects.select_related("usuario").order_by("-numero")
    if not request.user.is_staff:
        qs = qs.filter(usuario=request.user)

    wb = Workbook()
    ws = wb.active
    ws.title = "Historial"
    ws.append([
        "Número",
        "Fecha",
        "Origen",
        "Destino",
        "Modo",
        "Carga",
        "Tipo de cambio (CLP)",
        "Total mín (US$)",
        "Total máx (US$)",
        "Usuario",
    ])

    for c in qs:
        ws.append([
            c.numero,
            c.fecha.strftime("%Y-%m-%d %H:%M") if c.fecha else "",
            c.origen,
            c.destino,
            c.modo,
            c.resumen,
            float(c.tc),
            float(c.total_min),
            float(c.total_max),
            c.usuario.username if c.usuario else "",
        ])

    buf = io.BytesIO()
    wb.save(buf)
    resp = HttpResponse(
        buf.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp["Content-Disposition"] = 'attachment; filename="historial_cotizaciones.xlsx"'
    return resp