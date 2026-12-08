from decimal import Decimal
import os

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db import transaction
from django.db.models import Count, Max
from django.http import FileResponse, HttpResponseBadRequest, HttpResponseForbidden
from django.shortcuts import get_object_or_404, redirect, render
from django.views.decorators.http import require_POST

from .models import Carga, Cotizacion, Tarifa
from .services import (
    COLS,
    MAX_PLANILLAS,
    NOMBRES,
    PlanillaError,
    calcular_cotizacion,
    carga_vigente,
    dolar_sugerido,
    leer_planilla,
    norm,
    plantilla_ejemplo,
    validar_fila,
)

MAX_MB = 5


def admin_required(view_func):
    @login_required
    def _wrapped(request, *args, **kwargs):
        if not request.user.is_staff:
            return HttpResponseForbidden("Acceso restringido a administradores.")
        return view_func(request, *args, **kwargs)

    return _wrapped


def _contexto_revision(invalidas, dup, post_data=None):
    es_post = bool(post_data)
    invalidas_ctx = []
    for r, v, e in invalidas:
        dec_actual = post_data.get(f"dec_{r['fila']}", "") if es_post else ""
        campos = []
        for c in COLS:
            nombre_campo = f"f{r['fila']}_{c}"
            valor_actual = (
                post_data.get(nombre_campo, r.get(c, ""))
                if es_post
                else r.get(c, "")
            )
            campos.append({
                "col": c,
                "label": NOMBRES[c],
                "input_name": nombre_campo,
                "valor": valor_actual,
                "tiene_error": c in e,
            })
        errores_lista = [{"label": NOMBRES[c], "msg": m} for c, m in e.items()]
        invalidas_ctx.append({
            "fila_num": r["fila"],
            "origen": r.get("origen", ""),
            "destino": r.get("destino", ""),
            "dec_name": f"dec_{r['fila']}",
            "dec_actual": dec_actual,
            "errores": errores_lista,
            "campos": campos,
        })

    dup_ctx = []
    for k, lst in dup.items():
        opciones = [
            {"idx": idx, "tarifa": vv, "manual": man}
            for idx, (vv, man) in enumerate(lst)
        ]
        dup_ctx.append({
            "input_name": "dup_" + "|".join(k),
            "origen": lst[0][0]["origen"],
            "destino": lst[0][0]["destino"],
            "opciones": opciones,
        })

    return invalidas_ctx, dup_ctx


@login_required
def descargar_plantilla(request):
    buf = plantilla_ejemplo()
    return FileResponse(
        buf,
        as_attachment=True,
        filename="Planilla de ejemplo.xlsx",
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@admin_required
def planillas(request):
    cargas = Carga.objects.select_related("subido_por").annotate(n=Count("tarifas"))
    return render(
        request,
        "cotizador/planillas.html",
        {"cargas": cargas, "maxmb": MAX_MB},
    )


@admin_required
@require_POST
def subir(request):
    archivo = request.FILES.get("archivo")
    if not archivo or not archivo.name:
        messages.error(request, "Seleccione un archivo.")
        return redirect("planillas")
    if archivo.size > MAX_MB * 1024 * 1024:
        messages.error(request, f"El archivo supera los {MAX_MB} MB.")
        return redirect("planillas")
    if not archivo.name.lower().endswith(".xlsx"):
        messages.error(request, "Solo se aceptan archivos .xlsx.")
        return redirect("planillas")

    try:
        filas = leer_planilla(archivo)
    except PlanillaError as exc:
        messages.error(request, str(exc))
        return redirect("planillas")

    request.session["pendiente"] = {
        "archivo": os.path.basename(archivo.name)[:200],
        "filas": filas,
    }
    return redirect("revisar")


@admin_required
def revisar(request):
    pend = request.session.get("pendiente")
    if not pend:
        return redirect("planillas")

    filas = pend["filas"]
    invalidas, validas = [], []
    for r in filas:
        v, e = validar_fila(r)
        (invalidas if e else validas).append((r, v, e))

    decisiones = {}
    if request.method == "POST":
        if request.POST.get("accion") == "cancelar":
            request.session.pop("pendiente", None)
            messages.info(request, "Importación cancelada. La planilla vigente no cambió.")
            return redirect("planillas")

        for r, v, e in invalidas:
            d = request.POST.get(f"dec_{r['fila']}")
            decisiones[r["fila"]] = d
            if d == "corregir":
                nuevo = dict(r)
                for c in COLS:
                    campo_post = f"f{r['fila']}_{c}"
                    if campo_post in request.POST:
                        nuevo[c] = request.POST[campo_post]
                vv, ee = validar_fila(nuevo)
                if not ee:
                    manual = any(
                        str(nuevo.get(c, "")).strip() != str(r.get(c, "")).strip()
                        for c in COLS
                        if c != "clave"
                    )
                    r.update(nuevo)
                    r["_ok"] = True
                    r["_manual"] = manual

        incompletas = [
            r["fila"]
            for r, v, e in invalidas
            if decisiones.get(r["fila"]) not in ("ignorar", "corregir")
            or (decisiones.get(r["fila"]) == "corregir" and not r.get("_ok"))
        ]

        efectivas = [(v, False) for r, v, e in validas]
        for r, v, e in invalidas:
            if r.get("_ok"):
                vv, _ = validar_fila(r)
                efectivas.append((vv, r.get("_manual", False)))

        if incompletas:
            messages.error(
                request,
                "Resuelva cada fila inválida: elija «Ignorar» o corríjala sin errores "
                f"(filas {', '.join(map(str, incompletas))}).",
            )
        else:
            grupos = {}
            for vv, man in efectivas:
                grupos.setdefault((norm(vv["origen"]), norm(vv["destino"])), []).append((vv, man))
            dup = {k: v for k, v in grupos.items() if len(v) > 1}
            elegidos, faltan = {}, False
            for k, lst in dup.items():
                sel = request.POST.get("dup_" + "|".join(k))
                if sel is None or not sel.isdigit() or int(sel) >= len(lst):
                    faltan = True
                else:
                    elegidos[k] = lst[int(sel)]

            if faltan or (dup and request.POST.get("accion") != "confirmar"):
                if faltan and request.POST.get("accion") == "confirmar":
                    messages.error(request, "Elija una fila por cada ruta repetida.")
                invalidas_ctx, dup_ctx = _contexto_revision(invalidas, dup, request.POST)
                return render(
                    request,
                    "cotizador/revisar.html",
                    {
                        "pend": pend,
                        "invalidas": invalidas,
                        "invalidas_ctx": invalidas_ctx,
                        "dup": dup,
                        "dup_ctx": dup_ctx,
                        "COLS": COLS,
                        "NOMBRES": NOMBRES,
                        "form": request.POST,
                        "paso": 2,
                    },
                )

            final = [elegidos[k] if k in elegidos else lst[0] for k, lst in grupos.items()]
            if not final:
                messages.error(
                    request,
                    "No quedó ninguna ruta para importar. La planilla vigente no cambió.",
                )
                return redirect("revisar")

            guardar_carga(request.user, pend["archivo"], final)
            request.session.pop("pendiente", None)
            messages.success(request, f"Planilla cargada correctamente: {len(final)} rutas.")
            return redirect("cotizar")

    post_actual = request.POST if request.method == "POST" else None
    invalidas_ctx, dup_ctx = _contexto_revision(invalidas, {}, post_actual)
    return render(
        request,
        "cotizador/revisar.html",
        {
            "pend": pend,
            "invalidas": invalidas,
            "invalidas_ctx": invalidas_ctx,
            "dup": {},
            "dup_ctx": dup_ctx,
            "COLS": COLS,
            "NOMBRES": NOMBRES,
            "form": post_actual or {},
            "paso": 1,
        },
    )


def guardar_carga(usuario, archivo, filas):
    with transaction.atomic():
        Carga.objects.filter(vigente=True).update(vigente=False)
        carga = Carga.objects.create(
            archivo=archivo,
            subido_por=usuario,
            vigente=True,
        )
        objetos = [
            Tarifa(
                carga=carga,
                origen=v["origen"],
                pais=v["pais"],
                destino=v["destino"],
                tipo=v["tipo"],
                t20min=v["t20min"],
                t20max=v["t20max"],
                t40min=v["t40min"],
                t40max=v["t40max"],
                tmin=v["tmin"],
                tmax=v["tmax"],
                fuente=v["fuente"],
                manual=man,
            )
            for v, man in filas
        ]
        Tarifa.objects.bulk_create(objetos)

        ids_a_mantener = list(
            Carga.objects.order_by("-id").values_list("id", flat=True)[:MAX_PLANILLAS]
        )
        Carga.objects.exclude(id__in=ids_a_mantener).delete()


@admin_required
@require_POST
def hacer_vigente(request, cid):
    carga = get_object_or_404(Carga, pk=cid)
    with transaction.atomic():
        Carga.objects.update(vigente=False)
        carga.vigente = True
        carga.save(update_fields=["vigente"])
    messages.success(request, "Planilla vigente actualizada.")
    return redirect("planillas")


@login_required
def cotizar(request):
    carga = carga_vigente()
    if not carga:
        aviso = "Aún no hay una planilla vigente." + (
            " Cárguela para poder cotizar."
            if request.user.is_staff
            else " Pida a un administrador que la cargue."
        )
        messages.info(request, aviso)
        if request.user.is_staff:
            return redirect("planillas")
        return render(request, "cotizador/sin_planilla.html")

    rutas = list(carga.tarifas.values_list("origen", "destino"))
    origenes = sorted({o for o, _ in rutas})
    destinos = sorted({d for _, d in rutas})

    if not request.GET:
        tc, fuente = dolar_sugerido()
        datos = {
            "tc": str(tc.quantize(Decimal("0.01"))).replace(".", ",") if tc else "",
            "modo": "peso",
            "tlc": "1",
        }
        res, errores = None, {}
    else:
        fuente = None
        datos = request.GET
        res, errores = calcular_cotizacion(carga, request.GET)

    return render(
        request,
        "cotizador/cotizar.html",
        {
            "carga": carga,
            "origenes": origenes,
            "destinos": destinos,
            "d": datos,
            "fuente_tc": fuente,
            "res": res,
            "err": errores,
        },
    )


@login_required
@require_POST
def guardar(request):
    carga = carga_vigente()
    if not carga:
        return HttpResponseBadRequest("No hay planilla vigente.")

    origen = (request.POST.get("origen") or "").strip()
    destino = (request.POST.get("destino") or "").strip()
    if not origen or not destino:
        messages.error(request, "Seleccione origen y destino antes de guardar.")
        return redirect("cotizar")

    res, err = calcular_cotizacion(carga, request.POST)
    if err:
        messages.error(request, "No se pudo guardar: revise los datos de la cotización.")
        return redirect("cotizar")

    with transaction.atomic():
        ultimo_num = Cotizacion.objects.aggregate(m=Max("numero"))["m"] or 0
        num = ultimo_num + 1
        m = res["mejor"]
        Cotizacion.objects.create(
            numero=num,
            usuario=request.user,
            carga=carga,
            origen=origen,
            destino=destino,
            modo=res["modo"],
            resumen=res["resumen"],
            tc=res["tc"],
            total_min=m["min"],
            total_max=m["max"],
            detalle={
                "c20": m["c20"],
                "c40": m["c40"],
                "ref": request.POST.get("ref", "")[:100],
            },
        )

    messages.success(request, f"Cotización N° {num} guardada en el historial.")
    return redirect("historial")


@login_required
def historial(request):
    qs = Cotizacion.objects.select_related("usuario", "carga")
    if not request.user.is_staff:
        qs = qs.filter(usuario=request.user)
    filas = list(qs[:200])
    return render(request, "cotizador/historial.html", {"filas": filas})