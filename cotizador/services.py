from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from itertools import product
import io
import json
import math
import re
import time
import urllib.request

from openpyxl import Workbook, load_workbook

from .models import Carga

CAP_20, CAP_40 = 23000, 25000
MAX_PESO = 5_000_000
MAX_PLANILLAS = 5
ARANCEL, IVA = Decimal("0.06"), Decimal("0.19")

COLS = {
    "clave": ["clave"],
    "origen": ["puerto origen", "origen"],
    "pais": ["pais"],
    "destino": ["puerto destino", "destino"],
    "tipo": ["tipo"],
    "t20min": ["20", "min"],
    "t20max": ["20", "max"],
    "t40min": ["40", "min"],
    "t40max": ["40", "max"],
    "tmin": ["transito", "min"],
    "tmax": ["transito", "max"],
    "fuente": ["fuente"],
}
OBLIG = [c for c in COLS if c not in ("clave", "fuente")]
NOMBRES = {
    "origen": "Puerto origen",
    "pais": "País origen",
    "destino": "Puerto destino",
    "tipo": "Tipo de ruta",
    "t20min": "Tarifa 20' mín",
    "t20max": "Tarifa 20' máx",
    "t40min": "Tarifa 40' mín",
    "t40max": "Tarifa 40' máx",
    "tmin": "Tránsito mín",
    "tmax": "Tránsito máx",
    "fuente": "Fuente",
    "clave": "Clave",
}


class ErrorDeCalculo(Exception):
    pass


class PlanillaError(Exception):
    pass


def a_decimal(txt, maxdec=2):
    """Acepta coma o punto decimal, hasta maxdec decimales, y exige un valor > 0."""
    t = str(txt or "").strip().replace(" ", "")
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        raise ValueError("Escriba el número sin separador de miles.")
    t = t.replace(",", ".")
    try:
        d = Decimal(t)
    except InvalidOperation:
        raise ValueError("Ingrese un número válido.")
    if not d.is_finite() or d <= 0:
        raise ValueError("El valor debe ser mayor que cero.")
    if -d.as_tuple().exponent > maxdec:
        raise ValueError(f"Máximo {maxdec} decimales.")
    return d


def clp(x):
    return f"{int(Decimal(x).quantize(Decimal('1'), ROUND_HALF_UP)):,}".replace(",", ".")


def norm(s):
    s = str(s or "").strip().lower()
    for a, b in zip("áéíóúüñ", "aeiouun"):
        s = s.replace(a, b)
    return re.sub(r"\s+", " ", s)


# --- Dólar observado ---
_cache = {"v": None, "t": 0, "falla": 0, "respaldo": None, "t_resp": 0}


def dolar_sugerido():
    """Devuelve (valor, origen) con origen 'api', 'respaldo' o None."""
    ahora = time.time()
    if _cache["v"] and ahora - _cache["t"] < 3600:
        return _cache["v"], "api"
    if ahora - _cache["falla"] > 60:
        try:
            with urllib.request.urlopen("https://mindicador.cl/api/dolar", timeout=3) as r:
                v = Decimal(str(json.load(r)["serie"][0]["valor"]))
            _cache.update(v=v, t=ahora, respaldo=v, t_resp=ahora)
            return v, "api"
        except Exception:
            _cache["falla"] = ahora
    if _cache["respaldo"] and ahora - _cache["t_resp"] < 30 * 86400:
        return _cache["respaldo"], "respaldo"
    return None, None


# --- Motor de cálculo ---
def escenario(a, b, tarifa):
    mn = a * Decimal(str(tarifa.t20min)) + b * Decimal(str(tarifa.t40min))
    mx = a * Decimal(str(tarifa.t20max)) + b * Decimal(str(tarifa.t40max))
    return {
        "c20": a,
        "c40": b,
        "min": mn,
        "max": mx,
        "mid": (mn + mx) / 2,
        "capacidad": a * CAP_20 + b * CAP_40,
    }


def cotizar_por_peso(peso_kg, tarifa):
    peso = int(math.ceil(peso_kg))
    if peso <= 0:
        raise ErrorDeCalculo("El peso debe ser mayor que cero.")
    res = []
    for a, b in product(
        range(math.ceil(peso / CAP_20) + 1),
        range(math.ceil(peso / CAP_40) + 1),
    ):
        cap = a * CAP_20 + b * CAP_40
        if cap < peso or a + b == 0:
            continue
        if (a and cap - CAP_20 >= peso) or (b and cap - CAP_40 >= peso):
            continue
        res.append(escenario(a, b, tarifa))
    res.sort(key=lambda e: (e["mid"], e["c20"] + e["c40"], -e["c20"]))
    return res[:4]


def cotizar_por_contenedores(tipo, cantidad, tarifa):
    if tipo not in ("20", "40"):
        raise ErrorDeCalculo("Tipo de contenedor no válido.")
    if cantidad < 1:
        raise ErrorDeCalculo("La cantidad debe ser un entero positivo.")
    return [
        escenario(cantidad, 0, tarifa) if tipo == "20" else escenario(0, cantidad, tarifa)
    ]


def impuestos(flete, valor_merc, tlc):
    cif = valor_merc + flete
    arancel = Decimal(0) if tlc else cif * ARANCEL
    iva = (cif + arancel) * IVA
    return {"cif": cif, "arancel": arancel, "iva": iva, "total": cif + arancel + iva}


def calcular_cotizacion(carga, data):
    err, modo = {}, data.get("modo", "peso")
    origen = (data.get("origen") or "").strip()
    destino = (data.get("destino") or "").strip()
    tarifa = carga.tarifas.filter(origen=origen, destino=destino).first()

    tc = None
    try:
        tc = a_decimal(data.get("tc"))
    except ValueError as e:
        err["tc"] = str(e)

    peso_kg = cant = None
    unidad_peso = (data.get("unidad_peso") or "kg").strip().lower()
    if modo == "peso":
        try:
            if unidad_peso == "t":
                peso_t = a_decimal(data.get("peso"), 3)
                peso_kg = peso_t * Decimal("1000")
            else:
                unidad_peso = "kg"
                peso_kg = a_decimal(data.get("peso"), 0)

            if peso_kg > MAX_PESO:
                if unidad_peso == "t":
                    err["peso"] = f"El peso máximo es {clp(MAX_PESO // 1000)} t ({clp(MAX_PESO)} kg)."
                else:
                    err["peso"] = f"El peso máximo es {clp(MAX_PESO)} kg."
        except ValueError as e:
            err["peso"] = str(e)
    else:
        try:
            cant = a_decimal(data.get("cantidad"), 0)
            if cant != int(cant) or cant > 500:
                err["cantidad"] = "Ingrese un entero entre 1 y 500."
        except ValueError:
            err["cantidad"] = "Ingrese un entero positivo."

    valor = None
    if (data.get("valor_merc") or "").strip():
        try:
            valor = a_decimal(data["valor_merc"])
        except ValueError as e:
            err["valor_merc"] = str(e)

    if not tarifa and not err:
        err["ruta"] = "Esa combinación de origen y destino no tiene tarifa en la planilla vigente."
    if err:
        return None, err

    try:
        if modo == "peso":
            esc = cotizar_por_peso(peso_kg, tarifa)
            if unidad_peso == "t":
                peso_t_txt = str(peso_t.normalize()).replace(".", ",")
                resumen = f"{peso_t_txt} t ({clp(peso_kg)} kg)"
            else:
                resumen = f"{clp(peso_kg)} kg"
        else:
            tipo = data.get("tipo", "20")
            esc = cotizar_por_contenedores(tipo, int(cant), tarifa)
            resumen = f"{int(cant)} × {tipo}'"
    except ErrorDeCalculo as e:
        return None, {"general": str(e)}

    tlc = data.get("tlc") == "1"
    for e in esc:
        e["clp_min"], e["clp_max"] = e["min"] * tc, e["max"] * tc
        if valor:
            e["imp_min"] = impuestos(e["min"], valor, tlc)
            e["imp_max"] = impuestos(e["max"], valor, tlc)

    res = {
        "tarifa": tarifa,
        "esc": esc,
        "mejor": esc[0],
        "tc": tc,
        "valor": valor,
        "tlc": tlc,
        "resumen": resumen,
        "modo": modo,
        "carga": carga,
    }
    return res, {}


# --- Planillas (.xlsx) ---
def carga_vigente():
    return Carga.objects.filter(vigente=True).first()


def leer_planilla(archivo):
    try:
        wb = load_workbook(archivo, read_only=True, data_only=True)
    except Exception:
        raise PlanillaError("El archivo no es una planilla .xlsx válida.")
    hoja = next((wb[n] for n in wb.sheetnames if "tarifa" in norm(n)), None)
    if hoja is None:
        raise PlanillaError("No se encontró una hoja de tarifas (su nombre debe contener «Tarifas»).")
    filas = list(hoja.iter_rows(values_only=True))
    if not filas:
        raise PlanillaError("La hoja de tarifas está vacía.")
    enc = [norm(c) for c in filas[0]]
    idx = {}
    for campo, claves in COLS.items():
        for i, h in enumerate(enc):
            if h and all(k in h for k in claves) and i not in idx.values():
                idx[campo] = i
                break
    faltan = [NOMBRES[c] for c in OBLIG if c not in idx]
    if faltan:
        raise PlanillaError("Faltan columnas obligatorias: " + ", ".join(faltan) + ".")
    out = []
    for n, f in enumerate(filas[1:], start=2):
        if not any(c not in (None, "") for c in f):
            continue
        out.append({"fila": n, **{c: ("" if f[i] is None else f[i]) for c, i in idx.items()}})
    if not out:
        raise PlanillaError("La hoja de tarifas no tiene filas de datos.")
    return out


def validar_fila(r):
    e, v = {}, {}
    for c in ("origen", "pais", "destino", "tipo"):
        v[c] = str(r.get(c, "")).strip()
        if not v[c]:
            e[c] = "Campo obligatorio."
    for c in ("t20min", "t20max", "t40min", "t40max"):
        try:
            v[c] = float(str(r.get(c, "")).replace(",", "."))
            if v[c] < 0:
                e[c] = "No puede ser negativa."
        except ValueError:
            e[c] = "Debe ser numérica."
    for c in ("tmin", "tmax"):
        try:
            v[c] = int(float(str(r.get(c, "")).replace(",", ".")))
            if v[c] < 0:
                e[c] = "No puede ser negativo."
        except ValueError:
            e[c] = "Debe ser un número."
    for a, b in (("t20min", "t20max"), ("t40min", "t40max"), ("tmin", "tmax")):
        if a not in e and b not in e and v[a] > v[b]:
            e[a] = "El mínimo no puede superar al máximo."
    v["fuente"] = str(r.get("fuente", "") or "").strip()
    clave = str(r.get("clave", "") or "").strip()
    if clave and "origen" not in e and "destino" not in e:
        if norm(clave) != norm(f"{v['origen']}|{v['destino']}"):
            e["clave"] = f"La Clave «{clave}» no coincide con {v['origen']}|{v['destino']}."
    v["clave"] = clave
    return v, e



def plantilla_ejemplo():
    wb = Workbook()
    ws = wb.active
    ws.title = "Tarifas Referencia"
    ws.append([
        "Clave", "Puerto origen", "País origen", "Puerto destino", "Tipo de ruta",
        "Tarifa 20' mín", "Tarifa 20' máx", "Tarifa 40' mín", "Tarifa 40' máx",
        "Tránsito mín", "Tránsito máx", "Fuente",
    ])
    datos = [
        ("Shanghai", "China", "Valparaíso", "Directo", 1650, 2850, 2400, 4100, 32, 38, "Ejemplo"),
        ("Shanghai", "China", "San Antonio", "Directo", 1500, 2600, 2400, 4000, 30, 36, "Ejemplo"),
        ("Qingdao", "China", "San Antonio", "Directo", 1750, 2950, 2650, 4400, 33, 39, "Ejemplo"),
        ("Qingdao", "China", "San Antonio", "Transbordo", 1900, 3150, 2800, 4600, 38, 46, "Ejemplo (ruta repetida)"),
        ("Ningbo", "China", "Valparaíso", "Directo", 1700, 2900, 2500, 4200, 34, 40, "Ejemplo"),
        ("Busan", "Corea del Sur", "San Antonio", "Transbordo", 1800, 3000, 2700, 4500, 36, 44, "Ejemplo"),
        ("Singapur", "Singapur", "Valparaíso", "Transbordo", 1600, 2800, 2450, 4150, 35, 42, "Ejemplo"),
        ("San Antonio", "Chile", "Callao (Perú)", "Directo", 900, 900, 970, 970, 3, 5, "Actualización (tránsito ref. 5-3)"),
        ("Valparaíso", "Chile", "Callao (Perú)", "Directo", 900, 900, 970, 970, 3, 5, "Actualización (tránsito ref. 5-3)"),
    ]
    for o, p, d, t, a, b, c, e, m, n, f in datos:
        ws.append([f"{o}|{d}", o, p, d, t, a, b, c, e, m, n, f])
    ws["A11"], ws["B11"], ws["C11"], ws["D11"] = "Singapur|Valparaíso", "Qingdao", "China", "Valparaíso"
    ws["E11"], ws["F11"], ws["G11"], ws["H11"], ws["I11"], ws["J11"], ws["K11"], ws["L11"] = (
        "Directo", 1700, 2900, 2550, 4300, 33, 39, "Ejemplo (Clave inconsistente)"
    )
    for col, w in zip("ABCDEFGHIJKL", (22, 16, 16, 16, 12, 12, 12, 12, 12, 11, 11, 28)):
        ws.column_dimensions[col].width = w
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf