from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from itertools import product
import io
import json
import logging
import math
import re
import time
from datetime import date, datetime, timedelta, timezone as dt_timezone
import urllib.request

from pathlib import Path

from django.conf import settings
from openpyxl import Workbook, load_workbook

from .models import Carga

logger = logging.getLogger(__name__)

# Según el cliente (reunión 2, P14): "siempre se calcula en base al tonelaje
# máximo de 25 TN" por contenedor. Si cambia, basta con editar estos valores.
CAP_20, CAP_40 = 25000, 25000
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
    "embarcador": ["embarcador"],
}
OBLIG = [c for c in COLS if c not in ("clave", "fuente", "embarcador")]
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
    "embarcador": "Embarcador",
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
# Rango aceptado para el tipo de cambio (pesos chilenos por 1 dólar).
# Es el precio de UN dólar, por eso no depende del tamaño de la carga:
# una carga de miles de toneladas usa el mismo dólar que una pequeña.
TC_MIN, TC_MAX = Decimal("500"), Decimal("2000")
# Si el valor ingresado se aleja más que esto del dólar observado, se avisa
TC_TOLERANCIA = Decimal("0.05")

_cache = {"v": None, "fecha": None, "fuente": None, "t": 0, "respaldo": None, "serie": None}
_fallas = {}  # fuente -> momento de su última falla
# El último dólar obtenido se guarda en un archivo para que sobreviva a
# reinicios del servidor (si no, al reiniciar no habría valor de respaldo)
ARCHIVO_DOLAR = Path(settings.BASE_DIR) / "ultimo_dolar.json"
ESPERA_TRAS_FALLA = 300  # segundos antes de volver a probar una fuente que falló
TIMEOUT_FUENTE = 4


def _get_json(url):
    req = urllib.request.Request(
        url,
        headers={"User-Agent": "Mozilla/5.0 (CotizadorCINTAC)", "Accept": "application/json"},
    )
    with urllib.request.urlopen(req, timeout=TIMEOUT_FUENTE) as r:
        return json.load(r)


def _de_mindicador():
    serie = _get_json("https://mindicador.cl/api/dolar")["serie"]
    # mindicador entrega ~30 días hábiles (el más reciente primero): se guardan
    # para el gráfico de la página de inicio
    _cache["serie"] = sorted(
        ((date.fromisoformat(str(d["fecha"])[:10]), Decimal(str(d["valor"]))) for d in serie[:30]),
        key=lambda x: x[0],
    )
    dato = serie[0]
    return Decimal(str(dato["valor"])), date.fromisoformat(str(dato["fecha"])[:10])


def _de_open_er_api():
    dato = _get_json("https://open.er-api.com/v6/latest/USD")
    if dato.get("result") != "success":
        raise ValueError("respuesta sin éxito")
    fecha = datetime.fromtimestamp(int(dato["time_last_update_unix"]), tz=dt_timezone.utc).date()
    return Decimal(str(dato["rates"]["CLP"])).quantize(Decimal("0.01")), fecha


def _de_currency_api():
    dato = _get_json("https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@latest/v1/currencies/usd.min.json")
    return Decimal(str(dato["usd"]["clp"])).quantize(Decimal("0.01")), date.fromisoformat(dato["date"])


# Se prueban en orden. La primera es el dólar observado oficial (Banco Central,
# vía mindicador.cl); las otras dos son tipo de cambio de mercado, sin clave.
FUENTES_DOLAR = [
    ("mindicador.cl (dólar observado)", _de_mindicador),
    ("open.er-api.com (mercado)", _de_open_er_api),
    ("currency-api (mercado)", _de_currency_api),
]


def _leer_respaldo():
    if _cache["respaldo"] is None:
        try:
            dato = json.loads(ARCHIVO_DOLAR.read_text(encoding="utf-8"))
            _cache["respaldo"] = (
                Decimal(dato["valor"]),
                date.fromisoformat(dato["fecha"]),
                dato.get("fuente", ""),
                float(dato["t"]),
            )
            if _cache["serie"] is None and dato.get("serie"):
                _cache["serie"] = [(date.fromisoformat(f), Decimal(v)) for f, v in dato["serie"]]
        except Exception:
            pass
    return _cache["respaldo"]


def _guardar_respaldo(v, fecha, fuente, t):
    _cache["respaldo"] = (v, fecha, fuente, t)
    try:
        ARCHIVO_DOLAR.write_text(
            json.dumps({
                "valor": str(v),
                "fecha": fecha.isoformat(),
                "fuente": fuente,
                "t": t,
                "serie": [[f.isoformat(), str(x)] for f, x in (_cache["serie"] or [])],
            }),
            encoding="utf-8",
        )
    except Exception:
        pass


def dolar_sugerido():
    """Devuelve (valor, origen, fecha, fuente). origen: 'api', 'respaldo' o None.

    Se consulta como máximo una vez cada 30 minutos. Si una fuente falla, se
    pasa a la siguiente y no se vuelve a probar hasta 5 minutos después.
    Si todas fallan, se usa el último valor guardado (hasta 30 días).
    """
    ahora = time.time()
    if _cache["v"] and ahora - _cache["t"] < 1800:
        return _cache["v"], "api", _cache["fecha"], _cache["fuente"]

    for nombre, consultar in FUENTES_DOLAR:
        if ahora - _fallas.get(nombre, 0) < ESPERA_TRAS_FALLA:
            continue
        try:
            v, fecha = consultar()
            if not (TC_MIN <= v <= TC_MAX):
                raise ValueError(f"valor fuera de rango: {v}")
        except Exception as exc:
            _fallas[nombre] = ahora
            logger.warning("No se pudo obtener el dólar de %s: %r", nombre, exc)
            continue
        _cache.update(v=v, fecha=fecha, fuente=nombre, t=ahora)
        _guardar_respaldo(v, fecha, nombre, ahora)
        return v, "api", fecha, nombre

    resp = _leer_respaldo()
    if resp and ahora - resp[3] < 30 * 86400:
        return resp[0], "respaldo", resp[1], resp[2]
    return None, None, None, None


def resumen_dolar():
    """Datos para el widget del dólar: valor actual, variación y serie de ~30 días."""
    v, origen, fecha, fuente = dolar_sugerido()
    if _cache["serie"] is None:
        _leer_respaldo()
    serie = list(_cache["serie"] or [])
    variacion = None
    if v is not None and serie:
        # Valor anterior: el último de la serie con fecha distinta a la actual
        anteriores = [x for f, x in serie if fecha is None or f < fecha]
        if anteriores:
            ant = anteriores[-1]
            variacion = {
                "anterior": str(ant),
                "dif": str((v - ant).quantize(Decimal("0.01"))),
                "pct": str(((v - ant) / ant * 100).quantize(Decimal("0.01"))),
            }
    return {
        "valor": str(v) if v is not None else None,
        "origen": origen,
        "fecha": fecha.isoformat() if fecha else None,
        "fuente": fuente,
        "variacion": variacion,
        "serie": [{"fecha": f.isoformat(), "valor": str(x)} for f, x in serie],
        "consultado": datetime.now().isoformat(timespec="seconds"),
    }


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


MAX_MARGEN = 100


def transito_con_margen(tarifa, margen_pct, desde=None):
    """Días de tránsito con el margen de contingencia (P17) y fechas de llegada estimadas."""
    factor = 1 + Decimal(margen_pct) / 100
    dmin = math.ceil(Decimal(tarifa.tmin) * factor)
    dmax = math.ceil(Decimal(tarifa.tmax) * factor)
    desde = desde or date.today()
    return {
        "min": dmin,
        "max": dmax,
        "extra_min": dmin - tarifa.tmin,
        "extra_max": dmax - tarifa.tmax,
        "eta_min": desde + timedelta(days=dmin),
        "eta_max": desde + timedelta(days=dmax),
    }


def nombre_embarcador(tarifa):
    return tarifa.embarcador or "Sin embarcador"


def calcular_cotizacion(carga, data):
    err, modo = {}, data.get("modo", "peso")
    origen = (data.get("origen") or "").strip()
    destino = (data.get("destino") or "").strip()
    tarifas = list(carga.tarifas.filter(origen=origen, destino=destino).order_by("embarcador"))

    tc = None
    try:
        tc = a_decimal(data.get("tc"))
        if not (TC_MIN <= tc <= TC_MAX):
            err["tc"] = (
                f"El tipo de cambio debe estar entre {clp(TC_MIN)} y {clp(TC_MAX)} pesos por dólar. "
                "Es el valor de 1 dólar, no el total de la carga."
            )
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

    # Costos locales opcionales (P16): se suman después del flete
    costo_local = Decimal(0)
    if (data.get("costo_local") or "").strip():
        try:
            costo_local = a_decimal(data["costo_local"])
        except ValueError as e:
            err["costo_local"] = str(e)

    # Margen de contingencia sobre los días de viaje (P17)
    margen = 0
    if (data.get("margen") or "").strip() not in ("", "0"):
        try:
            m = a_decimal(data["margen"], 0)
            if m > MAX_MARGEN:
                err["margen"] = f"El margen debe estar entre 0 y {MAX_MARGEN}%."
            else:
                margen = int(m)
        except ValueError:
            err["margen"] = f"Ingrese un porcentaje entero entre 0 y {MAX_MARGEN}."

    if not tarifas and not err:
        err["ruta"] = "Esa combinación de origen y destino no tiene tarifa en la planilla vigente."
    if err:
        return None, err

    tlc = data.get("tlc") == "1"

    def completar(e):
        e["min_total"] = e["min"] + costo_local
        e["max_total"] = e["max"] + costo_local
        e["clp_min"], e["clp_max"] = e["min_total"] * tc, e["max_total"] * tc
        if valor:
            # El seguro lo contrata CINTAC directamente (P16): CIF = mercancía + flete
            e["imp_min"] = impuestos(e["min"], valor, tlc)
            e["imp_max"] = impuestos(e["max"], valor, tlc)
        return e

    # Una oferta por embarcador (P8: se cotiza con 3 embarcadores y se compara)
    ofertas = []
    try:
        for tarifa in tarifas:
            if modo == "peso":
                esc = cotizar_por_peso(peso_kg, tarifa)
            else:
                tipo = data.get("tipo", "20")
                esc = cotizar_por_contenedores(tipo, int(cant), tarifa)
            ofertas.append({
                "tarifa": tarifa,
                "embarcador": nombre_embarcador(tarifa),
                "esc": [completar(e) for e in esc],
                "mejor": esc[0],
                "transito": transito_con_margen(tarifa, margen),
            })
    except ErrorDeCalculo as e:
        return None, {"general": str(e)}

    if modo == "peso":
        if unidad_peso == "t":
            peso_t_txt = format(peso_t.normalize(), "f").replace(".", ",")  # evita "1,2E+2"
            resumen = f"{peso_t_txt} t ({clp(peso_kg)} kg)"
        else:
            resumen = f"{clp(peso_kg)} kg"
    else:
        resumen = f"{int(cant)} × {data.get('tipo', '20')}'"

    # Más económica (punto medio del rango) y más rápida (tránsito máximo)
    barata = min(ofertas, key=lambda o: (o["mejor"]["mid"], o["transito"]["max"]))
    rapida = min(ofertas, key=lambda o: (o["transito"]["max"], o["transito"]["min"], o["mejor"]["mid"]))
    for o in ofertas:
        o["es_barata"] = o is barata
        o["es_rapida"] = o is rapida
        o["dif_mid"] = o["mejor"]["mid"] - barata["mejor"]["mid"]
    ofertas.sort(key=lambda o: (o["mejor"]["mid"], o["transito"]["max"]))

    # Oferta elegida: la que indique el usuario, o la más económica
    elegida = barata
    sel = (data.get("emb") or "").strip()
    if sel:
        elegida = next((o for o in ofertas if str(o["tarifa"].pk) == sel), barata)

    res = {
        "ofertas": ofertas,
        "elegida": elegida,
        "tarifa": elegida["tarifa"],
        "esc": elegida["esc"],
        "mejor": elegida["mejor"],
        "transito": elegida["transito"],
        "embarcador": elegida["embarcador"],
        "tc": tc,
        "valor": valor,
        "tlc": tlc,
        "costo_local": costo_local,
        "margen": margen,
        "resumen": resumen,
        "modo": modo,
        "carga": carga,
        "origen": origen,
        "destino": destino,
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
    v["embarcador"] = str(r.get("embarcador", "") or "").strip()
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
        "Tránsito mín", "Tránsito máx", "Embarcador", "Fuente",
    ])
    # Valores ficticios de ejemplo: cada ruta se cotiza con hasta 3 embarcadores
    datos = [
        ("Shanghai", "China", "San Antonio", "Directo", 1500, 2600, 2400, 4000, 30, 36, "Embarcador A", "Ejemplo"),
        ("Shanghai", "China", "San Antonio", "Directo", 1420, 2500, 2300, 3900, 33, 40, "Embarcador B", "Ejemplo"),
        ("Shanghai", "China", "San Antonio", "Transbordo", 1350, 2350, 2200, 3700, 38, 46, "Embarcador C", "Ejemplo"),
        ("Shanghai", "China", "Valparaíso", "Directo", 1650, 2850, 2400, 4100, 32, 38, "Embarcador A", "Ejemplo"),
        ("Shanghai", "China", "Valparaíso", "Directo", 1600, 2800, 2450, 4150, 31, 37, "Embarcador B", "Ejemplo"),
        ("Qingdao", "China", "San Antonio", "Directo", 1750, 2950, 2650, 4400, 33, 39, "Embarcador A", "Ejemplo"),
        ("Qingdao", "China", "San Antonio", "Transbordo", 1900, 3150, 2800, 4600, 38, 46, "Embarcador A", "Ejemplo (ruta repetida)"),
        ("Busan", "Corea del Sur", "San Antonio", "Transbordo", 1800, 3000, 2700, 4500, 36, 44, "Embarcador A", "Ejemplo"),
        ("Busan", "Corea del Sur", "San Antonio", "Directo", 1880, 3100, 2750, 4600, 30, 35, "Embarcador B", "Ejemplo"),
        ("Busan", "Corea del Sur", "San Antonio", "Transbordo", 1700, 2900, 2600, 4400, 40, 48, "Embarcador C", "Ejemplo"),
    ]
    for o, p, d, t, a, b, c, e, m, n, emb, f in datos:
        ws.append([f"{o}|{d}", o, p, d, t, a, b, c, e, m, n, emb, f])
    ws.append([
        "Singapur|Valparaíso", "Qingdao", "China", "Valparaíso", "Directo",
        1700, 2900, 2550, 4300, 33, 39, "Embarcador B", "Ejemplo (Clave inconsistente)",
    ])
    for col, w in zip("ABCDEFGHIJKLM", (22, 16, 16, 16, 12, 12, 12, 12, 12, 11, 11, 18, 28)):
        ws.column_dimensions[col].width = w
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
