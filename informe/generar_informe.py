#!/usr/bin/env python3
"""Informe de Finanzas R&L (reglas del plan 2027 por cajitas). Solo lee; no cambia la hoja.

Uso: python3 generar_informe.py hoja.xlsx salida.html [AAAA-MM-DDTHH:MM]
La hoja es la exportación .xlsx de «Finanzas R&L - datos». El tercer argumento
es la hora de Colombia que se toma como «ahora» (por defecto, la actual).
Las cuentas siguen las mismas reglas que index.html de la app.
Imprime un resumen en JSON para escribir el mensaje.
"""
import calendar
import json
import math
import sys
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from html import escape

import openpyxl

CO = timezone(timedelta(hours=-5))
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]
DIAS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
BOLSAS = {"ESENCIALES": "Esenciales", "INVERSIONES": "Inversiones", "EMERGENCIA": "Fondo de emergencia",
          "SOAT_TECNO": "SOAT y Tecno", "RECOMPENSAS": "Recompensas", "VIAJES": "Viajes"}
COMER_FUERA = {("RECOMPENSAS", "Comida calle"), ("RECOMPENSAS", "Antojos"), ("RECOMPENSAS", "Salidas"),
               ("ESENCIALES", "Almuerzo RYL"), ("ESENCIALES", "Desayuno RYL")}
TOPES_BASE = {"ESENCIALES": {"Ropa": 300000}, "GRUPOS": {"Comer fuera": 900000}}
ARRIENDO_BASE = 1000000
DIA_ARRIENDO = 5

# ---- Plan 2027 por cajitas (igual que PLAN0 de index.html, desde enero de 2027) ----
PLAN_INICIO = (2027, 1)
META_PCT, COLCHON = 15, 3_000_000
# (clave, nombre, monto, bolsa, categorías o None = toda la bolsa, tipo: fijo | ahorro | tope)
PLAN = [
    ("F_ARR", "Arriendo", 800000, "ESENCIALES", ["Arriendo"], "fijo"),
    ("F_SER", "Servicios (luz, agua y otros)", 300000, "ESENCIALES", ["Servicios"], "fijo"),
    ("F_VIV", "Víveres", 1000000, "ESENCIALES", ["Compra de víveres"], "fijo"),
    ("F_AME", "Amelia", 500000, "ESENCIALES", ["Amelia"], "fijo"),
    ("F_VIC", "Victoria", 500000, "ESENCIALES", ["Victoria", "Niñas (otros)"], "fijo"),
    ("ALM", "Almuerzos", 400000, "ESENCIALES", ["Almuerzo RYL"], "fijo"),
    ("DES", "Desayunos", 100000, "ESENCIALES", ["Desayuno RYL"], "fijo"),
    ("SOATF", "SOAT y Tecno", None, "SOAT_TECNO", None, "ahorro"),
    ("F_DEU", "Deudas (estufa)", 120000, "ESENCIALES", ["Deudas"], "fijo"),
    ("F_CLA", "Claude (US$20 al mes)", None, "ESENCIALES", ["Claude (cloud)"], "fijo"),
    ("F_GOO", "Google (almacenamiento)", 20000, "ESENCIALES", ["Google RYL"], "fijo"),
    ("F_GMO", "Gasolina motos", 120000, "ESENCIALES", ["Gasolina moto"], "fijo"),
    ("F_GCA", "Gasolina carro", 100000, "ESENCIALES", ["Gasolina carro"], "fijo"),
    ("F_GAS", "Gas carro", 60000, "ESENCIALES", ["Gas carro"], "fijo"),
    ("F_CLR", "Claro hogar", 210000, "ESENCIALES", ["Claro hogar"], "fijo"),
    ("F_MOV", "Movistar", 120000, "ESENCIALES", ["Movistar"], "fijo"),
    ("F_MED", "Medicamentos", 100000, "ESENCIALES", ["Medicamentos"], "fijo"),
    ("F_VEN", "Venus (mascota)", 50000, "ESENCIALES", ["Mascotas"], "ahorro"),
    ("F_MAN", "Mantenimiento de vehículos", 100000, "ESENCIALES", ["Mantenimiento vehículos"], "ahorro"),
    ("F_FEC", "Fechas especiales", 250000, "ESENCIALES", ["Fechas especiales"], "ahorro"),
    ("F_GYM", "Gimnasio", 58400, "ESENCIALES", ["Gimnasio"], "ahorro"),
    ("F_SUP", "Suplementos", 50000, "ESENCIALES", ["Complementos gym"], "ahorro"),
    ("F_VAC", "Vacaciones", 100000, "VIAJES", None, "ahorro"),
    ("INV", "CEM y WhatsApp", 350000, "INVERSIONES", None, "fijo"),
    ("T_PEL", "Peluquería", 75000, "ESENCIALES", ["Peluquería"], "fijo"),
    ("T_PAR", "Parqueadero carro", 30000, "ESENCIALES", ["Parqueadero carro"], "fijo"),
    ("T_PAM", "Parqueadero motos", 20000, "ESENCIALES", ["Parqueadero moto"], "fijo"),
    ("UNI", "Meta Universidad", None, None, None, "meta"),
    ("T_COM", "Comida en la calle", 350000, "RECOMPENSAS", ["Comida calle"], "tope"),
    ("T_SAL", "Salidas", 250000, "RECOMPENSAS", ["Salidas"], "tope"),
    ("T_ANT", "Antojos", 80000, "RECOMPENSAS", ["Antojos"], "tope"),
    ("T_ROP", "Ropa", 180000, "ESENCIALES", ["Ropa"], "tope"),
    ("T_MAQ", "Maquillaje", 100000, "ESENCIALES", ["Maquillaje"], "tope"),
]


def monto_plan(clave, base, plan_cfg, mes):
    """Monto mensual de una cajita: el de Ajustes si lo cambiaron, si no el del plan."""
    amts = plan_cfg.get("amts") or {}
    if clave != "F_CLA" and clave in amts:
        return n(amts[clave])
    if clave == "F_CLA":
        return round(n(plan_cfg.get("usd") or 20) * n(plan_cfg.get("trm") or 3750) / 1000) * 1000
    if clave == "SOATF":
        return 342000 if mes[1] <= 5 else 233000
    if clave == "UNI":
        return 450000 if mes <= (PLAN_INICIO[0], 7) else 200000
    return base


def n(x):
    return float(x or 0)


def pesos(v):
    v = round(v)
    return ("-" if v < 0 else "") + "$" + f"{abs(v):,}".replace(",", ".")


def corto(v):
    a, s = abs(v), "-" if v < 0 else ""
    if a >= 999500:
        return f"{s}${a / 1e6:.2f}".replace(".", ",") + " M"
    if a >= 1000:
        return f"{s}${round(a / 1000)} mil"
    return f"{s}${round(a)}"


def leer(ruta):
    libro = openpyxl.load_workbook(ruta, read_only=True)
    filas, vistos = [], set()
    for f in libro["movimientos"].iter_rows(min_row=2, values_only=True):
        if len(f) > 2 and f[2]:
            r = json.loads(f[2])
            if r["id"] not in vistos:
                vistos.add(r["id"])
                filas.append(r)
    ajustes = {f[0]: json.loads(f[1]) for f in libro["ajustes"].iter_rows(min_row=2, values_only=True)
               if f[0] and f[1]}
    if not filas:
        raise SystemExit("La hoja no trae movimientos: no se genera el informe.")
    return filas, ajustes


def categoria(r):
    sub = str(r.get("sub") or "")
    return sub if r.get("desc") is not None else sub.split(" · ")[0]


def detalle(r):
    if r.get("desc") is not None:
        return str(r["desc"])
    return " · ".join(str(r.get("sub") or "").split(" · ")[1:])


def calcular(filas, ajustes, ahora):
    anulados = {r.get("ref") for r in filas if r["kind"] == "void"}
    vivos = []
    for r in filas:
        if r["kind"] == "void" or r["group"] in anulados:
            continue
        r["t"] = datetime.fromisoformat(r["ts"].replace("Z", "+00:00")).astimezone(CO)
        if r["t"] <= ahora:
            vivos.append(r)
    vivos.sort(key=lambda r: r["ts"])
    cfg = ajustes.get("cfg", {})
    # Cierre de año: cada 1 de enero (hora de Colombia) bolsas y préstamos arrancan en cero; las metas conservan todo.
    corte = datetime(ahora.year, 1, 1, tzinfo=CO) if (ahora.year >= 2027 and cfg.get("yearClose", True) is not False) else None
    vivos_c = [r for r in vivos if corte is None or r["t"] >= corte]
    mes = (ahora.year, ahora.month)
    previo = (ahora.year - 1, 12) if ahora.month == 1 else (ahora.year, ahora.month - 1)
    dias_mes = calendar.monthrange(*mes)[1]
    de = lambda r: (r["t"].year, r["t"].month)
    c = {"mes": mes, "previo": previo, "dias": dias_mes, "ahora": ahora}

    c["bolsas"] = {b: sum(n(r["delta"]) for r in vivos_c if r["bag"] == b) for b in BOLSAS}
    # Gasto real = gastos + préstamos internos: la app no guarda aparte el gasto que pagó un préstamo.
    salidas = [r for r in vivos if r["kind"] in ("expense", "loan") and n(r["delta"]) < 0]
    gastos = [r for r in vivos if r["kind"] == "expense"]
    entra = [r for r in vivos if r["kind"] == "income"]
    suma = lambda rs: -sum(n(r["delta"]) for r in rs)
    c["gastado"] = suma(r for r in salidas if de(r) == mes)
    c["prestado_mes"] = suma(r for r in salidas if de(r) == mes and r["kind"] == "loan")
    c["gastado_previo"] = suma(r for r in salidas if de(r) == previo and r["t"].day <= ahora.day)
    c["ingresos"] = -suma(r for r in entra if de(r) == mes)
    c["por_dia"] = [suma(r for r in salidas if de(r) == mes and r["t"].day == d) for d in range(1, dias_mes + 1)]
    ayer = (ahora - timedelta(days=1)).date()
    c["ayer"] = ayer
    c["gasto_ayer"] = suma(r for r in salidas if r["t"].date() == ayer)
    movs, ingresos_vistos = [], set()
    for r in vivos:
        if r["t"].date() != ayer:
            continue
        if r["kind"] == "expense":
            movs.append((categoria(r), detalle(r), n(r["delta"]), BOLSAS.get(r["bag"], "")))
        elif r["kind"] == "loan" and n(r["delta"]) < 0:
            movs.append(("Préstamo interno", categoria(r), n(r["delta"]), BOLSAS.get(r["bag"], "")))
        elif r["kind"] == "income" and r["group"] not in ingresos_vistos:
            ingresos_vistos.add(r["group"])
            total = sum(n(x["delta"]) for x in entra if x["group"] == r["group"])
            movs.append(("Ingreso: " + categoria(r), detalle(r), total, "Todas las bolsas"))
    c["movs"] = sorted(movs, key=lambda m: -abs(m[2]))

    cats, cats_prev = defaultdict(float), defaultdict(float)
    for r in salidas:
        k = "Comer fuera" if (r["bag"], categoria(r)) in COMER_FUERA else categoria(r)
        if r["kind"] == "loan":
            k = "Préstamos internos"
        if de(r) == mes:
            cats[k] -= n(r["delta"])
        elif de(r) == previo and r["t"].day <= ahora.day:
            cats_prev[k] -= n(r["delta"])
    orden = sorted(cats.items(), key=lambda x: -x[1])
    c["cats"] = [(k, v, cats_prev[k]) for k, v in orden[:8]]
    if len(orden) > 8:
        c["cats"].append((f"Las otras {len(orden) - 8}", sum(v for _, v in orden[8:]), None))

    plan_on = mes >= PLAN_INICIO
    plan_cfg = cfg.get("plan") or {}
    c["plan_on"] = plan_on
    c["plan"] = []
    if plan_on:
        gm = [r for r in gastos if de(r) == mes]
        for clave, nombre, base, bolsa, cats, tipo in PLAN:
            monto = monto_plan(clave, base, plan_cfg, mes)
            if tipo == "meta":
                continue
            usado = suma(r for r in gm if r["bag"] == bolsa and (cats is None or categoria(r) in cats))
            if tipo in ("fijo", "ahorro") and monto:
                est = "pasada" if usado > monto * 1.0001 else "pagada" if usado >= monto else "por pagar" if tipo == "fijo" else "ahorra"
            elif tipo == "tope":
                est = "pasada" if usado > monto else "ok"
            else:
                est = "ahorra"
            c["plan"].append({"k": clave, "n": nombre, "monto": monto, "usado": usado, "tipo": tipo, "est": est})
        oblig = sum(p["monto"] for p in c["plan"] if p["tipo"] in ("fijo", "ahorro"))
        topes_tot = sum(p["monto"] for p in c["plan"] if p["tipo"] == "tope")
        c["plan_min"] = math.ceil((oblig + monto_plan("UNI", 0, plan_cfg, mes)) / (1 - META_PCT / 100))
        c["plan_min_topes"] = math.ceil((oblig + monto_plan("UNI", 0, plan_cfg, mes) + topes_tot) / (1 - META_PCT / 100))
        c["fondo_tope"] = 3 * (oblig + monto_plan("UNI", 0, plan_cfg, mes))
        c["por_pagar"] = sum(p["monto"] - p["usado"] for p in c["plan"] if p["est"] == "por pagar")

    limites = {k[7:]: v for k, v in ajustes.items() if k.startswith("limits:")}
    clave = "%d-%02d" % mes
    base = limites.get(clave) or limites.get(max((k for k in limites if k < clave), default=""), {})
    topes = {b: dict(v) for b, v in base.items()}
    for b, v in TOPES_BASE.items():
        for k, t in v.items():
            topes.setdefault(b, {}).setdefault(k, t)
    if plan_on:
        topes = {}
        for p in PLAN:
            if p[5] == "tope":
                topes.setdefault(p[3], {})[p[4][0]] = monto_plan(p[0], p[2], plan_cfg, mes)
    c["topes"] = []
    for b, v in topes.items():
        for k, tope in v.items():
            if n(tope) <= 0:
                continue
            es = (lambda r: (r["bag"], categoria(r)) in COMER_FUERA) if b == "GRUPOS" else \
                 (lambda r: r["bag"] == b and categoria(r) == k)
            usado = suma(r for r in gastos if de(r) == mes and es(r))
            c["topes"].append({"n": k, "tope": n(tope), "usado": usado, "proy": usado / ahora.day * dias_mes})
    c["topes"].sort(key=lambda t: -t["usado"] / t["tope"])

    renta = (800000 if plan_on else ARRIENDO_BASE) if cfg.get("rent") is None else max(0, n(cfg["rent"]))
    if plan_on and "F_ARR" in (plan_cfg.get("amts") or {}) and cfg.get("rent") is None:
        renta = n(plan_cfg["amts"]["F_ARR"])
    pagado = suma(r for r in gastos if de(r) == mes and categoria(r) == "Arriendo")
    falta = max(0, renta - pagado)
    saldo = c["bolsas"]["ESENCIALES"]
    apartado = max(0, min(saldo, falta))
    c["arriendo"] = {"valor": renta, "falta": falta, "apartado": apartado, "libre": saldo - apartado,
                     "hueco": falta - apartado, "dias": min(DIA_ARRIENDO, dias_mes) - ahora.day}

    esenciales = defaultdict(float)
    for r in gastos:
        if r["bag"] == "ESENCIALES" and de(r) < mes:
            esenciales[de(r)] -= n(r["delta"])
    ultimos = [esenciales[m] for m in sorted(esenciales)[-3:]]
    c["mes_esencial"] = sum(ultimos) / len(ultimos) if ultimos else 0

    pagos = -sum(n(r.get("debtDelta")) for r in vivos_c if r["kind"] == "debt_payment")
    c["deudas"] = []
    for r in vivos_c:
        if r["kind"] == "loan" and n(r.get("debtDelta")) > 0:
            abono = min(n(r["debtDelta"]), max(0, pagos))
            pagos -= abono
            if n(r["debtDelta"]) - abono > 0:
                c["deudas"].append((categoria(r), BOLSAS.get(r["bag"], ""), n(r["debtDelta"]) - abono, n(r["debtDelta"])))
    c["deuda"] = sum(d[2] for d in c["deudas"])

    c["metas"] = []
    for g in cfg.get("goals", []):
        propias = [r for r in vivos if r.get("goal") == g["id"]]
        if g.get("mode") == "multi":
            ahorrado = sum(-n(r["delta"]) if r["kind"] == "goal" else -n(r.get("total")) if r["kind"] == "goal_use" else 0
                           for r in propias)
        else:
            ahorrado = c["bolsas"].get(g["bag"], 0)
        este = -sum(n(r["delta"]) for r in propias if r["kind"] == "goal" and de(r) == mes)
        meta = {"n": g["name"], "total": n(g["target"]), "ahorrado": ahorrado, "este": este, "minimo": 0, "fecha": ""}
        if g.get("date") and g.get("mode") == "multi":
            a, m = map(int, g["date"].split("-")[:2])
            quedan = max(1, (a - mes[0]) * 12 + m - mes[1])
            antes = max(0, n(g["target"]) - (ahorrado - este))
            meta["minimo"] = min(antes, max(math.ceil(antes / quedan / 100) * 100, n(g.get("fixed"))))
            meta["fecha"] = f"{MESES[m - 1]} de {a}"
        c["metas"].append(meta)
    c["ultimo"] = vivos[-1]["t"]
    return c


def avisos(c):
    """Lo que hay que mirar hoy, de lo más urgente a lo menos."""
    out = []
    a, dia = c["arriendo"], c["ahora"].day
    if a["falta"] and a["hueco"] > 0:
        cuando = f"y se paga en {a['dias']} días" if a["dias"] > 1 else "y se paga mañana" if a["dias"] == 1 else \
            "y se paga hoy" if a["dias"] == 0 else "y ya pasó el día de pago"
        out.append(("bad" if a["dias"] <= 10 else "warn", f"Faltan {pesos(a['hueco'])} para el arriendo",
                    f"Hay {pesos(a['apartado'])} de {pesos(a['falta'])} en Esenciales {cuando}."))
    for t in c["topes"]:
        if t["usado"] > t["tope"]:
            out.append(("bad", f"{t['n']} se pasó del tope por {pesos(t['usado'] - t['tope'])}",
                        f"Van {pesos(t['usado'])} de {pesos(t['tope'])}."))
        elif dia >= 3 and t["proy"] > t["tope"]:
            out.append(("warn", f"{t['n']} va camino a pasarse del tope",
                        f"Quedan {pesos(t['tope'] - t['usado'])} y, a este ritmo, el mes cerraría en {pesos(t['proy'])}."))
    if c["plan_on"]:
        for p in c["plan"]:
            if p["est"] == "pasada" and p["tipo"] != "tope":
                out.append(("warn", f"{p['n']} se pasó de su cajita por {pesos(p['usado'] - p['monto'])}",
                            f"Van {pesos(p['usado'])} de {pesos(p['monto'])}; lo que falte lo cubre el Fondo como préstamo."))
        fon = c["bolsas"]["EMERGENCIA"]
        if fon < COLCHON:
            out.append(("warn", f"El Fondo está por debajo del colchón de {corto(COLCHON)}",
                        f"Tiene {pesos(fon)}: primero se junta el colchón y luego el sobrante se reparte 50/30/20."))
        elif fon > c["fondo_tope"]:
            out.append(("warn", "El Fondo pasó su tope de 3 meses",
                        f"Tiene {pesos(fon)} y el tope es {pesos(c['fondo_tope'])}: conviene mover el exceso a la meta."))
    for b, v in c["bolsas"].items():
        if v < 0:
            out.append(("bad", f"{BOLSAS[b]} está en rojo", f"El saldo es {pesos(v)}."))
    if c["gastado"] > c["ingresos"]:
        out.append(("warn", f"Este mes ha salido {pesos(c['gastado'] - c['ingresos'])} más de lo que entró",
                    f"Entraron {pesos(c['ingresos'])} y salieron {pesos(c['gastado'])}."))
    for m in c["metas"]:
        if m["minimo"] and m["este"] < m["minimo"]:
            out.append(("warn", f"A la meta {m['n']} le faltan {pesos(m['minimo'] - m['este'])} este mes",
                        f"Van {pesos(m['este'])} de {pesos(m['minimo'])}."))
    return sorted(out, key=lambda x: x[0] != "bad")


ESTADO = {"ok": "Bien", "warn": "Ojo", "bad": "Atención"}


def medidor(pct, estado, marca=None, texto=""):
    m = f'<b class="hoy" style="left:{min(100, marca):.1f}%"></b>' if marca is not None else ""
    return (f'<div class="med" data-t="{escape(texto)}" tabindex="0"><i class="{estado}" '
            f'style="width:{max(0, min(100, pct)):.1f}%"></i>{m}</div>')


def etiqueta(estado, texto=None):
    return f'<span class="tag {estado}">{texto or ESTADO[estado]}</span>'


def pagina(c):
    hoy, dia, mes = c["ahora"], c["ahora"].day, MESES[c["mes"][1] - 1]
    av = avisos(c)
    titulo = av[0][1] if av else f"Todo en orden: arriendo, topes y meta van al día"
    bajada = av[0][2] if av else f"Van {pesos(c['gastado'])} gastados en {mes}."
    a, fondo = c["arriendo"], c["bolsas"]["EMERGENCIA"]

    tope_dia = max(c["por_dia"]) or 1
    cols = "".join(
        f'<div class="col{" fut" if d > dia else ""}{" sel" if d == c["ayer"].day and c["ayer"].month == hoy.month else ""}" '
        f'tabindex="{0 if d <= dia else -1}" data-t="{d} de {mes}: {pesos(v)}"><i style="height:{v / tope_dia * 100:.1f}%"></i>'
        f'<span>{d if d == 1 or d % 5 == 0 else ""}</span></div>' for d, v in enumerate(c["por_dia"], 1))
    tabla_dias = "".join(f"<tr><td>{d} de {mes}</td><td class=n>{pesos(v)}</td></tr>"
                         for d, v in enumerate(c["por_dia"], 1) if d <= dia)
    plan_html = ""
    if c["plan_on"]:
        etq = {"pagada": ("ok", "Pagada"), "por pagar": ("warn", "Por pagar"), "pasada": ("bad", "Pasada"),
               "ahorra": ("ok", "Ahorra"), "ok": ("ok", "Dentro")}
        filas_plan = "".join(
            f'<div class="fila" tabindex="0" data-t="{escape(p["n"])}: {pesos(p["usado"])} de {pesos(p["monto"])}">'
            f'<span>{escape(p["n"])}</span><div><i class="{"sale" if p["est"] == "pasada" else ""}" '
            f'style="width:{min(100, p["usado"] / p["monto"] * 100) if p["monto"] else 0:.1f}%"></i></div>'
            f'<b>{corto(p["usado"])}</b></div>' for p in c["plan"] if p["tipo"] != "tope")
        plan_html = (f'<section><h2>Plan de {mes} por cajitas</h2><div class="grid"><article><header><h3>Por pagar este mes</h3>'
                     f'{etiqueta("warn" if c["por_pagar"] > 0 else "ok", "Pendiente" if c["por_pagar"] > 0 else "Todo pagado")}</header>'
                     f'<p class="big">{pesos(c["por_pagar"])}</p><p>Mínimo de ingresos para llenar todo: {pesos(c["plan_min"])} '
                     f'({pesos(c["plan_min_topes"])} con los topes llenos). Meta de ahorro: {META_PCT} % de cada ingreso. '
                     f'Colchón del Fondo: {pesos(COLCHON)}; tope del Fondo: {pesos(c["fondo_tope"])}.</p></article></div>'
                     f'<div style="margin-top:14px">{filas_plan}</div></section>')
    mayor = max(c["ingresos"], c["gastado"], 1)
    dif = c["gastado"] - c["gastado_previo"]
    nota_dif = (f"{pesos(abs(dif))} {'más' if dif > 0 else 'menos'} que en los mismos días de {MESES[c['previo'][1] - 1]}"
                if c["gastado_previo"] else "")

    lista_av = "".join(f"<li>{etiqueta(e)}<div><h3>{escape(t)}</h3><p>{escape(d)}</p></div></li>" for e, t, d in av[1:])
    movs = "".join(
        f'<li><div><b>{escape(k)}</b><small>{escape(" · ".join(x for x in (d, b) if x))}</small></div>'
        f'<strong class="{"in" if v > 0 else ""}">{"+" if v > 0 else ""}{pesos(v)}</strong></li>' for k, d, v, b in c["movs"])

    topes = ""
    for t in c["topes"]:
        p = t["usado"] / t["tope"] * 100
        e = "bad" if p > 100 else "warn" if p >= 80 or (dia >= 3 and t["proy"] > t["tope"]) else "ok"
        resto = t["tope"] - t["usado"]
        topes += (f'<article><header><h3>{escape(t["n"])}</h3>{etiqueta(e)}</header><p class="big">{pesos(t["usado"])}'
                  f'<small>de {pesos(t["tope"])}</small></p>{medidor(p, e, dia / c["dias"] * 100, f"{p:.0f} % del tope usado")}'
                  f'<p>{"Quedan " + pesos(resto) if resto >= 0 else "Pasado por " + pesos(-resto)}'
                  f'{f" para {c["dias"] - dia} días" if resto > 0 and dia < c["dias"] else ""}.</p></article>')

    if not a["valor"]:
        arr = ""
    elif not a["falta"]:
        arr = (f'<article><header><h3>Arriendo</h3>{etiqueta("ok", "Pagado")}</header><p class="big">{pesos(a["valor"])}</p>'
               f'{medidor(100, "ok", None, "Pagado")}<p>El de {mes} ya está pagado.</p></article>')
    else:
        p = a["apartado"] / a["falta"] * 100
        e = "ok" if p >= 100 else "bad" if a["dias"] <= 10 else "warn"
        plazo = f"Se paga en {a['dias']} días." if a["dias"] > 1 else "Se paga mañana." if a["dias"] == 1 else \
            "Se paga hoy." if a["dias"] == 0 else "Ya pasó el día de pago y no hay un gasto con categoría Arriendo."
        arr = (f'<article><header><h3>Arriendo</h3>{etiqueta(e, "Completo" if e == "ok" else None)}</header>'
               f'<p class="big">{pesos(a["apartado"])}<small>de {pesos(a["falta"])}</small></p>'
               f'{medidor(p, e, None, f"{p:.0f} % apartado")}<p>{plazo}</p></article>')
    pf = fondo / c["mes_esencial"] * 100 if c["mes_esencial"] else 0
    cubre = max(0, round(pf * 30 / 100))
    ef = "ok" if pf >= 100 else "warn" if pf >= 50 else "bad"
    emer = (f'<article><header><h3>Fondo de emergencia</h3>{etiqueta(ef, {"ok": "Bien", "warn": "En camino", "bad": "Bajo"}[ef])}</header>'
            f'<p class="big">{pesos(fondo)}</p>{medidor(pf, ef, None, f"{pf:.0f} % de un mes de esenciales")}'
            f'<p>Cubre {cubre} {"día" if cubre == 1 else "días"} de gastos esenciales. '
            f'Un mes completo son {pesos(c["mes_esencial"])}.</p></article>') if c["mes_esencial"] else ""
    metas = ""
    for m in c["metas"]:
        p = m["ahorrado"] / m["total"] * 100 if m["total"] else 0
        e = "ok" if m["este"] >= m["minimo"] else "warn"
        aporte = (f'Este mes van {pesos(m["este"])}; el mínimo era {pesos(m["minimo"])}.' if m["minimo"] else "")
        metas += (f'<article><header><h3>Meta {escape(m["n"])}</h3>{etiqueta(e, "Al día" if e == "ok" else "Falta aporte")}</header>'
                  f'<p class="big">{pesos(m["ahorrado"])}<small>de {corto(m["total"])}</small></p>'
                  f'{medidor(p, "meta", None, f"{p:.1f} % de la meta".replace(".", ","))}'
                  f'<p>{f"{p:.1f}".replace(".", ",")} %{", para " + m["fecha"] if m["fecha"] else ""}. {aporte}</p></article>')

    bol = "".join(f'<div class="{"neg" if v < 0 else ""}"><span>{BOLSAS[b]}</span><strong>{pesos(v)}</strong></div>'
                  for b, v in c["bolsas"].items())
    mc = c["cats"][0][1] if c["cats"] else 1
    mc = max([mc] + [v for _, v, _ in c["cats"]])
    cats = "".join(
        f'<div class="fila" tabindex="0" data-t="{escape(k)}: {pesos(v)}{"" if q is None else f" · mes pasado, mismos días: {pesos(q)}"}">'
        f'<span>{escape(k or "Sin categoría")}</span><div><i style="width:{v / mc * 100:.1f}%"></i></div><b>{corto(v)}</b></div>'
        for k, v, q in c["cats"])
    deudas = "".join(f'<li><div><b>{escape(k or "Préstamo")}</b><small>Salió de {escape(b)} · eran {pesos(o)}</small></div>'
                     f'<strong>{pesos(q)}</strong></li>' for k, b, q, o in c["deudas"])

    return f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Informe diario de finanzas</title>
<meta name="claude:search" content="Informe diario de las finanzas de un hogar. Muestra el gasto por día del mes, los topes, el arriendo, el fondo de emergencia, la meta de ahorro, los saldos por bolsa y en qué se fue la plata. Página de lectura con barras y medidores, en azul oscuro y rosado.">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Hanken+Grotesk:wght@400;500;600;700&display=swap">
<style>
:root{{color-scheme:light dark;--bg:light-dark(#fff,#0b1626);--ink:light-dark(#0a2540,#e8f1fb);--mut:light-dark(#50627a,#9fb3c8);--line:light-dark(#d5e0ec,#223a58);--card:light-dark(#eef4fa,#13263f);--track:light-dark(#d3e0ec,#28425f);--azul:light-dark(#1f6fb2,#4b9fe0);--ok:light-dark(#14794f,#3fbf87);--warn:light-dark(#b86e00,#e8a93a);--bad:light-dark(#c9285a,#ff6f98)}}
:root[data-theme=light]{{color-scheme:light}}:root[data-theme=dark]{{color-scheme:dark}}
*{{box-sizing:border-box;min-width:0}}
body{{margin:0;background:var(--bg);color:var(--ink);font:16px/1.5 "Hanken Grotesk",system-ui,sans-serif;overflow-x:clip;font-variant-numeric:tabular-nums}}
h1,h2,h3,p,ul{{margin:0;padding:0}}ul{{list-style:none}}
.w{{max-width:1160px;margin:0 auto;padding:0 20px}}
.top{{background:#0a2540;color:#fff;padding:28px 0 24px}}
.top .f{{color:#8fd3ff}}.top .f::first-letter{{text-transform:uppercase}}
h1{{font-size:clamp(30px,5vw,48px);line-height:1.08;font-weight:600;margin:6px 0 8px;max-width:24ch;text-wrap:balance}}
.top p{{color:#c9dff2}}
.kpis{{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,150px),1fr));gap:16px 28px;margin:22px 0}}
.kpis span{{display:block;color:#a9c6e0;font-size:14px}}.kpis strong{{font-size:27px;line-height:1.2;font-weight:600}}
.cols{{display:flex;gap:2px;height:190px;border-top:1px solid #2a4a6e;margin-top:8px}}
.col{{flex:1;display:flex;flex-direction:column;justify-content:flex-end;padding-bottom:22px;position:relative;outline-offset:-2px}}
.col i{{display:block;background:#4b9fe0;border-radius:4px 4px 0 0}}.col.sel i{{background:#ff5c8a}}
.col.fut{{background:linear-gradient(#2a4a6e,#2a4a6e) 0 calc(100% - 22px)/100% 2px no-repeat}}
.col span{{position:absolute;bottom:0;left:50%;transform:translateX(-50%);font-size:13px;color:#a9c6e0}}
.top small{{color:#a9c6e0;font-size:14px}}.top small b{{color:#ff8fb0}}
section{{padding:32px 0;border-bottom:1px solid var(--line)}}
h2{{font-size:clamp(22px,3vw,28px);line-height:1.15;font-weight:600;margin-bottom:16px}}h3{{font-size:17px;font-weight:600}}
section p,small{{color:var(--mut)}}
.grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,300px),1fr));gap:14px}}
article{{background:var(--card);border-radius:12px;padding:18px}}
article header{{display:flex;justify-content:space-between;align-items:center;gap:10px}}
section .big{{font-size:28px;font-weight:600;color:var(--ink);margin:6px 0 10px;line-height:1.2}}.big small{{font-size:15px;font-weight:400;margin-left:7px}}
.tag{{flex:none;font-size:13px;font-weight:600;padding:2px 10px;border-radius:99px;border:1.5px solid;height:max-content}}
.tag.ok{{color:var(--ok)}}.tag.warn{{color:var(--warn)}}.tag.bad{{color:var(--bad)}}
.med{{position:relative;height:16px;background:var(--track);border-radius:4px;margin-bottom:10px}}
.med i{{display:block;height:100%;border-radius:4px;background:var(--azul)}}.med .ok{{background:var(--ok)}}.med .warn{{background:var(--warn)}}.med .bad{{background:var(--bad)}}
.hoy{{position:absolute;top:-4px;bottom:-4px;width:2px;background:var(--ink)}}
.av li{{display:grid;grid-template-columns:88px 1fr;gap:12px;padding:12px 0;border-top:1px solid var(--line)}}.av .tag{{justify-self:start}}
.two{{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,400px),1fr));gap:32px 48px}}
.movs li{{display:flex;justify-content:space-between;gap:14px;padding:10px 0;border-top:1px solid var(--line)}}.movs small{{display:block;font-size:14px}}.movs b{{font-weight:600}}.movs strong{{flex:none}}.in{{color:var(--ok)}}
.fila{{display:grid;grid-template-columns:minmax(0,9em) minmax(0,1fr) 5.2em;gap:10px;align-items:center;padding:5px 0}}.fila b{{text-align:right}}
.fila div{{height:18px}}.fila i{{display:block;height:100%;background:var(--azul);border-radius:0 4px 4px 0}}.fila .sale{{background:var(--bad)}}
.bol{{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(46%,165px),1fr));gap:18px 24px}}.bol span{{display:block;color:var(--mut);font-size:15px}}.bol strong{{font-size:22px;font-weight:600}}.neg strong{{color:var(--bad)}}
details{{margin-top:14px}}summary{{cursor:pointer;padding:10px 0;color:#c9dff2}}table{{border-collapse:collapse;width:100%;max-width:420px}}td{{padding:5px 0;border-bottom:1px solid #2a4a6e}}.n{{text-align:right}}
footer{{padding:22px 0 40px;color:var(--mut);font-size:14px}}
#tip{{position:fixed;z-index:9;pointer-events:none;background:#fff;color:#0a2540;font-size:14px;font-weight:600;padding:6px 10px;border-radius:6px;box-shadow:0 2px 12px #0006;max-width:260px}}
</style></head><body>
<div class="top"><div class="w">
<div class="f">{DIAS[hoy.weekday()]} {dia} de {mes} de {hoy.year}</div>
<h1>{escape(titulo)}</h1><p>{escape(bajada)}</p>
<div class="kpis">
<div><span>Gastado ayer</span><strong>{pesos(c['gasto_ayer'])}</strong></div>
<div><span>Gastado en {mes}</span><strong>{pesos(c['gastado'])}</strong></div>
<div><span>Entró en {mes}</span><strong>{pesos(c['ingresos'])}</strong></div>
<div><span>Libre en Esenciales</span><strong>{pesos(a['libre'])}</strong></div>
</div>
<small>Gasto de cada día de {mes}. {"Ayer, en <b>rosado</b>. " if c["ayer"].month == hoy.month else ""}El día más alto fue de {pesos(max(c['por_dia']))}.</small>
<div class="cols">{cols}</div>
<details><summary>Ver el gasto por día en tabla</summary><table>{tabla_dias}</table></details>
</div></div>
<main class="w">
{f'<section><h2>Otras cosas para mirar</h2><ul class="av">{lista_av}</ul></section>' if lista_av else ''}
<section><h2>Arriendo, fondo de emergencia y meta</h2><div class="grid">{arr}{emer}{metas}</div></section>
{plan_html}
<section><h2>Topes de {mes}</h2><div class="grid">{topes}</div><p style="margin-top:12px">La raya marca en qué día del mes vamos: si la barra la pasa, el gasto va más rápido que el mes.</p></section>
<section><div class="two"><div><h2>Lo que se movió ayer</h2>{f'<ul class="movs">{movs}</ul>' if movs else '<p>Ayer no quedó nada registrado en la app.</p>'}</div>
<div><h2>En qué se ha ido la plata en {mes}</h2>{cats or '<p>Todavía no hay gastos este mes.</p>'}</div></div></section>
<section><h2>Entró y salió en {mes}</h2>
<div class="fila" tabindex="0" data-t="Entró: {pesos(c['ingresos'])}"><span>Entró</span><div><i style="width:{c['ingresos'] / mayor * 100:.1f}%"></i></div><b>{corto(c['ingresos'])}</b></div>
<div class="fila" tabindex="0" data-t="Salió: {pesos(c['gastado'])}"><span>Salió</span><div><i class="sale" style="width:{c['gastado'] / mayor * 100:.1f}%"></i></div><b>{corto(c['gastado'])}</b></div>
<p>{nota_dif + '.' if nota_dif else ''}</p></section>
<section><h2>Saldo de cada bolsa</h2><div class="bol">{bol}</div></section>
<section><h2>{'Préstamos internos por devolver: ' + pesos(c['deuda']) if deudas else 'No hay préstamos internos por devolver'}</h2>{f'<ul class="movs">{deudas}</ul>' if deudas else ''}</section>
</main>
<footer class="w">Datos de la hoja de la app leídos el {dia} de {mes} a las {hoy:%H:%M}, hora de Colombia. Último movimiento: {c['ultimo'].day} de {MESES[c['ultimo'].month - 1]}. Lo gastado suma los gastos y los préstamos internos; no cuenta los movimientos anulados, los traslados entre bolsas ni los aportes a la meta. Los topes cuentan solo los gastos, igual que la app.</footer>
<div id="tip" hidden></div>
<script>{{
const tip=document.getElementById('tip');
const show=e=>{{const el=e.target.closest?.('[data-t]');tip.hidden=!el;if(!el)return;tip.textContent=el.dataset.t;const r=el.getBoundingClientRect(),w=tip.offsetWidth;
tip.style.left=Math.max(8,Math.min(innerWidth-w-8,r.left+r.width/2-w/2))+'px';tip.style.top=Math.max(8,r.top-tip.offsetHeight-6)+'px'}};
for(const t of ['pointerover','focusin','click'])document.addEventListener(t,show);
addEventListener('scroll',()=>tip.hidden=true,{{passive:true}});
}}</script></body></html>"""


def main():
    ahora = datetime.now(CO) if len(sys.argv) < 4 else datetime.fromisoformat(sys.argv[3]).replace(tzinfo=CO)
    c = calcular(*leer(sys.argv[1]), ahora)
    with open(sys.argv[2], "w", encoding="utf-8") as f:
        f.write(pagina(c))
    print(json.dumps({
        "fecha": f"{ahora:%Y-%m-%d %H:%M}", "ultimo_movimiento": f"{c['ultimo']:%Y-%m-%d %H:%M}",
        "gastado_ayer": pesos(c["gasto_ayer"]), "gastado_mes": pesos(c["gastado"]), "ingresos_mes": pesos(c["ingresos"]),
        "fondo_emergencia": pesos(c["bolsas"]["EMERGENCIA"]), "libre_esenciales": pesos(c["arriendo"]["libre"]),
        "arriendo": {k: v if k == "dias" else pesos(v) for k, v in c["arriendo"].items()},
        "topes": [{"nombre": t["n"], "usado": pesos(t["usado"]), "tope": pesos(t["tope"])} for t in c["topes"]],
        "metas": [{"nombre": m["n"], "ahorrado": pesos(m["ahorrado"]), "este_mes": pesos(m["este"]), "minimo": pesos(m["minimo"])} for m in c["metas"]],
        "plan": ({"por_pagar": pesos(c["por_pagar"]), "minimo": pesos(c["plan_min"]), "minimo_con_topes": pesos(c["plan_min_topes"]),
                  "pasadas": [p["n"] for p in c["plan"] if p["est"] == "pasada"]} if c["plan_on"] else None),
        "deuda": pesos(c["deuda"]), "avisos": [f"{t}. {d}" for _, t, d in avisos(c)],
    }, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
