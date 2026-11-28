#!/usr/bin/env python3
"""
Monitor en tiempo real de arbitraje cambiario en Argentina con avisos a WhatsApp.

Evalua los 2 arbitrajes validos (excluye Oficial -> MEP/CCL y plataformas de
remesas/ingresos del exterior como Global66, Wallbit, Eluter, GrabrFi,
Takenos, Astropay, etc.):

  1) Dolar Oficial -> Cripto (USDT o USDC en USD EN VIVO via CriptoYa) -> Venta en ARS
     - Excluye Binance en el paso USD -> USDT/USDC (solo sirve para transferencias del exterior).
     - Descuenta 0,1% de comision Spot + 1,0% de retiro en ARS si vendes en Binance Spot.
     - Descuenta 0,1% si vendes en exchanges argentinos locales.
  2) Dolar Oficial -> Venta USD 24/7 (sin MEP ni CCL).

Fuentes publicas (sin API key):
  - ComparaDolar API: https://api.comparadolar.ar/usd (y /usdt, /usdc)
  - CriptoYa API:     https://criptoya.com/api/{coin}/usd/{vol}
  - Binance Spot API: https://data-api.binance.vision/api/v3/ticker/bookTicker
  - WhatsApp gratis:  https://www.callmebot.com/es/blog/api-gratis-mensajes-whatsapp/
"""

from __future__ import annotations

import argparse
import datetime
import json
import os
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Any, Dict, List, Optional, Tuple

# =============================================================================
# CONFIGURACION PRINCIPAL (edita estos valores a tu gusto)
# =============================================================================

CAPITAL_ARS: float = float(os.environ.get("CAPITAL_ARS", "500000"))
UMBRAL_ALERTA_PCT: float = float(os.environ.get("UMBRAL_ALERTA_PCT", "2.0"))
INTERVALO_SEGUNDOS: int = int(os.environ.get("INTERVALO_SEGUNDOS", "120"))
COOLDOWN_ALERTA_MINUTOS: int = 15       # Evita repetir avisos cada 2 minutos

# Comisiones
COMISION_SPOT_BINANCE: float = 0.001    # 0,1% trading Spot en Binance
COMISION_RETIRO_BINANCE: float = 0.01   # 1,0% retiro de pesos desde Binance
COMISION_EXCHANGE_LOCAL: float = 0.001  # 0,1% referencia planilla rulo.xlsx

# Notificaciones por WhatsApp via CallMeBot (pega tu numero SIN "+" y tu apikey)
WHATSAPP_PHONE: str = os.environ.get("WHATSAPP_PHONE", "5492344438933")
WHATSAPP_APIKEY: str = os.environ.get("WHATSAPP_APIKEY", "2601053")

# Respaldo opcional por Telegram
TELEGRAM_BOT_TOKEN: str = os.environ.get("TELEGRAM_BOT_TOKEN", "")
TELEGRAM_CHAT_ID: str = os.environ.get("TELEGRAM_CHAT_ID", "")

# Zona horaria de Argentina (UTC-3)
TZ_ARG = datetime.timezone(datetime.timedelta(hours=-3))

# Horario bancario habil en Argentina (Lunes a Viernes, 10:00 a 17:00 hs)
HORA_APERTURA_BANCOS = 10
HORA_CIERRE_BANCOS = 17

# Proveedores de dolar oficial que operan 24/7 (fines de semana y fuera de horario)
PROVEEDORES_OFICIAL_24_7 = {
    "uala",
    "cocosbank",
    "reba",
    "brubank",
    "plus",
}

# Tus plataformas actuales (en minusculas, normalizadas sin guiones/espacios)
MIS_PLATAFORMAS = {
    "uala",
    "cocosbank",
    "cocoscrypto",
    "lb",
    "lbfinanzas",
    "letsbit",
    "binance",
    "binancespot",
}

# Proveedores que son MEP / CCL en ComparaDolar (se excluyen SIEMPRE)
PROVEEDORES_MEP_CCL = {
    "cocos",            # En ComparaDolar "cocos" sin "-bank" ni "crypto" es Cocos MEP
    "plusinversiones",  # Plus Inversiones MEP
    "fiwindmep",
    "balanzmep",
    "nexo",
    "iol",
    "invertironline",
    "bullmarket",
    "ppi",
    "ieb",
    "bmb",
}

# Plataformas EXCLUIDAS (cobros del exterior / remesas / solo PyMEs)
PLATAFORMAS_EXCLUIDAS = {
    "global66",
    "wallbit",
    "wallbitpro",
    "eluter",
    "grabrfi",
    "takenos",
    "astropay",
    "arq",
    "dolarapp",
    "airtm",
    "payoneer",
    "wise",
    "saldoar",
    "peanut",
    "vesseo",
    "p2pme",
    "berry",
    "nexo",
    "utoppia",
    "ontop",
    "deel",
}

# Exchanges excluidos del paso USD -> USDT/USDC (solo aceptan transferencias del exterior o P2P)
EXCHANGES_EXCLUIDOS_USD_CRIPTO = {
    "binance",
    "binancep2p",
    "binancespot",
    "okx",
    "okxp2p",
    "bybit",
    "bybitp2p",
    "kucoin",
    "kucoinp2p",
    "bitget",
    "bitgetp2p",
    "bingx",
    "htx",
    "kraken",
    "coinbase",
    "eldorado",
    "eldoradop2p",
    "paxful",
    "airtm",
}

# Bancos y exchanges argentinos habilitados para particulares (analisis ampliado)
PLATAFORMAS_ARGENTINAS_EXTRA = {
    "balanz",
    "reba",
    "brubank",
    "plus",
    "tiendadolar",
    "bancohipotecario",
    "hipotecario",
    "bancodelsol",
    "banconacion",
    "bna",
    "bancoprovincia",
    "bapro",
    "bancociudad",
    "icbc",
    "bancocolumbia",
    "bancosantacruz",
    "bancor",
    "bancobica",
    "galicia",
    "santander",
    "bbva",
    "macro",
    "supervielle",
    "fiwind",
    "fiwindcripto",
    "belo",
    "ripio",
    "lemon",
    "lemoncash",
    "satoshitango",
    "decrypto",
    "tiendacrypto",
    "bitso",
    "buenbit",
    "cryptomkt",
    "cryptomarket",
    "calypso",
    "kripton",
}

USER_AGENT = "MonitorArbitrajeAR/2.0 (+python-urllib)"
HTTP_TIMEOUT = 15

_ULTIMA_ALERTA_TS: float = 0.0


# =============================================================================
# UTILIDADES HTTP, NORMALIZACION Y NOTIFICACIONES
# =============================================================================

def norm_key(texto: str) -> str:
    reemplazos = (
        ("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u"),
        ("ñ", "n"), ("*", ""), (" ", ""), ("-", ""), ("_", ""), (".", ""),
    )
    s = str(texto or "").strip().lower()
    for a, b in reemplazos:
        s = s.replace(a, b)
    return s


def nombre_lindo(slug: str) -> str:
    """Devuelve un nombre corto y prolijo para consola y WhatsApp."""
    mapa = {
        "uala": "Ualá",
        "cocosbank": "Cocos Bank",
        "cocoscrypto": "Cocos Crypto",
        "letsbit": "LB Finanzas",
        "lbfinanzas": "LB Finanzas",
        "lb": "LB Finanzas",
        "fiwind": "Fiwind",
        "fiwindcripto": "Fiwind",
        "belo": "Belo",
        "ripio": "Ripio",
        "satoshitango": "SatoshiTango",
        "lemoncash": "Lemon",
        "lemon": "Lemon",
        "decrypto": "Decrypto",
        "tiendacrypto": "TiendaCrypto",
        "balanz": "Balanz",
        "reba": "Reba",
        "brubank": "Brubank",
        "plus": "Plus",
        "banconacion": "BNA",
        "bancoprovincia": "BAPRO",
        "bancohipotecario": "Hipotecario",
        "bancosupervielle": "Supervielle",
        "supervielle": "Supervielle",
        "bancodelsol": "Bco del Sol",
        "bancociudad": "Bco Ciudad",
    }
    k = norm_key(slug)
    return mapa.get(k, slug)


def es_mep_o_ccl(nombre: str, categoria: str = "") -> bool:
    k = norm_key(nombre)
    cat = norm_key(categoria)
    if "mep" in k or "ccl" in k or "mep" in cat or "ccl" in cat:
        return True
    return k in PROVEEDORES_MEP_CCL


def es_excluida(nombre: str) -> bool:
    k = norm_key(nombre)
    return any(exc in k for exc in PLATAFORMAS_EXCLUIDAS)


def es_mia(nombre: str) -> bool:
    k = norm_key(nombre)
    if es_excluida(k) or es_mep_o_ccl(k):
        return False
    return k in MIS_PLATAFORMAS


def es_argentina_valida(nombre: str) -> bool:
    if es_excluida(nombre) or es_mep_o_ccl(nombre):
        return False
    if es_mia(nombre):
        return True
    k = norm_key(nombre)
    return any(ext in k for ext in PLATAFORMAS_ARGENTINAS_EXTRA)


def es_horario_bancario(ahora_ar: Optional[datetime.datetime] = None) -> bool:
    """Devuelve True solo de lunes a viernes entre las 10:00 y 17:00 hs (ARG)."""
    dt = ahora_ar or datetime.datetime.now(TZ_ARG)
    return dt.weekday() < 5 and HORA_APERTURA_BANCOS <= dt.hour < HORA_CIERRE_BANCOS


def es_oficial_24_7(q: Dict[str, Any]) -> bool:
    """Verifica si un proveedor de dolar oficial opera 24/7."""
    k = norm_key(q.get("provider", ""))
    if k in PROVEEDORES_OFICIAL_24_7:
        return True
    if "banco" in k or k in {"balanz", "tiendadolar", "icbc", "supervielle", "galicia", "santander", "bbva", "macro", "bancor"}:
        return False
    return bool(q.get("is_24_7"))


def fetch_json(url: str) -> Any:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT, "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT) as resp:
        return json.loads(resp.read().decode("utf-8"))


def enviar_whatsapp(mensaje: str) -> None:
    if not WHATSAPP_PHONE or not WHATSAPP_APIKEY:
        return
    params = urllib.parse.urlencode({
        "phone": WHATSAPP_PHONE.lstrip("+"),
        "text": mensaje,
        "apikey": WHATSAPP_APIKEY,
    })
    url = f"https://api.callmebot.com/whatsapp.php?{params}"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
        with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT) as resp:
            resp.read()
        print("[WhatsApp] Alerta enviada correctamente.")
    except Exception as exc:
        print(f"[Aviso] No se pudo enviar WhatsApp (CallMeBot): {exc}", file=sys.stderr)


def enviar_telegram(mensaje: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    data = urllib.parse.urlencode({
        "chat_id": TELEGRAM_CHAT_ID,
        "text": mensaje,
        "parse_mode": "Markdown",
    }).encode("utf-8")
    try:
        req = urllib.request.Request(url, data=data, method="POST")
        urllib.request.urlopen(req, timeout=HTTP_TIMEOUT).read()
    except Exception as exc:
        print(f"[Aviso] No se pudo enviar Telegram: {exc}", file=sys.stderr)


# =============================================================================
# LECTORES DE APIS PUBLICAS
# =============================================================================

def _extraer_float(d: Dict[str, Any], claves: Tuple[str, ...]) -> Optional[float]:
    for c in claves:
        val = d.get(c)
        if val is not None:
            try:
                num = float(val)
                if num > 0:
                    return num
            except (TypeError, ValueError):
                continue
    return None


def leer_comparadolar(endpoint: str) -> List[Dict[str, Any]]:
    url = f"https://api.comparadolar.ar/{endpoint}"
    data = fetch_json(url)

    items_crudos: List[Tuple[Optional[str], Dict[str, Any]]] = []
    if isinstance(data, list):
        for elem in data:
            if isinstance(elem, dict):
                items_crudos.append((None, elem))
    elif isinstance(data, dict):
        contenedor = data.get("data") or data.get("quotes") or data.get("providers") or data
        if isinstance(contenedor, list):
            for elem in contenedor:
                if isinstance(elem, dict):
                    items_crudos.append((None, elem))
        elif isinstance(contenedor, dict):
            for k, v in contenedor.items():
                if isinstance(v, dict):
                    items_crudos.append((str(k), v))

    resultado: List[Dict[str, Any]] = []
    for clave, obj in items_crudos:
        nombre = (
            obj.get("slug")
            or obj.get("name")
            or obj.get("provider")
            or obj.get("exchange")
            or clave
            or ""
        )
        if not nombre:
            continue

        ask = _extraer_float(obj, ("ask", "totalAsk", "buy", "compra", "sellPrice"))
        bid = _extraer_float(obj, ("bid", "totalBid", "sell", "venta", "buyPrice"))

        categoria = " ".join(str(obj.get(c, "")) for c in ("type", "category", "market", "tag", "tags", "dollarType")).lower()

        if es_mep_o_ccl(str(nombre), categoria):
            continue

        is_24_7 = bool(
            obj.get("is24x7")
            or obj.get("is_24_7")
            or obj.get("alwaysOpen")
            or "24/7" in categoria
        )

        resultado.append({
            "provider": str(nombre),
            "category": categoria,
            "ask": ask,
            "bid": bid,
            "is_24_7": is_24_7,
        })

    return resultado


def leer_criptoya_usd(coin: str, volumen_usd: float = 300.0) -> List[Dict[str, Any]]:
    """
    Lee EN VIVO https://criptoya.com/api/{coin}/usd/{volumen}.
    Excluye Binance y exchanges internacionales (que no permiten depositar USD
    desde bancos argentinos) y pares P2P.
    """
    vol = max(10, int(round(volumen_usd)))
    url = f"https://criptoya.com/api/{coin.lower()}/usd/{vol}"
    data = fetch_json(url)
    resultado: List[Dict[str, Any]] = []
    if not isinstance(data, dict):
        return resultado

    for exchange, valores in data.items():
        if not isinstance(valores, dict):
            continue
        ex_key = norm_key(exchange)
        if "p2p" in ex_key or any(excl in ex_key for excl in EXCHANGES_EXCLUIDOS_USD_CRIPTO):
            continue
        total_ask = _extraer_float(valores, ("totalAsk", "ask"))
        if total_ask is not None and 0.95 <= total_ask <= 1.35:
            resultado.append({
                "exchange": exchange,
                "coin": coin.upper(),
                "ask_usd": total_ask,
            })
    return resultado


def leer_binance_spot(coin: str, volumen_usd: float = 300.0) -> Optional[Dict[str, float]]:
    """
    Lee el precio de venta en Binance Spot (USDTARS / USDCARS):
      1) data-api.binance.vision (funciona desde Google Colab / IPs de EE.UU.)
      2) api.binance.com (respaldo)
      3) CriptoYa Binance ARS (respaldo si Binance bloquea la IP)
    """
    symbol = f"{coin.upper()}ARS"
    for base in ("https://data-api.binance.vision", "https://api.binance.com"):
        try:
            data = fetch_json(f"{base}/api/v3/ticker/bookTicker?symbol={symbol}")
            if isinstance(data, dict):
                bid = _extraer_float(data, ("bidPrice",))
                ask = _extraer_float(data, ("askPrice",))
                if bid:
                    return {"bid": bid, "ask": ask or bid, "fuente": "Binance Spot"}
        except Exception:
            continue

    # Respaldo via CriptoYa (no sufre bloqueo geografico HTTP 451)
    try:
        vol = max(10, int(round(volumen_usd)))
        data = fetch_json(f"https://criptoya.com/api/binance/{coin.lower()}/ars/{vol}")
        if isinstance(data, dict):
            bid = _extraer_float(data, ("bid", "totalBid"))
            if bid:
                return {"bid": bid, "ask": bid, "fuente": "Binance (CriptoYa)"}
    except Exception:
        pass
    return None


# =============================================================================
# MOTOR DE CALCULO
# =============================================================================

def calcular_arb_cripto(
    capital_ars: float,
    compra_oficial: float,
    precio_cripto_usd: float,
    venta_cripto_ars: float,
    es_binance: bool,
) -> Dict[str, float]:
    usd_comprados = capital_ars / compra_oficial
    cripto_comprados = usd_comprados / precio_cripto_usd
    ars_brutos = cripto_comprados * venta_cripto_ars

    if es_binance:
        ars_netos = ars_brutos * (1.0 - COMISION_SPOT_BINANCE) * (1.0 - COMISION_RETIRO_BINANCE)
    else:
        ars_netos = ars_brutos * (1.0 - COMISION_EXCHANGE_LOCAL)

    ganancia = ars_netos - capital_ars
    pct = (ganancia / capital_ars) * 100.0
    return {"usd": usd_comprados, "cripto": cripto_comprados, "ars_netos": ars_netos, "ganancia": ganancia, "pct": pct}


def calcular_arb_24_7(capital_ars: float, compra_oficial: float, venta_usd_24_7: float) -> Dict[str, float]:
    usd_comprados = capital_ars / compra_oficial
    ars_netos = usd_comprados * venta_usd_24_7
    ganancia = ars_netos - capital_ars
    pct = (ganancia / capital_ars) * 100.0
    return {"usd": usd_comprados, "ars_netos": ars_netos, "ganancia": ganancia, "pct": pct}


def evaluar_oportunidades(
    capital_ars: float,
    usd_quotes: List[Dict[str, Any]],
    usdt_quotes: List[Dict[str, Any]],
    usdc_quotes: List[Dict[str, Any]],
    criptoya_usdt_usd: List[Dict[str, Any]],
    criptoya_usdc_usd: List[Dict[str, Any]],
    binance_usdt: Optional[Dict[str, float]],
    binance_usdc: Optional[Dict[str, float]],
    solo_mias: bool,
    solo_24_7_oficial: bool = False,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    filtro = es_mia if solo_mias else es_argentina_valida

    # 1. Compras de dolar oficial (excluye cripto/mep/ccl; fuera de horario bancario solo 24/7)
    compras_oficial = [
        q for q in usd_quotes
        if q.get("ask")
        and filtro(q["provider"])
        and (not solo_24_7_oficial or es_oficial_24_7(q))
        and "cripto" not in q.get("category", "")
        and "crypto" not in q.get("category", "")
        and norm_key(q["provider"]) not in {"letsbit", "lbfinanzas", "lb", "fiwind", "fiwindcripto", "ripio", "belo", "lemon", "cocoscrypto"}
    ]
    compras_oficial.sort(key=lambda x: x["ask"])

    # 2. Ventas USD 24/7 (sin MEP ni CCL ni exterior)
    ventas_usd = [q for q in usd_quotes if q.get("bid") and filtro(q["provider"])]
    ventas_usd.sort(key=lambda x: x["bid"], reverse=True)

    # --- ARBITRAJE 2: OFICIAL -> 24/7 ---
    resultados_24_7: List[Dict[str, Any]] = []
    if compras_oficial and ventas_usd:
        for compra in compras_oficial[:3]:
            for venta in ventas_usd[:5]:
                if norm_key(compra["provider"]) == norm_key(venta["provider"]):
                    continue
                res = calcular_arb_24_7(capital_ars, compra["ask"], venta["bid"])
                c_nom = nombre_lindo(compra["provider"])
                v_nom = nombre_lindo(venta["provider"])
                resultados_24_7.append({
                    "ruta_corta": f"{c_nom} ${compra['ask']:,.0f} -> {v_nom} ${venta['bid']:,.2f}",
                    **res,
                })
    resultados_24_7.sort(key=lambda x: x["pct"], reverse=True)

    # --- ARBITRAJE 1: OFICIAL -> CRIPTO (USDT/USDC EN VIVO, SIN BINANCE EN USD) -> ARS ---
    resultados_cripto: List[Dict[str, Any]] = []
    if compras_oficial:
        mejor_compra = compras_oficial[0]
        c_nom = nombre_lindo(mejor_compra["provider"])

        for coin, cy_list, cd_list, binance_spot in (
            ("USDT", criptoya_usdt_usd, usdt_quotes, binance_usdt),
            ("USDC", criptoya_usdc_usd, usdc_quotes, binance_usdc),
        ):
            puntas_usd = [c for c in cy_list if filtro(c["exchange"])]
            puntas_usd.sort(key=lambda x: x["ask_usd"])
            if not puntas_usd:
                continue

            ventas_ars: List[Tuple[str, float, bool]] = []
            if binance_spot and binance_spot.get("bid"):
                ventas_ars.append(("Binance Spot", binance_spot["bid"], True))

            for q in cd_list:
                if not q.get("bid") or not filtro(q["provider"]):
                    continue
                if "binance" in norm_key(q["provider"]):
                    continue
                ventas_ars.append((nombre_lindo(q["provider"]), q["bid"], False))

            ventas_ars.sort(key=lambda x: x[1], reverse=True)

            for puente in puntas_usd[:2]:
                p_nom = nombre_lindo(puente["exchange"])
                for prov_venta, precio_venta, es_bin in ventas_ars[:4]:
                    res = calcular_arb_cripto(
                        capital_ars,
                        mejor_compra["ask"],
                        puente["ask_usd"],
                        precio_venta,
                        es_binance=es_bin,
                    )
                    resultados_cripto.append({
                        "coin": coin,
                        "ruta_corta": f"{c_nom} ${mejor_compra['ask']:,.0f} -> {p_nom} {coin} ({puente['ask_usd']:.4f}) -> {prov_venta} ${precio_venta:,.0f}",
                        **res,
                    })

    resultados_cripto.sort(key=lambda x: x["pct"], reverse=True)
    return resultados_cripto, resultados_24_7


# =============================================================================
# FORMATO DE MENSAJE CONCISO PARA WHATSAPP Y CONSOLA
# =============================================================================

def armar_mensaje_whatsapp(
    hora_ar: str,
    mias_c: List[Dict[str, Any]],
    mias_24: List[Dict[str, Any]],
    arg_c: List[Dict[str, Any]],
    arg_24: List[Dict[str, Any]],
    solo_mias_flag: bool,
) -> str:
    """Genera un mensaje corto, claro y facil de leer en el celular."""
    modo_txt = "solo 24/7" if not es_horario_bancario() else "bancos + 24/7"
    lineas = [f"📈 *Arbitraje AR* ({hora_ar} hs · {modo_txt})", "", "*Tus plataformas:*"]

    if mias_c:
        top = mias_c[0]
        lineas.append(f"• *Cripto:* {top['pct']:+.2f}% (${top['ganancia']:+,.0f})")
        lineas.append(f"  {top['ruta_corta']}")
    else:
        lineas.append("• *Cripto:* sin datos")

    if mias_24:
        top = mias_24[0]
        lineas.append(f"• *24/7:* {top['pct']:+.2f}% (${top['ganancia']:+,.0f})")
        lineas.append(f"  {top['ruta_corta']}")
    else:
        lineas.append("• *24/7:* sin datos")

    if not solo_mias_flag:
        extra: List[str] = []
        if arg_c and (not mias_c or arg_c[0]["pct"] > mias_c[0]["pct"] + 0.05):
            top = arg_c[0]
            extra.append(f"• *Cripto:* {top['pct']:+.2f}% (${top['ganancia']:+,.0f})")
            extra.append(f"  {top['ruta_corta']}")
        if arg_24 and (not mias_24 or arg_24[0]["pct"] > mias_24[0]["pct"] + 0.05):
            top = arg_24[0]
            extra.append(f"• *24/7:* {top['pct']:+.2f}% (${top['ganancia']:+,.0f})")
            extra.append(f"  {top['ruta_corta']}")
        if extra:
            lineas.extend(["", "*Mejor con otra cuenta AR:*"] + extra)

    return "\n".join(lineas)


def imprimir_consola(
    hora_ar: str,
    capital: float,
    umbral: float,
    criptoya_usdt_usd: List[Dict[str, Any]],
    criptoya_usdc_usd: List[Dict[str, Any]],
    mias_c: List[Dict[str, Any]],
    mias_24: List[Dict[str, Any]],
    arg_c: List[Dict[str, Any]],
    arg_24: List[Dict[str, Any]],
    solo_mias_flag: bool,
) -> None:
    print("=" * 84)
    modo_txt = "SOLO 24/7 (fuera de horario bancario)" if not es_horario_bancario() else "BANCOS + 24/7 (horario habil)"
    print(f"MONITOR ARBITRAJE AR | {hora_ar} hs | {modo_txt} | Alerta >= {umbral:.2f}%")
    print("=" * 84)

    partes = []
    for label, lista in (("USDT/USD", criptoya_usdt_usd), ("USDC/USD", criptoya_usdc_usd)):
        validas = sorted([c for c in lista if es_argentina_valida(c["exchange"])], key=lambda x: x["ask_usd"])
        if validas:
            mejor = validas[0]
            partes.append(f"{label}: {mejor['ask_usd']:.4f} ({nombre_lindo(mejor['exchange'])})")
    if partes:
        print("USD->Cripto EN VIVO (sin Binance): " + " | ".join(partes))

    for titulo, lista_c, lista_24 in (
        ("TUS PLATAFORMAS", mias_c, mias_24),
        *([("OTROS BANCOS Y EXCHANGES AR", arg_c, arg_24)] if not solo_mias_flag else []),
    ):
        print(f"\n--- {titulo} ---")
        print("  [1] Oficial -> Cripto -> ARS:")
        for item in lista_c[:3]:
            marca = "  <<< ALERTA" if item["pct"] >= umbral else ""
            print(f"      {item['pct']:+.2f}% (${item['ganancia']:+,.0f}) | {item['ruta_corta']}{marca}")
        if not lista_c:
            print("      Sin datos en este ciclo.")

        print("  [2] Oficial -> Venta USD 24/7 (sin MEP):")
        for item in lista_24[:3]:
            marca = "  <<< ALERTA" if item["pct"] >= umbral else ""
            print(f"      {item['pct']:+.2f}% (${item['ganancia']:+,.0f}) | {item['ruta_corta']}{marca}")
        if not lista_24:
            print("      Sin datos en este ciclo.")


def ejecutar_ciclo(capital: float, umbral: float, solo_mias_flag: bool, modo_test: bool = False) -> None:
    global _ULTIMA_ALERTA_TS
    hora_ar = datetime.datetime.now(TZ_ARG).strftime("%H:%M")

    if modo_test:
        usd_quotes = [
            {"provider": "uala", "category": "oficial", "ask": 1625.0, "bid": 1600.0, "is_24_7": True},
            {"provider": "cocos-bank", "category": "oficial", "ask": 1619.0, "bid": 1600.0, "is_24_7": True},
            {"provider": "cocos", "category": "mep", "ask": 1665.0, "bid": 1635.48, "is_24_7": True},
            {"provider": "balanz", "category": "oficial", "ask": 1615.0, "bid": 1595.0, "is_24_7": False},
            {"provider": "banco-supervielle", "category": "oficial", "ask": 1575.5, "bid": 1530.0, "is_24_7": False},
            {"provider": "reba", "category": "oficial", "ask": 1620.0, "bid": 1550.0, "is_24_7": True},
            {"provider": "letsbit", "category": "cripto", "ask": 1675.0, "bid": 1628.52, "is_24_7": True},
            {"provider": "fiwind", "category": "cripto", "ask": 1656.0, "bid": 1638.0, "is_24_7": True},
            {"provider": "global66", "category": "ccl", "ask": 1777.0, "bid": 1733.0, "is_24_7": True},
        ]
        usdt_quotes = [
            {"provider": "letsbit", "category": "cripto", "ask": 1770.0, "bid": 1746.0, "is_24_7": True},
            {"provider": "cocoscrypto", "category": "cripto", "ask": 1766.0, "bid": 1740.0, "is_24_7": True},
            {"provider": "belo", "category": "cripto", "ask": 1764.0, "bid": 1748.0, "is_24_7": True},
        ]
        usdc_quotes = [
            {"provider": "cocoscrypto", "category": "cripto", "ask": 1752.0, "bid": 1735.0, "is_24_7": True},
            {"provider": "fiwind", "category": "cripto", "ask": 1748.0, "bid": 1742.0, "is_24_7": True},
        ]
        criptoya_usdt_usd = [
            {"exchange": "letsbit", "coin": "USDT", "ask_usd": 1.055},
            {"exchange": "fiwind", "coin": "USDT", "ask_usd": 1.049},
        ]
        criptoya_usdc_usd = [
            {"exchange": "letsbit", "coin": "USDC", "ask_usd": 1.052},
            {"exchange": "fiwind", "coin": "USDC", "ask_usd": 1.046},
        ]
        binance_usdt = {"bid": 1775.0, "ask": 1776.5, "fuente": "Binance Spot"}
        binance_usdc = {"bid": 1782.0, "ask": 1784.0, "fuente": "Binance Spot"}
    else:
        try:
            usd_quotes = leer_comparadolar("usd")
        except Exception as exc:
            print(f"[Error] ComparaDolar USD: {exc}", file=sys.stderr)
            usd_quotes = []

        try:
            usdt_quotes = leer_comparadolar("usdt")
        except Exception as exc:
            print(f"[Error] ComparaDolar USDT: {exc}", file=sys.stderr)
            usdt_quotes = []

        try:
            usdc_quotes = leer_comparadolar("usdc")
        except Exception as exc:
            print(f"[Error] ComparaDolar USDC: {exc}", file=sys.stderr)
            usdc_quotes = []

        vol_est = capital / 1600.0
        try:
            criptoya_usdt_usd = leer_criptoya_usd("usdt", vol_est)
        except Exception as exc:
            print(f"[Error] CriptoYa USDT/USD: {exc}", file=sys.stderr)
            criptoya_usdt_usd = []

        try:
            criptoya_usdc_usd = leer_criptoya_usd("usdc", vol_est)
        except Exception as exc:
            print(f"[Error] CriptoYa USDC/USD: {exc}", file=sys.stderr)
            criptoya_usdc_usd = []

        binance_usdt = leer_binance_spot("USDT", vol_est)
        binance_usdc = leer_binance_spot("USDC", vol_est)

    solo_24_7 = not es_horario_bancario()
    mias_c, mias_24 = evaluar_oportunidades(
        capital, usd_quotes, usdt_quotes, usdc_quotes,
        criptoya_usdt_usd, criptoya_usdc_usd, binance_usdt, binance_usdc,
        solo_mias=True,
        solo_24_7_oficial=solo_24_7,
    )
    arg_c, arg_24 = ([], []) if solo_mias_flag else evaluar_oportunidades(
        capital, usd_quotes, usdt_quotes, usdc_quotes,
        criptoya_usdt_usd, criptoya_usdc_usd, binance_usdt, binance_usdc,
        solo_mias=False,
        solo_24_7_oficial=solo_24_7,
    )

    imprimir_consola(
        hora_ar, capital, umbral,
        criptoya_usdt_usd, criptoya_usdc_usd,
        mias_c, mias_24, arg_c, arg_24,
        solo_mias_flag,
    )

    # Dispara alerta si al menos una oportunidad real supera el umbral
    candidatos = [x for lista in (mias_c[:1], mias_24[:1], arg_c[:1], arg_24[:1]) for x in lista]
    hay_alerta = any(item["pct"] >= umbral for item in candidatos)

    if hay_alerta:
        mensaje_wa = armar_mensaje_whatsapp(hora_ar, mias_c, mias_24, arg_c, arg_24, solo_mias_flag)
        if modo_test:
            print("\n--- PREVIEW MENSAJE WHATSAPP ---")
            print(mensaje_wa)
        else:
            ahora_ts = time.time()
            if (ahora_ts - _ULTIMA_ALERTA_TS) >= COOLDOWN_ALERTA_MINUTOS * 60:
                enviar_whatsapp(mensaje_wa)
                enviar_telegram(mensaje_wa)
                _ULTIMA_ALERTA_TS = ahora_ts


def main() -> None:
    parser = argparse.ArgumentParser(description="Monitor en vivo de arbitraje cambiario en Argentina.")
    parser.add_argument("--capital", type=float, default=CAPITAL_ARS, help="Capital en ARS (default: 500000)")
    parser.add_argument("--min-pct", type=float, default=UMBRAL_ALERTA_PCT, help="Umbral minimo neto %% para alertar (default: 2.0)")
    parser.add_argument("--intervalo", type=int, default=INTERVALO_SEGUNDOS, help="Segundos entre consultas (default: 120)")
    parser.add_argument("--solo-mias", action="store_true", help="Mostrar solo tus 4 plataformas")
    parser.add_argument("--una-vez", action="store_true", help="Ejecutar una sola consulta y salir")
    parser.add_argument("--test", action="store_true", help="Correr prueba local con datos simulados")
    args, _ = parser.parse_known_args()

    if args.test or args.una_vez:
        ejecutar_ciclo(args.capital, args.min_pct, args.solo_mias, modo_test=args.test)
        return

    try:
        while True:
            ejecutar_ciclo(args.capital, args.min_pct, args.solo_mias, modo_test=False)
            print(f"\nProxima consulta en {args.intervalo} segundos... (Ctrl+C para salir)")
            time.sleep(args.intervalo)
    except KeyboardInterrupt:
        print("\nMonitor detenido.")


if __name__ == "__main__":
    main()
