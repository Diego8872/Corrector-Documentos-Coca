"""
Corrector de Documentos Coca-Cola (importación)
Controla: Documento de transporte, COA, Certificado de origen (NALADISA), Factura y Packing List.

Estrategia:
  1) La IA (Groq, con respaldo Anthropic) SOLO extrae datos de cada PDF a JSON.
  2) Las reglas se aplican en Python (determinístico) -> resultados repetibles.
  3) Se genera un Excel con ✔ / ✘ / — y el motivo.

Hoy implementado: modo MARÍTIMO + Certificado NALADISA.
Aéreo / Terrestre / CO Mercosur: pendientes (se agregan en TRANSPORT_RULES / CERT_RULES).
"""
import io
import json
import os
import re
import unicodedata
from datetime import date, datetime, timedelta
from difflib import SequenceMatcher

import pandas as pd
import streamlit as st

try:
    from zoneinfo import ZoneInfo
    HOY = datetime.now(ZoneInfo("America/Argentina/Buenos_Aires")).date()
except Exception:  # pragma: no cover
    HOY = date.today()

# ----------------------------------------------------------------------------
# Constantes de negocio
# ----------------------------------------------------------------------------
RAZON_SOCIAL = "SERVICIOS Y PRODUCTOS PARA BEBIDAS REFRESCANTES S.R.L"
RAZON_CLAVE = "SERVICIOS Y PRODUCTOS PARA BEBIDAS REFRESCANTES"
CUIT = "30-67773730-8"
DIRECCIONES_BL = ["LUIS VIALE 2045", "VEDIA 4090", "PUENTE DEL INCA"]
INCOTERMS = ["EXW", "FCA", "CPT", "CIP", "DAP", "FOB", "CFR", "CIF"]
DIAS_MIN_VENCIMIENTO = 25

DOCS = {
    "transporte": "Documento de transporte",
    "coa": "COA",
    "certificado": "Certificado de origen",
    "factura": "Factura",
    "packing": "Packing List",
}

OK, ERR, NA = "✔", "✘", "—"

# ----------------------------------------------------------------------------
# Esquemas de extracción (lo que se le pide a la IA)
# ----------------------------------------------------------------------------
NUM_NOTE = ("IMPORTANTE: los pesos, cantidades e importes devolvelos como TEXTO exactamente como están impresos (ej. \"1 036,000\"), sin convertirlos. "
            "Las fechas en formato YYYY-MM-DD (si es ambigua, asumir día/mes/año). "
            "El texto del PDF puede venir con dos columnas intercaladas (ej. Proveedor/Cliente o Recipient/Customer) y los nombres pueden cortarse en dos renglones: "
            "reconstruí el dato completo SOLO si la continuación está realmente en el texto; no completes ni corrijas nada que no esté escrito.")

SCHEMAS = {
    "factura": {
        "desc": "Factura comercial / Invoice",
        "campos": {
            "numero_factura": "número de factura/invoice",
            "fecha_factura": "fecha de la factura",
            "po": "número de orden de compra / PO / Order No. / STO (el que identifica el pedido del cliente)",
            "incoterm": "incoterm informado (ej. FCA, CPT, FOB); puede estar entre paréntesis junto al monto total, ej. \"Monto total (CPT)\"; null si no figura",
            "forma_pago": "forma de pago / payment terms o null si no figura",
            "moneda": "moneda / currency o null si no figura",
            "vendedor_razon_social": "vendedor / seller / exportador",
            "vendedor_direccion": "dirección del vendedor (incluí la sucursal/planta si figura) o null si no figura",
            "comprador_razon_social": "comprador / buyer / consignatario / sold to",
            "comprador_cuit": "CUIT/tax id del comprador",
            "comprador_direccion": "dirección del comprador",
            "descripcion_producto": "descripción de TODOS los productos, concatenada en un solo texto",
            "cantidad": "cantidad total en la unidad de medida de la factura (ej. KG), tal cual impresa",
            "peso_bruto_kg": "peso BRUTO total en kg si figura, tal cual impreso, o null",
            "peso_neto_kg": "peso NETO total en kg si figura, tal cual impreso, o null",
            "valor_total": "valor total de la factura, tal cual impreso",
            "valor_mercaderia": "valor de las mercaderías SIN fletes ni otros cargos (suma de las líneas de detalle), tal cual impreso, o null",
            "codigo_item": "código de ítem del CLIENTE: número de 6-8 dígitos que acompaña a \"Coca Cola spec.\" (ej. 1003135). NO es el código de artículo/abreviatura del proveedor (ej. 006062-0003). null si no figura",
            "contrato": "número de contrato si figura o null",
        },
    },
    "packing": {
        "desc": "Packing List",
        "campos": {
            "numero_packing": "número de packing list",
            "numero_factura": "número de factura/invoice que menciona el packing, o null",
            "bultos_total": "cantidad total de bultos/paquetes/pallets (número) o null",
            "peso_neto_kg": "peso neto TOTAL en kg, tal cual impreso, o null",
            "cliente_razon_social": "cliente / consignatario / customer / consignee",
            "cliente_cuit": "CUIT/tax id del cliente",
            "po": "número de orden / PO",
            "descripcion_producto": "descripción de TODOS los productos, concatenada en un solo texto",
            "peso_bruto_kg": "peso bruto TOTAL en kg (columna Total/Gross weight), tal cual impreso",
        },
    },
    "coa": {
        "desc": "COA (Certificate of Analysis)",
        "campos": {
            "po": "número de PO / orden de compra o null si no figura",
            "descripcion_producto": "descripción / nombre del producto o null si no figura",
            "fecha_vencimiento": "fecha de vencimiento (expiry / best before / retest date / use by); si hay varias, la MÁS PRÓXIMA",
        },
    },
    "certificado": {
        "desc": "Certificado de origen NALADISA",
        "campos": {
            "exportador_razon_social": "razón social del exportador o productor",
            "exportador_direccion": "dirección del exportador o productor",
            "importador_razon_social": "razón social del importador",
            "importador_direccion": "dirección del importador",
            "denominacion_mercaderias": "denominación de las mercaderías, concatenada",
            "peso_o_cantidad": "peso o cantidad informado, tal cual impreso",
            "ncm": "código NCM/arancelario de la mercadería o null",
            "valor_fob": "valor FOB, tal cual impreso",
            "declaracion_factura_numero": "número de factura mencionado en la declaración de origen",
            "declaracion_factura_fecha": "fecha de factura mencionada en la declaración de origen",
        },
    },
    # Transporte según modo
    "transporte_maritimo": {
        "desc": "Bill of Lading (BL) marítimo",
        "campos": {
            "consignee_razon_social": "campo CONSIGNED TO / consignee: razón social",
            "consignee_cuit": "CUIT/tax id que figura en el consignee",
            "consignee_direccion": "dirección que figura en el consignee",
            "gross_weight_kg": "GROSS WEIGHT total en kg, tal cual impreso",
            "items": "LISTA (una entrada por cada factura mencionada en DESCRIPTION OF GOODS, incluida la hoja de continuación) de objetos con claves: numero_factura, po, codigo_item, descripcion (texto tal cual figura, sin corregir errores de tipeo)",
        },
    },
}

SCHEMAS.update({
    "certificado_mercosur": {
        "desc": "Certificado de origen MERCOSUR (Certificado de Origem MERCOSUL)",
        "campos": {
            "exportador_razon_social": "campo 1 Produtor Final ou Exportador: razón social",
            "exportador_direccion": "campo 1: dirección del exportador",
            "importador_razon_social": "campo 2 Importador: razón social",
            "importador_direccion": "campo 2: dirección del importador",
            "descripcion_productos": "campo 7 Descrição dos produtos, concatenada",
            "peso_liquido_cantidad": "campo 8 Peso Líquido ou Quantidade, tal cual impreso",
            "valor": "campo 9 Valor, tal cual impreso",
            "factura_numero": "campo 4 Fatura Comercial: Número",
            "factura_fecha": "campo 4 Fatura Comercial: Data",
            "ncm": "campo 6 código NCM",
        },
    },
    "transporte_terrestre": {
        "desc": "CRT (Carta de Porte Internacional por carretera)",
        "campos": {
            "destinatario_razon_social": "campo 4 Nombre y domicilio del destinatario: razón social",
            "destinatario_cuit": "campo 4: CUIT o null",
            "destinatario_direccion": "campo 4: dirección",
            "consignatario_razon_social": "campo 6 consignatario: razón social",
            "consignatario_cuit": "campo 6: CUIT o null",
            "consignatario_direccion": "campo 6: dirección",
            "notificar_razon_social": "campo 9 Notificar a: razón social",
            "notificar_cuit": "campo 9: CUIT o null",
            "notificar_direccion": "campo 9: dirección",
            "peso_bruto_kg": "campo 12 peso bruto en kg (PB), tal cual impreso",
            "peso_neto_kg": "peso neto en kg (PN) si figura, tal cual impreso, o null",
            "descripcion_mercaderia": "campo 11: descripción de la mercadería (sin sellos ni contenedores), concatenada",
            "ncm": "partida arancelaria / NCM que figura en el campo 11, o null",
            "incoterm": "campo 14 Valor: incoterm (ej. CPT, FCA)",
            "moneda": "campo 14 Moneda",
            "valor": "campo 14 Valor (importe), tal cual impreso",
        },
    },
    "transporte_aereo": {
        "desc": "Guía aérea (AWB / HAWB)",
        "campos": {
            "consignee_razon_social": "Consignee's Name and Address: razón social (tal cual, aunque esté cortada)",
            "consignee_cuit": "CUIT del consignee o null",
            "consignee_direccion": "dirección del consignee",
            "incoterm": "Optional Shipping Information: incoterm (ej. FCA)",
            "piezas": "No. of Pieces RCP (número)",
            "gross_weight_kg": "Gross Weight total, tal cual impreso",
            "naturaleza_mercaderia": "texto completo de Nature and Quantity of Goods",
            "po": "número de PO que figura en Nature and Quantity of Goods, o null",
            "ncm": "HS code / PA / NCM que figura en Nature and Quantity of Goods, o null",
        },
    },
})

# ----------------------------------------------------------------------------
# Utilidades de texto / números / fechas
# ----------------------------------------------------------------------------
def norm(s):
    if s is None:
        return ""
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c)).upper()
    s = re.sub(r"[^A-Z0-9 ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def alnum(s):
    return re.sub(r"[^A-Z0-9]", "", norm(s))


def digits(s):
    return re.sub(r"\D", "", str(s or ""))


def parse_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^\d,.\-]", "", str(v))
    if not s:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".") if re.search(r",\d{1,2}$", s) else s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def num_cands(v):
    """Interpretaciones posibles de un número impreso (decimal primero, miles después)."""
    if v is None or v == "":
        return []
    if isinstance(v, (int, float)):
        return [float(v)]
    s = re.sub(r"[^\d,.\-]", "", str(v))
    if not s:
        return []
    try:
        if "," in s and "." in s:
            return [parse_num(s)]
        sep = "," if "," in s else "." if "." in s else None
        if sep is None:
            return [float(s)]
        if s.count(sep) > 1:
            return [float(s.replace(sep, ""))]
        dec = float(s.replace(sep, "."))
        if re.search(r"\%s\d{3}$" % sep, s):
            return [dec, float(s.replace(sep, ""))]
        return [dec]
    except ValueError:
        return []


def pick_num(v, ref=None):
    c = num_cands(v)
    if not c:
        return None
    if ref is not None:
        r0 = parse_num(ref)
        if r0 is not None:
            c = c + [x / 1000 for x in c]  # por si la IA convirtió "1 036,000" como 1036000
            return min(c, key=lambda x: abs(x - r0))
    return c[0]


def eq_num(a, b, **kw):
    return any(num_equal(x, y, **kw) for x in num_cands(a) for y in num_cands(b))


def parse_date(v):
    if not v:
        return None
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s[:10] if fmt.startswith("%Y") else s, fmt).date()
        except ValueError:
            continue
    return None


def num_equal(a, b, rel=0.001, abs_tol=0.05):
    return abs(a - b) <= max(abs_tol, rel * max(abs(a), abs(b)))


STOP = {"DE", "DEL", "LA", "EL", "Y", "CON", "PARA", "THE", "AND", "OF", "WITH", "FOR", "X", "EN", "A"}


def tokens(s):
    return {t for t in norm(s).split() if t not in STOP and len(t) > 1}


def desc_match(a, b, umbral=0.7):
    """Proporción de tokens del texto más corto contenidos en el más largo."""
    ta, tb = tokens(a), tokens(b)
    if not ta or not tb:
        return False, 0.0
    corto, largo = (ta, tb) if len(ta) <= len(tb) else (tb, ta)
    r = len(corto & largo) / len(corto)
    return r >= umbral, r


def name_match(a, b):
    na, nb = norm(a), norm(b)
    if not na or not nb:
        return False
    if na in nb or nb in na:
        return True
    return SequenceMatcher(None, na, nb).ratio() >= 0.9


def id_match(a, b):
    xa, xb = alnum(a), alnum(b)
    return bool(xa and xb and (xa == xb or xa in xb or xb in xa))


def show(v):
    return "" if v is None else str(v)


# ----------------------------------------------------------------------------
# Motor de controles (soporta varias facturas / COA / packing por operación)
# ----------------------------------------------------------------------------
def typos(a, b):
    """Palabras casi iguales pero distintas (posibles errores de tipeo)."""
    ta, tb = tokens(a), tokens(b)
    out = []
    for x in ta - tb:
        for y in tb - ta:
            if x.isalpha() and y.isalpha() and len(x) >= 6 and SequenceMatcher(None, x, y).ratio() >= 0.85:
                out.append(f"'{x}' vs '{y}'")
    return out


def desc_check(a, b, umbral=0.7):
    ok, ratio = desc_match(a, b, umbral)
    t = typos(a, b)
    if t:
        return False, f"Posible error de tipeo en la descripción: {', '.join(t)}."
    if not ok:
        return False, f"La descripción no coincide con la factura (coincidencia {ratio:.0%}). Revisar."
    return True, ""


class Resultados:
    def __init__(self):
        self.filas = []

    def add(self, doc, control, encontrado, esperado, estado, motivo=""):
        self.filas.append(
            {"Documento": doc, "Control": control, "En el documento": show(encontrado),
             "Esperado / Referencia": show(esperado), "Resultado": estado, "Motivo": motivo}
        )

    def check(self, doc, control, encontrado, esperado, cond, motivo_error):
        self.add(doc, control, encontrado, esperado, OK if cond else ERR, "" if cond else motivo_error)

    def err(self, doc, control, encontrado, esperado, motivo):
        self.add(doc, control, encontrado, esperado, ERR, motivo)

    def na(self, doc, control, motivo):
        self.add(doc, control, "", "", NA, motivo)


def lbl(base, num):
    return f"{base} {num}" if num else base


def buscar_factura(facs, po=None, numero=None, unica=True):
    for f in facs:
        if numero and id_match(numero, f.get("numero_factura")):
            return f
        if po and id_match(po, f.get("po")):
            return f
    return facs[0] if (unica and len(facs) == 1) else None


def sin_factura(r, d, controles, hay_facturas, po=None):
    motivo = ("No verificable: falta la Factura." if not hay_facturas
              else f"No se encontró ninguna factura cargada con la PO {po}." if po else "No se encontró la factura correspondiente.")
    for c in controles:
        (r.na if not hay_facturas else lambda *a: r.err(a[0], a[1], "", "", a[2]))(d, c, motivo)


def typos_razon(texto):
    """Palabras mal escritas JUNTO al nombre de la empresa (ej. PRODCUTOS); solo mira el entorno del nombre, no todo el texto."""
    claves = [w for w in RAZON_CLAVE.split() if w not in STOP]
    toks = norm(texto).split()
    out = []
    for i, t in enumerate(toks):
        if len(t) < 6 or SequenceMatcher(None, t, "SERVICIOS").ratio() < 0.85:
            continue
        ventana = toks[i:i + 8]
        for w in claves:
            if w in ventana:
                continue
            for u in ventana:
                if u.isalpha() and len(u) >= 5 and not (u.startswith(w) or w.startswith(u)) and SequenceMatcher(None, u, w).ratio() >= 0.8:
                    msg = f"'{u}' en vez de '{w}'"
                    if msg not in out:
                        out.append(msg)
    return out


def razon_motivo(nombre, texto=None, usar_texto=False):
    """'' si está bien; si no, el motivo. En packing/factura (2 columnas) acepta un nombre cortado en un renglón si el resto está en el texto."""
    msg = "No figura SERVICIOS Y PRODUCTOS PARA BEBIDAS REFRESCANTES S.R.L (razón social incompleta o mal escrita)." if nombre else "No se encontró razón social."
    if usar_texto and texto:
        t = typos_razon(texto)
        if t:
            return "Posible error de tipeo en la razón social: " + ", ".join(t) + "."
    nom = norm(nombre)
    if RAZON_CLAVE in nom:
        return ""
    if usar_texto and texto and nom and RAZON_CLAVE.startswith(nom):
        tk = tokens(texto)
        resto = [w for w in RAZON_CLAVE.split() if w not in STOP and w not in nom.split()]
        if all(w in tk for w in resto):
            return ""
    return msg


def razon_ok(nombre, texto=None, usar_texto=False):
    return razon_motivo(nombre, texto, usar_texto) == ""


def cuit_ok(cuit, texto=None):
    return digits(CUIT) in digits(cuit) or bool(texto and digits(CUIT) in digits(texto))


def es_consignatario_ok(r, doc, nombre, cuit, direccion=None, exigir_dir=False, texto=None, usar_texto=False):
    mot = razon_motivo(nombre, texto, usar_texto)
    r.check(doc, "Razón social del consignatario/comprador", nombre, RAZON_SOCIAL, mot == "", mot)
    r.check(doc, "CUIT", cuit, CUIT, cuit_ok(cuit, texto),
            "No figura el CUIT 30-67773730-8." if cuit else "No figura CUIT.")
    if exigir_dir:
        ok = any(d in norm(direccion) for d in DIRECCIONES_BL)
        r.check(doc, "Dirección del consignatario", direccion, "Luis Viale 2045, Vedia 4090 o Puente del Inca", ok,
                "La dirección no es Luis Viale 2045, Vedia 4090 ni Puente del Inca." if direccion else "No se encontró dirección.")


def reglas_transporte_maritimo(r, bl, facs, packs):
    d = DOCS["transporte"] + " (BL)"
    es_consignatario_ok(r, d, bl.get("consignee_razon_social"), bl.get("consignee_cuit"),
                        bl.get("consignee_direccion"), exigir_dir=True, texto=bl.get("_texto"))
    items = bl.get("items") or []
    usados = set()
    for f in facs:
        nf = f.get("numero_factura")
        dd = f"{d} / Factura {nf}"
        it = next((i for i, x in enumerate(items) if id_match(x.get("numero_factura"), nf)), None)
        if it is None:
            r.err(dd, "Factura mencionada en la descripción", "", nf, "El número de factura no figura en la descripción de mercadería del BL.")
            continue
        usados.add(it)
        x = items[it]
        r.check(dd, "Número de factura", x.get("numero_factura"), nf, True, "")
        r.check(dd, "PO vs Factura", x.get("po"), f.get("po"), bool(x.get("po")) and id_match(x.get("po"), f.get("po")),
                "No figura PO en el BL." if not x.get("po") else "La PO no coincide con la factura.")
        ok, mot = desc_check(x.get("descripcion"), f.get("descripcion_producto"))
        r.check(dd, "Descripción de la mercadería vs Factura", x.get("descripcion"), f.get("descripcion_producto"), ok, mot)
        if x.get("codigo_item"):
            cod = alnum(x.get("codigo_item"))
            en_factura = (re.search(r"(?<![0-9A-Z])" + re.escape(cod) + r"(?![0-9A-Z])", re.sub(r"[^A-Z0-9]+", " ", norm(f.get("_texto"))))
                          is not None) if f.get("_texto") else cod == alnum(f.get("codigo_item"))
            r.check(dd, "Código de ítem vs Factura (adicional)", x.get("codigo_item"), f.get("codigo_item") or "(buscado en el texto de la factura)",
                    en_factura, "El código de ítem del BL no figura en la factura (posible error de tipeo).")
    for i, x in enumerate(items):
        if i not in usados:
            r.na(d, f"Factura {x.get('numero_factura')} mencionada en el BL", "El BL menciona una factura que no está cargada.")
    # Peso
    bl_kg = pick_num(bl.get("gross_weight_kg"), sum(parse_num(pick_num(f.get("peso_bruto_kg"))) or 0 for f in facs) or None)
    if not packs:
        r.na(d, "Gross weight vs Packing List", "No verificable: falta el Packing List.")
    elif bl_kg is None:
        r.err(d, "Gross weight vs Packing List", "", "", "No se pudo leer el gross weight del BL. Revisar.")
    else:
        suma = sum(pick_num(p.get("peso_bruto_kg"), (buscar_factura(facs, po=p.get("po")) or {}).get("peso_bruto_kg") and pick_num(buscar_factura(facs, po=p.get("po")).get("peso_bruto_kg"))) or 0 for p in packs)
        sin_pack = [f.get("numero_factura") for f in facs if not any(id_match(p.get("po"), f.get("po")) for p in packs)]
        if sin_pack:
            r.na(d, "Gross weight vs Packing List", f"Parcial: faltan Packing de las facturas {', '.join(map(str, sin_pack))}. "
                 f"Suma de los packings cargados {suma:,.2f} kg vs BL {bl_kg:,.2f} kg.")
        else:
            r.check(d, "Gross weight vs Packing List", bl_kg, suma, num_equal(bl_kg, suma),
                    f"Los kilos no coinciden (BL {bl_kg:,.2f} vs suma de packings {suma:,.2f}).")
    pesos = [pick_num(f.get("peso_bruto_kg")) for f in facs]
    if facs and all(p is not None for p in pesos) and bl_kg is not None:
        t = sum(pesos)
        r.check(d, "Gross weight vs suma de facturas (adicional)", bl_kg, t, num_equal(bl_kg, t),
                f"El gross weight del BL ({bl_kg:,.2f}) no coincide con la suma del peso bruto de las facturas ({t:,.2f}).")


TRANSPORT_RULES = {
    "Marítimo": ("transporte_maritimo", reglas_transporte_maritimo),
    # "Aéreo": pendiente (AWB)
    # "Terrestre": pendiente (CRT)
}


def reglas_factura(r, f):
    d = lbl(DOCS["factura"], f.get("numero_factura"))
    inc = norm(f.get("incoterm"))
    if not inc:
        r.err(d, "Incoterm", "", ", ".join(INCOTERMS), "No detalla incoterm.")
    else:
        r.check(d, "Incoterm", f.get("incoterm"), ", ".join(INCOTERMS), any(t in inc.split() for t in INCOTERMS),
                "El incoterm no es uno de los permitidos.")
    for key, ctrl, msg in (("forma_pago", "Forma de pago / payment term", "No detalla forma de pago."),
                           ("moneda", "Moneda / currency", "No detalla moneda."),
                           ("vendedor_razon_social", "Vendedor", "No detalla vendedor.")):
        r.check(d, ctrl, f.get(key), "Debe figurar", bool(str(f.get(key) or "").strip()), msg)
    r.check(d, "Comprador: razón social", f.get("comprador_razon_social"), RAZON_SOCIAL,
            razon_ok(f.get("comprador_razon_social"), f.get("_texto"), True),
            razon_motivo(f.get("comprador_razon_social"), f.get("_texto"), True) or "El comprador no es SERVICIOS Y PRODUCTOS PARA BEBIDAS REFRESCANTES S.R.L.")
    r.check(d, "Comprador: CUIT", f.get("comprador_cuit"), CUIT, cuit_ok(f.get("comprador_cuit"), f.get("_texto")),
            "No figura el CUIT 30-67773730-8 del comprador.")


def reglas_packing(r, p, fac, hay):
    d = lbl(DOCS["packing"], p.get("numero_packing") or p.get("po"))
    es_consignatario_ok(r, d, p.get("cliente_razon_social"), p.get("cliente_cuit"), texto=p.get("_texto"), usar_texto=True)
    if fac is None:
        sin_factura(r, d, ["PO vs Factura", "Descripción vs Factura"], hay, p.get("po"))
        return
    r.check(d, "PO vs Factura " + show(fac.get("numero_factura")), p.get("po"), fac.get("po"),
            bool(p.get("po")) and id_match(p.get("po"), fac.get("po")),
            "No figura PO en el packing." if not p.get("po") else "La PO no coincide con la factura.")
    ok, mot = desc_check(p.get("descripcion_producto"), fac.get("descripcion_producto"))
    r.check(d, "Descripción vs Factura", p.get("descripcion_producto"), fac.get("descripcion_producto"), ok, mot)


def reglas_coa(r, c, fac, hay):
    d = lbl(DOCS["coa"], c.get("po"))
    tiene_po, tiene_desc = bool(c.get("po")), bool(c.get("descripcion_producto"))
    if not (tiene_po or tiene_desc):
        r.err(d, "PO o descripción vs Factura", "", "", "El COA no contiene ni PO ni descripción del producto.")
    elif fac is None:
        sin_factura(r, d, ["PO o descripción vs Factura"], hay, c.get("po"))
    else:
        ok_po = tiene_po and id_match(c.get("po"), fac.get("po"))
        ok_desc, ratio = desc_match(c.get("descripcion_producto"), fac.get("descripcion_producto"), 0.6) if tiene_desc else (False, 0)
        r.check(d, "PO o descripción vs Factura " + show(fac.get("numero_factura")),
                f"PO: {show(c.get('po'))} | Desc: {show(c.get('descripcion_producto'))}",
                f"PO: {show(fac.get('po'))} | Desc: {show(fac.get('descripcion_producto'))}",
                ok_po or ok_desc, "Ni la PO ni la descripción del COA coinciden con la factura.")
    venc = parse_date(c.get("fecha_vencimiento"))
    limite = HOY + timedelta(days=DIAS_MIN_VENCIMIENTO)
    if venc is None:
        r.err(d, "Fecha de vencimiento", c.get("fecha_vencimiento"), f"> {limite:%d/%m/%Y}", "No se pudo leer la fecha de vencimiento. Revisar.")
    else:
        r.check(d, "Fecha de vencimiento (o retest date)", f"{venc:%d/%m/%Y}", f"posterior a {limite:%d/%m/%Y} (hoy + {DIAS_MIN_VENCIMIENTO} días)",
                venc > limite, f"Vence el {venc:%d/%m/%Y}: dentro de los próximos {DIAS_MIN_VENCIMIENTO} días (o ya vencido).")


CERT_MAP = {
    "NALADISA": dict(titulo="Certificado de origen (NALADISA)", exp_n="exportador_razon_social", exp_d="exportador_direccion",
                     imp_n="importador_razon_social", imp_d="importador_direccion", desc="denominacion_mercaderias",
                     cant="peso_o_cantidad", valor="valor_fob", fnum="declaracion_factura_numero", ffecha="declaracion_factura_fecha",
                     l_cant="Peso o cantidad vs Factura", l_valor="Valor FOB vs Factura", l_desc="Denominación vs Factura",
                     l_fnum="Declaración: número de factura", l_ffecha="Declaración: fecha de factura"),
    "Mercosur": dict(titulo="Certificado de origen (MERCOSUR)", exp_n="exportador_razon_social", exp_d="exportador_direccion",
                     imp_n="importador_razon_social", imp_d="importador_direccion", desc="descripcion_productos",
                     cant="peso_liquido_cantidad", valor="valor", fnum="factura_numero", ffecha="factura_fecha",
                     l_cant="Peso líquido o cantidad vs Factura", l_valor="Valor vs Factura", l_desc="Descripción de los productos vs Factura",
                     l_fnum="Factura comercial: número", l_ffecha="Factura comercial: fecha"),
}


def cert_fnum(c):
    return c.get("declaracion_factura_numero") or c.get("factura_numero")


def dir_check(r, d, ctrl, a, b, motivo):
    if not str(b or "").strip():
        r.na(d, ctrl, "No verificable: la factura no detalla esta dirección.")
        return
    ok, _ = desc_match(a, b, 0.6)
    r.check(d, ctrl, a, b, ok, motivo)


def reglas_certificado(r, c, fac, hay, tipo="NALADISA"):
    m = CERT_MAP[tipo]
    d = lbl(m["titulo"], cert_fnum(c))
    ctrls = ["Exportador: razón social", "Exportador: dirección", "Importador: razón social", "Importador: dirección",
             m["l_desc"], m["l_cant"], m["l_valor"], m["l_fnum"], m["l_ffecha"]]
    if fac is None:
        sin_factura(r, d, ctrls, hay, None)
        return
    r.check(d, ctrls[0], c.get(m["exp_n"]), fac.get("vendedor_razon_social"),
            name_match(c.get(m["exp_n"]), fac.get("vendedor_razon_social")),
            "La razón social del exportador no coincide con el vendedor de la factura.")
    dir_check(r, d, ctrls[1], c.get(m["exp_d"]), fac.get("vendedor_direccion"), "La dirección del exportador no coincide con la de la factura. Revisar.")
    r.check(d, ctrls[2], c.get(m["imp_n"]), fac.get("comprador_razon_social"),
            name_match(c.get(m["imp_n"]), fac.get("comprador_razon_social")),
            "La razón social del importador no coincide con el comprador de la factura.")
    dir_check(r, d, ctrls[3], c.get(m["imp_d"]), fac.get("comprador_direccion"), "La dirección del importador no coincide con la de la factura. Revisar.")
    ok, mot = desc_check(c.get(m["desc"]), fac.get("descripcion_producto"))
    r.check(d, ctrls[4], c.get(m["desc"]), fac.get("descripcion_producto"), ok, mot)
    cands = [x for k in ("cantidad", "peso_bruto_kg", "peso_neto_kg") for x in num_cands(fac.get(k))]
    if not num_cands(c.get(m["cant"])) or not cands:
        r.err(d, ctrls[5], c.get(m["cant"]), "", "No se pudo comparar peso/cantidad (dato ilegible o ausente). Revisar.")
    else:
        r.check(d, ctrls[5], c.get(m["cant"]), " / ".join(str(x) for x in cands), any(eq_num(c.get(m["cant"]), x) for x in cands),
                "El peso/cantidad no coincide con la factura.")
    vals = [x for k in ("valor_total", "valor_mercaderia") for x in num_cands(fac.get(k))]
    if not num_cands(c.get(m["valor"])) or not vals:
        r.err(d, ctrls[6], c.get(m["valor"]), fac.get("valor_total"), "No se pudo comparar el valor (dato ilegible o ausente). Revisar.")
    else:
        r.check(d, ctrls[6], c.get(m["valor"]), " / ".join(f"{x:,.2f}" for x in vals),
                any(eq_num(c.get(m["valor"]), x, rel=0.0005, abs_tol=0.01) for x in vals),
                f"El valor del certificado ({c.get(m['valor'])}) no coincide con el de la factura ({', '.join(f'{x:,.2f}' for x in vals)}).")
    if not cert_fnum(c):
        r.err(d, ctrls[7], "", fac.get("numero_factura"), "El certificado no detalla número de factura.")
    else:
        r.check(d, ctrls[7], cert_fnum(c), fac.get("numero_factura"), id_match(cert_fnum(c), fac.get("numero_factura")),
                "El número de factura del certificado no coincide con la factura.")
    fc, ff = parse_date(c.get(m["ffecha"])), parse_date(fac.get("fecha_factura"))
    if fc is None or ff is None:
        r.err(d, ctrls[8], c.get(m["ffecha"]), fac.get("fecha_factura"), "No se pudo leer la fecha de factura en el certificado o en la factura. Revisar.")
    else:
        r.check(d, ctrls[8], f"{fc:%d/%m/%Y}", f"{ff:%d/%m/%Y}", fc == ff, "La fecha de factura del certificado no coincide con la factura.")


MONEDAS = {"USD": ("USD", "US", "DOLAR", "DOLLAR", "DOLARES", "DOLLARS"), "EUR": ("EUR", "EURO", "EUROS"), "ARS": ("ARS", "PESO", "PESOS")}


def moneda_norm(v):
    toks = set(norm(v).split())
    for k, vs in MONEDAS.items():
        if toks & set(vs):
            return k
    return norm(v)


def incoterm_de(v):
    t = norm(v).split()
    return next((x for x in INCOTERMS if x in t), "")


def sumar(docs, key, facs_ref=None):
    return sum(pick_num(d.get(key)) or 0 for d in docs)


def reglas_transporte_terrestre(r, crt, facs, packs):
    d = DOCS["transporte"] + " (CRT)"
    for campo, p in (("Destinatario (campo 4)", "destinatario"), ("Consignatario (campo 6)", "consignatario"), ("Notificar a (campo 9)", "notificar")):
        es_consignatario_ok(r, f"{d} / {campo}", crt.get(p + "_razon_social"), crt.get(p + "_cuit"), crt.get(p + "_direccion"), exigir_dir=True)
    # Pesos vs packing
    if not packs:
        r.na(d, "Peso bruto vs Packing List", "No verificable: falta el Packing List.")
        r.na(d, "Peso neto vs Packing List", "No verificable: falta el Packing List.")
    else:
        for lab, kc, kp in (("Peso bruto", "peso_bruto_kg", "peso_bruto_kg"), ("Peso neto", "peso_neto_kg", "peso_neto_kg")):
            a = pick_num(crt.get(kc), sumar(packs, kp) or None)
            if lab == "Peso neto" and a is None:
                r.na(d, "Peso neto vs Packing List", "El CRT no detalla peso neto (no es obligatorio).")
                continue
            b = sumar(packs, kp)
            if a is None or not b:
                r.err(d, f"{lab} vs Packing List", crt.get(kc), b or "", "No se pudo comparar (dato ilegible o ausente en CRT o Packing). Revisar.")
            else:
                r.check(d, f"{lab} vs Packing List", a, b, num_equal(a, b), f"El {lab.lower()} del CRT ({a:,.2f}) no coincide con el packing ({b:,.2f}).")
    # Campo 11: descripción (factura y packing) + NCM
    for f in facs:
        ok, mot = desc_check(crt.get("descripcion_mercaderia"), f.get("descripcion_producto"))
        r.check(d, f"Descripción vs Factura {f.get('numero_factura')}", crt.get("descripcion_mercaderia"), f.get("descripcion_producto"), ok, mot)
    for p in packs:
        ok, mot = desc_check(crt.get("descripcion_mercaderia"), p.get("descripcion_producto"))
        r.check(d, f"Descripción vs Packing {p.get('numero_packing') or ''}".strip(), crt.get("descripcion_mercaderia"), p.get("descripcion_producto"), ok, mot)
    r.check(d, "NCM detallado", crt.get("ncm"), "Debe figurar", bool(re.search(r"\d{4}\.?\d{2}", str(crt.get("ncm") or ""))), "El CRT no detalla número de NCM.")
    # Campo 14
    if not facs:
        for c in ("Incoterm vs Factura", "Moneda vs Factura", "Valor vs Factura"):
            r.na(d, c, "No verificable: falta la Factura.")
        return
    incs = {incoterm_de(f.get("incoterm")) for f in facs} - {""}
    r.check(d, "Incoterm (campo 14) vs Factura", crt.get("incoterm"), ", ".join(sorted(incs)), incoterm_de(crt.get("incoterm")) in incs and bool(incs),
            "El incoterm del CRT no coincide con el de la factura.")
    mons = {moneda_norm(f.get("moneda")) for f in facs}
    r.check(d, "Moneda (campo 14) vs Factura", crt.get("moneda"), ", ".join(sorted(mons)), moneda_norm(crt.get("moneda")) in mons,
            "La moneda del CRT no coincide con la de la factura.")
    tot = sum(pick_num(f.get("valor_total")) or 0 for f in facs)
    v = pick_num(crt.get("valor"), tot or None)
    if v is None or not tot:
        r.err(d, "Valor (campo 14) vs Factura", crt.get("valor"), tot or "", "No se pudo comparar el valor (dato ilegible o ausente). Revisar.")
    else:
        r.check(d, "Valor (campo 14) vs Factura", v, tot, num_equal(v, tot, rel=0.0005, abs_tol=0.01),
                f"El valor del CRT ({v:,.2f}) no coincide con el total de la factura ({tot:,.2f}).")


def reglas_transporte_aereo(r, awb, facs, packs):
    d = DOCS["transporte"] + " (Guía aérea)"
    es_consignatario_ok(r, d, awb.get("consignee_razon_social"), awb.get("consignee_cuit"), awb.get("consignee_direccion"),
                        exigir_dir=True, texto=awb.get("_texto"))
    if not facs:
        r.na(d, "Incoterm vs Factura", "No verificable: falta la Factura.")
    else:
        incs = {incoterm_de(f.get("incoterm")) for f in facs} - {""}
        r.check(d, "Incoterm (Optional Shipping Information) vs Factura", awb.get("incoterm"), ", ".join(sorted(incs)),
                incoterm_de(awb.get("incoterm")) in incs and bool(incs), "El incoterm de la guía no coincide con el de la factura.")
    if not packs:
        r.na(d, "No. of Pieces vs Packing List", "No verificable: falta el Packing List.")
        r.na(d, "Gross Weight vs Packing List", "No verificable: falta el Packing List.")
    else:
        bultos, pz = sumar(packs, "bultos_total"), pick_num(awb.get("piezas"))
        if not bultos or pz is None:
            r.err(d, "No. of Pieces vs Packing List", awb.get("piezas"), bultos or "", "No se pudo comparar la cantidad de bultos (dato ilegible o ausente). Revisar.")
        else:
            r.check(d, "No. of Pieces vs Packing List", pz, bultos, abs(pz - bultos) < 0.5, f"La guía indica {pz:g} bultos y el packing {bultos:g}.")
        b = sumar(packs, "peso_bruto_kg")
        a = pick_num(awb.get("gross_weight_kg"), b or None)
        if a is None or not b:
            r.err(d, "Gross Weight vs Packing List", awb.get("gross_weight_kg"), b or "", "No se pudo comparar el peso (dato ilegible o ausente). Revisar.")
        else:
            r.check(d, "Gross Weight vs Packing List", a, b, num_equal(a, b), f"El gross weight de la guía ({a:,.2f}) no coincide con el packing ({b:,.2f}).")
    nat = " ".join(str(x or "") for x in (awb.get("naturaleza_mercaderia"), awb.get("po")))
    for f in facs:
        r.check(d, f"PO {f.get('po')} en Nature and Quantity of Goods", awb.get("po"), f.get("po"),
                bool(f.get("po")) and alnum(f.get("po")) in alnum(nat), "No figura la PO de la factura en Nature and Quantity of Goods.")
        ok, mot = desc_check(awb.get("naturaleza_mercaderia"), f.get("descripcion_producto"))
        r.check(d, f"Descripción vs Factura {f.get('numero_factura')}", awb.get("naturaleza_mercaderia"), f.get("descripcion_producto"), ok,
                mot or "")
    r.check(d, "PA o NCM detallado", awb.get("ncm"), "Debe figurar", bool(re.search(r"\d{4}", str(awb.get("ncm") or ""))), "La guía no detalla PA o NCM.")


TRANSPORT_RULES["Aéreo"] = ("transporte_aereo", reglas_transporte_aereo)
TRANSPORT_RULES["Terrestre"] = ("transporte_terrestre", reglas_transporte_terrestre)


def ejecutar_controles(modo, ext, tipo_cert="NALADISA"):
    """ext: {'transporte': dict|None, 'factura': [..], 'packing': [..], 'coa': [..], 'certificado': [..]}"""
    r = Resultados()
    facs, packs = ext.get("factura") or [], ext.get("packing") or []
    hay = bool(facs)

    t = ext.get("transporte")
    if t is None:
        r.na(DOCS["transporte"], "Documento", "Documento no cargado.")
    elif modo in TRANSPORT_RULES:
        TRANSPORT_RULES[modo][1](r, t, facs, packs)
    else:
        r.na(DOCS["transporte"], "Controles de transporte", f"Lógica pendiente para modo {modo}.")

    if not facs:
        r.na(DOCS["factura"], "Documento", "Documento no cargado.")
    for f in facs:
        reglas_factura(r, f)

    def coincide(key, x, f):
        if key == "certificado":
            return id_match(cert_fnum(x), f.get("numero_factura"))
        if key == "packing":
            return id_match(x.get("po"), f.get("po")) or id_match(x.get("numero_factura"), f.get("numero_factura"))
        return id_match(x.get("po"), f.get("po")) or bool(key == "coa" and x.get("descripcion_producto") and
                                                           desc_match(x["descripcion_producto"], f.get("descripcion_producto"), 0.8)[0])

    for key in ("packing", "coa", "certificado"):
        docs = ext.get(key) or []
        if not docs:
            r.na(DOCS[key], "Documento", "Documento no cargado.")
            continue
        for x in docs:
            fac = next((f for f in facs if coincide(key, x, f)), None) or (facs[0] if len(facs) == 1 else None)
            if key == "packing":
                reglas_packing(r, x, fac, hay)
            elif key == "coa":
                reglas_coa(r, x, fac, hay)
            else:
                reglas_certificado(r, x, fac, hay, tipo_cert)
        for f in facs:
            if not any(coincide(key, x, f) for x in docs) and len(facs) > 1:
                r.na(lbl(DOCS[key], f"de factura {f.get('numero_factura')}"), "Documento",
                     f"No cargado: falta {DOCS[key]} de la factura {f.get('numero_factura')} (PO {f.get('po')}).")

    # Adicional: NCM del CRT vs certificado
    if modo == "Terrestre" and t and ext.get("certificado"):
        for c in ext["certificado"]:
            if t.get("ncm") and c.get("ncm"):
                r.check("Documento de transporte (CRT) vs Certificado", "NCM CRT vs Certificado (adicional)", t.get("ncm"), c.get("ncm"),
                        digits(t.get("ncm"))[:8] == digits(c.get("ncm"))[:8], "La NCM del CRT no coincide con la del certificado de origen.")
    return r.filas


# ----------------------------------------------------------------------------
# Lectura de PDF e IA
# ----------------------------------------------------------------------------
def _mala_calidad(txt):
    lineas = [l for l in txt.split("\n") if l.strip()]
    if not lineas:
        return True
    cortas = sum(len(l.strip()) <= 2 for l in lineas) / len(lineas)  # texto vertical: una letra por renglón
    return sum(len(l) for l in lineas) / len(lineas) < 8 or cortas > 0.15 or txt.count(" ") / max(len(txt), 1) < 0.10


def pdf_a_texto(archivo):
    import pdfplumber
    data = archivo.getvalue()
    txt = ""
    try:
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            txt = "\n".join((pg.extract_text() or "") for pg in pdf.pages).strip()
    except Exception:
        pass
    if _mala_calidad(txt):  # texto roto (palabras pegadas / caracteres verticales): probar otro motor
        try:
            import pypdfium2 as pdfium
            doc = pdfium.PdfDocument(data)
            alt = "\n".join(p.get_textpage().get_text_bounded() for p in doc).strip()
            if alt and not _mala_calidad(alt):
                txt = alt
        except Exception:
            pass
    if len(txt) > 15000:
        txt = txt[:9000] + "\n[...]\n" + txt[-6000:]
    return txt


def secreto(nombre):
    try:
        v = st.secrets.get(nombre)
    except Exception:
        v = None
    return v or os.environ.get(nombre)


def construir_prompt(schema):
    campos = "\n".join(f'- "{k}": {v}' for k, v in schema["campos"].items())
    return (
        f"Sos un asistente de comercio exterior. Extraé datos de un documento: {schema['desc']}.\n"
        f"Devolvé SOLO un objeto JSON con exactamente estas claves (null si el dato no figura; NO inventes):\n{campos}\n"
        f"{NUM_NOTE}"
    )


def parse_json(txt):
    try:
        return json.loads(txt)
    except Exception:
        m = re.search(r"\{.*\}", txt, re.S)
        if m:
            return json.loads(m.group(0))
        raise


GROQ_PREFERIDOS = ["openai/gpt-oss-120b", "llama-3.3-70b-versatile", "meta-llama/llama-4-scout-17b-16e-instruct",
                   "openai/gpt-oss-20b", "qwen/qwen3-32b"]
_MODELO_GROQ = {}


def modelos_groq(cliente):
    """Modelos a probar, en orden: GROQ_MODEL (secret) o los preferidos que la cuenta tenga disponibles."""
    if secreto("GROQ_MODEL"):
        return [secreto("GROQ_MODEL")]
    if "lista" not in _MODELO_GROQ:
        ids = [m.id for m in cliente.models.list().data]
        lista = [m for m in GROQ_PREFERIDOS if m in ids]
        extra = [i for i in ids if i not in lista and not any(x in i.lower() for x in ("whisper", "guard", "tts", "playai", "orpheus", "compound"))]
        lista += extra[:2]
        if not lista:
            raise RuntimeError(f"La cuenta de Groq no tiene modelos de texto disponibles: {ids}")
        _MODELO_GROQ["lista"] = lista
    return _MODELO_GROQ["lista"]


def es_temporal(e):
    t = str(e).lower()
    return any(x in t for x in ("429", "503", "502", "500", "over capacity", "rate limit", "overloaded", "timeout"))


def llamar_ia(system, texto):
    error_groq = None
    if secreto("GROQ_API_KEY"):
        import time
        from groq import Groq
        try:
            cliente = Groq(api_key=secreto("GROQ_API_KEY"))
            for modelo in modelos_groq(cliente):
                for intento in range(3):
                    try:
                        resp = cliente.chat.completions.create(
                            model=modelo, temperature=0, response_format={"type": "json_object"},
                            messages=[{"role": "system", "content": system},
                                      {"role": "user", "content": f"TEXTO DEL DOCUMENTO:\n{texto}"}],
                        )
                        return parse_json(resp.choices[0].message.content), f"Groq ({modelo})"
                    except Exception as e:
                        error_groq = e
                        if es_temporal(e) and intento < 2:
                            time.sleep(5 * (intento + 1))
                            continue
                        break  # error no temporal o reintentos agotados: probar el siguiente modelo
        except Exception as e:
            error_groq = e
    if secreto("ANTHROPIC_API_KEY"):
        import anthropic
        msg = anthropic.Anthropic(api_key=secreto("ANTHROPIC_API_KEY")).messages.create(
            model="claude-sonnet-5-5", max_tokens=2000, temperature=0, system=system,
            messages=[{"role": "user", "content": f"TEXTO DEL DOCUMENTO:\n{texto}\n\nRespondé solo con el JSON."}],
        )
        return parse_json(msg.content[0].text), "Anthropic"
    raise RuntimeError(f"Groq falló: {error_groq}" if error_groq else "Falta GROQ_API_KEY (o ANTHROPIC_API_KEY) en secrets.")


# ----------------------------------------------------------------------------
# Excel
# ----------------------------------------------------------------------------
def generar_excel(filas, extraidos, referencia, modo):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "Resultado"
    ws["A1"] = f"Corrector de documentos Coca-Cola — Referencia: {referencia} — Modo: {modo} — Fecha: {HOY:%d/%m/%Y}"
    ws["A1"].font = Font(bold=True, size=12)
    enc = ["Documento", "Control", "En el documento", "Esperado / Referencia", "Resultado", "Motivo"]
    ws.append([])
    ws.append(enc)
    for c in ws[3]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="C00000")
    colores = {OK: "C6EFCE", ERR: "FFC7CE", NA: "EDEDED"}
    for f in filas:
        ws.append([f[k] for k in enc])
        fila = ws.max_row
        ws.cell(fila, 5).fill = PatternFill("solid", fgColor=colores[f["Resultado"]])
        ws.cell(fila, 5).alignment = Alignment(horizontal="center")
        ws.cell(fila, 5).font = Font(bold=True, size=13)
    for col, ancho in zip("ABCDEF", (24, 38, 45, 45, 11, 60)):
        ws.column_dimensions[col].width = ancho
    for row in ws.iter_rows(min_row=4):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top", horizontal=c.alignment.horizontal)
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("Datos extraídos")
    ws2.append(["Documento", "Campo", "Valor"])
    for c in ws2[1]:
        c.font = Font(bold=True)
    for key, data in extraidos.items():
        lista = data if isinstance(data, list) else [data]
        for n, dato in enumerate(lista, 1):
            for k, v in (dato or {}).items():
                if k.startswith("_"):
                    continue
                ws2.append([f"{DOCS[key]} #{n}", k, json.dumps(v, ensure_ascii=False) if isinstance(v, (list, dict)) else show(v)])
    ws2.column_dimensions["A"].width, ws2.column_dimensions["B"].width, ws2.column_dimensions["C"].width = 26, 32, 90
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ----------------------------------------------------------------------------
# UI
# ----------------------------------------------------------------------------
def main():
    st.set_page_config(page_title="Corrector Docs Coca", page_icon="📑", layout="wide")
    st.title("📑 Corrector de documentos Coca-Cola")
    st.caption("Subí los documentos de la operación (no hace falta que estén los cinco). La IA lee los PDF y las reglas se aplican en Python.")

    c1, c2, c3 = st.columns(3)
    referencia = c1.text_input("Referencia de la operación *", placeholder="Ej: IM-2026-123")
    modo = c2.selectbox("Modo de transporte *", ["Marítimo", "Aéreo", "Terrestre"])
    tipo_cert = c3.selectbox("Tipo de certificado de origen *", ["NALADISA", "Mercosur"])

    archivos = {}
    cols = st.columns(5)
    for col, (key, nombre) in zip(cols, DOCS.items()):
        if key == "transporte":
            nombre = {"Marítimo": "BL", "Aéreo": "Guía aérea", "Terrestre": "CRT"}[modo]
        multiple = key != "transporte"
        archivos[key] = col.file_uploader(nombre + (" (varios)" if multiple else ""), type=["pdf"], key=key,
                                          accept_multiple_files=multiple)

    if st.button("🔍 Analizar", type="primary"):
        if not referencia.strip():
            st.error("Ingresá la referencia.")
            return
        if not any(archivos.values()):
            st.error("Subí al menos un documento.")
            return
        extraidos, avisos, fallidos = {}, [], []
        with st.spinner("Leyendo documentos..."):
            for key, subidos in archivos.items():
                lista = subidos if isinstance(subidos, list) else ([subidos] if subidos else [])
                datos_doc = []
                for arch in lista:
                    skey = key
                    if key == "transporte":
                        skey = TRANSPORT_RULES[modo][0]
                    elif key == "certificado" and tipo_cert == "Mercosur":
                        skey = "certificado_mercosur"
                    try:
                        texto = pdf_a_texto(arch)
                        if len(texto) < 30:
                            raise ValueError("El PDF no tiene texto legible (¿escaneado?).")
                        datos, motor = llamar_ia(construir_prompt(SCHEMAS[skey]), texto)
                        datos["_texto"] = texto
                        datos_doc.append(datos)
                        avisos.append(f"{DOCS[key]} ({arch.name}): leído con {motor}")
                    except Exception as e:
                        st.error(f"No se pudo leer {arch.name}: {e}")
                        fallidos.append({"Documento": f"{DOCS[key]}: {arch.name}", "Control": "Lectura del archivo", "En el documento": "",
                                         "Esperado / Referencia": "", "Resultado": ERR,
                                         "Motivo": f"NO SE PUDO LEER, volver a analizar. Los controles que dependen de este archivo pueden aparecer mal. ({str(e)[:120]})"})
                extraidos[key] = (datos_doc[0] if datos_doc else None) if key == "transporte" else datos_doc
        filas = fallidos + ejecutar_controles(modo, extraidos, tipo_cert)
        st.session_state["res"] = (filas, extraidos, referencia.strip(), modo, avisos)

    if "res" in st.session_state:
        filas, extraidos, ref, modo_r, avisos = st.session_state["res"]
        df = pd.DataFrame(filas)
        n_ok, n_err = (df["Resultado"] == OK).sum(), (df["Resultado"] == ERR).sum()
        m1, m2, m3 = st.columns(3)
        m1.metric("✔ Correctos", int(n_ok))
        m2.metric("✘ A corregir / revisar", int(n_err))
        m3.metric("— No verificables", int((df["Resultado"] == NA).sum()))
        st.dataframe(
            df.style.map(lambda v: {OK: "background-color:#C6EFCE", ERR: "background-color:#FFC7CE", NA: "background-color:#EDEDED"}.get(v, ""),
                         subset=["Resultado"]),
            use_container_width=True, hide_index=True,
        )
        nombre = re.sub(r"[^\w\-]+", "_", ref)
        st.download_button("⬇️ Descargar Excel", generar_excel(filas, extraidos, ref, modo_r),
                           file_name=f"Correccion_{nombre}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        with st.expander("Detalle de lectura"):
            st.write(avisos)
            st.json({DOCS[k]: [{a: b for a, b in d.items() if not a.startswith("_")} for d in (v if isinstance(v, list) else [v or {}])]
                     for k, v in extraidos.items()})


if not os.environ.get("CORRECTOR_TEST"):
    main()
