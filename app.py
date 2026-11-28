# -*- coding: utf-8 -*-
import os
import io
import base64
import re
import gc
import json
import time
import shutil
import zipfile
import datetime
import tempfile
import traceback
from collections import OrderedDict

import pandas as pd
import openpyxl
import streamlit as st
from pypdf import PdfReader, PdfWriter

try:
    import pypdfium2 as pdfium
    HAS_PYPDFIUM2 = True
except Exception:
    HAS_PYPDFIUM2 = False

# ==============================================================================
# CONFIGURACION GLOBAL Y CONSTANTES FISCALES 2026 (COLOMBIA / SIIGO NUBE)
# ==============================================================================
st.set_page_config(
    page_title="Cuentas Tuquiz — Suite Contable DIAN & Siigo Nube",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
.block-container { padding-top: 1.2rem; padding-bottom: 2rem; max-width: 1440px; }
.card-box {
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 14px;
    padding: 18px 20px;
    margin-bottom: 12px;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
}
.badge-active {
    background: #dcfce7;
    color: #166534;
    border: 1px solid #86efac;
    font-size: 11.5px;
    font-weight: 700;
    padding: 3px 10px;
    border-radius: 999px;
}
.badge-next {
    background: #fef3c7;
    color: #92400e;
    border: 1px solid #fcd34d;
    font-size: 11.5px;
    font-weight: 700;
    padding: 3px 10px;
    border-radius: 999px;
}
.cmd-bar {
    background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
    border-radius: 12px;
    padding: 14px 20px;
    margin-bottom: 12px;
    color: #f8fafc;
    border: 1px solid #334155;
    box-shadow: 0 4px 12px rgba(15, 23, 42, 0.12);
}
</style>
""", unsafe_allow_html=True)

UVT_2026 = 52374.0
TOPE_COMPRAS_27_UVT = 27 * UVT_2026      # $1,414,098
TOPE_SERVICIOS_4_UVT = 4 * UVT_2026      # $209,496

DATA_DIR = os.path.join(tempfile.gettempdir(), "cuentas_tuquiz_boveda_v2")
os.makedirs(DATA_DIR, exist_ok=True)
PATH_EMPRESAS_JSON = os.path.join(DATA_DIR, "empresas_registradas.json")
PATH_MODULOS_CPA = os.path.join(DATA_DIR, "modulos_cpa_registrados.json")

CUENTA_CXP_AGENTE_PRINCIPAL = "22050501"
CUENTA_CXP_AGENCIA_ADUANA = "22050505"
CUENTA_CXP_DHL_ACREEDORES = "23359501"
CUENTA_IMPORTACION_TRANSITO = "14650501"
CUENTA_RETENCION_ASUMIDA = "53152001"
CUENTA_NO_DEDUCIBLE = "53950501"
CUENTA_IVA_IMPORTACION = "240835"

AGENTES_IMPORTACION_KEYWORDS = [
    "EURO SHIPPING", "TRADE GLOBAL", "CONSOLCARGO", "BLUE LOGISTICS",
    "KUEHNE", "PANALPINA", "DSV", "EXPEDITORS", "TIBA", "HUBEMAR",
    "SCHENKER", "COLTRANS", "COLMAS", "DHL GLOBAL FORWARDING"
]

TERCEROS_IMPORTACION_KEYWORDS = [
    "DHL", "FEDEX", "UPS", "ADUANA", "CARGO", "PORTUARIA", "BUENAVENTURA",
    "CONTECAR", "SPRC", "COMPAS", "ALMACENADORA", "TERMINAL", "ALPOPULAR",
    "ALMAVIVA", "RANSA", "MAERSK", "HAPAG", "CMA CGM", "EVERGREEN"
]

REPUESTOS_KEYWORDS = [
    "FERROMENDEZ", "TORNILLOLOCO", "CAUCHOS", "ASIMFER", "MAFLEXCOL",
    "EMPRECOL", "BATTS ZONE", "MECANIZAR", "HIDRAULICAS", "HIDRAHULICAS",
    "ELECTRICOS", "ILUMINACION", "BAMACOLGROUP", "FERRETERIA", "RODAMIENTOS"
]

REGIMENES_EMISORES_CONOCIDOS = {
    "860502609": "O-13;O-15",   # DHL EXPRESS COLOMBIA LTDA
    "800215775": "O-13;O-15",   # SOCIEDAD PORTUARIA REGIONAL DE BUENAVENTURA S.A.
    "890304099": "O-13;O-15",   # HOTELES ESTELAR S.A.
    "830048145": "O-13;O-15",   # SIIGO S.A.S.
    "830048268": "O-48",        # EURO SHIPPING SERVICES S.A.S.
    "800153993": "O-13;O-15",   # COMCEL / CLARO
    "860006376": "O-13;O-15",   # PANAMERICANA LIBRERIA Y PAPELERIA S.A.
    "890900608": "O-13;O-15",   # BANCOLOMBIA S.A.
    "860007738": "O-13;O-15",   # BANCO DAVIVIENDA S.A.
    "890903938": "O-13;O-15",   # ALMACENES EXITO S.A.
    "860012936": "O-13;O-15",   # SODIMAC / HOMECENTER
    "901306979": "O-48",        # TRADE GLOBAL INTERNATIONAL SAS
    "805001149": "O-48",        # AGENCIA INTERAMERICANA DE CARGA
    "900744197": "O-48",        # HOTEL GENOVA SAS
}

# Diccionario oficial verificado de codigos de impuesto Siigo Nube (INDUMAQ ER SAS)
# Nota: 24081501 (IVA Servicios) y 240835 (IVA Importacion) van SIN codigo "" segun Parametrizacion Siigo
CODIGOS_IMPUESTO_SIIGO = {
    "24081001": 1,    # IVA 19% compras bienes
    "24081003": 2,    # IVA 5% compras bienes
    "24081501": "",   # IVA Servicios 19% (vacio oficial)
    "240835": "",     # IVA de Importacion 19% (vacio oficial)
    "24083501": "",   # IVA de Importacion 19%
    "24080601": 1,    # IVA 19% ventas
    "24080602": 2,    # IVA 5% ventas
    "23651501": 3,    # Retefuente 11%
    "23652001": 4,    # Retefuente 10%
    "23652501": 5,    # Retefuente 6%
    "23652503": 6,    # Retefuente 4% (Servicios / Agenciamiento)
    "23654001": 7,    # Retefuente 2.5% (Compras generales / Repuestos)
    "23654004": 18,   # Retefuente 3.5% (Alojamiento / Hoteles / Compras No Declarante)
    "23653502": 19,   # Retefuente 7%
    "23657001": 20,   # Retefuente 2%
    "23652505": 21,   # Retefuente 1% (Transporte Carga)
    "23654006": 23,   # Retefuente Combustibles 0.1%
    "23680501": 8,    # ReteICA 11.04
    "23680503": 9,    # ReteICA 13.8
    "23680505": 10,   # ReteICA 9.66
    "23680507": 11,   # ReteICA 8
    "23680509": 12,   # ReteICA 7
    "23680511": 13,   # ReteICA 6.9
    "23680513": 14,   # ReteICA 4.14 (Transporte)
    "23670101": 15,   # ReteIVA 15%
    "24950103": 16,   # Impoconsumo 8%
}


CATALOGO_RETEFUENTE_SIIGO = [
    ("", "Sin ReteFuente (0%)", 0.0),
    ("23654001", "23654001 — Compras Generales (2.5%)", 0.025),
    ("23652503", "23652503 — Servicios Generales / Agenciamiento (4%)", 0.04),
    ("23652505", "23652505 — Transporte de Carga (1%)", 0.01),
    ("23654004", "23654004 — Hoteles / Compras No Declarante (3.5%)", 0.035),
    ("23652501", "23652501 — Servicios No Declarante (6%)", 0.06),
    ("23657001", "23657001 — Contratos / Construcción (2%)", 0.02),
    ("23653502", "23653502 — Rendimientos / Otros (7%)", 0.07),
    ("23652001", "23652001 — Honorarios Persona Natural (10%)", 0.10),
    ("23651501", "23651501 — Honorarios Persona Jurídica (11%)", 0.11),
    ("23654006", "23654006 — Combustibles (0.1%)", 0.001),
]

CATALOGO_RETEICA_SIIGO = [
    ("", "Sin ReteICA (0‰)", 0.0),
    ("23680505", "23680505 — Servicios Generales / Aduanas (9.66‰ / 0.966%)", 0.00966),
    ("23680501", "23680501 — Compras / Comercio (11.04‰ / 1.104%)", 0.01104),
    ("23680513", "23680513 — Transporte / Industria (4.14‰ / 0.414%)", 0.00414),
    ("23680511", "23680511 — Actividades (6.9‰ / 0.69%)", 0.0069),
    ("23680509", "23680509 — Actividades (7‰ / 0.70%)", 0.007),
    ("23680507", "23680507 — Actividades (8‰ / 0.80%)", 0.008),
    ("23680503", "23680503 — Servicios Profesionales (13.8‰ / 1.38%)", 0.0138),
]

TASA_POR_CTA_RFTE = {c: (lbl, rate) for c, lbl, rate in CATALOGO_RETEFUENTE_SIIGO}
TASA_POR_CTA_RICA = {c: (lbl, rate) for c, lbl, rate in CATALOGO_RETEICA_SIIGO}

# Catálogo rápido de Cuentas PUC (Costo 61xx / Gasto 51xx / Inventario 14xx) según actividad económica
CATALOGO_CUENTAS_PUC_RAPIDO = [
    ("61800101", "61800101 — Costo de Servicios / Mantenimiento Maquinaria"),
    ("61359501", "61359501 — Costo de Ventas / Compras Operativas"),
    ("14350101", "14350101 — Inventario Mercancías / Repuestos"),
    ("14650501", "14650501 — Inventarios en Tránsito (Importaciones)"),
    ("51451501", "51451501 — Gasto Mantenimiento y Reparaciones (Maquinaria)"),
    ("51451001", "51451001 — Gasto Mantenimiento Instalaciones / Ferretería"),
    ("51359501", "51359501 — Gasto de Servicios Generales / Técnicos"),
    ("51355001", "51355001 — Gasto Transporte, Fletes y Acarreos"),
    ("51352001", "51352001 — Gasto Software, Licencias y Tecnología"),
    ("51353501", "51353501 — Gasto Telecomunicaciones / Internet"),
    ("51103501", "51103501 — Gasto Honorarios y Asesoría Técnica"),
    ("51201001", "51201001 — Gasto Arrendamientos"),
    ("51302501", "51302501 — Gasto Seguros y Pólizas"),
    ("51550501", "51550501 — Gasto Viajes y Hospedaje"),
    ("51952501", "51952501 — Gasto Elementos de Aseo y Cafetería"),
    ("51953001", "51953001 — Gasto Útiles, Papelería y Fotocopias"),
    ("51953501", "51953501 — Gasto Combustibles y Lubricantes"),
    ("53950501", "53950501 — Gastos No Deducibles"),
]


COMPROBANTES_SIIGO_OFICIAL = [
    "1 - Ajustes contables", "2 - Depreciación", "3 - Costeo", "4 - Diferidos",
    "5 - Legalización de viaticos", "6 - Legalización de Caja menores",
    "7 - Obligaciones financieras", "8 - Nómina", "998 - Cierre año",
    "999 - Saldos iniciales", "992 - Comprobante de nómina",
    "993 - Comprobante de nómina provisión y seguridad social",
    "994 - Comprobante liquidación de contrato", "995 - Comprobante liquidación de primas",
    "996 - Comprobante liquidación de cesantías", "997 - Comprobante desembolso nómina",
    "9 - Recibo de Caja", "10 - Factura de Compra", "11 - Comprobante de Egreso",
    "12 - Factura de Venta", "13 - Nota Credito", "14 - Nota de Contabilidad",
    "15 - Documento soporte electronico", "777 - Ajustes contables de cartera",
    "9901 - Traslado de dinero", "16 - FACTURAS DE COMPRA (2)", "17 - NOTA CREDITO DE COMPRA"
]

IMPUESTOS_SIIGO_OFICIAL = [
    ("Ninguno", "", 0, "", "", "", ""),
    ("IVA 19%", 1, 0.19, "24080601", "24081001", "24082001", "24081002"),
    ("IVA Servicios 19%", "", 0.19, "24080601", "24081501", "24082001", "24082001"),
    ("IVA 5%", 2, 0.05, "24080602", "24081003", "24082002", "24081004"),
    ("Retefuente 11%", 3, 0.11, "13551509", "23651501", "13551510", "23651502"),
    ("Retefuente 10%", 4, 0.1, "13551507", "23652001", "13551508", "23652002"),
    ("Retefuente 6%", 5, 0.06, "13551505", "23652501", "13551506", "23652502"),
    ("Retefuente 4%", 6, 0.04, "13551503", "23652503", "13551504", "23652504"),
    ("Retefuente 3.5%", 18, 0.035, "13551513", "23654004", "13551514", "23654005"),
    ("Retefuente 2.5%", 7, 0.025, "13551501", "23654001", "13551502", "23654002"),
    ("Retefuente Combustibles 0.1%", 23, 0.001, "13551599", "23654006", "13551599", "23654006"),
    ("ReteICA 11.04", 8, 0.01104, "13551801", "23680501", "13551802", "23680502"),
    ("ReteICA 13.8", 9, 0.0138, "13551803", "23680503", "13551804", "23680504"),
    ("ReteICA 9.66", 10, 0.00966, "13551805", "23680505", "13551806", "23680506"),
    ("ReteICA 8", 11, 0.008, "13551807", "23680507", "13551808", "23680508"),
    ("ReteICA 7", 12, 0.007, "13551809", "23680509", "13551810", "23680510"),
    ("ReteICA 6.9", 13, 0.0069, "13551811", "23680511", "13551812", "23680512"),
    ("ReteICA 4.14", 14, 0.00414, "13551813", "23680513", "13551814", "23680514"),
    ("ReteIVA 15%", 15, 0.15, "13551701", "23670101", "13551702", "23670102"),
    ("Impoconsumo 8%", 16, 0.08, "24950101", "24950103", "24950102", "24950104"),
    ("Impoconsumo por valor", 17, 0, "246401", "246403", "246402", "246404"),
    ("Retefuente 7%", 19, 0.07, "13551511", "23653502", "13551512", "23653503"),
    ("Retefuente 2%", 20, 0.02, "13551515", "23657001", "13551516", "23657002"),
    ("Retefuente 1%", 21, 0.01, "13551517", "23652505", "13551518", "23652506"),
    ("IVA 0%", 22, 0, "24080601", "24081001", "24082001", "24081002"),
    ("IVA Importación 19%", "", 0.19, "24080601", "240835", "24082001", "24081002"),
]

# Cache ligero en memoria acotado (evita fugas de RAM)
_PDF_PNG_LRU = OrderedDict()


# ==============================================================================
# UTILIDADES DE MEMORIA, DISCO Y ALMACENAMIENTO AISLADO POR EMPRESA
# ==============================================================================
def obtener_uso_ram_mb():
    try:
        with open("/proc/self/status", "r", encoding="utf-8") as f_st:
            for line in f_st:
                if line.startswith("VmRSS:"):
                    return round(int(line.split()[1]) / 1024.0, 1)
    except Exception:
        pass
    return 120.0


def forzar_liberacion_ram():
    while len(_PDF_PNG_LRU) > 3:
        _PDF_PNG_LRU.popitem(last=False)
    gc.collect()


def nit_limpio(nit_str):
    return re.sub(r"\D", "", str(nit_str or "").split("-")[0]) or "empresa"


def get_empresa_dir(empresa_dict):
    d = os.path.join(DATA_DIR, nit_limpio(empresa_dict.get("nit", "9013464125")))
    os.makedirs(d, exist_ok=True)
    return d


class DiskBackedPDFStore:
    """Almacena PDFs directamente en disco por empresa para mantener la RAM libre (<200 MB)."""

    def __init__(self, base_dir):
        self.base_dir = base_dir
        os.makedirs(self.base_dir, exist_ok=True)

    def _safe_path(self, filename):
        base = os.path.basename(str(filename or "doc.pdf")).replace("/", "_").replace("\\", "_")
        return os.path.join(self.base_dir, base)

    def put(self, filename, data_bytes):
        if not data_bytes:
            return
        with open(self._safe_path(filename), "wb") as f:
            f.write(data_bytes)

    def get(self, filename):
        p = self._safe_path(filename)
        if os.path.exists(p):
            with open(p, "rb") as f:
                return f.read()
        return None

    def list_files(self):
        if not os.path.exists(self.base_dir):
            return []
        return sorted([f for f in os.listdir(self.base_dir) if f.lower().endswith(".pdf")])

    def count(self):
        return len(self.list_files())

    def clear(self):
        if os.path.exists(self.base_dir):
            shutil.rmtree(self.base_dir, ignore_errors=True)
        os.makedirs(self.base_dir, exist_ok=True)


def liberar_memoria_cambio_empresa():
    """Limpia el estado de la empresa anterior en RAM sin errores al cambiar de empresa."""
    keys_limpiar = [
        "df_procesado", "excel_nombre", "paquetes_importacion",
        "asientos_triangulacion_por_factura", "facturas_no_contabilizar",
        "_ultimo_guardado_manual", "_cached_respaldo_bytes",
        "_siigo_cache_sig", "_siigo_3hojas_bytes", "_siigo_preview_matriz",
        "_siigo_preview_interfaz", "_siigo_preview_params",
        "factura_seleccionada_auditoria", "_h1_editor_ver",
        "_ultimo_excel_sig", "_ultimo_pdfs_sig"
    ]
    for k in list(st.session_state.keys()):
        if k in keys_limpiar or k.startswith(("paquete_listo_", "asiento_fijo_pq_", "enviar_gp_", "enviar_h2_", "enviar_nd_")):
            st.session_state.pop(k, None)
    _PDF_PNG_LRU.clear()
    gc.collect()


# ==============================================================================
# GESTION DE EMPRESAS Y MODULOS CPA
# ==============================================================================
EMPRESAS_BASE = [
    {
        "nombre": "INDUMAQ ER SAS",
        "nit": "901.346.412-5",
        "actividad": "Comercio y Reparación de Maquinaria / Importaciones",
        "regimen": "Responsable de IVA (O-48)",
        "es_gran_contribuyente": False,
        "es_autorretenedor": False,
        "estado": "ACTIVA",
        "badge": "badge-active",
    }
]


def cargar_empresas_registradas():
    emps = list(EMPRESAS_BASE)
    vistos = {nit_limpio(e["nit"]) for e in emps}
    if os.path.exists(PATH_EMPRESAS_JSON):
        try:
            with open(PATH_EMPRESAS_JSON, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                for item in data:
                    nc = nit_limpio(item.get("nit", ""))
                    if nc and nc not in vistos:
                        vistos.add(nc)
                        emps.append(item)
        except Exception:
            pass
    return emps


def guardar_nueva_empresa(nueva_emp):
    emps = cargar_empresas_registradas()
    nc_new = nit_limpio(nueva_emp.get("nit", ""))
    emps = [e for e in emps if nit_limpio(e.get("nit", "")) != nc_new]
    emps.append(nueva_emp)
    with open(PATH_EMPRESAS_JSON, "w", encoding="utf-8") as f:
        json.dump(emps, f, ensure_ascii=False, indent=2)


def cargar_modulos_cpa():
    base = [
        {
            "id": "compras",
            "titulo": "🛒 Compras, Importaciones y Gastos DIAN",
            "desc": "Sube Excel/Token DIAN y PDFs (o solo PDFs), desbloquea facturas en ZIP, edita en Auditoría, cruza Triangulaciones y descarga la Planilla Oficial Siigo de 3 hojas.",
            "estado": "ACTIVO",
            "badge": "badge-active",
        },
        {
            "id": "ventas",
            "titulo": "📈 Ventas y Facturación Emitida DIAN",
            "desc": "Control de facturación electrónica emitida, notas crédito, IVA generado y exportación de comprobantes de venta para Siigo Nube.",
            "estado": "ACTIVO",
            "badge": "badge-active",
        },
    ]
    if os.path.exists(PATH_MODULOS_CPA):
        try:
            with open(PATH_MODULOS_CPA, "r", encoding="utf-8") as f:
                extra = json.load(f)
            if isinstance(extra, list):
                base.extend(extra)
        except Exception:
            pass
    return base


def guardar_nuevo_modulo_cpa(mod_dict):
    extra = []
    if os.path.exists(PATH_MODULOS_CPA):
        try:
            with open(PATH_MODULOS_CPA, "r", encoding="utf-8") as f:
                extra = json.load(f)
        except Exception:
            extra = []
    extra.append(mod_dict)
    with open(PATH_MODULOS_CPA, "w", encoding="utf-8") as f:
        json.dump(extra, f, ensure_ascii=False, indent=2)


# ==============================================================================
# MEMORIA DE APRENDIZAJE CONTABLE Y PERSISTENCIA (.INDUMAQ / DISCO)
# ==============================================================================
def cargar_memoria_aprendizaje(empresa_dict):
    p = os.path.join(get_empresa_dir(empresa_dict), "memoria_aprendizaje.json")
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def guardar_regla_aprendizaje(empresa_dict, nit_emisor, cta_p=None, cta_cxp=None, cta_iva=None, regimen=None, asumir_imp=None):
    nc = nit_limpio(nit_emisor)
    if not nc:
        return
    mem = cargar_memoria_aprendizaje(empresa_dict)
    regla = mem.get(nc, {})
    if cta_p:
        regla["cta_p"] = str(cta_p).strip()
    if cta_cxp:
        regla["cta_cxp"] = str(cta_cxp).strip()
    if cta_iva:
        regla["cta_iva"] = str(cta_iva).strip()
    if regimen:
        regla["regimen"] = str(regimen).strip()
    if asumir_imp is not None:
        regla["asumir_imp"] = bool(asumir_imp)
    mem[nc] = regla
    p = os.path.join(get_empresa_dir(empresa_dict), "memoria_aprendizaje.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump(mem, f, ensure_ascii=False, indent=2)


def _df_to_records_safe(df):
    if df is None or not isinstance(df, pd.DataFrame):
        return []
    return json.loads(df.to_json(orient="records", date_format="iso"))


def guardar_estado_en_disco(empresa_dict):
    df_p = st.session_state.get("df_procesado")
    if df_p is None or not isinstance(df_p, pd.DataFrame) or df_p.empty:
        return False
    try:
        emp_dir = get_empresa_dir(empresa_dict)
        asientos_ser = {
            k: _df_to_records_safe(v)
            for k, v in st.session_state.get("asientos_triangulacion_por_factura", {}).items()
            if isinstance(v, pd.DataFrame) and not v.empty
        }
        pqs_ser = {}
        for pk, pv in st.session_state.get("paquetes_importacion", {}).items():
            pqs_ser[str(pk)] = {
                "agente_fac": pv.get("agente_fac", ""),
                "terceros_facs": list(pv.get("terceros_facs", [])),
                "modo": pv.get("modo", "triangulacion"),
                "validado": bool(st.session_state.get(f"paquete_listo_{pk}", pv.get("validado", False))),
                "notas_nd_solo_nota": list(pv.get("notas_nd_solo_nota", [])),
                "recordatorios_pago": dict(pv.get("recordatorios_pago", {})),
                "usuario_limpio_terc": bool(pv.get("usuario_limpio_terc", False)),
                "auto_scan_done": bool(pv.get("auto_scan_done", False)),
            }
        payload = {
            "fecha_guardado": datetime.datetime.now().strftime("%d/%m/%Y %I:%M:%S %p"),
            "excel_nombre": st.session_state.get("excel_nombre", "Lote_DIAN.xlsx"),
            "df_procesado": _df_to_records_safe(df_p),
            "facturas_no_contabilizar": list(st.session_state.get("facturas_no_contabilizar", set())),
            "asientos_triangulacion": asientos_ser,
            "paquetes_importacion": pqs_ser,
        }
        with open(os.path.join(emp_dir, "estado_contable.json"), "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        st.session_state["_ultimo_guardado_manual"] = payload["fecha_guardado"]
        return True
    except Exception:
        return False


def cargar_estado_desde_disco(empresa_dict):
    p = os.path.join(get_empresa_dir(empresa_dict), "estado_contable.json")
    if not os.path.exists(p):
        return False
    try:
        with open(p, "r", encoding="utf-8") as f:
            payload = json.load(f)
        df_loaded = pd.DataFrame(payload.get("df_procesado", []))
        if df_loaded.empty:
            return False
        st.session_state["df_procesado"] = normalizar_df_procesado(df_loaded)
        st.session_state["excel_nombre"] = payload.get("excel_nombre", "Lote_DIAN.xlsx")
        st.session_state["_ultimo_guardado_manual"] = payload.get("fecha_guardado", "")
        st.session_state["facturas_no_contabilizar"] = set(payload.get("facturas_no_contabilizar", []))
        st.session_state["asientos_triangulacion_por_factura"] = {
            k: pd.DataFrame(v) for k, v in payload.get("asientos_triangulacion", {}).items() if v
        }
        pqs = {}
        for pk_s, pv in payload.get("paquetes_importacion", {}).items():
            pk_i = int(pk_s) if str(pk_s).isdigit() else pk_s
            pqs[pk_i] = pv
            st.session_state[f"paquete_listo_{pk_i}"] = bool(pv.get("validado", False))
        st.session_state["paquetes_importacion"] = pqs
        return True
    except Exception:
        return False


def generar_respaldo_indumaq_bytes(empresa_dict):
    guardar_estado_en_disco(empresa_dict)
    emp_dir = get_empresa_dir(empresa_dict)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for fn in ["estado_contable.json", "memoria_aprendizaje.json"]:
            fp = os.path.join(emp_dir, fn)
            if os.path.exists(fp):
                zf.write(fp, arcname=fn)
    buf.seek(0)
    return buf.getvalue()


def restaurar_respaldo_indumaq(empresa_dict, uploaded_file):
    try:
        emp_dir = get_empresa_dir(empresa_dict)
        with zipfile.ZipFile(io.BytesIO(uploaded_file.getvalue()), "r") as zf:
            for name in zf.namelist():
                if name in ("estado_contable.json", "memoria_aprendizaje.json"):
                    with open(os.path.join(emp_dir, name), "wb") as f_out:
                        f_out.write(zf.read(name))
        return cargar_estado_desde_disco(empresa_dict)
    except Exception:
        return False


# ==============================================================================
# MOTOR CONTABLE, FISCAL Y DE DESBLOQUEO / ESCANEO DE PDFs DIAN
# ==============================================================================
def normalizar_fecha_dian(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return datetime.date.today().strftime("%d/%m/%Y")
    s = str(val).strip()
    if re.match(r"^\d{2}/\d{2}/\d{4}$", s):
        return s
    try:
        dt = pd.to_datetime(s, dayfirst=True, errors="coerce")
        if pd.notna(dt):
            return dt.strftime("%d/%m/%Y")
    except Exception:
        pass
    return s[:10]


def escanear_regimen_texto_pdf(texto, nit_emisor=None):
    nc = nit_limpio(nit_emisor)
    if nc in REGIMENES_EMISORES_CONOCIDOS:
        return REGIMENES_EMISORES_CONOCIDOS[nc]
    t = str(texto or "").upper()
    has_13 = ("O-13" in t) or ("GRAN CONTRIBUYENTE" in t and "NO SOMOS GRANDES" not in t and "NO GRAN CONTRIBUYENTE" not in t)
    has_15 = ("O-15" in t) or ("AUTORRETENEDOR" in t and "NO SOMOS AUTORRETENEDORES" not in t and "NO AUTORRETENEDOR" not in t)
    has_47 = ("O-47" in t) or ("REGIMEN SIMPLE" in t) or ("RÉGIMEN SIMPLE" in t)
    if has_13 and has_15:
        return "O-13;O-15"
    if has_15:
        return "O-15"
    if has_13:
        return "O-13"
    if has_47:
        return "O-47"
    return "O-48"


def generar_claves_pdf_colombia(nit_receptor="", nit_emisor="", clave_extra="", nits_emisores=None):
    """Genera las variantes más comunes de contraseñas usadas en PDFs DIAN/Colombia (NIT receptor, NIT emisor, formatos con guion/puntos)."""
    claves = []
    if clave_extra and str(clave_extra).strip():
        claves.append(str(clave_extra).strip())
    claves.append("")

    def _variantes_nit(raw_n):
        res = []
        s_raw = str(raw_n or "").strip()
        if s_raw:
            res.append(s_raw)
        nc = nit_limpio(s_raw)
        if nc and len(nc) >= 7:
            res.append(nc)
            if len(nc) > 9:
                base9 = nc[:9]
                dv = nc[9:]
                res.extend([base9, f"{base9}-{dv}"])
                if len(base9) == 9:
                    res.extend([f"{base9[:3]}.{base9[3:6]}.{base9[6:]}", f"{base9[:3]}.{base9[3:6]}.{base9[6:]}-{dv}"])
            elif len(nc) == 9:
                res.append(f"{nc[:3]}.{nc[3:6]}.{nc[6:]}")
                # Calcular dígito de verificación DIAN (módulo 11)
                pesos = [41, 37, 29, 23, 19, 17, 13, 7, 3]
                try:
                    suma = sum(int(nc[i]) * pesos[i] for i in range(9))
                    r = suma % 11
                    dv = r if r <= 1 else (11 - r)
                    res.extend([f"{nc}{dv}", f"{nc}-{dv}", f"{nc[:3]}.{nc[3:6]}.{nc[6:]}-{dv}"])
                except Exception:
                    pass
        return res

    claves.extend(_variantes_nit(nit_receptor))
    claves.extend(["901346412", "9013464125", "901346412-5", "901.346.412-5", "901.346.412"])
    claves.extend(_variantes_nit(nit_emisor))
    for ne in (nits_emisores or []):
        claves.extend(_variantes_nit(ne))
    return list(dict.fromkeys([c for c in claves if c is not None]))


def desbloquear_pdf_bytes(pdf_bytes, nit_receptor="", clave_extra="", nits_emisores=None):
    """Desbloquea un PDF protegido usando el NIT receptor, clave manual o NITs emisores."""
    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        if not reader.is_encrypted:
            return pdf_bytes, True
        claves = generar_claves_pdf_colombia(nit_receptor=nit_receptor, clave_extra=clave_extra, nits_emisores=nits_emisores)
        desbloqueado = False
        for pwd in claves:
            try:
                res = reader.decrypt(pwd)
                if res in (1, 2) or not reader.is_encrypted:
                    desbloqueado = True
                    break
            except Exception:
                pass
        if not desbloqueado:
            return pdf_bytes, False
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        out = io.BytesIO()
        writer.write(out)
        return out.getvalue(), True
    except Exception:
        return pdf_bytes, False


def extraer_texto_pdf_bytes(pdf_bytes):
    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        return [(p.extract_text() or "") for p in reader.pages]
    except Exception:
        return []


def detectar_filas_rojas_excel(excel_bytes):
    """Identifica si una fila del Excel de la DIAN viene marcada con relleno rojo (ya registrada)."""
    rojas = set()
    try:
        wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
        ws = wb.active
        for r_idx in range(2, ws.max_row + 1):
            for c_idx in range(1, min(10, ws.max_column + 1)):
                fill = ws.cell(r_idx, c_idx).fill
                if fill and fill.fill_type == "solid":
                    rgb = str(getattr(fill.start_color, "rgb", "") or "").upper()
                    if len(rgb) >= 6:
                        hex6 = rgb[-6:]
                        try:
                            rv, gv, bv = int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16)
                            if rv > 180 and gv < 110 and bv < 110:
                                rojas.add(r_idx - 2)
                                break
                        except Exception:
                            pass
    except Exception:
        pass
    return rojas


def clasificar_factura_colombia(nit_e, nom_e, base, iva, tipo_doc, regimen, empresa_dict, memoria_dict=None):
    """Clasifica automáticamente cuentas PUC, IVA, ReteFuente y ReteICA según normativa DIAN 2026."""
    nom_up = str(nom_e or "").upper()
    nc = nit_limpio(nit_e)
    es_nc = "CRÉDITO" in str(tipo_doc or "").upper() or "CREDITO" in str(tipo_doc or "").upper()
    operacion = "Devolucion Compra" if es_nc else "Compra"
    tipo_comp = "17" if es_nc else "10"

    reg_u = str(regimen or "O-48").upper()
    if nc in REGIMENES_EMISORES_CONOCIDOS and (not regimen or "O-48" in reg_u):
        reg_u = REGIMENES_EMISORES_CONOCIDOS[nc]

    es_exento_ret = any(k in reg_u for k in ["O-15", "O-47"])
    es_gc_y_auto = ("O-13" in reg_u and "O-15" in reg_u)

    es_agente = any(k in nom_up for k in AGENTES_IMPORTACION_KEYWORDS)
    es_tercero_imp = any(k in nom_up for k in TERCEROS_IMPORTACION_KEYWORDS)
    es_aduanera = es_agente or es_tercero_imp
    es_repuesto = any(k in nom_up for k in REPUESTOS_KEYWORDS)
    es_transporte = any(k in nom_up for k in ["TRANSPORTE", "FLETE", "INLAND", "CARGA TERRESTRE", "ENVIA", "SERVIENTREGA", "TCC", "COORDINADORA"])

    rfte, rica, riva = 0.0, 0.0, 0.0
    cta_rfte, cta_rica = "", ""
    asumir_imp = False

    if es_aduanera:
        cta_p = CUENTA_IMPORTACION_TRANSITO
        cta_iva = "24081501"
        if es_agente:
            cta_c = CUENTA_CXP_AGENTE_PRINCIPAL
            cat = "Agente Importación (1465)"
        elif "DHL" in nom_up or "FEDEX" in nom_up or "UPS" in nom_up:
            cta_c = CUENTA_CXP_DHL_ACREEDORES
            cat = "Flete / Courier Importación (1465)"
        else:
            cta_c = CUENTA_CXP_AGENCIA_ADUANA
            cat = "Aduana / Puerto Importación (1465)"
        desc = f"Importación / Tránsito - {str(nom_e)[:28]}"
        if not es_exento_ret and not es_gc_y_auto:
            if base >= TOPE_SERVICIOS_4_UVT or es_agente:
                rfte, cta_rfte = round(base * 0.04, 2), "23652503"
            if base >= TOPE_SERVICIOS_4_UVT and "BUENAVENTURA" not in nom_up and "PORTUARIA" not in nom_up:
                rica, cta_rica = round(base * 0.00966, 2), "23680505"
    elif es_transporte:
        cta_p, cta_c, cta_iva = "51355001", "23359501", "24081501"
        cat = "Transporte de Carga"
        desc = f"Transporte de Carga - {str(nom_e)[:28]}"
        if not es_exento_ret and base >= TOPE_SERVICIOS_4_UVT:
            rfte, cta_rfte = round(base * 0.01, 2), "23652505"
            rica, cta_rica = round(base * 0.00414, 2), "23680513"
    elif es_repuesto:
        cta_c, cta_iva = "22050501", "24081001"
        if base >= 500000:
            cta_p = "14350101"
            cat = "Inventario Repuestos (1435)"
            desc = f"Repuestos / Maquinaria - {str(nom_e)[:28]}"
        else:
            cta_p = "61800101"
            cat = "Costo Mantenimiento (6180)"
            desc = f"Piezas mantenimiento - {str(nom_e)[:28]}"
        if not es_exento_ret and base >= TOPE_COMPRAS_27_UVT:
            rfte, cta_rfte = round(base * 0.025, 2), "23654001"
            rica, cta_rica = round(base * 0.01104, 2), "23680501"
    elif any(k in nom_up for k in ["INGENIER", "MANTENIMIENTO", "REPARACION", "MECANIC", "ELECTRON", "ELECTRIC", "TORNO", "SOLDADUR", "TECNIC", "CALIBRACION", "MONTAJE", "INSTALACION", "AUTOMATIZ", "HIDRAULIC", "NEUMATIC", "TALLER", "ACONDICION"]):
        # Según actividad económica (maquinaria/reparación/industria) -> Costo de Servicios y Mantenimiento (61800101) o Gasto Mantenimiento (51451501)
        act_u = str((empresa_dict or {}).get("actividad", "")).upper()
        es_act_maq = any(k in act_u for k in ["MAQUIN", "REPARAC", "INDUSTR", "SERVIC", "COMERCIO"])
        cta_p = "61800101" if es_act_maq else "51451501"
        cta_c, cta_iva = "23359501", "24081501"
        cat = "Costo Servicio / Mantenimiento (6180)" if es_act_maq else "Mantenimiento y Reparaciones (5145)"
        desc = f"Servicio / Mantenimiento técnico - {str(nom_e)[:26]}"
        if not es_exento_ret and not es_gc_y_auto and base >= TOPE_SERVICIOS_4_UVT:
            rfte, cta_rfte = round(base * 0.04, 2), "23652503"
            rica, cta_rica = round(base * 0.00966, 2), "23680505"
    elif any(k in nom_up for k in ["HONORARIO", "ASESOR", "CONSULTOR", "ABOGAD", "JURIDIC", "CONTAD", "AUDITOR", "REVISORIA", "ARQUITECT"]):
        cta_p, cta_c, cta_iva = "51103501", "23352501", "24081501"
        cat = "Honorarios y Asesoría (5110)"
        desc = f"Honorarios / Asesoría - {str(nom_e)[:28]}"
        if not es_exento_ret and not es_gc_y_auto:
            rfte, cta_rfte = round(base * 0.11, 2), "23651501"
            rica, cta_rica = round(base * 0.00966, 2), "23680505"
    elif any(k in nom_up for k in ["ARREND", "ALQUILER", "INMOBILIARIA", "CANON"]):
        cta_p, cta_c, cta_iva = "51201001", "23354001", "24081501"
        cat = "Arrendamientos (5120)"
        desc = f"Arrendamiento - {str(nom_e)[:28]}"
        if not es_exento_ret and not es_gc_y_auto and base >= TOPE_SERVICIOS_4_UVT:
            rfte, cta_rfte = round(base * 0.035, 2), "23654004"
            rica, cta_rica = round(base * 0.00966, 2), "23680505"
    elif any(k in nom_up for k in ["SEGURO", "ASEGURADORA", "SURA", "ALLIANZ", "MAPFRE", "LIBERTY", "BOLIVAR", "POLIZA"]):
        cta_p, cta_c, cta_iva = "51302501", "23355501", "24081501"
        cat = "Seguros y Pólizas (5130)"
        desc = f"Seguros / Póliza - {str(nom_e)[:28]}"
    elif any(k in nom_up for k in ["HOMECENTER", "SODIMAC", "FERRETERIA", "CONSTRUCTOR", "TORNILL", "HERRAMIENT"]):
        cta_p, cta_c, cta_iva = "51451001", "23359501", "24081001"
        cat = "Mantenimiento / Ferretería (5145)"
        desc = f"Mantenimiento / Ferretería - {str(nom_e)[:26]}"
        if not es_exento_ret and not es_gc_y_auto and base >= TOPE_COMPRAS_27_UVT:
            rfte, cta_rfte = round(base * 0.025, 2), "23654001"
            rica, cta_rica = round(base * 0.01104, 2), "23680501"
    elif any(k in nom_up for k in ["HOTEL", "ESTELAR", "GENOVA", "VITTAPARK"]):
        cta_p, cta_c, cta_iva = "51550501", "23359501", "24081501"
        cat = "Gasto Viaje / Hospedaje (5155)"
        desc = f"Alojamiento / Viaje - {str(nom_e)[:28]}"
        if not es_exento_ret and not es_gc_y_auto and base >= TOPE_SERVICIOS_4_UVT:
            rfte, cta_rfte = round(base * 0.035, 2), "23654004"
            rica, cta_rica = round(base * 0.00966, 2), "23680505"
    elif any(k in nom_up for k in ["SIIGO", "SOFTWARE", "MICROSOFT", "CLOUD", "SISTEMAS", "TECNOLOG", "DIGITAL"]):
        cta_p, cta_c, cta_iva = "51352001", "23359501", "24081501"
        cat = "Software y Tecnología (5135)"
        desc = f"Software / Tecnología - {str(nom_e)[:28]}"
    elif any(k in nom_up for k in ["CLARO", "MOVISTAR", "TIGO", "ETB", "TELECOM", "INTERNET", "COMUNICACION"]):
        cta_p, cta_c, cta_iva = "51353501", "23359501", "24081501"
        cat = "Telecomunicaciones (5135)"
        desc = f"Servicios Telecom - {str(nom_e)[:28]}"
    elif any(k in nom_up for k in ["COMBUSTIBLE", "TERPEL", "PRIMAX", "TEXACO", "BIOMAX", "GASOLINA", "ESTACION DE SERVICIO"]):
        cta_p, cta_c, cta_iva = "51953501", "23359501", "24081001"
        cat = "Combustibles y Lubricantes (5195)"
        desc = f"Combustible - {str(nom_e)[:28]}"
    elif any(k in nom_up for k in ["EXITO", "CARULLA", "JUMBO", "ALKOSTO", "D1", "ARA", "OLIMPICA", "RESTAURANTE", "CAFETER"]):
        cta_p, cta_c, cta_iva = "51952501", "23359501", "24081001"
        cat = "Aseo, Cafetería y Suministros (5195)"
        desc = f"Suministros / Cafetería - {str(nom_e)[:26]}"
    elif any(k in nom_up for k in ["PANAMERICANA", "LIBRERIA", "PAPELERIA"]):
        cta_p, cta_c, cta_iva = "51953001", "23359501", "24081001"
        cat = "Papelería y Útiles (5195)"
        desc = f"Papelería - {str(nom_e)[:28]}"
    elif any(k in nom_up for k in ["SERVICIO", "SOLUCION", "GESTION", "OPERADOR", "ASEO", "VIGILANCIA", "PUBLICIDAD", "DISENO", "IMPRESION", "MANTEN"]):
        cta_p, cta_c, cta_iva = "51359501", "23359501", "24081501"
        cat = "Gasto de Servicios (5135)"
        desc = f"Servicio operativo - {str(nom_e)[:28]}"
        if not es_exento_ret and not es_gc_y_auto and base >= TOPE_SERVICIOS_4_UVT:
            rfte, cta_rfte = round(base * 0.04, 2), "23652503"
            rica, cta_rica = round(base * 0.00966, 2), "23680505"
    else:
        # Clasificación por actividad económica (Costo de Ventas / Costo de Servicios / Gasto Servicios — sin mandar a Diversos 51959501)
        if base >= 500000:
            cta_p, cta_c, cta_iva = "14350101", "22050501", "24081001"
            cat = "Compra Mercancías / Repuestos (1435)"
            desc = f"Compra mercancías - {str(nom_e)[:28]}"
            if not es_exento_ret and not es_gc_y_auto and base >= TOPE_COMPRAS_27_UVT:
                rfte, cta_rfte = round(base * 0.025, 2), "23654001"
                rica, cta_rica = round(base * 0.01104, 2), "23680501"
        else:
            cta_p, cta_c, cta_iva = "51359501", "23359501", "24081501"
            cat = "Gasto de Servicios / Operativo (5135)"
            desc = f"Servicio / Operación - {str(nom_e)[:28]}"
            if not es_exento_ret and not es_gc_y_auto and base >= TOPE_SERVICIOS_4_UVT:
                rfte, cta_rfte = round(base * 0.04, 2), "23652503"
                rica, cta_rica = round(base * 0.00966, 2), "23680505"

    # Aplicar memoria de aprendizaje del proveedor si existe
    if memoria_dict and nc in memoria_dict:
        regla = memoria_dict[nc]
        cta_p = regla.get("cta_p", cta_p)
        cta_c = regla.get("cta_cxp", cta_c)
        cta_iva = regla.get("cta_iva", cta_iva)
        if regla.get("regimen"):
            reg_u = regla["regimen"]
        if "asumir_imp" in regla:
            asumir_imp = bool(regla["asumir_imp"])

    return {
        "Tipo Comp": tipo_comp,
        "Operacion": operacion,
        "Cta Principal": cta_p,
        "Cta Contrapartida": cta_c,
        "Cuenta Pasivo Especifica": cta_c,
        "Cta IVA": cta_iva,
        "Cta IVA 5%": "24081003",
        "Cta IVA Importación": CUENTA_IVA_IMPORTACION,
        "Cta ReteFuente": cta_rfte,
        "Cta ReteICA": cta_rica,
        "ReteFuente": rfte,
        "ReteICA": rica,
        "ReteIVA": riva,
        "Régimen Fiscal Emisor": reg_u,
        "Categoría": cat,
        "Descripcion": desc,
        "Es Aduanera": es_aduanera,
        "Es Agente Importación": es_agente,
        "Impuestos Asumidos": asumir_imp,
    }


def normalizar_df_procesado(df):
    if df is None or not isinstance(df, pd.DataFrame):
        return pd.DataFrame()
    df = df.copy()
    defaults = {
        "Contabilizar": True,
        "No Contabilizar": False,
        "Aprobada Hoja 2": False,
        "Ya Registrada": False,
        "Editada Manualmente": False,
        "Impuestos Asumidos": False,
        "Es Aduanera": False,
        "Es Agente Importación": False,
        "Tipo Comp": "10",
        "Consecutivo": 680,
        "Prefijo": "",
        "Folio": "",
        "Factura": "",
        "Fecha": datetime.date.today().strftime("%d/%m/%Y"),
        "Proveedor": "Proveedor",
        "NIT Emisor": "",
        "Régimen Fiscal Emisor": "O-48",
        "Operacion": "Compra",
        "Descripcion": "",
        "Categoría": "Compras",
        "Cta Principal": "14650501",
        "Cta Contrapartida": "22050501",
        "Cuenta Pasivo Especifica": "22050501",
        "Cta IVA": "24081001",
        "Cta IVA 5%": "24081003",
        "Cta IVA Importación": "240835",
        "Cta ReteFuente": "",
        "Cta ReteICA": "",
        "Base": 0.0,
        "IVA": 0.0,
        "IVA 5%": 0.0,
        "INC / Otros Impuestos": 0.0,
        "IVA Importación": 0.0,
        "Gastos No Deducibles": 0.0,
        "Cta No Deducible": "53950501",
        "Cuentas Adicionales JSON": "[]",
        "ReteFuente": 0.0,
        "ReteICA": 0.0,
        "ReteIVA": 0.0,
        "Total": 0.0,
        "Neto a Pagar": 0.0,
        "CUFE": "",
        "Soporte PDF Renombrado": "",
    }
    for col, val in defaults.items():
        if col not in df.columns:
            df[col] = val

    for bcol in ["Contabilizar", "No Contabilizar", "Aprobada Hoja 2", "Ya Registrada", "Editada Manualmente", "Impuestos Asumidos", "Es Aduanera", "Es Agente Importación"]:
        df[bcol] = df[bcol].fillna(defaults[bcol]).astype(bool)

    for ncol in ["Base", "IVA", "IVA 5%", "INC / Otros Impuestos", "IVA Importación", "Gastos No Deducibles", "ReteFuente", "ReteICA", "ReteIVA", "Total", "Neto a Pagar"]:
        df[ncol] = pd.to_numeric(df[ncol], errors="coerce").fillna(0.0).round(2)

    df["Consecutivo"] = pd.to_numeric(df["Consecutivo"], errors="coerce").fillna(680).astype(int)
    df["Tipo Comp"] = df["Tipo Comp"].fillna("10").astype(str).str.strip()
    df["Comprobante Siigo"] = df.apply(lambda r: f"Comp {r['Tipo Comp']}-{r['Consecutivo']}", axis=1)
    df["Contabilizar"] = ~df["No Contabilizar"]
    return df


def obtener_asiento_contable_hoja2(fac_sel):
    """Genera el asiento contable de partida doble exacto de una factura."""
    filas = []
    es_nc = "Devolucion" in str(fac_sel.get("Operacion", ""))
    asume_ret = bool(fac_sel.get("Impuestos Asumidos", False))
    nit_s = str(fac_sel.get("NIT Emisor", "")).strip()
    prov_s = str(fac_sel.get("Proveedor", ""))[:26]
    fac_s = str(fac_sel.get("Factura", "")).strip()

    cta_p = str(fac_sel.get("Cta Principal") or "14650501").strip()
    cta_c = str(fac_sel.get("Cuenta Pasivo Especifica") or fac_sel.get("Cta Contrapartida") or "22050501").strip()
    cta_iva = str(fac_sel.get("Cta IVA") or "24081001").strip()
    cta_iva_5 = str(fac_sel.get("Cta IVA 5%") or "24081003").strip()
    cta_iva_imp = str(fac_sel.get("Cta IVA Importación") or "240835").strip()
    cta_rf = str(fac_sel.get("Cta ReteFuente") or "23652503").strip()
    cta_ri = str(fac_sel.get("Cta ReteICA") or "23680505").strip()

    base = round(float(fac_sel.get("Base", 0.0) or 0.0), 2)
    inc = round(float(fac_sel.get("INC / Otros Impuestos", 0.0) or 0.0), 2)
    iva_tot = round(float(fac_sel.get("IVA", 0.0) or 0.0), 2)
    iva_5 = round(float(fac_sel.get("IVA 5%", 0.0) or 0.0), 2)
    iva_19 = round(max(0.0, iva_tot - iva_5), 2) if iva_5 > 0 else iva_tot
    iva_imp = round(float(fac_sel.get("IVA Importación", 0.0) or 0.0), 2)
    rfte = round(float(fac_sel.get("ReteFuente", 0.0) or 0.0), 2)
    rica = round(float(fac_sel.get("ReteICA", 0.0) or 0.0), 2)
    riva = round(float(fac_sel.get("ReteIVA", 0.0) or 0.0), 2)

    # 1. Base Principal
    filas.append({
        "Código Cuenta": cta_p,
        "Descripción de la Cuenta": f"{fac_sel.get('Categoría', 'Costo/Gasto')} - {prov_s}",
        "Tercero / NIT": nit_s,
        "Débito ($)": 0.0 if es_nc else round(base + inc, 2),
        "Crédito ($)": round(base + inc, 2) if es_nc else 0.0,
    })

    # 2. IVA 19% / IVA 5% / IVA Importacion
    if iva_19 > 0:
        filas.append({
            "Código Cuenta": cta_iva,
            "Descripción de la Cuenta": f"IVA Descontable 19% (Base: ${base:,.0f})",
            "Tercero / NIT": nit_s,
            "Débito ($)": 0.0 if es_nc else iva_19,
            "Crédito ($)": iva_19 if es_nc else 0.0,
        })
    if iva_5 > 0:
        filas.append({
            "Código Cuenta": cta_iva_5,
            "Descripción de la Cuenta": f"IVA Descontable 5%",
            "Tercero / NIT": nit_s,
            "Débito ($)": 0.0 if es_nc else iva_5,
            "Crédito ($)": iva_5 if es_nc else 0.0,
        })
    if iva_imp > 0:
        filas.append({
            "Código Cuenta": cta_iva_imp,
            "Descripción de la Cuenta": f"IVA de Importación (Cta {cta_iva_imp}) Fac {fac_s}",
            "Tercero / NIT": nit_s,
            "Débito ($)": 0.0 if es_nc else iva_imp,
            "Crédito ($)": iva_imp if es_nc else 0.0,
        })

    gasto_nd = round(float(fac_sel.get("Gastos No Deducibles", 0.0) or 0.0), 2)
    cta_nd = str(fac_sel.get("Cta No Deducible") or CUENTA_NO_DEDUCIBLE).strip()
    if gasto_nd > 0:
        filas.append({
            "Código Cuenta": cta_nd,
            "Descripción de la Cuenta": f"Gastos No Deducibles Fac {fac_s}",
            "Tercero / NIT": nit_s,
            "Débito ($)": 0.0 if es_nc else gasto_nd,
            "Crédito ($)": gasto_nd if es_nc else 0.0,
        })

    sum_ctas_extra = 0.0
    try:
        ctas_extra = json.loads(str(fac_sel.get("Cuentas Adicionales JSON") or "[]"))
    except Exception:
        ctas_extra = []
    if isinstance(ctas_extra, list):
        for ce in ctas_extra:
            val_ce = round(float(ce.get("valor", 0.0) or 0.0), 2)
            cta_ce = str(ce.get("cuenta", "") or "").strip()
            desc_ce = str(ce.get("descripcion", "") or f"Concepto Adicional Fac {fac_s}").strip()
            if val_ce > 0 and cta_ce:
                filas.append({
                    "Código Cuenta": cta_ce,
                    "Descripción de la Cuenta": desc_ce,
                    "Tercero / NIT": nit_s,
                    "Débito ($)": 0.0 if es_nc else val_ce,
                    "Crédito ($)": val_ce if es_nc else 0.0,
                })
                sum_ctas_extra += val_ce

    # 3. Retenciones Asumidas vs Ordinarias
    tot_ret = round(rfte + rica, 2)
    if asume_ret and tot_ret > 0:
        filas.append({
            "Código Cuenta": CUENTA_RETENCION_ASUMIDA,
            "Descripción de la Cuenta": f"Retenciones Asumidas Fac {fac_s}",
            "Tercero / NIT": nit_s,
            "Débito ($)": 0.0 if es_nc else tot_ret,
            "Crédito ($)": tot_ret if es_nc else 0.0,
        })

    if rfte > 0:
        _rf_pct = TASA_POR_CTA_RFTE.get(cta_rf, ("", 0.0))[1] * 100
        _rf_tag = f" ({_rf_pct:g}%)" if _rf_pct > 0 else ""
        filas.append({
            "Código Cuenta": cta_rf or "23652503",
            "Descripción de la Cuenta": f"ReteFuente{_rf_tag} Fac {fac_s}",
            "Tercero / NIT": nit_s,
            "Débito ($)": rfte if es_nc else 0.0,
            "Crédito ($)": 0.0 if es_nc else rfte,
        })
    if rica > 0:
        _ri_mil = TASA_POR_CTA_RICA.get(cta_ri, ("", 0.0))[1] * 1000
        _ri_tag = f" ({_ri_mil:g}‰)" if _ri_mil > 0 else ""
        filas.append({
            "Código Cuenta": cta_ri or "23680505",
            "Descripción de la Cuenta": f"ReteICA{_ri_tag} Fac {fac_s}",
            "Tercero / NIT": nit_s,
            "Débito ($)": rica if es_nc else 0.0,
            "Crédito ($)": 0.0 if es_nc else rica,
        })
    if riva > 0:
        filas.append({
            "Código Cuenta": "23670101",
            "Descripción de la Cuenta": f"ReteIVA Practicado 15% Fac {fac_s}",
            "Tercero / NIT": nit_s,
            "Débito ($)": riva if es_nc else 0.0,
            "Crédito ($)": 0.0 if es_nc else riva,
        })

    # 4. Cuenta por Pagar
    if asume_ret:
        saldo_cxp = round(base + inc + iva_19 + iva_5 + iva_imp + gasto_nd + sum_ctas_extra - riva, 2)
    else:
        saldo_cxp = round(base + inc + iva_19 + iva_5 + iva_imp + gasto_nd + sum_ctas_extra - rfte - rica - riva, 2)

    filas.append({
        "Código Cuenta": cta_c,
        "Descripción de la Cuenta": f"CxP Proveedor / Agente - Fac {fac_s}",
        "Tercero / NIT": nit_s,
        "Débito ($)": saldo_cxp if es_nc else 0.0,
        "Crédito ($)": 0.0 if es_nc else saldo_cxp,
    })
    return pd.DataFrame(filas)


def redactar_dictamen_contable(fac_row, es_triang=False):
    prov = str(fac_row.get("Proveedor", "Proveedor")).strip()
    nit = str(fac_row.get("NIT Emisor", "")).strip()
    fac = str(fac_row.get("Factura", "")).strip()
    comp = str(fac_row.get("Comprobante Siigo", "")).strip()
    fecha = str(fac_row.get("Fecha", "")).strip()
    reg = str(fac_row.get("Régimen Fiscal Emisor", "O-48")).strip()
    cta_p = str(fac_row.get("Cta Principal", "14650501")).strip()
    cta_c = str(fac_row.get("Cuenta Pasivo Especifica") or fac_row.get("Cta Contrapartida") or "22050501").strip()
    base = float(fac_row.get("Base", 0.0) or 0.0)
    iva = float(fac_row.get("IVA", 0.0) or 0.0)
    rfte = float(fac_row.get("ReteFuente", 0.0) or 0.0)
    rica = float(fac_row.get("ReteICA", 0.0) or 0.0)
    tot = float(fac_row.get("Total", 0.0) or 0.0)
    asume = bool(fac_row.get("Impuestos Asumidos", False))
    uvts = round(base / UVT_2026, 1) if base > 0 else 0.0

    if "O-15" in reg or "O-13" in reg:
        txt_r = f"Emisor **{reg} (Autorretenedor / Gran Contribuyente)**: no se practican retenciones."
    elif rfte > 0 or rica > 0:
        if asume:
            txt_r = f"Emisor **{reg}** ({uvts} UVT): ReteFuente **${rfte:,.0f}** y ReteICA **${rica:,.0f}** bajo modalidad **Impuestos Asumidos (Cta 53152001)**."
        else:
            txt_r = f"Emisor **{reg}** ({uvts} UVT): se descuentan **${rfte:,.0f}** de ReteFuente y **${rica:,.0f}** de ReteICA."
    else:
        txt_r = f"Emisor **{reg}** ({uvts} UVT): sin retenciones aplicables según tope o concepto."

    if es_triang:
        txt_c = "🔀 **Triangulación Aduanera Aprobada:** Cancela los pasivos de los terceros vinculados y traslada la obligación consolidada al Agente."
    else:
        txt_c = f"📌 **Causación Propia:** Base **${base:,.0f}** en `{cta_p}`" + (f" + IVA **${iva:,.0f}**" if iva > 0 else "") + f" contra pasivo `{cta_c}`."
    return f"**{comp} | Fac {fac} — {prov} (NIT {nit}, {fecha})** · Total **${tot:,.2f}**. {txt_c} {txt_r}"


def _parse_monto_col(txt):
    """Convierte montos en formato colombiano ($ 1.084.295,66) o internacional (1,084,295.66) a float."""
    s = re.sub(r"[^0-9.,]", "", str(txt or "").strip())
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts[-1]) == 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "." in s:
        parts = s.split(".")
        if len(parts[-1]) == 3 and len(parts) >= 2:
            s = s.replace(".", "")
    try:
        return round(float(s), 2)
    except Exception:
        return 0.0


def extraer_conceptos_sin_iva_pdf(pdf_bytes):
    """
    Lee el PDF oficial DIAN de la factura del Agente de Importación y extrae los renglones
    de la tabla de 'Detalles de Productos' que NO tienen IVA (conceptos reembolsables de
    terceros como Almacenaje, Agenciamiento Aduanero, Gastos Destino, Fletes, Impuestos, etc.).
    """
    if not pdf_bytes:
        return []
    paginas = extraer_texto_pdf_bytes(pdf_bytes)
    texto = "\n".join(paginas)
    if not texto.strip():
        return []

    # Ubicar la sección de detalles de productos/servicios si existe
    m_ini = re.search(r"(?:Detalles\s+de\s+Productos|Descripci[oó]n\s+U/M|Nro\.?\s+C[oó]digo\s+Descripci[oó]n)", texto, re.IGNORECASE)
    bloque = texto[m_ini.start():] if m_ini else texto
    m_fin = re.search(r"(?:Notas\s+Finales|Datos\s+Totales|Totales\s+de\s+la\s+Factura|Subtotal\s*[:\$]|Valor\s+Total\s+Operaci)", bloque, re.IGNORECASE)
    if m_fin:
        bloque = bloque[:m_fin.start()]

    lineas_raw = [re.sub(r"\s+", " ", ln).strip() for ln in bloque.splitlines() if ln.strip()]
    # Unir líneas de continuación que no empiezan por número de ítem
    registros = []
    for ln in lineas_raw:
        if re.match(r"^(?:Nro\.?|C[oó]digo|Descripci[oó]n|IMPUESTOS|Precio\s+unitario|Detalles\s+de\s+Productos)\b", ln, re.IGNORECASE):
            continue
        if re.match(r"^\d{1,3}\s+", ln):
            registros.append(ln)
        elif registros:
            registros[-1] = registros[-1] + " " + ln

    kw_impuestos = ("IMPUESTO", "ARANCEL", "TRIBUTO", "IVA IMPORT", "DIAN", "GRAVAMEN", "DERECHOS DE ADUANA")
    conceptos_sin_iva = []
    for reg in registros:
        # Extraer todos los montos monetarios (con 2 decimales) de la línea
        montos_str = re.findall(r"\$?\s*\d{1,3}(?:[.,]\d{3})*[.,]\d{2}", reg)
        if not montos_str:
            continue
        montos = [_parse_monto_col(m) for m in montos_str]
        # Detectar si tiene IVA > 0 (ej. 19.00, 19,00, 5.00, 19%, 5% o tasa seguida de monto IVA)
        tiene_iva = bool(re.search(r"(?:\b19[.,]00\b|\b5[.,]00\b|\b19\s*%|\b5\s*%)", reg))
        # El valor principal suele ser el precio unitario / precio de venta (mayor monto > 0, evitando cantidad 1,00)
        candidatos_val = [v for v in montos if v > 100.0]
        if not candidatos_val:
            continue
        valor_item = candidatos_val[-1]
        # Verificar heurística adicional: si existe un monto igual a ~19% o ~5% de valor_item en la misma fila, tiene IVA
        if not tiene_iva:
            for v in montos:
                if v > 0 and (abs(v - valor_item * 0.19) <= max(5.0, valor_item * 0.005) or abs(v - valor_item * 0.05) <= max(5.0, valor_item * 0.005)):
                    tiene_iva = True
                    break
        if tiene_iva:
            continue

        # Limpiar descripción (quitar número de fila inicial y la parte numérica final)
        desc = re.sub(r"^\d{1,3}\s+", "", reg)
        desc = re.split(r"\b(?:94|EA|UND|UN|99|ZZ)\s+\d+[.,]\d{2}|\$\s*\d", desc, maxsplit=1)[0]
        desc = re.sub(r"\s+", " ", desc).strip(" -|:")
        if not desc:
            desc = "Concepto sin IVA"
        es_impuesto = any(k in desc.upper() for k in kw_impuestos)
        conceptos_sin_iva.append({
            "Concepto (Sin IVA)": desc[:70],
            "Valor ($)": valor_item,
            "Tipo": "🏛️ Impuesto / Tributo DIAN" if es_impuesto else "🤝 Posible Tercero (Reembolso)",
            "es_impuesto": es_impuesto,
        })
    return conceptos_sin_iva


def buscar_pdf_factura_en_store(pdf_store, fac_row, pdf_store_raw=None, nit_receptor="", clave_extra=""):
    """
    Localiza los bytes del PDF oficial DIAN de una factura con búsqueda inteligente en 4 niveles:
      1) Nombre exacto renombrado en disco desbloqueado.
      2) Factura completa (ej. NC30280) o Folio numérico + NIT/Proveedor (ej. nc08605026090122600030280.pdf).
      3) Prefijo de CUFE/CUDE en el nombre del archivo.
      4) Búsqueda dentro del texto extraído de los PDFs cargados (CUFE o Folio + NIT).
    Revisa tanto pdf_store (desbloqueados) como pdf_store_raw (originales, desbloqueando al vuelo).
    """
    stores = []
    if pdf_store is not None:
        stores.append((pdf_store, False))
    if pdf_store_raw is not None:
        stores.append((pdf_store_raw, True))
    if not stores:
        return None, ""

    def _leer_bytes(st_obj, es_raw, fn):
        b = st_obj.get(fn)
        if not b:
            return None
        if es_raw:
            b, _ = desbloquear_pdf_bytes(
                b,
                nit_receptor=nit_receptor,
                clave_extra=clave_extra,
                nits_emisores=[str(fac_row.get("NIT Emisor", "") or "")],
            )
        return b

    # Nivel 1: Nombre exacto
    nom_pdf = str(fac_row.get("Soporte PDF Renombrado", "") or "").strip()
    if nom_pdf:
        for st_obj, es_raw in stores:
            b = _leer_bytes(st_obj, es_raw, nom_pdf)
            if b:
                return b, nom_pdf

    fac_num = str(fac_row.get("Factura", "") or "").strip()
    folio = str(fac_row.get("Folio", "") or "").strip()
    if not folio:
        m_dig = re.search(r"(\d{3,})", fac_num)
        folio = m_dig.group(1) if m_dig else ""
    folio_sin_ceros = folio.lstrip("0") or folio
    f_clean = re.sub(r"[^a-zA-Z0-9]", "", fac_num).upper()
    nit_e = nit_limpio(fac_row.get("NIT Emisor", ""))
    nit_9 = nit_e[:9] if len(nit_e) >= 9 else nit_e
    prov_pal = re.sub(r"[^A-Z0-9]", "", str(fac_row.get("Proveedor", "")).upper().split()[0]) if str(fac_row.get("Proveedor", "")).strip() else ""
    cufe = re.sub(r"[^a-zA-Z0-9]", "", str(fac_row.get("CUFE", "") or "")).upper()

    # Nivel 2 y 3: Coincidencia por nombre de archivo
    for st_obj, es_raw in stores:
        archivos = st_obj.list_files()
        # 2a) Factura completa (ej. FTGI357, NC30280)
        if f_clean and len(f_clean) >= 4:
            for cand_fn in archivos:
                c_up = re.sub(r"[^a-zA-Z0-9]", "", cand_fn).upper()
                if f_clean in c_up:
                    return _leer_bytes(st_obj, es_raw, cand_fn), cand_fn
        # 2b) Formato DIAN estándar (ej. nc08605026090122600030280.pdf -> contiene NIT y Folio)
        if folio_sin_ceros and len(folio_sin_ceros) >= 3:
            for cand_fn in archivos:
                c_up = re.sub(r"[^a-zA-Z0-9]", "", cand_fn).upper()
                if folio_sin_ceros in c_up and ((nit_9 and nit_9 in c_up) or (prov_pal and len(prov_pal) >= 3 and prov_pal in c_up)):
                    return _leer_bytes(st_obj, es_raw, cand_fn), cand_fn
        # 2c) CUFE en nombre
        if cufe and len(cufe) >= 16:
            cufe16 = cufe[:16]
            for cand_fn in archivos:
                if cufe16 in re.sub(r"[^a-zA-Z0-9]", "", cand_fn).upper():
                    return _leer_bytes(st_obj, es_raw, cand_fn), cand_fn

    # Nivel 4: Escaneo del texto interno de los PDFs (cacheado en session_state para velocidad)
    txt_cache = st.session_state.setdefault("_pdf_txt_search_cache", {})
    for st_obj, es_raw in stores:
        for cand_fn in st_obj.list_files():
            cache_k = f"{'raw' if es_raw else 'un'}:{cand_fn}"
            if cache_k not in txt_cache:
                b_tmp = _leer_bytes(st_obj, es_raw, cand_fn)
                txts = extraer_texto_pdf_bytes(b_tmp) if b_tmp else []
                txt_cache[cache_k] = re.sub(r"\s+", "", " ".join(txts)).upper()[:12000]
            t_flat = txt_cache[cache_k]
            if not t_flat:
                continue
            if cufe and len(cufe) >= 20 and cufe[:20] in t_flat:
                return _leer_bytes(st_obj, es_raw, cand_fn), cand_fn
            if f_clean and len(f_clean) >= 4 and f_clean in t_flat and (not nit_9 or nit_9 in t_flat):
                return _leer_bytes(st_obj, es_raw, cand_fn), cand_fn
            if folio_sin_ceros and len(folio_sin_ceros) >= 4 and folio_sin_ceros in t_flat and nit_9 and nit_9 in t_flat:
                return _leer_bytes(st_obj, es_raw, cand_fn), cand_fn

    return None, ""


def _fecha_valida_triangulacion(f_ag_dt, fecha_cand_str, max_dias_despues=5):
    """
    Valida la regla de triangulación: la factura del tercero debe ser ANTERIOR a la fecha
    de la factura del agente, o máximo hasta `max_dias_despues` (5) días DESPUÉS.
    Retorna (es_valida, delta_dias_con_signo).
    """
    if pd.isna(f_ag_dt):
        return True, 0
    f_r = pd.to_datetime(fecha_cand_str, dayfirst=True, errors="coerce")
    if pd.isna(f_r):
        return True, 0
    delta = int((f_r - f_ag_dt).days)
    return (delta <= max_dias_despues), delta


def sugerir_terceros_triangulacion(ag_row, df_cands, conceptos_sin_iva):
    """
    Cruza los conceptos SIN IVA detectados en el PDF del Agente contra las demás facturas
    del lote (por coincidencia exacta o cercana de Total/Base/Neto, o por palabras clave logísticas).
    Retorna (lista_facturas_sugeridas, df_detalle_cruce, mapa_motivo_por_factura).
    """
    sugeridas = []
    motivo_por_fac = {}
    filas_cruce = []

    if df_cands is None or df_cands.empty:
        for c in (conceptos_sin_iva or []):
            filas_cruce.append({
                "Concepto sin IVA (PDF Agente)": c["Concepto (Sin IVA)"],
                "Valor Agente ($)": c["Valor ($)"],
                "Tipo": c["Tipo"],
                "Factura Tercero Relacionada": "— (Impuesto DIAN / 240835)" if c["es_impuesto"] else "⚠️ Sin factura en lote",
                "Diferencia ($)": 0.0 if c["es_impuesto"] else c["Valor ($)"],
            })
        return [], pd.DataFrame(filas_cruce), {}

    from itertools import combinations
    usadas = set()
    f_ag_dt = pd.to_datetime(ag_row.get("Fecha"), dayfirst=True, errors="coerce")

    def _es_nota_credito(row_r):
        tc_r = str(row_r.get("Tipo Comp", "") or "").strip()
        fn_r = str(row_r.get("Factura", "") or "").strip().upper()
        return tc_r == "17" or fn_r.startswith("NC-") or fn_r.startswith("NC ")

    # Filtrar candidatos por ventana de fecha: antes de la factura del agente y máximo 5 días después
    if df_cands is not None and not df_cands.empty and pd.notna(f_ag_dt):
        _mask_f_ok = df_cands["Fecha"].apply(lambda x: _fecha_valida_triangulacion(f_ag_dt, x, max_dias_despues=5)[0])
        df_cands = df_cands[_mask_f_ok].copy()

    # 1) Cruce directo contra cada concepto SIN IVA del PDF del Agente (individual o suma exacta del mismo tercero)
    for c in (conceptos_sin_iva or []):
        val_obj = float(c["Valor ($)"])
        if c["es_impuesto"]:
            filas_cruce.append({
                "Concepto sin IVA (PDF Agente)": c["Concepto (Sin IVA)"],
                "Valor Agente ($)": val_obj,
                "Tipo": c["Tipo"],
                "Factura Tercero Relacionada": "🏛️ IVA Importación / Tributos (240835)",
                "Diferencia ($)": 0.0,
            })
            continue

        tol_cercana = min(1500.0, max(200.0, val_obj * 0.005))
        mejor_fac = None
        mejor_dif = None
        mejor_desc = ""
        for _, r in df_cands.iterrows():
            if _es_nota_credito(r):
                continue
            fn = str(r["Factura"]).strip()
            if fn in usadas:
                continue
            vals_cand = [
                float(r.get("Total", 0.0) or 0.0),
                float(r.get("Base", 0.0) or 0.0),
                float(r.get("Neto a Pagar", 0.0) or 0.0),
            ]
            difs = [abs(v - val_obj) for v in vals_cand if v > 0]
            if not difs:
                continue
            d_min = min(difs)
            if d_min <= tol_cercana and (mejor_dif is None or d_min < mejor_dif):
                mejor_dif = d_min
                mejor_fac = fn
                mejor_desc = f"✅ {fn} — {str(r.get('Proveedor', ''))[:24]} (${float(r.get('Total', 0.0)):,.2f})"

        if mejor_fac is not None:
            usadas.add(mejor_fac)
            sugeridas.append(mejor_fac)
            motivo_por_fac[mejor_fac] = f"⭐ Cruza con '{c['Concepto (Sin IVA)'][:26]}' (${val_obj:,.0f})"
            filas_cruce.append({
                "Concepto sin IVA (PDF Agente)": c["Concepto (Sin IVA)"],
                "Valor Agente ($)": val_obj,
                "Tipo": c["Tipo"],
                "Factura Tercero Relacionada": mejor_desc,
                "Diferencia ($)": round(mejor_dif, 2),
            })
        else:
            # Intentar suma exacta de 2 o 3 facturas del MISMO tercero (sin Notas Crédito)
            grupos_auto = {}
            for _, r in df_cands.iterrows():
                if _es_nota_credito(r):
                    continue
                fn = str(r["Factura"]).strip()
                if fn in usadas:
                    continue
                nk = nit_limpio(r.get("NIT Emisor", "")) or str(r.get("Proveedor", "")).strip().upper()[:18]
                grupos_auto.setdefault(nk, []).append((
                    fn,
                    str(r.get("Proveedor", ""))[:20],
                    float(r.get("Total", 0.0) or 0.0),
                    float(r.get("Base", 0.0) or 0.0),
                    float(r.get("Neto a Pagar", 0.0) or r.get("Total", 0.0) or 0.0),
                ))
            mejor_comb = None
            mejor_comb_dif = None
            for nk, pool_n in grupos_auto.items():
                if len(pool_n) < 2:
                    continue
                pool_n = pool_n[:12]
                for k_sz in (2, 3):
                    if len(pool_n) < k_sz:
                        continue
                    for comb in combinations(pool_n, k_sz):
                        s_t = sum(x[2] for x in comb)
                        s_b = sum(x[3] for x in comb)
                        s_n = sum(x[4] for x in comb)
                        d_c = min(abs(sv - val_obj) for sv in (s_t, s_b, s_n) if sv > 0)
                        if d_c <= tol_cercana and (mejor_comb_dif is None or d_c < mejor_comb_dif):
                            mejor_comb_dif = d_c
                            mejor_comb = comb
            if mejor_comb is not None:
                fns_c = [x[0] for x in mejor_comb]
                for fn_c in fns_c:
                    usadas.add(fn_c)
                    sugeridas.append(fn_c)
                    motivo_por_fac[fn_c] = f"⭐ Suma exacta con '{c['Concepto (Sin IVA)'][:22]}' (${val_obj:,.0f})"
                filas_cruce.append({
                    "Concepto sin IVA (PDF Agente)": c["Concepto (Sin IVA)"],
                    "Valor Agente ($)": val_obj,
                    "Tipo": c["Tipo"],
                    "Factura Tercero Relacionada": f"✅ SUMA ({' + '.join(fns_c)}) — {mejor_comb[0][1]}",
                    "Diferencia ($)": round(mejor_comb_dif, 2),
                })
            else:
                filas_cruce.append({
                    "Concepto sin IVA (PDF Agente)": c["Concepto (Sin IVA)"],
                    "Valor Agente ($)": val_obj,
                    "Tipo": c["Tipo"],
                    "Factura Tercero Relacionada": "⚠️ Sin factura tercero en el lote",
                    "Diferencia ($)": val_obj,
                })

    # 2) Si no hubo PDF o no se hallaron conceptos sin IVA, sugerir por saldo sin IVA + proveedores logísticos cercanos en fecha
    if not conceptos_sin_iva:
        kw_log = ("ADUANA", "ALMACEN", "PUERTO", "DEPOSITO", "ZONA FRANCA", "LOGIST", "CARGO", "DHL", "FEDEX", "UPS", "AGENCIA", "MARITIM", "NAVIER", "FREIGHT", "SHIPPING", "TERMINAL", "CONSOL", "BODEGA", "AEROPUERTO", "PORTUARI")
        tot_ag = float(ag_row.get("Total", 0.0) or 0.0)
        iva_ag = float(ag_row.get("IVA", 0.0) or 0.0)
        iva_imp_ag = float(ag_row.get("IVA Importación", 0.0) or 0.0)
        base_grav_est = round(iva_ag / 0.19, 2) if iva_ag > 0 else 0.0
        saldo_sin_iva = max(0.0, round(tot_ag - base_grav_est - iva_ag - iva_imp_ag, 2))
        f_ag = pd.to_datetime(ag_row.get("Fecha"), errors="coerce")
        for _, r in df_cands.iterrows():
            fn = str(r["Factura"]).strip()
            prov_u = str(r.get("Proveedor", "")).upper()
            tot_r = float(r.get("Total", 0.0) or 0.0)
            if any(k in prov_u for k in kw_log) and tot_r > 0 and (saldo_sin_iva <= 0 or tot_r <= saldo_sin_iva * 1.05):
                f_r = pd.to_datetime(r.get("Fecha"), errors="coerce")
                cerca_fecha = True
                if pd.notna(f_ag) and pd.notna(f_r):
                    cerca_fecha = (f_r - f_ag).days <= 5
                if cerca_fecha and fn not in usadas:
                    usadas.add(fn)
                    sugeridas.append(fn)
                    motivo_por_fac[fn] = "⭐ Proveedor logístico / aduana en fecha cercana"

    return sugeridas, pd.DataFrame(filas_cruce), motivo_por_fac


def detectar_faltantes_y_sugerencias(ag_row, df_cands, conceptos_sin_iva, facs_seleccionadas):
    """
    Identifica qué valores SIN IVA del PDF del Agente (excluyendo impuestos DIAN/240835)
    NO tienen todavía una factura de tercero seleccionada, y propone:
      1) Combinaciones (suma de 2 o 3 facturas del MISMO tercero/NIT) que alcancen ese valor.
      2) Facturas individuales cercanas del lote.
    Incluye Fecha de emisión y días de diferencia respecto a la factura del Agente.
    """
    from itertools import combinations
    if not conceptos_sin_iva:
        return []
    sel_set = set(str(x).strip() for x in (facs_seleccionadas or []))
    vals_sel = []
    if df_cands is not None and not df_cands.empty and sel_set:
        for _, r in df_cands[df_cands["Factura"].astype(str).str.strip().isin(sel_set)].iterrows():
            vals_sel.append((
                str(r["Factura"]).strip(),
                float(r.get("Total", 0.0) or 0.0),
                float(r.get("Base", 0.0) or 0.0),
                float(r.get("Neto a Pagar", 0.0) or 0.0),
            ))

    df_disp = df_cands[~df_cands["Factura"].astype(str).str.strip().isin(sel_set)].copy() if (df_cands is not None and not df_cands.empty) else pd.DataFrame()
    f_ag = pd.to_datetime(ag_row.get("Fecha"), dayfirst=True, errors="coerce")
    if not df_disp.empty:
        _es_nc_mask = (df_disp["Tipo Comp"].astype(str).str.strip() == "17") | (df_disp["Factura"].astype(str).str.strip().str.upper().str.startswith("NC-")) | (df_disp["Factura"].astype(str).str.strip().str.upper().str.startswith("NC "))
        df_disp = df_disp[~_es_nc_mask].copy()
    if not df_disp.empty and pd.notna(f_ag):
        _mask_f_disp = df_disp["Fecha"].apply(lambda x: _fecha_valida_triangulacion(f_ag, x, max_dias_despues=5)[0])
        df_disp = df_disp[_mask_f_disp].copy()
    faltantes = []

    # Pre-agrupar facturas disponibles por NIT Emisor para buscar sumas del mismo tercero
    grupos_nit = {}
    if not df_disp.empty:
        for _, r in df_disp.iterrows():
            nit_k = nit_limpio(r.get("NIT Emisor", "")) or str(r.get("Proveedor", "")).strip().upper()[:18]
            f_r = pd.to_datetime(r.get("Fecha"), dayfirst=True, errors="coerce")
            dias = int((f_r - f_ag).days) if (pd.notna(f_ag) and pd.notna(f_r)) else -999
            grupos_nit.setdefault(nit_k, []).append({
                "factura": str(r["Factura"]).strip(),
                "proveedor": str(r.get("Proveedor", ""))[:26],
                "fecha": str(r.get("Fecha", "") or "s/f").strip(),
                "dias": dias,
                "total": round(float(r.get("Total", 0.0) or 0.0), 2),
                "base": round(float(r.get("Base", 0.0) or 0.0), 2),
                "neto": round(float(r.get("Neto a Pagar", 0.0) or r.get("Total", 0.0) or 0.0), 2),
            })

    for idx_c, c in enumerate(conceptos_sin_iva):
        if c.get("es_impuesto"):
            continue
        val_obj = float(c.get("Valor ($)", 0.0) or 0.0)
        if val_obj <= 0:
            continue
        # Verificar si ya está cubierto por alguna factura (o suma de facturas del mismo tercero) ya seleccionada
        cubierto = False
        tol_cov = min(1500.0, max(200.0, val_obj * 0.005))
        for _, vt, vb, vn in vals_sel:
            if any(v > 0 and abs(v - val_obj) <= tol_cov for v in (vt, vb, vn)):
                cubierto = True
                break
        if not cubierto and len(vals_sel) >= 2:
            # También considerar cubierto si la suma de 2 o 3 facturas ya seleccionadas alcanza val_obj
            for k_sz in (2, 3):
                if len(vals_sel) >= k_sz:
                    for comb in combinations(vals_sel[:10], k_sz):
                        s_t = sum(x[1] for x in comb)
                        s_b = sum(x[2] for x in comb)
                        s_n = sum(x[3] for x in comb)
                        if any(abs(sv - val_obj) <= tol_cov for sv in (s_t, s_b, s_n)):
                            cubierto = True
                            break
                if cubierto:
                    break
        if cubierto:
            continue

        cands_rank = []
        # A) Buscar SUMAS de 2 o 3 facturas del MISMO tercero (NIT)
        for nit_k, items_n in grupos_nit.items():
            if len(items_n) < 2:
                continue
            # Priorizar las 12 más cercanas en fecha para mantener velocidad instantánea
            pool = sorted(items_n, key=lambda x: abs(x["dias"]))[:12]
            for k_sz in (2, 3):
                if len(pool) < k_sz:
                    continue
                for comb in combinations(pool, k_sz):
                    s_tot = round(sum(x["total"] for x in comb), 2)
                    s_bas = round(sum(x["base"] for x in comb), 2)
                    s_net = round(sum(x["neto"] for x in comb), 2)
                    difs_c = [(abs(sv - val_obj), sv) for sv in (s_tot, s_bas, s_net) if sv > 0]
                    if not difs_c:
                        continue
                    d_min, val_match = min(difs_c, key=lambda z: z[0])
                    pct_dif = d_min / val_obj if val_obj > 0 else 1.0
                    # Solo sugerir sumas muy buenas (<= 5% o <= $10,000)
                    if pct_dif <= 0.05 or d_min <= 10000.0:
                        dias_prom = sum(abs(x["dias"]) for x in comb) / len(comb)
                        dias_signed = int(round(sum(x["dias"] for x in comb) / len(comb)))
                        fechas_txt = " + ".join(dict.fromkeys([x["fecha"] for x in comb]))
                        cands_rank.append({
                            "es_suma": True,
                            "facturas": [x["factura"] for x in comb],
                            "factura": " + ".join([x["factura"] for x in comb]),
                            "proveedor": comb[0]["proveedor"],
                            "fecha": fechas_txt,
                            "dias": dias_signed,
                            "total": round(s_tot, 2),
                            "dif": round(d_min, 2),
                            "score": (pct_dif * 100.0) + (min(dias_prom, 60) * 0.12) - 1.5,
                        })

        # B) Buscar facturas individuales cercanas
        if not df_disp.empty:
            for _, r in df_disp.iterrows():
                fn = str(r["Factura"]).strip()
                vt = float(r.get("Total", 0.0) or 0.0)
                vb = float(r.get("Base", 0.0) or 0.0)
                vn = float(r.get("Neto a Pagar", 0.0) or 0.0)
                difs = [abs(v - val_obj) for v in (vt, vb, vn) if v > 0]
                if not difs:
                    continue
                d_min = min(difs)
                pct_dif = d_min / val_obj if val_obj > 0 else 1.0
                if pct_dif <= 0.20 or d_min <= 50000.0:
                    f_str = str(r.get("Fecha", "") or "s/f").strip()
                    f_r = pd.to_datetime(f_str, dayfirst=True, errors="coerce")
                    dias = int((f_r - f_ag).days) if (pd.notna(f_ag) and pd.notna(f_r)) else -999
                    cands_rank.append({
                        "es_suma": False,
                        "facturas": [fn],
                        "factura": fn,
                        "proveedor": str(r.get("Proveedor", ""))[:26],
                        "fecha": f_str,
                        "dias": dias,
                        "total": round(vt, 2),
                        "dif": round(d_min, 2),
                        "score": (pct_dif * 100.0) + (min(abs(dias), 60) * 0.15),
                    })

        cands_rank.sort(key=lambda x: x["score"])
        # Deduplicar por conjunto de facturas y dejar top 4 (incluyendo mejores sumas + individuales)
        vistos_c = set()
        top_cands = []
        for cr in cands_rank:
            key_c = tuple(sorted(cr["facturas"]))
            if key_c not in vistos_c:
                vistos_c.add(key_c)
                top_cands.append(cr)
            if len(top_cands) >= 4:
                break

        faltantes.append({
            "id": f"falt_{idx_c}_{int(round(val_obj))}",
            "valor": round(val_obj, 2),
            "sugerencias": top_cands,
        })
    return faltantes


def construir_asiento_triangulacion(agente_row, terceros_df, modo="triangulacion", faltantes_nd=0.0):
    """
    modo:
      - 'hoja2': Trae la contabilización propia de la Pestaña 2
      - 'transito': Manda diferencia a Inventario en Tránsito (14650501)
      - 'no_deducible': Manda diferencia a Gastos No Deducibles (53950501)
      - 'triangulacion': Cruce puro de terceros vs agente
    """
    if modo == "hoja2":
        df_h2 = obtener_asiento_contable_hoja2(agente_row)
        return df_h2, 0.0

    tot_agente = round(float(agente_row.get("Total", 0.0) or 0.0), 2)
    nit_ag = str(agente_row.get("NIT Emisor", "")).strip()
    prov_ag = str(agente_row.get("Proveedor", ""))[:25]
    fac_ag = str(agente_row.get("Factura", "")).strip()
    cta_cxp_ag = str(agente_row.get("Cuenta Pasivo Especifica") or agente_row.get("Cta Contrapartida") or CUENTA_CXP_AGENTE_PRINCIPAL).strip()

    asiento = []
    suma_deb = 0.0

    for _, t in terceros_df.iterrows():
        prov_t = str(t.get("Proveedor", ""))[:22]
        nit_t = str(t.get("NIT Emisor", "")).strip()
        fac_t = str(t.get("Factura", "")).strip()
        cta_t = str(t.get("Cuenta Pasivo Especifica") or t.get("Cta Contrapartida") or CUENTA_CXP_AGENCIA_ADUANA).strip()
        val_cruce = round(float(t.get("Neto a Pagar", 0.0) or 0.0), 2)
        if val_cruce <= 0:
            val_cruce = round(float(t.get("Total", 0.0) or 0.0), 2)
        asiento.append({
            "Código Cuenta": cta_t,
            "Descripción de la Cuenta": f"Cruce CxP {prov_t} (Fac {fac_t})",
            "Tercero / NIT": nit_t,
            "Débito ($)": val_cruce,
            "Crédito ($)": 0.0,
        })
        suma_deb += val_cruce

    iva_ag = round(float(agente_row.get("IVA", 0.0) or 0.0), 2)
    iva_imp_ag = round(float(agente_row.get("IVA Importación", 0.0) or 0.0), 2)
    if iva_ag > 0:
        asiento.append({
            "Código Cuenta": str(agente_row.get("Cta IVA") or "24081501").strip(),
            "Descripción de la Cuenta": f"IVA Servicios Agente Fac {fac_ag}",
            "Tercero / NIT": nit_ag,
            "Débito ($)": iva_ag,
            "Crédito ($)": 0.0,
        })
        suma_deb += iva_ag
    if iva_imp_ag > 0:
        asiento.append({
            "Código Cuenta": str(agente_row.get("Cta IVA Importación") or "240835").strip(),
            "Descripción de la Cuenta": f"IVA Importación Fac {fac_ag}",
            "Tercero / NIT": nit_ag,
            "Débito ($)": iva_imp_ag,
            "Crédito ($)": 0.0,
        })
        suma_deb += iva_imp_ag
    val_nd_exp = round(float(faltantes_nd or 0.0), 2)
    if val_nd_exp > 0:
        asiento.append({
            "Código Cuenta": CUENTA_NO_DEDUCIBLE,
            "Descripción de la Cuenta": f"Gasto No Deducible (Factura faltante sin soporte) Fac {fac_ag}",
            "Tercero / NIT": nit_ag,
            "Débito ($)": val_nd_exp,
            "Crédito ($)": 0.0,
        })
        suma_deb += val_nd_exp

    dif = round(tot_agente - suma_deb, 2)
    if dif > 0.01:
        if modo == "no_deducible":
            asiento.append({
                "Código Cuenta": CUENTA_NO_DEDUCIBLE,
                "Descripción de la Cuenta": f"Gastos No Deducibles Importación (Sin soporte DIAN) Fac {fac_ag}",
                "Tercero / NIT": nit_ag,
                "Débito ($)": dif,
                "Crédito ($)": 0.0,
            })
        else:
            asiento.append({
                "Código Cuenta": CUENTA_IMPORTACION_TRANSITO,
                "Descripción de la Cuenta": f"Inventario en Tránsito / Saldo Agente Fac {fac_ag}",
                "Tercero / NIT": nit_ag,
                "Débito ($)": dif,
                "Crédito ($)": 0.0,
            })
    elif dif < -0.01:
        asiento.append({
            "Código Cuenta": CUENTA_NO_DEDUCIBLE,
            "Descripción de la Cuenta": f"Ajuste Diferencia de Cruce Fac {fac_ag}",
            "Tercero / NIT": nit_ag,
            "Débito ($)": 0.0,
            "Crédito ($)": abs(dif),
        })

    rfte_ag = round(float(agente_row.get("ReteFuente", 0.0) or 0.0), 2)
    rica_ag = round(float(agente_row.get("ReteICA", 0.0) or 0.0), 2)
    asume_ag = bool(agente_row.get("Impuestos Asumidos", False))
    cta_rf_ag = str(agente_row.get("Cta ReteFuente") or "23652503").strip()
    cta_ri_ag = str(agente_row.get("Cta ReteICA") or "23680505").strip()
    if asume_ag and (rfte_ag > 0 or rica_ag > 0):
        asiento.append({
            "Código Cuenta": CUENTA_IMPUESTOS_ASUMIDOS,
            "Descripción de la Cuenta": f"Impuestos Asumidos Agente Fac {fac_ag}",
            "Tercero / NIT": nit_ag,
            "Débito ($)": round(rfte_ag + rica_ag, 2),
            "Crédito ($)": 0.0,
        })
    if rfte_ag > 0:
        _, _trf = TASA_POR_CTA_RFTE.get(cta_rf_ag, ("", 0.0))
        _rf_pct = f" ({_trf*100:g}%)" if _trf > 0 else ""
        asiento.append({
            "Código Cuenta": cta_rf_ag,
            "Descripción de la Cuenta": f"ReteFuente{_rf_pct} Fac {fac_ag}",
            "Tercero / NIT": nit_ag,
            "Débito ($)": 0.0,
            "Crédito ($)": rfte_ag,
        })
    if rica_ag > 0:
        _, _tri = TASA_POR_CTA_RICA.get(cta_ri_ag, ("", 0.0))
        _ri_pct = f" ({_tri*1000:g}‰)" if _tri > 0 else ""
        asiento.append({
            "Código Cuenta": cta_ri_ag,
            "Descripción de la Cuenta": f"ReteICA{_ri_pct} Fac {fac_ag}",
            "Tercero / NIT": nit_ag,
            "Débito ($)": 0.0,
            "Crédito ($)": rica_ag,
        })
    neto_cxp_ag = round(tot_agente if asume_ag else (tot_agente - rfte_ag - rica_ag), 2)
    asiento.append({
        "Código Cuenta": cta_cxp_ag,
        "Descripción de la Cuenta": f"CxP Agente Importación - {prov_ag} Fac {fac_ag}",
        "Tercero / NIT": nit_ag,
        "Débito ($)": 0.0,
        "Crédito ($)": neto_cxp_ag,
    })
    return pd.DataFrame(asiento), max(0.0, dif)


def renderizar_visor_pdf_oficial(pdf_bytes, nombre_pdf="Factura_DIAN.pdf", key_prefix="pdf", nit_receptor="", nit_emisor=""):
    if not pdf_bytes:
        st.info("📄 Esta factura aún no tiene PDF cargado en disco. Sube los PDFs en la Pestaña 1 para visualizar el documento oficial aquí.")
        return
    c_dl1, c_dl2 = st.columns([3, 1.5])
    with c_dl1:
        st.success(f"📄 **PDF Oficial DIAN:** `{nombre_pdf}`")
    with c_dl2:
        st.download_button(
            "⬇️ Descargar PDF Desbloqueado",
            data=pdf_bytes,
            file_name=nombre_pdf,
            mime="application/pdf",
            key=f"dl_{key_prefix}_{re.sub(r'[^a-zA-Z0-9]', '_', nombre_pdf)}",
            use_container_width=True,
        )
    if HAS_PYPDFIUM2:
        clave_manual = str(st.session_state.get(f"pwd_pdf_{key_prefix}", "") or "").strip()
        cache_k = f"{nombre_pdf}_{len(pdf_bytes)}_{clave_manual}"
        imgs = _PDF_PNG_LRU.get(cache_k)
        necesita_clave = False
        err_ultimo = ""
        if imgs is None:
            doc = None
            try:
                doc = pdfium.PdfDocument(pdf_bytes)
            except Exception as e_first:
                err_ultimo = str(e_first)
                # Intentar desbloquear directamente en PDFium (soporta AES-256) con todas las variantes de NIT receptor/emisor y clave manual
                for pwd_try in generar_claves_pdf_colombia(nit_receptor=nit_receptor, nit_emisor=nit_emisor, clave_extra=clave_manual):
                    try:
                        doc = pdfium.PdfDocument(pdf_bytes, password=pwd_try)
                        break
                    except Exception as e_p:
                        err_ultimo = str(e_p)
                        doc = None
                if doc is None and "password" in err_ultimo.lower():
                    necesita_clave = True

            if doc is not None:
                imgs = []
                try:
                    for p_i in range(min(4, len(doc))):
                        page = doc[p_i]
                        pil_img = page.render(scale=2.1).to_pil()
                        buf_png = io.BytesIO()
                        pil_img.save(buf_png, format="PNG")
                        imgs.append(buf_png.getvalue())
                        pil_img.close()
                    doc.close()
                    _PDF_PNG_LRU[cache_k] = imgs
                    forzar_liberacion_ram()
                except Exception as e_rnd:
                    st.warning(f"No se pudo renderizar vista previa de imagen ({e_rnd}); puedes descargarlo con el botón superior.")
            elif necesita_clave:
                st.warning("🔒 Este PDF viene protegido con una clave especial que no coincide con los NIT estándar.")
                st.text_input(
                    "🔑 Ingresa la clave de este PDF y presiona Enter para verlo:",
                    key=f"pwd_pdf_{key_prefix}",
                    type="password",
                    placeholder="Ej. NIT con o sin dígito de verificación, o clave del proveedor",
                )
            else:
                st.warning(f"No se pudo renderizar vista previa de imagen ({err_ultimo}); puedes descargarlo con el botón superior.")

        if imgs:
            import streamlit.components.v1 as components
            c_lz1, c_lz2 = st.columns([1.6, 1.0])
            with c_lz1:
                usar_lupa = st.checkbox("🔍 Lupa interactiva (pasa el mouse para acercar)", value=True, key=f"chk_lupa_{key_prefix}")
            with c_lz2:
                zoom_lupa = st.select_slider(
                    "Aumento:",
                    options=[2.0, 2.5, 3.0, 3.5],
                    value=2.5,
                    key=f"sld_lupa_{key_prefix}",
                    label_visibility="collapsed",
                    disabled=not usar_lupa,
                )

            if usar_lupa:
                imgs_html_parts = []
                for idx_im, im_b in enumerate(imgs, 1):
                    b64_im = base64.b64encode(im_b).decode("ascii")
                    imgs_html_parts.append(f"""
                    <div class="pdf-page-wrap" data-page="{idx_im}">
                        <div class="pdf-page-badge">Página {idx_im} de {len(imgs)}</div>
                        <div class="lupa-container">
                            <img class="pdf-img" src="data:image/png;base64,{b64_im}" alt="Página {idx_im}" />
                            <div class="lupa-lens"></div>
                        </div>
                    </div>
                    """)
                html_lupa = f"""
                <!DOCTYPE html>
                <html>
                <head>
                <style>
                    * {{ box-sizing: border-box; }}
                    body {{ margin: 0; padding: 4px; background: transparent; font-family: system-ui, -apple-system, sans-serif; }}
                    .toolbar {{
                        display: flex; align-items: center; justify-content: space-between;
                        background: #0f172a; color: #e2e8f0; padding: 6px 10px;
                        border-radius: 8px; margin-bottom: 8px; font-size: 12px; gap: 6px;
                    }}
                    .toolbar button {{
                        background: #1e293b; color: #f8fafc; border: 1px solid #334155;
                        border-radius: 6px; padding: 4px 9px; cursor: pointer; font-size: 12px; font-weight: 600;
                    }}
                    .toolbar button:hover {{ background: #2563eb; border-color: #3b82f6; }}
                    .scroll-area {{
                        max-height: 760px; overflow: auto; border-radius: 10px;
                        border: 1px solid #334155; background: #1e293b; padding: 8px;
                    }}
                    .pdf-page-wrap {{ margin-bottom: 12px; position: relative; }}
                    .pdf-page-badge {{
                        font-size: 11px; color: #cbd5e1; margin-bottom: 4px; font-weight: 600;
                    }}
                    .lupa-container {{
                        position: relative; display: inline-block; width: 100%; cursor: crosshair;
                        background: #ffffff; border-radius: 6px; overflow: hidden;
                    }}
                    .pdf-img {{
                        display: block; width: 100%; height: auto; user-select: none; -webkit-user-drag: none;
                    }}
                    .lupa-lens {{
                        position: absolute; pointer-events: none; display: none;
                        width: 240px; height: 150px; border-radius: 12px;
                        border: 2.5px solid #2563eb;
                        box-shadow: 0 10px 28px rgba(0, 0, 0, 0.45), inset 0 0 0 1px rgba(255,255,255,0.7);
                        background-repeat: no-repeat; background-color: #ffffff; z-index: 50;
                    }}
                </style>
                </head>
                <body>
                    <div class="toolbar">
                        <span>🔍 Pasa el mouse sobre la factura para usar la lupa ({zoom_lupa:g}x)</span>
                        <div>
                            <button onclick="setPageZoom(-0.2)">➖ Alejar</button>
                            <button onclick="resetPageZoom()">100%</button>
                            <button onclick="setPageZoom(0.2)">➕ Acercar</button>
                        </div>
                    </div>
                    <div class="scroll-area" id="scrollArea">
                        {''.join(imgs_html_parts)}
                    </div>
                    <script>
                        const ZOOM_LENS = {zoom_lupa};
                        let pageScale = 1.0;

                        function setPageZoom(delta) {{
                            pageScale = Math.min(2.4, Math.max(0.8, +(pageScale + delta).toFixed(2)));
                            document.querySelectorAll('.lupa-container').forEach(c => {{
                                c.style.width = (pageScale * 100) + '%';
                            }});
                        }}
                        function resetPageZoom() {{
                            pageScale = 1.0;
                            document.querySelectorAll('.lupa-container').forEach(c => {{
                                c.style.width = '100%';
                            }});
                        }}

                        document.querySelectorAll('.lupa-container').forEach(container => {{
                            const img = container.querySelector('.pdf-img');
                            const lens = container.querySelector('.lupa-lens');

                            container.addEventListener('mouseenter', () => {{
                                lens.style.backgroundImage = `url('${{img.src}}')`;
                                lens.style.display = 'block';
                            }});
                            container.addEventListener('mouseleave', () => {{
                                lens.style.display = 'none';
                            }});
                            container.addEventListener('mousemove', (e) => {{
                                const rect = img.getBoundingClientRect();
                                const x = e.clientX - rect.left;
                                const y = e.clientY - rect.top;
                                const lw = lens.offsetWidth;
                                const lh = lens.offsetHeight;

                                const bgW = rect.width * ZOOM_LENS;
                                const bgH = rect.height * ZOOM_LENS;
                                lens.style.backgroundSize = `${{bgW}}px ${{bgH}}px`;

                                // Posicionar la lupa centrada en el cursor, sin salirse del borde
                                let left = x - lw / 2;
                                let top = y - lh / 2;
                                left = Math.max(0, Math.min(left, rect.width - lw));
                                top = Math.max(0, Math.min(top, rect.height - lh));
                                lens.style.left = left + 'px';
                                lens.style.top = top + 'px';

                                const bgX = -(x * ZOOM_LENS - lw / 2);
                                const bgY = -(y * ZOOM_LENS - lh / 2);
                                lens.style.backgroundPosition = `${{bgX}}px ${{bgY}}px`;
                            }});
                        }});
                    </script>
                </body>
                </html>
                """
                components.html(html_lupa, height=820, scrolling=False)
            else:
                for idx_im, im_b in enumerate(imgs, 1):
                    st.image(im_b, caption=f"{nombre_pdf} — Página {idx_im}", use_container_width=True)
    else:
        st.caption("Vista previa de imagen no disponible en este servidor; usa el botón superior para descargar y abrir el PDF.")


def generar_excel_siigo_3_hojas(df_activo, asientos_triang_map):
    """
    Construye el Excel Oficial de Siigo Nube con sus 3 hojas exactas:
    - Hoja 1 (matriz_captura): 15 columnas, 1 SOLA LINEA por factura (incluyendo triangulaciones).
    - Hoja 2 (interfaz_siigo): 27 columnas formuladas contra matriz_captura con toda la contabilizacion.
    - Hoja 3 (Parametrizacion): 27 tipos de comprobante y 26 impuestos oficiales.
    """
    wb = openpyxl.Workbook()
    ws_matriz = wb.active
    ws_matriz.title = "matriz_captura"
    headers_matriz = [
        "Tipo Comp", "Consecutivo", "Fecha (DD/MM/AAAA)", "NIT", "Prefijo", "Factura Num",
        "Descripcion", "Operacion", "Cta Principal", "Valor Base", "IVA", "ReteFuente",
        "ReteICA", "ReteIVA", "Cta Contrapartida"
    ]
    ws_matriz.append(headers_matriz)

    ws_interfaz = wb.create_sheet(title="interfaz_siigo")
    headers_interfaz = [
        "Tipo de comprobante", "Consecutivo comprobante", "Fecha de elaboración", "Sigla moneda",
        "Tasa de cambio", "Código cuenta contable", "Identificación tercero", "Sucursal",
        "Código producto", "Código de bodega", "Acción", "Cantidad producto", "Prefijo",
        "Consecutivo", "No. cuota", "Fecha vencimiento", "Código impuesto", "Código grupo activo fijo",
        "Código activo fijo", "Descripción", "Código centro/subcentro de costos", "Débito",
        "Crédito", "Observaciones", "Base gravable libro compras/ventas", "Base exenta libro compras/ventas", "Mes de cierre"
    ]
    ws_interfaz.append(headers_interfaz)

    prev_matriz = []
    prev_interfaz = []
    fila_r = 2

    for _, item in df_activo.iterrows():
        t_comp = str(item.get("Tipo Comp", "10")).strip()
        if t_comp.isdigit():
            t_comp = int(t_comp)
        cons = int(item.get("Consecutivo", 680))
        f_str = normalizar_fecha_dian(item.get("Fecha"))
        fn_item = str(item.get("Factura", "")).strip()
        nit_clean = nit_limpio(item.get("NIT Emisor", ""))
        pref = str(item.get("Prefijo", "") or "").strip()
        fac_num = str(item.get("Folio", "") or fn_item).strip()
        if pref and fac_num.upper().startswith(pref.upper()) and len(fac_num) > len(pref):
            fac_num = fac_num[len(pref):].lstrip("- ") or fac_num

        desc = str(item.get("Descripcion", "") or "")
        op = str(item.get("Operacion", "Compra") or "Compra")
        es_nc = "Devolucion" in op
        cta_p = str(item.get("Cta Principal") or "14650501").strip()
        cta_c = str(item.get("Cuenta Pasivo Especifica") or item.get("Cta Contrapartida") or "22050501").strip()
        cta_iva = str(item.get("Cta IVA") or "24081001").strip()
        cta_iva_5 = str(item.get("Cta IVA 5%") or "24081003").strip()
        cta_iva_imp = str(item.get("Cta IVA Importación") or "240835").strip()
        cta_rfte = str(item.get("Cta ReteFuente") or "23652503").strip()
        cta_rica = str(item.get("Cta ReteICA") or "23680505").strip()
        asume_ret = bool(item.get("Impuestos Asumidos", False))

        base = round(float(item.get("Base", 0.0) or 0.0) + float(item.get("INC / Otros Impuestos", 0.0) or 0.0), 2)
        iva = round(float(item.get("IVA", 0.0) or 0.0), 2)
        iva_5 = round(float(item.get("IVA 5%", 0.0) or 0.0), 2)
        iva_19 = round(max(0.0, iva - iva_5), 2) if iva_5 > 0 else iva
        iva_imp = round(float(item.get("IVA Importación", 0.0) or 0.0), 2)
        rfte = round(float(item.get("ReteFuente", 0.0) or 0.0), 2)
        rica = round(float(item.get("ReteICA", 0.0) or 0.0), 2)
        riva = round(float(item.get("ReteIVA", 0.0) or 0.0), 2)

        # SIEMPRE 1 sola fila en Hoja 1 (matriz_captura)
        row_mat = [t_comp, cons, f_str, nit_clean, pref, fac_num, desc, op, cta_p, base, iva, rfte, rica, riva, cta_c]
        ws_matriz.append(row_mat)
        prev_matriz.append(dict(zip(headers_matriz, row_mat)))
        r = fila_r

        # CASO A: Factura con asiento personalizado o triangulación aprobada
        if fn_item in asientos_triang_map and isinstance(asientos_triang_map[fn_item], pd.DataFrame) and not asientos_triang_map[fn_item].empty:
            for _, r_as in asientos_triang_map[fn_item].iterrows():
                cta_code = str(r_as.get("Código Cuenta", "")).strip()
                nit_ln = nit_limpio(r_as.get("Tercero / NIT", nit_clean)) or nit_clean
                deb_v = round(float(r_as.get("Débito ($)", 0.0) or 0.0), 2)
                cred_v = round(float(r_as.get("Crédito ($)", 0.0) or 0.0), 2)
                desc_ln = str(r_as.get("Descripción de la Cuenta", ""))[:60]
                obs_ln = f"Triangulación {str(item.get('Proveedor', ''))[:16]} Fac {fn_item}"

                es_ag_ln = (nit_ln == nit_clean)
                es_cxp_ln = cta_code.startswith(("22", "2335"))
                es_cxp_ag_fin = es_cxp_ln and es_ag_ln and (cred_v > 0 if not es_nc else deb_v > 0)

                cta_cel = f"=matriz_captura!O{r}" if es_cxp_ag_fin else cta_code
                ter_cel = f"=matriz_captura!D{r}" if es_ag_ln else nit_ln
                pref_c = f"=matriz_captura!A{r}" if es_cxp_ln else ""
                cons_c = f"=matriz_captura!B{r}" if es_cxp_ln else ""
                cuota_c = 1 if es_cxp_ln else ""
                venc_c = f"=matriz_captura!C{r}" if es_cxp_ln else ""
                cod_imp = CODIGOS_IMPUESTO_SIIGO.get(cta_code, "")
                base_g_c = f"=matriz_captura!J{r}" if (cta_code.startswith(("2408", "2365", "2368", "2367")) and es_ag_ln) else 0.0

                ws_interfaz.append([
                    f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                    cta_cel, ter_cel, 0, "", "", "", "", pref_c, cons_c, cuota_c, venc_c,
                    cod_imp, "", "", desc_ln, "", deb_v, cred_v, obs_ln, base_g_c, 0.0, ""
                ])
                prev_interfaz.append({
                    "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": cta_c if es_cxp_ag_fin else cta_code,
                    "Tercero NIT": nit_ln, "Cód Imp": cod_imp, "Descripción": desc_ln,
                    "Débito ($)": deb_v, "Crédito ($)": cred_v, "Factura Ref": fn_item, "Origen": "🔀 Triangulación"
                })
            fila_r += 1
            continue

        # CASO B: Causación estándar formulada contra matriz_captura!{r}
        ws_interfaz.append([
            f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
            f"=matriz_captura!I{r}", f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", "", "", "",
            f"=matriz_captura!G{r}", "",
            f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, matriz_captura!J{r})',
            f'=IF(matriz_captura!H{r}="Devolucion Compra", matriz_captura!J{r}, 0)',
            "", f"=matriz_captura!J{r}", 0.0, ""
        ])
        prev_interfaz.append({
            "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": cta_p,
            "Tercero NIT": nit_clean, "Cód Imp": "", "Descripción": desc[:50],
            "Débito ($)": 0.0 if es_nc else base, "Crédito ($)": base if es_nc else 0.0,
            "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
        })

        if iva_19 > 0:
            cod_i19 = CODIGOS_IMPUESTO_SIIGO.get(cta_iva, "")
            ws_interfaz.append([
                f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                cta_iva, f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", cod_i19, "", "",
                f'="IVA Base: " & matriz_captura!J{r}', "",
                f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, {iva_19 if iva_5 > 0 else f"matriz_captura!K{r}"})',
                f'=IF(matriz_captura!H{r}="Devolucion Compra", {iva_19 if iva_5 > 0 else f"matriz_captura!K{r}"}, 0)',
                "", f"=matriz_captura!J{r}", 0.0, ""
            ])
            prev_interfaz.append({
                "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": cta_iva,
                "Tercero NIT": nit_clean, "Cód Imp": cod_i19, "Descripción": f"IVA 19% Base: {base:,.0f}",
                "Débito ($)": 0.0 if es_nc else iva_19, "Crédito ($)": iva_19 if es_nc else 0.0,
                "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
            })
        if iva_5 > 0:
            cod_i5 = CODIGOS_IMPUESTO_SIIGO.get(cta_iva_5, 2)
            ws_interfaz.append([
                f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                cta_iva_5, f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", cod_i5, "", "",
                "IVA 5%", "",
                f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, {iva_5})',
                f'=IF(matriz_captura!H{r}="Devolucion Compra", {iva_5}, 0)',
                "", f"=matriz_captura!J{r}", 0.0, ""
            ])
            prev_interfaz.append({
                "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": cta_iva_5,
                "Tercero NIT": nit_clean, "Cód Imp": cod_i5, "Descripción": "IVA 5%",
                "Débito ($)": 0.0 if es_nc else iva_5, "Crédito ($)": iva_5 if es_nc else 0.0,
                "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
            })
        if iva_imp > 0:
            cod_ii = CODIGOS_IMPUESTO_SIIGO.get(cta_iva_imp, "")
            ws_interfaz.append([
                f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                cta_iva_imp, f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", cod_ii, "", "",
                f'="IVA Importación Fac " & matriz_captura!E{r} & "-" & matriz_captura!F{r}', "",
                f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, {iva_imp})',
                f'=IF(matriz_captura!H{r}="Devolucion Compra", {iva_imp}, 0)',
                "", f"=matriz_captura!J{r}", 0.0, ""
            ])
            prev_interfaz.append({
                "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": cta_iva_imp,
                "Tercero NIT": nit_clean, "Cód Imp": cod_ii, "Descripción": f"IVA Importación Fac {fn_item}",
                "Débito ($)": 0.0 if es_nc else iva_imp, "Crédito ($)": iva_imp if es_nc else 0.0,
                "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
            })

        gasto_nd = round(float(item.get("Gastos No Deducibles", 0.0) or 0.0), 2)
        cta_nd = str(item.get("Cta No Deducible") or CUENTA_NO_DEDUCIBLE).strip()
        if gasto_nd > 0:
            ws_interfaz.append([
                f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                cta_nd, f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", "", "", "",
                f'="Gastos No Deducibles Fac " & matriz_captura!E{r} & "-" & matriz_captura!F{r}', "",
                f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, {gasto_nd})',
                f'=IF(matriz_captura!H{r}="Devolucion Compra", {gasto_nd}, 0)',
                "", 0.0, 0.0, ""
            ])
            prev_interfaz.append({
                "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": cta_nd,
                "Tercero NIT": nit_clean, "Cód Imp": "", "Descripción": f"Gastos No Deducibles Fac {fn_item}",
                "Débito ($)": 0.0 if es_nc else gasto_nd, "Crédito ($)": gasto_nd if es_nc else 0.0,
                "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
            })

        sum_extra_sii = 0.0
        try:
            ctas_ex_sii = json.loads(str(item.get("Cuentas Adicionales JSON") or "[]"))
        except Exception:
            ctas_ex_sii = []
        if isinstance(ctas_ex_sii, list):
            for ce in ctas_ex_sii:
                v_ce = round(float(ce.get("valor", 0.0) or 0.0), 2)
                c_ce = str(ce.get("cuenta", "") or "").strip()
                d_ce = str(ce.get("descripcion", "") or f"Concepto Adicional Fac {fn_item}").strip()[:50]
                if v_ce > 0 and c_ce:
                    ws_interfaz.append([
                        f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                        c_ce, f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", "", "", "",
                        d_ce, "",
                        f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, {v_ce})',
                        f'=IF(matriz_captura!H{r}="Devolucion Compra", {v_ce}, 0)',
                        "", v_ce, 0.0, ""
                    ])
                    prev_interfaz.append({
                        "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": c_ce,
                        "Tercero NIT": nit_clean, "Cód Imp": "", "Descripción": d_ce,
                        "Débito ($)": 0.0 if es_nc else v_ce, "Crédito ($)": v_ce if es_nc else 0.0,
                        "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
                    })
                    sum_extra_sii += v_ce

        if asume_ret and round(rfte + rica, 2) > 0:
            tot_r = round(rfte + rica, 2)
            ws_interfaz.append([
                f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                CUENTA_RETENCION_ASUMIDA, f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", "", "", "",
                f'="Retenciones Asumidas Fac " & matriz_captura!E{r} & "-" & matriz_captura!F{r}', "",
                f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, matriz_captura!L{r} + matriz_captura!M{r})',
                f'=IF(matriz_captura!H{r}="Devolucion Compra", matriz_captura!L{r} + matriz_captura!M{r}, 0)',
                "", 0.0, 0.0, ""
            ])
            prev_interfaz.append({
                "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": CUENTA_RETENCION_ASUMIDA,
                "Tercero NIT": nit_clean, "Cód Imp": "", "Descripción": f"Retenciones Asumidas Fac {fn_item}",
                "Débito ($)": 0.0 if es_nc else tot_r, "Crédito ($)": tot_r if es_nc else 0.0,
                "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
            })

        if rfte > 0:
            cod_rf = CODIGOS_IMPUESTO_SIIGO.get(cta_rfte, "")
            ws_interfaz.append([
                f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                cta_rfte, f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", cod_rf, "", "",
                f'="ReteFuente Base: " & matriz_captura!J{r}', "",
                f'=IF(matriz_captura!H{r}="Devolucion Compra", matriz_captura!L{r}, 0)',
                f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, matriz_captura!L{r})',
                "", f"=matriz_captura!J{r}", 0.0, ""
            ])
            prev_interfaz.append({
                "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": cta_rfte,
                "Tercero NIT": nit_clean, "Cód Imp": cod_rf, "Descripción": f"ReteFuente Base: {base:,.0f}",
                "Débito ($)": rfte if es_nc else 0.0, "Crédito ($)": 0.0 if es_nc else rfte,
                "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
            })

        if rica > 0:
            cod_ri = CODIGOS_IMPUESTO_SIIGO.get(cta_rica, "")
            ws_interfaz.append([
                f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                cta_rica, f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", cod_ri, "", "",
                f'="ReteICA Base: " & matriz_captura!J{r}', "",
                f'=IF(matriz_captura!H{r}="Devolucion Compra", matriz_captura!M{r}, 0)',
                f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, matriz_captura!M{r})',
                "", f"=matriz_captura!J{r}", 0.0, ""
            ])
            prev_interfaz.append({
                "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": cta_rica,
                "Tercero NIT": nit_clean, "Cód Imp": cod_ri, "Descripción": f"ReteICA Base: {base:,.0f}",
                "Débito ($)": rica if es_nc else 0.0, "Crédito ($)": 0.0 if es_nc else rica,
                "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
            })

        if riva > 0:
            ws_interfaz.append([
                f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
                "23670101", f"=matriz_captura!D{r}", 0, "", "", "", "", "", "", "", "", 15, "", "",
                f'="ReteIVA Base: " & matriz_captura!K{r}', "",
                f'=IF(matriz_captura!H{r}="Devolucion Compra", matriz_captura!N{r}, 0)',
                f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, matriz_captura!N{r})',
                "", f"=matriz_captura!K{r}", 0.0, ""
            ])
            prev_interfaz.append({
                "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": "23670101",
                "Tercero NIT": nit_clean, "Cód Imp": 15, "Descripción": "ReteIVA 15%",
                "Débito ($)": riva if es_nc else 0.0, "Crédito ($)": 0.0 if es_nc else riva,
                "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
            })

        extras_sum_val = round(iva_imp + gasto_nd + sum_extra_sii, 2)
        ext_imp = f" + {extras_sum_val}" if extras_sum_val > 0 else ""
        if asume_ret:
            f_deb = f'=IF(matriz_captura!H{r}="Devolucion Compra", matriz_captura!J{r} + matriz_captura!K{r}{ext_imp} - matriz_captura!N{r}, 0)'
            f_cre = f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, matriz_captura!J{r} + matriz_captura!K{r}{ext_imp} - matriz_captura!N{r})'
            cxp_num = round(base + iva + extras_sum_val - riva, 2)
        else:
            f_deb = f'=IF(matriz_captura!H{r}="Devolucion Compra", matriz_captura!J{r} + matriz_captura!K{r}{ext_imp} - matriz_captura!L{r} - matriz_captura!M{r} - matriz_captura!N{r}, 0)'
            f_cre = f'=IF(matriz_captura!H{r}="Devolucion Compra", 0, matriz_captura!J{r} + matriz_captura!K{r}{ext_imp} - matriz_captura!L{r} - matriz_captura!M{r} - matriz_captura!N{r})'
            cxp_num = round(base + iva + extras_sum_val - rfte - rica - riva, 2)

        ws_interfaz.append([
            f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", f"=matriz_captura!C{r}", "COP", 1,
            f"=matriz_captura!O{r}", f"=matriz_captura!D{r}", 0, "", "", "", "",
            f"=matriz_captura!A{r}", f"=matriz_captura!B{r}", 1, f"=matriz_captura!C{r}", "", "", "",
            f'="Fac " & matriz_captura!E{r} & "-" & matriz_captura!F{r}', "", f_deb, f_cre, "", 0.0, 0.0, ""
        ])
        prev_interfaz.append({
            "Tipo": t_comp, "Consecutivo": cons, "Fecha": f_str, "Cuenta": cta_c,
            "Tercero NIT": nit_clean, "Cód Imp": "", "Descripción": f"Fac {pref}-{fac_num}",
            "Débito ($)": cxp_num if es_nc else 0.0, "Crédito ($)": 0.0 if es_nc else cxp_num,
            "Factura Ref": fn_item, "Origen": "📄 Causación Hoja 2"
        })
        fila_r += 1

    # Hoja 3: Parametrización Oficial
    ws_params = wb.create_sheet(title="Parametrización")
    headers_params = ["Tipo Comprobante", "", "Impuesto", "Siigo_ID", "Tarifa", "Venta", "Compra", "Dev_Venta", "Dev_Compra"]
    ws_params.append(headers_params)
    prev_params = []
    max_len = max(len(COMPROBANTES_SIIGO_OFICIAL), len(IMPUESTOS_SIIGO_OFICIAL))
    for idx_r in range(max_len):
        c_v = COMPROBANTES_SIIGO_OFICIAL[idx_r] if idx_r < len(COMPROBANTES_SIIGO_OFICIAL) else ""
        if idx_r < len(IMPUESTOS_SIIGO_OFICIAL):
            row_p = [c_v, ""] + list(IMPUESTOS_SIIGO_OFICIAL[idx_r])
        else:
            row_p = [c_v, "", "", "", "", "", "", "", ""]
        ws_params.append(row_p)
        prev_params.append(dict(zip(headers_params, [str(x) if x != "" else "" for x in row_p])))

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue(), prev_matriz, prev_interfaz, prev_params


# ==============================================================================
# APLICACION PRINCIPAL PROTEGIDA POR ESCUDO ANTICAIDAS
# ==============================================================================
try:
    if "autenticado" not in st.session_state:
        st.session_state["autenticado"] = False
    if "empresa_activa" not in st.session_state:
        st.session_state["empresa_activa"] = None
    if "proceso_activo" not in st.session_state:
        st.session_state["proceso_activo"] = None

    # --------------------------------------------------------------------------
    # PANTALLA 1: INICIO DE SESION (USUARIO Y CONTRASENA)
    # --------------------------------------------------------------------------
    if not st.session_state["autenticado"]:
        c1, c2, c3 = st.columns([1, 1.4, 1])
        with c2:
            st.markdown("<div style='height:40px;'></div>", unsafe_allow_html=True)
            st.markdown("""
            <div class="card-box" style="text-align:center; border-top:5px solid #2563eb;">
                <span class="badge-active">EDICIÓN EJECUTIVA v2.0 · ALTA CAPACIDAD</span>
                <h2 style="margin:12px 0 4px 0; color:#0f172a;">📊 Cuentas Tuquiz</h2>
                <p style="color:#64748b; font-size:14px; margin:0;">
                    Plataforma unificada de auditoría DIAN, triangulación aduanera y conexión directa a Siigo Nube
                </p>
            </div>
            """, unsafe_allow_html=True)
            with st.form("form_login_v2"):
                usuario = st.text_input("Usuario o Correo Electrónico:", value="deibydaza2014@gmail.com")
                password = st.text_input("Contraseña:", type="password", value="123456")
                if st.form_submit_button("🚀 Ingresar al Ecosistema Contable", type="primary", use_container_width=True):
                    if usuario.strip() and password.strip():
                        st.session_state["autenticado"] = True
                        st.rerun()
                    else:
                        st.error("Por favor ingresa tu usuario y contraseña.")
        st.stop()

    # --------------------------------------------------------------------------
    # PANTALLA 2: DIRECTORIO DE EMPRESAS (INDUMAQ + BOTON AGREGAR EMPRESA)
    # --------------------------------------------------------------------------
    if not st.session_state["empresa_activa"]:
        c_h1, c_h2 = st.columns([4, 1])
        with c_h1:
            st.title("🏢 Selección de Empresa (Multi-Empresa Escalable)")
            st.caption("Cada empresa guarda sus facturas, PDFs y memoria contable en su propia carpeta aislada en disco (0 saturación de RAM).")
        with c_h2:
            st.write("")
            if st.button("🔒 Cerrar Sesión", use_container_width=True):
                st.session_state["autenticado"] = False
                st.rerun()

        empresas = cargar_empresas_registradas()
        cols_e = st.columns(2)
        for i, emp in enumerate(empresas):
            with cols_e[i % 2]:
                st.markdown(f"""
                <div class="card-box" style="border-left:5px solid #2563eb;">
                    <div style="display:flex; justify-content:space-between; align-items:center;">
                        <h3 style="margin:0; color:#0f172a;">🏢 {emp['nombre']}</h3>
                        <span class="{emp.get('badge', 'badge-active')}">{emp.get('estado', 'ACTIVA')}</span>
                    </div>
                    <p style="margin:8px 0 2px 0; color:#475569;"><b>NIT:</b> {emp['nit']} · <b>Régimen:</b> {emp.get('regimen', 'Responsable de IVA')}</p>
                    <p style="margin:2px 0 8px 0; color:#64748b; font-size:13.5px;">{emp.get('actividad', 'Comercio y Servicios')}</p>
                </div>
                """, unsafe_allow_html=True)
                if st.button(f"➡️ Ingresar a {emp['nombre']}", key=f"btn_emp_{i}", type="primary", use_container_width=True):
                    liberar_memoria_cambio_empresa()
                    st.session_state["empresa_activa"] = emp
                    st.session_state["proceso_activo"] = None
                    st.rerun()

        st.markdown("---")
        with st.expander("➕ Agregar Nueva Empresa al Ecosistema (Espacio Aislado en Disco)", expanded=False):
            with st.form("form_agregar_empresa_v2"):
                ce1, ce2 = st.columns(2)
                with ce1:
                    nom_ne = st.text_input("Razón Social de la Empresa:", placeholder="Ej. COMERCIALIZADORA XYZ SAS")
                    nit_ne = st.text_input("NIT (con dígito de verificación):", placeholder="Ej. 900.123.456-7")
                with ce2:
                    act_ne = st.text_input("Actividad Económica Principal:", value="Comercio y Servicios")
                    reg_ne = st.selectbox("Régimen Tributario:", [
                        "Responsable de IVA (O-48)",
                        "Gran Contribuyente (O-13)",
                        "Autorretenedor (O-15)",
                        "Gran Contribuyente y Autorretenedor (O-13;O-15)",
                        "Régimen Simple (O-47)",
                    ])
                if st.form_submit_button("💾 Registrar y Activar Empresa", type="primary"):
                    if nom_ne.strip() and nit_ne.strip():
                        guardar_nueva_empresa({
                            "nombre": nom_ne.strip().upper(),
                            "nit": nit_ne.strip(),
                            "actividad": act_ne.strip() or "Comercio General",
                            "regimen": reg_ne,
                            "es_gran_contribuyente": "O-13" in reg_ne,
                            "es_autorretenedor": "O-15" in reg_ne,
                            "estado": "ACTIVA",
                            "badge": "badge-active",
                        })
                        st.success(f"✅ Empresa {nom_ne.strip().upper()} registrada con éxito.")
                        st.rerun()
                    else:
                        st.warning("Ingresa Razón Social y NIT.")
        st.stop()

    empresa = st.session_state["empresa_activa"]

    # --------------------------------------------------------------------------
    # PANTALLA 3: PANEL CPA (COMPRAS Y VENTAS + BOTON AGREGAR MAS MODULOS)
    # --------------------------------------------------------------------------
    if not st.session_state["proceso_activo"]:
        c_p1, c_p2, c_p3 = st.columns([3.2, 1.2, 1.1])
        with c_p1:
            st.title(f"📊 Panel CPA — {empresa['nombre']}")
            st.caption(f"NIT: {empresa['nit']} | Selecciona el módulo contable (Compras o Ventas) o agrega nuevos módulos:")
        with c_p2:
            st.write("")
            if st.button("🏢 Cambiar de Empresa", use_container_width=True):
                liberar_memoria_cambio_empresa()
                st.session_state["empresa_activa"] = None
                st.session_state["proceso_activo"] = None
                st.rerun()
        with c_p3:
            st.write("")
            if st.button("🔒 Cerrar Sesión", use_container_width=True):
                liberar_memoria_cambio_empresa()
                st.session_state["autenticado"] = False
                st.session_state["empresa_activa"] = None
                st.rerun()

        modulos = cargar_modulos_cpa()
        cols_m = st.columns(2)
        for idx, mod in enumerate(modulos):
            with cols_m[idx % 2]:
                st.markdown(f"""
                <div class="card-box">
                    <div style="display:flex; justify-content:space-between; align-items:center;">
                        <h3 style="margin:0; color:#0f172a;">{mod['titulo']}</h3>
                        <span class="{mod.get('badge', 'badge-active')}">{mod.get('estado', 'ACTIVO')}</span>
                    </div>
                    <p style="margin:10px 0 6px 0; color:#475569; font-size:14px;">{mod['desc']}</p>
                </div>
                """, unsafe_allow_html=True)
                if mod.get("estado") == "ACTIVO":
                    if st.button(f"🚀 Entrar a {mod['titulo']}", key=f"btn_mod_{idx}", type="primary", use_container_width=True):
                        st.session_state["proceso_activo"] = mod["id"]
                        st.rerun()
                else:
                    st.button(f"En Construcción ({mod.get('estado')})", key=f"btn_mod_{idx}", disabled=True, use_container_width=True)

        st.markdown("---")
        with st.expander("➕ Agregar Nuevo Módulo al Panel CPA (Nómina, Bancos, Impuestos, Cierre Fiscal)", expanded=False):
            with st.form("form_nuevo_mod_cpa"):
                cm1, cm2 = st.columns(2)
                with cm1:
                    nom_m = st.text_input("Nombre del Módulo:", placeholder="Ej. Nómina Electrónica / Conciliación Bancaria")
                with cm2:
                    est_m = st.selectbox("Estado:", ["ACTIVO", "PRÓXIMAMENTE"])
                desc_m = st.text_input("Descripción breve:", value="Módulo contable integrado con DIAN y Siigo Nube.")
                if st.form_submit_button("💾 Agregar Módulo CPA", type="primary"):
                    if nom_m.strip():
                        guardar_nuevo_modulo_cpa({
                            "id": re.sub(r"[^a-z0-9]", "_", nom_m.lower()),
                            "titulo": f"📌 {nom_m.strip()}",
                            "desc": desc_m.strip(),
                            "estado": est_m,
                            "badge": "badge-active" if est_m == "ACTIVO" else "badge-next",
                        })
                        st.success(f"✅ Módulo '{nom_m.strip()}' agregado.")
                        st.rerun()
        st.stop()

    # --------------------------------------------------------------------------
    # PANTALLA 4: BARRA DE COMANDO EJECUTIVA + LAS 4 PESTANAS
    # --------------------------------------------------------------------------
    emp_dir = get_empresa_dir(empresa)
    pdf_store_raw = DiskBackedPDFStore(os.path.join(emp_dir, "pdfs_raw"))
    pdf_store_unlocked = DiskBackedPDFStore(os.path.join(emp_dir, "pdfs_unlocked"))

    # Auto-cargar estado guardado en disco de esta empresa si existe (y no se limpió manualmente)
    if "df_procesado" not in st.session_state and not st.session_state.get("_usuario_limpio_sesion"):
        cargar_estado_desde_disco(empresa)

    ram_mb = obtener_uso_ram_mb()
    pct_libre = max(20, min(95, int(100 - (ram_mb / 10.24))))
    df_cur_top = st.session_state.get("df_procesado")
    n_facs_top = len(df_cur_top) if isinstance(df_cur_top, pd.DataFrame) else 0
    lote_nom = st.session_state.get("excel_nombre", "Mesa Limpia — Lista para Nuevas Facturas") if n_facs_top > 0 else "Mesa Limpia — Lista para Nuevas Facturas"
    ult_save = st.session_state.get("_ultimo_guardado_manual") or "Bóveda en Disco Activa"

    st.markdown(f"""
    <div class="cmd-bar">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
            <div>
                <span style="background:#3b82f6; color:#fff; font-size:11px; font-weight:700; padding:3px 9px; border-radius:20px;">{empresa['nombre']} · {st.session_state['proceso_activo'].upper()}</span>
                <span style="font-size:16px; font-weight:700; margin-left:10px;">📂 {lote_nom} ({n_facs_top} facturas)</span>
                <span style="font-size:12.5px; color:#94a3b8; margin-left:10px;">| 💾 {ult_save}</span>
            </div>
            <div>
                <span style="background:#064e3b; color:#6ee7b7; border:1px solid #059669; font-size:12px; font-weight:600; padding:4px 12px; border-radius:20px;">
                    🟢 RAM Libre: {pct_libre}% ({ram_mb:.0f} MB) · PDFs en Disco: {pdf_store_unlocked.count()}
                </span>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    c_b1, c_b2, c_b3, c_b4, c_b5 = st.columns([1.1, 1.2, 1.4, 1.5, 1.1])
    with c_b1:
        if st.button("⬅️ Panel CPA", use_container_width=True):
            st.session_state["proceso_activo"] = None
            st.rerun()
    with c_b2:
        if st.button("💾 Guardar Avance", use_container_width=True):
            if guardar_estado_en_disco(empresa):
                st.toast("✅ Avance guardado en disco.")
                st.rerun()
            else:
                st.toast("Primero carga un lote de facturas en la Pestaña 1.")
    with c_b3:
        if n_facs_top > 0:
            st.download_button(
                "🛡️ Bajar Respaldo (.indumaq)",
                data=generar_respaldo_indumaq_bytes(empresa),
                file_name=f"Respaldo_{nit_limpio(empresa['nit'])}.indumaq",
                mime="application/zip",
                use_container_width=True,
            )
        else:
            st.button("🛡️ Respaldo (.indumaq)", disabled=True, use_container_width=True)
    with c_b4:
        if st.button("🆕 Liberar Espacio / Nuevo Mes", use_container_width=True, help="Limpia la mesa actual para subir un nuevo lote de facturas sin saturar memoria."):
            st.session_state["_usuario_limpio_sesion"] = True
            liberar_memoria_cambio_empresa()
            pdf_store_raw.clear()
            pdf_store_unlocked.clear()
            st.toast("🧹 Mesa limpia y lista para tus nuevas facturas.")
            st.rerun()
    with c_b5:
        if st.button("🧹 Limpiar RAM", use_container_width=True):
            forzar_liberacion_ram()
            st.toast("🧹 RAM optimizada.")
            st.rerun()

    c_ex1, c_ex2 = st.columns(2)
    with c_ex1:
        with st.expander("🎓 Tutorial Rápido de 1 Minuto (Guía para cualquier Contador)", expanded=False):
            st.markdown("""
            1. **Pestaña 1 (Carga y Cuadro Maestro):** Sube el Excel/Token DIAN y los PDFs (o solo los PDFs). Desbloquea y descarga el ZIP de PDFs, marca con `✅` qué facturas SÍ se contabilizan y asigna `Tipo Doc` y `Consecutivo`.
            2. **Pestaña 2 (Auditoría y Edición):** Revisa cada factura con su **PDF Oficial DIAN** y **concepto redactado**. Si algo quedó mal, edita ahí mismo Régimen, Cuentas PUC, Retenciones o Impuestos Asumidos y presiona **✅➡️ Aprobar y Pasar a Siguiente**.
            3. **Pestaña 3 (Triangulación Aduanera):** Cruza las facturas de **Agentes de Importación** contra los terceros (**DHL, Agencia, Puerto**), elige si la diferencia va a **Pestaña 2**, **Inventario en Tránsito (`14650501`)** o **No Deducible (`53950501`)** y bloquea con **🔒 Validar Paquete**.
            4. **Pestaña 4 (Planilla Siigo 3 Hojas):** Descarga el Excel oficial: **Hoja 1 (`matriz_captura`)** lleva **1 sola línea por factura**, **Hoja 2 (`interfaz_siigo`)** baja las **27 columnas de toda la contabilización** y **Hoja 3 (`Parametrización`)** incluye las tablas oficiales de Siigo.
            """)
    with c_ex2:
        with st.expander("🗂️ Restaurar un Respaldo Previo (.indumaq)", expanded=False):
            upl_resp = st.file_uploader("Sube tu archivo `.indumaq`:", type=["indumaq", "zip"], key="upl_resp_v2")
            if upl_resp is not None:
                if st.button("🚀 Restaurar Respaldo Ahora", type="primary"):
                    if restaurar_respaldo_indumaq(empresa, upl_resp):
                        st.session_state.pop("_usuario_limpio_sesion", None)
                        st.success("✅ Respaldo restaurado.")
                        st.rerun()
                    else:
                        st.error("No se pudo leer el archivo de respaldo.")

    tab1, tab2, tab3, tab4 = st.tabs([
        "1️⃣ Carga DIAN, Desbloqueo PDFs y Cuadro Maestro",
        "2️⃣ Contabilización, Edición y Auditoría",
        "3️⃣ Triangulación (Agentes de Importación)",
        "4️⃣ Exportar Planilla Oficial Siigo (3 Hojas)",
    ])

    # ==========================================================================
    # PESTANA 1: CARGA TOKEN/EXCEL + PDFS (O SOLO PDFS), DESBLOQUEO ZIP Y CUADRO MAESTRO
    # ==========================================================================
    with tab1:
        st.markdown("### 1️⃣ Carga de Documentos DIAN, Desbloqueo de PDFs y Cuadro Maestro")
        st.caption("Sube el reporte Excel/Token de la DIAN junto con los PDFs, o sube **solo los PDFs**. El sistema los examina, clasifica regímenes y cuentas, desbloquea PDFs y arma el cuadro de selección.")

        c_u1, c_u2 = st.columns(2)
        with c_u1:
            archivo_excel = st.file_uploader("1. Reporte Excel / Token DIAN (.xlsx / .xls) — Opcional", type=["xlsx", "xls"], key="upl_excel_dian_v2")
        with c_u2:
            archivos_pdfs = st.file_uploader("2. Facturas en PDF o archivo ZIP consolidado (.pdf / .zip)", type=["pdf", "zip"], accept_multiple_files=True, key="upl_pdfs_dian_v2")

        c_c1, c_c2, c_c3, c_c4 = st.columns(4)
        with c_c1:
            cons_ini_10 = int(st.number_input("Consecutivo Inicial Compras (Tipo 10):", min_value=1, max_value=9999999, value=680, step=1))
        with c_c2:
            cons_ini_17 = int(st.number_input("Consecutivo Inicial Notas Crédito (Tipo 17):", min_value=1, max_value=9999999, value=1, step=1))
        with c_c3:
            cons_ini_14 = int(st.number_input("Consecutivo Inicial Notas Contables (Tipo 14):", min_value=1, max_value=9999999, value=1, step=1))
        with c_c4:
            clave_pdf_extra = st.text_input("Clave PDF extra (opcional):", type="password")

        # 1. Guardar PDFs subidos directamente en disco
        if archivos_pdfs:
            pdf_sig = f"{len(archivos_pdfs)}_" + "_".join(f"{p.name}_{p.size}" for p in archivos_pdfs[:5])
            if st.session_state.get("_ultimo_pdfs_sig") != pdf_sig:
                n_guard = 0
                for p in archivos_pdfs:
                    if p.name.lower().endswith(".zip"):
                        try:
                            with zipfile.ZipFile(io.BytesIO(p.getvalue()), "r") as zin:
                                for zn in zin.namelist():
                                    if zn.lower().endswith(".pdf") and not zn.startswith("__MACOSX"):
                                        bn = os.path.basename(zn)
                                        if bn:
                                            pdf_store_raw.put(bn, zin.read(zn))
                                            n_guard += 1
                        except Exception as ez:
                            st.error(f"Error leyendo ZIP {p.name}: {ez}")
                    elif p.name.lower().endswith(".pdf"):
                        pdf_store_raw.put(p.name, p.getvalue())
                        n_guard += 1
                st.session_state["_ultimo_pdfs_sig"] = pdf_sig
                st.success(f"📑 **{n_guard} PDF(s) guardados en bóveda de disco.**")

        # 2. Procesar Excel DIAN si fue subido
        if archivo_excel is not None:
            ex_sig = f"{archivo_excel.name}_{archivo_excel.size}_{cons_ini_10}_{cons_ini_17}_{cons_ini_14}"
            if st.session_state.get("_ultimo_excel_sig") != ex_sig:
                ex_bytes = archivo_excel.getvalue()
                df_raw = pd.read_excel(io.BytesIO(ex_bytes))
                rojas_idx = detectar_filas_rojas_excel(ex_bytes)
                mem_emp = cargar_memoria_aprendizaje(empresa)

                col_fecha = next((c for c in ["Fecha Emisión", "Fecha Emision", "Fecha", "Fecha de Emisión"] if c in df_raw.columns), df_raw.columns[0])
                df_raw["_fdt"] = pd.to_datetime(df_raw[col_fecha], dayfirst=True, errors="coerce")
                df_raw = df_raw.sort_values(by="_fdt", ascending=True).reset_index(drop=True)

                contadores = {"10": cons_ini_10, "17": cons_ini_17, "14": cons_ini_14, "16": 1}
                filas = []
                for idx, r in df_raw.iterrows():
                    tipo_doc = str(r.get("Tipo de documento") or r.get("Tipo documento") or "Factura electrónica")
                    folio = str(r.get("Folio") or r.get("Factura") or r.get("Factura Num") or f"Doc_{idx+1}").strip()
                    if folio.endswith(".0"):
                        folio = folio[:-2]
                    pref = str(r.get("Prefijo", "") or "").strip()
                    if pref in ("nan", "None"):
                        pref = ""
                    fac_full = f"{pref}-{folio}" if pref else folio
                    f_str = normalizar_fecha_dian(r.get(col_fecha))
                    nit_e = nit_limpio(r.get("NIT Emisor") or r.get("NIT") or "")
                    nom_e = str(r.get("Nombre Emisor") or r.get("Proveedor (Emisor)") or r.get("Proveedor") or "Proveedor").strip()
                    iva = float(pd.to_numeric(r.get("IVA", 0.0), errors="coerce") or 0.0)
                    tot = float(pd.to_numeric(r.get("Total", 0.0), errors="coerce") or 0.0)
                    base = round(tot - iva, 2) if tot > 0 else float(pd.to_numeric(r.get("Base", 0.0), errors="coerce") or 0.0)
                    col_cufe = next((c for c in df_raw.columns if any(k in str(c).lower() for k in ["cufe", "token", "uuid", "cude"])), None)
                    cufe_v = str(r.get(col_cufe, "") or "").strip() if col_cufe else ""
                    col_reg = next((c for c in df_raw.columns if any(k in str(c).lower() for k in ["régimen", "regimen", "responsabilidad"])), None)
                    reg_v = str(r.get(col_reg, "") or "").strip() if col_reg else ""

                    clas = clasificar_factura_colombia(nit_e, nom_e, base, iva, tipo_doc, reg_v, empresa, mem_emp)
                    tc = clas["Tipo Comp"]
                    cons = contadores.get(tc, 1)
                    contadores[tc] = cons + 1
                    es_roja = idx in rojas_idx
                    nom_pdf = f"Comp_{tc}-{cons}_{re.sub(r'[^a-zA-Z0-9]', '', fac_full)}_{re.sub(r'[^a-zA-Z0-9]', '', nom_e)[:15]}.pdf"

                    filas.append({
                        "Contabilizar": True,
                        "No Contabilizar": False,
                        "Aprobada Hoja 2": False,
                        "Ya Registrada": es_roja,
                        "Tipo Comp": tc,
                        "Consecutivo": cons,
                        "Comprobante Siigo": f"Comp {tc}-{cons}",
                        "Fecha": f_str,
                        "Prefijo": pref,
                        "Folio": folio,
                        "Factura": fac_full,
                        "Proveedor": nom_e,
                        "NIT Emisor": nit_e,
                        "Base": base,
                        "IVA": iva,
                        "IVA 5%": 0.0,
                        "INC / Otros Impuestos": 0.0,
                        "IVA Importación": 0.0,
                        "Total": tot,
                        "Neto a Pagar": round(tot - clas["ReteFuente"] - clas["ReteICA"] - clas["ReteIVA"], 2),
                        "CUFE": cufe_v,
                        "Soporte PDF Renombrado": nom_pdf,
                        **clas,
                    })
                st.session_state["df_procesado"] = normalizar_df_procesado(pd.DataFrame(filas))
                st.session_state["excel_nombre"] = archivo_excel.name
                st.session_state["_ultimo_excel_sig"] = ex_sig
                st.session_state.pop("_usuario_limpio_sesion", None)
                st.session_state.pop("_siigo_cache_sig", None)
                guardar_estado_en_disco(empresa)
                st.success(f"✅ Reporte `{archivo_excel.name}` procesado: **{len(filas)} facturas clasificadas cronológicamente.**")
                st.rerun()

        # 3. Botón para procesar SOLO PDFs si no subió Excel
        if pdf_store_raw.count() > 0 and ("df_procesado" not in st.session_state or st.session_state["df_procesado"] is None or st.session_state["df_procesado"].empty):
            if st.button(f"⚡ Examinar y Contabilizar los {pdf_store_raw.count()} PDFs Subidos (Sin Excel)", type="primary", use_container_width=True):
                mem_emp = cargar_memoria_aprendizaje(empresa)
                filas_pdf = []
                c_10 = cons_ini_10
                for idx_p, fn_p in enumerate(pdf_store_raw.list_files()):
                    raw_b = pdf_store_raw.get(fn_p)
                    un_b, _ = desbloquear_pdf_bytes(raw_b, nit_receptor=empresa["nit"], clave_extra=clave_pdf_extra)
                    txts = extraer_texto_pdf_bytes(un_b)
                    full_t = "\n".join(txts)
                    m_nit = re.search(r"NIT[:\s]*([0-9\.]{6,15})", full_t, re.I)
                    nit_em = nit_limpio(m_nit.group(1)) if m_nit else "800000000"
                    reg_p = escanear_regimen_texto_pdf(full_t, nit_em)
                    m_tot = re.search(r"TOTAL\s*(?:FACTURA|A\s*PAGAR)?[^\d]{0,20}([\d\.,]{4,20})", full_t, re.I)
                    tot_v = 0.0
                    if m_tot:
                        s_num = m_tot.group(1).replace(".", "").replace(",", ".")
                        try:
                            tot_v = float(s_num)
                        except Exception:
                            tot_v = 0.0
                    base_v = round(tot_v / 1.19, 2) if tot_v > 0 else 0.0
                    iva_v = round(tot_v - base_v, 2) if tot_v > 0 else 0.0
                    nom_em = os.path.splitext(fn_p)[0][:32]
                    clas = clasificar_factura_colombia(nit_em, nom_em, base_v, iva_v, "Factura electrónica", reg_p, empresa, mem_emp)
                    tc = clas["Tipo Comp"]
                    nom_out = f"Comp_{tc}-{c_10}_{re.sub(r'[^a-zA-Z0-9]', '', nom_em)[:18]}.pdf"
                    pdf_store_unlocked.put(nom_out, un_b)
                    filas_pdf.append({
                        "Contabilizar": True, "No Contabilizar": False, "Aprobada Hoja 2": False, "Ya Registrada": False,
                        "Tipo Comp": tc, "Consecutivo": c_10, "Comprobante Siigo": f"Comp {tc}-{c_10}",
                        "Fecha": datetime.date.today().strftime("%d/%m/%Y"), "Prefijo": "FE", "Folio": str(c_10),
                        "Factura": f"FE-{c_10}", "Proveedor": nom_em, "NIT Emisor": nit_em,
                        "Base": base_v, "IVA": iva_v, "IVA 5%": 0.0, "INC / Otros Impuestos": 0.0, "IVA Importación": 0.0,
                        "Total": tot_v, "Neto a Pagar": round(tot_v - clas["ReteFuente"] - clas["ReteICA"], 2),
                        "CUFE": "", "Soporte PDF Renombrado": nom_out, **clas,
                    })
                    c_10 += 1
                if filas_pdf:
                    st.session_state["df_procesado"] = normalizar_df_procesado(pd.DataFrame(filas_pdf))
                    st.session_state["excel_nombre"] = "Lote_Extraido_Desde_PDFs.xlsx"
                    st.session_state.pop("_usuario_limpio_sesion", None)
                    guardar_estado_en_disco(empresa)
                    st.success(f"✅ {len(filas_pdf)} PDFs desbloqueados, examinados y contabilizados.")
                    st.rerun()

        # 4. Apartado de Desbloqueo y Descarga Masiva de PDFs en ZIP
        if pdf_store_raw.count() > 0 or pdf_store_unlocked.count() > 0:
            st.markdown("---")
            st.markdown("#### 🔓 Apartado de Desbloqueo, Escaneo de Regímenes y Descarga ZIP de PDFs")
            c_pdf1, c_pdf2 = st.columns(2)
            with c_pdf1:
                if st.button(f"🔓 Desbloquear, Vincular y Escanear {pdf_store_raw.count()} PDFs", type="primary", use_container_width=True):
                    df_ref = st.session_state.get("df_procesado")
                    nits_em = df_ref["NIT Emisor"].dropna().unique().tolist() if isinstance(df_ref, pd.DataFrame) and not df_ref.empty else []
                    ok_cnt = 0
                    reg_upd = 0
                    prog = st.progress(0.0, text="Desbloqueando PDFs...")
                    raw_list = pdf_store_raw.list_files()
                    for idx_f, fn_r in enumerate(raw_list):
                        prog.progress((idx_f + 1) / max(1, len(raw_list)), text=f"Procesando {fn_r[:28]}...")
                        b_raw = pdf_store_raw.get(fn_r)
                        b_un, _ = desbloquear_pdf_bytes(b_raw, nit_receptor=empresa["nit"], clave_extra=clave_pdf_extra, nits_emisores=nits_em)
                        txts = extraer_texto_pdf_bytes(b_un)
                        t_clean = re.sub(r"[\s\-]", "", "\n".join(txts)).upper()
                        nom_final = fn_r
                        if isinstance(df_ref, pd.DataFrame) and not df_ref.empty:
                            for r_i, r_row in df_ref.iterrows():
                                fac_k = re.sub(r"[\s\-]", "", str(r_row.get("Factura", ""))).upper()
                                fol_k = re.sub(r"[\s\-]", "", str(r_row.get("Folio", ""))).upper()
                                if (len(fac_k) >= 4 and fac_k in t_clean) or (len(fol_k) >= 4 and fol_k in t_clean and nit_limpio(r_row.get("NIT Emisor", "")) in t_clean):
                                    nom_final = str(r_row.get("Soporte PDF Renombrado") or fn_r)
                                    reg_det = escanear_regimen_texto_pdf("\n".join(txts), r_row.get("NIT Emisor"))
                                    if reg_det and reg_det != r_row.get("Régimen Fiscal Emisor") and not bool(r_row.get("Editada Manualmente", False)):
                                        df_ref.at[r_i, "Régimen Fiscal Emisor"] = reg_det
                                        clas_n = clasificar_factura_colombia(
                                            r_row["NIT Emisor"], r_row["Proveedor"], r_row["Base"], r_row["IVA"],
                                            r_row["Operacion"], reg_det, empresa, cargar_memoria_aprendizaje(empresa)
                                        )
                                        df_ref.at[r_i, "ReteFuente"] = clas_n["ReteFuente"]
                                        df_ref.at[r_i, "ReteICA"] = clas_n["ReteICA"]
                                        df_ref.at[r_i, "Cta ReteFuente"] = clas_n["Cta ReteFuente"]
                                        df_ref.at[r_i, "Cta ReteICA"] = clas_n["Cta ReteICA"]
                                        reg_upd += 1
                                    break
                        pdf_store_unlocked.put(nom_final, b_un)
                        ok_cnt += 1
                    if isinstance(df_ref, pd.DataFrame) and not df_ref.empty:
                        st.session_state["df_procesado"] = normalizar_df_procesado(df_ref)
                        guardar_estado_en_disco(empresa)
                    st.success(f"✅ **{ok_cnt} PDFs desbloqueados y guardados** ({reg_upd} regímenes fiscales actualizados desde el PDF).")
                    st.rerun()
            with c_pdf2:
                if pdf_store_unlocked.count() > 0:
                    if st.checkbox(f"📦 Preparar ZIP con los {pdf_store_unlocked.count()} PDFs Desbloqueados", value=False, key="chk_zip_pdfs_v2"):
                        zbuf = io.BytesIO()
                        with zipfile.ZipFile(zbuf, "w", compression=zipfile.ZIP_STORED) as zout:
                            for fn_u in pdf_store_unlocked.list_files():
                                b_u = pdf_store_unlocked.get(fn_u)
                                if b_u:
                                    zout.writestr(fn_u, b_u)
                        zbuf.seek(0)
                        st.download_button(
                            f"⬇️ Descargar ZIP ({pdf_store_unlocked.count()} PDFs Desbloqueados)",
                            data=zbuf.getvalue(),
                            file_name=f"PDFs_Desbloqueados_{nit_limpio(empresa['nit'])}.zip",
                            mime="application/zip",
                            use_container_width=True,
                        )

        # 5. CUADRO MAESTRO DE CONTROL (SELECCION SI/NO + TIPO DOC + CONSECUTIVO)
        if "df_procesado" in st.session_state and isinstance(st.session_state["df_procesado"], pd.DataFrame) and not st.session_state["df_procesado"].empty:
            df_p = normalizar_df_procesado(st.session_state["df_procesado"])
            st.session_state["df_procesado"] = df_p
            st.markdown("---")
            st.markdown("#### 📋 Cuadro Maestro de Control: Selección (Sí/No), Tipo de Documento y Consecutivo")

            n_si = int(df_p["Contabilizar"].sum())
            n_no = int((~df_p["Contabilizar"]).sum())
            n_apr = int(df_p["Aprobada Hoja 2"].sum())
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Total Facturas", len(df_p))
            k2.metric("✅ Sí Contabilizan", n_si)
            k3.metric("🚫 No Contabilizan", n_no)
            k4.metric("✅ Aprobadas Hoja 2", n_apr)

            with st.expander("⚙️ Herramienta Rápida: Asignar Tipo de Documento y Numerar Consecutivos en Bloque", expanded=False):
                cb1, cb2, cb3, cb4 = st.columns([1.6, 1.1, 1.3, 1.4])
                with cb1:
                    sel_td = st.selectbox("Tipo de Documento Siigo:", ["10 - Factura de Compra", "16 - FACTURAS DE COMPRA (2)", "17 - NOTA CREDITO DE COMPRA", "14 - Nota de Contabilidad", "Otro"], key="sel_td_blk_v2")
                    cod_td = st.text_input("Código Tipo Doc:", value="10", key="txt_td_blk_v2").strip() if sel_td == "Otro" else sel_td.split(" - ")[0].strip()
                with cb2:
                    c_ini_blk = int(st.number_input("Consecutivo Inicial:", min_value=1, max_value=9999999, value=cons_ini_10, step=1, key="num_ci_blk_v2"))
                with cb3:
                    alc_blk = st.radio("Aplicar a:", ["Solo Sí Contabilizar", "Todas las filas"], key="rad_alc_blk_v2")
                with cb4:
                    st.write("")
                    if st.button("🔢 Numerar en Bloque", type="primary", use_container_width=True):
                        curr = c_ini_blk
                        for i_r, r_r in df_p.iterrows():
                            if "Solo" in alc_blk and not bool(r_r["Contabilizar"]):
                                continue
                            df_p.at[i_r, "Tipo Comp"] = cod_td
                            df_p.at[i_r, "Consecutivo"] = curr
                            df_p.at[i_r, "Comprobante Siigo"] = f"Comp {cod_td}-{curr}"
                            curr += 1
                        st.session_state["df_procesado"] = df_p
                        st.session_state.pop("_siigo_cache_sig", None)
                        st.session_state["_h1_editor_ver"] = st.session_state.get("_h1_editor_ver", 0) + 1
                        guardar_estado_en_disco(empresa)
                        st.success(f"✅ Tipo `{cod_td}` numerado desde {c_ini_blk} hasta {curr - 1}.")
                        st.rerun()

                cs1, cs2 = st.columns(2)
                with cs1:
                    if st.button("✅ Marcar TODAS como Sí Contabilizar", use_container_width=True):
                        df_p["Contabilizar"] = True
                        df_p["No Contabilizar"] = False
                        st.session_state["facturas_no_contabilizar"] = set()
                        st.session_state["df_procesado"] = df_p
                        st.session_state["_h1_editor_ver"] = st.session_state.get("_h1_editor_ver", 0) + 1
                        guardar_estado_en_disco(empresa)
                        st.rerun()
                with cs2:
                    if st.button("🚫 Excluir Facturas Marcadas en Rojo (Ya Registradas)", use_container_width=True):
                        df_p["No Contabilizar"] = df_p["Ya Registrada"].astype(bool)
                        df_p["Contabilizar"] = ~df_p["No Contabilizar"]
                        st.session_state["facturas_no_contabilizar"] = set(df_p[df_p["No Contabilizar"]]["Factura"].astype(str))
                        st.session_state["df_procesado"] = df_p
                        st.session_state["_h1_editor_ver"] = st.session_state.get("_h1_editor_ver", 0) + 1
                        guardar_estado_en_disco(empresa)
                        st.rerun()

            cols_h1 = ["Contabilizar", "Tipo Comp", "Consecutivo", "Comprobante Siigo", "Fecha", "Factura", "Proveedor", "NIT Emisor", "Régimen Fiscal Emisor", "Cta Principal", "Base", "IVA", "ReteFuente", "ReteICA", "Total", "Aprobada Hoja 2"]
            df_ed_in = df_p[cols_h1].copy()
            df_ed_out = st.data_editor(
                df_ed_in,
                column_config={
                    "Contabilizar": st.column_config.CheckboxColumn("✅ Contabilizar", default=True),
                    "Tipo Comp": st.column_config.TextColumn("📄 Tipo Doc"),
                    "Consecutivo": st.column_config.NumberColumn("🔢 Consecutivo", step=1, format="%d"),
                    "Aprobada Hoja 2": st.column_config.CheckboxColumn("Aprobada H2", disabled=True),
                    "Base": st.column_config.NumberColumn("Base ($)", format="$%.2f"),
                    "IVA": st.column_config.NumberColumn("IVA ($)", format="$%.2f"),
                    "ReteFuente": st.column_config.NumberColumn("ReteFuente ($)", format="$%.2f"),
                    "ReteICA": st.column_config.NumberColumn("ReteICA ($)", format="$%.2f"),
                    "Total": st.column_config.NumberColumn("Total ($)", format="$%.2f"),
                },
                disabled=[c for c in cols_h1 if c not in ("Contabilizar", "Tipo Comp", "Consecutivo")],
                use_container_width=True,
                hide_index=True,
                num_rows="fixed",
                key=f"ed_cuadro_h1_v{st.session_state.get('_h1_editor_ver', 0)}",
            )

            if st.button("💾 Guardar Selección (Sí/No), Tipo Doc y Consecutivos -> Sincronizar Hojas 2, 3 y 4", type="primary", use_container_width=True):
                excl_set = set()
                for idx_e in df_ed_out.index:
                    si_c = bool(df_ed_out.at[idx_e, "Contabilizar"])
                    td_n = str(df_ed_out.at[idx_e, "Tipo Comp"]).strip() or "10"
                    cs_n = int(df_ed_out.at[idx_e, "Consecutivo"])
                    df_p.at[idx_e, "Contabilizar"] = si_c
                    df_p.at[idx_e, "No Contabilizar"] = not si_c
                    df_p.at[idx_e, "Tipo Comp"] = td_n
                    df_p.at[idx_e, "Consecutivo"] = cs_n
                    df_p.at[idx_e, "Comprobante Siigo"] = f"Comp {td_n}-{cs_n}"
                    if not si_c:
                        excl_set.add(str(df_p.at[idx_e, "Factura"]).strip())
                st.session_state["facturas_no_contabilizar"] = excl_set
                st.session_state["df_procesado"] = df_p
                st.session_state.pop("_siigo_cache_sig", None)
                guardar_estado_en_disco(empresa)
                st.success("✅ Cuadro Maestro guardado y sincronizado con las Hojas 2, 3 y 4.")
                st.rerun()
        else:
            st.info("👆 Sube tu nuevo reporte Excel de la DIAN y/o tus archivos PDF arriba para empezar a contabilizar.")

    # ==========================================================================
    # PESTANA 2: CONTABILIZACION, EDICION (REGIMEN, CUENTAS, RETENCIONES, ASUMIDOS) Y AUDITORIA
    # ==========================================================================
    with tab2:
        st.markdown("### 2️⃣ Contabilización, Edición y Auditoría Factura por Factura")
        if "df_procesado" in st.session_state and isinstance(st.session_state["df_procesado"], pd.DataFrame) and not st.session_state["df_procesado"].empty:
            df_p = normalizar_df_procesado(st.session_state["df_procesado"])
            st.session_state["df_procesado"] = df_p

            ver_excl = st.checkbox("Mostrar también las facturas marcadas como 'No Contabilizar'", value=False, key="chk_ver_excl_h2")
            df_h2_list = df_p if ver_excl else df_p[df_p["Contabilizar"]].copy()

            if df_h2_list.empty:
                st.warning("No hay facturas marcadas como 'Sí Contabilizar' en la Hoja 1.")
            else:
                etiquetas = []
                etq_to_idx = {}
                for r_i, r_row in df_h2_list.iterrows():
                    st_ic = "✅" if bool(r_row["Aprobada Hoja 2"]) else "⏳"
                    etq = f"{st_ic} {r_row['Comprobante Siigo']} | Fac {r_row['Factura']} — {str(r_row['Proveedor'])[:28]} (${r_row['Total']:,.0f})"
                    etiquetas.append(etq)
                    etq_to_idx[etq] = r_i

                cur_idx_sel = st.session_state.get("h2_idx_actual", df_h2_list.index[0])
                if cur_idx_sel not in df_h2_list.index:
                    cur_idx_sel = df_h2_list.index[0]
                pos_def = list(df_h2_list.index).index(cur_idx_sel)

                # Sincronizar el selectbox antes de instanciarlo si se navegó con Ant., Sig. o Aprobar y Pasar a Siguiente
                if st.session_state.pop("_h2_nav_sync", False) or st.session_state.get("sel_fac_h2_v2") not in etiquetas:
                    st.session_state["sel_fac_h2_v2"] = etiquetas[pos_def]

                c_nav1, c_nav2, c_nav3 = st.columns([3.5, 0.7, 0.7])
                with c_nav1:
                    sel_etq = st.selectbox("Selecciona la factura a revisar y editar:", etiquetas, key="sel_fac_h2_v2")
                    r_idx = etq_to_idx[sel_etq]
                    st.session_state["h2_idx_actual"] = r_idx
                    pos_def = list(df_h2_list.index).index(r_idx)
                with c_nav2:
                    st.write("")
                    if st.button("⬅️ Ant.", use_container_width=True, disabled=(pos_def == 0)):
                        st.session_state["h2_idx_actual"] = list(df_h2_list.index)[pos_def - 1]
                        st.session_state["_h2_nav_sync"] = True
                        st.rerun()
                with c_nav3:
                    st.write("")
                    if st.button("Sig. ➡️", use_container_width=True, disabled=(pos_def >= len(df_h2_list) - 1)):
                        st.session_state["h2_idx_actual"] = list(df_h2_list.index)[pos_def + 1]
                        st.session_state["_h2_nav_sync"] = True
                        st.rerun()

                fac_sel = df_p.loc[r_idx]
                fac_num_str = str(fac_sel["Factura"]).strip()
                asientos_map = st.session_state.setdefault("asientos_triangulacion_por_factura", {})
                tiene_as_custom = fac_num_str in asientos_map and isinstance(asientos_map[fac_num_str], pd.DataFrame) and not asientos_map[fac_num_str].empty

                st.info(f"📝 **Concepto Contable Redactado:** {redactar_dictamen_contable(fac_sel, es_triang=tiene_as_custom)}")

                col_iz, col_de = st.columns([1.25, 1.0])
                with col_iz:
                    df_asiento = asientos_map[fac_num_str].copy() if tiene_as_custom else obtener_asiento_contable_hoja2(fac_sel)
                    st.markdown("#### ⚖️ Asiento Contable (Partida Doble)")
                    st.dataframe(df_asiento, use_container_width=True, hide_index=True)
                    sd = float(pd.to_numeric(df_asiento["Débito ($)"], errors="coerce").fillna(0.0).sum())
                    sc = float(pd.to_numeric(df_asiento["Crédito ($)"], errors="coerce").fillna(0.0).sum())
                    st.caption(f"**Total Débito:** `${sd:,.2f}` | **Total Crédito:** `${sc:,.2f}` | **Diferencia:** `${abs(sd - sc):,.2f}`")

                    # PANEL DE EDICION DE REGIMEN, CUENTAS, RETENCIONES, IVA IMPORTACION, NO DEDUCIBLES Y OTRAS CUENTAS
                    with st.expander("✏️ Editar Régimen, Cuentas PUC, Retenciones e Impuestos Asumidos", expanded=True):
                        c_e1, c_e2 = st.columns(2)
                        with c_e1:
                            reg_opts = ["O-48 (Responsable IVA)", "O-13;O-15 (Gran Contrib. y Autorretenedor)", "O-15 (Autorretenedor)", "O-13 (Gran Contribuyente)", "O-47 (Régimen Simple)"]
                            reg_cur = str(fac_sel.get("Régimen Fiscal Emisor", "O-48"))
                            reg_def = next((i for i, o in enumerate(reg_opts) if reg_cur.split()[0] in o), 0)
                            n_reg = st.selectbox("Régimen Fiscal Emisor:", reg_opts, index=reg_def, key=f"reg_h2_{r_idx}")
                            _k_cp = f"cp_h2_{r_idx}"
                            if _k_cp not in st.session_state:
                                st.session_state[_k_cp] = str(fac_sel["Cta Principal"])
                            _puc_opts = ["— Elegir cuenta rápida (Costo / Gasto / Mant. / Servicio) —"] + [lbl for _, lbl in CATALOGO_CUENTAS_PUC_RAPIDO]
                            _puc_map = {lbl: cod for cod, lbl in CATALOGO_CUENTAS_PUC_RAPIDO}

                            def _cb_sel_puc_rapido(_k_sel=f"sel_puc_rap_{r_idx}", _k_dst=_k_cp, _mp=_puc_map):
                                v_s = st.session_state.get(_k_sel, "")
                                if v_s in _mp:
                                    st.session_state[_k_dst] = _mp[v_s]

                            st.selectbox(
                                "⚡ Cambiar rápido a Costo / Gasto / Mantenimiento / Servicio:",
                                _puc_opts,
                                key=f"sel_puc_rap_{r_idx}",
                                on_change=_cb_sel_puc_rapido,
                            )
                            n_cta_p = st.text_input("Cuenta Principal (Costo/Gasto/Inv):", key=_k_cp)
                            n_cta_c = st.text_input("Cuenta Pasivo (CxP):", value=str(fac_sel["Cuenta Pasivo Especifica"]), key=f"cc_h2_{r_idx}")
                            n_cta_iva = st.text_input("Cuenta IVA (24081001 / 24081501):", value=str(fac_sel["Cta IVA"]), key=f"civa_h2_{r_idx}")
                            n_asume = st.checkbox("🛡️ Impuestos Asumidos (Llevar ReteFuente y ReteICA a 53152001)", value=bool(fac_sel["Impuestos Asumidos"]), key=f"asu_h2_{r_idx}")
                        with c_e2:
                            n_base = st.number_input("Base Gravable Principal ($):", value=float(fac_sel["Base"]), step=1000.0, key=f"b_h2_{r_idx}")
                            n_iva = st.number_input("IVA Descontable ($):", value=float(fac_sel["IVA"]), step=100.0, key=f"i_h2_{r_idx}")

                            # Selector inteligente de ReteFuente con porcentaje automático según la cuenta
                            rf_codes = [c for c, _, _ in CATALOGO_RETEFUENTE_SIIGO]
                            rf_labels = [lbl for _, lbl, _ in CATALOGO_RETEFUENTE_SIIGO]
                            cur_rf_c = str(fac_sel.get("Cta ReteFuente") or "").strip()
                            if float(fac_sel.get("ReteFuente", 0.0) or 0.0) <= 0 and cur_rf_c not in rf_codes:
                                cur_rf_c = ""
                            idx_rf_def = rf_codes.index(cur_rf_c) if cur_rf_c in rf_codes else 0
                            sel_rf_lbl = st.selectbox("Cuenta ReteFuente (muestra % automático):", rf_labels, index=idx_rf_def, key=f"sel_crf_h2_{r_idx}")
                            idx_rf_sel = rf_labels.index(sel_rf_lbl)
                            n_cta_rf, _, tasa_rf = CATALOGO_RETEFUENTE_SIIGO[idx_rf_sel]

                            # Selector inteligente de ReteICA con tarifa automática según la cuenta
                            ri_codes = [c for c, _, _ in CATALOGO_RETEICA_SIIGO]
                            ri_labels = [lbl for _, lbl, _ in CATALOGO_RETEICA_SIIGO]
                            cur_ri_c = str(fac_sel.get("Cta ReteICA") or "").strip()
                            if float(fac_sel.get("ReteICA", 0.0) or 0.0) <= 0 and cur_ri_c not in ri_codes:
                                cur_ri_c = ""
                            idx_ri_def = ri_codes.index(cur_ri_c) if cur_ri_c in ri_codes else 0
                            sel_ri_lbl = st.selectbox("Cuenta ReteICA (muestra ‰ automático):", ri_labels, index=idx_ri_def, key=f"sel_cri_h2_{r_idx}")
                            idx_ri_sel = ri_labels.index(sel_ri_lbl)
                            n_cta_ri, _, tasa_ri = CATALOGO_RETEICA_SIIGO[idx_ri_sel]

                            # Auto-recalcular si cambió la cuenta de retención o la Base Gravable (siempre antes de instanciar widgets)
                            _k_rf_val = f"rf_h2_{r_idx}"
                            _k_ri_val = f"ri_h2_{r_idx}"
                            _ret_sig_k = f"ret_sig_{r_idx}"
                            _ret_sig_now = (round(float(n_base), 2), n_cta_rf, n_cta_ri)
                            if _k_rf_val not in st.session_state:
                                st.session_state[_k_rf_val] = float(fac_sel["ReteFuente"])
                            if _k_ri_val not in st.session_state:
                                st.session_state[_k_ri_val] = float(fac_sel["ReteICA"])
                            if _ret_sig_k not in st.session_state:
                                st.session_state[_ret_sig_k] = (round(float(fac_sel["Base"]), 2), cur_rf_c, cur_ri_c)
                            if st.session_state[_ret_sig_k] != _ret_sig_now:
                                st.session_state[_k_rf_val] = round(float(n_base) * tasa_rf, 2)
                                st.session_state[_k_ri_val] = round(float(n_base) * tasa_ri, 2)
                                st.session_state[_ret_sig_k] = _ret_sig_now

                            c_rv1, c_rv2 = st.columns(2)
                            with c_rv1:
                                n_rfte = st.number_input(f"ReteFuente ({tasa_rf*100:g}%) ($):", step=100.0, key=_k_rf_val)
                            with c_rv2:
                                n_rica = st.number_input(f"ReteICA ({tasa_ri*1000:g}‰) ($):", step=100.0, key=_k_ri_val)

                            def _cb_recalc_ret(_k_rf=_k_rf_val, _k_ri=_k_ri_val, _k_sig=_ret_sig_k, _b=float(n_base), _trf=tasa_rf, _tri=tasa_ri, _crf=n_cta_rf, _cri=n_cta_ri):
                                st.session_state[_k_rf] = round(_b * _trf, 2)
                                st.session_state[_k_ri] = round(_b * _tri, 2)
                                st.session_state[_k_sig] = (round(_b, 2), _crf, _cri)

                            st.button(
                                f"⚡ Recalcular Retenciones sobre Base (${n_base:,.0f})",
                                key=f"btn_recalc_ret_{r_idx}",
                                use_container_width=True,
                                on_click=_cb_recalc_ret,
                            )

                        # BOTONES RAPIDOS PARA AGREGAR APARTADOS ADICIONALES A ESTA FACTURA
                        st.markdown("##### ➕ Agregar Conceptos Adicionales a esta Factura:")
                        k_show_ivaimp = f"show_ivaimp_{r_idx}"
                        k_show_nd = f"show_nd_{r_idx}"
                        k_extra_list = f"extra_ctas_{r_idx}"

                        if k_show_ivaimp not in st.session_state:
                            st.session_state[k_show_ivaimp] = float(fac_sel.get("IVA Importación", 0.0) or 0.0) > 0
                        if k_show_nd not in st.session_state:
                            st.session_state[k_show_nd] = float(fac_sel.get("Gastos No Deducibles", 0.0) or 0.0) > 0
                        if k_extra_list not in st.session_state:
                            try:
                                st.session_state[k_extra_list] = json.loads(str(fac_sel.get("Cuentas Adicionales JSON") or "[]"))
                            except Exception:
                                st.session_state[k_extra_list] = []

                        cb_add1, cb_add2, cb_add3 = st.columns(3)
                        with cb_add1:
                            if st.button("🚢 + IVA de Importación", key=f"btn_add_ivaimp_{r_idx}", use_container_width=True):
                                st.session_state[k_show_ivaimp] = True
                                st.rerun()
                        with cb_add2:
                            if st.button("🔴 + Gastos No Deducibles", key=f"btn_add_nd_{r_idx}", use_container_width=True):
                                st.session_state[k_show_nd] = True
                                st.rerun()
                        with cb_add3:
                            if st.button("➕ Agregar Otra Cuenta", key=f"btn_add_cta_extra_{r_idx}", use_container_width=True, help="Úsalo cuando la factura incluye dos o más conceptos diferentes con cuentas PUC distintas."):
                                st.session_state[k_extra_list].append({"cuenta": "51959501", "descripcion": "Segundo concepto factura", "valor": 0.0})
                                st.rerun()

                        # 1) Apartado IVA de Importación (240835)
                        n_iva_imp = float(fac_sel.get("IVA Importación", 0.0) or 0.0)
                        n_cta_ivaimp = str(fac_sel.get("Cta IVA Importación") or "240835").strip()
                        if st.session_state.get(k_show_ivaimp, False):
                            st.markdown("<div style='background:#f0f9ff; border:1px solid #7dd3fc; border-radius:8px; padding:8px 12px; margin:6px 0;'><b>🚢 Apartado: IVA de Importación</b></div>", unsafe_allow_html=True)
                            ci1, ci2, ci3 = st.columns([1.2, 1.5, 0.5])
                            with ci1:
                                n_cta_ivaimp = st.text_input("Cuenta IVA Imp.:", value=n_cta_ivaimp, key=f"cta_iimp_{r_idx}")
                            with ci2:
                                n_iva_imp = st.number_input("Valor IVA de Importación ($):", value=n_iva_imp, step=1000.0, key=f"val_iimp_{r_idx}")
                            with ci3:
                                st.write("")
                                if st.button("🗑️", key=f"del_iimp_{r_idx}", help="Quitar IVA de Importación"):
                                    st.session_state[k_show_ivaimp] = False
                                    df_p.at[r_idx, "IVA Importación"] = 0.0
                                    st.session_state["df_procesado"] = df_p
                                    st.rerun()
                        else:
                            n_iva_imp = 0.0

                        # 2) Apartado Gastos No Deducibles (53950501)
                        n_gasto_nd = float(fac_sel.get("Gastos No Deducibles", 0.0) or 0.0)
                        n_cta_nd = str(fac_sel.get("Cta No Deducible") or CUENTA_NO_DEDUCIBLE).strip()
                        if st.session_state.get(k_show_nd, False):
                            st.markdown("<div style='background:#fff1f2; border:1px solid #fda4af; border-radius:8px; padding:8px 12px; margin:6px 0;'><b>🔴 Apartado: Gastos No Deducibles</b></div>", unsafe_allow_html=True)
                            cnd1, cnd2, cnd3 = st.columns([1.2, 1.5, 0.5])
                            with cnd1:
                                n_cta_nd = st.text_input("Cuenta No Deducible:", value=n_cta_nd, key=f"cta_nd_{r_idx}")
                            with cnd2:
                                n_gasto_nd = st.number_input("Valor Gasto No Deducible ($):", value=n_gasto_nd, step=1000.0, key=f"val_nd_{r_idx}")
                            with cnd3:
                                st.write("")
                                if st.button("🗑️", key=f"del_nd_{r_idx}", help="Quitar Gastos No Deducibles"):
                                    st.session_state[k_show_nd] = False
                                    df_p.at[r_idx, "Gastos No Deducibles"] = 0.0
                                    st.session_state["df_procesado"] = df_p
                                    st.rerun()
                        else:
                            n_gasto_nd = 0.0

                        # 3) Apartado Otras Cuentas Contables (2 o más conceptos diferentes en la misma factura)
                        extra_ctas_actuales = []
                        if st.session_state.get(k_extra_list):
                            st.markdown("<div style='background:#f0fdf4; border:1px solid #86efac; border-radius:8px; padding:8px 12px; margin:6px 0;'><b>➕ Cuentas Adicionales (Otros Conceptos en la misma Factura)</b></div>", unsafe_allow_html=True)
                            idx_a_eliminar = None
                            for i_ex, item_ex in enumerate(st.session_state[k_extra_list]):
                                cex1, cex2, cex3, cex4 = st.columns([1.0, 1.4, 1.1, 0.4])
                                with cex1:
                                    c_val_ex = st.text_input(f"Cuenta #{i_ex+2}:", value=str(item_ex.get("cuenta", "51959501")), key=f"ex_c_{r_idx}_{i_ex}")
                                with cex2:
                                    d_val_ex = st.text_input(f"Concepto #{i_ex+2}:", value=str(item_ex.get("descripcion", "Otro concepto")), key=f"ex_d_{r_idx}_{i_ex}")
                                with cex3:
                                    v_val_ex = st.number_input(f"Valor #{i_ex+2} ($):", value=float(item_ex.get("valor", 0.0) or 0.0), step=1000.0, key=f"ex_v_{r_idx}_{i_ex}")
                                with cex4:
                                    st.write("")
                                    if st.button("🗑️", key=f"ex_del_{r_idx}_{i_ex}", help="Eliminar esta cuenta adicional"):
                                        idx_a_eliminar = i_ex
                                extra_ctas_actuales.append({"cuenta": c_val_ex.strip(), "descripcion": d_val_ex.strip(), "valor": round(float(v_val_ex), 2)})
                            if idx_a_eliminar is not None:
                                st.session_state[k_extra_list].pop(idx_a_eliminar)
                                st.rerun()

                        descontar_de_base = False
                        sum_extras_tot = round(n_iva_imp + n_gasto_nd + sum(x["valor"] for x in extra_ctas_actuales), 2)
                        if sum_extras_tot > 0:
                            descontar_de_base = st.checkbox(
                                f"✂️ Descontar automáticamente ${sum_extras_tot:,.2f} de la Base Principal al guardar (para mantener intacto el Total original de la factura DIAN)",
                                value=False,
                                key=f"chk_desc_base_{r_idx}",
                                help="Actívalo si la Base Principal actual incluye esos valores y quieres separarlos sin que cambie el Total de la factura."
                            )

                        def _guardar_h2(avanzar=False):
                            df_loc = st.session_state["df_procesado"]
                            sum_ex_val = round(sum(x["valor"] for x in extra_ctas_actuales if x["valor"] > 0 and x["cuenta"]), 2)
                            base_final = round(max(0.0, n_base - (n_iva_imp + n_gasto_nd + sum_ex_val)), 2) if descontar_de_base else round(n_base, 2)
                            tot_final = round(base_final + n_iva + n_iva_imp + n_gasto_nd + sum_ex_val, 2)
                            df_loc.at[r_idx, "Régimen Fiscal Emisor"] = n_reg.split()[0]
                            df_loc.at[r_idx, "Cta Principal"] = n_cta_p.strip()
                            df_loc.at[r_idx, "Cta Contrapartida"] = n_cta_c.strip()
                            df_loc.at[r_idx, "Cuenta Pasivo Especifica"] = n_cta_c.strip()
                            df_loc.at[r_idx, "Cta IVA"] = n_cta_iva.strip()
                            df_loc.at[r_idx, "Base"] = base_final
                            df_loc.at[r_idx, "IVA"] = round(n_iva, 2)
                            df_loc.at[r_idx, "IVA Importación"] = round(n_iva_imp, 2)
                            df_loc.at[r_idx, "Cta IVA Importación"] = n_cta_ivaimp.strip() or "240835"
                            df_loc.at[r_idx, "Gastos No Deducibles"] = round(n_gasto_nd, 2)
                            df_loc.at[r_idx, "Cta No Deducible"] = n_cta_nd.strip() or CUENTA_NO_DEDUCIBLE
                            df_loc.at[r_idx, "Cuentas Adicionales JSON"] = json.dumps(extra_ctas_actuales, ensure_ascii=False)
                            df_loc.at[r_idx, "ReteFuente"] = round(n_rfte, 2)
                            df_loc.at[r_idx, "ReteICA"] = round(n_rica, 2)
                            df_loc.at[r_idx, "Cta ReteFuente"] = n_cta_rf.strip()
                            df_loc.at[r_idx, "Cta ReteICA"] = n_cta_ri.strip()
                            df_loc.at[r_idx, "Impuestos Asumidos"] = bool(n_asume)
                            df_loc.at[r_idx, "Total"] = tot_final
                            df_loc.at[r_idx, "Neto a Pagar"] = round(tot_final if n_asume else (tot_final - n_rfte - n_rica), 2)
                            df_loc.at[r_idx, "Editada Manualmente"] = True
                            df_loc.at[r_idx, "Aprobada Hoja 2"] = True
                            st.session_state["df_procesado"] = df_loc
                            st.session_state[k_extra_list] = extra_ctas_actuales
                            guardar_regla_aprendizaje(empresa, df_loc.at[r_idx, "NIT Emisor"], n_cta_p, n_cta_c, n_cta_iva, n_reg.split()[0], n_asume)
                            st.session_state.pop("_siigo_cache_sig", None)
                            guardar_estado_en_disco(empresa)
                            if avanzar and pos_def < len(df_h2_list) - 1:
                                st.session_state["h2_idx_actual"] = list(df_h2_list.index)[pos_def + 1]
                                st.session_state["_h2_nav_sync"] = True

                        ca1, ca2 = st.columns(2)
                        with ca1:
                            if st.button("✅ Aprobar y Guardar Contabilización", type="primary", use_container_width=True, key=f"btn_apr_h2_{r_idx}"):
                                _guardar_h2(avanzar=False)
                                st.toast("✅ Factura aprobada y guardada.")
                                st.rerun()
                        with ca2:
                            if st.button("✅➡️ Aprobar y Pasar a Siguiente", use_container_width=True, key=f"btn_aprn_h2_{r_idx}"):
                                _guardar_h2(avanzar=True)
                                st.toast("✅ Aprobada. Avanzando a la siguiente...")
                                st.rerun()

                    with st.expander("🔧 Editar Renglones del Asiento Línea por Línea (Avanzado)", expanded=False):
                        df_ed_as = st.data_editor(df_asiento, num_rows="dynamic", use_container_width=True, hide_index=True, key=f"ed_as_ln_{r_idx}")
                        if st.button("💾 Guardar Asiento Personalizado y Aprobar", key=f"btn_save_as_ln_{r_idx}", use_container_width=True):
                            asientos_map[fac_num_str] = df_ed_as.copy()
                            df_p.at[r_idx, "Aprobada Hoja 2"] = True
                            st.session_state["df_procesado"] = df_p
                            st.session_state.pop("_siigo_cache_sig", None)
                            guardar_estado_en_disco(empresa)
                            st.success("✅ Asiento personalizado guardado para Siigo.")
                            st.rerun()

                with col_de:
                    st.markdown("#### 📄 Soporte PDF Oficial DIAN")
                    pdf_b, nom_pdf_esp = buscar_pdf_factura_en_store(
                        pdf_store_unlocked,
                        fac_sel,
                        pdf_store_raw=pdf_store_raw,
                        nit_receptor=empresa.get("nit", ""),
                    )
                    if pdf_b is not None:
                        renderizar_visor_pdf_oficial(
                            pdf_b,
                            nom_pdf_esp or f"{fac_num_str}.pdf",
                            key_prefix=f"h2_{r_idx}",
                            nit_receptor=empresa.get("nit", ""),
                            nit_emisor=str(fac_sel.get("NIT Emisor", "") or ""),
                        )
                    else:
                        st.info("📄 No se encontró un PDF vinculado automáticamente para esta factura.")
                        todos_pdfs_disp = sorted(set(pdf_store_unlocked.list_files() + pdf_store_raw.list_files()))
                        if todos_pdfs_disp:
                            sel_pdf_man = st.selectbox(
                                "📎 Vincular un PDF ya cargado en disco:",
                                ["— Selecciona un PDF —"] + todos_pdfs_disp,
                                key=f"sel_pdf_man_{r_idx}",
                            )
                            if sel_pdf_man != "— Selecciona un PDF —":
                                if st.button("🔗 Vincular y Mostrar este PDF", key=f"btn_vinc_pdf_{r_idx}", use_container_width=True):
                                    b_man = pdf_store_unlocked.get(sel_pdf_man)
                                    if b_man is None:
                                        b_raw_m = pdf_store_raw.get(sel_pdf_man)
                                        if b_raw_m:
                                            b_man, _ = desbloquear_pdf_bytes(b_raw_m, nit_receptor=empresa.get("nit", ""))
                                            pdf_store_unlocked.put(sel_pdf_man, b_man)
                                    df_loc_p = normalizar_df_procesado(st.session_state["df_procesado"])
                                    df_loc_p.at[r_idx, "Soporte PDF Renombrado"] = sel_pdf_man
                                    st.session_state["df_procesado"] = df_loc_p
                                    guardar_estado_en_disco(empresa)
                                    st.rerun()
                        up_pdf_ind = st.file_uploader(
                            f"📤 O sube aquí el PDF oficial de {fac_num_str}:",
                            type=["pdf"],
                            key=f"up_pdf_ind_{r_idx}",
                        )
                        if up_pdf_ind is not None:
                            b_up, _ = desbloquear_pdf_bytes(up_pdf_ind.read(), nit_receptor=empresa.get("nit", ""))
                            nom_save = str(fac_sel.get("Soporte PDF Renombrado", "") or f"{fac_num_str}.pdf").strip()
                            pdf_store_unlocked.put(nom_save, b_up)
                            df_loc_p = normalizar_df_procesado(st.session_state["df_procesado"])
                            df_loc_p.at[r_idx, "Soporte PDF Renombrado"] = nom_save
                            st.session_state["df_procesado"] = df_loc_p
                            guardar_estado_en_disco(empresa)
                            st.success(f"✅ PDF vinculado a {fac_num_str}.")
                            st.rerun()
        else:
            st.info("Carga primero tus facturas en la Pestaña 1 para auditarlas y aprobarlas aquí.")

    # ==========================================================================
    # PESTANA 3: TRIANGULACION (SOLO AGENTES DE IMPORTACION VS TERCEROS + CANDADO)
    # ==========================================================================
    with tab3:
        st.markdown("### 3️⃣ Triangulación Aduanera (Agentes de Importación vs. Facturas de Terceros)")
        st.caption("Toma únicamente las facturas de **Agentes de Importación** y las cruza con las demás facturas (DHL, Agencia de Aduana, Puerto). Puedes mandar la diferencia a **Pestaña 2**, **Inventario en Tránsito (14650501)** o **No Deducibles (53950501)** y bloquear el paquete.")

        if "df_procesado" in st.session_state and isinstance(st.session_state["df_procesado"], pd.DataFrame) and not st.session_state["df_procesado"].empty:
            df_p = normalizar_df_procesado(st.session_state["df_procesado"])
            df_agentes = df_p[df_p["Es Agente Importación"] == True].copy()

            if df_agentes.empty:
                st.info("No se detectaron facturas de Agentes de Importación (ej. Euro Shipping, Trade Global, Consolcargo) en este lote.")
            else:
                pqs = st.session_state.setdefault("paquetes_importacion", {})
                # Inicializar un paquete por cada factura de agente de importación
                for idx_ag, (_, r_ag) in enumerate(df_agentes.iterrows(), 1):
                    if idx_ag not in pqs:
                        pqs[idx_ag] = {
                            "agente_fac": str(r_ag["Factura"]).strip(),
                            "terceros_facs": [],
                            "modo": "triangulacion",
                            "validado": False,
                        }

                opts_pq = []
                for pk, pv in pqs.items():
                    ag_f = pv["agente_fac"]
                    ag_rows = df_p[df_p["Factura"].astype(str).str.strip() == ag_f]
                    if ag_rows.empty:
                        continue
                    r_a = ag_rows.iloc[0]
                    lock_ic = "🔒 [VALIDADO] " if st.session_state.get(f"paquete_listo_{pk}", pv.get("validado", False)) else ""
                    opts_pq.append((pk, f"{lock_ic}Paquete #{pk}: {r_a['Proveedor'][:20]} (Fac {ag_f}) — Cobro: ${r_a['Total']:,.0f}"))

                if opts_pq:
                    sel_pq_lbl = st.selectbox("Selecciona el Paquete de Importación:", [x[1] for x in opts_pq], key="sel_pq_v2")
                    pq_id = next(x[0] for x in opts_pq if x[1] == sel_pq_lbl)
                    pq_act = pqs[pq_id]
                    es_val = bool(st.session_state.get(f"paquete_listo_{pq_id}", pq_act.get("validado", False)))
                    ag_row = df_p[df_p["Factura"].astype(str).str.strip() == pq_act["agente_fac"]].iloc[0]

                    # Facturas ya bloqueadas en OTROS paquetes validados
                    bloqueadas_otros = set()
                    for ok_p, ov_p in pqs.items():
                        if ok_p != pq_id and st.session_state.get(f"paquete_listo_{ok_p}", ov_p.get("validado", False)):
                            bloqueadas_otros.update(ov_p.get("terceros_facs", []))

                    df_cands = df_p[(df_p["Factura"].astype(str).str.strip() != pq_act["agente_fac"]) & (~df_p["Factura"].astype(str).str.strip().isin(bloqueadas_otros))].copy()

                    # Extraer conceptos SIN IVA del PDF oficial del Agente y sugerir facturas relacionadas automáticamente
                    pdf_ag_b, _ = buscar_pdf_factura_en_store(pdf_store_unlocked, ag_row)
                    conceptos_sin_iva = extraer_conceptos_sin_iva_pdf(pdf_ag_b)
                    sugeridas_facs, df_cruce_sin_iva, motivo_por_fac = sugerir_terceros_triangulacion(ag_row, df_cands, conceptos_sin_iva)

                    # Si el paquete aún no tiene selección manual ni está validado, pre-cargar automáticamente las facturas que cruzan (solo fecha <= agente + 5 días)
                    if not es_val and not pq_act.get("terceros_facs") and sugeridas_facs and not pq_act.get("usuario_limpio_terc", False):
                        pq_act["terceros_facs"] = list(sugeridas_facs)
                        pq_act["auto_scan_done"] = True

                    # Ordenar opciones: primero las facturas sugeridas (⭐ MATCH), luego el resto
                    cand_opts = []
                    lbl_to_fac = {}
                    for es_sug_pass in (True, False):
                        for _, r in df_cands.iterrows():
                            fn = str(r["Factura"]).strip()
                            es_sug = fn in motivo_por_fac
                            if es_sug != es_sug_pass:
                                continue
                            badge = "⭐ " if es_sug else ""
                            lbl = f"{badge}{fn} ({str(r.get('Fecha', 's/f'))}) — {str(r['Proveedor'])[:22]} (${r['Total']:,.2f})"
                            cand_opts.append(lbl)
                            lbl_to_fac[lbl] = fn

                    def_lbls = [lbl for lbl, fn in lbl_to_fac.items() if fn in pq_act.get("terceros_facs", [])]
                    k_ms_terc = f"ms_terc_pq_{pq_id}"
                    if k_ms_terc not in st.session_state:
                        st.session_state[k_ms_terc] = def_lbls
                    else:
                        prev_raw = list(st.session_state[k_ms_terc])
                        validos_act = [l for l in prev_raw if l in lbl_to_fac]
                        # Solo remapea si había etiquetas viejas que cambiaron de formato; si el usuario dejó la lista vacía ([]), respetarlo
                        if len(prev_raw) > 0 and len(validos_act) == 0 and def_lbls:
                            st.session_state[k_ms_terc] = def_lbls
                        else:
                            st.session_state[k_ms_terc] = validos_act

                    c_t1, c_t2 = st.columns([1.0, 1.5])
                    with c_t1:
                        st.markdown(f"""
                        <div class="card-box" style="border-left:5px solid {'#16a34a' if es_val else '#2563eb'}; color:#0f172a;">
                            <h4 style="margin:0 0 6px 0; color:#0f172a;">🚢 {ag_row['Proveedor']}</h4>
                            <p style="margin:0; font-size:14px; color:#1e293b;">
                                <b>Factura:</b> {ag_row['Factura']} ({ag_row['Comprobante Siigo']})<br>
                                <b>Fecha Emisión:</b> 📅 {ag_row.get('Fecha', 's/f')}<br>
                                <b>Total Cobro Agente:</b> <b>${ag_row['Total']:,.2f}</b><br>
                                <b>Cuenta CxP:</b> <code>{ag_row['Cuenta Pasivo Especifica']}</code>
                            </p>
                        </div>
                        """, unsafe_allow_html=True)
                    with c_t2:
                        sel_terc = st.multiselect(
                            "Facturas de Terceros (DHL, Agencia, Puerto) que cruzan con este Agente (⭐ = detectadas por conceptos sin IVA):",
                            options=cand_opts,
                            disabled=es_val,
                            key=k_ms_terc,
                        )
                        if not es_val:
                            nuevos_t = [lbl_to_fac[l] for l in sel_terc if l in lbl_to_fac]
                            if not nuevos_t and pq_act.get("terceros_facs"):
                                pq_act["usuario_limpio_terc"] = True
                            elif nuevos_t:
                                pq_act["usuario_limpio_terc"] = False
                            pq_act["terceros_facs"] = nuevos_t

                        def _cb_auto_sugerir(_k=k_ms_terc, _lbls=[lbl for lbl, fn in lbl_to_fac.items() if fn in sugeridas_facs], _pq=pq_act, _facs=list(sugeridas_facs)):
                            st.session_state[_k] = _lbls
                            _pq["terceros_facs"] = _facs
                            _pq["usuario_limpio_terc"] = False

                        def _cb_limpiar_terc(_k=k_ms_terc, _pq=pq_act):
                            st.session_state[_k] = []
                            _pq["terceros_facs"] = []
                            _pq["usuario_limpio_terc"] = True

                        c_bt1, c_bt2 = st.columns([2.0, 1.0])
                        with c_bt1:
                            st.button(
                                f"🔎 Auto-traer relacionadas ({len(sugeridas_facs)} detectadas)",
                                key=f"btn_autosug_pq_{pq_id}",
                                disabled=es_val or len(sugeridas_facs) == 0,
                                use_container_width=True,
                                on_click=_cb_auto_sugerir,
                            )
                        with c_bt2:
                            st.button(
                                "🗑️ Sin Cruces",
                                key=f"btn_clear_terc_{pq_id}",
                                disabled=es_val or len(pq_act.get("terceros_facs", [])) == 0,
                                use_container_width=True,
                                on_click=_cb_limpiar_terc,
                                help="Quita todas las facturas de terceros si esta factura del agente no tiene cruces.",
                            )



                    df_terc_sel = df_p[df_p["Factura"].astype(str).str.strip().isin(pq_act.get("terceros_facs", []))]
                    if not df_terc_sel.empty:
                        df_res_terc = pd.DataFrame([
                            {
                                "Factura Tercero": str(t.get("Factura", "")).strip(),
                                "Fecha": str(t.get("Fecha", "") or "s/f").strip(),
                                "Proveedor": str(t.get("Proveedor", ""))[:30],
                                "NIT": str(t.get("NIT Emisor", "")).strip(),
                                "Cuenta CxP (Cruce)": str(t.get("Cuenta Pasivo Especifica") or t.get("Cta Contrapartida") or CUENTA_CXP_AGENCIA_ADUANA).strip(),
                                "Total Factura ($)": round(float(t.get("Total", 0.0) or 0.0), 2),
                                "CxP a Cruzar ($)": round(float(t.get("Neto a Pagar", 0.0) or t.get("Total", 0.0) or 0.0), 2),
                            }
                            for _, t in df_terc_sel.iterrows()
                        ])
                        st.markdown(f"##### 🔗 Facturas de Terceros Seleccionadas para Cruce de CxP ({len(df_res_terc)}):")
                        st.dataframe(df_res_terc, use_container_width=True, hide_index=True)
                    # Detectar facturas faltantes (valores sin IVA) con fechas, sumas del mismo tercero y RECORDATORIOS PARA EL PAGO (sin tocar la contabilización)
                    rec_pago = pq_act.setdefault("recordatorios_pago", {})
                    faltantes_list = detectar_faltantes_y_sugerencias(ag_row, df_cands, conceptos_sin_iva, pq_act.get("terceros_facs", []))
                    ids_falt_act = {f_it["id"] for f_it in faltantes_list}
                    for k_old in list(rec_pago.keys()):
                        if k_old not in ids_falt_act:
                            rec_pago.pop(k_old, None)

                    if faltantes_list:
                        st.markdown(f"##### ⚠️ Facturas Faltantes por Cruzar ({len(faltantes_list)} valor(es) sin factura exacta — Agente 📅 {ag_row.get('Fecha', 's/f')}):")
                        for f_it in faltantes_list:
                            fid = f_it["id"]
                            fval = f_it["valor"]
                            sugs_f = f_it["sugerencias"]
                            marca_act = rec_pago.get(fid)
                            with st.container(border=True):
                                cf1, cf2 = st.columns([1.45, 1.0])
                                with cf1:
                                    if marca_act:
                                        est_lbl = marca_act.get("estado", "Recordatorio")
                                        ic_est = "🔴" if "No Deducible" in est_lbl else "📌"
                                        st.markdown(f"{ic_est} **Valor `${fval:,.2f}`** — *{est_lbl}* *(solo recordatorio para el pago, no altera el asiento)*")
                                    else:
                                        st.markdown(f"🟠 **Falta factura por `${fval:,.2f}`** — Posibles facturas o sumas del mismo tercero:")
                                        if sugs_f:
                                            for s_idx, sg in enumerate(sugs_f):
                                                facs_vinc = sg["facturas"]
                                                lbls_vinc = [l for l, fn in lbl_to_fac.items() if fn in facs_vinc]
                                                if lbls_vinc:
                                                    dias_txt = ("mismo día" if sg["dias"] == 0 else (f"+{sg['dias']}d" if sg["dias"] > 0 else f"{sg['dias']}d")) if sg["dias"] > -900 else "s/f"
                                                    pref_ic = f"🧩 {len(facs_vinc)} facs:" if sg.get("es_suma") else "➕"
                                                    f_corta = "+".join([f[:5] for f in str(sg["fecha"]).split(" + ")][:2])
                                                    prov_c = str(sg["proveedor"])[:14]

                                                    def _cb_vinc_sug(_k=k_ms_terc, _lbls=lbls_vinc, _pq=pq_act, _fns=facs_vinc, _fid=fid):
                                                        cur_l = list(st.session_state.get(_k, []))
                                                        for _l in _lbls:
                                                            if _l not in cur_l:
                                                                cur_l.append(_l)
                                                        st.session_state[_k] = cur_l
                                                        for _fn in _fns:
                                                            if _fn not in _pq.get("terceros_facs", []):
                                                                _pq.setdefault("terceros_facs", []).append(_fn)
                                                        _pq["usuario_limpio_terc"] = False
                                                        _pq.get("recordatorios_pago", {}).pop(_fid, None)

                                                    st.button(
                                                        f"{pref_ic} {sg['factura']} · {prov_c} · 📅 {f_corta} ({dias_txt}) · ${sg['total']:,.0f} (Dif ${sg['dif']:,.0f})",
                                                        key=f"btn_vinc_{pq_id}_{fid}_{s_idx}",
                                                        disabled=es_val,
                                                        use_container_width=True,
                                                        on_click=_cb_vinc_sug,
                                                    )
                                        else:
                                            st.caption("No se encontró ninguna factura ni suma del mismo tercero cercana en el lote.")
                                with cf2:
                                    if not marca_act:
                                        def _cb_mark_rec(_pq=pq_act, _fid=fid, _v=fval, _est="", _emp=empresa):
                                            _pq.setdefault("recordatorios_pago", {})[_fid] = {"valor": _v, "estado": _est}
                                            guardar_estado_en_disco(_emp)

                                        st.button(
                                            f"📌 Dejar Para Cruzar (${fval:,.2f}) — Recordatorio Pago",
                                            key=f"btn_rec_cr_{pq_id}_{fid}",
                                            disabled=es_val,
                                            use_container_width=True,
                                            on_click=_cb_mark_rec,
                                            kwargs={"_est": "Pendiente Para Cruzar"},
                                        )
                                        st.button(
                                            f"🔴 Marcar No Deducible (${fval:,.2f}) — Recordatorio Pago",
                                            key=f"btn_rec_nd_{pq_id}_{fid}",
                                            disabled=es_val,
                                            use_container_width=True,
                                            on_click=_cb_mark_rec,
                                            kwargs={"_est": "No Deducible (Sin Soporte)"},
                                        )
                                    else:
                                        def _cb_unmark_rec(_pq=pq_act, _fid=fid, _emp=empresa):
                                            _pq.get("recordatorios_pago", {}).pop(_fid, None)
                                            guardar_estado_en_disco(_emp)

                                        st.button(
                                            "↩️ Quitar Recordatorio",
                                            key=f"btn_unrec_{pq_id}_{fid}",
                                            disabled=es_val,
                                            use_container_width=True,
                                            on_click=_cb_unmark_rec,
                                        )

                    # Mostrar resumen consolidado de Recordatorios para el Pago (informativo, fuera del asiento contable)
                    if rec_pago:
                        tot_rec_p = sum(float(v.get("valor", 0.0)) for v in rec_pago.values())
                        res_items_txt = " · ".join([f"**${float(v['valor']):,.2f}** ({v['estado']})" for v in rec_pago.values()])
                        st.info(f"🔔 **Recordatorio para el Pago (NO incluido en la contabilización):** {res_items_txt} — **Total marcado:** `${tot_rec_p:,.2f}`")

                    modo_act = pq_act.get("modo", "triangulacion")

                    # Botones de tratamiento contable + botón de Nota Gasto No Deducible (solo recordatorio, NO entra a contabilidad)
                    st.markdown("##### 🎯 Tratamiento Contable del Paquete / Diferencia:")
                    k_show_nota_nd = f"show_nota_nd_pq_{pq_id}"
                    notas_nd_list = pq_act.setdefault("notas_nd_solo_nota", [])
                    cb_m1, cb_m2, cb_m3, cb_m4 = st.columns(4)
                    with cb_m1:
                        if st.button("📋 Traer de la Pestaña 2", disabled=es_val, use_container_width=True, key=f"btn_m_h2_{pq_id}"):
                            pq_act["modo"] = "hoja2"
                            st.rerun()
                    with cb_m2:
                        if st.button("📦 Inventario en Tránsito (14650501)", disabled=es_val, use_container_width=True, key=f"btn_m_tr_{pq_id}"):
                            pq_act["modo"] = "transito"
                            st.rerun()
                    with cb_m3:
                        if st.button("🔴 Gasto No Deducible (53950501)", disabled=es_val, use_container_width=True, key=f"btn_m_nd_{pq_id}"):
                            pq_act["modo"] = "no_deducible"
                            st.rerun()
                    with cb_m4:
                        if st.button("📝 + Gasto No Deducible (Solo Nota)", use_container_width=True, key=f"btn_m_notand_{pq_id}", help="Guarda un gasto no deducible únicamente como nota/recordatorio sin meterlo en la contabilidad."):
                            st.session_state[k_show_nota_nd] = not st.session_state.get(k_show_nota_nd, False)
                            st.rerun()

                    if st.session_state.get(k_show_nota_nd, False):
                        with st.container(border=True):
                            st.markdown("**📝 Agregar Nota de Gasto No Deducible** *(solo recordatorio — NO se incluye en el asiento ni en Siigo)*")
                            cn1, cn2, cn3 = st.columns([2.2, 1.2, 0.9])
                            with cn1:
                                txt_nnd = st.text_input("Concepto / Nota:", placeholder="Ej. Gastos destino sin factura DIAN — revisar al pagar", key=f"inp_txt_nnd_{pq_id}")
                            with cn2:
                                val_nnd = st.number_input("Valor ($):", min_value=0.0, value=0.0, step=1000.0, key=f"inp_val_nnd_{pq_id}")
                            with cn3:
                                st.write("")
                                if st.button("💾 Guardar Nota", type="primary", use_container_width=True, key=f"btn_save_nnd_{pq_id}"):
                                    if txt_nnd.strip() or val_nnd > 0:
                                        notas_nd_list.append({
                                            "nota": txt_nnd.strip() or "Gasto No Deducible (sin soporte)",
                                            "valor": round(float(val_nnd), 2),
                                            "fecha_nota": datetime.date.today().strftime("%d/%m/%Y"),
                                        })
                                        guardar_estado_en_disco(empresa)
                                        st.session_state[k_show_nota_nd] = False
                                        st.rerun()
                                    else:
                                        st.warning("Escribe una nota o un valor.")

                    if notas_nd_list:
                        tot_nnd = sum(float(x.get("valor", 0.0)) for x in notas_nd_list)
                        with st.container(border=True):
                            st.markdown(f"📝 **Notas de Gastos No Deducibles (NO entran en la contabilidad) — Total anotado:** `${tot_nnd:,.2f}`")
                            for idx_nnd, item_nnd in enumerate(notas_nd_list):
                                cnl, cnb = st.columns([5.0, 0.6])
                                with cnl:
                                    st.markdown(f"- **${float(item_nnd.get('valor', 0.0)):,.2f}** — {item_nnd.get('nota', '')} *(anotado {item_nnd.get('fecha_nota', '')})*")
                                with cnb:
                                    def _cb_del_nnd(_lst=notas_nd_list, _i=idx_nnd, _emp=empresa):
                                        if 0 <= _i < len(_lst):
                                            _lst.pop(_i)
                                            guardar_estado_en_disco(_emp)
                                    st.button("🗑️", key=f"btn_del_nnd_{pq_id}_{idx_nnd}", on_click=_cb_del_nnd, help="Eliminar esta nota")

                    # Nota: faltantes_nd=0.0 intencionalmente para que los recordatorios de pago NO se metan en la contabilización
                    df_as_pq, dif_pq = construir_asiento_triangulacion(ag_row, df_terc_sel, modo=modo_act, faltantes_nd=0.0)
                    st.dataframe(df_as_pq, use_container_width=True, hide_index=True)

                    sd_p = float(df_as_pq["Débito ($)"].sum())
                    sc_p = float(df_as_pq["Crédito ($)"].sum())
                    mc1, mc2, mc3 = st.columns(3)
                    mc1.metric("Total Débito", f"${sd_p:,.2f}")
                    mc2.metric("Total Crédito", f"${sc_p:,.2f}")
                    mc3.metric("Diferencia", f"${abs(sd_p - sc_p):,.2f}")

                    if not es_val:
                        if st.button(f"🔒 Validar y Bloquear Paquete #{pq_id} (Dejar Fijo y Pasar a Siigo)", type="primary", use_container_width=True, key=f"btn_lock_pq_{pq_id}"):
                            pq_act["validado"] = True
                            st.session_state[f"paquete_listo_{pq_id}"] = True
                            st.session_state.setdefault("asientos_triangulacion_por_factura", {})[pq_act["agente_fac"]] = df_as_pq.copy()
                            st.session_state.pop("_siigo_cache_sig", None)
                            guardar_estado_en_disco(empresa)
                            st.success(f"🔒 Paquete #{pq_id} validado y bloqueado. Sus facturas ya no se pueden mover y pasó a la Pestaña 4.")
                            st.rerun()
                    else:
                        st.success(f"🔒 **Paquete #{pq_id} VALIDADO Y BLOQUEADO** (fijo para la Planilla de Siigo).")
                        if st.button(f"🔓 Desbloquear Paquete #{pq_id} para Editar", use_container_width=True, key=f"btn_unlock_pq_{pq_id}"):
                            pq_act["validado"] = False
                            st.session_state[f"paquete_listo_{pq_id}"] = False
                            st.session_state.get("asientos_triangulacion_por_factura", {}).pop(pq_act["agente_fac"], None)
                            st.session_state.pop("_siigo_cache_sig", None)
                            guardar_estado_en_disco(empresa)
                            st.rerun()
        else:
            st.info("Carga primero tus facturas en la Pestaña 1 para realizar cruces de triangulación.")

    # ==========================================================================
    # PESTANA 4: EXPORTAR PLANILLA OFICIAL SIIGO (3 HOJAS FORMULADAS)
    # ==========================================================================
    with tab4:
        st.markdown("### 4️⃣ Planilla Oficial Siigo Nube (3 Hojas Formuladas)")
        st.caption("Hoja 1 (`matriz_captura`): **1 sola línea por factura** (incluyendo triangulaciones) · Hoja 2 (`interfaz_siigo`): **27 columnas con toda la contabilización** · Hoja 3 (`Parametrización`): tabla oficial Siigo.")

        if "df_procesado" in st.session_state and isinstance(st.session_state["df_procesado"], pd.DataFrame) and not st.session_state["df_procesado"].empty:
            df_full = normalizar_df_procesado(st.session_state["df_procesado"])
            solo_aprob = st.checkbox("Opcional: Exportar únicamente facturas marcadas como '✅ Aprobado' en la Pestaña 2", value=False, key="chk_solo_apr_h4")
            cond = df_full["Contabilizar"].astype(bool)
            if solo_aprob:
                cond = cond & df_full["Aprobada Hoja 2"].astype(bool)
            df_export = df_full[cond].copy()

            as_map_h4 = st.session_state.get("asientos_triangulacion_por_factura", {})
            xlsx_bytes, prev_mat, prev_int, prev_par = generar_excel_siigo_3_hojas(df_export, as_map_h4)

            st.download_button(
                label=f"📥 Descargar Planilla Oficial Siigo Nube (3 Hojas Formuladas) — {empresa['nombre']}",
                data=xlsx_bytes,
                file_name=f"Plantilla_Siigo_{re.sub(r'[^a-zA-Z0-9]', '_', empresa['nombre'])}_3_Hojas.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )

            st1, st2, st3 = st.tabs([
                f"📋 Hoja 1 Excel: matriz_captura ({len(prev_mat)} filas — 1 por factura)",
                f"⚙️ Hoja 2 Excel: interfaz_siigo ({len(prev_int)} líneas partida doble)",
                "📑 Hoja 3 Excel: Parametrización Siigo",
            ])
            with st1:
                st.dataframe(pd.DataFrame(prev_mat), use_container_width=True, hide_index=True)
            with st2:
                df_pi = pd.DataFrame(prev_int)
                if not df_pi.empty:
                    flt_o = st.radio("Filtrar:", ["Todas", "Solo Triangulaciones (🔀)", "Solo Causaciones (📄)"], horizontal=True, key="rad_flt_h4")
                    if "Triangulaciones" in flt_o:
                        df_pi = df_pi[df_pi["Origen"].str.contains("Triangulaci", na=False)]
                    elif "Causaciones" in flt_o:
                        df_pi = df_pi[df_pi["Origen"].str.contains("Causaci", na=False)]
                    st.dataframe(df_pi, use_container_width=True, hide_index=True)
                    td_i = float(df_pi["Débito ($)"].sum())
                    tc_i = float(df_pi["Crédito ($)"].sum())
                    m1, m2, m3 = st.columns(3)
                    m1.metric("Total Débito (interfaz_siigo)", f"${td_i:,.2f}")
                    m2.metric("Total Crédito (interfaz_siigo)", f"${tc_i:,.2f}")
                    m3.metric("Diferencia Global", f"${abs(td_i - tc_i):,.2f}")
            with st3:
                st.dataframe(pd.DataFrame(prev_par), use_container_width=True, hide_index=True)
        else:
            st.info("Carga tus facturas en la Pestaña 1 para habilitar la descarga de la Planilla Oficial de Siigo.")

except Exception as _e_fatal:
    if type(_e_fatal).__name__ in ["RerunException", "StopException", "ScriptControlException"]:
        raise _e_fatal
    st.error(f"🛡️ Escudo Anticaídas Activado — Error interceptado: {_e_fatal}")
    c_r1, c_r2 = st.columns(2)
    with c_r1:
        if st.button("🔄 Reiniciar Sesión Limpia", type="primary", use_container_width=True):
            st.session_state.clear()
            st.rerun()
    with c_r2:
        if st.button("↩️ Reintentar sin borrar datos", use_container_width=True):
            st.rerun()
    with st.expander("🔍 Ver detalles técnicos (Traceback):"):
        st.code(traceback.format_exc())
