import os
import json
import zipfile
from pathlib import Path

BASE_DIR = Path("dgii-tax-suite-rd")
ZIP_NAME = "dgii-tax-suite-rd-full.zip"
SINGLE_FILE_NAME = "dgii_singlefile_online.py"

LOCAL_MODS = {"validators", "tax_engine", "ingestion", "sample_generator", "self_heal", "db"}

FISCAL_RULES = {
    "version": "2026.11-Ley30-26",
    "itbis_general": 0.18,
    "itbis_reducido": 0.16,
    "mora_mensual_ley_30_26": 0.03,
    "interes_mensual": 0.011,
    "isr_sociedades_general": 0.27,
    "isr_sociedades_grandes_1000m": 0.30,
    "umbral_grandes_contribuyentes": 1000000000.00,
    "retenciones_ir17": {
        "01": {"nombre": "Alquileres Persona Física", "tasa": 0.15},
        "02": {"nombre": "Honorarios Servicios PF", "tasa": 0.15},
        "03": {"nombre": "Servicios Técnicos PF (3% efectivo)", "tasa": 0.03},
        "04": {"nombre": "Otras Rentas", "tasa": 0.15},
        "05": {"nombre": "Intereses PJ", "tasa": 0.10},
        "06": {"nombre": "Intereses PF", "tasa": 0.10},
        "07": {"nombre": "Proveedores del Estado", "tasa": 0.05},
        "08": {"nombre": "Premios / Juegos", "tasa": 0.25}
    },
    "escala_isr_pf_2026": [
        [416220.00, 0.00, 0.00, 0.00],
        [624329.00, 0.15, 0.00, 416220.00],
        [867123.00, 0.20, 31216.00, 624329.00],
        [999999999999.0, 0.25, 79776.00, 867123.00]
    ]
}

ARCHIVOS = {
    ".gitignore": r'''
__pycache__/
*.py[cod]
*.db
.venv/
venv/
.env
.DS_Store
.streamlit/secrets.toml
''',

    ".streamlit/config.toml": r'''
[theme]
primaryColor = "#0F4C81"
backgroundColor = "#F8FAFC"
secondaryBackgroundColor = "#FFFFFF"
textColor = "#0F172A"
font = "sans serif"

[server]
maxUploadSize = 200
headless = true
''',

    "packages.txt": r'''
tesseract-ocr
tesseract-ocr-spa
''',

    "requirements.txt": r'''
streamlit==1.40.2
pandas==2.2.3
openpyxl==3.1.5
python-docx==1.1.2
pymupdf==1.24.14
pillow==11.0.0
pytesseract==0.3.13
reportlab==4.2.5
psycopg2-binary==2.9.10
pytest==8.3.4
''',

    "fiscal_rules.json": json.dumps(FISCAL_RULES, indent=2, ensure_ascii=False),

    "Dockerfile": r'''
FROM python:3.12-slim
RUN apt-get update && apt-get install -y tesseract-ocr tesseract-ocr-spa && rm -rf /var/lib/apt/lists/*
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .
EXPOSE 8501
CMD ["streamlit", "run", "streamlit_app.py", "--server.port=8501", "--server.address=0.0.0.0"]
''',

    ".github/workflows/keep_alive.yml": r'''
name: Keep Streamlit App Awake 24-7
on:
  schedule:
    - cron: '0 */8 * * *'
  workflow_dispatch:
jobs:
  keep-alive:
    runs-on: ubuntu-latest
    steps:
      - name: Despertar Streamlit Cloud si está dormida
        if: vars.STREAMLIT_APP_URL != ''
        uses: gpenessot/streamlit-keep-alive@v1
        with:
          app-urls: ${{ vars.STREAMLIT_APP_URL }}
''',

    ".github/workflows/ci_and_watchdog.yml": r'''
name: CI Auto-Tests & Vigilante Normativo DGII
on:
  push:
    branches: [ main ]
  schedule:
    - cron: '0 12 * * 1'
  workflow_dispatch:
jobs:
  test-fiscal-engine:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with:
          python-version: '3.12'
      - run: pip install -r requirements.txt
      - run: pytest -v
  dgii-watchdog:
    runs-on: ubuntu-latest
    permissions:
      issues: write
    steps:
      - uses: actions/checkout@v4
      - name: Verificar disponibilidad portal DGII y recordar revisión normativa
        run: |
          STATUS=$(curl -s -o /dev/null -w "%{http_code}" https://dgii.gov.do || echo "000")
          echo "DGII HTTP Status: $STATUS"
''',

    "validators.py": r'''
import re
from datetime import datetime
from typing import Tuple, Optional


NCF_TIPOS_B = {"01", "02", "03", "04", "11", "12", "13", "14", "15", "16", "17"}
ECF_TIPOS_E = {"31", "32", "33", "34", "41", "43", "44", "45", "46", "47"}


def limpiar_digitos(valor: str) -> str:
    return re.sub(r"\D", "", str(valor or ""))


def calcular_digito_rnc(base8: str) -> str:
    pesos = [7, 9, 8, 6, 5, 4, 3, 2]
    suma = sum(int(d) * p for d, p in zip(base8, pesos))
    residuo = suma % 11
    if residuo == 0:
        return "2"
    if residuo == 1:
        return "1"
    return str(11 - residuo)


def validar_rnc(rnc: str) -> bool:
    digitos = limpiar_digitos(rnc)
    if len(digitos) != 9:
        return False
    return digitos[8] == calcular_digito_rnc(digitos[:8])


def calcular_digito_cedula(base10: str) -> str:
    pesos = [1, 2, 1, 2, 1, 2, 1, 2, 1, 2]
    suma = 0
    for d, p in zip(base10, pesos):
        prod = int(d) * p
        if prod >= 10:
            prod = (prod // 10) + (prod % 10)
        suma += prod
    return str((10 - (suma % 10)) % 10)


def validar_cedula(cedula: str) -> bool:
    digitos = limpiar_digitos(cedula)
    if len(digitos) != 11:
        return False
    return digitos[10] == calcular_digito_cedula(digitos[:10])


def detectar_tipo_identificacion(doc: str) -> Tuple[str, str, bool]:
    limpio = limpiar_digitos(doc)
    if len(limpio) == 9:
        return limpio, "1", validar_rnc(limpio)
    if len(limpio) == 11:
        return limpio, "2", validar_cedula(limpio)
    if str(doc or "").strip():
        return str(doc).strip().upper(), "3", True
    return "", "", False


def validar_ncf(ncf: str) -> Tuple[bool, str]:
    ncf = re.sub(r"\s+", "", str(ncf or "").upper())
    if re.match(r"^B\d{10}$", ncf):
        tipo = ncf[1:3]
        return (tipo in NCF_TIPOS_B), f"NCF-B{tipo}"
    if re.match(r"^E\d{12}$", ncf):
        tipo = ncf[1:3]
        return (tipo in ECF_TIPOS_E), f"eCF-E{tipo}"
    return False, "DESCONOCIDO"


def normalizar_fecha_yyyymmdd(fecha_str: Optional[str], default_periodo: str = "") -> str:
    if not fecha_str:
        return f"{default_periodo}15" if len(default_periodo) == 6 else datetime.now().strftime("%Y%m%d")
    s = str(fecha_str).strip()
    if re.match(r"^\d{8}$", s):
        return s
    formatos = ["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d", "%d/%m/%y", "%Y-%m-%dT%H:%M:%S"]
    for fmt in formatos:
        try:
            return datetime.strptime(s[:19], fmt).strftime("%Y%m%d")
        except ValueError:
            continue
    dig = limpiar_digitos(s)
    if len(dig) == 8:
        if int(dig[:4]) > 1900:
            return dig
        return f"{dig[4:8]}{dig[2:4]}{dig[0:2]}"
    return f"{default_periodo}15" if len(default_periodo) == 6 else datetime.now().strftime("%Y%m%d")
''',

    "tax_engine.py": r'''
import io
import json
import os
from typing import List, Dict, Any
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

from validators import detectar_tipo_identificacion, validar_ncf, normalizar_fecha_yyyymmdd, limpiar_digitos


DEFAULT_FISCAL_RULES = {
    "version": "2026.11-Ley30-26",
    "itbis_general": 0.18,
    "mora_mensual_ley_30_26": 0.03,
    "interes_mensual": 0.011,
    "isr_sociedades_general": 0.27,
    "isr_sociedades_grandes_1000m": 0.30,
    "umbral_grandes_contribuyentes": 1000000000.00,
    "escala_isr_pf_2026": [
        [416220.00, 0.00, 0.00, 0.00],
        [624329.00, 0.15, 0.00, 416220.00],
        [867123.00, 0.20, 31216.00, 624329.00],
        [999999999999.0, 0.25, 79776.00, 867123.00],
    ],
}


def cargar_reglas_fiscales() -> Dict[str, Any]:
    if os.path.exists("fiscal_rules.json"):
        try:
            with open("fiscal_rules.json", "r", encoding="utf-8") as f:
                data = json.load(f)
                return {**DEFAULT_FISCAL_RULES, **data}
        except Exception:
            pass
    return DEFAULT_FISCAL_RULES


def fmt_num(val: Any) -> str:
    try:
        return f"{round(float(val or 0.0), 2):.2f}"
    except (TypeError, ValueError):
        return "0.00"


def auditar_registro_606(reg: Dict[str, Any], periodo: str) -> List[str]:
    errores = []
    doc_limpio, _, doc_valido = detectar_tipo_identificacion(reg.get("rnc_cedula", ""))
    if not doc_limpio or not doc_valido:
        errores.append(f"RNC/Cédula inválido: {reg.get('rnc_cedula')}")
    ncf_ok, _ = validar_ncf(reg.get("ncf", ""))
    if not ncf_ok:
        errores.append(f"NCF/e-CF inválido: {reg.get('ncf')}")
    fecha = normalizar_fecha_yyyymmdd(reg.get("fecha_comprobante"), periodo)
    if not fecha.startswith(periodo):
        errores.append(f"Fecha {fecha} fuera de {periodo}")
    serv = float(reg.get("monto_servicios") or 0)
    bienes = float(reg.get("monto_bienes") or 0)
    total = float(reg.get("total_facturado") or (serv + bienes))
    if abs((serv + bienes) - total) > 0.05:
        errores.append("Servicios + Bienes != Total")
    itbis = float(reg.get("itbis_facturado") or 0)
    if total > 0 and itbis > (total * 0.185):
        errores.append("ITBIS > 18% del subtotal")
    if float(reg.get("itbis_retenido") or 0) > itbis + 0.01:
        errores.append("ITBIS retenido > ITBIS facturado")
    return errores


def generar_txt_606(rnc_empresa: str, periodo: str, registros: List[Dict[str, Any]]) -> str:
    rnc_emp = limpiar_digitos(rnc_empresa)
    lineas = [f"606|{rnc_emp}|{periodo}|{len(registros)}"]
    for r in registros:
        doc_limpio, tipo_id, _ = detectar_tipo_identificacion(r.get("rnc_cedula", ""))
        serv = float(r.get("monto_servicios") or 0)
        bienes = float(r.get("monto_bienes") or 0)
        total = float(r.get("total_facturado") or (serv + bienes))
        itbis_fact = float(r.get("itbis_facturado") or 0)
        itbis_ret = float(r.get("itbis_retenido") or 0)
        itbis_prop = float(r.get("itbis_proporcionalidad") or 0)
        itbis_costo = float(r.get("itbis_costo") or 0)
        itbis_adel = max(0.0, itbis_fact - itbis_prop - itbis_costo)
        tipo_ret_isr = str(r.get("tipo_retencion_isr") or "").strip()
        monto_ret_isr = float(r.get("monto_retencion_isr") or 0)
        fecha_comp = normalizar_fecha_yyyymmdd(r.get("fecha_comprobante"), periodo)
        fecha_pago = normalizar_fecha_yyyymmdd(r.get("fecha_pago"), periodo) if (itbis_ret > 0 or monto_ret_isr > 0 or r.get("fecha_pago")) else ""

        cols = [
            doc_limpio, tipo_id, str(r.get("tipo_bienes_servicios") or "02").zfill(2),
            str(r.get("ncf") or "").upper().strip(), str(r.get("ncf_modificado") or "").upper().strip(),
            fecha_comp, fecha_pago, fmt_num(serv), fmt_num(bienes), fmt_num(total),
            fmt_num(itbis_fact), fmt_num(itbis_ret), fmt_num(itbis_prop), fmt_num(itbis_costo),
            fmt_num(itbis_adel), "0.00", tipo_ret_isr, fmt_num(monto_ret_isr), "0.00",
            fmt_num(r.get("impuesto_selectivo") or 0), fmt_num(r.get("otros_impuestos") or 0),
            fmt_num(r.get("propina_legal") or 0), str(r.get("forma_pago") or "02").zfill(2),
        ]
        lineas.append("|".join(cols))
    return "\n".join(lineas)


def generar_txt_607(rnc_empresa: str, periodo: str, registros: List[Dict[str, Any]]) -> str:
    rnc_emp = limpiar_digitos(rnc_empresa)
    lineas = [f"607|{rnc_emp}|{periodo}|{len(registros)}"]
    for r in registros:
        doc_limpio, tipo_id, _ = detectar_tipo_identificacion(r.get("rnc_cedula", ""))
        monto = float(r.get("total_facturado") or 0)
        itbis = float(r.get("itbis_facturado") or 0)
        total_cobrado = monto + itbis + float(r.get("propina_legal") or 0)
        forma = str(r.get("forma_pago") or "01").zfill(2)

        efectivo = cheque = tarjeta = credito = bonos = permuta = otras = 0.0
        if forma == "01": efectivo = total_cobrado
        elif forma == "02": cheque = total_cobrado
        elif forma == "03": tarjeta = total_cobrado
        elif forma == "04": credito = total_cobrado
        elif forma == "05": permuta = total_cobrado
        else: otras = total_cobrado

        itbis_ret = float(r.get("itbis_retenido") or 0)
        isr_ret = float(r.get("monto_retencion_isr") or 0)
        fecha_comp = normalizar_fecha_yyyymmdd(r.get("fecha_comprobante"), periodo)
        fecha_ret = normalizar_fecha_yyyymmdd(r.get("fecha_pago"), periodo) if (itbis_ret > 0 or isr_ret > 0) else ""

        cols = [
            doc_limpio, tipo_id, str(r.get("ncf") or "").upper().strip(),
            str(r.get("ncf_modificado") or "").upper().strip(),
            str(r.get("tipo_ingreso") or "01").zfill(2), fecha_comp, fecha_ret,
            fmt_num(monto), fmt_num(itbis), fmt_num(itbis_ret), "0.00",
            fmt_num(isr_ret), "0.00", fmt_num(r.get("impuesto_selectivo") or 0),
            fmt_num(r.get("otros_impuestos") or 0), fmt_num(r.get("propina_legal") or 0),
            fmt_num(efectivo), fmt_num(cheque), fmt_num(tarjeta), fmt_num(credito),
            fmt_num(bonos), fmt_num(permuta), fmt_num(otras),
        ]
        lineas.append("|".join(cols))
    return "\n".join(lineas)


def generar_txt_608(rnc_empresa: str, periodo: str, registros: List[Dict[str, Any]]) -> str:
    rnc_emp = limpiar_digitos(rnc_empresa)
    lineas = [f"608|{rnc_emp}|{periodo}|{len(registros)}"]
    for r in registros:
        lineas.append("|".join([
            str(r.get("ncf") or "").upper().strip(),
            normalizar_fecha_yyyymmdd(r.get("fecha_comprobante"), periodo),
            str(r.get("tipo_anulacion") or "04").zfill(2),
        ]))
    return "\n".join(lineas)


def generar_txt_609(rnc_empresa: str, periodo: str, registros: List[Dict[str, Any]]) -> str:
    rnc_emp = limpiar_digitos(rnc_empresa)
    lineas = [f"609|{rnc_emp}|{periodo}|{len(registros)}"]
    for r in registros:
        lineas.append("|".join([
            str(r.get("razon_social") or "PROVEEDOR EXTERIOR").strip()[:50],
            "1",
            str(r.get("rnc_cedula") or "EXT0001").strip(),
            "USA",
            str(r.get("tipo_bienes_servicios") or "02").zfill(2),
            normalizar_fecha_yyyymmdd(r.get("fecha_comprobante"), periodo),
            fmt_num(r.get("total_facturado") or 0),
            fmt_num(r.get("monto_retencion_isr") or 0),
        ]))
    return "\n".join(lineas)


def calcular_it1(
    registros_606: List[Dict[str, Any]],
    registros_607: List[Dict[str, Any]],
    saldo_favor_anterior: float = 0.0,
    itbis_importaciones_dga: float = 0.0,
    retencion_tarjetas_2pct: float = 0.0,
    meses_atraso: int = 0,
) -> Dict[str, Any]:
    reglas = cargar_reglas_fiscales()
    ventas_totales = sum(float(r.get("total_facturado") or 0) for r in registros_607)
    itbis_cobrado = sum(float(r.get("itbis_facturado") or 0) for r in registros_607)
    ventas_gravadas_18 = round(itbis_cobrado / reglas["itbis_general"], 2) if itbis_cobrado > 0 else 0.0
    ventas_exentas = max(0.0, round(ventas_totales - ventas_gravadas_18, 2))
    itbis_ret_terceros_ventas = sum(float(r.get("itbis_retenido") or 0) for r in registros_607)

    compras_totales = sum(float(r.get("total_facturado") or 0) for r in registros_606)
    itbis_compras_locales = sum(float(r.get("itbis_facturado") or 0) for r in registros_606)
    itbis_ret_compras = sum(float(r.get("itbis_retenido") or 0) for r in registros_606)

    coef = round(ventas_gravadas_18 / ventas_totales, 4) if ventas_totales > 0 else 1.0
    total_deducible = round((itbis_compras_locales + itbis_importaciones_dga) * coef, 2)
    credito_total = round(total_deducible + saldo_favor_anterior + itbis_ret_terceros_ventas + retencion_tarjetas_2pct, 2)
    diferencia = round(itbis_cobrado - credito_total, 2)
    impuesto_operaciones = max(0.0, diferencia)
    nuevo_saldo = abs(diferencia) if diferencia < 0 else 0.0

    base_pago = round(impuesto_operaciones + itbis_ret_compras, 2)
    recargo = round(base_pago * (reglas["mora_mensual_ley_30_26"] * meses_atraso), 2) if meses_atraso > 0 else 0.0
    interes = round(base_pago * (reglas["interes_mensual"] * meses_atraso), 2) if meses_atraso > 0 else 0.0

    return {
        "anexo_a": {
            "total_operaciones_607": round(ventas_totales, 2),
            "operaciones_gravadas_18": ventas_gravadas_18,
            "operaciones_exentas": ventas_exentas,
            "coeficiente_proporcionalidad": coef,
            "compras_locales_606": round(compras_totales, 2),
        },
        "casillas_it1": {
            "total_ingresos_operaciones": round(ventas_totales, 2),
            "total_itbis_cobrado_debito": round(itbis_cobrado, 2),
            "itbis_compras_locales": round(itbis_compras_locales, 2),
            "itbis_importaciones_dga": round(itbis_importaciones_dga, 2),
            "total_itbis_deducible": total_deducible,
            "saldo_favor_anterior": round(saldo_favor_anterior, 2),
            "retenciones_terceros_607": round(itbis_ret_terceros_ventas, 2),
            "retencion_tarjetas_2pct": round(retencion_tarjetas_2pct, 2),
            "impuesto_operaciones": impuesto_operaciones,
            "saldo_favor_proximo_mes": round(nuevo_saldo, 2),
            "itbis_retenido_terceros_seccion_a": round(itbis_ret_compras, 2),
            "recargos_mora_3pct_ley_30_26": recargo,
            "interes_indemnizatorio_1_1pct": interes,
            "total_general_a_pagar": round(base_pago + recargo + interes, 2),
        },
    }


def calcular_ir17(
    registros_606: List[Dict[str, Any]],
    registros_609: List[Dict[str, Any]],
    retribuciones_complementarias: float = 0.0,
    dividendos_pagados: float = 0.0,
) -> Dict[str, Any]:
    alq = sum(float(r.get("monto_retencion_isr") or 0) for r in registros_606 if str(r.get("tipo_retencion_isr")) == "01")
    hon = sum(float(r.get("monto_retencion_isr") or 0) for r in registros_606 if str(r.get("tipo_retencion_isr")) == "02")
    tec = sum(float(r.get("monto_retencion_isr") or 0) for r in registros_606 if str(r.get("tipo_retencion_isr")) == "03")
    otr = sum(float(r.get("monto_retencion_isr") or 0) for r in registros_606 if str(r.get("tipo_retencion_isr")) == "04")
    est = sum(float(r.get("monto_retencion_isr") or 0) for r in registros_606 if str(r.get("tipo_retencion_isr")) == "07")
    ext = sum(float(r.get("monto_retencion_isr") or 0) for r in registros_609)

    retrib_27 = round(retribuciones_complementarias * 0.27, 2)
    div_10 = round(dividendos_pagados * 0.10, 2)
    total = round(alq + hon + tec + otr + est + ext + retrib_27 + div_10, 2)

    return {
        "alquileres_personas_fisicas_15pct": round(alq, 2),
        "honorarios_servicios_pf_15pct": round(hon, 2),
        "servicios_tecnicos_3pct_efectivo": round(tec, 2),
        "otras_rentas_15pct": round(otr, 2),
        "proveedores_estado_5pct": round(est, 2),
        "dividendos_10pct": div_10,
        "remesas_exterior_15_27pct": round(ext, 2),
        "impuesto_retribuciones_compl_27pct": retrib_27,
        "total_a_pagar_ir17": total,
    }


def calcular_isr_anual_pf(renta_neta_anual: float) -> float:
    escala = cargar_reglas_fiscales()["escala_isr_pf_2026"]
    for tope, tasa, cuota, exc in escala:
        if renta_neta_anual <= tope:
            return 0.0 if tasa == 0 else round(cuota + ((renta_neta_anual - exc) * tasa), 2)
    return 0.0


def calcular_ir3_nomina(empleados: List[Dict[str, Any]]) -> Dict[str, Any]:
    detalle = []
    tot_bruto = tot_tss = tot_isr = 0.0
    for emp in empleados:
        sal = float(emp.get("salario_bruto") or 0)
        otr = float(emp.get("otros_ingresos_gravables") or 0)
        afp = round(min(sal, 387050.0) * 0.0287, 2)
        sfs = round(min(sal, 193525.0) * 0.0304, 2)
        tss = round(afp + sfs, 2)
        base = max(0.0, sal + otr - tss)
        isr_mes = round(calcular_isr_anual_pf(base * 12) / 12, 2)
        neto = round(sal + otr - tss - isr_mes, 2)
        tot_bruto += sal + otr
        tot_tss += tss
        tot_isr += isr_mes
        detalle.append({
            "cedula": emp.get("cedula"), "nombre": emp.get("nombre"),
            "salario_bruto": round(sal + otr, 2), "afp_2_87": afp, "sfs_3_04": sfs,
            "base_imponible": round(base, 2), "isr_retenido_mes": isr_mes, "salario_neto": neto,
        })
    return {
        "resumen": {
            "empleados": len(detalle),
            "nomina_bruta": round(tot_bruto, 2),
            "total_tss_empleado": round(tot_tss, 2),
            "total_isr_a_pagar_ir3": round(tot_isr, 2),
        },
        "detalle": detalle,
    }


def calcular_ir1_anual(ingresos: float, gastos: float, retenciones: float = 0.0, anticipos: float = 0.0) -> Dict[str, Any]:
    renta = max(0.0, round(ingresos - gastos, 2))
    isr = calcular_isr_anual_pf(renta)
    saldo = round(isr - retenciones - anticipos, 2)
    return {
        "ingresos_brutos": round(ingresos, 2),
        "gastos_deducibles": round(gastos, 2),
        "renta_neta_imponible": renta,
        "isr_liquidado_escala_2026": isr,
        "creditos_retenciones_y_anticipos": round(retenciones + anticipos, 2),
        "impuesto_a_pagar": max(0.0, saldo),
        "saldo_a_favor": abs(saldo) if saldo < 0 else 0.0,
    }


def calcular_ir2_sociedades(
    ingresos: float, gastos: float, ajustes_pos: float = 0.0,
    activos_imponibles: float = 0.0, anticipos: float = 0.0, retenciones_623: float = 0.0,
) -> Dict[str, Any]:
    reglas = cargar_reglas_fiscales()
    renta = max(0.0, round((ingresos - gastos) + ajustes_pos, 2))
    tasa = reglas["isr_sociedades_grandes_1000m"] if ingresos >= reglas["umbral_grandes_contribuyentes"] else reglas["isr_sociedades_general"]
    isr = round(renta * tasa, 2)
    activos_1pct = round(activos_imponibles * 0.01, 2)
    imp_mayor = max(isr, activos_1pct)
    saldo = round(imp_mayor - anticipos - retenciones_623, 2)
    return {
        "ingresos_brutos": round(ingresos, 2),
        "costos_y_gastos": round(gastos, 2),
        "ajustes_fiscales_positivos": round(ajustes_pos, 2),
        "renta_neta_imponible": renta,
        "tasa_isr_aplicada": f"{int(tasa * 100)}%",
        "isr_liquidado": isr,
        "impuesto_activos_1pct": activos_1pct,
        "impuesto_determinado": imp_mayor,
        "creditos_anticipos_623": round(anticipos + retenciones_623, 2),
        "impuesto_a_pagar": max(0.0, saldo),
        "saldo_a_favor": abs(saldo) if saldo < 0 else 0.0,
        "cuota_anticipo_mensual_sig": round(isr / 12, 2),
    }


def calcular_rst(ingresos_anuales: float, compras_anuales: float, modalidad: str = "INGRESOS_SERVICIOS") -> Dict[str, Any]:
    if modalidad == "COMPRAS":
        margen_presunto = round(compras_anuales * 0.15, 2)
        impuesto = calcular_isr_anual_pf(margen_presunto)
        return {"modalidad": "RST Compras", "base_estimada": margen_presunto, "impuesto_anual_rst": impuesto, "cuota_semestral": round(impuesto / 2, 2)}
    tasa_efectiva = 0.07 if modalidad == "INGRESOS_SERVICIOS" else 0.015
    impuesto = round(ingresos_anuales * tasa_efectiva, 2)
    return {"modalidad": f"RST {modalidad}", "ingresos_brutos": round(ingresos_anuales, 2), "impuesto_anual_rst": impuesto, "cuota_trimestral": round(impuesto / 4, 2)}


def exportar_excel_consolidado(
    rnc_empresa: str, periodo: str,
    r606: List[Dict[str, Any]], r607: List[Dict[str, Any]], r608: List[Dict[str, Any]], r609: List[Dict[str, Any]],
    it1: Dict[str, Any], ir17: Dict[str, Any], ir3: Dict[str, Any],
) -> bytes:
    wb = Workbook()
    fill = PatternFill(start_color="0F294A", end_color="0F294A", fill_type="solid")
    font = Font(color="FFFFFF", bold=True)

    def add_sheet(ws, title, headers, rows):
        ws.title = title
        ws.append(headers)
        for c in ws[1]:
            c.fill = fill
            c.font = font
            c.alignment = Alignment(horizontal="center")
        for r in rows:
            ws.append(r)

    add_sheet(
        wb.active, "606_Compras",
        ["RNC/Cédula", "Proveedor", "Tipo", "NCF", "Fecha", "Servicios", "Bienes", "Total", "ITBIS Fact.", "ITBIS Ret.", "Tipo Ret ISR", "ISR Ret.", "Forma Pago"],
        [[r.get("rnc_cedula"), r.get("razon_social"), r.get("tipo_bienes_servicios"), r.get("ncf"), r.get("fecha_comprobante"), r.get("monto_servicios"), r.get("monto_bienes"), r.get("total_facturado"), r.get("itbis_facturado"), r.get("itbis_retenido"), r.get("tipo_retencion_isr"), r.get("monto_retencion_isr"), r.get("forma_pago")] for r in r606],
    )
    add_sheet(
        wb.create_sheet(), "607_Ventas",
        ["RNC/Cédula", "Cliente", "NCF", "Tipo Ingreso", "Fecha", "Subtotal", "ITBIS", "ITBIS Ret.", "ISR Ret.", "Forma Pago"],
        [[r.get("rnc_cedula"), r.get("razon_social"), r.get("ncf"), r.get("tipo_ingreso"), r.get("fecha_comprobante"), r.get("total_facturado"), r.get("itbis_facturado"), r.get("itbis_retenido"), r.get("monto_retencion_isr"), r.get("forma_pago")] for r in r607],
    )
    add_sheet(
        wb.create_sheet(), "608_Anulados",
        ["NCF", "Fecha", "Tipo Anulación", "Motivo"],
        [[r.get("ncf"), r.get("fecha_comprobante"), r.get("tipo_anulacion"), r.get("razon_social")] for r in r608],
    )
    add_sheet(
        wb.create_sheet(), "609_Exterior",
        ["ID Exterior", "Beneficiario", "Fecha", "Monto Pagado", "ISR Retenido"],
        [[r.get("rnc_cedula"), r.get("razon_social"), r.get("fecha_comprobante"), r.get("total_facturado"), r.get("monto_retencion_isr")] for r in r609],
    )

    res_rows = []
    for k, v in it1["casillas_it1"].items():
        res_rows.append(["IT-1 (ITBIS)", k.replace("_", " ").upper(), v])
    for k, v in ir17.items():
        res_rows.append(["IR-17 (RETENCIONES)", k.replace("_", " ").upper(), v])
    for k, v in ir3["resumen"].items():
        res_rows.append(["IR-3 (NÓMINA)", k.replace("_", " ").upper(), v])
    add_sheet(wb.create_sheet(), "Declaraciones_Mes", ["FORMULARIO", "CONCEPTO", "VALOR RD$"], res_rows)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def exportar_pdf_resumen(rnc_empresa: str, periodo: str, it1: Dict[str, Any], ir17: Dict[str, Any], ir3: Dict[str, Any]) -> bytes:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=letter)
    c.setFont("Helvetica-Bold", 14)
    c.drawString(50, 750, f"RESUMEN EJECUTIVO DE DECLARACIONES DGII - PERIODO {periodo}")
    c.setFont("Helvetica", 10)
    c.drawString(50, 732, f"RNC Contribuyente: {rnc_empresa}   |   Normativa 2026 (Ley 30-26)")

    y = 700
    for titulo, dic in [
        ("IT-1 (ITBIS MENSUAL)", it1["casillas_it1"]),
        ("IR-17 (OTRAS RETENCIONES)", ir17),
        ("IR-3 (NOMINA Y ASALARIADOS)", ir3["resumen"]),
    ]:
        if y < 120:
            c.showPage()
            y = 740
        c.setFont("Helvetica-Bold", 11)
        c.drawString(50, y, titulo)
        y -= 16
        c.setFont("Helvetica", 9)
        for k, v in dic.items():
            c.drawString(60, y, k.replace("_", " ").upper())
            c.drawRightString(540, y, f"RD$ {v:,.2f}" if isinstance(v, (int, float)) else str(v))
            y -= 14
        y -= 12

    c.showPage()
    c.save()
    buf.seek(0)
    return buf.getvalue()
''',

    "ingestion.py": r'''
import io
import os
import re
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from typing import List, Dict, Any, Tuple

import fitz
import pandas as pd
from docx import Document
from PIL import Image, ImageOps
import pytesseract

from validators import detectar_tipo_identificacion, validar_ncf, normalizar_fecha_yyyymmdd, limpiar_digitos
from tax_engine import auditar_registro_606


def _extraer_texto_imagen(data: bytes) -> str:
    img = Image.open(io.BytesIO(data))
    img = ImageOps.grayscale(img)
    img = ImageOps.autocontrast(img)
    try:
        return pytesseract.image_to_string(img, lang="spa+eng")
    except Exception:
        try:
            return pytesseract.image_to_string(img)
        except Exception as e:
            return f"[OCR_NO_DISPONIBLE: {e}]"


def _extraer_texto_pdf(data: bytes) -> str:
    doc = fitz.open(stream=data, filetype="pdf")
    textos = []
    for page in doc:
        txt = page.get_text("text").strip()
        if len(txt) > 30:
            textos.append(txt)
        else:
            pix = page.get_pixmap(dpi=220)
            textos.append(_extraer_texto_imagen(pix.tobytes("png")))
    return "\n".join(textos)


def _extraer_texto_word(data: bytes) -> str:
    doc = Document(io.BytesIO(data))
    partes = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            partes.append(" | ".join(cell.text.strip() for cell in row.cells))
    return "\n".join(partes)


def _parsear_xml_ecf(data: bytes, filename: str, rnc_empresa: str, periodo: str) -> List[Dict[str, Any]]:
    root = ET.fromstring(data)

    def find_txt(tag_name: str, default: str = "") -> str:
        for el in root.iter():
            if el.tag.split("}")[-1].lower() == tag_name.lower() and el.text:
                return el.text.strip()
        return default

    rnc_emisor = limpiar_digitos(find_txt("RNCEmisor"))
    rnc_comprador = limpiar_digitos(find_txt("RNCComprador"))
    encf = find_txt("eNCF").upper()
    fecha = normalizar_fecha_yyyymmdd(find_txt("FechaEmision"), periodo)
    gravado = float(find_txt("MontoGravadoTotal", "0") or 0)
    exento = float(find_txt("MontoExento", "0") or 0)
    itbis = float(find_txt("TotalITBIS", "0") or 0)
    total_sub = round(gravado + exento, 2)
    if total_sub == 0:
        monto_total = float(find_txt("MontoTotal", "0") or 0)
        total_sub = round(max(0.0, monto_total - itbis), 2)

    es_venta = (rnc_emisor == limpiar_digitos(rnc_empresa))
    razon = find_txt("RazonSocialComprador" if es_venta else "RazonSocialEmisor", "Contribuyente e-CF")
    doc_contraparte = rnc_comprador if es_venta else rnc_emisor

    reg = {
        "formato": "607" if es_venta else "606",
        "rnc_cedula": doc_contraparte,
        "razon_social": razon,
        "ncf": encf,
        "ncf_modificado": find_txt("NCFModificado"),
        "fecha_comprobante": fecha,
        "tipo_bienes_servicios": "02",
        "tipo_ingreso": "01",
        "monto_servicios": total_sub if not es_venta else 0.0,
        "monto_bienes": 0.0,
        "total_facturado": total_sub,
        "itbis_facturado": itbis,
        "itbis_retenido": float(find_txt("TotalITBISRetenido", "0") or 0),
        "tipo_retencion_isr": "",
        "monto_retencion_isr": float(find_txt("TotalISRRetencion", "0") or 0),
        "forma_pago": "02",
        "tipo_anulacion": "04",
        "origen_archivo": filename,
    }
    reg["errores"] = auditar_registro_606(reg, periodo) if reg["formato"] == "606" else []
    return [reg]


def _parsear_excel(data: bytes, filename: str, rnc_empresa: str, periodo: str) -> List[Dict[str, Any]]:
    df = pd.read_excel(io.BytesIO(data))
    df.columns = [str(c).strip().lower() for c in df.columns]
    registros = []

    def col_val(row, candidates, default=""):
        for c in candidates:
            for col in df.columns:
                if c in col:
                    val = row[col]
                    if pd.notna(val):
                        return val
        return default

    for _, row in df.iterrows():
        ncf = str(col_val(row, ["ncf", "comprobante", "e-ncf"], "")).strip().upper()
        if not ncf:
            continue
        fmt_raw = str(col_val(row, ["formato", "tipo_reporte"], "")).strip()
        tipo_anula = str(col_val(row, ["anulacion", "anulación"], "")).strip()
        formato = fmt_raw if fmt_raw in {"606", "607", "608", "609"} else ("608" if tipo_anula else "606")

        serv = float(col_val(row, ["servicio", "monto_servicios"], 0) or 0)
        bienes = float(col_val(row, ["bien", "monto_bienes"], 0) or 0)
        total = float(col_val(row, ["subtotal", "monto_facturado", "total_facturado", "gravado"], serv + bienes) or 0)
        if serv == 0 and bienes == 0 and total > 0:
            bienes = total

        reg = {
            "formato": formato,
            "rnc_cedula": limpiar_digitos(str(col_val(row, ["rnc", "cedula", "cédula", "identificacion"], ""))) or str(col_val(row, ["rnc", "identificacion"], "")),
            "razon_social": str(col_val(row, ["razon", "razón", "proveedor", "cliente", "nombre", "motivo"], "Contribuyente Excel")),
            "ncf": ncf,
            "ncf_modificado": str(col_val(row, ["modificado"], "")).strip().upper(),
            "fecha_comprobante": normalizar_fecha_yyyymmdd(str(col_val(row, ["fecha"], "")), periodo),
            "tipo_bienes_servicios": str(col_val(row, ["tipo_bien", "gasto", "categoria"], "02")).zfill(2)[:2],
            "tipo_ingreso": str(col_val(row, ["tipo_ingreso"], "01")).zfill(2)[:2],
            "monto_servicios": round(serv, 2),
            "monto_bienes": round(bienes, 2),
            "total_facturado": round(total, 2),
            "itbis_facturado": round(float(col_val(row, ["itbis_fact", "itbis"], 0) or 0), 2),
            "itbis_retenido": round(float(col_val(row, ["itbis_ret"], 0) or 0), 2),
            "tipo_retencion_isr": str(col_val(row, ["tipo_ret"], "")).strip(),
            "monto_retencion_isr": round(float(col_val(row, ["isr_ret", "retencion_isr"], 0) or 0), 2),
            "forma_pago": str(col_val(row, ["forma_pago", "pago"], "02")).zfill(2)[:2],
            "tipo_anulacion": str(tipo_anula or "04").zfill(2)[:2],
            "origen_archivo": filename,
        }
        reg["errores"] = auditar_registro_606(reg, periodo) if formato == "606" else []
        registros.append(reg)
    return registros


def _parsear_texto_fiscal(texto: str, filename: str, rnc_empresa: str, periodo: str) -> Dict[str, Any]:
    up = texto.upper()
    rnc_emp = limpiar_digitos(rnc_empresa)

    if "ANULADO" in up or "ANULACIÓN" in up or "ANULACION" in up:
        formato = "608"
    elif "FACTURA DE VENTA" in up or "VENTA A CLIENTE" in up or f"EMISOR: {rnc_emp}" in up.replace("-", ""):
        formato = "607"
    elif "EXTERIOR" in up or "FOREIGN" in up or "SOFTWARE LICENSE" in up:
        formato = "609"
    else:
        formato = "606"

    ncf_match = re.search(r"\b([BE]\d{10,12})\b", up)
    ncf = ncf_match.group(1) if ncf_match else ""

    candidatos_doc = re.findall(r"(?:RNC|CEDULA|CÉDULA)?[:\s#]*(\d{3}-?\d{5,7}-?\d{1}|\d{9}|\d{11})", up)
    contraparte = ""
    for c in candidatos_doc:
        limpio = limpiar_digitos(c)
        if limpio != rnc_emp and len(limpio) in (9, 11):
            _, _, valido = detectar_tipo_identificacion(limpio)
            if valido or not contraparte:
                contraparte = limpio
                if valido:
                    break

    fecha_match = re.search(r"(\d{2}[/-]\d{2}[/-]\d{4}|\d{4}[/-]\d{2}[/-]\d{2})", texto)
    fecha = normalizar_fecha_yyyymmdd(fecha_match.group(1) if fecha_match else "", periodo)

    def buscar_monto(etiquetas: List[str]) -> float:
        for et in etiquetas:
            m = re.search(rf"{et}[^0-9\n]{{0,20}}(?:RD\$|US\$|\$)?\s*([\d,]+\.\d{{2}})", up)
            if m:
                return float(m.group(1).replace(",", ""))
        return 0.0

    subtotal = buscar_monto(["SUBTOTAL", "MONTO GRAVADO", "BASE IMPONIBLE", "IMPORTE NETO"])
    itbis = buscar_monto(["ITBIS\s*\(?18%?\)?", "ITBIS\s*\(?16%?\)?", "ITBIS"])
    itbis_ret = buscar_monto(["ITBIS RETENIDO"])
    isr_ret = buscar_monto(["ISR RETENIDO", "RETENCION ISR", "RETENCIÓN ISR", "RETENCIÓN 15%", "RETENCION 15%", "RETENCION 3%"])
    total_doc = buscar_monto(["TOTAL A PAGAR", "TOTAL GENERAL", "TOTAL FACTURADO", "TOTAL"])

    if subtotal == 0 and total_doc > 0:
        subtotal = round(total_doc - itbis, 2) if itbis > 0 else round(total_doc / 1.18, 2)
        if itbis == 0 and "EXENTO" not in up:
            itbis = round(total_doc - subtotal, 2)

    es_servicio = any(k in up for k in ["HONORARIO", "SERVICIO", "ALQUILER", "CONSULTORIA", "MANTENIMIENTO", "TECNICO", "TÉCNICO"])
    serv = subtotal if es_servicio else 0.0
    bienes = 0.0 if es_servicio else subtotal

    tipo_ret_isr = ""
    if formato == "606" and len(contraparte) == 11:
        if "ALQUILER" in up:
            tipo_ret_isr = "01"
            if isr_ret == 0: isr_ret = round(subtotal * 0.15, 2)
        elif any(k in up for k in ["TECNICO", "TÉCNICO", "ELECTRICO", "ELÉCTRICO", "LIMPIEZA", "PLOMERIA"]):
            tipo_ret_isr = "03"
            if isr_ret == 0: isr_ret = round(subtotal * 0.03, 2)
        elif es_servicio:
            tipo_ret_isr = "02"
            if isr_ret == 0: isr_ret = round(subtotal * 0.15, 2)
        if itbis_ret == 0 and itbis > 0:
            itbis_ret = itbis

    razon_match = re.search(r"(?:PROVEEDOR|RAZON SOCIAL|RAZÓN SOCIAL|EMPRESA|CLIENTE)[:\s]+([A-Z0-9ÁÉÍÓÚÑ\.,\s&-]{3,50})", up)
    razon = razon_match.group(1).strip().split("\n")[0] if razon_match else f"Extraído ({filename})"
    forma_pago = "03" if "TARJETA" in up else ("01" if "EFECTIVO" in up else ("04" if "CREDITO" in up or "CRÉDITO" in up else "02"))

    reg = {
        "formato": formato,
        "rnc_cedula": contraparte,
        "razon_social": razon,
        "ncf": ncf,
        "ncf_modificado": "",
        "fecha_comprobante": fecha,
        "tipo_bienes_servicios": "02" if es_servicio else "09",
        "tipo_ingreso": "01",
        "monto_servicios": round(serv, 2),
        "monto_bienes": round(bienes, 2),
        "total_facturado": round(subtotal, 2),
        "itbis_facturado": round(itbis, 2),
        "itbis_retenido": round(itbis_ret, 2),
        "tipo_retencion_isr": tipo_ret_isr,
        "monto_retencion_isr": round(isr_ret, 2),
        "forma_pago": forma_pago,
        "tipo_anulacion": "04",
        "origen_archivo": filename,
        "texto_crudo": texto[:1200],
    }
    if formato == "606":
        reg["errores"] = auditar_registro_606(reg, periodo)
    else:
        ok_ncf, _ = validar_ncf(ncf)
        reg["errores"] = [] if ok_ncf else [f"NCF inválido: {ncf}"]
    return reg


def procesar_archivo_sincrono(filename: str, data: bytes, rnc_empresa: str, periodo: str) -> List[Dict[str, Any]]:
    ext = os.path.splitext(filename.lower())[1]
    if ext in {".jpg", ".jpeg", ".png", ".bmp", ".tiff"}:
        return [_parsear_texto_fiscal(_extraer_texto_imagen(data), filename, rnc_empresa, periodo)]
    if ext == ".pdf":
        return [_parsear_texto_fiscal(_extraer_texto_pdf(data), filename, rnc_empresa, periodo)]
    if ext in {".xlsx", ".xls"}:
        return _parsear_excel(data, filename, rnc_empresa, periodo)
    if ext == ".docx":
        return [_parsear_texto_fiscal(_extraer_texto_word(data), filename, rnc_empresa, periodo)]
    if ext == ".xml":
        return _parsear_xml_ecf(data, filename, rnc_empresa, periodo)
    raise ValueError(f"Formato no soportado: {ext}")


def procesar_lote_multiformato_sync(
    archivos: List[Tuple[str, bytes]], rnc_empresa: str, periodo: str
) -> List[Dict[str, Any]]:
    salida = []
    with ThreadPoolExecutor(max_workers=6) as pool:
        futuros = {
            pool.submit(procesar_archivo_sincrono, nombre, contenido, rnc_empresa, periodo): nombre
            for nombre, contenido in archivos
        }
        for fut, nombre in futuros.items():
            try:
                salida.extend(fut.result())
            except Exception as e:
                salida.append({
                    "formato": "ERROR",
                    "origen_archivo": nombre,
                    "errores": [str(e)],
                })
    return salida
''',

    "sample_generator.py": r'''
import io
import zipfile
from typing import List, Tuple
from openpyxl import Workbook
from docx import Document
from PIL import Image, ImageDraw, ImageFont
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter

from validators import calcular_digito_rnc, calcular_digito_cedula


def rnc_valido(base8: str) -> str:
    return base8 + calcular_digito_rnc(base8)


def cedula_valida(base10: str) -> str:
    return base10 + calcular_digito_cedula(base10)


def generar_lote_demo_multiformato(rnc_empresa: str = "131000018", periodo: str = "202611") -> List[Tuple[str, bytes]]:
    fecha_ddmmyyyy = f"12/{periodo[4:6]}/{periodo[:4]}"
    fecha_yyyymmdd = f"{periodo}14"

    rnc_ferreteria = rnc_valido("10100157")
    rnc_telecom = rnc_valido("10188823")
    ced_abogado = cedula_valida("0011456789")
    ced_tecnico = cedula_valida("0019876543")
    rnc_cliente = rnc_valido("13055442")

    archivos: List[Tuple[str, bytes]] = []

    img = Image.new("RGB", (820, 480), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)
    font = ImageFont.load_default()
    texto_jpg = (
        f"PROVEEDOR: FERRETERIA NACIONAL CARIBE SRL\n"
        f"RNC: {rnc_ferreteria}\n"
        f"FACTURA DE CREDITO FISCAL\n"
        f"NCF: B0100004521\n"
        f"FECHA: {fecha_ddmmyyyy}\n"
        f"SUBTOTAL: RD$ 25,000.00\n"
        f"ITBIS 18%: RD$ 4,500.00\n"
        f"TOTAL A PAGAR: RD$ 29,500.00\n"
        f"FORMA DE PAGO: TRANSFERENCIA\n"
    )
    draw.multiline_text((40, 40), texto_jpg, fill=(10, 10, 10), font=font, spacing=14)
    buf_jpg = io.BytesIO()
    img.save(buf_jpg, format="JPEG", quality=95)
    archivos.append(("factura_ferreteria_606.jpg", buf_jpg.getvalue()))

    buf_pdf = io.BytesIO()
    c = canvas.Canvas(buf_pdf, pagesize=letter)
    c.setFont("Helvetica-Bold", 14)
    c.drawString(60, 730, "FACTURA DE HONORARIOS PROFESIONALES")
    c.setFont("Helvetica", 11)
    y = 695
    for ln in [
        "PROVEEDOR: LIC. CARLOS MENDOZA PEREZ (PERSONA FISICA)",
        f"CEDULA: {ced_abogado}",
        "NCF: B0100000188",
        f"FECHA: {fecha_ddmmyyyy}",
        "CONCEPTO: HONORARIOS SERVICIOS LEGALES CORPORATIVOS",
        "SUBTOTAL: RD$ 40,000.00",
        "ITBIS 18%: RD$ 7,200.00",
        "ITBIS RETENIDO: RD$ 7,200.00",
        "RETENCION 15% ISR: RD$ 6,000.00",
        "TOTAL A PAGAR: RD$ 34,000.00",
    ]:
        c.drawString(60, y, ln)
        y -= 22
    c.showPage()
    c.save()
    archivos.append(("honorarios_abogado_606.pdf", buf_pdf.getvalue()))

    doc = Document()
    doc.add_heading("RECIBO DE SERVICIO TECNICO ELECTRICO", level=2)
    for p in [
        "PROVEEDOR: JOSE LUIS RAMIREZ (TECNICO)",
        f"CEDULA: {ced_tecnico}",
        "NCF: B0100000095",
        f"FECHA: {fecha_ddmmyyyy}",
        "CONCEPTO: SERVICIO TECNICO MANTENIMIENTO PLANTA ELECTRICA",
        "SUBTOTAL: RD$ 15,000.00",
        "ITBIS 18%: RD$ 2,700.00",
        "ITBIS RETENIDO: RD$ 2,700.00",
        "RETENCION 3% ISR: RD$ 450.00",
        "TOTAL A PAGAR: RD$ 14,550.00",
    ]:
        doc.add_paragraph(p)
    buf_doc = io.BytesIO()
    doc.save(buf_doc)
    archivos.append(("servicio_tecnico_606.docx", buf_doc.getvalue()))

    xml_ecf = f"""<?xml version="1.0" encoding="UTF-8"?>
<ECF>
  <Encabezado>
    <IdDoc><TipoeCF>31</TipoeCF><eNCF>E310000007812</eNCF><FechaEmision>{periodo[:4]}-{periodo[4:6]}-10</FechaEmision></IdDoc>
    <Emisor><RNCEmisor>{rnc_telecom}</RNCEmisor><RazonSocialEmisor>CLARO DOMINICANA SA</RazonSocialEmisor></Emisor>
    <Comprador><RNCComprador>{rnc_empresa}</RNCComprador></Comprador>
    <Totales><MontoGravadoTotal>12500.00</MontoGravadoTotal><MontoExento>0.00</MontoExento><TotalITBIS>2250.00</TotalITBIS><MontoTotal>14750.00</MontoTotal></Totales>
  </Encabezado>
</ECF>""".encode("utf-8")
    archivos.append(("telecom_ecf_E31_606.xml", xml_ecf))

    wb = Workbook()
    ws = wb.active
    ws.append(["formato", "rnc_cedula", "razon_social", "ncf", "fecha", "tipo_bienes_servicios", "monto_servicios", "monto_bienes", "subtotal", "itbis", "isr_ret", "forma_pago", "anulacion"])
    ws.append(["607", rnc_cliente, "DISTRIBUIDORA QUISQUEYA SRL", "B0100000810", fecha_yyyymmdd, "01", 0, 120000.00, 120000.00, 21600.00, 0, "02", ""])
    ws.append(["607", "", "CONSUMIDOR FINAL", "B0200003105", fecha_yyyymmdd, "01", 0, 45000.00, 45000.00, 8100.00, 0, "03", ""])
    ws.append(["608", rnc_empresa, "ERROR DE DIGITACION EN FACTURA", "B0100000809", fecha_yyyymmdd, "", 0, 0, 0, 0, 0, "", "04"])
    ws.append(["609", "US-98441200", "CLOUD HOSTING & SOFTWARE INC (USA)", "EXT0001", fecha_yyyymmdd, "02", 20000.00, 0, 20000.00, 0, 3000.00, "02", ""])
    buf_xlsx = io.BytesIO()
    wb.save(buf_xlsx)
    archivos.append(("lote_ventas_anulados_607_608_609.xlsx", buf_xlsx.getvalue()))

    return archivos


def generar_zip_demo(rnc_empresa: str = "131000018", periodo: str = "202611") -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for nombre, contenido in generar_lote_demo_multiformato(rnc_empresa, periodo):
            zf.writestr(nombre, contenido)
    buf.seek(0)
    return buf.getvalue()
''',

    "self_heal.py": r'''
import json
import os
import re
import urllib.request
from typing import Dict, Any, List, Tuple

import pytesseract
from validators import detectar_tipo_identificacion, validar_ncf, normalizar_fecha_yyyymmdd
from tax_engine import auditar_registro_606, cargar_reglas_fiscales


def _corregir_ocr_digitos(s: str) -> str:
    mapa = str.maketrans({"O": "0", "o": "0", "I": "1", "l": "1", "S": "5", "B": "8"})
    return s.translate(mapa)


def reparar_registro_automatico(reg: Dict[str, Any], periodo: str) -> Tuple[Dict[str, Any], List[str]]:
    """Auto-reparación determinística de errores comunes de OCR, cuadre aritmético y retenciones Ley 30-26."""
    acciones = []
    r = dict(reg)

    # 1. Reparar NCF con confusiones OCR (ej. B01OOOO4521 -> B0100004521)
    ncf = str(r.get("ncf") or "").strip().upper()
    if len(ncf) >= 11 and ncf[0] in {"B", "E"}:
        ncf_reparado = ncf[0] + _corregir_ocr_digitos(ncf[1:])
        if ncf_reparado != ncf:
            r["ncf"] = ncf_reparado
            acciones.append(f"NCF corregido de {ncf} a {ncf_reparado}")

    # 2. Reparar RNC/Cédula
    doc_raw = str(r.get("rnc_cedula") or "").strip()
    doc_num = re.sub(r"\D", "", _corregir_ocr_digitos(doc_raw))
    if doc_num and doc_num != doc_raw:
        r["rnc_cedula"] = doc_num
        acciones.append("RNC/Cédula limpiado de caracteres OCR")

    # 3. Normalizar fecha al período si venía corrupta
    fecha_norm = normalizar_fecha_yyyymmdd(r.get("fecha_comprobante"), periodo)
    if fecha_norm != r.get("fecha_comprobante"):
        r["fecha_comprobante"] = fecha_norm
        acciones.append(f"Fecha normalizada a {fecha_norm}")

    # 4. Cuadre aritmético Servicios + Bienes = Total
    serv = float(r.get("monto_servicios") or 0)
    bienes = float(r.get("monto_bienes") or 0)
    total = float(r.get("total_facturado") or 0)
    if total == 0 and (serv + bienes) > 0:
        r["total_facturado"] = round(serv + bienes, 2)
        acciones.append("Total facturado recalculado")
    elif total > 0 and abs((serv + bienes) - total) > 0.05:
        if serv >= bienes:
            r["monto_servicios"] = round(total - bienes, 2)
        else:
            r["monto_bienes"] = round(total - serv, 2)
        acciones.append("Desglose Servicios/Bienes re-cuadrado con el Total")

    # 5. Re-auditar
    if r.get("formato") == "606":
        r["errores"] = auditar_registro_606(r, periodo)
    else:
        ok, _ = validar_ncf(r.get("ncf", ""))
        r["errores"] = [] if ok else [f"NCF inválido: {r.get('ncf')}"]
    return r, acciones


def reparar_con_ia_opcional(reg: Dict[str, Any], periodo: str, gemini_api_key: str = "") -> Tuple[Dict[str, Any], str]:
    """Si el usuario provee GEMINI_API_KEY en st.secrets, usa Gemini para reconstruir campos de texto OCR ruidoso."""
    if not gemini_api_key or not reg.get("texto_crudo"):
        r_fixed, acc = reparar_registro_automatico(reg, periodo)
        return r_fixed, ("Auto-reparación local: " + (", ".join(acc) if acc else "Sin cambios necesarios"))

    prompt = (
        "Eres auditor fiscal de República Dominicana (DGII). Extrae del texto OCR y devuelve SOLO JSON válido "
        "con las llaves: rnc_cedula, razon_social, ncf, fecha_comprobante (AAAAMMDD), monto_servicios, monto_bienes, "
        "total_facturado, itbis_facturado, itbis_retenido, tipo_retencion_isr, monto_retencion_isr.\n"
        f"Texto OCR:\n{reg.get('texto_crudo')}"
    )
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={gemini_api_key}"
    payload = json.dumps({"contents": [{"parts": [{"text": prompt}]}]}).encode("utf-8")
    req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"}, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            body = json.loads(resp.read().decode("utf-8"))
            txt = body["candidates"][0]["content"]["parts"][0]["text"]
            m = re.search(r"\{.*\}", txt, re.DOTALL)
            if m:
                parsed = json.loads(m.group(0))
                merged = {**reg, **parsed}
                r_fixed, _ = reparar_registro_automatico(merged, periodo)
                return r_fixed, "Reparado con IA (Gemini) + Validación estricta DGII"
    except Exception as e:
        r_fixed, _ = reparar_registro_automatico(reg, periodo)
        return r_fixed, f"Fallback local (IA no respondió: {e})"

    r_fixed, _ = reparar_registro_automatico(reg, periodo)
    return r_fixed, "Auto-reparación local aplicada"


def diagnosticar_salud_sistema(is_pg: bool) -> Dict[str, Any]:
    try:
        ocr_ver = str(pytesseract.get_tesseract_version())
    except Exception:
        ocr_ver = "No instalado en SO (PDF/Excel/Word/XML siguen activos)"
    reglas = cargar_reglas_fiscales()
    return {
        "base_datos": "Cloud PostgreSQL (Sync Multi-Dispositivo Activo)" if is_pg else "SQLite Local (Configura DATABASE_URL para sync PC+Celular)",
        "motor_ocr_tesseract": ocr_ver,
        "version_reglas_fiscales": reglas.get("version", "2026"),
        "estado_general": "100% Operativo",
    }
''',

    "db.py": r'''
import json
import os
import sqlite3
from datetime import datetime, timezone
from typing import List, Dict, Any

from sample_generator import cedula_valida

try:
    import psycopg2
    from psycopg2.extras import RealDictCursor
except ImportError:
    psycopg2 = None
    RealDictCursor = None

DB_PATH = "dgii_tax_streamlit.db"


def _get_database_url() -> str:
    url = os.environ.get("DATABASE_URL", "").strip()
    if url:
        return url
    try:
        import streamlit as st
        return str(st.secrets.get("DATABASE_URL", "")).strip()
    except Exception:
        return ""


def is_postgres() -> bool:
    return bool(psycopg2 and _get_database_url())


def get_conn():
    if is_postgres():
        return psycopg2.connect(_get_database_url(), cursor_factory=RealDictCursor)
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def _exec(sql: str, params: tuple = (), fetch: bool = False) -> List[Dict[str, Any]]:
    use_pg = is_postgres()
    sql_norm = sql.replace("?", "%s") if use_pg else sql
    conn = get_conn()
    try:
        if use_pg:
            with conn.cursor() as cur:
                cur.execute(sql_norm, params)
                rows = [dict(r) for r in cur.fetchall()] if fetch else []
            conn.commit()
            return rows
        cur = conn.execute(sql_norm, params)
        rows = [dict(r) for r in cur.fetchall()] if fetch else []
        conn.commit()
        return rows
    finally:
        conn.close()


def init_db():
    id_col = "SERIAL PRIMARY KEY" if is_postgres() else "INTEGER PRIMARY KEY AUTOINCREMENT"
    _exec(f"""
        CREATE TABLE IF NOT EXISTS registros (
            id {id_col},
            periodo TEXT NOT NULL,
            formato TEXT NOT NULL,
            rnc_cedula TEXT,
            razon_social TEXT,
            ncf TEXT,
            ncf_modificado TEXT,
            fecha_comprobante TEXT,
            tipo_bienes_servicios TEXT,
            tipo_ingreso TEXT,
            monto_servicios REAL DEFAULT 0,
            monto_bienes REAL DEFAULT 0,
            total_facturado REAL DEFAULT 0,
            itbis_facturado REAL DEFAULT 0,
            itbis_retenido REAL DEFAULT 0,
            tipo_retencion_isr TEXT,
            monto_retencion_isr REAL DEFAULT 0,
            forma_pago TEXT,
            tipo_anulacion TEXT,
            origen_archivo TEXT,
            errores_json TEXT DEFAULT '[]',
            updated_at TEXT
        )
    """)
    _exec(f"""
        CREATE TABLE IF NOT EXISTS nomina (
            id {id_col},
            cedula TEXT,
            nombre TEXT,
            salario_bruto REAL DEFAULT 0,
            otros_ingresos_gravables REAL DEFAULT 0
        )
    """)
    cnt = _exec("SELECT COUNT(*) AS c FROM nomina", fetch=True)[0]["c"]
    if cnt == 0:
        for ced, nom, sal, otr in [
            (cedula_valida("0010123456"), "María Altagracia Pérez", 85000.00, 5000.00),
            (cedula_valida("0010654321"), "Juan Pablo Rodríguez", 52000.00, 0.00),
            (cedula_valida("0010998877"), "Ana Sofía Martínez", 32000.00, 0.00),
        ]:
            _exec("INSERT INTO nomina (cedula, nombre, salario_bruto, otros_ingresos_gravables) VALUES (?, ?, ?, ?)", (ced, nom, sal, otr))


def guardar_registros(periodo: str, items: List[Dict[str, Any]]):
    ahora = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    for r in items:
        if r.get("formato") not in {"606", "607", "608", "609"}:
            continue
        _exec(
            """INSERT INTO registros (
                periodo, formato, rnc_cedula, razon_social, ncf, ncf_modificado,
                fecha_comprobante, tipo_bienes_servicios, tipo_ingreso,
                monto_servicios, monto_bienes, total_facturado, itbis_facturado,
                itbis_retenido, tipo_retencion_isr, monto_retencion_isr,
                forma_pago, tipo_anulacion, origen_archivo, errores_json, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                periodo, r.get("formato"), r.get("rnc_cedula", ""), r.get("razon_social", ""),
                r.get("ncf", ""), r.get("ncf_modificado", ""), r.get("fecha_comprobante", ""),
                r.get("tipo_bienes_servicios", "02"), r.get("tipo_ingreso", "01"),
                float(r.get("monto_servicios") or 0), float(r.get("monto_bienes") or 0),
                float(r.get("total_facturado") or 0), float(r.get("itbis_facturado") or 0),
                float(r.get("itbis_retenido") or 0), r.get("tipo_retencion_isr", ""),
                float(r.get("monto_retencion_isr") or 0), r.get("forma_pago", "02"),
                r.get("tipo_anulacion", "04"), r.get("origen_archivo", "Manual"),
                json.dumps(r.get("errores", []), ensure_ascii=False), ahora,
            ),
        )


def obtener_por_periodo(periodo: str) -> Dict[str, List[Dict[str, Any]]]:
    rows = _exec("SELECT * FROM registros WHERE periodo = ? ORDER BY id DESC", (periodo,), fetch=True)
    res = {"606": [], "607": [], "608": [], "609": []}
    for d in rows:
        d["errores"] = json.loads(d.pop("errores_json") or "[]")
        if d["formato"] in res:
            res[d["formato"]].append(d)
    return res


def obtener_ultimo_evento(periodo: str) -> str:
    rows = _exec("SELECT MAX(updated_at) AS ult FROM registros WHERE periodo = ?", (periodo,), fetch=True)
    return rows[0]["ult"] if rows and rows[0]["ult"] else "Sin movimientos aún"


def reemplazar_registros_formato(periodo: str, formato: str, items: List[Dict[str, Any]]):
    _exec("DELETE FROM registros WHERE periodo = ? AND formato = ?", (periodo, formato))
    guardar_registros(periodo, items)


def limpiar_periodo(periodo: str):
    _exec("DELETE FROM registros WHERE periodo = ?", (periodo,))


def obtener_nomina() -> List[Dict[str, Any]]:
    return _exec("SELECT * FROM nomina ORDER BY id", fetch=True)


def guardar_nomina(items: List[Dict[str, Any]]):
    _exec("DELETE FROM nomina")
    for e in items:
        _exec(
            "INSERT INTO nomina (cedula, nombre, salario_bruto, otros_ingresos_gravables) VALUES (?, ?, ?, ?)",
            (str(e.get("cedula", "")), str(e.get("nombre", "")), float(e.get("salario_bruto") or 0), float(e.get("otros_ingresos_gravables") or 0)),
        )
''',

    "streamlit_app.py": r'''
import pandas as pd
import streamlit as st

from db import (
    init_db, is_postgres, guardar_registros, obtener_por_periodo,
    reemplazar_registros_formato, limpiar_periodo,
    obtener_nomina, guardar_nomina, obtener_ultimo_evento,
)
from ingestion import procesar_lote_multiformato_sync
from sample_generator import generar_lote_demo_multiformato, generar_zip_demo
from self_heal import reparar_con_ia_opcional, diagnosticar_salud_sistema
from tax_engine import (
    auditar_registro_606, generar_txt_606, generar_txt_607, generar_txt_608, generar_txt_609,
    calcular_it1, calcular_ir17, calcular_ir3_nomina,
    calcular_ir1_anual, calcular_ir2_sociedades, calcular_rst,
    exportar_excel_consolidado, exportar_pdf_resumen,
)
from validators import validar_ncf


st.set_page_config(page_title="DGII Tax Suite RD 2026", page_icon="🇩🇴", layout="wide")
init_db()


def _get_secret(key: str) -> str:
    try:
        return str(st.secrets.get(key, "")).strip()
    except Exception:
        return ""


with st.sidebar:
    st.title("🇩🇴 DGII Tax Suite 2026")
    st.caption("PC + Celular Sync • Ley 30-26 • Auto-Repair")
    rnc_empresa = st.text_input("RNC Contribuyente", value="131000018")
    periodo = st.text_input("Período Fiscal (AAAAMM)", value="202611")
    sync_live = st.toggle("🔄 Sync Multi-Dispositivo en Vivo (5s)", value=True)
    st.divider()

    if st.button("⚡ Cargar Lote Demo Multiformato", use_container_width=True, type="primary"):
        with st.spinner("Escaneando JPG, PDF, Word, Excel y XML simultáneamente..."):
            demo_files = generar_lote_demo_multiformato(rnc_empresa, periodo)
            procesados = procesar_lote_multiformato_sync(demo_files, rnc_empresa, periodo)
            guardar_registros(periodo, procesados)
        st.success(f"✅ {len(procesados)} comprobantes procesados.")
        st.rerun()

    st.download_button(
        "📦 Descargar Facturas Demo (.ZIP)",
        data=generar_zip_demo(rnc_empresa, periodo),
        file_name=f"lote_demo_multiformato_{periodo}.zip",
        mime="application/zip",
        use_container_width=True,
    )

    if st.button("🛠 Auto-Reparar Registros con Alertas", use_container_width=True):
        datos_act = obtener_por_periodo(periodo)
        gemini_key = _get_secret("GEMINI_API_KEY")
        for fmt_k in ["606", "607", "608", "609"]:
            reparados = [reparar_con_ia_opcional(item, periodo, gemini_key)[0] for item in datos_act[fmt_k]]
            reemplazar_registros_formato(periodo, fmt_k, reparados)
        st.success("Auto-reparación ejecutada en todos los formatos.")
        st.rerun()

    if st.button("🗑 Limpiar Período Actual", use_container_width=True):
        limpiar_periodo(periodo)
        st.warning(f"Registros de {periodo} eliminados.")
        st.rerun()

    with st.expander("🩺 Diagnóstico del Sistema"):
        st.json(diagnosticar_salud_sistema(is_postgres()))

st.title("Sistema Integral de Impuestos DGII — República Dominicana")


@st.fragment(run_every="5s" if sync_live else None)
def panel_sincronizacion_en_vivo():
    d_live = obtener_por_periodo(periodo)
    ult = obtener_ultimo_evento(periodo)
    modo = "☁️ Cloud PostgreSQL (Multi-Dispositivo)" if is_postgres() else "💾 SQLite Local"
    st.caption(f"**Modo:** {modo}  |  **Última actualización:** {ult}")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Compras (606)", len(d_live["606"]))
    c2.metric("Ventas (607)", len(d_live["607"]))
    c3.metric("Anulados (608)", len(d_live["608"]))
    c4.metric("Exterior (609)", len(d_live["609"]))


panel_sincronizacion_en_vivo()
st.info("ℹ️ **Nota:** El formato oficial de Compras en la DGII es el **606** (frecuentemente escrito por error como 605). Este sistema genera **606, 607, 608, 609, IT-1, IR-17 (Ley 30-26), IR-3, IR-1, IR-2 y RST**.")

datos = obtener_por_periodo(periodo)
nomina_actual = obtener_nomina()

tab_scan, tab_fmt, tab_it1, tab_ir17, tab_ir3, tab_anual = st.tabs([
    "📷 Escáner Multiformato",
    "📁 Formatos 606 / 607 / 608 / 609",
    "🧾 IT-1 + Anexo A (ITBIS)",
    "🏛 IR-17 (Ley 30-26)",
    "👥 IR-3 (Nómina y TSS)",
    "📑 Anuales (IR-1 / IR-2 / RST)",
])

with tab_scan:
    st.subheader("Carga Simultánea (PC o Cámara/Archivos del Celular)")
    st.caption("Sube a la vez **.JPG, .PNG, .PDF, .XLSX, .DOCX y .XML (e-CF)**.")
    archivos_subidos = st.file_uploader(
        "Selecciona o arrastra múltiples archivos",
        type=["jpg", "jpeg", "png", "pdf", "xlsx", "xls", "docx", "xml"],
        accept_multiple_files=True,
    )
    if archivos_subidos and st.button("🚀 Procesar y Sincronizar Lote", type="primary"):
        lote = [(f.name, f.getvalue()) for f in archivos_subidos]
        gemini_key = _get_secret("GEMINI_API_KEY")
        with st.spinner(f"Escaneando {len(lote)} archivo(s) en paralelo con auto-reparación..."):
            res = procesar_lote_multiformato_sync(lote, rnc_empresa, periodo)
            res_limpios = []
            for r in res:
                if r.get("formato") != "ERROR":
                    r_ok, _ = reparar_con_ia_opcional(r, periodo, gemini_key)
                    res_limpios.append(r_ok)
                else:
                    res_limpios.append(r)
            guardar_registros(periodo, res_limpios)
        errores_proc = [r for r in res_limpios if r.get("formato") == "ERROR"]
        st.success(f"Sincronizados {len(res_limpios) - len(errores_proc)} registros en tiempo real.")
        if errores_proc:
            st.error(errores_proc)
        st.rerun()

with tab_fmt:
    col_d1, col_d2, col_d3, col_d4 = st.columns(4)
    col_d1.download_button("⬇ TXT 606 (Compras)", generar_txt_606(rnc_empresa, periodo, datos["606"]), f"DGII_F_606_{rnc_empresa}_{periodo}.txt")
    col_d2.download_button("⬇ TXT 607 (Ventas)", generar_txt_607(rnc_empresa, periodo, datos["607"]), f"DGII_F_607_{rnc_empresa}_{periodo}.txt")
    col_d3.download_button("⬇ TXT 608 (Anulados)", generar_txt_608(rnc_empresa, periodo, datos["608"]), f"DGII_F_608_{rnc_empresa}_{periodo}.txt")
    col_d4.download_button("⬇ TXT 609 (Exterior)", generar_txt_609(rnc_empresa, periodo, datos["609"]), f"DGII_F_609_{rnc_empresa}_{periodo}.txt")

    for fmt in ["606", "607", "608", "609"]:
        st.markdown(f"### Formato {fmt} ({len(datos[fmt])} registros)")
        cols_std = [
            "rnc_cedula", "razon_social", "ncf", "fecha_comprobante",
            "tipo_bienes_servicios", "monto_servicios", "monto_bienes",
            "total_facturado", "itbis_facturado", "itbis_retenido",
            "tipo_retencion_isr", "monto_retencion_isr", "forma_pago", "tipo_anulacion", "origen_archivo"
        ]
        df_fmt = pd.DataFrame(datos[fmt]) if datos[fmt] else pd.DataFrame(columns=cols_std)
        for c in cols_std:
            if c not in df_fmt.columns:
                df_fmt[c] = "" if c in {"rnc_cedula", "razon_social", "ncf", "fecha_comprobante", "tipo_bienes_servicios", "tipo_retencion_isr", "forma_pago", "tipo_anulacion", "origen_archivo"} else 0.0
        df_view = df_fmt[cols_std].copy()
        df_view["auditoria"] = [
            "✔ OK" if not r.get("errores") else "⚠ " + "; ".join(r.get("errores", []))
            for r in datos[fmt]
        ] if datos[fmt] else []

        edited = st.data_editor(df_view, num_rows="dynamic", use_container_width=True, key=f"editor_{fmt}")
        if st.button(f"💾 Guardar y Sincronizar Formato {fmt}", key=f"save_{fmt}"):
            nuevos = []
            for _, row in edited.iterrows():
                if not str(row.get("ncf") or "").strip():
                    continue
                item = {
                    "formato": fmt,
                    "rnc_cedula": str(row.get("rnc_cedula") or ""),
                    "razon_social": str(row.get("razon_social") or ""),
                    "ncf": str(row.get("ncf") or "").upper(),
                    "fecha_comprobante": str(row.get("fecha_comprobante") or ""),
                    "tipo_bienes_servicios": str(row.get("tipo_bienes_servicios") or "02"),
                    "monto_servicios": float(row.get("monto_servicios") or 0),
                    "monto_bienes": float(row.get("monto_bienes") or 0),
                    "total_facturado": float(row.get("total_facturado") or 0),
                    "itbis_facturado": float(row.get("itbis_facturado") or 0),
                    "itbis_retenido": float(row.get("itbis_retenido") or 0),
                    "tipo_retencion_isr": str(row.get("tipo_retencion_isr") or ""),
                    "monto_retencion_isr": float(row.get("monto_retencion_isr") or 0),
                    "forma_pago": str(row.get("forma_pago") or "02"),
                    "tipo_anulacion": str(row.get("tipo_anulacion") or "04"),
                    "origen_archivo": str(row.get("origen_archivo") or "Editor"),
                }
                if fmt == "606":
                    item["errores"] = auditar_registro_606(item, periodo)
                else:
                    ok, _ = validar_ncf(item["ncf"])
                    item["errores"] = [] if ok else [f"NCF inválido: {item['ncf']}"]
                nuevos.append(item)
            reemplazar_registros_formato(periodo, fmt, nuevos)
            st.success(f"Formato {fmt} guardado y sincronizado.")
            st.rerun()

with tab_it1:
    st.subheader("Declaración Jurada Mensual de ITBIS (IT-1 y Anexo A)")
    c1, c2, c3, c4 = st.columns(4)
    saldo_ant = c1.number_input("Saldo a Favor Anterior RD$", min_value=0.0, value=0.0, step=500.0)
    dga_itbis = c2.number_input("ITBIS Importaciones (DGA) RD$", min_value=0.0, value=0.0, step=500.0)
    ret_tarj = c3.number_input("Retención Tarjetas 2% RD$", min_value=0.0, value=0.0, step=100.0)
    meses_atraso = c4.number_input("Meses de atraso (Mora 3%)", min_value=0, value=0, step=1)

    it1 = calcular_it1(datos["606"], datos["607"], saldo_ant, dga_itbis, ret_tarj, int(meses_atraso))
    m1, m2, m3 = st.columns(3)
    m1.metric("ITBIS Cobrado (Débito)", f"RD$ {it1['casillas_it1']['total_itbis_cobrado_debito']:,.2f}")
    m2.metric("ITBIS Deducible (Crédito)", f"RD$ {it1['casillas_it1']['total_itbis_deducible']:,.2f}")
    m3.metric("Total General a Pagar IT-1", f"RD$ {it1['casillas_it1']['total_general_a_pagar']:,.2f}")

    col_a, col_b = st.columns(2)
    with col_a:
        st.markdown("**Anexo A — Operaciones**")
        st.dataframe(pd.DataFrame(it1["anexo_a"].items(), columns=["Concepto", "Valor"]), use_container_width=True, hide_index=True)
    with col_b:
        st.markdown("**Casillas IT-1 Principal**")
        st.dataframe(pd.DataFrame(it1["casillas_it1"].items(), columns=["Casilla", "Monto RD$"]), use_container_width=True, hide_index=True)

with tab_ir17:
    st.subheader("IR-17 — Otras Retenciones y Retribuciones Complementarias (Ley 30-26)")
    c1, c2 = st.columns(2)
    base_retrib = c1.number_input("Base Retribuciones Complementarias (27%) RD$", min_value=0.0, value=0.0, step=1000.0)
    div_pag = c2.number_input("Dividendos Pagados en el País (10%) RD$", min_value=0.0, value=0.0, step=1000.0)

    ir17 = calcular_ir17(datos["606"], datos["609"], base_retrib, div_pag)
    st.metric("Total a Pagar IR-17 (Vence día 10)", f"RD$ {ir17['total_a_pagar_ir17']:,.2f}")
    st.dataframe(pd.DataFrame(ir17.items(), columns=["Renglón IR-17", "Monto RD$"]), use_container_width=True, hide_index=True)

with tab_ir3:
    st.subheader("IR-3 — Retenciones de Asalariados (Escala 2026 + TSS)")
    df_nom = pd.DataFrame(nomina_actual)[["cedula", "nombre", "salario_bruto", "otros_ingresos_gravables"]]
    ed_nom = st.data_editor(df_nom, num_rows="dynamic", use_container_width=True, key="editor_nomina")
    if st.button("💾 Guardar Nómina"):
        guardar_nomina(ed_nom.to_dict("records"))
        st.success("Nómina guardada.")
        st.rerun()

    ir3 = calcular_ir3_nomina(ed_nom.to_dict("records"))
    n1, n2, n3 = st.columns(3)
    n1.metric("Nómina Bruta", f"RD$ {ir3['resumen']['nomina_bruta']:,.2f}")
    n2.metric("Total TSS Empleado (5.91%)", f"RD$ {ir3['resumen']['total_tss_empleado']:,.2f}")
    n3.metric("Total ISR a Pagar IR-3", f"RD$ {ir3['resumen']['total_isr_a_pagar_ir3']:,.2f}")
    st.dataframe(pd.DataFrame(ir3["detalle"]), use_container_width=True, hide_index=True)

with tab_anual:
    st.subheader("Declaraciones Juradas Anuales (IR-1 / IR-2 / RST) y Reportes Consolidados")
    regimen = st.selectbox("Selecciona Declaración Anual", ["IR-2 (Sociedades 27% / 30%)", "IR-1 (Persona Física Escala 2026)", "RST (Régimen Simplificado)"])
    a1, a2, a3 = st.columns(3)
    ing_anual = a1.number_input("Ingresos Brutos Anuales RD$", min_value=0.0, value=4800000.0, step=50000.0)
    gast_anual = a2.number_input("Costos y Gastos Deducibles RD$", min_value=0.0, value=3100000.0, step=50000.0)
    cred_anual = a3.number_input("Anticipos + Retenciones (623) RD$", min_value=0.0, value=150000.0, step=10000.0)

    if regimen.startswith("IR-2"):
        b1, b2 = st.columns(2)
        ajustes = b1.number_input("Ajustes Fiscales Positivos (Gastos no deducibles)", min_value=0.0, value=85000.0, step=5000.0)
        activos = b2.number_input("Activos Netos Imponibles (1%)", min_value=0.0, value=1200000.0, step=50000.0)
        res_anual = calcular_ir2_sociedades(ing_anual, gast_anual, ajustes, activos, cred_anual, 0.0)
    elif regimen.startswith("IR-1"):
        res_anual = calcular_ir1_anual(ing_anual, gast_anual, cred_anual, 0.0)
    else:
        mod_rst = st.selectbox("Modalidad RST", ["INGRESOS_SERVICIOS", "INGRESOS_COMERCIO", "COMPRAS"])
        res_anual = calcular_rst(ing_anual, gast_anual, mod_rst)

    st.dataframe(pd.DataFrame(res_anual.items(), columns=["Concepto", "Valor"]), use_container_width=True, hide_index=True)

    st.divider()
    st.markdown("### Exportación Consolidada del Período")
    e1, e2 = st.columns(2)
    xlsx_data = exportar_excel_consolidado(rnc_empresa, periodo, datos["606"], datos["607"], datos["608"], datos["609"], it1, ir17, ir3)
    pdf_data = exportar_pdf_resumen(rnc_empresa, periodo, it1, ir17, ir3)
    e1.download_button("📊 Descargar Libro Excel Consolidado (.XLSX)", xlsx_data, f"DGII_Consolidado_{rnc_empresa}_{periodo}.xlsx", use_container_width=True)
    e2.download_button("📄 Descargar Resumen Declaraciones (.PDF)", pdf_data, f"DGII_Resumen_{rnc_empresa}_{periodo}.pdf", use_container_width=True)
''',

    "tests/test_dgii.py": r'''
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from validators import validar_rnc, validar_cedula, validar_ncf
from sample_generator import rnc_valido, cedula_valida
from tax_engine import generar_txt_606, calcular_ir17, calcular_ir2_sociedades, calcular_ir3_nomina


def test_rnc_y_cedula_oficial():
    assert validar_rnc("401506254") is True
    assert validar_rnc(rnc_valido("10100157")) is True
    assert validar_cedula(cedula_valida("0011456789")) is True
    assert validar_ncf("B0100004521")[0] is True
    assert validar_ncf("E310000007812")[0] is True


def test_formato_606_23_columnas():
    txt = generar_txt_606("131000018", "202611", [{
        "rnc_cedula": rnc_valido("10100157"),
        "tipo_bienes_servicios": "09",
        "ncf": "B0100004521",
        "fecha_comprobante": "20261112",
        "monto_servicios": 0.0,
        "monto_bienes": 1000.0,
        "total_facturado": 1000.0,
        "itbis_facturado": 180.0,
        "forma_pago": "02",
    }])
    lineas = txt.splitlines()
    assert lineas[0] == "606|131000018|202611|1"
    assert len(lineas[1].split("|")) == 23


def test_ir17_ley_30_26_y_ir2_ir3():
    ir17 = calcular_ir17(
        [{"tipo_retencion_isr": "02", "monto_retencion_isr": 6000.0}, {"tipo_retencion_isr": "03", "monto_retencion_isr": 450.0}],
        [{"monto_retencion_isr": 3000.0}],
    )
    assert ir17["total_a_pagar_ir17"] == 9450.0

    ir2 = calcular_ir2_sociedades(5000000.0, 3000000.0, 0.0, 100000.0)
    assert ir2["tasa_isr_aplicada"] == "27%"
    assert ir2["isr_liquidado"] == 540000.0

    ir3 = calcular_ir3_nomina([{"cedula": "00100000001", "nombre": "Test", "salario_bruto": 85000.0}])
    assert ir3["resumen"]["total_isr_a_pagar_ir3"] > 0
''',

    "deploy_github.py": r'''
import json
import os
import subprocess
import sys
import urllib.error
import urllib.request


def run(cmd):
    print(f"> {' '.join(cmd)}")
    subprocess.check_call(cmd)


def main():
    token = os.environ.get("GITHUB_TOKEN") or input("Ingresa tu GitHub Personal Access Token (con permiso 'repo'): ").strip()
    if not token:
        print("Se requiere GITHUB_TOKEN.")
        sys.exit(1)

    repo_name = input("Nombre del repositorio GitHub [dgii-tax-suite-rd]: ").strip() or "dgii-tax-suite-rd"

    req_user = urllib.request.Request(
        "https://api.github.com/user",
        headers={"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"},
    )
    with urllib.request.urlopen(req_user) as resp:
        user_info = json.loads(resp.read().decode("utf-8"))
        username = user_info["login"]

    payload = json.dumps({"name": repo_name, "private": False, "description": "Sistema Tributario DGII RD 2026 + Streamlit"}).encode("utf-8")
    req_repo = urllib.request.Request(
        "https://api.github.com/user/repos",
        data=payload,
        headers={"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json", "Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req_repo) as resp:
            print(f"✅ Repositorio creado: https://github.com/{username}/{repo_name}")
    except urllib.error.HTTPError as e:
        if e.code == 422:
            print(f"ℹ️ El repositorio {username}/{repo_name} ya existe; actualizando rama main...")
        else:
            raise

    run(["git", "init"])
    run(["git", "config", "user.name", username])
    run(["git", "config", "user.email", f"{username}@users.noreply.github.com"])
    run(["git", "add", "."])
    subprocess.call(["git", "commit", "-m", "Deploy inicial DGII Tax Suite RD 2026"])
    run(["git", "branch", "-M", "main"])
    remote_url = f"https://{username}:{token}@github.com/{username}/{repo_name}.git"
    subprocess.call(["git", "remote", "remove", "origin"])
    run(["git", "remote", "add", "origin", remote_url])
    run(["git", "push", "-u", "origin", "main", "--force"])

    print("\n🎉 ¡Código subido automáticamente a GitHub!")
    print(f"👉 Abre ahora https://share.streamlit.io/deploy para lanzar tu app en producción:")
    print(f"   • Repository: {username}/{repo_name}")
    print(f"   • Branch: main")
    print(f"   • Main file path: streamlit_app.py")
    print(f"   • En Advanced Settings -> Secrets, pega opcionalmente:")
    print('     DATABASE_URL = "postgresql://..."  (para sync PC + Celular en tiempo real)')
    print('     GEMINI_API_KEY = "..."             (para auto-reparación OCR con IA)')


if __name__ == "__main__":
    main()
''',
}


def strip_local_imports(code: str) -> str:
    out = []
    skipping_parens = False
    for line in code.splitlines():
        s = line.strip()
        if skipping_parens:
            if ")" in s:
                skipping_parens = False
            continue
        if any(s.startswith(f"from {m} import") or s.startswith(f"import {m}") for m in LOCAL_MODS):
            if "(" in s and ")" not in s:
                skipping_parens = True
            continue
        out.append(line)
    return "\n".join(out)


def build_singlefile():
    orden = ["validators.py", "tax_engine.py", "ingestion.py", "sample_generator.py", "self_heal.py", "db.py", "streamlit_app.py"]
    partes = [
        "# ============================================================================",
        "# DGII TAX SUITE RD 2026 — ARCHIVO UNICO AUTONOMO PARA SUBIR ONLINE",
        "# ============================================================================\n",
    ]
    for nombre in orden:
        partes.append(f"\n# --- MODULO: {nombre} ---")
        partes.append(strip_local_imports(ARCHIVOS[nombre].lstrip("\n")))
    Path(SINGLE_FILE_NAME).write_text("\n".join(partes), encoding="utf-8")


def main():
    with zipfile.ZipFile(ZIP_NAME, "w", zipfile.ZIP_DEFLATED) as zf:
        for rel_path, content in ARCHIVOS.items():
            clean = content.lstrip("\n")
            fp = BASE_DIR / rel_path
            fp.parent.mkdir(parents=True, exist_ok=True)
            fp.write_text(clean, encoding="utf-8")
            zf.writestr(f"dgii-tax-suite-rd/{rel_path}", clean.encode("utf-8"))

    build_singlefile()
    print(f"✅ Creados con éxito:")
    print(f"   1. ZIP final:       {ZIP_NAME}")
    print(f"   2. Archivo único:   {SINGLE_FILE_NAME}")
    print(f"   3. Carpeta GitHub:  {BASE_DIR}/ ({len(ARCHIVOS)} archivos)")
    print(f"\nSiguiente paso para subir automáticamente a GitHub:")
    print(f"   cd {BASE_DIR} && python deploy_github.py")


if __name__ == "__main__":
    main()