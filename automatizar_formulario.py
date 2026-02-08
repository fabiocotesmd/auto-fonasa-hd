"""
Automatización RPA - Portal FONASA Diálisis
Diligencia el formulario de antecedentes clínicos a partir de una hoja Excel.

Autor:
  Dr. Fabio Rafael Alberto Cotes Zuleta
  Médico y Cirujano de Hemodiálisis
  GitHub: https://github.com/fabiocotesmd

Copyright (c) 2026 Dr. Fabio Rafael Alberto Cotes Zuleta
SPDX-License-Identifier: MIT

Descargo de responsabilidad:
  Este software se entrega como contribución de código abierto y de buena fe,
  con intención positiva de apoyo operativo a Centros de Hemodiálisis.
  El autor no garantiza resultados clínicos, administrativos o regulatorios,
  y no asume responsabilidad por daños, pérdidas o consecuencias derivadas
  del uso, uso indebido o resultados del uso del código.
  Se presume que su utilización es legal, autorizada por la institución
  usuaria y conforme a la normativa aplicable, siempre sujeta a que FONASA
  no prohíba este tipo de automatización en sus términos o políticas vigentes.

Uso:
  python automatizar_formulario.py                           # Modo interactivo (pausa antes de enviar)
  python automatizar_formulario.py --auto                    # Modo continuo (sin pausas)
  python automatizar_formulario.py --periodo 2026-02         # Periodo específico
  python automatizar_formulario.py --archivo datos.xlsx      # Archivo específico
  python automatizar_formulario.py --headless                # Sin interfaz gráfica
  python automatizar_formulario.py --dry-run                 # Simula sin enviar

Modo interactivo (por defecto):
  Antes de enviar cada paciente, el script pausa para verificación visual.
  [Enter] → Enviar y seguir pausando en el siguiente paciente
  [+]     → Enviar y cambiar a modo continuo (sin más pausas)
  [s]     → Saltar paciente sin enviar
  Si el usuario envía el formulario manualmente desde el navegador, el script
  lo detecta y continúa al siguiente paciente sin intentar re-enviar.

Requiere:
  pip install playwright openpyxl
  python -m playwright install chromium
"""

import argparse
import getpass
import json
import os
import sys
import time
import unicodedata
from datetime import datetime
from typing import Optional

import openpyxl
from playwright.sync_api import sync_playwright, Page, expect

# ── Configuración ──
BASE_URL = "https://dialisis-externo.cloud-prd.fonasa.cl/"
FORM_URL = f"{BASE_URL}antecedentes-clinicos/ingresar-antecedentes"
DEFAULT_XLSX = "plantilla_antecedentes_clinicos.xlsx"
SHEET_NAME = "Antecedentes Clínicos"
LOG_DIR = "logs"

# ── Mapeo: columna Excel → campo del formulario ──
# Formato: (nombre_columna_excel, nombre_campo_html, tipo_campo, opciones_extra)

# ── Campos FUERA de las pestañas (siempre visibles arriba) ──
TOP_FIELD_MAP = [
    # --- Diagnósticos más Relevantes al Ingreso (selects) ---
    ("HIPERTENSION_ARTERIAL", "hipertensionArterial", "select", {"Sí": "1", "No": "0"}),
    ("DIABETES_MELLITUS_II", "diabetesii", "select", {"Sí": "1", "No": "0"}),

    # --- Diagnósticos más Relevantes (checkboxes) ---
    ("DX_CANCER", "diagnostics.cancer", "checkbox", None),
    ("DX_GLOMERULAR", "diagnostics.glomerular", "checkbox", None),
    ("DX_UROLOGICO", "diagnostics.urologico", "checkbox", None),
    ("DX_RECHAZO", "diagnostics.rechazo", "checkbox", None),
    ("DX_OTROS", "diagnostics.otros", "checkbox", None),
]

# ── Campos dentro de la pestaña "Antecedentes Clínicos" ──
CLINICAL_TAB_MAP = [
    # --- Manejo de anemia (radios: "1"=Sí, "0"=No) ---
    ("TRANSFUSION_ULTIMO_MES", "transfusion", "radio", {"Sí": "1", "No": "0"}),
    ("FIERRO_ENDOVENOSO_ULTIMO_MES", "fierro", "radio", {"Sí": "1", "No": "0"}),
    ("ERITROPOYETINA_ULTIMO_MES", "eritropoyetina", "radio", {"Sí": "1", "No": "0"}),

    # --- Acceso vascular ---
    ("TIPO_ACCESO_VASCULAR", "tipoAcceso", "select", {
        "FAV Nativa": "1",
        "FAV Protésica": "2",
        "Catéter tunelizado": "3",
        "Catéter Tunelizado": "3",
        "Catéter no tunelizado": "4",
        "Catéter No Tunelizado": "4",
    }),
    ("COMPLICACIONES_ACCESO", "complicacionesAcceso", "radio", {"Sí": "1", "No": "0"}),

    # --- Complicaciones acceso vascular (checkboxes, solo si COMPLICACIONES_ACCESO=Sí) ---
    ("COMP_TROMBOSIS", "trombosisAcceso", "checkbox", None),
    ("COMP_ISQUEMIA_DISTAL", "isquemia", "checkbox", None),
    ("COMP_ANEURISMA", "aneurisma", "checkbox", None),
    ("COMP_FAV_HIPERTENSIVA", "fav", "checkbox", None),
    ("COMP_INFECCION", "infeccionAcceso", "checkbox", None),

    # --- Prevención de infecciones ---
    ("VACUNADO_VHB", "vhb", "radio", {"Sí": "1", "No": "0"}),

    # --- Serología ---
    ("SEROLOGIA", "serologia", "radio", {"Positivo": "1", "Sí": "1", "Negativo": "0", "No": "0"}),

    # --- Serología positiva (checkboxes, solo si SEROLOGIA=Positivo) ---
    ("SEROL_HEPATITIS_B", "hepab", "checkbox", None),
    ("SEROL_HEPATITIS_C", "hepac", "checkbox", None),
    ("SEROL_HIV", "hiv", "checkbox", None),

    # --- Adecuación de tratamiento ---
    ("KTV_SINGLE_POOL", "ktv_single_pool", "text", None),
    ("KTV_SIN_MEDICION", "ktv_single_pool_sin_medicion", "checkbox", None),
    ("KT_PROMEDIO_MENSUAL", "kt", "text", None),

    # --- Proceso hospital ---
    ("CONTROL_NEFROLOGICO_ULTIMO_MES", "nefrologico", "radio", {"Sí": "1", "No": "0"}),
    ("EPISODIO_HOSPITALIZACION_ULTIMO_MES", "episodioHospital", "radio", {"Sí": "1", "No": "0"}),

    # --- Trasplante renal (DERIVADO primero: React renderiza ACTIVO/MOTIVO según su valor) ---
    ("DERIVADO_ESTUDIO_TRASPLANTE", "derivadoEstudio", "radio", {"Sí": "1", "No": "0"}),
    ("ACTIVO_LISTA_TRASPLANTE", "activoListaRenal", "radio", {"Sí": "1", "No": "0"}),
    ("MOTIVO_NO_ESTUDIO_TRASPLANTE", "motivoTransplante", "select", {
        "Rechazo del paciente": "1",
        "Contraindicación médica": "2",
        "En estudio": "3",
        "Otro": "4",
    }),

    # --- Observaciones ---
    ("OBSERVACIONES", "observaciones", "textarea", None),
]

# Campos de laboratorio (pestaña "Información Laboratorio")
LAB_FIELD_MAP = [
    ("RUN_LABORATORIO", "RUTLABORATORIO", "text", None),
    ("HEMOGLOBINA_GR_DL", "HEMOGLOBINA", "text", None),
    ("TRANSFERRINA_PCT", "TRANSFERRINA", "text", None),
    ("FERRITINA_NG_ML", "FERRITINA", "text", None),
    ("PTH_PG_ML", "PTH", "text", None),
    ("CALCIO_MG_DL", "CALCIO", "text", None),
    ("FOSFORO_MG_DL", "FOSFORO", "text", None),
    ("ALBUMINA_G_DL", "ALBUMINA", "text", None),
    ("NITROGENO_PRE", "NITROGENO_PRE", "text", None),
    ("NITROGENO_POST", "NITROGENO_POST", "text", None),
    ("POTASEMIA_MEQ_L", "POTASEMIA", "text", None),
    ("TRANSAMINASAS_GOT", "TRANSAMINASAS_GOT", "text", None),
    ("TRANSAMINASAS_GTP", "TRANSAMINASAS_GTP", "text", None),
    ("BICARBONATO_MEQ_L", "BICARBONATO", "text", None),
    ("FOSFATASAS_ALCALINAS", "FOSFATASASALCANAS", "text", None),
    ("CREATININA_PLASMA", "CREATININA_PLASMA", "text", None),
]


# ══════════════════════════════════════════════════════════════
# Lectura de datos desde Excel
# ══════════════════════════════════════════════════════════════
def load_patients(xlsx_path: str, periodo: str) -> list[dict]:
    """Lee la plantilla Excel y retorna lista de pacientes para el periodo dado."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[SHEET_NAME]

    # Leer encabezados (fila 2)
    headers = []
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=2, column=col).value
        headers.append(val)

    # Leer datos (fila 4 en adelante)
    patients = []
    for row in range(4, ws.max_row + 1):
        row_data = {}
        for col, header in enumerate(headers, 1):
            if header:
                row_data[header] = ws.cell(row=row, column=col).value
        # Filtrar por periodo
        row_periodo = str(row_data.get("PERIODO", "")).strip()
        if row_periodo == periodo and row_data.get("RUN_PACIENTE"):
            patients.append(row_data)

    wb.close()
    return patients


# ══════════════════════════════════════════════════════════════
# Funciones de interacción con el formulario
# ══════════════════════════════════════════════════════════════
def normalize_value(value) -> str:
    """Normaliza un valor de celda Excel a string."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "Sí" if value else "No"
    if isinstance(value, (int, float)):
        if float(value) == int(value):
            return str(int(value))
        return str(value)
    return str(value).strip()


def strip_accents(s: str) -> str:
    """Elimina tildes/acentos para comparación tolerante: Sí → Si."""
    return "".join(
        c for c in unicodedata.normalize("NFD", s)
        if unicodedata.category(c) != "Mn"
    )


def match_option(excel_value: str, options_map: dict) -> str:
    """Busca el valor HTML en el mapa, tolerando tildes y mayúsculas."""
    # Intento exacto
    if excel_value in options_map:
        return options_map[excel_value]
    # Intento sin tildes + case-insensitive
    norm = strip_accents(excel_value).lower()
    for k, v in options_map.items():
        if strip_accents(k).lower() == norm:
            return v
    return ""


def fill_select(page: Page, name: str, excel_value: str, options_map: dict):
    """Selecciona un valor en un campo <select>.

    Intenta primero por value=; si falla (options con values distintos)
    reintenta por label= usando el texto tal como viene del Excel.
    """
    html_value = match_option(excel_value, options_map)
    if not html_value:
        return
    selector = f'select[name="{name}"]'
    try:
        page.select_option(selector, value=html_value, timeout=3000)
    except Exception:
        # Respaldo: seleccionar por texto visible de la opción
        try:
            page.select_option(selector, label=excel_value, timeout=3000)
        except Exception:
            print(f"    ⚠ select {name}: no se pudo seleccionar value={html_value} ni label={excel_value}")
    page.wait_for_timeout(300)


def fill_radio(page: Page, name: str, excel_value: str, options_map: dict):
    """Selecciona un radio button."""
    html_value = match_option(excel_value, options_map)
    if html_value:
        selector = f'input[type="radio"][name="{name}"][value="{html_value}"]'
        page.click(selector)
        page.wait_for_timeout(300)


def fill_checkbox(page: Page, name: str, excel_value: str):
    """Marca o desmarca un checkbox según el valor Excel."""
    should_check = excel_value.lower() in ("sí", "si", "yes", "1", "true", "x")
    selector = f'input[type="checkbox"][name="{name}"]'
    try:
        is_checked = page.is_checked(selector)
        if should_check and not is_checked:
            page.click(selector)
            page.wait_for_timeout(200)
        elif not should_check and is_checked:
            page.click(selector)
            page.wait_for_timeout(200)
    except Exception:
        # Intentar con id si name no funciona
        escaped = name.replace(".", "\\.")
        selector = f'#{escaped}'
        try:
            is_checked = page.is_checked(selector)
            if should_check and not is_checked:
                page.click(selector)
            elif not should_check and is_checked:
                page.click(selector)
        except Exception:
            pass


def fill_text(page: Page, name: str, excel_value: str):
    """Llena un campo de texto."""
    selector = f'input[name="{name}"], textarea[name="{name}"]'
    try:
        page.fill(selector, excel_value)
        page.wait_for_timeout(200)
    except Exception:
        selector = f'#{name}'
        try:
            page.fill(selector, excel_value)
        except Exception:
            pass


def fill_field(page: Page, excel_col: str, html_name: str, field_type: str,
               options: Optional[dict], excel_value: str, issues: list):
    """Llena un campo del formulario según su tipo.

    Registra en *issues* los campos vacíos y los errores de llenado
    para que queden disponibles en el log JSON.
    """
    value = normalize_value(excel_value)
    if not value:
        issues.append({"campo": excel_col, "tipo": "vacio",
                       "detalle": "Sin dato en la plantilla Excel"})
        return

    try:
        if field_type == "select":
            fill_select(page, html_name, value, options or {})
        elif field_type == "radio":
            fill_radio(page, html_name, value, options or {})
        elif field_type == "checkbox":
            fill_checkbox(page, html_name, value)
        elif field_type in ("text", "textarea"):
            fill_text(page, html_name, value)
    except Exception as e:
        msg = str(e).split("\n")[0]  # Solo primera línea, sin call log
        issues.append({"campo": excel_col, "tipo": "error",
                       "detalle": msg})
        print(f"    ⚠ Error llenando {excel_col} → {html_name}: {msg}")


# ══════════════════════════════════════════════════════════════
# Navegación del formulario
# ══════════════════════════════════════════════════════════════
def login(page: Page, rut: str, password: str):
    """Realiza login en el portal."""
    page.goto(BASE_URL, wait_until="networkidle")
    page.get_by_placeholder("Ejemplo 12345678-").fill(rut)
    page.get_by_placeholder("***********").fill(password)
    page.get_by_placeholder("***********").press("Enter")
    page.wait_for_url("**/home", timeout=15000)
    page.wait_for_timeout(1000)
    print("  ✓ Login exitoso")


def navigate_to_form(page: Page):
    """Navega a la página del formulario de antecedentes vía menú lateral.

    Se llama para cada paciente.  Solo expande el menú si el link
    "Ingresar Antecedentes" no está visible (evita colapsar si ya abierto).
    """
    link = page.get_by_role("link", name="Ingresar Antecedentes")
    if not link.is_visible():
        # Submenú colapsado → expandir "Antecedentes Clínicos"
        page.locator("li").filter(has_text="Antecedentes Clínicos").get_by_role("img").nth(1).click()
        page.wait_for_timeout(500)
    link.click()
    page.wait_for_timeout(1500)
    print("  ✓ En formulario de antecedentes")


def clean_search(page: Page):
    """Limpia el campo de búsqueda usando el botón Limpiar del portal.

    Después de cancelar o enviar un formulario, el campo RUN queda
    deshabilitado con el valor anterior.  El botón Limpiar lo resetea.
    """
    try:
        limpiar = page.get_by_role("button", name="Limpiar")
        if limpiar.is_visible():
            limpiar.click()
            page.wait_for_timeout(800)
    except Exception:
        pass


def search_patient(page: Page, run: str, periodo: str) -> str:
    """Busca un paciente por RUN y selecciona el periodo en la tabla.

    Returns:
        "ok"              → formulario abierto y listo para llenar
        "no_encontrado"   → paciente o periodo no existe en la tabla
        "periodo_cerrado" → periodo existe pero el formulario no se abre
    """
    run_str = str(run).strip()

    # Limpiar búsqueda anterior si el campo está deshabilitado
    clean_search(page)

    # Llenar campo de búsqueda — clic primero, luego escribir
    page.get_by_placeholder("Ejemplo: 12345678-").click()
    page.get_by_placeholder("Ejemplo: 12345678-").fill(run_str)
    page.wait_for_timeout(300)

    # Clic en botón Buscar
    page.get_by_role("button", name="Buscar").click()
    page.wait_for_timeout(3000)

    # Convertir periodo "2026-02" → mes español + año para buscar en la tabla
    MESES = {
        "01": "Enero", "02": "Febrero", "03": "Marzo", "04": "Abril",
        "05": "Mayo", "06": "Junio", "07": "Julio", "08": "Agosto",
        "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre",
    }
    parts = periodo.split("-")
    anio = parts[0]
    mes_nombre = MESES.get(parts[1], "")

    # Buscar la fila que contenga el mes y año del periodo
    try:
        row = page.get_by_role("row").filter(has_text=mes_nombre).filter(has_text=anio).first
        row.get_by_role("img").click()
        page.wait_for_timeout(2000)
    except Exception:
        print(f"    ✗ Paciente {run_str}: no se encontró periodo {mes_nombre} {anio}")
        return "no_encontrado"

    # Verificar que el formulario se haya abierto realmente.
    # En periodos cerrados el formulario no se abre tras hacer clic.
    try:
        page.wait_for_selector(
            'button:has-text("Enviar"), button:has-text("Cancelar"), '
            'select[name="hipertensionArterial"]',
            timeout=5000,
        )
        print(f"    ✓ Paciente {run_str} encontrado, periodo {mes_nombre} {anio} seleccionado")
        return "ok"
    except Exception:
        print(f"    ⚠ Paciente {run_str}: periodo {mes_nombre} {anio} no permite edición (cerrado)")
        return "periodo_cerrado"


def fill_top_fields(page: Page, patient: dict, issues: list):
    """Llena los campos superiores (diagnósticos ingreso + checkboxes) que están fuera de pestañas."""
    for excel_col, html_name, field_type, options in TOP_FIELD_MAP:
        excel_value = patient.get(excel_col)
        fill_field(page, excel_col, html_name, field_type, options, excel_value, issues)


def click_tab(page: Page, tab_name: str):
    """Hace clic en una pestaña del formulario (son <button type='button'>)."""
    page.locator(f'button[type="button"]:has-text("{tab_name}")').click()
    page.wait_for_timeout(1000)


def fill_clinical_tab(page: Page, patient: dict, issues: list):
    """Hace clic en pestaña 'Antecedentes Clínicos' y llena sus campos."""
    click_tab(page, "Antecedentes Clínicos")

    # Determinar si KTV sin medición está marcado para manejar dependencia
    ktv_sin_medicion = normalize_value(patient.get("KTV_SIN_MEDICION", ""))
    skip_ktv_text = ktv_sin_medicion.lower() in ("sí", "si", "yes", "1", "true", "x")

    # Determinar si COMPLICACIONES_ACCESO=Sí para habilitar checkboxes de complicaciones
    comp_fields = {"COMP_TROMBOSIS", "COMP_ISQUEMIA_DISTAL", "COMP_ANEURISMA",
                   "COMP_FAV_HIPERTENSIVA", "COMP_INFECCION"}
    comp_value = normalize_value(patient.get("COMPLICACIONES_ACCESO", ""))
    comp_is_si = match_option(comp_value, {"Sí": "1", "No": "0"}) == "1" if comp_value else False

    # Determinar si SEROLOGIA=Positivo para habilitar checkboxes de serología
    serol_fields = {"SEROL_HEPATITIS_B", "SEROL_HEPATITIS_C", "SEROL_HIV"}
    serol_value = normalize_value(patient.get("SEROLOGIA", ""))
    serol_is_pos = match_option(serol_value, {"Positivo": "1", "Sí": "1", "Negativo": "0", "No": "0"}) == "1" if serol_value else False

    # Determinar si DERIVADO_ESTUDIO_TRASPLANTE=Sí para campos de trasplante
    derivado_value = normalize_value(patient.get("DERIVADO_ESTUDIO_TRASPLANTE", ""))
    derivado_is_si = match_option(derivado_value, {"Sí": "1", "No": "0"}) == "1" if derivado_value else False

    for excel_col, html_name, field_type, options in CLINICAL_TAB_MAP:
        if excel_col == "KTV_SINGLE_POOL" and skip_ktv_text:
            continue
        if excel_col in comp_fields and not comp_is_si:
            continue
        if excel_col in serol_fields and not serol_is_pos:
            continue
        if excel_col == "ACTIVO_LISTA_TRASPLANTE" and not derivado_is_si:
            continue
        if excel_col == "MOTIVO_NO_ESTUDIO_TRASPLANTE" and derivado_is_si:
            continue
        excel_value = patient.get(excel_col)
        # Tras seleccionar DERIVADO, React renderiza condicionalmente
        # ACTIVO (si Sí) o MOTIVO (si No).  Esperar a que aparezca.
        if excel_col == "DERIVADO_ESTUDIO_TRASPLANTE":
            fill_field(page, excel_col, html_name, field_type, options, excel_value, issues)
            page.wait_for_timeout(1500)  # Dar tiempo a React para renderizar
            if derivado_is_si:
                try:
                    page.wait_for_selector('input[name="activoListaRenal"]', timeout=5000)
                except Exception:
                    print("    ⚠ activoListaRenal no apareció tras DERIVADO=Sí")
            else:
                try:
                    page.wait_for_selector('select[name="motivoTransplante"]', timeout=5000)
                except Exception:
                    print("    ⚠ motivoTransplante no apareció tras DERIVADO=No")
            continue
        fill_field(page, excel_col, html_name, field_type, options, excel_value, issues)


def fill_lab_tab(page: Page, patient: dict, issues: list):
    """Hace clic en pestaña 'Información Laboratorio' y llena sus campos."""
    has_lab_data = any(patient.get(col) for col, _, _, _ in LAB_FIELD_MAP)
    if not has_lab_data:
        print("    ⏭ Sin datos de laboratorio, saltando pestaña")
        for col, _, _, _ in LAB_FIELD_MAP:
            issues.append({"campo": col, "tipo": "vacio",
                           "detalle": "Sin dato en la plantilla Excel"})
        return

    click_tab(page, "Información Laboratorio")

    for excel_col, html_name, field_type, options in LAB_FIELD_MAP:
        excel_value = patient.get(excel_col)
        fill_field(page, excel_col, html_name, field_type, options, excel_value, issues)


def cancel_form(page: Page):
    """Cierra el formulario abierto haciendo clic en el botón Cancelar.

    Necesario cuando el envío falla o el usuario salta un paciente,
    ya que el formulario queda abierto y bloquea el siguiente.
    """
    try:
        cancel_btn = page.locator('button:has-text("Cancelar")')
        if cancel_btn.is_visible():
            cancel_btn.click()
            page.wait_for_timeout(1000)
            print("    ↩ Formulario cancelado")
    except Exception:
        pass


def form_already_submitted(page: Page) -> bool:
    """Detecta si el formulario ya fue enviado manualmente por el usuario.

    Verifica si el botón 'Enviar' ya no está visible o si apareció un
    mensaje de éxito, lo que indica que el usuario envió el formulario
    desde el navegador mientras el script estaba en pausa.
    """
    try:
        submit_btn = page.query_selector('button:has-text("Enviar")')
        if submit_btn is None or not submit_btn.is_visible():
            return True
        # También verificar si hay mensaje de éxito visible
        success = page.query_selector('[class*="success"], [class*="alert-success"], [class*="text-green"]')
        if success and success.is_visible():
            return True
    except Exception:
        return True  # Si hay error accediendo al DOM, probablemente navegó
    return False


def submit_form(page: Page, dry_run: bool = False) -> bool:
    """Envía el formulario."""
    if dry_run:
        print("    🔸 DRY RUN: formulario NO enviado")
        return True

    # Si el usuario ya envió manualmente durante la pausa, no re-enviar
    if form_already_submitted(page):
        print("    ✓ Formulario ya fue enviado manualmente por el usuario")
        return True

    try:
        page.click('button:has-text("Enviar")')
        page.wait_for_timeout(3000)

        # Verificar si hay errores de validación
        errors = page.query_selector_all('[class*="text-red"], [class*="error"]')
        visible_errors = [e for e in errors if e.is_visible()]
        if visible_errors:
            error_texts = [e.text_content().strip() for e in visible_errors[:5]]
            print(f"    ✗ Errores de validación: {error_texts}")
            return False

        print("    ✓ Formulario enviado")
        return True
    except Exception as e:
        print(f"    ✗ Error al enviar: {e}")
        return False


# ══════════════════════════════════════════════════════════════
# Logging
# ══════════════════════════════════════════════════════════════
def setup_logging(periodo: str) -> str:
    """Configura directorio de logs y retorna path del archivo de log."""
    os.makedirs(LOG_DIR, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_file = os.path.join(LOG_DIR, f"rpa_{periodo}_{ts}.json")
    return log_file


# ══════════════════════════════════════════════════════════════
# Proceso principal
# ══════════════════════════════════════════════════════════════
def prompt_before_submit(patient_num: int, total: int, run: str) -> str:
    """Pausa antes de enviar y espera confirmación del usuario.

    Returns:
        'enter'  → confirmar y seguir pausando
        'auto'   → confirmar y cambiar a modo continuo
        'skip'   → saltar este paciente sin enviar
    """
    print(f"\n    ⏸  Pausa pre-envío — Paciente {patient_num}/{total} ({run})")
    print("       Verifica el formulario en el navegador.")
    print("       [Enter] Enviar y seguir pausando")
    print("       [+]     Enviar y cambiar a modo continuo (sin más pausas)")
    print("       [s]     Saltar este paciente sin enviar")
    resp = input("       → ").strip().lower()
    if resp == "+":
        return "auto"
    elif resp in ("s", "skip"):
        return "skip"
    return "enter"


def process_patients(page: Page, patients: list[dict], periodo: str,
                     dry_run: bool = False, auto_mode: bool = False) -> dict:
    """Procesa todos los pacientes de la lista."""
    results = {
        "total": len(patients),
        "exitosos": 0,
        "fallidos": 0,
        "detalle": [],
    }

    for i, patient in enumerate(patients, 1):
        run = str(patient.get("RUN_PACIENTE", "")).strip()
        print(f"\n  ── Paciente {i}/{len(patients)}: {run} ──")

        result = {"run": run, "status": "pendiente", "error": None}

        try:
            # Navegar al formulario replicando interacción humana vía menú.
            # Siempre seguir el flujo completo (expandir menú → clic link)
            # porque tras cancelar/enviar el menú puede haber colapsado.
            navigate_to_form(page)

            # Buscar paciente y verificar apertura del formulario
            search_result = search_patient(page, run, periodo)
            if search_result != "ok":
                result["status"] = search_result
                result["error"] = (
                    "Periodo cerrado, el formulario no se abre"
                    if search_result == "periodo_cerrado"
                    else "Paciente no encontrado en el sistema"
                )
                results["fallidos"] += 1
                results["detalle"].append(result)
                continue

            # Recolectar incidencias por campo (vacíos y errores)
            issues = []

            # Llenar campos superiores (diagnósticos, fuera de pestañas)
            print("    Llenando diagnósticos...")
            fill_top_fields(page, patient, issues)

            # Llenar pestaña Antecedentes Clínicos
            print("    Llenando antecedentes clínicos...")
            fill_clinical_tab(page, patient, issues)

            # Llenar pestaña Información Laboratorio
            print("    Llenando información laboratorio...")
            fill_lab_tab(page, patient, issues)

            # Registrar incidencias de campo en el resultado
            campos_vacios = [i["campo"] for i in issues if i["tipo"] == "vacio"]
            campos_error = [i for i in issues if i["tipo"] == "error"]
            if campos_vacios:
                result["campos_vacios"] = campos_vacios
            if campos_error:
                result["campos_error"] = campos_error

            # Pausa interactiva antes de enviar (si no es modo auto)
            should_submit = True
            if not dry_run and not auto_mode:
                action = prompt_before_submit(i, len(patients), run)
                if action == "auto":
                    auto_mode = True
                    print("    🚀 Modo continuo activado — no más pausas")
                elif action == "skip":
                    result["status"] = "saltado"
                    result["error"] = "Omitido por el usuario"
                    results["fallidos"] += 1
                    should_submit = False

            # Enviar
            if should_submit:
                print("    Enviando formulario...")
                if submit_form(page, dry_run):
                    result["status"] = "enviado" if not dry_run else "dry_run"
                    results["exitosos"] += 1
                    if dry_run:
                        cancel_form(page)
                else:
                    result["status"] = "error_validacion"
                    result["error"] = "Error de validación al enviar"
                    results["fallidos"] += 1
                    cancel_form(page)
            else:
                # Usuario saltó este paciente → cerrar formulario
                cancel_form(page)

            # Pausa entre pacientes
            page.wait_for_timeout(1000)

        except Exception as e:
            result["status"] = "error"
            result["error"] = str(e)
            results["fallidos"] += 1
            print(f"    ✗ Error inesperado: {e}")

        results["detalle"].append(result)

    return results


def main():
    parser = argparse.ArgumentParser(description="RPA FONASA Diálisis")
    parser.add_argument("--periodo", default=datetime.now().strftime("%Y-%m"),
                        help="Periodo a procesar (YYYY-MM). Default: mes actual")
    parser.add_argument("--archivo", default=DEFAULT_XLSX,
                        help="Ruta al archivo Excel con datos")
    parser.add_argument("--headless", action="store_true",
                        help="Ejecutar sin interfaz gráfica")
    parser.add_argument("--dry-run", action="store_true",
                        help="Simular sin enviar formularios")
    parser.add_argument("--slow-mo", type=int, default=200,
                        help="Milisegundos de pausa entre acciones (default: 200)")
    parser.add_argument("--auto", action="store_true",
                        help="Modo continuo: no pausa antes de enviar cada paciente")
    parser.add_argument("--rut", default=None, help="RUT de login (evita prompt)")
    parser.add_argument("--password", default=None, help="Contraseña (evita prompt)")
    args = parser.parse_args()

    print("=" * 60)
    print("  RPA FONASA Diálisis - Antecedentes Clínicos")
    print("=" * 60)
    print(f"  Periodo: {args.periodo}")
    print(f"  Archivo: {args.archivo}")
    modo = "DRY RUN" if args.dry_run else ("CONTINUO" if args.auto else "INTERACTIVO (pausa pre-envío)")
    print(f"  Modo: {modo}")
    print(f"  Headless: {'Sí' if args.headless else 'No'}")
    print("=" * 60)

    # Cargar datos
    print(f"\n  Cargando datos del periodo {args.periodo}...")
    if not os.path.exists(args.archivo):
        print(f"  ✗ Archivo no encontrado: {args.archivo}")
        sys.exit(1)

    patients = load_patients(args.archivo, args.periodo)
    if not patients:
        print(f"  ✗ No se encontraron pacientes para el periodo {args.periodo}")
        sys.exit(1)

    print(f"  ✓ {len(patients)} pacientes encontrados")

    # Credenciales: por argumento o prompt interactivo
    rut = args.rut or input("    RUT (ej: 11111111-1): ").strip()
    password = args.password or getpass.getpass("    Contraseña: ").strip()

    if not rut or not password:
        print("  ✗ Credenciales requeridas")
        sys.exit(1)

    # Configurar logging
    log_file = setup_logging(args.periodo)

    # Ejecutar automatización
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=args.headless,
            slow_mo=args.slow_mo,
            args=["--disable-blink-features=AutomationControlled"]
        )

        context = browser.new_context(
            viewport={"width": 1920, "height": 1080},
            locale="es-CL",
            timezone_id="America/Santiago",
        )

        page = context.new_page()

        try:
            # Login
            print("\n  Iniciando sesión...")
            login(page, rut, password)

            # Procesar pacientes
            results = process_patients(page, patients, periodo=args.periodo,
                                      dry_run=args.dry_run,
                                      auto_mode=args.auto)

            # Guardar log
            log_data = {
                "timestamp": datetime.now().isoformat(),
                "periodo": args.periodo,
                "archivo": args.archivo,
                "dry_run": args.dry_run,
                "results": results,
            }
            with open(log_file, "w", encoding="utf-8") as f:
                json.dump(log_data, f, indent=2, ensure_ascii=False)

            # Resumen
            print(f"\n  {'=' * 50}")
            print(f"  RESUMEN")
            print(f"  {'=' * 50}")
            print(f"  Total pacientes: {results['total']}")
            print(f"  Exitosos: {results['exitosos']}")
            print(f"  Fallidos: {results['fallidos']}")
            print(f"  Log guardado: {log_file}")
            print(f"  {'=' * 50}")

            if results["fallidos"] > 0:
                print(f"\n  Pacientes con error:")
                for d in results["detalle"]:
                    if d["status"] not in ("enviado", "dry_run"):
                        print(f"    - {d['run']}: {d['status']} → {d['error']}")

        except Exception as e:
            print(f"\n  ✗ Error fatal: {e}")
            raise
        finally:
            if args.dry_run:
                print("\n  🔍 Modo dry-run: navegador abierto para verificación visual.")
                print("     Presiona Enter para cerrar...")
                input()
            browser.close()


if __name__ == "__main__":
    main()
