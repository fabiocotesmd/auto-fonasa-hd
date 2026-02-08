"""Ejecuta pruebas operativas de la automatización en modo dry-run.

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

IMPORTANTE: La plantilla de prueba debe contener el RUN real de al menos
un paciente que autorice las pruebas.  El RUN aparece en la columna
RUN_PACIENTE.  Sin un RUN válido registrado en el portal, la búsqueda
de beneficiario fallará para todos los casos.

Uso:
  python test_run.py                          # test_data.xlsx, todos los periodos
  python test_run.py 2026-02                  # test_data.xlsx, solo un periodo
  python test_run.py --archivo datos.xlsx     # plantilla específica
  python test_run.py --legacy                 # usa automatizar_legacy.py
  python test_run.py --legacy 2026-02         # legacy + periodo específico
"""
import getpass
import subprocess
import sys

DEFAULT_TEST_XLSX = "test_data.xlsx"
ALL_PERIODOS = ["2026-02", "2025-12"]

# ── Argumentos ──
script = "automatizar_formulario.py"
archivo = DEFAULT_TEST_XLSX
solo_periodo = None

args = sys.argv[1:]
i = 0
while i < len(args):
    if args[i] == "--legacy":
        script = "automatizar_legacy.py"
    elif args[i] == "--archivo" and i + 1 < len(args):
        archivo = args[i + 1]
        i += 1
    elif not args[i].startswith("-"):
        solo_periodo = args[i]
    i += 1

periodos = [solo_periodo] if solo_periodo else ALL_PERIODOS

# ── Credenciales (una sola vez) ──
print("  ╔══════════════════════════════════════════════════╗")
print("  ║  Test runner RPA FONASA — modo dry-run          ║")
print("  ╚══════════════════════════════════════════════════╝")
print(f"  Archivo de prueba : {archivo}")
print(f"  Script            : {script}")
print(f"  Periodos a probar : {', '.join(periodos)}")
print()
rut = input("    RUT: ").strip()
password = getpass.getpass("    Contraseña: ").strip()

# ── Ejecutar cada periodo ──
exit_code = 0
for periodo in periodos:
    print(f"\n{'=' * 60}")
    print(f"  PRUEBA: periodo {periodo}")
    print(f"{'=' * 60}")

    cmd = [
        sys.executable, script,
        "--dry-run",
        "--archivo", archivo,
        "--rut", rut,
        "--password", password,
        "--periodo", periodo,
    ]

    proc = subprocess.run(cmd)
    if proc.returncode != 0:
        exit_code = proc.returncode

print(f"\n{'=' * 60}")
print(f"  Pruebas finalizadas — {len(periodos)} periodo(s) ejecutado(s)")
print(f"{'=' * 60}")
sys.exit(exit_code)
