# Servicio RPA FONASA Diálisis

Automatización del registro de antecedentes clínicos en el portal FONASA Diálisis, orientada a equipos administrativos de Centros de Hemodiálisis.

## Autoría

Proyecto de código abierto desarrollado por el **Dr. Fabio Rafael Alberto Cotes Zuleta**, Médico y Cirujano de Hemodiálisis.
GitHub: [@fabiocotesmd](https://github.com/fabiocotesmd)

## Licencia

Este repositorio se distribuye bajo licencia **MIT**. Consulte el archivo [`LICENSE`](LICENSE).

## Descargo de responsabilidad

Este código se publica como contribución abierta y de buena fe, con intención positiva de aportar una herramienta de apoyo para administrativos de Centros de Hemodiálisis.

- El autor no garantiza resultados clínicos, administrativos, legales o regulatorios.
- El uso del software y los resultados obtenidos son responsabilidad exclusiva de quien lo ejecuta y de su institución.
- Se presume que el uso de la herramienta es legal, autorizado por la institución usuaria y conforme a la normativa aplicable.
- Su utilización está expresamente sujeta a que **FONASA no prohíba** este tipo de automatización en sus términos, políticas o condiciones vigentes.

## Estado actual del repositorio

El repositorio contiene una implementación operativa con:

- Script principal de automatización con Playwright.
- Carga de datos desde plantilla Excel.
- Ejecución en modo interactivo, automático, `headless` y `dry-run`.
- Registro de resultados en logs JSON.
- Wrapper para pruebas de ejecución sobre datos de prueba.

## Estructura

| Archivo | Descripción |
|---|---|
| `automatizar_formulario.py` | Script principal para login, búsqueda de paciente, carga de formulario y envío/simulación. |
| `test_run.py` | Ejecutor de pruebas operativas en `dry-run` para uno o varios periodos. |
| `plantilla_antecedentes_clinicos.xlsx` | Plantilla base para carga de antecedentes clínicos. |
| `test_data.xlsx` | Datos de prueba para validación operativa. |
| `requirements.txt` | Dependencias del proyecto. |
| `LICENSE` | Términos de uso de código abierto (MIT). |

## Requisitos

- Python 3.10 o superior.
- Dependencias del proyecto.
- Navegador Chromium para Playwright.

Instalación:

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python -m playwright install chromium
```

## Uso del servicio

Ejecución estándar:

```bash
python automatizar_formulario.py
```

Opciones comunes:

```bash
python automatizar_formulario.py --auto
python automatizar_formulario.py --periodo 2026-02
python automatizar_formulario.py --archivo otros_datos.xlsx
python automatizar_formulario.py --dry-run
python automatizar_formulario.py --headless
python automatizar_formulario.py --rut 12345678-9 --password clave
```

Pruebas operativas:

```bash
python test_run.py
python test_run.py 2026-02
python test_run.py --archivo test_data.xlsx
```

## Flujo operativo para administrativos

1. Preparar o actualizar la plantilla Excel con la información clínica validada.
2. Ejecutar el script en modo interactivo para revisión visual o en modo automático para operación continua.
3. Verificar resultados de cada paciente en los logs generados.
4. Reintentar únicamente los casos con error, según trazabilidad registrada.

## Seguridad y cumplimiento

- No versionar credenciales ni datos sensibles.
- Usar `.env` o ingreso interactivo de credenciales según política interna.
- Operar con perfiles autorizados por la institución de salud.
- Validar periódicamente cambios en el portal FONASA que puedan afectar selectores o flujo.

## Nota de alcance

Este proyecto entrega una base técnica reutilizable para digitación asistida en FONASA Diálisis. La operación en producción depende de los protocolos clínico-administrativos de cada Centro de Hemodiálisis.
