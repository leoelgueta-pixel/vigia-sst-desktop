# Vigía SST — Gestión Preventiva y Cumplimiento Normativo (Chile)

Aplicación de escritorio en **Python + PySide6** con **Google Gemini** para generar, editar y exportar documentación preventiva en **Word (.docx)**, **Excel (.xlsx)** y **PDF** conforme a la legislación chilena vigente.

## Instrumentos Integrados (13 Documentos)

* **D.S. N° 44 Mintrab:** `MIPER`, `PTS` e `IRL` (reemplaza la antigua ODI, con prelación Art. 9 y enfoque de género).
* **Ley Karin N° 21.643 / D.S. N° 21 / Circular SUSESO N° 3813:** `PROTOCOLO_KARIN`, `MATRIZ_KARIN`, `DENUNCIA_KARIN` (3 días hábiles) e `INVESTIGACION_KARIN` (30 días).
* **Reglamento Interno (RIOHS):** `RIOHS_COMPLETO`, `ANEXO_RIOHS` (D.S. N° 44, Ley Karin, Ley 40 Horas N° 21.561, Ley N° 21.645 y Ley N° 20.348) y `ACTA_RIOHS` (Art. 156 CT).
* **Planes de Emergencia (D.S. N° 44 / D.S. N° 594):** `PLAN_EMERGENCIA` (Art. 184 bis CT), `INFORME_SIMULACRO` e `INVENTARIO_EMERGENCIA` (NCh 2111).

## Ejecución y Empaquetado Portable

* **Desarrollo:** `.\.venv\Scripts\python.exe main.py`
* **Portable Windows:** `.\generar_portable.ps1`

## Licencia

Este proyecto se distribuye bajo la **Licencia MIT**. Consulta el archivo [LICENSE](LICENSE) para más detalles.
