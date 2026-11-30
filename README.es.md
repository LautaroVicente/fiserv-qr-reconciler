[English](README.md) | [Español](README.es.md)

# Generador de Conciliación Fiserv QR TXT a Excel (`fiserv-qr-reconciler`)

Parser y generador automático de planillas Excel que transforma reportes `.txt` crudos de liquidaciones **QR Fiserv** en libros mensuales estructurados con bloques diarios, fórmulas vivas, secciones auxiliares de impuestos/retenciones y Tabla Dinámica nativa.

---

## 1. Contexto y Problema
Las liquidaciones mensuales de QR Fiserv llegan en archivos de texto plano que combinan encabezados comerciales, transacciones diarias, clearing, facturas de aranceles y retenciones de IIBB. Armar manualmente la planilla mensual de conciliación demandaba alrededor de **2 horas por mes** de formateo repetitivo y carga de fórmulas.

---

## 2. Solución e Implementación
Se desarrolló `generar_excel_qr_fiserv.py` siguiendo la especificación de `docs/EXCEL_LAYOUT_SPEC.md`:

- **Parseo tipado:** Extrae encabezados, filas QR por regex (`QrRow`) y movimientos auxiliares (`Cobranza Clearing`, `Factura`, `Retención`) con soporte para consolidar múltiples archivos TXT y excluir terminales (`--exclude-terminal`).
- **Generación de libro Excel (`openpyxl` + `pywin32` opcional):** Construye bloques diarios con fórmulas `SUM`/IVA/neto, hoja normalizada `Datos QR` y Tabla Dinámica nativa `Pivot Diaria` en Windows.

- **Tecnologías:** Python 3.10+, `openpyxl`, `re`, `dataclasses`, `argparse`, `pywin32` (opcional en Windows).

---

## 3. Impacto y Resultados
- **Tiempo ahorrado:** Reemplazó **~2 horas/mes** de armado manual por una ejecución CLI determinística en segundos.
- **Consistencia:** Garantiza estructura uniforme y cero errores de fórmulas en subtotales diarios y retenciones.

---

## 4. Cómo Usar

```bash
pip install -r requirements.txt

python generar_excel_qr_fiserv.py sample_data/sample_fiserv_qr.txt -o output_sample.xlsx
```
