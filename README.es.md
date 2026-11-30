[English](README.md) | [Español](README.es.md)

# Automatización COM de Matriz Excel/VBA (`excel-vba-matrix-automation`)

Suite de automatización programática vía Windows COM, auditoría comparativa y corrección de causa raíz en VBA/fórmulas para mantener un sistema BI legado en Excel de **122 meses y más de 20.000 filas** (`Matriz Clientes.xlsm` + `Clientes.xlsm`).

---

## 1. Contexto y Problema
Las estaciones de servicio dependían de un par de libros Excel con macros para monitorear 122 meses de litros vendidos, facturación, utilidad y mora de cuenta corriente sobre más de **20.000 clientes**. Con el tiempo, errores ocultos rompieron los reportes mensuales:

- **Cuello de botella:** Solo el dueño sabía reparar o reconstruir manualmente los libros cuando fallaban—una tarea que podía demorar **hasta ~1 semana** según disponibilidad, dejando a las encargadas sin tableros actualizados.
- **Bugs silenciosos detectados:**
  - Topes fijos en bucles VBA (`For row = 3 To 1000`) dejaban afuera **+19.000 clientes**.
  - Fórmulas `NUMBERVALUE()` (Excel 2013+) arrojaban `#¿NOMBRE?` en PCs con **Excel 2010**.
  - `BackgroundQuery = True` hacía que la macro copiara rangos en blanco antes de que terminara la importación asincrónica del `.txt`.
  - Desplazamientos en Tablas Dinámicas duplicaban el conteo de litros por combustible.

---

## 2. Solución e Implementación
Se construyó una capa reproducible de automatización y auditoría en Python + Windows COM (`pywin32`) junto con reglas documentadas de VBA:

- **Actualización y reconstrucción por COM (`scripts/update_matrix_com.py`, `scripts/update_stock_matrix_com.py`):**
  - Fuerza consultas sincrónicas (`BackgroundQuery = False`), ejecuta `CalculateFull()` + `CalculateUntilAsyncQueriesDone()` y congela meses cerrados mediante `xlPasteValues` nativo.
  - Reemplaza `NUMBERVALUE` por coerción aritmética compatible desde Excel 2003 hasta Microsoft 365.
  - Elimina topes fijos usando `End(xlUp)` dinámico y bloquea el orden de combustibles (`03-00001`..`03-00006`) en Tablas Dinámicas.
- **Auditoría contra snapshots (`scripts/audit_matrix_com.py`):**
  - Verifica **invarianza 0,00** en meses históricos congelados contra un snapshot JSON base mientras audita el crecimiento del mes activo y los `BUSCARV` del libro operativo.

- **Tecnologías:** Python 3.10+, `pywin32` (Excel COM en Windows), Excel VBA, `openpyxl`.

---

## 3. Impacto y Resultados
- **Eliminación de cuello de botella:** Transformó un arreglo artesanal de **~1 semana dependiente del dueño** en un proceso scriptado y auditable en minutos.
- **Integridad de datos recuperada:** Se recuperaron **+19.000 filas** omitidas históricamente y se reconstruyeron 122 meses de historial con auditoría programática.

---

## 4. Cómo Usar

```bash
pip install -r requirements.txt
```
> **Nota:** Los scripts COM (`win32com.client`) requieren Windows con Microsoft Excel instalado. En `sample_data/sales_extended_sample.txt` se incluye un ejemplo sintético del archivo `.txt` de 33 columnas esperado por la conexión de importación.
