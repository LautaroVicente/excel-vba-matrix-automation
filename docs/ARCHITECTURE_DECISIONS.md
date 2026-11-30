# Decisiones Arquitectónicas y Reglas de Negocio

Este documento detalla las reglas de diseño y decisiones críticas tomadas en la estructuración de la **Matriz Clientes** y sus macros. Cualquier desarrollador o Agente AI futuro DEBE respetar estas reglas para evitar regresiones.

## 1. Lógica del "Lts Máximo Histórico"
- **Fórmula**: `=LARGE(E3:IA3, 2)` (en Columna C de `Lts Total`).
- **Decisión**: Se utiliza `LARGE(..., 2)` en lugar de `MAX()` intencionalmente.
- **Razón**: El creador original de la matriz diseñó esto para obtener matemáticamente el **segundo valor más alto** de la historia del cliente, y no el máximo absoluto. El supuesto de negocio es que esto permite ignorar o filtrar "picos anómalos" (outliers) de consumo (ej. compras extraordinarias únicas) para obtener un techo histórico más realista. **NUNCA CAMBIAR ESTO POR LA FUNCIÓN MAX()**.

## 2. Prohibición de Límites "Hardcodeados" en Automatización
- **Regla**: Las macros de VBA y scripts de procesamiento NUNCA deben iterar usando topes fijos (ej. `For ltsRow = 3 To 1000`).
- **Decisión**: Siempre se debe calcular dinámicamente la última fila usando lógica como `ws.Cells(ws.Rows.Count, 1).End(xlUp).Row`.
- **Razón**: La base de datos superó las 20.000 filas. Un bug histórico dejó afuera a 19.000 clientes (y causó retornos de `0` en la planilla de reportes) simplemente porque la macro cortaba en la fila 1.000.

## 3. Manejo de Errores y Robustez en VBA / Fórmulas
- **Regla**: Al extraer datos de celdas para sumar, envolver las conversiones con `On Error Resume Next` y `CDbl()` seguro.
- **Decisión**: Se implementó una estructura de `CDbl()` con limpieza de error (`If Err.Number <> 0 Then val = 0: Err.Clear`).
- **Razón**: Los sistemas externos frecuentemente insertan celdas vacías o texto en columnas numéricas. Si la macro intenta sumar o parsear eso directamente, crashea (Error 13 o Error 1004).

## 4. Parseo Numérico Compatible con Excel 2010 (Prohibición de `NUMBERVALUE`)
- **Regla**: NUNCA utilizar `NUMBERVALUE(celda, ",", ".")` en entornos donde se ejecute **Microsoft Excel 2010**. Esta función se creó en Excel 2013 y en Excel 2010 arroja `#¿NOMBRE?`. Tampoco usar la función `N(celda)` porque devuelve `0` sobre cadenas de texto.
- **Decisión**: Usar obligatoriamente operadores aritméticos y fórmulas nativas de Excel 2010 (`+U2`, `-U2`, o `IF(OR(AK2="NC",AK2="NE"),-U2,+U2)`) en `Pegar Importar y formula`.
- **Razón**: Al estar el sistema operativo y Excel en configuración regional Argentina (donde la coma `,` es el separador decimal), las operaciones aritméticas nativas convierten strings como `"400,01"` a números reales de manera directa y universal en cualquier versión de Excel (desde 2003 hasta Microsoft 365) sin provocar errores de sintaxis ni de nombre.


## 5. Estabilidad Estructural y Orden de Combustibles en Tablas Dinámicas
- **Regla**: En `Tabla Dinamica litros`, fijar las posiciones exactas de los combustibles:
  1. `03-00001` (Posición 1 -> Col B: Quantum Diesel)
  2. `03-00002` (Posición 2 -> Col C: Super)
  3. `03-00004` (Posición 3 -> Col D: Diesel X10 / 500)
  4. `03-00003` (Posición 4 -> Col E: Quantum Nafta)
  5. `03-00005` (Posición 5 -> Col F)
  6. `03-00006` (Posición 6 -> Col G)
- **Decisión**: Las fórmulas en las matrices (`Lts X10` buscando Col 4, `Lts Q Nafta` buscando Col 5) dependen ESTRICTAMENTE de este orden físico. Si `03-00004` no se posiciona en Col 4, `03-00003` se desplaza a la izquierda y se duplica el conteo de litros en `Lts Total`.
- **Campo Cliente**: Fijar `ShowAllItems = False` y `PivotCache.MissingItemsLimit = 2` (`xlMissingItemsNone`).

## 6. Procedimiento de Congelamiento de Meses Pasados (`xlPasteValues`)
- **Regla**: En automatizaciones COM, no usar asignación de rango directa (`rng.Value = rng.Value`) inmediatamente después de asignar fórmulas masivas.
- **Decisión**: Ejecutar `excel.CalculateFull()`, `excel.CalculateUntilAsyncQueriesDone()` y aplicar pegado nativo `xlPasteValues` (`rng.Copy()`, `rng.PasteSpecial(-4163)`).
- **Razón**: La lectura inmediata de rangos masivos antes de que termine el árbol de recálculo asincrónico graba ceros permanentes en las celdas.

## 7. Naturaleza Estática de las 12 Pestañas de Presentación en Clientes.xlsm
- **Regla**: Las pestañas de colores de `Clientes.xlsm` (`Cuidar`, `Margen`, `Recuperar M`, `Recuperar P`, `Recuperar`, `Cobrar`, `Abogado`, `Lista Ok`, `Lista NO`, `Habilita ok`, `Habilita NO`, `Adelantos`) NO poseen fórmulas vivas hacia la matriz.
- **Decisión**: Son tablas generadas por la macro `ActualizaCLientes` que toma los datos de `Clientes Armado`, los pega como valores estáticos (`xlPasteValues`) y los ordena según criterios de gestión.
- **Razón**: Cualquier auditoría o entrega final DEBE ejecutar la macro `ActualizaCLientes` y validar visualmente el Top 10 de estas pestañas para asegurar que no contengan fotos estáticas obsoletas.

## 8. Estética Oficial
- Los encabezados de fechas (meses históricos) en la fila 2 de `Lts Total` deben mantener la estética estandarizada:
  - **Formato de Celda**: `mmm-yy`
  - **Fondo**: Azul (RGB 111, 148, 189 / ColorIndex ~41)
  - **Fuente**: Negrita, color Blanco.

## 9. Sincronismo Obligatorio en la Macro de Importación (`actualizarventaClientes`)
- **Problema Detectado**: Al ejecutar el Botón Azul en el servidor con el archivo de Septiembre, la columna de Septiembre figuraba toda en 0.
- **Causa Raíz**: En el QueryTable de la hoja `Importar`, la propiedad `BackgroundQuery` estaba en `True`. Al invocar `RefreshAll`, Excel iniciaba la importación en segundo plano y devolvía el control a VBA inmediatamente. La macro procedía a borrar las filas 1:4 y copiar el rango `A1:AG...` cuando el archivo TXT todavía no había terminado de volcarse en la hoja. Se copiaban datos vacíos a `Pegar Importar y formula`, las tablas dinámicas se refrescaban en 0 y las fórmulas vivas evaluaban en 0.
- **Solución Implementada**:
  - Se modificó la macro VBA para forzar `qt.BackgroundQuery = False` y ejecutar `qt.Refresh BackgroundQuery:=False`.
  - Con esto, VBA se detiene y espera obligatoriamente a que el 100% del archivo TXT esté descargado en la hoja antes de continuar.
  - Se agregó resolución inteligente de ruta: detecta si `Ventas extendidas.txt` está en la misma carpeta (`ThisWorkbook.Path`) o en la ruta de red (`\\FILESERVER\Compartida\...`).

## 10. Mecánica del Botón Rojo (`CambiaMesClientes`) y Estado Pre-Actualización
- **Comportamiento Explicado**:
  1. Al presionar el Botón Rojo al inicio de un nuevo mes (ej. Septiembre, Columna 123), la macro copia la estructura del mes anterior (Agosto, Columna 122).
  2. La nueva columna recibe fórmulas vivas `=BUSCARV(...)` apuntando a las solapas de apoyo (`Pegado para buscar litros`, etc.).
  3. En ese instante exacto, las solapas de apoyo todavía contienen la foto del mes que se acaba de cerrar (Agosto).
  4. Por lo tanto, **es normal y esperable que la nueva columna muestre temporalmente los mismos valores de Agosto** hasta que el operador cargue el nuevo archivo de ventas y presione el Botón Azul.
  5. Una vez presionado el Botón Azul, las solapas de apoyo se actualizan con las transacciones del nuevo mes y la columna pasa a mostrar las ventas vivas del mes en curso.

## 11. Auditoría y Reconstrucción Histórica 2026 (Resolución de Anomalía Mayo/Junio)
- **Problema Detectado**: En `Matriz Clientes.xlsm`, las columnas de Mayo (`Col 119`) y Junio (`Col 120`) tenían consumos de **3.355.656,60 litros** cada una (con clientes como Consumidor Final en 43.195 lts, Lapaco en 62.970 lts) y eran una copia exacta una de la otra.
- **Diagnóstico**: Antes de la intervención, un error de carga manual en la estación había procesado en Mayo un archivo acumulado multianual corrupto, y al cerrar el mes se duplicó la columna a Junio, quedando ambos meses congelados con valores falsos.
- **Auditoría Integral de Archivos Fuente TXT**:
  Se revisaron y procesaron línea por línea los 8 archivos TXT históricos originales de la estación (`Ventas extendidas 2026 01.txt` a `08.txt` y `Ventas extendidas.txt` de Septiembre).
  - Se demostró matemáticamente que la estación vende de manera consistente entre **150.000 y 420.000 litros mensuales**.
  - Mayo 2026 tuvo en realidad **241.844,01 litros** (y no 3.35 millones).
  - Junio 2026 tuvo en realidad **231.364,52 litros** (y no 3.35 millones).
- **Reconstrucción y Congelamiento Definitivo**:
  Se reescribieron y congelaron las columnas 115 a 122 en las 8 pestañas de la matriz con sus datos reales extraídos de los TXT comprobante por comprobante:

| Col | Mes | Total Litros Reales TXT | Facturación Real (\$ Venta) | Estado |
| :---: | :---: | :---: | :---: | :---: |
| **115** | `ene-26` | **287.783,06 lts** | ARS 639.979.450,96 | Cerrado / Congelado |
| **116** | `feb-26` | **348.302,66 lts** | ARS 766.514.956,74 | Cerrado / Congelado |
| **117** | `mar-26` | **419.197,76 lts** | ARS 1.207.868.946,08 | Cerrado / Congelado |
| **118** | `abr-26` | **263.722,28 lts** | ARS 868.029.774,28 | Cerrado / Congelado |
| **119** | `may-26` | **241.844,01 lts** | ARS 530.911.823,90 | **Corregido (Fin de los 3.35M falsos)** |
| **120** | `jun-26` | **231.364,52 lts** | ARS 532.864.416,04 | **Corregido (Diferenciado de Mayo)** |
| **121** | `jul-26` | **153.955,61 lts** | ARS 357.230.464,71 | Cerrado / Congelado |
| **122** | `ago-26` | **184.947,44 lts** | ARS 453.966.538,76 | Cerrado / Congelado |
| **123** | `sep-26` | **6.107,96 lts** | ARS 32.838.079,89 | **Activo En Vivo (01/09 y 02/09)** |

- **Impacto en Techo y Promedio**:
  Al normalizarse Mayo y Junio con sus ventas reales, las columnas C (`LARGE(..., 2)`) y D (`AVERAGEIF(..., ">0")`) pasaron a reflejar los verdaderos consumos históricos de los clientes, eliminando la distorsión del pico falso de 3.35M.

## 12. Compatibilidad con Excel 2010 y Mapeo Oficial de Combustibles de Branch E
- **Incidente**: Al actualizar manualmente en el servidor, Septiembre quedaba todo en 0 con error `#¿NOMBRE?` en la hoja `Pegado para buscar litros` (captura del usuario), y los meses históricos parecían vacíos en ciertas solapas individuales.
- **Causa Raíz 1 (Incompatibilidad de Función)**: El servidor opera con **Microsoft Excel 2010**. La función `NUMBERVALUE()` fue introducida en Excel 2013, por lo que en Excel 2010 devuelve `#¿NOMBRE?`. Esto contaminó la columna 56 de `Pegar Importar y formula`, la tabla dinámica sumó `#¿NOMBRE?` y la fórmula `=SIERROR(SI(...), 0)` de las matrices convirtió todos los litros de Septiembre a 0.
  - *Solución*: Se restablecieron las fórmulas nativas de Excel 2010 (`=IF(ISBLANK(A2),"",IF(OR(AK2="NC",AK2="NE"),-U2,+U2))`) sin funciones posteriores a 2010.
- **Causa Raíz 2 (Mapeo de Combustibles de Branch E vs Branch B)**:
  - En la estación de Branch E, los códigos de artículos de combustible son:
    - `03-00001`: `DIESEL AXION 300` -> Pestaña **`Lts Q Diesel`**
    - `03-00002`: `AXION SUPER` -> Pestaña **`Lts Super`**
    - `03-00003`: `EURO DIESEL X10` -> Pestaña **`Lts X10`** (Representa el ~80% del volumen, >140.000 lts/mes)
    - Pestaña `Lts Q Nafta`: 0 lts (Branch E no comercializa nafta premium a granel/cuentas corrientes).
  - Un mapeo previo envió temporalmente `03-00003` a `Lts Q Nafta`, haciendo que la solapa `Lts X10` pareciera vacía en meses pasados. Se corrigió definitivamente asignando `03-00003` a `Lts X10` para todos los meses de 2026.
- **Causa Raíz 3 (Alineación Dinámica por Encabezados)**:
  - En los primeros días de Septiembre solo hubo despachos de `03-00003` (Diesel X10). La tabla dinámica generó una sola columna en la posición 2. La fórmula histórica buscaba por posición fija (columna 4), encontrando celdas vacías.
  - *Solución*: Las fórmulas vivas de la matriz buscan dinámicamente mediante `MATCH("03-00001", ...)` y `MATCH("03-00003", ...)` sobre los encabezados de la fila 2 de `Pegado para buscar litros`. De este modo, sin importar cuántos combustibles se hayan vendido en el mes (1, 2 o 3), cada combustible se asigna a su solapa correspondiente sin desfasajes ni ceros.


