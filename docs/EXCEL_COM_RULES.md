---
trigger: always_on
---

# Reglas Críticas para Automatización y Macros de Matriz Clientes

1. **Compatibilidad con Versiones de Excel y Parseo Numérico (Excel 2010 Compatible)**:
   - **PROHIBICIÓN ESTRICTA DE `NUMBERVALUE`**: NUNCA usar `NUMBERVALUE()` en libros destinados a servidores o terminales con **Microsoft Excel 2010**. Esta función fue introducida en Excel 2013; en Excel 2010 devuelve `#¿NOMBRE?`, lo cual contamina las tablas dinámicas y convierte todos los resultados a `0` mediante los `SIERROR`.
   - **Formato Nativo Compatible**: Usar fórmulas aritméticas nativas (`+U2`, `-U2`, o `IF(OR(AK2="NC",AK2="NE"),-U2,+U2)`) que operan nativamente con el separador decimal regional (coma) de Argentina en cualquier versión de Excel (2003, 2007, 2010, 2013, 2016, 2019, 365).
   - NUNCA usar `N(col)` sobre texto con formato numérico argentino, ya que `N()` devuelve `0`.

2. **Especificidad por Estación, Catálogo de Combustibles y Resiliencia en Tablas Dinámicas**:
   - **Mapeo Específico por Estación**: NUNCA asumir que la distribución de combustibles o códigos de artículos es idéntica entre distintas estaciones.
     - *Ejemplo Crítico*: En Branch B `03-00003` correspondía a Quantum Nafta, mientras que en **Branch E** `03-00003` es **EURO DIESEL X10** (el producto principal con más de 140.000 lts/mes).
     - Antes de mapear o reconstruir datos, es OBLIGATORIO auditar los archivos TXT de ventas y el backup histórico de la estación en cuestión para verificar qué combustible corresponde a cada solapa (`Lts Q Diesel`, `Lts Super`, `Lts X10`, `Lts Q Nafta`).
   - **Búsqueda Dinámica por Encabezado (`COINCIDIR` / `MATCH`)**:
     - NUNCA usar índices de columna fijos en las fórmulas (`VLOOKUP(..., 2)`, `VLOOKUP(..., 3)`) si la tabla dinámica de origen puede reducir o alterar sus columnas cuando a principios de mes solo se vende 1 o 2 tipos de combustible.
     - Usar obligatoriamente búsqueda dinámica por código con `MATCH` sobre los encabezados de fila 2 de `Pegado para buscar litros` (ej. `MATCH("03-00003", 'Pegado para buscar litros'!$B$2:$G$2, 0)`), garantizando que cada combustible vaya siempre a su solapa sin desfasajes ni ceros.
   - En `PivotFields("Cliente")`: Fijar `ShowAllItems = False` y `PivotCache.MissingItemsLimit = 2` (`xlMissingItemsNone`) en todas las tablas dinámicas para evitar que se muestren clientes inactivos o retenidos de meses anteriores.

3. **Congelamiento Confiable de Históricos vía COM / VBA**:
   - En scripts de automatización COM o macros VBA, NUNCA usar `rng.Value = rng.Value` inmediatamente tras asignar fórmulas masivas de 20.000 filas (Excel COM lee antes de terminar el recálculo asincrónico y graba ceros).
   - Utilizar siempre:
     1. `excel.CalculateFull()` y `excel.CalculateUntilAsyncQueriesDone()`.
     2. El pegado especial nativo `xlPasteValues` (`rng.Copy()`, `rng.PasteSpecial(Paste=-4163)`), seguido de `excel.CutCopyMode = False`.

4. **Pipeline Secuencial de Meses Históricos vs Mes Activo**:
   - **Meses Históricos Cerrados (ej. Junio, Julio)**: Se procesan con su TXT correspondiente, se calculan y se congelan como **valores estáticos**.
   - **Mes Activo / En Curso (ej. Agosto)**: Se procesa con el TXT activo y se mantiene con **fórmulas vivas** conectadas a las hojas `Pegado`.
   - **Métricas Históricas**:
     - Columna C (Máximo Histórico): Conservar obligatoriamente `=LARGE(E3:IA3, 2)`.
     - Columna D (Promedio Histórico): Conservar obligatoriamente `=IF(C3>0, AVERAGEIF(E3:IA3, ">0"), 0)`.
   - **Ruta de Red del Servidor**: Siempre restaurar el Connection String al servidor de producción:
     `TEXT;./sample_data\Ventas extendidas.txt`.

5. **Auditoría End-to-End Obligatoria en la Capa de Presentación (Frontend / Pestañas de Usuario)**:
   - NUNCA considerar finalizado un arreglo validando solo las hojas motor de backend (`Matriz Clientes` o `Clientes Armado`).
   - Las 12 pestañas visuales de cara al usuario (`Cuidar`, `Margen`, `Recuperar M`, `Recuperar P`, `Recuperar`, `Cobrar`, `Abogado`, `Lista Ok`, `Lista NO`, `Habilita ok`, `Habilita NO`, `Adelantos`) son **estáticas** (generadas por la macro `ActualizaCLientes` que pega valores y ordena).
   - Para refrescarlas, es OBLIGATORIO abrir conjuntamente `Matriz Clientes.xlsm`, `Libro2.xlsx`, `Libro3.xlsx` y `Clientes.xlsm`, y ejecutar la macro `ActualizaCLientes`.
   - La auditoría final DEBE validar el Top 5 de cada una de las 12 pestañas visuales para asegurar que los clientes líderes coincidan con los del reporte de ventas real (ej. descartar que clientes sin ventas queden arriba por fotos estáticas viejas).
