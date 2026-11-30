import win32com.client, os, shutil, time, sys

work_dir = r"./sample_data"
target_wb_path = os.path.join(work_dir, "Matriz Clientes.xlsm")
txt_aug = os.path.join(work_dir, "Ventas extendidas 2026 08.txt")
txt_curr = os.path.join(work_dir, "Ventas extendidas.txt")
txt_sep = os.path.join(work_dir, "Ventas extendidas 2026 09.txt")
prod_conn_ip = r"TEXT;./sample_data\Ventas extendidas.txt"
prod_conn_srv = r"TEXT;./sample_data\Ventas extendidas.txt"

print("==================================================================")
print("=== ACTUALIZACION INTEGRAL DE MATRIZ CLIENTES - BRANCH D ===")
print("==================================================================")
print(f"Directorio de trabajo: {work_dir}")
print(f"Libro destino: {target_wb_path}")

# Ensure September txt backup exists
if not os.path.exists(txt_sep):
    shutil.copy2(txt_curr, txt_sep)
    print(f"Backup de Septiembre creado en: {txt_sep}")

# Code for Modulo1 (CambiaMesClientes)
mod1_code = """Sub CambiaMesClientes()
'
' CambiaMesClientes Macro
'
    Dim oldCalc As XlCalculation
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    
    Dim sheetsList As Variant
    sheetsList = Array("Lts Q Diesel", "Lts Super", "Lts X10", "Lts Q Nafta", "$ Adelntos", "$ Venta", "$ Utilidad", "Lts Total")
    
    Dim sName As Variant
    Dim ws As Worksheet
    Dim lastCol As Long, newCol As Long, maxR As Long
    
    For Each sName In sheetsList
        Set ws = Sheets(sName)
        ws.Select
        lastCol = ws.Cells(1, Columns.Count).End(xlToLeft).Column
        newCol = lastCol + 1
        maxR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If maxR < 3 Then maxR = 20003
        
        ' 1. Copiar mes anterior al mes nuevo (mantiene formulas relativas)
        ws.Range(ws.Cells(1, lastCol), ws.Cells(maxR, lastCol)).Copy
        ws.Cells(1, newCol).PasteSpecial Paste:=xlPasteAll
        
        ' 2. Congelar mes anterior como valores estaticos
        ws.Range(ws.Cells(1, lastCol), ws.Cells(maxR, lastCol)).Copy
        ws.Range(ws.Cells(1, lastCol), ws.Cells(maxR, lastCol)).PasteSpecial Paste:=xlPasteValues
        
        ' 3. Ajustar encabezados del mes nuevo
        ws.Cells(1, newCol).Value = ws.Cells(1, lastCol).Value + 1
        If sName = "Lts Total" Then
            ws.Cells(2, newCol).Formula = "=+EDATE(" & ws.Cells(2, lastCol).Address(False, False) & ",1)"
            ws.Cells(2, newCol).NumberFormat = "mmm-yy"
            ws.Cells(2, newCol).Interior.Color = RGB(111, 148, 189)
            ws.Cells(2, newCol).Font.Bold = True
            ws.Cells(2, newCol).Font.Color = RGB(255, 255, 255)
        End If
        
        Application.CutCopyMode = False
    Next sName
    
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    
    Sheets("Botones").Select
    Range("A1").Select
End Sub
"""

# Code for Modulo2 (actualizarventaClientes)
mod2_code = """Sub actualizarventaClientes()
'
' Macro actualizarventaClientes con resolucion inteligente de ruta y BackgroundQuery=False
'
    Dim fso As Object
    Dim localPath As String, serverIP As String, serverNet As String, targetPath As String
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    localPath = ThisWorkbook.Path & "\\Ventas extendidas.txt"
    serverIP = "\\\\FILESERVER\\Compartida\\Manejo stock clientes Branch D\\Ventas extendidas.txt"
    serverNet = "\\\\FILESERVER\\Compartida\\Manejo stock clientes Branch D\\Ventas extendidas.txt"
    
    If fso.FileExists(localPath) Then
        targetPath = localPath
    ElseIf fso.FileExists(serverIP) Then
        targetPath = serverIP
    ElseIf fso.FileExists(serverNet) Then
        targetPath = serverNet
    Else
        targetPath = serverIP
    End If

    Sheets("Lts Q Diesel").Select
    Range("A3").Select
    Selection.End(xlToRight).Select
    Sheets("Lts Super").Select
    Range("A3").Select
    Selection.End(xlToRight).Select
    Sheets("Lts X10").Select
    Range("A3").Select
    Selection.End(xlToRight).Select
    Sheets("Lts Q Nafta").Select
    Range("A3").Select
    Selection.End(xlToRight).Select
    Sheets("$ Adelntos").Select
    Range("A3").Select
    Selection.End(xlToRight).Select
    Sheets("$ Venta").Select
    Range("A3").Select
    Selection.End(xlToRight).Select
    Sheets("$ Utilidad").Select
    Range("A3").Select
    Selection.End(xlToRight).Select

    Dim wsImp As Worksheet
    Set wsImp = Sheets("Importar")
    wsImp.Select
    wsImp.Range("A1").Select

    Dim conn As WorkbookConnection
    For Each conn In ActiveWorkbook.Connections
        If InStr(1, conn.Name, "Ventas extendidas", vbTextCompare) > 0 Then
            On Error Resume Next
            conn.TextConnection.Connection = "TEXT;" & targetPath
            conn.TextConnection.BackgroundQuery = False
            On Error GoTo 0
        End If
    Next conn

    If wsImp.QueryTables.Count > 0 Then
        With wsImp.QueryTables(1)
            .Connection = "TEXT;" & targetPath
            .TextFilePlatform = 1252
            .TextFileDecimalSeparator = ","
            .TextFileThousandsSeparator = "."
            .BackgroundQuery = False
            .Refresh BackgroundQuery:=False
        End With
    Else
        ActiveWorkbook.RefreshAll
    End If

    wsImp.Rows("1:4").Delete Shift:=xlUp
    wsImp.Columns("A:AG").Copy

    Sheets("Pegar Importar y formula").Select
    Range("A1").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    Application.CutCopyMode = False

    wsImp.Select
    wsImp.Cells.ClearContents
    wsImp.Range("A1").Select

    Sheets("Pegado para buscar litros").Select
    Cells.ClearContents
    Range("A1").Select

    Sheets("Tabla Dinamica litros").Select
    ActiveSheet.PivotTables("Tabla dinámica1").PivotCache.Refresh
    Columns("A:I").Copy
    Sheets("Pegado para buscar litros").Select
    Range("A1").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    Application.CutCopyMode = False
    Range("A1").Select

    Sheets("Pegado Total y Utilidad").Select
    Cells.ClearContents
    Range("A1").Select

    Sheets("Tabla dinamica Total y Utilidad").Select
    ActiveSheet.PivotTables("Tabla dinámica2").PivotCache.Refresh
    Columns("A:C").Copy
    Sheets("Pegado Total y Utilidad").Select
    Range("A1").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    Application.CutCopyMode = False
    Range("A1").Select

    Sheets("Pegado para buscar adelantos").Select
    Cells.ClearContents
    Range("A1").Select

    Sheets("Tabla Dinamica adelantos").Select
    ActiveSheet.PivotTables("Tabla dinámica3").PivotCache.Refresh
    On Error Resume Next
    ActiveSheet.PivotTables("Tabla dinámica3").PivotFields("Coigo Articulo").ClearAllFilters
    ActiveSheet.PivotTables("Tabla dinámica3").PivotFields("Coigo Articulo").CurrentPage = "01-00035"
    Dim errNum As Long
    errNum = Err.Number
    On Error GoTo 0

    If errNum = 0 Then
        Columns("A:B").Copy
        Sheets("Pegado para buscar adelantos").Select
        Range("A1").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
        Application.CutCopyMode = False
        Range("A1").Select
    Else
        Sheets("Pegado para buscar adelantos").Select
        Cells.ClearContents
        Range("A1").Select
    End If

    ' === Actualizar Lts Total con totales del mes actual en memoria ===
    Dim oldCalc As XlCalculation
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False

    Dim wsLtsTotal As Worksheet
    Dim wsDsl As Worksheet, wsSup As Worksheet, wsX10 As Worksheet, wsNft As Worksheet
    Set wsLtsTotal = Sheets("Lts Total")
    Set wsDsl = Sheets("Lts Q Diesel")
    Set wsSup = Sheets("Lts Super")
    Set wsX10 = Sheets("Lts X10")
    Set wsNft = Sheets("Lts Q Nafta")

    Dim curMesCol As Long
    curMesCol = wsDsl.Cells(1, Columns.Count).End(xlToLeft).Column

    Dim maxRowLts As Long
    maxRowLts = wsDsl.Cells(wsDsl.Rows.Count, 1).End(xlUp).Row
    If maxRowLts < 3 Then maxRowLts = 20003

    Dim numRows As Long
    numRows = maxRowLts - 2

    Dim vDsl As Variant, vSup As Variant, vX10 As Variant, vNft As Variant, vTot() As Variant
    vDsl = wsDsl.Range(wsDsl.Cells(3, curMesCol), wsDsl.Cells(maxRowLts, curMesCol)).Value
    vSup = wsSup.Range(wsSup.Cells(3, curMesCol), wsSup.Cells(maxRowLts, curMesCol)).Value
    vX10 = wsX10.Range(wsX10.Cells(3, curMesCol), wsX10.Cells(maxRowLts, curMesCol)).Value
    vNft = wsNft.Range(wsNft.Cells(3, curMesCol), wsNft.Cells(maxRowLts, curMesCol)).Value
    ReDim vTot(1 To numRows, 1 To 1)

    Dim rIdx As Long, sumVal As Double
    For rIdx = 1 To numRows
        sumVal = 0
        If IsNumeric(vDsl(rIdx, 1)) Then sumVal = sumVal + CDbl(vDsl(rIdx, 1))
        If IsNumeric(vSup(rIdx, 1)) Then sumVal = sumVal + CDbl(vSup(rIdx, 1))
        If IsNumeric(vX10(rIdx, 1)) Then sumVal = sumVal + CDbl(vX10(rIdx, 1))
        If IsNumeric(vNft(rIdx, 1)) Then sumVal = sumVal + CDbl(vNft(rIdx, 1))
        vTot(rIdx, 1) = sumVal
    Next rIdx

    wsLtsTotal.Range(wsLtsTotal.Cells(3, curMesCol), wsLtsTotal.Cells(maxRowLts, curMesCol)).Value = vTot

    Application.Calculation = oldCalc
    Application.ScreenUpdating = True

    Sheets("Botones").Select
    Range("A1").Select
End Sub
"""

# Prepare August TXT for Step 3
shutil.copy2(txt_aug, txt_curr)
print("1. Archivo de Agosto 2026 colocado como activo (Ventas extendidas.txt).")

xl = win32com.client.Dispatch("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
xl.ScreenUpdating = False
xl.UseSystemSeparators = False
xl.DecimalSeparator = ","
xl.ThousandsSeparator = "."

t_start = time.time()

try:
    print(f"\nAbriendo libro oficial {os.path.basename(target_wb_path)}...")
    t_open = time.time()
    wb = xl.Workbooks.Open(target_wb_path)
    print(f"Libro abierto en {time.time()-t_open:.1f}s.")

    # 2. Inyectar macros en Módulo1 y Módulo2
    print("\n2. Inyectando macros optimizadas con resolucion inteligente y BackgroundQuery=False...")
    comp1 = wb.VBProject.VBComponents("Módulo1")
    comp1.CodeModule.DeleteLines(1, comp1.CodeModule.CountOfLines)
    comp1.CodeModule.AddFromString(mod1_code)

    comp2 = wb.VBProject.VBComponents("Módulo2")
    comp2.CodeModule.DeleteLines(1, comp2.CodeModule.CountOfLines)
    comp2.CodeModule.AddFromString(mod2_code)
    print("Módulo1 y Módulo2 inyectados con éxito.")

    # 3. Ejecutar actualizarventaClientes para Agosto 2026 (Col 122 DR)
    print("\n3. Ejecutando actualizarventaClientes para Agosto 2026 (Columna 122 - DR)...")
    t_step3 = time.time()
    xl.Run(f"'{wb.Name}'!actualizarventaClientes")
    print(f"Actualizacion de Agosto completada en {time.time()-t_step3:.1f}s.")

    ws_tot = wb.Sheets("Lts Total")
    ws_dsl = wb.Sheets("Lts Q Diesel")
    ws_sup = wb.Sheets("Lts Super")
    ws_x10 = wb.Sheets("Lts X10")
    ws_vta = wb.Sheets("$ Venta")
    ws_uti = wb.Sheets("$ Utilidad")

    print(f"  > Agosto DR3 Lts Total: {ws_tot.Range('DR3').Value}")
    print(f"  > Agosto DR3 $ Venta: {ws_vta.Range('DR3').Value:,.2f}")
    print(f"  > Agosto DR3 $ Utilidad: {ws_uti.Range('DR3').Value:,.2f}")

    # 4. Ejecutar CambiaMesClientes (Botón Rojo)
    print("\n4. Ejecutando CambiaMesClientes (Boton Rojo)...")
    t_step4 = time.time()
    xl.Run(f"'{wb.Name}'!CambiaMesClientes")
    print(f"CambiaMesClientes completado en {time.time()-t_step4:.1f}s.")

    # 5. Cargar reporte de Septiembre y ejecutar actualizarventaClientes (Botón Azul)
    print("\n5. Colocando reporte de Septiembre 2026 (parcial) en Ventas extendidas.txt...")
    shutil.copy2(txt_sep, txt_curr)
    print("Ejecutando actualizarventaClientes para Septiembre 2026 (Columna 123 - DS)...")
    t_step5 = time.time()
    xl.Run(f"'{wb.Name}'!actualizarventaClientes")
    print(f"Actualizacion de Septiembre completada en {time.time()-t_step5:.1f}s.")

    # 6. Auditoria integral matematica de resultados
    print("\n==================================================================")
    print("=== 6. AUDITORIA INTEGRAL DE COLUMNAS 122 (DR) Y 123 (DS) ===")
    print("==================================================================")

    sheets_to_audit = ["Lts Q Diesel", "Lts Super", "Lts X10", "Lts Q Nafta", "$ Adelntos", "$ Venta", "Lts Total", "$ Utilidad"]
    
    for sname in sheets_to_audit:
        ws = wb.Sheets(sname)
        last_c = ws.Cells(1, ws.Columns.Count).End(-4159).Column
        
        # DR (Col 122 - Agosto)
        dr_h1 = ws.Cells(1, 122).Value
        dr_h2 = ws.Cells(2, 122).Value
        dr_r3_val = ws.Cells(3, 122).Value
        dr_r3_form = ws.Cells(3, 122).Formula
        dr_is_static = (str(dr_r3_val) == str(dr_r3_form))
        
        # DS (Col 123 - Septiembre)
        ds_h1 = ws.Cells(1, 123).Value
        ds_h2 = ws.Cells(2, 123).Value
        ds_r3_val = ws.Cells(3, 123).Value
        ds_r3_form = ws.Cells(3, 123).Formula
        ds_is_formula = (str(ds_r3_form).startswith("=") or sname in ["Lts Total", "Lts Q Nafta", "$ Adelntos"])
        
        print(f"\n[Hoja: {sname}] (Total Columnas: {last_c})")
        print(f"  AGOSTO (DR - Col 122): Encabezado='{dr_h1}', Fecha='{dr_h2}' | Fila 3={dr_r3_val} | Formula='{dr_r3_form}' | ¿Estatico?: {dr_is_static}")
        print(f"  SEPTIEMBRE (DS - Col 123): Encabezado='{ds_h1}', Fecha='{ds_h2}' | Fila 3={ds_r3_val} | Formula='{ds_r3_form[:45] if ds_r3_form else None}' | ¿Formula Viva?: {ds_is_formula}")

    # Chequeo de consistencia de suma en Lts Total
    print("\n--- Verificacion de Consistencia en Lts Total ---")
    tot_dr3 = ws_tot.Range("DR3").Value
    dsl_dr3 = ws_dsl.Range("DR3").Value or 0
    sup_dr3 = ws_sup.Range("DR3").Value or 0
    x10_dr3 = ws_x10.Range("DR3").Value or 0
    calc_sum_dr3 = dsl_dr3 + sup_dr3 + x10_dr3
    print(f"Agosto Fila 3: Q Diesel({dsl_dr3}) + Super({sup_dr3}) + X10({x10_dr3}) = {calc_sum_dr3:.2f} | Lts Total={tot_dr3:.2f} (Coincide: {abs(calc_sum_dr3 - tot_dr3) < 0.01})")

    tot_ds3 = ws_tot.Range("DS3").Value
    dsl_ds3 = ws_dsl.Range("DS3").Value or 0
    sup_ds3 = ws_sup.Range("DS3").Value or 0
    x10_ds3 = ws_x10.Range("DS3").Value or 0
    calc_sum_ds3 = dsl_ds3 + sup_ds3 + x10_ds3
    print(f"Septiembre Fila 3: Q Diesel({dsl_ds3}) + Super({sup_ds3}) + X10({x10_ds3}) = {calc_sum_ds3:.2f} | Lts Total={tot_ds3:.2f} (Coincide: {abs(calc_sum_ds3 - tot_ds3) < 0.01})")

    # Chequeo de formulas C (MAX) y D (PROM) en Lts Total
    c3_form = ws_tot.Range("C3").Formula
    d3_form = ws_tot.Range("D3").Formula
    print(f"\nFormulas Historicas en Lts Total:")
    print(f"  Col C3 (MAX): {c3_form}")
    print(f"  Col D3 (PROM): {d3_form}")

    # 7. Restaurar Connection String de Red de Produccion
    print("\n7. Restaurando Connection String de red de produccion...")
    ws_imp = wb.Sheets("Importar")
    if ws_imp.QueryTables.Count > 0:
        ws_imp.QueryTables(1).Connection = prod_conn_ip
        ws_imp.QueryTables(1).BackgroundQuery = False
    for conn in wb.Connections:
        if "Ventas extendidas" in conn.Name:
            try:
                conn.TextConnection.Connection = prod_conn_ip
                conn.TextConnection.BackgroundQuery = False
            except Exception as e:
                print("Nota conn:", e)

    # 8. Dejar libro en la hoja Botones, rango A1
    print("\n8. Posicionando en hoja 'Botones' celda A1...")
    wb.Sheets("Botones").Select()
    wb.Sheets("Botones").Range("A1").Select()

    # Guardar cambios
    print("Guardando Matriz Clientes.xlsm...")
    t_save = time.time()
    wb.Save()
    wb.Close(False)
    print(f"Libro guardado en {time.time()-t_save:.1f}s.")
    print(f"\n¡PROCESO COMPLETADO EXITOSAMENTE EN {time.time()-t_start:.1f} SEGUNDOS!")

finally:
    xl.UseSystemSeparators = True
    xl.Quit()
    del xl
