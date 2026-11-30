import win32com.client as win32
import os
import shutil
import time

def process_file_into_matrix(excel, wb, txt_path):
    fname = os.path.basename(txt_path)
    print(f"\n--- Processing {fname} ---", flush=True)
    base_dir = r'./sample_data'
    target_txt = os.path.join(base_dir, 'Ventas extendidas.txt')
    shutil.copy2(txt_path, target_txt)

    conn = wb.Connections('Ventas extendidas')
    conn.TextConnection.Connection = f"TEXT;{target_txt}"

    # 1. Clear Pegar Importar y formula
    ws_peg_imp = wb.Sheets('Pegar Importar y formula')
    ws_peg_imp.Cells.ClearContents()

    # 2. Refresh Importar
    wb.Sheets("Importar").Select()
    wb.RefreshAll()
    excel.CalculateUntilAsyncQueriesDone()
    time.sleep(1)

    ws_imp = wb.Sheets("Importar")
    ws_imp.Rows("1:4").Delete()
    imp_last_r = ws_imp.Cells(ws_imp.Rows.Count, 1).End(-4162).Row
    print(f"  Importar data rows: {imp_last_r}", flush=True)

    # 3. Copy A:AG to Pegar Importar y formula
    ws_imp.Range(ws_imp.Cells(1, 1), ws_imp.Cells(imp_last_r, 33)).Copy()
    ws_peg_imp.Range("A1").PasteSpecial(Paste=-4163) # xlPasteValues
    excel.CutCopyMode = False

    # 4. Headers and formulas in Pegar Importar y formula
    headers = [
        "Mes/Año", "Fecha", "Comprobante", "Forma de Pago", "Letra", "Sucursal", "Cierre Z", "NºComprobante",
        "Operador", "Planilla", "Lugar", "Vendedor", "Cliente", "Tipo Iva", "Actividad", "Rubro", "Sector",
        "Coigo Articulo", "Detalle Articulo", "Capacidad", "Unidad de Medida", "Cantidad Vendida", "Total",
        "% Descuento", "$ Descuento", "Costo", "Neto Gravado", "IVA", "Imp.Int", "Exento", "Precio Unitario",
        "$ Utilidad", "CCO Neto", "Lista De Precio"
    ]
    for idx, h_text in enumerate(headers):
        ws_peg_imp.Cells(1, 35 + idx).Value = h_text

    max_calc_r = max(imp_last_r + 10, 5000)
    formulas = {
        35: '=IF(ISBLANK(A2),"",+(VALUE(CONCATENATE(MONTH(A2),"/",YEAR(A2)))))',
        36: '=IF(ISBLANK(A2),"",+A2)',
        37: '=IF(ISBLANK(A2),"",+B2)',
        38: '=IF(ISBLANK(A2),"",+C2)',
        39: '=IF(ISBLANK(A2),"",+D2)',
        40: '=IF(ISBLANK(A2),"",E2)',
        41: '=IF(ISBLANK(A2),"",F2)',
        42: '=IF(ISBLANK(A2),"",G2)',
        43: '=IF(ISBLANK(A2),"",H2)',
        44: '=IF(ISBLANK(A2),"",I2)',
        45: '=IF(ISBLANK(A2),"",J2)',
        46: '=IF(ISBLANK(A2),"",K2)',
        47: '=IF(OR(ISBLANK(A2),ISBLANK(L2),L2=0),"",IF(ISERROR(FIND("-",+L2,1)),"",VALUE(LEFT(L2,FIND("-",+L2,1)-1))))',
        48: '=IF(ISBLANK(A2),"",M2)',
        49: '=IF(ISBLANK(A2),"",N2)',
        50: '=IF(ISBLANK(A2),"",O2)',
        51: '=IF(ISBLANK(A2),"",P2)',
        52: '=IF(ISBLANK(A2),"",IF(AND(B2="ND",R2=""),"01-00037",IF(AND(Q2="00-00000",L2="2110-FUEL SUPPLIER CORP "),"01-00036",(IF(AK2="AN","01-00035",+Q2)))))',
        53: '=IF(ISBLANK(A2),"",IF(AND(B2="ND",R2=""),"CHEQUE RECHAZADO",IF(AND(Q2="00-00000",L2="2110-FUEL SUPPLIER CORP "),"COMISION AXION CARD",(IF(AK2="AN","ADELANTO CLIENTES",+R2)))))',
        54: '=IF(ISBLANK(A2),"",S2)',
        55: '=IF(ISBLANK(A2),"",T2)',
        56: '=IF(ISBLANK(A2),"",IF(OR(AK2="NC",AK2="NE"),-NUMBERVALUE(U2,",","."),NUMBERVALUE(U2,",",".")))',
        57: '=IF(ISBLANK(A2),"",IF(OR(AK2="NC",AK2="NE"),-NUMBERVALUE(V2,",","."),NUMBERVALUE(V2,",",".")))',
        58: '=IF(ISBLANK(A2),"",W2)',
        59: '=IF(ISBLANK(A2),"",X2)',
        60: '=IF(ISBLANK(A2),"",IF(OR(AK2="NC",AK2="NE"),-NUMBERVALUE(Y2,",","."),NUMBERVALUE(Y2,",",".")))',
        61: '=IF(ISBLANK(A2),"",Z2)',
        62: '=IF(ISBLANK(A2),"",AA2)',
        63: '=IF(ISBLANK(A2),"",IF(OR(AK2="NC",AK2="NE"),-NUMBERVALUE(AB2,",","."),NUMBERVALUE(AB2,",",".")))',
        64: '=IF(ISBLANK(A2),"",AC2)',
        65: '=IF(ISBLANK(A2),"",AD2)',
        66: '=IF(ISBLANK(A2),"",IF(AND(B2="ND",R2=""),0,IF(OR(AK2="NC",AK2="NE"),BE2*0.15,IF(B2="AN",0,(+BE2-BH2*1.21-BK2)))))',
        67: '=IF(ISBLANK(A2),"",AF2)',
        68: '=IF(ISBLANK(A2),"",AG2)'
    }

    for c_idx, formula_str in formulas.items():
        ws_peg_imp.Range(ws_peg_imp.Cells(2, c_idx), ws_peg_imp.Cells(max_calc_r, c_idx)).Formula = formula_str

    excel.CalculateFull()
    excel.CalculateUntilAsyncQueriesDone()

    # 5. Refresh Pivot Tables
    ws_pt1 = wb.Sheets('Tabla Dinamica litros')
    ws_pt1.PivotTables('Tabla dinámica1').PivotCache().Refresh()

    ws_pt3 = wb.Sheets('Tabla dinamica Total y Utilidad')
    ws_pt3.PivotTables('Tabla dinámica3').PivotCache().Refresh()

    ws_pt2 = wb.Sheets('Tabla Dinamica adelantos')
    ws_pt2.PivotTables('Tabla dinámica2').PivotCache().Refresh()

    # 6. Copy to Pegado sheets
    ws_peg_lit = wb.Sheets('Pegado para buscar litros')
    ws_peg_lit.Cells.ClearContents()
    ws_pt1.Range("A1:H3000").Copy()
    ws_peg_lit.Range("A1").PasteSpecial(Paste=-4163)

    ws_peg_tot = wb.Sheets('Pegado Total y Utilidad')
    ws_peg_tot.Cells.ClearContents()
    ws_pt3.Range("A1:C3000").Copy()
    ws_peg_tot.Range("A1").PasteSpecial(Paste=-4163)

    ws_peg_ade = wb.Sheets('Pegado para buscar adelantos')
    ws_peg_ade.Cells.ClearContents()
    try:
        ws_pt2.PivotFields("Coigo Articulo").CurrentPage = "01-00035"
        ws_pt2.Range("A1:B3000").Copy()
        ws_peg_ade.Range("A1").PasteSpecial(Paste=-4163)
    except:
        pass

    excel.CutCopyMode = False
    excel.CalculateFull()
    print("  Pegados updated successfully.", flush=True)

def main():
    print("=== EXECUTING AUGUST 26 REAL UPDATE ===", flush=True)
    base_dir = r'./sample_data'
    audit_dir = os.path.join(base_dir, 'AUDITORIA FINAL')
    matriz_path = os.path.join(base_dir, 'Matriz Clientes.xlsm')
    clientes_path = os.path.join(base_dir, 'Clientes.xlsm')

    aug_26_txt = os.path.join(audit_dir, 'Ventas extendidas.txt')
    aug_backup_txt = os.path.join(base_dir, 'Ventas extendidas 2026 08 26.txt')
    shutil.copy2(aug_26_txt, aug_backup_txt)

    excel = win32.Dispatch('Excel.Application')
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False

    wb_mat = excel.Workbooks.Open(matriz_path, UpdateLinks=0)

    fuel_sheets = ['Lts Q Diesel', 'Lts Super', 'Lts X10', 'Lts Q Nafta', '$ Adelntos', '$ Venta', '$ Utilidad']
    all_sheets = ['Lts Q Diesel', 'Lts Super', 'Lts X10', 'Lts Q Nafta', 'Lts Total', '$ Adelntos', '$ Venta', '$ Utilidad']
    last_r = 20003

    formulas_col = {
        'Lts Q Diesel': "=IFERROR(IF(+VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,1)=RC1,VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,2),0),0)",
        'Lts Super': "=IFERROR(IF(+VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,1)=RC1,VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,3),0),0)",
        'Lts X10': "=IFERROR(IF(+VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,1)=RC1,VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,4),0),0)+(IFERROR(IF(+VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,1)=RC1,VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,6),0),0))+(IFERROR(IF(+VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,1)=RC1,VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,7),0),0))",
        'Lts Q Nafta': "=IFERROR(IF(+VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,1)=RC1,VLOOKUP(RC1,'Pegado para buscar litros'!R2C1:R3000C7,5),0),0)",
        'Lts Total': "=+IF(ISNUMBER('Lts Q Diesel'!RC),'Lts Q Diesel'!RC,0)+IF(ISNUMBER('Lts Super'!RC),'Lts Super'!RC,0)+IF(ISNUMBER('Lts X10'!RC),'Lts X10'!RC,0)+IF(ISNUMBER('Lts Q Nafta'!RC),'Lts Q Nafta'!RC,0)",
        '$ Adelntos': "=IFERROR(IF(+VLOOKUP(RC1,'Pegado para buscar adelantos'!R3C1:R3000C2,1)=RC1,VLOOKUP(RC1,'Pegado para buscar adelantos'!R3C1:R3000C2,2),0),0)",
        '$ Venta': "=IFERROR(IF(+VLOOKUP(RC1,'Pegado Total y Utilidad'!R1C1:R3000C3,1)=RC1,VLOOKUP(RC1,'Pegado Total y Utilidad'!R1C1:R3000C3,2),0),0)",
        '$ Utilidad': "=IFERROR(IF(+VLOOKUP(RC1,'Pegado Total y Utilidad'!R1C1:R3000C3,1)=RC1,VLOOKUP(RC1,'Pegado Total y Utilidad'!R1C1:R3000C3,3),0),0)"
    }

    # Process August 26 into Matriz Clientes
    process_file_into_matrix(excel, wb_mat, aug_26_txt)

    for s in fuel_sheets:
        ws = wb_mat.Sheets(s)
        ws.Range(ws.Cells(3, 122), ws.Cells(last_r, 122)).FormulaR1C1 = formulas_col[s]

    ws_tot = wb_mat.Sheets('Lts Total')
    ws_tot.Range(ws_tot.Cells(3, 122), ws_tot.Cells(last_r, 122)).FormulaR1C1 = formulas_col['Lts Total']

    excel.CalculateFull()
    excel.CalculateUntilAsyncQueriesDone()
    print("August 2026 updated with 01/08 - 26/08 sales data (live formulas).", flush=True)

    # Recalculate MAX & PROM
    print("Recalculating MAX and PROM across all sheets...", flush=True)
    for s in all_sheets:
        ws = wb_mat.Sheets(s)
        ws.Range(ws.Cells(3, 3), ws.Cells(last_r, 3)).Formula = '=LARGE(E3:IA3,2)'
        ws.Range(ws.Cells(3, 4), ws.Cells(last_r, 4)).Formula = '=IF(C3>0,AVERAGEIF(E3:IA3,">0"),0)'
    excel.CalculateFull()

    # Restore server connection string
    conn = wb_mat.Connections('Ventas extendidas')
    conn.TextConnection.Connection = r'TEXT;./sample_data\Ventas extendidas.txt'

    print("Saving Matriz Clientes.xlsm...", flush=True)
    wb_mat.Save()
    wb_mat.Close(False)

    # Refresh Clientes.xlsm
    print("Refreshing Clientes.xlsm...", flush=True)
    wb_cli = excel.Workbooks.Open(clientes_path, UpdateLinks=0)
    excel.CalculateFull()
    wb_cli.Save()
    wb_cli.Close(False)

    excel.Quit()
    print("=== AUGUST 26 UPDATE AND SYNC COMPLETED SUCCESSFULLY ===", flush=True)

if __name__ == '__main__':
    main()
