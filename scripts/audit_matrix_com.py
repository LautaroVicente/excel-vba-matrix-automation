import win32com.client as win32
import os
import json

def run_comparison():
    base_dir = r'./sample_data'
    matriz_path = os.path.join(base_dir, 'Matriz Clientes.xlsm')
    clientes_path = os.path.join(base_dir, 'Clientes.xlsm')
    snap_path = os.path.join(base_dir, 'snapshot_18_ago.json')

    with open(snap_path, 'r', encoding='utf-8') as f:
        snap_18 = json.load(f)

    excel = win32.Dispatch('Excel.Application')
    excel.Visible = False
    excel.DisplayAlerts = False

    wb_mat = excel.Workbooks.Open(matriz_path, UpdateLinks=0)

    test_clients = [4990, 12537, 12698, 6832, 12550, 12547, 10171, 10173, 3200, 119, 12278, 10904, 9238, 12592, 10243, 4142, 12712, 10421, 12607, 1, 3]

    print("=========================================================================================================================")
    print("AUDITORIA COMPARATIVA 1: INVARIANZA DE MESES HISTÓRICOS (JUNIO Y JULIO 2026)")
    print("=========================================================================================================================")
    ws_tot = wb_mat.Sheets('Lts Total')
    codes = ws_tot.Range("A3:A20003").Value
    names = ws_tot.Range("B3:B20003").Value
    jun_col = ws_tot.Range("DP3:DP20003").Value # 120
    jul_col = ws_tot.Range("DQ3:DQ20003").Value # 121
    ago_col = ws_tot.Range("DR3:DR20003").Value # 122

    ws_vta = wb_mat.Sheets('$ Venta')
    jul_vta = ws_vta.Range("DQ3:DQ20003").Value
    ago_vta = ws_vta.Range("DR3:DR20003").Value

    ws_uti = wb_mat.Sheets('$ Utilidad')
    jul_uti = ws_uti.Range("DQ3:DQ20003").Value
    ago_uti = ws_uti.Range("DR3:DR20003").Value

    print(f"{'Cod':<6} | {'Cliente':<30} | {'Julio (18/08)':<14} | {'Julio (26/08)':<14} | {'Diff Julio':<11} | {'Estado Histórico'}")
    print("-" * 105)

    all_jul_ok = True
    for i, c_tuple in enumerate(codes):
        try:
            c_num = int(c_tuple[0])
        except:
            continue
        if c_num in test_clients:
            name = str(names[i][0] or "SIN NOMBRE")
            jul_old = snap_18['Lts Total'][str(c_num)]['jul']
            jul_new = float(jul_col[i][0] or 0.0)
            diff = jul_new - jul_old
            if abs(diff) > 0.001:
                all_jul_ok = False
            status = "INTACTO (OK)" if abs(diff) < 0.001 else "ALTERADO (ERROR)"
            print(f"{c_num:<6} | {name[:30]:<30} | {jul_old:>14,.2f} | {jul_new:>14,.2f} | {diff:>11,.2f} | {status}")

    print("\n=========================================================================================================================")
    print("AUDITORIA COMPARATIVA 2: EVOLUCIÓN DEL MES ACTIVO (AGOSTO 18 vs AGOSTO 26)")
    print("=========================================================================================================================")
    print(f"{'Cod':<6} | {'Cliente':<28} | {'Lts Ago 18':<11} | {'Lts Ago 26':<11} | {'Inc Lts':<10} | {'$ Vta Ago 26':<16} | {'$ Uti Ago 26':<14}")
    print("-" * 115)

    for i, c_tuple in enumerate(codes):
        try:
            c_num = int(c_tuple[0])
        except:
            continue
        if c_num in test_clients:
            name = str(names[i][0] or "SIN NOMBRE")
            ago_18 = snap_18['Lts Total'][str(c_num)]['ago_18']
            ago_26 = float(ago_col[i][0] or 0.0)
            inc_lts = ago_26 - ago_18
            v_26 = float(ago_vta[i][0] or 0.0)
            u_26 = float(ago_uti[i][0] or 0.0)
            print(f"{c_num:<6} | {name[:28]:<28} | {ago_18:>11,.2f} | {ago_26:>11,.2f} | {inc_lts:>+10,.2f} | ${v_26:>15,.2f} | ${u_26:>13,.2f}")

    wb_mat.Close(False)

    print("\n=========================================================================================================================")
    print("AUDITORIA COMPARATIVA 3: CLIENTES.XLSM (CLIENTES ARMADO ACTUALIZADO)")
    print("=========================================================================================================================")
    wb_cli = excel.Workbooks.Open(clientes_path, UpdateLinks=0)
    ws_cli = wb_cli.Sheets('Clientes Armado')

    codes_cli = ws_cli.Range("A2:A20001").Value
    names_cli = ws_cli.Range("B2:B20001").Value
    lts_jul_cli = ws_cli.Range("I2:I20001").Value # Col 9 = Litros 7-2026
    lts_ago_cli = ws_cli.Range("J2:J20001").Value # Col 10 = Litros 8-2026
    vta_dia_cli = ws_cli.Range("S2:S20001").Value # Col 19 = Ventas por $ Dia
    saldo_cli = ws_cli.Range("W2:W20001").Value # Col 23 = Saldo $
    dias_cli = ws_cli.Range("AB2:AB20001").Value # Col 28 = Dias deuda

    print(f"{'Cod':<6} | {'Cliente':<30} | {'Lts Jul':<10} | {'Lts Ago 26':<11} | {'Saldo $':<16} | {'Vta/Dia $':<14} | {'Dias Deuda':<10}")
    print("-" * 115)

    for i, c_tuple in enumerate(codes_cli):
        try:
            c_num = int(c_tuple[0])
        except:
            continue
        if c_num in test_clients:
            name = str(names_cli[i][0] or "SIN NOMBRE")
            j_l = float(lts_jul_cli[i][0] or 0.0)
            a_l = float(lts_ago_cli[i][0] or 0.0)
            s_val = float(saldo_cli[i][0] or 0.0)
            vd_val = float(vta_dia_cli[i][0] or 0.0)
            dd_val = float(dias_cli[i][0] or 0.0)
            print(f"{c_num:<6} | {name[:30]:<30} | {j_l:>10,.2f} | {a_l:>11,.2f} | ${s_val:>15,.2f} | ${vd_val:>13,.2f} | {dd_val:>10.2f}")

    wb_cli.Close(False)
    excel.Quit()

if __name__ == '__main__':
    run_comparison()
