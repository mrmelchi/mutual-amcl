import openpyxl
import json
import os
import sys
import csv
import argparse
import datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

MONTH_NAMES_ES = {1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio",
                  7: "Julio", 8: "Agosto", 9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"}

class Ratio:
    """
    Clase para administrar los indicadores financieros y calcular las tasas implícitas (TNA).
    """
    def __init__(self, nombre, numerador, denominador):
        self.nombre = nombre
        self.numerador = [str(x).strip() for x in numerador]
        self.denominador = [str(x).strip() for x in denominador]

    def calculate_tna(self, sprom_dict, result_dict, dias_mes):
        num_val = sum(result_dict.get(acc, 0.0) for acc in self.numerador)
        den_val = sum(sprom_dict.get(acc, 0.0) for acc in self.denominador)
        if den_val == 0.0:
            return "SD"
        try:
            ratio_val = num_val / den_val
            # TNA anualizada: ((1 + Resultados/Saldo_Promedio) ^ (30/Dias_Mes) - 1) * (365/30).
            # Sin negar el resultado: en Aplicaciones el numerador (renta, cuentas "51") es
            # positivo y debe dar TNA positiva; en Orígenes el numerador (costo, cuentas "52")
            # ya viene negativo y debe dar TNA negativa. Negar aquí invertía ambos signos.
            tna_val = ((1.0 + ratio_val) ** (30.0 / dias_mes) - 1.0) * (365.0 / 30.0)
            return tna_val
        except Exception:
            return "SD"

    def get_cuentas(self):
        return set(self.numerador + self.denominador)

class IntegrityGuard:
    """
    Gestor de integridad encargado de validar el catálogo de cuentas activas contra
    las cuentas parametrizadas en Ratios y Rubros internos.
    """
    @staticmethod
    def audit_integrity(wb, ratios, rubros_cuentas, report_col=4):
        print("[INTEGRITY AUDIT] Iniciando auditoría del plan de cuentas...")
        
        # 1. Agrupar todas las cuentas parametrizadas
        mapped_prefixes = set()
        for r in ratios:
            mapped_prefixes.update(r.get_cuentas())
        mapped_prefixes.update(rubros_cuentas)
        
        # 2. Recolectar cuentas con saldo/movimientos activos en el mes de informe
        active_accounts = set()
        
        # Hojas de resultados y patrimonio (Saldos a fin de mes/movimientos)
        for sname in ["Patri. Sin Ajuste", "Patri Ajustado", "Result Sin Ajuste", "Result Ajustados"]:
            if sname in wb.sheetnames:
                sheet = wb[sname]
                for r in range(2, sheet.max_row + 1):
                    code = str(sheet.cell(row=r, column=1).value or "").strip()
                    val = sheet.cell(row=r, column=report_col).value
                    if code and val is not None and float(val) != 0.0:
                        active_accounts.add(code)
                        
        # Hoja de Saldos Promedio Patrimoniales
        sprom_sheet_name = None
        for name in wb.sheetnames:
            if name.startswith("SPromPat"):
                sprom_sheet_name = name
                break
        if sprom_sheet_name:
            sheet = wb[sprom_sheet_name]
            for r in range(2, sheet.max_row + 1):
                code = str(sheet.cell(row=r, column=4).value or "").strip() # Col D (Nro Cuenta)
                val = sheet.cell(row=r, column=37).value # Col AK (Saldo promedio)
                if code and val is not None and float(val) != 0.0:
                    active_accounts.add(code)
                    
        # 3. Identificar nodos hoja (leaf accounts) en el plan de cuentas activo
        all_codes = sorted(list(active_accounts))
        leaf_accounts = set()
        for i, code in enumerate(all_codes):
            is_leaf = True
            # Si el siguiente código en el orden alfabético empieza con este código y es más largo, este código no es hoja.
            if i + 1 < len(all_codes) and all_codes[i+1].startswith(code) and all_codes[i+1] != code:
                is_leaf = False
            if is_leaf:
                leaf_accounts.add(code)
                
        # 4. Encontrar cuentas huérfanas utilizando operaciones de conjuntos (sets) y prefijos
        orphan_accounts = set()
        for code in leaf_accounts:
            if not code or code in ["None", ""]:
                continue
            has_prefix = False
            for prefix in mapped_prefixes:
                if code.startswith(prefix):
                    has_prefix = True
                    break
            if not has_prefix:
                orphan_accounts.add(code)
                
        if orphan_accounts:
            print(f"\nCRITICAL ALERT: Se han detectado {len(orphan_accounts)} cuentas huérfanas activas no parametrizadas:")
            for orphan in sorted(list(orphan_accounts)):
                print(f"  - Cuenta Huérfana: {orphan}")
            print("\nEl reporte se interrumpirá para evitar inconsistencias en el cálculo de ratios.\n")
            raise ValueError(f"IntegrityGuard Error: Detected {len(orphan_accounts)} unmapped active accounts: {sorted(list(orphan_accounts))}")
            
        print(f"[INTEGRITY AUDIT] Éxito: 100% de las cuentas activas ({len(leaf_accounts)} de nivel hoja) están parametrizadas.")
        return sorted(leaf_accounts)

def run_profitability_calculations(excel_path, dias_mes=30, compute_quarterly=True):
    print(f"Loading workbook: {excel_path}")
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    
    # 1. Cargar parametrización de Ratios y Cuentas desde mapping_config.json
    config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "mapping_config.json")
    if not os.path.exists(config_path):
        config_path = "mapping_config.json"
    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)
        
    ratio_objects = [Ratio(r["name"], r["numerador"], r["denominador"]) for r in config["ratios"]]
    
    detailed_subaccts = config["detailed_subaccts"]
    detailed_subaccts_ex_tax = [c for c in detailed_subaccts if c != "5210202304"]
    r5_accts = config["r5_accts"]
    r6_accts = config["r6_accts"]
    r7_accts = config["r7_accts"]
    r13_accts = config["r13_accts"]
    r2_accts = config["r2_accts"]
    
    rubros_cuentas = set(detailed_subaccts + r5_accts + r6_accts + r7_accts + r13_accts + r2_accts + config["manual_rubros_cuentas"])

    # 2. Correr Auditoría de Integridad Contable
    leaf_accounts = IntegrityGuard.audit_integrity(wb, ratio_objects, rubros_cuentas, report_col=4)

    # 3. Dynamic sheet name resolution
    sprom_sheet_name = None
    for name in wb.sheetnames:
        if name.startswith("SPromPat"):
            sprom_sheet_name = name
            break
    if not sprom_sheet_name:
        raise ValueError("No se encontró la pestaña de saldos promedios (SPromPat...) en el archivo Excel.")

    sprom_sheet = wb[sprom_sheet_name]
    patri_sa_sheet = wb["Patri. Sin Ajuste"]
    patri_aj_sheet = wb["Patri Ajustado"]
    result_sa_sheet = wb["Result Sin Ajuste"]
    result_aj_sheet = wb["Result Ajustados"]

    # Año del mes de informe (columna D de Patri Ajustado), usado para ubicar sin ambigüedad
    # la fila "RESULTADOS ACUMULADOS <año>" en Result Ajustados (la hoja suele traer arrastrada
    # una fila homónima de un año anterior, ya vacía, que no debe confundirse con la vigente).
    _header_val_d = patri_aj_sheet.cell(row=1, column=4).value
    report_year = _header_val_d.year if isinstance(_header_val_d, (datetime.date, datetime.datetime)) else None

    # Diccionario código -> descripción de cuenta (columnas A/B de Patri Ajustado y Result
    # Ajustados), usado por el editor visual de mapping_config.json (mapping_editor.html)
    # para mostrar nombres legibles en vez de códigos contables pelados.
    account_descriptions = {}
    for sheet in (patri_aj_sheet, result_aj_sheet):
        for r in range(2, sheet.max_row + 1):
            code = sheet.cell(row=r, column=1).value
            desc = sheet.cell(row=r, column=2).value
            if code and desc:
                account_descriptions[str(code).strip()] = str(desc).strip()

    # 4. Load Saldos Promedios
    sprom = {}
    for r in range(2, sprom_sheet.max_row + 1):
        code = sprom_sheet.cell(row=r, column=4).value # Col D (Nro Cuenta)
        code_alt = sprom_sheet.cell(row=r, column=2).value # Col B (Cuenta)
        val = sprom_sheet.cell(row=r, column=37).value # Col AK (Saldopromedio)
        val_float = float(val or 0.0)
        if code:
            sprom[str(code).strip()] = val_float
        if code_alt:
            sprom[str(code_alt).strip()] = val_float
            
    # 5. Load Patri Sin Ajuste (Saldos fin de mes nominal, sin el revalúo por inflación que sí
    # trae "Patri Ajustado"). Se carga también la columna del mes anterior (C) para poder medir
    # la variación nominal real de partidas no monetarias (Bienes de Uso, Inversiones a Largo
    # Plazo, Activos Intangibles) sin el efecto de ajuste por inflación, que no es un movimiento
    # de caja: su contrapartida es directamente un incremento del Patrimonio Neto, no un egreso.
    patri_sa = {}
    patri_sa_prev = {}
    for r in range(2, patri_sa_sheet.max_row + 1):
        code = patri_sa_sheet.cell(row=r, column=1).value # Col A
        val_c = patri_sa_sheet.cell(row=r, column=3).value # Col C (mes anterior)
        val_d = patri_sa_sheet.cell(row=r, column=4).value # Col D (mes actual)
        if code:
            code_str = str(code).strip()
            patri_sa[code_str] = float(val_d or 0.0)
            patri_sa_prev[code_str] = float(val_c or 0.0)

    # 6. Load Patri Ajustado (Saldos fin de mes ajustados)
    patri_aj = {}
    patri_aj_prev = {}
    for r in range(2, patri_aj_sheet.max_row + 1):
        code = patri_aj_sheet.cell(row=r, column=1).value # Col A
        val_c = patri_aj_sheet.cell(row=r, column=3).value # Col C (Mayo 2026)
        val_d = patri_aj_sheet.cell(row=r, column=4).value # Col D (Junio 2026)
        if code:
            code_str = str(code).strip()
            patri_aj[code_str] = float(val_d or 0.0)
            patri_aj_prev[code_str] = float(val_c or 0.0)
            
    # 7. Load Result Sin Ajuste (Ingresos / Egresos nominal)
    result_sa = {}
    for r in range(2, result_sa_sheet.max_row + 1):
        code = result_sa_sheet.cell(row=r, column=1).value # Col A
        val = result_sa_sheet.cell(row=r, column=4).value # Col D (Junio 2026)
        val_float = float(val or 0.0)
        if code:
            result_sa[str(code).strip()] = val_float

    # 8. Load Result Ajustados (Ingresos / Egresos ajustados)
    result_aj = {}
    result_aj_prev = {}
    for r in range(2, result_aj_sheet.max_row + 1):
        code = result_aj_sheet.cell(row=r, column=1).value # Col A
        desc = result_aj_sheet.cell(row=r, column=2).value # Col B
        val_c = result_aj_sheet.cell(row=r, column=3).value # Col C
        val_d = result_aj_sheet.cell(row=r, column=4).value # Col D
        code_str = str(code).strip() if code else None
        if code_str:
            result_aj[code_str] = float(val_d or 0.0)
            result_aj_prev[code_str] = float(val_c or 0.0)
        elif desc and str(desc).strip().upper() == f"RESULTADOS ACUMULADOS {report_year}":
            result_aj["RESULTADOS_ACUMULADOS"] = float(val_d or 0.0)
            result_aj_prev["RESULTADOS_ACUMULADOS"] = float(val_c or 0.0)

    resultados_acumulados = result_aj.get("RESULTADOS_ACUMULADOS", 0.0)

    # 8b. Load SpromRes (Saldos Promedios de Resultados)
    sprom_res = {}
    sprom_res_sheet_name = None
    for name in wb.sheetnames:
        if name.startswith("SpromRes"):
            sprom_res_sheet_name = name
            break
    if sprom_res_sheet_name:
        sprom_res_sheet = wb[sprom_res_sheet_name]
        for r in range(2, sprom_res_sheet.max_row + 1):
            code = sprom_res_sheet.cell(row=r, column=4).value # Col D
            val = sprom_res_sheet.cell(row=r, column=37).value # Col AK
            if code:
                sprom_res[str(code).strip()] = float(val or 0.0)
    resultado_prom_sp = sprom_res.get("5", 0.0)

    # Helper functions to safely get values
    def get_sprom(code_list):
        if not isinstance(code_list, list):
            code_list = [code_list]
        return sum(sprom.get(str(c).strip(), 0.0) for c in code_list)

    def get_patri_sa(code_list):
        if not isinstance(code_list, list):
            code_list = [code_list]
        return sum(patri_sa.get(str(c).strip(), 0.0) for c in code_list)

    def get_patri_sa_prev(code_list):
        if not isinstance(code_list, list):
            code_list = [code_list]
        return sum(patri_sa_prev.get(str(c).strip(), 0.0) for c in code_list)

    def get_patri_aj(code_list):
        if not isinstance(code_list, list):
            code_list = [code_list]
        return sum(patri_aj.get(str(c).strip(), 0.0) for c in code_list)

    def get_result_sa(code_list):
        if not isinstance(code_list, list):
            code_list = [code_list]
        return sum(result_sa.get(str(c).strip(), 0.0) for c in code_list)

    def get_result_aj(code_list):
        if not isinstance(code_list, list):
            code_list = [code_list]
        return sum(result_aj.get(str(c).strip(), 0.0) for c in code_list)

    def get_patri_aj_prev(code_list):
        if not isinstance(code_list, list):
            code_list = [code_list]
        return sum(patri_aj_prev.get(str(c).strip(), 0.0) for c in code_list)

    def get_result_aj_prev(code_list):
        if not isinstance(code_list, list):
            code_list = [code_list]
        return sum(result_aj_prev.get(str(c).strip(), 0.0) for c in code_list)

    # Global helper for TNA calculation inside engine (procedural logic)
    def calc_tna(ing_eg, f_prom):
        if f_prom == 0.0 or f_prom is None or ing_eg is None:
            return "SD"
        val = ((1.0 + float(ing_eg)/float(f_prom)) ** (30.0 / dias_mes) - 1.0) * (365.0 / 30.0)
        return val

    # Helper to calculate TNA from Ratio objects directly. Sin parámetro propio: reutiliza el
    # `dias_mes` real del mes de informe por clausura (antes tenía su propio default de 30 que
    # ningún llamador sobreescribía, así que siempre usaba 30 días sin importar --dias).
    def get_ratio_tna(name):
        ratio_obj = next((r for r in ratio_objects if r.nombre == name), None)
        if not ratio_obj:
            return "SD"
        return ratio_obj.calculate_tna(sprom, result_sa, dias_mes)

    ratios_by_name = {r.nombre: r for r in ratio_objects}

    # === APPLICATIONS DETAILS ===
    dme_sp = get_sprom(ratios_by_name["Disponibilidades ME"].denominador)
    dme_sc = get_patri_aj(ratios_by_name["Disponibilidades ME"].denominador)
    dme_renta = get_result_sa(ratios_by_name["Disponibilidades ME"].numerador)
    dme_tasa = get_ratio_tna("Disponibilidades ME")

    dp_sp = get_sprom(ratios_by_name["Disponibilidades Pesos"].denominador)
    dp_sc = get_patri_aj(ratios_by_name["Disponibilidades Pesos"].denominador)
    dp_renta = get_result_sa(ratios_by_name["Disponibilidades Pesos"].numerador)
    dp_tasa = get_ratio_tna("Disponibilidades Pesos")

    fci_sp = get_sprom(ratios_by_name["FCI"].denominador)
    fci_sc = get_patri_aj(ratios_by_name["FCI"].denominador)
    fci_renta = get_result_sa(ratios_by_name["FCI"].numerador)
    fci_tasa = get_ratio_tna("FCI")

    pf_sp = get_sprom(ratios_by_name["Plazos Fijos"].denominador)
    pf_sc = get_patri_aj(ratios_by_name["Plazos Fijos"].denominador)
    pf_renta = get_result_sa(ratios_by_name["Plazos Fijos"].numerador)
    pf_tasa = get_ratio_tna("Plazos Fijos")

    tp_sp = get_sprom(ratios_by_name["Titulos publicos"].denominador)
    tp_sc = get_patri_aj(ratios_by_name["Titulos publicos"].denominador)
    tp_renta = get_result_sa(ratios_by_name["Titulos publicos"].numerador)
    tp_tasa = get_ratio_tna("Titulos publicos")

    vdff_sp = get_sprom(ratios_by_name["VDFF"].denominador)
    vdff_sc = get_patri_aj(ratios_by_name["VDFF"].denominador)
    vdff_renta = get_result_sa(ratios_by_name["VDFF"].numerador)
    vdff_tasa = get_ratio_tna("VDFF")

    cp_sp = get_sprom(ratios_by_name["CP"].denominador)
    cp_sc = get_patri_aj(ratios_by_name["CP"].denominador)
    cp_renta = get_result_sa(ratios_by_name["CP"].numerador)
    cp_tasa = get_ratio_tna("CP")

    tc_sp = get_sprom(ratios_by_name["Titulos caucionados"].denominador)
    tc_sc = get_patri_aj(ratios_by_name["Titulos caucionados"].denominador)
    tc_renta = get_result_sa(ratios_by_name["Titulos caucionados"].numerador)
    tc_tasa = get_ratio_tna("Titulos caucionados")

    mav_sp = get_sprom(ratios_by_name["Cheques MAV"].denominador)
    mav_sc = get_patri_aj(ratios_by_name["Cheques MAV"].denominador)
    mav_renta = get_result_sa(ratios_by_name["Cheques MAV"].numerador)
    mav_tasa = get_ratio_tna("Cheques MAV")

    pres_sp = get_sprom(ratios_by_name["Prestamos"].denominador)
    pres_sc = get_patri_aj(ratios_by_name["Prestamos"].denominador)
    pres_renta = get_result_sa(ratios_by_name["Prestamos"].numerador)
    pres_tasa = get_ratio_tna("Prestamos")

    op_sp = get_sprom(ratios_by_name["Otros Prestamos"].denominador)
    op_sc = get_patri_aj(ratios_by_name["Otros Prestamos"].denominador)
    op_renta = get_result_sa(ratios_by_name["Otros Prestamos"].numerador)
    op_tasa = get_ratio_tna("Otros Prestamos")

    oa_sp = get_sprom(ratios_by_name["Operaciones Pendientes Activo"].denominador)
    oa_sc = get_patri_aj(ratios_by_name["Operaciones Pendientes Activo"].denominador)
    oa_renta = get_result_sa(ratios_by_name["Operaciones Pendientes Activo"].numerador)
    oa_tasa = "SD"

    # TOTAL APLICACIONES
    total_aplic_sp = dp_sp + dme_sp + fci_sp + pf_sp + tp_sp + vdff_sp + cp_sp + tc_sp + mav_sp + pres_sp + op_sp + oa_sp
    total_aplic_sc = dp_sc + dme_sc + fci_sc + pf_sc + tp_sc + vdff_sc + cp_sc + tc_sc + mav_sc + pres_sc + op_sc + oa_sc
    total_aplic_renta = dp_renta + dme_renta + fci_renta + pf_renta + tp_renta + vdff_renta + cp_renta + tc_renta + mav_renta + pres_renta + op_renta + oa_renta
    total_aplic_tasa = calc_tna(total_aplic_renta, total_aplic_sp)


    # === FUNDING / ORIGENES DETAILS ===
    am_sp_liab = -get_sprom([c for c in ratios_by_name["Ahorro Mutual"].denominador if c.startswith("3")])
    am_sp_asset = get_sprom([c for c in ratios_by_name["Ahorro Mutual"].denominador if c.startswith("1")])
    am_sp = am_sp_liab - am_sp_asset

    am_sc_liab = get_patri_aj([c for c in ratios_by_name["Ahorro Mutual"].denominador if c.startswith("3")])
    am_sc_asset = get_patri_aj([c for c in ratios_by_name["Ahorro Mutual"].denominador if c.startswith("1")])
    am_sc = am_sc_liab - am_sc_asset

    am_costo = get_result_sa(ratios_by_name["Ahorro Mutual"].numerador)
    # No usa get_ratio_tna: el denominador de "Ahorro Mutual" mezcla cuentas de pasivo (3xx)
    # y de activo regularizador (1xx) que Ratio.calculate_tna suma sin corregir signos; am_sp
    # (arriba) sí aplica esa corrección, por eso se reutiliza directamente aquí.
    am_tasa = calc_tna(am_costo, am_sp)

    # No usan get_ratio_tna: las cuentas de pasivo (prefijo "3") vienen con saldo promedio
    # negativo en esta planilla, y "_sp" ya corrige ese signo (con el "-" delante de
    # get_sprom); get_ratio_tna recalcularía el denominador crudo (sin corregir) y daría
    # la tasa con el signo invertido, igual que pasaba con Ahorro Mutual.
    df_sp = -get_sprom(ratios_by_name["Deudas Financieras"].denominador)
    df_sc = get_patri_aj(ratios_by_name["Deudas Financieras"].denominador)
    df_costo = get_result_sa(ratios_by_name["Deudas Financieras"].numerador)
    df_tasa = calc_tna(df_costo, df_sp)

    pc_sp = -get_sprom(ratios_by_name["Pases y Cauciones"].denominador)
    pc_sc = get_patri_aj(ratios_by_name["Pases y Cauciones"].denominador)
    pc_costo = get_result_sa(ratios_by_name["Pases y Cauciones"].numerador)
    pc_tasa = calc_tna(pc_costo, pc_sp)

    fid_sp = -get_sprom(ratios_by_name["Fideicomisos"].denominador)
    fid_sc = get_patri_aj(ratios_by_name["Fideicomisos"].denominador)
    fid_costo = get_result_sa(ratios_by_name["Fideicomisos"].numerador)
    fid_tasa = calc_tna(fid_costo, fid_sp)

    # Otras Deudas excluyendo subcuentas de Pases y Cauciones para evitar duplicacion
    od_sp = -get_sprom(["3210103", "3210201", "3210202", "3210203002", "325"])
    od_sp_p2 = od_sp
    od_sc = get_patri_aj(["3210103", "3210201", "3210202", "3210203002", "325"])
    od_costo = get_result_sa(ratios_by_name["Otras Deudas"].numerador)
    od_costo_r2 = od_costo
    od_tasa = calc_tna(od_costo, od_sp)

    inaes_sp = -get_sprom(ratios_by_name["Deudas con INAES"].denominador)
    inaes_sc = get_patri_aj(ratios_by_name["Deudas con INAES"].denominador)
    inaes_costo = 0.0
    inaes_tasa = "SD"

    gest_sp = -get_sprom(["3210204"]) - fid_sp
    gest_sc = get_patri_aj(["3210204"]) - fid_sc
    gest_costo = 0.0
    gest_tasa = "SD"

    opp_sp = -get_sprom(["33"])
    opp_sc = get_patri_aj(["33"])
    opp_costo = 0.0
    opp_tasa = "SD"

    opd_sp = -get_sprom(["33501"])
    opd_sc = get_patri_aj(["33501"])
    opd_costo = 0.0
    opd_tasa = "SD"

    prev_sp = -get_sprom(["34"])
    prev_sc = get_patri_aj(["34"])
    prev_costo = 0.0
    prev_tasa = "SD"

    # Patrimonio Neto & Inmovilizaciones
    pn_sprom = -get_sprom(["4"])
    pn_saldo = get_patri_sa(["4"])
    
    inv_sprom = get_sprom(["12101"])
    bu_sprom = get_sprom(["17"])
    int_sprom = get_sprom(["18"])
    
    rp_sp = pn_sprom - inv_sprom - bu_sprom - int_sprom + resultado_prom_sp
    rp_sc = get_patri_aj(["4"]) - get_patri_aj(["12101"]) - get_patri_aj(["17"]) - get_patri_aj(["18"]) + resultados_acumulados
    
    # RECPAM difference calculations loaded from Result Ajustados
    recpam = get_result_aj(["5110202106"])
    
    # Helper to calculate inflation adjustment difference (Result Ajustados - Result Sin Ajuste) directly from account mappings
    def calc_recpam_diff(account_list):
        return get_result_aj(account_list) - get_result_sa(account_list)

    # Calculate differences directly from accounts without requiring intermediate Rx worksheets
    r1_diff = calc_recpam_diff(ratios_by_name["Prestamos"].numerador + ratios_by_name["Disponibilidades Pesos"].numerador + ratios_by_name["FCI"].numerador + ratios_by_name["Plazos Fijos"].numerador + ratios_by_name["Titulos publicos"].numerador + ratios_by_name["Cheques MAV"].numerador)
    r2_diff = calc_recpam_diff(r2_accts)
    r3_diff = calc_recpam_diff(config["results_mapping"]["personal"])
    r4_diff = calc_recpam_diff(config["results_mapping"]["administracion"])
    r5_diff = calc_recpam_diff(r5_accts)
    r6_diff = calc_recpam_diff(r6_accts)
    r7_diff = calc_recpam_diff(r7_accts)
    r10_diff = calc_recpam_diff(config["results_mapping"]["incobrabilidad"])
    r11_diff = calc_recpam_diff(["51101", "51106", "51107"])
    r12_diff = calc_recpam_diff(["5110102"])
    r13_diff = calc_recpam_diff(r13_accts)

    total_diff = r3_diff + r4_diff + r5_diff + r6_diff + r7_diff + r10_diff + r11_diff + r12_diff + r13_diff + r1_diff + r2_diff
    
    # Cost of Recursos Propios
    rp_costo = recpam + total_diff
    rp_tasa = calc_tna(rp_costo, rp_sp)

    # TOTAL COST OF FUNDING
    total_funding_sp = am_sp + df_sp + pc_sp + fid_sp + od_sp_p2 + inaes_sp + gest_sp + opp_sp + opd_sp + prev_sp + rp_sp
    total_funding_sc = am_sc + df_sc + pc_sc + fid_sc + od_sc + inaes_sc + gest_sc + opp_sc + opd_sc + prev_sc + rp_sc
    total_funding_costo = am_costo + df_costo + pc_costo + fid_costo + od_costo_r2 + rp_costo
    total_funding_tasa = calc_tna(total_funding_costo, total_funding_sp)

    # SPREAD
    spread_sp = total_funding_sp - total_aplic_sp
    spread_renta = total_aplic_renta + total_funding_costo
    spread_tasa = calc_tna(spread_renta, total_aplic_sp)

    # === INCOME STATEMENT (RESULTADOS) ===
    gastos_personal = get_result_sa(["5210202"]) - get_result_sa(detailed_subaccts)
    amortizaciones = get_result_sa(["5210203801"])
    gastos_operativos = get_result_sa(detailed_subaccts_ex_tax) + amortizaciones
    comisiones_cobradas = get_result_sa(r5_accts)
    comisiones_pagadas = get_result_sa(r6_accts)
    neto_comisiones = comisiones_cobradas + comisiones_pagadas
    iibb_impuestos = get_result_sa(r7_accts)
    resultado_financiero = 0.0
    incobrabilidad = get_result_sa(["5210201501", "5210201502"])
    recursos_diversos = (get_result_sa(["51101", "51106", "51107"]) - get_result_sa(["5110101510"])) + get_result_sa(["5210102102"])
    recursos_extraord = get_result_sa(["5110202801"])
    erogaciones_extraord = get_result_sa(r13_accts)
    extraord_net = recursos_extraord + erogaciones_extraord
    
    resultado_mes = total_aplic_renta + total_funding_costo + gastos_personal + gastos_operativos + neto_comisiones + iibb_impuestos + resultado_financiero + incobrabilidad + recursos_diversos + extraord_net

    pn_aj_final = get_patri_aj(["4"])
    rentabilidad_patrimonio = resultados_acumulados / pn_aj_final if pn_aj_final != 0.0 else 0.0

    # Build details tables
    details_table_aplicaciones = [
        {"row_num": 5, "label": "Aplicaciones", "sc": total_aplic_sc, "sp": total_aplic_sp, "renta": total_aplic_renta, "tasa": total_aplic_tasa},
        {"row_num": 6, "label": "Selección", "sc": "Saldos Cuentas", "sp": "Saldos Promedio", "renta": "Renta", "tasa": "Tasa Rentabilidad"},
        {"row_num": 7, "label": "Disponibiliddaes (M.Extranj)", "sc": dme_sc, "sp": dme_sp, "renta": dme_renta, "tasa": dme_tasa},
        {"row_num": 8, "label": "Disponibiliddaes (Caja y Bcos)", "sc": dp_sc, "sp": dp_sp, "renta": dp_renta, "tasa": dp_tasa},
        {"row_num": 9, "label": "FCI", "sc": fci_sc, "sp": fci_sp, "renta": fci_renta, "tasa": fci_tasa},
        {"row_num": 10, "label": "Plazos Fijos", "sc": pf_sc, "sp": pf_sp, "renta": pf_renta, "tasa": pf_tasa},
        {"row_num": 11, "label": "Titulos publicos", "sc": tp_sc, "sp": tp_sp, "renta": tp_renta, "tasa": tp_tasa},
        {"row_num": 12, "label": "Titulos Privados (VDFF A y B)", "sc": vdff_sc, "sp": vdff_sp, "renta": vdff_renta, "tasa": vdff_tasa},
        {"row_num": 13, "label": "Titulos Privados (CP )", "sc": cp_sc, "sp": cp_sp, "renta": cp_renta, "tasa": cp_tasa},
        {"row_num": 14, "label": "Titulos caucionados", "sc": tc_sc, "sp": tc_sp, "renta": tc_renta, "tasa": tc_tasa},
        {"row_num": 15, "label": "Prestamos", "sc": pres_sc, "sp": pres_sp, "renta": pres_renta, "tasa": pres_tasa},
        {"row_num": 16, "label": "Otros Prestamos", "sc": op_sc, "sp": op_sp, "renta": op_renta, "tasa": op_tasa},
        {"row_num": 17, "label": "Operaciones Pendientes", "sc": oa_sc, "sp": oa_sp, "renta": oa_renta, "tasa": oa_tasa},
        {"row_num": 18, "label": "Cheques MAV", "sc": mav_sc, "sp": mav_sp, "renta": mav_renta, "tasa": mav_tasa}
    ]

    details_table_origenes = [
        {"row_num": 20, "label": "O. Terceros", "sc": total_funding_sc - rp_sc, "sp": total_funding_sp - rp_sp, "renta": total_funding_costo - rp_costo, "tasa": calc_tna(total_funding_costo - rp_costo, total_funding_sp - rp_sp)},
        {"row_num": 21, "label": "Selección", "sc": "Total", "sp": "Saldo Promedio", "renta": "Costo", "tasa": "Tasa de Costo"},
        {"row_num": 22, "label": "Deudas Financieras", "sc": df_sc, "sp": df_sp, "renta": df_costo, "tasa": df_tasa},
        {"row_num": 23, "label": "Pases y Cauciones Vigentes", "sc": pc_sc, "sp": pc_sp, "renta": pc_costo, "tasa": pc_tasa},
        {"row_num": 24, "label": "Titulos Publicos alquilados", "sc": 0.0, "sp": 0.0, "renta": 0.0, "tasa": "SD"},
        {"row_num": 25, "label": "Deudas Generales", "sc": 0.0, "sp": 0.0, "renta": 0.0, "tasa": "SD"},
        {"row_num": 26, "label": "Deudas con INAES", "sc": inaes_sc, "sp": inaes_sp, "renta": inaes_costo, "tasa": inaes_tasa},
        {"row_num": 27, "label": "Deudas por Op. A termino y a la vista", "sc": am_sc, "sp": am_sp, "renta": am_costo, "tasa": am_tasa},
        {"row_num": 28, "label": "Deudas por Fideicomisos", "sc": fid_sc, "sp": fid_sp, "renta": fid_costo, "tasa": fid_tasa},
        {"row_num": 29, "label": "Otras Deudas", "sc": od_sc, "sp": od_sp_p2, "renta": od_costo_r2, "tasa": od_tasa},
        {"row_num": 30, "label": "Deudas Sociales", "sc": get_patri_aj(["3210201"]), "sp": -get_sprom(["3210201"]), "renta": 0.0, "tasa": 0.0},
        {"row_num": 31, "label": "Deudas Fiscales", "sc": get_patri_aj(["3210202"]), "sp": -get_sprom(["3210202"]), "renta": 0.0, "tasa": 0.0},
        {"row_num": 32, "label": "Gestoria", "sc": gest_sc, "sp": gest_sp, "renta": gest_costo, "tasa": gest_tasa},
        {"row_num": 33, "label": "Otras Deudas en M.Extranjera", "sc": 0.0, "sp": 0.0, "renta": 0.0, "tasa": "SD"},
        {"row_num": 34, "label": "Otros Pasivos en Pesos", "sc": opp_sc, "sp": opp_sp, "renta": opp_costo, "tasa": "SD"},
        {"row_num": 35, "label": "Otros Pasivos en Dolares", "sc": opd_sc, "sp": opd_sp, "renta": opd_costo, "tasa": "SD"},
        {"row_num": 36, "label": "Previsiones y Provisiones", "sc": prev_sc, "sp": prev_sp, "renta": prev_costo, "tasa": 0.0},
        {"row_num": 37, "label": "Operaciones Pendientes", "sc": opp_sc, "sp": opp_sp, "renta": 0.0, "tasa": "SD"},
        {"row_num": 38, "label": "Recursos Propios", "sc": rp_sc, "sp": rp_sp, "renta": rp_costo, "tasa": rp_tasa},
        {"row_num": 39, "label": "", "sc": 0.0, "sp": 0.0, "renta": 0.0, "tasa": None}
    ]

    # Build main table
    main_table = [
        {"row_num": 6, "label": "Total Aplicaciones (A)", "ref_p": None, "f_prom": total_aplic_sp, "ref_r": None, "ing_eg": total_aplic_renta, "tna": total_aplic_tasa},
        {"row_num": 7, "label": "Aplicaciones en Pesos ", "ref_p": "P1", "f_prom": total_aplic_sp, "ref_r": "R1", "ing_eg": total_aplic_renta, "tna": total_aplic_tasa},
        {"row_num": 8, "label": "Aplicaciones en ME", "ref_p": None, "f_prom": 0.0, "ref_r": None, "ing_eg": None, "tna": "SD"},
        {"row_num": 9, "label": "Financiacion de Aplicaciones (B)", "ref_p": None, "f_prom": total_funding_sp, "ref_r": None, "ing_eg": total_funding_costo, "tna": total_funding_tasa},
        {"row_num": 10, "label": "Origenes de Terceros", "ref_p": None, "f_prom": total_funding_sp - rp_sp, "ref_r": None, "ing_eg": total_funding_costo - rp_costo, "tna": calc_tna(total_funding_costo - rp_costo, total_funding_sp - rp_sp)},
        {"row_num": 11, "label": "O.T.Pesos", "ref_p": "P2", "f_prom": total_funding_sp - rp_sp, "ref_r": "R2", "ing_eg": total_funding_costo - rp_costo, "tna": calc_tna(total_funding_costo - rp_costo, total_funding_sp - rp_sp)},
        {"row_num": 12, "label": "O.T. M.E.", "ref_p": None, "f_prom": 0.0, "ref_r": None, "ing_eg": 0.0, "tna": "SD"},
        {"row_num": 13, "label": "", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": None, "tna": None},
        {"row_num": 14, "label": "Recursos Propios", "ref_p": "P3", "f_prom": rp_sp, "ref_r": "AxI", "ing_eg": rp_costo, "tna": rp_tasa},
        {"row_num": 15, "label": "Spread = A-B", "ref_p": None, "f_prom": spread_sp, "ref_r": None, "ing_eg": spread_renta, "tna": spread_tasa},
        {"row_num": 16, "label": "<Mas> Diferencias de cotización", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": None, "tna": None},
        {"row_num": 17, "label": "(Menos) Gastos de Administración", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": gastos_personal + gastos_operativos, "tna": calc_tna(gastos_personal + gastos_operativos, total_aplic_sp)},
        {"row_num": 18, "label": "Gastos de personal", "ref_p": None, "f_prom": None, "ref_r": "R3", "ing_eg": gastos_personal, "tna": calc_tna(gastos_personal, total_aplic_sp)},
        {"row_num": 19, "label": "Gastos operativos", "ref_p": None, "f_prom": None, "ref_r": "R4", "ing_eg": gastos_operativos, "tna": calc_tna(gastos_operativos, total_aplic_sp)},
        {"row_num": 20, "label": "<Mas> Neto de comisiones", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": neto_comisiones, "tna": calc_tna(neto_comisiones, total_aplic_sp)},
        {"row_num": 21, "label": "Comisiones cobradas", "ref_p": None, "f_prom": None, "ref_r": "R5", "ing_eg": comisiones_cobradas, "tna": calc_tna(comisiones_cobradas, total_aplic_sp)},
        {"row_num": 22, "label": "Comisiones pagadas", "ref_p": None, "f_prom": None, "ref_r": "R6", "ing_eg": comisiones_pagadas, "tna": calc_tna(comisiones_pagadas, total_aplic_sp)},
        {"row_num": 23, "label": "Result por Intermed Financ. Sin Impuestos", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": spread_renta + (gastos_personal + gastos_operativos) + neto_comisiones, "tna": calc_tna(spread_renta + (gastos_personal + gastos_operativos) + neto_comisiones, total_aplic_sp)},
        {"row_num": 24, "label": "(menos) IIBB - DReI - ITF- T.Mun - Sell", "ref_p": None, "f_prom": None, "ref_r": "R7", "ing_eg": iibb_impuestos, "tna": calc_tna(iibb_impuestos, total_aplic_sp)},
        {"row_num": 25, "label": "Result Neto por Interm Financiera", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": spread_renta + (gastos_personal + gastos_operativos) + neto_comisiones + iibb_impuestos, "tna": calc_tna(spread_renta + (gastos_personal + gastos_operativos) + neto_comisiones + iibb_impuestos, total_aplic_sp)},
        {"row_num": 26, "label": "<mas> Resultados Financiero y por tenencia", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": 0.0, "tna": None},
        {"row_num": 27, "label": "Resultado Financiero", "ref_p": None, "f_prom": None, "ref_r": "R8", "ing_eg": 0.0, "tna": None},
        {"row_num": 28, "label": "Resultado por tenencia", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": 0.0, "tna": None},
        {"row_num": 29, "label": "(menos) Cargos por Incobrabilidad", "ref_p": None, "f_prom": None, "ref_r": "R10", "ing_eg": incobrabilidad, "tna": calc_tna(incobrabilidad, total_aplic_sp)},
        {"row_num": 30, "label": "Recursos Ordinarios Diversos", "ref_p": None, "f_prom": None, "ref_r": "R11", "ing_eg": recursos_diversos, "tna": calc_tna(recursos_diversos, total_aplic_sp)},
        {"row_num": 31, "label": "Recursos y erogaciones exrtraordinarias", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": extraord_net, "tna": calc_tna(extraord_net, total_aplic_sp)},
        {"row_num": 32, "label": "Recursos extraord.", "ref_p": None, "f_prom": None, "ref_r": "R12", "ing_eg": recursos_extraord, "tna": calc_tna(recursos_extraord, total_aplic_sp)},
        {"row_num": 33, "label": "Erogaciones extraord.", "ref_p": None, "f_prom": None, "ref_r": "R13", "ing_eg": erogaciones_extraord, "tna": calc_tna(erogaciones_extraord, total_aplic_sp)},
        {"row_num": 34, "label": "Resultado del mes", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": resultado_mes, "tna": calc_tna(resultado_mes, total_aplic_sp)},
        {"row_num": 35, "label": "", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": None, "tna": None},
        {"row_num": 36, "label": "", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": None, "tna": None},
        {"row_num": 37, "label": "Resultados acumulados Ajustados 2026", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": resultados_acumulados, "tna": None},
        {"row_num": 38, "label": "Beneficio / Perdida sobre el Parimonio Neto", "ref_p": None, "f_prom": None, "ref_r": None, "ing_eg": rentabilidad_patrimonio, "tna": None}
    ]

    # === ESTADO PATRIMONIAL ===
    # Activo Corriente
    dispo_pe_c = get_patri_aj_prev(["111", "1210200005"])
    dispo_pe_d = get_patri_aj(["111", "1210200005"])
    
    dispo_me_c = get_patri_aj_prev(["115", "1250200005", "1250200003", "1250200006", "1250200031", "1250200032", "1250200042", "1250200091", "1250200101", "1250200102", "1250200041", "1250200081"])
    dispo_me_d = get_patri_aj(["115", "1250200005", "1250200003", "1250200006", "1250200031", "1250200032", "1250200042", "1250200091", "1250200101", "1250200102", "1250200041", "1250200081"])
    
    inv_c = get_patri_aj_prev(["1210200033", "1210200034", "1250200033", "1210200101", "1210200102", "1250200101", "1250200102", "1210200031", "1210200046", "1210200032", "1210200054", "1210200055", "1210200061", "1210200062", "1210200070", "1210200066", "1210200041", "1250200041", "1210200048", "1210200049", "1250200006"])
    inv_d = get_patri_aj(["1210200033", "1210200034", "1250200033", "1210200101", "1210200102", "1250200101", "1250200102", "1210200031", "1210200046", "1210200032", "1210200054", "1210200055", "1210200061", "1210200062", "1210200070", "1210200066", "1210200041", "1250200041", "1210200048", "1210200049", "1250200006"])
    
    cred_c = get_patri_aj_prev(["1310201", "1310202", "1310203", "1310204", "1410100", "1410201", "14106"])
    cred_d = get_patri_aj(["1310201", "1310202", "1310203", "1310204", "1410100", "1410201", "14106"])
    
    # Set total assets exactly from accounting totals
    total_activo_c = get_patri_aj_prev(["1"])
    total_activo_d = get_patri_aj(["1"])

    # Activo No Corriente
    inv_nc_c = get_patri_aj_prev(["12101"])
    inv_nc_d = get_patri_aj(["12101"])
    
    bu_c = get_patri_aj_prev(["17"])
    bu_d = get_patri_aj(["17"])
    
    int_c = get_patri_aj_prev(["18"])
    int_d = get_patri_aj(["18"])
    
    total_nocorriente_c = inv_nc_c + bu_c + int_c
    total_nocorriente_d = inv_nc_d + bu_d + int_d

    # Activo Corriente totals
    total_corriente_c = total_activo_c - total_nocorriente_c
    total_corriente_d = total_activo_d - total_nocorriente_d

    # Otros Activos is the remaining part of Activo Corriente
    otros_act_c = total_corriente_c - (dispo_pe_c + dispo_me_c + inv_c + cred_c)
    otros_act_d = total_corriente_d - (dispo_pe_d + dispo_me_d + inv_d + cred_d)

    # Set total liabilities exactly from accounting totals
    total_pasivo_c = get_patri_aj_prev(["3"])
    total_pasivo_d = get_patri_aj(["3"])

    # Pasivo No Corriente (Previsiones)
    prev_c_val = get_patri_aj_prev(["34"])
    prev_d_val = get_patri_aj(["34"])

    # Pasivo Corriente totals
    total_pas_corriente_c = total_pasivo_c - prev_c_val
    total_pas_corriente_d = total_pasivo_d - prev_d_val

    # Ahorro Mutual without netting the devengar regularizadora
    am_c_val = get_patri_aj_prev(["3110201", "3110202", "3150201", "3150253"])
    am_d_val = get_patri_aj(["3110201", "3110202", "3150201", "3150253"])
    
    df_c_val = get_patri_aj_prev(["3210203012", "3210203013", "3210203502", "3210203501"])
    df_d_val = get_patri_aj(["3210203012", "3210203013", "3210203502", "3210203501"])
    
    pc_c_val = get_patri_aj_prev(["3210203305", "3210203306", "3210203303", "3210203304"])
    pc_d_val = get_patri_aj(["3210203305", "3210203306", "3210203303", "3210203304"])
    
    fid_c_val = get_patri_aj_prev(["3210204107", "3210204108", "3210204109"])
    fid_d_val = get_patri_aj(["3210204107", "3210204108", "3210204109"])
    
    inaes_c_val = get_patri_aj_prev(["31101"])
    inaes_d_val = get_patri_aj(["31101"])
    
    gest_c_val = get_patri_aj_prev(["3210204"]) - fid_c_val
    gest_d_val = get_patri_aj(["3210204"]) - fid_d_val
    
    opp_c_val = get_patri_aj_prev(["33"])
    opp_d_val = get_patri_aj(["33"])
    
    opd_c_val = get_patri_aj_prev(["33501"])
    opd_d_val = get_patri_aj(["33501"])
    
    # Otras Deudas is the remainder of Pasivo Corriente to ensure perfect mathematical consistency
    od_c_val = total_pas_corriente_c - (am_c_val + df_c_val + pc_c_val + fid_c_val + inaes_c_val + gest_c_val + opp_c_val + opd_c_val)
    od_d_val = total_pas_corriente_d - (am_d_val + df_d_val + pc_d_val + fid_d_val + inaes_d_val + gest_d_val + opp_d_val + opd_d_val)

    # Patrimonio Neto
    rp_sin_c = get_patri_aj_prev(["4"])
    rp_sin_d = get_patri_aj(["4"])
    
    res_acum_c = result_aj_prev.get("RESULTADOS_ACUMULADOS", 0.0)
    res_acum_d = result_aj.get("RESULTADOS_ACUMULADOS", 0.0)
    
    total_pn_c = rp_sin_c + res_acum_c
    total_pn_d = rp_sin_d + res_acum_d
    
    total_pasivo_pn_c = total_pasivo_c + total_pn_c
    total_pasivo_pn_d = total_pasivo_d + total_pn_d

    estado_patrimonial = [
        {"concept": "ACTIVO", "prev_val": None, "curr_val": None, "is_bold": True, "is_header": True, "level": 0},
        {"concept": "Activo Corriente", "prev_val": None, "curr_val": None, "is_bold": True, "is_header": False, "level": 1},
        {"concept": "Disponibilidades en Pesos", "prev_val": dispo_pe_c, "curr_val": dispo_pe_d, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Disponibilidades en Moneda Extranjera", "prev_val": dispo_me_c, "curr_val": dispo_me_d, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Inversiones de Ayuda Económica", "prev_val": inv_c, "curr_val": inv_d, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Créditos por Préstamos de Ayuda Económica", "prev_val": cred_c, "curr_val": cred_d, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Otros Activos", "prev_val": otros_act_c, "curr_val": otros_act_d, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Total Activo Corriente", "prev_val": total_corriente_c, "curr_val": total_corriente_d, "is_bold": True, "is_header": False, "level": 1},
        
        {"concept": "Activo No Corriente", "prev_val": None, "curr_val": None, "is_bold": True, "is_header": False, "level": 1},
        {"concept": "Inversiones a Largo Plazo (Depto. General)", "prev_val": inv_nc_c, "curr_val": inv_nc_d, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Bienes de Uso", "prev_val": bu_c, "curr_val": bu_d, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Activos Intangibles", "prev_val": int_c, "curr_val": int_d, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Total Activo No Corriente", "prev_val": total_nocorriente_c, "curr_val": total_nocorriente_d, "is_bold": True, "is_header": False, "level": 1},
        
        {"concept": "TOTAL ACTIVO", "prev_val": total_activo_c, "curr_val": total_activo_d, "is_bold": True, "is_header": True, "level": 0},
        
        {"concept": "PASIVO", "prev_val": None, "curr_val": None, "is_bold": True, "is_header": True, "level": 0},
        {"concept": "Pasivo Corriente", "prev_val": None, "curr_val": None, "is_bold": True, "is_header": False, "level": 1},
        {"concept": "Ahorro Mutual (Cuentas de Ahorro y Término)", "prev_val": am_c_val, "curr_val": am_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Deudas Financieras", "prev_val": df_c_val, "curr_val": df_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Pases y Cauciones Vigentes", "prev_val": pc_c_val, "curr_val": pc_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Deudas por Fideicomisos", "prev_val": fid_c_val, "curr_val": fid_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Otras Deudas y Cuentas por Pagar", "prev_val": od_c_val, "curr_val": od_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Deudas con INAES", "prev_val": inaes_c_val, "curr_val": inaes_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Gestoría", "prev_val": gest_c_val, "curr_val": gest_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Otros Pasivos en Pesos (Operaciones Pendientes)", "prev_val": opp_c_val, "curr_val": opp_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Otros Pasivos en Dólares", "prev_val": opd_c_val, "curr_val": opd_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Total Pasivo Corriente", "prev_val": total_pas_corriente_c, "curr_val": total_pas_corriente_d, "is_bold": True, "is_header": False, "level": 1},
        
        {"concept": "Pasivo No Corriente", "prev_val": None, "curr_val": None, "is_bold": True, "is_header": False, "level": 1},
        {"concept": "Previsiones y Provisiones", "prev_val": prev_c_val, "curr_val": prev_d_val, "is_bold": False, "is_header": False, "level": 2},
        {"concept": "Total Pasivo No Corriente", "prev_val": prev_c_val, "curr_val": prev_d_val, "is_bold": True, "is_header": False, "level": 1},
        
        {"concept": "TOTAL PASIVO", "prev_val": total_pasivo_c, "curr_val": total_pasivo_d, "is_bold": True, "is_header": True, "level": 0},
        
        {"concept": "PATRIMONIO NETO", "prev_val": None, "curr_val": None, "is_bold": True, "is_header": True, "level": 0},
        {"concept": "Recursos Propios (Capital y Reservas)", "prev_val": rp_sin_c, "curr_val": rp_sin_d, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Resultados Acumulados del Ejercicio", "prev_val": res_acum_c, "curr_val": res_acum_d, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "TOTAL PATRIMONIO NETO", "prev_val": total_pn_c, "curr_val": total_pn_d, "is_bold": True, "is_header": True, "level": 0},
        
        {"concept": "TOTAL PASIVO + PATRIMONIO NETO", "prev_val": total_pasivo_pn_c, "curr_val": total_pasivo_pn_d, "is_bold": True, "is_header": True, "level": 0}
    ]

    # === RATIOS DE LIQUIDEZ Y SOLVENCIA ===
    # Se calculan sobre los mismos totales del Estado Patrimonial de arriba; no requieren
    # cuentas ni mapeos adicionales.
    def safe_div(num, den):
        if den in (0, 0.0) or den is None or num is None:
            return None
        return num / den

    liquidez_solvencia = [
        {"concept": "Liquidez Corriente", "formula": "Activo Corriente / Pasivo Corriente", "is_percentage": False,
         "prev_val": safe_div(total_corriente_c, total_pas_corriente_c), "curr_val": safe_div(total_corriente_d, total_pas_corriente_d),
         "benchmark": "Mayor a 1 = puede afrontar sus compromisos de corto plazo con activos líquidos."},
        {"concept": "Solvencia (Activo / Pasivo)", "formula": "Total Activo / Total Pasivo", "is_percentage": False,
         "prev_val": safe_div(total_activo_c, total_pasivo_c), "curr_val": safe_div(total_activo_d, total_pasivo_d),
         "benchmark": "Cuánto respaldan los activos totales a las deudas totales; mayor es más solvente."},
        {"concept": "Endeudamiento (Pasivo / Patrimonio Neto)", "formula": "Total Pasivo / Patrimonio Neto", "is_percentage": False,
         "prev_val": safe_div(total_pasivo_c, total_pn_c), "curr_val": safe_div(total_pasivo_d, total_pn_d),
         "benchmark": "Veces que el pasivo excede al patrimonio propio; cuanto menor, menos apalancada."},
        {"concept": "Autonomía Financiera (PN / Activo)", "formula": "Patrimonio Neto / Total Activo", "is_percentage": True,
         "prev_val": safe_div(total_pn_c, total_activo_c), "curr_val": safe_div(total_pn_d, total_activo_d),
         "benchmark": "Proporción del activo financiada con recursos propios; cuanto mayor, más autónoma."},
        {"concept": "Inmovilización del Activo", "formula": "Activo No Corriente / Total Activo", "is_percentage": True,
         "prev_val": safe_div(total_nocorriente_c, total_activo_c), "curr_val": safe_div(total_nocorriente_d, total_activo_d),
         "benchmark": "Proporción del activo atada a bienes de uso e inversiones de largo plazo; cuanto menor, más líquida la estructura."}
    ]

    # === ESTADO DE RESULTADOS ===
    total_recursos_prev_raw = get_result_aj_prev(["51"])
    total_recursos_curr_raw = get_result_aj(["51"])

    total_gastos_prev_raw = get_result_aj_prev(["52"])
    total_gastos_curr_raw = get_result_aj(["52"])

    def calc_resultados_row(codes_list):
        curr_val = get_result_aj(codes_list)
        prev_val = get_result_aj_prev(codes_list)
        return prev_val, curr_val

    recpam_prev, recpam_curr = calc_resultados_row(["5110202106"])

    # RECPAM should be an expense, not a resource. Adjust totals:
    total_recursos_prev = total_recursos_prev_raw - recpam_prev
    total_recursos_curr = total_recursos_curr_raw - recpam_curr

    total_gastos_prev = total_gastos_prev_raw + recpam_prev
    total_gastos_curr = total_gastos_curr_raw + recpam_curr

    tasas_prev, tasas_curr = calc_resultados_row(config["results_mapping"]["tasas"])
    inv_prev, inv_curr = calc_resultados_row(config["results_mapping"]["inversiones"])
    com_prev, com_curr = calc_resultados_row(config["results_mapping"]["comisiones_cobradas"])
    recup_prev, recup_curr = calc_resultados_row(config["results_mapping"]["recupero"])
    
    # Otros Recursos no longer includes RECPAM
    otros_ing_prev = total_recursos_prev - (tasas_prev + inv_prev + com_prev + recup_prev)
    otros_ing_curr = total_recursos_curr - (tasas_curr + inv_curr + com_curr + recup_curr)
    
    am_prev, am_curr = calc_resultados_row(config["results_mapping"]["costo_ahorro"])
    pc_prev, pc_curr = calc_resultados_row(config["results_mapping"]["costo_pases"])
    com_pag_prev, com_pag_curr = calc_resultados_row(config["results_mapping"]["comisiones_pagadas"])
    
    pers_prev, pers_curr = calc_resultados_row(config["results_mapping"]["personal"])
    admin_prev, admin_curr = calc_resultados_row(config["results_mapping"]["administracion"])
    amort_prev, amort_curr = calc_resultados_row(config["results_mapping"]["amortizaciones"])
    imp_prev, imp_curr = calc_resultados_row(config["results_mapping"]["impuestos"])
    
    incob_prev, incob_curr = calc_resultados_row(config["results_mapping"]["incobrabilidad"])
    
    # Otros Gastos absorbs the remaining YTD expenses
    otros_gtos_prev = total_gastos_prev - (am_prev + pc_prev + com_pag_prev + pers_prev + admin_prev + amort_prev + imp_prev + incob_prev + recpam_prev)
    otros_gtos_curr = total_gastos_curr - (am_curr + pc_curr + com_pag_curr + pers_curr + admin_curr + amort_curr + imp_curr + incob_curr + recpam_curr)
    
    r_mes_prev = total_recursos_prev + total_gastos_prev
    r_mes_curr = total_recursos_curr + total_gastos_curr
    
    estado_resultados = [
        {"concept": "RECURSOS", "prev_val": None, "curr_val": None, "is_bold": True, "is_header": True, "level": 0},
        {"concept": "Tasas de Servicios Financieros", "prev_val": tasas_prev, "curr_val": tasas_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Resultados de Inversiones (FCI, Títulos)", "prev_val": inv_prev, "curr_val": inv_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Comisiones y Servicios Cobrados", "prev_val": com_prev, "curr_val": com_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Recupero de Ayuda Económica", "prev_val": recup_prev, "curr_val": recup_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Otros Recursos", "prev_val": otros_ing_prev, "curr_val": otros_ing_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "TOTAL RECURSOS", "prev_val": total_recursos_prev, "curr_val": total_recursos_curr, "is_bold": True, "is_header": True, "level": 0},
        
        {"concept": "GASTOS", "prev_val": None, "curr_val": None, "is_bold": True, "is_header": True, "level": 0},
        {"concept": "Costo de Ahorro Mutual", "prev_val": am_prev, "curr_val": am_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Costo de Pases y Cauciones", "prev_val": pc_prev, "curr_val": pc_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Comisiones y Gastos de Operación Pagados", "prev_val": com_pag_prev, "curr_val": com_pag_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Gastos de Personal", "prev_val": pers_prev, "curr_val": pers_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Gastos de Administración y Servicios", "prev_val": admin_prev, "curr_val": admin_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Amortizaciones de Bienes de Uso", "prev_val": amort_prev, "curr_val": amort_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Impuestos y Tasas Municipales/Provinciales", "prev_val": imp_prev, "curr_val": imp_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Cargos por Incobrabilidad", "prev_val": incob_prev, "curr_val": incob_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "RECPAM", "prev_val": recpam_prev, "curr_val": recpam_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "Otros Gastos", "prev_val": otros_gtos_prev, "curr_val": otros_gtos_curr, "is_bold": False, "is_header": False, "level": 1},
        {"concept": "TOTAL GASTOS", "prev_val": total_gastos_prev, "curr_val": total_gastos_curr, "is_bold": True, "is_header": True, "level": 0},
        
        {"concept": "RESULTADOS (RECURSOS Y GASTOS)", "prev_val": r_mes_prev, "curr_val": r_mes_curr, "is_bold": True, "is_header": True, "level": 0}
    ]

    # === FLUJO DE CAJA: recálculo de cada partida sobre "Patri. Sin Ajuste" (nominal) ===
    # Un movimiento de caja no puede estar "ajustado por inflación" — eso no existe en la
    # realidad de la caja. Usar "Patri Ajustado" en cualquier parte de esta cuenta (no solo en
    # el CAPEX) filtra el mismo revalúo de partidas no monetarias -con contrapartida directa en
    # Patrimonio Neto, sin efecto en caja- hacia el resto del cálculo. Por eso se recalculan
    # aquí, con las mismas fórmulas de arriba pero sobre get_patri_sa/get_patri_sa_prev.
    dispo_pe_d_sa = get_patri_sa(["111", "1210200005"])
    dispo_pe_c_sa = get_patri_sa_prev(["111", "1210200005"])
    dispo_me_codes = ["115", "1250200005", "1250200003", "1250200006", "1250200031", "1250200032", "1250200042", "1250200091", "1250200101", "1250200102", "1250200041", "1250200081"]
    dispo_me_d_sa = get_patri_sa(dispo_me_codes)
    dispo_me_c_sa = get_patri_sa_prev(dispo_me_codes)

    inv_codes = ["1210200033", "1210200034", "1250200033", "1210200101", "1210200102", "1250200101", "1250200102", "1210200031", "1210200046", "1210200032", "1210200054", "1210200055", "1210200061", "1210200062", "1210200070", "1210200066", "1210200041", "1250200041", "1210200048", "1210200049", "1250200006"]
    inv_d_sa = get_patri_sa(inv_codes)
    inv_c_sa = get_patri_sa_prev(inv_codes)

    cred_codes = ["1310201", "1310202", "1310203", "1310204", "1410100", "1410201", "14106"]
    cred_d_sa = get_patri_sa(cred_codes)
    cred_c_sa = get_patri_sa_prev(cred_codes)

    total_activo_d_sa = get_patri_sa(["1"])
    total_activo_c_sa = get_patri_sa_prev(["1"])
    bu_d_sa, bu_c_sa = get_patri_sa(["17"]), get_patri_sa_prev(["17"])
    inv_nc_d_sa, inv_nc_c_sa = get_patri_sa(["12101"]), get_patri_sa_prev(["12101"])
    int_d_sa, int_c_sa = get_patri_sa(["18"]), get_patri_sa_prev(["18"])
    total_nocorriente_d_sa = inv_nc_d_sa + bu_d_sa + int_d_sa
    total_nocorriente_c_sa = inv_nc_c_sa + bu_c_sa + int_c_sa
    total_corriente_d_sa = total_activo_d_sa - total_nocorriente_d_sa
    total_corriente_c_sa = total_activo_c_sa - total_nocorriente_c_sa
    otros_act_d_sa = total_corriente_d_sa - (dispo_pe_d_sa + dispo_me_d_sa + inv_d_sa + cred_d_sa)
    otros_act_c_sa = total_corriente_c_sa - (dispo_pe_c_sa + dispo_me_c_sa + inv_c_sa + cred_c_sa)

    total_pasivo_d_sa = get_patri_sa(["3"])
    total_pasivo_c_sa = get_patri_sa_prev(["3"])
    prevpas_d_sa, prevpas_c_sa = get_patri_sa(["34"]), get_patri_sa_prev(["34"])
    total_pas_corriente_d_sa = total_pasivo_d_sa - prevpas_d_sa
    total_pas_corriente_c_sa = total_pasivo_c_sa - prevpas_c_sa

    am_codes = ["3110201", "3110202", "3150201", "3150253"]
    am_d_sa, am_c_sa = get_patri_sa(am_codes), get_patri_sa_prev(am_codes)
    df_codes = ["3210203012", "3210203013", "3210203502", "3210203501"]
    df_d_sa, df_c_sa = get_patri_sa(df_codes), get_patri_sa_prev(df_codes)
    pc_codes = ["3210203305", "3210203306", "3210203303", "3210203304"]
    pc_d_sa, pc_c_sa = get_patri_sa(pc_codes), get_patri_sa_prev(pc_codes)
    fid_codes = ["3210204107", "3210204108", "3210204109"]
    fid_d_sa, fid_c_sa = get_patri_sa(fid_codes), get_patri_sa_prev(fid_codes)
    inaes_d_sa, inaes_c_sa = get_patri_sa(["31101"]), get_patri_sa_prev(["31101"])
    gest_d_sa = get_patri_sa(["3210204"]) - fid_d_sa
    gest_c_sa = get_patri_sa_prev(["3210204"]) - fid_c_sa
    opp_d_sa, opp_c_sa = get_patri_sa(["33"]), get_patri_sa_prev(["33"])
    opd_d_sa, opd_c_sa = get_patri_sa(["33501"]), get_patri_sa_prev(["33501"])
    od_d_sa = total_pas_corriente_d_sa - (am_d_sa + df_d_sa + pc_d_sa + fid_d_sa + inaes_d_sa + gest_d_sa + opp_d_sa + opd_d_sa)
    od_c_sa = total_pas_corriente_c_sa - (am_c_sa + df_c_sa + pc_c_sa + fid_c_sa + inaes_c_sa + gest_c_sa + opp_c_sa + opd_c_sa)

    capex_nominal = (bu_d_sa - bu_c_sa) + (-amortizaciones) + (inv_nc_d_sa - inv_nc_c_sa) + (int_d_sa - int_c_sa)

    nominal_deltas = {
        "otros_activos": otros_act_d_sa - otros_act_c_sa,
        "inversiones_ayuda": inv_d_sa - inv_c_sa,
        "creditos": cred_d_sa - cred_c_sa,
        "ahorro_mutual": am_d_sa - am_c_sa,
        "otros_pasivos_operativos": (
            (od_d_sa - od_c_sa) + (inaes_d_sa - inaes_c_sa) + (gest_d_sa - gest_c_sa) +
            (opp_d_sa - opp_c_sa) + (opd_d_sa - opd_c_sa) + (prevpas_d_sa - prevpas_c_sa)
        ),
        "deudas_financiacion": (df_d_sa - df_c_sa) + (pc_d_sa - pc_c_sa) + (fid_d_sa - fid_c_sa),
        "capex": capex_nominal,
    }

    # Resultado del mes 100% nominal y puro (Recursos cta "51" + Gastos cta "52" de "Result Sin
    # Ajuste", sin reclasificaciones): ni el de main_table ("Resultado del mes", que incluye
    # rp_costo — un costo imputado del capital propio construido con RECPAM y diferencias
    # ajustado-vs-nominal, útil para la rentabilidad pero sin contrapartida en caja — ni el de
    # Estado de Resultados (ajustado, también con RECPAM) sirven de base para un flujo de caja.
    # Verificado: con esta base, el Flujo de Caja Libre (Versión A) reconcilia exactamente con
    # la variación real de Disponibilidades del mes.
    resultado_mes_nominal_puro = get_result_sa(["51"]) + get_result_sa(["52"])

    flujo_caja = compute_cash_flow_analysis(resultado_mes_nominal_puro, amortizaciones, nominal_deltas)

    # Extraer automáticamente la fecha e identificación del reporte
    header_val_d = _header_val_d
    report_month_str = "Mes de Informe"
    report_date_str = ""
    
    if isinstance(header_val_d, (datetime.date, datetime.datetime)):
        m_num = header_val_d.month
        y_num = header_val_d.year
        report_month_str = f"{MONTH_NAMES_ES.get(m_num, '')} {y_num}"
        # Ultimo día del mes
        last_day = 31 if m_num in [1, 3, 5, 7, 8, 10, 12] else (28 if m_num == 2 else 30)
        report_date_str = f"{y_num}-{m_num:02d}-{last_day:02d}"

    report_data = {
        "report_month": report_month_str,
        "days_in_month": dias_mes,
        "report_date": report_date_str,
        "main_table": main_table,
        "details_table_aplicaciones": details_table_aplicaciones,
        "details_table_origenes": details_table_origenes,
        "estado_patrimonial": estado_patrimonial,
        "estado_resultados": estado_resultados,
        "liquidez_solvencia": liquidez_solvencia,
        "flujo_caja": flujo_caja,
        "history": {}
    }

    if compute_quarterly:
        report_data["quarterly_variation"] = compute_quarterly_variation(report_data, excel_path)

    return report_data, config, leaf_accounts, account_descriptions


def compute_quarterly_variation(current_report_data, excel_path):
    """
    Análisis de variación horizontal trimestral: compara el cierre del trimestre (mes
    procesado) contra el cierre del mes anterior al inicio del trimestre, tomado del propio
    archivo del primer mes del trimestre (ej. para Junio/Q2, usa el "mes anterior" = Marzo
    que ya viene guardado dentro de "abril <año>.xlsx"). No requiere un archivo aparte por
    trimestre: reutiliza los .xlsx mensuales que ya existen en la carpeta.
    """
    report_date = current_report_data.get("report_date", "")
    if not report_date or len(report_date) < 7:
        return {"available": False, "reason": "No se pudo determinar el mes del informe actual."}

    year, month_num = int(report_date[:4]), int(report_date[5:7])
    q_start_month = ((month_num - 1) // 3) * 3 + 1
    quarter_num = (q_start_month - 1) // 3 + 1
    ref_month = q_start_month - 1
    ref_year = year
    if ref_month == 0:
        ref_month = 12
        ref_year = year - 1

    base_dir = os.path.dirname(os.path.abspath(excel_path))
    current_basename = os.path.splitext(os.path.basename(excel_path))[0].strip().lower()
    q_start_filename = f"{MONTH_NAMES_ES[q_start_month].lower()} {year}"

    if current_basename == q_start_filename:
        # El propio archivo procesado ya es el primer mes del trimestre: su "mes anterior"
        # es exactamente la referencia de inicio de trimestre que necesitamos.
        start_patrimonial = {r["concept"]: r.get("prev_val") for r in current_report_data["estado_patrimonial"]}
        start_resultados = {r["concept"]: r.get("prev_val") for r in current_report_data["estado_resultados"]}
    else:
        q_start_path = os.path.join(base_dir, f"{q_start_filename}.xlsx")
        if not os.path.exists(q_start_path):
            return {
                "available": False,
                "reason": f"No se encontró '{q_start_filename}.xlsx' en la carpeta — hace falta para tomar el saldo de {MONTH_NAMES_ES[ref_month]} {ref_year} como inicio del trimestre Q{quarter_num} {year}."
            }
        start_data, *_ = run_profitability_calculations(q_start_path, dias_mes=30, compute_quarterly=False)
        start_patrimonial = {r["concept"]: r.get("prev_val") for r in start_data["estado_patrimonial"]}
        start_resultados = {r["concept"]: r.get("prev_val") for r in start_data["estado_resultados"]}

    def build_rows(current_rows, start_map):
        rows = []
        for row in current_rows:
            end_val = row.get("curr_val")
            start_val = start_map.get(row["concept"])
            var_abs = None
            var_pct = None
            if isinstance(end_val, (int, float)) and isinstance(start_val, (int, float)):
                var_abs = end_val - start_val
                if start_val != 0.0:
                    var_pct = var_abs / start_val
            rows.append({
                "concept": row["concept"],
                "level": row.get("level", 0),
                "is_bold": row.get("is_bold", False),
                "is_header": row.get("is_header", False),
                "start_val": start_val,
                "end_val": end_val,
                "var_abs": var_abs,
                "var_pct": var_pct
            })
        return rows

    return {
        "available": True,
        "quarter_label": f"Q{quarter_num} {year}",
        "start_label": f"Fin de {MONTH_NAMES_ES[ref_month]} {ref_year}",
        "end_label": current_report_data.get("report_month", ""),
        "patrimonial": build_rows(current_report_data["estado_patrimonial"], start_patrimonial),
        "resultados": build_rows(current_report_data["estado_resultados"], start_resultados)
    }


def compute_cash_flow_analysis(resultado_mes, amortizaciones, nominal_deltas):
    """
    Flujo de Caja Libre por método indirecto (mes anterior vs. mes actual), en dos aperturas
    a pedido del usuario:
      - "operativa": trata la cartera de préstamos y el Ahorro Mutual (depósitos de socios)
        como actividad OPERATIVA — tratamiento estándar contable (IAS 7 / ASC 230) para
        entidades financieras, ya que prestar y captar ahorro es el negocio principal.
      - "inversion_financiacion": los trata como Inversión (préstamos) y Financiación
        (depósitos), como se haría en una empresa no financiera. El Flujo de Caja Libre
        resulta más bajo si la cartera crece, porque ese crecimiento se resta como inversión.
    "Inversiones de Ayuda Económica" (FCI/Títulos) se trata como operativa en ambas aperturas
    (es la misma intermediación financiera que genera la renta, no un bien de uso).

    Toda la cuenta se construye sobre valores NOMINALES: `resultado_mes` es la misma cifra
    nominal de la fila "Resultado del mes" del Resumen de Rentabilidad (no la de Estado de
    Resultados, que es ajustada e incluye RECPAM — la pérdida/ganancia por exposición a la
    inflación sobre partidas monetarias, un concepto contable sin contrapartida en caja), y
    `nominal_deltas`/CAPEX vienen calculados sobre "Patri. Sin Ajuste", no "Patri Ajustado":
    la variación ajustada de partidas no monetarias (Bienes de Uso, Inversiones a Largo Plazo,
    Activos Intangibles, y también el propio Capital) mezcla movimientos reales con el revalúo
    por inflación, cuya contrapartida es un incremento directo del Patrimonio Neto — no un
    egreso ni ingreso de caja.
    """
    amortizaciones_addback = -amortizaciones  # partida no monetaria (amortizaciones es negativa en Result.)

    delta_otros_activos = nominal_deltas["otros_activos"]
    delta_inversiones_ayuda = nominal_deltas["inversiones_ayuda"]
    delta_creditos = nominal_deltas["creditos"]
    delta_ahorro_mutual = nominal_deltas["ahorro_mutual"]
    delta_otros_pasivos_operativos = nominal_deltas["otros_pasivos_operativos"]
    delta_deudas_financiacion = nominal_deltas["deudas_financiacion"]
    capex = nominal_deltas["capex"]

    # Base común: resultado del mes + partidas no monetarias +/- capital de trabajo operativo
    # fijo en ambas aperturas (activos suman como uso de caja con signo negativo, pasivos como
    # fuente de caja con signo positivo).
    fco_base = resultado_mes + amortizaciones_addback - delta_otros_activos - delta_inversiones_ayuda + delta_otros_pasivos_operativos

    # --- Versión A: Operativa (recomendada) ---
    fco_a = fco_base - delta_creditos + delta_ahorro_mutual
    fcf_a = fco_a - capex
    rows_operativa = [
        {"label": "Resultado del Mes (nominal, Recursos 51 + Gastos 52)", "value": resultado_mes, "is_total": False},
        {"label": "Amortizaciones de Bienes de Uso (partida no monetaria)", "value": amortizaciones_addback, "is_total": False},
        {"label": "Variación de Otros Activos", "value": -delta_otros_activos, "is_total": False},
        {"label": "Variación de Inversiones de Ayuda Económica (FCI/Títulos)", "value": -delta_inversiones_ayuda, "is_total": False},
        {"label": "Variación de Otros Pasivos Operativos", "value": delta_otros_pasivos_operativos, "is_total": False},
        {"label": "Variación de Créditos por Préstamos (cartera)", "value": -delta_creditos, "is_total": False},
        {"label": "Variación de Ahorro Mutual (depósitos de socios)", "value": delta_ahorro_mutual, "is_total": False},
        {"label": "FLUJO DE CAJA OPERATIVO", "value": fco_a, "is_total": True},
        {"label": "CAPEX real (Bienes de Uso + Inversiones LP + Intangibles, valores nominales sin ajuste por inflación)", "value": -capex, "is_total": False},
        {"label": "FLUJO DE CAJA LIBRE", "value": fcf_a, "is_total": True, "is_grand_total": True},
    ]

    # --- Versión B: Inversión / Financiación (como empresa no financiera) ---
    fco_b = fco_base
    fcf_b = fco_b - capex - delta_creditos
    flujo_financiacion_b = delta_ahorro_mutual + delta_deudas_financiacion
    rows_inversion_financiacion = [
        {"label": "Resultado del Mes (nominal, Recursos 51 + Gastos 52)", "value": resultado_mes, "is_total": False},
        {"label": "Amortizaciones de Bienes de Uso (partida no monetaria)", "value": amortizaciones_addback, "is_total": False},
        {"label": "Variación de Otros Activos", "value": -delta_otros_activos, "is_total": False},
        {"label": "Variación de Inversiones de Ayuda Económica (FCI/Títulos)", "value": -delta_inversiones_ayuda, "is_total": False},
        {"label": "Variación de Otros Pasivos Operativos", "value": delta_otros_pasivos_operativos, "is_total": False},
        {"label": "FLUJO DE CAJA OPERATIVO (puro, sin préstamos ni depósitos)", "value": fco_b, "is_total": True},
        {"label": "CAPEX real (Bienes de Uso + Inversiones LP + Intangibles, valores nominales sin ajuste por inflación)", "value": -capex, "is_total": False},
        {"label": "Variación de Créditos por Préstamos (tratada como inversión)", "value": -delta_creditos, "is_total": False},
        {"label": "FLUJO DE CAJA LIBRE", "value": fcf_b, "is_total": True, "is_grand_total": True},
        {"label": "(informativo) Variación de Ahorro Mutual (depósitos, como financiación)", "value": delta_ahorro_mutual, "is_total": False},
        {"label": "(informativo) Variación de Deudas Financieras / Pases / Fideicomisos", "value": delta_deudas_financiacion, "is_total": False},
        {"label": "(informativo) FLUJO DE FINANCIACIÓN", "value": flujo_financiacion_b, "is_total": True},
    ]

    return {
        "operativa": rows_operativa,
        "inversion_financiacion": rows_inversion_financiacion
    }


def update_files(report_data, json_output_path, html_output_path):
    print(f"Writing JSON data to: {json_output_path}")
    with open(json_output_path, "w", encoding="utf-8") as f:
        json.dump(report_data, f, ensure_ascii=False, indent=2)
        
    print(f"Updating HTML dashboard at: {html_output_path}")
    if os.path.exists(html_output_path):
        with open(html_output_path, "r", encoding="utf-8") as f:
            html_lines = f.readlines()
            
        new_lines = []
        replaced = False
        for line in html_lines:
            if "const utilidadesData = " in line and not replaced:
                new_json_str = json.dumps(report_data, ensure_ascii=False)
                new_lines.append(f"    const utilidadesData = {new_json_str};\n")
                replaced = True
                print("Embedded new JSON profitability data in dashboard.html")
            else:
                new_lines.append(line)
                
        with open(html_output_path, "w", encoding="utf-8") as f:
            f.writelines(new_lines)
    else:
        print("Error: dashboard.html template does not exist.")

def generate_excel_report(report_data, excel_report_path):
    """
    Genera el informe de rentabilidad en Excel (mismas 4 pestañas que dashboard.html:
    Resumen Rentabilidad, Estado Patrimonial, Estado de Resultados y Desglose de
    Aplicaciones y Orígenes), como salida alternativa/imprimible al dashboard HTML.
    """
    print(f"Generando informe Excel: {excel_report_path}")

    ACCENT_BLUE = "0EA5E9"
    HEADER_DARK = "1E293B"
    TOTAL_FILL_COLOR = "E2E8F0"
    SUBHEADER_FILL_COLOR = "F1F5F9"

    TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    TITLE_FILL = PatternFill("solid", fgColor=ACCENT_BLUE)
    HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    HEADER_FILL = PatternFill("solid", fgColor=HEADER_DARK)
    TOTAL_FONT = Font(name="Calibri", size=10, bold=True)
    TOTAL_FILL = PatternFill("solid", fgColor=TOTAL_FILL_COLOR)
    SUBHEADER_FONT = Font(name="Calibri", size=10, bold=True, italic=True)
    SUBHEADER_FILL = PatternFill("solid", fgColor=SUBHEADER_FILL_COLOR)
    NORMAL_FONT = Font(name="Calibri", size=10)
    TOP_BORDER = Border(top=Side(style="thin", color="94A3B8"))
    DOUBLE_TOP_BORDER = Border(top=Side(style="medium", color="0F172A"))

    MONEY_FMT = '#,##0.00;[RED]-#,##0.00'
    MONEY_FMT_SIGNED = '[GREEN]#,##0.00;[RED]-#,##0.00'
    PCT_FMT = '[GREEN]0.00%;[RED]-0.00%'

    def safe_num(val):
        if val is None or val in ("None", "#REF!"):
            return None
        if val == "SD":
            return "SD"
        if isinstance(val, (int, float)):
            return val
        try:
            return float(val)
        except (TypeError, ValueError):
            return val

    def write_cell(ws, row, col, value, font=NORMAL_FONT, fmt=None, align="left", fill=None, border=None, indent=0):
        cell = ws.cell(row=row, column=col, value=value)
        cell.font = font
        if fmt is not None and isinstance(value, (int, float)):
            cell.number_format = fmt
        cell.alignment = Alignment(horizontal=align, vertical="center", indent=indent)
        if fill is not None:
            cell.fill = fill
        if border is not None:
            cell.border = border
        return cell

    def style_title(ws, text, ncols):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
        write_cell(ws, 1, 1, text, font=TITLE_FONT, align="center", fill=TITLE_FILL)
        ws.row_dimensions[1].height = 26

    def set_widths(ws, widths):
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    subtitle = report_data.get("report_month", "")

    # === Hoja 1: Resumen Rentabilidad ===
    ws = wb.create_sheet("Resumen Rentabilidad")
    headers = ["Concepto", "Ref. P", "Saldo Promedio ($)", "Ref. R", "Ing./Egreso ($)", "TNA (%)"]
    style_title(ws, f"MUTUAL AMCL - Resumen de Rentabilidad e Intermediación ({subtitle})", len(headers))
    for c, h in enumerate(headers, start=1):
        write_cell(ws, 2, c, h, font=HEADER_FONT, fill=HEADER_FILL, align="center")

    TOTAL_ROWS = {6, 9, 10, 11, 15, 23, 25, 34, 37, 38}
    r = 3
    for row in report_data["main_table"]:
        is_total = row["row_num"] in TOTAL_ROWS
        font = TOTAL_FONT if is_total else NORMAL_FONT
        fill = TOTAL_FILL if is_total else None
        border = DOUBLE_TOP_BORDER if row["row_num"] in (25, 34) else (TOP_BORDER if is_total else None)
        write_cell(ws, r, 1, row.get("label") or "", font=font, fill=fill, border=border)
        write_cell(ws, r, 2, row.get("ref_p") or "", font=font, fill=fill, align="center", border=border)
        write_cell(ws, r, 3, safe_num(row.get("f_prom")), font=font, fmt=MONEY_FMT, align="right", fill=fill, border=border)
        write_cell(ws, r, 4, row.get("ref_r") or "", font=font, fill=fill, align="center", border=border)
        write_cell(ws, r, 5, safe_num(row.get("ing_eg")), font=font, fmt=MONEY_FMT, align="right", fill=fill, border=border)
        tna_val = safe_num(row.get("tna"))
        write_cell(ws, r, 6, tna_val, font=font, fmt=PCT_FMT, align="right", fill=fill, border=border)
        r += 1
    ws.freeze_panes = "A3"
    set_widths(ws, [42, 8, 20, 8, 20, 14])

    # === Hoja 2: Estado Patrimonial ===
    ws = wb.create_sheet("Estado Patrimonial")
    headers = ["Concepto", "Mes Anterior ($)", "Mes Actual ($)"]
    style_title(ws, f"MUTUAL AMCL - Estado Patrimonial ({subtitle})", len(headers))
    for c, h in enumerate(headers, start=1):
        write_cell(ws, 2, c, h, font=HEADER_FONT, fill=HEADER_FILL, align="center")
    r = 3
    for row in report_data["estado_patrimonial"]:
        is_header = row.get("is_header")
        is_bold = row.get("is_bold")
        font = HEADER_FONT if is_header else (TOTAL_FONT if is_bold else NORMAL_FONT)
        fill = HEADER_FILL if is_header else (TOTAL_FILL if is_bold else None)
        border = TOP_BORDER if is_bold else None
        indent = row.get("level", 0)
        write_cell(ws, r, 1, row["concept"], font=font, fill=fill, border=border, indent=indent)
        write_cell(ws, r, 2, safe_num(row.get("prev_val")), font=font, fmt=MONEY_FMT, align="right", fill=fill, border=border)
        write_cell(ws, r, 3, safe_num(row.get("curr_val")), font=font, fmt=MONEY_FMT, align="right", fill=fill, border=border)
        r += 1
    ws.freeze_panes = "A3"
    set_widths(ws, [48, 20, 20])

    # === Hoja 3: Estado de Resultados ===
    ws = wb.create_sheet("Estado de Resultados")
    headers = ["Concepto", "Mes Anterior ($)", "Mes Actual ($)"]
    style_title(ws, f"MUTUAL AMCL - Estado de Resultados ({subtitle})", len(headers))
    for c, h in enumerate(headers, start=1):
        write_cell(ws, 2, c, h, font=HEADER_FONT, fill=HEADER_FILL, align="center")
    r = 3
    for row in report_data["estado_resultados"]:
        is_header = row.get("is_header")
        is_bold = row.get("is_bold")
        font = HEADER_FONT if is_header else (TOTAL_FONT if is_bold else NORMAL_FONT)
        fill = HEADER_FILL if is_header else (TOTAL_FILL if is_bold else None)
        border = TOP_BORDER if is_bold else None
        indent = row.get("level", 0)
        write_cell(ws, r, 1, row["concept"], font=font, fill=fill, border=border, indent=indent)
        write_cell(ws, r, 2, safe_num(row.get("prev_val")), font=font, fmt=MONEY_FMT, align="right", fill=fill, border=border)
        write_cell(ws, r, 3, safe_num(row.get("curr_val")), font=font, fmt=MONEY_FMT, align="right", fill=fill, border=border)
        r += 1
    ws.freeze_panes = "A3"
    set_widths(ws, [48, 20, 20])

    # === Hoja 4: Desglose de Aplicaciones y Orígenes ===
    ws = wb.create_sheet("Desglose Aplic. y Orígenes")
    ncols = 4
    style_title(ws, f"MUTUAL AMCL - Desglose de Aplicaciones y Orígenes ({subtitle})", ncols)

    # Cada bloque (Aplicaciones / Orígenes) tiene 5 columnas: Label, Saldo Cuentas, Saldo Promedio, Renta/Costo, Tasa
    def write_details_block_5col(ws, start_row, block_title, rows):
        write_cell(ws, start_row, 1, block_title, font=HEADER_FONT, fill=HEADER_FILL)
        for c in range(2, 6):
            write_cell(ws, start_row, c, "", font=HEADER_FONT, fill=HEADER_FILL)
        r = start_row + 1
        first_row_num = rows[0]["row_num"] if rows else None
        for row in rows:
            if not row.get("label"):
                continue
            is_subheader = isinstance(row.get("sc"), str)
            is_total = row["row_num"] == first_row_num
            font = SUBHEADER_FONT if is_subheader else (TOTAL_FONT if is_total else NORMAL_FONT)
            fill = SUBHEADER_FILL if is_subheader else (TOTAL_FILL if is_total else None)
            border = TOP_BORDER if is_total else None
            write_cell(ws, r, 1, row["label"], font=font, fill=fill, border=border)
            for col, key in ((2, "sc"), (3, "sp"), (4, "renta")):
                val = row.get(key)
                write_cell(ws, r, col, val if is_subheader else safe_num(val), font=font,
                           fmt=None if is_subheader else MONEY_FMT, align="right", fill=fill, border=border)
            tasa_raw = row.get("tasa")
            tasa_val = tasa_raw if is_subheader else safe_num(tasa_raw)
            write_cell(ws, r, 5, tasa_val, font=font, fmt=None if is_subheader else PCT_FMT, align="right", fill=fill, border=border)
            r += 1
        return r + 1

    next_row = write_details_block_5col(ws, 2, "APLICACIONES", report_data["details_table_aplicaciones"])
    write_details_block_5col(ws, next_row, "ORÍGENES / FONDEO", report_data["details_table_origenes"])

    set_widths(ws, [40, 18, 18, 18, 14])

    # === Hoja 5: Variación Trimestral (Análisis Horizontal) ===
    qv = report_data.get("quarterly_variation") or {"available": False, "reason": "Sin datos."}
    ws = wb.create_sheet("Variación Trimestral")
    ncols_q = 5
    style_title(ws, f"MUTUAL AMCL - Análisis Horizontal Trimestral ({qv.get('quarter_label', subtitle)})", ncols_q)

    if not qv.get("available"):
        write_cell(ws, 2, 1, f"No disponible: {qv.get('reason', '')}", font=NORMAL_FONT)
    else:
        start_label = qv["start_label"]
        end_label = qv["end_label"]

        def write_variation_block(ws, start_row, block_title, rows, note=None):
            write_cell(ws, start_row, 1, block_title, font=HEADER_FONT, fill=HEADER_FILL)
            for c in range(2, ncols_q + 1):
                write_cell(ws, start_row, c, "", font=HEADER_FONT, fill=HEADER_FILL)
            r = start_row + 1
            if note:
                write_cell(ws, r, 1, note, font=Font(name="Calibri", size=9, italic=True, color="64748B"))
                r += 1
            headers = ["Concepto", start_label, end_label, "Variación ($)", "Variación (%)"]
            for c, h in enumerate(headers, start=1):
                write_cell(ws, r, c, h, font=HEADER_FONT, fill=HEADER_FILL, align="center")
            r += 1
            for row in rows:
                is_header = row.get("is_header")
                is_bold = row.get("is_bold")
                font = HEADER_FONT if is_header else (TOTAL_FONT if is_bold else NORMAL_FONT)
                fill = HEADER_FILL if is_header else (TOTAL_FILL if is_bold else None)
                border = TOP_BORDER if is_bold else None
                indent = row.get("level", 0)
                write_cell(ws, r, 1, row["concept"], font=font, fill=fill, border=border, indent=indent)
                write_cell(ws, r, 2, safe_num(row.get("start_val")), font=font, fmt=MONEY_FMT, align="right", fill=fill, border=border)
                write_cell(ws, r, 3, safe_num(row.get("end_val")), font=font, fmt=MONEY_FMT, align="right", fill=fill, border=border)
                write_cell(ws, r, 4, safe_num(row.get("var_abs")), font=font, fmt=MONEY_FMT_SIGNED, align="right", fill=fill, border=border)
                write_cell(ws, r, 5, safe_num(row.get("var_pct")), font=font, fmt=PCT_FMT, align="right", fill=fill, border=border)
                r += 1
            return r + 1

        next_row_q = write_variation_block(
            ws, 2, "ESTADO PATRIMONIAL", qv["patrimonial"],
            note=f"Saldos de fin de mes: {start_label} vs. {end_label}."
        )
        write_variation_block(
            ws, next_row_q, "ESTADO DE RESULTADOS", qv["resultados"],
            note=f"Movimiento mensual (no es la suma del trimestre): {start_label} vs. {end_label}."
        )

    set_widths(ws, [48, 20, 20, 20, 14])

    # === Hoja 6: Liquidez y Solvencia ===
    ws = wb.create_sheet("Liquidez y Solvencia")
    RATIO_FMT = '0.00"x"'
    headers = ["Concepto", "Fórmula", "Mes Anterior", "Mes Actual", "Cómo leerlo"]
    style_title(ws, f"MUTUAL AMCL - Ratios de Liquidez y Solvencia ({subtitle})", len(headers))
    for c, h in enumerate(headers, start=1):
        write_cell(ws, 2, c, h, font=HEADER_FONT, fill=HEADER_FILL, align="center")
    r = 3
    for row in report_data["liquidez_solvencia"]:
        fmt = PCT_FMT if row["is_percentage"] else RATIO_FMT
        write_cell(ws, r, 1, row["concept"], font=TOTAL_FONT)
        formula_cell = write_cell(ws, r, 2, row["formula"], font=Font(name="Calibri", size=9, italic=True, color="64748B"))
        formula_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        write_cell(ws, r, 3, safe_num(row.get("prev_val")), fmt=fmt, align="right")
        write_cell(ws, r, 4, safe_num(row.get("curr_val")), fmt=fmt, align="right")
        benchmark_cell = write_cell(ws, r, 5, row["benchmark"], font=Font(name="Calibri", size=9, color="64748B"))
        benchmark_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        r += 1
    set_widths(ws, [32, 34, 14, 14, 55])
    for rr in range(3, r):
        ws.row_dimensions[rr].height = 30

    # === Hoja 7: Flujo de Caja Libre (dos aperturas) ===
    ws = wb.create_sheet("Flujo de Caja Libre")
    style_title(ws, f"MUTUAL AMCL - Flujo de Caja Libre por Método Indirecto ({subtitle})", 2)

    def write_cash_flow_block(ws, start_row, block_title, note, rows):
        write_cell(ws, start_row, 1, block_title, font=HEADER_FONT, fill=HEADER_FILL)
        write_cell(ws, start_row, 2, "", font=HEADER_FONT, fill=HEADER_FILL)
        r = start_row + 1
        note_cell = write_cell(ws, r, 1, note, font=Font(name="Calibri", size=9, italic=True, color="64748B"))
        note_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        r += 1
        for row in rows:
            is_grand = row.get("is_grand_total")
            is_total = row.get("is_total")
            font = TOTAL_FONT if (is_total or is_grand) else NORMAL_FONT
            fill = TOTAL_FILL if is_grand else None
            border = DOUBLE_TOP_BORDER if is_grand else (TOP_BORDER if is_total else None)
            write_cell(ws, r, 1, row["label"], font=font, fill=fill, border=border)
            write_cell(ws, r, 2, safe_num(row.get("value")), font=font, fmt=MONEY_FMT_SIGNED, align="right", fill=fill, border=border)
            r += 1
        return r + 1

    fc = report_data["flujo_caja"]
    next_row_fc = write_cash_flow_block(
        ws, 2, "VERSIÓN A — ACTIVIDAD OPERATIVA (recomendada para entidades financieras)",
        "Trata la cartera de préstamos y el Ahorro Mutual (depósitos de socios) como actividad operativa (IAS 7 / ASC 230): prestar y captar ahorro es el negocio principal de la mutual.",
        fc["operativa"]
    )
    write_cash_flow_block(
        ws, next_row_fc, "VERSIÓN B — INVERSIÓN Y FINANCIACIÓN (como empresa no financiera)",
        "Trata los préstamos otorgados como Inversión y el Ahorro Mutual como Financiación externa. Aísla un flujo operativo más \"puro\", pero una mutual que crece su cartera muestra Flujo de Caja Libre más negativo aunque sea sana.",
        fc["inversion_financiacion"]
    )
    set_widths(ws, [62, 20])

    try:
        wb.save(excel_report_path)
        print(f"Informe Excel guardado exitosamente: {excel_report_path}")
    except PermissionError:
        print(f"\n[WARNING] No se pudo guardar '{excel_report_path}' porque está abierto en otro programa. Ciérralo y vuelve a ejecutar.\n")
    wb.close()

MAPPING_EDITOR_TEMPLATE = r"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<title>Mutual AMCL - Editor de Mapeo de Cuentas</title>
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<style>
    :root {
        --bg-color: #0b0f19;
        --card-bg: #131a2b;
        --card-hover: #182036;
        --border-color: #242f4c;
        --text-primary: #e2e8f0;
        --text-secondary: #94a3b8;
        --accent-green: #10b981;
        --accent-red: #f43f5e;
        --accent-purple: #8b5cf6;
        --accent-blue: #0ea5e9;
        --accent-amber: #f59e0b;
    }
    * { box-sizing: border-box; }
    body {
        font-family: 'Segoe UI', 'Outfit', sans-serif;
        background-color: var(--bg-color);
        color: var(--text-primary);
        margin: 0;
        padding: 2rem;
        line-height: 1.4;
    }
    h1 { font-size: 1.6rem; margin: 0 0 0.25rem 0; }
    .subtitle { color: var(--text-secondary); margin-bottom: 1.5rem; }
    .toolbar {
        position: sticky; top: 0; z-index: 10;
        background: var(--bg-color);
        padding: 1rem 0; border-bottom: 1px solid var(--border-color);
        margin-bottom: 1.5rem;
        display: flex; gap: 0.75rem; align-items: center; flex-wrap: wrap;
    }
    input[type="text"], select, textarea {
        background: #0e1424; color: var(--text-primary);
        border: 1px solid var(--border-color); border-radius: 6px;
        padding: 0.45rem 0.7rem; font-size: 0.9rem;
    }
    button {
        background: var(--accent-blue); color: #fff; border: none;
        border-radius: 6px; padding: 0.5rem 1rem; font-size: 0.9rem;
        cursor: pointer; font-weight: 600;
    }
    button:hover { opacity: 0.85; }
    button.secondary { background: #2a3554; }
    button.danger { background: var(--accent-red); }
    button.small { padding: 0.25rem 0.6rem; font-size: 0.8rem; }
    #search { flex: 1; min-width: 220px; }
    .card {
        background: var(--card-bg); border: 1px solid var(--border-color);
        border-radius: 10px; padding: 1.1rem 1.3rem; margin-bottom: 1rem;
    }
    .card h3 { margin: 0 0 0.75rem 0; font-size: 1.05rem; display: flex; align-items: center; gap: 0.6rem; }
    .card .desc { color: var(--text-secondary); font-size: 0.82rem; margin: -0.5rem 0 0.8rem 0; }
    .ratio-name-input { font-size: 1rem; font-weight: 700; background: transparent; border: 1px solid transparent; }
    .ratio-name-input:hover, .ratio-name-input:focus { border-color: var(--border-color); background: #0e1424; }
    .field-label { font-size: 0.78rem; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-secondary); margin: 0.6rem 0 0.35rem 0; }
    .ratio-columns { display: grid; grid-template-columns: 1fr 1fr; gap: 1.5rem; align-items: start; }
    .ratio-col { border-left: 3px solid var(--border-color); padding-left: 0.9rem; }
    @media (max-width: 760px) { .ratio-columns { grid-template-columns: 1fr; } }
    .chip-list { display: flex; flex-direction: column; gap: 0.3rem; margin-bottom: 0.5rem; }
    .chip {
        background: #1c2540; border: 1px solid var(--border-color);
        border-radius: 6px; padding: 0.3rem 0.5rem;
        font-size: 0.8rem; display: flex; align-items: baseline; gap: 0.6rem;
        width: 100%;
    }
    .chip.match { outline: 2px solid var(--accent-amber); }
    .chip .code { font-weight: 700; flex: 0 0 auto; min-width: 92px; }
    .chip .desc { color: var(--text-secondary); font-size: 0.75rem; flex: 1 1 auto; }
    .chip button {
        background: transparent; color: var(--text-secondary); padding: 0 0.3rem;
        font-size: 0.9rem; border-radius: 50%; line-height: 1; flex: 0 0 auto; margin-left: auto;
    }
    .chip button:hover { color: var(--accent-red); }
    .add-row { display: flex; gap: 0.4rem; margin-bottom: 0.4rem; }
    .add-row input { flex: 1; }
    .section-title { font-size: 1.25rem; margin: 2rem 0 0.75rem 0; padding-top: 0.5rem; border-top: 1px solid var(--border-color); }
    .section-hint { color: var(--text-secondary); font-size: 0.85rem; margin-bottom: 1rem; }
    #orphans-panel {
        border-radius: 10px; padding: 1rem 1.3rem; margin-bottom: 1.5rem; border: 1px solid;
    }
    #orphans-panel.ok { background: rgba(16,185,129,0.08); border-color: var(--accent-green); }
    #orphans-panel.bad { background: rgba(244,63,94,0.08); border-color: var(--accent-red); }
    .orphan-row { display: flex; align-items: center; gap: 0.6rem; padding: 0.35rem 0; border-bottom: 1px dashed var(--border-color); flex-wrap: wrap; }
    .orphan-row:last-child { border-bottom: none; }
    #status-toast {
        position: fixed; bottom: 1.5rem; right: 1.5rem; padding: 0.8rem 1.2rem;
        border-radius: 8px; font-size: 0.9rem; display: none; z-index: 50;
        box-shadow: 0 8px 24px rgba(0,0,0,0.4);
    }
    #status-toast.info { background: var(--accent-blue); }
    #status-toast.success { background: var(--accent-green); }
    #json-preview { width: 100%; height: 260px; font-family: 'JetBrains Mono', monospace; font-size: 0.78rem; }
    details summary { cursor: pointer; color: var(--accent-blue); margin: 1rem 0; }
</style>
</head>
<body>

<h1>Editor de Mapeo de Cuentas — Mutual AMCL</h1>
<div class="subtitle">mapping_config.json &middot; datos de cuentas activas de __REPORT_MONTH__</div>

<div class="toolbar">
    <input type="text" id="search" placeholder="Buscar por código o descripción de cuenta...">
    <button class="secondary" id="btn-new-ratio">+ Nuevo Ratio</button>
    <button id="btn-save">💾 Guardar mapping_config.json</button>
</div>

<div id="orphans-panel"></div>

<div id="ratios-section"></div>

<div class="section-title">Estado de Resultados (results_mapping)</div>
<div class="section-hint">Agrupaciones de cuentas de Recursos/Gastos usadas para armar el Estado de Resultados.</div>
<div id="results-mapping-section"></div>

<div class="section-title">Listas auxiliares de conciliación</div>
<div class="section-hint">Cuentas usadas por el IntegrityGuard y por el desglose de Gastos Administrativos / RECPAM para que ninguna cuenta quede sin parametrizar.</div>
<div id="aux-lists-section"></div>

<details>
    <summary>Vista previa del JSON final</summary>
    <textarea id="json-preview" readonly></textarea>
    <button class="secondary small" id="btn-copy-json" style="margin-top:0.5rem;">Copiar JSON</button>
</details>

<div id="status-toast"></div>

<script>
    let config = __CONFIG_JSON__;
    const accountDesc = __ACCOUNT_DESC_JSON__;
    const activeAccounts = __ACTIVE_ACCOUNTS_JSON__;

    const AUX_LIST_META = {
        detailed_subaccts: ["Subcuentas detalladas de Gastos Administrativos", "Desglosa 5210202 (Gastos Administrativos) línea por línea para el Estado de Resultados."],
        r5_accts: ["R5 — Comisiones cobradas", "Comisiones y servicios cobrados, restados de Gastos de Personal en el cálculo de Gastos Operativos."],
        r6_accts: ["R6 — Comisiones y gastos de operación pagados", "Comisiones pagadas por servicios de terceros."],
        r7_accts: ["R7 — IIBB / Impuestos y tasas", "Ingresos Brutos, DReI, ITF, Tasas Municipales y Sellado."],
        r13_accts: ["R13 — Erogaciones extraordinarias", "Egresos extraordinarios fuera del giro normal del negocio."],
        r2_accts: ["R2 — Costo total de Orígenes de Terceros", "Usada para la conciliación RECPAM (diferencia Result Ajustados vs Result Sin Ajuste)."],
        manual_rubros_cuentas: ["Cuentas de balance / rubros manuales", "Patrimonio Neto, Bienes de Uso, Previsiones y demás cuentas de balance que no entran en ningún Ratio."]
    };

    const RESULTS_MAPPING_META = {
        tasas: "Tasas de Servicios Financieros",
        inversiones: "Resultados de Inversiones (FCI, Títulos)",
        comisiones_cobradas: "Comisiones y Servicios Cobrados",
        recupero: "Recupero de Ayuda Económica",
        costo_ahorro: "Costo de Ahorro Mutual",
        costo_pases: "Costo de Pases y Cauciones",
        comisiones_pagadas: "Comisiones y Gastos de Operación Pagados",
        personal: "Gastos de Personal",
        administracion: "Gastos de Administración y Servicios",
        amortizaciones: "Amortizaciones de Bienes de Uso",
        impuestos: "Impuestos y Tasas Municipales/Provinciales",
        incobrabilidad: "Cargos por Incobrabilidad"
    };

    function descOf(code) {
        return accountDesc[code] || null;
    }

    function allMappedPrefixes() {
        let prefixes = [];
        config.ratios.forEach(r => { prefixes.push(...r.numerador, ...r.denominador); });
        Object.values(config.results_mapping).forEach(list => prefixes.push(...list));
        Object.keys(AUX_LIST_META).forEach(key => prefixes.push(...(config[key] || [])));
        return prefixes.filter(p => p && p.length);
    }

    function computeOrphans() {
        const prefixes = allMappedPrefixes();
        return activeAccounts.filter(code => !prefixes.some(p => code.startsWith(p)));
    }

    function showStatus(msg, cls) {
        const el = document.getElementById("status-toast");
        el.textContent = msg;
        el.className = cls;
        el.style.display = "block";
        clearTimeout(showStatus._t);
        showStatus._t = setTimeout(() => { el.style.display = "none"; }, 5000);
    }

    function buildTargetOptions() {
        // Returns array of {label, get: fn returning array reference}
        const opts = [];
        config.ratios.forEach((r, i) => {
            opts.push({ label: `Ratio "${r.name}" → Numerador`, get: () => config.ratios[i].numerador });
            opts.push({ label: `Ratio "${r.name}" → Denominador`, get: () => config.ratios[i].denominador });
        });
        Object.keys(config.results_mapping).forEach(key => {
            opts.push({ label: `Estado Resultados → ${RESULTS_MAPPING_META[key] || key}`, get: () => config.results_mapping[key] });
        });
        Object.keys(AUX_LIST_META).forEach(key => {
            opts.push({ label: `Auxiliar → ${AUX_LIST_META[key][0]}`, get: () => config[key] });
        });
        return opts;
    }

    function renderOrphans() {
        const panel = document.getElementById("orphans-panel");
        const orphans = computeOrphans();
        if (orphans.length === 0) {
            panel.className = "ok";
            panel.innerHTML = `<strong>✓ Todo parametrizado.</strong> Las ${activeAccounts.length} cuentas activas de este mes están cubiertas por algún Ratio, agrupación o lista auxiliar.`;
            return;
        }
        panel.className = "bad";
        const targets = buildTargetOptions();
        const optionsHtml = targets.map((t, i) => `<option value="${i}">${t.label}</option>`).join("");
        panel.innerHTML = `<strong>⚠ ${orphans.length} cuenta(s) huérfana(s) activas este mes, sin parametrizar:</strong>` +
            orphans.map(code => `
                <div class="orphan-row">
                    <span class="code">${code}</span>
                    <span class="desc" style="color:var(--text-secondary);">${descOf(code) || "(sin descripción)"}</span>
                    <select data-orphan="${code}">${optionsHtml}</select>
                    <button class="small" data-add-orphan="${code}">Agregar</button>
                </div>
            `).join("");
        panel.querySelectorAll("[data-add-orphan]").forEach(btn => {
            btn.addEventListener("click", () => {
                const code = btn.getAttribute("data-add-orphan");
                const select = panel.querySelector(`select[data-orphan="${code}"]`);
                const target = targets[parseInt(select.value, 10)];
                const arr = target.get();
                if (!arr.includes(code)) arr.push(code);
                renderAll();
                showStatus(`Cuenta ${code} agregada a: ${target.label}`, "success");
            });
        });
    }

    function chipHtml(code, matchTerm) {
        const d = descOf(code);
        const isMatch = matchTerm && (code.includes(matchTerm) || (d && d.toLowerCase().includes(matchTerm)));
        return `<span class="chip${isMatch ? " match" : ""}">
            <span class="code">${code}</span>
            ${d ? `<span class="desc">${d}</span>` : ""}
            <button data-remove="${code}" title="Quitar">×</button>
        </span>`;
    }

    function renderChipList(container, arr, searchTerm) {
        const listEl = document.createElement("div");
        listEl.className = "chip-list";
        listEl.innerHTML = arr.map(code => chipHtml(code, searchTerm)).join("") || `<span style="color:var(--text-secondary); font-size:0.8rem;">(vacío)</span>`;
        listEl.querySelectorAll("[data-remove]").forEach(btn => {
            btn.addEventListener("click", () => {
                const code = btn.getAttribute("data-remove");
                const idx = arr.indexOf(code);
                if (idx >= 0) arr.splice(idx, 1);
                renderAll();
            });
        });
        container.appendChild(listEl);

        const addRow = document.createElement("div");
        addRow.className = "add-row";
        const inputId = "inp_" + Math.random().toString(36).slice(2);
        addRow.innerHTML = `
            <input type="text" list="dl_${inputId}" id="${inputId}" placeholder="Código de cuenta (ej: 5210202105)">
            <datalist id="dl_${inputId}">
                ${Object.entries(accountDesc).slice(0, 4000).map(([c, d]) => `<option value="${c}">${d}</option>`).join("")}
            </datalist>
            <button class="small secondary" data-add-to-input="${inputId}">+ Agregar</button>
        `;
        container.appendChild(addRow);
        const doAdd = () => {
            const input = document.getElementById(inputId);
            let val = input.value.trim();
            if (!val) return;
            // Si el usuario pegó "codigo - descripcion", nos quedamos con el código.
            val = val.split(/\s*[-–]\s*/)[0].trim();
            if (!arr.includes(val)) arr.push(val);
            renderAll();
        };
        addRow.querySelector("[data-add-to-input]").addEventListener("click", doAdd);
        addRow.querySelector("input").addEventListener("keydown", e => { if (e.key === "Enter") { e.preventDefault(); doAdd(); } });
    }

    function renderRatios(searchTerm) {
        const section = document.getElementById("ratios-section");
        section.innerHTML = `<div class="section-title">Ratios de Rentabilidad y Costo (TNA)</div>
            <div class="section-hint">Cada Ratio define un rubro: "numerador" son cuentas de Resultados (renta/costo), "denominador" son cuentas patrimoniales para el saldo promedio.</div>`;
        config.ratios.forEach((ratio, i) => {
            const card = document.createElement("div");
            card.className = "card";
            card.innerHTML = `
                <h3>
                    <input class="ratio-name-input" data-ratio-name="${i}" value="${ratio.name}">
                    <button class="danger small" data-del-ratio="${i}" style="margin-left:auto;">Eliminar Ratio</button>
                </h3>
                <div class="ratio-columns">
                    <div class="ratio-col">
                        <div class="field-label">Numerador (cuentas de Resultados)</div>
                        <div data-numerador="${i}"></div>
                    </div>
                    <div class="ratio-col">
                        <div class="field-label">Denominador (cuentas patrimoniales / Saldo Promedio)</div>
                        <div data-denominador="${i}"></div>
                    </div>
                </div>
            `;
            section.appendChild(card);
            card.querySelector(`[data-ratio-name="${i}"]`).addEventListener("change", e => {
                config.ratios[i].name = e.target.value;
            });
            card.querySelector(`[data-del-ratio="${i}"]`).addEventListener("click", () => {
                if (confirm(`¿Eliminar el ratio "${ratio.name}"? Esta acción no se puede deshacer.`)) {
                    config.ratios.splice(i, 1);
                    renderAll();
                }
            });
            renderChipList(card.querySelector(`[data-numerador="${i}"]`), config.ratios[i].numerador, searchTerm);
            renderChipList(card.querySelector(`[data-denominador="${i}"]`), config.ratios[i].denominador, searchTerm);
        });
        const newBtnRow = document.createElement("div");
        section.appendChild(newBtnRow);
    }

    function renderResultsMapping(searchTerm) {
        const section = document.getElementById("results-mapping-section");
        section.innerHTML = "";
        Object.keys(config.results_mapping).forEach(key => {
            const card = document.createElement("div");
            card.className = "card";
            card.innerHTML = `<h3>${RESULTS_MAPPING_META[key] || key} <span style="color:var(--text-secondary); font-weight:400; font-size:0.75rem;">(${key})</span></h3><div data-list="${key}"></div>`;
            section.appendChild(card);
            renderChipList(card.querySelector(`[data-list="${key}"]`), config.results_mapping[key], searchTerm);
        });
    }

    function renderAuxLists(searchTerm) {
        const section = document.getElementById("aux-lists-section");
        section.innerHTML = "";
        Object.keys(AUX_LIST_META).forEach(key => {
            const [title, hint] = AUX_LIST_META[key];
            const card = document.createElement("div");
            card.className = "card";
            card.innerHTML = `<h3>${title}</h3><div class="desc">${hint}</div><div data-list="${key}"></div>`;
            section.appendChild(card);
            if (!config[key]) config[key] = [];
            renderChipList(card.querySelector(`[data-list="${key}"]`), config[key], searchTerm);
        });
    }

    function updateJsonPreview() {
        document.getElementById("json-preview").value = JSON.stringify(config, null, 2);
    }

    function renderAll() {
        const searchTerm = document.getElementById("search").value.trim().toLowerCase();
        renderOrphans();
        renderRatios(searchTerm);
        renderResultsMapping(searchTerm);
        renderAuxLists(searchTerm);
        updateJsonPreview();
    }

    document.getElementById("search").addEventListener("input", renderAll);

    document.getElementById("btn-new-ratio").addEventListener("click", () => {
        const name = prompt("Nombre del nuevo Ratio (ej: 'Nuevo Instrumento'):");
        if (!name) return;
        config.ratios.push({ name, numerador: [], denominador: [] });
        renderAll();
    });

    document.getElementById("btn-copy-json").addEventListener("click", () => {
        navigator.clipboard.writeText(document.getElementById("json-preview").value);
        showStatus("JSON copiado al portapapeles.", "success");
    });

    document.getElementById("btn-save").addEventListener("click", async () => {
        const jsonStr = JSON.stringify(config, null, 2);
        if (window.showSaveFilePicker) {
            try {
                const handle = await window.showSaveFilePicker({
                    suggestedName: "mapping_config.json",
                    types: [{ description: "JSON", accept: { "application/json": [".json"] } }]
                });
                const writable = await handle.createWritable();
                await writable.write(jsonStr);
                await writable.close();
                showStatus("mapping_config.json guardado correctamente.", "success");
                return;
            } catch (e) {
                if (e.name === "AbortError") return;
                console.warn("File System Access API falló, se usa descarga.", e);
            }
        }
        const blob = new Blob([jsonStr], { type: "application/json" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url; a.download = "mapping_config.json";
        document.body.appendChild(a); a.click(); a.remove();
        URL.revokeObjectURL(url);
        showStatus("Se descargó mapping_config.json — reemplazá el archivo en la carpeta del proyecto.", "info");
    });

    renderAll();
</script>
</body>
</html>
"""

def generate_mapping_editor(config, account_descriptions, leaf_accounts, editor_path, report_month=""):
    print(f"Generando editor de mapeo de cuentas: {editor_path}")
    html = MAPPING_EDITOR_TEMPLATE
    html = html.replace("__REPORT_MONTH__", report_month or "el mes procesado")
    html = html.replace("__CONFIG_JSON__", json.dumps(config, ensure_ascii=False))
    html = html.replace("__ACCOUNT_DESC_JSON__", json.dumps(account_descriptions, ensure_ascii=False))
    html = html.replace("__ACTIVE_ACCOUNTS_JSON__", json.dumps(leaf_accounts, ensure_ascii=False))
    with open(editor_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Editor de mapeo guardado exitosamente: {editor_path}")

def append_to_historical_csv(csv_path, period, report_data):
    file_exists = os.path.exists(csv_path)
    
    # Extract main indicators for this period
    main_table = report_data["main_table"]
    
    row_aplic = next((r for r in main_table if r["row_num"] == 6), {})
    row_costo = next((r for r in main_table if r["row_num"] == 9), {})
    row_spread = next((r for r in main_table if r["row_num"] == 15), {})
    row_resultado = next((r for r in main_table if r["row_num"] == 34), {})
    row_rentabilidad = next((r for r in main_table if r["row_num"] == 38), {})
    
    # Safe float parser
    def to_float(val):
        if val is None or val == "SD" or val == "None" or val == "#REF!":
            return ""
        return float(val)

    data_dict = {
        "Periodo": period,
        "Tasa_Aplicaciones_TNA": to_float(row_aplic.get("tna")),
        "Costo_Fondeo_TNA": to_float(row_costo.get("tna")),
        "Spread_TNA": to_float(row_spread.get("tna")),
        "Resultado_Neto": to_float(row_resultado.get("ing_eg")),
        "Rentabilidad_Patrimonio": to_float(row_rentabilidad.get("ing_eg"))
    }
    
    headers = ["Periodo", "Tasa_Aplicaciones_TNA", "Costo_Fondeo_TNA", "Spread_TNA", "Resultado_Neto", "Rentabilidad_Patrimonio"]
    
    rows_to_write = []
    updated = False
    
    if file_exists:
        try:
            with open(csv_path, "r", encoding="utf-8") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    if row.get("Periodo") == period:
                        row.update({k: str(v) for k, v in data_dict.items()})
                        updated = True
                    rows_to_write.append(row)
        except Exception:
            pass
            
    if not updated:
        rows_to_write.append({k: str(v) for k, v in data_dict.items()})
        
    with open(csv_path, "w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=headers)
        writer.writeheader()
        for row in rows_to_write:
            cleaned_row = {k: row.get(k, "") for k in headers}
            writer.writerow(cleaned_row)
            
    print(f"Historical indicators persisted successfully in: {csv_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Genera el reporte financiero y actualiza el dashboard.")
    parser.add_argument("excel", nargs="?", default="junio 2026.xlsx", help="Archivo Excel del mes a procesar (ej: 'abril 2026.xlsx')")
    parser.add_argument("--dias", type=int, default=30, help="Días del mes (por defecto: 30)")
    
    args = parser.parse_args()
    
    excel_path = args.excel
    base_dir = os.path.dirname(os.path.abspath(excel_path)) or r"c:\Users\Usuario\AMCL"

    filename_without_ext = os.path.splitext(os.path.basename(excel_path))[0]
    excel_report_path = os.path.join(base_dir, f"Informe_{filename_without_ext.replace(' ', '_')}.xlsx")

    json_path = os.path.join(base_dir, "utilidades_data.json")
    html_path = os.path.join(base_dir, "dashboard.html")
    csv_path = os.path.join(base_dir, "historical_ratios.csv")
    mapping_editor_path = os.path.join(base_dir, "mapping_editor.html")

    report_data, config, leaf_accounts, account_descriptions = run_profitability_calculations(excel_path, dias_mes=args.dias)
    update_files(report_data, json_path, html_path)
    generate_excel_report(report_data, excel_report_path)
    generate_mapping_editor(config, account_descriptions, leaf_accounts, mapping_editor_path, report_data.get("report_month", ""))

    period = filename_without_ext.capitalize()
    append_to_historical_csv(csv_path, period, report_data)
    print(f"Proceso finalizado con éxito para '{excel_path}'!")
