import json
import openpyxl
import numpy as np

STATE = {
    "loaded": False,
    "filename": "",
    "level_label": "",
    "sheets": [],
    "sheet_data": {},
    "codes": [],
    "names": [],
    "code_to_idx": {},
    "Z_tot": None,
    "Z_imp": None,
    "Z_dom": None,
    "total_output": None,
    "value_added": None,
    "emp_comp": None,
    "op_surplus": None,
    "final_demand": None,
    "exports": None,
    "imports": None,
    "A_tot": None,
    "A_dom": None,
    "A_imp": None,
    "L_dom": None,
    "V_coef": None,
    "M_coef": None,
    "va_ratio": None,
    "dom_supply_ratio": None,
    "power_disp": None,
    "sens_disp": None,
}

SUMMARY_CODES = {
    "9090", "9111", "9112", "9121", "9122", "9131", "9132", "9140", "9190",
    "9290", "9310", "9321", "9322", "9329", "9331", "9332", "9390",
    "9590", "9610", "9621", "9622", "9630", "9690", "9790",
    "9801", "9802", "9811", "9812", "9819"
}


def _to_float(val):
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "")
    if s in ("", "-", "…", "nan", "None"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def _clean_str(val):
    if val is None:
        return ""
    return str(val).replace("\u3000", " ").replace("\n", " ").strip()


def _find_sheet(sheet_names, keyword):
    for name in sheet_names:
        if keyword in name:
            return name
    return None


def _parse_transaction_sheet(rows):
    header_code_row = rows[4]
    header_name_row = rows[5]

    col_codes = []
    col_names = []
    col_indices = []
    special_cols = {}

    for c_idx in range(2, len(header_code_row)):
        c_code = _clean_str(header_code_row[c_idx])
        c_name = _clean_str(header_name_row[c_idx]) if c_idx < len(header_name_row) else ""
        if not c_code:
            continue
        if c_code in SUMMARY_CODES:
            special_cols[c_code] = c_idx
        else:
            col_codes.append(c_code)
            col_names.append(c_name)
            col_indices.append(c_idx)

    n = len(col_codes)
    Z = np.zeros((n, n), dtype=np.float64)
    row_code_map = {code: i for i, code in enumerate(col_codes)}
    special_rows = {}

    for r_idx in range(6, len(rows)):
        r = rows[r_idx]
        if not r or len(r) < 2:
            continue
        r_code = _clean_str(r[0])
        if not r_code:
            continue
        if r_code in row_code_map:
            i = row_code_map[r_code]
            for j, c_idx in enumerate(col_indices):
                Z[i, j] = _to_float(r[c_idx]) if c_idx < len(r) else 0.0
            special_rows[f"ROW_{r_code}"] = r
        elif r_code in SUMMARY_CODES:
            special_rows[r_code] = r

    return col_codes, col_names, col_indices, Z, special_cols, special_rows


def _parse_coeff_sheet(rows, codes):
    header_code_row = rows[4]
    code_to_col = {}
    for c_idx in range(2, len(header_code_row)):
        c_code = _clean_str(header_code_row[c_idx])
        if c_code and c_code not in SUMMARY_CODES:
            code_to_col[c_code] = c_idx

    n = len(codes)
    mat = np.zeros((n, n), dtype=np.float64)
    code_to_row = {c: i for i, c in enumerate(codes)}

    for r_idx in range(6, len(rows)):
        r = rows[r_idx]
        if not r:
            continue
        r_code = _clean_str(r[0])
        if r_code in code_to_row:
            i = code_to_row[r_code]
            for j, c_code in enumerate(codes):
                c_idx = code_to_col.get(c_code)
                if c_idx is not None and c_idx < len(r):
                    mat[i, j] = _to_float(r[c_idx])
    return mat


def load_workbook_from_path(filepath, filename=""):
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    sheet_names = list(wb.sheetnames)

    raw_sheets = {}
    for sname in sheet_names:
        ws = wb[sname]
        raw_sheets[sname] = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()

    tot_sheet = _find_sheet(sheet_names, "총거래표")
    imp_sheet = _find_sheet(sheet_names, "수입거래표")
    dom_sheet = _find_sheet(sheet_names, "국산거래표")

    if not tot_sheet:
        raise ValueError("엑셀 파일에서 '총거래표' 시트를 찾을 수 없습니다. 한국은행 투입산출표 형식인지 확인하세요.")

    codes, names, col_indices, Z_tot, sp_cols, sp_rows = _parse_transaction_sheet(raw_sheets[tot_sheet])
    n = len(codes)
    if n == 0:
        raise ValueError("산업 부문 코드를 파싱하지 못했습니다.")

    Z_imp = _parse_transaction_sheet(raw_sheets[imp_sheet])[3] if imp_sheet else np.zeros((n, n))
    Z_dom = _parse_transaction_sheet(raw_sheets[dom_sheet])[3] if dom_sheet else (Z_tot - Z_imp)

    def extract_row_vec(code_key):
        r = sp_rows.get(code_key)
        if r is None:
            return np.zeros(n)
        return np.array([_to_float(r[c_idx]) if c_idx < len(r) else 0.0 for c_idx in col_indices])

    total_output = extract_row_vec("9790")
    value_added = extract_row_vec("9690")
    emp_comp = extract_row_vec("9610")
    op_surplus = extract_row_vec("9621")

    def extract_col_vec(col_key):
        c_idx = sp_cols.get(col_key)
        vec = np.zeros(n)
        if c_idx is None:
            return vec
        for i, code in enumerate(codes):
            r = sp_rows.get(f"ROW_{code}")
            if r is not None and c_idx < len(r):
                vec[i] = _to_float(r[c_idx])
        return vec

    final_demand = extract_col_vec("9190")
    exports = extract_col_vec("9140")
    imports = extract_col_vec("9329")

    safe_x = np.where(total_output > 0, total_output, 1.0)
    A_tot = Z_tot / safe_x[np.newaxis, :]
    A_dom = Z_dom / safe_x[np.newaxis, :]
    A_imp = Z_imp / safe_x[np.newaxis, :]

    va_ratio = np.where(total_output > 0, value_added / safe_x, 0.0)

    prod_ind_sheet = _find_sheet(sheet_names, "생산유발계수")
    if prod_ind_sheet:
        L_dom = _parse_coeff_sheet(raw_sheets[prod_ind_sheet], codes)
    else:
        L_dom = np.linalg.inv(np.eye(n) - A_dom)

    va_ind_sheet = _find_sheet(sheet_names, "부가가치유발계수")
    if va_ind_sheet:
        V_coef = _parse_coeff_sheet(raw_sheets[va_ind_sheet], codes)
    else:
        V_coef = np.diag(va_ratio) @ L_dom

    imp_ind_sheet = _find_sheet(sheet_names, "수입유발계수")
    if imp_ind_sheet:
        M_coef = _parse_coeff_sheet(raw_sheets[imp_ind_sheet], codes)
    else:
        M_coef = A_imp @ L_dom

    total_supply = total_output + imports
    dom_supply_ratio = np.where(total_supply > 0, total_output / total_supply, 1.0)

    col_sums = L_dom.sum(axis=0)
    row_sums = L_dom.sum(axis=1)
    mean_mult = float(col_sums.mean()) if n > 0 else 1.0
    power_disp = col_sums / mean_mult
    sens_disp = row_sums / mean_mult

    if n <= 40:
        level_label = f"통합대분류 ({n}개 산업 부문)"
    elif n <= 100:
        level_label = f"통합중분류 ({n}개 산업 부문)"
    elif n <= 200:
        level_label = f"통합소분류 ({n}개 산업 부문)"
    else:
        level_label = f"기본부문 ({n}개 산업 부문)"

    STATE.update({
        "loaded": True,
        "filename": filename,
        "level_label": level_label,
        "sheets": sheet_names,
        "sheet_data": raw_sheets,
        "codes": codes,
        "names": names,
        "code_to_idx": {c: i for i, c in enumerate(codes)},
        "Z_tot": Z_tot,
        "Z_imp": Z_imp,
        "Z_dom": Z_dom,
        "total_output": total_output,
        "value_added": value_added,
        "emp_comp": emp_comp,
        "op_surplus": op_surplus,
        "final_demand": final_demand,
        "exports": exports,
        "imports": imports,
        "A_tot": A_tot,
        "A_dom": A_dom,
        "A_imp": A_imp,
        "L_dom": L_dom,
        "V_coef": V_coef,
        "M_coef": M_coef,
        "va_ratio": va_ratio,
        "dom_supply_ratio": dom_supply_ratio,
        "power_disp": power_disp,
        "sens_disp": sens_disp,
    })

    sectors = [{"code": c, "name": nm} for c, nm in zip(codes, names)]
    return json.dumps({
        "filename": filename,
        "level_label": level_label,
        "sector_count": n,
        "sheets": sheet_names,
        "sectors": sectors,
        "total_economy_output": float(total_output.sum()),
        "total_economy_va": float(value_added.sum()),
    }, ensure_ascii=False)


def get_sheet_preview(sheet_name):
    rows = STATE["sheet_data"].get(sheet_name, [])
    preview = []
    for r in rows[:25]:
        preview.append(["" if v is None else str(v) for v in r[:15]])
    return json.dumps({"sheet": sheet_name, "rows": preview}, ensure_ascii=False)


def get_sector_profile(code):
    idx = STATE["code_to_idx"][code]
    codes = STATE["codes"]
    names = STATE["names"]

    col_inputs = STATE["Z_dom"][:, idx]
    top_in_idx = np.argsort(col_inputs)[::-1][:5]
    top_inputs = [
        {"code": codes[i], "name": names[i], "amount": float(col_inputs[i]), "coef": float(STATE["A_dom"][i, idx])}
        for i in top_in_idx if col_inputs[i] > 0
    ]

    row_outputs = STATE["Z_dom"][idx, :]
    top_out_idx = np.argsort(row_outputs)[::-1][:5]
    top_outputs = [
        {"code": codes[j], "name": names[j], "amount": float(row_outputs[j])}
        for j in top_out_idx if row_outputs[j] > 0
    ]

    return json.dumps({
        "code": code,
        "name": names[idx],
        "total_output": float(STATE["total_output"][idx]),
        "value_added": float(STATE["value_added"][idx]),
        "va_ratio_pct": float(STATE["va_ratio"][idx] * 100.0),
        "dom_supply_ratio_pct": float(STATE["dom_supply_ratio"][idx] * 100.0),
        "exports": float(STATE["exports"][idx]),
        "imports": float(STATE["imports"][idx]),
        "prod_multiplier": float(STATE["L_dom"][:, idx].sum()),
        "va_multiplier": float(STATE["V_coef"][:, idx].sum()),
        "imp_multiplier": float(STATE["M_coef"][:, idx].sum()),
        "power_disp": float(STATE["power_disp"][idx]),
        "sens_disp": float(STATE["sens_disp"][idx]),
        "top_inputs": top_inputs,
        "top_outputs": top_outputs,
    }, ensure_ascii=False)


def _compute_impact(delta_y):
    delta_x = STATE["L_dom"] @ delta_y
    delta_va = STATE["va_ratio"] * delta_x
    delta_imp = (STATE["A_imp"] @ delta_x)

    order = np.argsort(delta_x)[::-1]
    breakdown = []
    for idx in order[:20]:
        if abs(delta_x[idx]) < 1e-6:
            continue
        breakdown.append({
            "code": STATE["codes"][idx],
            "name": STATE["names"][idx],
            "prod_effect": float(delta_x[idx]),
            "va_effect": float(delta_va[idx]),
            "imp_effect": float(delta_imp[idx]),
        })

    total_shock = float(delta_y.sum())
    tot_prod = float(delta_x.sum())
    tot_va = float(delta_va.sum())
    tot_imp = float(delta_imp.sum())

    return {
        "total_shock": total_shock,
        "total_prod_effect": tot_prod,
        "total_va_effect": tot_va,
        "total_imp_effect": tot_imp,
        "eff_prod_mult": (tot_prod / total_shock) if total_shock != 0 else 0.0,
        "eff_va_mult": (tot_va / total_shock) if total_shock != 0 else 0.0,
        "eff_imp_mult": (tot_imp / total_shock) if total_shock != 0 else 0.0,
        "breakdown": breakdown,
    }


def simulate_single_shock(code, amount, mode="domestic"):
    n = len(STATE["codes"])
    idx = STATE["code_to_idx"][code]
    delta_y = np.zeros(n, dtype=np.float64)

    if mode == "total":
        dom_ratio = float(STATE["dom_supply_ratio"][idx])
        direct_import = amount * (1.0 - dom_ratio)
        delta_y[idx] = amount * dom_ratio
        res = _compute_impact(delta_y)
        res["total_shock"] = float(amount)
        res["total_imp_effect"] += direct_import
        res["eff_prod_mult"] = res["total_prod_effect"] / amount if amount else 0.0
        res["eff_va_mult"] = res["total_va_effect"] / amount if amount else 0.0
        res["eff_imp_mult"] = res["total_imp_effect"] / amount if amount else 0.0
    else:
        delta_y[idx] = float(amount)
        res = _compute_impact(delta_y)

    res["target_code"] = code
    res["target_name"] = STATE["names"][idx]
    res["mode"] = mode
    return json.dumps(res, ensure_ascii=False)


def simulate_multi_shock(items_json):
    items = json.loads(items_json)
    n = len(STATE["codes"])
    delta_y = np.zeros(n, dtype=np.float64)
    for item in items:
        idx = STATE["code_to_idx"].get(item["code"])
        if idx is not None:
            delta_y[idx] += float(item["amount"])
    res = _compute_impact(delta_y)
    return json.dumps(res, ensure_ascii=False)


def get_linkage_ranking():
    n = len(STATE["codes"])
    rows = []
    for i in range(n):
        p = float(STATE["power_disp"][i])
        s = float(STATE["sens_disp"][i])
        if p >= 1.0 and s >= 1.0:
            category = "중간수요적 제조업형 (전·후방 모두 높음)"
        elif p >= 1.0 and s < 1.0:
            category = "최종수요적 제조업형 (후방연쇄 높음)"
        elif p < 1.0 and s >= 1.0:
            category = "중간수요적 원시·기초산업형 (전방연쇄 높음)"
        else:
            category = "최종수요적 기초·서비스형 (전·후방 모두 낮음)"

        rows.append({
            "code": STATE["codes"][i],
            "name": STATE["names"][i],
            "prod_mult": float(STATE["L_dom"][:, i].sum()),
            "va_mult": float(STATE["V_coef"][:, i].sum()),
            "power_disp": p,
            "sens_disp": s,
            "category": category,
        })

    rows.sort(key=lambda x: x["power_disp"], reverse=True)
    return json.dumps({"rows": rows}, ensure_ascii=False)
