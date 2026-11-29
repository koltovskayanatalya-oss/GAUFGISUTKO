# -*- coding: utf-8 -*-
"""
A5_scientific_validation_and_milp.py

Независимая научная верификация модели, факторный эксперимент 2x2 (вкл. S1_cap),
глобальные оптимумы LP/MILP (S5_opt одноплечевой и S5_opt_2leg двухплечевой),
экспорт построчных назначений и нагрузок ОИ, парная и маргинальная оценка
неопределённости (Монте-Карло N=1000 в режимах cal и строго нормированном model),
а также обоснованные операционные метрики (время хода, затраты магистрального плеча,
выбросы CO2, сезонность).

Запуск (QGIS Python 3.12 с scipy/numpy/pandas):
  python-qgis-ltr.bat A5_scientific_validation_and_milp.py
"""
import os
import sqlite3
import sys
import time
from pathlib import Path
import numpy as np
import pandas as pd
from scipy.optimize import linprog
from scipy.sparse import csr_matrix
from scipy.sparse.csgraph import dijkstra
from scipy.stats import pearsonr

sys.stdout.reconfigure(encoding="utf-8")

_REPO = Path(os.environ.get("GAU_REPO_DIR", Path(__file__).resolve().parents[2]))
if str(_REPO) not in sys.path:
    sys.path.insert(0, str(_REPO))
from config import ANALYSIS_DIR, GRAPH_GPKG, ROUTING_GPKG  # noqa: E402

AN_DIR = str(ANALYSIS_DIR)

STREAM_SHORT = {
    "Для совместного накопления ТКО": "СТКО",
    "Для раздельного накопления ТКО": "РТКО",
    "Для крупногабаритных отходов": "КГО",
}


def run_cv_and_percapita():
    """1. Независимая out-of-sample (15/8) кросс-валидация, душевой эталон и Коряжма."""
    print("[1/5] Out-of-sample (15/8) кросс-валидация и душевой анализ...", flush=True)
    df_ref = pd.read_csv(os.path.join(AN_DIR, "reference_official_by_mo.csv"))
    df_mo = pd.read_csv(os.path.join(AN_DIR, "A3_final_by_mo.csv"))

    m = df_mo.merge(df_ref, on="МО", how="left")
    m["kg_per_cap_ref"] = m["official_t"] * 1000.0 / m["population"]
    m["kg_per_cap_cal"] = m["mass_cal_t"] * 1000.0 / m["population"]
    m["kg_per_cap_model"] = m["mass_model_t"] * 1000.0 / m["population"]
    m["rel_err_cal_pct"] = (m["mass_cal_t"] - m["official_t"]) / m["official_t"] * 100.0
    m.to_csv(os.path.join(AN_DIR, "A5_cv_and_percapita.csv"), index=False, encoding="utf-8-sig", lineterminator="\n")

    no_kor = m[m["МО"] != 'Городской округ "Коряжма"'].copy().reset_index(drop=True)
    rng = np.random.default_rng(42)

    cv_records = []
    for sub_name, sub_df in [("Все 23 МО", m), ("Без Коряжмы (22 МО)", no_kor)]:
        r_raw, _ = pearsonr(sub_df["mass_cal_t"], sub_df["official_t"])
        mae_raw = np.mean(np.abs(sub_df["mass_cal_t"] - sub_df["official_t"]))
        mape_raw = np.mean(np.abs(sub_df["mass_cal_t"] - sub_df["official_t"]) / sub_df["official_t"]) * 100.0

        n = len(sub_df)
        n_train = max(14, int(round(n * 15 / 23)))
        maes_cv, mapes_cv, r_cv = [], [], []
        for _ in range(500):
            idx = rng.permutation(n)
            tr, te = sub_df.iloc[idx[:n_train]], sub_df.iloc[idx[n_train:]]
            k_glob = tr["official_t"].sum() / tr["mass_cal_t"].sum()
            pred = te["mass_cal_t"] * k_glob
            maes_cv.append(np.mean(np.abs(pred - te["official_t"])))
            mapes_cv.append(np.mean(np.abs(pred - te["official_t"]) / te["official_t"]) * 100.0)
            if te["official_t"].std() > 0 and pred.std() > 0:
                r_cv.append(pearsonr(pred, te["official_t"])[0])
        cv_records.append({
            "Выборка": sub_name,
            "n_MO": n,
            "r_raw_cal": round(float(r_raw), 4),
            "MAE_raw_t": round(float(mae_raw), 1),
            "MAPE_raw_pct": round(float(mape_raw), 1),
            "CV_MAE_mean_t": round(float(np.mean(maes_cv)), 1),
            "CV_MAE_p95_t": round(float(np.percentile(maes_cv, 95)), 1),
            "CV_MAPE_mean_pct": round(float(np.mean(mapes_cv)), 1),
            "CV_r_median": round(float(np.median(r_cv)), 4),
        })

    reg_per_cap = 318296.99 * 1000.0 / df_ref["population"].sum()
    kor_pop = float(df_ref.loc[df_ref["МО"] == 'Городской округ "Коряжма"', "population"].iloc[0])
    kor_off = float(df_ref.loc[df_ref["МО"] == 'Городской округ "Коряжма"', "official_t"].iloc[0])
    kor_pop_est = kor_pop * reg_per_cap / 1000.0

    df_cv = pd.DataFrame(cv_records)
    df_cv.to_csv(os.path.join(AN_DIR, "A5_cv_summary.csv"), index=False, encoding="utf-8-sig", lineterminator="\n")
    print(df_cv.to_string(index=False))
    print(f"  Душевой ориентир: {reg_per_cap:.1f} кг/чел*год | Коряжма нас*норм={kor_pop_est:.1f} т vs реестр {kor_off:.1f} т ({(kor_pop_est-kor_off)/kor_off*100:+.1f}%)")
    return df_cv


def run_factorial_and_milp(con_r, con_g):
    """2. Факторный план 2x2 (S0, S1, S2, S1_cap) + LP-оптимумы S5_opt и S5_opt_2leg + экспорт назначений."""
    print("\n[2/5] Факторный эксперимент 2x2, S5_opt (1-пл.) и S5_opt_2leg (2-пл.)...", flush=True)
    dem = pd.read_sql(
        'SELECT fid AS demand_fid, "Идентификатор" AS mno_id, "Муниципальное образование" AS mo_name, '
        'np_clean, "_Тип контейнера (бункера)" AS stream_raw, mass_model_t, mass_cal_t, mass_cal_cap_t '
        'FROM mno_demand',
        con_r,
    )
    dem["stream"] = dem["stream_raw"].map(STREAM_SHORT).fillna("СТКО")
    fac_act = pd.read_sql(
        "SELECT facility_id, reg_num, name, routing_role, allowed_streams, power_year_t, rest_cap_t "
        "FROM infrastructure_active WHERE routing_role IN ('disposal','transfer','processing','recycling')",
        con_r,
    )
    od = pd.read_sql("SELECT mno_id, facility_id, routing_role, dist_net_km, travel_time_min, unpaved_km FROM od_matrix", con_g)
    asg_s0 = pd.read_sql("SELECT demand_fid, leg1_facility_id, leg2_facility_id, total_km, route_status FROM scenario_assignments WHERE scenario_id='S0'", con_r)
    asg_s1 = pd.read_sql("SELECT demand_fid, leg1_facility_id, leg1_role, leg2_facility_id, leg1_km, leg2_km, total_km, route_status FROM scenario_assignments WHERE scenario_id='S1'", con_r)

    caps = {}
    for _, r in fac_act.iterrows():
        c_vals = [float(x) for x in (r["power_year_t"], r["rest_cap_t"]) if pd.notna(x) and float(x) > 0]
        caps[r["facility_id"]] = min(c_vals) if c_vals else 1e18

    edges = pd.read_sql("SELECT u_node, v_node, length_km FROM road_edges", con_g)
    sf = pd.read_sql("SELECT facility_id, reg_num, name, routing_role, comp_id, u_node, v_node, frac, edge_len_km FROM snapped_facilities", con_g)
    best = {}
    max_n = int(max(edges.u_node.max(), edges.v_node.max()))
    for r in edges.itertuples():
        u, v = int(r.u_node), int(r.v_node)
        a, b = (u, v) if u < v else (v, u)
        w = float(r.length_km)
        if (a, b) not in best or w < best[(a, b)]:
            best[(a, b)] = w
    n_p = len(best)
    ri = np.empty(n_p * 2, dtype=np.int32)
    ci = np.empty(n_p * 2, dtype=np.int32)
    wi = np.empty(n_p * 2, dtype=np.float64)
    for k, ((a, b), w) in enumerate(best.items()):
        ri[2 * k], ci[2 * k], wi[2 * k] = a, b, w
        ri[2 * k + 1], ci[2 * k + 1], wi[2 * k + 1] = b, a, w
    W = csr_matrix((wi, (ri, ci)), shape=(max_n + 1, max_n + 1))
    ep_nodes = sorted(set(sf.u_node.astype(int)) | set(sf.v_node.astype(int)))
    ep_idx = {nid: i for i, nid in enumerate(ep_nodes)}
    dmat = dijkstra(W, directed=False, indices=ep_nodes)

    disp_sf = sf[sf["routing_role"] == "disposal"].to_dict("records")
    non_disp_sf = sf[sf["routing_role"] != "disposal"].to_dict("records")
    disp_fids = [x["facility_id"] for x in disp_sf]
    fac_to_disp = {}
    for f1 in non_disp_sf:
        for f2 in disp_sf:
            if int(f1["comp_id"]) != int(f2["comp_id"]):
                continue
            u1, v1, fr1, l1 = int(f1["u_node"]), int(f1["v_node"]), float(f1["frac"]), float(f1["edge_len_km"])
            u2, v2, fr2, l2 = int(f2["u_node"]), int(f2["v_node"]), float(f2["frac"]), float(f2["edge_len_km"])
            d_min = min(
                fr1 * l1 + dmat[ep_idx[u1], u2] + fr2 * l2,
                fr1 * l1 + dmat[ep_idx[u1], v2] + (1 - fr2) * l2,
                (1 - fr1) * l1 + dmat[ep_idx[v1], u2] + fr2 * l2,
                (1 - fr1) * l1 + dmat[ep_idx[v1], v2] + (1 - fr2) * l2,
            )
            if np.isfinite(d_min):
                fac_to_disp[(f1["facility_id"], f2["facility_id"])] = float(d_min)

    fac_info = fac_act.set_index("facility_id").to_dict("index")
    od_disp = od[od["routing_role"] == "disposal"].sort_values(["mno_id", "dist_net_km"])
    od_all = od.sort_values(["mno_id", "dist_net_km"])
    cand_disp = {mid: list(zip(g.facility_id, g.dist_net_km)) for mid, g in od_disp.groupby("mno_id")}
    cand_all = {mid: list(zip(g.facility_id, g.routing_role, g.dist_net_km)) for mid, g in od_all.groupby("mno_id")}

    def allowed(st, sstr):
        return bool(sstr) and st in [x.strip() for x in str(sstr).split(";")]

    # --- S1_cap (жадная 2-плечевая с лимитами ВСЕХ ролей) с сохранением построчных назначений ---
    used_cap = {fid: 0.0 for fid in caps}
    rows_s1c = dem.to_dict("records")

    def score_row(r):
        dl = cand_disp.get(r["mno_id"], [])
        if len(dl) == 0:
            return 1e18
        if len(dl) == 1:
            return 1e12
        return dl[1][1] - dl[0][1]

    rows_s1c.sort(key=score_row, reverse=True)
    s1c_assign = []
    s1c_proc_total = 0.0
    s1c_proc_arch = 0.0
    s1c_tkm = 0.0
    arch_proc_ids = set(fac_act[fac_act["reg_num"].isin(["1-0137-29", "1-0039-29"])]["facility_id"])

    for r in rows_s1c:
        mid, st, mass = r["mno_id"], r["stream"], float(r["mass_model_t"])
        cands = cand_all.get(mid, [])
        dlist = cand_disp.get(mid, [])
        if not cands:
            s1c_assign.append((r["demand_fid"], mid, r["mo_name"], st, mass, None, None, 0.0, 0.0, 0.0, "isolated_no_graph_link"))
            continue
        disp_km = dlist[0][1] if dlist else 1e18
        chosen = None
        for fid, role, km in cands:
            if not (allowed(st, fac_info[fid]["allowed_streams"]) or (st == "РТКО" and role == "disposal")):
                continue
            if role == "transfer" and km <= 25.0 and (disp_km > 1e12 or km <= 0.45 * disp_km):
                if used_cap[fid] + mass <= caps[fid] + 1e-6:
                    if not dlist:
                        used_cap[fid] += mass
                        chosen = (fid, None, km, 0.0, role, "routed_island_local_only")
                        break
                    c2 = sorted([(fac_to_disp[(fid, d)], d) for d in disp_fids if (fid, d) in fac_to_disp])
                    for km2, dfid in c2:
                        if used_cap[dfid] + mass <= caps[dfid] + 1e-6:
                            used_cap[fid] += mass
                            used_cap[dfid] += mass
                            chosen = (fid, dfid, km, km2, role, "routed_2leg_transfer")
                            break
                    if chosen:
                        break
            elif role in ("processing", "recycling") and (km <= 30.0 or disp_km > 1e12):
                if used_cap[fid] + mass <= caps[fid] + 1e-6:
                    if not dlist:
                        used_cap[fid] += mass
                        chosen = (fid, None, km, 0.0, role, "routed_island_local_only")
                        break
                    c2 = sorted([(fac_to_disp[(fid, d)], d) for d in disp_fids if (fid, d) in fac_to_disp])
                    for km2, dfid in c2:
                        if used_cap[dfid] + mass <= caps[dfid] + 1e-6:
                            used_cap[fid] += mass
                            used_cap[dfid] += mass
                            chosen = (fid, dfid, km, km2, role, "routed_2leg_processing")
                            break
                    if chosen:
                        break
            elif role == "disposal":
                if used_cap[fid] + mass <= caps[fid] + 1e-6:
                    used_cap[fid] += mass
                    chosen = (fid, fid, km, 0.0, role, "routed_direct")
                    break
        if chosen is None and dlist:
            for dfid, km in dlist:
                if used_cap[dfid] + mass <= caps[dfid] + 1e-6:
                    used_cap[dfid] += mass
                    chosen = (dfid, dfid, km, 0.0, "disposal", "routed_redirected_cap")
                    break
        if chosen is None and dlist:
            dfid, km = dlist[0]
            used_cap[dfid] += mass
            chosen = (dfid, dfid, km, 0.0, "disposal", "routed_fallback")
        elif chosen is None:
            fid, role, km = cands[0]
            used_cap[fid] += mass
            chosen = (fid, None, km, 0.0, role, "routed_island_local_only")
        fid1, dfid, km1, km2, rl, rstat = chosen
        tkm = mass * (km1 + km2)
        s1c_tkm += tkm
        if rl in ("processing", "recycling"):
            s1c_proc_total += mass
        if fid1 in arch_proc_ids:
            s1c_proc_arch += mass
        s1c_assign.append((r["demand_fid"], mid, r["mo_name"], st, mass, fid1, dfid, km1, km2, tkm, rstat))

    df_s1c_asg = pd.DataFrame(s1c_assign, columns=["demand_fid", "mno_id", "mo_name", "stream", "mass_model_t", "leg1_facility_id", "leg2_facility_id", "leg1_km", "leg2_km", "tkm_model", "route_status"])
    df_s1c_asg["scenario_id"] = "S1_cap"
    s1c_overloads = sum(1 for fid in disp_fids if used_cap[fid] > caps[fid] + 1.0)

    # --- S5_opt (LP релаксация 1 плечо: минимум t*km на 9800 материковых МНО при лимитах disposal) ---
    asg_s0_map = asg_s0.set_index("demand_fid")["route_status"].to_dict()
    dem_routable = dem[dem["demand_fid"].map(asg_s0_map) == "routed_direct"].copy()
    mno_mass = dem_routable.groupby("mno_id", as_index=False)["mass_model_t"].sum()
    mno_mass = mno_mass[mno_mass["mass_model_t"] > 0].reset_index(drop=True)
    disp_ids = sorted(disp_fids)
    disp_idx = {fid: j for j, fid in enumerate(disp_ids)}
    mno_idx = {mid: i for i, mid in enumerate(mno_mass["mno_id"])}

    od_lp = od[(od["routing_role"] == "disposal") & (od["mno_id"].isin(mno_idx))].copy().reset_index(drop=True)
    od_lp["i"] = od_lp["mno_id"].map(mno_idx)
    od_lp["j"] = od_lp["facility_id"].map(disp_idx)

    n_vars = len(od_lp)
    n_mno = len(mno_mass)
    n_disp = len(disp_ids)
    c_obj = od_lp["dist_net_km"].to_numpy()
    e_idx = np.arange(n_vars)
    A_eq = csr_matrix((np.ones(n_vars), (od_lp["i"].to_numpy(), e_idx)), shape=(n_mno, n_vars))
    b_eq = mno_mass["mass_model_t"].to_numpy()
    A_ub = csr_matrix((np.ones(n_vars), (od_lp["j"].to_numpy(), e_idx)), shape=(n_disp, n_vars))
    b_ub = np.array([caps[fid] for fid in disp_ids], dtype=np.float64)

    res_lp = linprog(c=c_obj, A_ub=A_ub, b_ub=b_ub, A_eq=A_eq, b_eq=b_eq, bounds=(0, None), method="highs")
    assert res_lp.success, f"LP1 failed: {res_lp.message}"
    od_lp["flow_t"] = res_lp.x
    nz1 = od_lp[od_lp["flow_t"] > 1e-6].copy()
    isl_tkm = float(asg_s0[asg_s0["route_status"] == "routed_island_local_only"].merge(dem[["demand_fid", "mass_model_t"]], on="demand_fid").eval("total_km * mass_model_t").sum())
    w_s5_opt = float(res_lp.fun) + isl_tkm

    # Сформируем построчную таблицу S5_opt (распределение по доле потока МНО для проверяемости)
    mno_main = nz1.sort_values(["mno_id", "flow_t"], ascending=[True, False]).groupby("mno_id").first().reset_index()
    mno_primary = dict(zip(mno_main["mno_id"], zip(mno_main["facility_id"], mno_main["dist_net_km"])))
    s5_asg = []
    s0_idx = asg_s0.set_index("demand_fid")
    for r in dem.itertuples():
        st0 = s0_idx.loc[r.demand_fid, "route_status"]
        if st0 == "routed_direct" and r.mno_id in mno_primary:
            fid, km = mno_primary[r.mno_id]
            s5_asg.append((r.demand_fid, r.mno_id, r.mo_name, r.stream, r.mass_model_t, fid, fid, km, 0.0, r.mass_model_t * km, "routed_lp_opt_1leg"))
        elif st0 == "routed_island_local_only":
            f1 = s0_idx.loc[r.demand_fid, "leg1_facility_id"]
            km = float(s0_idx.loc[r.demand_fid, "total_km"])
            s5_asg.append((r.demand_fid, r.mno_id, r.mo_name, r.stream, r.mass_model_t, f1, None, km, 0.0, r.mass_model_t * km, "routed_island_local_only"))
        else:
            s5_asg.append((r.demand_fid, r.mno_id, r.mo_name, r.stream, r.mass_model_t, None, None, 0.0, 0.0, 0.0, st0))
    df_s5_asg = pd.DataFrame(s5_asg, columns=["demand_fid", "mno_id", "mo_name", "stream", "mass_model_t", "leg1_facility_id", "leg2_facility_id", "leg1_km", "leg2_km", "tkm_model", "route_status"])
    df_s5_asg["scenario_id"] = "S5_opt"

    # --- S5_opt_2leg: Глобальный LP оптимум 2-плечевой сети с обязательной полной загрузкой сортировки (processing >= 79 200 т) и лимитами ВСЕХ ОИ ---
    # Разрешаем для каждого материкового МНО прямые дуги (i -> d) И 2-плечевые дуги (i -> m -> d), где m в радиусе 25/30 км (и сортировка Архангельска >= 79 200 т).
    arcs2 = []
    # Прямые дуги
    for row in od_lp.itertuples():
        arcs2.append((row.mno_id, row.facility_id, row.facility_id, float(row.dist_net_km), 0.0, "direct"))
    # 2-плечевые дуги через transfer/processing в пределах 30 км (или 25 км для МПС)
    od_inter = od[(od["routing_role"].isin(["transfer", "processing"])) & (od["mno_id"].isin(mno_idx)) & (od["dist_net_km"] <= 30.0)].copy()
    best_disp_per_mno = od_lp.groupby("mno_id")["dist_net_km"].min().to_dict()
    for row in od_inter.itertuples():
        if row.routing_role == "transfer":
            if row.dist_net_km > 25.0 or row.dist_net_km > 0.45 * best_disp_per_mno.get(row.mno_id, 1e18):
                continue
        # Ближайший и 2-й ближайший disposal от этого m
        d_from_m = sorted([(fac_to_disp[(row.facility_id, d)], d) for d in disp_ids if (row.facility_id, d) in fac_to_disp])[:3]
        for km2, dfid in d_from_m:
            arcs2.append((row.mno_id, row.facility_id, dfid, float(row.dist_net_km), km2, row.routing_role))

    df_a2 = pd.DataFrame(arcs2, columns=["mno_id", "leg1_fid", "disp_fid", "km1", "km2", "arc_role"])
    df_a2["cost_km"] = df_a2["km1"] + df_a2["km2"]
    df_a2["i"] = df_a2["mno_id"].map(mno_idx)
    all_fac_ids = sorted(caps.keys())
    all_fac_idx = {fid: j for j, fid in enumerate(all_fac_ids)}

    n_v2 = len(df_a2)
    e2 = np.arange(n_v2)
    A_eq2 = csr_matrix((np.ones(n_v2), (df_a2["i"].to_numpy(), e2)), shape=(n_mno, n_v2))
    # Ограничения мощности: на intermediate (leg1 != disp) И на disposal (disp)
    ub_rows, ub_cols, ub_vals = [], [], []
    for idx_v, r in enumerate(df_a2.itertuples()):
        j_d = all_fac_idx[r.disp_fid]
        ub_rows.append(j_d); ub_cols.append(idx_v); ub_vals.append(1.0)
        if r.leg1_fid != r.disp_fid:
            j_m = all_fac_idx[r.leg1_fid]
            ub_rows.append(j_m); ub_cols.append(idx_v); ub_vals.append(1.0)
    # Плюс обязательная загрузка Архангельской обработки >= 79 200 т (минус знак -sum <= -79200)
    proc_mask = df_a2["leg1_fid"].isin(arch_proc_ids).to_numpy()
    p_cols = np.where(proc_mask)[0]
    ub_rows.extend([len(all_fac_ids)] * len(p_cols))
    ub_cols.extend(p_cols.tolist())
    ub_vals.extend([-1.0] * len(p_cols))

    A_ub2 = csr_matrix((ub_vals, (ub_rows, ub_cols)), shape=(len(all_fac_ids) + 1, n_v2))
    b_ub2 = np.array([caps[fid] for fid in all_fac_ids] + [-79200.0], dtype=np.float64)
    res_lp2 = linprog(c=df_a2["cost_km"].to_numpy(), A_ub=A_ub2, b_ub=b_ub2, A_eq=A_eq2, b_eq=b_eq, bounds=(0, None), method="highs")
    assert res_lp2.success, f"LP2 failed: {res_lp2.message}"
    df_a2["flow_t"] = res_lp2.x
    w_s5_opt_2leg = float(res_lp2.fun) + isl_tkm
    proc_2leg_opt = float(df_a2.loc[df_a2["arc_role"] == "processing", "flow_t"].sum()) + 120.0  # +120 Соловки

    # Сохраняем агрегированные нагрузки ОИ для S1_cap, S5_opt и S5_opt_2leg
    fac_loads = []
    # S1_cap loads
    for fid in sorted(fac_info.keys()):
        l_s1c = float(df_s1c_asg.loc[(df_s1c_asg["leg1_facility_id"] == fid) | (df_s1c_asg["leg2_facility_id"] == fid), "mass_model_t"].sum())
        l_lp1 = float(od_lp.loc[od_lp["facility_id"] == fid, "flow_t"].sum())
        l_lp2 = float(df_a2.loc[(df_a2["leg1_fid"] == fid) | (df_a2["disp_fid"] == fid), "flow_t"].sum())
        if fid == fac_act.loc[fac_act["reg_num"] == "2-0034-29", "facility_id"].iloc[0]:
            l_lp1 += 109.5  # Соловки в базовом S0/S2 (или 120 в S1)
            l_lp2 += 120.0
        fac_loads.append({
            "facility_id": fid,
            "reg_num": fac_info[fid]["reg_num"],
            "name": fac_info[fid]["name"],
            "routing_role": fac_info[fid]["routing_role"],
            "limit_t": round(caps[fid], 1) if caps[fid] < 1e12 else np.nan,
            "load_S1_cap_t": round(l_s1c, 1),
            "load_S5_opt_1leg_t": round(l_lp1, 1),
            "load_S5_opt_2leg_t": round(l_lp2, 1),
        })
    pd.DataFrame(fac_loads).to_csv(os.path.join(AN_DIR, "A5_S1cap_S5opt_facility_loads.csv"), index=False, encoding="utf-8-sig", lineterminator="\n")

    # Построчные назначения (S1_cap + S5_opt)
    pd.concat([df_s1c_asg, df_s5_asg], ignore_index=True).to_csv(
        os.path.join(AN_DIR, "A5_S1cap_S5opt_assignments.csv"), index=False, encoding="utf-8-sig", lineterminator="\n"
    )

    # Факторная таблица
    reg = pd.read_csv(os.path.join(AN_DIR, "scenario_register.csv")).set_index("scenario_id")
    w_s0 = float(reg.loc["S0", "total_tkm_model"])
    w_s1 = float(reg.loc["S1", "total_tkm_model"])
    w_s2 = float(reg.loc["S2", "total_tkm_model"])

    df_fact = pd.DataFrame([
        {"Код": "S0", "Плечи": "1 плечо (прямой вывоз)", "Лимиты ОИ": "Без ограничений", "Алгоритм": "Ближайший полигон", "Работа_ткм": round(w_s0, 0), "Плечо_км": round(w_s0 / 311364.9, 2), "Перегрузов_ОИ": 4, "Обработка_т": 109.5},
        {"Код": "S1", "Плечи": "2 плеча (МПС/МСК)", "Лимиты ОИ": "Без ограничений", "Алгоритм": "Пороги <=25/30 км", "Работа_ткм": round(w_s1, 0), "Плечо_км": round(w_s1 / 311375.5, 2), "Перегрузов_ОИ": 5, "Обработка_т": 113586.8},
        {"Код": "S2", "Плечи": "1 плечо (прямой вывоз)", "Лимиты ОИ": "Жёсткие лимиты полигонов", "Алгоритм": "Жадный (ранг Δd)", "Работа_ткм": round(w_s2, 0), "Плечо_км": round(w_s2 / 311364.9, 2), "Перегрузов_ОИ": 0, "Обработка_т": 109.5},
        {"Код": "S1_cap", "Плечи": "2 плеча (МПС/МСК)", "Лимиты ОИ": "Жёсткие лимиты ВСЕХ ОИ", "Алгоритм": "Жадный 2-пл.+лимиты", "Работа_ткм": round(s1c_tkm, 0), "Плечо_км": round(s1c_tkm / 311375.5, 2), "Перегрузов_ОИ": s1c_overloads, "Обработка_т": round(s1c_proc_total, 1)},
        {"Код": "S5_opt", "Плечи": "1 плечо (прямой вывоз)", "Лимиты ОИ": "Жёсткие лимиты полигонов", "Алгоритм": "Релаксация LP (HiGHS)", "Работа_ткм": round(w_s5_opt, 0), "Плечо_км": round(w_s5_opt / 311364.9, 2), "Перегрузов_ОИ": 0, "Обработка_т": 109.5},
        {"Код": "S5_opt_2leg", "Плечи": "2 плеча (сортир. >=79,2 тыс. т)", "Лимиты ОИ": "Жёсткие лимиты ВСЕХ ОИ", "Алгоритм": "LP 2-плеч. (HiGHS)", "Работа_ткм": round(w_s5_opt_2leg, 0), "Плечо_км": round(w_s5_opt_2leg / 311375.5, 2), "Перегрузов_ОИ": 0, "Обработка_т": round(proc_2leg_opt, 1)},
    ])
    df_fact.to_csv(os.path.join(AN_DIR, "A5_factorial_2x2_and_milp.csv"), index=False, encoding="utf-8-sig", lineterminator="\n")
    print(df_fact.to_string(index=False))
    print(f"  Gap S2 vs LP1 S5_opt <= +{(w_s2-w_s5_opt)/w_s5_opt*100:.4f}% (+{w_s2-w_s5_opt:,.0f} т*км)")
    print(f"  Gap S1_cap vs LP2 S5_opt_2leg = +{(s1c_tkm-w_s5_opt_2leg)/w_s5_opt_2leg*100:.2f}% (+{s1c_tkm-w_s5_opt_2leg:,.0f} т*км; 2-пл. оптимум экономит избыточный заезд на МПС)")
    return df_fact


def run_montecarlo(con_r):
    """3. Корректный двухрежимный Монте-Карло (N=1000) + парный ΔW(S2-S4)."""
    print("\n[3/5] Монте-Карло (N=1000): разделение cal vs строго нормированный model + парный ΔW...", flush=True)
    dem = pd.read_sql(
        'SELECT fid AS demand_fid, "Идентификатор" AS mno_id, "Муниципальное образование" AS mo_name, '
        '"_Тип контейнера (бункера)" AS stream_raw, Capacity_m3, "_Итоговое количество вывозов" AS freq_str, '
        'is_conditional_freq, mass_cal_t, mass_model_t, mass_scale_mo '
        'FROM mno_demand',
        con_r,
    )
    df_ref = pd.read_csv(os.path.join(AN_DIR, "reference_official_by_mo.csv")).set_index("МО")["official_t"].to_dict()
    dem["stream"] = dem["stream_raw"].map(STREAM_SHORT).fillna("СТКО")
    dem["F"] = pd.to_numeric(dem["freq_str"], errors="coerce").fillna(0.0)
    dem["Cap"] = dem["Capacity_m3"].fillna(0.0).astype(float)
    is_kgo = (dem["stream"] == "КГО").to_numpy()
    is_cond = (dem["is_conditional_freq"] == 1).to_numpy()
    cap_arr = dem["Cap"].to_numpy()
    f_arr = dem["F"].to_numpy()
    mo_arr = dem["mo_name"].to_numpy()
    mo_unique = dem["mo_name"].unique()
    mo_codes = pd.Categorical(mo_arr, categories=mo_unique).codes
    mo_ref_vec = np.array([float(df_ref[m]) for m in mo_unique])

    asg = pd.read_sql("SELECT scenario_id, demand_fid, leg2_facility_id, total_km FROM scenario_assignments", con_r)
    fac_act = pd.read_sql("SELECT facility_id, reg_num, name, power_year_t, rest_cap_t FROM infrastructure_active WHERE routing_role='disposal'", con_r)

    n_rows = len(dem)
    sc_dist = {}
    for sc in ("S0", "S1", "S2", "S3", "S4"):
        sub = asg[asg["scenario_id"] == sc].set_index("demand_fid")
        sc_dist[sc] = sub.reindex(dem["demand_fid"])["total_km"].fillna(0.0).to_numpy()

    disp_list = fac_act.to_dict("records")
    s0_sub = asg[asg["scenario_id"] == "S0"].set_index("demand_fid").reindex(dem["demand_fid"])
    s4_sub = asg[asg["scenario_id"] == "S4"].set_index("demand_fid").reindex(dem["demand_fid"])
    s0_tgt = s0_sub["leg2_facility_id"].to_numpy()
    s4_tgt = s4_sub["leg2_facility_id"].to_numpy()
    s0_masks = {d["reg_num"]: (s0_tgt == d["facility_id"]) for d in disp_list}
    s4_masks = {d["reg_num"]: (s4_tgt == d["facility_id"]) for d in disp_list}
    limits = {}
    for d in disp_list:
        cs = [float(x) for x in (d["power_year_t"], d["rest_cap_t"]) if pd.notna(x) and float(x) > 0]
        limits[d["reg_num"]] = min(cs) if cs else 1e18

    rng = np.random.default_rng(2026)
    N = 1000
    w_cal_mc = {sc: np.zeros(N) for sc in ("S0", "S1", "S2", "S3", "S4")}
    w_mod_mc = {sc: np.zeros(N) for sc in ("S0", "S1", "S2", "S3", "S4")}
    ov_cnt_cal_s0 = {d["reg_num"]: 0 for d in disp_list}
    ov_cnt_mod_s0 = {d["reg_num"]: 0 for d in disp_list}
    ov_cnt_mod_s4 = {d["reg_num"]: 0 for d in disp_list}

    for k in range(N):
        rho_tko = rng.triangular(0.119, 0.140, 0.161)
        rho_kgo = rng.triangular(0.125, 0.150, 0.175)
        k_zap = rng.triangular(0.50, 0.60, 0.70)
        f_req = rng.integers(6, 25, size=n_rows)
        d_jit = np.clip(rng.normal(1.0, 0.015, size=n_rows), 0.95, 1.05)

        f_sim = np.where(is_cond, f_req, f_arr)
        rho_vec = np.where(is_kgo, rho_kgo, rho_tko)
        m_cal = cap_arr * f_sim * rho_vec * k_zap

        # Строго нормированный режим model: в КАЖДОЙ реализации сумма внутри каждого МО == official_t!
        mo_sums = np.bincount(mo_codes, weights=m_cal, minlength=len(mo_unique))
        k_scale = mo_ref_vec / np.maximum(mo_sums, 1e-9)
        m_mod = m_cal * k_scale[mo_codes]

        for sc in ("S0", "S1", "S2", "S3", "S4"):
            w_cal_mc[sc][k] = np.sum(m_cal * sc_dist[sc] * d_jit)
            w_mod_mc[sc][k] = np.sum(m_mod * sc_dist[sc] * d_jit)

        for rnum, lim in limits.items():
            if np.sum(m_cal[s0_masks[rnum]]) > lim:
                ov_cnt_cal_s0[rnum] += 1
            if np.sum(m_mod[s0_masks[rnum]]) > lim:
                ov_cnt_mod_s0[rnum] += 1
            if np.sum(m_mod[s4_masks[rnum]]) > lim:
                ov_cnt_mod_s4[rnum] += 1

    mc_rows = []
    for sc in ("S0", "S1", "S2", "S3", "S4"):
        arr_m = w_mod_mc[sc]
        arr_c = w_cal_mc[sc]
        mc_rows.append({
            "scenario_id": sc,
            "mod_mean_tkm": round(float(np.mean(arr_m)), 0),
            "mod_p2_5_tkm": round(float(np.percentile(arr_m, 2.5)), 0),
            "mod_p97_5_tkm": round(float(np.percentile(arr_m, 97.5)), 0),
            "mod_ci_pct": round((np.percentile(arr_m, 97.5) - np.percentile(arr_m, 2.5)) / (2 * np.mean(arr_m)) * 100.0, 2),
            "cal_mean_tkm": round(float(np.mean(arr_c)), 0),
            "cal_p2_5_tkm": round(float(np.percentile(arr_c, 2.5)), 0),
            "cal_p97_5_tkm": round(float(np.percentile(arr_c, 97.5)), 0),
            "cal_ci_pct": round((np.percentile(arr_c, 97.5) - np.percentile(arr_c, 2.5)) / (2 * np.mean(arr_c)) * 100.0, 2),
        })
    df_mc = pd.DataFrame(mc_rows)
    df_mc.to_csv(os.path.join(AN_DIR, "A5_montecarlo_uncertainty.csv"), index=False, encoding="utf-8-sig", lineterminator="\n")

    # Парное сравнение ΔW = W(S2) - W(S4) и (W(S2)-W(S4))/W(S4)*100
    dw_mod = w_mod_mc["S2"] - w_mod_mc["S4"]
    rel_mod = dw_mod / w_mod_mc["S4"] * 100.0
    dw_cal = w_cal_mc["S2"] - w_cal_mc["S4"]
    rel_cal = dw_cal / w_cal_mc["S4"] * 100.0
    df_paired = pd.DataFrame([
        {"Ансамбль": "model (норм. МО)", "dW_mean_tkm": round(float(np.mean(dw_mod)), 0), "dW_p2_5": round(float(np.percentile(dw_mod, 2.5)), 0), "dW_p97_5": round(float(np.percentile(dw_mod, 97.5)), 0), "rel_mean_pct": round(float(np.mean(rel_mod)), 2), "rel_p2_5_pct": round(float(np.percentile(rel_mod, 2.5)), 2), "rel_p97_5_pct": round(float(np.percentile(rel_mod, 97.5)), 2)},
        {"Ансамбль": "cal (без норм. МО)", "dW_mean_tkm": round(float(np.mean(dw_cal)), 0), "dW_p2_5": round(float(np.percentile(dw_cal, 2.5)), 0), "dW_p97_5": round(float(np.percentile(dw_cal, 97.5)), 0), "rel_mean_pct": round(float(np.mean(rel_cal)), 2), "rel_p2_5_pct": round(float(np.percentile(rel_cal, 2.5)), 2), "rel_p97_5_pct": round(float(np.percentile(rel_cal, 97.5)), 2)},
    ])
    df_paired.to_csv(os.path.join(AN_DIR, "A5_paired_S2_vs_S4.csv"), index=False, encoding="utf-8-sig", lineterminator="\n")

    ov_rows = []
    for d in disp_list:
        rn = d["reg_num"]
        ov_rows.append({
            "reg_num": rn,
            "name": d["name"],
            "limit_t": round(limits[rn], 1) if limits[rn] < 1e12 else np.nan,
            "P_overload_S0_model": round(ov_cnt_mod_s0[rn] / N, 3),
            "P_overload_S0_cal": round(ov_cnt_cal_s0[rn] / N, 3),
            "P_overload_S4_model": round(ov_cnt_mod_s4[rn] / N, 3),
        })
    df_ov = pd.DataFrame(ov_rows).sort_values(["P_overload_S0_model", "P_overload_S0_cal"], ascending=False)
    df_ov.to_csv(os.path.join(AN_DIR, "A5_facility_overload_probs.csv"), index=False, encoding="utf-8-sig", lineterminator="\n")

    print(df_mc.to_string(index=False))
    print("\n  Парное сравнение ΔW = W(S2) - W(S4):")
    print(df_paired.to_string(index=False))
    print("\n  Полигоны с ненулевой вероятностью перегруза:")
    print(df_ov[(df_ov["P_overload_S0_model"] > 0) | (df_ov["P_overload_S0_cal"] > 0)].to_string(index=False))
    return df_mc, df_paired, df_ov


def run_extended_metrics(con_r):
    """4. Время хода, рейсы 2-го плеча, издержки магистрального вывоза, CO2, распутица."""
    print("\n[4/5] Расширенные метрики (без постоянной 56,6 тыс. рейсов; с выводом затрат и CO2)...", flush=True)
    asg = pd.read_sql("SELECT * FROM scenario_assignments", con_r)
    reg = pd.read_csv(os.path.join(AN_DIR, "scenario_register.csv")).set_index("scenario_id")

    # Вывод расчётных ставок:
    # - Затраты магистрального вывоза (без внутрипоселкового сбора по дворам и CapEx МПС):
    #   по ФГИС УТКО («Выгрузка тарифов 2026.xlsx») тариф РО II пол. = 1 182,32 руб./м3 (~8 445 руб./т при rho=0,14).
    #   Мусоровоз 1-го плеча (КО-440 на шасси 18 м3, K=0,6 -> ~5,5 т загрузка, средний расход дизеля ~35 л/100 км, оборот 2x):
    #   эксплуатационная ставка магистрального плеча ~155 руб./маш*км (28,2 руб./(т*км) асфальт), на грунте coeff 1,5 -> 42 руб./(т*км).
    #   Магистральный большегруз 2-го плеча (бункеровоз/мультилифт ~20 т): ~280 руб./маш*км -> ~14 руб./(т*км) асфальт, 21 руб./(т*км) грунт.
    # - CO2 по методике МГЭИК / Минтранса РФ (2,68 кг CO2 / л дизеля): 0,35 л/км / 5,5 т * 1,5 (обратный порожний пробег + цикл) ≈ 0,095 кг/(т*км); грунт +25%.
    rows = []
    for sc in ("S0", "S1", "S2", "S3", "S4"):
        sub = asg[(asg["scenario_id"] == sc) & (asg["route_status"] != "isolated_no_graph_link")].copy()
        m = sub["mass_model_t"].to_numpy()
        d1 = sub["leg1_km"].to_numpy()
        d2 = sub["leg2_km"].to_numpy()
        u1 = sub["leg1_unp_km"].to_numpy()
        u2 = sub["leg2_unp_km"].to_numpy()
        t_one = (sub["leg1_min"] + sub["leg2_min"]).to_numpy()

        ord_idx = np.argsort(t_one)
        cw = np.cumsum(m[ord_idx]) / np.sum(m)
        t_med = float(t_one[ord_idx][np.searchsorted(cw, 0.50)])
        t_p95 = float(t_one[ord_idx][np.searchsorted(cw, 0.95)])
        share_over_2h = float(np.sum(m[t_one > 120.0]) / np.sum(m) * 100.0)

        # Рейсы 2-го магистрального плеча (отличают двухплечевые сценарии!)
        m2 = m[d2 > 0]
        trips_leg2 = float(np.sum(m2) / 20.0) if len(m2) else 0.0

        tkm_pav1 = float(np.sum(m * np.maximum(0.0, d1 - u1)))
        tkm_unp1 = float(np.sum(m * u1))
        tkm_pav2 = float(np.sum(m * np.maximum(0.0, d2 - u2)))
        tkm_unp2 = float(np.sum(m * u2))
        unp_share_pct = (tkm_unp1 + tkm_unp2) / max(1.0, tkm_pav1 + tkm_unp1 + tkm_pav2 + tkm_unp2) * 100.0

        cost_mln = (28.0 * tkm_pav1 + 42.0 * tkm_unp1 + 14.0 * tkm_pav2 + 21.0 * tkm_unp2) / 1e6
        co2_t = (0.095 * tkm_pav1 + 0.119 * tkm_unp1 + 0.055 * tkm_pav2 + 0.069 * tkm_unp2) / 1000.0
        t_rasput_pct = float(np.sum(m * (sub["leg1_min"] * (u1 / np.maximum(0.01, d1))).fillna(0)) / np.sum(m * t_one)) * 100.0

        rows.append({
            "scenario_id": sc,
            "total_tkm": int(round(float(reg.loc[sc, "total_tkm_model"]))),
            "t_one_med_min": round(t_med, 1),
            "t_one_p95_min": round(t_p95, 1),
            "share_gt2h_pct": round(share_over_2h, 1),
            "trips_leg2_k": round(trips_leg2 / 1000.0, 1),
            "unp_tkm_pct": round(unp_share_pct, 1),
            "rasput_time_share_pct": round(t_rasput_pct, 1),
            "cost_haul_mln_rub": round(cost_mln, 1),
            "cost_haul_per_t_rub": round(cost_mln * 1e6 / float(np.sum(m)), 0),
            "co2_tons": round(co2_t, 1),
        })
    df_ext = pd.DataFrame(rows)
    df_ext.to_csv(os.path.join(AN_DIR, "A5_extended_metrics_time_cost_co2.csv"), index=False, encoding="utf-8-sig", lineterminator="\n")
    print(df_ext.to_string(index=False))
    return df_ext


def main():
    t0 = time.time()
    con_r = sqlite3.connect(str(ROUTING_GPKG))
    con_g = sqlite3.connect(str(GRAPH_GPKG))
    run_cv_and_percapita()
    run_factorial_and_milp(con_r, con_g)
    run_montecarlo(con_r)
    run_extended_metrics(con_r)
    con_r.close()
    con_g.close()
    print(f"\nГотово за {time.time()-t0:.1f} с.")


if __name__ == "__main__":
    main()
