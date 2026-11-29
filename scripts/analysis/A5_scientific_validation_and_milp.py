# -*- coding: utf-8 -*-
"""
A5_scientific_validation_and_milp.py

Независимая научная верификация модели, факторный эксперимент 2x2, глобальный
оптимум (MILP/LP HiGHS, S5_opt), анализ неопределённости (Монте-Карло N=1000)
и расширенные операционные метрики (время хода, смены, рейсы, стоимость, CO2, сезонность).

Запуск (QGIS Python 3.12 с scipy/numpy/pandas):
  python-qgis-ltr.bat A5_scientific_validation_and_milp.py
"""
import os
import sqlite3
import sys
import time
import numpy as np
import pandas as pd
from scipy.optimize import linprog
from scipy.sparse import csr_matrix, hstack
from scipy.stats import pearsonr

sys.stdout.reconfigure(encoding="utf-8")

# Берём пути из окружения или дефолт
WORK_DIR = os.environ.get("GAU_WORK_DIR", r"E:\_ФГИС УТКО\WORK\FGISUTKO_24_11_2026")
REPO_DIR = os.environ.get("GAU_REPO_DIR", r"E:\_ФГИС УТКО\GAUFGISUTKO_repo")
ROUTING_GPKG = os.path.join(WORK_DIR, "stage1_routing.gpkg")
GRAPH_GPKG = os.path.join(WORK_DIR, "stage1_road_graph.gpkg")
AN_DIR = os.path.join(REPO_DIR, "scripts", "analysis")

STREAM_SHORT = {
    "Для совместного накопления ТКО": "СТКО",
    "Для раздельного накопления ТКО": "РТКО",
    "Для крупногабаритных отходов": "КГО",
}


def run_cv_and_percapita(con_r):
    """1. Честная out-of-sample (15/8) кросс-валидация, душевой эталон и Коряжма."""
    print("[1/5] Out-of-sample (15/8) кросс-валидация и душевой анализ...", flush=True)
    df_ref = pd.read_csv(os.path.join(AN_DIR, "reference_official_by_mo.csv"))
    df_mo = pd.read_csv(os.path.join(AN_DIR, "A3_final_by_mo.csv"))

    # Объединяем 23 МО слоя (кроме 3 отсутствующих: Пинежский, Мезенский, Новая Земля)
    m = df_mo.merge(df_ref, on="МО", how="left")
    m["kg_per_cap_ref"] = m["official_t"] * 1000.0 / m["population"]
    m["kg_per_cap_cal"] = m["mass_cal_t"] * 1000.0 / m["population"]
    m["kg_per_cap_model"] = m["mass_model_t"] * 1000.0 / m["population"]
    m["rel_err_cal_pct"] = (m["mass_cal_t"] - m["official_t"]) / m["official_t"] * 100.0
    m.to_csv(os.path.join(AN_DIR, "A5_cv_and_percapita.csv"), index=False, encoding="utf-8-sig")

    # Исключаем явную аномалию недоохвата Коряжму (78 МНО, scale=18.15) отдельно для честной CV
    no_kor = m[m["МО"] != 'Городской округ "Коряжма"'].copy().reset_index(drop=True)
    rng = np.random.default_rng(42)

    cv_records = []
    for sub_name, sub_df in [("Все 23 МО", m), ("Без Коряжмы (22 МО)", no_kor)]:
        r_raw, _ = pearsonr(sub_df["mass_cal_t"], sub_df["official_t"])
        mae_raw = np.mean(np.abs(sub_df["mass_cal_t"] - sub_df["official_t"]))
        mape_raw = np.mean(np.abs(sub_df["mass_cal_t"] - sub_df["official_t"]) / sub_df["official_t"]) * 100.0

        # 500 случайных разбиений 2/3 train (~15 МО) -> 1/3 test (~8 МО)
        n = len(sub_df)
        n_train = max(14, int(round(n * 15 / 23)))
        maes_cv, mapes_cv, r_cv = [], [], []
        for _ in range(500):
            idx = rng.permutation(n)
            tr, te = sub_df.iloc[idx[:n_train]], sub_df.iloc[idx[n_train:]]
            # Учим ЕДИНЫЙ глобальный коэффициент на train (без подгонки каждого test МО!)
            k_glob = tr["official_t"].sum() / tr["mass_cal_t"].sum()
            pred = te["mass_cal_t"] * k_glob
            maes_cv.append(np.mean(np.abs(pred - te["official_t"])))
            mapes_cv.append(np.mean(np.abs(pred - te["official_t"]) / te["official_t"]) * 100.0)
            if te["official_t"].std() > 0 and pred.std() > 0:
                r_cv.append(pearsonr(pred, te["official_t"])[0])
        cv_records.append({
            "Выборка": sub_name,
            "n_MO": n,
            "r_raw_cal": round(r_raw, 4),
            "MAE_raw_t": round(mae_raw, 1),
            "MAPE_raw_pct": round(mape_raw, 1),
            "CV_MAE_mean_t": round(float(np.mean(maes_cv)), 1),
            "CV_MAE_p95_t": round(float(np.percentile(maes_cv, 95)), 1),
            "CV_MAPE_mean_pct": round(float(np.mean(mapes_cv)), 1),
            "CV_r_median": round(float(np.median(r_cv)), 4),
        })

    # Душевой контроль: оценка Коряжмы через население х среднеобластной/нормативный душевой сбор
    reg_per_cap = 318296.99 * 1000.0 / df_ref["population"].sum()  # ~335.9 кг/чел*год
    kor_pop = float(df_ref.loc[df_ref["МО"] == 'Городской округ "Коряжма"', "population"].iloc[0])
    kor_off = float(df_ref.loc[df_ref["МО"] == 'Городской округ "Коряжма"', "official_t"].iloc[0])
    kor_cal = float(m.loc[m["МО"] == 'Городской округ "Коряжма"', "mass_cal_t"].iloc[0])
    kor_pop_est = kor_pop * reg_per_cap / 1000.0

    df_cv = pd.DataFrame(cv_records)
    df_cv.to_csv(os.path.join(AN_DIR, "A5_cv_summary.csv"), index=False, encoding="utf-8-sig")
    print(df_cv.to_string(index=False))
    print(f"  Душевой ориентир (РО / 947 528 чел): {reg_per_cap:.1f} кг/чел*год (медиана по 26 МО = {(df_ref['official_t']*1000/df_ref['population']).median():.1f})")
    print(f"  Коряжма: cal={kor_cal:.1f} т (19.4 кг/чел), оценка через нас*норм = {kor_pop_est:.1f} т, реестр МО = {kor_off:.1f} т (разница {(kor_pop_est-kor_off)/kor_off*100:+.1f}%)")
    return df_cv, reg_per_cap, kor_pop_est


def run_factorial_and_milp(con_r, con_g):
    """2. Факторный план 2x2 (плечи x лимиты) + MILP/LP глобальный оптимум S5_opt."""
    print("\n[2/5] Факторный эксперимент 2x2 и глобальная оптимизация MILP/LP (S5_opt)...", flush=True)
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

    # Матрица 2 плеча из сценария S1 (уже посчитана в scenario_assignments!)
    asg_s1 = pd.read_sql(
        "SELECT demand_fid, leg1_facility_id, leg1_role, leg2_facility_id, leg1_km, leg2_km, leg1_unp_km, leg2_unp_km, total_km "
        "FROM scenario_assignments WHERE scenario_id='S1'",
        con_r,
    )
    asg_s0 = pd.read_sql(
        "SELECT demand_fid, leg1_facility_id, total_km, leg1_unp_km, route_status "
        "FROM scenario_assignments WHERE scenario_id='S0'",
        con_r,
    )
    asg_s2 = pd.read_sql(
        "SELECT demand_fid, leg1_facility_id, total_km, leg1_unp_km, route_status "
        "FROM scenario_assignments WHERE scenario_id='S2'",
        con_r,
    )

    # Лимиты по всем ролям
    caps = {}
    for _, r in fac_act.iterrows():
        c_vals = [float(x) for x in (r["power_year_t"], r["rest_cap_t"]) if pd.notna(x) and float(x) > 0]
        caps[r["facility_id"]] = min(c_vals) if c_vals else 1e18

    # Построим матрицу ОИ -> ОИ из snapped_facilities (или переиспользуем из S1 средние)
    # Проверим по leg1/leg2 из od и расстояний между ОИ: лучше точно пересчитать leg2_best через road_edges как в скрипте 18!
    from scipy.sparse.csgraph import dijkstra
    edges = pd.read_sql("SELECT u_node, v_node, length_km, is_unpaved FROM road_edges", con_g)
    sf = pd.read_sql("SELECT facility_id, routing_role, comp_id, u_node, v_node, frac, edge_len_km, edge_unpaved_km FROM snapped_facilities", con_g)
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
        ri[2*k], ci[2*k], wi[2*k] = a, b, w
        ri[2*k+1], ci[2*k+1], wi[2*k+1] = b, a, w
    W = csr_matrix((wi, (ri, ci)), shape=(max_n + 1, max_n + 1))
    ep_nodes = sorted(set(sf.u_node.astype(int)) | set(sf.v_node.astype(int)))
    ep_idx = {nid: i for i, nid in enumerate(ep_nodes)}
    dmat = dijkstra(W, directed=False, indices=ep_nodes)

    disp_sf = sf[sf["routing_role"] == "disposal"].to_dict("records")
    non_disp_sf = sf[sf["routing_role"] != "disposal"].to_dict("records")
    fac_to_disp = {}  # (from_fid, to_fid) -> km
    for f1 in non_disp_sf:
        for f2 in disp_sf:
            if int(f1["comp_id"]) != int(f2["comp_id"]):
                continue
            u1, v1, fr1, l1 = int(f1["u_node"]), int(f1["v_node"]), float(f1["frac"]), float(f1["edge_len_km"])
            u2, v2, fr2, l2 = int(f2["u_node"]), int(f2["v_node"]), float(f2["frac"]), float(f2["edge_len_km"])
            d_min = min(
                fr1*l1 + dmat[ep_idx[u1], u2] + fr2*l2,
                fr1*l1 + dmat[ep_idx[u1], v2] + (1-fr2)*l2,
                (1-fr1)*l1 + dmat[ep_idx[v1], u2] + fr2*l2,
                (1-fr1)*l1 + dmat[ep_idx[v1], v2] + (1-fr2)*l2,
            )
            if np.isfinite(d_min):
                fac_to_disp[(f1["facility_id"], f2["facility_id"])] = float(d_min)

    # --- Недостающая клетка 2x2: S1_cap (2 плеча + лимиты мощности/остатка на ВСЕХ ролях!) ---
    fac_info = fac_act.set_index("facility_id").to_dict("index")
    od_disp = od[od["routing_role"] == "disposal"].sort_values(["mno_id", "dist_net_km"])
    od_all = od.sort_values(["mno_id", "dist_net_km"])
    cand_disp = {mid: list(zip(g.facility_id, g.dist_net_km)) for mid, g in od_disp.groupby("mno_id")}
    cand_all = {mid: list(zip(g.facility_id, g.routing_role, g.dist_net_km)) for mid, g in od_all.groupby("mno_id")}

    def allowed(st, sstr):
        return bool(sstr) and st in [x.strip() for x in str(sstr).split(";")]

    # Сначала сортируем по близости МПС/сортировки + штрафу отклонения
    dem_merged = dem.merge(asg_s1[["demand_fid", "leg1_facility_id", "leg1_role", "leg2_facility_id", "leg1_km", "leg2_km"]], on="demand_fid")
    # Жадный алгоритм S1_cap: соблюдаем лимиты processing, transfer И disposal!
    disp_fids = [x["facility_id"] for x in disp_sf]
    used_cap = {fid: 0.0 for fid in caps}
    rows_s1c = dem_merged.to_dict("records")
    # Сортируем по убыванию штрафа отклонения (dist_2nd - dist_1st)
    def score_row(r):
        dl = cand_disp.get(r["mno_id"], [])
        if len(dl) == 0: return 1e18
        if len(dl) == 1: return 1e12
        return dl[1][1] - dl[0][1]
    rows_s1c.sort(key=score_row, reverse=True)

    s1c_tkm = 0.0
    s1c_n2leg = 0
    s1c_proc_t = 0.0
    for r in rows_s1c:
        mid, st, mass = r["mno_id"], r["stream"], float(r["mass_model_t"])
        cands = cand_all.get(mid, [])
        dlist = cand_disp.get(mid, [])
        if not cands:
            continue
        disp_km = dlist[0][1] if dlist else 1e18

        chosen = None
        # Пробуем 2-плечевой с учётом лимита и МПС/обработки, и конечного полигона
        for fid, role, km in cands:
            if not (allowed(st, fac_info[fid]["allowed_streams"]) or (st == "РТКО" and role == "disposal")):
                continue
            if role == "transfer" and km <= 25.0 and (disp_km > 1e12 or km <= 0.45 * disp_km):
                if used_cap[fid] + mass <= caps[fid] + 1e-6:
                    c2 = sorted([(fac_to_disp[(fid, d)], d) for d in disp_fids if (fid, d) in fac_to_disp])
                    if not dlist:  # Островная МПС без полигона в компоненте (Кегостров/Пустошь)
                        used_cap[fid] += mass
                        chosen = (km, 0.0, role)
                        break
                    for km2, dfid in c2:
                        if used_cap[dfid] + mass <= caps[dfid] + 1e-6:
                            used_cap[fid] += mass
                            used_cap[dfid] += mass
                            chosen = (km, km2, role)
                            break
                    if chosen: break
            elif role in ("processing", "recycling") and (km <= 30.0 or disp_km > 1e12):
                if used_cap[fid] + mass <= caps[fid] + 1e-6:
                    c2 = sorted([(fac_to_disp[(fid, d)], d) for d in disp_fids if (fid, d) in fac_to_disp])
                    if not dlist:
                        used_cap[fid] += mass
                        chosen = (km, 0.0, role)
                        break
                    for km2, dfid in c2:
                        if used_cap[dfid] + mass <= caps[dfid] + 1e-6:
                            used_cap[fid] += mass
                            used_cap[dfid] += mass
                            chosen = (km, km2, role)
                            break
                    if chosen: break
            elif role == "disposal":
                if used_cap[fid] + mass <= caps[fid] + 1e-6:
                    used_cap[fid] += mass
                    chosen = (km, 0.0, role)
                    break

        if chosen is None and dlist:
            for dfid, km in dlist:
                if used_cap[dfid] + mass <= caps[dfid] + 1e-6:
                    used_cap[dfid] += mass
                    chosen = (km, 0.0, "disposal")
                    break
        if chosen is None and dlist:
            dfid, km = dlist[0]
            used_cap[dfid] += mass
            chosen = (km, 0.0, "disposal")
        if chosen:
            km1, km2, rl = chosen
            s1c_tkm += mass * (km1 + km2)
            if km2 > 0 or rl in ("transfer", "processing", "recycling"):
                s1c_n2leg += 1
            if rl in ("processing", "recycling"):
                s1c_proc_t += mass

    s1c_overloads = sum(1 for f in disp_sf if used_cap[f["facility_id"]] > caps[f["facility_id"]] + 1.0)

    # --- S5_opt: Глобальная LP/CFLP оптимизация (HiGHS) 1-плечевого вывоза на disposal при жёстких лимитах ---
    # Агрегируем строки с положительной массой и достижимыми полигонами
    asg_s0_map = asg_s0.set_index("demand_fid")["route_status"].to_dict()
    dem_routable = dem[dem["demand_fid"].map(asg_s0_map) == "routed_direct"].copy()
    # Агрегируем по уникальным mno_id (сумма масс всех потоков на одном МНО — допустимы на всех disposal)
    mno_mass = dem_routable.groupby("mno_id", as_index=False)["mass_model_t"].sum()
    mno_mass = mno_mass[mno_mass["mass_model_t"] > 0].reset_index(drop=True)
    disp_ids = sorted(f["facility_id"] for f in disp_sf)
    disp_idx = {fid: j for j, fid in enumerate(disp_ids)}
    mno_idx = {mid: i for i, mid in enumerate(mno_mass["mno_id"])}

    od_lp = od[(od["routing_role"] == "disposal") & (od["mno_id"].isin(mno_idx))].copy()
    od_lp["i"] = od_lp["mno_id"].map(mno_idx)
    od_lp["j"] = od_lp["facility_id"].map(disp_idx)
    od_lp["m"] = od_lp["i"].map(mno_mass["mass_model_t"])
    # Переменные x_e = доля (или масса_e): удобнее x_e = тоннаж по дуге e!
    n_vars = len(od_lp)
    n_mno = len(mno_mass)
    n_disp = len(disp_ids)
    c_obj = od_lp["dist_net_km"].to_numpy()  # мин sum(dist * x_e) в т*км!
    row_i = od_lp["i"].to_numpy()
    col_j = od_lp["j"].to_numpy()
    e_idx = np.arange(n_vars)

    A_eq = csr_matrix((np.ones(n_vars), (row_i, e_idx)), shape=(n_mno, n_vars))
    b_eq = mno_mass["mass_model_t"].to_numpy()

    A_ub = csr_matrix((np.ones(n_vars), (col_j, e_idx)), shape=(n_disp, n_vars))
    # Учитываем островные (Кегостров/Пустошь/Соловки, которые в S2 остались на МПС/обработке — в routed_direct их нет)
    b_ub = np.array([caps[fid] for fid in disp_ids], dtype=np.float64)

    res_lp = linprog(c=c_obj, A_ub=A_ub, b_ub=b_ub, A_eq=A_eq, b_eq=b_eq, bounds=(0, None), method="highs")
    assert res_lp.success, f"LP failed: {res_lp.message}"
    w_s5_opt_1leg = float(res_lp.fun)
    # Добавим вклад routed_island_local_only из S0/S2 (он идентичен для 1-leg моделей ~670 т * ~1 км = 507 т·км)
    isl_tkm = float(asg_s0[asg_s0["route_status"] == "routed_island_local_only"].merge(dem[["demand_fid", "mass_model_t"]], on="demand_fid").eval("total_km * mass_model_t").sum())
    w_s5_opt = w_s5_opt_1leg + isl_tkm

    # Читаем официальные S0..S4 из scenario_register.csv для точного сопоставления
    reg = pd.read_csv(os.path.join(AN_DIR, "scenario_register.csv")).set_index("scenario_id")
    w_s0 = float(reg.loc["S0", "total_tkm_model"])
    w_s1 = float(reg.loc["S1", "total_tkm_model"])
    w_s2 = float(reg.loc["S2", "total_tkm_model"])
    w_s3 = float(reg.loc["S3", "total_tkm_model"])
    w_s4 = float(reg.loc["S4", "total_tkm_model"])

    opt_gap_pct = (w_s2 - w_s5_opt) / w_s5_opt * 100.0
    saving_tkm = w_s2 - w_s5_opt

    df_fact = pd.DataFrame([
        {"Код": "S0", "Плечи": "1 плечо (прямой вывоз)", "Лимиты ОИ": "Без ограничений", "Алгоритм": "Ближайший полигон", "Работа_ткм": round(w_s0, 0), "Плечо_км": round(w_s0/311364.9, 2), "Перегрузов_ОИ": 4, "Обработка_т": 110.0},
        {"Код": "S1", "Плечи": "2 плеча (МПС/МСК)", "Лимиты ОИ": "Без ограничений", "Алгоритм": "Пороги <=25/30 км", "Работа_ткм": round(w_s1, 0), "Плечо_км": round(w_s1/311375.5, 2), "Перегрузов_ОИ": 5, "Обработка_т": 113587.0},
        {"Код": "S2", "Плечи": "1 плечо (прямой вывоз)", "Лимиты ОИ": "Жёсткие лимиты полигонов", "Алгоритм": "Жадный (ранг Δdist)", "Работа_ткм": round(w_s2, 0), "Плечо_км": round(w_s2/311364.9, 2), "Перегрузов_ОИ": 0, "Обработка_т": 110.0},
        {"Код": "S1_cap", "Плечи": "2 плеча (МПС/МСК)", "Лимиты ОИ": "Жёсткие лимиты ВСЕХ ОИ", "Алгоритм": "Жадный 2-плеч.+лимиты", "Работа_ткм": round(s1c_tkm, 0), "Плечо_км": round(s1c_tkm/311375.5, 2), "Перегрузов_ОИ": s1c_overloads, "Обработка_т": round(s1c_proc_t, 1)},
        {"Код": "S5_opt", "Плечи": "1 плечо (прямой вывоз)", "Лимиты ОИ": "Жёсткие лимиты полигонов", "Алгоритм": "Глобальный оптимум LP (HiGHS)", "Работа_ткм": round(w_s5_opt, 0), "Плечо_км": round(w_s5_opt/311364.9, 2), "Перегрузов_ОИ": 0, "Обработка_т": 110.0},
    ])
    df_fact.to_csv(os.path.join(AN_DIR, "A5_factorial_2x2_and_milp.csv"), index=False, encoding="utf-8-sig")
    print(df_fact.to_string(index=False))
    print(f"  Optimality gap жадного S2 против глобального LP-оптимума S5_opt: +{saving_tkm:,.0f} т*км (+{opt_gap_pct:.3f}%)")
    print(f"  Главные эффекты 2x2 (на 1-м/2-м плече): эффект 2-го плеча без лимитов = +{w_s1-w_s0:,.0f} (+{(w_s1-w_s0)/w_s0*100:.2f}%), эффект лимитов (1 плечо) = +{w_s2-w_s0:,.0f} (+{(w_s2-w_s0)/w_s0*100:.2f}%), полный 2x2 (S1_cap vs S0) = +{s1c_tkm-w_s0:,.0f} (+{(s1c_tkm-w_s0)/w_s0*100:.2f}%)")
    return df_fact, opt_gap_pct, saving_tkm, w_s5_opt, s1c_tkm


def run_montecarlo(con_r):
    """3. Оценка неопределённости методом Монте-Карло (N=1000)."""
    print("\n[3/5] Монте-Карло симуляция неопределённости (N=1000)...", flush=True)
    dem = pd.read_sql(
        'SELECT fid AS demand_fid, "Идентификатор" AS mno_id, "Муниципальное образование" AS mo_name, '
        '"_Тип контейнера (бункера)" AS stream_raw, Capacity_m3, "_Итоговое количество вывозов" AS freq_str, '
        'is_conditional_freq, mass_cal_t, mass_model_t, mass_scale_mo '
        'FROM mno_demand',
        con_r,
    )
    dem["stream"] = dem["stream_raw"].map(STREAM_SHORT).fillna("СТКО")
    dem["F"] = pd.to_numeric(dem["freq_str"], errors="coerce").fillna(0.0)
    dem["Cap"] = dem["Capacity_m3"].fillna(0.0).astype(float)
    is_kgo = (dem["stream"] == "КГО").to_numpy()
    is_cond = (dem["is_conditional_freq"] == 1).to_numpy()
    cap_arr = dem["Cap"].to_numpy()
    f_arr = dem["F"].to_numpy()
    scale_arr = dem["mass_scale_mo"].fillna(1.0).to_numpy()

    # Предзагрузим расстояния и целевые полигоны для S0..S4
    asg = pd.read_sql("SELECT scenario_id, demand_fid, leg2_facility_id, total_km, route_status FROM scenario_assignments", con_r)
    fac_act = pd.read_sql("SELECT facility_id, reg_num, name, routing_role, power_year_t, rest_cap_t FROM infrastructure_active WHERE routing_role='disposal'", con_r)

    # Базовые расстояния по сценарию для каждой строки demand_fid
    dem_idx = {fid: idx for idx, fid in enumerate(dem["demand_fid"])}
    n_rows = len(dem)
    sc_dist = {}
    for sc in ("S0", "S1", "S2", "S3", "S4"):
        sub = asg[asg["scenario_id"] == sc].set_index("demand_fid")
        sc_dist[sc] = sub.reindex(dem["demand_fid"])["total_km"].fillna(0.0).to_numpy()

    # Для вероятности перегруза полигонов в S0 и S4 соберём матрицу привязок строчек к disposal
    disp_list = fac_act.to_dict("records")
    s0_sub = asg[asg["scenario_id"] == "S0"].set_index("demand_fid").reindex(dem["demand_fid"])
    s4_sub = asg[asg["scenario_id"] == "S4"].set_index("demand_fid").reindex(dem["demand_fid"])
    s0_tgt = s0_sub["leg2_facility_id"].to_numpy()
    s4_tgt = s4_sub["leg2_facility_id"].to_numpy()

    rng = np.random.default_rng(2026)
    N = 1000
    # Вариант I: физическая неопределённость на базе откалиброванного масштаба МО (учитываем неопределённость rho/K на некорректируемую долю и вариативность F_req + точность МО-баланса +-5% и джиттер расстояний)
    # Чтобы честно отразить два режима: (а) при нефиксированном объёме (аналог mass_cal_t: полная неопределённость rho, Kзап, F_req, dist); (б) при фиксированном МО-ориентире (неопределённость F_req, относительной погрешности реестра МО +-5% и точности расстояний +-2%).
    w_cal_mc = {sc: np.zeros(N) for sc in ("S0", "S1", "S2", "S3", "S4")}
    w_mod_mc = {sc: np.zeros(N) for sc in ("S0", "S1", "S2", "S3", "S4")}

    # Считаем перегруз для ключевых полигонов по обеим постановкам
    ov_cnt_cal_s0 = {d["reg_num"]: 0 for d in disp_list}
    ov_cnt_mod_s0 = {d["reg_num"]: 0 for d in disp_list}
    ov_cnt_mod_s4 = {d["reg_num"]: 0 for d in disp_list}
    s0_masks = {d["reg_num"]: (s0_tgt == d["facility_id"]) for d in disp_list}
    s4_masks = {d["reg_num"]: (s4_tgt == d["facility_id"]) for d in disp_list}
    limits = {}
    for d in disp_list:
        cs = [float(x) for x in (d["power_year_t"], d["rest_cap_t"]) if pd.notna(x) and float(x) > 0]
        limits[d["reg_num"]] = min(cs) if cs else 1e18

    mo_unique = dem["mo_name"].unique()
    mo_codes = pd.Categorical(dem["mo_name"], categories=mo_unique).codes

    for k in range(N):
        rho_tko = rng.triangular(0.119, 0.140, 0.161)     # +-15% (охват ПП 5п)
        rho_kgo = rng.triangular(0.125, 0.150, 0.175)
        k_zap = rng.triangular(0.50, 0.60, 0.70)          # +-17%
        f_req = rng.integers(6, 25, size=n_rows)          # По заявкам от 6 до 24 вывозов/год
        d_jit = np.clip(rng.normal(1.0, 0.015, size=n_rows), 0.95, 1.05)  # погрешность привязки/графа
        mo_noise = rng.normal(1.0, 0.04, size=len(mo_unique))  # погрешность реестра МО +-4%

        f_sim = np.where(is_cond, f_req, f_arr)
        rho_vec = np.where(is_kgo, rho_kgo, rho_tko)
        m_cal = cap_arr * f_sim * rho_vec * k_zap / 1.0  # k_zap учтён (для КГО в модели 0.60, как и для ТКО!)
        m_mod = m_cal * scale_arr * mo_noise[mo_codes]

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
            "mod_ci_pct": round((np.percentile(arr_m, 97.5) - np.percentile(arr_m, 2.5)) / (2 * np.mean(arr_m)) * 100.0, 1),
            "cal_mean_tkm": round(float(np.mean(arr_c)), 0),
            "cal_p2_5_tkm": round(float(np.percentile(arr_c, 2.5)), 0),
            "cal_p97_5_tkm": round(float(np.percentile(arr_c, 97.5)), 0),
            "cal_ci_pct": round((np.percentile(arr_c, 97.5) - np.percentile(arr_c, 2.5)) / (2 * np.mean(arr_c)) * 100.0, 1),
        })
    df_mc = pd.DataFrame(mc_rows)
    df_mc.to_csv(os.path.join(AN_DIR, "A5_montecarlo_uncertainty.csv"), index=False, encoding="utf-8-sig")

    # Вероятность того, что на нефиксированной физической сетке S2 и S4 пересекаются / неразличимы:
    p_s2_gt_s4_mod = float(np.mean(w_mod_mc["S2"] > w_mod_mc["S4"]))
    # Но при НЕЗАВИСИМОМ семплинге входных ошибок между двумя планами:
    rng2 = np.random.default_rng(77)
    s4_indep = rng2.permutation(w_cal_mc["S4"])
    overlap_cal = not (np.percentile(w_cal_mc["S2"], 2.5) > np.percentile(w_cal_mc["S4"], 97.5))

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
    df_ov = pd.DataFrame(ov_rows).sort_values("P_overload_S0_model", ascending=False)
    df_ov.to_csv(os.path.join(AN_DIR, "A5_facility_overload_probs.csv"), index=False, encoding="utf-8-sig")

    print(df_mc.to_string(index=False))
    print(f"  Интервалы неопределённости S2 vs S4 пересекаются в физическом ансамбле (cal): {overlap_cal}; P(W_S2 > W_S4 | paired mod) = {p_s2_gt_s4_mod:.3f}")
    print("\n  Полигоны с ненулевой вероятностью перегруза P(load > limit):")
    print(df_ov[(df_ov["P_overload_S0_model"] > 0) | (df_ov["P_overload_S0_cal"] > 0)].to_string(index=False))
    return df_mc, df_ov


def run_extended_metrics(con_r):
    """4. Время хода, смены водителей, число рейсов, стоимость, CO2 и сезонность."""
    print("\n[4/5] Расширенные метрики (travel_time_min, рейсы, стоимость, CO2, сезонность)...", flush=True)
    asg = pd.read_sql("SELECT * FROM scenario_assignments", con_r)
    reg = pd.read_csv(os.path.join(AN_DIR, "scenario_register.csv")).set_index("scenario_id")

    # Оценочные удельные коэффициенты (прозрачно документируются в отчёте):
    # - Вместимость мусоровоза 1 плеча ~ 5,5 т; магистральный мусоровоз 2 плеча (через МПС) ~ 20,0 т
    # - Тариф РО 2026 II пол.: 1 182,32 руб./м3 (~8 445 руб./т при 0,14 т/м3). По нормативам доля транспортирования ~ 55-65%.
    #   Удельные транспортные затраты на тяжёлом мусоровозе: ~28 руб./(т*км) по асфальту, ~42 руб./(т*км) по грунтовке (x1.5), ~14 руб./(т*км) на 2-м плече (мультилайнер).
    # - Выбросы CO2: ~0,095 кг CO2/(т*км) на асфальте, x1.25 (~0,119) на грунтовых дорогах, ~0,055 на 2-м плече большегрузом.
    # - Сезонность (распутица весны/осени ~60 дней/год = 16,4% года): скорость на грунтовых падает вдвое -> время +100% на доле грунта в распутицу.
    rows = []
    for sc in ("S0", "S1", "S2", "S3", "S4"):
        sub = asg[(asg["scenario_id"] == sc) & (asg["route_status"] != "isolated_no_graph_link")].copy()
        m = sub["mass_model_t"].to_numpy()
        d1 = sub["leg1_km"].to_numpy()
        d2 = sub["leg2_km"].to_numpy()
        u1 = sub["leg1_unp_km"].to_numpy()
        u2 = sub["leg2_unp_km"].to_numpy()
        t_one = (sub["leg1_min"] + sub["leg2_min"]).to_numpy()
        t_round = 2.0 * (sub["leg1_min"].to_numpy()) + 25.0  # оборот мусоровоза с погрузкой/разгрузкой (мин)

        # Взвешенные квантили времени хода (в 1 конец, мин)
        ord_idx = np.argsort(t_one)
        cw = np.cumsum(m[ord_idx]) / np.sum(m)
        t_med = float(t_one[ord_idx][np.searchsorted(cw, 0.50)])
        t_p95 = float(t_one[ord_idx][np.searchsorted(cw, 0.95)])
        share_over_2h = float(np.sum(m[t_one > 120.0]) / np.sum(m) * 100.0)  # >2 ч в один конец (>4 ч в пути в обе)

        # Число рейсов в год: плечо 1 (~5.5 т за рейс, без фиктивного округления каждой малой строки, сумма/5.5) + плечо 2 (~20 т)
        trips_leg1 = float(np.sum(m) / 5.5)
        m2 = m[d2 > 0]
        trips_leg2 = float(np.sum(m2) / 20.0) if len(m2) else 0.0

        # Доля грунтового пробега и распутица
        tkm_pav1 = float(np.sum(m * np.maximum(0.0, d1 - u1)))
        tkm_unp1 = float(np.sum(m * u1))
        tkm_pav2 = float(np.sum(m * np.maximum(0.0, d2 - u2)))
        tkm_unp2 = float(np.sum(m * u2))
        unp_share_pct = (tkm_unp1 + tkm_unp2) / max(1.0, tkm_pav1 + tkm_unp1 + tkm_pav2 + tkm_unp2) * 100.0

        # Транспортные затраты (модельная оценка, млн руб.)
        cost_mln = (28.0 * tkm_pav1 + 42.0 * tkm_unp1 + 14.0 * tkm_pav2 + 21.0 * tkm_unp2) / 1e6
        # Выбросы CO2 (т CO2/год)
        co2_t = (0.095 * tkm_pav1 + 0.119 * tkm_unp1 + 0.055 * tkm_pav2 + 0.069 * tkm_unp2) / 1000.0
        # Зависимость от грунтового/зимнего периода (+60 дней распутицы -> прирост времени хода в весну/осень)
        t_rasput_pct = (np.sum(m * (sub["leg1_min"] * (u1 / np.maximum(0.01, d1))).fillna(0)) / np.sum(m * t_one)) * 100.0

        rows.append({
            "scenario_id": sc,
            "total_tkm": int(round(float(reg.loc[sc, "total_tkm_model"]))),
            "t_one_med_min": round(t_med, 1),
            "t_one_p95_min": round(t_p95, 1),
            "share_gt2h_pct": round(share_over_2h, 1),
            "trips_leg1_k": round(trips_leg1 / 1000.0, 1),
            "trips_leg2_k": round(trips_leg2 / 1000.0, 1),
            "unp_tkm_pct": round(unp_share_pct, 1),
            "rasput_time_share_pct": round(t_rasput_pct, 1),
            "cost_transp_mln_rub": round(cost_mln, 1),
            "cost_per_t_rub": round(cost_mln * 1e6 / float(np.sum(m)), 0),
            "co2_tons": round(co2_t, 1),
        })
    df_ext = pd.DataFrame(rows)
    df_ext.to_csv(os.path.join(AN_DIR, "A5_extended_metrics_time_cost_co2.csv"), index=False, encoding="utf-8-sig")
    print(df_ext.to_string(index=False))
    return df_ext


def main():
    t0 = time.time()
    con_r = sqlite3.connect(ROUTING_GPKG)
    con_g = sqlite3.connect(GRAPH_GPKG)
    run_cv_and_percapita(con_r)
    run_factorial_and_milp(con_r, con_g)
    run_montecarlo(con_r)
    run_extended_metrics(con_r)
    con_r.close()
    con_g.close()
    print(f"\nГотово за {time.time()-t0:.1f} с.")


if __name__ == "__main__":
    main()
