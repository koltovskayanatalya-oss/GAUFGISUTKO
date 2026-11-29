# -*- coding: utf-8 -*-
"""
18_calc_scenarios_S0_S4.py

ШАГ 9 ДОРОЖНОЙ КАРТЫ (Часть 2): расчёт логистических сценариев S0–S4 на основе
od_matrix (stage1_road_graph.gpkg) и базы спроса/объектов (stage1_routing.gpkg),
плюс 6 перекрёстных проверок по регламенту части 2.

Сценарии:
  S0 — Базовый: ближайший достижимый объект захоронения (без ограничений мощности).
  S1 — Двухплечевой: МНО -> ближайший совместимый ОИ (МПС/обработка, если ближе полигона) -> полигон.
  S2 — С ограничениями мощности и остаточной вместимости полигонов: перенаправление
       перегрузов (Шипицыно, Онега, Мартаково, Яренск) по минимальному дополнительному плечу.
  S3 — Плановая схема ТСОО 2026 (A22–A23) с фиксацией дефицита/выбывших объектов ТСОО.
  S4 — Фактическая / действующая региональная схема (A18 + факт приёма 2025 г. fact_2025_t).

Выход:
  - Таблицы в stage1_routing.gpkg: scenario_register, facility_load_summary,
    municipality_summary, scenario_assignments (для 5 сценариев x 13 010 строк).
  - CSV в scripts/analysis/: scenario_register.csv, facility_load_summary.csv,
    municipality_summary.csv, scenarios_crosschecks.txt.

Запуск (Python 3.12 QGIS 3.40.14):
  python 18_calc_scenarios_S0_S4.py
"""
import os
import sqlite3
import sys
import time
import numpy as np
import pandas as pd
from scipy.sparse import csr_matrix
from scipy.sparse.csgraph import dijkstra

sys.stdout.reconfigure(encoding="utf-8")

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

MISSING_MO_RESERVE = [
    {"mo_name": "Пинежский муниципальный округ", "reserve_t": 4455.86, "target_reg": "1-0059-29 / 1-0058-29", "note": "Нет в Слияние_all; факт 2025 Карпогоры 2400.7 т + Воепала 761.7 т"},
    {"mo_name": "Мезенский муниципальный округ", "reserve_t": 1604.30, "target_reg": "1-0143-29 (МПС Каменка) -> 1-0052-29", "note": "Нет в Слияние_all; в реестре МО 1604.3 т"},
    {"mo_name": 'Городской округ "Новая Земля"', "reserve_t": 405.05, "target_reg": "Изолированная система (нет в графе)", "note": "Нет в Слияние_all; в реестре МО 405.05 т"},
]


def build_fac_to_fac_matrix(con_g, sf_df):
    """Строит матрицу кратчайших сетевых расстояний, времени и грунтовки между 44 ОИ."""
    edges = pd.read_sql("SELECT u_node, v_node, length_km, travel_time_min, is_unpaved FROM road_edges", con_g)
    best = {}
    max_n = int(max(edges.u_node.max(), edges.v_node.max()))
    for r in edges.itertuples():
        u, v = int(r.u_node), int(r.v_node)
        a, b = (u, v) if u < v else (v, u)
        w = float(r.length_km)
        tmin = float(r.travel_time_min) if pd.notna(r.travel_time_min) else 0.0
        upv = w if int(r.is_unpaved) == 1 else 0.0
        if (a, b) not in best or w < best[(a, b)][0]:
            best[(a, b)] = (w, tmin, upv)

    n_p = len(best)
    ri = np.empty(n_p * 2, dtype=np.int32)
    ci = np.empty(n_p * 2, dtype=np.int32)
    wi = np.empty(n_p * 2, dtype=np.float64)
    edge_tu = {}
    for k, ((a, b), (w, tmin, upv)) in enumerate(best.items()):
        ri[2 * k], ci[2 * k], wi[2 * k] = a, b, w
        ri[2 * k + 1], ci[2 * k + 1], wi[2 * k + 1] = b, a, w
        edge_tu[(a, b)] = (tmin, upv)
    W = csr_matrix((wi, (ri, ci)), shape=(max_n + 1, max_n + 1))

    ep_nodes = sorted(set(sf_df.u_node.astype(int)) | set(sf_df.v_node.astype(int)))
    ep_idx = {nid: i for i, nid in enumerate(ep_nodes)}
    dmat, pmat = dijkstra(W, directed=False, indices=ep_nodes, return_predecessors=True)

    def path_tu(ep_row, src_nid, tgt_nid):
        if src_nid == tgt_nid:
            return 0.0, 0.0
        pred = pmat[ep_row]
        cur = int(tgt_nid)
        tt, uu = 0.0, 0.0
        while cur != src_nid:
            p = int(pred[cur])
            if p < 0:
                return 0.0, 0.0
            key = (cur, p) if cur < p else (p, cur)
            et, eu = edge_tu[key]
            tt += et
            uu += eu
            cur = p
        return tt, uu

    rows = []
    recs = sf_df.to_dict("records")
    for f1 in recs:
        for f2 in recs:
            if f1["facility_id"] == f2["facility_id"] or int(f1["comp_id"]) != int(f2["comp_id"]):
                continue
            u1, v1, fr1, l1, t1, up1 = int(f1["u_node"]), int(f1["v_node"]), float(f1["frac"]), float(f1["edge_len_km"]), float(f1["edge_time_min"]), float(f1["edge_unpaved_km"])
            u2, v2, fr2, l2, t2, up2 = int(f2["u_node"]), int(f2["v_node"]), float(f2["frac"]), float(f2["edge_len_km"]), float(f2["edge_time_min"]), float(f2["edge_unpaved_km"])
            cands = [
                (u1, fr1 * l1, fr1 * t1, fr1 * up1, u2, fr2 * l2, fr2 * t2, fr2 * up2),
                (u1, fr1 * l1, fr1 * t1, fr1 * up1, v2, (1 - fr2) * l2, (1 - fr2) * t2, (1 - fr2) * up2),
                (v1, (1 - fr1) * l1, (1 - fr1) * t1, (1 - fr1) * up1, u2, fr2 * l2, fr2 * t2, fr2 * up2),
                (v1, (1 - fr1) * l1, (1 - fr1) * t1, (1 - fr1) * up1, v2, (1 - fr2) * l2, (1 - fr2) * t2, (1 - fr2) * up2),
            ]
            best_c = None
            best_d = 1e18
            for su, sd, st, sup, eu, ed, et, eup in cands:
                dn = dmat[ep_idx[su], eu]
                if not np.isfinite(dn):
                    continue
                tot = sd + dn + ed
                if tot < best_d:
                    best_d = tot
                    best_c = (su, st, sup, eu, et, eup, dn)
            if best_c is None:
                continue
            su, st, sup, eu, et, eup, _ = best_c
            pt, pu = path_tu(ep_idx[su], su, eu)
            rows.append({
                "from_fid": f1["facility_id"],
                "to_fid": f2["facility_id"],
                "to_role": f2["routing_role"],
                "leg2_km": round(best_d, 3),
                "leg2_min": round(st + pt + et, 1),
                "leg2_unp_km": round(sup + pu + eup, 3),
            })
    return pd.DataFrame(rows)


def is_stream_allowed(stream_short, allowed_str):
    if not allowed_str:
        return False
    return stream_short in [x.strip() for x in str(allowed_str).split(";")]


def main():
    t0 = time.time()
    print("Загрузка данных из stage1_routing.gpkg и stage1_road_graph.gpkg...", flush=True)
    con_r = sqlite3.connect(ROUTING_GPKG)
    con_g = sqlite3.connect(GRAPH_GPKG)

    dem = pd.read_sql(
        'SELECT fid AS demand_fid, "Идентификатор" AS mno_id, "Муниципальное образование" AS mo_name, '
        'np_clean, "_Тип контейнера (бункера)" AS stream_raw, freq_status, is_conditional_freq, '
        'possible_dup_15m, mass_model_t, mass_cal_t, mass_cal_cap_t '
        'FROM mno_demand',
        con_r,
    )
    dem["stream"] = dem["stream_raw"].map(STREAM_SHORT).fillna("СТКО")
    # На всякий случай заполним NaN нулями
    for col in ("mass_model_t", "mass_cal_t", "mass_cal_cap_t"):
        dem[col] = dem[col].fillna(0.0).astype(float)

    fac_all = pd.read_sql(
        "SELECT facility_id, reg_num, name, mo_name, obj_type, routing_role, allowed_streams, "
        "power_year_t, rest_cap_t, cap_status, fact_2025_t, coord_check_status FROM infrastructure_active",
        con_r,
    )
    fac_act = fac_all[fac_all["routing_role"].isin(["disposal", "transfer", "processing", "recycling"])].copy()
    reg_to_fid = dict(zip(fac_act["reg_num"], fac_act["facility_id"]))
    fid_info = fac_act.set_index("facility_id").to_dict("index")

    sf = pd.read_sql(
        "SELECT facility_id, reg_num, name, routing_role, comp_id, u_node, v_node, frac, edge_len_km, edge_time_min, edge_unpaved_km "
        "FROM snapped_facilities",
        con_g,
    )
    od = pd.read_sql(
        "SELECT mno_id, facility_id, routing_role, dist_net_km, dist_straight_km, travel_time_min, unpaved_km "
        "FROM od_matrix",
        con_g,
    )

    print("Расчёт матрицы расстояний ОИ -> ОИ (второе плечо)...", flush=True)
    fac_od = build_fac_to_fac_matrix(con_g, sf)
    # Ближайший disposal от каждого transfer / processing / recycling
    leg2_best = (
        fac_od[fac_od["to_role"] == "disposal"]
        .sort_values("leg2_km")
        .groupby("from_fid", as_index=False)
        .first()
        .set_index("from_fid")
        .to_dict("index")
    )

    # Быстрые словари OD для каждого МНО
    od_disp = od[od["routing_role"] == "disposal"].sort_values(["mno_id", "dist_net_km"])
    od_all = od.sort_values(["mno_id", "dist_net_km"])

    # Предпостроим индекс OD: (mno_id) -> список кандидатов (facility_id, role, km, min, unp)
    cand_disp = {}
    for mid, grp in od_disp.groupby("mno_id"):
        cand_disp[mid] = list(zip(grp["facility_id"], grp["dist_net_km"], grp["travel_time_min"], grp["unpaved_km"]))

    cand_all = {}
    for mid, grp in od_all.groupby("mno_id"):
        cand_all[mid] = list(zip(grp["facility_id"], grp["routing_role"], grp["dist_net_km"], grp["travel_time_min"], grp["unpaved_km"]))

    # Маппинг OD (mno_id, fid) -> (km, min, unp) для прямого поиска целевых объектов S3/S4
    od_pair = {}
    for r in od.itertuples():
        od_pair[(r.mno_id, r.facility_id)] = (float(r.dist_net_km), float(r.travel_time_min), float(r.unpaved_km))

    def nearest_compatible(mid, stream, prefer_roles=None, allow_rtko_on_disposal=True):
        cands = cand_all.get(mid, [])
        # Для потоков СТКО/КГО или если задана строгая роль:
        for fid, role, km, tm, up in cands:
            if prefer_roles and role not in prefer_roles:
                continue
            if is_stream_allowed(stream, fid_info[fid]["allowed_streams"]):
                return fid, role, km, tm, up
        # Если РТКО не имеет локального сортировочного/перераб. ОИ в радиусе 30 км,
        # в реальной районной схеме оно едет на местный disposal (без межрегионального пробега за 600 км)
        if stream == "РТКО" and allow_rtko_on_disposal:
            for fid, role, km, tm, up in cands:
                if role == "disposal":
                    return fid, role, km, tm, up
        for fid, role, km, tm, up in cands:
            if is_stream_allowed(stream, fid_info[fid]["allowed_streams"]) or (stream == "РТКО" and allow_rtko_on_disposal):
                return fid, role, km, tm, up
        return None

    def pick_from_reg_list(mid, stream, reg_list, fallback_any=True, max_transfer_km=20.0):
        """Выбирает БЛИЖАЙШИЙ достижимый объект из разрешённого списка reg_num для МО."""
        matches = []
        for reg in reg_list:
            fid = reg_to_fid.get(reg)
            if not fid or (mid, fid) not in od_pair:
                continue
            role = fid_info[fid]["routing_role"]
            km, tm, up = od_pair[(mid, fid)]
            if role == "transfer" and km > max_transfer_km:
                continue
            if is_stream_allowed(stream, fid_info[fid]["allowed_streams"]) or (stream == "РТКО" and role == "disposal"):
                matches.append((km, fid, role, tm, up))
        if matches:
            matches.sort(key=lambda x: x[0])
            km, fid, role, tm, up = matches[0]
            return fid, role, km, tm, up
        if fallback_any:
            res = nearest_compatible(mid, stream, prefer_roles={"disposal"})
            if res:
                return res
            return nearest_compatible(mid, stream)
        return None

    # =========================================================================
    # РЕГЛАМЕНТНЫЕ ПРАВИЛА S3 (ТСОО 2026) И S4 (ФАКТ A18 + fact_2025_t) ПО МО
    # =========================================================================
    # Для каждого МО приоритет действующих объектов по ТСОО 2026 (A22):
    S3_MO_TARGETS = {
        'Городской округ "Архангельск"': ["1-0137-29", "1-0039-29", "1-0038-29", "1-0079-29", "1-0078-29", "1-0080-29"],
        'Городской округ "Новодвинск"': ["1-0038-29", "1-0137-29", "1-0039-29"],
        'Муниципальный округ "Северодвинск"': ["1-0043-29"],
        "Приморский муниципальный округ": ["2-0035-29", "2-0034-29", "1-0118-29", "1-0109-29", "1-0110-29", "1-0111-29", "1-0038-29", "1-0043-29"],
        "Вельский муниципальный округ": ["1-0035-29"],
        "Верхнетоемский муниципальный округ": ["1-0073-29", "1-0074-29", "1-0050-29", "1-0037-29"],
        "Вилегодский муниципальный округ": ["1-0040-29", "1-0082-29"],  # полигон в Вилегодском отсутствует в 44 ОИ -> Коряжма
        "Виноградовский муниципальный округ": ["1-0037-29", "1-0077-29", "1-0076-29"],
        "Каргопольский муниципальный округ": ["1-0044-29", "1-0053-29"],
        "Коношский муниципальный район": ["2-0014-29", "1-0053-29"],
        'Городской округ "Коряжма"': ["1-0040-29"],
        'Городской округ "Котлас"': ["1-0040-29"],
        "Котласский муниципальный округ": ["1-0040-29", "1-0046-29", "1-0050-29"],
        "Красноборский муниципальный округ": ["1-0050-29", "1-0081-29"],
        "Ленский муниципальный район": ["1-0136-29", "1-0082-29", "1-0040-29"],
        "Лешуконский муниципальный округ": ["1-0052-29"],
        'Городской округ "Мирный" (ЗАТО)': ["1-0042-29"],
        "Няндомский муниципальный округ": ["1-0053-29"],
        "Онежский муниципальный округ": ["1-0057-29", "1-0069-29"],
        "Плесецкий муниципальный округ": ["1-0060-29", "1-0044-29"],  # Североонежск 2-0028-29 выведен -> Плесецк
        "Устьянский муниципальный округ": ["1-0035-29", "1-0050-29"],  # МПК Октябрьский отсутствует в 44 ОИ
        "Холмогорский муниципальный округ": ["1-0072-29", "1-0122-29", "1-0124-29", "1-0120-29", "1-0123-29"],
        "Шенкурский муниципальный округ": ["2-0027-29"],
    }
    # Какие МО в S3 полагались по A22 на отсутствующие/выбывшие объекты ТСОО:
    S3_UNBUILT_MOS = {
        'Городской округ "Архангельск"', 'Городской округ "Новодвинск"', 'Муниципальный округ "Северодвинск"',
        "Приморский муниципальный округ", "Вилегодский муниципальный округ", "Плесецкий муниципальный округ",
        "Устьянский муниципальный округ",
    }

    # S4 — фактическая региональная схема (A18 + fact_2025_t: Шипицыно закрывается на остатке, Котлас+окрестности -> Коряжма, Плесецк -> Плесецк, Устья -> Вельск/Красноборск)
    S4_MO_TARGETS = {
        'Городской округ "Архангельск"': ["1-0038-29", "1-0079-29"],
        'Городской округ "Новодвинск"': ["1-0038-29"],
        'Муниципальный округ "Северодвинск"': ["1-0043-29"],
        "Приморский муниципальный округ": ["2-0035-29", "2-0034-29", "1-0110-29", "1-0038-29", "1-0043-29"],
        "Вельский муниципальный округ": ["1-0035-29"],
        "Верхнетоемский муниципальный округ": ["1-0050-29", "1-0037-29", "1-0074-29"],
        "Вилегодский муниципальный округ": ["1-0040-29"],
        "Виноградовский муниципальный округ": ["1-0037-29"],
        "Каргопольский муниципальный округ": ["1-0044-29"],
        "Коношский муниципальный район": ["2-0014-29"],
        'Городской округ "Коряжма"': ["1-0040-29"],
        'Городской округ "Котлас"': ["1-0040-29"],
        "Котласский муниципальный округ": ["1-0040-29", "1-0046-29"],
        "Красноборский муниципальный округ": ["1-0050-29"],
        "Ленский муниципальный район": ["1-0136-29", "1-0040-29"],
        "Лешуконский муниципальный округ": ["1-0052-29"],
        'Городской округ "Мирный" (ЗАТО)': ["1-0042-29"],
        "Няндомский муниципальный округ": ["1-0053-29"],
        "Онежский муниципальный округ": ["1-0057-29", "1-0069-29"],
        "Плесецкий муниципальный округ": ["1-0060-29"],
        "Устьянский муниципальный округ": ["1-0035-29", "1-0050-29"],
        "Холмогорский муниципальный округ": ["1-0072-29"],
        "Шенкурский муниципальный округ": ["2-0027-29"],
    }

    dem_recs = dem.to_dict("records")
    all_assign = []

    # --- S0: ближайший disposal (для островов без disposal — ближайший совместимый ОИ) ---
    print("Расчёт S0 (базовый без ограничений)...", flush=True)
    s0_map = {}
    for r in dem_recs:
        mid, st = r["mno_id"], r["stream"]
        res = nearest_compatible(mid, st, prefer_roles={"disposal"})
        if res is None:
            s0_map[r["demand_fid"]] = (None, None, None, None, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, "isolated_no_graph_link")
        else:
            fid, role, km, tm, up = res
            status = "routed_direct" if role == "disposal" else "routed_island_local_only"
            end_fid = fid if role == "disposal" else None
            s0_map[r["demand_fid"]] = (fid, role, end_fid, "disposal" if end_fid else None, km, tm, up, 0.0, 0.0, 0.0, status)

    # --- S1: 2-плечевой (через МПС/обработку, если совместимый ОИ ближе полигона) ---
    print("Расчёт S1 (двухплечевой с перегрузкой и обработкой)...", flush=True)
    s1_map = {}
    for r in dem_recs:
        mid, st = r["mno_id"], r["stream"]
        cands = cand_all.get(mid, [])
        if not cands:
            s1_map[r["demand_fid"]] = (None, None, None, None, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, "isolated_no_graph_link")
            continue
        disp_res = nearest_compatible(mid, st, prefer_roles={"disposal"})
        disp_km = disp_res[2] if (disp_res and disp_res[1] == "disposal") else 1e18

        # Ищем ближайший МПС или объект обработки/утилизации строго ближе ближайшего полигона
        # Для МПС: не дальше 25 км и не дальше 0.45 * d_disposal (чтобы город не ехал на мелкую островную МПС)
        chosen_s1 = None
        for fid, role, km, tm, up in cands:
            if not (is_stream_allowed(st, fid_info[fid]["allowed_streams"]) or (st == "РТКО" and role == "disposal")):
                continue
            if role == "disposal":
                chosen_s1 = (fid, role, km, tm, up)
                break
            if role == "transfer":
                if km <= 25.0 and (disp_km > 1e12 or km <= 0.45 * disp_km):
                    chosen_s1 = (fid, role, km, tm, up)
                    break
            elif role in ("processing", "recycling"):
                if km <= 30.0 or disp_km > 1e12:
                    chosen_s1 = (fid, role, km, tm, up)
                    break
        if chosen_s1 is None:
            chosen_s1 = disp_res if disp_res is not None else cands[0]
        fid1, role1, km1, tm1, up1 = chosen_s1
        if role1 == "disposal":
            s1_map[r["demand_fid"]] = (fid1, role1, fid1, "disposal", km1, tm1, up1, 0.0, 0.0, 0.0, "routed_direct")
        else:
            l2 = leg2_best.get(fid1)
            if l2 is not None:
                s1_map[r["demand_fid"]] = (
                    fid1, role1, l2["to_fid"], "disposal",
                    km1, tm1, up1, l2["leg2_km"], l2["leg2_min"], l2["leg2_unp_km"],
                    f"routed_2leg_{role1}",
                )
            else:
                s1_map[r["demand_fid"]] = (fid1, role1, None, None, km1, tm1, up1, 0.0, 0.0, 0.0, "routed_island_local_only")

    # --- S2: ограничения мощности и остаточной вместимости полигонов ---
    # Сортируем строки по убыванию штрафа отклонения (dist_2nd - dist_1st), чтобы дальние от полигона переносились первыми
    print("Расчёт S2 (с ограничениями power_year_t и rest_cap_t)...", flush=True)
    fac_cap = {}
    for fid, info in fid_info.items():
        if info["routing_role"] != "disposal":
            continue
        caps = [float(x) for x in (info["power_year_t"], info["rest_cap_t"]) if pd.notna(x) and float(x) > 0]
        fac_cap[fid] = min(caps) if caps else 1e18

    scored_rows = []
    for r in dem_recs:
        mid = r["mno_id"]
        dlist = cand_disp.get(mid, [])
        if not dlist:
            scored_rows.append((1e18, r))
        elif len(dlist) == 1:
            scored_rows.append((1e12, r))
        else:
            scored_rows.append((dlist[1][1] - dlist[0][1], r))
    scored_rows.sort(key=lambda x: x[0], reverse=True)

    fac_used = {fid: 0.0 for fid in fac_cap}
    s2_map = {}
    for _, r in scored_rows:
        mid, st, mass = r["mno_id"], r["stream"], float(r["mass_model_t"])
        dlist = cand_disp.get(mid, [])
        if not dlist:
            # Острова без disposal
            res = nearest_compatible(mid, st)
            if res is None:
                s2_map[r["demand_fid"]] = (None, None, None, None, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, "isolated_no_graph_link")
            else:
                fid, role, km, tm, up = res
                s2_map[r["demand_fid"]] = (fid, role, None, None, km, tm, up, 0.0, 0.0, 0.0, "routed_island_local_only")
            continue

        chosen = None
        for idx_c, (fid, km, tm, up) in enumerate(dlist):
            if fac_used[fid] + mass <= fac_cap[fid] + 1e-6:
                chosen = (fid, km, tm, up, idx_c > 0)
                break
        if chosen is None:
            # Если все достижимые заполнены, оставляем на наименее загруженном (fallback)
            fid, km, tm, up = dlist[0]
            chosen = (fid, km, tm, up, False)
        fid, km, tm, up, was_redir = chosen
        fac_used[fid] += mass
        st_lbl = "routed_redirected_cap" if was_redir else "routed_direct"
        s2_map[r["demand_fid"]] = (fid, "disposal", fid, "disposal", km, tm, up, 0.0, 0.0, 0.0, st_lbl)

    # --- S3: плановая ТСОО 2026 (A22-A23) ---
    print("Расчёт S3 (плановая ТСОО 2026 с учётом дефицита ОИ)...", flush=True)
    s3_map = {}
    for r in dem_recs:
        mid, st, mo = r["mno_id"], r["stream"], r["mo_name"]
        regs = S3_MO_TARGETS.get(mo, [])
        # Если в МО у города/села есть локальный МПС в пределах 15 км и он в списке (например, Бревенник/Кегостров/Урдома/Ясный/Вознесенье), отдаём ему плечо 1
        res = pick_from_reg_list(mid, st, regs, fallback_any=True)
        if res is None:
            s3_map[r["demand_fid"]] = (None, None, None, None, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, "isolated_no_graph_link")
            continue
        fid1, role1, km1, tm1, up1 = res
        # Для processing/transfer проверим 2-е плечо на ближайший полигон
        if role1 == "disposal":
            tag = "routed_tsoo_unbuilt_fallback" if mo in S3_UNBUILT_MOS else "routed_tsoo_active"
            s3_map[r["demand_fid"]] = (fid1, role1, fid1, "disposal", km1, tm1, up1, 0.0, 0.0, 0.0, tag)
        else:
            l2 = leg2_best.get(fid1)
            if l2 is not None:
                tag = "routed_tsoo_2leg_fallback" if mo in S3_UNBUILT_MOS else "routed_tsoo_2leg"
                s3_map[r["demand_fid"]] = (fid1, role1, l2["to_fid"], "disposal", km1, tm1, up1, l2["leg2_km"], l2["leg2_min"], l2["leg2_unp_km"], tag)
            else:
                s3_map[r["demand_fid"]] = (fid1, role1, None, None, km1, tm1, up1, 0.0, 0.0, 0.0, "routed_island_local_only")

    # --- S4: фактическая схема (A18 + fact_2025_t) ---
    print("Расчёт S4 (фактическая схема А.18 + факт 2025 г.)...", flush=True)
    s4_map = {}
    # В S4 Котласский округ частично (до 2 851 т — сельские МНО ближе к Шипицыно) может идти на Шипицыно, г. Котлас -> Коряжма
    ship_fid = reg_to_fid.get("1-0046-29")
    kor_fid = reg_to_fid.get("1-0040-29")
    ship_used_s4 = 0.0
    for r in dem_recs:
        mid, st, mo, mass = r["mno_id"], r["stream"], r["mo_name"], float(r["mass_model_t"])
        regs = S4_MO_TARGETS.get(mo, [])
        if mo == "Котласский муниципальный округ" and ship_fid and (mid, ship_fid) in od_pair and (mid, kor_fid) in od_pair:
            d_sh = od_pair[(mid, ship_fid)][0]
            d_kr = od_pair[(mid, kor_fid)][0]
            if d_sh < d_kr and ship_used_s4 + mass <= 2851.0:
                km, tm, up = od_pair[(mid, ship_fid)]
                ship_used_s4 += mass
                s4_map[r["demand_fid"]] = (ship_fid, "disposal", ship_fid, "disposal", km, tm, up, 0.0, 0.0, 0.0, "routed_fact_A18")
                continue
        res = pick_from_reg_list(mid, st, regs, fallback_any=True)
        if res is None:
            s4_map[r["demand_fid"]] = (None, None, None, None, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, "isolated_no_graph_link")
        else:
            fid1, role1, km1, tm1, up1 = res
            if role1 == "disposal":
                s4_map[r["demand_fid"]] = (fid1, role1, fid1, "disposal", km1, tm1, up1, 0.0, 0.0, 0.0, "routed_fact_A18")
            else:
                l2 = leg2_best.get(fid1)
                if l2 is not None:
                    s4_map[r["demand_fid"]] = (fid1, role1, l2["to_fid"], "disposal", km1, tm1, up1, l2["leg2_km"], l2["leg2_min"], l2["leg2_unp_km"], "routed_fact_2leg")
                else:
                    s4_map[r["demand_fid"]] = (fid1, role1, None, None, km1, tm1, up1, 0.0, 0.0, 0.0, "routed_island_local_only")

    scenarios = [("S0", s0_map), ("S1", s1_map), ("S2", s2_map), ("S3", s3_map), ("S4", s4_map)]
    assign_rows = []
    for sc_id, sc_map in scenarios:
        for r in dem_recs:
            dfid = r["demand_fid"]
            f1, r1, f2, r2, km1, tm1, up1, km2, tm2, up2, st_lbl = sc_map[dfid]
            tot_km = km1 + km2
            assign_rows.append({
                "scenario_id": sc_id,
                "demand_fid": dfid,
                "mno_id": r["mno_id"],
                "mo_name": r["mo_name"],
                "np_clean": r["np_clean"],
                "stream": r["stream"],
                "is_conditional_freq": int(r["is_conditional_freq"]),
                "possible_dup_15m": int(r["possible_dup_15m"]),
                "mass_model_t": r["mass_model_t"],
                "mass_cal_t": r["mass_cal_t"],
                "mass_cal_cap_t": r["mass_cal_cap_t"],
                "leg1_facility_id": f1,
                "leg1_role": r1,
                "leg2_facility_id": f2,
                "leg2_role": r2,
                "leg1_km": round(km1, 3),
                "leg1_min": round(tm1, 1),
                "leg1_unp_km": round(up1, 3),
                "leg2_km": round(km2, 3),
                "leg2_min": round(tm2, 1),
                "leg2_unp_km": round(up2, 3),
                "total_km": round(tot_km, 3),
                "tkm_model": round(r["mass_model_t"] * tot_km, 2),
                "tkm_cal": round(r["mass_cal_t"] * tot_km, 2),
                "tkm_cap": round(r["mass_cal_cap_t"] * tot_km, 2),
                "route_status": st_lbl,
            })
    df_asg = pd.DataFrame(assign_rows)

    # =========================================================================
    # СВОДНЫЕ ТАБЛИЦЫ: scenario_register, facility_load_summary, municipality_summary
    # =========================================================================
    sc_names = {
        "S0": "Базовый: ближайший полигон (без ограничений)",
        "S1": "Двухплечевой: через МПС / обработку на полигон",
        "S2": "С ограничениями мощности и остатка полигонов",
        "S3": "Плановая схема ТСОО 2026 (А.22–А.23)",
        "S4": "Фактическая схема (А.18 + факт 2025 г.)",
    }
    reg_rows = []
    for sc_id, grp in df_asg.groupby("scenario_id"):
        iso = grp["route_status"] == "isolated_no_graph_link"
        routed = grp[~iso]
        no_kor = grp[grp["mo_name"] != 'Городской округ "Коряжма"']
        reg_rows.append({
            "scenario_id": sc_id,
            "scenario_name": sc_names[sc_id],
            "total_model_t": round(grp["mass_model_t"].sum(), 1),
            "routed_model_t": round(routed["mass_model_t"].sum(), 1),
            "isolated_model_t": round(grp[iso]["mass_model_t"].sum(), 1),
            "no_koryazhma_model_t": round(no_kor["mass_model_t"].sum(), 1),
            "cond_freq_model_t": round(grp[grp["is_conditional_freq"] == 1]["mass_model_t"].sum(), 1),
            "leg1_tkm_model": round(grp["mass_model_t"].mul(grp["leg1_km"]).sum(), 0),
            "leg2_tkm_model": round(grp["mass_model_t"].mul(grp["leg2_km"]).sum(), 0),
            "total_tkm_model": round(grp["tkm_model"].sum(), 0),
            "total_tkm_no_kor": round(no_kor["tkm_model"].sum(), 0),
            "w_avg_km_model": round(grp["tkm_model"].sum() / max(routed["mass_model_t"].sum(), 1e-6), 2),
            "w_avg_unp_km_model": round(grp["mass_model_t"].mul(grp["leg1_unp_km"] + grp["leg2_unp_km"]).sum() / max(routed["mass_model_t"].sum(), 1e-6), 2),
            "total_cal_t": round(grp["mass_cal_t"].sum(), 1),
            "total_tkm_cal": round(grp["tkm_cal"].sum(), 0),
            "total_cap_t": round(grp["mass_cal_cap_t"].sum(), 1),
            "total_tkm_cap": round(grp["tkm_cap"].sum(), 0),
            "n_2leg_rows": int((grp["leg2_km"] > 0).sum()),
            "n_redirected_rows": int(grp["route_status"].str.contains("redirect").sum()),
        })
    df_reg = pd.DataFrame(reg_rows)

    # Нагрузка на каждый объект по сценариям (учитываем прямое поступление по leg1 и конечное захоронение по leg2)
    fac_rows = []
    for sc_id, grp in df_asg.groupby("scenario_id"):
        # Входящий поток (плечо 1) и финальное захоронение (leg2_facility_id, либо leg1 если остров без leg2)
        in1 = grp.groupby("leg1_facility_id")[["mass_model_t", "mass_cal_t", "mass_cal_cap_t"]].sum()
        dis = grp.dropna(subset=["leg2_facility_id"]).groupby("leg2_facility_id")[["mass_model_t", "mass_cal_t", "mass_cal_cap_t"]].sum()
        for f in fac_act.itertuples():
            fid = f.facility_id
            m_in = float(in1.loc[fid, "mass_model_t"]) if fid in in1.index else 0.0
            m_disp = float(dis.loc[fid, "mass_model_t"]) if fid in dis.index else 0.0
            m_cal_eff = float(dis.loc[fid, "mass_cal_t"]) if (f.routing_role == "disposal" and fid in dis.index) else (float(in1.loc[fid, "mass_cal_t"]) if fid in in1.index else 0.0)
            m_cap_eff = float(dis.loc[fid, "mass_cal_cap_t"]) if (f.routing_role == "disposal" and fid in dis.index) else (float(in1.loc[fid, "mass_cal_cap_t"]) if fid in in1.index else 0.0)
            load_eff = m_disp if f.routing_role == "disposal" else m_in
            pwr = float(f.power_year_t) if pd.notna(f.power_year_t) else None
            rst = float(f.rest_cap_t) if pd.notna(f.rest_cap_t) else None
            f25 = float(f.fact_2025_t) if pd.notna(f.fact_2025_t) else None
            over_p = (load_eff > pwr + 0.5) if pwr else False
            over_r = (load_eff > rst + 0.5) if rst else False
            fac_rows.append({
                "scenario_id": sc_id,
                "facility_id": fid,
                "reg_num": f.reg_num,
                "name": f.name,
                "mo_name": f.mo_name,
                "routing_role": f.routing_role,
                "power_year_t": pwr,
                "rest_cap_t": rst,
                "fact_2025_t": f25,
                "leg1_intake_model_t": round(m_in, 1),
                "final_disposal_model_t": round(m_disp, 1),
                "load_effective_model_t": round(load_eff, 1),
                "load_cal_t": round(m_cal_eff, 1),
                "load_cap_t": round(m_cap_eff, 1),
                "util_power_pct": round(100.0 * load_eff / pwr, 1) if pwr else None,
                "years_rest_left": round(rst / load_eff, 2) if (rst and load_eff > 0) else None,
                "overload_power": int(over_p),
                "overload_rest": int(over_r),
            })
    df_fac = pd.DataFrame(fac_rows)

    # Сводка по МО и сценариям
    df_mo = (
        df_asg.groupby(["scenario_id", "mo_name"], as_index=False)
        .agg(
            mass_model_t=("mass_model_t", "sum"),
            mass_cal_t=("mass_cal_t", "sum"),
            mass_cal_cap_t=("mass_cal_cap_t", "sum"),
            tkm_model=("tkm_model", "sum"),
            tkm_cal=("tkm_cal", "sum"),
            tkm_cap=("tkm_cap", "sum"),
            cond_freq_t=("mass_model_t", lambda s: s[df_asg.loc[s.index, "is_conditional_freq"] == 1].sum()),
            isolated_t=("mass_model_t", lambda s: s[df_asg.loc[s.index, "route_status"] == "isolated_no_graph_link"].sum()),
        )
    )
    df_mo["w_avg_km_model"] = (df_mo["tkm_model"] / np.maximum(df_mo["mass_model_t"] - df_mo["isolated_t"], 1e-6)).round(2)

    # =========================================================================
    # 6 ОБЯЗАТЕЛЬНЫХ ПЕРЕКРЁСТНЫХ ПРОВЕРОК ("Делай 9")
    # =========================================================================
    exp_mod, exp_cal, exp_cap = dem["mass_model_t"].sum(), dem["mass_cal_t"].sum(), dem["mass_cal_cap_t"].sum()
    chk_lines = []
    chk_lines.append("=" * 78)
    chk_lines.append("ИТОГИ СЦЕНАРИЕВ S0–S4 И 6 ПЕРЕКРЁСТНЫХ ПРОВЕРОК")
    chk_lines.append("=" * 78)
    chk_lines.append("\n[Проверка 1] Массовый баланс (должен совпадать с 312 959.2 / 306 694.4 / 268 047.2 т):")
    for r in df_reg.itertuples():
        d_m = r.total_model_t - exp_mod
        d_c = r.total_cal_t - exp_cal
        d_p = r.total_cap_t - exp_cap
        chk_lines.append(f"  {r.scenario_id}: model={r.total_model_t:,.1f} (Δ={d_m:+.2f}), cal={r.total_cal_t:,.1f} (Δ={d_c:+.2f}), cap={r.total_cap_t:,.1f} (Δ={d_p:+.2f}) | изолир={r.isolated_model_t:,.1f} т")

    chk_lines.append("\n[Проверка 2] Перегруженные полигоны по мощности (power_year_t) и остатку (rest_cap_t):")
    for sc_id in ["S0", "S1", "S2", "S3", "S4"]:
        sub = df_fac[(df_fac["scenario_id"] == sc_id) & (df_fac["routing_role"] == "disposal") & ((df_fac["overload_power"] == 1) | (df_fac["overload_rest"] == 1))]
        chk_lines.append(f"  {sc_id}: перегружено полигонов = {len(sub)}")
        for o in sub.itertuples():
            chk_lines.append(f"     - {o.reg_num} ({o.name[:45]}): {o.load_effective_model_t:,.1f} т при мощн={o.power_year_t} / ост={o.rest_cap_t}")

    chk_lines.append("\n[Проверка 3] Разбивка по потокам СТКО / РТКО / КГО и 2 плечам (сценарий S1 и S0):")
    for sc_id in ["S0", "S1"]:
        sub = df_asg[df_asg["scenario_id"] == sc_id]
        st_sum = sub.groupby("stream").agg(t=("mass_model_t", "sum"), tkm=("tkm_model", "sum"))
        chk_lines.append(f"  {sc_id}: СТКО={st_sum.loc['СТКО','t']:,.0f} т ({st_sum.loc['СТКО','tkm']:,.0f} т*км), "
                         f"РТКО={st_sum.loc['РТКО','t']:,.0f} т ({st_sum.loc['РТКО','tkm']:,.0f} т*км), "
                         f"КГО={st_sum.loc['КГО','t']:,.0f} т ({st_sum.loc['КГО','tkm']:,.0f} т*км)")
    s1_r = df_reg[df_reg["scenario_id"] == "S1"].iloc[0]
    chk_lines.append(f"  S1 2-плечевых строк: {s1_r['n_2leg_rows']} из 13010; плечо1={s1_r['leg1_tkm_model']:,.0f} т*км, плечо2={s1_r['leg2_tkm_model']:,.0f} т*км")

    chk_lines.append("\n[Проверка 4] Два итога (с Коряжмой и без неё, mass_scale_mo=18.15) и условная частота:")
    for r in df_reg.itertuples():
        chk_lines.append(f"  {r.scenario_id}: всего={r.total_tkm_model:,.0f} т*км | без Коряжмы={r.total_tkm_no_kor:,.0f} т*км | условная частота={r.cond_freq_model_t:,.0f} т ({100*r.cond_freq_model_t/r.total_model_t:.1f}%)")

    chk_lines.append("\n[Проверка 5] Сравнительная таблица сценариев (3 варианта массы):")
    chk_lines.append(df_reg[["scenario_id", "w_avg_km_model", "w_avg_unp_km_model", "total_tkm_model", "total_tkm_cal", "total_tkm_cap", "n_redirected_rows"]].to_string(index=False))

    chk_lines.append("\n[Проверка 6] Резерв 3 отсутствующих МО (6 465.2 т — не включены в Слияние_all):")
    for m in MISSING_MO_RESERVE:
        chk_lines.append(f"  - {m['mo_name']}: {m['reserve_t']:,.2f} т -> {m['target_reg']} ({m['note']})")

    report_txt = "\n".join(chk_lines)
    print(report_txt, flush=True)

    # Сохранение в stage1_routing.gpkg и CSV
    df_reg.to_sql("scenario_register", con_r, if_exists="replace", index=False)
    df_fac.to_sql("facility_load_summary", con_r, if_exists="replace", index=False)
    df_mo.to_sql("municipality_summary", con_r, if_exists="replace", index=False)
    df_asg.to_sql("scenario_assignments", con_r, if_exists="replace", index=False)
    con_r.commit()
    con_r.close()
    con_g.close()

    df_reg.to_csv(os.path.join(AN_DIR, "scenario_register.csv"), index=False, encoding="utf-8-sig")
    df_fac.to_csv(os.path.join(AN_DIR, "facility_load_summary.csv"), index=False, encoding="utf-8-sig")
    df_mo.to_csv(os.path.join(AN_DIR, "municipality_summary.csv"), index=False, encoding="utf-8-sig")
    with open(os.path.join(AN_DIR, "scenarios_crosschecks.txt"), "w", encoding="utf-8") as f:
        f.write(report_txt)

    print(f"\nСохранено в {ROUTING_GPKG} и {AN_DIR} за {time.time()-t0:.1f} с.", flush=True)


if __name__ == "__main__":
    main()
