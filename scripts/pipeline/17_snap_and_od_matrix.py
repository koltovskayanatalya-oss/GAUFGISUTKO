# -*- coding: utf-8 -*-
"""
17_snap_and_od_matrix.py

ШАГИ 7–8 ДОРОЖНОЙ КАРТЫ: привязка 9 995 МНО и 44 допустимых объектов
к очищенному графу Геопортала (stage1_road_graph.gpkg) и расчёт матрицы
сетевых расстояний `od_matrix`.

Особенности:
  - Двухпроходная привязка: исключает посадку точки на мелкий оторванный тупик (<50 узлов),
    если в пределах 300 м проходит главная сеть (comp_id == 0).
  - Точный учёт положения проекции на ребро (доли длины до u_node и v_node),
    чтобы избежать ошибки дискретизации на длинных перегонах.
  - В `od_matrix` сохраняются: dist_net_km, dist_straight_km, detour_ratio,
    travel_time_min (по speed_f графа), unpaved_km, is_reachable.

Запуск (Python 3.12 QGIS 3.40.14):
  python 17_snap_and_od_matrix.py
"""
import os
import sys
import time
from pathlib import Path
import geopandas as gpd
import numpy as np
import pandas as pd
from pyproj import Geod
from scipy.sparse import csr_matrix
from scipy.sparse.csgraph import dijkstra
from shapely.geometry import Point

_REPO = Path(__file__).resolve().parents[2]
if str(_REPO) not in sys.path:
    sys.path.insert(0, str(_REPO))
import config as cfg

sys.stdout.reconfigure(encoding="utf-8")

ROUTING_GPKG = str(cfg.ROUTING_GPKG)
GRAPH_GPKG = str(cfg.GRAPH_GPKG)
OUT_OD_CSV = str(cfg.ANALYSIS_DIR / "od_matrix_summary_check.csv")
GEOD = Geod(ellps="WGS84")


def geod_dist_km(lon1, lat1, lon2, lat2):
    _, _, d = GEOD.inv(lon1, lat1, lon2, lat2)
    return d / 1000.0


def smart_snap(pts_gdf, edges_gdf, edges_m, comp_sizes, id_col):
    """Привязка точек к рёбрам графа с защитой от мелких оторванных фрагментов."""
    pts_m = pts_gdf[[id_col, "geometry"]].to_crs(32638)
    # 1. Ближайшее любое ребро
    j_any = gpd.sjoin_nearest(pts_m, edges_m[["edge_id", "comp_id", "geometry"]], how="left", distance_col="d_any")
    j_any = j_any[~j_any.index.duplicated(keep="first")].copy()

    # 2. Ближайшее ребро в главной сети (comp_id == 0)
    em0 = edges_m[edges_m["comp_id"] == 0][["edge_id", "comp_id", "geometry"]]
    j_main = gpd.sjoin_nearest(pts_m, em0, how="left", distance_col="d_main")
    j_main = j_main[~j_main.index.duplicated(keep="first")].copy()

    edge_lookup = edges_gdf.set_index("edge_id")
    snapped = []
    for idx in pts_gdf.index:
        r_any = j_any.loc[idx]
        r_m = j_main.loc[idx]
        eid_any = int(r_any["edge_id"])
        cid_any = int(r_any["comp_id"])
        d_any = float(r_any["d_any"])
        d_main = float(r_m["d_main"])
        # Если точка села на мелкий фрагмент (<50 узлов), а главная сеть в 300 м -> берём главную
        if cid_any != 0 and comp_sizes.get(cid_any, 0) < 50 and d_main <= 300.0:
            eid = int(r_m["edge_id"])
            cid = 0
            dist_m = d_main
        else:
            eid = eid_any
            cid = cid_any
            dist_m = d_any

        pt_geom = pts_gdf.loc[idx, "geometry"]
        erow = edge_lookup.loc[eid]
        line = erow["geometry"]
        frac = line.project(pt_geom, normalized=True)
        proj_pt = line.interpolate(frac, normalized=True)

        if dist_m <= 100.0:
            st = "ok_exact"
        elif dist_m <= 500.0:
            st = "ok_review"
        else:
            st = "warning_far"

        snapped.append({
            id_col: pts_gdf.loc[idx, id_col],
            "edge_id": eid,
            "u_node": int(erow["u_node"]),
            "v_node": int(erow["v_node"]),
            "frac": float(frac),
            "edge_len_km": float(erow["length_km"]),
            "edge_time_min": float(erow["travel_time_min"]) if pd.notna(erow["travel_time_min"]) else 0.0,
            "edge_unpaved_km": float(erow["length_km"]) if int(erow["is_unpaved"]) == 1 else 0.0,
            "comp_id": cid,
            "snap_dist_m": round(dist_m, 1),
            "snap_status": st,
            "orig_lon": float(pt_geom.x),
            "orig_lat": float(pt_geom.y),
            "geometry": proj_pt,
        })
    return gpd.GeoDataFrame(snapped, crs="EPSG:4326")


def main():
    t0 = time.time()
    print("Загрузка слоёв...")
    edges = gpd.read_file(GRAPH_GPKG, layer="road_edges")
    nodes = gpd.read_file(GRAPH_GPKG, layer="road_nodes")
    comp_sizes = nodes["comp_id"].value_counts().to_dict()

    mno = gpd.read_file(ROUTING_GPKG, layer="mno_points")
    oi = gpd.read_file(ROUTING_GPKG, layer="infrastructure_active")
    oi_act = oi[oi["routing_role"].isin(["disposal", "transfer", "processing", "recycling"])].copy()

    edges_m = edges[["edge_id", "comp_id", "geometry"]].to_crs(32638)

    print("Привязка 44 ОИ и 9 995 МНО к графу...")
    snap_oi = smart_snap(oi_act, edges, edges_m, comp_sizes, "facility_id")
    snap_oi = snap_oi.merge(oi_act[["facility_id", "reg_num", "name", "routing_role", "mo_name"]], on="facility_id", how="left")
    snap_mno = smart_snap(mno, edges, edges_m, comp_sizes, "mno_id")
    snap_mno = snap_mno.merge(mno[["mno_id", "mo_name", "np_clean", "mass_model_t"]], on="mno_id", how="left")

    print("Привязка ОИ:", snap_oi["snap_status"].value_counts().to_dict(),
          "| в comp 0:", (snap_oi["comp_id"] == 0).sum(), "/", len(snap_oi))
    print("Привязка МНО:", snap_mno["snap_status"].value_counts().to_dict(),
          "| в comp 0:", (snap_mno["comp_id"] == 0).sum(), "/", len(snap_mno),
          "| макс м:", snap_mno["snap_dist_m"].max())

    # Построение разреженной матрицы весов графа (с параллельными рёбрами берём минимальную длину)
    print("Сборка графа (CSR-матрица)...", flush=True)
    best_edge = {}
    max_nid = int(max(edges["u_node"].max(), edges["v_node"].max()))
    for r in edges.itertuples():
        u, v = int(r.u_node), int(r.v_node)
        a, b = (u, v) if u < v else (v, u)
        w = float(r.length_km)
        tmin = float(r.travel_time_min) if pd.notna(r.travel_time_min) else 0.0
        upv = w if int(r.is_unpaved) == 1 else 0.0
        prev = best_edge.get((a, b))
        if prev is None or w < prev[0]:
            best_edge[(a, b)] = (w, tmin, upv)

    n_pairs = len(best_edge)
    rows_i = np.empty(n_pairs * 2, dtype=np.int32)
    cols_i = np.empty(n_pairs * 2, dtype=np.int32)
    weights = np.empty(n_pairs * 2, dtype=np.float64)
    edge_tu = {}
    for k, ((a, b), (w, tmin, upv)) in enumerate(best_edge.items()):
        rows_i[2 * k], cols_i[2 * k], weights[2 * k] = a, b, w
        rows_i[2 * k + 1], cols_i[2 * k + 1], weights[2 * k + 1] = b, a, w
        edge_tu[(a, b)] = (tmin, upv)
    W = csr_matrix((weights, (rows_i, cols_i)), shape=(max_nid + 1, max_nid + 1))

    # Кратчайшие пути от всех уникальных концевых узлов рёбер объектов (<=88) за 1 вызов Cython Dijkstra
    print("Расчёт кратчайших путей от 44 объектов (SciPy csgraph.dijkstra)...", flush=True)
    ep_nodes = sorted({int(o.u_node) for o in snap_oi.itertuples()} | {int(o.v_node) for o in snap_oi.itertuples()})
    ep_idx = {nid: i for i, nid in enumerate(ep_nodes)}
    dist_mat, pred_mat = dijkstra(W, directed=False, indices=ep_nodes, return_predecessors=True)
    print(f"  Dijkstra завершён за {time.time()-t0:.1f} с", flush=True)

    def trace_tree(ep_row_idx, src_nid, target_nodes):
        pred_row = pred_mat[ep_row_idx]
        res_t = {src_nid: 0.0}
        res_u = {src_nid: 0.0}
        for tgt in target_nodes:
            if tgt in res_t:
                continue
            chain = []
            cur = int(tgt)
            while cur not in res_t:
                p = int(pred_row[cur])
                if p < 0:
                    break
                chain.append((cur, p))
                cur = p
            if cur not in res_t:
                continue
            at, au = res_t[cur], res_u[cur]
            for ch, par in reversed(chain):
                key = (ch, par) if ch < par else (par, ch)
                et, eu = edge_tu[key]
                at += et
                au += eu
                res_t[ch] = at
                res_u[ch] = au
        return res_t, res_u

    # Предподготовка массивов МНО по comp_id
    mno_by_comp = {}
    for cid, grp in snap_mno.groupby("comp_id"):
        mno_by_comp[int(cid)] = {
            "ids": grp["mno_id"].to_numpy(),
            "eids": grp["edge_id"].to_numpy(dtype=np.int64),
            "u": grp["u_node"].to_numpy(dtype=np.int32),
            "v": grp["v_node"].to_numpy(dtype=np.int32),
            "f": grp["frac"].to_numpy(dtype=np.float64),
            "elen": grp["edge_len_km"].to_numpy(dtype=np.float64),
            "etim": grp["edge_time_min"].to_numpy(dtype=np.float64),
            "eupv": grp["edge_unpaved_km"].to_numpy(dtype=np.float64),
            "lon": grp["orig_lon"].to_numpy(dtype=np.float64),
            "lat": grp["orig_lat"].to_numpy(dtype=np.float64),
        }

    # Кэш деревьев времени/грунта для каждой (ep_nid, comp_id)
    tree_cache = {}
    od_chunks = []
    for o in snap_oi.itertuples():
        ocid = int(o.comp_id)
        if ocid not in mno_by_comp:
            continue
        md = mno_by_comp[ocid]
        ou, ov = int(o.u_node), int(o.v_node)
        ru, rv = ep_idx[ou], ep_idx[ov]
        d_ou = o.edge_len_km * o.frac
        d_ov = o.edge_len_km * (1.0 - o.frac)
        t_ou = o.edge_time_min * o.frac
        t_ov = o.edge_time_min * (1.0 - o.frac)
        u_ou = o.edge_unpaved_km * o.frac
        u_ov = o.edge_unpaved_km * (1.0 - o.frac)

        # Достижимость из ou/ov до mu/mv
        dist_ou_u = dist_mat[ru, md["u"]]
        dist_ou_v = dist_mat[ru, md["v"]]
        dist_ov_u = dist_mat[rv, md["u"]]
        dist_ov_v = dist_mat[rv, md["v"]]

        du_via_ou = d_ou + dist_ou_u
        du_via_ov = d_ov + dist_ov_u
        dv_via_ou = d_ou + dist_ou_v
        dv_via_ov = d_ov + dist_ov_v

        du_best = np.minimum(du_via_ou, du_via_ov) + md["f"] * md["elen"]
        dv_best = np.minimum(dv_via_ou, dv_via_ov) + (1.0 - md["f"]) * md["elen"]
        choose_u = du_best <= dv_best
        d_net = np.where(choose_u, du_best, dv_best)
        valid = np.isfinite(d_net)
        if not np.any(valid):
            continue

        # Восстанавливаем время и грунтовку только для достижимых концов
        tgts = set(md["u"][valid].tolist()) | set(md["v"][valid].tolist())
        if (ou, ocid) not in tree_cache:
            tree_cache[(ou, ocid)] = trace_tree(ru, ou, tgts)
        if (ov, ocid) not in tree_cache:
            tree_cache[(ov, ocid)] = trace_tree(rv, ov, tgts)
        tu_map, uu_map = tree_cache[(ou, ocid)]
        tv_map, uv_map = tree_cache[(ov, ocid)]

        end_n = np.where(choose_u, md["u"], md["v"])
        end_f = np.where(choose_u, md["f"], 1.0 - md["f"])
        from_ou = np.where(choose_u, du_via_ou <= du_via_ov, dv_via_ou <= dv_via_ov)

        t_net = np.empty(len(d_net), dtype=np.float64)
        u_net = np.empty(len(d_net), dtype=np.float64)
        same_e = md["eids"] == int(o.edge_id)
        for idx_m in np.flatnonzero(valid):
            if same_e[idx_m]:
                df = abs(md["f"][idx_m] - o.frac)
                d_net[idx_m] = df * o.edge_len_km
                t_net[idx_m] = df * o.edge_time_min
                u_net[idx_m] = df * o.edge_unpaved_km
            else:
                en = int(end_n[idx_m])
                ef = md["f"][idx_m] if choose_u[idx_m] else (1.0 - md["f"][idx_m])
                if from_ou[idx_m]:
                    t_net[idx_m] = t_ou + tu_map.get(en, 0.0) + ef * md["etim"][idx_m]
                    u_net[idx_m] = u_ou + uu_map.get(en, 0.0) + ef * md["eupv"][idx_m]
                else:
                    t_net[idx_m] = t_ov + tv_map.get(en, 0.0) + ef * md["etim"][idx_m]
                    u_net[idx_m] = u_ov + uv_map.get(en, 0.0) + ef * md["eupv"][idx_m]

        lons_v = md["lon"][valid]
        lats_v = md["lat"][valid]
        _, _, d_str_m = GEOD.inv(lons_v, lats_v, np.full_like(lons_v, o.orig_lon), np.full_like(lats_v, o.orig_lat))
        d_str = d_str_m / 1000.0
        d_net_v = d_net[valid]
        det = np.where(d_str > 0.05, d_net_v / np.maximum(d_str, 1e-6), 1.0)

        od_chunks.append(pd.DataFrame({
            "mno_id": md["ids"][valid],
            "facility_id": o.facility_id,
            "routing_role": o.routing_role,
            "dist_net_km": np.round(d_net_v, 3),
            "dist_straight_km": np.round(d_str, 3),
            "detour_ratio": np.round(det, 3),
            "travel_time_min": np.round(t_net[valid], 1),
            "unpaved_km": np.round(u_net[valid], 3),
            "is_reachable": 1,
        }))

    od_df = pd.concat(od_chunks, ignore_index=True)
    print(f"Рассчитано достижимых пар OD: {len(od_df)} за {time.time()-t0:.1f} с", flush=True)

    # Диагностика достижимости и извилистости
    disp = od_df[od_df["routing_role"] == "disposal"]
    reach_mno = set(disp["mno_id"].unique())
    reach_any = set(od_df["mno_id"].unique())
    mno_disp = snap_mno["mno_id"].isin(reach_mno)
    mno_any = snap_mno["mno_id"].isin(reach_any)
    print(f"МНО с достижимым полигоном (disposal): {mno_disp.sum()} / {len(snap_mno)} "
          f"(масса: {snap_mno[mno_disp].mass_model_t.sum():,.0f} / {snap_mno.mass_model_t.sum():,.0f} т = {100*snap_mno[mno_disp].mass_model_t.sum()/snap_mno.mass_model_t.sum():.2f}%)")
    print(f"МНО с любым достижимым ОИ (вкл. МПС/обраб.): {mno_any.sum()} / {len(snap_mno)} "
          f"(масса: {snap_mno[mno_any].mass_model_t.sum():,.0f} / {snap_mno.mass_model_t.sum():,.0f} т)")

    unreach = snap_mno[~mno_any]
    if len(unreach):
        print("МНО вообще без достижимого ОИ (по МО, НП):")
        print(unreach.groupby(["mo_name", "np_clean"]).agg(МНО=("mno_id", "size"), масса=("mass_model_t", "sum")).sort_values("масса", ascending=False).head(15).round(1).to_string())

    # Ближайший полигон для каждого МНО — контроль detour_ratio
    best_disp = disp.sort_values("dist_net_km").groupby("mno_id", as_index=False).first()
    print("Ближайший disposal detour_ratio: мин=%.3f, медиана=%.3f, 95%%=%.3f, >3.0=%d, <0.95=%d" % (
        best_disp["detour_ratio"].min(), best_disp["detour_ratio"].median(),
        best_disp["detour_ratio"].quantile(0.95),
        (best_disp["detour_ratio"] > 3.0).sum(),
        (best_disp["detour_ratio"] < 0.95).sum(),
    ))

    # Сохранение в stage1_road_graph.gpkg (snapped_demand, snapped_facilities и таблица od_matrix)
    print("Сохранение snapped_demand, snapped_facilities и od_matrix в:", GRAPH_GPKG)
    snap_oi.to_file(GRAPH_GPKG, layer="snapped_facilities", driver="GPKG")
    snap_mno.to_file(GRAPH_GPKG, layer="snapped_demand", driver="GPKG")

    # Запись od_matrix как SQLite-таблицы в тот же GeoPackage (быстро и без лимита геометрии)
    import sqlite3
    con = sqlite3.connect(GRAPH_GPKG)
    od_df.to_sql("od_matrix", con, if_exists="replace", index=False)
    con.execute("CREATE INDEX IF NOT EXISTS idx_od_mno ON od_matrix(mno_id)")
    con.execute("CREATE INDEX IF NOT EXISTS idx_od_fac ON od_matrix(facility_id)")
    con.commit()
    con.close()

    best_disp.to_csv(OUT_OD_CSV, index=False, encoding="utf-8-sig")
    print("Готово за %.1f с." % (time.time() - t0))


if __name__ == "__main__":
    main()
