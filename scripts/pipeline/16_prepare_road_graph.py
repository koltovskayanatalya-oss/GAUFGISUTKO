# -*- coding: utf-8 -*-
"""
16_prepare_road_graph.py

ШАГИ 5–6 ДОРОЖНОЙ КАРТЫ: подготовка, топологическая очистка (noding),
расчёт геодезических длин (WGS 84) и проверка связности графа с Геопортала.

Вход:  E:/_ФГИС УТКО/Дорожная сеть/Граф дорог c Геопортала/lines_Граф дорог.shp
Выход: E:/_ФГИС УТКО/WORK/FGISUTKO_24_11_2026/stage1_road_graph.gpkg
         - road_edges (линии с length_m, length_km, speed_kmh, travel_time_min, is_unpaved, comp_id, u_node, v_node)
         - road_nodes (узлы с node_id, comp_id, degree)

Запуск (Python 3.12 из комплекта QGIS 3.40.14):
  python 16_prepare_road_graph.py
"""
import os
import sys
import time
import geopandas as gpd
import networkx as nx
import pandas as pd
from pyproj import Geod
from shapely import STRtree
from shapely.geometry import LineString, MultiLineString, Point
from shapely.ops import split

sys.stdout.reconfigure(encoding="utf-8")

SRC_SHP = r"E:\_ФГИС УТКО\Дорожная сеть\Граф дорог c Геопортала\lines_Граф дорог.shp"
OUT_GPKG = r"E:\_ФГИС УТКО\WORK\FGISUTKO_24_11_2026\stage1_road_graph.gpkg"
GEOD = Geod(ellps="WGS84")

UNPAVED_SET = {
    "труднопроезжие участки грунтовых дорог",
    "грунтовые проселочные дороги",
    "улучшенные грунтовые дороги",
    "полевые и лесные дороги, тропинки",
    "полевые и лесные дороги",
}


def split_at_interior_intersections(geoms, attrs):
    """Разбивает линии только в точках внутренних пересечений с другими линиями (быстрый STRtree noding)."""
    flat_g, flat_a = [], []
    for g, a in zip(geoms, attrs):
        if g is None or g.is_empty:
            continue
        for p in (list(g.geoms) if isinstance(g, MultiLineString) else [g]):
            c = list(p.coords)
            if len(c) >= 2 and (c[0] != c[-1] or len(c) > 2):
                flat_g.append(LineString([(xy[0], xy[1]) for xy in c]))
                flat_a.append(a)

    tree = STRtree(flat_g)
    # Найдём для каждой линии внутренние точки пересечений с соседними
    split_pts = [set() for _ in range(len(flat_g))]
    n_pairs = 0
    for i, gi in enumerate(flat_g):
        cands = tree.query(gi, predicate="intersects")
        ci0, ci1 = gi.coords[0], gi.coords[-1]
        for j in cands:
            if j <= i:
                continue
            gj = flat_g[j]
            inter = gi.intersection(gj)
            if inter.is_empty:
                continue
            pts = []
            if inter.geom_type == "Point":
                pts = [inter]
            elif inter.geom_type == "MultiPoint":
                pts = list(inter.geoms)
            elif inter.geom_type == "GeometryCollection":
                for sub in inter.geoms:
                    if sub.geom_type == "Point":
                        pts.append(sub)
                    elif sub.geom_type == "MultiPoint":
                        pts.extend(sub.geoms)
            if not pts:
                continue
            cj0, cj1 = gj.coords[0], gj.coords[-1]
            for pt in pts:
                xy = (round(pt.x, 7), round(pt.y, 7))
                # Если точка не совпадает с концами i -> нужно разрезать i
                if (abs(xy[0] - ci0[0]) > 1e-6 or abs(xy[1] - ci0[1]) > 1e-6) and \
                   (abs(xy[0] - ci1[0]) > 1e-6 or abs(xy[1] - ci1[1]) > 1e-6):
                    split_pts[i].add(xy)
                    n_pairs += 1
                if (abs(xy[0] - cj0[0]) > 1e-6 or abs(xy[1] - cj0[1]) > 1e-6) and \
                   (abs(xy[0] - cj1[0]) > 1e-6 or abs(xy[1] - cj1[1]) > 1e-6):
                    split_pts[j].add(xy)
                    n_pairs += 1

    out_g, out_a = [], []
    n_split = 0
    for i, (gi, ai) in enumerate(zip(flat_g, flat_a)):
        pts = split_pts[i]
        if not pts:
            out_g.append(gi)
            out_a.append(ai)
            continue
        # Вставим точки проекции на линию по параметру расстояния вдоль линии
        n_split += 1
        d_list = sorted({gi.project(Point(xy)): xy for xy in pts}.items())
        # Пошагово разрезаем по координатам через линейное интерполирование/расстояние
        coords = list(gi.coords)
        cum = [0.0]
        for k in range(1, len(coords)):
            seg_d = ((coords[k][0] - coords[k - 1][0]) ** 2 + (coords[k][1] - coords[k - 1][1]) ** 2) ** 0.5
            cum.append(cum[-1] + seg_d)
        total_d = cum[-1]
        if total_d == 0:
            continue
        # проецируем split-точки на полилинию по долям
        cuts = []
        for dist_along, xy in d_list:
            if 1e-8 < dist_along < total_d - 1e-8:
                cuts.append((dist_along, xy))
        if not cuts:
            out_g.append(gi)
            out_a.append(ai)
            continue
        # Разрезание полилинии по отметкам dist_along
        cur_pts = [coords[0]]
        ci = 1
        cut_idx = 0
        while ci < len(coords):
            while cut_idx < len(cuts) and cuts[cut_idx][0] <= cum[ci] + 1e-10:
                d_cut, xy_cut = cuts[cut_idx]
                if (xy_cut[0] - cur_pts[-1][0]) ** 2 + (xy_cut[1] - cur_pts[-1][1]) ** 2 > 1e-14:
                    cur_pts.append(xy_cut)
                if len(cur_pts) >= 2:
                    out_g.append(LineString(cur_pts))
                    out_a.append(ai)
                cur_pts = [xy_cut]
                cut_idx += 1
            if (coords[ci][0] - cur_pts[-1][0]) ** 2 + (coords[ci][1] - cur_pts[-1][1]) ** 2 > 1e-14:
                cur_pts.append(coords[ci])
            ci += 1
        if len(cur_pts) >= 2:
            out_g.append(LineString(cur_pts))
            out_a.append(ai)
    return out_g, out_a, n_split


def geod_len_m(line):
    c = list(line.coords)
    lons = [p[0] for p in c]
    lats = [p[1] for p in c]
    return GEOD.line_length(lons, lats)


def main():
    t0 = time.time()
    print("Чтение:", SRC_SHP)
    g = gpd.read_file(SRC_SHP)
    if g.crs is None or g.crs.to_epsg() != 4326:
        g = g.to_crs(4326)
    attrs = list(zip(g["orbis_id"], g["id"], g["vid_pokr"], g["speed_f"]))

    print("Топологический noding (поиск и разбиение внутренних пересечений)...")
    edges_g, edges_a, n_split = split_at_interior_intersections(g.geometry, attrs)
    print(f"Разбито исходных линий: {n_split}; итого сегментов: {len(edges_g)} ({time.time()-t0:.1f} с)")

    # Узлы и граф связности
    node_map = {}
    node_coords = []
    u_nodes, v_nodes = [], []
    lengths_m = []
    valid_idx = []

    def get_node(xy):
        k = (round(xy[0], 6), round(xy[1], 6))
        nid = node_map.get(k)
        if nid is None:
            nid = len(node_coords)
            node_map[k] = nid
            node_coords.append(k)
        return nid

    G = nx.Graph()
    for i, geom in enumerate(edges_g):
        lm = geod_len_m(geom)
        if lm < 0.05:
            continue
        c = list(geom.coords)
        u = get_node(c[0])
        v = get_node(c[-1])
        if u == v:
            continue
        valid_idx.append(i)
        u_nodes.append(u)
        v_nodes.append(v)
        lengths_m.append(lm)
        G.add_edge(u, v)

    comps = sorted(nx.connected_components(G), key=len, reverse=True)
    node_comp = {n: cid for cid, comp in enumerate(comps) for n in comp}
    print(f"Узлов: {G.number_of_nodes()}, рёбер: {len(valid_idx)}, компонент: {len(comps)}, главная={len(comps[0])} ({100*len(comps[0])/G.number_of_nodes():.1f}%)")

    rows = []
    for k, i in enumerate(valid_idx):
        orbis_id, src_id, pokr, spd = edges_a[i]
        lm = lengths_m[k]
        lkm = lm / 1000.0
        spd_f = float(spd) if pd.notna(spd) and float(spd) > 0 else None
        tmin = round((lkm / spd_f) * 60.0, 3) if spd_f else None
        p_txt = str(pokr).strip() if pd.notna(pokr) else ""
        rows.append({
            "edge_id": k,
            "u_node": u_nodes[k],
            "v_node": v_nodes[k],
            "src_orbis_id": int(orbis_id) if pd.notna(orbis_id) else None,
            "src_id": int(src_id) if pd.notna(src_id) else None,
            "road_class": p_txt,
            "length_m": round(lm, 2),
            "length_km": round(lkm, 5),
            "speed_kmh": spd_f,
            "travel_time_min": tmin,
            "is_unpaved": 1 if p_txt.lower() in UNPAVED_SET else 0,
            "is_ferry": 0,
            "is_winter_road": 0,
            "comp_id": node_comp[u_nodes[k]],
            "source_data": "Геопортал АО (lines_Граф дорог.shp)",
            "geometry": edges_g[i],
        })

    gdf_edges = gpd.GeoDataFrame(rows, crs="EPSG:4326")
    deg = dict(G.degree())
    node_rows = [
        {"node_id": nid, "comp_id": node_comp[nid], "degree": deg[nid], "geometry": Point(xy)}
        for nid, xy in enumerate(node_coords) if nid in node_comp
    ]
    gdf_nodes = gpd.GeoDataFrame(node_rows, crs="EPSG:4326")

    os.makedirs(os.path.dirname(OUT_GPKG), exist_ok=True)
    if os.path.exists(OUT_GPKG):
        os.remove(OUT_GPKG)
    print("Сохранение в GeoPackage:", OUT_GPKG)
    gdf_edges.to_file(OUT_GPKG, layer="road_edges", driver="GPKG")
    gdf_nodes.to_file(OUT_GPKG, layer="road_nodes", driver="GPKG")
    print(f"ГОТОВО за {time.time()-t0:.1f} с. Суммарная длина сети: {gdf_edges.length_km.sum():,.1f} км")


if __name__ == "__main__":
    main()
