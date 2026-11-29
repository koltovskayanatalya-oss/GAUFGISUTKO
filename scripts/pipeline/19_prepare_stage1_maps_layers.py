# -*- coding: utf-8 -*-
"""
19_prepare_stage1_maps_layers.py

ШАГ 11 ДОРОЖНОЙ КАРТЫ: формирование картографических слоёв в stage1_routing.gpkg
и генерация 5 карт этапа 1 (Э1-К01 — Э1-К05) в формате PNG (300 dpi) для отчёта НИР
и проверки в QGIS.

Выходные слои в stage1_routing.gpkg:
  - facility_load_points : 46 ОИ со сводкой нагрузок по сценариям S0–S4 и перегрузами
  - mo_scenario_metrics  : полигоны МО_2 с модельными/факт показателями, плечом и т·км
  - flow_lines_S0, flow_lines_S1, flow_lines_S2, flow_lines_S3, flow_lines_S4 : агрегированные
    линии потоков («НП/МО -> ОИ» и 2-е плечо для S1/S3) с тоннажем и флагом перенаправления

Выходные карты (01_Этап_1_Сценарная_логистика/maps/):
  - E1_K01_mno_mass.png
  - E1_K02_graph_facilities_snapping.png
  - E1_K03_scenario_S0_overloads.png
  - E1_K04_scenario_S2_S4_redirects.png
  - E1_K05_verification_priorities.png

Запуск (Python 3.12 QGIS 3.40.14):
  python 19_prepare_stage1_maps_layers.py
"""
import os
import sqlite3
import sys
import time
import geopandas as gpd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.lines import Line2D
import numpy as np
import pandas as pd
from shapely.geometry import LineString

sys.stdout.reconfigure(encoding="utf-8")

WORK_DIR = os.environ.get("GAU_WORK_DIR", r"E:\_ФГИС УТКО\WORK\FGISUTKO_24_11_2026")
REPO_DIR = os.environ.get("GAU_REPO_DIR", r"E:\_ФГИС УТКО\GAUFGISUTKO_repo")
ROUTING_GPKG = os.path.join(WORK_DIR, "stage1_routing.gpkg")
GRAPH_GPKG = os.path.join(WORK_DIR, "stage1_road_graph.gpkg")
SETTL_GPKG = os.path.join(WORK_DIR, "settlement_mass_points.gpkg")
MAPS_DIR = os.path.join(REPO_DIR, "01_Этап_1_Сценарная_логистика", "maps")
AN_DIR = os.path.join(REPO_DIR, "scripts", "analysis")

MISSING_MOS = {
    "Пинежский муниципальный округ": "Пинежский (4 456 т)",
    "Мезенский муниципальный округ": "Мезенский (1 604 т)",
    "Городской округ \"Новая Земля\"": "Новая Земля (405 т)",
}


def build_flow_lines(df_asg, mno_pts_gdf, fac_gdf, scenario_id):
    """Агрегирует потоки по (mo_name, np_clean, leg1_fid, leg2_fid, is_redir) для читаемой карты."""
    sub = df_asg[(df_asg["scenario_id"] == scenario_id) & (df_asg["route_status"] != "isolated_no_graph_link")].copy()
    mno_xy = {r.mno_id: (r.geometry.x, r.geometry.y) for r in mno_pts_gdf.itertuples()}
    coords = sub["mno_id"].map(mno_xy)
    sub["mx"] = [c[0] for c in coords]
    sub["my"] = [c[1] for c in coords]

    fac_xy = {r.facility_id: (r.geometry.x, r.geometry.y, r.reg_num, r.name) for r in fac_gdf.itertuples()}
    sub["target_fid"] = np.where(
        sub["leg2_facility_id"].notna() & (sub["leg2_km"] == 0),
        sub["leg2_facility_id"],
        sub["leg1_facility_id"],
    )
    sub["is_redirect"] = sub["route_status"].str.contains("redirect").astype(int)
    sub["is_2leg"] = (sub["leg2_km"] > 0).astype(int)

    # Взвешенный центр тяжести НП для чистого рисования
    sub["wmx"] = sub["mx"] * sub["mass_model_t"].clip(lower=0.01)
    sub["wmy"] = sub["my"] * sub["mass_model_t"].clip(lower=0.01)
    grp = sub.groupby(["mo_name", "np_clean", "target_fid", "is_redirect", "is_2leg"], as_index=False).agg(
        mass_model_t=("mass_model_t", "sum"),
        tkm_model=("tkm_model", "sum"),
        wmx=("wmx", "sum"),
        wmy=("wmy", "sum"),
        wsum=("mass_model_t", lambda s: s.clip(lower=0.01).sum()),
        n_rows=("demand_fid", "size"),
    )
    grp["sx"] = grp["wmx"] / grp["wsum"]
    grp["sy"] = grp["wmy"] / grp["wsum"]

    lines = []
    valid_rows = []
    for r in grp.itertuples():
        if r.target_fid not in fac_xy or r.mass_model_t <= 0:
            continue
        tx, ty, treg, tname = fac_xy[r.target_fid]
        if abs(r.sx - tx) < 1e-5 and abs(r.sy - ty) < 1e-5:
            continue
        lines.append(LineString([(r.sx, r.sy), (tx, ty)]))
        valid_rows.append({
            "scenario_id": scenario_id,
            "mo_name": r.mo_name,
            "np_clean": r.np_clean,
            "target_fid": r.target_fid,
            "target_reg": treg,
            "target_name": tname,
            "mass_model_t": round(r.mass_model_t, 2),
            "tkm_model": round(r.tkm_model, 1),
            "n_rows": int(r.n_rows),
            "is_redirect": int(r.is_redirect),
            "is_2leg": int(r.is_2leg),
            "leg_type": "leg1_to_oi",
        })

    # Для двухплечевых сценариев (S1, S3) добавляем 2-е плечо (transfer/processing -> disposal)
    if scenario_id in ("S1", "S3"):
        sub2 = sub[(sub["leg2_km"] > 0) & sub["leg2_facility_id"].notna()]
        grp2 = sub2.groupby(["leg1_facility_id", "leg2_facility_id"], as_index=False).agg(
            mass_model_t=("mass_model_t", "sum"),
            tkm_model=("tkm_model", "sum"),
            n_rows=("demand_fid", "size"),
        )
        for r in grp2.itertuples():
            if r.leg1_facility_id not in fac_xy or r.leg2_facility_id not in fac_xy:
                continue
            sx, sy, _, _ = fac_xy[r.leg1_facility_id]
            tx, ty, treg, tname = fac_xy[r.leg2_facility_id]
            lines.append(LineString([(sx, sy), (tx, ty)]))
            valid_rows.append({
                "scenario_id": scenario_id,
                "mo_name": "Межмуниципальное/2-е плечо",
                "np_clean": str(r.leg1_facility_id)[:8],
                "target_fid": r.leg2_facility_id,
                "target_reg": treg,
                "target_name": tname,
                "mass_model_t": round(r.mass_model_t, 2),
                "tkm_model": round(r.tkm_model, 1),
                "n_rows": int(r.n_rows),
                "is_redirect": 0,
                "is_2leg": 1,
                "leg_type": "leg2_bulk",
            })

    return gpd.GeoDataFrame(valid_rows, geometry=lines, crs="EPSG:4326")


def setup_ax(ax, bounds, title, subtitle):
    ax.set_xlim(bounds[0] - 0.6, bounds[2] + 0.6)
    ax.set_ylim(bounds[1] - 0.35, bounds[3] + 0.35)
    ax.set_facecolor("#f7f9fc")
    ax.grid(True, linestyle=":", linewidth=0.4, color="#cbd5e1", alpha=0.8)
    ax.set_title(title, fontsize=11.5, fontweight="bold", loc="left", pad=20, color="#0f172a")
    ax.text(0.0, 1.015, subtitle, transform=ax.transAxes, fontsize=8.3, color="#475569")
    ax.tick_params(labelsize=7.5)
    ax.set_xlabel("Долгота, °E (WGS 84)   |   Источник: ФГИС УТКО, ГАУ АО «Геопортал», 2026 г.", fontsize=7.8)
    ax.set_ylabel("Широта, °N (WGS 84)", fontsize=8)

    # Стрелка «Север» (правый нижний угол) и масштабная линейка 100 км (на ср. широте ~63°N, 1° lon ≈ 50.5 км)
    ax.annotate(
        "С\n↑",
        xy=(0.965, 0.145),
        xycoords="axes fraction",
        ha="center",
        va="center",
        fontsize=9,
        fontweight="bold",
        color="#0f172a",
        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#94a3b8", alpha=0.9),
        zorder=20,
    )
    # 100 км ≈ 1.98° lon на 63°N -> отрезок в правом нижнем углу
    x_bar1 = bounds[2] - 0.15
    x_bar0 = x_bar1 - 1.98
    y_bar = bounds[1] + 0.10
    ax.plot([x_bar0, x_bar1], [y_bar, y_bar], color="#0f172a", lw=2.5, solid_capstyle="butt", zorder=20)
    ax.plot([x_bar0, x_bar0 + 0.99], [y_bar, y_bar], color="#ffffff", lw=1.1, solid_capstyle="butt", zorder=21)
    ax.text((x_bar0 + x_bar1) / 2, y_bar + 0.16, "0        50       100 км", ha="center", va="bottom",
            fontsize=7.2, fontweight="bold", color="#0f172a",
            bbox=dict(boxstyle="square,pad=0.12", fc="white", ec="none", alpha=0.75), zorder=20)


def main():
    t0 = time.time()
    os.makedirs(MAPS_DIR, exist_ok=True)
    print("Загрузка пространственных слоёв и таблиц сценариев...", flush=True)

    mo1_raw = gpd.read_file(ROUTING_GPKG, layer="MO_1")
    MO1_TO_CANON = {
        'Городской округ "Город Архангельск"': 'Городской округ "Архангельск"',
        'Городской округ "Город Коряжма"': 'Городской округ "Коряжма"',
        'Городской округ "Город Новодвинск"': 'Городской округ "Новодвинск"',
        'Городской округ "Мирный"': 'Городской округ "Мирный" (ЗАТО)',
        'Городской округ "Северодвинск"': 'Муниципальный округ "Северодвинск"',
    }
    mo1_clean = mo1_raw[mo1_raw["address"].notna()].copy()
    mo1_clean["mo_name"] = mo1_clean["address"].replace(MO1_TO_CANON)
    mo2 = mo1_clean.dissolve(by="mo_name", as_index=False)[["mo_name", "geometry"]]
    reg_bnd = gpd.read_file(ROUTING_GPKG, layer="region_boundary")
    fac_act = gpd.read_file(ROUTING_GPKG, layer="infrastructure_active")
    mno_pts = gpd.read_file(ROUTING_GPKG, layer="mno_points")
    cities = gpd.read_file(SETTL_GPKG, layer="cities_mass_points")
    edges = gpd.read_file(GRAPH_GPKG, layer="road_edges")
    snap_mno = gpd.read_file(GRAPH_GPKG, layer="snapped_demand")
    snap_fac = gpd.read_file(GRAPH_GPKG, layer="snapped_facilities")

    con_r = sqlite3.connect(ROUTING_GPKG)
    df_asg = pd.read_sql("SELECT * FROM scenario_assignments", con_r)
    df_fac = pd.read_sql("SELECT * FROM facility_load_summary", con_r)
    df_mo = pd.read_sql("SELECT * FROM municipality_summary", con_r)
    df_reg = pd.read_sql("SELECT * FROM scenario_register", con_r)
    con_r.close()

    # Материковая область для удобного охвата карт (без дальних островов Арктики, кроме вставки/замечания)
    # Архангельская обл. материк ~ [35.0, 60.4, 50.6, 66.6]
    mainland_bounds = (35.2, 60.5, 50.3, 66.5)

    # 1. Слой facility_load_points
    piv_load = df_fac.pivot(index="facility_id", columns="scenario_id", values="load_effective_model_t").add_prefix("load_")
    piv_over = df_fac.pivot(index="facility_id", columns="scenario_id", values="overload_power").add_prefix("over_p_")
    piv_ovr = df_fac.pivot(index="facility_id", columns="scenario_id", values="overload_rest").add_prefix("over_r_")
    fac_load_gdf = fac_act.merge(piv_load, on="facility_id", how="left").merge(piv_over, on="facility_id", how="left").merge(piv_ovr, on="facility_id", how="left")
    fac_load_gdf.to_file(ROUTING_GPKG, layer="facility_load_points", driver="GPKG")

    # 2. Слой mo_scenario_metrics (на растворённых МО_1)
    mo_wkm = df_mo.pivot(index="mo_name", columns="scenario_id", values="w_avg_km_model").add_prefix("w_km_")
    mo_tkm = df_mo.pivot(index="mo_name", columns="scenario_id", values="tkm_model").add_prefix("tkm_")
    mo_base = df_mo[df_mo["scenario_id"] == "S0"][["mo_name", "mass_model_t", "cond_freq_t", "isolated_t"]].set_index("mo_name")
    mo_met = mo2.merge(mo_base, left_on="mo_name", right_index=True, how="left").merge(mo_wkm, left_on="mo_name", right_index=True, how="left").merge(mo_tkm, left_on="mo_name", right_index=True, how="left")
    mo_met["is_missing_mo"] = mo_met["mo_name"].isin(MISSING_MOS.keys()).astype(int)
    mo_met.to_file(ROUTING_GPKG, layer="mo_scenario_metrics", driver="GPKG")

    # 3. Потоковые слои flow_lines_S0..S4
    fl_s0 = build_flow_lines(df_asg, mno_pts, fac_act, "S0")
    fl_s1 = build_flow_lines(df_asg, mno_pts, fac_act, "S1")
    fl_s2 = build_flow_lines(df_asg, mno_pts, fac_act, "S2")
    fl_s3 = build_flow_lines(df_asg, mno_pts, fac_act, "S3")
    fl_s4 = build_flow_lines(df_asg, mno_pts, fac_act, "S4")
    for lyr, gdf_l in [("flow_lines_S0", fl_s0), ("flow_lines_S1", fl_s1), ("flow_lines_S2", fl_s2), ("flow_lines_S3", fl_s3), ("flow_lines_S4", fl_s4)]:
        gdf_l.to_file(ROUTING_GPKG, layer=lyr, driver="GPKG")
    print(f"Слои сохранены в {ROUTING_GPKG} ({time.time()-t0:.1f} с). Генерация PNG-карт...", flush=True)

    # =========================================================================
    # КАРТА Э1-К01: Размещение МНО и модельная масса по городам/МО
    # =========================================================================
    fig, ax = plt.subplots(figsize=(11, 8), dpi=300)
    setup_ax(ax, mainland_bounds,
             "Э1-К01. Размещение мест накопления отходов и модельная масса ТКО (2026 г.)",
             "9 995 МНО в 23 МО (312 959 т/год по mass_model_t); 3 отсутствующих МО показаны с резервом 6 465 т")
    mo_met[mo_met["is_missing_mo"] == 0].plot(ax=ax, color="#eef2f6", edgecolor="#94a3b8", linewidth=0.6)
    mo_met[mo_met["is_missing_mo"] == 1].plot(ax=ax, color="#fef3c7", edgecolor="#d97706", linewidth=0.9, hatch="///")
    mno_pts.plot(ax=ax, markersize=1.4, color="#64748b", alpha=0.45, label="МНО (9 995 точек)")
    c_sizes = np.clip(cities["mass_model_t"].fillna(0) / 140.0, 22, 620)
    cities.plot(ax=ax, markersize=c_sizes, color="#2563eb", edgecolor="white", linewidth=0.8, alpha=0.82, zorder=5)
    label_offsets = {
        "Архангельск": (12, 10),
        "Северодвинск": (-115, 8),
        "Новодвинск": (14, -14),
        "Котлас": (-102, 8),
        "Коряжма": (12, -10),
        "Мирный": (10, 10),
        "Плесецк": (-100, -10),
    }
    for _, row in cities.sort_values("mass_model_t", ascending=False).head(10).iterrows():
        lbl = f"{row['НП']} ({row['mass_model_t']/1000:.1f} тыс. т)"
        off = label_offsets.get(row["НП"], (6, 4))
        ax.annotate(lbl, (row.geometry.x, row.geometry.y), xytext=off, textcoords="offset points",
                    fontsize=7.2, fontweight="bold", color="#1e293b",
                    arrowprops=dict(arrowstyle="-", color="#64748b", lw=0.6),
                    bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="#cbd5e1", alpha=0.9))
    h1 = mpatches.Patch(color="#fef3c7", label="Нет МНО в слое (резерв 6 465 т: Пинежский, Мезенский, Н.Земля)")
    h2 = Line2D([0], [0], marker="o", color="w", markerfacecolor="#2563eb", markersize=8, label="Города и центры НП (размер ~ mass_model_t)")
    h3 = Line2D([0], [0], marker="o", color="w", markerfacecolor="#64748b", markersize=4, label="Контейнерные площадки МНО (9 995)")
    ax.legend(handles=[h2, h3, h1], loc="lower left", fontsize=8, framealpha=0.92)
    plt.tight_layout()
    plt.savefig(os.path.join(MAPS_DIR, "E1_K01_mno_mass.png"), dpi=300)
    plt.close()

    # =========================================================================
    # КАРТА Э1-К02: Дорожный граф, ОИ и диагностика привязки
    # =========================================================================
    fig, ax = plt.subplots(figsize=(11, 8), dpi=300)
    setup_ax(ax, mainland_bounds,
             "Э1-К02. Граф автодорог (Геопортал АО), объекты инфраструктуры и привязка",
             "156 829 сегментов (75 330 км WGS 84); 44 активных ОИ (99,49% массы достижимо) + 2 исключённых; 141 МНО изолировано")
    mo2.plot(ax=ax, color="#f8fafc", edgecolor="#cbd5e1", linewidth=0.5)
    edges[edges["is_unpaved"] == 1].plot(ax=ax, color="#d97706", linewidth=0.35, alpha=0.45)
    edges[edges["is_unpaved"] == 0].plot(ax=ax, color="#334155", linewidth=0.55, alpha=0.65)
    # Нереагирующие/изолированные МНО
    iso_ids = set(df_asg[(df_asg["scenario_id"] == "S0") & (df_asg["route_status"] == "isolated_no_graph_link")]["mno_id"])
    snap_mno[snap_mno["mno_id"].isin(iso_ids)].plot(ax=ax, markersize=10, color="#7c3aed", marker="x", zorder=6)

    role_styles = [
        ("disposal", "Захоронение (20)", "#dc2626", "^", 55),
        ("transfer", "МПС (20)", "#2563eb", "s", 32),
        ("processing", "Обработка (3)", "#16a34a", "D", 45),
        ("recycling", "Утилизация (1)", "#65a30d", "*", 70),
        ("restricted_suspended", "Приостановлен (Савинский)", "#f97316", "v", 55),
        ("excluded_decommissioned", "Выведен (Североонежск)", "#6b7280", "X", 55),
    ]
    handles = [
        Line2D([0], [0], color="#334155", lw=1.2, label="Дороги с твёрдым покрытием"),
        Line2D([0], [0], color="#d97706", lw=1.0, label="Грунтовые / лесные участки"),
        Line2D([0], [0], marker="x", color="#7c3aed", ls="none", markersize=6, label="Изолированные МНО (141 / 1 594 т)"),
    ]
    for rval, rlbl, col, mk, sz in role_styles:
        sub_f = fac_act[fac_act["routing_role"] == rval]
        if len(sub_f):
            sub_f.plot(ax=ax, color=col, marker=mk, markersize=sz, edgecolor="#0f172a", linewidth=0.5, zorder=7)
            handles.append(Line2D([0], [0], marker=mk, color="w", markerfacecolor=col, markeredgecolor="#0f172a", markersize=7, label=rlbl))
    ax.legend(handles=handles, loc="lower left", fontsize=7.5, ncol=2, framealpha=0.92)
    plt.tight_layout()
    plt.savefig(os.path.join(MAPS_DIR, "E1_K02_graph_facilities_snapping.png"), dpi=300)
    plt.close()

    # =========================================================================
    # КАРТА Э1-К03: Базовый сценарий S0 и перегруженные полигоны
    # =========================================================================
    fig, ax = plt.subplots(figsize=(11, 8), dpi=300)
    setup_ax(ax, mainland_bounds,
             "Э1-К03. Базовый сценарий S0 (ближайший полигон без ограничений)",
             "Работа: 5,39 млн т·км; ср. плечо 17,31 км; выявлены 4 перегруженных полигона (главный — Шипицыно: 22,6 тыс. т при остатке 2,85 тыс. т)")
    mo2.plot(ax=ax, color="#f8fafc", edgecolor="#cbd5e1", linewidth=0.5)
    edges.plot(ax=ax, color="#e2e8f0", linewidth=0.35)
    lw0 = np.clip(fl_s0["mass_model_t"] / 1500.0, 0.35, 3.8)
    fl_s0.plot(ax=ax, color="#2563eb", linewidth=lw0, alpha=0.5, zorder=4)
    disp_f = fac_load_gdf[fac_load_gdf["routing_role"] == "disposal"]
    ok_d = disp_f[(disp_f["over_p_S0"] == 0) & (disp_f["over_r_S0"] == 0)]
    ov_d = disp_f[(disp_f["over_p_S0"] == 1) | (disp_f["over_r_S0"] == 1)]
    ok_d.plot(ax=ax, color="#0ea5e9", markersize=np.clip(ok_d["load_S0"].fillna(0)/400, 30, 320), edgecolor="#0f172a", linewidth=0.6, zorder=6)
    ov_d.plot(ax=ax, color="#dc2626", markersize=np.clip(ov_d["load_S0"].fillna(0)/250, 70, 350), marker="^", edgecolor="#0f172a", linewidth=0.8, zorder=7)
    ov_offsets = {"1-0044-29": (-115, -24), "1-0046-29": (-110, 12)}
    for _, r in ov_d.iterrows():
        off = ov_offsets.get(r["reg_num"], (8, 6))
        ax.annotate(f"ПЕРЕГРУЗ {r['reg_num']}\n{r['load_S0']/1000:.1f} тыс. т (лим. {min(r['power_year_t'], r['rest_cap_t'] or 1e9)/1000:.1f})",
                    (r.geometry.x, r.geometry.y), xytext=off, textcoords="offset points",
                    fontsize=7.2, fontweight="bold", color="#991b1b",
                    arrowprops=dict(arrowstyle="-", color="#dc2626", lw=0.7),
                    bbox=dict(boxstyle="round,pad=0.2", fc="#fee2e2", ec="#dc2626", alpha=0.94))
    h_ok = Line2D([0], [0], marker="o", color="w", markerfacecolor="#0ea5e9", markeredgecolor="#0f172a", markersize=8, label="Полигон в пределах мощности")
    h_ov = Line2D([0], [0], marker="^", color="w", markerfacecolor="#dc2626", markeredgecolor="#0f172a", markersize=9, label="Перегруженный полигон (4 шт.)")
    h_ln = Line2D([0], [0], color="#2563eb", lw=2.0, alpha=0.7, label="Потоки S0 (толщина ~ тыс. т)")
    ax.legend(handles=[h_ok, h_ov, h_ln], loc="lower left", fontsize=8, framealpha=0.92)
    plt.tight_layout()
    plt.savefig(os.path.join(MAPS_DIR, "E1_K03_scenario_S0_overloads.png"), dpi=300)
    plt.close()

    # =========================================================================
    # КАРТА Э1-К04: Сценарий S2 (перенаправление) и S4/S1 сравнение
    # =========================================================================
    fig, ax = plt.subplots(figsize=(11, 8), dpi=300)
    setup_ax(ax, mainland_bounds,
             "Э1-К04. Перенаправление перегрузов (сценарий S2 vs S0) и сравнение сценариев",
             "S2: 5,98 млн т·км (+11,0% к S0); 653 перенаправленных потока (23,4 тыс. т); 0 перегруженных полигонов")
    mo2.plot(ax=ax, color="#f8fafc", edgecolor="#cbd5e1", linewidth=0.5)
    edges.plot(ax=ax, color="#e2e8f0", linewidth=0.35)
    nored = fl_s2[fl_s2["is_redirect"] == 0]
    red = fl_s2[fl_s2["is_redirect"] == 1]
    nored.plot(ax=ax, color="#64748b", linewidth=np.clip(nored["mass_model_t"]/1800, 0.3, 2.8), alpha=0.4, zorder=4)
    red.plot(ax=ax, color="#dc2626", linewidth=np.clip(red["mass_model_t"]/1000, 1.0, 4.5), alpha=0.85, zorder=5)
    fac_load_gdf[fac_load_gdf["routing_role"] == "disposal"].plot(
        ax=ax, color="#16a34a", markersize=np.clip(fac_load_gdf[fac_load_gdf["routing_role"]=="disposal"]["load_S2"].fillna(0)/400, 28, 320),
        edgecolor="#0f172a", linewidth=0.6, zorder=6)
    # Вставка barplot сравнения S0-S4 в правый верхний угол ниже заголовка
    ax_in = fig.add_axes([0.59, 0.66, 0.21, 0.17])
    ax_in.bar(df_reg["scenario_id"], df_reg["total_tkm_model"] / 1e6, color=["#3b82f6", "#8b5cf6", "#16a34a", "#f59e0b", "#0f766e"])
    ax_in.set_title("Работа (млн т·км)", fontsize=7.5, fontweight="bold")
    ax_in.tick_params(labelsize=7)
    ax_in.grid(axis="y", ls=":", lw=0.4)
    h_r = Line2D([0], [0], color="#dc2626", lw=2.5, label="Перенаправленные потоки (S2: 23,4 тыс. т)")
    h_n = Line2D([0], [0], color="#64748b", lw=1.2, label="Базовые сохранённые потоки")
    h_g = Line2D([0], [0], marker="o", color="w", markerfacecolor="#16a34a", markeredgecolor="#0f172a", markersize=8, label="Полигоны (0 перегрузов в S2)")
    ax.legend(handles=[h_r, h_n, h_g], loc="lower left", fontsize=8, framealpha=0.92)
    plt.savefig(os.path.join(MAPS_DIR, "E1_K04_scenario_S2_S4_redirects.png"), dpi=300)
    plt.close()

    # =========================================================================
    # КАРТА Э1-К05: Приоритеты полевой и реестровой проверки
    # =========================================================================
    fig, ax = plt.subplots(figsize=(11, 8), dpi=300)
    setup_ax(ax, mainland_bounds,
             "Э1-К05. Карта приоритетов проверки данных и инфраструктуры перед этапом 2",
             "Дефицитные МО (6 465 т), недоохват Коряжмы (scale=18,15), условные вывозы (6 104 т), дубли <15 м (85) и закрытые полигоны")
    mo_met[mo_met["is_missing_mo"] == 0].plot(ax=ax, color="#f8fafc", edgecolor="#cbd5e1", linewidth=0.5)
    mo_met[mo_met["is_missing_mo"] == 1].plot(ax=ax, color="#fde68a", edgecolor="#d97706", linewidth=1.0, hatch="///")
    mo_met[mo_met["mo_name"] == 'Городской округ "Коряжма"'].plot(ax=ax, color="#fecaca", edgecolor="#dc2626", linewidth=1.2)
    mno_pts[mno_pts["possible_dup_15m"] > 0].plot(ax=ax, color="#2563eb", markersize=14, marker="o", zorder=5, alpha=0.8)
    mno_pts[mno_pts["has_cond_freq"] > 0].plot(ax=ax, color="#eab308", markersize=3.5, alpha=0.55, zorder=4)
    fac_act[fac_act["routing_role"].isin(["restricted_suspended", "excluded_decommissioned"])].plot(
        ax=ax, color="#111827", marker="X", markersize=85, zorder=7)
    fac_act[fac_act["reg_num"].isin(["1-0046-29", "1-0057-29", "1-0044-29", "1-0073-29"])].plot(
        ax=ax, color="#dc2626", marker="^", markersize=70, edgecolor="white", zorder=7)
    handles5 = [
        mpatches.Patch(color="#fde68a", label="1. Отсутствующие МО (Пинеж., Мезен., Н.Земля — 6 465 т)"),
        mpatches.Patch(color="#fecaca", label="2. Недоохват МНО в Коряжме (коэф. 18,15)"),
        Line2D([0], [0], marker="^", color="w", markerfacecolor="#dc2626", markersize=8, label="3. Перегруженные ОИ (Шипицыно, Онега, Мартаково)"),
        Line2D([0], [0], marker="X", color="w", markerfacecolor="#111827", markersize=8, label="4. Приостановлен / выведен (Савинский, Североонежск)"),
        Line2D([0], [0], marker="o", color="w", markerfacecolor="#2563eb", markersize=6, label="5. Потенц. дубли МНО <15 м (85 строк)"),
        Line2D([0], [0], marker="o", color="w", markerfacecolor="#eab308", markersize=5, label="6. Условная частота «По заявкам» (6 104 т)"),
    ]
    ax.legend(handles=handles5, loc="lower left", fontsize=7.5, framealpha=0.94)
    plt.tight_layout()
    plt.savefig(os.path.join(MAPS_DIR, "E1_K05_verification_priorities.png"), dpi=300)
    plt.close()

    print(f"5 карт PNG готовы в {MAPS_DIR} за {time.time()-t0:.1f} с.", flush=True)


if __name__ == "__main__":
    main()
