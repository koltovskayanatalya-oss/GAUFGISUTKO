# -*- coding: utf-8 -*-
"""
20_load_flow_layers_in_qgis.py

Загружает и оформляет в текущем проекте QGIS слои потоков всех сценариев (S0, S1, S2, S3, S4),
нагрузок объектов инфраструктуры, метрик МО и дорожного графа для визуальной
проверки и приёмки Этапа 1 перед переходом к Этапу 2.

Запуск в QGIS Python Console:
  exec(compile(Path('scripts/pipeline/20_load_flow_layers_in_qgis.py').read_text(encoding='utf-8'), '20_load_flow_layers_in_qgis.py', 'exec'))
"""
from qgis.core import (
    QgsProject,
    QgsVectorLayer,
    QgsLineSymbol,
    QgsMarkerSymbol,
    QgsFillSymbol,
    QgsSingleSymbolRenderer,
    QgsCategorizedSymbolRenderer,
    QgsRendererCategory,
    QgsPalLayerSettings,
    QgsVectorLayerSimpleLabeling,
    QgsTextFormat,
    QgsTextBufferSettings,
)
import os
import sys
from pathlib import Path
from qgis.PyQt.QtGui import QColor, QFont


def _load_cfg():
    cands = []
    if "GAU_REPO_DIR" in os.environ:
        cands.append(Path(os.environ["GAU_REPO_DIR"]))
    try:
        cands.append(Path(__file__).resolve().parents[2])
    except NameError:
        pass
    try:
        hp = Path(QgsProject.instance().homePath())
        cands.extend([hp, hp.parent / "GAUFGISUTKO_repo", hp.parent.parent / "GAUFGISUTKO_repo"])
    except Exception:
        pass
    cands.extend([Path.cwd(), *[p.parent / "GAUFGISUTKO_repo" for p in Path.cwd().parents]])
    for p in cands:
        if (p / "config.py").exists():
            if str(p) not in sys.path:
                sys.path.insert(0, str(p))
            import config as cfg
            return cfg
    raise FileNotFoundError("Не найден config.py (задайте GAU_REPO_DIR или положите скрипт в GAUFGISUTKO_repo)")


_cfg = _load_cfg()
WORK_DIR = str(_cfg.WORK_DIR)
ROUTING_GPKG = str(_cfg.ROUTING_GPKG)
GRAPH_GPKG = str(_cfg.GRAPH_GPKG)
GROUP_NAME = "Этап 1 — Потоки и сценарии S0–S4 (приёмка)"


def make_label(field_expr, size=8, color="#111111"):
    pal = QgsPalLayerSettings()
    pal.fieldName = field_expr
    pal.isExpression = True
    tf = QgsTextFormat()
    tf.setFont(QFont("Arial", int(round(size))))
    tf.setSize(size)
    tf.setColor(QColor(color))
    buf = QgsTextBufferSettings()
    buf.setEnabled(True)
    buf.setSize(1.0)
    buf.setColor(QColor("#ffffff"))
    tf.setBuffer(buf)
    pal.setFormat(tf)
    return QgsVectorLayerSimpleLabeling(pal)


def add_gpkg_layer(gpkg_path, layer_name, title, group, visible=True):
    uri = f"{gpkg_path}|layername={layer_name}"
    vl = QgsVectorLayer(uri, title, "ogr")
    if not vl.isValid():
        print(f"ОШИБКА загрузки слоя: {uri}")
        return None
    QgsProject.instance().addMapLayer(vl, False)
    node = group.addLayer(vl)
    node.setItemVisibilityChecked(visible)
    return vl


def main():
    proj = QgsProject.instance()
    root = proj.layerTreeRoot()

    # Удалим прежнюю одноимённую группу, если скрипт запускается повторно
    old = root.findGroup(GROUP_NAME)
    if old is not None:
        root.removeChildNode(old)

    grp = root.insertGroup(0, GROUP_NAME)

    # 1. Полигональный слой МО (метрики сценариев и отсутствующие МО)
    vl_mo = add_gpkg_layer(ROUTING_GPKG, "mo_scenario_metrics", "МО — метрики и отсутствующие (3 МО)", grp, visible=True)
    if vl_mo:
        sym0 = QgsFillSymbol.createSimple({"color": "240,244,248,90", "outline_color": "#94a3b8", "outline_width": "0.35"})
        sym1 = QgsFillSymbol.createSimple({"color": "254,243,199,150", "outline_color": "#d97706", "outline_width": "0.7", "style": "diagonal_x"})
        cats = [
            QgsRendererCategory(0, sym0, "МО в модели (23)"),
            QgsRendererCategory(1, sym1, "Нет МНО в слое (резерв 6 465 т)"),
        ]
        vl_mo.setRenderer(QgsCategorizedSymbolRenderer("is_missing_mo", cats))
        vl_mo.setLabeling(make_label('"mo_name"', size=8, color="#334155"))
        vl_mo.setLabelsEnabled(True)

    # 2. Дорожный граф (отключён по умолчанию для лёгкости, можно включить галочкой)
    vl_road = add_gpkg_layer(GRAPH_GPKG, "road_edges", "Дорожный граф Геопортала (156 829 рёбер)", grp, visible=False)
    if vl_road:
        s_pav = QgsLineSymbol.createSimple({"color": "#475569", "width": "0.45"})
        s_unp = QgsLineSymbol.createSimple({"color": "#d97706", "width": "0.30"})
        vl_road.setRenderer(QgsCategorizedSymbolRenderer("is_unpaved", [
            QgsRendererCategory(0, s_pav, "Твёрдое покрытие / НП"),
            QgsRendererCategory(1, s_unp, "Грунтовые / лесные"),
        ]))

    # 3. Потоки S0, S1, S3, S4 (отключены по умолчанию — переключайте галочкой для сравнения)
    vl_s0 = add_gpkg_layer(ROUTING_GPKG, "flow_lines_S0", "Потоки S0 (базовый без лимитов)", grp, visible=False)
    if vl_s0:
        vl_s0.setRenderer(QgsSingleSymbolRenderer(QgsLineSymbol.createSimple({"color": "#2563eb", "width": "0.55"})))

    vl_s1 = add_gpkg_layer(ROUTING_GPKG, "flow_lines_S1", "Потоки S1 (2 плеча: МПС / обработка)", grp, visible=False)
    if vl_s1:
        vl_s1.setRenderer(QgsCategorizedSymbolRenderer("leg_type", [
            QgsRendererCategory("leg1_to_oi", QgsLineSymbol.createSimple({"color": "#0284c7", "width": "0.45"}), "Плечо 1 (МНО → ОИ)"),
            QgsRendererCategory("leg2_bulk", QgsLineSymbol.createSimple({"color": "#7c3aed", "width": "1.1"}), "Плечо 2 (МПС/обр. → полигон)"),
        ]))

    vl_s3 = add_gpkg_layer(ROUTING_GPKG, "flow_lines_S3", "Потоки S3 (плановая схема ТСОО А.22–А.23)", grp, visible=False)
    if vl_s3:
        vl_s3.setRenderer(QgsCategorizedSymbolRenderer("leg_type", [
            QgsRendererCategory("leg1_to_oi", QgsLineSymbol.createSimple({"color": "#d97706", "width": "0.45"}), "Плечо 1 ТСОО (МНО → ОИ)"),
            QgsRendererCategory("leg2_bulk", QgsLineSymbol.createSimple({"color": "#b45309", "width": "1.1"}), "Плечо 2 ТСОО (МПС → полигон)"),
        ]))

    vl_s4 = add_gpkg_layer(ROUTING_GPKG, "flow_lines_S4", "Потоки S4 (факт по А.18 + 2025 г.)", grp, visible=False)
    if vl_s4:
        vl_s4.setRenderer(QgsSingleSymbolRenderer(QgsLineSymbol.createSimple({"color": "#0f766e", "width": "0.55"})))

    # 4. Потоки S2 (включены по умолчанию — видны перенаправленные красные линии)
    vl_s2 = add_gpkg_layer(ROUTING_GPKG, "flow_lines_S2", "Потоки S2 (лимиты мощн. — перенаправления)", grp, visible=True)
    if vl_s2:
        vl_s2.setRenderer(QgsCategorizedSymbolRenderer("is_redirect", [
            QgsRendererCategory(0, QgsLineSymbol.createSimple({"color": "#64748b", "width": "0.35"}), "Сохранённые потоки S0"),
            QgsRendererCategory(1, QgsLineSymbol.createSimple({"color": "#dc2626", "width": "0.95"}), "Перенаправленные (653 строки / 23,4 тыс. т)"),
        ]))

    # 5. Точки ОИ со сводной нагрузкой S0–S4 и перегрузами
    vl_fac = add_gpkg_layer(ROUTING_GPKG, "facility_load_points", "Объекты ТКО — нагрузки S0–S4 и перегрузы", grp, visible=True)
    if vl_fac:
        cats_f = [
            QgsRendererCategory("disposal", QgsMarkerSymbol.createSimple({"name": "triangle", "color": "#dc2626", "size": "4.2", "outline_color": "#111111"}), "Полигон захоронения (20)"),
            QgsRendererCategory("transfer", QgsMarkerSymbol.createSimple({"name": "square", "color": "#2563eb", "size": "3.2", "outline_color": "#111111"}), "МПС (20)"),
            QgsRendererCategory("processing", QgsMarkerSymbol.createSimple({"name": "diamond", "color": "#16a34a", "size": "4.0", "outline_color": "#111111"}), "Обработка (3)"),
            QgsRendererCategory("recycling", QgsMarkerSymbol.createSimple({"name": "star", "color": "#84cc16", "size": "4.4", "outline_color": "#111111"}), "Утилизация (1)"),
            QgsRendererCategory("restricted_suspended", QgsMarkerSymbol.createSimple({"name": "triangle", "color": "#f97316", "size": "4.0", "outline_color": "#111111"}), "Приостановлен (Савинский)"),
            QgsRendererCategory("excluded_decommissioned", QgsMarkerSymbol.createSimple({"name": "cross2", "color": "#6b7280", "size": "4.0", "outline_color": "#111111"}), "Выведен (Североонежск)"),
        ]
        vl_fac.setRenderer(QgsCategorizedSymbolRenderer("routing_role", cats_f))
        lbl_expr = (
            'CASE WHEN "over_p_S0" = 1 OR "over_r_S0" = 1 '
            'THEN \'⚠ \' || "reg_num" || \' (S0: \' || round("load_S0"/1000,1) || \'т / S2: \' || round("load_S2"/1000,1) || \'т)\' '
            'WHEN "load_S2" > 0 THEN "reg_num" || \' (\' || round("load_S2"/1000,1) || \' тыс.т)\' '
            'ELSE "name" END'
        )
        vl_fac.setLabeling(make_label(lbl_expr, size=8.5, color="#111111"))
        vl_fac.setLabelsEnabled(True)

    # 6. Привязанные точки МНО (в т. ч. далёкие >500 м и изолированные)
    vl_snap = add_gpkg_layer(GRAPH_GPKG, "snapped_demand", "МНО привязка к графу (9 995)", grp, visible=False)
    if vl_snap:
        vl_snap.setRenderer(QgsCategorizedSymbolRenderer("snap_status", [
            QgsRendererCategory("ok_exact", QgsMarkerSymbol.createSimple({"name": "circle", "color": "#16a34a", "size": "1.6"}), "≤100 м (9 767)"),
            QgsRendererCategory("ok_review", QgsMarkerSymbol.createSimple({"name": "circle", "color": "#f59e0b", "size": "2.4"}), "100–500 м (220)"),
            QgsRendererCategory("warning_far", QgsMarkerSymbol.createSimple({"name": "circle", "color": "#dc2626", "size": "3.4"}), ">500 м (8)"),
        ]))

    print("=" * 72)
    print("ЗАГРУЖЕНА ГРУППА СЛОЁВ ПОТОКОВ В QGIS:", GROUP_NAME)
    print("Включены по умолчанию: МО, Потоки S2 (красным — перенаправления), ОИ (нагрузки S0–S2).")
    print("Для сравнения сценариев переключите галочки на S0 (базовый), S1 (2 плеча), S3 (ТСОО), S4 (факт) и графе.")
    print("=" * 72)


main()
