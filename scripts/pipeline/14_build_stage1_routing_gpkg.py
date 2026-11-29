# -*- coding: utf-8 -*-
"""
14_build_stage1_routing_gpkg.py

ШАГИ 3–4 ДОРОЖНОЙ КАРТЫ: сборка чистой рабочей базы GeoPackage (`stage1_routing.gpkg`)
перед построением дорожного графа и матрицы OD.

Что создаёт в `stage1_routing.gpkg` (в папке проекта QGIS или WORK):
  1. mno_demand             — 13 010 строк из Слияние_all + флаг possible_dup_15m (строки <15 м);
  2. mno_points             — уникальные физические МНО (9 995 точек) с суммарными массами;
  3. infrastructure_active  — 46 действующих объектов (полные поля из A4_facilities_46_audit.csv,
                              routing_role, allowed_streams, power_year_t, rest_cap_t,
                              fact_2025_t, coord_check_status);
  4. infrastructure_excluded — 332 объекта из Инфраструктурные_объекты_ЭКО_29.gpkg (для Э1-К02);
  5. region_boundary, MO_1, MO_2 — границы для подложки и сверок.

После создания добавляет `infrastructure_active` (раскраска по routing_role и подписи)
и `mno_points` в проект QGIS для визуальной проверки координат 46 объектов на спутнике.

Данные в исходном слое `Слияние_all` НЕ изменяются.
Запуск: QGIS Python Console -> exec(compile(Path(...).read_text(encoding='utf-8'), ..., 'exec')).
"""
import csv
import math
import os
import sys
import traceback
from collections import defaultdict
from pathlib import Path


def _load_cfg():
    cands = []
    if "GAU_REPO_DIR" in os.environ:
        cands.append(Path(os.environ["GAU_REPO_DIR"]))
    try:
        cands.append(Path(__file__).resolve().parents[2])
    except NameError:
        pass
    try:
        from qgis.core import QgsProject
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

# ================== ПАРАМЕТРЫ ==================
LAYER_NAME = "Слияние_all"
FACILITIES_CSV = str(_cfg.ANALYSIS_DIR / "A4_facilities_46_audit.csv")
ECO29_GPKG = str(_cfg.ECO29_GPKG)
BOUNDARY_DIR = str(_cfg.BOUNDARY_DIR)
FALLBACK_GPKG = str(_cfg.ROUTING_GPKG)
ADD_TO_PROJECT = True
# ===============================================

# Точное сопоставление с фактом 2025 г. (из Балансы объектов 2025) по реестровому номеру
FACT_2025_BY_REG = {
    "1-0035-29": 21743.040,   # Свалка ТБО ООО Профреал, Вельский
    "1-0050-29": 11514.244,   # Полигон Красноборский, МО Алексеевское
    "1-0060-29": 11138.750,   # Полигон п. Плесецк
    "2-0027-29": 3018.304,    # Полигон г. Шенкурск
    "1-0053-29": 5889.067,    # Полигон г. Няндома
    "1-0042-29": 7398.594,    # Полигон Мирный
    "1-0038-29": 111093.158,  # Городской полигон Архангельск
    "1-0058-29": 761.680,     # Свалка д. Воепала, Пинежский
    "1-0040-29": 86768.773,   # Полигон г. Коряжмы
    "1-0044-29": 12780.449,   # Полигон д. Мартаково, Каргопольский
    "1-0037-29": 4259.340,    # Полигон п. Березник, Виноградовский
    "1-0059-29": 2400.740,    # Свалка с. Карпогоры, Пинежский
}

ROLE_MAP = {
    "Объект захоронения": ("disposal", "СТКО;КГО"),
    "Объект перегрузки": ("transfer", "СТКО;КГО"),
    "Объект обработки": ("processing", "СТКО;РТКО"),
    "Объект утилизации": ("recycling", "РТКО"),
}


def txt(v):
    if v is None:
        return ""
    try:
        if v.isNull():
            return ""
    except AttributeError:
        pass
    s = str(v).strip()
    return "" if s == "NULL" else s


def num(v, default=None):
    s = txt(v).replace(",", ".")
    if not s:
        return default
    try:
        return float(s)
    except ValueError:
        return default


def mk_field(name, kind):
    from qgis.core import QgsField
    try:
        from qgis.PyQt.QtCore import QMetaType
        mp = {"s": QMetaType.Type.QString, "i": QMetaType.Type.Int, "d": QMetaType.Type.Double}
        return QgsField(name, mp[kind])
    except Exception:
        from qgis.PyQt.QtCore import QVariant
        mp = {"s": QVariant.String, "i": QVariant.Int, "d": QVariant.Double}
        return QgsField(name, mp[kind])


def write_layer(vlayer, gpkg_path, layer_name, overwrite_file=False):
    from qgis.core import QgsVectorFileWriter, QgsCoordinateTransformContext
    opts = QgsVectorFileWriter.SaveVectorOptions()
    opts.driverName = "GPKG"
    opts.layerName = layer_name
    opts.fileEncoding = "UTF-8"
    if overwrite_file or not os.path.exists(gpkg_path):
        opts.actionOnExistingFile = QgsVectorFileWriter.CreateOrOverwriteFile
    else:
        opts.actionOnExistingFile = QgsVectorFileWriter.CreateOrOverwriteLayer
    res = QgsVectorFileWriter.writeAsVectorFormatV3(
        vlayer, gpkg_path, QgsCoordinateTransformContext(), opts
    )
    if res[0] != QgsVectorFileWriter.NoError:
        raise RuntimeError("Ошибка записи %s: %s" % (layer_name, res[1]))


def style_facilities(vl):
    from qgis.core import (
        QgsMarkerSymbol, QgsCategorizedSymbolRenderer, QgsRendererCategory,
        QgsPalLayerSettings, QgsVectorLayerSimpleLabeling, QgsTextFormat, QgsTextBufferSettings,
    )
    from qgis.PyQt.QtGui import QColor, QFont

    palette = [
        ("disposal", "Захоронение (полигоны)", "#d73027", "triangle", "4.2"),
        ("transfer", "Перегрузка (МПС)", "#4575b4", "square", "3.4"),
        ("processing", "Обработка", "#1a9850", "diamond", "4.0"),
        ("recycling", "Утилизация", "#91cf60", "star", "4.2"),
    ]
    cats = []
    for val, lbl, col, shape, sz in palette:
        sym = QgsMarkerSymbol.createSimple({
            "name": shape, "color": col, "outline_color": "#1a1a1a",
            "outline_width": "0.4", "size": sz,
        })
        cats.append(QgsRendererCategory(val, sym, lbl))
    vl.setRenderer(QgsCategorizedSymbolRenderer("routing_role", cats))

    pal = QgsPalLayerSettings()
    pal.fieldName = 'CASE WHEN "coord_check_status" != \'ok_check_satellite\' AND "coord_check_status" != \'verified_ok_by_user\' THEN \'⚠ \' || "name" ELSE "name" END'
    pal.isExpression = True
    tf = QgsTextFormat()
    tf.setFont(QFont("Arial", 8))
    tf.setSize(8)
    tf.setColor(QColor("#111111"))
    buf = QgsTextBufferSettings()
    buf.setEnabled(True)
    buf.setSize(1.0)
    buf.setColor(QColor("#ffffff"))
    tf.setBuffer(buf)
    pal.setFormat(tf)
    vl.setLabeling(QgsVectorLayerSimpleLabeling(pal))
    vl.setLabelsEnabled(True)
    vl.triggerRepaint()


def run_qgis():
    from qgis.core import QgsProject, QgsVectorLayer, QgsFeature, QgsGeometry, QgsPointXY, QgsFields
    layers = QgsProject.instance().mapLayersByName(LAYER_NAME)
    if len(layers) != 1:
        raise RuntimeError("Нужен ровно один слой '%s', найдено %d" % (LAYER_NAME, len(layers)))
    src = layers[0]

    req_cols = ["Идентификатор", "Муниципальное образование", "Адрес", "_Тип контейнера (бункера)",
                "Capacity_m3", "_Итоговое количество вывозов", "freq_status",
                "mass_cal_t", "mass_cal_cap_t", "mass_model_t", "mass_scale_mo", "np_clean"]
    miss = [c for c in req_cols if src.fields().indexFromName(c) < 0]
    if miss:
        raise RuntimeError("В Слияние_all нет полей (выполните этапы 10–12): " + ", ".join(miss))

    home = QgsProject.instance().homePath()
    gpkg_path = os.path.join(home, "stage1_routing.gpkg") if (home and os.path.isdir(home)) else FALLBACK_GPKG
    os.makedirs(os.path.dirname(gpkg_path), exist_ok=True)

    # 1. Сбор строк и поиск групп <15 м (МО + Адрес + Поток)
    feats = list(src.getFeatures())
    by_addr = defaultdict(list)
    for f in feats:
        addr = txt(f["Адрес"])
        if not addr:
            continue
        g = f.geometry()
        if not g or g.isEmpty():
            continue
        pt = g.asPoint()
        by_addr[(txt(f["Муниципальное образование"]), addr, txt(f["_Тип контейнера (бункера)"]))].append(
            (f.id(), txt(f["Идентификатор"]), pt.x(), pt.y())
        )

    dup15_fids = set()
    for _, grp in by_addr.items():
        if len(grp) < 2:
            continue
        xs = [p[2] for p in grp]
        ys = [p[3] for p in grp]
        dx = (max(xs) - min(xs)) * 111000.0 * math.cos(math.radians(63.0))
        dy = (max(ys) - min(ys)) * 111000.0
        if math.hypot(dx, dy) < 15.0:
            for fid, _, _, _ in grp:
                dup15_fids.add(fid)

    # Слой mno_demand
    dem_mem = QgsVectorLayer("Point?crs=" + src.crs().authid(), "mno_demand", "memory")
    dpr = dem_mem.dataProvider()
    dem_fields = QgsFields()
    for fld in src.fields():
        if fld.name().lower() == "fid":
            continue  # GPKG сам создаст новый fid без конфликтов
        dem_fields.append(fld)
    dem_fields.append(mk_field("possible_dup_15m", "i"))
    dem_fields.append(mk_field("is_conditional_freq", "i"))
    dpr.addAttributes(dem_fields.toList())
    dem_mem.updateFields()

    src_keep_idx = [i for i, fld in enumerate(src.fields()) if fld.name().lower() != "fid"]
    dem_feats = []
    pts_agg = defaultdict(lambda: {
        "geom": None, "mo": "", "np": "", "addr": "", "streams": set(),
        "rows": 0, "cap": 0.0, "m_model": 0.0, "m_cal": 0.0, "m_cap": 0.0,
        "cond": 0, "dup15": 0,
    })

    for f in feats:
        nf = QgsFeature(dem_mem.fields())
        nf.setGeometry(f.geometry())
        vals = [f.attributes()[i] for i in src_keep_idx]
        dflag = 1 if f.id() in dup15_fids else 0
        cflag = 1 if txt(f["freq_status"]).startswith("условно:") else 0
        vals.extend([dflag, cflag])
        nf.setAttributes(vals)
        dem_feats.append(nf)

        mid = txt(f["Идентификатор"])
        p = pts_agg[mid]
        if p["geom"] is None and f.geometry() and not f.geometry().isEmpty():
            p["geom"] = f.geometry()
        p["mo"] = txt(f["Муниципальное образование"])
        p["np"] = txt(f["np_clean"])
        p["addr"] = txt(f["Адрес"])
        p["streams"].add(txt(f["_Тип контейнера (бункера)"]))
        p["rows"] += 1
        p["cap"] += num(f["Capacity_m3"], 0.0)
        p["m_model"] += num(f["mass_model_t"], 0.0)
        p["m_cal"] += num(f["mass_cal_t"], 0.0)
        p["m_cap"] += num(f["mass_cal_cap_t"], 0.0)
        if cflag:
            p["cond"] = 1
        if dflag:
            p["dup15"] = 1

    dpr.addFeatures(dem_feats)
    dem_mem.updateExtents()
    write_layer(dem_mem, gpkg_path, "mno_demand", overwrite_file=True)

    # 2. Слой mno_points
    pts_mem = QgsVectorLayer("Point?crs=" + src.crs().authid(), "mno_points", "memory")
    ppr = pts_mem.dataProvider()
    p_fields = [
        mk_field("mno_id", "s"), mk_field("mo_name", "s"), mk_field("np_clean", "s"),
        mk_field("address", "s"), mk_field("n_rows", "i"), mk_field("n_streams", "i"),
        mk_field("cap_total_m3", "d"), mk_field("mass_model_t", "d"),
        mk_field("mass_cal_t", "d"), mk_field("mass_cal_cap_t", "d"),
        mk_field("has_cond_freq", "i"), mk_field("possible_dup_15m", "i"),
    ]
    ppr.addAttributes(p_fields)
    pts_mem.updateFields()
    p_feats = []
    for mid, p in pts_agg.items():
        if p["geom"] is None:
            continue
        nf = QgsFeature(pts_mem.fields())
        nf.setGeometry(p["geom"])
        nf.setAttributes([
            mid, p["mo"], p["np"], p["addr"], p["rows"], len(p["streams"]),
            round(p["cap"], 3), round(p["m_model"], 3),
            round(p["m_cal"], 3), round(p["m_cap"], 3),
            p["cond"], p["dup15"],
        ])
        p_feats.append(nf)
    ppr.addFeatures(p_feats)
    pts_mem.updateExtents()
    write_layer(pts_mem, gpkg_path, "mno_points", overwrite_file=False)

    # 3. Слой infrastructure_active (46 объектов с полными полями)
    oi_mem = QgsVectorLayer("Point?crs=EPSG:4326", "infrastructure_active", "memory")
    opr = oi_mem.dataProvider()
    oi_fields = [
        mk_field("facility_id", "s"), mk_field("reg_num", "s"), mk_field("name", "s"),
        mk_field("mo_name", "s"), mk_field("address", "s"), mk_field("obj_type", "s"),
        mk_field("activity", "s"), mk_field("routing_role", "s"), mk_field("allowed_streams", "s"),
        mk_field("power_year_t", "d"), mk_field("rest_cap_t", "d"), mk_field("cap_status", "s"),
        mk_field("fact_2025_t", "d"), mk_field("coord_check_status", "s"),
    ]
    opr.addAttributes(oi_fields)
    oi_mem.updateFields()

    oi_feats = []
    role_cnt = defaultdict(int)
    with open(FACILITIES_CSV, encoding="utf-8-sig") as fh:
        for r in csv.DictReader(fh):
            lat, lon = num(r["lat"]), num(r["lon"])
            reg = txt(r["Реестровый номер"])
            nm = txt(r["Наименование объекта"])
            tp = txt(r["Тип объекта"])
            role, streams = ROLE_MAP.get(tp, ("other", ""))
            role_cnt[role] += 1
            pwr = num(r["power_t"])
            rst = num(r["rest_t"])
            cap_st = "known" if rst is not None else "unknown_check_required"
            fact25 = FACT_2025_BY_REG.get(reg)
            chk = "ok_check_satellite"
            if reg == "1-0074-29":
                chk = "verified_ok_by_user"
            elif reg == "1-0073-29":
                chk = "dup_coords_with_Zelennik_fix_needed"
            elif pwr is not None and pwr == 0:
                chk = "zero_power_check"
            elif role == "transfer" and pwr is not None and pwr < 1500:
                chk = "mps_low_power_units_check"

            nf = QgsFeature(oi_mem.fields())
            nf.setGeometry(QgsGeometry.fromPointXY(QgsPointXY(lon, lat)))
            nf.setAttributes([
                txt(r["Идентификатор"]), reg, nm, txt(r["Муниципальное образование"]),
                txt(r["Адрес"]), tp, txt(r["Вид деятельности, осуществляемый на объекте"]),
                role, streams, pwr, rst, cap_st, fact25, chk,
            ])
            oi_feats.append(nf)
    opr.addFeatures(oi_feats)
    oi_mem.updateExtents()
    write_layer(oi_mem, gpkg_path, "infrastructure_active", overwrite_file=False)

    # 4. Исключённые/исторические объекты из ECO29
    copied_extra = []
    if os.path.exists(ECO29_GPKG):
        eco = QgsVectorLayer(ECO29_GPKG, "eco_tmp", "ogr")
        if eco.isValid():
            write_layer(eco, gpkg_path, "infrastructure_excluded", overwrite_file=False)
            copied_extra.append("infrastructure_excluded (%d)" % eco.featureCount())

    # 5. Границы (region_boundary, MO_1, MO_2)
    for bname in ("region_boundary", "MO_1", "MO_2"):
        shp = os.path.join(BOUNDARY_DIR, bname + ".shp")
        if os.path.exists(shp):
            bl = QgsVectorLayer(shp, bname, "ogr")
            if bl.isValid():
                write_layer(bl, gpkg_path, bname, overwrite_file=False)
                copied_extra.append("%s (%d)" % (bname, bl.featureCount()))

    if ADD_TO_PROJECT:
        proj = QgsProject.instance()
        for lname, is_oi in (("mno_points", False), ("infrastructure_active", True)):
            for old in proj.mapLayersByName(lname):
                proj.removeMapLayer(old.id())
            vl = QgsVectorLayer(gpkg_path + "|layername=" + lname, lname, "ogr")
            if vl.isValid():
                proj.addMapLayer(vl)
                if is_oi:
                    style_facilities(vl)

    print("=" * 72)
    print("СОБРАНА БАЗА ЭТАПА 1: stage1_routing.gpkg")
    print("=" * 72)
    print("Файл:", gpkg_path)
    print("  mno_demand:            %d строк (possible_dup_15m = %d)" % (len(dem_feats), len(dup15_fids)))
    print("  mno_points:            %d уникальных МНО" % len(p_feats))
    print("  infrastructure_active: %d объектов %s" % (len(oi_feats), dict(role_cnt)))
    print("  Доп. слои:             %s" % (", ".join(copied_extra) if copied_extra else "нет"))
    print("В QGIS добавлены слои 'infrastructure_active' и 'mno_points'.")
    print("Проверьте на спутнике объекты с пометками '⚠' (особенно Верхняя Тойма vs Зеленник).")
    print("=" * 72)
    try:
        from qgis.utils import iface
        iface.messageBar().pushMessage(
            "14 stage1_routing",
            "Готово: %d ОИ, %d МНО. Проверьте '⚠' на спутнике." % (len(oi_feats), len(p_feats)),
            level=3, duration=15,
        )
    except Exception:
        pass


try:
    import qgis  # noqa: F401
    _in_qgis = True
except ImportError:
    _in_qgis = False
if _in_qgis:
    try:
        run_qgis()
    except Exception as exc:
        print("=" * 72)
        print("ОШИБКА: %s" % exc)
        print(traceback.format_exc())
        try:
            from qgis.utils import iface
            iface.messageBar().pushMessage("14 stage1_routing", "ОШИБКА: %s" % exc, level=2, duration=0)
        except Exception:
            pass
