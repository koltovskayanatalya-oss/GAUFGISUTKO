# -*- coding: utf-8 -*-
"""
13_create_settlement_points_layer.py

Создаёт отдельный точечный слой (GeoPackage) для визуализации агрегированных
модельных масс по городам и населённым пунктам в QGIS.

Источник: активный в проекте слой "Слияние_all" (должен быть уже обработан
скриптами 10, 11 и 12 — иметь поля np_clean, np_type, np_oktmo, freq_status и массы).

Что создаёт (файл settlement_mass_points.gpkg в папке проекта или WORK):
  1. cities_mass_points — города и крупные центры (г., пгт, рп. или >= 50 МНО).
  2. np_mass_points     — все агрегированные НП (пара МО + np_clean).

Оба слоя автоматически добавляются в QGIS с подписями и масштабируемыми точками
по рабочему полю mass_model_t. Данные в "Слияние_all" НЕ изменяются.

Запуск: QGIS Python Console -> exec(compile(Path(...).read_text(encoding='utf-8'), ..., 'exec')).
"""
import os
import statistics
import sys
import traceback
from collections import Counter, defaultdict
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
FALLBACK_GPKG = str(_cfg.SETTL_GPKG)
ADD_TO_PROJECT = True
# ===============================================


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


def num(v):
    s = txt(v).replace(",", ".")
    if not s:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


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


def apply_style(vlayer, is_cities=True):
    from qgis.core import (
        QgsMarkerSymbol, QgsGraduatedSymbolRenderer, QgsRendererRange,
        QgsPalLayerSettings, QgsVectorLayerSimpleLabeling, QgsTextFormat,
        QgsTextBufferSettings,
    )
    from qgis.PyQt.QtGui import QColor, QFont

    # Градация по mass_model_t: цвет + размер маркера
    breaks = [
        (0, 500, "до 500 т", 2.4, "#9ecae1"),
        (500, 2000, "500 – 2 000 т", 3.8, "#6baed6"),
        (2000, 5000, "2 000 – 5 000 т", 5.5, "#3182bd"),
        (5000, 15000, "5 000 – 15 000 т", 7.8, "#fd8d3c"),
        (15000, 500000, "> 15 000 т", 10.5, "#e6550d"),
    ]
    ranges = []
    for lo, hi, label, size, color in breaks:
        sym = QgsMarkerSymbol.createSimple({
            "name": "circle", "color": color,
            "outline_color": "#2b2b2b", "outline_width": "0.4",
            "size": str(size),
        })
        ranges.append(QgsRendererRange(lo, hi, sym, label))
    vlayer.setRenderer(QgsGraduatedSymbolRenderer("mass_model_t", ranges))

    # Подписи: название НП и округлённая масса
    pal = QgsPalLayerSettings()
    pal.fieldName = 'CASE WHEN "mass_model_t" >= 100 THEN "НП" || \'\\n\' || to_string(round("mass_model_t", 0)) || \' т\' ELSE "НП" END'
    pal.isExpression = True
    tf = QgsTextFormat()
    tf.setFont(QFont("Arial", 9 if is_cities else 7))
    tf.setSize(9 if is_cities else 7)
    tf.setColor(QColor("#1a1a1a"))
    buf = QgsTextBufferSettings()
    buf.setEnabled(True)
    buf.setSize(1.0)
    buf.setColor(QColor("#ffffff"))
    tf.setBuffer(buf)
    pal.setFormat(tf)
    vlayer.setLabeling(QgsVectorLayerSimpleLabeling(pal))
    vlayer.setLabelsEnabled(is_cities)
    vlayer.triggerRepaint()


def write_gpkg_layer(gpkg_path, layer_name, crs, fields, rows, overwrite_file=False):
    from qgis.core import (
        QgsVectorLayer, QgsFeature, QgsGeometry, QgsPointXY,
        QgsVectorFileWriter, QgsCoordinateTransformContext,
    )
    mem = QgsVectorLayer("Point?crs=" + crs.authid(), layer_name, "memory")
    pr = mem.dataProvider()
    pr.addAttributes(fields)
    mem.updateFields()

    feats = []
    for x, y, attrs in rows:
        f = QgsFeature(mem.fields())
        f.setGeometry(QgsGeometry.fromPointXY(QgsPointXY(x, y)))
        f.setAttributes(attrs)
        feats.append(f)
    pr.addFeatures(feats)
    mem.updateExtents()

    opts = QgsVectorFileWriter.SaveVectorOptions()
    opts.driverName = "GPKG"
    opts.layerName = layer_name
    opts.fileEncoding = "UTF-8"
    if overwrite_file or not os.path.exists(gpkg_path):
        opts.actionOnExistingFile = QgsVectorFileWriter.CreateOrOverwriteFile
    else:
        opts.actionOnExistingFile = QgsVectorFileWriter.CreateOrOverwriteLayer

    res = QgsVectorFileWriter.writeAsVectorFormatV3(
        mem, gpkg_path, QgsCoordinateTransformContext(), opts
    )
    if res[0] != QgsVectorFileWriter.NoError:
        raise RuntimeError("Ошибка записи GeoPackage (%s): %s" % (layer_name, res[1]))


def run_qgis():
    from qgis.core import QgsProject, QgsVectorLayer
    layers = QgsProject.instance().mapLayersByName(LAYER_NAME)
    if len(layers) != 1:
        raise RuntimeError("Нужен ровно один слой '%s', найдено %d" % (LAYER_NAME, len(layers)))
    layer = layers[0]

    need = ["Идентификатор", "Муниципальное образование", "np_clean", "np_type", "np_oktmo",
            "_Тип контейнера (бункера)", "Capacity_m3", "_Итоговое количество вывозов",
            "freq_status", "mass_base_t", "mass_cal_t", "mass_cal_cap_t", "mass_model_t"]
    miss = [x for x in need if layer.fields().indexFromName(x) < 0]
    if miss:
        raise RuntimeError("Нет полей (сначала выполните скрипты 10, 11, 12): " + ", ".join(miss))

    agg = defaultdict(lambda: {
        "mno_pts": {}, "types": Counter(), "oktmos": Counter(),
        "rows": 0, "stko": 0, "rtko": 0, "kgo": 0, "cond": 0,
        "cap": 0.0, "f_sum": 0.0,
        "base": 0.0, "cal": 0.0, "cap_t": 0.0, "model": 0.0,
    })

    for f in layer.getFeatures():
        mo = txt(f["Муниципальное образование"])
        np_clean = txt(f["np_clean"]) or "<НЕ ОПРЕДЕЛЕНО (вне НП)>"
        np_type = txt(f["np_type"])
        np_oktmo = txt(f["np_oktmo"])
        mno_id = txt(f["Идентификатор"])

        a = agg[(mo, np_clean)]
        if np_type:
            a["types"][np_type] += 1
        if np_oktmo:
            a["oktmos"][np_oktmo] += 1

        geom = f.geometry()
        if geom and not geom.isEmpty():
            pt = geom.asPoint()
            a["mno_pts"][mno_id] = (pt.x(), pt.y())

        a["rows"] += 1
        stream = txt(f["_Тип контейнера (бункера)"])
        if "совместного" in stream:
            a["stko"] += 1
        elif "раздельного" in stream:
            a["rtko"] += 1
        elif "крупногабарит" in stream:
            a["kgo"] += 1
        if txt(f["freq_status"]).startswith("условно:"):
            a["cond"] += 1
        a["cap"] += num(f["Capacity_m3"])
        a["f_sum"] += num(f["_Итоговое количество вывозов"])
        a["base"] += num(f["mass_base_t"])
        a["cal"] += num(f["mass_cal_t"])
        a["cap_t"] += num(f["mass_cal_cap_t"])
        a["model"] += num(f["mass_model_t"])

    total_model = sum(a["model"] for a in agg.values())

    fields = [
        mk_field("МО", "s"), mk_field("НП", "s"), mk_field("тип_НП", "s"),
        mk_field("ОКТМО", "s"), mk_field("is_city", "i"),
        mk_field("уник_МНО", "i"), mk_field("строк", "i"),
        mk_field("СТКО", "i"), mk_field("РТКО", "i"), mk_field("КГО", "i"),
        mk_field("условных_строк", "i"), mk_field("доля_усл_pct", "d"),
        mk_field("ёмкость_м3", "d"), mk_field("F_среднее", "d"),
        mk_field("mass_base_t", "d"), mk_field("mass_cal_t", "d"),
        mk_field("mass_cal_cap_t", "d"), mk_field("mass_model_t", "d"),
        mk_field("доля_обл_pct", "d"),
    ]

    all_rows, city_rows = [], []
    no_geom = 0
    for (mo, np_clean), a in sorted(agg.items(), key=lambda kv: kv[1]["model"], reverse=True):
        if not a["mno_pts"]:
            no_geom += 1
            continue
        xs = [p[0] for p in a["mno_pts"].values()]
        ys = [p[1] for p in a["mno_pts"].values()]
        # Медиана координат МНО гарантирует положение в ядре города без сноса выбросами
        cx, cy = statistics.median(xs), statistics.median(ys)
        np_type = a["types"].most_common(1)[0][0] if a["types"] else ""
        np_oktmo = a["oktmos"].most_common(1)[0][0] if a["oktmos"] else ""
        n_mno = len(a["mno_pts"])
        is_city = 1 if (np_type in ("г.", "пгт", "р.п.", "рп") or n_mno >= 50) else 0
        cond_pct = round(100.0 * a["cond"] / a["rows"], 1) if a["rows"] else 0.0
        obl_pct = round(100.0 * a["model"] / total_model, 2) if total_model else 0.0
        f_avg = round(a["f_sum"] / a["rows"], 1) if a["rows"] else 0.0

        attrs = [
            mo, np_clean, np_type, np_oktmo, is_city,
            n_mno, a["rows"], a["stko"], a["rtko"], a["kgo"],
            a["cond"], cond_pct, round(a["cap"], 2), f_avg,
            round(a["base"], 2), round(a["cal"], 2),
            round(a["cap_t"], 2), round(a["model"], 2), obl_pct,
        ]
        all_rows.append((cx, cy, attrs))
        if is_city:
            city_rows.append((cx, cy, attrs))

    home = QgsProject.instance().homePath()
    if home and os.path.isdir(home):
        gpkg_path = os.path.join(home, "settlement_mass_points.gpkg")
    else:
        gpkg_path = FALLBACK_GPKG
    os.makedirs(os.path.dirname(gpkg_path), exist_ok=True)

    write_gpkg_layer(gpkg_path, "cities_mass_points", layer.crs(), fields, city_rows, overwrite_file=True)
    write_gpkg_layer(gpkg_path, "np_mass_points", layer.crs(), fields, all_rows, overwrite_file=False)

    if ADD_TO_PROJECT:
        proj = QgsProject.instance()
        for lname, is_cit in (("np_mass_points", False), ("cities_mass_points", True)):
            for old in proj.mapLayersByName(lname):
                proj.removeMapLayer(old.id())
            vl = QgsVectorLayer(gpkg_path + "|layername=" + lname, lname, "ogr")
            if vl.isValid():
                proj.addMapLayer(vl)
                apply_style(vl, is_cities=is_cit)

    print("=" * 72)
    print("СОЗДАНЫ ТОЧЕЧНЫЕ СЛОИ ГОРОДОВ И НП ДЛЯ ВИЗУАЛИЗАЦИИ")
    print("=" * 72)
    print("Файл GeoPackage:", gpkg_path)
    print("Слой 'cities_mass_points': %d точек, сумма mass_model_t = %.1f т (%.1f%%)" % (
        len(city_rows), sum(r[2][17] for r in city_rows),
        100.0 * sum(r[2][17] for r in city_rows) / total_model if total_model else 0))
    print("Слой 'np_mass_points':     %d точек, сумма mass_model_t = %.1f т (пропущено без геометрии: %d)" % (
        len(all_rows), sum(r[2][17] for r in all_rows), no_geom))
    print("Исходный слой '%s' не изменялся." % LAYER_NAME)
    print("=" * 72)
    try:
        from qgis.utils import iface
        iface.messageBar().pushMessage(
            "13 Слой городов",
            "Добавлены cities_mass_points (%d) и np_mass_points (%d)" % (len(city_rows), len(all_rows)),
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
            iface.messageBar().pushMessage("13 Слой городов", "ОШИБКА: %s" % exc, level=2, duration=0)
        except Exception:
            pass
