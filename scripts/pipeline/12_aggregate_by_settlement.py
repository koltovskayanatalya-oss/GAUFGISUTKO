# -*- coding: utf-8 -*-
"""
12_aggregate_by_settlement.py

ЭТАП 1 (подготовка перед дорожным графом): нормализация населённых пунктов и
агрегация модельных масс по городам и населённым пунктам (`np_mass_model`).

Что делает:
  1. Сопоставляет каждую из 13 010 строк слоя "Слияние_all" с полигональным слоем
     населённых пунктов `naselennye_punkty_AO_11072026.geojson`:
       - polygon_exact      — точка внутри полигона НП;
       - polygon_near_500m  — точка вне полигона, но ближе 500 м (геодезически);
       - text_normalized    — полигон не найден; взято очищенное поле "Населенный пункт";
       - missing_outside_np — полигон не найден и поле "Населенный пункт" пусто.
  2. При WRITE_TO_LAYER = True записывает в "Слияние_all" поля:
       np_clean, np_type, np_oktmo, np_match_method
     (поля частот и масс НЕ изменяются).
  3. Выгружает агрегатные таблицы:
       scripts/analysis/np_mass_model.csv   — по всем НП;
       scripts/analysis/np_mass_cities.csv  — сводка по городам (г.) и крупным НП.

Запуск: QGIS Python Console -> exec(compile(Path(...).read_text(), ..., 'exec')).
Слой не должен быть в режиме редактирования.
"""
import csv
import os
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
NP_GEOJSON = str(_cfg.NP_GEOJSON)
OUT_DIR = str(_cfg.ANALYSIS_DIR)
NEAR_MAX_M = 500.0
WRITE_TO_LAYER = True
# ===============================================

TEXT_ALIASES = {
    'городской округ "город архангельск"': ("Архангельск", "г."),
    'город архангельск': ("Архангельск", "г."),
    'городской округ "город новодвинск"': ("Новодвинск", "г."),
    'город новодвинск': ("Новодвинск", "г."),
    'городской округ "город северодвинск"': ("Северодвинск", "г."),
    'городской округ "котлас"': ("Котлас", "г."),
    'городской округ "коряжма"': ("Коряжма", "г."),
    'городской округ "мирный"': ("Мирный", "г."),
}

NEW_FIELDS = ["np_clean", "np_type", "np_oktmo", "np_match_method"]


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


def normalize_text(raw_np):
    s = " ".join(txt(raw_np).split())
    if not s:
        return "", ""
    low = s.lower()
    if low in TEXT_ALIASES:
        return TEXT_ALIASES[low]
    if " то" in low or low.endswith(" то") or "сельское поселение" in low or "городское поселение" in low:
        return s, "ТО/поселение"
    if low.startswith("снт ") or " снт" in low:
        return s, "СНТ"
    return s, ""


def make_str_field(name):
    from qgis.core import QgsField
    try:
        from qgis.PyQt.QtCore import QMetaType
        return QgsField(name, QMetaType.Type.QString)
    except Exception:
        from qgis.PyQt.QtCore import QVariant
        return QgsField(name, QVariant.String)


def run_qgis():
    from qgis.core import (
        QgsProject, QgsVectorLayer, QgsSpatialIndex, QgsFeatureRequest,
        QgsCoordinateTransform, QgsDistanceArea, QgsRectangle,
    )
    layers = QgsProject.instance().mapLayersByName(LAYER_NAME)
    if len(layers) != 1:
        raise RuntimeError("Нужен ровно один слой '%s', найдено %d" % (LAYER_NAME, len(layers)))
    layer = layers[0]
    if WRITE_TO_LAYER and layer.isEditable():
        raise RuntimeError("Слой в режиме редактирования. Сохраните/отмените правки и повторите.")

    need = ["Идентификатор", "Муниципальное образование", "Населенный пункт",
            "_Тип контейнера (бункера)", "Capacity_m3", "_Итоговое количество вывозов",
            "freq_status", "mass_base_t", "mass_cal_t", "mass_cal_cap_t", "mass_model_t"]
    miss = [x for x in need if layer.fields().indexFromName(x) < 0]
    if miss:
        raise RuntimeError("Нет полей: " + ", ".join(miss))

    np_layer = QgsVectorLayer(NP_GEOJSON, "np_tmp", "ogr")
    if not np_layer.isValid():
        raise RuntimeError("Не удалось открыть слой НП: " + NP_GEOJSON)

    f_name = "Наименован" if np_layer.fields().indexFromName("Наименован") >= 0 else "Наименование"
    f_type = "Тип_объект" if np_layer.fields().indexFromName("Тип_объект") >= 0 else "Тип_объекта"
    f_oktmo = "ОКТМО"

    np_feats = {}
    idx = QgsSpatialIndex()
    for pf in np_layer.getFeatures():
        if not pf.hasGeometry() or pf.geometry().isEmpty():
            continue
        np_feats[pf.id()] = (txt(pf[f_name]), txt(pf[f_type]), txt(pf[f_oktmo]), pf.geometry())
        idx.addFeature(pf)

    xform = None
    if layer.crs() != np_layer.crs():
        xform = QgsCoordinateTransform(layer.crs(), np_layer.crs(), QgsProject.instance())

    da = QgsDistanceArea()
    da.setSourceCrs(np_layer.crs(), QgsProject.instance().transformContext())
    da.setEllipsoid("WGS84")

    # кэш по Идентификатор + координатам, чтобы физическое МНО считалось 1 раз
    cache = {}
    results = []
    methods = Counter()
    agg = defaultdict(lambda: {
        "mnos": set(), "types": Counter(), "oktmos": Counter(),
        "rows": 0, "stko": 0, "rtko": 0, "kgo": 0,
        "cond": 0, "cap": 0.0, "f_sum": 0.0,
        "base": 0.0, "cal": 0.0, "cap_t": 0.0, "model": 0.0,
    })

    for f in layer.getFeatures():
        fid = f.id()
        mo = txt(f["Муниципальное образование"])
        raw_np = txt(f["Населенный пункт"])
        mno_id = txt(f["Идентификатор"])
        geom = f.geometry()
        pt = geom.asPoint() if (geom and not geom.isEmpty()) else None
        ck = (mno_id, round(pt.x(), 6) if pt else None, round(pt.y(), 6) if pt else None, raw_np)

        if ck in cache:
            np_clean, np_type, np_oktmo, method = cache[ck]
        else:
            np_clean = np_type = np_oktmo = ""
            method = ""
            if geom and not geom.isEmpty():
                g = geom
                if xform is not None:
                    g = type(geom)(geom)
                    g.transform(xform)
                gpt = g.asPoint()
                # 1. Точное попадание в полигон
                cands = idx.intersects(g.boundingBox())
                hits = []
                for pid in cands:
                    nm, tp, ok, pg = np_feats[pid]
                    if pg.contains(g):
                        hits.append((nm, tp, ok, pg.area()))
                if hits:
                    # если совпало с несколькими — приоритет совпадению с текстом или меньшей площади
                    hits.sort(key=lambda x: (0 if raw_np and x[0].lower() in raw_np.lower() else 1, x[3]))
                    np_clean, np_type, np_oktmo, _ = hits[0]
                    method = "polygon_exact"
                else:
                    # 2. Ближайший полигон в буфере ~500 м (0.012 град по долготе, 0.006 по широте)
                    box = QgsRectangle(gpt.x() - 0.012, gpt.y() - 0.006, gpt.x() + 0.012, gpt.y() + 0.006)
                    best = None
                    for pid in idx.intersects(box):
                        nm, tp, ok, pg = np_feats[pid]
                        near_pt = pg.nearestPoint(g).asPoint()
                        dist_m = da.measureLine(gpt, near_pt)
                        if dist_m <= NEAR_MAX_M and (best is None or dist_m < best[0]):
                            best = (dist_m, nm, tp, ok)
                    if best is not None:
                        _, np_clean, np_type, np_oktmo = best
                        method = "polygon_near_500m"

            if not method:
                np_clean, np_type = normalize_text(raw_np)
                if np_clean:
                    method = "text_normalized"
                else:
                    np_clean = "<НЕ ОПРЕДЕЛЕНО (вне НП)>"
                    np_type = "вне НП"
                    method = "missing_outside_np"

            cache[ck] = (np_clean, np_type, np_oktmo, method)

        results.append((fid, np_clean, np_type, np_oktmo, method))
        methods[method] += 1

        k = (mo, np_clean)
        a = agg[k]
        if np_type:
            a["types"][np_type] += 1
        if np_oktmo:
            a["oktmos"][np_oktmo] += 1
        a["mnos"].add(mno_id)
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

    if WRITE_TO_LAYER:
        pr = layer.dataProvider()
        add = [make_str_field(n) for n in NEW_FIELDS if layer.fields().indexFromName(n) < 0]
        if add:
            if not pr.addAttributes(add):
                raise RuntimeError("Не удалось добавить поля НП")
            layer.updateFields()
        fidx = [layer.fields().indexFromName(n) for n in NEW_FIELDS]
        if not layer.startEditing():
            raise RuntimeError("Не удалось включить редактирование")
        try:
            for fid, c1, c2, c3, c4 in results:
                for i, val in zip(fidx, (c1, c2, c3, c4)):
                    if not layer.changeAttributeValue(fid, i, val):
                        raise RuntimeError("Ошибка записи FID %s" % fid)
            if not layer.commitChanges():
                raise RuntimeError("commit: %s" % layer.commitErrors())
        except Exception:
            if layer.isEditable():
                layer.rollBack()
            raise

    os.makedirs(OUT_DIR, exist_ok=True)
    rows_out = []
    for (mo, np_clean), a in agg.items():
        np_type = a["types"].most_common(1)[0][0] if a["types"] else ""
        np_oktmo = a["oktmos"].most_common(1)[0][0] if a["oktmos"] else ""
        rows_out.append({
            "МО": mo,
            "НП": np_clean,
            "тип_НП": np_type,
            "ОКТМО": np_oktmo,
            "уник_МНО": len(a["mnos"]),
            "строк": a["rows"],
            "СТКО": a["stko"],
            "РТКО": a["rtko"],
            "КГО": a["kgo"],
            "условных_строк": a["cond"],
            "ёмкость_м3": round(a["cap"], 2),
            "F_среднее": round(a["f_sum"] / a["rows"], 1) if a["rows"] else 0.0,
            "mass_base_t": round(a["base"], 2),
            "mass_cal_t": round(a["cal"], 2),
            "mass_cal_cap_t": round(a["cap_t"], 2),
            "mass_model_t": round(a["model"], 2),
        })
    rows_out.sort(key=lambda r: r["mass_model_t"], reverse=True)

    cols = list(rows_out[0].keys())
    p_all = os.path.join(OUT_DIR, "np_mass_model.csv")
    with open(p_all, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=cols)
        w.writeheader()
        w.writerows(rows_out)

    cities = [r for r in rows_out if r["тип_НП"] in ("г.", "пгт", "р.п.", "рп") or r["уник_МНО"] >= 50]
    p_cit = os.path.join(OUT_DIR, "np_mass_cities.csv")
    with open(p_cit, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=cols)
        w.writeheader()
        w.writerows(cities)

    lines = [
        "=" * 72,
        "АГРЕГАЦИЯ ПО ГОРОДАМ И НАСЕЛЁННЫМ ПУНКТАМ (np_mass_model)",
        "=" * 72,
        "Всего строк обработано: %d; уникальных НП (МО + НП): %d" % (len(results), len(rows_out)),
        "Способ определения НП:",
    ]
    lines += ["  %6d | %s" % (v, k) for k, v in methods.most_common()]
    tot_m = sum(r["mass_model_t"] for r in rows_out)
    lines.append("Сумма mass_model_t по всем НП: %.0f т (должна равняться 312959)" % tot_m)
    lines.append("Городов и крупных НП в np_mass_cities.csv: %d (сумма %.0f т, %.1f%%)" % (
        len(cities), sum(r["mass_model_t"] for r in cities),
        100.0 * sum(r["mass_model_t"] for r in cities) / tot_m if tot_m else 0))
    lines.append("Топ-15 городов/НП (НП | тип | МНО | условных | mass_cal_t | mass_model_t):")
    for r in rows_out[:15]:
        lines.append("  %-28s | %-6s | %4d | %4d | %8.0f | %8.0f" % (
            r["НП"][:28], r["тип_НП"][:6], r["уник_МНО"], r["условных_строк"], r["mass_cal_t"], r["mass_model_t"]))
    lines.append("Сохранено: " + p_all)
    lines.append("Сохранено: " + p_cit)
    if WRITE_TO_LAYER:
        lines.append("В слой записаны поля: " + ", ".join(NEW_FIELDS))
    lines.append("=" * 72)
    rep = "\n".join(lines)
    print(rep)
    try:
        from qgis.utils import iface
        iface.messageBar().pushMessage("12 НП", "Готово: %d НП, городов %d" % (len(rows_out), len(cities)), level=3, duration=15)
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
            iface.messageBar().pushMessage("12 НП", "ОШИБКА: %s" % exc, level=2, duration=0)
        except Exception:
            pass
