# -*- coding: utf-8 -*-
"""
15_finalize_facilities_and_flows.py

ШАГ 4 ДОРОЖНОЙ КАРТЫ: фиксация результатов проверки 46 объектов инфраструктуры
в `stage1_routing.gpkg` (слой `infrastructure_active`) перед построением дорожного графа.

Что делает (на основе проверки владельца проекта 28.11.2026):
  1. Проверяет, перемещена ли точка `1-0073-29` ("Перегрузка с Верхняя Тойма") из
     координат Зеленника (62.358705, 44.694856).
  2. `2-0028-29` ("Полигон ТБО Североонежск") -> routing_role = 'excluded_decommissioned',
     allowed_streams = '', power_year_t = NULL, coord_check_status = 'decommissioned_2022_not_used'
     (выведен из эксплуатации в 2022 г., подготовлен к рекультивации).
  3. `2-0026-29` ("Полигон ТБО Савинский") -> routing_role = 'restricted_suspended',
     allowed_streams = '', power_year_t = NULL, coord_check_status = 'suspended_irregular_check'
     (в ГРОРО 29-00023-З-00870-311214, но фактическая эксплуатация не подтверждена).
  4. Подтверждённые объекты (20 disposal, 20 transfer, 3 processing, 1 recycling):
     обновляет coord_check_status и очищает лишние предупреждения '⚠' на карте.

Перед запуском сохраните правки слоя `infrastructure_active` (выйдите из редактирования).
Запуск: QGIS Python Console -> exec(compile(Path(...).read_text(encoding='utf-8'), ..., 'exec')).
"""
import math
import traceback
from collections import Counter

LAYER_NAME = "infrastructure_active"
ZELENNIK_LAT, ZELENNIK_LON = 62.358705, 44.694856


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
        return None
    try:
        return float(s)
    except ValueError:
        return None


def restyle(vl):
    from qgis.core import (
        QgsMarkerSymbol, QgsCategorizedSymbolRenderer, QgsRendererCategory,
        QgsPalLayerSettings, QgsVectorLayerSimpleLabeling, QgsTextFormat, QgsTextBufferSettings,
    )
    from qgis.PyQt.QtGui import QColor, QFont

    palette = [
        ("disposal", "Захоронение (действующие, 20)", "#d73027", "triangle", "4.2"),
        ("transfer", "Перегрузка (МПС, 20)", "#4575b4", "square", "3.4"),
        ("processing", "Обработка (3)", "#1a9850", "diamond", "4.0"),
        ("recycling", "Утилизация (1)", "#91cf60", "star", "4.2"),
        ("restricted_suspended", "Приостановлен / статус не подтверждён (Савинский)", "#ff7f00", "triangle", "4.0"),
        ("excluded_decommissioned", "Выведен из эксплуатации (Североонежск)", "#636363", "cross2", "4.0"),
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
    pal.fieldName = (
        'CASE '
        'WHEN "coord_check_status" = \'dup_coords_with_Zelennik_fix_needed\' THEN \'⚠ НЕ ПЕРЕМЕЩЕНА: \' || "name" '
        'WHEN "routing_role" = \'excluded_decommissioned\' THEN \'[выведен] \' || "name" '
        'WHEN "routing_role" = \'restricted_suspended\' THEN \'[приостановлен] \' || "name" '
        'ELSE "name" END'
    )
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
    from qgis.core import QgsProject
    layers = QgsProject.instance().mapLayersByName(LAYER_NAME)
    if len(layers) != 1:
        raise RuntimeError("Нужен ровно один слой '%s', найдено %d" % (LAYER_NAME, len(layers)))
    vl = layers[0]
    if vl.isEditable():
        raise RuntimeError("Слой '%s' находится в режиме редактирования! Сохраните правки (карандаш) и запустите снова." % LAYER_NAME)

    idx_role = vl.fields().indexFromName("routing_role")
    idx_str = vl.fields().indexFromName("allowed_streams")
    idx_pwr = vl.fields().indexFromName("power_year_t")
    idx_chk = vl.fields().indexFromName("coord_check_status")
    for name, idx in (("routing_role", idx_role), ("allowed_streams", idx_str),
                      ("power_year_t", idx_pwr), ("coord_check_status", idx_chk)):
        if idx < 0:
            raise RuntimeError("Нет поля '%s' в '%s'. Сначала выполните скрипт 14." % (name, LAYER_NAME))

    updates = []
    role_cnt = Counter()
    chk_cnt = Counter()
    vt_moved = None
    vt_coords = None

    for f in vl.getFeatures():
        fid = f.id()
        reg = txt(f["reg_num"])
        role = txt(f["routing_role"])
        streams = txt(f["allowed_streams"])
        pwr = num(f["power_year_t"])

        if reg == "2-0028-29":  # Североонежск
            new_role, new_str, new_pwr = "excluded_decommissioned", "", None
            new_chk = "decommissioned_2022_not_used"
        elif reg == "2-0026-29":  # Савинский
            new_role, new_str, new_pwr = "restricted_suspended", "", None
            new_chk = "suspended_irregular_check"
        elif reg == "1-0073-29":  # Верхняя Тойма
            new_role, new_str, new_pwr = role, streams, pwr
            g = f.geometry()
            pt = g.asPoint() if (g and not g.isEmpty()) else None
            if pt is not None:
                vt_coords = (round(pt.y(), 6), round(pt.x(), 6))
                dx = (pt.x() - ZELENNIK_LON) * 111000.0 * math.cos(math.radians(62.3))
                dy = (pt.y() - ZELENNIK_LAT) * 111000.0
                dist_m = math.hypot(dx, dy)
                if dist_m > 1000.0:
                    vt_moved = dist_m
                    new_chk = "verified_ok_by_user"
                else:
                    vt_moved = dist_m
                    new_chk = "dup_coords_with_Zelennik_fix_needed"
            else:
                new_chk = "no_geom_check"
        elif role == "transfer" and pwr is not None and pwr < 1500 and reg != "1-0074-29":
            new_role, new_str, new_pwr = role, streams, pwr
            new_chk = "verified_coords_low_power_check"
        else:
            new_role, new_str, new_pwr = role, streams, pwr
            new_chk = "verified_ok_by_user"

        updates.append((fid, new_role, new_str, new_pwr, new_chk))
        role_cnt[new_role] += 1
        chk_cnt[new_chk] += 1

    if not vl.startEditing():
        raise RuntimeError("Не удалось включить редактирование слоя '%s'" % LAYER_NAME)
    try:
        for fid, r, s, p, c in updates:
            vl.changeAttributeValue(fid, idx_role, r)
            vl.changeAttributeValue(fid, idx_str, s)
            vl.changeAttributeValue(fid, idx_pwr, p)
            vl.changeAttributeValue(fid, idx_chk, c)
        if not vl.commitChanges():
            raise RuntimeError("commit: %s" % vl.commitErrors())
    except Exception:
        if vl.isEditable():
            vl.rollBack()
        raise

    restyle(vl)

    active_total = sum(v for k, v in role_cnt.items() if k in ("disposal", "transfer", "processing", "recycling"))
    print("=" * 72)
    print("ОБНОВЛЕНЫ СТАТУСЫ ОБЪЕКТОВ ИНФРАСТРУКТУРЫ (ШАГ 4)")
    print("=" * 72)
    print("Всего объектов в реестре:", len(updates))
    print("Допустимы к маршрутизации (%d):" % active_total)
    for k in ("disposal", "transfer", "processing", "recycling"):
        print("  %-24s: %d" % (k, role_cnt[k]))
    print("Не включаются в маршрутизацию:")
    print("  restricted_suspended    : %d (Полигон Савинский)" % role_cnt["restricted_suspended"])
    print("  excluded_decommissioned : %d (Полигон Североонежск)" % role_cnt["excluded_decommissioned"])
    print("Статусы проверки:")
    for k, v in chk_cnt.most_common():
        print("  %3d | %s" % (v, k))
    if vt_coords is not None:
        if vt_moved is not None and vt_moved > 1000:
            print("Верхняя Тойма (1-0073-29): ОК, сдвинута от Зеленника на %.1f км -> %s" % (vt_moved / 1000.0, vt_coords))
        else:
            print("ВНИМАНИЕ: Верхняя Тойма (1-0073-29) всё ещё на координатах Зеленника %s! Проверьте сохранение правки." % (vt_coords,))
    print("=" * 72)
    try:
        from qgis.utils import iface
        iface.messageBar().pushMessage("15 ОИ", "Обновлено 46 ОИ: %d активных, 2 исключ./приост." % active_total, level=3, duration=15)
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
            iface.messageBar().pushMessage("15 ОИ", "ОШИБКА: %s" % exc, level=2, duration=0)
        except Exception:
            pass
