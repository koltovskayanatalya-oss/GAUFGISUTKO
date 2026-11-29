# -*- coding: utf-8 -*-
"""
11_fill_remaining_stage5.py

ЭТАП 5 — завершающий: у КАЖДОЙ строки должно быть "_Итоговое количество вывозов".
Работает только с пустыми значениями (после скриптов 06–09). Все значения, полученные
здесь НЕ из однозначного календаря, помечаются в поле freq_status как "условно: ...".

Правила (по убыванию надёжности):
  1. Период действия графика целиком вне 2026 года -> 0  (статус "период вне 2026: 0").
  2. "Четные дни" (по дням месяца) -> число чётных чисел месяца в пересечении периода с 2026.
  3. Смешанные записи с ';' — пары (группа дней i <-> порядковая группа i); если дней одна группа —
     она сочетается с каждой порядковой группой; "Каждую неделю" внутри пары = каждую неделю.
     Объединение дат. Если группы не сопоставляются -> п. 6. Статус "условно: смешанное расписание".
  4. "Каждые n через m дней": n дней вывоза подряд, затем m дней перерыва (цикл n+m) от
     "_Дата начала вывоза отходов". Статус "условно: цикл n/m (гипотеза)".
  5. Исключённые даты вычитаются (решение владельца проекта: вывоз не переносится).
  6. "По заявкам" и всё нераспознанное -> REQUEST_F вывозов (по умолчанию 12) —
     статус "условно: По заявкам" / "условно: прочее". Это ДОПУЩЕНИЕ, значение меняется параметром.

Также полностью пересчитывается freq_status для ВСЕХ строк:
  "определена (календарь)", "ноль: подтверждён", "период вне 2026: 0", "условно: ...".

DRY_RUN = True -> только отчёт. DRY_RUN = False -> запись + проверка + файлы для отката.
Поле _Итоговое количество вывозов строковое; пишется строка.
"""
import os
import traceback
from calendar import monthrange
from collections import Counter
from datetime import date, datetime, timedelta

# ================== ПАРАМЕТРЫ ==================
DRY_RUN = False
YEAR = 2026
LAYER_NAME = "Слияние_all"
REQUEST_F = 12     # условное число вывозов для "По заявкам" и нераспознанных расписаний
# ===============================================

F_SCHED = "_Вид графика вывоза отходов"
F_PERIOD = "_Периодичность вывоза"
F_DAYS = "_Дни вывоза отходов"
F_MONTHPER = "_Периодичность в рамках месяца"
F_START = "_Дата начала периода"
F_END = "_Дата окончания периода"
F_EXCL = "_Исключенные даты"
F_N = "_Каждые n дней"
F_M = "_Через m дней"
F_FIRST = "_Дата начала вывоза отходов"
F_RESULT = "_Итоговое количество вывозов"
F_STATUS = "freq_status"
FIELDS = [F_SCHED, F_PERIOD, F_DAYS, F_MONTHPER, F_START, F_END, F_EXCL, F_N, F_M, F_FIRST, F_RESULT]

WEEKDAYS = {"понедельник": 0, "вторник": 1, "среда": 2, "четверг": 3,
            "пятница": 4, "суббота": 5, "воскресенье": 6}
ORDINALS = {"каждый первый": 1, "каждый второй": 2, "каждый третий": 3,
            "каждый четвертый": 4, "каждый четвёртый": 4, "каждый последний": -1}
ZERO_SCHEDULES = ("Вывоз не осуществляется", "Выбранные даты")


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


def parse_date(v):
    if v is None:
        return None
    if hasattr(v, "toPyDate"):
        try:
            return v.toPyDate()
        except Exception:
            return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = txt(v)
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def csv_list(s):
    return [x.strip() for x in s.split(",") if x.strip()]


def nth_or_last(d, ords):
    nth = (d.day - 1) // 7 + 1
    is_last = d.day + 7 > monthrange(d.year, d.month)[1]
    return nth in ords or (-1 in ords and is_last)


def group_days(day_names, month_part, all_days):
    """Даты из all_days для пары (дни недели, порядковая часть). None, если не распознано."""
    names = [n.lower() for n in csv_list(day_names)]
    if not names or any(n not in WEEKDAYS for n in names):
        return None
    wd = {WEEKDAYS[n] for n in names}
    parts = [p.lower() for p in csv_list(month_part)]
    if not parts:
        return None
    if "каждую неделю" in parts:
        return {d for d in all_days if d.weekday() in wd}
    if any(p not in ORDINALS for p in parts):
        return None
    ords = {ORDINALS[p] for p in parts}
    return {d for d in all_days if d.weekday() in wd and nth_or_last(d, ords)}


def calc_row(r):
    """r — dict полей. Возвращает (F, статус) или (None, причина)."""
    sched = txt(r[F_SCHED])
    period, days, monthper = txt(r[F_PERIOD]), txt(r[F_DAYS]), txt(r[F_MONTHPER])
    d1, d2 = parse_date(r[F_START]), parse_date(r[F_END])
    if d1 is not None and d2 is not None and d2 >= d1:
        if d2 < date(YEAR, 1, 1) or d1 > date(YEAR, 12, 31):
            return 0, "период вне %d: 0" % YEAR
    else:
        return (REQUEST_F, "условно: прочее (некорректный период)")
    lo, hi = max(d1, date(YEAR, 1, 1)), min(d2, date(YEAR, 12, 31))
    all_days = [lo + timedelta(i) for i in range((hi - lo).days + 1)]

    ex = set()
    for part in txt(r[F_EXCL]).split(";"):
        if part.strip():
            d = parse_date(part)
            if d is None:
                return (REQUEST_F, "условно: прочее (исключённая дата не распознана)")
            ex.add(d)

    sel, status = None, "условно: прочее"
    if sched == "По заявкам":
        return REQUEST_F, "условно: По заявкам"
    if sched == "Ежедневно":
        sel, status = set(all_days), "определена (календарь)"
    elif sched == "Периодически по дням месяца":
        if period == "Четные дни":
            sel, status = {d for d in all_days if d.day % 2 == 0}, "условно: чётные дни месяца"
        elif period == "Выбранные дни месяца":
            try:
                nums = {int(x) for x in csv_list(days)}
                sel, status = {d for d in all_days if d.day in nums}, "определена (календарь)"
            except ValueError:
                pass
    elif sched == "Периодически по дням недели" and not period:
        dg, mg = [x.strip() for x in days.split(";")], [x.strip() for x in monthper.split(";")]
        pairs = None
        if len(dg) == len(mg):
            pairs = list(zip(dg, mg))
        elif len(dg) == 1:
            pairs = [(dg[0], m) for m in mg]
        if pairs:
            acc, ok = set(), True
            for dd, mm in pairs:
                g = group_days(dd, mm, all_days)
                if g is None:
                    ok = False
                    break
                acc |= g
            if ok:
                sel = acc
                status = "определена (календарь)" if len(pairs) == 1 else "условно: смешанное расписание"
    elif sched == "Каждые n через m дней":
        try:
            n, m = int(float(txt(r[F_N]).replace(",", "."))), int(float(txt(r[F_M]).replace(",", ".")))
            first = parse_date(r[F_FIRST])
            if first is not None and n >= 1 and m >= 0:
                cyc = n + m
                sel = {d for d in all_days if (d - first).days >= 0 and (d - first).days % cyc < n}
                status = "условно: цикл n/m (гипотеза)"
        except ValueError:
            pass
    if sel is None:
        return REQUEST_F, "условно: прочее"
    return len(sel - ex), status


def classify_existing(sched):
    return "ноль: подтверждён" if sched in ZERO_SCHEDULES else "определена (календарь)"


def make_field(name):
    from qgis.core import QgsField
    try:
        from qgis.PyQt.QtCore import QMetaType
        return QgsField(name, QMetaType.Type.QString)
    except Exception:
        from qgis.PyQt.QtCore import QVariant
        return QgsField(name, QVariant.String)


def run_qgis():
    from qgis.core import QgsProject, QgsFeatureRequest
    layers = QgsProject.instance().mapLayersByName(LAYER_NAME)
    if len(layers) != 1:
        raise RuntimeError("Нужен ровно один слой '%s', найдено %d" % (LAYER_NAME, len(layers)))
    layer = layers[0]
    names = [f.name() for f in layer.fields()]
    miss = [x for x in FIELDS if x not in names]
    if miss:
        raise RuntimeError("Нет полей: " + ", ".join(miss))
    if layer.isEditable():
        raise RuntimeError("Слой в режиме редактирования. Сохраните/отмените правки и повторите.")
    ridx = layer.fields().indexFromName(F_RESULT)
    tname = layer.fields().at(ridx).typeName().lower()
    if not any(t in tname for t in ("string", "text", "char")):
        raise RuntimeError("Поле результата не строковое (%s)" % tname)

    req = QgsFeatureRequest()
    req.setSubsetOfAttributes(FIELDS, layer.fields())
    req.setFlags(QgsFeatureRequest.NoGeometry)

    to_write, status_all, new_status = {}, {}, Counter()
    filled = 0
    for f in layer.getFeatures(req):
        sched = txt(f[F_SCHED])
        if txt(f[F_RESULT]) != "":
            filled += 1
            status_all[f.id()] = classify_existing(sched)
            continue
        rec = {k: f[k] for k in FIELDS}
        n, st = calc_row(rec)
        to_write[f.id()] = str(n)
        status_all[f.id()] = st
        new_status[st] += 1

    lines = ["=" * 72, "ЭТАП 5: ЗАВЕРШЕНИЕ  (DRY_RUN=%s, REQUEST_F=%s)" % (DRY_RUN, REQUEST_F), "=" * 72,
             "Заполнено ранее: %d; пустых до запуска: %d" % (filled, len(to_write)),
             "К заполнению сейчас: %d" % len(to_write), "По статусам:"]
    lines += ["  %6d | %s" % (v, k) for k, v in new_status.most_common()]
    lines.append("Значения: " + ", ".join("%s×%d" % kv for kv in Counter(to_write.values()).most_common(10)))

    if not DRY_RUN:
        pr = layer.dataProvider()
        if layer.fields().indexFromName(F_STATUS) < 0:
            if not pr.addAttributes([make_field(F_STATUS)]):
                raise RuntimeError("Не удалось добавить поле " + F_STATUS)
            layer.updateFields()
        sidx = layer.fields().indexFromName(F_STATUS)
        if not layer.startEditing():
            raise RuntimeError("Не удалось включить редактирование")
        try:
            for fid, st in status_all.items():
                if not layer.changeAttributeValue(fid, sidx, st):
                    raise RuntimeError("Не записан статус FID %s" % fid)
            for fid, val in to_write.items():
                if not layer.changeAttributeValue(fid, ridx, val):
                    raise RuntimeError("Не записан FID %s" % fid)
            if not layer.commitChanges():
                raise RuntimeError("commit: %s" % layer.commitErrors())
        except Exception:
            if layer.isEditable():
                layer.rollBack()
            raise
        empty_left, bad = 0, 0
        req2 = QgsFeatureRequest()
        req2.setFlags(QgsFeatureRequest.NoGeometry)
        for f in layer.getFeatures(req2):
            v = txt(f[F_RESULT])
            if v == "":
                empty_left += 1
            if f.id() in to_write and v != to_write[f.id()]:
                bad += 1
        lines.append("ЗАПИСАНО: %d. Несоответствий: %d. Пустых значений в слое осталось: %d" % (len(to_write), bad, empty_left))
        lines.append("ПРОВЕРКА: " + ("УСПЕШНО" if bad == 0 and empty_left == 0 else "ТРЕБУЕТ ВНИМАНИЯ"))
        try:
            p = os.path.join(os.path.expanduser("~"), "11_stage5_written_fids.txt")
            with open(p, "w", encoding="utf-8") as fh:
                fh.write("\n".join("%s\t%s" % kv for kv in to_write.items()))
            lines.append("Список FID для отката: " + p)
        except Exception:
            pass
    else:
        lines.append("DRY_RUN: ничего не записано.")
    lines.append("Заполненные ранее значения не изменялись.")
    lines.append("=" * 72)
    report = "\n".join(lines)
    print(report)
    try:
        with open(os.path.join(os.path.expanduser("~"), "11_stage5_report.txt"), "w", encoding="utf-8") as fh:
            fh.write(report)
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
        print("ОШИБКА, ИЗМЕНЕНИЙ НЕТ (или откат): %s" % exc)
        print(traceback.format_exc())
        try:
            from qgis.utils import iface
            iface.messageBar().pushMessage("11", "ОШИБКА: %s" % exc, level=2, duration=0)
        except Exception:
            pass
