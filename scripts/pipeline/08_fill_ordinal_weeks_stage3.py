# -*- coding: utf-8 -*-
"""
08_fill_ordinal_weeks_stage3.py

ЭТАП 3 заполнения "_Итоговое количество вывозов". Работает ТОЛЬКО с пустыми
значениями (после скриптов 06 и 07).

Группа: "Периодически по дням недели" с порядковой периодичностью в рамках месяца:
  "Каждый первый / второй / третий / четвертый / последний" (через запятую).
Вывоз = в указанные дни недели, когда это n-е (или последнее) вхождение этого
дня недели в месяце. Считаются даты в пересечении периода действия с 2026 годом.

НЕ заполняется (остаётся пустым): смешанные значения с ';', "Каждую неделю" вместе
с порядковыми, строки с непустыми исключёнными датами, нераспознанные дни,
период вне 2026 или некорректный.

DRY_RUN = True  -> только отчёт. DRY_RUN = False -> запись + проверка + файл FID.
Поле строковое, пишется строка.
"""
import os
import traceback
from calendar import monthrange
from collections import Counter
from datetime import date, datetime, timedelta

DRY_RUN = False
YEAR = 2026
LAYER_NAME = "Слияние_all"

F_SCHED = "_Вид графика вывоза отходов"
F_PERIOD = "_Периодичность вывоза"
F_DAYS = "_Дни вывоза отходов"
F_MONTHPER = "_Периодичность в рамках месяца"
F_START = "_Дата начала периода"
F_END = "_Дата окончания периода"
F_EXCL = "_Исключенные даты"
F_RESULT = "_Итоговое количество вывозов"
FIELDS = [F_SCHED, F_PERIOD, F_DAYS, F_MONTHPER, F_START, F_END, F_EXCL, F_RESULT]

WEEKDAYS = {"понедельник": 0, "вторник": 1, "среда": 2, "четверг": 3,
            "пятница": 4, "суббота": 5, "воскресенье": 6}
ORDINALS = {"каждый первый": 1, "каждый второй": 2, "каждый третий": 3,
            "каждый четвертый": 4, "каждый четвёртый": 4, "каждый последний": -1}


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


def is_nth_or_last(d, ords):
    nth = (d.day - 1) // 7 + 1
    is_last = d.day + 7 > monthrange(d.year, d.month)[1]
    return nth in ords or (-1 in ords and is_last)


def calc_row(sched, period, days, monthper, start, end, excl):
    sched, period, days, monthper = txt(sched), txt(period), txt(days), txt(monthper)
    if sched != "Периодически по дням недели":
        return None, "не группа этапа 3: " + (sched or "<пусто>")
    if monthper in ("", "Каждую неделю"):
        return None, "не порядковая периодичность"
    if txt(excl):
        return None, "есть исключённые даты"
    if period:
        return None, "порядковая + доп. периодичность"
    if ";" in monthper:
        return None, "смешанное значение с ';'"
    parts = [p.strip().lower() for p in monthper.split(",") if p.strip()]
    if not parts or any(p not in ORDINALS for p in parts):
        return None, "порядковая: нераспознано/смесь с 'Каждую неделю'"
    ords = {ORDINALS[p] for p in parts}
    names = [x.strip().lower() for x in days.replace(";", ",").split(",") if x.strip()]
    if not names or any(n not in WEEKDAYS for n in names):
        return None, "нераспознанные дни недели"
    wd = {WEEKDAYS[n] for n in names}
    d1, d2 = parse_date(start), parse_date(end)
    if d1 is None or d2 is None or d2 < d1:
        return None, "некорректный период"
    lo, hi = max(d1, date(YEAR, 1, 1)), min(d2, date(YEAR, 12, 31))
    if hi < lo:
        return None, "период вне %d года" % YEAR
    n = 0
    for i in range((hi - lo).days + 1):
        d = lo + timedelta(i)
        if d.weekday() in wd and is_nth_or_last(d, ords):
            n += 1
    return n, ""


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

    to_write, skipped, filled, empty_total = {}, Counter(), 0, 0
    for f in layer.getFeatures(req):
        if txt(f[F_RESULT]) != "":
            filled += 1
            continue
        empty_total += 1
        n, why = calc_row(f[F_SCHED], f[F_PERIOD], f[F_DAYS], f[F_MONTHPER],
                          f[F_START], f[F_END], f[F_EXCL])
        if n is None:
            skipped[why] += 1
        else:
            to_write[f.id()] = str(n)

    lines = ["=" * 72, "ЭТАП 3: ПОРЯДКОВЫЕ НЕДЕЛИ МЕСЯЦА  (DRY_RUN=%s)" % DRY_RUN, "=" * 72,
             "Заполнено ранее: %d; пустых до запуска: %d" % (filled, empty_total),
             "К заполнению сейчас: %d" % len(to_write),
             "Остаётся пустым после этого: %d" % (empty_total - len(to_write)),
             "Причины пропуска:"]
    lines += ["  %6d | %s" % (v, k) for k, v in skipped.most_common()]
    lines.append("Значения: " + ", ".join("%s×%d" % kv for kv in Counter(to_write.values()).most_common(10)))

    if not DRY_RUN and to_write:
        if not layer.startEditing():
            raise RuntimeError("Не удалось включить редактирование")
        try:
            for fid, val in to_write.items():
                if not layer.changeAttributeValue(fid, ridx, val):
                    raise RuntimeError("Не записан FID %s" % fid)
            if not layer.commitChanges():
                raise RuntimeError("commit: %s" % layer.commitErrors())
        except Exception:
            if layer.isEditable():
                layer.rollBack()
            raise
        bad = sum(1 for f in layer.getFeatures(req)
                  if f.id() in to_write and txt(f[F_RESULT]) != to_write[f.id()])
        lines.append("ЗАПИСАНО: %d. Несоответствий при проверке: %d" % (len(to_write), bad))
        lines.append("ПРОВЕРКА: " + ("УСПЕШНО" if bad == 0 else "ТРЕБУЕТ ВНИМАНИЯ"))
        try:
            p = os.path.join(os.path.expanduser("~"), "08_stage3_written_fids.txt")
            with open(p, "w", encoding="utf-8") as fh:
                fh.write("\n".join("%s\t%s" % kv for kv in to_write.items()))
            lines.append("Список FID для отката: " + p)
        except Exception:
            pass
    elif DRY_RUN:
        lines.append("DRY_RUN: ничего не записано.")
    lines.append("Другие поля не изменялись.")
    lines.append("=" * 72)
    report = "\n".join(lines)
    print(report)
    try:
        with open(os.path.join(os.path.expanduser("~"), "08_stage3_report.txt"), "w", encoding="utf-8") as fh:
            fh.write(report)
    except Exception:
        pass
    try:
        from qgis.utils import iface
        iface.messageBar().pushMessage("08 этап 3", "Заполнено/к заполнению: %d" % len(to_write), level=3, duration=15)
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
            iface.messageBar().pushMessage("08", "ОШИБКА: %s" % exc, level=2, duration=0)
        except Exception:
            pass
