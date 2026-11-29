# -*- coding: utf-8 -*-
"""
09_fill_with_excluded_dates_stage4.py

ЭТАП 4 заполнения "_Итоговое количество вывозов". Только пустые значения.

Группа: строки с НЕПУСТЫМ полем "_Исключенные даты" (список дат дд.мм.гггг через ';').
Решение владельца проекта: исключённая дата = вывоза нет, на другой день он НЕ переносится.
Расчёт: календарь графика в пересечении периода действия с 2026 годом, затем
вычитаются исключённые даты, которые совпали с днями вывоза.

Поддержаны графики (те же правила, что в скриптах 07 и 08):
  "Ежедневно";
  "Периодически по дням недели" + "Каждую неделю";
  "Периодически по дням недели" + порядковые недели месяца (через запятую);
  "Периодически по дням месяца" + "Выбранные дни месяца".
НЕ заполняется: нераспознанная исключённая дата, смешанные значения с ';',
период вне 2026 / некорректный, прочие виды графика.

DRY_RUN = True -> только отчёт. DRY_RUN = False -> запись + проверка + файл FID.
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


def split_list(s):
    return [x.strip() for x in s.replace(";", ",").split(",") if x.strip()]


def is_nth_or_last(d, ords):
    nth = (d.day - 1) // 7 + 1
    is_last = d.day + 7 > monthrange(d.year, d.month)[1]
    return nth in ords or (-1 in ords and is_last)


def calc_row(sched, period, days, monthper, start, end, excl):
    sched, period, days, monthper = txt(sched), txt(period), txt(days), txt(monthper)
    excl_txt = txt(excl)
    if not excl_txt:
        return None, "нет исключённых дат (не группа этапа 4)"
    ex = set()
    for part in excl_txt.split(";"):
        part = part.strip()
        if not part:
            continue
        d = parse_date(part)
        if d is None:
            return None, "нераспознанная исключённая дата"
        ex.add(d)
    d1, d2 = parse_date(start), parse_date(end)
    if d1 is None or d2 is None or d2 < d1:
        return None, "некорректный период"
    lo, hi = max(d1, date(YEAR, 1, 1)), min(d2, date(YEAR, 12, 31))
    if hi < lo:
        return None, "период вне %d года" % YEAR
    all_days = [lo + timedelta(i) for i in range((hi - lo).days + 1)]

    if sched == "Ежедневно":
        if period or days or monthper:
            return None, "ежедневно с доп. условиями"
        sel = all_days
    elif sched == "Периодически по дням недели":
        names = split_list(days.lower())
        if not names or any(n not in WEEKDAYS for n in names) or period:
            return None, "недели: нераспознанные дни/доп. периодичность"
        wd = {WEEKDAYS[n] for n in names}
        if monthper == "Каждую неделю":
            sel = [d for d in all_days if d.weekday() in wd]
        else:
            if ";" in monthper:
                return None, "смешанное значение с ';'"
            parts = [p.strip().lower() for p in monthper.split(",") if p.strip()]
            if not parts or any(p not in ORDINALS for p in parts):
                return None, "порядковая: нераспознано/смесь"
            ords = {ORDINALS[p] for p in parts}
            sel = [d for d in all_days if d.weekday() in wd and is_nth_or_last(d, ords)]
    elif sched == "Периодически по дням месяца":
        if period != "Выбранные дни месяца" or monthper:
            return None, "месяц: другая периодичность"
        try:
            nums = {int(x) for x in split_list(days)}
        except ValueError:
            return None, "месяц: нераспознанные числа"
        if not nums or any(n < 1 or n > 31 for n in nums):
            return None, "месяц: числа вне 1..31"
        sel = [d for d in all_days if d.day in nums]
    else:
        return None, "вид графика не в этапе 4: " + (sched or "<пусто>")
    return len([d for d in sel if d not in ex]), ""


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
    by_sched = Counter()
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
            by_sched[txt(f[F_SCHED])] += 1

    lines = ["=" * 72, "ЭТАП 4: ИСКЛЮЧЁННЫЕ ДАТЫ  (DRY_RUN=%s)" % DRY_RUN, "=" * 72,
             "Заполнено ранее: %d; пустых до запуска: %d" % (filled, empty_total),
             "К заполнению сейчас: %d" % len(to_write)]
    lines += ["  %s: %d" % kv for kv in by_sched.most_common()]
    lines.append("Остаётся пустым после этого: %d" % (empty_total - len(to_write)))
    lines.append("Причины пропуска:")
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
            p = os.path.join(os.path.expanduser("~"), "09_stage4_written_fids.txt")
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
        with open(os.path.join(os.path.expanduser("~"), "09_stage4_report.txt"), "w", encoding="utf-8") as fh:
            fh.write(report)
    except Exception:
        pass
    try:
        from qgis.utils import iface
        iface.messageBar().pushMessage("09 этап 4", "Заполнено/к заполнению: %d" % len(to_write), level=3, duration=15)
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
            iface.messageBar().pushMessage("09", "ОШИБКА: %s" % exc, level=2, duration=0)
        except Exception:
            pass
